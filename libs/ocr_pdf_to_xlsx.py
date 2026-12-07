"""OCR-движок распознавания таблиц из PDF — порт офлайн-конвертера
pdf2xlsx.py (автор: ib99-git, https://github.com/ib99-git).

Резервный путь распознавания для PDF, которые pdfplumber обработать не
может: текст в них «сломан» (шрифты Type 3 без Unicode-карты после
пересохранения через PDF24/Ghostscript) либо страница представляет собой
скан. Таблица восстанавливается с изображения страницы (Tesseract OCR).

Алгоритм (как в офлайн-оригинале):
  1. Со страницы извлекаются векторные линии -> определяются границы
     строк и колонок основной таблицы (штамп и рамка отбрасываются).
  2. Страница рендерится в PNG и распознаётся Tesseract'ом (TSV-режим,
     слова с координатами), слова раскладываются по ячейкам сетки.
  3. Числовые колонки повторно распознаются по ячейкам в высоком
     разрешении; потерянные запятые в числах восстанавливаются по
     анализу связных компонент изображения.
  4. Повторяющиеся значения колонок выравниваются по частым вариантам
     (исправление случайных ошибок OCR), текст чистится.
  5. Результат записывается в XLSX с оформлением (шапка, границы,
     ширины колонок, закреплённая шапка).

Отличия от офлайн-оригинала (адаптация под веб-приложение):
  - запуск на Linux (Streamlit Cloud, apt-пакеты tesseract-ocr и
    tesseract-ocr-rus) и Windows (локальная отладка);
  - масштабы рендера передаются параметрами (пресеты качества);
  - обратный вызов прогресса для полосы прогресса Streamlit;
  - результат в памяти (bytes), без записи файлов на диск;
  - CLI (run.bat, меню) не переносился — за ним к офлайн-версии.

Публичный интерфейс:
    recognize_pdf_to_xlsx_bytes(pdf_path, ...) -> (xlsx_bytes, header, rows)
    rows_to_xlsx_bytes(header, rows, num_cols, sheet_title) -> bytes
    tesseract_info() -> (путь | None, версия)

Зависимости: PyMuPDF (pymupdf), openpyxl, Tesseract OCR 4/5
с русским языком (rus).
"""
import difflib
import os
import re
import shutil
import subprocess
import tempfile
from collections import Counter
from io import BytesIO

try:
    import pymupdf as fitz  # PyMuPDF >= 1.24
except ImportError:  # pragma: no cover — старые версии ставятся как fitz
    import fitz
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

# ---------------------------------------------------------------- настройки
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ZOOM = 4.0            # масштаб рендера страницы (4.0 = 288 dpi)
CELL_ZOOM = 6.0       # масштаб рендера отдельной ячейки (6.0 = 432 dpi)
LANG = 'rus'          # язык распознавания tesseract
PSM_PAGE = 4          # разметка страницы: колонка текста переменного размера
MAX_COL_WIDTH = 58    # макс. ширина колонки Excel в символах
NUM_RE = re.compile(r'^[\d\u00a0 ][\d\u00a0 .,]*[\d.,]$|^\d$')
CYR_RE = re.compile(r'[\u0400-\u04FF]')

# типичные «прочтения» латинского DIN в этом шрифте
DIN_RE = re.compile(r'\b(РИМ|Г/М|ГМ|ИМ|ОМ|ЗМ|ДИН)(?=[ /]*\d)')

WHITESPACE = re.compile(r'\s+')

# пресеты качества: масштаб рендера страницы и отдельной ячейки
QUALITY_PRESETS = {
    'fast': {'zoom': 2.5, 'cell_zoom': 4.0},     # черновое, быстро
    'normal': {'zoom': 4.0, 'cell_zoom': 6.0},   # как в офлайн-оригинале
    'high': {'zoom': 6.0, 'cell_zoom': 8.0},     # медленно, максимально подробно
}


# ------------------------------------------------------------- tesseract
def find_tesseract():
    """Ищет исполняемый файл tesseract: переменная окружения, PATH,
    стандартные пути установки Linux и Windows."""
    candidates = [
        os.environ.get('TESSERACT_CMD', ''),
        shutil.which('tesseract'),
        '/usr/bin/tesseract',                    # Streamlit Cloud (apt)
        '/usr/local/bin/tesseract',
        r'C:\Program Files\Tesseract-OCR\tesseract.exe',
        r'C:\Program Files (x86)\Tesseract-OCR\tesseract.exe',
        r'C:\ProgramData\Tesseract-OCR\tesseract.exe',
        os.path.expandvars(r'%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe'),
        'tesseract',
        'tesseract.exe',
    ]
    for cand in candidates:
        if cand and (os.path.isfile(cand) or shutil.which(cand)):
            return cand if os.path.isfile(cand) else shutil.which(cand)
    return None


def find_tessdata():
    """Папка с языковыми данными: TESSDATA_PREFIX, затем ./tessdata рядом
    с модулем (локальная отладка). None — системная папка tesseract
    (на Streamlit Cloud русский язык ставится пакетом tesseract-ocr-rus)."""
    env_dir = os.environ.get('TESSDATA_PREFIX', '')
    if env_dir and os.path.isfile(os.path.join(env_dir, LANG + '.traineddata')):
        return env_dir
    local = os.path.join(BASE_DIR, 'tessdata')
    if os.path.isfile(os.path.join(local, LANG + '.traineddata')):
        return local
    return None  # tesseract сам найдёт системную папку


def tesseract_info():
    """(путь к tesseract.exe | None, строка версии)."""
    cmd = find_tesseract()
    if not cmd:
        return None, ''
    try:
        ver = subprocess.run([cmd, '--version'], capture_output=True, text=True)
        return cmd, (ver.stdout or ver.stderr).splitlines()[0].strip()
    except OSError:
        return cmd, ''


class Ocr:
    def __init__(self):
        self.cmd = find_tesseract()
        self.tessdata = find_tessdata()
        self.tmpdir = tempfile.mkdtemp(prefix='ocr_pdf_')
        if self.cmd:
            ver = subprocess.run([self.cmd, '--version'],
                                 capture_output=True, text=True)
            self.version = (ver.stdout or ver.stderr).splitlines()[0].strip()
        else:
            self.version = ''

    def _run(self, png, outbase, extra):
        """Собирает командную строку tesseract. Порядок важен:
        --tessdata-dir должен идти до имени конфиг-файла (tsv и т.п.)."""
        args = [self.cmd, png, outbase, '-l', LANG]
        if self.tessdata:
            args += ['--tessdata-dir', self.tessdata]
        args += extra
        return subprocess.run(args, capture_output=True, text=True)

    def ocr_words(self, png):
        """Распознавание страницы -> список слов с координатами."""
        base = os.path.join(self.tmpdir, 'page')
        self._run(png, base, ['--psm', str(PSM_PAGE), 'tsv'])
        tsv = base + '.tsv'
        words = []
        if os.path.isfile(tsv):
            with open(tsv, encoding='utf-8') as f:
                for line in f.read().splitlines():
                    p = line.split('\t')
                    if len(p) >= 12 and p[0] == '5' and p[11].strip():
                        x, y, w, h = (int(p[6]), int(p[7]), int(p[8]), int(p[9]))
                        words.append({'x0': x, 'y0': y, 'x1': x + w,
                                      'y1': y + h, 'text': p[11]})
        return words

    def close(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)


# ------------------------------------------------------------ геометрия
def collect_lines(page):
    """Все прямые линии страницы, приведённые к видимой (повёрнутой)
    системе координат. Возвращает (горизонтальные, вертикальные):
    h = (y, x0, x1), v = (x, y0, y1)."""
    mat = page.rotation_matrix
    hl, vl = [], []

    def tp(p):
        return p * mat

    for d in page.get_drawings():
        for item in d['items']:
            if item[0] == 'l':
                p1, p2 = tp(item[1]), tp(item[2])
                if abs(p1.y - p2.y) < 0.7 and abs(p2.x - p1.x) > 3:
                    hl.append((p1.y, min(p1.x, p2.x), max(p1.x, p2.x)))
                elif abs(p1.x - p2.x) < 0.7 and abs(p2.y - p1.y) > 3:
                    vl.append((p1.x, min(p1.y, p2.y), max(p1.y, p2.y)))
            elif item[0] == 're':
                r = item[1]
                r2 = fitz.Rect(tp(fitz.Point(r.x0, r.y0)),
                               tp(fitz.Point(r.x1, r.y1)))
                r2.normalize()
                if r2.width < 1.2 and r2.height > 3:
                    vl.append((r2.x0, r2.y0, r2.y1))
                elif r2.height < 1.2 and r2.width > 3:
                    hl.append((r2.y0, r2.x0, r2.x1))
                elif r2.width > 3 and r2.height > 3:
                    hl.append((r2.y0, r2.x0, r2.x1))
                    hl.append((r2.y1, r2.x0, r2.x1))
                    vl.append((r2.x0, r2.y0, r2.y1))
                    vl.append((r2.x1, r2.y0, r2.y1))
    return hl, vl


def cluster(vals, tol=2.5):
    """Группирует близкие координаты линий, возвращает средние."""
    vals = sorted(vals)
    groups = []
    for v in vals:
        if groups and v - groups[-1][-1] <= tol:
            groups[-1].append(v)
        else:
            groups.append([v])
    return [sum(g) / len(g) for g in groups]


def find_table(page):
    """Определяет сетку основной таблицы на странице.
    Возвращает (список Y границ строк, список X границ колонок) или None."""
    hl, vl = collect_lines(page)
    if not hl or not vl:
        return None
    max_len = max(x1 - x0 for _, x0, x1 in hl)
    # длинные горизонтали = границы строк таблицы
    long_h = [(y, x0, x1) for y, x0, x1 in hl if x1 - x0 >= 0.55 * max_len]
    if len(long_h) < 3:
        return None
    ys = cluster([y for y, _, _ in long_h])
    top, bottom = min(ys), max(ys)
    tab_h = bottom - top
    # вертикали, пересекающие большую часть таблицы = границы колонок
    cand = [x for x, y0, y1 in vl
            if (min(y1, bottom) - max(y0, top)) >= 0.5 * tab_h]
    xs = cluster(cand)
    if len(xs) < 3:
        return None
    # строки: горизонтали внутри таблицы, длинные
    twidth = max(x1 for _, x0, x1 in long_h) - min(x0 for _, x0, x1 in long_h)
    rows = cluster([y for y, x0, x1 in hl
                    if top - 1 <= y <= bottom + 1 and x1 - x0 >= 0.5 * twidth])
    # «подвал» (штамп): отсекаем строки аномально большой высоты
    heights = [rows[i + 1] - rows[i] for i in range(len(rows) - 1)]
    if heights:
        med = sorted(heights)[len(heights) // 2]
        cut = len(rows)
        for i, h in enumerate(heights):
            if h > max(3 * med, 60):
                cut = i + 1
                break
        rows = rows[:cut]
    if len(rows) < 2:
        return None
    return rows, xs


# ------------------------------------------------------------- OCR ячеек
def cell_text(words_in_cell):
    """Собирает текст ячейки из слов: строки собираются по координате Y,
    внутри строки слова сортируются по X."""
    if not words_in_cell:
        return ''
    heights = sorted(w['y1'] - w['y0'] for w in words_in_cell)
    hmed = heights[len(heights) // 2]
    tol = max(4.0, hmed * 0.6)
    buckets = []
    for w in sorted(words_in_cell, key=lambda w: (w['y0'], w['x0'])):
        yc = (w['y0'] + w['y1']) / 2
        for b in buckets:
            if abs(yc - b['yc']) <= tol:
                b['words'].append(w)
                b['yc'] = (b['yc'] * len(b['words']) + yc) / (len(b['words']) + 1)
                break
        else:
            buckets.append({'yc': yc, 'words': [w]})
    buckets.sort(key=lambda b: b['yc'])
    parts = []
    for b in buckets:
        ws = sorted(b['words'], key=lambda w: w['x0'])
        parts.append(' '.join(w['text'] for w in ws))
    return WHITESPACE.sub(' ', ' '.join(parts)).strip()


def clean_text(s):
    """Чистка текста: лишние пробелы, кавычки, осколки линий сетки и
    типичные ошибки OCR этого шрифта."""
    s = s.replace('\u00a0', ' ')
    s = WHITESPACE.sub(' ', s).strip()
    s = s.replace('\u201c', '"').replace('\u201d', '"')
    s = s.replace('\u2018', "'").replace('\u2019', "'")
    s = s.replace('«', '"').replace('»', '"')
    s = re.sub(r'"{2,}', '"', s)
    # осколки линий сетки, прочитанные как знаки
    s = ' '.join(t for t in s.split(' ')
                 if t not in ('|', '—', '–', '-', '·', '│'))
    s = s.replace('$', 'С')  # типичная ошибка OCR в начертании «СТ»
    # непарная закрывающая скобка, прочитанная как «]»
    if s.count('(') > s.count(')') and s.endswith(']'):
        s = s[:-1] + ')'
    if len(CYR_RE.findall(s)) >= 2:
        # «(» перед цифрой в кириллической ячейке — это почти всегда «С»
        s = re.sub(r'\((?=\d)', 'С', s)
        s = re.sub(r'^000\b', 'ООО', s)              # ООО, прочитанное как 000
        s = re.sub(r'(?<![0-9])5Т(?= |$)', 'СТ', s)  # «СТ», прочитанное как 5Т
        s = re.sub(r'9гол', 'Угол', s)               # «Угол», прочитанное как 9гол
        s = DIN_RE.sub('DIN', s)                     # DIN, прочитанное по-русски
        s = s.replace('шайдой', 'шайбой')
    return WHITESPACE.sub(' ', s).strip()


def norm_number(s):
    """'108,974' -> 108.974; None, если не число."""
    if s is None:
        return None
    s = s.replace('\u00a0', ' ').strip()
    s = re.sub(r'(?<=\d) (?=\d)', '', s)  # пробелы-разделители разрядов
    s = s.replace(',', '.').strip(' .')
    if re.fullmatch(r'-?\d+(\.\d+)?', s):
        try:
            v = float(s)
            if v == int(v) and '.' not in s:
                return int(v)
            return v
        except ValueError:
            return None
    return None


# ------------------------------------------------- OCR отдельной ячейки
def ink_bbox(pix, thresh=140):
    """Габаритная рамка «чернил» на полутоновом изображении (в пикселях)."""
    w, h, step, buf = pix.width, pix.height, pix.stride, pix.samples
    y0 = y1 = None
    minx, maxx = w, -1
    for y in range(h):
        row = buf[y * step: y * step + w]
        if min(row) < thresh:
            if y0 is None:
                y0 = y
            y1 = y
            for x in range(w):
                if row[x] < thresh:
                    if x < minx:
                        minx = x
                    break
            for x in range(w - 1, -1, -1):
                if row[x] < thresh:
                    if x > maxx:
                        maxx = x
                    break
    if y0 is None:
        return None
    return (minx, y0, maxx + 1, y1 + 1)


def cell_image(page, rect, zoom, tmpdir):
    """Изображение ячейки: обрезаем рамку, отступаем от линий сетки,
    срезаем пустые поля до «чернил». Возвращает Pixmap или None."""
    w, h = rect.width, rect.height
    ix = min(4.0, w / 4)
    iy = min(3.0, h / 4)
    r0 = fitz.Rect(rect.x0 + ix, rect.y0 + iy, rect.x1 - ix, rect.y1 - iy)
    png = os.path.join(tmpdir, 'cell.png')
    page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=r0,
                    colorspace=fitz.csGRAY).save(png)
    pix = fitz.Pixmap(png)
    bb = ink_bbox(pix)
    if not bb:
        return None
    pad = 3
    pr = fitz.Rect(r0.x0 + bb[0] / zoom - pad, r0.y0 + bb[1] / zoom - pad,
                   r0.x0 + bb[2] / zoom + pad, r0.y0 + bb[3] / zoom + pad)
    page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=pr,
                    colorspace=fitz.csGRAY).save(png)
    return fitz.Pixmap(png)


def ocr_pix(ocr, pix, psm):
    """Распознавание готового изображения (одна строка/слово)."""
    png = os.path.join(ocr.tmpdir, 'cell.png')
    pix.save(png)
    args = [ocr.cmd, png, 'stdout', '-l', LANG, '--psm', str(psm)]
    if ocr.tessdata:
        args += ['--tessdata-dir', ocr.tessdata]
    r = subprocess.run(args, capture_output=True, text=True)
    return r.stdout.strip()


def vote_ocr(ocr, page, rect, filt, cell_zoom=CELL_ZOOM):
    """Несколько попыток OCR (psm 7/8/13, два масштаба).
    Возвращает список непустых результатов."""
    votes = []
    for zoom in (cell_zoom, cell_zoom * 1.75):
        pix = cell_image(page, rect, zoom, ocr.tmpdir)
        if pix is None:
            continue
        for psm in (7, 8, 13):
            t = filt(ocr_pix(ocr, pix, psm))
            if t:
                votes.append(t)
        if len(votes) >= 3 and len(set(votes)) == 1:
            break  # попытки согласны — дальше пробовать не нужно
    return votes


def select_value(votes, expected=()):
    """Выбор итогового значения по списку результатов OCR:
    1) точное совпадение с ожидаемым значением (нумерация позиций);
    2) голос — «хвост» ожидаемого значения ('71' прочиталось как '1');
    3) «фантомный префикс»: короткий кандидат набрал >=2 голосов, а более
       длинный — это '7' + короткий (флажок единицы psm 8/13 читают как
       лишнюю семёрку впереди);
    4) большинство голосов; при равенстве — короче."""
    if not votes:
        return ''
    cnt = Counter(votes)
    for exp in expected:
        if exp and cnt.get(exp, 0) >= 1:
            return exp
    for exp in expected:
        if not exp:
            continue
        for v, n in cnt.items():
            if v and v != exp and exp.endswith(v):
                return exp
    for t, n in cnt.most_common():
        if n >= 2 and cnt.get('7' + t, 0) >= 1:
            return t
    top = max(cnt.values())
    cands = [t for t, n in cnt.items() if n == top]
    if len(cands) == 1:
        return cands[0]
    return min(cands, key=len)


def components(pix, thresh=140):
    """Связные компоненты тёмных пикселей. Возвращает список
    (minx, miny, maxx, maxy) — рамки компонент."""
    w, h, step, buf = pix.width, pix.height, pix.stride, pix.samples
    seen = bytearray(w * h)
    comps = []
    for y0 in range(h):
        base = y0 * step
        row0 = y0 * w
        for x0 in range(w):
            if seen[row0 + x0] or buf[base + x0] >= thresh:
                continue
            stack = [(x0, y0)]
            seen[row0 + x0] = 1
            minx = maxx = x0
            miny = maxy = y0
            while stack:
                x, y = stack.pop()
                if x < minx: minx = x
                if x > maxx: maxx = x
                if y < miny: miny = y
                if y > maxy: maxy = y
                for nx, ny in ((x + 1, y), (x - 1, y), (x, y + 1), (x, y - 1)):
                    if 0 <= nx < w and 0 <= ny < h:
                        ii = ny * w + nx
                        if not seen[ii] and buf[ny * step + nx] < thresh:
                            seen[ii] = 1
                            stack.append((nx, ny))
            comps.append((minx, miny, maxx + 1, maxy + 1))
    return comps


def recover_separator(pix, digits, sep='.'):
    """Ищет запятую/точку в изображении ячейки по связным компонентам
    (мелкая компонента на уровне базовой линии) и вставляет разделитель
    в строку цифр. Tesseract в этом шрифте часто «не видит» запятую."""
    comps = components(pix)
    if not comps or len(digits) < 2:
        return digits
    heights = [c[3] - c[1] for c in comps]
    max_h = max(heights)
    max_bottom = max(c[3] for c in comps)
    digit_blobs = sorted([c for c in comps if (c[3] - c[1]) >= 0.5 * max_h],
                         key=lambda c: c[0])
    seps = []
    for c in comps:
        cw, ch = c[2] - c[0], c[3] - c[1]
        if ch < 0.4 * max_h and cw < 0.5 * max_h \
                and c[3] >= max_bottom - 0.3 * max_h:
            seps.append(c)
    if not seps:
        return digits
    out = digits
    for c in sorted(seps, key=lambda c: -c[0]):
        sc = (c[0] + c[2]) / 2
        if len(digit_blobs) == len(digits):
            idx = sum(1 for b in digit_blobs if (b[0] + b[2]) / 2 < sc)
        else:
            minx = min(b[0] for b in digit_blobs)
            maxx = max(b[2] for b in digit_blobs)
            fr = (sc - minx) / max(1, maxx - minx)
            idx = max(1, min(len(digits) - 1, round(fr * len(digits))))
        if 0 < idx < len(out):
            out = out[:idx] + sep + out[idx:]
    return out


# ---------------------------------------------------------- обработка PDF
def assign_words(words, rows, cols, k):
    """Раскладывает слова (координаты в пикселях, масштаб k) по ячейкам
    сетки. Возвращает матрицу cell -> список слов."""
    grid = [[[] for _ in range(len(cols) - 1)] for _ in range(len(rows) - 1)]
    for w in words:
        cx, cy = (w['x0'] + w['x1']) / 2 / k, (w['y0'] + w['y1']) / 2 / k
        if cy <= rows[0] or cy >= rows[-1] or cx <= cols[0] or cx >= cols[-1]:
            continue
        ri = None
        for i in range(len(rows) - 1):
            if rows[i] <= cy < rows[i + 1]:
                ri = i
                break
        if ri is None:
            continue
        ci = 0
        for i in range(len(cols) - 1):
            if cols[i] <= cx < cols[i + 1]:
                ci = i
                break
        grid[ri][ci].append(w)
    return grid


def extract_page(ocr, page, prev_pos=None, zoom=ZOOM, cell_zoom=CELL_ZOOM):
    """Обрабатывает одну страницу. Возвращает
    (header, cells_matrix, rows, cols, header_end, pos_col, last_pos)
    или None."""
    grid = find_table(page)
    if not grid:
        return None
    rows, cols = grid

    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom),
                          colorspace=fitz.csGRAY)
    png = os.path.join(ocr.tmpdir, 'src.png')
    pix.save(png)
    words = ocr.ocr_words(png)
    grid_words = assign_words(words, rows, cols, zoom)
    cells = [[cell_text(gw) for gw in rowg] for rowg in grid_words]

    # колонка «Позиция» — одиночные цифры в ней часто пропадают при
    # распознавании целой страницы, поэтому каждую ячейку колонки мы
    # распознаём отдельно (это же даёт надёжный конец шапки)
    pos_col = 1 if len(cols) > 3 else 0
    for c in range(min(3, len(cols) - 1)):
        if re.search(r'пози', cells[0][c] or '', re.I):
            pos_col = c
            break
    last_pos = prev_pos
    prev_row_pos = ''  # позиция предыдущей строки сетки (для рестарта)
    for i in range(1, len(rows) - 1):
        rect = fitz.Rect(cols[pos_col], rows[i], cols[pos_col + 1], rows[i + 1])
        old = cells[i][pos_col]
        pix = cell_image(page, rect, cell_zoom, ocr.tmpdir)
        txt = ''
        if pix is not None:
            # ожидаемые значения: продолжение нумерации; рестарт с '1'
            # допустим только после строки без позиции (граница секции)
            expected = ()
            if last_pos is not None and isinstance(last_pos, int):
                if re.fullmatch(r'\d{1,4}(?:,\d{1,3})?', prev_row_pos or ''):
                    expected = (str(last_pos + 1),)
                else:
                    expected = (str(last_pos + 1), '1')
            txt = select_value(vote_ocr(ocr, page, rect,
                               lambda s: re.sub(r'[^0-9,]', '',
                                                s.replace(' ', '')),
                               cell_zoom=cell_zoom),
                               expected=expected)
            if txt and ',' not in txt and '.' not in txt:
                txt = recover_separator(pix, txt, sep=',')
        if not re.fullmatch(r'\d{1,4}(?:,\d{1,3})?', txt or ''):
            continue  # остаётся значение распознавания целой страницы
        # если в старом значении была запятая (позиции вида «2,1»),
        # а в новом нет — оставляем старое
        if ',' in old and ',' not in txt:
            continue
        cells[i][pos_col] = txt
        try:
            last_pos = int(txt.split(',')[0])
        except ValueError:
            pass
        prev_row_pos = txt

    # шапка: строки сверху до первой строки с числом в колонке «Позиция»
    header_end = 0
    for i in range(1, len(cells)):
        if re.fullmatch(r'\d{1,4}(?:,\d{1,3})?', cells[i][pos_col] or ''):
            header_end = i
            break
    if header_end == 0:  # страховка: шапка = первая строка
        header_end = 1
    # шапка = высокие строки (короткие «секции» под заголовками не включаем)
    title_h = rows[1] - rows[0] if len(rows) > 1 else 0
    header_rows = [0]
    for i in range(1, header_end):
        if (rows[i + 1] - rows[i]) >= 0.55 * title_h:
            header_rows.append(i)
    header = [' '.join(cells[i][c] for i in header_rows).strip()
              for c in range(len(cols) - 1)]

    return header, cells, rows, cols, header_end, pos_col, last_pos


def reocr_numeric_columns(ocr, page, cells, rows, cols, header_end, num_cols,
                          cell_zoom=CELL_ZOOM):
    """Повторное распознавание числовых колонок по ячейкам: голосование
    нескольких попыток OCR; для десятичных колонок потерянная запятая
    восстанавливается по анализу связных компонент изображения."""
    if not num_cols or header_end >= len(rows) - 1:
        return
    for c in num_cols:
        orig = [cells[i][c] for i in range(header_end, len(cells)) if cells[i][c]]
        int_mode = (bool(orig)
                    and sum(1 for v in orig if re.fullmatch(r'\d+', v))
                    / len(orig) >= 0.9)
        for i in range(header_end, len(rows) - 1):
            rect = fitz.Rect(cols[c], rows[i], cols[c + 1], rows[i + 1])
            pix = cell_image(page, rect, cell_zoom, ocr.tmpdir)
            if pix is None:
                continue
            if int_mode:
                txt = select_value(vote_ocr(ocr, page, rect,
                                   lambda s: re.sub(r'[^0-9]', '',
                                                    s.replace(' ', '')),
                                   cell_zoom=cell_zoom))
                if not re.fullmatch(r'\d{1,9}', txt or ''):
                    continue
            else:
                txt = select_value(vote_ocr(ocr, page, rect,
                                   lambda s: re.sub(r'[^0-9.,\-]', '',
                                                    s.replace(' ', '')).strip('.,-'),
                                   cell_zoom=cell_zoom))
                if not re.search(r'\d', txt or ''):
                    continue
                if ',' not in txt and '.' not in txt and len(txt) > 1:
                    txt = recover_separator(pix, txt, sep='.')
            old = cells[i][c]
            # если старое значение уже с десятичным разделителем, а новое
            # без него — оставляем старое (точка в этом шрифте плохо видна)
            if re.search(r'[.,]', old or '') and not re.search(r'[.,]', txt):
                continue
            cells[i][c] = txt


def reocr_text_columns(ocr, page, cells, rows, cols, header_end, text_cols,
                       zoom=4.0):
    """Повторное распознавание длинных текстовых колонок по ячейкам:
    OCR целой страницы ошибается в цифрах внутри текста (например,
    «ГОСТ 7798-70» -> «1798-70»), а ячейка в контексте читается лучше.
    Замена выполняется, только если два режима (psm 4 и psm 6) дали
    одинаковый текст — иначе остаётся чтение целой страницы."""
    if not text_cols or header_end >= len(rows) - 1:
        return
    png = os.path.join(ocr.tmpdir, 'tcell.png')
    for c in text_cols:
        for i in range(header_end, len(rows) - 1):
            rect = fitz.Rect(cols[c], rows[i], cols[c + 1], rows[i + 1])
            page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=rect,
                            colorspace=fitz.csGRAY).save(png)
            reads = []
            for psm in ('4', '6'):
                r = subprocess.run(
                    [ocr.cmd, png, 'stdout', '-l', LANG, '--psm', psm]
                    + (['--tessdata-dir', ocr.tessdata] if ocr.tessdata else []),
                    capture_output=True, text=True)
                reads.append(WHITESPACE.sub(' ', r.stdout).strip())
            old = cells[i][c] or ''
            if not reads[0] or reads[0] != reads[1]:
                continue
            txt = reads[0]
            # если ячеечный текст сильно короче (обрезался) — оставляем старый
            if len(txt) < max(4, 0.5 * len(old)):
                continue
            cells[i][c] = txt


def detect_text_columns(cells, header_end, num_cols):
    """Длинные текстовые колонки: не числовые, средняя длина >= 12."""
    ncols = len(cells[0]) if cells else 0
    result = []
    for c in range(ncols):
        if c in num_cols:
            continue
        vals = [r[c] for r in cells[header_end:] if r[c]]
        if len(vals) >= 5 and sum(len(v) for v in vals) / len(vals) >= 12:
            result.append(c)
    return result


def detect_numeric_columns(cells, header_end):
    """Колонки, где >=70% непустых значений похожи на числа."""
    ncols = len(cells[0]) if cells else 0
    result = []
    for c in range(ncols):
        vals = [r[c] for r in cells[header_end:] if r[c]]
        if len(vals) >= 5:
            hits = sum(1 for v in vals if NUM_RE.match(v))
            if hits / len(vals) >= 0.7:
                result.append(c)
    return result


def snap_to_majority(data, skip_cols=()):
    """Повторяющиеся (каталожные) колонки: варианты значений объединяются
    в кластеры по похожести (без учёта формы «ООО» и кавычек), все
    значения заменяются самым частым вариантом кластера — правка
    случайных ошибок OCR."""
    ncols = len(data[0]) if data else 0
    for c in range(ncols):
        if c in skip_cols:
            continue
        vals = [v for v in (r[c] for r in data) if v]
        if len(vals) < 8:
            continue
        freq = Counter(vals)
        if max(freq.values()) < 3 or len(freq) / len(vals) > 0.5:
            continue  # не каталожная колонка — не трогаем

        def core(v):
            return re.sub(r'^(ООО|ЗАО|АО|ОАО|000)\s*|["\']', '', v.upper())

        # кластеризация частых вариантов по похожести «сердцевины»
        frequent = [v for v, n in freq.items() if n >= 3]
        parent = {v: v for v in frequent}

        def find(v):
            while parent[v] != v:
                parent[v] = parent[parent[v]]
                v = parent[v]
            return v

        for i, a in enumerate(frequent):
            for b in frequent[i + 1:]:
                if difflib.SequenceMatcher(None, core(a), core(b)).ratio() >= 0.85:
                    ra, rb = find(a), find(b)
                    if ra != rb:
                        if freq[ra] >= freq[rb]:
                            parent[rb] = ra
                        else:
                            parent[ra] = rb
        rep_of = {}
        for v in frequent:
            r = find(v)
            if r not in rep_of or freq[v] > freq[rep_of[r]]:
                rep_of[r] = v
        frequent.sort(key=lambda v: -freq[v])
        for r in data:
            v = r[c]
            if not v:
                continue
            target = None
            if v in parent:  # частый вариант — берём представителя кластера
                target = rep_of[find(v)]
            else:
                vcore = core(v)
                for cv in frequent:
                    if difflib.SequenceMatcher(None, vcore, core(cv)).ratio() >= 0.85:
                        target = rep_of[find(cv)]
                        break
            if target and target != v:
                r[c] = target


def recognize_pdf(ocr, pdf_path, zoom=ZOOM, cell_zoom=CELL_ZOOM,
                  log=None, progress=None):
    """Распознаёт таблицу во всём PDF-документе. Возвращает
    (header, rows, num_cols).

    log    — callable(строка) для сообщений о страницах;
    progress — callable(доля 0..1, сообщение) для полосы прогресса.
    """
    if log is None:
        log = lambda s: None
    if progress is None:
        progress = lambda frac, msg: None

    doc = fitz.open(pdf_path)
    try:
        page_count = doc.page_count
        all_header, all_rows = None, []
        pos_col = None
        last_pos = None
        for pno in range(page_count):
            page = doc[pno]
            progress((pno) / max(1, page_count),
                     'Страница %d из %d: поиск таблицы и OCR...' % (pno + 1, page_count))
            res = extract_page(ocr, page, prev_pos=last_pos,
                               zoom=zoom, cell_zoom=cell_zoom)
            if not res:
                log('  стр. %d: таблица не найдена, пропущена' % (pno + 1))
                continue
            header, cells, rows, cols, header_end, pcol, last_pos = res
            if pos_col is None:
                pos_col = pcol
            if all_header is None:
                all_header = header
            # числовые колонки (кроме «Позиция», распознанной отдельно)
            num_cols = [c for c in detect_numeric_columns(cells, header_end)
                        if c != pcol]
            progress((pno + 0.5) / max(1, page_count),
                     'Страница %d из %d: уточнение числовых и текстовых колонок...'
                     % (pno + 1, page_count))
            reocr_numeric_columns(ocr, page, cells, rows, cols, header_end,
                                  num_cols, cell_zoom=cell_zoom)
            # длинные текстовые колонки — поячеечный OCR в контексте
            text_cols = detect_text_columns(cells, header_end, set(num_cols))
            reocr_text_columns(ocr, page, cells, rows, cols, header_end,
                               text_cols)
            all_rows.extend(cells[header_end:])
            log('  стр. %d: строк: %d, числовых колонок: %d'
                % (pno + 1, len(cells) - header_end, len(num_cols)))
    finally:
        doc.close()

    if not all_rows:
        raise RuntimeError('Таблица не найдена ни на одной странице')
    progress(1.0, 'Финальная обработка...')

    # чистка текста
    for r in all_rows:
        for c in range(len(r)):
            if isinstance(r[c], str):
                r[c] = clean_text(r[c])
    num_cols = detect_numeric_columns(all_rows, 0)
    # числа -> числа (коды с ведущими нулями оставляем текстом)
    for c in list(num_cols):
        vals = [str(r[c]) for r in all_rows if r[c]]
        if vals and all(re.fullmatch(r'\d+', v) for v in vals) \
                and any(v.startswith('0') and len(v) > 1 for v in vals):
            num_cols.remove(c)
    if pos_col is not None and pos_col in num_cols:
        num_cols.remove(pos_col)  # «Позиция» обрабатывается отдельно
    snap_to_majority(all_rows, skip_cols=set(num_cols))
    for r in all_rows:
        for c in num_cols:
            if isinstance(r[c], str):
                v = norm_number(r[c])
                if v is not None:
                    r[c] = v
    # «Позиция»: целые значения -> числа, остальные (например «2,1»)
    # остаются строками-обозначениями
    if pos_col is not None and pos_col < len(all_header or []):
        for r in all_rows:
            if isinstance(r[pos_col], str):
                v = norm_number(r[pos_col])
                if isinstance(v, int):
                    r[pos_col] = v

    return all_header, all_rows, num_cols


# ------------------------------------------------------------ запись XLSX
THIN = Side(style='thin', color='000000')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill('solid', fgColor='D9D9D9')


def rows_to_xlsx_bytes(header, rows, num_cols, sheet_title):
    """Формирует XLSX с оформлением (границы, шапка, ширины колонок,
    закреплённая шапка) и возвращает его в виде байтов."""
    wb = Workbook()
    ws = wb.active
    ws.title = (re.sub(r'[\\/*?:\[\]]', ' ', sheet_title).strip()
                or 'Таблица')[:31]

    ncol = len(header)
    for j, h in enumerate(header, 1):
        cell = ws.cell(row=1, column=j, value=h)
        cell.font = Font(bold=True, size=10)
        cell.alignment = Alignment(horizontal='center', vertical='center',
                                   wrap_text=True)
        cell.border = BORDER
        cell.fill = HDR_FILL
    for i, row in enumerate(rows, 2):
        for j in range(1, ncol + 1):
            v = row[j - 1] if j - 1 < len(row) else ''
            cell = ws.cell(row=i, column=j, value=v)
            cell.border = BORDER
            if j - 1 in num_cols and isinstance(v, (int, float)):
                cell.alignment = Alignment(horizontal='right')
                if isinstance(v, float):
                    cell.number_format = '0.####'
            else:
                cell.alignment = Alignment(vertical='top', wrap_text=True)
    # ширины колонок по содержимому
    for j in range(1, ncol + 1):
        vals = [str(header[j - 1])] + [str(r[j - 1]) for r in rows
                                       if j - 1 < len(r)]
        width = max((len(v) for v in vals), default=8) + 2
        width = min(max(width, 6), MAX_COL_WIDTH)
        if not any(vals[1:]):
            width = min(width, 12)
        ws.column_dimensions[get_column_letter(j)].width = width
    ws.freeze_panes = 'A2'
    ws.row_dimensions[1].height = 46
    # печать: альбомная ориентация, таблица вписывается по ширине листа
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# ------------------------------------------------------- верхний уровень
def recognize_pdf_to_xlsx_bytes(pdf_path, quality='normal', sheet_title=None,
                                progress=None, log=None):
    """Полный цикл: PDF -> OCR -> XLSX (bytes). Возвращает
    (xlsx_bytes, header, rows).

    quality — пресет качества: 'fast' | 'normal' | 'high'.
    sheet_title — имя листа Excel (по умолчанию — из имени файла).
    progress — callable(доля 0..1, сообщение); log — callable(строка).
    """
    preset = QUALITY_PRESETS.get(quality, QUALITY_PRESETS['normal'])
    ocr = Ocr()
    try:
        if not ocr.cmd:
            raise RuntimeError(
                'Не найден Tesseract OCR. На Streamlit Cloud он ставится '
                'через packages.txt (tesseract-ocr, tesseract-ocr-rus); '
                'локально — установите Tesseract или задайте переменную '
                'окружения TESSERACT_CMD с полным путём к tesseract.')
        header, rows, num_cols = recognize_pdf(
            ocr, pdf_path, zoom=preset['zoom'], cell_zoom=preset['cell_zoom'],
            log=log, progress=progress)
        if sheet_title is None:
            sheet_title = os.path.splitext(os.path.basename(pdf_path))[0]
        xlsx = rows_to_xlsx_bytes(header, rows, num_cols, sheet_title)
        return xlsx, header, rows
    finally:
        ocr.close()
