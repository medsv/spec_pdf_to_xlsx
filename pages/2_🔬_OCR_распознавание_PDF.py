"""Резервный режим распознавания: OCR-движок (порт офлайн-конвертера
pdf2xlsx от ib99-git) для PDF, которые основной путь (pdfplumber)
обработать не может: «сломанные» шрифты Type 3 без Unicode-карты,
сканы. Существующий код app.py не затрагивается — это отдельная
страница многостраничного приложения.
"""
import os
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st

from libs.ocr_pdf_to_xlsx import QUALITY_PRESETS, recognize_pdf_to_xlsx_bytes, tesseract_info

st.set_page_config(
    page_title="Спецификация: PDF → XLSX (OCR)",
    page_icon="🔬",
    layout="centered",
)

st.title("🔬 OCR-распознавание PDF → XLSX")
st.markdown(
    "Резервный режим для «битых» PDF (шрифты Type 3 без Unicode-карты, "
    "пересохранённые через PDF24/Ghostscript) и сканов: таблица "
    "восстанавливается с изображения страницы — по векторной сетке линий "
    "+ Tesseract OCR. Движок — порт офлайн-конвертера **pdf2xlsx** "
    "(ib99-git)."
)

cmd, version = tesseract_info()
if cmd is None:
    st.error(
        "Tesseract OCR не найден. На Streamlit Cloud он устанавливается "
        "файлом `packages.txt` (строки: `tesseract-ocr`, `tesseract-ocr-rus`). "
        "Для локального запуска установите Tesseract-OCR и русский язык, "
        "либо задайте переменную окружения `TESSERACT_CMD`."
    )
    st.stop()
st.caption(f"Tesseract: `{cmd}` — {version}")

pdf_file = st.file_uploader(
    "Выберите PDF файл, нажав Upload, или перетащите его сюда мышкой из Проводника",
    type=["pdf"],
)

quality_labels = {
    "Быстро (черновое распознавание)": "fast",
    "Обычно (рекомендуется)": "normal",
    "Высокое (медленно, максимально подробно)": "high",
}
quality = st.selectbox(
    "Качество распознавания (масштаб рендера страницы)",
    list(quality_labels),
    index=1,
)

if pdf_file is not None:
    if st.button("🚀 Распознать PDF через OCR и сформировать XLSX", type="primary"):
        progress_bar = st.progress(0.0, text="Подготовка...")
        log_area = st.empty()

        def on_progress(frac, msg):
            progress_bar.progress(min(1.0, max(0.0, frac)), text=msg)

        def on_log(msg):
            log_area.caption(msg)

        pdf_path = None
        try:
            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
                tmp_pdf.write(pdf_file.getvalue())
                pdf_path = tmp_pdf.name

            xlsx_bytes, header, rows = recognize_pdf_to_xlsx_bytes(
                pdf_path,
                quality=quality_labels[quality],
                sheet_title=Path(pdf_file.name).stem,
                progress=on_progress,
                log=on_log,
            )

            progress_bar.progress(1.0, text="Готово!")
            st.success(f"✅ Файл успешно распознан! Строк данных: {len(rows)}")

            # Предпросмотр результата (первые 100 строк)
            st.markdown("**Предпросмотр** (первые 100 строк):")
            df = pd.DataFrame(rows[:100], columns=header if header else None)
            st.dataframe(df, use_container_width=True, height=420, hide_index=True)

            st.download_button(
                label="📥 Скачать XLSX файл",
                data=xlsx_bytes,
                file_name=Path(pdf_file.name).with_suffix(".xlsx").name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
        except Exception as e:
            st.error(f"❌ Ошибка: {e}")
        finally:
            if pdf_path:
                try:
                    os.remove(pdf_path)
                except OSError:
                    pass

st.markdown(
    """
    <hr>
    <p style="text-align: left; color: gray;">
    <small>
    Резервный OCR-режим. Движок: порт офлайн-конвертера pdf2xlsx (ib99-git), Tesseract OCR.
    </small>
    </p>
    """,
    unsafe_allow_html=True,
)
