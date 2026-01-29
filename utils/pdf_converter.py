import os
import pythoncom
from docx2pdf import convert

def docx_to_pdf(docx_path: str, pdf_path: str):
    os.makedirs(os.path.dirname(pdf_path), exist_ok=True)

    pythoncom.CoInitialize()
    try:
        convert(docx_path, pdf_path)
    finally:
        pythoncom.CoUninitialize()

    if not os.path.exists(pdf_path):
        raise RuntimeError("Gagal membuat PDF (file tidak ditemukan setelah convert).")

    return pdf_path
