import os
import pymupdf
from docx import Document

def baca_doc_lama(path_file):
    """Membaca file .doc (Word 97-2003) di Windows menggunakan pywin32."""
    import win32com.client
    word = None
    doc = None
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(os.path.abspath(path_file), ReadOnly=True)
        return doc.Content.Text
    finally:
        if doc is not None:
            doc.Close(False)
        if word is not None:
            word.Quit()

def baca_dokumen(path_file):
    """Membaca teks dari file .pdf, .docx, .doc, atau .txt"""
    ext = os.path.splitext(path_file)[1].lower()
    teks = ""

    try:
        if ext == '.pdf':
            with pymupdf.open(path_file) as doc:
                teks = " ".join(page.get_text() for page in doc)
        elif ext == '.docx':
            doc = Document(path_file)
            teks = " ".join(p.text for p in doc.paragraphs)
        elif ext == '.doc':
            teks = baca_doc_lama(path_file)
        elif ext == '.txt':
            with open(path_file, 'r', encoding='utf-8', errors='ignore') as f:
                teks = f.read()
    except Exception as e:
        print(f"\n[Error] Gagal membaca {os.path.basename(path_file)}: {e}")
        return ""

    return teks