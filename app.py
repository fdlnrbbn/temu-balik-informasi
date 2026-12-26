import os
import io
import re
import math
import time
import html
import pickle
import shutil
from collections import Counter
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
import tkinter as tk
from tkinter import filedialog
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from modul.reader import baca_dokumen
from modul.preprocessing import TextPreprocessor
from modul.bm25 import OkapiBM25

st.set_page_config(
    page_title="Temu Balik Dokumen",
    page_icon="🔎",
    layout="centered",
    initial_sidebar_state="collapsed",
)

components.html(
    """
    <script>
        window.parent.onbeforeunload = function() {
            return "Yakin ingin memuat ulang halaman? Pilihan folder dan filter aktif akan direset.";
        };
    </script>
    """,
    height=0,
)

st.markdown(
    """
    <style>
        #MainMenu, footer, header {visibility: hidden;}
        .block-container {
            padding-top: 2rem;
            padding-bottom: 4rem;
            max-width: 840px;
        }
        .hero-box {
            display: flex;
            align-items: center;
            justify-content: space-between;
            flex-wrap: wrap;
            gap: 0.75rem;
            padding: 0.4rem 0 1rem 0;
            border-bottom: 1px solid rgba(255, 255, 255, 0.08);
            margin-bottom: 1.1rem;
        }
        .app-title {
            font-size: 1.85rem;
            font-weight: 800;
            letter-spacing: -0.03em;
            background: linear-gradient(90deg, #f8fafc 30%, #7dd3fc 100%);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            margin: 0;
            line-height: 1.15;
        }
        .app-sub {
            color: #94a3b8;
            font-size: 0.85rem;
            margin: 0.25rem 0 0 0;
        }
        .folder-badge {
            display: inline-flex;
            align-items: center;
            gap: 0.45rem;
            background: rgba(15, 23, 42, 0.85);
            border: 1px solid rgba(56, 189, 248, 0.28);
            border-radius: 10px;
            padding: 0.38rem 0.85rem;
            font-size: 0.8rem;
            color: #cbd5e1;
        }
        .folder-dot {
            width: 8px;
            height: 8px;
            border-radius: 50%;
            background: #38bdf8;
            display: inline-block;
        }
        .folder-dot.empty {
            background: #64748b;
        }
        .folder-name {
            color: #f8fafc;
            font-weight: 600;
        }
        .doc-title {
            font-size: 0.98rem;
            font-weight: 700;
            color: #f1f5f9;
            margin: 0;
            line-height: 1.35;
            word-break: break-word;
            overflow-wrap: anywhere;
        }
        .doc-meta {
            color: #94a3b8;
            font-size: 0.8rem;
            margin-top: 0.2rem;
        }
        .doc-snippet {
            color: #e2e8f0;
            font-size: 0.88rem;
            line-height: 1.55;
            margin-top: 0.5rem;
            margin-bottom: 0.35rem;
            background: rgba(255, 255, 255, 0.025);
            border-left: 3px solid #38bdf8;
            padding: 0.5rem 0.8rem;
            border-radius: 0 8px 8px 0;
        }
        .score-pill {
            display: inline-block;
            background: rgba(56, 189, 248, 0.16);
            color: #38bdf8;
            border: 1px solid rgba(56, 189, 248, 0.35);
            padding: 0.18rem 0.65rem;
            border-radius: 999px;
            font-size: 0.76rem;
            font-weight: 700;
            white-space: nowrap;
        }
        .rank-up { color: #4ade80; font-weight: 700; font-size: 0.78rem; margin-left: 6px; }
        .rank-down { color: #f87171; font-weight: 700; font-size: 0.78rem; margin-left: 6px; }
        .rank-new { color: #facc15; font-weight: 700; font-size: 0.78rem; margin-left: 6px; }
        .bar-bg {
            background: rgba(255, 255, 255, 0.08);
            height: 5px;
            border-radius: 999px;
            margin: 0.45rem 0 0.2rem 0;
            overflow: hidden;
        }
        .bar-fill {
            background: linear-gradient(90deg, #0ea5e9, #38bdf8);
            height: 5px;
            border-radius: 999px;
        }
        .word-chip {
            display: inline-block;
            background: rgba(255, 255, 255, 0.08);
            border: 1px solid rgba(255, 255, 255, 0.12);
            border-radius: 6px;
            padding: 0.12rem 0.5rem;
            font-size: 0.78rem;
            margin: 0.12rem 0.2rem 0.12rem 0;
            color: #f1f5f9;
            font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
        }
        .summary-line {
            color: #94a3b8;
            font-size: 0.82rem;
            margin-top: 0.2rem;
            margin-bottom: 0.5rem;
        }
        mark.hl {
            background: rgba(250, 204, 21, 0.32);
            color: #fef08a;
            padding: 0.04rem 0.22rem;
            border-radius: 4px;
            font-weight: 700;
        }
        button[data-baseweb="tab"] {
            font-size: 0.95rem;
            font-weight: 600;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

PATH_STOPWORD = "Kamus/stopwords.txt"
PATH_KATA_DASAR = "Kamus/kata_dasar.txt"
EKSTENSI_VALID = (".pdf", ".docx", ".doc", ".txt")
NAMA_CACHE_LOKAL = ".tbi_cache.pkl"


def _set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def buat_laporan_docx(
    query_asli,
    q_tokens,
    relevan,
    korpus_detail,
    nama_folder,
    total_dok_aktif,
    k1,
    b,
    avgdl_val,
    durasi,
    batas_detail=15,
):
    doc = Document()

    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10.5)

    judul = doc.add_heading("Laporan Hasil Temu Balik Dokumen", level=0)
    judul.alignment = WD_ALIGN_PARAGRAPH.CENTER

    sub = doc.add_paragraph("Metode: Arifin-Setiono Stemming  •  Okapi BM25 Ranking")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.runs[0].font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    doc.add_heading("1. Ringkasan Pencarian", level=1)
    t_info = doc.add_table(rows=0, cols=2)
    t_info.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_info.style = "Table Grid"
    meta_rows = [
        ("Folder Sumber", nama_folder),
        ("Jumlah Dokumen Aktif", f"{total_dok_aktif:,} dokumen"),
        ("Kata Kunci Asli", query_asli),
        ("Token Hasil Stemming", ", ".join(q_tokens)),
        ("Parameter Okapi BM25", f"k1 = {k1}, b = {b}, avgdl = {avgdl_val:.2f} kata dasar"),
        ("Dokumen Relevan Ditemukan", f"{len(relevan):,} dokumen"),
        ("Waktu Eksekusi Pencarian", f"{durasi:.3f} detik"),
        ("Waktu Pembuatan Laporan", time.strftime("%Y-%m-%d %H:%M:%S")),
    ]
    for label, nilai in meta_rows:
        row_cells = t_info.add_row().cells
        row_cells[0].text = label
        row_cells[0].paragraphs[0].runs[0].bold = True
        row_cells[0].width = Inches(2.2)
        _set_cell_shading(row_cells[0], "F1F5F9")
        row_cells[1].text = str(nilai)
        row_cells[1].width = Inches(4.3)

    doc.add_heading("2. Penjelasan Singkat Metode", level=1)
    p_metode = doc.add_paragraph(
        "Pemeringkatan dokumen menggunakan algoritma Okapi BM25 berdasarkan kata dasar "
        "hasil preprocessing (case folding, tokenizing, stopword removal, dan stemming Arifin-Setiono). "
        "Skor setiap dokumen dihitung dengan menjumlahkan bobot tiap kata kunci:\n"
        "Skor(D, Q) = Σ IDF(q) × (TF(q, D) × (k1 + 1)) / (TF(q, D) + k1 × (1 - b + b × |D| / avgdl))"
    )
    p_metode.paragraph_format.space_after = Pt(6)
    p_ket = doc.add_paragraph(
        f"• k1 ({k1}): mengontrol saturasi frekuensi kemunculan kata (TF).\n"
        f"• b ({b}): mengontrol normalisasi panjang dokumen terhadap rata-rata korpus (avgdl = {avgdl_val:.2f}).\n"
        "• IDF: memberikan bobot lebih tinggi pada kata yang jarang muncul di seluruh korpus."
    )
    p_ket.paragraph_format.left_indent = Inches(0.25)

    doc.add_heading("3. Tabel Peringkat Dokumen Relevan", level=1)
    if not relevan:
        doc.add_paragraph("Tidak ada dokumen relevan yang cocok dengan kata kunci.")
    else:
        t_rank = doc.add_table(rows=1, cols=5)
        t_rank.style = "Table Grid"
        t_rank.alignment = WD_TABLE_ALIGNMENT.CENTER
        headers = ["No", "Nama Dokumen", "Kata Cocok (TF)", "Kata Dasar", "Skor BM25"]
        for idx, h_text in enumerate(headers):
            c = t_rank.rows[0].cells[idx]
            c.text = h_text
            c.paragraphs[0].runs[0].bold = True
            c.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            _set_cell_shading(c, "0F172A")

        for i, r in enumerate(relevan, start=1):
            rc = t_rank.add_row().cells
            cocok = ", ".join(f"{k} ({v['tf']}×)" for k, v in r["detail"].items() if v["tf"] > 0)
            rc[0].text = str(i)
            rc[1].text = r["dokumen"]
            rc[2].text = cocok
            rc[3].text = f"{r['panjang']:,}"
            rc[4].text = f"{r['skor']:.4f}"
            if i % 2 == 0:
                for c in rc:
                    _set_cell_shading(c, "F8FAFC")

    doc.add_heading(f"4. Rincian & Snippet (Top {min(batas_detail, len(relevan))} Dokumen)", level=1)
    for i, r in enumerate(relevan[:batas_detail], start=1):
        doc.add_heading(f"{i}. {r['dokumen']}", level=2)
        p_meta = doc.add_paragraph()
        run_m = p_meta.add_run(
            f"Skor BM25: {r['skor']:.4f}  |  Panjang Dokumen: {r['panjang']:,} kata dasar"
        )
        run_m.bold = True
        run_m.font.color.rgb = RGBColor(0x03, 0x69, 0xA1)

        teks_asli = korpus_detail[r["dokumen"]].get("teks_asli", "")
        snippet_polos = re.sub(r"\s+", " ", teks_asli).strip()[:350]
        if snippet_polos:
            p_snip = doc.add_paragraph()
            p_snip.paragraph_format.left_indent = Inches(0.2)
            r_s = p_snip.add_run(
                f'Cuplikan teks: "{snippet_polos}{"..." if len(teks_asli) > 350 else ""}"'
            )
            r_s.italic = True
            r_s.font.color.rgb = RGBColor(0x33, 0x41, 0x55)

        t_det = doc.add_table(rows=1, cols=4)
        t_det.style = "Table Grid"
        for idx, h_text in enumerate(["Kata Dasar", "TF", "IDF", "Kontribusi Skor"]):
            c = t_det.rows[0].cells[idx]
            c.text = h_text
            c.paragraphs[0].runs[0].bold = True
            _set_cell_shading(c, "E2E8F0")
        for kata, val in r["detail"].items():
            dc = t_det.add_row().cells
            dc[0].text = kata
            dc[1].text = str(val["tf"])
            dc[2].text = f"{val['idf']:.4f}"
            dc[3].text = f"{val['skor']:.4f}"
        doc.add_paragraph("")

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def baca_daftar_kamus(path_file):
    os.makedirs(os.path.dirname(path_file), exist_ok=True)
    if not os.path.exists(path_file):
        with open(path_file, "w", encoding="utf-8") as f:
            f.write("")
        return []
    with open(path_file, "r", encoding="utf-8", errors="ignore") as f:
        kata = [baris.strip().lower() for baris in f if baris.strip()]
    return sorted(set(kata))


def simpan_daftar_kamus(path_file, daftar_kata):
    os.makedirs(os.path.dirname(path_file), exist_ok=True)
    bersih = sorted({k.strip().lower() for k in daftar_kata if k.strip()})
    with open(path_file, "w", encoding="utf-8") as f:
        f.write("\n".join(bersih) + ("\n" if bersih else ""))
    return bersih


def segarkan_kamus_dan_korpus(pesan):
    st.cache_resource.clear()
    st.session_state.cache_data_korpus = None
    folder_aktif = st.session_state.get("folder_aktif", "")
    if folder_aktif:
        path_cache = os.path.join(folder_aktif, NAMA_CACHE_LOKAL)
        if os.path.exists(path_cache):
            try:
                os.remove(path_cache)
            except Exception:
                pass
    st.session_state.notif_kamus = pesan
    st.rerun()


def pilih_folder_windows():
    root = tk.Tk()
    root.withdraw()
    root.wm_attributes("-topmost", 1)
    folder_terpilih = filedialog.askdirectory(master=root)
    root.destroy()
    return folder_terpilih


def get_signature_folder(folder):
    sig = {}
    for root, _, files in os.walk(folder):
        for nama in sorted(files):
            if nama == NAMA_CACHE_LOKAL:
                continue
            path_lengkap = os.path.join(root, nama)
            rel_path = os.path.relpath(path_lengkap, folder)
            if nama.lower().endswith(EKSTENSI_VALID):
                try:
                    stat = os.stat(path_lengkap)
                    sig[rel_path] = (stat.st_size, int(stat.st_mtime))
                except OSError:
                    sig[rel_path] = (0, 0)
    return sig


def get_signature_kamus():
    sig = {}
    for p in (PATH_STOPWORD, PATH_KATA_DASAR):
        if os.path.exists(p):
            stat = os.stat(p)
            sig[p] = (stat.st_size, int(stat.st_mtime))
    return sig


def buat_snippet(teks_asli, query_asli, query_tokens):
    if not teks_asli:
        return ""
    teks_bersih = re.sub(r"\s+", " ", teks_asli).strip()
    kata_highlight = list(dict.fromkeys([
        k for k in (re.findall(r"[a-zA-Z0-9]{2,}", query_asli) + query_tokens)
        if len(k) >= 2
    ]))
    if not kata_highlight:
        return html.escape(teks_bersih[:220]) + ("..." if len(teks_bersih) > 220 else "")

    pola = re.compile(r"(" + "|".join(re.escape(k) for k in kata_highlight) + r")", re.IGNORECASE)
    jendela, langkah = 220, 110
    terbaik_teks, skor_terbaik, mulai_terbaik = teks_bersih[:jendela], -1, 0

    for start in range(0, max(1, len(teks_bersih)), langkah):
        potong = teks_bersih[start:start + jendela]
        ketemu = pola.findall(potong)
        skor = len({k.lower() for k in ketemu}) * 10 + len(ketemu)
        if skor > skor_terbaik:
            skor_terbaik, terbaik_teks, mulai_terbaik = skor, potong, start
        if start + jendela >= len(teks_bersih):
            break

    prefix = "..." if mulai_terbaik > 0 else ""
    suffix = "..." if mulai_terbaik + jendela < len(teks_bersih) else ""
    aman = html.escape(terbaik_teks.strip())
    aman_hl = pola.sub(r'<mark class="hl">\1</mark>', aman)
    return f"{prefix}{aman_hl}{suffix}"


def buka_file_lokal(path_file):
    try:
        os.startfile(os.path.abspath(path_file))
    except Exception as e:
        st.error(f"Gagal membuka file: {e}")


def buat_tree_folder(folder, ekstensi_valid=EKSTENSI_VALID, maks_item=40):
    if not folder or not os.path.exists(folder):
        return "(Folder tidak ditemukan)"
    nama_root = os.path.basename(os.path.normpath(folder)) or folder
    baris = [f"{nama_root}/"]
    try:
        semua_item = sorted(os.listdir(folder))
    except Exception as e:
        return f"(Tidak bisa membaca folder: {e})"

    subfolders = [x for x in semua_item if os.path.isdir(os.path.join(folder, x))]
    files = [x for x in semua_item if os.path.isfile(os.path.join(folder, x)) and x != NAMA_CACHE_LOKAL]
    gabungan = [("dir", d) for d in subfolders] + [("file", f) for f in files]

    tampil = gabungan[:maks_item]
    for i, (tipe, nama) in enumerate(tampil):
        konektor = "└── " if i == len(tampil) - 1 and len(gabungan) <= maks_item else "├── "
        if tipe == "dir":
            baris.append(f"{konektor}{nama}/")
        else:
            ext = os.path.splitext(nama)[1].lower()
            ket = "" if ext in ekstensi_valid else "  (diabaikan)"
            baris.append(f"{konektor}{nama}{ket}")

    if len(gabungan) > maks_item:
        baris.append(f"└── ... ({len(gabungan) - maks_item} item lainnya)")
    if not gabungan:
        baris.append("└── (folder kosong)")
    return "\n".join(baris)


@st.cache_resource
def load_preprocessor():
    return TextPreprocessor(PATH_STOPWORD, PATH_KATA_DASAR)


def muat_dan_proses_folder(folder, gunakan_cache_lokal=True):
    preprocessor = load_preprocessor()
    daftar_file = []
    korpus_detail = {}
    file_diabaikan = []
    file_error = {}

    if not folder or not os.path.exists(folder):
        return daftar_file, korpus_detail, file_diabaikan, file_error

    path_cache = os.path.join(folder, NAMA_CACHE_LOKAL)
    sig_folder = get_signature_folder(folder)
    sig_kamus = get_signature_kamus()

    if gunakan_cache_lokal and os.path.exists(path_cache):
        try:
            with open(path_cache, "rb") as f:
                data_cache = pickle.load(f)
            if (
                data_cache.get("sig_folder") == sig_folder
                and data_cache.get("sig_kamus") == sig_kamus
            ):
                return (
                    data_cache["daftar_file"],
                    data_cache["korpus_detail"],
                    data_cache["file_diabaikan"],
                    data_cache["file_error"],
                )
        except Exception:
            pass

    kandidat = []
    try:
        for root, _, files in os.walk(folder):
            for nama in sorted(files):
                if nama == NAMA_CACHE_LOKAL:
                    continue
                path_lengkap = os.path.join(root, nama)
                rel_path = os.path.relpath(path_lengkap, folder)
                if nama.lower().endswith(EKSTENSI_VALID):
                    kandidat.append((rel_path, path_lengkap))
                else:
                    file_diabaikan.append(rel_path)
    except Exception as e:
        st.error(f"Gagal membaca isi folder `{folder}`: {e}")
        return daftar_file, korpus_detail, file_diabaikan, file_error

    if not kandidat:
        return daftar_file, korpus_detail, file_diabaikan, file_error

    total = len(kandidat)
    status_box = st.empty()
    prog_bar = st.progress(0)

    for idx, (rel_path, path_file) in enumerate(kandidat, start=1):
        status_box.info(f"Memproses dokumen ({idx}/{total}): `{rel_path}`")
        prog_bar.progress(idx / total)

        daftar_file.append(rel_path)
        try:
            teks = baca_dokumen(path_file)
            if not teks or not teks.strip():
                detail = {
                    "case_folding": "",
                    "tokenizing": [],
                    "filtering": [],
                    "stemming": [],
                    "perubahan_stem": {},
                    "teks_asli": "",
                    "status": "kosong",
                    "error": "",
                }
            else:
                detail = preprocessor.proses_teks_detail(teks)
                detail["teks_asli"] = teks
                detail["status"] = "ok"
                detail["error"] = ""
        except Exception as e:
            detail = {
                "case_folding": "",
                "tokenizing": [],
                "filtering": [],
                "stemming": [],
                "perubahan_stem": {},
                "teks_asli": "",
                "status": "error",
                "error": str(e),
            }
            file_error[rel_path] = str(e)

        korpus_detail[rel_path] = detail

    status_box.empty()
    prog_bar.empty()

    if gunakan_cache_lokal:
        try:
            with open(path_cache, "wb") as f:
                pickle.dump(
                    {
                        "sig_folder": sig_folder,
                        "sig_kamus": sig_kamus,
                        "daftar_file": daftar_file,
                        "korpus_detail": korpus_detail,
                        "file_diabaikan": file_diabaikan,
                        "file_error": file_error,
                    },
                    f,
                )
        except Exception:
            pass

    return daftar_file, korpus_detail, file_diabaikan, file_error


def render_editor_kamus(label_kamus, path_file, key_prefix):
    daftar_kata = baca_daftar_kamus(path_file)
    st.markdown(f"**{label_kamus}** — `{path_file}` (**{len(daftar_kata):,}** kata unik)")

    c_add, c_btn_add = st.columns([4, 1.3], vertical_alignment="center")
    with c_add:
        tambah_input = st.text_input(
            f"Tambah {label_kamus}",
            placeholder="Tambah kata (pisahkan koma untuk banyak kata, contoh: yg, dgn, tsb)",
            label_visibility="collapsed",
            key=f"{key_prefix}_add_input",
        )
    with c_btn_add:
        if st.button("Tambah", key=f"{key_prefix}_btn_add", type="primary", use_container_width=True):
            kata_baru = [k.strip().lower() for k in re.split(r"[,\n]+", tambah_input) if k.strip()]
            if kata_baru:
                hasil_simpan = simpan_daftar_kamus(path_file, daftar_kata + kata_baru)
                segarkan_kamus_dan_korpus(
                    f"{len(kata_baru)} kata ditambahkan ke `{path_file}` (total: {len(hasil_simpan):,} kata)."
                )

    c_cari, c_dl = st.columns([4, 1.3], vertical_alignment="center")
    with c_cari:
        filter_kata = st.text_input(
            f"Cari {label_kamus}",
            placeholder="Cari kata di dalam kamus...",
            label_visibility="collapsed",
            key=f"{key_prefix}_search",
        )
    with c_dl:
        st.download_button(
            "Unduh .txt",
            data=("\n".join(daftar_kata) + ("\n" if daftar_kata else "")).encode("utf-8"),
            file_name=os.path.basename(path_file),
            mime="text/plain",
            key=f"{key_prefix}_dl",
            use_container_width=True,
        )

    kata_terfilter = (
        [k for k in daftar_kata if filter_kata.strip().lower() in k]
        if filter_kata.strip()
        else daftar_kata
    )

    if kata_terfilter:
        st.caption(f"Menampilkan **{len(kata_terfilter):,}** dari {len(daftar_kata):,} kata.")
        chips = "".join(f'<span class="word-chip">{html.escape(k)}</span>' for k in kata_terfilter[:150])
        st.markdown(f"<div style='max-height:170px; overflow-y:auto; margin-bottom:0.6rem;'>{chips}</div>", unsafe_allow_html=True)
        if len(kata_terfilter) > 150:
            st.caption("Menampilkan 150 kata pertama dari hasil filter. Gunakan kotak pencarian untuk mempersempit.")
    else:
        st.info("Tidak ada kata yang cocok dengan pencarian.")

    hapus_pilihan = st.multiselect(
        "Pilih kata yang ingin dihapus:",
        options=kata_terfilter[:500],
        key=f"{key_prefix}_hapus_multi",
    )
    if hapus_pilihan:
        if st.button(f"Hapus {len(hapus_pilihan)} kata terpilih", key=f"{key_prefix}_btn_hapus", use_container_width=True):
            sisa = [k for k in daftar_kata if k not in set(hapus_pilihan)]
            hasil_simpan = simpan_daftar_kamus(path_file, sisa)
            segarkan_kamus_dan_korpus(
                f"{len(hapus_pilihan)} kata dihapus dari `{path_file}` (sisa: {len(hasil_simpan):,} kata)."
            )

    with st.expander("Edit teks kamus langsung (satu kata per baris)", expanded=False):
        teks_edit = st.text_area(
            f"Isi {path_file}",
            value="\n".join(daftar_kata),
            height=260,
            label_visibility="collapsed",
            key=f"{key_prefix}_textarea",
        )
        if st.button(f"Simpan perubahan {os.path.basename(path_file)}", key=f"{key_prefix}_btn_save", type="primary"):
            kata_edit = [k.strip().lower() for k in teks_edit.splitlines() if k.strip()]
            hasil_simpan = simpan_daftar_kamus(path_file, kata_edit)
            segarkan_kamus_dan_korpus(
                f"Perubahan disimpan ke `{path_file}` (total: {len(hasil_simpan):,} kata unik)."
            )


def set_query_cepat(teks_query):
    st.session_state.input_query_cari = teks_query
    st.session_state.hal_hasil = 1


if "folder_aktif" not in st.session_state:
    st.session_state.folder_aktif = ""
if "folder_ver" not in st.session_state:
    st.session_state.folder_ver = 0
if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0
if "cache_folder" not in st.session_state:
    st.session_state.cache_folder = None
if "cache_data_korpus" not in st.session_state:
    st.session_state.cache_data_korpus = ([], {}, [], {})
if "gunakan_cache_lokal" not in st.session_state:
    st.session_state.gunakan_cache_lokal = True
if "hal_hasil" not in st.session_state:
    st.session_state.hal_hasil = 1
if "dok_dikecualikan" not in st.session_state:
    st.session_state.dok_dikecualikan = set()
if "riwayat_query" not in st.session_state:
    st.session_state.riwayat_query = []
if "rank_snapshot" not in st.session_state:
    st.session_state.rank_snapshot = {}
if "param_k1" not in st.session_state:
    st.session_state.param_k1 = 1.2
if "param_b" not in st.session_state:
    st.session_state.param_b = 0.75

FOLDER_DOKUMEN = st.session_state.folder_aktif

if not FOLDER_DOKUMEN:
    daftar_file_mentah, korpus_detail, file_diabaikan, file_error = [], {}, [], {}
else:
    if (
        st.session_state.cache_folder != FOLDER_DOKUMEN
        or st.session_state.cache_data_korpus is None
    ):
        st.session_state.cache_data_korpus = muat_dan_proses_folder(
            FOLDER_DOKUMEN,
            gunakan_cache_lokal=st.session_state.gunakan_cache_lokal,
        )
        st.session_state.cache_folder = FOLDER_DOKUMEN
        st.session_state.dok_dikecualikan = set()

    daftar_file_mentah, korpus_detail, file_diabaikan, file_error = st.session_state.cache_data_korpus

daftar_file = [f for f in daftar_file_mentah if f not in st.session_state.dok_dikecualikan]
korpus_tokens = {nama: korpus_detail[nama]["stemming"] for nama in daftar_file}
nama_folder_singkat = (
    os.path.basename(os.path.normpath(FOLDER_DOKUMEN)) if FOLDER_DOKUMEN else "Belum memilih folder"
)

if FOLDER_DOKUMEN:
    ket_hide = (
        f" · {len(st.session_state.dok_dikecualikan)} disembunyikan"
        if st.session_state.dok_dikecualikan
        else ""
    )
    badge_html = (
        f'<div class="folder-badge">'
        f'<span class="folder-dot"></span>'
        f'<span class="folder-name">{html.escape(nama_folder_singkat)}</span>'
        f'<span style="color:#64748b;">|</span>'
        f'<span>{len(daftar_file)} dokumen aktif{ket_hide}</span>'
        f'</div>'
    )
else:
    badge_html = (
        '<div class="folder-badge">'
        '<span class="folder-dot empty"></span>'
        '<span>Belum ada folder aktif</span>'
        '</div>'
    )

st.markdown(
    f"""
    <div class="hero-box">
        <div>
            <p class="app-title">Temu Balik Dokumen</p>
            <p class="app-sub">Arifin-Setiono Stemming &nbsp;•&nbsp; Okapi BM25 Ranking</p>
        </div>
        {badge_html}
    </div>
    """,
    unsafe_allow_html=True,
)

if not FOLDER_DOKUMEN:
    with st.container(border=True):
        st.markdown("**Mulai dengan memilih folder atau upload dokumen**")
        st.caption("Mendukung `.pdf`, `.docx`, `.doc`, dan `.txt` (otomatis membaca subfolder).")

        hc1, hc2 = st.columns([4.2, 1.4], vertical_alignment="center")
        with hc1:
            path_awal = st.text_input(
                "Path Folder Awal",
                value="",
                placeholder="Paste path folder di sini, atau klik 'Pilih Folder' →",
                label_visibility="collapsed",
                key="input_folder_awal_hero",
            )
            if path_awal.strip():
                st.session_state.folder_aktif = path_awal.strip()
                st.session_state.cache_data_korpus = None
                st.session_state.folder_ver += 1
                st.rerun()
        with hc2:
            if st.button("Pilih Folder", type="primary", use_container_width=True, key="btn_pilih_hero"):
                folder_baru = pilih_folder_windows()
                if folder_baru:
                    st.session_state.folder_aktif = os.path.abspath(folder_baru)
                    st.session_state.cache_data_korpus = None
                    st.session_state.folder_ver += 1
                    st.rerun()

        with st.expander("Atau upload file langsung (otomatis masuk ke folder `Dokumen/`)", expanded=False):
            up_awal = st.file_uploader(
                "Tarik atau pilih file (.pdf, .docx, .doc, .txt)",
                type=None,
                accept_multiple_files=True,
                key=f"uploader_hero_{st.session_state.uploader_key}",
            )
            if up_awal:
                if st.button(f"Simpan & proses {len(up_awal)} file", use_container_width=True, key="btn_up_hero"):
                    folder_tujuan = os.path.abspath("Dokumen")
                    os.makedirs(folder_tujuan, exist_ok=True)
                    disimpan, ditolak, gagal = [], [], []
                    prog = st.progress(0)
                    for i, uf in enumerate(up_awal, start=1):
                        prog.progress(i / len(up_awal))
                        if not uf.name.lower().endswith(EKSTENSI_VALID):
                            ditolak.append(uf.name)
                            continue
                        try:
                            with open(os.path.join(folder_tujuan, uf.name), "wb") as f:
                                f.write(uf.getbuffer())
                            disimpan.append(uf.name)
                        except Exception as e:
                            gagal.append((uf.name, str(e)))
                    prog.empty()
                    st.session_state.folder_aktif = folder_tujuan
                    st.session_state.cache_data_korpus = None
                    st.session_state.folder_ver += 1
                    st.session_state.uploader_key += 1
                    st.session_state.laporan_upload = {
                        "folder": folder_tujuan,
                        "disimpan": disimpan,
                        "ditolak": ditolak,
                        "gagal": gagal,
                    }
                    st.rerun()

if "notif_kamus" in st.session_state:
    st.success(st.session_state.notif_kamus)
    del st.session_state.notif_kamus

if "laporan_upload" in st.session_state:
    lap = st.session_state.laporan_upload
    if lap["disimpan"]:
        st.success(f"{len(lap['disimpan'])} file berhasil disimpan ke `{lap['folder']}`.")
    if lap["ditolak"]:
        with st.expander(f"{len(lap['ditolak'])} file dilewati (ekstensi tidak didukung)", expanded=True):
            for n in lap["ditolak"][:50]:
                st.caption(f"• {n}")
            if len(lap["ditolak"]) > 50:
                st.caption(f"• ... dan {len(lap['ditolak']) - 50} file lainnya")
    if lap["gagal"]:
        with st.expander(f"{len(lap['gagal'])} file gagal disimpan", expanded=True):
            for n, err in lap["gagal"][:50]:
                st.caption(f"• {n} — {err}")
    del st.session_state.laporan_upload

if file_error:
    with st.expander(f"{len(file_error)} dokumen gagal dibaca / error saat diproses"):
        for n, err in list(file_error.items())[:50]:
            st.caption(f"• {n} — {err}")
        if len(file_error) > 50:
            st.caption(f"• ... dan {len(file_error) - 50} file lainnya")

tab_cari, tab_dok, tab_folder, tab_kamus = st.tabs([
    "Pencarian",
    "Inspeksi Dokumen",
    "Kelola Folder & File",
    "Kelola Kamus",
])

with tab_cari:
    if not FOLDER_DOKUMEN:
        st.caption("Pilih folder atau upload file pada kotak di atas untuk mulai mencari.")
    elif not os.path.exists(FOLDER_DOKUMEN) or not daftar_file:
        st.info("Belum ada dokumen aktif yang terbaca. Buka tab **Kelola Folder & File** untuk memilih folder, upload dokumen, atau memulihkan filter.")
    else:
        col_q, col_opt = st.columns([5.2, 1], vertical_alignment="center")
        with col_q:
            query_input = st.text_input(
                "Cari",
                placeholder="Ketik kata kunci pencarian... (contoh: serang siber)",
                label_visibility="collapsed",
                key="input_query_cari",
            )
        with col_opt:
            with st.popover("Opsi", use_container_width=True):
                k1 = st.slider("Parameter k1 (Saturasi TF)", 0.1, 3.0, float(st.session_state.param_k1), 0.1)
                b = st.slider("Parameter b (Panjang Dok)", 0.0, 1.0, float(st.session_state.param_b), 0.05)
                st.session_state.param_k1 = k1
                st.session_state.param_b = b
                if st.button("Reset Parameter Default", use_container_width=True):
                    st.session_state.param_k1 = 1.2
                    st.session_state.param_b = 0.75
                    st.rerun()
                st.divider()
                batas_hasil = st.selectbox("Batas total hasil:", ["Semua", "Top 10", "Top 20", "Top 50"])
                per_halaman = st.selectbox("Hasil per halaman:", [10, 20, 50], index=0)
                filter_ext = st.multiselect(
                    "Filter ekstensi:",
                    list(EKSTENSI_VALID),
                    default=list(EKSTENSI_VALID),
                )
                sembunyikan_kosong = st.checkbox("Sembunyikan file kosong / error", value=True)
                if st.button("Muat Ulang Folder", use_container_width=True):
                    st.session_state.cache_data_korpus = None
                    st.cache_resource.clear()
                    st.rerun()

        if not query_input.strip():
            st.caption(f"Siap mencari di **{len(daftar_file)} dokumen** aktif pada folder `{nama_folder_singkat}`.")
            if st.session_state.riwayat_query:
                st.caption("Riwayat pencarian terakhir:")
                cols_r = st.columns(min(4, len(st.session_state.riwayat_query)))
                for idx, rq in enumerate(st.session_state.riwayat_query[:4]):
                    cols_r[idx].button(
                        rq,
                        key=f"hist_q_{idx}",
                        use_container_width=True,
                        on_click=set_query_cepat,
                        args=(rq,),
                    )
            else:
                freq_global = Counter()
                for toks in korpus_tokens.values():
                    freq_global.update(toks)
                saran_kata = [k for k, _ in freq_global.most_common(5)]
                if saran_kata:
                    st.caption("Saran kata kunci dari korpus:")
                    cols_s = st.columns(len(saran_kata))
                    for idx, sk in enumerate(saran_kata):
                        cols_s[idx].button(
                            sk,
                            key=f"saran_q_{idx}",
                            use_container_width=True,
                            on_click=set_query_cepat,
                            args=(sk,),
                        )
        else:
            q_strip = query_input.strip()
            if q_strip not in st.session_state.riwayat_query:
                st.session_state.riwayat_query.insert(0, q_strip)
                st.session_state.riwayat_query = st.session_state.riwayat_query[:8]

            t_mulai = time.perf_counter()
            preprocessor = load_preprocessor()
            q_tokens = preprocessor.proses_teks_detail(q_strip)["stemming"]

            if not q_tokens:
                st.info("Kata kunci tidak menghasilkan token yang valid setelah proses filtering.")
            else:
                bm25 = OkapiBM25(korpus_tokens, k1=k1, b=b)
                avgdl_val = sum(len(t) for t in korpus_tokens.values()) / max(1, len(korpus_tokens))
                hasil = bm25.hitung_skor(q_tokens)
                durasi = time.perf_counter() - t_mulai

                if filter_ext:
                    hasil_filter = [r for r in hasil if os.path.splitext(r["dokumen"])[1].lower() in filter_ext]
                else:
                    hasil_filter = hasil

                relevan = [r for r in hasil_filter if r["skor"] > 0]
                tidak_relevan = [r for r in hasil_filter if r["skor"] == 0]
                if sembunyikan_kosong:
                    tidak_relevan = [r for r in tidak_relevan if r["panjang"] > 0]

                prev_snap = st.session_state.rank_snapshot.get(q_strip)
                curr_ranks = {r["dokumen"]: idx + 1 for idx, r in enumerate(relevan)}
                diff_ranks = {}
                if prev_snap and (prev_snap["k1"] != k1 or prev_snap["b"] != b):
                    for dok_nama, rank_baru in curr_ranks.items():
                        rank_lama = prev_snap["ranks"].get(dok_nama)
                        if rank_lama is None:
                            diff_ranks[dok_nama] = ("BARU", "rank-new")
                        else:
                            delta = rank_lama - rank_baru
                            if delta > 0:
                                diff_ranks[dok_nama] = (f"↑{delta}", "rank-up")
                            elif delta < 0:
                                diff_ranks[dok_nama] = (f"↓{abs(delta)}", "rank-down")
                else:
                    st.session_state.rank_snapshot[q_strip] = {
                        "k1": k1,
                        "b": b,
                        "ranks": curr_ranks,
                    }

                total_relevan_asli = len(relevan)
                if batas_hasil == "Top 10":
                    relevan = relevan[:10]
                elif batas_hasil == "Top 20":
                    relevan = relevan[:20]
                elif batas_hasil == "Top 50":
                    relevan = relevan[:50]

                df_export = pd.DataFrame([
                    {
                        "Peringkat": i + 1,
                        "Nama Dokumen": r["dokumen"],
                        "Panjang Kata Dasar": r["panjang"],
                        "Skor BM25": r["skor"],
                        "Status": korpus_detail[r["dokumen"]].get("status", "ok"),
                    }
                    for i, r in enumerate(hasil_filter)
                ])

                c_info, c_csv, c_docx = st.columns([3.2, 1.2, 1.4], vertical_alignment="center")
                with c_info:
                    chips = "".join(f'<span class="word-chip">{html.escape(t)}</span>' for t in q_tokens)
                    info_tampil = (
                        f"Menampilkan <b>{len(relevan)}</b> dari {total_relevan_asli} relevan"
                        if len(relevan) < total_relevan_asli
                        else f"<b>{total_relevan_asli}</b> hasil relevan"
                    )
                    st.markdown(
                        f"<span style='color:#94a3b8; font-size:0.86rem;'>"
                        f"{info_tampil} &nbsp;·&nbsp; {chips}</span>",
                        unsafe_allow_html=True,
                    )
                with c_csv:
                    st.download_button(
                        "Export CSV",
                        data=df_export.to_csv(index=False).encode("utf-8"),
                        file_name="hasil_bm25.csv",
                        mime="text/csv",
                        use_container_width=True,
                    )
                with c_docx:
                    docx_bytes = buat_laporan_docx(
                        query_asli=q_strip,
                        q_tokens=q_tokens,
                        relevan=relevan,
                        korpus_detail=korpus_detail,
                        nama_folder=nama_folder_singkat,
                        total_dok_aktif=len(daftar_file),
                        k1=k1,
                        b=b,
                        avgdl_val=avgdl_val,
                        durasi=durasi,
                    )
                    st.download_button(
                        "Export Word",
                        data=docx_bytes,
                        file_name=f"laporan_bm25_{re.sub(r'[^a-zA-Z0-9]+', '_', q_strip)[:25]}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                    )

                if relevan:
                    skor_max = relevan[0]["skor"]
                    skor_min = relevan[-1]["skor"]
                    st.markdown(
                        f"<div class='summary-line'>"
                        f"Waktu cari: <b>{durasi:.3f} dtk</b> &nbsp;·&nbsp; "
                        f"Skor tertinggi: <b>{skor_max:.2f}</b> &nbsp;·&nbsp; "
                        f"Terendah: <b>{skor_min:.2f}</b> &nbsp;·&nbsp; "
                        f"<code>k1={k1}</code>, <code>b={b}</code>"
                        f"</div>",
                        unsafe_allow_html=True,
                    )

                if not relevan:
                    st.info("Tidak ada dokumen yang cocok dengan kata kunci dan filter saat ini.")
                else:
                    mode_tampil = st.radio(
                        "Mode tampilan",
                        ["Kartu (Detail)", "Tabel (Ringkas)"],
                        horizontal=True,
                        label_visibility="collapsed",
                        key="mode_tampil_hasil",
                    )

                    if mode_tampil == "Tabel (Ringkas)":
                        df_ringkas = pd.DataFrame([
                            {
                                "No": i + 1,
                                "Perubahan": diff_ranks.get(r["dokumen"], ("", ""))[0],
                                "Nama Dokumen": r["dokumen"],
                                "Kata Cocok": ", ".join(f"{k} ({v['tf']}×)" for k, v in r["detail"].items() if v["tf"] > 0),
                                "Kata Dasar": r["panjang"],
                                "BM25": round(r["skor"], 4),
                            }
                            for i, r in enumerate(relevan)
                        ])
                        st.dataframe(
                            df_ringkas,
                            use_container_width=True,
                            hide_index=True,
                            height=460,
                            column_config={
                                "BM25": st.column_config.ProgressColumn(
                                    "Skor BM25",
                                    format="%.4f",
                                    min_value=0.0,
                                    max_value=float(relevan[0]["skor"]) if relevan else 1.0,
                                )
                            },
                        )
                    else:
                        total_hal = max(1, (len(relevan) + per_halaman - 1) // per_halaman)

                        if st.session_state.get("last_query_hal") != q_strip:
                            st.session_state.hal_hasil = 1
                            st.session_state.last_query_hal = q_strip
                        if st.session_state.hal_hasil > total_hal:
                            st.session_state.hal_hasil = total_hal

                        mulai = (st.session_state.hal_hasil - 1) * per_halaman
                        akhir = mulai + per_halaman
                        potongan_hasil = relevan[mulai:akhir]
                        skor_tertinggi = relevan[0]["skor"]

                        for i, row in enumerate(potongan_hasil, start=mulai + 1):
                            teks_dok = korpus_detail[row["dokumen"]]["teks_asli"]
                            snippet_html = buat_snippet(teks_dok, q_strip, q_tokens)
                            persen = round((row["skor"] / skor_tertinggi) * 100) if skor_tertinggi > 0 else 0
                            kata_cocok = " · ".join(f"{k} ({v['tf']}×)" for k, v in row["detail"].items() if v["tf"] > 0)
                            badge_delta = ""
                            if row["dokumen"] in diff_ranks:
                                lbl_d, cls_d = diff_ranks[row["dokumen"]]
                                badge_delta = f"<span class='{cls_d}'>{lbl_d}</span>"

                            with st.container(border=True):
                                h1, h2 = st.columns([4.1, 1.7], vertical_alignment="center")
                                with h1:
                                    st.markdown(
                                        f"<p class='doc-title'>{i}. {html.escape(row['dokumen'])}{badge_delta}</p>"
                                        f"<div class='doc-meta'>Cocok: <b style='color:#e2e8f0;'>{kata_cocok}</b> "
                                        f"&nbsp;·&nbsp; {row['panjang']:,} kata dasar</div>",
                                        unsafe_allow_html=True,
                                    )
                                with h2:
                                    st.markdown(
                                        f"<div style='text-align:right;'><span class='score-pill'>{persen}% · BM25 {row['skor']:.2f}</span></div>",
                                        unsafe_allow_html=True,
                                    )

                                st.markdown(
                                    f"<div class='bar-bg'><div class='bar-fill' style='width:{persen}%;'></div></div>",
                                    unsafe_allow_html=True,
                                )
                                st.markdown(f"<div class='doc-snippet'>{snippet_html}</div>", unsafe_allow_html=True)

                                a1, a2 = st.columns([4.6, 1.2], vertical_alignment="center")
                                with a1:
                                    st.caption("")
                                with a2:
                                    if st.button("Buka File", key=f"open_{i}_{row['dokumen']}", use_container_width=True):
                                        buka_file_lokal(os.path.join(FOLDER_DOKUMEN, row["dokumen"]))

                                with st.expander("Rincian skor BM25 & Preview teks"):
                                    sub_r1, sub_r2 = st.tabs(["Rincian BM25", "Preview Isi Dokumen"])
                                    with sub_r1:
                                        st.caption(
                                            f"Rumus: `IDF × (TF × (k1+1)) / (TF + k1 × (1 - b + b × |D|/avgdl))`  |  "
                                            f"`k1={k1}`, `b={b}`, `|D|={row['panjang']}`, `avgdl={avgdl_val:.2f}`"
                                        )
                                        df_det = pd.DataFrame([
                                            {"Kata Dasar": k, "TF": v["tf"], "IDF": v["idf"], "Skor": v["skor"]}
                                            for k, v in row["detail"].items()
                                        ])
                                        st.dataframe(df_det, use_container_width=True, hide_index=True)
                                    with sub_r2:
                                        st.text_area(
                                            "Isi dokumen",
                                            value=teks_dok[:4000] + ("\n\n...(dipotong untuk preview)" if len(teks_dok) > 4000 else ""),
                                            height=220,
                                            label_visibility="collapsed",
                                            key=f"prev_{i}_{row['dokumen']}",
                                        )

                        if total_hal > 1:
                            p1, p2, p3 = st.columns([1.3, 1.8, 1.3], vertical_alignment="center")
                            with p1:
                                if st.button("← Sebelumnya", disabled=st.session_state.hal_hasil <= 1, use_container_width=True):
                                    st.session_state.hal_hasil -= 1
                                    st.rerun()
                            with p2:
                                pilih_hal = st.selectbox(
                                    "Loncat halaman",
                                    list(range(1, total_hal + 1)),
                                    index=st.session_state.hal_hasil - 1,
                                    format_func=lambda x: f"Halaman {x} / {total_hal}",
                                    label_visibility="collapsed",
                                    key=f"select_hal_hasil_{st.session_state.hal_hasil}",
                                )
                                if pilih_hal != st.session_state.hal_hasil:
                                    st.session_state.hal_hasil = pilih_hal
                                    st.rerun()
                            with p3:
                                if st.button("Berikutnya →", disabled=st.session_state.hal_hasil >= total_hal, use_container_width=True):
                                    st.session_state.hal_hasil += 1
                                    st.rerun()

                if tidak_relevan:
                    with st.expander(f"{len(tidak_relevan)} dokumen lainnya (skor 0)"):
                        for r in tidak_relevan[:100]:
                            st_dok = korpus_detail[r["dokumen"]].get("status", "ok")
                            if st_dok == "error":
                                ket = f" — gagal dibaca ({korpus_detail[r['dokumen']].get('error', '')})"
                            elif r["panjang"] == 0:
                                ket = " — teks kosong (kemungkinan scan)"
                            else:
                                ket = ""
                            st.caption(f"• {r['dokumen']}{ket}")
                        if len(tidak_relevan) > 100:
                            st.caption(f"• ... dan {len(tidak_relevan) - 100} dokumen lainnya")

with tab_dok:
    if not FOLDER_DOKUMEN:
        st.info("Pilih folder sumber terlebih dahulu pada kotak di atas.")
    elif not daftar_file:
        st.info("Belum ada dokumen aktif di folder ini.")
    else:
        opsi_inspeksi = ["[Semua Dokumen (Korpus)]"] + daftar_file
        dok_pilihan = st.selectbox("Pilih dokumen atau statistik korpus:", opsi_inspeksi, key="select_dok_inspeksi")

        if dok_pilihan == "[Semua Dokumen (Korpus)]":
            n_dok = len(daftar_file)
            total_kata = sum(len(t) for t in korpus_tokens.values())
            avgdl_korpus = total_kata / max(1, n_dok)
            tf_global = Counter()
            df_global = Counter()
            for toks in korpus_tokens.values():
                tf_global.update(toks)
                df_global.update(set(toks))

            m1, m2, m3, m4 = st.columns(4)
            with m1:
                with st.container(border=True):
                    st.metric("Dokumen Aktif", f"{n_dok:,}")
            with m2:
                with st.container(border=True):
                    st.metric("Total Kata Dasar", f"{total_kata:,}")
            with m3:
                with st.container(border=True):
                    st.metric("Rata-rata (avgdl)", f"{avgdl_korpus:.1f}")
            with m4:
                with st.container(border=True):
                    st.metric("Kosakata Unik", f"{len(tf_global):,}")

            baris_global = []
            for kata, tf_val in tf_global.most_common(50):
                df_val = df_global[kata]
                idf_val = math.log((n_dok - df_val + 0.5) / (df_val + 0.5) + 1.0)
                baris_global.append({
                    "Kata Dasar": kata,
                    "Total TF": tf_val,
                    "Muncul di (DF)": df_val,
                    "IDF": round(idf_val, 4),
                })

            df_korpus_top = pd.DataFrame(baris_global)
            st.caption("Top 50 kata dasar paling sering muncul di seluruh korpus aktif:")
            if not df_korpus_top.empty:
                st.dataframe(
                    df_korpus_top,
                    use_container_width=True,
                    hide_index=True,
                    height=380,
                    column_config={
                        "Total TF": st.column_config.ProgressColumn(
                            "Total TF",
                            format="%d",
                            min_value=0,
                            max_value=int(df_korpus_top["Total TF"].max()),
                        )
                    },
                )
        else:
            data = korpus_detail[dok_pilihan]

            m1, m2, m3, m4 = st.columns(4)
            with m1:
                with st.container(border=True):
                    st.metric("Kata Awal", f"{len(data['tokenizing']):,}")
            with m2:
                with st.container(border=True):
                    st.metric("Filtering", f"{len(data['filtering']):,}")
            with m3:
                with st.container(border=True):
                    st.metric("Kata Dasar", f"{len(data['stemming']):,}")
            with m4:
                with st.container(border=True):
                    st.metric("Kata Unik", f"{len(set(data['stemming'])):,}")

            if data.get("status") == "error":
                st.error(f"File tidak terbaca karena error: {data.get('error', 'tidak diketahui')}")
            elif len(data["tokenizing"]) == 0:
                st.warning("Teks dokumen kosong (kemungkinan berupa PDF hasil scan gambar atau tidak memiliki teks).")
            else:
                st.write("")
                sub1, sub2, sub3, sub4 = st.tabs([
                    "Case Folding",
                    "Token & Filtering",
                    "Stemming",
                    "Frekuensi Kata",
                ])

                with sub1:
                    ca, cb = st.columns(2)
                    with ca:
                        st.caption("Teks Asli (600 karakter pertama)")
                        st.code(data["teks_asli"][:600], language=None)
                    with cb:
                        st.caption("Setelah Case Folding (huruf kecil)")
                        st.code(data["case_folding"][:600], language=None)

                with sub2:
                    st.caption("Tokenizing (50 token pertama):")
                    tok_chips = "".join(f'<span class="word-chip">{html.escape(t)}</span>' for t in data["tokenizing"][:50])
                    st.markdown(f"<div style='margin-bottom:1.1rem;'>{tok_chips}</div>", unsafe_allow_html=True)

                    st.caption("Filtering / Stopword Removal (50 token pertama):")
                    fil_chips = "".join(f'<span class="word-chip">{html.escape(t)}</span>' for t in data["filtering"][:50])
                    st.markdown(f"<div>{fil_chips}</div>", unsafe_allow_html=True)

                with sub3:
                    if data["perubahan_stem"]:
                        cs1, cs2 = st.columns([3.8, 1.4], vertical_alignment="center")
                        with cs1:
                            cari_stem = st.text_input(
                                "Filter",
                                placeholder="Cari kata asli atau kata dasar...",
                                label_visibility="collapsed",
                                key="filter_stem_tab2",
                            )
                        items = sorted(data["perubahan_stem"].items())
                        if cari_stem.strip():
                            q_s = cari_stem.lower()
                            items = [(k, v) for k, v in items if q_s in k or q_s in v]
                        df_stem = pd.DataFrame([{"Kata Asli": k, "Kata Dasar": v} for k, v in items])
                        with cs2:
                            st.download_button(
                                "Export CSV",
                                data=df_stem.to_csv(index=False).encode("utf-8"),
                                file_name=f"stemming_{os.path.basename(dok_pilihan)}.csv",
                                mime="text/csv",
                                use_container_width=True,
                            )
                        st.caption(f"Menampilkan **{len(df_stem)}** kata yang berubah setelah stemming Arifin-Setiono.")
                        st.dataframe(df_stem, use_container_width=True, hide_index=True, height=340)
                    else:
                        st.info("Tidak ada kata yang berubah setelah stemming.")

                with sub4:
                    freq_kata = Counter(data["stemming"])
                    df_freq = pd.DataFrame([{"Kata Dasar": k, "Jumlah": v} for k, v in freq_kata.most_common()])
                    maks_freq = int(df_freq["Jumlah"].max()) if not df_freq.empty else 1

                    cf1, cf2 = st.columns([3.8, 1.4], vertical_alignment="center")
                    with cf1:
                        st.caption(f"Total **{len(df_freq)}** kata dasar unik")
                    with cf2:
                        st.download_button(
                            "Export CSV",
                            data=df_freq.to_csv(index=False).encode("utf-8"),
                            file_name=f"frekuensi_{os.path.basename(dok_pilihan)}.csv",
                            mime="text/csv",
                            use_container_width=True,
                        )
                    st.dataframe(
                        df_freq,
                        use_container_width=True,
                        hide_index=True,
                        height=350,
                        column_config={
                            "Jumlah": st.column_config.ProgressColumn(
                                "Frekuensi",
                                format="%d",
                                min_value=0,
                                max_value=maks_freq,
                            )
                        },
                    )

with tab_folder:
    with st.container(border=True):
        cp1, cp2 = st.columns([4.2, 1.3], vertical_alignment="center")
        with cp1:
            input_folder = st.text_input(
                "Path Folder",
                value=st.session_state.folder_aktif,
                placeholder="Klik 'Pilih Folder' atau paste path folder...",
                label_visibility="collapsed",
                key=f"input_folder_utama_{st.session_state.folder_ver}",
            )
            if input_folder != st.session_state.folder_aktif:
                st.session_state.folder_aktif = input_folder.strip()
                st.session_state.cache_data_korpus = None
                st.session_state.folder_ver += 1
                st.rerun()
        with cp2:
            if st.button("Pilih Folder", use_container_width=True, key="btn_pilih_folder"):
                folder_baru = pilih_folder_windows()
                if folder_baru:
                    st.session_state.folder_aktif = os.path.abspath(folder_baru)
                    st.session_state.cache_data_korpus = None
                    st.session_state.folder_ver += 1
                    st.rerun()

        c_chk, c_del_cache = st.columns([3.8, 1.6], vertical_alignment="center")
        with c_chk:
            pakai_cache = st.checkbox(
                f"Simpan cache indeks di folder (`{NAMA_CACHE_LOKAL}`) agar pemuatan berikutnya instan",
                value=st.session_state.gunakan_cache_lokal,
                key="chk_cache_lokal",
            )
            st.session_state.gunakan_cache_lokal = pakai_cache
        with c_del_cache:
            if FOLDER_DOKUMEN and os.path.exists(os.path.join(FOLDER_DOKUMEN, NAMA_CACHE_LOKAL)):
                if st.button("Hapus Cache", use_container_width=True):
                    try:
                        os.remove(os.path.join(FOLDER_DOKUMEN, NAMA_CACHE_LOKAL))
                    except Exception:
                        pass
                    st.session_state.cache_data_korpus = None
                    st.rerun()

    if not FOLDER_DOKUMEN:
        st.info("Pilih folder sumber dokumen terlebih dahulu untuk mulai mengelola file.")
    elif not os.path.exists(FOLDER_DOKUMEN):
        st.error(f"Folder tidak ditemukan: `{FOLDER_DOKUMEN}`")
    else:
        with st.expander("Upload file baru ke folder ini", expanded=False):
            uploaded_files = st.file_uploader(
                "Pilih atau tarik file (.pdf, .docx, .doc, .txt)",
                type=None,
                accept_multiple_files=True,
                key=f"uploader_dokumen_{st.session_state.uploader_key}",
            )
            if uploaded_files:
                if st.button(f"Simpan & proses {len(uploaded_files)} file", type="primary", use_container_width=True):
                    os.makedirs(st.session_state.folder_aktif, exist_ok=True)
                    disimpan, ditolak, gagal = [], [], []
                    total_up = len(uploaded_files)
                    up_status = st.empty()
                    up_bar = st.progress(0)

                    for i, uf in enumerate(uploaded_files, start=1):
                        up_status.info(f"Menyimpan ({i}/{total_up}): `{uf.name}`")
                        up_bar.progress(i / total_up)
                        if not uf.name.lower().endswith(EKSTENSI_VALID):
                            ditolak.append(uf.name)
                            continue
                        try:
                            simpan_ke = os.path.join(st.session_state.folder_aktif, uf.name)
                            with open(simpan_ke, "wb") as f:
                                f.write(uf.getbuffer())
                            disimpan.append(uf.name)
                        except Exception as e:
                            gagal.append((uf.name, str(e)))

                    up_status.empty()
                    up_bar.empty()
                    st.session_state.cache_data_korpus = None
                    st.session_state.uploader_key += 1
                    st.session_state.laporan_upload = {
                        "folder": st.session_state.folder_aktif,
                        "disimpan": disimpan,
                        "ditolak": ditolak,
                        "gagal": gagal,
                    }
                    st.rerun()

        if not daftar_file_mentah:
            st.warning("Belum ada file .pdf, .doc, .docx, atau .txt di folder ini.")
        else:
            terbaca = sum(1 for f in daftar_file if korpus_detail[f].get("status") == "ok")
            kosong = sum(1 for f in daftar_file if korpus_detail[f].get("status") == "kosong")
            error_cnt = sum(1 for f in daftar_file if korpus_detail[f].get("status") == "error")

            st1, st2, st3 = st.columns(3)
            with st1:
                with st.container(border=True):
                    st.metric("Aktif", f"{len(daftar_file)} / {len(daftar_file_mentah)}")
            with st2:
                with st.container(border=True):
                    st.metric("Disembunyikan", len(st.session_state.dok_dikecualikan))
            with st3:
                with st.container(border=True):
                    st.metric("OK / Kosong / Error", f"{terbaca} / {kosong} / {error_cnt}")

            fc1, fc2, fc3 = st.columns([2.4, 1.4, 1.4], vertical_alignment="center")
            with fc1:
                cari_dok_tab3 = st.text_input(
                    "Cari file",
                    placeholder="Cari nama file...",
                    label_visibility="collapsed",
                    key="cari_dok_tab3",
                )
            with fc2:
                filter_status = st.selectbox(
                    "Status",
                    ["Semua status", "OK", "Kosong", "Error", "Disembunyikan"],
                    label_visibility="collapsed",
                    key="filter_status_tab3",
                )
            with fc3:
                if st.button("Buang Kosong/Error", use_container_width=True):
                    for f in daftar_file_mentah:
                        if korpus_detail[f].get("status") in ("kosong", "error"):
                            st.session_state.dok_dikecualikan.add(f)
                    st.rerun()

            baris_tabel = []
            q_f = cari_dok_tab3.strip().lower()
            for f in daftar_file_mentah:
                st_raw = korpus_detail[f].get("status", "ok")
                is_aktif = f not in st.session_state.dok_dikecualikan

                if q_f and q_f not in f.lower():
                    continue
                if filter_status == "OK" and st_raw != "ok":
                    continue
                if filter_status == "Kosong" and st_raw != "kosong":
                    continue
                if filter_status == "Error" and st_raw != "error":
                    continue
                if filter_status == "Disembunyikan" and is_aktif:
                    continue

                path_f = os.path.join(FOLDER_DOKUMEN, f)
                ukuran_kb = os.path.getsize(path_f) / 1024 if os.path.exists(path_f) else 0
                baris_tabel.append({
                    "Aktif": is_aktif,
                    "Nama File": f,
                    "Status": st_raw.upper(),
                    "Ext": os.path.splitext(f)[1].lower(),
                    "Kata": len(korpus_detail[f]["stemming"]),
                    "KB": round(ukuran_kb, 1),
                })

            if not baris_tabel:
                st.caption("Tidak ada file yang cocok dengan filter.")
            else:
                df_kelola = pd.DataFrame(baris_tabel)
                edited_df = st.data_editor(
                    df_kelola,
                    use_container_width=True,
                    hide_index=True,
                    height=360,
                    disabled=["Nama File", "Status", "Ext", "Kata", "KB"],
                    column_config={
                        "Aktif": st.column_config.CheckboxColumn("Aktif", width="small"),
                        "Kata": st.column_config.NumberColumn("Kata Dasar", format="%d"),
                        "KB": st.column_config.NumberColumn("Ukuran (KB)", format="%.1f"),
                    },
                    key=f"editor_kelola_{filter_status}_{q_f}",
                )

                ab1, ab2 = st.columns([1.6, 1.4])
                with ab1:
                    if st.button("Terapkan Centang", type="primary", use_container_width=True):
                        for _, row_ed in edited_df.iterrows():
                            nama_f = row_ed["Nama File"]
                            if row_ed["Aktif"]:
                                st.session_state.dok_dikecualikan.discard(nama_f)
                            else:
                                st.session_state.dok_dikecualikan.add(nama_f)
                        st.rerun()
                with ab2:
                    if st.button(
                        f"Pulihkan Semua ({len(st.session_state.dok_dikecualikan)})",
                        disabled=len(st.session_state.dok_dikecualikan) == 0,
                        use_container_width=True,
                    ):
                        st.session_state.dok_dikecualikan = set()
                        st.rerun()

            with st.expander("Salin dokumen aktif ke Folder Output Baru", expanded=False):
                folder_out = st.text_input(
                    "Path Folder Output Baru:",
                    value=os.path.join(os.path.dirname(FOLDER_DOKUMEN), f"{nama_folder_singkat}_bersih"),
                    key="input_folder_output",
                )
                if st.button(
                    f"Salin {len(daftar_file)} dokumen aktif",
                    type="primary",
                    disabled=len(daftar_file) == 0,
                    use_container_width=True,
                ):
                    os.makedirs(folder_out, exist_ok=True)
                    berhasil, gagal_salin = 0, 0
                    salin_bar = st.progress(0)
                    total_salin = len(daftar_file)
                    for i, rel_path in enumerate(daftar_file, start=1):
                        src = os.path.join(FOLDER_DOKUMEN, rel_path)
                        dst = os.path.join(folder_out, os.path.basename(rel_path))
                        try:
                            shutil.copy2(src, dst)
                            berhasil += 1
                        except Exception:
                            gagal_salin += 1
                        salin_bar.progress(i / total_salin)
                    salin_bar.empty()
                    if gagal_salin == 0:
                        st.success(f"{berhasil} dokumen disalin ke `{folder_out}`.")
                    else:
                        st.warning(f"{berhasil} disalin, {gagal_salin} gagal ke `{folder_out}`.")

            with st.expander("Info lainnya (Struktur Folder & File Diabaikan)", expanded=False):
                if file_diabaikan:
                    st.caption(f"**{len(file_diabaikan)} file diabaikan** (ekstensi tidak didukung):")
                    st.code("\n".join(file_diabaikan[:50]), language=None)
                st.caption("**Struktur Folder:**")
                st.code(buat_tree_folder(FOLDER_DOKUMEN), language=None)

with tab_kamus:
    sub_sw, sub_kd = st.tabs(["Stopwords (stopwords.txt)", "Kata Dasar (kata_dasar.txt)"])
    with sub_sw:
        render_editor_kamus("Stopwords", PATH_STOPWORD, "sw")
    with sub_kd:
        render_editor_kamus("Kata Dasar", PATH_KATA_DASAR, "kd")