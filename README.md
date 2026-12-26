# Sistem Temu Balik Dokumen (Arifin-Setiono & Okapi BM25)

Aplikasi web interaktif berbasis **Streamlit** untuk melakukan pencarian dan pemeringkatan dokumen multi-format (`.pdf`, `.docx`, `.doc`, `.txt`) menggunakan algoritma *stemming* bahasa Indonesia **Arifin-Setiono** dan metode **Okapi BM25**.

Dibuat untuk memenuhi Tugas Besar mata kuliah **Data Mining**, Program Studi Informatika, Institut Teknologi Nasional (Itenas) Bandung (2026).

## Anggota Kelompok
* **Fadlan Rabbani** (152023030)
* **Mahesa Ardhan Wijaya** (152024006)

## Fitur Utama
* **Pencarian & Ranking BM25:** Mengurutkan dokumen berdasarkan relevansi dengan parameter `k1` dan `b` yang dapat diatur langsung melalui menu **Opsi**.
* **Snippet Highlight & Preview:** Menampilkan cuplikan teks paling relevan beserta sorotan kata kunci, *progress bar* kecocokan relatif, rincian perhitungan skor BM25 (TF, IDF, `avgdl`), serta *preview* isi dokumen.
* **Inspeksi Dokumen:** Menampilkan hasil tiap tahap *preprocessing* (*Case Folding*, *Tokenizing*, *Filtering*, *Stemming* Arifin-Setiono) dan frekuensi kata dasar.
* **Kelola Folder & Upload:** Mendukung pemilihan folder lokal Windows, visualisasi struktur direktori (*tree*), *upload* multi-file, dan tombol buka file langsung.
* **Export CSV:** Hasil pencarian BM25, daftar perubahan *stemming*, dan frekuensi kata dapat diekspor ke format `.csv`.

## Struktur Folder
```text
proyek_tbi/
├── app.py                  # Antarmuka web utama (Streamlit)
├── modul/
│   ├── reader.py           # Ekstraksi teks (.pdf, .docx, .doc, .txt)
│   ├── preprocessing.py    # Case folding, tokenizing, filtering, Arifin-Setiono
│   └── bm25.py             # Perhitungan IDF, normalisasi panjang, & skor Okapi BM25
├── Kamus/
│   ├── kata_dasar.txt      # Kamus kata dasar Bahasa Indonesia
│   └── stopwords.txt       # Daftar kata umum (stopword)
├── Dokumen/                # Folder default sumber dokumen
├── requirements.txt        # Daftar library Python yang dibutuhkan
└── README.md
```

## Cara Menjalankan

1. **Install library yang dibutuhkan**
   ```bash
   pip install -r requirements.txt
   ```
   *(Catatan: `pywin32` diperlukan khusus di Windows untuk membaca file `.doc` lama melalui Microsoft Word.)*

2. **Jalankan aplikasi Streamlit**
   ```bash
   python -m streamlit run app.py
   ```

3. **Buka di browser**
   Aplikasi akan terbuka otomatis di `http://localhost:8501`.

## Catatan Penggunaan
* Pastikan folder `Kamus/` (`kata_dasar.txt` dan `stopwords.txt`) berada di dalam folder utama agar proses *filtering* dan *stemming* berjalan normal.
* Dokumen `.pdf` hasil *scan* gambar (tanpa lapisan teks) akan terbaca kosong (`0 kata dasar`).