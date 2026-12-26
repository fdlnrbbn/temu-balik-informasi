import os
import re

def load_kamus_txt(path_file):
    """Membaca file .txt (1 kata per baris) menjadi set"""
    if not os.path.exists(path_file):
        raise FileNotFoundError(f"File kamus tidak ditemukan: {path_file}")
    with open(path_file, 'r', encoding='utf-8', errors='ignore') as f:
        return {baris.strip().lower() for baris in f if baris.strip()}


class ArifinSetionoStemmer:
    """Implementasi sederhana algoritma stemming Arifin-Setiono berbasis kamus."""
    def __init__(self, kata_dasar_set):
        self.kata_dasar = kata_dasar_set
        self.cache = {}

    def _hapus_awalan(self, kata):
        kandidat = [kata]
        # Awalan orde 1 & 2 (me-, pe-, ber-, ter-, di-, ke-, se-)
        aturan_awalan = [
            ("meng", ["", "k"]),
            ("meny", ["s"]),
            ("men", ["", "t"]),
            ("mem", ["", "p"]),
            ("me", [""]),
            ("peng", ["", "k"]),
            ("peny", ["s"]),
            ("pen", ["", "t"]),
            ("pem", ["", "p"]),
            ("pe", [""]),
            ("ber", [""]),
            ("bel", ["l"]),
            ("be", [""]),
            ("per", [""]),
            ("ter", [""]),
            ("di", [""]),
            ("ke", [""]),
            ("se", [""]),
        ]
        for pref, ganti_list in aturan_awalan:
            if kata.startswith(pref) and len(kata) > len(pref) + 2:
                sisa = kata[len(pref):]
                for g in ganti_list:
                    kandidat.append(g + sisa)
        return kandidat

    def _hapus_akhiran(self, kata):
        kandidat = [kata]
        # Partikel & kata ganti milik
        for p in ("lah", "kah", "pun", "tah"):
            if kata.endswith(p) and len(kata) > len(p) + 2:
                kandidat.append(kata[:-len(p)])
        # Kata ganti milik
        for m in ("ku", "mu", "nya"):
            if kata.endswith(m) and len(kata) > len(m) + 2:
                kandidat.append(kata[:-len(m)])
        # Akhiran -kan, -an, -i
        dasar_list = list(kandidat)
        for k in dasar_list:
            for suf in ("kan", "an", "i"):
                if k.endswith(suf) and len(k) > len(suf) + 2:
                    kandidat.append(k[:-len(suf)])
        return list(dict.fromkeys(kandidat))

    def stem(self, kata):
        if kata in self.cache:
            return self.cache[kata]

        if kata in self.kata_dasar:
            self.cache[kata] = kata
            return kata

        # Coba kombinasi penghapusan awalan & akhiran (ciri khas Arifin-Setiono)
        kandidat_awalan = self._hapus_awalan(kata)
        for ka in kandidat_awalan:
            if ka in self.kata_dasar:
                self.cache[kata] = ka
                return ka
            for k_akhir in self._hapus_akhiran(ka):
                if k_akhir in self.kata_dasar:
                    self.cache[kata] = k_akhir
                    return k_akhir

        # Coba hapus akhiran saja
        for k_akhir in self._hapus_akhiran(kata):
            if k_akhir in self.kata_dasar:
                self.cache[kata] = k_akhir
                return k_akhir

        self.cache[kata] = kata
        return kata


class TextPreprocessor:
    def __init__(self, path_stopword, path_kata_dasar):
        self.stopwords = load_kamus_txt(path_stopword)
        self.kata_dasar = load_kamus_txt(path_kata_dasar)
        self.stemmer = ArifinSetionoStemmer(self.kata_dasar)

    def stem_kata(self, kata):
        return self.stemmer.stem(kata)

    def proses_teks(self, teks):
        """Versi ringkas untuk indexing cepat (mendukung alfanumerik seperti esp32)."""
        tokens = re.findall(r'\b(?=[a-z0-9]*[a-z])[a-z0-9]{2,}\b', teks.lower())
        return [self.stem_kata(k) for k in tokens if k not in self.stopwords]

    def proses_teks_detail(self, teks):
        """Versi lengkap untuk menampilkan setiap tahap preprocessing di UI."""
        case_folded = teks.lower()
        tokens = re.findall(r'\b(?=[a-z0-9]*[a-z])[a-z0-9]{2,}\b', case_folded)
        filtered = [k for k in tokens if k not in self.stopwords]

        hasil_stem = []
        perubahan_stem = {}  # {kata_asli: kata_dasar}
        for k in filtered:
            dasar = self.stem_kata(k)
            hasil_stem.append(dasar)
            if k != dasar and k not in perubahan_stem:
                perubahan_stem[k] = dasar

        return {
            "case_folding": case_folded,
            "tokenizing": tokens,
            "filtering": filtered,
            "stemming": hasil_stem,
            "perubahan_stem": perubahan_stem,
        }