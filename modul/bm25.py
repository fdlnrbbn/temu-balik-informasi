import math
from collections import Counter


class OkapiBM25:
    def __init__(self, korpus_dokumen, k1=1.2, b=0.75):
        """
        korpus_dokumen: dict {nama_file: [list_kata_dasar]}
        """
        self.k1 = k1
        self.b = b
        self.korpus = korpus_dokumen
        self.N = len(korpus_dokumen)
        self.doc_len = {nama: len(tokens) for nama, tokens in korpus_dokumen.items()}
        self.avgdl = sum(self.doc_len.values()) / self.N if self.N > 0 else 0.0
        self.tf_per_doc = {nama: Counter(tokens) for nama, tokens in korpus_dokumen.items()}

        # Hitung DF (document frequency) tiap term
        self.df = Counter()
        for tf in self.tf_per_doc.values():
            for kata in tf.keys():
                self.df[kata] += 1

    def idf(self, term):
        n_q = self.df.get(term, 0)
        return math.log(((self.N - n_q + 0.5) / (n_q + 0.5)) + 1.0)

    def hitung_skor(self, query_tokens):
        """
        Mengembalikan list hasil terurut dari skor tertinggi:
        [{"dokumen": nama, "skor": total, "panjang": |D|, "detail": {...}}, ...]
        """
        hasil = []
        # Gunakan token unik query atau semua token
        for nama, tf_doc in self.tf_per_doc.items():
            dl = self.doc_len[nama]
            norm_panjang = self.k1 * (1 - self.b + self.b * (dl / self.avgdl)) if self.avgdl > 0 else self.k1
            total_skor = 0.0
            detail_term = {}

            for q in query_tokens:
                freq = tf_doc.get(q, 0)
                nilai_idf = self.idf(q)
                if freq > 0:
                    skor_q = nilai_idf * ((freq * (self.k1 + 1)) / (freq + norm_panjang))
                else:
                    skor_q = 0.0
                total_skor += skor_q
                detail_term[q] = {
                    "tf": freq,
                    "idf": round(nilai_idf, 4),
                    "skor": round(skor_q, 4),
                }

            hasil.append({
                "dokumen": nama,
                "skor": round(total_skor, 4),
                "panjang": dl,
                "detail": detail_term,
            })

        hasil.sort(key=lambda x: x["skor"], reverse=True)
        return hasil