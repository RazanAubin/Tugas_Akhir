"""
indexer.py
Jalankan sekali untuk mengindex semua dokumen referensi.
Setiap kali ada dokumen baru ditambahkan, jalankan lagi.
"""

import os
import pickle
import numpy as np
from docx import Document
from sklearn.feature_extraction.text import TfidfVectorizer

DOCUMENTS_DIR = "documents"
INDEX_FILE    = "data/index.pkl"

# ── Stopword bahasa Indonesia sederhana ──────────────────────
STOPWORDS_ID = set([
    "yang", "dan", "di", "ke", "dari", "ini", "itu", "dengan",
    "untuk", "pada", "adalah", "dalam", "tidak", "juga", "akan",
    "karena", "oleh", "atau", "ada", "saya", "kita", "kami",
    "mereka", "dia", "ia", "bisa", "dapat", "telah", "sudah",
    "lebih", "satu", "jika", "maka", "namun", "tetapi", "sebagai",
    "bahwa", "hal", "nya", "tersebut", "secara", "antara", "setelah",
    "serta", "para", "pula", "agar", "seperti", "maupun", "menjadi",
    "sebuah", "bagi", "belum", "hanya", "masih", "sangat", "setiap",
])

def extract_text_from_docx(filepath):
    """Ekstrak semua teks dari file .docx"""
    try:
        doc = Document(filepath)
        paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        return " ".join(paragraphs)
    except Exception as e:
        print(f"  [SKIP] Gagal baca {filepath}: {e}")
        return ""

def remove_stopwords(text):
    """Hapus stopword bahasa Indonesia"""
    words = text.lower().split()
    filtered = [w for w in words if w not in STOPWORDS_ID and len(w) > 2]
    return " ".join(filtered)

def build_index():
    """Baca semua .docx, buat TF-IDF index, simpan ke file"""
    
    # Cari semua file .docx
    docx_files = []
    for root, dirs, files in os.walk(DOCUMENTS_DIR):
        for f in files:
            if f.endswith(".docx"):
                docx_files.append(os.path.join(root, f))

    if not docx_files:
        print(f"[ERROR] Tidak ada file .docx di folder '{DOCUMENTS_DIR}'!")
        print(f"        Taruh dokumen referensi di folder '{DOCUMENTS_DIR}/' lalu jalankan lagi.")
        return

    print(f"[INFO] Ditemukan {len(docx_files)} dokumen. Mulai indexing...")

    # Ekstrak teks dari semua dokumen
    documents = []
    filenames  = []
    for i, filepath in enumerate(docx_files):
        print(f"  [{i+1}/{len(docx_files)}] Membaca: {os.path.basename(filepath)}")
        text = extract_text_from_docx(filepath)
        if text.strip():
            cleaned = remove_stopwords(text)
            documents.append(cleaned)
            filenames.append(os.path.basename(filepath))

    if not documents:
        print("[ERROR] Semua dokumen kosong atau gagal dibaca.")
        return

    print(f"\n[INFO] Berhasil membaca {len(documents)} dokumen.")
    print("[INFO] Membangun TF-IDF matrix...")

    # Bangun TF-IDF vectorizer
    vectorizer = TfidfVectorizer(
        max_features=50000,   # maksimal 50k kata unik
        ngram_range=(1, 2),   # unigram + bigram
        min_df=1,             # kata minimal muncul di 1 dokumen
        sublinear_tf=True,    # log normalization
    )

    tfidf_matrix = vectorizer.fit_transform(documents)

    print(f"[INFO] Matrix shape: {tfidf_matrix.shape}")
    print(f"[INFO] Menyimpan index ke '{INDEX_FILE}'...")

    # Simpan index
    os.makedirs("data", exist_ok=True)
    with open(INDEX_FILE, "wb") as f:
        pickle.dump({
            "vectorizer": vectorizer,
            "tfidf_matrix": tfidf_matrix,
            "filenames": filenames,
            "total": len(documents),
        }, f)

    print(f"\n✅ Indexing selesai! {len(documents)} dokumen berhasil diindeks.")
    print(f"   Index disimpan di: {INDEX_FILE}")

if __name__ == "__main__":
    build_index()