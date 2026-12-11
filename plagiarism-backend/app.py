"""
app.py
Flask backend untuk deteksi plagiarisme.
- Baca dokumen aktif (.docx atau teks langsung)
- Skip: daftar isi, daftar tabel, daftar gambar, daftar pustaka
- Hitung total % keseluruhan plagiarisme dari semua dokumen
- Return JSON untuk UI

Instalasi:
  pip install flask scikit-learn pymupdf python-docx numpy

Cara pakai:
  cd plagiarism-backend
  venv\Scripts\activate
  python app.py
"""

import os, re, pickle, math
import numpy as np
from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS

try:
    from docx import Document as DocxDocument
except ImportError:
    print("[WARN] python-docx tidak tersedia, upload .docx tidak akan berfungsi")
    DocxDocument = None

try:
    import fitz
except ImportError:
    fitz = None

INDEX_FILE = "index.pkl"
STATIC_DIR = "static"

app = Flask(__name__, static_folder=STATIC_DIR)
CORS(app)

# ── Muat index saat startup ──────────────────────────────────
INDEX = None

def load_index():
    global INDEX
    if not os.path.exists(INDEX_FILE):
        print(f"[WARN] {INDEX_FILE} tidak ditemukan. Jalankan indexer.py dulu.")
        return
    with open(INDEX_FILE, "rb") as f:
        INDEX = pickle.load(f)
    print(f"[OK] Index dimuat: {INDEX['doc_count']} dokumen")

# ── Pola halaman yang di-skip ────────────────────────────────
SKIP_HEADING_PATTERNS = [
    r"^\s*daftar\s+isi\s*$",
    r"^\s*daftar\s+tabel\s*$",
    r"^\s*daftar\s+gambar\s*$",
    r"^\s*daftar\s+lampiran\s*$",
    r"^\s*daftar\s+pustaka\s*$",
    r"^\s*references?\s*$",
    r"^\s*bibliography\s*$",
    r"^\s*kata\s+pengantar\s*$",
    r"^\s*ucapan\s+terima\s+kasih\s*$",
    r"^\s*lembar\s+(pengesahan|persetujuan)\s*$",
]

BIBLIO_START = [
    r"^\s*daftar\s+pustaka",
    r"^\s*references?\s*$",
    r"^\s*bibliography\s*$",
]

def is_daftar_isi_content(text):
    lines = [l for l in text.strip().splitlines() if l.strip()]
    if not lines:
        return False
    dotted = sum(1 for l in lines if re.search(r'\.{3,}\s*\d+\s*$', l))
    return dotted / len(lines) > 0.35

def clean_text(raw: str) -> str:
    """
    Bersihkan teks dari bagian yang tidak relevan:
    daftar isi, daftar tabel/gambar, daftar pustaka.
    Proses per-section berdasarkan heading.
    """
    lines       = raw.splitlines()
    result      = []
    skip_section = False
    biblio_found = False

    i = 0
    while i < len(lines):
        line       = lines[i]
        line_lower = line.strip().lower()

        # Cek apakah heading ini adalah daftar pustaka → skip sampai akhir
        if any(re.search(p, line_lower) for p in BIBLIO_START):
            biblio_found = True

        if biblio_found:
            i += 1
            continue

        # Cek heading daftar yang harus di-skip (skip section berikutnya)
        if any(re.search(p, line_lower) for p in SKIP_HEADING_PATTERNS):
            skip_section = True
            i += 1
            continue

        # Deteksi akhir section yang di-skip: ketemu heading Bab
        if skip_section:
            if re.search(r"^\s*(bab\s+(i|ii|iii|iv|v|vi|vii|\d+)|pendahuluan|tinjauan|metodologi|hasil|kesimpulan)", line_lower):
                skip_section = False
            else:
                i += 1
                continue

        # Cek apakah blok teks ini adalah konten daftar isi
        if i + 3 < len(lines):
            block = "\n".join(lines[i:i+8])
            if is_daftar_isi_content(block):
                # Skip sampai baris berikutnya yang tidak berpola daftar isi
                while i < len(lines) and is_daftar_isi_content("\n".join(lines[i:i+4])):
                    i += 1
                continue

        result.append(line)
        i += 1

    return "\n".join(result)


def extract_from_docx(file_obj) -> str:
    if DocxDocument is None:
        return ""
    doc  = DocxDocument(file_obj)
    raw  = "\n".join(p.text for p in doc.paragraphs)
    return clean_text(raw)


def extract_from_pdf_bytes(pdf_bytes: bytes) -> str:
    if fitz is None:
        return ""
    doc   = fitz.open(stream=pdf_bytes, filetype="pdf")
    parts = []
    for page in doc:
        t = page.get_text("text")
        if t.strip():
            parts.append(t.strip())
    doc.close()
    return clean_text("\n\n".join(parts))


# ── Logika deteksi ───────────────────────────────────────────
THRESHOLD_PLAGIAT = 0.30   # ≥30% cosine similarity = terindikasi plagiat
THRESHOLD_DISPLAY = 0.15   # ≥15% tampil di list hasil

def detect(query_text: str) -> dict:
    """
    Deteksi plagiarisme.
    Returns dict:
      - total_docs     : jumlah dokumen di index
      - plagiat_count  : jumlah dokumen yang melewati threshold
      - plagiat_pct    : persentase (plagiat_count / total_docs * 100)
      - matches        : list dokumen yang mirip (threshold display)
      - query_length   : panjang teks query
    """
    if INDEX is None:
        return {"error": "Index belum dimuat. Jalankan indexer.py dulu."}

    vectorizer  = INDEX["vectorizer"]
    tfidf_norm  = INDEX["tfidf_norm"]
    titles      = INDEX["titles"]
    total_docs  = INDEX["doc_count"]

    # Vectorize query
    from sklearn.preprocessing import normalize
    q_vec  = vectorizer.transform([query_text])
    q_norm = normalize(q_vec, norm="l2")

    # Hitung cosine similarity ke semua dokumen
    scores = (tfidf_norm @ q_norm.T).toarray().flatten()

    # Hitung total % plagiarisme:
    # = jumlah dokumen dengan similarity >= THRESHOLD_PLAGIAT / total_docs * 100
    plagiat_mask  = scores >= THRESHOLD_PLAGIAT
    plagiat_count = int(plagiat_mask.sum())
    plagiat_pct   = round(plagiat_count / total_docs * 100, 2) if total_docs > 0 else 0.0

    # Ambil semua dokumen di atas threshold display, urutkan dari tertinggi
    display_idx = np.where(scores >= THRESHOLD_DISPLAY)[0]
    display_idx = display_idx[np.argsort(scores[display_idx])[::-1]]

    matches = []
    for idx in display_idx[:50]:   # tampilkan maksimal 50
        matches.append({
            "rank":       int(np.where(np.argsort(scores)[::-1] == idx)[0][0]) + 1,
            "title":      titles[idx],
            "similarity": round(float(scores[idx]) * 100, 2),
            "is_plagiat": bool(scores[idx] >= THRESHOLD_PLAGIAT),
        })

    return {
        "total_docs":    total_docs,
        "plagiat_count": plagiat_count,
        "plagiat_pct":   plagiat_pct,
        "threshold_pct": round(THRESHOLD_PLAGIAT * 100),
        "matches":       matches,
        "query_length":  len(query_text),
    }


# ── Routes ───────────────────────────────────────────────────
@app.route("/")
def index_page():
    return send_from_directory(STATIC_DIR, "index.html")

@app.route("/api/status")
def status():
    if INDEX is None:
        return jsonify({"status": "no_index", "doc_count": 0})
    return jsonify({"status": "ok", "doc_count": INDEX["doc_count"]})

@app.route("/api/detect", methods=["POST"])
def detect_endpoint():
    text = ""

    if "file" in request.files:
        f    = request.files["file"]
        name = f.filename.lower()
        if name.endswith(".docx"):
            text = extract_from_docx(f)
        elif name.endswith(".pdf"):
            text = extract_from_pdf_bytes(f.read())
        elif name.endswith(".txt"):
            text = clean_text(f.read().decode("utf-8", errors="ignore"))
    elif request.is_json:
        data = request.get_json()
        text = clean_text(data.get("text", ""))
    else:
        text = clean_text(request.form.get("text", ""))

    if not text or len(text.strip()) < 100:
        return jsonify({"error": "Teks terlalu pendek atau tidak terbaca."}), 400

    result = detect(text)
    return jsonify(result)

@app.route("/api/index-info")
def index_info():
    if INDEX is None:
        return jsonify({"error": "Index belum ada"})
    return jsonify({
        "doc_count": INDEX["doc_count"],
        "titles_sample": INDEX["titles"][:5],
    })


if __name__ == "__main__":
    os.makedirs(STATIC_DIR, exist_ok=True)
    load_index()
    print("\n  Server berjalan di http://localhost:5000")
    print("  Buka browser dan akses URL di atas.\n")
    app.run(debug=False, host="0.0.0.0", port=5000)