"""
main.py
Backend server untuk plagiarism detector + Static File Server untuk Add-in Word.
Jalankan dengan: uvicorn main:app --host 127.0.0.1 --port 8000
"""

import os
import sys
import pickle
from pathlib import Path
import numpy as np
import uvicorn
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse
from pydantic import BaseModel
from sklearn.metrics.pairwise import cosine_similarity
from sklearn.feature_extraction.text import TfidfVectorizer

# ──────────────────────────────────────────────────────────

# Lokasi indeks dibuat relatif terhadap folder aplikasi, bukan working directory.
# Ini menjaga agar indeks tetap ditemukan ketika EXE dijalankan dari Windows Startup.
BASE_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
INDEX_FILE = BASE_DIR / "data" / "index.pkl"

app = FastAPI(title="Document Similarity Checker API")

# CORS — izinkan add-in Word mengakses backend
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# ── 1. Mengaktifkan Server File Statis (HTML & JS Lokal) ──
# Ini akan me-mount direktori saat ini agar file seperti taskpane.js bisa diakses via /static/taskpane.js
app.mount("/static", StaticFiles(directory="."), name="static")

# Endpoint untuk memanggil tampilan halaman Add-in Word secara aman lewat protokol HTTP
@app.get("/taskpane")
async def get_taskpane():
    return FileResponse("taskpane.html")

# ── Load index saat server start ─────────────────────────────
index_data = None

def load_index():
    global index_data
    if not os.path.exists(INDEX_FILE):
        print(f"[WARN] Index belum ada. Jalankan indexer.py dulu!")
        return False
    with open(INDEX_FILE, "rb") as f:
        index_data = pickle.load(f)
    print(f"[INFO] Index loaded: {index_data['total']} dokumen siap.")
    return True

@app.on_event("startup")
async def startup_event():
    load_index()

# ── Stopword (sama dengan indexer) ───────────────────────────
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

def remove_stopwords(text):
    words = text.lower().split()
    filtered = [w for w in words if w not in STOPWORDS_ID and len(w) > 2]
    return " ".join(filtered)

# ── Models ───────────────────────────────────────────────────
class DetectRequest(BaseModel):
    text: str
    top_n: int = 0

class DetectResult(BaseModel):
    filename: str
    similarity: float
    verdict: str

# ── Endpoints ────────────────────────────────────────────────
@app.get("/")
def root():
    return {"status": "running", "message": "Plagiarism Detector API"}

@app.get("/status")
def status():
    if index_data is None:
        return {"ready": False, "total_documents": 0}
    return {"ready": True, "total_documents": index_data["total"]}

@app.post("/detect")
def detect(req: DetectRequest):
    if index_data is None:
        return {"error": "Index belum tersedia. Jalankan indexer.py dulu."}

    if not req.text.strip():
        return {"error": "Teks kosong."}

    cleaned_text = remove_stopwords(req.text)

    vectorizer   = index_data["vectorizer"]
    tfidf_matrix = index_data["tfidf_matrix"]
    filenames    = index_data["filenames"]

    input_vector = vectorizer.transform([cleaned_text])
    scores = cosine_similarity(input_vector, tfidf_matrix).flatten()

    # Urutkan SEMUA dokumen dari similarity tertinggi
    sorted_indices = np.argsort(scores)[::-1]

    # Jika top_n = 0, tampilkan semua. Jika > 0, batasi
    if req.top_n > 0:
        sorted_indices = sorted_indices[:req.top_n]

    results = []
    for idx in sorted_indices:
        score = float(scores[idx])

        if score >= 0.8:
            verdict = "Sangat Mirip — Perlu ditinjau lebih lanjut"
        elif score >= 0.5:
            verdict = "Cukup Mirip — Perlu diperiksa lebih lanjut"
        elif score >= 0.2:
            verdict = "Sedikit Mirip — Terdapat kemiripan terbatas"
        else:
            verdict = "Kemiripan Rendah — Tidak ditemukan kemiripan berarti"

        results.append({
            "filename": filenames[idx],
            "similarity": round(score * 100, 2),
            "verdict": verdict,
        })

    return {
        "total_compared": index_data["total"],
        "results": results,
    }

if __name__ == "__main__":
    # Menjalankan server saat EXE hasil PyInstaller dieksekusi.
    uvicorn.run(app, host="127.0.0.1", port=8000, log_level="info")
