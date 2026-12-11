import os
import time
import requests
import xml.etree.ElementTree as ET
from docx import Document

# ── Konfigurasi ──────────────────────────────────────────────
OUTPUT_DIR    = "documents"
TARGET_TOTAL  = 1000
BATCH_SIZE    = 100       # max 100 per request di arXiv
DELAY_SECONDS = 3         # arXiv minta jeda minimal 3 detik antar request

# Kategori & query arXiv
# cs = Computer Science, semua subdomain
QUERIES = [
    "plagiarism detection text similarity",
    "TF-IDF document similarity",
    "natural language processing text classification",
    "information retrieval search engine",
    "machine learning deep learning classification",
    "software engineering development",
    "database management system",
    "computer vision image recognition",
    "cybersecurity network intrusion detection",
    "web application framework",
    "data mining pattern recognition",
    "artificial intelligence education",
    "mobile application development android",
    "cloud computing distributed system",
    "text mining feature extraction",
    "sentiment analysis opinion mining",
    "recommendation system collaborative filtering",
    "graph neural network knowledge graph",
    "speech recognition audio processing",
    "bioinformatics genomics sequence",
]

ARXIV_NS = "http://www.w3.org/2005/Atom"

os.makedirs(OUTPUT_DIR, exist_ok=True)

# ── Helpers ──────────────────────────────────────────────────
def sanitize_filename(name):
    invalid = r'\/:*?"<>|'
    for ch in invalid:
        name = name.replace(ch, "_")
    return name[:100].strip()

def already_exists(title):
    filename = sanitize_filename(title) + ".docx"
    return os.path.exists(os.path.join(OUTPUT_DIR, filename))

def save_as_docx(title, abstract, authors, year, arxiv_id):
    doc = Document()
    doc.add_heading(title, level=1)

    if authors:
        doc.add_paragraph(f"Authors: {', '.join(authors[:5])}")
    if year:
        doc.add_paragraph(f"Year: {year}")
    if arxiv_id:
        doc.add_paragraph(f"arXiv ID: {arxiv_id}")

    doc.add_paragraph("")

    if abstract:
        doc.add_heading("Abstract", level=2)
        doc.add_paragraph(abstract)

    filename = sanitize_filename(title) + ".docx"
    filepath = os.path.join(OUTPUT_DIR, filename)
    doc.save(filepath)
    return filepath

def fetch_arxiv(query, start=0, max_results=100):
    """Ambil paper dari arXiv API"""
    url = "http://export.arxiv.org/api/query"
    params = {
        "search_query": f"all:{query}",
        "start": start,
        "max_results": max_results,
        "sortBy": "relevance",
        "sortOrder": "descending",
    }

    try:
        res = requests.get(url, params=params, timeout=30)
        if res.status_code != 200:
            print(f"  [ERROR] Status {res.status_code}")
            return []

        root = ET.fromstring(res.content)
        entries = root.findall(f"{{{ARXIV_NS}}}entry")
        papers = []

        for entry in entries:
            # Judul
            title_el = entry.find(f"{{{ARXIV_NS}}}title")
            title = title_el.text.strip().replace("\n", " ") if title_el is not None else ""

            # Abstract
            summary_el = entry.find(f"{{{ARXIV_NS}}}summary")
            abstract = summary_el.text.strip().replace("\n", " ") if summary_el is not None else ""

            # Authors
            author_els = entry.findall(f"{{{ARXIV_NS}}}author")
            authors = []
            for a in author_els:
                name_el = a.find(f"{{{ARXIV_NS}}}name")
                if name_el is not None:
                    authors.append(name_el.text.strip())

            # Tahun dari published date
            published_el = entry.find(f"{{{ARXIV_NS}}}published")
            year = ""
            if published_el is not None:
                year = published_el.text[:4]

            # arXiv ID
            id_el = entry.find(f"{{{ARXIV_NS}}}id")
            arxiv_id = id_el.text.strip() if id_el is not None else ""

            if title and abstract:
                papers.append({
                    "title": title,
                    "abstract": abstract,
                    "authors": authors,
                    "year": year,
                    "arxiv_id": arxiv_id,
                })

        return papers

    except Exception as e:
        print(f"  [ERROR] {e}")
        return []

# ── Main ─────────────────────────────────────────────────────
def main():
    print("=" * 60)
    print("  arXiv Paper Downloader")
    print(f"  Target : {TARGET_TOTAL} dokumen")
    print(f"  Output : {OUTPUT_DIR}/")
    print("=" * 60)

    total_saved = 0
    total_skip  = 0
    seen_titles = set()

    for query in QUERIES:
        if total_saved >= TARGET_TOTAL:
            break

        print(f"\n[QUERY] '{query}'")
        start = 0

        while total_saved < TARGET_TOTAL:
            print(f"  Mengambil batch offset={start}...")
            papers = fetch_arxiv(query, start=start, max_results=BATCH_SIZE)

            if not papers:
                print("  Tidak ada hasil, lanjut query berikutnya.")
                break

            for paper in papers:
                if total_saved >= TARGET_TOTAL:
                    break

                title    = paper["title"]
                abstract = paper["abstract"]

                # Skip duplikat
                title_key = title.lower()
                if title_key in seen_titles or already_exists(title):
                    total_skip += 1
                    continue

                seen_titles.add(title_key)

                try:
                    save_as_docx(
                        title    = title,
                        abstract = abstract,
                        authors  = paper["authors"],
                        year     = paper["year"],
                        arxiv_id = paper["arxiv_id"],
                    )
                    total_saved += 1
                    print(f"  [{total_saved}/{TARGET_TOTAL}] ✅ {title[:65]}...")
                except Exception as e:
                    print(f"  [SKIP] Gagal simpan: {e}")
                    total_skip += 1

            start += BATCH_SIZE

            # Jeda wajib sesuai arXiv policy
            print(f"  Jeda {DELAY_SECONDS} detik...")
            time.sleep(DELAY_SECONDS)

            if len(papers) < BATCH_SIZE:
                break

    print("\n" + "=" * 60)
    print(f"  ✅ Selesai! {total_saved} dokumen berhasil disimpan.")
    print(f"  ⏭️  {total_skip} dokumen dilewati (duplikat/kosong).")
    print(f"  📁 Lokasi: {os.path.abspath(OUTPUT_DIR)}")
    print("=" * 60)
    print("\nLangkah selanjutnya: python indexer.py")

if __name__ == "__main__":
    main()