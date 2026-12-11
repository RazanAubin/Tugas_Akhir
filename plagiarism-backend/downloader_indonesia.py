import os
import time
import requests
import xml.etree.ElementTree as ET
from docx import Document

# ── Konfigurasi ──────────────────────────────────────────────
OUTPUT_DIR    = "documents"
TARGET_TOTAL  = 1000          # total target dari semua universitas
DELAY_SECONDS = 2             # jeda antar request

# Daftar repository universitas yang bisa diakses
REPOSITORIES = [
    {
        "name": "UPI (Universitas Pendidikan Indonesia)",
        "oai_url": "https://repository.upi.edu/cgi/oai2",
        "target": 350,
    },
    {
        "name": "UNDIP (Universitas Diponegoro)",
        "oai_url": "https://eprints.undip.ac.id/cgi/oai2",
        "target": 350,
    },
    {
        "name": "ITS (Institut Teknologi Sepuluh Nopember)",
        "oai_url": "https://repository.its.ac.id/cgi/oai2",
        "target": 300,
    },
]

OAI_NS = "http://www.openarchives.org/OAI/2.0/"
DC_NS  = "http://purl.org/dc/elements/1.1/"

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

def save_as_docx(title, abstract, authors, year, source):
    doc = Document()
    doc.add_heading(title, level=1)
    if authors:
        doc.add_paragraph(f"Authors: {', '.join(authors[:5])}")
    if year:
        doc.add_paragraph(f"Year: {year}")
    doc.add_paragraph(f"Source: {source}")
    doc.add_paragraph("")
    if abstract:
        doc.add_heading("Abstract", level=2)
        doc.add_paragraph(abstract)
    filename = sanitize_filename(title) + ".docx"
    filepath = os.path.join(OUTPUT_DIR, filename)
    doc.save(filepath)
    return filepath

def fetch_oai_batch(oai_url, resumption_token=None):
    """Ambil batch dari endpoint OAI-PMH manapun"""
    if resumption_token:
        params = {
            "verb": "ListRecords",
            "resumptionToken": resumption_token,
        }
    else:
        params = {
            "verb": "ListRecords",
            "metadataPrefix": "oai_dc",
        }

    try:
        res = requests.get(
            oai_url, params=params, timeout=30,
            headers={"User-Agent": "PlagiarismDetector/1.0 (academic research)"}
        )

        if res.status_code != 200:
            print(f"    [ERROR] Status {res.status_code}")
            return [], None

        # Fix encoding jika perlu
        res.encoding = "utf-8"
        content = res.text

        # Bersihkan karakter tidak valid
        content = content.replace('\x00', '')

        root = ET.fromstring(content.encode("utf-8"))

        # Cek error OAI
        error_el = root.find(f"{{{OAI_NS}}}error")
        if error_el is not None:
            print(f"    [OAI Error] {error_el.text}")
            return [], None

        records = root.findall(f".//{{{OAI_NS}}}record")
        papers  = []

        for record in records:
            # Skip record yang dihapus
            header = record.find(f"{{{OAI_NS}}}header")
            if header is not None and header.get("status") == "deleted":
                continue

            metadata = record.find(f"{{{OAI_NS}}}metadata")
            if metadata is None:
                continue

            # Ambil Dublin Core metadata
            title_el   = metadata.find(f".//{{{DC_NS}}}title")
            desc_els   = metadata.findall(f".//{{{DC_NS}}}description")
            date_el    = metadata.find(f".//{{{DC_NS}}}date")
            author_els = metadata.findall(f".//{{{DC_NS}}}creator")

            title = title_el.text.strip() if title_el is not None and title_el.text else ""

            # Gabungkan semua description sebagai abstract
            abstract_parts = [d.text.strip() for d in desc_els if d.text and len(d.text.strip()) > 50]
            abstract = " ".join(abstract_parts[:2])  # ambil max 2 paragraf

            year = date_el.text.strip()[:4] if date_el is not None and date_el.text else ""
            authors = [a.text.strip() for a in author_els if a.text]

            if title and abstract:
                papers.append({
                    "title": title,
                    "abstract": abstract,
                    "authors": authors,
                    "year": year,
                })

        # Ambil resumption token
        token_el   = root.find(f".//{{{OAI_NS}}}resumptionToken")
        next_token = token_el.text.strip() if token_el is not None and token_el.text else None

        return papers, next_token

    except ET.ParseError as e:
        print(f"    [PARSE ERROR] {e}")
        return [], None
    except Exception as e:
        print(f"    [ERROR] {e}")
        return [], None

def download_from_repo(repo, target):
    """Download dokumen dari satu repository"""
    name    = repo["name"]
    oai_url = repo["oai_url"]

    print(f"\n  📚 {name}")
    print(f"     URL  : {oai_url}")
    print(f"     Target: {target} dokumen")

    total_saved      = 0
    total_skip       = 0
    seen_titles      = set()
    resumption_token = None
    batch_num        = 0

    while total_saved < target:
        batch_num += 1
        print(f"    Batch #{batch_num}...", end=" ", flush=True)

        papers, resumption_token = fetch_oai_batch(oai_url, resumption_token)

        if not papers:
            print("Tidak ada data.")
            break

        saved_this_batch = 0
        for paper in papers:
            if total_saved >= target:
                break
            title = paper["title"]
            key   = title.lower()
            if key in seen_titles or already_exists(title):
                total_skip += 1
                continue
            seen_titles.add(key)
            try:
                save_as_docx(title, paper["abstract"],
                             paper["authors"], paper["year"], name)
                total_saved += 1
                saved_this_batch += 1
            except Exception as e:
                total_skip += 1

        print(f"+{saved_this_batch} dokumen (total: {total_saved}/{target})")

        if not resumption_token:
            print("    Semua halaman sudah diambil.")
            break

        time.sleep(DELAY_SECONDS)

    print(f"    ✅ Selesai: {total_saved} dokumen, {total_skip} dilewati.")
    return total_saved

# ── Main ─────────────────────────────────────────────────────
def main():
    print("=" * 60)
    print("  🇮🇩 Indonesia University Repository Downloader")
    print(f"  Target Total : {TARGET_TOTAL} dokumen")
    print(f"  Output       : {OUTPUT_DIR}/")
    print("  (Dokumen yang sudah ada akan di-skip otomatis)")
    print("=" * 60)

    grand_total = 0
    for repo in REPOSITORIES:
        saved = download_from_repo(repo, repo["target"])
        grand_total += saved

    print("\n" + "=" * 60)
    print(f"  ✅ SEMUA SELESAI!")
    print(f"  📦 Total dokumen baru: {grand_total}")
    print(f"  📁 Lokasi: {os.path.abspath(OUTPUT_DIR)}")
    print("=" * 60)
    print("\nLangkah selanjutnya: python indexer.py")

if __name__ == "__main__":
    main()