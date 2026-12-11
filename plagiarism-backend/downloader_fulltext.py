import os
import io
import time
import requests
import xml.etree.ElementTree as ET
from docx import Document
import urllib3

# Suppress SSL warnings (untuk repo Indonesia yang sertifikatnya bermasalah)
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# Cek apakah pymupdf tersedia
try:
    import fitz  # PyMuPDF
    PYMUPDF_AVAILABLE = True
except ImportError:
    PYMUPDF_AVAILABLE = False
    print("[WARN] PyMuPDF tidak tersedia. Jalankan: pip install pymupdf\n")

# ── Konfigurasi ──────────────────────────────────────────────
OUTPUT_DIR      = "documents"
TARGET_ARXIV    = 1000
TARGET_INDO     = 1000
DELAY_ARXIV     = 1       # FIX: dikurangi dari 4 → 1 detik (arXiv API cukup 1 req/sec)
DELAY_INDO      = 2       # FIX: dikurangi dari 3 → 2 detik
PDF_TIMEOUT     = 30

REPOSITORIES_INDO = [
    {
        "name": "UPI",
        "oai_url": "https://repository.upi.edu/cgi/oai2",
        "target": 350,
    },
    {
        "name": "UNDIP",
        "oai_url": "https://eprints.undip.ac.id/cgi/oai2",
        "target": 350,
    },
    {
        "name": "ITS",
        "oai_url": "https://repository.its.ac.id/cgi/oai2",
        "target": 300,
    },
]

OAI_NS   = "http://www.openarchives.org/OAI/2.0/"
DC_NS    = "http://purl.org/dc/elements/1.1/"
ARXIV_NS = "http://www.w3.org/2005/Atom"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (compatible; PlagiarismDetector/1.0; academic research)"
}

os.makedirs(OUTPUT_DIR, exist_ok=True)

# ── Helpers ──────────────────────────────────────────────────
def sanitize_filename(name):
    invalid = r'\/:*?"<>|'
    for ch in invalid:
        name = name.replace(ch, "_")
    return name[:100].strip()

def already_exists(title):
    return os.path.exists(os.path.join(OUTPUT_DIR, sanitize_filename(title) + ".docx"))

def extract_text_from_pdf_bytes(pdf_bytes):
    """Ekstrak semua teks dari bytes PDF menggunakan PyMuPDF"""
    if not PYMUPDF_AVAILABLE:
        return ""
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        text_parts = []
        for page in doc:
            text = page.get_text("text")
            if text.strip():
                text_parts.append(text.strip())
        doc.close()
        return "\n\n".join(text_parts)
    except Exception as e:
        return ""

# Kata kunci penanda struktur bab dalam dokumen akademik
# Bahasa Indonesia
_SECTION_KEYWORDS_ID = [
    # Abstrak
    r"abstrak",
    # Bab pendahuluan
    r"(bab\s*(i|1|i\.)\b.{0,40}pendahuluan|pendahuluan)",
    # Tinjauan pustaka / landasan teori
    r"(tinjauan\s+pustaka|landasan\s+teori|kajian\s+pustaka)",
    # Metodologi / tahapan
    r"(metode\s+penelitian|metodologi|tahapan\s+pelaksanaan)",
    # Hasil dan pembahasan
    r"(hasil\s+(dan\s+)?pembahasan|pembahasan)",
    # Kesimpulan
    r"(kesimpulan(\s+dan\s+saran)?|penutup)",
    # Daftar pustaka
    r"daftar\s+pustaka",
]

# Bahasa Inggris (untuk arXiv — paper biasanya punya Introduction, Methods, Results, Conclusion)
_SECTION_KEYWORDS_EN = [
    r"abstract",
    r"(1\.?\s*introduction|introduction)",
    r"(related\s+work|literature\s+review|background)",
    r"(method(ology)?|approach|proposed\s+method)",
    r"(experiment|result|evaluation|discussion)",
    r"(conclusion|summary)",
    r"references",
]

import re

def is_complete_academic_document(text):
    """
    Validasi apakah teks merupakan dokumen akademik yang lengkap.
    Dokumen dianggap lengkap jika:
    - Minimal 5000 karakter
    - Mengandung minimal 4 dari 7 penanda struktur bab
    Berlaku untuk skripsi/tesis (Indonesia) maupun paper (Inggris).
    """
    if len(text) < 5000:
        return False, "teks terlalu pendek (<5000 char)"

    text_lower = text.lower()

    # Cek bahasa Indonesia dulu
    found_id = sum(
        1 for pattern in _SECTION_KEYWORDS_ID
        if re.search(pattern, text_lower)
    )
    if found_id >= 4:
        return True, f"OK (ID: {found_id}/7 bagian ditemukan)"

    # Cek bahasa Inggris (paper arXiv)
    found_en = sum(
        1 for pattern in _SECTION_KEYWORDS_EN
        if re.search(pattern, text_lower)
    )
    if found_en >= 4:
        return True, f"OK (EN: {found_en}/7 bagian ditemukan)"

    return False, f"struktur tidak lengkap (ID:{found_id}/7, EN:{found_en}/7 bagian)"

def download_pdf_bytes(url, verify_ssl=True):
    """Download PDF dan kembalikan sebagai bytes"""
    try:
        res = requests.get(
            url,
            headers=HEADERS,
            timeout=PDF_TIMEOUT,
            stream=True,
            verify=verify_ssl,      # FIX: bisa di-set False untuk repo SSL bermasalah
            allow_redirects=True,
        )
        if res.status_code == 200:
            content_type = res.headers.get("Content-Type", "")
            if "pdf" in content_type.lower() or url.lower().endswith(".pdf"):
                content = res.content
                if len(content) > 1000:  # FIX: minimal 1KB, abaikan response kosong
                    return content
        return None
    except Exception:
        return None

def save_as_docx(title, fulltext, authors, year, source, abstract=""):
    """Simpan dokumen sebagai .docx"""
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
        doc.add_paragraph("")

    if fulltext:
        doc.add_heading("Full Text", level=2)
        chunk_size = 5000
        for i in range(0, min(len(fulltext), 100000), chunk_size):
            chunk = fulltext[i:i + chunk_size]
            if chunk.strip():
                doc.add_paragraph(chunk)

    filename = sanitize_filename(title) + ".docx"
    filepath = os.path.join(OUTPUT_DIR, filename)
    doc.save(filepath)
    return filepath

# ════════════════════════════════════════════════════════════
# BAGIAN 1 — arXiv Full Text Downloader
# ════════════════════════════════════════════════════════════

ARXIV_QUERIES = [
    "plagiarism detection text similarity",
    "TF-IDF document similarity cosine",
    "natural language processing text classification",
    "information retrieval search engine",
    "machine learning deep learning classification",
    "software engineering agile development",
    "database management system query optimization",
    "computer vision image recognition deep learning",
    "cybersecurity network intrusion detection",
    "web application framework development",
    "data mining pattern recognition clustering",
    "artificial intelligence education learning",
    "mobile application android development",
    "cloud computing distributed system",
    "text mining feature extraction NLP",
    "sentiment analysis opinion mining",
    "recommendation system collaborative filtering",
    "graph neural network knowledge graph",
    "speech recognition audio processing",
    "bioinformatics genomics sequence analysis",
]

def fetch_arxiv_papers(query, start=0, max_results=50):
    """Ambil daftar paper dari arXiv"""
    # FIX: pakai HTTPS bukan HTTP
    url = "https://export.arxiv.org/api/query"
    params = {
        "search_query": f"all:{query}",
        "start": start,
        "max_results": max_results,
        "sortBy": "relevance",
        "sortOrder": "descending",
    }
    try:
        res = requests.get(url, params=params, timeout=30, headers=HEADERS)
        if res.status_code != 200:
            print(f"  [arXiv HTTP {res.status_code}] query='{query}'")
            return []

        root    = ET.fromstring(res.content)
        entries = root.findall(f"{{{ARXIV_NS}}}entry")

        if not entries:
            print(f"  [arXiv] Tidak ada entry untuk query '{query}'")
            return []

        papers = []
        for entry in entries:
            title_el     = entry.find(f"{{{ARXIV_NS}}}title")
            summary_el   = entry.find(f"{{{ARXIV_NS}}}summary")
            author_els   = entry.findall(f"{{{ARXIV_NS}}}author")
            published_el = entry.find(f"{{{ARXIV_NS}}}published")
            id_el        = entry.find(f"{{{ARXIV_NS}}}id")

            title    = title_el.text.strip().replace("\n", " ") if title_el    else ""
            abstract = summary_el.text.strip().replace("\n", " ") if summary_el else ""
            year     = published_el.text[:4]                       if published_el else ""
            arxiv_id = id_el.text.strip()                          if id_el       else ""

            authors = []
            for a in author_els:
                name_el = a.find(f"{{{ARXIV_NS}}}name")
                if name_el is not None:
                    authors.append(name_el.text.strip())

            # FIX: Cara benar ambil PDF URL dari link rel="related" atau id
            # Contoh id: http://arxiv.org/abs/2301.12345v2
            # PDF URL  : https://arxiv.org/pdf/2301.12345
            pdf_url = ""
            if arxiv_id:
                # Ekstrak nomor arXiv dari URL abs
                # Format: http://arxiv.org/abs/XXXX.YYYYYvN atau http://arxiv.org/abs/cs/XXXXXXX
                arxiv_num = arxiv_id.split("/abs/")[-1]  # e.g. "2301.12345v2" atau "cs/0612093v2"
                arxiv_num = arxiv_num.split("v")[0] if "v" in arxiv_num.split("/")[-1] else arxiv_num
                pdf_url   = f"https://arxiv.org/pdf/{arxiv_num}"

            # FIX: Juga cek link element dengan title="pdf"
            link_els = entry.findall(f"{{{ARXIV_NS}}}link")
            for link in link_els:
                if link.get("title") == "pdf":
                    pdf_url = link.get("href", pdf_url)
                    break

            if title and abstract:
                papers.append({
                    "title": title, "abstract": abstract,
                    "authors": authors, "year": year,
                    "pdf_url": pdf_url,
                })

        return papers

    except ET.ParseError as e:
        print(f"  [arXiv XML ERROR] {e}")
        return []
    except Exception as e:
        print(f"  [arXiv ERROR] {e}")
        return []

def download_arxiv():
    print("\n" + "=" * 60)
    print(f"  📄 arXiv Full Text Downloader — target {TARGET_ARXIV}")
    print("=" * 60)

    total_saved = 0
    total_skip  = 0
    pdf_success = 0
    seen_titles = set()

    for query in ARXIV_QUERIES:
        if total_saved >= TARGET_ARXIV:
            break

        print(f"\n  [QUERY] '{query}'")
        start = 0

        while total_saved < TARGET_ARXIV:
            papers = fetch_arxiv_papers(query, start=start, max_results=50)
            if not papers:
                break

            saved_this_batch = 0
            for paper in papers:
                if total_saved >= TARGET_ARXIV:
                    break

                title = paper["title"]
                key   = title.lower()

                if key in seen_titles or already_exists(title):
                    total_skip += 1
                    continue
                seen_titles.add(key)

                pdf_url  = paper.get("pdf_url", "")

                # Wajib ada PDF URL
                if not pdf_url:
                    print(f"  [SKIP] Tidak ada PDF URL: {title[:55]}")
                    total_skip += 1
                    continue

                # Download dan ekstrak full text dari PDF
                fulltext  = ""
                pdf_bytes = download_pdf_bytes(pdf_url, verify_ssl=True)
                if pdf_bytes:
                    fulltext = extract_text_from_pdf_bytes(pdf_bytes)

                # Validasi dokumen akademik lengkap
                if not fulltext:
                    print(f"  [SKIP] PDF gagal didownload: {title[:50]}")
                    total_skip += 1
                    continue

                is_complete, reason = is_complete_academic_document(fulltext)
                if not is_complete:
                    print(f"  [SKIP] Tidak lengkap ({reason}): {title[:45]}")
                    total_skip += 1
                    continue

                pdf_success += 1
                print(f"  [{total_saved+1}/{TARGET_ARXIV}] ✅ {reason} | {len(fulltext):,} char: {title[:35]}")

                try:
                    save_as_docx(
                        title    = title,
                        fulltext = fulltext,
                        authors  = paper["authors"],
                        year     = paper["year"],
                        source   = "arXiv",
                        abstract = paper["abstract"],
                    )
                    total_saved += 1
                    saved_this_batch += 1
                except Exception as e:
                    print(f"  [SAVE ERROR] {e}")
                    total_skip += 1

                time.sleep(DELAY_ARXIV)

            print(f"  Batch selesai: +{saved_this_batch} (total: {total_saved}/{TARGET_ARXIV})")
            start += 50
            if len(papers) < 50:
                break

        time.sleep(2)  # jeda antar query

    print(f"\n  arXiv selesai: {total_saved} dokumen full text, {total_skip} di-skip (PDF gagal/restricted).")
    return total_saved

# ════════════════════════════════════════════════════════════
# BAGIAN 2 — Repository Indonesia Full Text Downloader
# ════════════════════════════════════════════════════════════

def fetch_oai_batch(oai_url, resumption_token=None):
    """Ambil batch metadata dari OAI-PMH"""
    if resumption_token:
        params = {"verb": "ListRecords", "resumptionToken": resumption_token}
    else:
        params = {"verb": "ListRecords", "metadataPrefix": "oai_dc"}

    try:
        # FIX: verify=False untuk SSL error pada repo Indonesia
        res = requests.get(
            oai_url,
            params=params,
            timeout=30,
            headers=HEADERS,
            verify=False,       # ← FIX untuk UPI SSL error
        )
        if res.status_code != 200:
            print(f"    [HTTP {res.status_code}]")
            return [], None

        res.encoding = "utf-8"
        content = res.text.replace('\x00', '')

        # FIX: handle XML parse error lebih baik
        try:
            root = ET.fromstring(content.encode("utf-8"))
        except ET.ParseError as e:
            print(f"    [XML PARSE ERROR] {e}")
            return [], None

        error_el = root.find(f"{{{OAI_NS}}}error")
        if error_el is not None:
            print(f"    [OAI ERROR] {error_el.get('code')}: {error_el.text}")
            return [], None

        records = root.findall(f".//{{{OAI_NS}}}record")
        papers  = []

        for record in records:
            header = record.find(f"{{{OAI_NS}}}header")
            if header is not None and header.get("status") == "deleted":
                continue

            metadata = record.find(f"{{{OAI_NS}}}metadata")
            if metadata is None:
                continue

            title_el   = metadata.find(f".//{{{DC_NS}}}title")
            desc_els   = metadata.findall(f".//{{{DC_NS}}}description")
            date_el    = metadata.find(f".//{{{DC_NS}}}date")
            author_els = metadata.findall(f".//{{{DC_NS}}}creator")

            identifier_els = metadata.findall(f".//{{{DC_NS}}}identifier")
            relation_els   = metadata.findall(f".//{{{DC_NS}}}relation")

            pdf_url  = ""
            all_urls = []
            for el in identifier_els + relation_els:
                if el.text and "http" in el.text:
                    all_urls.append(el.text.strip())

            for url in all_urls:
                if url.lower().endswith(".pdf"):
                    pdf_url = url
                    break
            if not pdf_url:
                for url in all_urls:
                    if "/pdf" in url.lower() or "download" in url.lower():
                        pdf_url = url
                        break

            title      = title_el.text.strip() if title_el is not None and title_el.text else ""
            desc_parts = [d.text.strip() for d in desc_els if d.text and len(d.text.strip()) > 50]
            abstract   = " ".join(desc_parts[:2])
            year       = date_el.text.strip()[:4] if date_el is not None and date_el.text else ""
            authors    = [a.text.strip() for a in author_els if a.text]

            if title and abstract:
                papers.append({
                    "title": title, "abstract": abstract,
                    "authors": authors, "year": year,
                    "pdf_url": pdf_url,
                })

        token_el   = root.find(f".//{{{OAI_NS}}}resumptionToken")
        next_token = token_el.text.strip() if token_el is not None and token_el.text else None

        return papers, next_token

    except requests.exceptions.SSLError as e:
        print(f"    [SSL ERROR] {e}")
        return [], None
    except requests.exceptions.ConnectionError as e:
        print(f"    [CONNECTION ERROR] {e}")
        return [], None
    except Exception as e:
        print(f"    [ERROR] {e}")
        return [], None

def download_indo_repo(repo, target):
    name    = repo["name"]
    oai_url = repo["oai_url"]

    print(f"\n  📚 {name} — target {target} dokumen")

    total_saved      = 0
    total_skip       = 0
    seen_titles      = set()
    resumption_token = None
    batch_num        = 0
    pdf_count        = 0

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

            fulltext = ""
            pdf_url  = paper.get("pdf_url", "")

            # Wajib ada PDF dan full text — tidak ada fallback abstract
            if not pdf_url:
                total_skip += 1
                continue

            if PYMUPDF_AVAILABLE:
                pdf_bytes = download_pdf_bytes(pdf_url, verify_ssl=False)
                if pdf_bytes:
                    fulltext = extract_text_from_pdf_bytes(pdf_bytes)

            if not fulltext:
                # PDF restricted, gagal download, atau tidak bisa diekstrak — SKIP
                total_skip += 1
                continue

            is_complete, reason = is_complete_academic_document(fulltext)
            if not is_complete:
                # Dokumen tidak punya struktur bab lengkap — SKIP
                total_skip += 1
                continue

            pdf_count += 1

            try:
                save_as_docx(
                    title    = title,
                    fulltext = fulltext,
                    authors  = paper["authors"],
                    year     = paper["year"],
                    source   = name,
                    abstract = paper["abstract"],
                )
                total_saved += 1
                saved_this_batch += 1
            except Exception as e:
                print(f"\n    [SAVE ERROR] {e}")
                total_skip += 1

            time.sleep(DELAY_INDO)

        print(f"+{saved_this_batch} (total: {total_saved}/{target})")

        if not resumption_token:
            print("    Semua halaman sudah diambil.")
            break

    print(f"    ✅ {name}: {total_saved} dokumen ({pdf_count} full PDF), {total_skip} dilewati.")
    return total_saved

def download_indonesia():
    print("\n" + "=" * 60)
    print(f"  🇮🇩 Indonesia Repository Downloader — target {TARGET_INDO}")
    print("=" * 60)

    total = 0
    for repo in REPOSITORIES_INDO:
        saved  = download_indo_repo(repo, repo["target"])
        total += saved

    print(f"\n  Indonesia selesai: {total} dokumen.")
    return total

# ════════════════════════════════════════════════════════════
# MAIN
# ════════════════════════════════════════════════════════════
def main():
    if not PYMUPDF_AVAILABLE:
        print("❌ PyMuPDF belum terinstall!")
        print("   Jalankan dulu: pip install pymupdf")
        return

    print("=" * 60)
    print("  📚 Full Text Document Downloader  [FIXED VERSION]")
    print(f"  arXiv   : {TARGET_ARXIV} dokumen (full PDF only)")
    print(f"  Indonesia: {TARGET_INDO} dokumen (full PDF only, restricted di-skip)")
    print(f"  Total   : {TARGET_ARXIV + TARGET_INDO} dokumen")
    print(f"  Output  : {OUTPUT_DIR}/")
    print("  (Dokumen yang sudah ada akan di-skip otomatis)")
    print("=" * 60)

    saved_arxiv = download_arxiv()
    saved_indo  = download_indonesia()
    total       = saved_arxiv + saved_indo

    print("\n" + "=" * 60)
    print(f"  ✅ SEMUA SELESAI!")
    print(f"  📄 arXiv    : {saved_arxiv} dokumen")
    print(f"  🇮🇩 Indonesia: {saved_indo} dokumen")
    print(f"  📦 Total    : {total} dokumen")
    print(f"  📁 Lokasi   : {os.path.abspath(OUTPUT_DIR)}")
    print("=" * 60)
    print("\nLangkah selanjutnya: python indexer.py")

if __name__ == "__main__":
    main()