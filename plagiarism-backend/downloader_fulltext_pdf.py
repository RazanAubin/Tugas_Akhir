"""
downloader_fulltext.py  — FINAL VERSION
Target: 1200 dokumen skripsi/tesis/TA bahasa Indonesia (full struktur bab)
Sumber: UNDIP, ITS, UNY, UNS, UNAIR, IPB, UB, UNEJ (OAI-PMH)
Output: PDF langsung di folder documents/pdf/

Instalasi:
  pip install pymupdf requests

Cara pakai:
  cd plagiarism-backend
  venv\Scripts\activate
  python downloader_fulltext.py
"""

import os, re, time, requests, xml.etree.ElementTree as ET
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

try:
    import fitz
    PYMUPDF_OK = True
except ImportError:
    print("[ERROR] PyMuPDF belum terinstall! Jalankan: pip install pymupdf")
    exit(1)

# ── Konfigurasi ─────────────────────────────────────────────
PDF_DIR      = os.path.join("documents", "pdf")
TARGET_TOTAL = 1200
PDF_TIMEOUT  = 45
DELAY        = 2
MIN_CHARS    = 8000   # skripsi lengkap biasanya 40.000–150.000 karakter

os.makedirs(PDF_DIR, exist_ok=True)

HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; AcademicCrawler/1.0; research)"}

# Repositori Indonesia dengan OAI-PMH
REPOSITORIES = [
    {"name": "UNDIP",  "url": "https://eprints.undip.ac.id/cgi/oai2",        "target": 200},
    {"name": "ITS",    "url": "https://repository.its.ac.id/cgi/oai2",        "target": 150},
    {"name": "UNY",    "url": "https://eprints.uny.ac.id/cgi/oai2",           "target": 150},
    {"name": "UNS",    "url": "https://eprints.uns.ac.id/cgi/oai2",           "target": 150},
    {"name": "UNAIR",  "url": "https://repository.unair.ac.id/cgi/oai2",      "target": 150},
    {"name": "UB",     "url": "https://repository.ub.ac.id/cgi/oai2",         "target": 150},
    {"name": "IPB",    "url": "https://repository.ipb.ac.id/cgi/oai2",        "target": 150},
    {"name": "UNEJ",   "url": "https://repository.unej.ac.id/cgi/oai2",       "target": 110},
]

OAI_NS = "http://www.openarchives.org/OAI/2.0/"
DC_NS  = "http://purl.org/dc/elements/1.1/"

# Penanda struktur bab dokumen akademik Indonesia
SECTION_PATTERNS = [
    r"abstrak",
    r"(bab\s*(i|1)[\s\.\:]+.{0,40}(pendahuluan|latar)|pendahuluan|latar\s+belakang)",
    r"(tinjauan\s+pustaka|landasan\s+teori|kajian\s+pustaka|dasar\s+teori)",
    r"(metode\s+penelitian|metodologi|tahapan|perancangan\s+sistem)",
    r"(hasil\s+(dan\s+)?pembahasan|analisis\s+.{0,20}pembahasan|pembahasan)",
    r"(kesimpulan(\s+dan\s+saran)?|penutup|simpulan)",
    r"daftar\s+pustaka",
]

def is_complete_indonesian_doc(text):
    if len(text) < MIN_CHARS:
        return False, f"teks pendek ({len(text):,} char)"
    tl = text.lower()
    found = sum(1 for p in SECTION_PATTERNS if re.search(p, tl))
    if found >= 4:
        return True, f"{found}/7 bagian"
    return False, f"tidak lengkap ({found}/7 bagian)"

def sanitize(name):
    for c in r'\/:*?"<>|':
        name = name.replace(c, "_")
    return name[:120].strip()

def already_saved(title):
    return os.path.exists(os.path.join(PDF_DIR, sanitize(title) + ".pdf"))

def extract_text(pdf_bytes):
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        parts = [page.get_text("text").strip() for page in doc if page.get_text("text").strip()]
        doc.close()
        return "\n\n".join(parts)
    except Exception:
        return ""

def download_pdf(url):
    try:
        r = requests.get(url, headers=HEADERS, timeout=PDF_TIMEOUT,
                         verify=False, allow_redirects=True)
        if r.status_code == 200:
            ct = r.headers.get("Content-Type", "")
            if ("pdf" in ct.lower() or url.lower().endswith(".pdf")) and len(r.content) > 5000:
                return r.content
    except Exception:
        pass
    return None

def fetch_oai_batch(oai_url, token=None):
    params = {"verb": "ListRecords", "resumptionToken": token} if token \
             else {"verb": "ListRecords", "metadataPrefix": "oai_dc"}
    try:
        r = requests.get(oai_url, params=params, timeout=30, headers=HEADERS, verify=False)
        if r.status_code != 200:
            return [], None
        r.encoding = "utf-8"
        try:
            root = ET.fromstring(r.text.replace("\x00", "").encode("utf-8"))
        except ET.ParseError:
            return [], None

        if root.find(f"{{{OAI_NS}}}error") is not None:
            return [], None

        items = []
        for rec in root.findall(f".//{{{OAI_NS}}}record"):
            hdr = rec.find(f"{{{OAI_NS}}}header")
            if hdr is not None and hdr.get("status") == "deleted":
                continue
            meta = rec.find(f"{{{OAI_NS}}}metadata")
            if meta is None:
                continue

            title_el   = meta.find(f".//{{{DC_NS}}}title")
            date_el    = meta.find(f".//{{{DC_NS}}}date")
            author_els = meta.findall(f".//{{{DC_NS}}}creator")
            id_els     = meta.findall(f".//{{{DC_NS}}}identifier")
            rel_els    = meta.findall(f".//{{{DC_NS}}}relation")
            lang_els   = meta.findall(f".//{{{DC_NS}}}language")

            title  = (title_el.text or "").strip() if title_el is not None else ""
            year   = (date_el.text  or "")[:4]     if date_el  is not None else ""
            lang   = " ".join((l.text or "") for l in lang_els).lower()
            authors= [a.text.strip() for a in author_els if a.text]

            # Skip bahasa Inggris yang eksplisit
            if "english" in lang or (lang and "en" in lang and "indonesia" not in lang):
                continue

            # Cari PDF URL
            all_urls = [el.text.strip() for el in id_els + rel_els
                        if el.text and "http" in el.text]
            pdf_url = next((u for u in all_urls if u.lower().endswith(".pdf")), "")
            if not pdf_url:
                pdf_url = next((u for u in all_urls
                                if "/pdf" in u.lower() or "download" in u.lower()), "")

            if title:
                items.append({"title": title, "year": year,
                               "authors": authors, "pdf_url": pdf_url})

        tok_el = root.find(f".//{{{OAI_NS}}}resumptionToken")
        next_t = (tok_el.text or "").strip() if tok_el is not None else None
        return items, next_t or None

    except Exception as e:
        print(f"    [ERROR] {e}")
        return [], None


def download_repo(repo, target, seen):
    name, oai_url = repo["name"], repo["url"]
    print(f"\n  📚 {name} — target {target}")
    saved = skipped = batch = 0
    token = None

    while saved < target:
        batch += 1
        print(f"    Batch #{batch}...", end=" ", flush=True)

        items, token = fetch_oai_batch(oai_url, token)
        if not items:
            print("kosong/error.")
            break

        b_saved = 0
        for item in items:
            if saved >= target:
                break
            title = item["title"]
            key   = title.lower().strip()

            if not title or key in seen or already_saved(title):
                skipped += 1
                continue
            if not item.get("pdf_url"):
                skipped += 1
                continue

            pdf_bytes = download_pdf(item["pdf_url"])
            if not pdf_bytes:
                skipped += 1
                time.sleep(0.3)
                continue

            text = extract_text(pdf_bytes)
            ok, reason = is_complete_indonesian_doc(text)
            if not ok:
                skipped += 1
                time.sleep(0.3)
                continue

            try:
                path = os.path.join(PDF_DIR, sanitize(title) + ".pdf")
                with open(path, "wb") as f:
                    f.write(pdf_bytes)
                seen.add(key)
                saved += 1
                b_saved += 1
                print(f"\n      ✅ [{saved}] {reason} | {title[:60]}")
            except Exception as e:
                print(f"\n      [ERR] {e}")
                skipped += 1

            time.sleep(DELAY)

        print(f"    +{b_saved} (total: {saved}/{target})")
        if not token:
            print("    Halaman habis.")
            break

    print(f"  ✅ {name}: {saved} dok, {skipped} di-skip.")
    return saved


def main():
    print("=" * 65)
    print("  📚 Downloader Skripsi/Tesis Indonesia — FULL BAB ONLY")
    print(f"  Target  : {TARGET_TOTAL} dokumen")
    print(f"  Output  : {os.path.abspath(PDF_DIR)}")
    print(f"  Format  : PDF (langsung, tanpa konversi ke .docx)")
    print(f"  Filter  : Indonesia, min {MIN_CHARS:,} char, min 4/7 bagian bab")
    print("=" * 65)

    existing = {f[:-4].lower() for f in os.listdir(PDF_DIR) if f.endswith(".pdf")}
    print(f"  Sudah ada: {len(existing)} dokumen (di-skip otomatis)\n")
    seen  = existing.copy()
    total = 0

    for repo in REPOSITORIES:
        if total >= TARGET_TOTAL:
            break
        t     = min(repo["target"], TARGET_TOTAL - total)
        total += download_repo(repo, t, seen)

    final = len([f for f in os.listdir(PDF_DIR) if f.endswith(".pdf")])
    print("\n" + "=" * 65)
    print(f"  ✅ SELESAI! Total di folder: {final} dokumen")
    print(f"  📁 {os.path.abspath(PDF_DIR)}")
    print("=" * 65)
    print("\nLangkah selanjutnya: python indexer.py")

if __name__ == "__main__":
    main()