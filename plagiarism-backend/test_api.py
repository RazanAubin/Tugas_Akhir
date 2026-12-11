import requests

url = "https://api.semanticscholar.org/graph/v1/paper/search"
params = {
    "query": "plagiarism detection",
    "limit": 3,
    "fields": "title,abstract,authors,year"
}

print("Mengecek koneksi ke Semantic Scholar...")
try:
    res = requests.get(url, params=params, timeout=15)
    print(f"Status code: {res.status_code}")
    data = res.json()
    papers = data.get("data", [])
    print(f"Jumlah paper ditemukan: {len(papers)}")
    for p in papers:
        print(f"  - {p.get('title', 'No title')}")
except Exception as e:
    print(f"Error: {e}")