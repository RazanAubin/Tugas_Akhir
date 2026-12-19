/* ============================================================
   Plagiarism Detector — Office Add-in
   Konek ke backend Python di localhost:8000
   Menampilkan SEMUA dokumen referensi + Ekspor PDF
   ============================================================ */

const API_URL = "http://127.0.0.1:8000";

let lastResults = null;
let lastTotalCompared = 0;
let lastDocName = "Dokumen Aktif";

Office.onReady(() => {
  document.getElementById("btnAnalyze").addEventListener("click", handleAnalyze);
  document.getElementById("btnExport").addEventListener("click", handleExportPDF);
});

// ── 1. Ambil teks + nama dokumen Word aktif ─────────────────
async function getActiveDocumentText() {
  return new Promise((resolve, reject) => {
    Word.run(async (context) => {
      const body = context.document.body;
      body.load("text");
      await context.sync();
      resolve(body.text);
    }).catch(reject);
  });
}

function getActiveDocumentName() {
  return new Promise((resolve) => {
    try {
      Office.context.document.getFilePropertiesAsync((result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded && result.value.url) {
          const url = result.value.url;
          const name = url.split(/[\\/]/).pop();
          resolve(name || "Dokumen Aktif");
        } else {
          resolve("Dokumen Aktif");
        }
      });
    } catch {
      resolve("Dokumen Aktif");
    }
  });
}

function showError(msg) {
  const errEl = document.getElementById("errorMsg");
  errEl.textContent = msg;
  errEl.style.display = "block";
}

function clearError() {
  const errEl = document.getElementById("errorMsg");
  errEl.textContent = "";
  errEl.style.display = "none";
}

// ── 2. Handle tombol Analisis ───────────────────────────────
async function handleAnalyze() {
  const resultList  = document.getElementById("result-list");
  const resultsCard = document.getElementById("results");
  const btnAnalyze  = document.getElementById("btnAnalyze");
  const btnExport   = document.getElementById("btnExport");

  if (btnAnalyze.disabled) return;

  clearError();
  btnAnalyze.disabled = true;
  btnAnalyze.textContent = "Memproses...";

  resultList.innerHTML      = "";
  resultsCard.style.display = "none";
  btnExport.style.display   = "none";

  let activeText;
  try {
    activeText = await getActiveDocumentText();
  } catch {
    showError("❌ Gagal membaca dokumen Word.");
    btnAnalyze.disabled = false;
    btnAnalyze.textContent = "Mulai Deteksi";
    return;
  }

  if (!activeText.trim()) {
    showError("❌ Dokumen aktif kosong.");
    btnAnalyze.disabled = false;
    btnAnalyze.textContent = "Mulai Deteksi";
    return;
  }

  lastDocName = await getActiveDocumentName();

  try {
    const res = await fetch(`${API_URL}/detect`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ text: activeText, top_n: 0 }),
    });

    const data = await res.json();

    if (data.error) {
      showError(`❌ ${data.error}`);
      btnAnalyze.disabled = false;
      btnAnalyze.textContent = "Mulai Deteksi";
      return;
    }

    const results = data.results;
    lastResults = results;
    lastTotalCompared = data.total_compared;

    resultsCard.style.display = "block";

    if (results.length === 0) {
      showError("Tidak ada dokumen referensi untuk dibandingkan.");
      btnAnalyze.disabled = false;
      btnAnalyze.textContent = "Mulai Deteksi";
      return;
    }

    // Render SEMUA hasil
    results.forEach((r) => {
      let level, icon;
      if (r.similarity >= 80) {
        level = "high";    icon = "⚠️";
      } else if (r.similarity >= 50) {
        level = "medium";  icon = "⚡";
      } else if (r.similarity >= 20) {
        level = "low-mid"; icon = "🔍";
      } else {
        level = "low";     icon = "✅";
      }

      const div = document.createElement("div");
      div.className = `result-item ${level}`;
      div.innerHTML = `
        <div class="filename" title="${r.filename}">${r.filename}</div>
        <div class="similarity">${r.similarity}%</div>
        <div class="verdict">${icon} ${r.verdict}</div>
      `;
      resultList.appendChild(div);
    });

    btnExport.style.display = "block";

  } catch (err) {
    showError("❌ Gagal konek ke server. Pastikan backend aktif.");
    resultsCard.style.display = "none";
  }

  btnAnalyze.disabled = false;
  btnAnalyze.textContent = "Mulai Deteksi";
}

// ── 3. Ekspor Laporan PDF ────────────────────────────────────
function handleExportPDF() {
  if (!lastResults || lastResults.length === 0) {
    alert("Belum ada hasil deteksi untuk diekspor.");
    return;
  }

  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: "pt", format: "a4" });

  const pageWidth = doc.internal.pageSize.getWidth();
  const marginX = 40;
  let y = 50;

  doc.setFillColor(26, 115, 232);
  doc.rect(0, 0, pageWidth, 70, "F");
  doc.setTextColor(255, 255, 255);
  doc.setFontSize(16);
  doc.setFont(undefined, "bold");
  doc.text("LAPORAN PEMERIKSAAN KEMIRIPAN", marginX, 30);
  doc.setFontSize(10);
  doc.setFont(undefined, "normal");
  doc.text("Pemeriksa Kemiripan Dokumen — Office Add-in (TF-IDF + Cosine Similarity, pemrosesan lokal)", marginX, 48);

  y = 95;
  doc.setTextColor(0, 0, 0);

  const now = new Date();
  const dateStr = now.toLocaleDateString("id-ID", { day: "2-digit", month: "long", year: "numeric" });
  const timeStr = now.toLocaleTimeString("id-ID", { hour: "2-digit", minute: "2-digit" });

  doc.setFontSize(10);
  doc.setFont(undefined, "bold");
  doc.text("Dokumen Dianalisis:", marginX, y);
  doc.setFont(undefined, "normal");
  doc.text(lastDocName, marginX + 110, y);

  doc.setFont(undefined, "bold");
  doc.text("Tanggal Pemeriksaan:", marginX + 290, y);
  doc.setFont(undefined, "normal");
  doc.text(`${dateStr}, ${timeStr}`, marginX + 420, y);

  y += 18;
  doc.setFont(undefined, "bold");
  doc.text("Jumlah Dokumen Referensi:", marginX, y);
  doc.setFont(undefined, "normal");
  doc.text(`${lastTotalCompared} dokumen`, marginX + 150, y);

  const highest = lastResults[0].similarity;
  doc.setFont(undefined, "bold");
  doc.text("Similarity Tertinggi:", marginX + 290, y);
  doc.setFont(undefined, "normal");
  setSimilarityColor(doc, highest);
  doc.text(`${highest}%`, marginX + 420, y);
  doc.setTextColor(0, 0, 0);

  y += 25;

  let bannerColor, bannerText;
  if (highest >= 80) {
    bannerColor = [255, 235, 235];
    bannerText  = "Terdeteksi kemiripan SANGAT TINGGI pada salah satu dokumen referensi.";
  } else if (highest >= 50) {
    bannerColor = [255, 243, 224];
    bannerText  = "Terdeteksi kemiripan CUKUP TINGGI, perlu diperiksa lebih lanjut.";
  } else {
    bannerColor = [232, 245, 233];
    bannerText  = "Skor kemiripan rendah pada dokumen referensi yang dibandingkan.";
  }
  doc.setFillColor(...bannerColor);
  doc.rect(marginX, y, pageWidth - marginX * 2, 28, "F");
  doc.setFontSize(10);
  doc.setFont(undefined, "bold");
  doc.text(bannerText, marginX + 10, y + 18);

  y += 45;

  doc.setFontSize(11);
  doc.setFont(undefined, "bold");
  doc.text("Hasil Perbandingan dengan Seluruh Dokumen Referensi", marginX, y);
  y += 14;

  const colDoc = marginX;
  const colSim = pageWidth - marginX - 160;
  const colStatus = pageWidth - marginX - 100;
  const rowHeight = 18;

  drawTableHeader(doc, marginX, y, pageWidth, rowHeight, colDoc, colSim, colStatus);
  y += rowHeight;

  doc.setFont(undefined, "normal");
  doc.setFontSize(9);

  lastResults.forEach((r, i) => {
    if (y > 770) {
      doc.addPage();
      y = 50;
      drawTableHeader(doc, marginX, y, pageWidth, rowHeight, colDoc, colSim, colStatus);
      y += rowHeight;
      doc.setFontSize(9);
      doc.setFont(undefined, "normal");
    }

    if (i % 2 === 1) {
      doc.setFillColor(245, 247, 250);
      doc.rect(marginX, y - 13, pageWidth - marginX * 2, rowHeight, "F");
    }

    doc.setTextColor(0, 0, 0);
    let fname = r.filename;
    if (fname.length > 55) fname = fname.substring(0, 52) + "...";
    doc.text(fname, colDoc + 4, y);

    setSimilarityColor(doc, r.similarity);
    doc.setFont(undefined, "bold");
    doc.text(`${r.similarity}%`, colSim, y);

    doc.setFont(undefined, "normal");
    doc.setTextColor(0, 0, 0);
    let statusLabel = "Kemiripan Rendah";
    if (r.similarity >= 80) statusLabel = "Sangat Mirip";
    else if (r.similarity >= 50) statusLabel = "Cukup Mirip";
    else if (r.similarity >= 20) statusLabel = "Sedikit Mirip";
    doc.text(statusLabel, colStatus, y);

    y += rowHeight;
  });

  const pageCount = doc.internal.getNumberOfPages();
  for (let i = 1; i <= pageCount; i++) {
    doc.setPage(i);
    doc.setFontSize(8);
    doc.setTextColor(120, 120, 120);
    doc.text(
      "Dihasilkan oleh Pemeriksa Kemiripan Dokumen - Universitas Pembangunan Jaya",
      marginX,
      820
    );
    doc.text(`Halaman ${i} dari ${pageCount}`, pageWidth - marginX - 60, 820);
  }

  const safeDocName = lastDocName.replace(/\.[^/.]+$/, "").replace(/[\\/:*?"<>|]/g, "_");
  doc.save(`Laporan_Kemiripan_${safeDocName}.pdf`);
}

function setSimilarityColor(doc, value) {
  if (value >= 80)      doc.setTextColor(229, 57, 53);
  else if (value >= 50) doc.setTextColor(251, 140, 0);
  else if (value >= 20) doc.setTextColor(249, 168, 37);
  else                  doc.setTextColor(67, 160, 71);
}

function drawTableHeader(doc, marginX, y, pageWidth, rowHeight, colDoc, colSim, colStatus) {
  doc.setFillColor(26, 115, 232);
  doc.rect(marginX, y - 13, pageWidth - marginX * 2, rowHeight, "F");
  doc.setTextColor(255, 255, 255);
  doc.setFontSize(9);
  doc.setFont(undefined, "bold");
  doc.text("Dokumen Referensi", colDoc + 4, y);
  doc.text("Similarity", colSim, y);
  doc.text("Status", colStatus, y);
  doc.setTextColor(0, 0, 0);
}