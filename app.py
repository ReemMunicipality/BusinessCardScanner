#!/usr/bin/env python3
"""
Business Card Scanner - Web UI
Flask-based browser interface for scanning business cards from PDFs to Excel.
"""

import os
import json
import uuid
import threading
from pathlib import Path

from flask import (
    Flask, render_template_string, request, jsonify, send_file, url_for,
)

from scan_cards import process_pdf, export_to_excel, COLUMNS

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50 MB max upload

UPLOAD_DIR = Path(__file__).parent / 'uploads'
UPLOAD_DIR.mkdir(exist_ok=True)

# In-memory job tracking
jobs = {}

# ---------------------------------------------------------------------------
# HTML template (single-file, no external dependencies)
# ---------------------------------------------------------------------------

HTML = r"""
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Business Card Scanner</title>
<style>
  :root {
    --primary: #2F5496;
    --primary-dark: #1e3a6e;
    --accent: #28a745;
    --accent-hover: #1e7e34;
    --bg: #f4f6fb;
    --card: #ffffff;
    --text: #333;
    --muted: #777;
    --border: #e0e4ea;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
    background: var(--bg);
    color: var(--text);
    min-height: 100vh;
  }

  /* Header */
  .header {
    background: linear-gradient(135deg, var(--primary) 0%, var(--primary-dark) 100%);
    color: white;
    padding: 28px 0 24px;
    text-align: center;
  }
  .header h1 { font-size: 28px; font-weight: 700; letter-spacing: -0.5px; }
  .header p { font-size: 14px; opacity: 0.75; margin-top: 6px; }

  /* Container */
  .container {
    max-width: 1100px;
    margin: 0 auto;
    padding: 24px 20px 40px;
  }

  /* Upload card */
  .upload-card {
    background: var(--card);
    border-radius: 12px;
    box-shadow: 0 2px 12px rgba(0,0,0,0.06);
    padding: 36px;
    text-align: center;
    margin-bottom: 24px;
    border: 2px dashed var(--border);
    transition: border-color 0.2s;
    position: relative;
  }
  .upload-card.dragover {
    border-color: var(--primary);
    background: #f0f4ff;
  }
  .upload-card svg { width: 48px; height: 48px; fill: var(--primary); opacity: 0.7; }
  .upload-card h2 { font-size: 18px; margin: 12px 0 6px; color: var(--primary); }
  .upload-card p { color: var(--muted); font-size: 14px; margin-bottom: 18px; }

  .btn {
    display: inline-block;
    padding: 10px 28px;
    border: none;
    border-radius: 8px;
    font-size: 15px;
    font-weight: 600;
    cursor: pointer;
    transition: background 0.2s, transform 0.1s;
  }
  .btn:active { transform: scale(0.97); }
  .btn-primary { background: var(--primary); color: white; }
  .btn-primary:hover { background: var(--primary-dark); }
  .btn-accent { background: var(--accent); color: white; }
  .btn-accent:hover { background: var(--accent-hover); }
  .btn-accent:disabled { background: #a0a0a0; cursor: not-allowed; }
  .btn-outline {
    background: white;
    color: var(--primary);
    border: 2px solid var(--primary);
  }
  .btn-outline:hover { background: var(--primary); color: white; }

  input[type=file] { display: none; }
  .file-name {
    display: inline-block;
    margin: 10px 0;
    font-size: 14px;
    color: var(--primary);
    font-weight: 600;
  }

  /* Progress */
  .progress-section {
    background: var(--card);
    border-radius: 12px;
    box-shadow: 0 2px 12px rgba(0,0,0,0.06);
    padding: 24px 36px;
    margin-bottom: 24px;
    display: none;
  }
  .progress-section.active { display: block; }
  .progress-bar-wrap {
    background: #e9ecef;
    border-radius: 8px;
    height: 24px;
    overflow: hidden;
    margin: 12px 0;
  }
  .progress-bar {
    height: 100%;
    background: linear-gradient(90deg, var(--primary), var(--accent));
    border-radius: 8px;
    width: 0%;
    transition: width 0.4s ease;
    display: flex;
    align-items: center;
    justify-content: center;
    color: white;
    font-size: 12px;
    font-weight: 600;
    min-width: 30px;
  }
  .progress-label {
    font-size: 14px;
    color: var(--muted);
  }

  /* Results */
  .results-section {
    display: none;
  }
  .results-section.active { display: block; }
  .results-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin-bottom: 16px;
    flex-wrap: wrap;
    gap: 10px;
  }
  .results-header h2 { font-size: 20px; color: var(--primary); }
  .results-count {
    background: var(--primary);
    color: white;
    padding: 3px 12px;
    border-radius: 20px;
    font-size: 13px;
    font-weight: 600;
    margin-left: 8px;
  }
  .edit-hint {
    font-size: 12px;
    color: var(--muted);
    margin-bottom: 16px;
    font-style: italic;
  }

  /* Card grid */
  .cards-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(480px, 1fr));
    gap: 24px;
  }
  .card-item {
    background: var(--card);
    border-radius: 12px;
    box-shadow: 0 2px 12px rgba(0,0,0,0.06);
    overflow: hidden;
  }
  .card-img-wrap {
    background: #e9ecef;
    text-align: center;
    padding: 8px;
    max-height: 340px;
    overflow: hidden;
  }
  .card-img-wrap img {
    max-width: 100%;
    max-height: 320px;
    object-fit: contain;
    border-radius: 4px;
  }
  .card-page-label {
    background: var(--primary);
    color: white;
    padding: 6px 16px;
    font-weight: 600;
    font-size: 14px;
  }
  .card-fields {
    padding: 12px 16px;
  }
  .card-field {
    display: flex;
    border-bottom: 1px solid var(--border);
    padding: 6px 0;
    font-size: 14px;
  }
  .card-field:last-child { border-bottom: none; }
  .card-field-label {
    flex: 0 0 80px;
    font-weight: 600;
    color: var(--primary);
    font-size: 13px;
  }
  .card-field-value {
    flex: 1;
    outline: none;
    cursor: text;
    padding: 1px 4px;
    border-radius: 4px;
    transition: background 0.15s;
    min-height: 20px;
    word-break: break-word;
  }
  .card-field-value:focus {
    background: #fff8e1;
    box-shadow: inset 0 0 0 2px #f0c040;
  }
  .card-field-value.edited {
    background: #e8f5e9;
  }

  @media (max-width: 540px) {
    .cards-grid { grid-template-columns: 1fr; }
  }

  /* Responsive */
  @media (max-width: 700px) {
    .upload-card { padding: 24px 16px; }
    .container { padding: 16px 10px; }
    .results-header { flex-direction: column; align-items: flex-start; }
  }
</style>
</head>
<body>

<div class="header">
  <h1>Business Card Scanner</h1>
  <p>Upload a PDF of scanned business cards &mdash; get a clean Excel file</p>
</div>

<div class="container">

  <!-- Upload -->
  <div class="upload-card" id="uploadCard">
    <svg viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8l-6-6zm-1 2l5 5h-5V4zM6 20V4h5v7h7v9H6z"/><path d="M12 18v-5m0 0l-2.5 2.5M12 13l2.5 2.5" stroke="currentColor" stroke-width="1.5" fill="none" stroke-linecap="round"/></svg>
    <h2>Drop your PDF here</h2>
    <p>or click to browse &mdash; supports scanned business card PDFs</p>
    <input type="file" id="fileInput" accept=".pdf">
    <div>
      <button class="btn btn-primary" onclick="document.getElementById('fileInput').click()">Choose PDF File</button>
    </div>
    <div class="file-name" id="fileName"></div>
    <div style="margin-top:14px;">
      <button class="btn btn-accent" id="scanBtn" onclick="startScan()" disabled>Scan & Export to Excel</button>
    </div>
  </div>

  <!-- Progress -->
  <div class="progress-section" id="progressSection">
    <div style="display:flex;align-items:center;justify-content:space-between;">
      <strong style="color:var(--primary);">Scanning...</strong>
      <span class="progress-label" id="progressLabel">Preparing...</span>
    </div>
    <div class="progress-bar-wrap">
      <div class="progress-bar" id="progressBar">0%</div>
    </div>
  </div>

  <!-- Results -->
  <div class="results-section" id="resultsSection">
    <div class="results-header">
      <div>
        <h2 style="display:inline;">Results<span class="results-count" id="cardCount">0</span></h2>
      </div>
      <div>
        <button class="btn btn-accent" id="downloadBtn" onclick="downloadExcel()">Download Excel</button>
        <button class="btn btn-outline" style="margin-left:8px;" onclick="resetUI()">Scan Another</button>
      </div>
    </div>
    <div class="edit-hint">Click any field to edit. Changes are included in the Excel download.</div>
    <div class="cards-grid" id="cardsGrid"></div>
  </div>

</div>

<script>
const fileInput = document.getElementById('fileInput');
const fileName = document.getElementById('fileName');
const scanBtn = document.getElementById('scanBtn');
const uploadCard = document.getElementById('uploadCard');
const progressSection = document.getElementById('progressSection');
const progressBar = document.getElementById('progressBar');
const progressLabel = document.getElementById('progressLabel');
const resultsSection = document.getElementById('resultsSection');
const cardsGrid = document.getElementById('cardsGrid');
const cardCount = document.getElementById('cardCount');

let currentJobId = null;
let currentResults = null;
let displayCols = [];

// File selection
fileInput.addEventListener('change', () => {
  if (fileInput.files.length) {
    fileName.textContent = fileInput.files[0].name;
    scanBtn.disabled = false;
  }
});

// Drag & drop
uploadCard.addEventListener('dragover', e => { e.preventDefault(); uploadCard.classList.add('dragover'); });
uploadCard.addEventListener('dragleave', () => uploadCard.classList.remove('dragover'));
uploadCard.addEventListener('drop', e => {
  e.preventDefault();
  uploadCard.classList.remove('dragover');
  if (e.dataTransfer.files.length && e.dataTransfer.files[0].name.endsWith('.pdf')) {
    fileInput.files = e.dataTransfer.files;
    fileName.textContent = e.dataTransfer.files[0].name;
    scanBtn.disabled = false;
  }
});

// Start scan
async function startScan() {
  if (!fileInput.files.length) return;
  scanBtn.disabled = true;
  progressSection.classList.add('active');
  resultsSection.classList.remove('active');
  progressBar.style.width = '0%';
  progressBar.textContent = '0%';
  progressLabel.textContent = 'Uploading...';

  const form = new FormData();
  form.append('file', fileInput.files[0]);

  try {
    const res = await fetch('/upload', { method: 'POST', body: form });
    const data = await res.json();
    if (data.error) { alert(data.error); resetProgress(); return; }
    currentJobId = data.job_id;
    pollProgress();
  } catch (err) {
    alert('Upload failed: ' + err);
    resetProgress();
  }
}

// Poll progress
function pollProgress() {
  const iv = setInterval(async () => {
    try {
      const res = await fetch('/status/' + currentJobId);
      const data = await res.json();
      if (data.error) { clearInterval(iv); alert(data.error); resetProgress(); return; }

      const pct = data.progress || 0;
      progressBar.style.width = pct + '%';
      progressBar.textContent = pct + '%';
      progressLabel.textContent = data.message || 'Processing...';

      if (data.status === 'done') {
        clearInterval(iv);
        downloadPath = data.download;
        showResults(data.results, data.columns);
      } else if (data.status === 'error') {
        clearInterval(iv);
        alert('Error: ' + data.message);
        resetProgress();
      }
    } catch (err) {
      clearInterval(iv);
      alert('Connection lost');
      resetProgress();
    }
  }, 800);
}

// Show results as cards with images
function showResults(results, columns) {
  progressSection.classList.remove('active');
  resultsSection.classList.add('active');
  cardCount.textContent = results.length;
  currentResults = results;
  displayCols = columns.filter(c => c !== 'Page');

  cardsGrid.innerHTML = results.map((row, ri) => {
    const page = row['Page'] || (ri + 1);
    const imgUrl = '/image/' + currentJobId + '/' + page;
    const fieldsHtml = displayCols.map(c =>
      '<div class="card-field">' +
        '<span class="card-field-label">' + c + '</span>' +
        '<span class="card-field-value" contenteditable="true" data-row="' + ri + '" data-col="' + c + '">' +
          (row[c] || '') +
        '</span>' +
      '</div>'
    ).join('');
    return '<div class="card-item">' +
      '<div class="card-page-label">Page ' + page + '</div>' +
      '<div class="card-img-wrap"><img src="' + imgUrl + '" alt="Page ' + page + '" loading="lazy"></div>' +
      '<div class="card-fields">' + fieldsHtml + '</div>' +
    '</div>';
  }).join('');

  // Track edits
  cardsGrid.querySelectorAll('.card-field-value').forEach(el => {
    el.addEventListener('input', function() {
      const ri = parseInt(this.dataset.row);
      const col = this.dataset.col;
      currentResults[ri][col] = this.textContent;
      this.classList.add('edited');
    });
  });

  scanBtn.disabled = false;
}

// Download with edits
async function downloadExcel() {
  if (!currentJobId || !currentResults) return;
  try {
    const res = await fetch('/download_edited/' + currentJobId, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ results: currentResults })
    });
    if (!res.ok) { alert('Download failed'); return; }
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'business_cards.xlsx';
    a.click();
    URL.revokeObjectURL(url);
  } catch (err) {
    alert('Download failed: ' + err);
  }
}

// Reset
function resetUI() {
  fileInput.value = '';
  fileName.textContent = '';
  scanBtn.disabled = true;
  progressSection.classList.remove('active');
  resultsSection.classList.remove('active');
  currentJobId = null;
  currentResults = null;
}
function resetProgress() {
  progressSection.classList.remove('active');
  scanBtn.disabled = false;
}
</script>
</body>
</html>
"""

# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------

@app.route('/')
def index():
    return render_template_string(HTML)


@app.route('/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify(error='No file uploaded'), 400
    f = request.files['file']
    if not f.filename.lower().endswith('.pdf'):
        return jsonify(error='Please upload a PDF file'), 400

    job_id = uuid.uuid4().hex[:10]
    job_dir = UPLOAD_DIR / job_id
    job_dir.mkdir(exist_ok=True)

    pdf_path = job_dir / f.filename
    f.save(str(pdf_path))

    xlsx_name = Path(f.filename).stem + '.xlsx'
    xlsx_path = job_dir / xlsx_name

    jobs[job_id] = {
        'status': 'processing',
        'progress': 0,
        'message': 'Starting...',
        'pdf': str(pdf_path),
        'xlsx': str(xlsx_path),
        'results': None,
    }

    thread = threading.Thread(target=_run_job, args=(job_id,), daemon=True)
    thread.start()

    return jsonify(job_id=job_id)


@app.route('/status/<job_id>')
def status(job_id):
    job = jobs.get(job_id)
    if not job:
        return jsonify(error='Job not found'), 404

    resp = {
        'status': job['status'],
        'progress': job['progress'],
        'message': job['message'],
    }
    if job['status'] == 'done':
        resp['results'] = job['results']
        resp['columns'] = COLUMNS
        resp['download'] = url_for('download', job_id=job_id)
    return jsonify(resp)


@app.route('/image/<job_id>/<int:page>')
def serve_image(job_id, page):
    """Serve a saved page image."""
    job = jobs.get(job_id)
    if not job:
        return 'Not found', 404
    job_dir = Path(job['pdf']).parent
    img_path = job_dir / f'page_{page}.jpg'
    if not img_path.exists():
        return 'Image not found', 404
    return send_file(str(img_path), mimetype='image/jpeg')


@app.route('/download/<job_id>')
def download(job_id):
    job = jobs.get(job_id)
    if not job or job['status'] != 'done':
        return 'Not ready', 404
    return send_file(job['xlsx'], as_attachment=True,
                     download_name=Path(job['xlsx']).name)


@app.route('/download_edited/<job_id>', methods=['POST'])
def download_edited(job_id):
    """Re-export Excel using user-edited data."""
    job = jobs.get(job_id)
    if not job or job['status'] != 'done':
        return 'Not ready', 404

    data = request.get_json()
    edited = data.get('results', [])
    if not edited:
        return 'No data', 400

    # Re-generate Excel with edits
    xlsx_path = job['xlsx']
    export_to_excel(edited, xlsx_path)

    return send_file(xlsx_path, as_attachment=True,
                     download_name=Path(xlsx_path).name)


# ---------------------------------------------------------------------------
# Background job
# ---------------------------------------------------------------------------

def _run_job(job_id):
    job = jobs[job_id]
    try:
        def on_progress(page, total, name):
            job['progress'] = int(page / total * 100)
            job['message'] = f'Page {page}/{total} — {name}'

        job_dir = str(Path(job['pdf']).parent)
        results = process_pdf(job['pdf'], on_progress=on_progress, save_images_dir=job_dir)
        export_to_excel(results, job['xlsx'])

        job['results'] = results
        job['status'] = 'done'
        job['progress'] = 100
        job['message'] = f'{len(results)} cards exported'
    except Exception as e:
        job['status'] = 'error'
        job['message'] = str(e)


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == '__main__':
    port = 5000
    print(f"\n  Business Card Scanner")
    print(f"  Open in your browser: http://localhost:{port}\n")
    app.run(host='0.0.0.0', port=port, debug=False)
