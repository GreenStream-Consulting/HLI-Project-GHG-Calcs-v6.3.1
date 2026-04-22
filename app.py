import os
import tempfile
import threading
import time
import uuid
from io import BytesIO
from pathlib import Path

from flask import Flask, jsonify, render_template_string, request, send_file
from werkzeug.utils import secure_filename

from hli_core import process_workbooks

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 75 * 1024 * 1024

JOBS = {}
JOBS_LOCK = threading.Lock()

PAGE = r'''
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>HLI Project GHG Calcs v6.3.1</title>
  <style>
    :root {
      --bg: #f6f8fb;
      --card: #ffffff;
      --text: #122033;
      --muted: #53657c;
      --line: #d9e2ec;
      --brand: #0f62fe;
      --brand-2: #dbe8ff;
      --good: #1f8f52;
      --warn: #b26a00;
      --bad: #b42318;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: Inter, Arial, sans-serif;
      background: var(--bg);
      color: var(--text);
    }
    .wrap {
      max-width: 1180px;
      margin: 0 auto;
      padding: 32px 20px 48px;
    }
    .hero {
      display: grid;
      grid-template-columns: 1.25fr 0.95fr;
      gap: 20px;
      align-items: start;
      margin-bottom: 20px;
    }
    .card {
      background: var(--card);
      border: 1px solid var(--line);
      border-radius: 18px;
      box-shadow: 0 10px 30px rgba(16,24,40,.04);
      padding: 22px;
    }
    h1 {
      font-size: 34px;
      line-height: 1.1;
      margin: 0 0 10px;
    }
    h2 {
      font-size: 20px;
      margin: 0 0 12px;
    }
    h3 {
      font-size: 16px;
      margin: 0 0 8px;
    }
    p, li { color: var(--muted); line-height: 1.55; }
    .sub { font-size: 17px; margin: 0 0 16px; }
    .pillbar {
      display: flex; gap: 10px; flex-wrap: wrap; margin-top: 10px;
    }
    .pill {
      background: var(--brand-2);
      color: var(--brand);
      padding: 8px 12px;
      border-radius: 999px;
      font-size: 13px;
      font-weight: 600;
    }
    .grid-2 {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 20px;
      margin-top: 20px;
    }
    label { display:block; font-weight: 700; margin-bottom: 8px; }
    .note { font-size: 13px; color: var(--muted); margin-top: 6px; }
    .file {
      width: 100%;
      padding: 14px;
      border: 1px dashed #94a3b8;
      border-radius: 12px;
      background: #fbfdff;
    }
    .actions { display:flex; gap: 12px; align-items:center; margin-top: 18px; flex-wrap:wrap; }
    button, .button {
      appearance: none; border: 0; cursor: pointer; text-decoration: none;
      background: var(--brand); color: white; border-radius: 12px;
      padding: 12px 16px; font-weight: 700; font-size: 14px;
      box-shadow: 0 6px 20px rgba(15,98,254,.18);
    }
    button[disabled] { opacity: .55; cursor: not-allowed; box-shadow:none; }
    .button.secondary {
      background: white; color: var(--brand); border: 1px solid var(--line); box-shadow:none;
    }
    .status-grid {
      display:grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-top: 16px;
    }
    .metric {
      padding: 14px; border: 1px solid var(--line); border-radius: 14px; background:#fcfdff;
    }
    .metric .value { font-size: 24px; font-weight: 800; margin-bottom: 4px; }
    .metric .label { color: var(--muted); font-size: 12px; text-transform: uppercase; letter-spacing: .04em; }
    .progress-shell {
      margin-top: 14px; width:100%; height: 14px; background:#e7eef8; border-radius:999px; overflow:hidden;
    }
    .progress-fill {
      width:0%; height:100%; background: linear-gradient(90deg, #0f62fe, #4f8cff); transition: width .25s ease;
    }
    .muted { color: var(--muted); }
    .log {
      min-height: 220px; max-height: 320px; overflow:auto; background:#0f172a; color:#e2e8f0;
      border-radius: 14px; padding: 14px; font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 13px;
      line-height: 1.45;
    }
    .log-line { margin:0 0 8px; white-space: pre-wrap; }
    .banner { margin-bottom: 14px; padding: 12px 14px; border-radius: 12px; display:none; }
    .banner.error { display:block; background:#fff1f2; color:var(--bad); border:1px solid #fecdd3; }
    .banner.success { display:block; background:#ecfdf3; color:var(--good); border:1px solid #abefc6; }
    .method-list { margin: 0; padding-left: 18px; }
    .footnote { font-size: 12px; color: var(--muted); margin-top: 12px; }
    @media (max-width: 920px) {
      .hero, .grid-2 { grid-template-columns: 1fr; }
      .status-grid { grid-template-columns: 1fr 1fr; }
    }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="hero">
      <div class="card">
        <h1>HLI Project GHG Calcs v6.3.1</h1>
        <p class="sub">Upload your input workbook and output template to estimate missing transportation distances, populate method labels and QA flags, and generate a GHG-ready Excel output.</p>
        <div class="pillbar">
          <div class="pill">Miles-only output</div>
          <div class="pill">Preferred methods first</div>
          <div class="pill">Fallbacks only when needed</div>
          <div class="pill">GLEC v3.2 aligned workbook output</div>
        </div>
      </div>
      <div class="card">
        <h2>How it works</h2>
        <ul class="method-list">
          <li>Processes uploaded job data and preserves user-provided distances.</li>
          <li>Estimates missing distances using preferred route, corridor, or other strong-source methods where available.</li>
          <li>Uses calibrated modeled estimates when strong-source methods are unavailable, with fallback heuristic backup only when needed.</li>
          <li>Writes all estimated distances in <strong>miles</strong>, and labels each estimate with a method and QA flag.</li>
          <li>Outputs a workbook that automatically calculates GHG emissions using GLEC v3.2 defaults and provider-specific inputs where applicable.</li>
          <li>When vehicle or vessel types are not specified, default vehicle types or industry averages are used in the workbook formulas.</li>
        </ul>
        <p class="footnote">Review rows marked with fallback methods or QA flags before final use.</p>
      </div>
    </div>

    <div class="grid-2">
      <div class="card">
        <h2>Upload files</h2>
        <div id="banner" class="banner"></div>
        <form id="jobForm">
          <div>
            <label for="input_file">Input workbook</label>
            <input class="file" id="input_file" type="file" name="input_file" accept=".xlsx,.xlsm" required>
            <div class="note">Expected input format: HLI Laredo - NON LAREDO Jobs 2025_Example or equivalent schema.</div>
          </div>
          <div style="margin-top:16px;">
            <label for="template_file">Template workbook</label>
            <input class="file" id="template_file" type="file" name="template_file" accept=".xlsx,.xlsm" required>
            <div class="note">Expected output sheet: Project Data and GHG Calcs.</div>
          </div>
          <div class="actions">
            <button id="processBtn" type="submit">Process workbooks</button>
            <a id="downloadBtn" class="button secondary" href="#" style="display:none;">Download output</a>
            <span id="currentStep" class="muted">Ready</span>
          </div>
        </form>

        <div class="status-grid">
          <div class="metric">
            <div class="value" id="rowsProcessed">0</div>
            <div class="label">Rows processed</div>
          </div>
          <div class="metric">
            <div class="value" id="rowsTotal">0</div>
            <div class="label">Total rows</div>
          </div>
          <div class="metric">
            <div class="value" id="percentDone">0%</div>
            <div class="label">Percent complete</div>
          </div>
          <div class="metric">
            <div class="value" id="jobState">Idle</div>
            <div class="label">Job state</div>
          </div>
        </div>

        <div class="progress-shell">
          <div id="progressFill" class="progress-fill"></div>
        </div>
      </div>

      <div class="card">
        <h2>Job log</h2>
        <div id="logPanel" class="log">
          <div class="log-line">Waiting for job.</div>
        </div>
      </div>
    </div>
  </div>

<script>
let activeJobId = null;
let pollTimer = null;
const form = document.getElementById('jobForm');
const processBtn = document.getElementById('processBtn');
const downloadBtn = document.getElementById('downloadBtn');
const banner = document.getElementById('banner');
const currentStep = document.getElementById('currentStep');

function setBanner(message, kind='error') {
  banner.className = 'banner ' + kind;
  banner.textContent = message;
}
function clearBanner() {
  banner.className = 'banner';
  banner.textContent = '';
}
function updateStatus(data) {
  document.getElementById('rowsProcessed').textContent = data.rows_processed ?? 0;
  document.getElementById('rowsTotal').textContent = data.total_rows ?? 0;
  document.getElementById('percentDone').textContent = `${data.percent_complete ?? 0}%`;
  document.getElementById('jobState').textContent = data.state || 'Idle';
  document.getElementById('progressFill').style.width = `${data.percent_complete ?? 0}%`;
  currentStep.textContent = data.current_step || 'Ready';

  const logPanel = document.getElementById('logPanel');
  const logs = data.logs || [];
  logPanel.innerHTML = '';
  if (!logs.length) {
    logPanel.innerHTML = '<div class="log-line">Waiting for job.</div>';
  } else {
    logs.forEach(line => {
      const div = document.createElement('div');
      div.className = 'log-line';
      div.textContent = line;
      logPanel.appendChild(div);
    });
    logPanel.scrollTop = logPanel.scrollHeight;
  }

  if (data.state === 'complete' && data.download_url) {
    downloadBtn.style.display = 'inline-flex';
    downloadBtn.href = data.download_url;
    processBtn.disabled = false;
    setBanner('Processing complete. Output is ready to download.', 'success');
    stopPolling();
  } else if (data.state === 'error') {
    processBtn.disabled = false;
    setBanner(data.error || 'Processing failed.', 'error');
    stopPolling();
  }
}
function stopPolling() {
  if (pollTimer) {
    clearInterval(pollTimer);
    pollTimer = null;
  }
}
async function pollJob() {
  if (!activeJobId) return;
  const res = await fetch(`/api/status/${activeJobId}`);
  const data = await res.json();
  updateStatus(data);
}
form.addEventListener('submit', async (e) => {
  e.preventDefault();
  clearBanner();
  downloadBtn.style.display = 'none';
  processBtn.disabled = true;
  currentStep.textContent = 'Uploading files';
  const formData = new FormData(form);
  const res = await fetch('/api/process', { method: 'POST', body: formData });
  const data = await res.json();
  if (!res.ok) {
    processBtn.disabled = false;
    setBanner(data.error || 'Could not start job.');
    return;
  }
  activeJobId = data.job_id;
  updateStatus(data.status);
  stopPolling();
  pollTimer = setInterval(pollJob, 1200);
  pollJob();
});
</script>
</body>
</html>
'''


def _new_job() -> dict:
    return {
        'state': 'queued',
        'current_step': 'Queued',
        'rows_processed': 0,
        'total_rows': 0,
        'percent_complete': 0,
        'logs': [],
        'error': None,
        'download_path': None,
        'download_name': None,
        'created_at': time.time(),
    }


def _append_log(job_id: str, message: str):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job:
            return
        stamp = time.strftime('%H:%M:%S')
        job['logs'].append(f'[{stamp}] {message}')
        job['logs'] = job['logs'][-400:]


def _update_job(job_id: str, **updates):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job:
            return
        job.update(updates)


def _serialize_job(job_id: str) -> dict:
    with JOBS_LOCK:
        job = dict(JOBS[job_id])
    status = {
        'job_id': job_id,
        'state': job['state'],
        'current_step': job['current_step'],
        'rows_processed': job['rows_processed'],
        'total_rows': job['total_rows'],
        'percent_complete': job['percent_complete'],
        'logs': job['logs'],
        'error': job['error'],
        'download_url': f'/download/{job_id}' if job.get('download_path') else None,
    }
    return status


def _progress_callback(job_id: str):
    def cb(event: str, payload: dict):
        if event == 'log':
            _append_log(job_id, payload.get('message', ''))
            return
        if event == 'status':
            _update_job(job_id, **payload)
            return
    return cb


def _process_job(job_id: str, input_bytes: bytes, input_name: str, template_bytes: bytes, template_name: str):
    progress = _progress_callback(job_id)
    tempdir = tempfile.mkdtemp(prefix='hli_v6_')
    try:
        progress('status', {'state': 'running', 'current_step': 'Saving uploads', 'percent_complete': 2})
        progress('log', {'message': 'Job started.'})
        input_path = Path(tempdir) / secure_filename(input_name or 'input.xlsx')
        template_path = Path(tempdir) / secure_filename(template_name or 'template.xlsx')
        input_path.write_bytes(input_bytes)
        template_path.write_bytes(template_bytes)
        progress('log', {'message': 'Uploaded files saved.'})

        output_path, row_count = process_workbooks(str(input_path), str(template_path), progress_callback=progress)

        progress('status', {
            'state': 'complete',
            'current_step': 'Complete',
            'rows_processed': row_count,
            'total_rows': row_count,
            'percent_complete': 100,
            'download_path': output_path,
            'download_name': Path(output_path).name,
        })
        progress('log', {'message': 'Output workbook ready.'})
    except Exception as exc:
        progress('status', {'state': 'error', 'current_step': 'Failed', 'error': str(exc), 'percent_complete': 100})
        progress('log', {'message': f'Error: {exc}'})


@app.get('/')
def index():
    return render_template_string(PAGE)


@app.post('/api/process')
def api_process():
    input_file = request.files.get('input_file')
    template_file = request.files.get('template_file')
    if not input_file or not template_file:
        return jsonify({'error': 'Please upload both the input workbook and the template workbook.'}), 400

    job_id = uuid.uuid4().hex
    with JOBS_LOCK:
        JOBS[job_id] = _new_job()
    _append_log(job_id, 'Files received. Starting background processing.')

    thread = threading.Thread(
        target=_process_job,
        args=(job_id, input_file.read(), input_file.filename, template_file.read(), template_file.filename),
        daemon=True,
    )
    thread.start()

    return jsonify({'job_id': job_id, 'status': _serialize_job(job_id)})


@app.get('/api/status/<job_id>')
def api_status(job_id: str):
    with JOBS_LOCK:
        if job_id not in JOBS:
            return jsonify({'error': 'Job not found.'}), 404
    return jsonify(_serialize_job(job_id))


@app.get('/download/<job_id>')
def download(job_id: str):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job:
            return 'Job not found.', 404
        download_path = job.get('download_path')
        download_name = job.get('download_name')
    if not download_path or not Path(download_path).exists():
        return 'Output not ready.', 404
    data = Path(download_path).read_bytes()
    return send_file(
        BytesIO(data),
        as_attachment=True,
        download_name=download_name,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', '5000')))
