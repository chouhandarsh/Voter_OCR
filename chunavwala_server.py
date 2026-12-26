"""Local web app. Start with start_chunavwala.ps1; never expose on a public host."""
from __future__ import annotations
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import threading
import time
import uuid
from concurrent.futures import ThreadPoolExecutor

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from starlette.middleware.trustedhost import TrustedHostMiddleware

ROOT = Path(__file__).resolve().parent
JOBS = ROOT / 'outputs' / 'chunavwala'
JOBS.mkdir(parents=True, exist_ok=True)
app = FastAPI(title='Chunavwala Converter', docs_url=None, redoc_url=None)
app.add_middleware(TrustedHostMiddleware, allowed_hosts=['127.0.0.1', 'localhost', 'testserver'])
executor = ThreadPoolExecutor(max_workers=1)
lock = threading.RLock()
processes = {}
cancelled = set()


def save_json(path, value):
    temp = path.with_suffix('.tmp')
    temp.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding='utf-8')
    os.replace(temp, path)


def job_folder(job_id):
    if not re.fullmatch(r'[a-f0-9]{32}', job_id):
        raise HTTPException(404, 'Job not found')
    folder = JOBS / job_id
    if not (folder / 'status.json').is_file():
        raise HTTPException(404, 'Job not found')
    return folder


def run_job(job_id):
    folder = job_folder(job_id)
    with lock:
        if job_id in cancelled:
            return
        environment = dict(os.environ, PYTHONUTF8='1', PYTHONIOENCODING='utf-8')
        log = (folder / 'worker.log').open('w', encoding='utf-8')
        try:
            process = subprocess.Popen([sys.executable, '-u', str(ROOT / 'chunavwala_worker.py'), str(folder)],
                cwd=ROOT, env=environment, stdout=log, stderr=subprocess.STDOUT,
                creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0)
        except Exception as error:
            status = json.loads((folder / 'status.json').read_text(encoding='utf-8'))
            status.update(state='failed', message=str(error), finished_at=time.time())
            print(f'{time.strftime("%H:%M:%S")} Conversion could not start. {error}', file=log, flush=True)
            save_json(folder / 'status.json', status)
            log.close()
            return
        processes[job_id] = process
    process.wait()
    log.close()
    with lock:
        processes.pop(job_id, None)
        status = json.loads((folder / 'status.json').read_text(encoding='utf-8'))
        final_message = None
        if job_id in cancelled:
            status['state'] = 'cancelled'
            final_message = 'Conversion stopped. Select the folder to start a new run.'
        elif process.returncode != 0 and status['state'] not in ['failed', 'cancelled']:
            status['state'] = 'failed'
            final_message = f'Conversion process stopped unexpectedly (exit code {process.returncode}).'
        if final_message:
            status.update(message=final_message, finished_at=time.time())
            with (folder / 'worker.log').open('a', encoding='utf-8') as stream:
                print(f'{time.strftime("%H:%M:%S")} {final_message}', file=stream)
        save_json(folder / 'status.json', status)


@app.middleware('http')
async def local_requests(request: Request, call_next):
    if request.method == 'POST' and request.headers.get('x-chunavwala') != '1':
        from fastapi.responses import JSONResponse
        return JSONResponse({'detail': 'Use the local Chunavwala interface.'}, status_code=403)
    response = await call_next(request)
    response.headers['X-Content-Type-Options'] = 'nosniff'
    response.headers['Cache-Control'] = 'no-store'
    return response


@app.get('/')
def index():
    return FileResponse(ROOT / 'web' / 'index.html')


@app.get('/api/health')
def health():
    return {'app': 'Chunavwala Converter', 'ready': True}


@app.post('/api/jobs')
def create_job(mode: str = Form(...), english: str = Form('transliterate'),
               files: list[UploadFile] = File(...), template: UploadFile | None = File(None)):
    if mode not in ['direct', 'ocr'] or english not in ['transliterate', 'blank']:
        raise HTTPException(400, 'Choose Direct or OCR and a valid English-name setting.')
    if not files or len(files) > 2000:
        raise HTTPException(400, 'Select between 1 and 2,000 PDFs.')
    if any(not (f.filename or '').lower().endswith('.pdf') for f in files):
        raise HTTPException(400, 'Only PDF files can be converted.')
    if template and Path(template.filename or '').suffix.lower() not in ['.xlsx', '.csv']:
        raise HTTPException(400, 'The column template must be an XLSX or CSV file.')
    job_id = uuid.uuid4().hex
    folder = JOBS / job_id
    (folder / 'inputs').mkdir(parents=True)
    total_bytes = 0
    def store(upload, destination):
        nonlocal total_bytes
        size = 0
        with destination.open('wb') as target:
            while chunk := upload.file.read(1024 * 1024):
                size += len(chunk)
                total_bytes += len(chunk)
                if total_bytes > 4 * 1024**3:
                    raise HTTPException(413, 'This batch exceeds 4 GB. Choose a smaller folder.')
                target.write(chunk)
        return size
    manifest_files = []
    for index, upload in enumerate(files):
        destination = folder / 'inputs' / f'{index:05d}.pdf'
        size = store(upload, destination)
        with destination.open('rb') as stream:
            if b'%PDF-' not in stream.read(1024):
                raise HTTPException(400, f'{upload.filename} is not a valid PDF file.')
        manifest_files.append({'name': upload.filename, 'path': str(destination), 'size': size})
    template_path = None
    if template:
        destination = folder / ('template' + Path(template.filename).suffix.lower())
        store(template, destination)
        template_path = str(destination)
    save_json(folder / 'manifest.json', {'job_id': job_id, 'files': manifest_files,
        'mode': mode, 'english': english, 'template': template_path})
    save_json(folder / 'status.json', {'job_id': job_id, 'state': 'queued', 'mode': mode,
        'message': 'Waiting to start', 'files': [{'name': item['name'], 'state': 'queued', 'rows': 0} for item in manifest_files],
        'total_files': len(files), 'finished_files': 0, 'total_pages': 0, 'finished_pages': 0,
        'rows': 0, 'review_rows': 0, 'downloads': {}, 'output_folder': str(folder)})
    executor.submit(run_job, job_id)
    return {'job_id': job_id}


@app.get('/api/jobs/{job_id}')
def status(job_id: str):
    folder = job_folder(job_id)
    result = json.loads((folder / 'status.json').read_text(encoding='utf-8'))
    log = folder / 'worker.log'
    if log.exists():
        with log.open('rb') as stream:
            if stream.seek(max(0, log.stat().st_size - 12000)):
                stream.readline()
            result['log'] = stream.read().decode('utf-8', errors='replace')
    return result


@app.post('/api/jobs/{job_id}/cancel')
def cancel(job_id: str):
    folder = job_folder(job_id)
    with lock:
        current = json.loads((folder / 'status.json').read_text(encoding='utf-8'))
        if current['state'] not in ['queued', 'running', 'loading', 'exporting']:
            return {'state': current['state']}
        cancelled.add(job_id)
        process = processes.get(job_id)
        if process:
            if os.name == 'nt':
                subprocess.run(['taskkill', '/PID', str(process.pid), '/T', '/F'],
                               capture_output=True, creationflags=subprocess.CREATE_NO_WINDOW)
            else:
                process.terminate()
        else:
            current.update(state='cancelled', message='Conversion cancelled.', finished_at=time.time())
            save_json(folder / 'status.json', current)
    return {'state': 'cancelling'}


@app.get('/api/jobs/{job_id}/download/{kind}')
def download(job_id: str, kind: str):
    folder = job_folder(job_id)
    current = json.loads((folder / 'status.json').read_text(encoding='utf-8'))
    allowed = {'excel': 'Chunavwala_Combined.xlsx', 'report': 'conversion_report.zip',
               'issues': 'conversion_issues.csv', 'log': 'worker.log'}
    if kind not in allowed:
        raise HTTPException(404, 'Download not found')
    if kind != 'log' and kind not in current.get('downloads', {}):
        raise HTTPException(404, 'This output is not ready yet.')
    target = folder / allowed[kind]
    if not target.is_file():
        raise HTTPException(404, 'Output not found')
    return FileResponse(target, filename=target.name)


app.mount('/static', StaticFiles(directory=ROOT / 'web'), name='static')

def recover_jobs():
    # A server restart must not present orphaned jobs as running forever.
    for path in JOBS.glob('*/status.json'):
        previous = json.loads(path.read_text(encoding='utf-8'))
        if previous['state'] in ['queued', 'running', 'loading', 'exporting']:
            previous.update(state='failed', message='The local app was restarted. Start a new conversion.',
                finished_at=time.time())
            save_json(path, previous)

if __name__ == '__main__':
    import uvicorn
    recover_jobs()
    uvicorn.run(app, host='127.0.0.1', port=8765, log_level='warning')
