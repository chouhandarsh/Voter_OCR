"""Local web app. Start with start_chunavwala.ps1; never expose on a public host."""
from __future__ import annotations
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import threading
import time
import unicodedata
import uuid
from concurrent.futures import ThreadPoolExecutor

from fastapi import Body, FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from starlette.middleware.trustedhost import TrustedHostMiddleware

import corrections
import voter_links

ROOT = Path(__file__).resolve().parent
JOBS = ROOT / 'outputs' / 'chunavwala'
JOBS.mkdir(parents=True, exist_ok=True)
# Kept apart from the job folders, which are often cleared to free space.
DICTIONARY = ROOT / 'dictionary' / 'dictionary.json'
app = FastAPI(title='Chunavwala Converter', docs_url=None, redoc_url=None)
app.add_middleware(TrustedHostMiddleware, allowed_hosts=['127.0.0.1', 'localhost', 'testserver'])
executor = ThreadPoolExecutor(max_workers=1)
lock = threading.RLock()
processes = {}
cancelled = set()
folder_dialog = threading.Lock()


def save_json(path, value):
    temp = path.with_suffix('.tmp')
    temp.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding='utf-8')
    os.replace(temp, path)


def job_folder(job_id):
    if not re.fullmatch(r'[a-f0-9]{32}', job_id):
        raise HTTPException(404, 'Job not found')
    folder = JOBS / job_id
    if not (folder / 'status.json').is_file():
        # A named job keeps its ID in a small file, so its folder can have any name.
        folder = next((marker.parent for marker in JOBS.glob(f'*/{job_id}.job')), folder)
    if not (folder / 'status.json').is_file():
        raise HTTPException(404, 'Job not found')
    return folder


RESERVED_NAMES = {'CON', 'PRN', 'AUX', 'NUL', *(f'{device}{n}' for device in ('COM', 'LPT') for n in range(1, 10))}


def clean_name(name):
    """A name that Windows accepts for both a folder and a file. Empty means no name."""
    name = ' '.join(unicodedata.normalize('NFC', name).split())
    if re.search(r'[<>:"/\\|?*\x00-\x1f]', name):
        raise HTTPException(400, 'The name cannot contain any of these: < > : " / \\ | ? *')
    if name.endswith('.') or name.split('.')[0].strip().upper() in RESERVED_NAMES:
        raise HTTPException(400, f'Windows does not allow the name "{name}". Choose a different name.')
    if len(name) > 80:
        raise HTTPException(400, 'Use a name of 80 characters or fewer.')
    return name


def job_name(folder, job_id):
    marker = folder / f'{job_id}.job'
    return marker.read_text(encoding='utf-8') if marker.is_file() else ''


def free_folder(name):
    """Yield name, name (1), name (2) … inside the jobs folder."""
    yield JOBS / name
    for number in range(1, 10_000):
        yield JOBS / f'{name} ({number})'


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
    use_job_name(job_id)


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


@app.get('/voter')
def voter_page():
    return FileResponse(ROOT / 'web' / 'voter.html')


def code_version():
    """Changes when the program files loaded by this server change. The page itself is read from disk."""
    names = ('chunavwala_server.py', 'corrections.py', 'voter_links.py', 'voter_pdf_to_excel.py')
    return hashlib.sha1(b''.join((ROOT / name).read_bytes() for name in names)).hexdigest()[:16]


VERSION = code_version()


@app.get('/api/health')
def health():
    # An app that keeps running after an update has a newer page than server, and its edits fail.
    return {'app': 'Chunavwala Converter', 'ready': True, 'version': VERSION, 'outdated': code_version() != VERSION}


@app.post('/api/jobs')
def create_job(mode: str = Form(...), english: str = Form('transliterate'), name: str = Form(''),
               speed: str = Form('normal'),
               files: list[UploadFile] = File(...), template: UploadFile | None = File(None)):
    if mode not in ['direct', 'ocr'] or english not in ['transliterate', 'blank']:
        raise HTTPException(400, 'Choose Direct or OCR and a valid English-name setting.')
    if speed not in ['normal', 'fast']:
        raise HTTPException(400, 'Choose Fast or Normal speed.')
    if not files or len(files) > 2000:
        raise HTTPException(400, 'Select between 1 and 2,000 PDFs.')
    if any(not (f.filename or '').lower().endswith('.pdf') for f in files):
        raise HTTPException(400, 'Only PDF files can be converted.')
    if template and Path(template.filename or '').suffix.lower() not in ['.xlsx', '.csv']:
        raise HTTPException(400, 'The column template must be an XLSX or CSV file.')
    name = clean_name(name)
    job_id = uuid.uuid4().hex
    for folder in free_folder(name or job_id):
        try:
            folder.mkdir(parents=True)
            break
        except FileExistsError:
            continue
    (folder / 'inputs').mkdir()
    if name:
        (folder / f'{job_id}.job').write_text(name, encoding='utf-8')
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
        'mode': mode, 'speed': speed, 'english': english, 'template': template_path})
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
    result['name'] = job_name(folder, job_id)
    log = folder / 'worker.log'
    if log.exists():
        with log.open('rb') as stream:
            if stream.seek(max(0, log.stat().st_size - 12000)):
                stream.readline()
            result['log'] = stream.read().decode('utf-8', errors='replace')
    return result


def use_job_name(job_id):
    """Give the job folder its chosen name. While work is running, or a file is open in Excel, the
    folder cannot move; this is called again after each step and when the app starts."""
    with lock:
        folder = job_folder(job_id)
        name = job_name(folder, job_id)
        if not name or re.fullmatch(re.escape(name) + r'( \(\d+\))?', folder.name):
            return folder
        state = json.loads((folder / 'status.json').read_text(encoding='utf-8'))
        if (job_id in processes or state['state'] in ['queued', 'running', 'loading', 'exporting']
                or fix_state(folder)['state'] in FIX_ACTIVE):
            return folder
        target = next(path for path in free_folder(name) if not path.exists())
        for delay in (.1, .3, .6, 0):
            try:
                folder.rename(target)
                break
            except PermissionError:  # often a virus scan of a file that was just written
                time.sleep(delay)
        else:
            return folder
        state['output_folder'] = str(target)
        save_json(target / 'status.json', state)
        return target


@app.post('/api/jobs/{job_id}/name')
def rename_job(job_id: str, name: str = Body(..., embed=True)):
    name = clean_name(name)
    if not name:
        raise HTTPException(400, 'Enter a name.')
    with lock:
        (job_folder(job_id) / f'{job_id}.job').write_text(name, encoding='utf-8')
        return {'name': name, 'output_folder': str(use_job_name(job_id))}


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


def saved_folder():
    try:
        return json.loads((JOBS / 'settings.json').read_text(encoding='utf-8')).get('save_folder', '')
    except (OSError, ValueError):
        return ''


@app.get('/api/save-folder')
def get_save_folder():
    return {'folder': saved_folder()}


def ask_for_path(initial, *mode):
    """Open the Windows picker above the browser. Returns '' when the user cancels."""
    if not folder_dialog.acquire(blocking=False):
        raise HTTPException(409, 'A file or folder window is already open. Check behind your browser.')
    try:
        initial = initial if initial and Path(initial).is_dir() else str(Path.home() / 'Downloads')
        result = subprocess.run([sys.executable, str(ROOT / 'choose_folder.py'), initial, *mode],
            capture_output=True, text=True, encoding='utf-8', env=dict(os.environ, PYTHONIOENCODING='utf-8'),
            creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0)
        if result.returncode != 0:
            raise HTTPException(500, 'The selection window could not be opened.')
        chosen = json.loads(result.stdout)
        return str(Path(chosen)) if chosen else ''
    finally:
        folder_dialog.release()


@app.post('/api/save-folder/choose')
def choose_save_folder():
    current = saved_folder()
    if chosen := ask_for_path(current):
        current = chosen
        save_json(JOBS / 'settings.json', {'save_folder': current})
    return {'folder': current}


@app.post('/api/save-folder/clear')
def clear_save_folder():
    (JOBS / 'settings.json').unlink(missing_ok=True)
    return {'folder': ''}


def output_file(job_id, kind):
    folder = job_folder(job_id)
    current = json.loads((folder / 'status.json').read_text(encoding='utf-8'))
    allowed = {'excel': 'Chunavwala_Combined.xlsx', 'report': 'conversion_report.zip',
               'issues': 'conversion_issues.csv', 'log': 'worker.log',
               'fixed': 'Chunavwala_Combined_fixed.xlsx', 'changes': 'dictionary_changes.csv'}
    if kind not in allowed:
        raise HTTPException(404, 'Download not found')
    if kind not in ('log', 'fixed', 'changes') and kind not in current.get('downloads', {}):
        raise HTTPException(404, 'This output is not ready yet.')
    target = folder / allowed[kind]
    if not target.is_file():
        raise HTTPException(404, 'Output not found')
    return target


def saved_name(job_id, target, kind):
    name = job_name(target.parent, job_id)
    endings = {'excel': '.xlsx', 'fixed': '_fixed.xlsx', 'changes': '_changes.csv', 'issues': '_issues.csv',
               'report': '_report.zip', 'log': '_log.txt'}
    return name + endings[kind] if name else target.name


@app.get('/api/jobs/{job_id}/download/{kind}')
def download(job_id: str, kind: str):
    target = output_file(job_id, kind)
    return FileResponse(target, filename=saved_name(job_id, target, kind))


@app.post('/api/jobs/{job_id}/save/{kind}')
def save_to_folder(job_id: str, kind: str):
    source = output_file(job_id, kind)
    folder = saved_folder()
    if not folder:
        raise HTTPException(400, 'Choose a save folder first.')
    if not Path(folder).is_dir():
        raise HTTPException(400, f'The folder {folder} is not available. Choose a different folder.')
    wanted = Path(saved_name(job_id, source, kind))
    if name := job_name(source.parent, job_id):
        # A named conversion gets its own folder, so that its files stay together.
        folder = Path(folder) / name
        try:
            folder.mkdir(exist_ok=True)
        except OSError as error:
            raise HTTPException(400, f'Could not create the folder {folder}. {error.strerror}.')
    number = 0
    while True:
        # Never overwrite a workbook from an earlier conversion.
        name = f'{wanted.stem} ({number}){wanted.suffix}' if number else wanted.name
        destination = Path(folder) / name
        try:
            target = destination.open('xb')
        except FileExistsError:
            number += 1
            continue
        except OSError as error:
            raise HTTPException(400, f'Could not save to {folder}. {error.strerror}. Choose a different folder.')
        try:
            with target, source.open('rb') as stream:
                shutil.copyfileobj(stream, target)
        except OSError as error:
            destination.unlink(missing_ok=True)
            raise HTTPException(500, f'Could not save {name}. {error.strerror}.')
        return {'path': str(destination)}


# ---------------------------------------------------------------- compare, dictionary and fixes

FIX_ACTIVE = ('queued', 'running')


def fix_state(folder):
    path = folder / 'fix.json'
    state = json.loads(path.read_text(encoding='utf-8')) if path.is_file() else {'state': 'none', 'message': ''}
    state['fixed_ready'] = (folder / 'Chunavwala_Combined_fixed.xlsx').is_file()
    state['voters_ready'] = (folder / voter_links.INDEX).is_file()
    state['output_folder'] = str(folder)
    return state


def run_fix(job_id, task):
    folder = job_folder(job_id)
    environment = dict(os.environ, PYTHONUTF8='1', PYTHONIOENCODING='utf-8')
    error = 'The process stopped unexpectedly. See fix.log in the job folder.'
    try:
        with (folder / 'fix.log').open('w', encoding='utf-8') as log:
            subprocess.run([sys.executable, '-u', str(ROOT / 'fix_worker.py'), str(folder), task,
                            str(DICTIONARY)], cwd=ROOT, env=environment, stdout=log,
                           stderr=subprocess.STDOUT, creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0)
    except Exception as failure:
        error = str(failure)
    state = json.loads((folder / 'fix.json').read_text(encoding='utf-8'))
    if state['state'] in FIX_ACTIVE:
        state.update(state='failed', message=error)
        save_json(folder / 'fix.json', state)
    use_job_name(job_id)


def start_fix(job_id, task, **changes):
    folder = job_folder(job_id)
    if not (folder / 'Chunavwala_Combined.xlsx').is_file():
        raise HTTPException(400, 'Convert the PDFs first. This job has no finished Excel.')
    with lock:
        state = fix_state(folder)
        if state['state'] in FIX_ACTIVE:
            raise HTTPException(409, 'A comparison or fix is already running for this Excel.')
        for key in ('fixed_ready', 'voters_ready', 'output_folder'):
            state.pop(key)
        state.update(state='queued', task=task, message='Waiting to start', **changes)
        save_json(folder / 'fix.json', state)
    # The conversion queue is shared, so that two large workbooks are never in memory together.
    executor.submit(run_fix, job_id, task)
    return state


@app.post('/api/choose-mdb')
def choose_mdb():
    settings = JOBS / 'mdb_settings.json'
    try:
        initial = json.loads(settings.read_text(encoding='utf-8')).get('folder', '')
    except (OSError, ValueError):
        initial = ''
    chosen = ask_for_path(initial, 'mdb')
    if chosen:
        save_json(settings, {'folder': str(Path(chosen).parent)})
    return {'path': chosen}


@app.get('/api/jobs/{job_id}/fix')
def get_fix(job_id: str):
    return fix_state(job_folder(job_id))


@app.get('/api/jobs/{job_id}/suggestions')
def get_suggestions(job_id: str):
    path = job_folder(job_id) / 'suggestions.json'
    found = json.loads(path.read_text(encoding='utf-8')) if path.is_file() else []
    # Earlier comparisons also listed words that the MDB only spells differently.
    return {'suggestions': [item for item in found if item['where'] == corrections.SAFE]}


def voter_index(folder):
    index = folder / voter_links.INDEX
    if not index.is_file():
        raise HTTPException(400, 'The voter details are not ready yet. Refresh the page to prepare them.')
    return index


def input_pdfs(folder):
    """PDF name -> the copy kept in the job folder. The folder can be renamed, so saved paths are not used."""
    try:
        files = json.loads((folder / 'manifest.json').read_text(encoding='utf-8'))['files']
    except (OSError, ValueError, KeyError):
        return {}
    return {item['name']: folder / 'inputs' / re.split(r'[\\/]', item['path'])[-1] for item in files}


def voter_reply(voter, pdfs, place=None):
    copy = pdfs.get(voter['pdf'])
    page = str(voter['Page'] or '')
    reply = {'row': voter['row'], 'epic': voter['epic'], 'in_mdb': voter['in_mdb'], 'name': voter['NirvachakName'],
             'relative': voter['RelativeName'], 'house': voter['House'], 'age': voter['Age'], 'part': voter['Part'],
             'serial': voter['SerialNo'], 'page': int(page) if page.isdecimal() else None,
             'pdf': voter['pdf'] and voter['pdf'].split('/')[-1], 'pdf_ready': bool(copy and copy.is_file())}
    if place:
        _, field, mdb = place
        reply.update(mdb=mdb, address=voter[field] if field in corrections.SCOPES['address'] else None)
    return reply


places_lock = threading.Lock()
places = {'index': None, 'found': {}}


def word_places(folder):
    """Correction ID -> its voters, for the words on the page. A word is searched once for each list of voters."""
    index = voter_index(folder)
    path = folder / 'suggestions.json'
    found = json.loads(path.read_text(encoding='utf-8')) if path.is_file() else []
    entries = {item['id']: item for item in found if item['where'] == corrections.SAFE}
    entries.update((entry['id'], entry) for entry in read_dictionary())
    key = (str(index), index.stat().st_mtime_ns)
    with places_lock:
        if places['index'] != key:
            places.update(index=key, found={})
        new = [entry for entry in entries.values() if (entry['id'], entry['where']) not in places['found']]
        if new:
            known = folder / 'compare_rows.json'
            known = json.loads(known.read_text(encoding='utf-8')) if known.is_file() else {}
            result = corrections.find_words(index, new, known)
            places['found'].update(((entry['id'], entry['where']), result[entry['id']]) for entry in new)
        return index, {key: places['found'][key, entry['where']] for key, entry in entries.items()}


@app.get('/api/jobs/{job_id}/word-places')
def get_word_places(job_id: str):
    """How many voters have each word, and where to find the first one."""
    folder = job_folder(job_id)
    index, found = word_places(folder)
    found = {key: item for key, item in found.items() if item['voters']}
    voters, pdfs = voter_links.voters_by_id(index, [item['voters'][0][0] for item in found.values()]), input_pdfs(folder)
    return {'words': {key: {'count': item['count'], 'voter': voter_reply(voters[item['voters'][0][0]], pdfs)}
                      for key, item in found.items()}}


@app.get('/api/jobs/{job_id}/word-voters')
def get_word_voters(job_id: str, word: str, offset: int = 0):
    """The voters who have one word, 25 at a time."""
    folder = job_folder(job_id)
    index, found = word_places(folder)
    if word not in found:
        raise HTTPException(404, 'This word is no longer in the list. Refresh the page.')
    offset = max(0, offset)
    listed = found[word]['voters'][offset:offset + 25]
    voters, pdfs = voter_links.voters_by_id(index, [place[0] for place in listed]), input_pdfs(folder)
    return {'voters': [voter_reply(voters[place[0]], pdfs, place) for place in listed],
            'more': offset + 25 < len(found[word]['voters'])}


@app.post('/api/jobs/{job_id}/voters')
def prepare_voters(job_id: str):
    """Prepare the voter details for a conversion that was finished before the page listed voters."""
    state = fix_state(job_folder(job_id))
    return start_fix(job_id, 'voters', previous_message=state['message'] if state['state'] == 'done' else '')


@app.get('/api/jobs/{job_id}/pdf')
def open_pdf(job_id: str, row: int):
    """The PDF of one Excel row. The page adds #page=… so that the browser opens the right page."""
    folder = job_folder(job_id)
    voter = voter_links.voters_by_id(voter_index(folder), [row - 2]).get(row - 2)
    target = voter and input_pdfs(folder).get(voter['pdf'])
    if not target or not target.is_file():
        raise HTTPException(404, 'This PDF is no longer in the conversion folder. Open it from your own PDF folder.')
    return FileResponse(target, media_type='application/pdf', filename=voter['pdf'].split('/')[-1],
                        content_disposition_type='inline')


def read_mdb_voter(mdb, epic):
    try:
        result = subprocess.run([sys.executable, str(ROOT / 'voter_links.py'), str(mdb), epic], cwd=ROOT,
            capture_output=True, text=True, encoding='utf-8', timeout=90,
            creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0)
        reply = json.loads(result.stdout)
    except subprocess.TimeoutExpired:
        raise HTTPException(500, 'The MDB file took too long to answer. Try again.')
    except ValueError:
        raise HTTPException(500, 'The MDB file could not be read.')
    if 'error' in reply:
        raise HTTPException(500, reply['error'])
    return reply


# Label, Excel column, MDB columns, and the form in which the two must be the same. Details without
# one can change between two rolls, so they are shown but not marked as different.
VOTER_DETAILS = (
    ('Name', 'NirvachakName', ('FM_NAME_V1', 'LASTNAME_V1'), corrections.normal),
    ('Father or husband', 'RelativeName', ('RLN_FM_NM_V1', 'RLN_L_NM_V1'), corrections.normal),
    ('House number', 'House', ('C_HOUSE_NO_V1',), corrections.house_key),
    ('Age', 'Age', ('AGE',), None), ('Gender', 'Gender', ('GENDER',), None),
    ('Part number', 'Part', ('PART_NO',), None), ('Serial number', 'SerialNo', ('SLNOINPART',), None),
    ('Section', 'Section', ('SECTION_NAME_V1',), None),
    ('Polling station', 'Booth', ('PART_NAME_V1', 'PSBUILDING_NAME_V1'), None))
GENDERS = {'M': 'पुरुष', 'F': 'महिला'}


@app.get('/api/jobs/{job_id}/voter')
def get_voter(job_id: str, epic: str):
    folder = job_folder(job_id)
    epic = corrections.normal(epic).upper()
    if not 1 <= len(epic) <= 50:
        raise HTTPException(400, 'Enter a voter ID.')
    compared = fix_state(folder).get('compared')
    if not compared:
        raise HTTPException(400, 'Compare this Excel with an MDB first.')
    mdb = Path(compared['mdb'])
    if not mdb.is_file():
        raise HTTPException(404, f'The MDB file is no longer at {mdb}. Put it back, or compare with it again.')
    index = folder / voter_links.INDEX
    excel = voter_links.voters_with_epic(index, epic) if index.is_file() else []
    pdfs = input_pdfs(folder)
    found = read_mdb_voter(mdb, epic)
    details, records = [], [{key.upper(): value for key, value in record.items()} for record in found['records']]
    for label, column, columns, form in VOTER_DETAILS:
        ours = [voter.get(column) for voter in excel]
        joiner = ', ' if label == 'Polling station' else ' '
        theirs = [joiner.join(dict.fromkeys(str(record[name]).strip() for name in columns
                                            if record.get(name) not in (None, ''))) for record in records]
        if label == 'Gender':
            theirs = [GENDERS.get(value, value) for value in theirs]
        details.append({'label': label, 'excel': ours, 'mdb': theirs, 'different': bool(
            form and ours and theirs and len({form(value) for value in ours + theirs}) > 1)})
    return {'epic': epic, 'name': next(iter(details[0]['mdb'] + details[0]['excel']), ''), 'mdb_file': mdb.name,
            'mdb_path': str(mdb), 'table': found['table'], 'excel_ready': index.is_file(), 'details': details,
            'different': any(item['different'] for item in details),
            'excel': [voter_reply(voter, pdfs) for voter in excel], 'mdb': records}


@app.post('/api/jobs/{job_id}/compare')
def compare_job(job_id: str, path: str = Body(..., embed=True)):
    mdb = Path(path)
    if mdb.suffix.lower() not in ('.mdb', '.accdb') or not mdb.is_file():
        raise HTTPException(400, 'Choose an MDB or ACCDB file that exists on this computer.')
    return start_fix(job_id, 'compare', mdb=str(mdb))


@app.post('/api/jobs/{job_id}/apply')
def apply_dictionary(job_id: str):
    read_dictionary()  # report a damaged file here, before the work starts
    return start_fix(job_id, 'apply')


def read_dictionary():
    try:
        return corrections.load_dictionary(DICTIONARY)
    except (OSError, ValueError, KeyError) as error:
        raise HTTPException(500, f'The dictionary file could not be read: {DICTIONARY}. {error}')


def dictionary_reply(entries):
    ordered = sorted(entries, key=lambda entry: -entry['added_at'])
    return {'entries': ordered, 'revision': corrections.revision(entries)}


@app.get('/api/dictionary')
def get_dictionary():
    return dictionary_reply(read_dictionary())


@app.post('/api/dictionary/add')
def add_to_dictionary(entries: list[dict] = Body(..., embed=True)):
    if not 1 <= len(entries) <= 50_000:
        raise HTTPException(400, 'Select at least one correction.')
    try:
        new = [corrections.make_entry(entry.get('scope'), entry.get('wrong'), entry.get('correct'),
                                      entry.get('where', corrections.ALL), entry.get('reason', 'Added by hand'))
               for entry in entries]
    except ValueError as error:
        raise HTTPException(400, str(error))
    with lock:
        merged = corrections.add_entries(read_dictionary(), new)
        corrections.save_dictionary(DICTIONARY, merged)
    return dictionary_reply(merged)


@app.post('/api/dictionary/update')
def update_dictionary(key: str = Body(..., alias='id'), wrong: str = Body(...), correct: str = Body(...)):
    with lock:
        try:
            entries, entry = corrections.edit_entry(read_dictionary(), key, wrong, correct)
        except ValueError as error:
            raise HTTPException(400, str(error))
        corrections.save_dictionary(DICTIONARY, entries)
    return {**dictionary_reply(entries), 'entry': entry}


@app.post('/api/dictionary/delete')
def delete_from_dictionary(ids: list[str] = Body(..., embed=True)):
    with lock:
        current, removed = read_dictionary(), set(ids)
        remaining = [entry for entry in current if entry['id'] not in removed]
        if len(remaining) < len(current):
            shutil.copyfile(DICTIONARY, DICTIONARY.with_name('dictionary_before_last_delete.json'))
        corrections.save_dictionary(DICTIONARY, remaining)
    return dictionary_reply(remaining)


app.mount('/static', StaticFiles(directory=ROOT / 'web'), name='static')

def recover_jobs():
    # A server restart must not present orphaned jobs as running forever.
    for path in JOBS.glob('*/status.json'):
        previous = json.loads(path.read_text(encoding='utf-8'))
        if previous['state'] in ['queued', 'running', 'loading', 'exporting']:
            previous.update(state='failed', message='The local app was restarted. Start a new conversion.',
                finished_at=time.time())
            save_json(path, previous)
    for path in JOBS.glob('*/fix.json'):
        previous = json.loads(path.read_text(encoding='utf-8'))
        if previous['state'] in FIX_ACTIVE:
            previous.update(state='failed', message='The local app was restarted. Start this step again.')
            save_json(path, previous)
    for path in list(JOBS.glob('*/*.job')):
        if (path.parent / 'status.json').is_file():
            use_job_name(path.stem)

if __name__ == '__main__':
    import uvicorn
    recover_jobs()
    uvicorn.run(app, host='127.0.0.1', port=8765, log_level='warning')
