"""Real HTTP integration check against the locally running app."""
import io
import json
from pathlib import Path
import time
import requests
import openpyxl

base = 'http://127.0.0.1:8765'
first = Path(r'C:\Users\darsh\Downloads\S24_310_001.pdf')
second = Path(r'C:\Users\darsh\Downloads\318_Maharajganj\318_Maharajganj\S24_318_001.pdf')
assert requests.get(base, timeout=10).status_code == 200
assert requests.post(base + '/api/jobs', timeout=10).status_code == 403
with first.open('rb') as a, second.open('rb') as b:
    response = requests.post(base + '/api/jobs', headers={'X-Chunavwala':'1'},
        data={'mode':'direct', 'english':'transliterate'},
        files=[('files', ('selected/part.pdf', a, 'application/pdf')),
               ('files', ('selected/nested/part.pdf', b, 'application/pdf')),
               ('files', ('selected/broken.pdf', b'%PDF-1.7\nbroken', 'application/pdf'))], timeout=30)
response.raise_for_status()
job = response.json()['job_id']
print('Job:', job, flush=True)
deadline = time.monotonic() + 300
last = None
while time.monotonic() < deadline:
    status = requests.get(base + '/api/jobs/' + job, timeout=10).json()
    if status['state'] != last:
        print(status['state'], status['message'], flush=True)
        last = status['state']
    if status['state'] in ['completed','completed_with_warnings','failed','cancelled']:
        break
    time.sleep(1)
else:
    raise AssertionError('Batch did not complete within five minutes')
assert status['state'] == 'completed_with_warnings', status
assert status['rows'] == 1784, status
assert status['files'][2]['state'] == 'failed'
response = requests.get(base + '/api/jobs/' + job + '/download/excel', timeout=20)
response.raise_for_status()
workbook = openpyxl.load_workbook(io.BytesIO(response.content), read_only=True)
sheet = workbook.active
# Some exporters omit optional worksheet dimension hints; count actual cells.
rows = list(sheet.iter_rows(values_only=True))
assert len(rows) == 1785
assert all(len(row) == 18 for row in rows)
assert rows[22][9] == 'महिमा चौधरी'
assert rows[22][16] == 'MAHIMA CHAUDHARI'
assert rows[922][0] == '0003'
assert requests.get(base + '/api/jobs/' + job + '/download/report', timeout=20).status_code == 200
print('PASS: real folder upload, nested duplicate filenames, 1,784 merged rows, Unicode, 18 columns, failed-file reporting, Excel and audit downloads.', flush=True)
