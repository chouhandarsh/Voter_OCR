from contextlib import redirect_stdout
import csv
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from fastapi.testclient import TestClient
import chunavwala_server as server
import chunavwala_worker as worker


class AppTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(dir=server.ROOT / 'tmp')
        self.root = Path(self.temp.name)
        self.jobs = patch.object(server, 'JOBS', self.root)
        self.jobs.start()
        self.submit = patch.object(server.executor, 'submit')
        self.submit.start()
        self.client = TestClient(server.app)

    def tearDown(self):
        self.client.close()
        self.submit.stop()
        self.jobs.stop()
        self.temp.cleanup()

    def post(self, **kwargs):
        return self.client.post('/api/jobs', headers={'X-Chunavwala':'1'}, **kwargs)

    def test_validation_and_local_request_guard(self):
        response = self.client.get('/')
        self.assertEqual(response.status_code, 200)
        self.assertIn('id="processing-log" open', response.text)
        self.assertEqual(self.client.post('/api/jobs').status_code, 403)
        self.assertEqual(self.post(data={'mode':'wrong'}, files={'files':('a.pdf',b'%PDF-1.7')}).status_code,400)
        self.assertEqual(self.post(data={'mode':'direct'}, files={'files':('a.exe',b'%PDF-1.7')}).status_code,400)
        self.assertEqual(self.post(data={'mode':'direct'}, files={'files':('a.pdf',b'bad')}).status_code,400)

    def test_upload_paths_and_cancel_queued_job(self):
        response = self.post(data={'mode':'direct'}, files=[('files',('../../outside.pdf',b'%PDF-1.7'))])
        self.assertEqual(response.status_code,200,response.text)
        job = response.json()['job_id']
        manifest = json.loads((self.root/job/'manifest.json').read_text(encoding='utf-8'))
        self.assertEqual(Path(manifest['files'][0]['path']).parent, self.root/job/'inputs')
        self.assertEqual(self.client.get(f'/api/jobs/{job}/download/excel').status_code,404)
        response = self.client.post(f'/api/jobs/{job}/cancel',headers={'X-Chunavwala':'1'})
        self.assertEqual(response.status_code,200)
        self.assertEqual(self.client.get(f'/api/jobs/{job}').json()['state'],'cancelled')

    def test_save_to_selected_folder(self):
        headers = {'X-Chunavwala': '1'}
        job = self.post(data={'mode':'direct'}, files={'files':('a.pdf',b'%PDF-1.7')}).json()['job_id']
        url = f'/api/jobs/{job}/save/excel'
        self.assertEqual(self.client.post(url).status_code, 403)
        self.assertEqual(self.client.post(url, headers=headers).status_code, 404)
        status_path = self.root / job / 'status.json'
        status = json.loads(status_path.read_text(encoding='utf-8'))
        status['downloads'] = {'excel': 'Chunavwala_Combined.xlsx'}
        server.save_json(status_path, status)
        (self.root / job / 'Chunavwala_Combined.xlsx').write_bytes(b'workbook')
        self.assertEqual(self.client.post(url, headers=headers).status_code, 400)
        chosen = self.root / 'मतदाता'
        chosen.mkdir()
        def choose(answer):
            result = server.subprocess.CompletedProcess([], 0, stdout=json.dumps(answer))
            with patch.object(server.subprocess, 'run', return_value=result):
                return self.client.post('/api/save-folder/choose', headers=headers).json()['folder']
        self.assertEqual(choose(chosen.as_posix()), str(chosen))
        self.assertEqual(choose(''), str(chosen))  # Cancelling keeps the earlier choice.
        self.assertEqual(self.client.get('/api/save-folder').json()['folder'], str(chosen))
        for name in ['Chunavwala_Combined.xlsx', 'Chunavwala_Combined (1).xlsx']:
            self.assertEqual(self.client.post(url, headers=headers).json()['path'], str(chosen / name))
            self.assertEqual((chosen / name).read_bytes(), b'workbook')
        for path in chosen.iterdir():
            path.unlink()
        chosen.rmdir()
        self.assertEqual(self.client.post(url, headers=headers).status_code, 400)
        self.client.post('/api/save-folder/clear', headers=headers)
        self.assertEqual(self.client.get('/api/save-folder').json()['folder'], '')

    def test_named_conversion(self):
        headers = {'X-Chunavwala': '1'}
        def convert(name):
            return self.post(data={'mode': 'direct', 'name': name}, files={'files': ('a.pdf', b'%PDF-1.7')})
        for wrong in ['a/b', '..', 'what?', 'CON', 'nul.txt', 'x' * 81]:
            self.assertEqual(convert(wrong).status_code, 400, wrong)
        self.assertEqual(list(self.root.iterdir()), [])
        first, second = convert('  बस्ती  310 ').json()['job_id'], convert('बस्ती 310').json()['job_id']
        folder = self.root / 'बस्ती 310'
        self.assertEqual(server.job_folder(first), folder)
        self.assertEqual(server.job_folder(second), self.root / 'बस्ती 310 (1)')
        self.assertEqual(self.client.get(f'/api/jobs/{first}').json()['name'], 'बस्ती 310')

        def rename(job, name):
            return self.client.post(f'/api/jobs/{job}/name', headers=headers, json={'name': name})
        self.assertEqual(Path(rename(first, 'AC 310').json()['output_folder']), folder)  # still queued, so it stays
        status = json.loads((folder / 'status.json').read_text(encoding='utf-8'))
        status.update(state='completed', downloads={'excel': 'Chunavwala_Combined.xlsx'})
        server.save_json(folder / 'status.json', status)
        (folder / 'Chunavwala_Combined.xlsx').write_bytes(b'workbook')
        self.assertEqual(rename(first, 'bad:name').status_code, 400)
        self.assertEqual(rename(first, ' ').status_code, 400)
        moved = self.root / 'AC 310 Basti'
        self.assertEqual(Path(rename(first, 'AC 310 Basti').json()['output_folder']), moved)
        self.assertFalse(folder.exists())
        self.assertEqual(self.client.get(f'/api/jobs/{first}').json()['output_folder'], str(moved))
        response = self.client.get(f'/api/jobs/{first}/download/excel')
        self.assertIn('AC%20310%20Basti.xlsx', response.headers['content-disposition'].replace('AC 310 Basti.xlsx', 'AC%20310%20Basti.xlsx'))
        chosen = self.root / 'chosen'
        chosen.mkdir()
        with patch.object(server, 'saved_folder', return_value=str(chosen)):
            for name in ['AC 310 Basti.xlsx', 'AC 310 Basti (1).xlsx']:
                reply = self.client.post(f'/api/jobs/{first}/save/excel', headers=headers)
                self.assertEqual(reply.json()['path'], str(chosen / 'AC 310 Basti' / name))

    def test_name_can_be_added_to_an_earlier_conversion(self):
        job = self.post(data={'mode': 'direct'}, files={'files': ('a.pdf', b'%PDF-1.7')}).json()['job_id']
        path = self.root / job / 'status.json'
        server.save_json(path, {**json.loads(path.read_text(encoding='utf-8')), 'state': 'completed'})
        reply = self.client.post(f'/api/jobs/{job}/name', headers={'X-Chunavwala': '1'}, json={'name': 'पुराना'})
        self.assertEqual(Path(reply.json()['output_folder']), self.root / 'पुराना')
        self.assertEqual(self.client.get(f'/api/jobs/{job}').json()['name'], 'पुराना')

    def test_ocr_failure_never_exports_direct_text(self):
        response = self.post(data={'mode':'ocr'},files={'files':('a.pdf',b'%PDF-1.7\nbroken')})
        folder = self.root/response.json()['job_id']
        with patch.object(worker.converter,'HindiOCR',side_effect=RuntimeError('Model unavailable')):
            self.assertEqual(worker.run(folder),1)
        status = json.loads((folder/'status.json').read_text(encoding='utf-8'))
        self.assertEqual(status['state'],'failed')
        self.assertIn('Model unavailable', status['message'])
        self.assertEqual(set(status['downloads']), {'issues'})
        self.assertFalse((folder/'Chunavwala_Combined.xlsx').exists())

    def test_issue_report_survives_excel_export_failure(self):
        with worker.pymupdf.open() as pdf:
            pdf.new_page()
            content = pdf.tobytes()
        response = self.post(data={'mode': 'direct'}, files={'files': ('example.pdf', content)})
        self.assertEqual(response.status_code, 200)
        job = response.json()['job_id']
        values = dict.fromkeys(worker.converter.HEADERS)
        values.update(Page='0001', Data='0003', SerialNo=42)
        result = {
            'records': [{'values': values, 'audit': {
                'page': 1, 'card': 3, 'fields': {}, 'pdf_lines': ['42'],
                'review_reasons': ['Epic:missing', 'ocr_not_run'],
            }}],
            'issues': ['box_4_has_no_recognized_identity'],
        }
        def check_live_log_then_fail(*args):
            live = self.client.get(f'/api/jobs/{job}').json()
            self.assertEqual(live['state'], 'exporting')
            self.assertGreater(live['started_at'], 0)
            self.assertNotIn('finished_at', live)
            self.assertIn('Converting [1/1] example.pdf', live['log'])
            self.assertIn('CHECK [1/1] example.pdf. 1 rows extracted.', live['log'])
            self.assertIn('Writing and verifying 1 rows in Excel', live['log'])
            self.assertEqual(self.client.get(f'/api/jobs/{job}/download/log').status_code, 200)
            raise RuntimeError('Writer stopped')

        log_path = self.root / job / 'worker.log'
        with (log_path.open('w', encoding='utf-8') as log, redirect_stdout(log),
              patch.object(worker.converter, 'process_page', return_value=result),
              patch.object(worker.converter, 'export_excel', side_effect=check_live_log_then_fail)):
            self.assertEqual(worker.run(self.root / job), 1)

        status = self.client.get(f'/api/jobs/{job}').json()
        self.assertEqual(status['state'], 'failed')
        self.assertIn('Excel export failed', status['message'])
        self.assertIn('Excel export failed. RuntimeError: Writer stopped', status['log'])
        self.assertGreaterEqual(status['finished_at'], status['started_at'])
        self.assertEqual(status['files'][0]['issue_count'], 3)
        self.assertEqual(self.client.get(f'/api/jobs/{job}/download/excel').status_code, 404)
        response = self.client.get(f'/api/jobs/{job}/download/issues')
        self.assertEqual(response.status_code, 200)
        issues = list(csv.DictReader(io.StringIO(response.content.decode('utf-8-sig'))))
        skipped, missing, _, batch_failure = issues
        self.assertEqual((skipped['PDF'], skipped['Page'], skipped['Card']), ('example.pdf', '1', '4'))
        self.assertIn('Card skipped', skipped['Reason'])
        self.assertEqual((missing['Card'], missing['SerialNo'], missing['Field']), ('3', '42', 'Voter ID (EPIC)'))
        self.assertIn('No supported voter ID', missing['Reason'])
        self.assertIn('Excel export failed', batch_failure['Reason'])


if __name__ == '__main__':
    unittest.main(verbosity=2)
