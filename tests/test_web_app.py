from concurrent.futures import ThreadPoolExecutor
from contextlib import redirect_stdout
import csv
import io
import json
from pathlib import Path
import sys
import tempfile
import time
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

    def test_name_given_while_work_is_running_is_used_afterwards(self):
        headers = {'X-Chunavwala': '1'}
        job = self.post(data={'mode': 'direct'}, files={'files': ('a.pdf', b'%PDF-1.7')}).json()['job_id']
        path = self.root / job / 'status.json'
        server.save_json(path, {**json.loads(path.read_text(encoding='utf-8')), 'state': 'completed'})
        (self.root / job / 'Chunavwala_Combined.xlsx').write_bytes(b'workbook')
        server.save_json(self.root / job / 'fix.json', {'state': 'running', 'message': ''})
        reply = self.client.post(f'/api/jobs/{job}/name', headers=headers, json={'name': 'basti_sadar'}).json()
        self.assertEqual((reply['name'], Path(reply['output_folder'])), ('basti_sadar', self.root / job))
        def finish(command, **_):
            server.save_json(Path(command[3]) / 'fix.json', {'state': 'done', 'message': ''})
        with patch.object(server.subprocess, 'run', side_effect=finish):
            server.run_fix(job, 'apply')
        self.assertEqual(server.job_folder(job), self.root / 'basti_sadar')
        self.assertEqual(self.client.get(f'/api/jobs/{job}/fix').json()['output_folder'], str(self.root / 'basti_sadar'))
        # Saving the same name again must not add a number.
        self.client.post(f'/api/jobs/{job}/name', headers=headers, json={'name': 'basti_sadar'})
        self.assertEqual(server.job_folder(job), self.root / 'basti_sadar')
        # If the app was closed before the folder could move, it moves at the next start.
        (self.root / 'basti_sadar').rename(self.root / job)
        server.recover_jobs()
        self.assertEqual(server.job_folder(job), self.root / 'basti_sadar')

    def test_health_reports_an_app_older_than_its_files(self):
        self.assertFalse(self.client.get('/api/health').json()['outdated'])
        with patch.object(server, 'VERSION', 'older'):
            self.assertTrue(self.client.get('/api/health').json()['outdated'])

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

    def convert(self, speed, count=9):
        """Run a real conversion of small PDFs. The page text is the voter's name; PDF 5 is damaged."""
        files = []
        for number in range(1, count + 1):
            with worker.pymupdf.open() as pdf:
                for page in range(2):
                    pdf.new_page().insert_text((72, 72), f'V{number}P{page}')
                files.append(('files', (f'{number}.pdf', b'%PDF-1.7 damaged' if number == 5 else pdf.tobytes())))
        job = self.post(data={'mode': 'direct', 'speed': speed}, files=files).json()['job_id']
        def page_result(page, *_):
            name = page.get_text().strip()
            if name == 'V7P1':
                raise ValueError('Bad page')
            time.sleep(.05 if name.startswith('V1P') else 0)  # the first PDF finishes last
            return {'records': [{'values': {**dict.fromkeys(worker.converter.HEADERS),
                'Page': f'{page.number + 1:04d}', 'NirvachakName': name}, 'audit': {
                'page': page.number + 1, 'card': 1, 'fields': {}, 'pdf_lines': [], 'review_reasons': ['Epic:missing']}}],
                'issues': []}
        saved = []
        with (redirect_stdout(io.StringIO()) as log, patch.object(worker.converter, 'process_page', page_result),
              patch.object(worker.converter, 'export_excel', side_effect=lambda payload, output, _: (
                  saved.extend(payload['rows']), output.write_bytes(b'x')))):
            self.assertEqual(worker.run(self.root / job), 0)
        status = self.client.get(f'/api/jobs/{job}').json()
        issues = (self.root / job / 'conversion_issues.csv').read_text(encoding='utf-8-sig')
        reports = {path.name: path.read_text(encoding='utf-8-sig') for path in (self.root / job / 'reports').iterdir()}
        kept = {key: status[key] for key in ('state', 'files', 'finished_files', 'finished_pages', 'rows', 'review_rows', 'message')}
        # The message for a damaged PDF has the path of the job folder.
        result = json.dumps([saved, issues, reports, kept], ensure_ascii=False).replace(job, 'JOB')
        return json.loads(result), log.getvalue()

    def test_fast_mode_gives_the_same_result_in_the_same_order(self):
        normal, log = self.convert('normal')
        self.assertNotIn('Fast mode', log)
        names = [row[worker.converter.HEADERS.index('NirvachakName')] for row in normal[0]]
        self.assertEqual(names, [f'V{n}P{p}' for n in (1, 2, 3, 4, 6, 8, 9) for p in (0, 1)])
        self.assertIn('Page 2. Bad page', normal[3]['files'][6]['message'])
        with patch.object(worker, 'ProcessPoolExecutor', ThreadPoolExecutor):
            fast, log = self.convert('fast')
        self.assertIn('Fast mode: reading 4 PDFs at once.', log)
        self.assertEqual(fast, normal)

    def test_fast_mode_continues_when_its_processes_stop(self):
        class Stops(ThreadPoolExecutor):
            calls = 0
            def submit(self, *arguments):
                Stops.calls += 1
                if Stops.calls > 7:
                    raise worker.BrokenProcessPool('out of memory')
                return super().submit(*arguments)
        normal, _ = self.convert('normal')
        with patch.object(worker, 'ProcessPoolExecutor', Stops):
            fast, log = self.convert('fast')
        self.assertIn('Continuing with one PDF at a time.', log)
        self.assertEqual(fast, normal)

    def test_fast_mode_uses_real_processes_but_never_for_ocr(self):
        with worker.pymupdf.open() as pdf:
            pdf.new_page()
            content = pdf.tobytes()
        jobs = [(index, str(self.root / f'{index}.pdf'), 'blank') for index in range(3)]
        for _, path, _ in jobs:
            Path(path).write_bytes(content)
        reader = worker.ReadAhead(jobs, 2, lambda index: None)
        try:
            self.assertEqual([reader.take(index)['error'] for index in range(3)], [
                'No voter records found. This layout may need OCR or a layout adjustment.'] * 3)
        finally:
            reader.close()
        self.assertEqual(self.post(data={'mode': 'direct', 'speed': 'x'}, files={'files': ('a.pdf', b'%PDF-1.7')}).status_code, 400)
        job = self.post(data={'mode': 'ocr', 'speed': 'fast'}, files=[('files', (f'{n}.pdf', content)) for n in range(2)]).json()['job_id']
        with (redirect_stdout(io.StringIO()), patch.object(worker.converter, 'HindiOCR'),
              patch.object(worker, 'ReadAhead', side_effect=AssertionError('OCR must read one PDF at a time'))):
            worker.run(self.root / job)
        self.assertIn('No records could be converted', self.client.get(f'/api/jobs/{job}').json()['message'])


if __name__ == '__main__':
    unittest.main(verbosity=2)
