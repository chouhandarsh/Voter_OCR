"""One isolated local batch; reuse a single GPU model across all uploaded PDFs."""
from concurrent.futures import ProcessPoolExecutor
from concurrent.futures.process import BrokenProcessPool
import csv
import json
import os
from pathlib import Path
import re
import sys
import time
from types import SimpleNamespace
from zipfile import ZipFile, ZIP_DEFLATED

import pymupdf
import voter_pdf_to_excel as converter


ISSUE_HEADERS = ['PDF', 'Page', 'Card', 'SerialNo', 'Field', 'Reason']
FIELD_LABELS = {'Epic': 'Voter ID (EPIC)', 'SerialNo': 'Serial number', 'NirvachakName': 'Voter name',
    'RelativeName': 'Relative name', 'RelativeType': 'Relationship', 'House': 'House number',
    'Age': 'Age', 'Gender': 'Gender'}
BLANK_FIELD_LABELS = {
    'House': re.compile(r'^मकान\s*(?:संख्या|सं०|नंबर|नं\.?)\s*[:：\-]\s*$'),
    'RelativeName': re.compile(r'^(?:पिता|पति|माता|अन्य|अभिभावक)(?:\s*का\s*नाम)?\s*[:：\-]\s*$'),
}


def conversion_issues(entries, page_issues, checks, mode):
    """Yield a location and readable reason for each omission or validation issue."""
    for page, codes in page_issues.items():
        for code in codes:
            card = re.fullmatch(r'box_(\d+)_has_no_recognized_identity', code)
            if card:
                yield (page, card[1], None, '', 'Card skipped because its PDF text had no recognizable voter name or ID.')
            else:
                reason = {
                    'voter_text_found_but_no_card_borders': 'Voter text was found, but the card layout could not be located.',
                    'unreadable_or_unsupported_scanned_page': 'No readable text or supported card layout was found on this page.',
                }.get(code, code)
                yield (page, None, None, '', reason)
    for entry in entries:
        audit, values = entry['audit'], entry['values']
        for code in audit['review_reasons']:
            field, _, reason = code.partition(':')
            if reason == 'missing':
                label = FIELD_LABELS.get(field, field)
                lines = audit.get('pdf_lines', [])
                blank_label = BLANK_FIELD_LABELS.get(field)
                if blank_label and any(blank_label.fullmatch(line) for line in lines):
                    detail = f'The PDF text shows the {label.lower()} label with no value after it.'
                elif mode == 'direct':
                    detail = ('No supported voter ID was found in the card’s PDF text.' if field == 'Epic'
                              else f'Direct mode could not read {label.lower()} from the card’s PDF text.')
                else:
                    detail = f'{label} was still blank after OCR processing.'
                yield (audit['page'], audit['card'], values['SerialNo'], label, detail)
    for serial in checks.get('missing_serials', []):
        yield (None, None, serial, 'Serial number', 'No extracted row has this serial number from the range on page 1.')
    for serial in checks.get('duplicate_serials', []):
        yield (None, None, serial, 'Serial number', 'More than one extracted row has this serial number.')
    if any(code.endswith('_count_mismatch') or code in {'printed_totals_not_read', 'inconsistent_printed_totals'}
           for code in checks.get('structural_errors', [])):
        yield (1, None, None, 'Printed totals', checks['count_message'])
    if 'invalid_printed_serial_range' in checks.get('structural_errors', []):
        yield (1, None, None, 'Serial number', 'The printed serial range ends before it starts.')
    if checks.get('duplicate_epic_ids'):
        yield (None, None, None, 'Voter ID (EPIC)', 'The same voter ID appears on multiple rows. See the per-PDF audit.')


def append_issues(path, source, findings):
    count = 0
    first_reason = ''
    with path.open('a', encoding='utf-8-sig', newline='') as stream:
        writer = csv.writer(stream)
        for finding in findings:
            writer.writerow(["'" + value if isinstance(value, str) and value.startswith(('=', '+', '-', '@'))
                             else value for value in (source, *finding)])
            count += 1
            if count == 1:
                first_reason = finding[-1]
    return count, first_reason


# PDFs read at the same time in Fast mode. Each one needs its own process and memory.
FAST_WORKERS = 4


def read_pdf(path, english, engine=None, on_page=None):
    """Read one PDF. In Fast mode this runs in another process, so it reports a failure in its result."""
    result = {'entries': [], 'issues': {}, 'checks': {}, 'pages_read': 0, 'error': None}
    processing_page = None
    try:
        with pymupdf.open(path) as doc:
            result['cover'], expected = converter.parse_cover(converter.cover_text(doc[0]))
            metadata = converter.voter_metadata(result['cover'])
            args = SimpleNamespace(pdf_pages=len(doc), english=english,
                no_review_images=True, dpi=400, retry_dpi=600, min_confidence=.92)
            for page in doc:
                processing_page = page.number + 1
                found = converter.process_page(page, metadata, engine, args)
                result['entries'].extend(found['records'])
                if found['issues']:
                    result['issues'][str(processing_page)] = found['issues']
                result['pages_read'] += 1
                if on_page:
                    on_page(processing_page, len(doc), len(result['entries']))
            processing_page = None
            result['checks'] = converter.validate(result['entries'], expected, True)
            if result['issues']:
                result['checks']['structural_errors'].append('unresolved_page_layout_issues')
            if not result['entries']:
                raise ValueError('No voter records found. This layout may need OCR or a layout adjustment.')
    except Exception as error:
        result['error'] = str(error) or type(error).__name__
    result['processing_page'] = processing_page
    return result


class ReadAhead:
    """Read the next PDFs in several processes, and hand over the results in the order of the files."""
    def __init__(self, jobs, workers, started):
        self.jobs, self.workers, self.started = list(jobs), workers, started  # jobs: (index, path, english)
        # Without this, numpy reserves several hundred MB in every new process for math it never does here.
        os.environ['OPENBLAS_NUM_THREADS'] = '1'
        self.pool = ProcessPoolExecutor(workers)
        self.futures = {}

    def take(self, index):
        """The result for this PDF, or None if the processes stopped."""
        try:
            while self.jobs and len(self.futures) < self.workers + 2:
                position, *arguments = self.jobs[0]
                self.futures[position] = self.pool.submit(read_pdf, *arguments)
                self.started(self.jobs.pop(0)[0])
            return self.futures.pop(index).result()
        except BrokenProcessPool:
            return None

    def close(self):
        self.pool.shutdown(cancel_futures=True)


def run(folder: Path):
    manifest = json.loads((folder / 'manifest.json').read_text(encoding='utf-8'))
    status = json.loads((folder / 'status.json').read_text(encoding='utf-8'))
    issues_path = folder / 'conversion_issues.csv'
    phase = 'Conversion'
    reader = None
    last_update = 0.0
    status['started_at'] = time.time()
    def update(*, page_progress=False, **changes):
        nonlocal last_update
        status.update(changes)
        now = time.monotonic()
        if page_progress and now - last_update < 1:
            return
        converter.write_json(folder / 'status.json', status)
        last_update = now
    try:
        mode_label = 'GPU OCR' if manifest['mode'] == 'ocr' else 'Direct'
        total_files = len(manifest['files'])
        converter.log(f'Starting {mode_label} conversion of {total_files:,} PDFs. Checking the input files.')
        with issues_path.open('w', encoding='utf-8-sig', newline='') as stream:
            csv.writer(stream).writerow(ISSUE_HEADERS)
        update(state='running', message='Checking PDFs and columns')
        headers = converter.read_schema(Path(manifest['template']))[0] if manifest['template'] else converter.HEADERS
        for index, source in enumerate(manifest['files']):
            try:
                with pymupdf.open(source['path']) as doc:
                    if doc.needs_pass:
                        raise ValueError('Password-protected PDF')
                    status['files'][index]['pages'] = len(doc)
                    status['total_pages'] += len(doc)
            except Exception as error:
                status['files'][index].update(state='failed', message=str(error))
                converter.log(f'FAILED [{index + 1}/{total_files}] {source["name"]}. {error}')
                append_issues(issues_path, source['name'], [(None, None, None, '', f'PDF could not be opened. {error}')])
        update()
        converter.log(f'PDF check complete. Found {status["total_pages"]:,} readable PDF pages.')
        engine = None
        if manifest['mode'] == 'ocr':
            update(state='loading', message='Loading the Hindi OCR model on your GPU. The first load can take a few minutes.')
            converter.log(status['message'])
            engine = converter.HindiOCR(SimpleNamespace(cache_dir=converter.ROOT / '.ocr_cache',
                device='gpu:0', model_dir=None, batch_size=16))
            converter.log('The Hindi OCR model is ready.')
        all_rows, summaries = [], []
        reports = folder / 'reports'
        reports.mkdir(exist_ok=True)
        def file_label(index):
            return f'[{index + 1}/{total_files}] {manifest["files"][index]["name"]}'
        def started(index):
            status['files'][index]['state'] = 'running'
            converter.log(f'Converting {file_label(index)} ({status["files"][index]["pages"]:,} pages).')
        readable = [(index, source['path'], manifest['english']) for index, source in enumerate(manifest['files'])
                    if status['files'][index]['state'] != 'failed']
        # OCR shares one model on the GPU, so it always reads one PDF at a time.
        workers = min(FAST_WORKERS, len(readable), os.cpu_count() or 1) if (
            manifest.get('speed') == 'fast' and engine is None) else 1
        if workers > 1:
            reader = ReadAhead(readable, workers, started)
            converter.log(f'Fast mode: reading {workers} PDFs at once.')
            update(state='running', message=f'Reading {workers} PDFs at once')
        for index, source in enumerate(manifest['files']):
            item = status['files'][index]
            if item['state'] == 'failed':
                summaries.append({'source': source['name'], 'error': item['message']})
                status['finished_files'] += 1
                update()
                continue
            result = reader.take(index) if reader else None
            if reader and result is None:
                reader.close()
                reader = None
                converter.log('Reading several PDFs at once stopped, possibly because the PC ran out of memory. '
                              'Continuing with one PDF at a time.')
            if result:
                status['finished_pages'] += result['pages_read']
                item.update(page=result['pages_read'], rows=len(result['entries']))
                status['message'] = f'Reading {workers} PDFs at once — finished {source["name"]}'
            else:
                started(index)
                update(state='running', message=f'Converting {source["name"]}')
                def page_done(page, pages, rows):
                    status['finished_pages'] += 1
                    item.update(page=page, rows=rows)
                    update(page_progress=True, message=f'{source["name"]} — page {page} of {pages}')
                result = read_pdf(source['path'], manifest['english'], engine, page_done)
            entries, issues, checks = result['entries'], result['issues'], result['checks']
            processing_page = result['processing_page']
            summary = {'source': source['name']}
            if 'cover' in result:
                summary['cover'] = result['cover']
            try:
                if result['error']:
                    raise ValueError(result['error'])
                if len(all_rows) + len(entries) > 1048575:
                    raise OverflowError('Combined data exceeds Excel’s single-sheet limit. Convert a smaller folder.')
                first_row = len(all_rows) + 2
                result_summary = {**summary, 'excel_first_row': first_row,
                    'excel_last_row': first_row + len(entries) - 1, 'validation': checks, 'page_issues': issues}
                converter.write_json(reports / f'{index + 1:04d}_audit.json', {**result_summary, 'records': entries,
                    'english_names': 'Derived romanizations, not official spellings.' if manifest['english'] == 'transliterate' else 'Blank.',
                    'method': manifest['mode'], 'mobile_numbers': 'Not supplied by the PDF; blank.'})
                converter.write_review_csv(reports / f'{index + 1:04d}_review.csv', entries)
                issue_count, issue_example = append_issues(issues_path, source['name'],
                    conversion_issues(entries, issues, checks, manifest['mode']))
                all_rows.extend([[entry['values'].get(header) for header in headers] for entry in entries])
                summaries.append(result_summary)
                item.update(state='warning' if checks['structural_errors'] or issue_count else 'done',
                    count_message=checks['count_message'], review_rows=checks['rows_needing_review'],
                    message=', '.join(checks['structural_errors']), issue_count=issue_count, issue_example=issue_example)
                status['rows'] = len(all_rows)
                status['review_rows'] += checks['rows_needing_review']
                outcome = 'CHECK' if item['state'] == 'warning' else 'OK'
                detail = f' {issue_count:,} issues in the CSV.' if issue_count else ''
                if issue_example:
                    detail += f' {issue_example}'
                converter.log(f'{outcome} {file_label(index)}. {len(entries):,} rows extracted. {checks["count_message"]}{detail}')
            except OverflowError:
                raise
            except Exception as error:
                message = f'Page {processing_page}. {error}' if processing_page else str(error)
                if entries:
                    message += f' {len(entries):,} extracted rows from this PDF were excluded.'
                item.update(state='failed', message=message, rows=0)
                summaries.append({**summary, 'error': message, 'page_issues': issues})
                append_issues(issues_path, source['name'],
                    [(processing_page, None, None, '', f'PDF excluded. {message}')])
                append_issues(issues_path, source['name'],
                    conversion_issues([], issues, {}, manifest['mode']))
                converter.log(f'FAILED {file_label(index)}. {message}')
            status['finished_files'] += 1
            update()
        if reader:
            reader.close()  # free the memory before the Excel is written
            reader = None
        converter.write_json(reports / 'summary.json', {'method': manifest['mode'], 'headers': headers,
            'rows': len(all_rows), 'sources': summaries,
            'note': 'Direct text is not OCR verified. OCR model output still requires review. Serial numbers are validated separately for each PDF.'})
        if not all_rows:
            raise ValueError('No records could be converted. Check the file errors below.')
        phase = 'Excel export'
        update(state='exporting', message=f'Writing and verifying {len(all_rows):,} rows in Excel')
        converter.log(f'Extraction finished. Writing and verifying {len(all_rows):,} rows in Excel.')
        temporary = folder / 'Combined.writing.xlsx'
        converter.export_excel({'headers': headers, 'sheet': 'Sheet1', 'rows': all_rows,
                                'cover_sheet': converter.cover_sheet(summaries, 'Sheet1')}, temporary, reports)
        temporary.replace(folder / 'Chunavwala_Combined.xlsx')
        status['downloads']['excel'] = 'Chunavwala_Combined.xlsx'
        phase = 'Review archive'
        update(message='Excel workbook verified. Preparing the review report.')
        converter.log(status['message'])
        with ZipFile(folder / 'conversion_report.zip', 'w', ZIP_DEFLATED) as archive:
            archive.write(issues_path, issues_path.name)
            for path in sorted(reports.iterdir()):
                if path.name != 'export.json':
                    archive.write(path, path.name)
        failures = sum(item['state'] == 'failed' for item in status['files'])
        warnings = sum(item['state'] == 'warning' for item in status['files'])
        converter.log(f'Finished. {len(all_rows):,} rows exported. {failures} failed PDFs and {warnings} PDFs to check.')
        update(state='completed_with_warnings' if failures or warnings else 'completed',
            finished_at=time.time(),
            message=(f'{len(all_rows):,} rows exported. {failures} failed PDF(s), {warnings} PDF(s) with validation issues.'
                     if failures or warnings else f'No count discrepancies. Male, female, third-gender and total counts match page 1 for every PDF. {len(all_rows):,} voter rows exported.'),
            downloads={'excel': 'Chunavwala_Combined.xlsx', 'report': 'conversion_report.zip', 'issues': issues_path.name})
    except Exception as error:
        message = f'{phase} failed. {type(error).__name__}: {error}'
        converter.log(message)
        if issues_path.is_file():
            try:
                append_issues(issues_path, '', [(None, None, None, '', message)])
                status['downloads']['issues'] = issues_path.name
            except OSError as report_error:
                converter.log(f'Could not update the issues CSV: {report_error}')
        update(state='failed', message=message, finished_at=time.time())
        return 1
    finally:
        if reader:
            reader.close()
    return 0


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')
    raise SystemExit(run(Path(sys.argv[1])))
