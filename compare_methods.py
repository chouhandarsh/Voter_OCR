# -*- coding: utf-8 -*-
"""Create comparable direct-text and GPU-OCR workbooks from the SAME PDF.

This is a separate comparison utility; it does not change the converter or inputs.
English-name columns remain blank. The reference CSV supplies only column names.
"""
from __future__ import annotations

import argparse
import csv
import json
from pathlib import Path
import re
from types import SimpleNamespace
import sys
import time

import pymupdf
import voter_pdf_to_excel as converter

# Maharajganj contains both six- and seven-digit legacy suffixes. Configure this
# comparison process without modifying the shared converter source file.
converter.ID_PATTERN = re.compile(r'\b(?:[A-Z]{3}\d{7}|[A-Z]{2}/\d{2}/\d{3}/\d{6,7})\b')


def load_headers(template: Path) -> list[str]:
    return converter.read_schema(template)[0]


def collect(pdf: Path, engine, work: Path) -> tuple[list[dict], dict]:
    entries, page_issues = [], {}
    with pymupdf.open(pdf) as document:
        metadata, expected = converter.extract_metadata(document)
        args = SimpleNamespace(pdf_pages=len(document), english='blank', no_review_images=True,
                               dpi=400, retry_dpi=600, min_confidence=.92)
        for page in document:
            result = converter.process_page(page, metadata, engine, args)
            entries.extend(result['records'])
            if result['issues']:
                page_issues[str(page.number + 1)] = result['issues']
            converter.log(f'{"OCR" if engine else "Direct text"}: page {page.number + 1}/{len(document)}, {len(entries)} records')
    validation = converter.validate(entries, expected, True)
    validation['page_issues'] = page_issues
    if not expected:
        validation['structural_errors'].append('printed_totals_not_read')
    return entries, validation


def save_method(pdf: Path, headers: list[str], entries: list[dict], validation: dict,
                output: Path, method: str, overwrite: bool) -> Path:
    name = pdf.stem + ('_DIRECT_TEXT' if method == 'direct' else '_GPU_OCR')
    workbook = output / (name + '.xlsx')
    details = output / (name + '_details')
    if workbook.exists() and not overwrite:
        raise FileExistsError(f'{workbook} already exists; use a different folder or --overwrite.')
    details.mkdir(parents=True, exist_ok=True)
    converter.write_json(details / 'audit.json', {
        'method': method, 'source_pdf': str(pdf), 'source_sha256': converter.sha256(pdf),
        'validation': validation, 'english_names': 'Both columns intentionally blank.',
        'notes': 'Direct text is unverified. GPU OCR is model output and needs visual review; neither method guarantees exact name spellings.',
        'records': entries,
    })
    payload = {'headers': headers, 'sheet': 'Sheet1',
               'rows': [[record['values'].get(header) for header in headers] for record in entries],
               'preview_dir': str(details)}
    converter.export_excel(payload, workbook, details)
    converter.write_review_csv(details / 'review.csv', entries)
    converter.log(f'Saved {workbook}')
    return workbook


def compare(direct: list[dict], ocr: list[dict], output: Path) -> dict:
    baseline = {(row['values']['Page'], row['values']['Data']): row for row in direct}
    recognized = {(row['values']['Page'], row['values']['Data']): row for row in ocr}
    changed_cells, changed_rows = [], set()
    for key in sorted(baseline.keys() & recognized.keys()):
        before, after = baseline[key], recognized[key]
        for column in converter.HEADERS:
            left, right = before['values'][column], after['values'][column]
            if left != right:
                changed_rows.add(key)
                evidence = after['audit'].get('fields', {}).get(column, {})
                changed_cells.append([*key, before['values']['SerialNo'], column, left, right,
                                      '; '.join(evidence.get('review_reasons', []))])
    with (output / 'method_differences.csv').open('w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.writer(stream)
        writer.writerow(['Page', 'Data', 'SerialNo', 'Field', 'DirectText', 'GPU_OCR', 'ReviewReason'])
        writer.writerows(changed_cells)
    report = {'direct_records': len(direct), 'ocr_records': len(ocr), 'changed_rows': len(changed_rows),
              'changed_cells': len(changed_cells), 'only_in_direct': sorted(baseline.keys() - recognized.keys()),
              'only_in_ocr': sorted(recognized.keys() - baseline.keys()),
              'note': 'Differences are not an accuracy score. Compare both readings against the PDF image.'}
    converter.write_json(output / 'comparison_summary.json', report)
    return report


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--pdf', type=Path, default=Path(r'C:\Users\darsh\Downloads\318_Maharajganj\318_Maharajganj\S24_318_001.pdf'))
    parser.add_argument('--template', type=Path, default=Path(r'C:\Users\darsh\Downloads\AC_S04_151_Merged.csv'))
    parser.add_argument('--output-dir', type=Path, default=Path.home() / 'Downloads' / ('OCR_Comparison_' + time.strftime('%Y%m%d_%H%M%S')))
    parser.add_argument('--method', choices=['direct', 'ocr', 'both'], default='both')
    parser.add_argument('--model-dir', type=Path)
    parser.add_argument('--overwrite', action='store_true')
    args = parser.parse_args()
    converter.log(f'Template path: {str(args.template)!r}')
    converter.log(f'PDF path: {str(args.pdf)!r}')
    headers = load_headers(args.template)
    if not args.pdf.is_file():
        raise ValueError(f'PDF file does not exist: {args.pdf}')
    args.output_dir = args.output_dir.resolve()
    args.output_dir.mkdir(parents=True, exist_ok=True)
    direct, direct_checks = collect(args.pdf, None, args.output_dir)
    if args.method in ['direct', 'both']:
        save_method(args.pdf, headers, direct, direct_checks, args.output_dir, 'direct', args.overwrite)
    if args.method in ['ocr', 'both']:
        ocr_args = SimpleNamespace(cache_dir=converter.ROOT / '.ocr_cache', device='gpu:0',
                                   model_dir=args.model_dir, batch_size=16)
        engine = converter.HindiOCR(ocr_args)
        ocr, ocr_checks = collect(args.pdf, engine, args.output_dir)
        save_method(args.pdf, headers, ocr, ocr_checks, args.output_dir, 'ocr', args.overwrite)
        report = compare(direct, ocr, args.output_dir)
        converter.log(f'Comparison complete: {report["changed_rows"]} rows differ. Open method_differences.csv.')
        if ocr_checks['structural_errors'] or ocr_checks['page_issues']:
            return 2
    return 2 if direct_checks['structural_errors'] or direct_checks['page_issues'] else 0


if __name__ == '__main__':
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8')
    try:
        raise SystemExit(main())
    except Exception as error:
        converter.log(f'Comparison stopped: {type(error).__name__}: {error}')
        converter.log('An OCR workbook is created only after actual model inference. Any completed direct-text workbook remains available.')
        raise SystemExit(1)
