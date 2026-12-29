"""Compare a finished conversion with an MDB file, or apply the saved dictionary to it.

Run by the local server as a separate process: fix_worker.py <job folder> compare|apply <dictionary>"""
import csv
import json
from pathlib import Path
import sys
import time

from address_english import ENGLISH_COLUMNS, address_english
import corrections
import voter_pdf_to_excel as converter

SOURCE, FIXED, CHANGES = 'Chunavwala_Combined.xlsx', 'Chunavwala_Combined_fixed.xlsx', 'dictionary_changes.csv'
COMPARE_COLUMNS = ('Epic', 'House', *corrections.SCOPES['names'], *corrections.SCOPES['address'])
MDB_COLUMNS = {'epic': 'EPIC_NO', 'first': 'FM_NAME_V1', 'last': 'LASTNAME_V1', 'relative_first': 'RLN_FM_NM_V1',
               'relative_last': 'RLN_L_NM_V1', 'house': 'C_HOUSE_NO_V1', 'section': 'SECTION_NAME_V1',
               'part': 'PART_NAME_V1', 'building': 'PSBUILDING_NAME_V1'}
REQUIRED = ('epic', 'first', 'relative_first')
DERIVED = {'NirvachakName': 'NirvachakNameEng', 'RelativeName': 'RelativeNameEng'}


def read_sheets(path: Path):
    """Return [(sheet name, headers, rows)] with the values the converter wrote."""
    import python_calamine
    shared = {}
    def value(cell):
        if isinstance(cell, str):
            return shared.setdefault(cell, cell) if cell else None
        return int(cell) if isinstance(cell, float) and cell.is_integer() else cell
    book = python_calamine.CalamineWorkbook.from_path(str(path))
    sheets = []
    for name in book.sheet_names:
        rows = book.get_sheet_by_name(name).iter_rows()
        headers = list(next(rows))
        sheets.append((name, headers, [[value(cell) for cell in row] for row in rows]))
    return sheets


def read_mdb(path: Path) -> dict[str, dict]:
    try:
        import pyodbc
    except ImportError:
        raise RuntimeError('The pyodbc package is missing. Run: python -m pip install -r requirements-web.txt')
    drivers = [name for name in pyodbc.drivers() if 'Access' in name and '.mdb' in name.lower()]
    if not drivers:
        raise RuntimeError('Windows has no driver for MDB files. Install the free "Microsoft Access Database '
                           'Engine 2016 Redistributable" (64-bit), then compare again.')
    connection = pyodbc.connect(f'DRIVER={{{drivers[-1]}}};DBQ={path};ReadOnly=1', readonly=True)
    try:
        cursor = connection.cursor()
        tables = [row.table_name for row in cursor.tables(tableType='TABLE')]
        for table in sorted(tables, key=lambda name: name.upper() != 'E_DETAIL'):
            present = {row.column_name.upper() for row in connection.cursor().columns(table=table)}
            if all(MDB_COLUMNS[key] in present for key in REQUIRED):
                break
        else:
            raise RuntimeError('This MDB has no voter table with the columns EPIC_NO, FM_NAME_V1 and RLN_FM_NM_V1.')
        keys = [key for key, column in MDB_COLUMNS.items() if column in present]
        cursor.execute(f'SELECT {", ".join(f"[{MDB_COLUMNS[key]}]" for key in keys)} FROM [{table}]')
        voters, shared = {}, {}
        def value(text):
            text = corrections.normal(text)
            return shared.setdefault(text, text)
        while batch := cursor.fetchmany(20_000):
            for record in batch:
                item = dict.fromkeys(MDB_COLUMNS, '') | dict(zip(keys, record))
                if epic := corrections.normal(item['epic']).upper():
                    voters[epic] = {
                        'name': value(f"{item['first'] or ''} {item['last'] or ''}"),
                        'relative': value(f"{item['relative_first'] or ''} {item['relative_last'] or ''}"),
                        'house': value(item['house']), 'section': value(item['section']),
                        'part': value(item['part']), 'building': value(item['building'])}
        return voters
    finally:
        connection.close()


def run_compare(folder: Path, state: dict, update) -> None:
    update(message='Reading the converted Excel')
    _, headers, rows = read_sheets(folder / SOURCE)[0]
    positions = [(name, headers.index(name)) for name in COMPARE_COLUMNS if name in headers]
    rows = [{name: row[position] for name, position in positions} for row in rows]
    update(message='Reading the MDB file')
    mdb = read_mdb(Path(state['mdb']))
    if not mdb:
        raise RuntimeError('This MDB has no voters with an EPIC number.')
    update(message=f'Comparing {len(rows):,} voters with {len(mdb):,} MDB voters')
    result = corrections.compare(rows, mdb)
    counts = result['counts']
    if not counts.get('matched'):
        raise RuntimeError('None of these voter IDs are in the MDB. Choose the MDB of the same constituency.')
    converter.write_json(folder / 'compare_rows.json', {'truths': result['truths'], 'agree': result['agree']})
    converter.write_json(folder / 'suggestions.json', result['suggestions'])
    if state.get('applied'):
        state['applied']['revision'] = ''  # The fixed Excel was made without this comparison.
    update(compared={'mdb': state['mdb'], 'counts': counts, 'suggestions': len(result['suggestions']),
                     'finished_at': time.time()},
           message=f'Comparison finished. {counts["matched"]:,} voters are in both files.')


def add_english_columns(headers: list, rows: list[list]) -> None:
    """Add the English address and section as the last columns, made from the corrected Hindi."""
    for source, english in ENGLISH_COLUMNS.items():
        position = headers.index(source)
        headers.append(english)
        for row in rows:
            row.append(address_english(row[position]))


def english_wanted(folder: Path) -> bool:
    manifest = folder / 'manifest.json'
    return not manifest.is_file() or json.loads(manifest.read_text(encoding='utf-8')).get('english') != 'blank'


def run_apply(folder: Path, dictionary: Path, update) -> None:
    entries = corrections.load_dictionary(dictionary)
    rules = corrections.Rules(entries)
    update(message='Reading the converted Excel')
    sheets = read_sheets(folder / SOURCE)
    known = {'truths': {}, 'agree': {}}
    if (folder / 'compare_rows.json').is_file():
        known = json.loads((folder / 'compare_rows.json').read_text(encoding='utf-8'))
    update(message=f'Applying {len(entries):,} dictionary corrections')
    name, headers, rows = sheets[0]
    column = {header: index for index, header in enumerate(headers)}
    changes, voters, used = [], set(), set()
    for scope, fields in corrections.SCOPES.items():
        for field in fields:
            if field not in column:
                continue
            position, truths, agree = column[field], known['truths'].get(field, {}), known['agree'].get(field, '')
            english = column.get(DERIVED.get(field))
            cache = {}
            for index, row in enumerate(rows):
                text = row[position]
                if not text:
                    continue
                # '1' means the MDB has exactly this text for this voter.
                truth = corrections.normal(text) if agree[index:index + 1] == '1' else truths.get(str(index))
                if (text, truth) not in cache:
                    cache[text, truth] = rules.replace(scope, text, truth)
                fixed, hits = cache[text, truth]
                if hits:
                    changes.append([name, index + 2, row[column['Epic']], field, text, fixed])
                    voters.add(index)
                    used.update(entry['id'] for entry in hits)
                    row[position] = fixed
                    if english is not None and row[english]:
                        row[english] = converter.romanize(fixed)
    payload = {'headers': headers, 'sheet': name, 'rows': rows}
    if len(sheets) > 1:
        cover_name, cover_headers, cover_rows = sheets[1]
        for index, row in enumerate(cover_rows):
            for position, header in enumerate(cover_headers):
                if header in converter.COVER_LABELS:
                    fixed, hits = rules.replace('address', row[position])
                    if hits:
                        changes.append([cover_name, index + 2, '', header, row[position], fixed])
                        used.update(entry['id'] for entry in hits)
                        row[position] = fixed
        payload['cover_sheet'] = {'sheet': cover_name, 'headers': cover_headers, 'rows': cover_rows}
    with_english = english_wanted(folder)
    if with_english:
        update(message='Converting addresses and sections to English')
        add_english_columns(headers, rows)
    applied = {'revision': corrections.revision(entries), 'cells': len(changes), 'voters': len(voters),
               'words': len(used), 'finished_at': time.time()}
    if not changes and not with_english:
        for file in (FIXED, CHANGES):
            (folder / file).unlink(missing_ok=True)
        update(applied=applied, message='No word from the dictionary was found in this Excel, so nothing was changed.')
        return
    update(message=f'Writing and checking the corrected Excel ({len(rows):,} rows)')
    reports = folder / 'fix'
    reports.mkdir(exist_ok=True)
    temporary = folder / 'Fixed.writing.xlsx'
    converter.export_excel(payload, temporary, reports)
    with (folder / (CHANGES + '.tmp')).open('w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.writer(stream)
        writer.writerow(['Sheet', 'Excel row', 'EPIC', 'Column', 'Before', 'After'])
        writer.writerows([["'" + cell if isinstance(cell, str) and cell.startswith(('=', '+', '-', '@')) else cell
                           for cell in change] for change in changes])
    temporary.replace(folder / FIXED)
    (folder / (CHANGES + '.tmp')).replace(folder / CHANGES)
    result = f'Corrected {len(changes):,} cells for {len(voters):,} voters.' if changes else 'No wrong words were found.'
    update(applied=applied, message=f'{result} The corrected Excel is ready' +
           (', with English addresses and sections.' if with_english else '.'))


def main(folder: Path, task: str, dictionary: Path) -> int:
    path = folder / 'fix.json'
    state = json.loads(path.read_text(encoding='utf-8'))
    def update(**changes):
        state.update(changes)
        converter.write_json(path, state)
        converter.log(state['message'])
    try:
        update(state='running', message='Starting')
        if task == 'compare':
            run_compare(folder, state, update)
        else:
            run_apply(folder, dictionary, update)
        update(state='done')
        return 0
    except Exception as error:
        update(state='failed', message=f'{error}' if isinstance(error, RuntimeError) else f'{type(error).__name__}: {error}')
        return 1


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')
    raise SystemExit(main(Path(sys.argv[1]), sys.argv[2], Path(sys.argv[3])))
