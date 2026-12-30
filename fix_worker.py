"""Compare a finished conversion with an MDB file, or apply the saved dictionary to it.

Run by the local server as a separate process: fix_worker.py <job folder> compare|apply|voters <dictionary>"""
import csv
import json
from pathlib import Path
import re
import sys
import time

from address_english import ENGLISH_COLUMNS, address_english
import corrections
import voter_links
import voter_pdf_to_excel as converter

SOURCE, FIXED, CHANGES = 'Chunavwala_Combined.xlsx', 'Chunavwala_Combined_fixed.xlsx', 'dictionary_changes.csv'
COMPARE_COLUMNS = ('Epic', 'House', *corrections.SCOPES['names'], *corrections.SCOPES['address'])
MDB_COLUMNS = {'epic': 'EPIC_NO', 'first': 'FM_NAME_V1', 'last': 'LASTNAME_V1', 'relative_first': 'RLN_FM_NM_V1',
               'relative_last': 'RLN_L_NM_V1', 'house': 'C_HOUSE_NO_V1', 'section': 'SECTION_NAME_V1',
               'part': 'PART_NAME_V1', 'building': 'PSBUILDING_NAME_V1', 'mobile': 'MOBILE_NO'}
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


def mobile_number(value) -> str:
    """The 10-digit mobile number without +91 or 0, or '' if the text is not an Indian mobile number."""
    if isinstance(value, float):
        value = f'{value:.0f}'
    digits = re.sub(r'\D', '', str(value or '').translate(converter.DIGITS))
    digits = re.sub(r'^(?:0091|91|0)(?=\d{10}$)', '', digits)
    return digits if re.fullmatch(r'[6-9]\d{9}', digits) and len(set(digits)) > 1 else ''


def read_mdb(path: Path) -> dict[str, dict]:
    connection, table, present = voter_links.open_voter_table(path, [MDB_COLUMNS[key] for key in REQUIRED])
    try:
        cursor = connection.cursor()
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
                    earlier = voters.get(epic, {}).get('mobile')
                    voters[epic] = {
                        'name': value(f"{item['first'] or ''} {item['last'] or ''}"),
                        'relative': value(f"{item['relative_first'] or ''} {item['relative_last'] or ''}"),
                        'house': value(item['house']), 'section': value(item['section']),
                        'part': value(item['part']), 'building': value(item['building']),
                        'mobile': mobile_number(item['mobile']) or earlier or ''}
        return voters
    finally:
        connection.close()


def run_compare(folder: Path, state: dict, update) -> None:
    update(message='Reading the converted Excel')
    sheets = read_sheets(folder / SOURCE)
    _, headers, rows = sheets[0]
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
    mobiles = {}
    for index, row in enumerate(rows):
        voter = mdb.get(corrections.normal(row.get('Epic')).upper())
        if voter and voter.get('mobile'):
            mobiles[str(index)] = voter['mobile']
    counts['mobiles'] = len(mobiles)
    converter.write_json(folder / 'compare_rows.json',
                         {'truths': result['truths'], 'agree': result['agree'], 'mobiles': mobiles})
    converter.write_json(folder / 'suggestions.json', result['suggestions'])
    update(message='Preparing the voter details')
    save_voters(folder, sheets, result)
    if state.get('applied'):
        state['applied']['revision'] = ''  # The fixed Excel was made without this comparison.
    update(compared={'mdb': state['mdb'], 'counts': counts, 'suggestions': len(result['suggestions']),
                     'finished_at': time.time()},
           message=f'Comparison finished. {counts["matched"]:,} voters are in both files.')


def save_voters(folder: Path, sheets: list, known: dict) -> None:
    """Save each voter's place in the PDFs and whether the MDB has the voter, for the lists on the page."""
    _, headers, rows = sheets[0]
    column = headers.index('Epic') if 'Epic' in headers else None
    epics = [corrections.normal(row[column]).upper() if column is not None else '' for row in rows]
    # The comparison has an entry for the name of every voter who is in the MDB.
    truths, agree = (known.get(key, {}).get('NirvachakName') or {} for key in ('truths', 'agree'))
    in_mdb = [agree[index] == '1' or str(index) in truths for index in range(len(rows))] if agree else [None] * len(rows)
    pdfs = []
    if len(sheets) > 1 and {'Source PDF', 'First Excel row', 'Last Excel row'} <= set(sheets[1][1]):
        places = [sheets[1][1].index(name) for name in ('First Excel row', 'Last Excel row', 'Source PDF')]
        pdfs = [place for row in sheets[1][2] if all(place := [row[position] for position in places])]
    voter_links.write_index(folder / voter_links.INDEX, headers, rows, epics, in_mdb, pdfs)


def saved_comparison(folder: Path) -> dict:
    path = folder / 'compare_rows.json'
    return json.loads(path.read_text(encoding='utf-8')) if path.is_file() else {}


def run_voters(folder: Path, state: dict, update) -> None:
    """Prepare the voter details for a conversion that does not have them yet."""
    message = state.pop('previous_message', '')
    update(message='Preparing the voter details')
    save_voters(folder, read_sheets(folder / SOURCE), saved_comparison(folder))
    update(message=message)


def add_english_columns(headers: list, rows: list[list]) -> None:
    """Add the English address and section as the last columns, made from the corrected Hindi."""
    for source, english in ENGLISH_COLUMNS.items():
        position = headers.index(source)
        headers.append(english)
        for row in rows:
            row.append(address_english(row[position]))


def add_mobiles(sheet: str, column: dict, rows: list[list], mobiles: dict, changes: list) -> int:
    """Fill the empty phone numbers of voters whose EPIC number is in the MDB. Returns how many were added."""
    if 'MobileNo' not in column:
        return 0
    position, added = column['MobileNo'], 0
    for key, number in mobiles.items():
        row = rows[int(key)]
        if not row[position]:
            row[position] = number
            changes.append([sheet, int(key) + 2, row[column['Epic']], 'MobileNo', '', number])
            added += 1
    return added


def english_wanted(folder: Path) -> bool:
    manifest = folder / 'manifest.json'
    return not manifest.is_file() or json.loads(manifest.read_text(encoding='utf-8')).get('english') != 'blank'


def run_apply(folder: Path, dictionary: Path, update) -> None:
    entries = corrections.load_dictionary(dictionary)
    rules = corrections.Rules(entries)
    update(message='Reading the converted Excel')
    sheets = read_sheets(folder / SOURCE)
    known = saved_comparison(folder) or {'truths': {}, 'agree': {}}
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
    words = {'cells': len(changes), 'voters': len(voters), 'words': len(used)}
    phones = add_mobiles(name, column, rows, known.get('mobiles', {}), changes)
    with_english = english_wanted(folder)
    if with_english:
        update(message='Converting addresses and sections to English')
        add_english_columns(headers, rows)
    applied = {'revision': corrections.revision(entries), **words, 'mobiles': phones, 'finished_at': time.time()}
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
    result = f'Corrected {words["cells"]:,} cells for {words["voters"]:,} voters.' if words['cells'] else 'No wrong words were found.'
    if phones:
        result += f' Added {phones:,} phone number{"s" if phones > 1 else ""} from the MDB.'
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
        elif task == 'voters':
            run_voters(folder, state, update)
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
