"""Find one voter in the MDB and in the converted Excel, for the links in the comparison.

The server runs `voter_links.py <MDB file> <voter ID>` as a separate process, so that a fault in the
Access driver cannot stop a conversion. It prints the MDB record as JSON."""
from contextlib import closing
import json
import os
from pathlib import Path
import sqlite3
import sys
import time

INDEX = 'voters.sqlite'
# Long texts are the same for many voters, so each combination is stored once.
SHARED = ('Booth', 'Section', 'LoksabhaName', 'AssemblyName', 'Part')
DETAILS = ('House', 'Age', 'Gender', 'SerialNo', 'Page')


def open_voter_table(path: Path, required):
    """Return (connection, table name, column names in capitals) for the voter table of an MDB."""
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
        tables = [row.table_name for row in connection.cursor().tables(tableType='TABLE')]
        for table in sorted(tables, key=lambda name: name.upper() != 'E_DETAIL'):
            present = {row.column_name.upper() for row in connection.cursor().columns(table=table)}
            if all(column in present for column in required):
                return connection, table, present
            if not present and table.upper() == 'E_DETAIL':
                raise RuntimeError('This MDB file is damaged or was not copied completely. Copy it again, then compare.')
        raise RuntimeError('This MDB has no voter table with the columns EPIC_NO, FM_NAME_V1 and RLN_FM_NM_V1.')
    except BaseException:
        connection.close()
        raise


def find_in_mdb(path: Path, epic: str) -> dict:
    """Return every column of the records with this voter ID."""
    connection, table, _ = open_voter_table(path, ('EPIC_NO', 'FM_NAME_V1', 'RLN_FM_NM_V1'))
    with closing(connection):
        cursor = connection.cursor()
        cursor.execute(f'SELECT * FROM [{table}] WHERE Trim([EPIC_NO]) = ?', epic)
        columns = [column[0] for column in cursor.description]
        return {'table': table, 'records': [
            {column: value if value is None or isinstance(value, (int, float)) else str(value)
             for column, value in zip(columns, record)} for record in cursor.fetchall()]}


# ---------------------------------------------------------------- voters of the converted Excel

def write_index(path: Path, headers: list, rows: list[list], epics: list[str], in_mdb: list, pdfs: list) -> None:
    """Save what the links need, because reading a large Excel again takes too long for one click.

    epics: the voter ID of each row in comparison form. in_mdb: True, False or None (not compared)
    for each row. pdfs: (first Excel row, last Excel row, PDF name)."""
    temporary = path.with_suffix('.tmp')
    temporary.unlink(missing_ok=True)
    position = {name: headers.index(name) for name in ('NirvachakName', 'RelativeName', *DETAILS, *SHARED) if name in headers}
    names = [None] * len(rows)
    for first, last, name in pdfs:
        names[first - 2:last - 1] = [name] * (last - first + 1)
    shared = {}

    def pick(row, columns):
        return [row[position[name]] if name in position else None for name in columns]

    def text(values):
        return json.dumps(values, ensure_ascii=False, separators=(',', ':'))

    def voters():
        for index, row in enumerate(rows):
            key = text([*pick(row, SHARED), names[index]])
            yield (index, epics[index], in_mdb[index], shared.setdefault(key, len(shared)),
                   *pick(row, ('NirvachakName', 'RelativeName')), text(pick(row, DETAILS)))

    with closing(sqlite3.connect(temporary)) as database:
        database.executescript('''PRAGMA journal_mode=OFF; PRAGMA synchronous=OFF;
            CREATE TABLE voters(id INTEGER PRIMARY KEY, epic TEXT, in_mdb INTEGER, shared INTEGER,
                                name TEXT, relative TEXT, details TEXT);
            CREATE TABLE shared(id INTEGER PRIMARY KEY, texts TEXT);''')
        database.executemany('INSERT INTO voters VALUES(?,?,?,?,?,?,?)', voters())
        database.executemany('INSERT INTO shared VALUES(?,?)', ((key, texts) for texts, key in shared.items()))
        database.executescript('CREATE INDEX voter_epic ON voters(epic); CREATE INDEX voter_shared ON voters(shared);')
        database.commit()
    for delay in (.5, 1, 2, 4, 0):
        try:
            os.replace(temporary, path)
            return
        except PermissionError:  # the page is reading the earlier list
            if not delay:
                raise
            time.sleep(delay)


def query(path: Path, text: str, values=()) -> list[tuple]:
    with closing(sqlite3.connect(path.resolve().as_uri() + '?mode=ro', uri=True)) as database:
        return database.execute(text, values).fetchall()


def read_voters(path: Path, condition: str, values) -> list[dict]:
    found = query(path, 'SELECT v.id, v.epic, v.in_mdb, v.name, v.relative, v.details, s.texts FROM voters v '
                        f'JOIN shared s ON s.id = v.shared WHERE {condition}', values)
    return [{'id': key, 'row': key + 2, 'epic': epic, 'in_mdb': bool(in_mdb), 'NirvachakName': name, 'RelativeName': relative,
             **dict(zip(DETAILS, json.loads(details))), **dict(zip((*SHARED, 'pdf'), json.loads(texts)))}
            for key, epic, in_mdb, name, relative, details, texts in found]  # row: the number that Excel shows


def voters_with_epic(path: Path, epic: str) -> list[dict]:
    return read_voters(path, 'v.epic = ? ORDER BY v.id LIMIT 20', (epic,))


def voters_by_id(path: Path, keys: list[int]) -> dict[int, dict]:
    found = {}
    for start in range(0, len(keys), 500):
        part = keys[start:start + 500]
        found.update((voter['id'], voter) for voter in read_voters(path, f'v.id IN ({",".join("?" * len(part))})', part))
    return found


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    try:
        reply = find_in_mdb(Path(sys.argv[1]), sys.argv[2])
    except Exception as error:
        reply = {'error': str(error)}
    print(json.dumps(reply, ensure_ascii=False))
