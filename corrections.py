"""Word corrections: the saved dictionary, the MDB comparison and safe replacement.

A correction replaces a whole word (or a word the converter split into two or three
parts) in one group of columns. It never changes part of a longer word."""
from __future__ import annotations
from collections import Counter, defaultdict
from difflib import SequenceMatcher
from functools import lru_cache
import hashlib
import json
from pathlib import Path
import re
import time
import unicodedata

from voter_pdf_to_excel import DIGITS, REPEATED_CLUSTER, REPEATED_SIGN, write_json

NAME_FIELDS = ('NirvachakName', 'RelativeName')
SCOPES = {'names': NAME_FIELDS, 'address': ('LoksabhaName', 'AssemblyName', 'Booth', 'Section')}
MAX_WORDS = 12
# Which voters a correction may change. The old roll has typing mistakes of its own, and one
# spelling can be right for one voter and wrong for another, so this limits each correction.
ALL = 'all'      # added by hand: every voter
SAFE = 'safe'    # converter mistake: every voter, unless the voter's own MDB record disagrees
MDB = 'mdb'      # spelling: only voters whose own MDB record has the corrected word

SPLIT, REPEATED, SIGN, WRONG_R, SPELLING, SYMBOL = (
    'False space inside a word', 'Letters repeated', 'Vowel sign repeated', 'र written as ऋ',
    'Spelling differs', 'Only a dot or symbol differs')
INVISIBLE = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u200b-\u200f\ufeff]')
WORD = re.compile(r'\S+')
# Sections are printed as 1-नाम, so the number is separate from the first word of the name.
ADDRESS_WORD = re.compile(r'(?<!\S)[0-9०-९]+-(?=\S)|\S+')


@lru_cache(maxsize=500_000)
def normal_word(word: str) -> str:
    return unicodedata.normalize('NFC', INVISIBLE.sub('', word))


def normal(text) -> str:
    """The form used for comparison: invisible joiners and extra spaces do not count."""
    return ' '.join(filter(None, map(normal_word, str(text or '').split())))


@lru_cache(maxsize=500_000)
def similarity(first: str, second: str) -> float:
    return SequenceMatcher(None, first, second, autojunk=False).ratio()


# ---------------------------------------------------------------- saved dictionary

def entry_id(scope: str, wrong: str, correct: str, where: str) -> str:
    # A word can have several MDB-confirmed spellings, but only one general correction.
    key = f'{scope}\0{wrong}' + (f'\0{correct}' if where == MDB else '')
    return hashlib.sha1(key.encode()).hexdigest()[:16]


def make_entry(scope, wrong, correct, where=ALL, reason='Added by hand') -> dict:
    wrong, correct = normal(wrong), normal(correct)
    if scope not in SCOPES:
        raise ValueError('Choose Names or Address.')
    if where not in (ALL, SAFE, MDB):
        raise ValueError('Unknown type of correction.')
    if not wrong or not correct:
        raise ValueError('Enter both the wrong word and the correct word.')
    if wrong == correct:
        raise ValueError(f'The wrong and correct words are the same: {wrong}')
    if max(len(wrong.split()), len(correct.split())) > MAX_WORDS or max(len(wrong), len(correct)) > 200:
        raise ValueError(f'Use {MAX_WORDS} words or fewer in one correction.')
    return {'id': entry_id(scope, wrong, correct, where), 'scope': scope, 'wrong': wrong, 'correct': correct,
            'where': where, 'reason': str(reason)[:120], 'added_at': time.time()}


def load_dictionary(path: Path) -> list[dict]:
    # A damaged file must stop the app from saving over it, so errors are not hidden here.
    return json.loads(path.read_text(encoding='utf-8'))['entries'] if path.is_file() else []


def save_dictionary(path: Path, entries: list[dict]) -> None:
    write_json(path, {'version': 1, 'entries': entries})


def add_entries(entries: list[dict], new: list[dict]) -> list[dict]:
    """The newest general correction for a word replaces the earlier one."""
    merged = {entry['id']: entry for entry in entries}
    merged.update({entry['id']: entry for entry in new})
    return list(merged.values())


def revision(entries: list[dict]) -> str:
    pairs = sorted((entry['id'], entry['correct'], entry['where']) for entry in entries)
    return hashlib.sha1(json.dumps(pairs).encode()).hexdigest()[:16]


# ---------------------------------------------------------------- replacement

class Rules:
    def __init__(self, entries):
        self.phrases = defaultdict(lambda: defaultdict(list))
        sizes = defaultdict(set)
        for entry in entries:
            words = tuple(word for _, _, word in split_words(entry['scope'], entry['wrong']))
            self.phrases[entry['scope']][words].append(entry)
            sizes[entry['scope'], words[0]].add(len(words))
        self.sizes = {key: sorted(value, reverse=True) for key, value in sizes.items()}

    def matches(self, scope: str, words: list, index: int):
        """Yield (number of words, corrections) starting at this word, longest first."""
        for size in self.sizes.get((scope, words[index][2]), ()):
            key = tuple(word[2] for word in words[index:index + size])
            if len(key) == size and key in self.phrases[scope]:
                yield size, self.phrases[scope][key]

    def replace(self, scope: str, text, truth: str | None = None) -> tuple[object, list[dict]]:
        """Return the corrected text and the corrections used. `truth` is this voter's own MDB
        text in comparison form, or None if the voter is not in the MDB."""
        if not isinstance(text, str) or not text or scope not in self.phrases:
            return text, []
        words = split_words(scope, text)
        original, shift, index, used = text, 0, 0, []
        # One pass over the original words: a corrected word is never corrected again.
        while index < len(words):
            step = 1
            for size, entries in self.matches(scope, words, index):
                start, end = words[index][0] + shift, words[index + size - 1][1] + shift
                if entry := self.choose(entries, text, start, end, truth):
                    text = text[:start] + entry['correct'] + text[end:]
                    shift = len(text) - len(original)
                    used.append(entry)
                    step = size
                    break
            index += step
        return text, used

    @staticmethod
    def choose(entries, text, start, end, truth):
        for entry in entries:
            if entry['where'] == ALL:
                return entry
        if truth is None:
            return next((entry for entry in entries if entry['where'] == SAFE), None)
        current = normal(text)
        if current == truth:
            return None
        best, score = None, similarity(current, truth)
        for entry in entries:
            if entry['where'] == MDB and f" {entry['correct']} " not in f' {truth} ':
                continue
            closeness = similarity(normal(text[:start] + entry['correct'] + text[end:]), truth)
            if closeness > score:
                best, score = entry, closeness
        return best


def split_words(scope: str, text: str) -> list[tuple[int, int, str]]:
    pattern = ADDRESS_WORD if scope == 'address' else WORD
    return [(m.start(), m.end(), word) for m in pattern.finditer(text) if (word := normal_word(m[0]))]


# ---------------------------------------------------------------- finding mistakes

HALF = '\u094d\u200d'
SPLIT_WORD = re.compile(f'({HALF}) +(?=[\u0900-\u097f])')
REPEATED_HALVES = re.compile(f'({HALF})((?:[\u0915-\u0939]\u094d)+)\\2')
NUKTA_CLUSTER = ('\u093c?(?:[\u0915-\u0939]\u093c?\u094d\u200d?)*[\u0915-\u0939]\u093c?'
                 '[\u093e-\u094c\u0962\u0963]*[\u0900-\u0903]*')
REPEATED_NUKTA = re.compile(f'({HALF})({NUKTA_CLUSTER})\\2')
REPEATED_PAIR = re.compile('([\u093e-\u094c]{1,2}[\u0900-\u0903]?)\\1+')


def single_letters(text: str) -> str:
    text = REPEATED_CLUSTER.sub(r'\1\2', REPEATED_HALVES.sub(r'\1\2', text))
    return REPEATED_NUKTA.sub(r'\1\2', text).replace(HALF + '\u093c', '\u093c' + HALF)


def single_signs(text: str) -> str:
    return REPEATED_SIGN.sub(r'\1', REPEATED_PAIR.sub(r'\1', text))


def extra_signs(text: str) -> int:
    return len(text) - len(single_signs(text))


def converter_repair(raw: str, truth: str) -> tuple[str, str] | None:
    """(mistake, repaired text) when the raw text shows a known fault of the PDF text layer
    and undoing it brings the text closer to the MDB."""
    reasons, text = [], raw
    def closer(candidate):
        return similarity(normal(candidate), truth) > similarity(normal(text), truth)
    if normal(text) == truth:
        return None
    joined = SPLIT_WORD.sub(r'\1', text)
    if joined != text and closer(joined):
        reasons.append(SPLIT)
        text = joined
    single = single_letters(text)
    if single != text and normal(text) != truth and closer(single):
        reasons.append(REPEATED)
        text = single
    text = normal(text)
    if 'ऋृ' in text and text != truth and closer(text.replace('ऋृ', 'रृ')):
        reasons.append(WRONG_R)
        text = text.replace('ऋृ', 'रृ')
    if extra_signs(text) > extra_signs(truth) and similarity(single_signs(text), single_signs(truth)) >= .9:
        reasons.append(SIGN)
        text = truth if single_signs(text) == single_signs(truth) else single_signs(text)
    return (', '.join(reasons), text) if reasons else None


def align(site: list[str], truth: list[str]) -> list[tuple[list[str], list[str]]]:
    """Pair the words of two names. One word may face two or three, for split words."""
    a, b = [normal_word(word) for word in site], truth
    start = 0
    while start < min(len(a), len(b)) and a[start] == b[start]:
        start += 1
    end = 0
    while end < min(len(a), len(b)) - start and a[-1 - end] == b[-1 - end]:
        end += 1
    site, a, b = site[start:len(site) - end], a[start:len(a) - end], b[start:len(b) - end]
    if not a or not b:
        return [(site, b)] if a or b else []
    best = {(0, 0): (0.0, None)}
    for i in range(len(a) + 1):
        for j in range(len(b) + 1):
            if (i, j) == (0, 0):
                continue
            options = []
            for x, y in ((1, 1), (2, 1), (3, 1), (1, 2), (1, 3), (1, 0), (0, 1)):
                if i >= x and j >= y:
                    if x and y:
                        left, right = a[i - x:i], b[j - y:j]
                        close = similarity(''.join(left), ''.join(right))
                        # Join words only when that explains them better than any single word does:
                        # यादव / यादव पवन is an added word, not a split one.
                        if x + y > 2 and close <= max(similarity(p, q) for p in left for q in right):
                            continue
                        cost = 1 - close + .02 * (x + y - 2)
                    else:
                        cost = .55
                    options.append((best[i - x, j - y][0] + cost, (x, y)))
            best[i, j] = min(options)
    pairs, i, j = [], len(a), len(b)
    while i or j:
        x, y = best[i, j][1]
        if a[i - x:i] != b[j - y:j]:
            pairs.append((site[i - x:i], b[j - y:j]))
        i, j = i - x, j - y
    return pairs[::-1]


LETTERS_ONLY = re.compile('[^\u0900-\u093b\u093d-\u097f]')


def judge(site_words: list[str], truth_words: list[str]) -> tuple[str, str, str, str] | None:
    """(kind, reason, wrong, correct), or None when a word replacement cannot express it."""
    if not site_words or not truth_words:
        return None
    raw, truth = ' '.join(site_words), ' '.join(truth_words)
    wrong = normal(raw)
    if repair := converter_repair(raw, truth):
        if repair[1] and repair[1] != wrong:
            return 'converter', repair[0], wrong, repair[1]
    if extra_signs(truth) > extra_signs(wrong) and single_signs(truth) == single_signs(wrong):
        return None  # The MDB has the typing mistake here.
    a, b = LETTERS_ONLY.sub('', wrong), LETTERS_ONLY.sub('', truth)
    if not a or not b:
        return None
    if a == b:
        return 'spelling', SYMBOL, wrong, truth
    # Below this the MDB simply has another name, which is not a spelling of this one.
    return ('spelling', SPELLING, wrong, truth) if similarity(a, b) >= .7 else None


def house_key(value) -> str:
    return re.sub(r'\s', '', normal(value).translate(DIGITS)).lstrip('0')


SECTION_NUMBER = re.compile(r'^\s*\d+\s*-\s*')
ADDRESS_MARK = ' मतदान स्थल का पता : '


def compare(rows: list[dict], mdb: dict[str, dict]) -> dict:
    """Compare converted voters with MDB voters by EPIC number.

    rows: dicts with the Excel column names. mdb: EPIC -> name, relative, house, section, part,
    building (already in comparison form)."""
    counts = Counter(voters=len(rows), mdb_voters=len(mdb))
    vocabulary = {word for voter in mdb.values() for field in ('name', 'relative') for word in voter[field].split()}
    found = {}                       # (scope, wrong) -> Counter of (kind, reason, correct)
    exact = Counter()                # (scope, wrong, correct) where the correction equals the MDB word
    truths = {field: {} for field in NAME_FIELDS}
    agree = {field: bytearray(b'0' * len(rows)) for field in NAME_FIELDS}
    cache = {}

    def note(scope, result, truth_text):
        kind, reason, wrong, correct = result
        found.setdefault((scope, wrong), Counter())[kind, reason, correct] += 1
        if correct == truth_text:
            exact[scope, wrong, correct] += 1

    addresses = defaultdict(lambda: [0, Counter()])
    for index, row in enumerate(rows):
        epic = normal(row.get('Epic')).upper()
        voter = mdb.get(epic) if epic else None
        counts['matched' if voter else 'not_in_mdb' if epic else 'no_epic'] += 1
        same = True
        for field, key in zip(NAME_FIELDS, ('name', 'relative')):
            raw = row.get(field) or ''
            if not voter:
                # No MDB record: only join a split word that the MDB uses for other voters.
                for m in SPLIT_WORD.finditer(raw):
                    left, right = raw[:m.end(1)].split()[-1], raw[m.end():].split()[0]
                    joined = normal_word(left + right)
                    if joined in vocabulary:
                        note('names', ('converter', SPLIT, normal(left + ' ' + right), joined), None)
                continue
            truth = voter[key]
            if normal(raw) == truth:
                agree[field][index] = 49  # '1'
                continue
            same = False
            truths[field][index] = truth
            if (raw, truth) not in cache:
                pairs = align(raw.split(), truth.split()) if raw and truth else []
                cache[raw, truth] = [(judge(a, b), ' '.join(b)) for a, b in pairs] or [(None, '')]
            for result, truth_text in cache[raw, truth]:
                if result:
                    note('names', result, truth_text)
                else:
                    counts['other_words'] += 1
        if voter:
            if house_key(row.get('House')) != house_key(voter['house']):
                counts['house_differs'] += 1
                same = False
            counts['all_match'] += same
        section = SECTION_NUMBER.sub('', row.get('Section') or '')
        station, _, address = (row.get('Booth') or '').partition(ADDRESS_MARK)
        for text, key in ((section, 'section'), (station, 'part'), (address, 'building')):
            if text:
                item = addresses[text]
                item[0] += 1
                if voter and voter[key]:
                    item[1][voter[key]] += 1

    for text, (_, options) in addresses.items():
        if not options or normal(text) in options:
            continue
        # The old roll often has different sections, so look only for converter faults here.
        clean_text = normal(single_signs(single_letters(SPLIT_WORD.sub(r'\1', text))))
        near = max(options, key=lambda option: similarity(clean_text, single_signs(option)))
        if similarity(clean_text, single_signs(near)) < .85:
            continue
        for a, b in align(text.split(), near.split()):
            result = judge(a, b)
            if result and result[0] == 'converter':
                note('address', result, ' '.join(b))

    suggestions = []
    for (scope, wrong), options in found.items():
        faults, spellings = Counter(), Counter()
        for (kind, reason, correct), number in options.items():
            (faults if kind == 'converter' else spellings)[reason, correct] += number
        if faults:
            (reason, correct), _ = max(faults.items(), key=lambda item: (item[1], item[0]))
            suggestions.append({**make_entry(scope, wrong, correct, SAFE, reason), 'kind': 'converter',
                'trusted': exact[scope, wrong, correct] > 0 or (scope == 'names' and
                    all(word in vocabulary for word in correct.split()))})
        for reason, correct in spellings:
            suggestions.append({**make_entry(scope, wrong, correct, MDB, reason), 'kind': 'spelling', 'trusted': False})
    for item in suggestions:
        item.update(affected=0, also_in_mdb=0)

    # Use the same replacement code as the final fix, so the numbers shown are the real ones.
    rules = Rules(suggestions)
    seen = {}
    for index, row in enumerate(rows):
        for scope, fields in SCOPES.items():
            for field in fields:
                text = row.get(field)
                if not text or scope not in rules.phrases:
                    continue
                if field in agree and agree[field][index] == 49:
                    if text not in seen:
                        words = split_words(scope, text)
                        seen[text] = [entry for i in range(len(words)) for _, entries in rules.matches(scope, words, i)
                                      for entry in entries if entry['where'] == SAFE]
                    for entry in seen[text]:
                        entry['also_in_mdb'] += 1
                    continue
                truth = truths[field].get(index) if field in truths else None
                if (scope, text, truth) not in seen:
                    seen[scope, text, truth] = rules.replace(scope, text, truth)[1]
                for entry in seen[scope, text, truth]:
                    entry['affected'] += 1
    suggestions = [item for item in suggestions if item['affected']]
    for item in suggestions:
        # Tick only clear converter faults. The newer roll may be the one with the right spelling.
        item['recommended'] = item.pop('trusted') and item['also_in_mdb'] * 10 <= item['affected']
        del item['added_at']
    suggestions.sort(key=lambda item: (item['kind'], not item['recommended'], -item['affected'], item['wrong']))
    return {'counts': dict(counts), 'suggestions': suggestions,
            'truths': {field: {str(k): v for k, v in values.items()} for field, values in truths.items()},
            'agree': {field: values.decode() for field, values in agree.items()}}
