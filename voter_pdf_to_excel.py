#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Convert Hindi ECI voter-card PDFs to the exact columns of an XLSX reference.

Default: GPU PP-OCRv5 Devanagari recognition at two resolutions, with PDF
coordinates protecting card boundaries. No cloud OCR or generative name repair.
Run --help. See README.md for setup, scope, audit semantics and limitations.
"""
from __future__ import annotations

import argparse
import csv
from collections import Counter
from dataclasses import dataclass
import hashlib
from importlib.metadata import version as package_version
from itertools import chain, zip_longest
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import time
import unicodedata

import numpy as np
import openpyxl
import pymupdf

VERSION = '1.1.0'
ROOT = Path(__file__).resolve().parent
HEADERS = ['Page', 'Data', 'SerialNo', 'LoksabhaName', 'AssemblyName', 'Booth',
           'Part', 'Section', 'Epic', 'NirvachakName', 'RelativeType',
           'RelativeName', 'Age', 'House', 'Gender', 'MobileNo',
           'NirvachakNameEng', 'RelativeNameEng']
MODEL = 'devanagari_PP-OCRv5_mobile_rec'
ID_PATTERN = re.compile(r'\b(?:[A-Za-z]{3}\d{7}|[A-Za-z]{2}[\\/]\d{2}[\\/]\d{3}[\\/]\d{6,7})\b')
DIGITS = str.maketrans('०१२३४५६७८९', '0123456789')
XML_CONTROLS = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f]')


def clean(text: str) -> str:
    """NFC, never ASCII conversion; preserve Devanagari matras/nukta/joiners."""
    text = unicodedata.normalize('NFC', XML_CONTROLS.sub('', str(text or '')))
    return re.sub(r'[ \t\r\f\v]+', ' ', text.replace('\u200b', '').replace('\ufeff', '')).strip()


def compare_key(text: str) -> str:
    return re.sub(r'[\s\u200c\u200d]', '', clean(text))


# The ECI PDFs print correctly, but their hidden text layer is damaged:
#   - after halant + ZWJ, the last cluster is stored twice (गुप्\u200dताता for गुप्ता);
#   - a vowel sign, anusvara or halant is stored twice (सिंंह for सिंह).
# The ZWJ requirement keeps genuine repeated letters in names untouched.
CLUSTER = ('(?:[\u0915-\u0939]\u093c?\u094d\u200d?)*[\u0915-\u0939]\u093c?'
           '[\u093e-\u094c\u0962\u0963]?[\u0901-\u0903]?')
REPEATED_CLUSTER = re.compile(f'(\u094d\u200d)({CLUSTER})\\2')
REPEATED_SIGN = re.compile('([\u0900-\u0903\u093e-\u094d])\\1+')
# Glyph numbers in the embedded Noto Sans fonts whose Unicode mapping is wrong:
# the page shows ऋ / ृ while the text layer says र / र्.
MISMAPPED_GLYPHS = {3755: 'ऋ', 3811: 'ृ'}
# Marks a repeated sign that the roll itself prints twice, so it is not collapsed.
PRINTED_TWICE = '\ue000'


def repair_pdf_text(text: str) -> str:
    """Undo repetition in raw PDF text. Apply once only, and never to OCR readings:
    a second pass would shorten names such as झिन्\u200dनन that are now correct."""
    return REPEATED_SIGN.sub(r'\1', REPEATED_CLUSTER.sub(r'\1\2', text)).replace(PRINTED_TWICE, '')


def suspicious(text: str) -> bool:
    # Suspicion only: never globally delete repeated letters in people's names.
    return bool(re.search(r'\ufffd|\(cid:\d+\)|्[\u200c\u200d]+|([क-ह])\1', text))


def log(message: str) -> None:
    print(time.strftime('%H:%M:%S'), message, flush=True)


def write_json(path: Path, value) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(path.suffix + '.tmp')
    temporary.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding='utf-8')
    # A Windows status reader can briefly block atomic replacement.
    for delay in (.01, .025, .05, .1, .2, .4):
        try:
            temporary.replace(path)
            return
        except PermissionError:
            time.sleep(delay)
    temporary.replace(path)


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open('rb') as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(chunk)
    return digest.hexdigest()


def read_schema(path: Path, sheet_name: str | None = None) -> tuple[list[str], str]:
    path = Path(os.path.expandvars(str(path).strip().strip('"'))).expanduser()
    if not path.is_file():
        raise ValueError(f'Template must be an existing file, not a folder or empty path: {str(path)!r}')
    suffix = path.suffix.lower()
    if suffix == '.csv':
        with path.open(encoding='utf-8-sig', newline='') as stream:
            headers = next(csv.reader(stream), [])
        if len(headers) != len(HEADERS) or len(set(headers)) != len(HEADERS) or set(headers) != set(HEADERS):
            raise ValueError(f'Reference CSV must contain the expected 18 unique headers: {path}')
        return headers, sheet_name or 'Sheet1'
    if suffix not in {'.xlsx', '.xlsm', '.xltx', '.xltm'}:
        raise ValueError(f'Unsupported template path {str(path)!r} (extension {suffix!r}). Select the actual .csv or .xlsx file.')
    # read_only avoids materializing the reference's 316,430 existing records.
    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        ws = wb[sheet_name] if sheet_name else wb.worksheets[0]
        headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        if len(headers) != len(set(headers)) or set(headers) != set(HEADERS):
            raise ValueError(f'Template must have these 18 unique headers in row 1: {HEADERS}. Got: {headers}')
        return headers, ws.title
    finally:
        wb.close()


@dataclass
class Line:
    text: str
    box: list[float]
    baseline: float
    size: float
    space_after: bool = False
    wrapped: bool = False


def point(origin) -> tuple[float, float]:
    return round(origin[0], 2), round(origin[1], 2)


def glyph_corrections(page) -> dict:
    """What the drawn glyphs say at positions where the text layer is unreliable."""
    letters = {}
    for span in page.get_texttrace():
        if 'NotoSans' not in span['font']:
            continue
        previous = None
        for code, glyph, origin, _ in span['chars']:
            if code == 0x930 and glyph in MISMAPPED_GLYPHS:
                letters[point(origin)] = MISMAPPED_GLYPHS[glyph]
            # A false repeat has no glyph of its own; a printed one does.
            if glyph > 0 and code == previous and REPEATED_SIGN.match(chr(code) * 2):
                letters[point(origin), chr(code)] = PRINTED_TWICE
            previous = code if glyph > 0 else None
    return letters


def line_text(spans, letters) -> str:
    result, skip_halant, previous = [], False, None
    chars = list(chain.from_iterable(span['chars'] for span in spans))
    for index, char in enumerate(chars):
        if skip_halant and char['c'] == '\u094d':
            skip_halant = False
            continue
        letter = None
        if char['c'] == 'र' and letters:
            letter = letters.get(point(char['origin']))
            if letter == 'ृ' and not (index + 1 < len(chars) and chars[index + 1]['c'] == '\u094d'):
                letter = None  # a real र sharing the position, as in श्रृंगार
        elif char['c'] == previous and (point(char['origin']), previous) in letters:
            result.append(PRINTED_TWICE)
        previous = char['c']
        skip_halant = letter == 'ृ'
        result.append(letter or char['c'])
    return ''.join(result)


def continues_line(previous: Line, line: Line) -> bool:
    """One printed line that the PDF stores as two adjacent pieces."""
    return (abs(previous.baseline - line.baseline) < previous.size * .2
            and -previous.size * .2 <= line.box[0] - previous.box[2] <= previous.size * 2)


def cover_text(page) -> str:
    """page.get_text() with split lines joined and the damaged text layer repaired."""
    result, previous = [], None
    for line in page_lines(page):
        if previous and previous.text.endswith('ि') and not previous.space_after and continues_line(previous, line):
            result[-1] += line.text
        else:
            result.append(line.text)
        previous = line
    return '\n'.join(result) + '\n'


VALUE_LABEL = re.compile(r'^(नाम|(पिता|पति|माता|अन्य|अभिभावक)(\s*का\s*नाम)?|मकान\s*(संख्या|सं०|नंबर|नं\.?))\s*[:：\-]')


def join_split_values(lines: list[Line]) -> list[Line]:
    """Put back the rest of a name or house number stored as a separate text line.

    Pieces on the same baseline are one word unless the PDF has a space there.
    Text on the next baseline is a wrapped value and starts a new word.
    """
    result = []
    for line in lines:
        previous = result[-1] if result else None
        if not line.text:
            if previous and VALUE_LABEL.match(previous.text):
                previous.space_after = True
                previous.baseline = max(previous.baseline, line.baseline)  # blank line inside a value
            continue
        if previous and VALUE_LABEL.match(previous.text) and not re.match(r'^[^:：]{1,20}[:：]', line.text):
            wrapped = 0 < line.baseline - previous.baseline <= previous.size * 1.8
            if wrapped or continues_line(previous, line):
                gap = ' ' if wrapped or previous.space_after else ''
                box = [min(previous.box[0], line.box[0]), min(previous.box[1], line.box[1]),
                       max(previous.box[2], line.box[2]), max(previous.box[3], line.box[3])]
                rest = line.text
                if not gap and rest[0] == previous.text[-1] and REPEATED_SIGN.match(rest[0] * 2):
                    rest = rest[1:]
                result[-1] = Line(clean(previous.text + gap + rest), box,
                                  line.baseline, previous.size, line.space_after, previous.wrapped or wrapped)
                continue
        result.append(line)
    return result


def page_lines(page) -> list[Line]:
    result = []
    letters = glyph_corrections(page)
    for block in page.get_text('rawdict', flags=pymupdf.TEXTFLAGS_DICT & ~pymupdf.TEXT_PRESERVE_IMAGES)['blocks']:
        if block['type'] != 0:
            continue
        for line in block['lines']:
            spans = line['spans']
            text = line_text(spans, letters)
            result.append(Line(clean(repair_pdf_text(text)), list(line['bbox']),
                               spans[0]['chars'][0]['origin'][1], max(s['size'] for s in spans),
                               text[-1:].isspace()))
    return result


def inside(line: Line, box) -> bool:
    x = (line.box[0] + line.box[2]) / 2
    y = line.baseline - line.size * .35
    return box[0] <= x <= box[2] and box[1] <= y <= box[3]


def card_rectangles(page) -> list[list[float]]:
    """Reconstruct the outer voter boxes from horizontal vector borders.

    ECI draws each border independently; get_drawings() does not return a single
    rectangle. Width/height constraints exclude photo and serial-number boxes.
    """
    groups = {}
    for drawing in page.get_drawings():
        box = drawing['rect']
        if box.height <= 1.5 and .24 * page.rect.width < box.width < .38 * page.rect.width:
            key = (round(box.x0), round(box.x1))
            groups.setdefault(key, []).append((box.y0 + box.y1) / 2)
    boxes = []
    for (left, right), ys in groups.items():
        ys = sorted(set(round(y, 1) for y in ys))
        for top, bottom in zip(ys, ys[1:]):
            if .045 * page.rect.height < bottom - top < .14 * page.rect.height:
                boxes.append([left + .6, top + .6, right - .6, bottom - .6])
    return sorted(boxes, key=lambda r: (round(r[1] / 4), r[0]))


def raster_cards(page, dpi: int = 160) -> list[list[float]]:
    """Fallback for scanned, axis-aligned three-column ECI grids; no blind slicing."""
    import cv2
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY, alpha=False)
    gray = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width)
    binary = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)[1]
    contours, _ = cv2.findContours(binary, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
    candidates = []
    scale = dpi / 72
    for contour in contours:
        x, y, w, h = cv2.boundingRect(contour)
        if .24 * pix.width < w < .38 * pix.width and .045 * pix.height < h < .14 * pix.height:
            box = [x / scale, y / scale, (x + w) / scale, (y + h) / scale]
            if not any(abs(box[0] - b[0]) < 4 and abs(box[1] - b[1]) < 4 for b in candidates):
                candidates.append(box)
    return sorted(candidates, key=lambda r: (round(r[1] / 4), r[0]))


def crop(page, box, dpi: int):
    rectangle = pymupdf.Rect(box) & page.rect
    pix = page.get_pixmap(clip=rectangle, dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
    # Paddle uses OpenCV BGR arrays. White margin avoids clipping first/last glyph.
    bgr = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width, 3)[:, :, ::-1].copy()
    return np.pad(bgr, ((6, 6), (6, 6), (0, 0)), constant_values=255)


def line_box(line: Line, card: list[float] | None = None) -> list[float]:
    box = [line.box[0] - 1, line.baseline - line.size * .95,
           line.box[2] + 2, line.baseline + line.size * .32]
    if card:
        box = [max(box[0], card[0]), max(box[1], card[1]),
               min(box[2], card[2]), min(box[3], card[3])]
    return box


def parse_fields(lines: list[str]) -> dict:
    """Labels, not guessed word order, separate voter and relative names."""
    fields = {name: None for name in ['SerialNo', 'Epic', 'NirvachakName',
                                     'RelativeType', 'RelativeName', 'House', 'Age', 'Gender']}
    for text in lines:
        text = clean(text)
        numeric = text.translate(DIGITS)
        identity = ID_PATTERN.search(text)
        if identity:
            fields['Epic'] = identity.group()
            serial = re.match(r'^\s*(\d+)\s+', numeric)
            if serial:
                fields['SerialNo'] = int(serial.group(1))
        elif re.fullmatch(r'\d{1,6}', numeric) and fields['SerialNo'] is None:
            fields['SerialNo'] = int(numeric)
        name = re.match(r'^नाम\s*[:：\-]\s*(.*)$', text)
        if name:
            fields['NirvachakName'] = clean(name.group(1)) or None
        relative = re.match(r'^(पिता|पति|माता|अन्य|अभिभावक)(?:\s*का\s*नाम)?\s*[:：\-]\s*(.*)$', text)
        if relative:
            fields['RelativeType'], fields['RelativeName'] = relative.group(1), clean(relative.group(2)) or None
        house = re.search(r'मकान\s*(?:संख्या|सं०|नंबर|नं\.?)\s*[:：\-]\s*(.*)', text)
        if house:
            fields['House'] = clean(house.group(1)) or None
        age = re.search(r'आयु\s*[:：\-]\s*(\d{1,3})', numeric)
        if age:
            fields['Age'] = int(age.group(1))
            if re.search(r'महिला(?:\s|$)', text):
                fields['Gender'] = 'महिला'
            elif re.search(r'पुरुष(?:\s|$)', text):
                fields['Gender'] = 'पुरुष'
            elif re.search(r'तृतीय|अन्य', text):
                fields['Gender'] = 'तृतीय लिंग'
    return fields


COVER_LABELS = {
    'Assembly constituency': r'विधानसभा निर्वाचन क्षेत्र[^:：]*',
    'Part number': r'भाग संख्या',
    'Parliamentary constituency': r'संसदीय निर्वाचन क्षेत्र[^:：]*',
    'Revision year': 'पुनरीक्षण का वर्ष', 'Qualifying date': 'अर्हता तिथि',
    'Revision type': 'पुनरीक्षण का प्रकार', 'Publication date': 'प्रकाशन की तिथि',
    'Roll identification': 'निर्वाचक नामावली की पहचान',
    'Sections': 'भाग में अनुभागों की संख्या और नाम',
    'Town or village': 'मुख्य कस्बा अथवा ग्राम', 'Ward': 'वार्ड', 'Post office': 'डाकघर',
    'Police station': 'थाना', 'Panchayat': 'पंचायत', 'Block': 'ब्लॉक',
    'Tehsil': 'तहसील', 'District': 'जिला', 'PIN code': 'पिन कोड',
    'Polling station type': r'मतदान स्थल के प्रकार[^:：]*',
    'Polling station number and name': 'मतदान स्थल की संख्या और नाम',
    'Polling station address': 'मतदान स्थल का पता',
    'Auxiliary polling stations': r'इस भाग में सहायक मतदान स्थलों की\s+संख्या',
}


def parse_cover(text):
    """Read the labeled fields in PDF content order, including wrapped and empty values."""
    fields = {}
    labels = list(COVER_LABELS.items())
    pattern = '|'.join(f'(?P<f{i}>{label})' for i, (_, label) in enumerate(labels))
    boundaries = list(re.finditer(
        rf'^[ \t]*(?:(?:{pattern})\s*[:：][ \t:：]*|[१-४1-4][.]\s*[^\n]+)', text, re.M))
    for index, match in enumerate(boundaries):
        if match.lastgroup:
            end = boundaries[index + 1].start() if index + 1 < len(boundaries) else len(text)
            name = labels[int(match.lastgroup[1:])][0]
            value = clean(text[match.end():end])
            fields[name] = (value if name == 'Sections' else ' '.join(value.split())) or None
    title = re.search(r'^\s*(निर्वाचक नामावली[^\n]*)', text)
    fields['Roll title'] = clean(title[1]) if title else None
    fields['Cover text'] = clean(text) or None
    # Only accept a complete row following the printed gender headings in section 4.
    expected = {}
    section = re.search(r'(?m)^\s*[4४]\.?\s*निर्वाचकों की संख्या', text)
    if section:
        table = text[section.end():].translate(DIGITS)
        row = re.search(r'पुरुष\s+महिला\s+(?:तृतीय\s+लिं+ं?ग|अन्य)\s+कुल\s+'
                        r'(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)(?!\S|\s+\d)', table)
        if row:
            expected = dict(zip(('first', 'last', 'male', 'female', 'third', 'total'), map(int, row.groups())))
    return fields, expected


def voter_metadata(cover):
    booth = cover.get('Polling station number and name')
    address = cover.get('Polling station address')
    if booth and address:
        booth += ' मतदान स्थल का पता : ' + address
    return {'AssemblyName': cover.get('Assembly constituency'),
            'LoksabhaName': cover.get('Parliamentary constituency'),
            'Part': cover.get('Part number'), 'Booth': booth}


def extract_metadata(doc) -> tuple[dict, dict]:
    cover, expected = parse_cover(cover_text(doc[0]))
    return voter_metadata(cover), expected


def section_at(lines: list[Line], card: list[float]) -> str | None:
    sections = [line for line in lines if 'अनुभाग संख्या और नाम' in line.text and line.box[1] <= card[1]]
    if not sections:
        return None
    text = max(sections, key=lambda line: line.box[1]).text
    return clean(text.split(':', 1)[-1])


# Deterministic Hindi -> ASCII romanization, explicitly derived, never official
# English spelling. Vowel length is simplified to common English-name spelling.
CONSONANTS = dict(zip('कखगघङचछजझञटठडढणतथदधनपफबभमयरलवशषसहळ',
    ['k','kh','g','gh','ng','ch','chh','j','jh','ny','t','th','d','dh','n',
     't','th','d','dh','n','p','ph','b','bh','m','y','r','l','v','sh','sh','s','h','l']))
VOWELS = dict(zip('अआइईउऊऋॠऌॡएऐओऔऍऑ',
                  ['a','a','i','i','u','u','ri','ri','li','li','e','ai','o','au','e','o']))
MATRAS = dict(zip('ािीुूृॄॢॣेैोौॅॉ',
                  ['a','i','i','u','u','ri','ri','li','li','e','ai','o','au','e','o']))
NUKTA = {'क':'q', 'ख':'kh', 'ग':'gh', 'ज':'z', 'ड':'r', 'ढ':'rh', 'फ':'f', 'य':'y'}


def romanize(text: str | None) -> str | None:
    if not text:
        return None
    words = re.split(r'(\s+)', unicodedata.normalize('NFD', clean(text)))
    result = []
    for word in words:
        pieces, i = [], 0
        while i < len(word):
            ch = word[i]
            if ch in CONSONANTS:
                base = CONSONANTS[ch]
                i += 1
                if i < len(word) and word[i] == '़':
                    base = NUKTA.get(ch, base)
                    i += 1
                following = word[i] if i < len(word) else ''
                if following in MATRAS:
                    pieces.append(base + MATRAS[following]); i += 1
                elif following == '्':
                    pieces.append(base); i += 1
                else:
                    pieces.append(base + ('a' if i < len(word) or len(word) == 1 else ''))
                continue
            if ch in VOWELS:
                pieces.append(VOWELS[ch])
            elif ch in 'ंँ':
                following = word[i + 1:i + 2]
                pieces.append('m' if following in 'पफबभम' and following else 'n')
            elif ch == 'ः':
                pieces.append('h')
            elif ch not in '\u200c\u200d़्':
                pieces.append(ch.translate(DIGITS))
            i += 1
        result.append(''.join(pieces))
    return ''.join(result).upper()


class HindiOCR:
    def __init__(self, args):
        os.environ.setdefault('PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK', 'True')
        os.environ.setdefault('FLAGS_allocator_strategy', 'auto_growth')
        os.environ.setdefault('PADDLE_PDX_CACHE_HOME', str(args.cache_dir / 'models'))
        os.environ.setdefault('HF_HOME', str(args.cache_dir / 'huggingface'))
        log('Loading PaddleOCR (first import can take a few minutes on Windows)...')
        # Windows: Paddle and PyTorch ship overlapping native dependencies.
        # Loading Paddle first reproduces WinError 127 in torch/lib/shm.dll.
        # PaddleX may import torch transitively even for Paddle-only inference.
        # Initialize its DLLs first when installed; GPU inference remains Paddle.
        if os.name == 'nt':
            import importlib.util
            if importlib.util.find_spec('torch') is not None:
                import torch  # noqa: F401
        from paddleocr import TextRecognition
        import paddle
        if args.device == 'auto':
            self.device = 'gpu:0' if paddle.is_compiled_with_cuda() and paddle.device.cuda.device_count() else 'cpu'
        else:
            self.device = args.device
        if self.device.startswith('gpu') and not paddle.is_compiled_with_cuda():
            raise RuntimeError('GPU requested, but this Python has CPU-only Paddle. See setup.ps1; no silent CPU fallback.')
        paddle.set_device(self.device)
        (paddle.ones([4]) + 1).numpy()  # catches unsupported CUDA/GPU wheels
        self.info = {'paddle': paddle.__version__, 'cuda': paddle.version.cuda(),
                     'device': self.device, 'model': MODEL}
        model_dir = args.model_dir
        if model_dir is None:
            cached = Path.home() / '.paddlex' / 'official_models' / MODEL
            try:
                with (cached / 'inference.yml').open('rb') as stream:
                    stream.read(1)
                model_dir = cached
            except OSError:
                pass
        self.model_dir = model_dir
        options = dict(model_name=MODEL, device=self.device, enable_mkldnn=False)
        if model_dir:
            options['model_dir'] = str(model_dir)
        self.model = TextRecognition(**options)
        self.batch = args.batch_size
        self.pipeline = None
        log(f'OCR ready: {MODEL} on {self.device}')

    def recognize(self, images: list[np.ndarray]) -> list[dict]:
        if not images:
            return []
        output = []
        for offset in range(0, len(images), self.batch):
            batch = images[offset:offset + self.batch]
            try:
                predictions = list(self.model.predict(input=batch, batch_size=len(batch)))
            except (RuntimeError, MemoryError) as error:
                if len(batch) > 1 and re.search(r'out.of.memory|ResourceExhausted|memory allocation', str(error), re.I):
                    self.batch = max(1, self.batch // 2)
                    return self.recognize(images)  # restart this bounded page, preserve order
                raise
            for item in predictions:
                data = item.json
                if isinstance(data, str):
                    data = json.loads(data)
                data = data.get('res', data)
                output.append({'text': clean(data['rec_text']), 'confidence': float(data['rec_score'])})
        if len(output) != len(images):
            raise RuntimeError(f'OCR returned {len(output)} results for {len(images)} crops. Refusing misaligned rows.')
        return output

    def recognize_card(self, image) -> list[dict]:
        if self.pipeline is None:
            from paddleocr import PaddleOCR
            options = dict(text_detection_model_name='PP-OCRv5_server_det',
                           text_recognition_model_name=MODEL, device=self.device,
                           use_doc_orientation_classify=False, use_doc_unwarping=False,
                           use_textline_orientation=False, enable_mkldnn=False,
                           text_rec_score_thresh=0.0, text_recognition_batch_size=self.batch)
            if self.model_dir:
                options['text_recognition_model_dir'] = str(self.model_dir)
            self.pipeline = PaddleOCR(**options)
        results = list(self.pipeline.predict(image))
        data = results[0].json
        if isinstance(data, str):
            data = json.loads(data)
        data = data.get('res', data)
        lines = [{'text': clean(text), 'confidence': float(score), 'box': box}
                 for text, score, box in zip(data['rec_texts'], data['rec_scores'], data['rec_boxes'])]
        return sorted(lines, key=lambda line: (round(line['box'][1] / 12), line['box'][0]))


def choose_reading(field: str, pdf_value, readings: list[dict], minimum: float) -> tuple[object, dict]:
    candidates = []
    for reading in readings:
        value = parse_fields([reading['text']]).get(field)
        if value not in (None, ''):
            candidates.append({**reading, 'value': value})
    audit = {'pdf': pdf_value, 'readings': readings, 'candidates': candidates,
             'selected_source': 'pdf', 'review_reasons': []}
    if not candidates:
        audit['review_reasons'].append('ocr_field_not_recognized')
        return pdf_value, audit
    best = max(candidates, key=lambda item: item['confidence'])
    agreed = len(candidates) >= 2 and len({compare_key(str(item['value'])) for item in candidates}) == 1
    agrees_pdf = compare_key(str(best['value'])) == compare_key(str(pdf_value or ''))
    if len(candidates) < len(readings):
        audit['review_reasons'].append('one_ocr_pass_did_not_parse')
    if best['confidence'] < minimum:
        audit['review_reasons'].append('low_ocr_confidence')
        if not pdf_value or suspicious(str(pdf_value)):
            audit['selected_source'] = 'ocr_low_confidence'
            return best['value'], audit
        return pdf_value, audit
    if len(candidates) > 1 and not agreed:
        audit['review_reasons'].append('ocr_passes_disagree')
    if not agrees_pdf and not agreed:
        audit['review_reasons'].append('pdf_ocr_disagreement')
    if not agrees_pdf and agreed:
        # Same-model agreement is useful, but NOT independent verification.
        audit['review_reasons'].append('ocr_replaced_pdf_text')
    if agrees_pdf and pdf_value and not suspicious(str(pdf_value)):
        audit['selected_source'] = 'pdf_ocr_agreement'
        return pdf_value, audit
    audit['selected_source'] = 'ocr_consensus' if agreed else 'ocr'
    return best['value'], audit


def process_page(page, metadata: dict, engine, args) -> dict:
    lines = page_lines(page)
    if 'निर्वाचकों का सार' in page.get_text() and not any(re.match(r'^नाम\s*:', line.text) for line in lines):
        return {'records': [], 'issues': []}
    boxes = card_rectangles(page)
    raster = False
    if not boxes and not lines and 1 < page.number < args.pdf_pages - 1:
        boxes, raster = raster_cards(page), True
    records, tasks, issues = [], [], []
    if not boxes:
        if any(re.match(r'^नाम\s*:', line.text) for line in lines):
            issues.append('voter_text_found_but_no_card_borders')
        elif not lines and 1 < page.number < args.pdf_pages - 1:
            issues.append('unreadable_or_unsupported_scanned_page')
        return {'records': [], 'issues': issues}
    for index, box in enumerate(boxes, 1):
        own_lines = join_split_values([line for line in lines if inside(line, box)])
        fields = parse_fields([line.text for line in own_lines])
        raw_lines = [line.text for line in own_lines]
        if not fields['NirvachakName'] and not fields['Epic'] and not raster:
            issues.append(f'box_{index}_has_no_recognized_identity')
            continue
        record = {header: None for header in HEADERS}
        record.update(metadata)
        record.update(fields)
        record.update(Page=f'{page.number + 1:04d}', Data=f'{index:04d}', Section=section_at(lines, box) or metadata.get('Section'))
        audit = {'page': page.number + 1, 'card': index, 'box': box, 'pdf_lines': raw_lines,
                 'fields': {}, 'review_reasons': [], 'engine': 'text-only' if engine is None else 'hybrid'}
        incomplete = any(fields[field] is None for field in ['SerialNo', 'Epic', 'NirvachakName', 'RelativeName', 'House', 'Age', 'Gender'])
        if raster or (incomplete and engine is not None):
            if engine is None:
                raise ValueError('Scanned cards require OCR; --text-only cannot read this page.')
            first = engine.recognize_card(crop(page, box, args.dpi))
            second = engine.recognize_card(crop(page, box, args.retry_dpi))
            first_fields = parse_fields([line['text'] for line in first])
            second_fields = parse_fields([line['text'] for line in second])
            for key, value in first_fields.items():
                if record[key] is None:
                    record[key] = value
            audit['scan_ocr'] = [first, second]
            audit['review_reasons'].append('full_card_ocr_requires_review')
            for field in first_fields:
                if first_fields[field] != second_fields[field]:
                    audit['review_reasons'].append(f'{field}:ocr_passes_disagree')
        elif engine is not None:
            # Recognize ALL names, even when the text layer appears plausible.
            # Also verify relative type, house, age and gender in their own lines.
            for line in own_lines:
                parsed = parse_fields([line.text])
                targets = [key for key in ['NirvachakName', 'RelativeName', 'RelativeType', 'House', 'Age', 'Gender']
                           if parsed.get(key) is not None]
                if targets and line.wrapped:
                    # The recognizer reads one line; it would cut the wrapped value again.
                    audit['review_reasons'].append('wrapped_value_pdf_text_kept')
                elif targets:
                    tasks.append((len(records), line_box(line, box), targets))
        else:
            audit['review_reasons'].append('ocr_not_run')
        records.append({'values': record, 'audit': audit})
    if tasks:
        first = engine.recognize([crop(page, box, args.dpi) for _, box, _ in tasks])
        second = engine.recognize([crop(page, box, args.retry_dpi) for _, box, _ in tasks])
        for (index, _, fields), a, b in zip(tasks, first, second):
            record, audit = records[index]['values'], records[index]['audit']
            for field in fields:
                selected, evidence = choose_reading(field, record[field],
                    [dict(a, dpi=args.dpi), dict(b, dpi=args.retry_dpi)], args.min_confidence)
                # Numerical/identifier-like facts in a working PDF layer are
                # retained on OCR conflict. Hindi name glyphs use OCR selection.
                if field in ['House', 'Age', 'Gender', 'RelativeType'] and record[field] is not None:
                    if compare_key(str(selected)) != compare_key(str(record[field])):
                        evidence['review_reasons'].append('structured_field_conflict_pdf_retained')
                    selected = record[field]
                    evidence['selected_source'] = 'pdf_verified' if not evidence['review_reasons'] else 'pdf'
                record[field] = selected
                audit['fields'][field] = evidence
                audit['review_reasons'].extend(f'{field}:{reason}' for reason in evidence['review_reasons'])
    for entry in records:
        values, audit = entry['values'], entry['audit']
        for field in ['SerialNo', 'Epic', 'NirvachakName', 'RelativeType', 'RelativeName', 'Age', 'House', 'Gender']:
            if values[field] is None or values[field] == '':
                audit['review_reasons'].append(f'{field}:missing')
        if values['Age'] is not None and not 18 <= values['Age'] <= 120:
            audit['review_reasons'].append('Age:outside_expected_range')
        if any('विलोपित' in text or 'DELETED' in text.upper() for text in audit['pdf_lines']):
            audit['review_reasons'].append('source_has_deletion_marker')
        if args.english == 'transliterate':
            values['NirvachakNameEng'] = romanize(values['NirvachakName'])
            values['RelativeNameEng'] = romanize(values['RelativeName'])
            audit['derived_fields'] = ['NirvachakNameEng', 'RelativeNameEng']
        audit['review_reasons'] = sorted(set(audit['review_reasons']))
        if audit['review_reasons'] and not args.no_review_images:
            destination = args.review_dir / f'page_{page.number + 1:04d}_card_{audit["card"]:02d}.png'
            destination.parent.mkdir(parents=True, exist_ok=True)
            page.get_pixmap(clip=pymupdf.Rect(audit['box']), dpi=250, alpha=False).save(destination)
            audit['review_image'] = str(destination)
    return {'records': records, 'issues': issues}


COUNT_LABELS = {'male': 'Male', 'female': 'Female', 'third': 'Third gender', 'total': 'Total'}


def validate(records: list[dict], expected: dict, full_run: bool) -> dict:
    values = [record['values'] for record in records]
    serials = [row['SerialNo'] for row in values if row['SerialNo'] is not None]
    ids = [row['Epic'] for row in values if row['Epic']]
    counts = Counter(row['Gender'] for row in values)
    missing = []
    if expected and full_run:
        missing = sorted(set(range(expected['first'], expected['last'] + 1)) - set(serials))
    errors = []
    actual = dict(male=counts['पुरुष'], female=counts['महिला'], third=counts['तृतीय लिंग'],
                  total=len(values))
    if not full_run:
        count_message = 'Counts unchecked (partial PDF).'
    elif not expected:
        count_message = 'Counts unchecked. The printed totals on page 1 could not be read.'
        errors.append('printed_totals_not_read')
    else:
        differences = [f'{label}: PDF {expected[key]}, Excel {actual[key]}' for key, label in COUNT_LABELS.items()
                       if expected[key] != actual[key]]
        count_message = ('Count mismatch. ' + '; '.join(differences) if differences else
                         'No count discrepancies. ' + ', '.join(f'{label} {actual[key]}' for key, label in COUNT_LABELS.items()) + '.')
        if sum(expected[k] for k in ('male', 'female', 'third')) != expected['total']:
            errors.append('inconsistent_printed_totals')
            count_message = 'Printed gender counts do not add up to the printed total. ' + '; '.join(differences)
        if expected['first'] > expected['last']:
            errors.append('invalid_printed_serial_range')
    duplicates = [number for number, count in Counter(serials).items() if count > 1]
    duplicate_ids = [identity for identity, count in Counter(ids).items() if count > 1]
    if duplicates: errors.append('duplicate_serials')
    if duplicate_ids: errors.append('duplicate_epic_ids')
    if missing: errors.append('missing_serials')
    if len(serials) != len(values): errors.append('missing_serial_numbers')
    if len(ids) != len(values): errors.append('missing_epic_ids')
    if expected and full_run:
        if actual['total'] != expected['total']: errors.append('record_count_mismatch')
        for key in ('male', 'female', 'third'):
            if actual[key] != expected[key]: errors.append(f'{key}_count_mismatch')
    return {'rows': len(values), 'gender_counts': dict(counts), 'expected_from_pdf': expected,
            'converted_counts': actual, 'count_message': count_message,
            'complete_pdf_processed': full_run, 'missing_serials': missing,
            'duplicate_serials': duplicates, 'duplicate_epic_ids': duplicate_ids,
            'rows_needing_review': sum(bool(r['audit']['review_reasons']) for r in records),
            'structural_errors': errors}


def cover_sheet(sources, voter_sheet):
    headers = ['Source PDF', 'First Excel row', 'Last Excel row', 'Count validation']
    for label in COUNT_LABELS.values():
        headers.extend(['Printed ' + label.lower(), 'Converted ' + label.lower()])
    headers.extend(['First printed serial', 'Last printed serial', 'Roll title', *COVER_LABELS, 'Cover text'])
    rows = []
    for source in sources:
        checks = source.get('validation', {})
        printed = checks.get('expected_from_pdf', {})
        converted = checks.get('converted_counts', {})
        cover = source.get('cover', {})
        row = [source['source'], source.get('excel_first_row'), source.get('excel_last_row'),
               checks.get('count_message') or 'Conversion failed. ' + source.get('error', '')]
        for key in COUNT_LABELS:
            row.extend([printed.get(key), converted.get(key)])
        row.extend([printed.get('first'), printed.get('last'), cover.get('Roll title')])
        row.extend(cover.get(key) for key in COVER_LABELS)
        # Excel limits each text cell to 32,767 characters. Keep long covers in adjacent cells.
        raw = cover.get('Cover text') or ''
        chunks = [raw[i:i + 32000] for i in range(0, len(raw), 32000)] or [None]
        row.extend(chunks)
        while len(headers) < len(row):
            headers.append(f'Cover text (continued {len(headers) - headers.index("Cover text")})')
        rows.append(row)
    for row in rows:
        row.extend([None] * (len(headers) - len(row)))
    name = 'Cover details' if voter_sheet.casefold() != 'cover details' else 'PDF cover details'
    return {'sheet': name, 'headers': headers, 'rows': rows}


def write_review_csv(path: Path, records: list[dict]) -> None:
    """UTF-8 BOM makes double-clicking the audit CSV in Windows Excel safe for Hindi."""
    headers = ['Page', 'Data', 'SerialNo', 'Field', 'PDF', 'OCR_First', 'Confidence_First',
               'OCR_Second', 'Confidence_Second', 'Selected', 'Reasons', 'ReviewImage']
    def literal(value):
        if isinstance(value, str) and value.startswith(('=', '+', '-', '@')):
            return "'" + value
        return value
    with path.open('w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.writer(stream)
        writer.writerow(headers)
        for entry in records:
            row, audit = entry['values'], entry['audit']
            detailed = set()
            for field, evidence in audit['fields'].items():
                if not evidence['review_reasons']:
                    continue
                candidates = evidence['readings'] + [{}, {}]
                values = [row['Page'], row['Data'], row['SerialNo'], field, evidence['pdf'],
                          candidates[0].get('text'), candidates[0].get('confidence'),
                          candidates[1].get('text'), candidates[1].get('confidence'),
                          row[field], '; '.join(evidence['review_reasons']), audit.get('review_image')]
                writer.writerow([literal(value) for value in values])
                detailed.add(field)
            other = [reason for reason in audit['review_reasons'] if reason.split(':')[0] not in detailed]
            if other:
                writer.writerow([row['Page'], row['Data'], row['SerialNo'], '(record)', '', '', '', '', '',
                                 '', '; '.join(other), audit.get('review_image')])


def artifact_runtime():
    base = Path.home() / '.cache/codex-runtimes/codex-primary-runtime/dependencies/node'
    if (base / 'node_modules/@oai/artifact-tool').is_dir():
        executable = base / 'bin' / ('node.exe' if os.name == 'nt' else 'node')
        if executable.is_file():
            return executable, base / 'node_modules'
    if (ROOT / 'node_modules/@oai/artifact-tool').is_dir() and shutil.which('node'):
        return Path(shutil.which('node')), ROOT / 'node_modules'
    return None


# Above this size the other writers, which hold every cell in memory, are slow and can run out of it.
STREAMING_ROWS = 5_000
EXTRA_WIDTHS = {'BoothEng': 85, 'SectionEng': 32}  # only in the corrected Excel


def write_excel_streaming(payload: dict, output: Path) -> None:
    """Write rows straight to disk, so memory use does not grow with the batch size."""
    import xlsxwriter
    options = {'constant_memory': True, 'tmpdir': str(output.parent), 'strings_to_formulas': False,
               'strings_to_numbers': False, 'strings_to_urls': False}
    base = {'font_name': 'Nirmala UI', 'font_size': 10, 'align': 'left', 'valign': 'vcenter'}
    widths = dict(zip(HEADERS, [10, 10, 12, 32, 32, 85, 10, 32, 24, 30, 18, 30, 8, 16, 15, 18, 32, 32])) | EXTRA_WIDTHS
    with xlsxwriter.Workbook(str(output), options) as wb:
        text = wb.add_format({**base, 'num_format': '@'})
        number = wb.add_format({**base, 'num_format': '0'})
        heading = wb.add_format({**base, 'bold': True, 'bg_color': '#F2F2F2', 'align': 'center'})
        tables = [(payload, widths, 20, 3)]
        if cover := payload.get('cover_sheet'):
            tables.append((cover, {header: 64 if header in ('Cover text', 'Count validation')
                                   else max(22, len(header) + 4) for header in cover['headers']}, 22, 1))
        for table, column_widths, height, frozen_columns in tables:
            ws = wb.add_worksheet(table['sheet'])
            ws.set_default_row(height)
            for col, header in enumerate(table['headers']):
                ws.set_column(col, col, column_widths.get(header, 24))
                ws.write_string(0, col, header, heading)
            for index, row in enumerate(table['rows'], 1):
                for col, value in enumerate(row):
                    if isinstance(value, str):
                        ws.write_string(index, col, value, text)
                    elif value is not None:
                        ws.write_number(index, col, value, number)
                if index % 100_000 == 0:
                    log(f'Wrote {index:,} of {len(table["rows"]):,} rows on {table["sheet"]}.')
            ws.freeze_panes(1, frozen_columns)
            ws.autofilter(0, 0, len(table['rows']), len(table['headers']) - 1)


def export_excel(payload: dict, output: Path, review_dir: Path) -> str:
    large = len(payload['rows']) > STREAMING_ROWS
    runtime = None if large else artifact_runtime()
    if large:
        log(f'Large batch: writing {len(payload["rows"]):,} rows directly to disk.')
        write_excel_streaming(payload, output)
        writer = 'xlsxwriter (streaming)'
    elif runtime:
        executable, modules = runtime
        link = ROOT / 'node_modules'
        if not link.exists():
            if os.name == 'nt':
                command = 'New-Item -ItemType Junction -Path $env:OCR_NODE_LINK -Target $env:OCR_NODE_TARGET | Out-Null'
                environment = dict(os.environ, OCR_NODE_LINK=str(link), OCR_NODE_TARGET=str(modules))
                subprocess.run(['powershell', '-NoProfile', '-Command', command], env=environment, check=True)
            else:
                link.symlink_to(modules, target_is_directory=True)
        data = review_dir / 'export.json'
        write_json(data, payload)
        subprocess.run([str(executable), str(ROOT / 'write_excel.mjs'), str(data), str(output)], check=True)
        writer = 'artifact-tool'
    else:
        # Portable fallback on PCs without the optional Codex artifact runtime.
        from openpyxl.styles import Alignment, Font, PatternFill
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = payload['sheet']
        ws.append(payload['headers'])
        for row in payload['rows']:
            ws.append(row)
        widths = [10, 10, 12, 32, 32, 85, 10, 32, 24, 30, 18, 30, 8, 16, 15, 18, 32, 32]
        width_by_header = dict(zip(HEADERS, widths)) | EXTRA_WIDTHS
        for col, header in enumerate(payload['headers'], 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width_by_header[header]
        for row in ws:
            for cell in row:
                cell.font = Font(name='Nirmala UI', size=10, bold=cell.row == 1)
                cell.alignment = Alignment(vertical='center', horizontal='left')
                if isinstance(cell.value, str):
                    cell.data_type = 's'  # preserve literal '='; no formula injection
                    cell.number_format = '@'
                if cell.row == 1:
                    cell.fill = PatternFill('solid', fgColor='F2F2F2')
            ws.row_dimensions[row[0].row].height = 20
        ws.freeze_panes = 'D2'
        ws.auto_filter.ref = ws.dimensions
        if cover := payload.get('cover_sheet'):
            details = wb.create_sheet(cover['sheet'])
            details.append(cover['headers'])
            for row in cover['rows']:
                details.append(row)
            for index, header in enumerate(cover['headers'], 1):
                details.column_dimensions[openpyxl.utils.get_column_letter(index)].width = (
                    64 if header in ('Cover text', 'Count validation') else max(22, len(header) + 4))
            for row in details:
                for cell in row:
                    if isinstance(cell.value, str):
                        cell.data_type = 's'
                    cell.font = Font(name='Nirmala UI', size=10, bold=cell.row == 1)
                details.row_dimensions[row[0].row].height = 22
            details.freeze_panes = 'B2'
            details.auto_filter.ref = details.dimensions
        wb.save(output)
        writer = 'openpyxl (artifact runtime unavailable)'
    # Apply calculation defaults without rewriting values or styles.
    from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
    from xml.etree import ElementTree as ET
    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    temporary = output.with_suffix('.settings.xlsx')
    with ZipFile(output) as source, ZipFile(temporary, 'w', ZIP_DEFLATED) as target:
        for info in source.infolist():
            if info.filename != 'xl/workbook.xml':
                # Copy in chunks: a large sheet is hundreds of MB when unpacked.
                entry = ZipInfo(info.filename, info.date_time)
                entry.compress_type, entry.external_attr = ZIP_DEFLATED, info.external_attr
                with source.open(info) as reader, target.open(entry, 'w', force_zip64=True) as saved:
                    shutil.copyfileobj(reader, saved, 1024 * 1024)
            else:
                raw = source.read(info.filename)
                root = ET.fromstring(raw)
                calculation = root.find(f'{{{ns}}}calcPr')
                if calculation is None:
                    calculation = ET.SubElement(root, f'{{{ns}}}calcPr')
                calculation.attrib.update(calcMode='autoNoTable', iterate='1', iterateCount='100', iterateDelta='0.001')
                raw = ET.tostring(root, encoding='utf-8', xml_declaration=True)
                target.writestr(info, raw)
    temporary.replace(output)
    # Re-open saved Excel, checking every value and column (including Unicode).
    wb = openpyxl.load_workbook(output, read_only=True, data_only=False)
    try:
        for table in [payload] + ([payload['cover_sheet']] if 'cover_sheet' in payload else []):
            log(f'Checking saved Excel values on {table["sheet"]}.')
            actual = wb[table['sheet']].iter_rows(values_only=True, max_col=len(table['headers']))
            expected = chain([table['headers']], table['rows'])
            for index, (saved, original) in enumerate(zip_longest(actual, expected)):
                if original is None or saved != tuple(original):
                    raise RuntimeError(f'Saved XLSX differs from extracted values on {table["sheet"]}.')
                if index and index % 100_000 == 0:
                    log(f'Checked {index:,} of {len(table["rows"]):,} rows on {table["sheet"]}.')
    finally:
        wb.close()
    return writer


def parse_pages(spec: str | None, count: int) -> list[int]:
    if not spec:
        return list(range(count))
    pages = set()
    for piece in spec.split(','):
        bounds = piece.split('-')
        first, last = int(bounds[0]), int(bounds[-1])
        if len(bounds) > 2 or not 1 <= first <= last <= count:
            raise ValueError(f'Invalid page selection: {piece}')
        pages.update(range(first - 1, last))
    return sorted(pages)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('--pdf', type=Path, required=True)
    parser.add_argument('--template', type=Path, required=True, help='Read-only reference for exact header order')
    parser.add_argument('--output', type=Path, required=True, help='NEW workbook; never overwrite the template')
    parser.add_argument('--sheet', help='Template sheet; first sheet by default')
    parser.add_argument('--device', default='gpu:0', help='gpu:0 (default), cpu or auto')
    parser.add_argument('--dpi', type=int, default=400)
    parser.add_argument('--retry-dpi', type=int, default=600)
    parser.add_argument('--batch-size', type=int, default=16)
    parser.add_argument('--min-confidence', type=float, default=.92)
    parser.add_argument('--model-dir', type=Path, help='Local Devanagari PP-OCRv5 model directory')
    parser.add_argument('--cache-dir', type=Path, default=ROOT / '.ocr_cache')
    parser.add_argument('--english', choices=['transliterate', 'blank'], default='transliterate')
    parser.add_argument('--pages', help='Physical PDF pages, e.g. 3 or 3-5,33; marked partial in audit')
    parser.add_argument('--metadata-json', type=Path, help='Verified metadata overrides; records provenance in audit')
    parser.add_argument('--text-only', action='store_true', help='Diagnostic: skip OCR, mark every row unverified')
    parser.add_argument('--no-review-images', action='store_true')
    parser.add_argument('--no-resume', action='store_true')
    parser.add_argument('--overwrite', action='store_true', help='Replace a previous OUTPUT (never input files)')
    parser.add_argument('--fail-on-review', action='store_true', help='Exit 2 if any row needs manual review')
    args = parser.parse_args(argv)
    args.pdf, args.template, args.output = [path.resolve() for path in [args.pdf, args.template, args.output]]
    if args.output in [args.pdf, args.template]:
        parser.error('Output must be different from the PDF and template.')
    if args.output.suffix.lower() != '.xlsx':
        parser.error('--output must end in .xlsx')
    if args.output.exists() and not args.overwrite:
        parser.error('Output exists. Use a new path or --overwrite.')
    if not 200 <= args.dpi <= 900 or not args.dpi < args.retry_dpi <= 1200:
        parser.error('Use DPI 200..900 and a greater retry DPI up to 1200.')
    if args.batch_size < 1 or not 0 < args.min_confidence <= 1:
        parser.error('Batch size must be positive and confidence must be in (0,1].')
    args.cache_dir = args.cache_dir.resolve()
    args.review_dir = args.output.parent / (args.output.stem + '_audit')
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.review_dir.mkdir(parents=True, exist_ok=True)
    log('Reading reference workbook headers...')
    headers, sheet = read_schema(args.template, args.sheet)
    with pymupdf.open(args.pdf) as doc:
        args.pdf_pages = len(doc)
        cover, expected = parse_cover(cover_text(doc[0]))
        metadata = voter_metadata(cover)
        if args.metadata_json:
            overrides = json.loads(args.metadata_json.read_text(encoding='utf-8-sig'))
            if not set(overrides) <= {'AssemblyName', 'LoksabhaName', 'Part', 'Booth', 'Section'}:
                parser.error('Metadata override contains unsupported keys.')
            metadata.update(overrides)
        pages = parse_pages(args.pages, len(doc))
        fingerprint = {'script': VERSION, 'script_sha256': sha256(Path(__file__)),
                       'paddleocr_version': package_version('paddleocr') if not args.text_only else None,
                       'pdf_sha256': sha256(args.pdf), 'dpi': args.dpi,
                       'retry_dpi': args.retry_dpi, 'model': MODEL, 'model_dir': str(args.model_dir),
                       'minimum_confidence': args.min_confidence, 'english': args.english,
                       'text_only': args.text_only, 'metadata': metadata, 'device': args.device}
        cache_key = hashlib.sha256(json.dumps(fingerprint, sort_keys=True).encode()).hexdigest()[:24]
        cache = args.cache_dir / 'pages' / cache_key
        engine = None
        records, page_issues = [], {}
        for page_index in pages:
            page = doc[page_index]
            cached = cache / f'{page_index + 1:04d}.json'
            if cached.exists() and not args.no_resume:
                result = json.loads(cached.read_text(encoding='utf-8'))
                # Recreate review paths under this output, rather than retaining
                # cached links into an older run's folder.
                for entry in result['records']:
                    audit = entry['audit']
                    if audit['review_reasons'] and not args.no_review_images:
                        path = args.review_dir / f'page_{page_index + 1:04d}_card_{audit["card"]:02d}.png'
                        if not path.exists():
                            page.get_pixmap(clip=pymupdf.Rect(audit['box']), dpi=250, alpha=False).save(path)
                        audit['review_image'] = str(path)
            else:
                page_text = page.get_text()
                summary_page = 'निर्वाचकों का सार' in page_text and not re.search(r'(?m)^नाम\s*:', page_text)
                potential_cards = (not summary_page and bool(card_rectangles(page))) or (not page_text and 1 < page_index < len(doc) - 1)
                if potential_cards and not args.text_only and engine is None:
                    engine = HindiOCR(args)
                result = process_page(page, metadata, engine, args)
                write_json(cached, result)
            records.extend(result['records'])
            if result['issues']:
                page_issues[str(page_index + 1)] = result['issues']
            log(f'Page {page_index + 1}/{len(doc)}: {len(result["records"])} records; {len(records)} total')
    if not records:
        raise ValueError('No voter records found; check --pages and the PDF layout.')
    check = validate(records, expected, len(pages) == args.pdf_pages)
    if page_issues:
        check['structural_errors'].append('unresolved_page_layout_issues')
    missing_metadata = [key for key in ['AssemblyName', 'LoksabhaName', 'Part', 'Booth'] if not metadata.get(key)]
    if missing_metadata:
        check['structural_errors'].append('missing_metadata:' + ','.join(missing_metadata))
    report = {'configuration': fingerprint, 'source_pdf': str(args.pdf), 'reference_workbook': str(args.template),
              'headers': headers, 'metadata': metadata, 'cover': cover, 'validation': check, 'page_issues': page_issues,
              'ocr_runtime': engine.info if engine else {'note': 'Cached results or diagnostic text-only run'},
              'mobile_numbers': 'Not present in source PDF; blank. No join to unrelated reference records.',
              'english_names': ('Derived deterministic Hindi romanizations, not official English spellings.'
                                if args.english == 'transliterate' else 'Not present in source; blank.'),
              'confidence_note': 'Model scores and two-scale agreement are not proof of exact spelling.',
              'records': records}
    report_path = args.review_dir / 'audit.json'
    write_json(report_path, report)
    write_review_csv(args.review_dir / 'review.csv', records)
    payload = {'headers': headers, 'sheet': sheet,
               'cover_sheet': cover_sheet([{'source': args.pdf.name, 'cover': cover, 'validation': check,
                                            'excel_first_row': 2, 'excel_last_row': len(records) + 1}], sheet),
               'rows': [[entry['values'].get(header) for header in headers] for entry in records],
               'preview_dir': str(args.review_dir)}
    temporary = args.output.with_name(args.output.stem + '.writing.xlsx')
    writer = export_excel(payload, temporary, args.review_dir)
    temporary.replace(args.output)
    report['excel_writer'] = writer
    write_json(report_path, report)
    log(f'Saved {len(records)} rows to {args.output}')
    log(check['count_message'])
    log(f'Review required: {check["rows_needing_review"]} rows. Audit: {report_path}')
    if check['structural_errors']:
        log('VALIDATION ISSUES: ' + ', '.join(check['structural_errors']))
        return 2
    if args.fail_on_review and check['rows_needing_review']:
        return 2
    return 0


if __name__ == '__main__':
    for stream in [sys.stdout, sys.stderr]:
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8')
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        log('Interrupted. Completed pages are cached; rerun the same command to resume.')
        raise SystemExit(130)
    except Exception as error:
        log(f'ERROR: {error}')
        if os.environ.get('OCR_DEBUG'):
            raise
        log('Use OCR_DEBUG=1 for a traceback. Inputs were not modified.')
        raise SystemExit(1)
