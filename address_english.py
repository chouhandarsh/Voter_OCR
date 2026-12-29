"""English text for polling station addresses and sections.

Common words such as प्राथमिक विद्यालय are translated, including their short forms (प्रा0वि0).
Place names are written in English letters. The result is derived, not an official spelling."""
from __future__ import annotations
from functools import lru_cache
import re
import unicodedata

from corrections import normal
from voter_pdf_to_excel import CONSONANTS, DIGITS, MATRAS, NUKTA, VOWELS

# Added to the corrected Excel after the converter's own 18 columns.
ENGLISH_COLUMNS = {'Booth': 'BoothEng', 'Section': 'SectionEng'}

LETTER = '[\u0900-\u0963]'
DOT = r'[0०.]+\s*'  # short forms are typed as प्रा0, प्रा०, प्रा. or प्रा0.
NUMBER = f'(?:संख्या|नम्बर|नंबर|सं+{DOT}|स{DOT}|नं{DOT}|न{DOT})'
# Longer names come first, because the first match is used.
WORDS = [
    ('मतदान स्थल का पता', 'POLLING STATION ADDRESS'),
    (f'(?:पूर्व|पू+{DOT})[. ]*(?:माध्यमिक|मा{DOT})[. ]*(?:विद्यालय|वि{DOT})', 'JUNIOR HIGH SCHOOL'),
    (f'(?:जूनियर|जू{DOT}) *(?:हाई|हा{DOT}) *(?:स्कूल|स{DOT})', 'JUNIOR HIGH SCHOOL'),
    (f'(?:उच्च|उ{DOT}) *(?:प्राथमिक|प्रा?{DOT}) *(?:विद्यालय|वि{DOT})', 'UPPER PRIMARY SCHOOL'),
    (f'(?:उच्चतर|उ{DOT}) *(?:माध्यमिक|मा{DOT}) *(?:विद्यालय|वि{DOT})', 'HIGHER SECONDARY SCHOOL'),
    (f'(?:प्राथमिक|प्राइमरी|प्रा?{DOT}) *(?:विद्यालय|वि{DOT})', 'PRIMARY SCHOOL'),
    (f'(?:माध्यमिक|मा{DOT}) *(?:विद्यालय|वि{DOT})', 'SECONDARY SCHOOL'),
    (f'पंचायत भवन|पं{DOT}भ{DOT}', 'PANCHAYAT BHAWAN'),
    (f'विकास खण्ड|विकास खंड|वि{DOT}ख{DOT}', 'BLOCK'),
    (f'(?:कक्ष|कमरा) *{NUMBER}', 'ROOM NO.'),
    (f'(?:इण्टर|इंटर|इन्टर) *(?:कालेज|कॉलेज)|इ{DOT}का{DOT}', 'INTER COLLEGE'),
    ('हाई *स्कूल', 'HIGH SCHOOL'),
    (f'हा{DOT}से{DOT}', 'HIGHER SECONDARY'), (f'जू{DOT}हा{DOT}', 'JUNIOR HIGH'),
    ('कक्ष|कमरा', 'ROOM'), ('संख्या', 'NO.'), (r'(?:कम्पोजिट|कंपोजिट|संविलियन)\.?', 'COMPOSITE'),
    (f'विद्यालय|स्कूल|वि{DOT}', 'SCHOOL'), ('महाविद्यालय|कालेज|कॉलेज', 'COLLEGE'),
    ('प्राथमिक|प्राइमरी', 'PRIMARY'), ('जूनियर', 'JUNIOR'), ('राजकीय', 'GOVERNMENT'), ('कन्या|बालिका', 'GIRLS'),
    ('सामान्य', 'GENERAL'), (f'आंशिक|आं{DOT}|ऑ{DOT}|आ{DOT}', 'ANSHIK'),
]
# A word may be followed by a dot or a digit, but never by another Hindi letter. A short form may
# run into the next word (प्रा0वि0मडनी), and it always ends with its own dot.
TRANSLATE = [(re.compile(f'(?<!{LETTER})(?:{pattern})(?:(?!{LETTER})|(?<=[0०. ]))'), english)
             for pattern, english in WORDS]
LETTER_NAMES = dict(zip('ए बी सी डी ई एफ जी एच आई जे के एल एम एन ओ पी आर एस टी यू वी'.split(), 'ABCDEFGHIJKLMNOPRSTUV'))
INITIAL = '(?:' + '|'.join(sorted(LETTER_NAMES, key=len, reverse=True)) + ')'
INITIALS = re.compile(f'(?<!{LETTER})(?:{INITIAL}[0०.]+ *){{2,}}')
LONG = set('ाीूेैोौआईऊएऐओऔ')


@lru_cache(maxsize=100_000)
def place_name(word: str) -> str:
    """One Hindi word in English letters, without the silent 'a' that Hindi does not pronounce:
    कटरा is KATRA, not KATARA."""
    if (compound := re.fullmatch('(..+[^\u094d])(नगर)', word)):
        return place_name(compound[1]) + place_name(compound[2])
    text = unicodedata.normalize('NFD', word)
    units, i = [], 0  # [consonant, vowel, silent 'a' possible, long vowel, ending]
    while i < len(text):
        ch = text[i]
        i += 1
        if ch in CONSONANTS:
            base = CONSONANTS[ch]
            if text[i:i + 1] == '\u093c':
                base = NUKTA.get(ch, base)
                i += 1
            sign = text[i:i + 1]
            if sign in MATRAS and sign:
                units.append([base, MATRAS[sign], False, sign in LONG, ''])
                i += 1
            elif sign == '\u094d':
                units.append([base, '', False, False, ''])
                i += 1
            else:
                units.append([base, 'a', True, False, ''])
        elif ch in VOWELS:
            units.append(['', VOWELS[ch], False, ch in LONG, ''])
        elif ch in 'ंँ' and units:
            units[-1][4] = 'm' if text[i:i + 1] and text[i] in 'पफबभम' else 'n'
        elif ch == 'ः' and units:
            units[-1][4] = 'h'
    last = len(units) - 1
    if last > 0 and units[last][2] and not units[last][4]:
        # मिश्र is MISHRA and क्षेत्र is KSHETRA, but बुजुर्ग is BUJURG.
        if units[last - 1][1] or units[last][0] not in ('y', 'r', 'l', 'n'):
            units[last][1] = ''
    for i in range(last - 1, 0, -1):
        before, unit, after = units[i - 1], units[i], units[i + 1]
        if not unit[2] or unit[4] or not before[1] or not (after[0] and after[1]):
            continue
        if before[4] and not before[3]:
            continue  # मंझरिया keeps the vowel: MANJHARIYA
        if i + 2 == last and after[1] == 'i' and units[last][0] == 'y':
            continue  # so do names in -इया, such as मरवटिया: MARVATIYA
        unit[1] = ''
    return ''.join(unit[0] + unit[1] + unit[4] for unit in units).replace('jny', 'gy').upper()


@lru_cache(maxsize=100_000)
def address_english(text: str | None) -> str | None:
    if not text:
        return None
    text = normal(text)
    for pattern, english in TRANSLATE:
        def word(match, english=english):
            following = text[match.end():match.end() + 1]
            space = ' ' if match[0].endswith(' ') or re.match(LETTER, following) else ''
            return english + space
        text = pattern.sub(word, text)
    text = INITIALS.sub(lambda m: ''.join(LETTER_NAMES[name] for name in re.findall(INITIAL, m[0])) + ' ', text)
    text = re.sub(f'(?<={LETTER})[0०]+', '.', text)  # any other short form: डा0 is DA.
    text = re.sub(f'{LETTER}+', lambda m: place_name(m[0]), text).translate(DIGITS)
    text = re.sub(r'\bNO\.[\s.-]*(?=\d)', 'NO. ', text)
    return ' '.join(re.sub(r'\s+([,)])', r'\1', text).split())
