import sys
from pathlib import Path
import tempfile
import unittest
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import voter_pdf_to_excel as v
import pymupdf


class ParserTests(unittest.TestCase):
    def test_user_example(self):
        fields = v.parse_fields(['22', 'ZDD2797785', 'नाम : महिमा चौधरी',
            'पिता का नाम: राम केश चौधरी', 'मकान संख्या : 27', 'आयु : 26 लिंग : महिला'])
        self.assertEqual(fields, {'SerialNo':22, 'Epic':'ZDD2797785',
            'NirvachakName':'महिमा चौधरी', 'RelativeType':'पिता',
            'RelativeName':'राम केश चौधरी', 'House':'27', 'Age':26, 'Gender':'महिला'})

    def test_old_id_and_devanagari_house_are_preserved(self):
        fields = v.parse_fields(['5 UP/34/168/0000248', 'नाम : दीवानचन्द',
            'अन्य: राजाराम', 'मकान संख्या : ०२७/क', 'आयु : ५७ लिंंग : पुरुष'])
        self.assertEqual(fields['Epic'], 'UP/34/168/0000248')
        self.assertEqual(fields['House'], '०२७/क')
        self.assertEqual(fields['Age'], 57)
        self.assertEqual(fields['RelativeType'], 'अन्य')

    def test_legacy_id_separators_and_blank_values_are_preserved(self):
        for voter_id in ('UP/34/168/0000248', r'UP\34\168\0000248',
                         'UP/34/168/000248', r'up\34\168\000248'):
            with self.subTest(voter_id=voter_id):
                fields = v.parse_fields([f'5 {voter_id}', 'नाम : दीवानचन्द', 'मकान संख्या :'])
                self.assertEqual(fields['Epic'], voter_id)
                self.assertEqual(fields['SerialNo'], 5)
                self.assertIsNone(fields['House'])
                self.assertIsNone(fields['RelativeName'])
        fields = v.parse_fields(['5', 'नाम : दीवानचन्द'])
        self.assertIsNone(fields['Epic'])
        self.assertIsNone(fields['House'])

    def test_husband_and_mother(self):
        self.assertEqual(v.parse_fields(['पति का नाम : राम'])['RelativeType'], 'पति')
        self.assertEqual(v.parse_fields(['माता का नाम : आशा'])['RelativeName'], 'आशा')

    def test_uncertain_ocr_not_silently_verified(self):
        value, audit = v.choose_reading('NirvachakName', 'महिमा',
            [{'text':'नाम : महिमा', 'confidence':.99},
             {'text':'नाम : महोमा', 'confidence':.95}], .92)
        self.assertEqual(value, 'महिमा')
        self.assertIn('ocr_passes_disagree', audit['review_reasons'])
        value, audit = v.choose_reading('NirvachakName', 'महिमा',
            [{'text':'नाम : महोमा', 'confidence':.6}], .92)
        self.assertEqual(value, 'महिमा')
        self.assertIn('low_ocr_confidence', audit['review_reasons'])

    def test_replaced_pdf_text_remains_reviewable(self):
        value, audit = v.choose_reading('NirvachakName', 'अन्‍जजनी',
            [{'text':'नाम : अन्जनी', 'confidence':.99},
             {'text':'नाम : अन्जनी', 'confidence':.98}], .92)
        self.assertEqual(value, 'अन्जनी')
        self.assertIn('ocr_replaced_pdf_text', audit['review_reasons'])

    def test_missing_recognition_does_not_destroy_pdf(self):
        value, audit = v.choose_reading('RelativeName', 'राम केश चौधरी',
            [{'text':'फोटो उपलब्ध है', 'confidence':.99}], .92)
        self.assertEqual(value, 'राम केश चौधरी')
        self.assertIn('ocr_field_not_recognized', audit['review_reasons'])

    def test_unicode_and_romanization(self):
        self.assertEqual(v.clean('महिमा\x00  चौधरी'), 'महिमा चौधरी')
        self.assertEqual(v.romanize('महिमा चौधरी'), 'MAHIMA CHAUDHARI')
        self.assertEqual(v.romanize('राम केश चौधरी'), 'RAM KESH CHAUDHARI')
        self.assertEqual(v.romanize('फ़ैज़'), 'FAIZ')

    def test_validation_detects_losses_duplicates(self):
        row = {'SerialNo':1, 'Epic':'ABC1234567', 'Gender':'पुरुष'}
        entries = [{'values':row, 'audit':{'review_reasons':[]}}] * 2
        report = v.validate(entries, dict(first=1,last=3,male=2,female=1,third=0,total=3), True)
        self.assertIn('duplicate_serials', report['structural_errors'])
        self.assertIn('record_count_mismatch', report['structural_errors'])
        self.assertEqual(report['missing_serials'], [2,3])

    def test_damaged_pdf_text_is_repaired(self):
        for damaged, correct in {'गुप्\u200dताता': 'गुप्\u200dता', 'चन्\u200dद्रद्र': 'चन्\u200dद्र',
                'पाण्\u200dडेडेय': 'पाण्\u200dडेय', 'उपाध्\u200dयायाय': 'उपाध्\u200dयाय',
                'सत्\u200dयेयेन्\u200dद्रद्र': 'सत्\u200dयेन्\u200dद्र', 'सिंंह': 'सिंह', 'बुदि््धराम': 'बुदि्धराम'}.items():
            self.assertEqual(v.repair_pdf_text(damaged), correct)
        for genuine in ['ममता', 'काका', 'लल्लन', 'प्रर्मिला', 'राम इन्द्रराज', 'कलीमुन्ननिशा', 'चन्\u200dद्र']:
            self.assertEqual(v.repair_pdf_text(genuine), genuine)

    def test_split_and_wrapped_values_are_joined(self):
        def line(text, x0, x1, y, space=False):
            return v.Line(text, [x0, y - 8, x1, y + 2], y, 7, space)
        joined = v.join_split_values([
            line('198', 434, 445, 437), line('UP/34/168/0003064', 510, 576, 437),
            line('नाम : चन्द्रि', 399, 420, 449), line('का प्रसाद', 426, 451, 449),
            line('पति का नाम: लक्ष्मन', 399, 460, 458), line('प्रसाद यादव', 399, 430, 467),
            line('मकान संख्या : 274', 399, 448, 476), line('आयु : 52 लिंग : पुरुष', 399, 453, 485)])
        self.assertEqual([item.text for item in joined], ['198', 'UP/34/168/0003064', 'नाम : चन्द्रिका प्रसाद',
            'पति का नाम: लक्ष्मन प्रसाद यादव', 'मकान संख्या : 274', 'आयु : 52 लिंग : पुरुष'])
        self.assertEqual([item.wrapped for item in joined], [False, False, False, True, False, False])

    def test_mismapped_vowel_glyphs(self):
        def chars(text):
            return [{'chars': [{'c': c, 'origin': (i, 0)} for i, c in enumerate(text)]}]
        self.assertEqual(v.line_text(chars('रषि राम'), {(0, 0): 'ऋ'}), 'ऋषि राम')
        self.assertEqual(v.line_text(chars('कर्ष्णा'), {(1, 0): 'ृ'}), 'कृष्णा')
        self.assertEqual(v.line_text(chars('श्रृगारी'), {(2, 0): 'ृ'}), 'श्रृगारी')
        # A sign the roll really prints twice stays; a false repeat is removed.
        self.assertEqual(v.repair_pdf_text(v.line_text(chars('कुुमार'), {((2, 0), 'ु'): v.PRINTED_TWICE})), 'कुुमार')
        self.assertEqual(v.repair_pdf_text(v.line_text(chars('सिंंह'), {})), 'सिंह')

    def test_large_batches_are_streamed_and_verified(self):
        row = ['0003', '0001', 1] + ['हिन्दी'] * 5 + ['UP/34/168/0003064', '=1+1', None, 'राम', 79, '02', 'पुरुष', None, 'RAM', None]
        payload = {'headers': v.HEADERS, 'sheet': 'Sheet1', 'rows': [row] * 3,
                   'cover_sheet': {'sheet': 'Cover details', 'headers': ['Source PDF', 'Cover text'], 'rows': [['a.pdf', 'क\nख']]}}
        with tempfile.TemporaryDirectory(dir=v.ROOT / 'tmp') as folder, patch.object(v, 'STREAMING_ROWS', 2):
            output = Path(folder) / 'large.xlsx'
            self.assertEqual(v.export_excel(payload, output, Path(folder)), 'xlsxwriter (streaming)')
            wb = v.openpyxl.load_workbook(output)
            self.assertEqual([cell.value for cell in wb['Sheet1'][4]], row)
            self.assertEqual(wb['Sheet1']['J2'].data_type, 's')
            wb.close()

    def test_pages(self):
        self.assertEqual(v.parse_pages('3-5,33',34), [2,3,4,32])
        with self.assertRaises(ValueError): v.parse_pages('0',34)
        with self.assertRaises(ValueError): v.parse_pages('5-3',34)

    def test_cover_fields_and_printed_counts(self):
        cover, expected = v.parse_cover(
            'निर्वाचक नामावली 2027 S24 उत्तर प्रदेश\nभाग संख्या : : १\n'
            'भाग में अनुभागों की संख्या और नाम :\n1-रसूलपुर\n2-बस्ती\n'
            'वार्ड\n:\nडाकघर\n: रसूलपुर\nपिन कोड\n: 012345\n'
            '4. निर्वाचकों की संख्या :\nपुरुष\nमहिला\nतृतीय लिंंग\nकुल\n१\n३\n१\n१\n१\n३\n')
        self.assertIsNone(cover['Ward'])
        self.assertEqual(cover['Sections'], '1-रसूलपुर\n2-बस्ती')
        self.assertEqual(cover['PIN code'], '012345')
        self.assertEqual(expected, dict(first=1, last=3, male=1, female=1, third=1, total=3))
        self.assertFalse(v.parse_cover('1\n3\n1\n1\n1\n3')[1])

    def test_count_messages_compare_every_category(self):
        entries = [{'values': {'SerialNo': i, 'Epic': str(i), 'Gender': gender},
                    'audit': {'review_reasons': []}}
                   for i, gender in enumerate(['पुरुष', 'महिला', 'तृतीय लिंग'], 1)]
        expected = dict(first=1, last=3, male=1, female=1, third=1, total=3)
        self.assertIn('No count discrepancies', v.validate(entries, expected, True)['count_message'])
        self.assertIn('partial PDF', v.validate(entries, expected, False)['count_message'])
        self.assertIn('printed_totals_not_read', v.validate(entries, {}, True)['structural_errors'])
        report = v.validate(entries, dict(expected, male=2, third=0), True)
        self.assertIn('Male: PDF 2, Excel 1', report['count_message'])
        self.assertIn('Third gender: PDF 0, Excel 1', report['count_message'])
        self.assertIn('inconsistent_printed_totals',
                      v.validate(entries, dict(expected, total=4), True)['structural_errors'])


PDF = Path(r'C:\Users\darsh\Downloads\S24_310_001.pdf')


@unittest.skipUnless(PDF.exists(), 'Real supplied PDF is not available on this computer')
class ActualPDFTests(unittest.TestCase):
    def test_all_source_records_and_target_example(self):
        with pymupdf.open(PDF) as document, tempfile.TemporaryDirectory(dir=v.ROOT / 'tmp') as temporary:
            metadata, expected = v.extract_metadata(document)
            self.assertEqual(expected['total'], 921)
            self.assertEqual(metadata['AssemblyName'], '310 - बस्ती सदर (सामान्य)')
            args = SimpleNamespace(pdf_pages=len(document), no_review_images=True,
                english='transliterate', review_dir=Path(temporary))
            all_records = []
            for page in document:
                lines = v.page_lines(page)
                for box in v.card_rectangles(page):
                    own = [line.text for line in lines if v.inside(line, box)]
                    if v.parse_fields(own)['Epic']:
                        unparsed = [text for text in own if 'फोटो' not in text
                                    and not any(value is not None for value in v.parse_fields([text]).values())]
                        self.assertEqual(unparsed, [], f'Unparsed text on page {page.number + 1}')
                result = v.process_page(page, metadata, None, args)
                self.assertEqual(result['issues'], [], f'Page {page.number + 1}')
                all_records.extend(result['records'])
            report = v.validate(all_records, expected, True)
            self.assertEqual(report['structural_errors'], [])
            self.assertEqual(report['rows'], 921)
            self.assertEqual(report['gender_counts'], {'पुरुष':503, 'महिला':418})
            example = all_records[21]['values']
            self.assertEqual(example['Page'], '0003')
            self.assertEqual(example['Data'], '0022')
            self.assertEqual(example['NirvachakName'], 'महिमा चौधरी')
            self.assertEqual(example['RelativeName'], 'राम केश चौधरी')
            self.assertEqual(example['Section'], '1-रसूलपुर आंशिक')
            self.assertEqual(example['Age'], 26)
            self.assertIsNone(example['MobileNo'])
            for record in all_records:
                missing = [issue for issue in record['audit']['review_reasons'] if issue.endswith(':missing')]
                self.assertEqual(missing, [], f'Serial {record["values"]["SerialNo"]}')


if __name__ == '__main__':
    unittest.main(verbosity=2)
