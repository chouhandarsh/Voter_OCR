import csv
from pathlib import Path
import sys
import tempfile
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import voter_pdf_to_excel as converter


class TemplatePaths(unittest.TestCase):
    def test_csv_headers_and_order(self):
        with tempfile.TemporaryDirectory(dir=converter.ROOT / 'tmp') as folder:
            path = Path(folder) / 'reference.csv'
            headers = list(reversed(converter.HEADERS))
            with path.open('w', encoding='utf-8-sig', newline='') as stream:
                csv.writer(stream).writerow(headers)
            self.assertEqual(converter.read_schema(path), (headers, 'Sheet1'))

    def test_folder_and_extensionless_file_have_clear_errors(self):
        with tempfile.TemporaryDirectory(dir=converter.ROOT / 'tmp') as folder:
            with self.assertRaisesRegex(ValueError, 'not a folder'):
                converter.read_schema(Path(folder))
            path = Path(folder) / 'reference'
            path.write_text('not a workbook', encoding='utf-8')
            with self.assertRaisesRegex(ValueError, 'extension'):
                converter.read_schema(path)


if __name__ == '__main__':
    unittest.main()
