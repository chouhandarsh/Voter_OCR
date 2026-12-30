import csv
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import openpyxl
from fastapi.testclient import TestClient
import chunavwala_server as server
from address_english import address_english
import corrections as c
import fix_worker
import voter_pdf_to_excel as converter

Z = '\u200d'


def voter(epic, name, relative='राम', **other):
    return {'Epic': epic, 'NirvachakName': name, 'RelativeName': relative, 'House': '1', 'Section': None, 'Booth': None, **other}


def record(name, relative='राम', **other):
    return {'name': name, 'relative': relative, 'house': '1', 'section': '', 'part': '', 'building': '', **other}


class RulesTests(unittest.TestCase):
    def test_replaces_whole_words_only_and_once(self):
        rules = c.Rules([c.make_entry('names', 'राम', 'श्याम'), c.make_entry('names', 'श्याम', 'मोहन')])
        self.assertEqual(rules.replace('names', 'राम रामपाल  श्याम')[0], 'श्याम रामपाल  मोहन')
        self.assertEqual(rules.replace('address', 'राम')[0], 'राम')
        self.assertEqual(rules.replace('names', None)[0], None)

    def test_split_word_matches_with_invisible_joiner(self):
        rules = c.Rules([c.make_entry('names', 'रहीमुन् निशा', 'रहीमुन्निशा', c.SAFE)])
        self.assertEqual(rules.replace('names', f'रहीमुन्{Z} निशा बेगम')[0], 'रहीमुन्निशा बेगम')

    def test_longer_rule_near_the_end_does_not_break_a_shorter_one(self):
        rules = c.Rules([c.make_entry('names', 'राम लाल', 'रामलाल'), c.make_entry('names', 'राम लाल जी', 'रामलालजी')])
        self.assertEqual(rules.replace('names', 'श्री राम लाल')[0], 'श्री रामलाल')

    def test_mdb_record_limits_each_kind_of_correction(self):
        safe = c.Rules([c.make_entry('names', 'राजेश् चौधरी', 'राजेश्चौधरी', c.SAFE)])
        text = f'राजेश्{Z} चौधरी'
        self.assertEqual(safe.replace('names', text, c.normal(text))[0], text)  # MDB agrees with the space
        self.assertEqual(safe.replace('names', text, 'राजेश्चौधरी')[0], 'राजेश्चौधरी')
        self.assertEqual(safe.replace('names', text, None)[0], 'राजेश्चौधरी')
        edited = c.Rules([c.make_entry('names', 'राजेश् चौधरी', 'राजेश चौधरी', c.EDITED)])
        self.assertEqual(edited.replace('names', text, c.normal(text))[0], text)  # MDB agrees with the space
        self.assertEqual(edited.replace('names', text, 'राजेश्चौधरी')[0], 'राजेश चौधरी')  # the typed word wins
        self.assertEqual(edited.replace('names', text, None)[0], 'राजेश चौधरी')
        by_hand = c.Rules([c.make_entry('names', 'कुमार', 'कूमार')])
        self.assertEqual(by_hand.replace('names', 'अजय कुमार', 'अजय कुमार')[0], 'अजय कूमार')

    def test_dictionary_entries(self):
        with self.assertRaises(ValueError):
            c.make_entry('names', f'गुप्{Z}ता', 'गुप्ता')  # only an invisible joiner differs
        with self.assertRaises(ValueError):
            c.make_entry('names', ' ', 'राम')
        with self.assertRaises(ValueError):
            c.make_entry('house', '1', '2')
        merged = c.add_entries([c.make_entry('names', 'क', 'ख'), c.make_entry('names', 'ग', 'घ')], [c.make_entry('names', 'क', 'च')])
        self.assertEqual([(e['wrong'], e['correct']) for e in merged], [('क', 'च'), ('ग', 'घ')])

    def test_edit_keeps_place_and_limit(self):
        entries = [c.make_entry('names', 'क', 'ख', c.SAFE, c.SPLIT), c.make_entry('names', 'ग', 'घ')]
        first, second = (entry['id'] for entry in entries)
        self.assertEqual(c.edit_entry(entries, first, 'क', ' ख ')[0], entries)  # nothing changed
        changed, entry = c.edit_entry(entries, first, 'क', 'च')
        self.assertEqual((entry['id'], entry['where'], entry['reason'], entry['added_at']), (first, c.EDITED, c.SPLIT, entries[0]['added_at']))
        self.assertEqual([e['correct'] for e in changed], ['च', 'घ'])
        changed, entry = c.edit_entry(entries, second, 'ज', 'घ')
        self.assertEqual((changed[1]['wrong'], entry['where']), ('ज', c.ALL))
        for key, wrong, correct in ((second, 'क', 'घ'), (first, 'क', ''), (first, 'ख', 'ख'), ('none', 'क', 'ख')):
            with self.assertRaises(ValueError):
                c.edit_entry(entries, key, wrong, correct)


class CompareTests(unittest.TestCase):
    def suggestions(self, rows, mdb):
        result = c.compare(rows, mdb)
        return {(s['wrong'], s['correct']): s for s in result['suggestions']}, result

    def test_known_converter_faults_are_recommended(self):
        cases = [(f'रहीमुन्{Z} निशा', 'रहीमुन्निशा', c.SPLIT), ('शंकऋृ', 'शंकरृ', c.WRONG_R),
                 (f'फूलचन्{Z}द्द्', 'फूलचन्द्', c.REPEATED), ('सलीमुुन्निशा', 'सलीमुन्निशा', c.SIGN)]
        rows = [voter(f'ABC{i:07d}', site) for i, (site, _, _) in enumerate(cases)]
        found, _ = self.suggestions(rows, {f'ABC{i:07d}': record(good) for i, (_, good, _) in enumerate(cases)})
        for site, good, reason in cases:
            item = found[c.normal(site), good]
            self.assertEqual((item['reason'], item['recommended'], item['where']), (reason, True, c.SAFE))

    def test_different_spellings_are_not_listed(self):
        rows = [voter('ABC0000001', 'अजय कुमार'), voter('ABC0000002', 'विजय कुमार'), voter('NEW0000003', 'संजय कुमार')]
        found, result = self.suggestions(rows, {'ABC0000001': record('अजय कूमार'), 'ABC0000002': record('विजय कुमार')})
        self.assertEqual(found, {})
        self.assertEqual((result['counts']['matched'], result['counts']['not_in_mdb'], result['counts']['all_match']), (2, 1, 1))

    def test_other_names_and_added_words_are_not_suggested(self):
        rows = [voter('ABC0000001', 'सीता'), voter('ABC0000002', 'राम यादव'), voter('ABC0000003', 'सलीम')]
        found, result = self.suggestions(rows, {'ABC0000001': record('मोहम्मद'), 'ABC0000002': record('राम यादव पवन'),
                                                'ABC0000003': record('सलीीम')})  # MDB typing mistake
        self.assertEqual(found, {})
        self.assertEqual(result['counts']['other_words'], 3)

    def test_new_voter_gets_a_join_only_when_the_mdb_knows_the_word(self):
        rows = [voter('ABC0000001', 'राम'), voter('NEW0000001', f'रहीमुन्{Z} निशा'), voter('NEW0000002', f'राजेश्{Z} चौधरी')]
        found, _ = self.suggestions(rows, {'ABC0000001': record('राम'), 'ABC0000009': record('रहीमुन्निशा')})
        self.assertEqual(list(found), [('रहीमुन् निशा', 'रहीमुन्निशा')])

    def test_address_words(self):
        rows = [voter('ABC0000001', 'राम', Section=f'1-मस्{Z} जिदिया', Booth=f'5 - स्कूल मतदान स्थल का पता : बस्ती')]
        found, _ = self.suggestions(rows, {'ABC0000001': record('राम', section='मस्जिदिया')})
        self.assertEqual(found['मस् जिदिया', 'मस्जिदिया']['scope'], 'address')


class AddressEnglishTests(unittest.TestCase):
    def test_words_short_forms_and_places(self):
        cases = {
            f'47 - प्राथमिक विद्यालय कटरा कक्ष संख्{Z}या-2 मतदान स्थल का पता : प्राथमिक विद्यालय कटरा, कटरा':
                '47 - PRIMARY SCHOOL KATRA ROOM NO. 2 POLLING STATION ADDRESS : PRIMARY SCHOOL KATRA, KATRA',
            '9 - प्रा०वि० परसा कक्ष सं0 2': '9 - PRIMARY SCHOOL PARSA ROOM NO. 2',
            'पू0.मा0.वि0., महदेवा': 'JUNIOR HIGH SCHOOL, MAHDEVA', 'उ0प्रा0वि0 कटया': 'UPPER PRIMARY SCHOOL KATYA',
            'प्रा0वि0मडनी': 'PRIMARY SCHOOL MADNI', 'राजकीय इण्टर कालेज बस्ती': 'GOVERNMENT INTER COLLEGE BASTI',
            '1-रसूलपुर आंशिक': '1-RASULPUR ANSHIK', '२-छपिया (आं0)': '2-CHHAPIYA (ANSHIK)', '3-गोविन्दनगर': '3-GOVINDNAGAR',
            '4-परसा शुक्ल': '4-PARSA SHUKLA', 'पी0एम0 श्री': 'PM SHRI', 'हा0से० स्कूल': 'HIGHER SECONDARY SCHOOL',
            'कम्पोजिट.वि0. जू0हा0': 'COMPOSITE SCHOOL JUNIOR HIGH'}
        for hindi, english in cases.items():
            self.assertEqual(address_english(hindi), english)
        self.assertIsNone(address_english(None))


class FixFlowTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(dir=server.ROOT / 'tmp')
        self.root = Path(self.temp.name)
        self.dictionary = self.root / 'words' / 'dictionary.json'
        patches = [patch.object(server, 'JOBS', self.root), patch.object(server, 'DICTIONARY', self.dictionary),
                   patch.object(converter, 'artifact_runtime', return_value=None),
                   patch.object(server.executor, 'submit', side_effect=self.run_now)]
        for item in patches:
            item.start()
            self.addCleanup(item.stop)
        self.client = TestClient(server.app)
        self.job = 'a' * 32
        self.folder = self.root / self.job
        self.folder.mkdir()
        server.save_json(self.folder / 'status.json', {'state': 'completed', 'downloads': {'excel': 'x'}})
        self.rows = []
        for epic, name in (('ABC0000001', f'रहीमुन्{Z} निशा'), ('ABC0000002', 'अजय कुमार'), ('NEW0000003', f'रहीमुन्{Z} निशा')):
            row = dict.fromkeys(converter.HEADERS)
            row.update(Page='0003', SerialNo=1, Epic=epic, Booth='5 - प्रा0वि0 कटरा', Section='1-रसूलपुर आंशिक', NirvachakName=name, RelativeName='राम', House='1', Age=40,
                       NirvachakNameEng=converter.romanize(name), RelativeNameEng='RAM')
            self.rows.append(list(row.values()))
        cover = {'sheet': 'Cover details', 'headers': ['Source PDF', 'Sections', 'Cover text', 'First Excel row', 'Last Excel row'],
                 'rows': [['rolls/a.pdf', f'1-मस्{Z} जिदिया', f'1-मस्{Z} जिदिया', 2, 4]]}
        converter.export_excel({'headers': converter.HEADERS, 'sheet': 'Sheet1', 'rows': self.rows, 'cover_sheet': cover},
                               self.folder / fix_worker.SOURCE, self.folder)
        self.mdb = self.root / 'AC_1.MDB'
        self.mdb.write_bytes(b'')

    def tearDown(self):
        self.client.close()
        self.temp.cleanup()

    def run_now(self, function, job, task):
        with patch.object(fix_worker, 'read_mdb', return_value={'ABC0000001': record('रहीमुन्निशा'), 'ABC0000002': record('अजय कूमार')}):
            fix_worker.main(server.job_folder(job), task, self.dictionary)

    def post(self, path, body=None):
        return self.client.post(path, headers={'X-Chunavwala': '1'}, json=body)

    def test_compare_add_apply_download_and_delete(self):
        base = f'/api/jobs/{self.job}'
        original = (self.folder / fix_worker.SOURCE).read_bytes()
        self.assertEqual(self.post(base + '/compare', {'path': str(self.root / 'none.mdb')}).status_code, 400)
        self.assertEqual(self.client.get(base + '/download/fixed').status_code, 404)
        self.assertEqual(self.post(base + '/compare', {'path': str(self.mdb)}).status_code, 200)
        state = self.client.get(base + '/fix').json()
        self.assertEqual(state['state'], 'done', state['message'])
        self.assertEqual(state['compared']['counts']['matched'], 2)
        found = self.client.get(base + '/suggestions').json()['suggestions']
        ticked = [item for item in found if item['recommended']]
        self.assertEqual([(item['wrong'], item['affected']) for item in ticked], [('रहीमुन् निशा', 2)])
        self.assertEqual(len(found), 1)  # कुमार / कूमार is only another spelling

        reply = self.post('/api/dictionary/add', {'entries': ticked + [{'scope': 'address', 'wrong': 'मस् जिदिया', 'correct': 'मस्जिदिया'}]}).json()
        self.assertEqual(len(reply['entries']), 2)
        self.post(base + '/apply')
        state = self.client.get(base + '/fix').json()
        self.assertEqual((state['state'], state['fixed_ready']), ('done', True), state['message'])
        self.assertEqual(state['applied']['revision'], reply['revision'])
        self.assertEqual((state['applied']['voters'], state['applied']['cells']), (2, 3))
        response = self.client.get(base + '/download/fixed')
        self.assertEqual(response.status_code, 200)
        target = self.root / 'fixed.xlsx'
        target.write_bytes(response.content)
        book = openpyxl.load_workbook(target)
        saved = [list(row) for row in book['Sheet1'].iter_rows(min_row=2, values_only=True)]
        name, english = converter.HEADERS.index('NirvachakName'), converter.HEADERS.index('NirvachakNameEng')
        for row in (self.rows[0], self.rows[2]):
            row[name], row[english] = 'रहीमुन्निशा', converter.romanize('रहीमुन्निशा')
        address = ['5 - PRIMARY SCHOOL KATRA', '1-RASULPUR ANSHIK']
        self.assertEqual([cell.value for cell in book['Sheet1'][1]], converter.HEADERS + ['BoothEng', 'SectionEng'])
        self.assertEqual(saved, [row + address for row in self.rows])  # nothing else changed
        self.assertEqual([cell.value for cell in book['Cover details'][2]], ['rolls/a.pdf', '1-मस्जिदिया', f'1-मस्{Z} जिदिया', 2, 4])
        self.assertEqual((self.folder / fix_worker.SOURCE).read_bytes(), original)
        changes = list(csv.DictReader(self.client.get(base + '/download/changes').content.decode('utf-8-sig').splitlines()))
        self.assertEqual([(row['Excel row'], row['EPIC']) for row in changes], [('2', 'ABC0000001'), ('4', 'NEW0000003'), ('2', '')])

        # An edited word is used the next time, and the corrected Excel shows as out of date until then.
        key = next(item['id'] for item in reply['entries'] if item['scope'] == 'names')
        edited = self.post('/api/dictionary/update', {'id': key, 'wrong': 'रहीमुन् निशा', 'correct': 'रहीमुननिशा'}).json()
        self.assertEqual((edited['entry']['correct'], edited['entry']['where']), ('रहीमुननिशा', c.EDITED))
        self.assertNotEqual(edited['revision'], state['applied']['revision'])
        self.post(base + '/apply')
        row = next(openpyxl.load_workbook(self.folder / fix_worker.FIXED)['Sheet1'].iter_rows(min_row=2, values_only=True))
        self.assertEqual((row[name], row[english]), ('रहीमुननिशा', converter.romanize('रहीमुननिशा')))
        self.assertEqual(self.post('/api/dictionary/update', {'id': key, 'wrong': 'रहीमुन् निशा', 'correct': ' '}).status_code, 400)

        # Deleting a correction and applying again starts from the original Excel.
        self.assertEqual(len(self.post('/api/dictionary/delete', {'ids': [key]}).json()['entries']), 1)
        backup = self.dictionary.with_name('dictionary_before_last_delete.json')
        self.assertEqual(len(c.load_dictionary(backup)), 2)
        self.post(base + '/apply')
        self.assertEqual(self.client.get(base + '/fix').json()['applied']['voters'], 0)

    def test_links_from_a_word_to_its_voters_and_to_the_mdb(self):
        base = f'/api/jobs/{self.job}'
        voters = lambda key, **more: self.client.get(base + '/word-voters', params={'word': key, **more}).json()
        self.assertFalse(self.client.get(base + '/fix').json()['voters_ready'])
        self.assertEqual(self.client.get(base + '/word-places').status_code, 400)
        self.assertEqual(self.client.get(base + '/voter', params={'epic': 'ABC0000001'}).status_code, 400)

        # Without an MDB the page can still show where the voters with a dictionary word are.
        entry = self.post('/api/dictionary/add', {'entries': [{'scope': 'names', 'wrong': 'कुमार', 'correct': 'कुमारी'}]}).json()['entries'][0]
        self.post(base + '/voters')
        state = self.client.get(base + '/fix').json()
        self.assertEqual((state['state'], state['voters_ready'], state['message']), ('done', True, ''))
        words = self.client.get(base + '/word-places').json()['words']
        self.assertEqual(list(words), [entry['id']])
        first = words[entry['id']]['voter']
        self.assertEqual((words[entry['id']]['count'], first['epic'], first['page'], first['serial'], first['in_mdb'], first['pdf']),
                         (1, 'ABC0000002', 3, 1, False, 'a.pdf'))
        self.assertFalse(first['pdf_ready'])
        self.assertEqual(self.client.get(base + '/pdf', params={'row': 3}).status_code, 404)
        (self.folder / 'inputs').mkdir()
        (self.folder / 'inputs' / '00000.pdf').write_bytes(b'%PDF-1.7 test')
        server.save_json(self.folder / 'manifest.json', {'files': [{'name': 'rolls/a.pdf', 'path': 'D:\\earlier name\\inputs\\00000.pdf'}]})
        self.assertTrue(voters(entry['id'])['voters'][0]['pdf_ready'])
        reply = self.client.get(base + '/pdf', params={'row': 3})
        self.assertEqual((reply.content, reply.headers['content-type']), (b'%PDF-1.7 test', 'application/pdf'))
        self.assertTrue(reply.headers['content-disposition'].startswith('inline'))
        self.assertEqual(self.client.get(base + '/pdf', params={'row': 99}).status_code, 404)

        self.post(base + '/compare', {'path': str(self.mdb)})
        word = next(item['id'] for item in self.client.get(base + '/suggestions').json()['suggestions'] if item['scope'] == 'names')
        found = voters(word)
        self.assertEqual([(v['row'], v['epic'], v['in_mdb'], v['mdb']) for v in found['voters']],
                         [(2, 'ABC0000001', True, 'रहीमुन्निशा'), (4, 'NEW0000003', False, None)])
        self.assertEqual((found['voters'][0]['name'], found['more']), (f'रहीमुन्{Z} निशा', False))
        self.assertEqual(voters(word, offset=1)['voters'], found['voters'][1:])
        self.assertTrue(self.client.get(base + '/word-places').json()['words'][entry['id']]['voter']['in_mdb'])
        address = self.post('/api/dictionary/add', {'entries': [{'scope': 'address', 'wrong': 'रसूलपुर', 'correct': 'रसूलपूर'}]}).json()['entries'][0]
        self.assertEqual([(v['row'], v['address']) for v in voters(address['id'])['voters']], [(row, '1-रसूलपुर आंशिक') for row in (2, 3, 4)])
        self.assertEqual(self.client.get(base + '/word-voters', params={'word': 'x'}).status_code, 404)

        stored = {'EPIC_NO': 'ABC0000001', 'FM_NAME_V1': 'रहीमुन्निशा', 'LASTNAME_V1': '', 'RLN_FM_NM_V1': 'राम', 'RLN_L_NM_V1': None,
                  'C_HOUSE_NO_V1': '०१', 'AGE': 35, 'GENDER': 'F', 'PART_NAME_V1': 'कटरा', 'PSBUILDING_NAME_V1': 'कटरा'}
        with patch.object(server, 'read_mdb_voter', return_value={'table': 'E_DETAIL', 'records': [stored]}) as read:
            reply = self.client.get(base + '/voter', params={'epic': ' abc0000001 '}).json()
        read.assert_called_once_with(self.mdb, 'ABC0000001')
        details = {item['label']: item for item in reply['details']}
        self.assertEqual([label for label, item in details.items() if item['different']], ['Name'])  # house ०१ is 1, and ages change
        self.assertEqual((details['Name']['excel'], details['Name']['mdb']), ([f'रहीमुन्{Z} निशा'], ['रहीमुन्निशा']))
        self.assertEqual((details['Gender']['mdb'], details['Polling station']['mdb']), (['महिला'], ['कटरा']))
        self.assertEqual(([v['row'] for v in reply['excel']], reply['mdb'], reply['mdb_file']), ([2], [stored], 'AC_1.MDB'))
        with patch.object(server, 'read_mdb_voter', return_value={'table': 'E_DETAIL', 'records': []}):
            reply = self.client.get(base + '/voter', params={'epic': 'NEW0000003'}).json()
        self.assertEqual((reply['mdb'], [v['row'] for v in reply['excel']], reply['different']), ([], [4], False))
        self.assertEqual(self.client.get(base + '/voter', params={'epic': ' '}).status_code, 400)
        self.assertEqual(self.client.get('/voter').status_code, 200)
        # The empty file is not a real MDB, so the separate process must report the problem.
        self.assertEqual(self.client.get(base + '/voter', params={'epic': 'ABC0000001'}).status_code, 500)
        self.mdb.unlink()
        reply = self.client.get(base + '/voter', params={'epic': 'ABC0000001'})
        self.assertEqual(reply.status_code, 404)
        self.assertIn('no longer at', reply.json()['detail'])

    def test_phone_numbers_come_from_the_mdb_record_with_the_same_epic(self):
        for value, number in (('+919876543210', '9876543210'), ('9876543210', '9876543210'), ('098765 43210', '9876543210'),
                              (9876543210.0, '9876543210'), ('९८७६५४३२१०', '9876543210'), ('9199887766', '9199887766'),
                              ('9999999999', ''), ('05542-245678', ''), ('12345', ''), (None, '')):
            self.assertEqual(fix_worker.mobile_number(value), number, value)
        base, position = f'/api/jobs/{self.job}', converter.HEADERS.index('MobileNo')
        original = (self.folder / fix_worker.SOURCE).read_bytes()
        mdb = {'ABC0000001': record('रहीमुन्निशा', mobile='9876543210'), 'ABC0000002': record('अजय कूमार', mobile=''),
               'XYZ0000009': record('राम', mobile='9876500000')}
        with patch.object(fix_worker, 'read_mdb', return_value=mdb), \
                patch.object(server.executor, 'submit', side_effect=lambda f, job, task: fix_worker.main(self.folder, task, self.dictionary)):
            self.post(base + '/compare', {'path': str(self.mdb)})
        self.assertEqual(self.client.get(base + '/fix').json()['compared']['counts']['mobiles'], 1)
        server.save_json(self.folder / 'manifest.json', {'english': 'blank'})  # phone numbers alone are enough to write the Excel
        self.post(base + '/apply')
        state = self.client.get(base + '/fix').json()
        self.assertEqual((state['applied']['mobiles'], state['applied']['cells'], state['fixed_ready']), (1, 0, True), state['message'])
        self.assertIn('Added 1 phone number from', state['message'])
        rows = list(openpyxl.load_workbook(self.folder / fix_worker.FIXED)['Sheet1'].iter_rows(min_row=2, values_only=True))
        self.assertEqual([row[position] for row in rows], ['9876543210', None, None])
        self.rows[0][position] = '9876543210'
        self.assertEqual([list(row) for row in rows], self.rows)  # nothing else changed
        self.assertEqual((self.folder / fix_worker.SOURCE).read_bytes(), original)
        changes = list(csv.DictReader(self.client.get(base + '/download/changes').content.decode('utf-8-sig').splitlines()))
        self.assertEqual([(row['EPIC'], row['Column'], row['After']) for row in changes], [('ABC0000001', 'MobileNo', '9876543210')])

    def test_empty_dictionary_still_adds_english_unless_it_is_off(self):
        base = f'/api/jobs/{self.job}'
        self.assertEqual(self.post(base + '/apply').status_code, 200)
        state = self.client.get(base + '/fix').json()
        self.assertEqual((state['state'], state['fixed_ready']), ('done', True), state['message'])
        server.save_json(self.folder / 'manifest.json', {'english': 'blank'})
        self.post(base + '/apply')
        self.assertFalse(self.client.get(base + '/fix').json()['fixed_ready'])

    def test_errors_are_reported(self):
        self.assertEqual(self.client.post('/api/dictionary/add', json={'entries': []}).status_code, 403)
        self.assertEqual(self.post('/api/dictionary/add', {'entries': []}).status_code, 400)
        self.assertEqual(self.post('/api/dictionary/add', {'entries': [{'scope': 'names', 'wrong': 'क', 'correct': 'क'}]}).status_code, 400)
        self.dictionary.parent.mkdir()
        self.dictionary.write_text('damaged', encoding='utf-8')
        reply = self.post('/api/dictionary/add', {'entries': [{'scope': 'names', 'wrong': 'क', 'correct': 'ख'}]})
        self.assertEqual(reply.status_code, 500)
        self.assertEqual(self.dictionary.read_text(encoding='utf-8'), 'damaged')

    def test_wrong_constituency_and_running_task(self):
        with patch.object(fix_worker, 'read_mdb', return_value={'XYZ0000001': record('राम')}), \
                patch.object(server.executor, 'submit', side_effect=lambda f, job, task: fix_worker.main(self.folder, task, self.root)):
            self.post(f'/api/jobs/{self.job}/compare', {'path': str(self.mdb)})
        state = self.client.get(f'/api/jobs/{self.job}/fix').json()
        self.assertEqual(state['state'], 'failed')
        self.assertIn('same constituency', state['message'])
        server.save_json(self.folder / 'fix.json', {'state': 'running', 'message': ''})
        self.assertEqual(self.post(f'/api/jobs/{self.job}/compare', {'path': str(self.mdb)}).status_code, 409)
        server.recover_jobs()
        self.assertEqual(json.loads((self.folder / 'fix.json').read_text(encoding='utf-8'))['state'], 'failed')


if __name__ == '__main__':
    unittest.main(verbosity=2)
