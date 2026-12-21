"""Offline checks for the EndNote 21 / WPS bibliography correction."""
import unittest

from language import correction, language, plan


class LanguageTests(unittest.TestCase):
    def test_mixed_list_and_offsets(self):
        rows = [{'title': 'Navigation with GNSS'}, {'title': '棉田RTK导航'}]
        text = ('[1]\tAuthor 𝛼, 等. Navigation with GNSS [J]. Journal, 2024.\r'
                '[2]\t何某, et al. 棉田RTK导航 [J]. 农业, 2025.\r')
        edits = plan(text, rows)
        self.assertEqual([item['number'] for item in edits], [2, 1])
        buf = text.encode('utf-16-le')
        for edit in edits:
            pos = edit['start'] * 2
            end = pos + len(edit['old'].encode('utf-16-le'))
            self.assertEqual(buf[pos:end].decode('utf-16-le'), edit['old'])
            buf = buf[:pos] + edit['new'].encode('utf-16-le') + buf[end:]
        fixed = buf.decode('utf-16-le')
        self.assertEqual(fixed, text.replace('等. Navigation', 'et al. Navigation')
                         .replace('et al. 棉田', '等. 棉田'))
        self.assertEqual(plan(fixed, rows), [])

    def test_preserve_title_and_author(self):
        title = 'Accuracy of et al. and 等 in RTK'
        self.assertIsNone(correction('张等, 李某. ' + title + ' [J]. X', {'title': title}))
        self.assertIsNone(correction('Li, 等. Misaligned [J]. X', {'title': 'Another title'}))
        self.assertIsNone(correction('Li, 等. Book [M]. Y', {'title': 'Book'}))

    def test_metadata_and_unknown_languages(self):
        self.assertEqual(language({'title': 'RTK', 'language': 'zh_CN'}), 'zh')
        self.assertEqual(language({'title': 'Cotton', 'language': 'English'}), 'en')
        for record in ({'title': '123'}, {'title': 'A title', 'language': 'fr'},
                       {'title': '作物の計測'}):
            self.assertIsNone(language(record))

    def test_alternate_punctuation(self):
        line = '[1] 张某，ET AL.. 基于GNSS的导航 [J/OL].'
        self.assertEqual(correction(line, {'title': '基于GNSS的导航'})[1:], ('ET AL.. ', '等. '))

    def test_unexpected_number(self):
        with self.assertRaises(ValueError):
            plan('[2] X, 等. Title [J].', [{'title': 'Title'}])



    def test_journal_metadata_and_repeat(self):
        from language import corrections
        rec = dict(title='研究', secondary_title='期刊', year='2024',volume='55')
        for full, short in [('42-51,59','42-51,9'), ('206-214，227','206-14，27'),
                            ('326-334，354','326-34，54'), ('348-357，385','348-57，85')]:
            row = '[1] 作者. 研究 [J]. 期刊, 2024, 55(6): '+short+'.'
            r = dict(rec,pages=full)
            edit, = plan(row,[r])
            self.assertEqual(edit['new'],full.replace(',','，'))
            self.assertEqual(list(corrections(row.replace(short,edit['new']),r)), [])
            self.assertEqual(plan(row,[dict(rec,pages='123-135,139')]),[])
        rec = dict(title='Title',year='2025',volume='58',secondary_title='A &amp; B',
                   electronic_resource_number='10.1007/s10462-025-11187-w',number='')
        row = '[1] A, 等. Title [J]. A &amp; B, 2025, 58: 174.'
        edits = plan(row,[rec])
        self.assertEqual([e['kind'] for e in edits], ['issue','journal','language'])
        for e in edits:
            pos=e['start']
            self.assertEqual(row[pos:pos+len(e['old'])],e['old'])
            row=row[:pos]+e['new']+row[pos+len(e['old']):]
        self.assertEqual(row,'[1] A, et al. Title [J]. A & B, 2025, 58(6): 174.')
        self.assertEqual(plan(row,[rec]),[])
        self.assertEqual(plan(row.replace('58(6)','58'),[dict(rec,electronic_resource_number='')]),[])

    def test_full_ranges_after_native_refresh(self):
        for full, short, target in [
            ('121-129，267', '121-9，267', '121-129，267'),
            ('185-193,204', '185-93,204', '185-193，204'),
            ('205-215', '205-15', '205-215'),
            ('1460-1503', '1460–503', '1460-1503'),
            ('7931-7938', '7931-8', '7931-7938'),
            ('2299-2321', '2299-321', '2299-2321'),
        ]:
            with self.subTest(full=full):
                rec = dict(title='研究', secondary_title='期刊', year='2024', volume='55', pages=full)
                line = '[1] A. 研究 [J]. 期刊, 2024, 55(1): ' + short + '.'
                e, = plan(line, [rec])
                self.assertEqual((e['kind'], e['old'], e['new']), ('pages', short, target))
                self.assertEqual(plan(line.replace(short, target), [rec]), [])

    def test_no_guessing_or_partial_matches(self):
        for full, shown in [
            ('205-215', '205-16'), ('205-215', '201-15'), ('205-215', '205-15,3'),
            ('205-215,223', '205-15'), ('205-215,223', '205-15,4'), ('205-15', '205-5'),
            ('174', '174'), ('', '205-15'), ('e12-e19', '12-9'), ('205-215', '205-215'),
        ]:
            with self.subTest(full=full, shown=shown):
                rec = dict(title='A', secondary_title='B', year='2024', volume='55', pages=full)
                self.assertEqual(plan('[1] X. A [J]. B, 2024, 55: '+shown+'.', [rec]), [])

if __name__ == '__main__':
    unittest.main()
