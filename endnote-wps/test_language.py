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

if __name__ == '__main__':
    unittest.main()
