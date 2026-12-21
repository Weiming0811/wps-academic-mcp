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


if __name__ == '__main__':
    unittest.main()
