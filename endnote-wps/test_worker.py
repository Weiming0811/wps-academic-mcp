"""Offline tests for preflight and long CWYW fields. No live document required."""
import base64
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

import worker
from inspect_docx import read_doc


class Startup(unittest.TestCase):
    def test_cold_and_warm(self):
        path = Path('Sample.enl')
        opened = [(42,1,'EndNote 21 - Sample.enl')]
        restored = [(43,2,'EndNote 21'), (43,3,'Sample.enl')]
        with patch.object(worker,'windows',side_effect=[[],[],opened,restored]), \
             patch.object(worker.os,'startfile',create=True) as start, \
             patch.object(worker.time,'sleep'):
            worker.prepare(path)
            worker.prepare(path)
            start.assert_called_once_with(str(path))

    def test_wrong_library(self):
        with patch.object(worker,'windows',return_value=[(11,1,'EndNote 21 - Another.enl')]), \
             patch.object(worker.os,'startfile',create=True), \
             patch.object(worker.time,'monotonic',side_effect=[0,40]):
            with self.assertRaisesRegex(RuntimeError,'did not activate'):
                worker.prepare(Path('Sample.enl'))

    def test_split_multibyte_and_recnum(self):
        raw = '<EndNote><Cite>文<RecNum>111</RecNum></Cite></EndNote>'.encode()
        n, k = raw.index('文'.encode())+1, raw.index(b'RecNum')+2
        def field(t,code='',data=''):
            payload = f'<w:fldData>{data}</w:fldData>' if data else ''
            return f'<w:r><w:fldChar w:fldCharType="{t}">{payload}</w:fldChar><w:instrText>{code}</w:instrText></w:r>'
        runs=field('begin','ADDIN EN.CITE')
        for part in [raw[:n],raw[n:k],raw[k:]]:
            runs += field('begin','ADDIN EN.CITE.DATA',base64.b64encode(part).decode())+field('end')
        runs+=field('end')
        doc='<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>'+runs+'</w:p></w:body></w:document>'
        with tempfile.TemporaryDirectory() as tmp:
            f=Path(tmp)/'sample.docx'
            with ZipFile(f,'w') as z:
                z.writestr('word/document.xml',doc)
            self.assertEqual(read_doc(str(f))['native_detail'][0]['record_numbers'],[111])


if __name__=='__main__':
    unittest.main()
