import base64

import json, re, sys, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
WC=('word/document.xml','word/footnotes.xml','word/endnotes.xml')
MAX=24*1024*1024
def read_doc(name):
    p=Path(name)
    if not p.is_absolute() or not re.match(r'^[A-Za-z]:[\\/]',name) or p.suffix.lower()!='.docx' or not p.is_file():
        raise ValueError('Specify an existing local-drive .docx file with an absolute path.')
    active=[]; temporary=[]; bib=0
    def finish(code, label, part, paragraph):
        nonlocal bib
        if re.match(r'^\s*ADDIN\s+EN\.REFLIST\b',code,re.I):
            bib+=1
            return
        if not re.match(r'^\s*ADDIN\s+EN\.CITE(?:\s|$)',code,re.I): return
        nums=list(dict.fromkeys(int(i) for pair in re.findall(r'<RecNum>\s*(\d+)\s*</RecNum>|<rec-number>\s*(\d+)\s*</rec-number>',code,re.I) for i in pair if i))
        active.append(dict(part=part,paragraph=paragraph,display=label.strip()[:250],record_numbers=nums))
    with zipfile.ZipFile(p) as z:
        for part in WC:
            if part not in z.namelist(): continue
            if z.getinfo(part).file_size>MAX: raise ValueError('Document XML exceeds the safe inspection limit.')
            root=ET.fromstring(z.read(part))
            stack=[]
            for idx,para in enumerate(root.iter(W+'p'),1):
                plain=[]
                def walk(el, simple=False):
                    tag=el.tag
                    if tag==W+'p': return
                    if tag==W+'fldSimple':
                        finish(el.get(W+'instr',''),''.join(x.text or '' for x in el.iter(W+'t')),part,idx)
                        return
                    if tag==W+'fldChar':
                        t=el.get(W+'fldCharType')
                        if t=='begin':stack.append({'chunks':[],'code':[],'label':[],'result':False,'para':idx,'data':el.findtext(W+'fldData')})
                        elif t=='separate' and stack:stack[-1]['result']=True
                        elif t=='end' and stack:
                            f=stack.pop()
                            if ''.join(f['code']).strip()=='ADDIN EN.CITE.DATA' and stack and f['data']:
                                stack[-1]['chunks'].append(base64.b64decode(f['data']))
                            if f['chunks']:
                                f['code'].append(' '+b''.join(f['chunks']).rstrip(b'\0').decode('utf8'))
                            finish(''.join(f['code']),''.join(f['label']),part,f['para'])
                    elif tag==W+'instrText' and stack:stack[-1]['code'].append(el.text or '')
                    elif tag==W+'t':
                        value=el.text or ''
                        if stack:
                            for f in stack:
                                if f['result']:f['label'].append(value)
                        else:plain.append(value)
                    for ch in el:walk(ch)
                for ch in para:walk(ch)
                for s in re.findall(r'\{[^{}\r\n]{0,240}#\d+[^{}\r\n]{0,240}\}',''.join(plain)):
                    temporary.append(dict(part=part,paragraph=idx,marker=s))
    return dict(native_citations=len(active),bibliography_fields=bib,temporary_citations=len(temporary),
                native_detail=active[:300],temporary_detail=temporary[:300],
                detail_truncated=max(len(active),len(temporary))>300)
if __name__=='__main__':
    try: print(json.dumps(read_doc(sys.argv[1]),ensure_ascii=True))
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, ET.ParseError) as e: sys.exit(str(e))


