import base64,tempfile,subprocess
"""EndNote 21 journal citations. WPS edits only the scratch DOCX."""
import sys,json,re,sqlite3,zipfile,io,os,ctypes
from pathlib import Path
from xml.dom import minidom
from xml.etree import ElementTree as ET
sys.path.insert(0,str(Path(__file__).parent))
from inspect_docx import read_doc
from language import corrections
from worker import prepare, run_worker

def check(ok,msg):
    if not ok: raise ValueError(msg)

def local(name,suffix):
    p=Path(name)
    check(re.fullmatch(r'[a-zA-Z]:[\\/][^:*?"<>|\x00-\x1f]+',name) and p.suffix.lower()==suffix and '..' not in p.parts,'Expected local absolute '+suffix+' path')
    p=p.resolve()
    check(p.drive and len(p.drive)==2 and ctypes.windll.kernel32.GetDriveTypeW(p.anchor)==3,'Use a local fixed drive')
    return p

def library(name):
    f=local(name,'.enl')
    check(f.is_file(),'Library not found')
    db=f.with_suffix('.Data')/'sdb'/'sdb.eni'
    if not db.is_file():db=f
    c=sqlite3.connect(db.as_uri()+'?mode=ro',uri=True,timeout=3)
    c.row_factory=sqlite3.Row
    c.execute('PRAGMA query_only=ON')
    c.execute('BEGIN')
    key=c.execute('select value from misc where code=14 and subcode=0').fetchone()[0]
    if isinstance(key,bytes):key=key.decode()
    check(re.fullmatch('[a-zA-Z0-9-]{16,64}',key),'Cannot identify EndNote library')
    return c,key

def record(i):
    row=db.execute('select * from refs where trash_state=0 and id=?',(i,)).fetchone()
    check(row is not None,'Missing or trashed library record #'+str(i))
    r=dict(row)
    check(r['reference_type']==0 and all(r[k] for k in ('author','title','year')),'Only complete journal articles supported')
    return r

def authors(r):return [s.strip() for s in r['author'].splitlines() if s.strip()]
def els(x):return [y for y in x.childNodes if y.nodeType==1]
def items(x,t):return list(x.getElementsByTagName('w:'+t))
def val(x):return ''.join(y.data for y in x.childNodes if y.nodeType==3)
def txt(x):return ''.join(val(y) for y in items(x,'t'))
def el(t,**kw):
    x=doc.createElement('w:'+t)
    for k,v in kw.items():x.setAttribute('w:'+k,v)
    return x
def run(t,s='',sup=False,**kw):
    r=el('r')
    if sup:
        p=r.appendChild(el('rPr'))
        p.appendChild(el('vertAlign',val='superscript'))
    y=r.appendChild(el(t,**kw))
    if s:
        y.setAttribute('xml:space','preserve')
        y.appendChild(doc.createTextNode(s))
    return r
def field(code,label):
    return [run('fldChar',fldCharType='begin'),run('instrText',code),run('fldChar',fldCharType='separate'),run('t',label,True),run('fldChar',fldCharType='end')]
def change(old,new):
    parent=old[0].parentNode
    for x in new:parent.insertBefore(x,old[0])
    for x in old:parent.removeChild(x)

def scan():
    found=[];bib=[];stack=[]
    for x in items(doc,'r'):
        for k in els(x):
            if k.tagName=='w:instrText' and stack:stack[-1][1]+=val(k)
            if k.tagName!='w:fldChar':continue
            typ=k.getAttribute('w:fldCharType')
            if typ=='begin':stack.append([x,'',None,[]])
            elif typ=='separate' and stack:stack[-1][2]=x
            elif typ=='end':
                check(stack,'Unbalanced fields')
                start,code,sep,chunks=stack.pop()
                if chunks:code=code.rstrip()+' '+b''.join(chunks).rstrip(b'\0').decode('utf8')
                code=code.strip()
                if not re.match(r'ADDIN\s+EN\.',code,re.I):continue
                if code=='ADDIN EN.CITE.DATA' and stack:
                    data=items(start,'fldData')
                    check(len(data)==1 and stack[-1][1].strip()=='ADDIN EN.CITE','Unsupported nested field')
                    stack[-1][3].append(base64.b64decode(val(data[0])))
                    continue
                check(not stack and sep and start.parentNode.tagName=='w:p' and x.parentNode.tagName=='w:p','Nested or malformed EndNote field')
                if code=='ADDIN EN.REFLIST':
                    bib.append((start,x,sep));continue
                check(code.startswith('ADDIN EN.CITE ') and start.parentNode==x.parentNode,'Unsupported EndNote field layout')
                xml=ET.fromstring(code[len('ADDIN EN.CITE '):])
                group=[];titles=[]
                for a in xml:
                    check(a.tag=='Cite' and all(t.tag in ('Author','Year','RecNum','DisplayText','record') for t in a),'Customized citation requires manual handling')
                    rid=int(a.findtext('RecNum'))
                    fk=a.find('record/foreign-keys/key')
                    check(fk is not None and fk.get('db-id')==key and fk.text==str(rid) and a.findtext('record/rec-number')==str(rid),'Foreign library or inconsistent EndNote key')
                    group.append(rid)
                    titles.append(a.findtext('record/titles/title'))
                check(group and len(set(group))==len(group),'Invalid group')
                seq=els(x.parentNode)
                span=seq[seq.index(start):seq.index(x)+1]
                check(all(z.tagName=='w:r' and all(y.tagName in ('w:rPr','w:t','w:instrText','w:fldChar') for y in els(z)) for z in span) and len([y for z in span for y in items(z,'fldChar')]) ==3*(1+len(chunks)),'Complex citation structure')
                check(not txt(start) and not txt(x) and not txt(sep),'Shared field boundary')
                found.append((span,group,''.join(map(txt,span)),titles))
    check(not stack and len(bib)<=1,'Unbalanced fields or multiple bibliographies')
    return found,bib

def bibregion(bib):
    if not bib:return []
    a,b,sep=bib[0]
    p,q=a.parentNode,b.parentNode
    body=items(doc,'body')[0]
    check(p.parentNode==body and q.parentNode==body,'Non-body bibliography')
    seq=els(body)
    block=seq[seq.index(p):seq.index(q)+1]
    runs=[x for para in block for x in els(para) if x.tagName!='w:pPr']
    check(all(z.tagName=='w:p' for z in block) and runs[0]==a and runs[-1]==b and not txt(a) and not txt(b) and not txt(sep),'Bibliography shares a paragraph with other content')
    check(all(x.tagName=='w:r' and all(y.tagName in ('w:rPr','w:t','w:tab','w:br','w:fldChar','w:instrText') for y in els(x)) for x in runs) and sum(len(items(x,'fldChar')) for x in runs)==3 and not any(items(x,'sectPr') for x in block),'Complex bibliography requires native CWYW')
    return block

def verify():
    citations,bib=scan()
    block=[p for p in bibregion(bib) if txt(p).strip()]
    ids=[];errors=[]
    for i,(_,group,label,titles) in enumerate(citations,1):
        for rid,title in zip(group,titles):
            if rid not in ids:ids.append(rid)
            if record(rid)['title'].strip()!=title.strip():errors.append(f'Title differs #{rid}')
        wanted=sorted(ids.index(x)+1 for x in group)
        got=[]
        for part in label.strip('[]').replace('–','-').split(','):
            ns=[int(x) for x in part.split('-')]
            check(len(ns)<=2 and 0<ns[0]<=ns[-1]<=100000,'Invalid numeric label')
            got.extend(range(ns[0],ns[-1]+1))
        if got!=wanted:errors.append(f'Unexpected numbering at citation {i}')
    if len(block)!=len(ids):errors.append('Bibliography count mismatch')
    for n,(p,rid) in enumerate(zip(block,ids),1):
        entry, line = record(rid), txt(p)
        if entry['title'].strip().casefold() not in line.casefold() or not line.strip().startswith(f'[{n}]'):
            errors.append(f'Bibliography mismatch at {n}')
        for kind, *_ in corrections(line, entry):
            errors.append(f'Bibliography {kind} mismatch at [{n}]')
    return dict(valid=not errors,issues=errors,citations=len(citations),groups=[x[1] for x in citations],labels=[x[2] for x in citations],record_ids=[i for x in citations for i in x[1]],bibliography_ids=ids)

def native(groups,settings,out):
    global doc
    source=doc
    rows=[]
    for i,g in enumerate(groups):
        refs=[]
        for rid in g:
            r=record(rid)
            name=authors(r)[0].split(',')[0].strip()
            check(name and not re.search(r'[{}#@;\\]',name) and re.fullmatch(r'\d{4}',r['year']),'Unsafe temporary citation')
            refs.append(f"{name}, {r['year']} #{rid}")
        rows.append('C'+str(i)+' {'+'; '.join(refs)+'}.')
    variables=items(settings,'docVars')
    if not variables: variables=[settings.documentElement.appendChild(settings.createElement('w:docVars'))]
    for t in items(settings,'docVar'):
        if t.getAttribute('w:name') in ('EN.Layout','EN.Libraries'):t.parentNode.removeChild(t)
    if not groups:return [],[],[]
    folder=Path.home()/'Documents'/'EndNote'/'Styles'
    style=Path(os.environ.get('ENDNOTE_STYLE') or folder/' GBT7714 中文.ens')
    if not os.environ.get('ENDNOTE_STYLE') and not style.is_file():
        style=folder/'GBT7714 中文.ens'
    style=local(str(style),'.ens')
    check(style.is_file(),'GBT7714 中文 style missing')
    from xml.sax.saxutils import escape
    layout='<ENLayout><Style>'+escape(style.stem)+'</Style><LeftDelim>{</LeftDelim><RightDelim>}</RightDelim><FontName>宋体</FontName><FontSize>10.5</FontSize><ReflistTitle></ReflistTitle><StartingRefnum>1</StartingRefnum><FirstLineIndent>0</FirstLineIndent><HangingIndent>720</HangingIndent><LineSpacing>0</LineSpacing><SpaceAfter>0</SpaceAfter><HyperlinksEnabled>0</HyperlinksEnabled><HyperlinksVisible>0</HyperlinksVisible><EnableBibliographyCategories>0</EnableBibliographyCategories></ENLayout>'
    with tempfile.TemporaryDirectory(prefix='en21-',dir=out.parent) as work:
        folder=Path(work)
        records=[{k:r.get(k) for k in ('title','language','secondary_title','year','volume','number','pages','electronic_resource_number')} for r in
                 (record(i) for i in dict.fromkeys(i for g in groups for i in g))]
        (folder/'input.json').write_text(json.dumps(dict(text='\r'.join(rows),layout=layout,records=records)),encoding='utf8')
        ps=Path(os.environ['SystemRoot'])/'System32/WindowsPowerShell/v1.0/powershell.exe'
        run_worker([str(ps),'-NoProfile','-NonInteractive','-File',str(Path(__file__).with_name('native.ps1')),'-Job',work,'-Python',sys.executable],folder)
        edits=json.loads((folder/'edits.json').read_text(encoding='utf8'))
        with zipfile.ZipFile(folder/'format.docx') as z:
            doc=minidom.parseString(z.read('word/document.xml'))
            actual=minidom.parseString(z.read('word/settings.xml'))
        vars={v.getAttribute('w:name'):v for v in items(actual,'docVar')}
        check(ET.fromstring(vars['EN.Layout'].getAttribute('w:val')).findtext('Style')==style.stem,'Style mismatch')
        for k in ('EN.Layout','EN.Libraries'):variables[0].appendChild(settings.importNode(vars[k],True))
        data,bib=scan()
        check([sorted(x[1]) for x in data]==[sorted(g) for g in groups] and bib,'CWYW returned unexpected records')
        paras=bibregion(bib)
        for p in paras:
            for st in items(p,'pStyle'):st.parentNode.removeChild(st)
        doc=source
        return [[doc.importNode(x,True) for x in row[0]] for row in data],[doc.importNode(p,True) for p in paras],edits

def process(a,op):
    global db,key,doc
    if op=='list_citations':return read_doc(str(local(a['input_path'],'.docx')))
    db,key=library(a['library_path'])
    if op=='search':
        q=a['query'].strip().casefold()
        result=[]
        for row in db.execute('select id,author,year,title,secondary_title,electronic_resource_number,reference_type from refs where trash_state=0 order by id'):
            if q=='#'+str(row['id']) or q in ' '.join(str(i) for i in tuple(row)[1:-1]).casefold():
                result.append(dict(row))
                if len(result)==50:break
        return result
    src=local(a['input_path'],'.docx')
    info=read_doc(str(src))
    check(not info['temporary_citations'],'Resolve temporary citations before editing')
    with zipfile.ZipFile(src) as z:
        names=z.namelist()
        check(len(names)==len(set(names)) and sum(x.file_size for x in z.infolist())<300*1024**2,'Oversized or duplicate ZIP entries')
        check(not any(n.startswith('_xmlsignatures/') for n in names),'Signed file')
        raw=z.read('word/document.xml')
        check(b'<!DOCTYPE' not in raw and b'xmlns:w=' in raw,'Unsupported XML')
        doc=minidom.parseString(raw)
        check(not any(items(doc,k) for k in ('ins','del','moveFrom','moveTo','fldSimple','altChunk')),'Unsupported revisions or simple fields')
        if 'word/settings.xml' in names:
            settings=minidom.parseString(z.read('word/settings.xml'))
            check(not items(settings,'writeProtection') and all(t.getAttribute('w:enforcement') in ('0','false','off') for t in items(settings,'documentProtection')) and all(t.getAttribute('w:val') in ('0','false','off') for t in items(settings,'trackRevisions')),'Protected document or track changes')
        found,bib=scan()
        check(len(found)==info['native_citations'] and len(bib)==info['bibliography_fields'],'Fields outside main text')
        block=bibregion(bib)
        if op=='validate':return verify()
        out=local(a['output_path'],'.docx')
        check(not out.exists() and out!=src,'Output must be a new file')
        if block:
            check(all(not txt(p).strip() or re.match(r'^\s*\[\d+\]',txt(p)) for p in block),'Non-numeric bibliography or extra content')
        spans=[x[0] for x in found];groups=[x[1] for x in found]
        op=op.removesuffix('_group')
        newids=a.get('record_ids',[a.get('record_id')])
        if op=='insert':
            marker=a['marker']
            matches=[x for x in items(doc,'t') if marker in val(x)]
            check(len(matches)==1 and txt(doc).count(marker)==1,'Expected a unique marker in one text run')
            x=matches[0];r=x.parentNode
            check(r.tagName=='w:r' and r.parentNode.tagName=='w:p' and r.parentNode not in block and len(items(r,'t'))==1 and all(t.tagName in ('w:rPr','w:t') for t in els(r)),'Marker in complex structure')
            depth=0
            for t in items(doc,'r'):
                if t==r:break
                for f in items(t,'fldChar'):depth+={'begin':1,'end':-1}.get(f.getAttribute('w:fldCharType'),0)
            check(depth==0,'Marker inside field')
            def fragment(s):
                if not s:return []
                z=r.cloneNode(True);u=items(z,'t')[0];u.setAttribute('xml:space','preserve');u.firstChild.data=s
                return [z]
            pre,post=val(x).split(marker)
            slot=run('t','EN_GROUP_SLOT')
            change([r],fragment(pre)+[slot]+fragment(post))
            before=set()
            for node in items(doc,'r'):
                if node is slot:break
                before.add(node)
            idx=sum(row[0][0] in before for row in found)
            spans.insert(idx,[slot]);groups.insert(idx,newids)
        if op in ('replace','delete'):
            i=a['citation_index']-1
            expected=a.get('expected_record_ids',[a.get('expected_record_id')])
            check(0<=i<len(found) and groups[i]==expected,'Citation group or index mismatch')
            if op=='delete':
                change(spans.pop(i),[])
                groups.pop(i)
            else:groups[i]=newids
        check('word/settings.xml' in names,'WPS settings required')
        if groups:
            db.rollback()
            prepare(local(a['library_path'],'.enl'))
            db.execute('BEGIN')
        fields,paras,corrected=native(groups,settings,out)
        if block:
            # Carry over paragraph layout and the existing bibliography typeface.
            for j, para in enumerate(paras):
                donor=block[min(j,len(block)-1)]
                old=next((el for el in els(donor) if el.tagName=='w:pPr'),None)
                if old is None:continue
                for prop in [el for el in els(para) if el.tagName=='w:pPr']:para.removeChild(prop)
                para.insertBefore(old.cloneNode(True),para.firstChild)
                for r in items(para,'r'):
                    if not items(r,'t'):continue
                    rp=next(iter(items(r,'rPr')),None)
                    if rp is None:
                        rp=el('rPr')
                        r.insertBefore(rp,r.firstChild)
                    for tag in ('rFonts','sz','szCs'):
                        donor_value=next(iter(items(old,tag)),None)
                        if donor_value is not None:
                            for prev in items(rp,tag):rp.removeChild(prev)
                            rp.appendChild(donor_value.cloneNode(True))
        for old,newfield in zip(spans,fields):change(old,newfield)
        if block:change(block,paras)
        else:
            body=items(doc,'body')[0]
            last=els(body)[-1]
            for p in paras:body.insertBefore(p,last if last.tagName=='w:sectPr' else None)
        settings_xml=settings.toxml(encoding='UTF-8')
        new=doc.toxml(encoding='UTF-8')
        doc=minidom.parseString(new)
        result=verify()
        check(result['valid'],str(result['issues']))
        buf=io.BytesIO()
        with zipfile.ZipFile(buf,'w') as dest:
            for k in z.infolist():
                data=new if k.filename=='word/document.xml' else settings_xml if k.filename=='word/settings.xml' else z.read(k)
                dest.writestr(k,data)
        with out.open('xb') as f:f.write(buf.getbuffer())
        result.update(output_path=str(out),format='GBT7714 中文',native_refresh=bool(groups),language_corrected=sorted(x["number"] for x in corrected if x["kind"]=="language"),bibliography_corrected=[{"number":x["number"],"kind":x["kind"]} for x in reversed(corrected) if x["kind"]!="language"])
        return result
if __name__=='__main__':
    try:print(json.dumps(process(json.load(sys.stdin),sys.argv[1]),ensure_ascii=False))
    except Exception as exc:sys.exit(str(exc) or type(exc).__name__)
