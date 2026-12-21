"""Plan surgical WPS edits on EN.REFLIST display text, never on citation XML."""
import json
from pathlib import Path
import re
import sys

HAN = re.compile(r'[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]')
# Only the final, comma-delimited author abbreviation immediately before
# the verified title. Keep names, titles, journal names and type codes intact.
ENDING = re.compile(r'[,，]\s*(?P<term>等|et\s+al)\s*[.。]+\s*$', re.I)


def language(record):
    title = record['title'].strip()
    lang = (record.get('language') or '').strip().casefold().replace('_', '-')
    if lang in ('zh', 'chi', 'zho', 'chinese', '中文', '汉语') or lang.startswith('zh-'):
        return 'zh'
    if lang in ('en', 'eng', 'english', '英文', '英语') or lang.startswith('en-'):
        return 'en'
    if lang not in ('', 'und') or re.search(r'[\u3040-\u30ff\uac00-\ud7af\u0400-\u04ff]', title):
        return None
    if HAN.search(title):
        return 'zh'
    return 'en' if re.search('[A-Za-z]', title) else None


def correction(line, record):
    """Return just the mismatched author suffix, preserving title punctuation."""
    lang = language(record)
    if not lang:
        return None
    # The author block and the title can both contain periods.
    for title in re.finditer(re.escape(record['title'].strip()), line, re.I):
        if not re.match(r'\s*\[J(?:/OL)?\]', line[title.end():], re.I):
            continue
        term = ENDING.search(line[:title.start()])
        if not term:
            continue
        target = '等' if lang == 'zh' else 'et al'
        old = line[term.start('term'):title.start()]
        new = target + '. '
        if old != new:
            return term.start('term'), old, new
    return None



# DOI is independent of library record ID and citation order. Never infer an
# issue from volume/year alone. Crossref: https://doi.org/10.1007/s10462-025-11187-w
ISSUE = {'10.1007/s10462-025-11187-w': ('2025', '58', '174', '6')}


PAGE_RANGE = re.compile(r'([0-9]{1,10})\s*[-–]\s*([0-9]{1,10})(?:\s*[,，]\s*([0-9]{1,10}))?')


def corrections(line, record):
    """Offsets refer to the untouched line. Only change confirmed journal fields."""
    fix = correction(line, record)
    if fix:
        yield ('language', *fix)
    title = re.escape(record['title'].strip())
    anchor = re.search(title + r'\s*\[J(?:/OL)?\]\s*[.。]\s*', line, re.I)
    if not anchor:
        return
    tail = line[anchor.end():]
    journal = (record.get('secondary_title') or '').strip()
    clean = journal.replace('&amp;', '&')
    if not clean:
        return
    match = re.match(r'(?P<journal>' + re.escape(clean).replace(r'\&', r'&(?:amp;)?')
                     + r')\s*[,，]\s*(?P<year>\d{4})\s*[,，]\s*(?P<vol>\d+)'
                     + r'(?:\s*[(（][^()（）]+[)）])?\s*[:：]\s*'
                     + r'(?P<pages>[\d,，\-–\s]+?)\s*[.。]?\s*$', tail, re.I)
    if not match or match['year'] != record.get('year') or match['vol'] != record.get('volume'):
        return
    start = anchor.end()
    if '&amp;' in match['journal']:
        old = match['journal']
        yield ('journal', start, old, old.replace('&amp;', '&'))
    doi = (record.get('electronic_resource_number') or '').strip().casefold()
    known = ISSUE.get(re.sub(r'^https?://(?:dx\.)?doi.org/', '', doi))
    if (known and known[:3] == (match['year'], match['vol'], match['pages'])
            and (record.get('number') or '') in ('', known[3])
            and not re.search(r'[(（]', tail[match.end('vol'):match.start('pages')])):
        yield ('issue', start + match.start('vol'), match['vol'], match['vol']+'('+known[3]+')')
    # Trust only the complete Pages field. Never reconstruct missing digits
    # from the starting page, a reference number, or a single article ID.
    full = PAGE_RANGE.fullmatch((record.get('pages') or '').strip())
    shown = PAGE_RANGE.fullmatch(match['pages'])
    if not full or not shown or full[1] != shown[1] or int(full[2]) < int(full[1]):
        return
    if not full[2].endswith(shown[2]) or bool(full[3]) != bool(shown[3]):
        return
    if full[3] and not full[3].endswith(shown[3]):
        return
    if full.groups() == shown.groups():
        return
    target = full[1] + '-' + full[2]
    if full[3]:
        target += ('，' if language(record) == 'zh' else ', ') + full[3]
    yield ('pages', start + match.start('pages'), match['pages'], target)


def offsets(s):
    # WPS character offsets use UTF-16 code units.
    return len(s.encode('utf-16-le')) // 2


def plan(text, records):
    edits = []
    cursor = 0
    for line in text.split('\r'):
        match = re.match(r'^\s*\[(\d+)\]', line)
        if match:
            number = int(match[1])
            if not 1 <= number <= len(records):
                raise ValueError('Unexpected bibliography number')
            rec = records[number - 1]
            for kind, index, old, new in corrections(line, rec):
                edits.append(dict(number=number, kind=kind, start=cursor+offsets(line[:index]),
                                  old=old, new=new, language=language(rec)))
        cursor += offsets(line) + 1
    return sorted(edits, key=lambda e:e['start'], reverse=True)


if __name__ == '__main__':
    folder = Path(sys.argv[1])
    job = json.loads((folder / 'input.json').read_text(encoding='utf-8'))
    text = (folder / 'display.txt').read_bytes().decode('utf-8-sig')
    edits = plan(text, job['records'])
    (folder / 'edits.json').write_text(json.dumps(edits), encoding='utf-8')
