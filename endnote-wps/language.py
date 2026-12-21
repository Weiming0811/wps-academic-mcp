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
            fix = correction(line, rec)
            if fix:
                index, old, new = fix
                edits.append(dict(number=number, start=cursor+offsets(line[:index]),
                                  old=old, new=new, language=language(rec)))
        cursor += offsets(line) + 1
    return edits[::-1]


if __name__ == '__main__':
    folder = Path(sys.argv[1])
    job = json.loads((folder / 'input.json').read_text(encoding='utf-8'))
    text = (folder / 'display.txt').read_bytes().decode('utf-8-sig')
    edits = plan(text, job['records'])
    (folder / 'edits.json').write_text(json.dumps(edits), encoding='utf-8')
