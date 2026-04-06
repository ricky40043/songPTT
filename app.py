import io
import os
import re
import zipfile
import tempfile
import subprocess
import logging
from lxml import etree
from flask import Flask, request, send_file, render_template_string, jsonify
from docx import Document

# ─────────────────────────── Logging ─────────────────────────────────
logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s [%(levelname)s] %(message)s',
    datefmt='%H:%M:%S',
)
log = logging.getLogger('song-ppt')

app = Flask(__name__)
TEMPLATE_PATH = os.path.join(os.path.dirname(__file__), 'template.pptx')

# ─────────────────────────── File reading ────────────────────────────

ZIP_MAGIC = b'PK\x03\x04'
OLE_MAGIC = b'\xd0\xcf\x11\xe0'


def detect_format(file_bytes, filename):
    if file_bytes[:4] == ZIP_MAGIC:
        try:
            with zipfile.ZipFile(io.BytesIO(file_bytes)) as z:
                names = z.namelist()
                if any(n.startswith('ppt/') for n in names):
                    return 'pptx'
                if any(n.startswith('word/') for n in names):
                    return 'docx'
        except Exception:
            pass
        return 'zip_unknown'
    if file_bytes[:4] == OLE_MAGIC:
        return 'doc'
    return 'unknown'


def read_lines(file_bytes, filename):
    """Return raw list of text lines from .doc or .docx."""
    ext = os.path.splitext(filename)[1].lower()
    real_fmt = detect_format(file_bytes, filename)
    log.info('read_lines: %s  ext=%s  real=%s  size=%d', filename, ext, real_fmt, len(file_bytes))

    if real_fmt == 'pptx':
        raise ValueError(f'"{filename}" 是 PPTX 檔，請上傳歌詞 .doc/.docx')
    if real_fmt == 'zip_unknown':
        raise ValueError(f'無法識別 "{filename}" 的格式')

    if real_fmt == 'docx' or ext == '.docx':
        doc = Document(io.BytesIO(file_bytes))
        from docx.oxml.ns import qn
        from docx.text.paragraph import Paragraph as DP
        from docx.table import Table as DT
        lines = []
        for block in doc.element.body:
            tag = block.tag.split('}')[-1]
            if tag == 'p':
                lines.append(DP(block, doc).text)
            elif tag == 'tbl':
                tbl = DT(block, doc)
                for row in tbl.rows:
                    for cell in row.cells:
                        for cp in cell.paragraphs:
                            lines.append(cp.text)
                lines.append('')
        log.debug('docx: %d lines', len(lines))
        for i, l in enumerate(lines):
            log.debug('  [%d] %r', i, l)
        return lines

    # .doc via textutil
    with tempfile.NamedTemporaryFile(suffix='.doc', delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name
    txt_path = tmp_path.replace('.doc', '.txt')
    try:
        r = subprocess.run(['textutil', '-convert', 'txt', tmp_path, '-output', txt_path],
                           capture_output=True)
        log.debug('textutil rc=%d stderr=%r', r.returncode, r.stderr.decode(errors='replace'))
        if r.returncode != 0:
            raise RuntimeError(f'textutil 失敗: {r.stderr.decode(errors="replace")}')
        with open(txt_path, 'r', encoding='utf-8', errors='replace') as f:
            raw = f.read()
        if not raw.strip():
            raise ValueError(f'textutil 讀不出內容，"{filename}" 可能已損毀或非 Word 文件')
    finally:
        for p in (tmp_path, txt_path):
            try: os.unlink(p)
            except OSError: pass

    lines = raw.splitlines()
    log.debug('doc: %d lines', len(lines))
    for i, l in enumerate(lines):
        log.debug('  [%d] %r', i, l)
    return lines


# ─────────────────────────── Section parsing ─────────────────────────

# Matches section headers like: (A), （B）, (AB), (A) 14s …（全形半形括號都支援）
SECTION_HDR = re.compile(r'^\s*[（(]([A-Za-z0-9Ａ-Ｚａ-ｚ０-９]+)[）)]\s*(.*)?$')

# Separator lines to ignore
SEPARATOR = re.compile(r'^[=\-─—*\s]+$')

# Order line: must contain + and at least one uppercase letter
ORDER_LINE = re.compile(r'[A-Z]\s*[\*×xX\+]|[A-Z]\s*$|\d+個八拍')

CN_NUM = {'一': 1, '二': 2, '三': 3, '四': 4,
          '五': 5, '六': 6, '七': 7, '八': 8}


def parse_songs(lines):
    """
    Split lines into songs, each song into {title, sections, order_line}.
    Songs are separated by multiple blank lines (≥2) or numbered titles.
    """
    # First, group lines into "song blocks" separated by 2+ blank lines
    blocks = []
    current = []
    blank_run = 0
    for line in lines:
        stripped = line.strip()
        if stripped == '':
            blank_run += 1
            if blank_run >= 2 and current:
                blocks.append(current)
                current = []
        else:
            blank_run = 0
            current.append(stripped)
    if current:
        blocks.append(current)

    log.info('parse_songs: %d blocks', len(blocks))
    songs = []
    for i, block in enumerate(blocks):
        song = parse_single_song(block)
        if song:
            log.info('  song[%d]: title=%r  sections=%s  order=%r',
                     i, song['title'], list(song['sections'].keys()), song['order_line'])
            songs.append(song)
    return songs


def parse_single_song(block_lines):
    """
    Parse one song block into {title, sections: {label: [lines]}, order_line}.
    """
    title = ''
    sections = {}
    order_line = ''
    cur_label = None
    cur_lyrics = []

    # Detect order line: last line matching ORDER_LINE pattern (or after ===)
    # Work forwards through the block
    for line in block_lines:
        if SEPARATOR.match(line):
            continue

        m = SECTION_HDR.match(line)
        if m:
            if cur_label is not None:
                sections[cur_label] = _clean_lyrics(cur_lyrics)
            # Normalize full-width letters → ASCII
            raw_label = m.group(1)
            cur_label = raw_label.translate(str.maketrans(
                'ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ０１２３４５６７８９',
                'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789'
            )).upper()
            cur_lyrics = []
            log.debug('    section: (%s)', cur_label)
            continue

        # Check if this is an order line (can span multiple lines — accumulate)
        if ORDER_LINE.search(line) and '+' in line:
            order_line = (order_line + ' ' + line).strip() if order_line else line
            log.debug('    order_line accumulated: %r', order_line[:100])
            continue

        if cur_label is not None:
            cur_lyrics.append(line)
        elif not title:
            title = line

    # Save last section
    if cur_label is not None:
        sections[cur_label] = _clean_lyrics(cur_lyrics)

    # Alias sections whose label starts with digits (e.g. "2I" → also stored as "I")
    for label in list(sections.keys()):
        m = re.match(r'^\d+([A-Za-z]+)$', label)
        if m:
            alias = m.group(1).upper()
            if alias not in sections:
                sections[alias] = sections[label]
                log.debug('    alias: %s → %s', label, alias)

    if not sections and not order_line:
        log.debug('  skipping empty block')
        return None

    return {'title': title, 'sections': sections, 'order_line': order_line}


def _clean_lyrics(lines):
    """Strip separators and empty lines from a section's lyric list."""
    cleaned = []
    for l in lines:
        # Remove trailing ===... or ---... separators from lyric lines
        l = re.sub(r'\s*[=\-─—]{3,}\s*$', '', l).strip()
        if l and not SEPARATOR.match(l):
            cleaned.append(l)
    return cleaned


# ─────────────────────────── Formula expansion ───────────────────────

def expand_formula(sections, order_line):
    """
    Tokenize order_line and expand into list of slide dicts.
    slide dict: {lines: [...], blank: bool, label: str, repeat_in_song: int}
    """
    if not order_line:
        # No formula: just output each section once in order
        slides = []
        for label, lyrics in sections.items():
            for line_group in _split_to_slides(lyrics):
                slides.append({'lines': line_group, 'blank': False,
                                'label': label, 'repeat_in_song': 1})
        return slides

    parts = re.split(r'\s*\+\s*', order_line)
    slides = []

    for part in parts:
        part = part.strip()
        if not part:
            continue

        log.debug('    token: %r', part)

        # ── Blank slide: N個八拍 ──
        m_blank = re.search(r'([一二三四五六七八]|\d+)\s*個八拍', part)
        if m_blank or re.match(r'^間奏', part):
            if m_blank:
                raw = m_blank.group(1)
                n = CN_NUM.get(raw, int(raw) if raw.isdigit() else 1)
                n_blanks = 1  # 任何 N 個八拍 → 固定 1 張空白頁
            else:
                n_blanks = 1
            log.debug('      → %d blank slide(s)', n_blanks)
            for _ in range(n_blanks):
                slides.append({'lines': [], 'blank': True, 'label': '', 'repeat_in_song': 1})
            continue

        # ── Section ref: A*2, A×2, A x 2, A X2, A＊２（全形都支援）──
        # 先把全形字元 normalize
        part_n = part.translate(str.maketrans('ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ０１２３４５６７８９＊Ｘｘ',
                                               'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789*Xx'))
        m_sec = re.match(r'^([A-Z]+)\s*[*×xX＊]\s*(\d+)', part_n, re.IGNORECASE)
        if m_sec:
            label = m_sec.group(1).upper()
            count = int(m_sec.group(2))
            _append_section(slides, sections, label, count)
            continue

        # ── Plain section ref: A, AB ──
        m_plain = re.match(r'^([A-Z]+)\s*$', part_n, re.IGNORECASE)
        if m_plain:
            label = m_plain.group(1).upper()
            _append_section(slides, sections, label, 1)
            continue

        # ── Text with repeat: "this is living now X2" ──
        m_text = re.match(r'^(.+?)\s+[xX](\d+)\s*$', part)
        if m_text:
            text = m_text.group(1).strip()
            count = int(m_text.group(2))
            log.debug('      → text repeat %d: %r', count, text)
            lines = [p.strip() for p in re.split(r'[|｜]', text) if p.strip()]
            for _ in range(count):
                slides.append({'lines': lines, 'blank': False, 'label': '?', 'repeat_in_song': 1})
            continue

        log.debug('      → skipped (unrecognized)')

    return slides


def _append_section(slides, sections, label, count):
    if label not in sections:
        log.warning('      section (%s) not found — skipped', label)
        return
    lyrics = sections[label]
    slide_groups = _split_to_slides(lyrics)
    log.debug('      → (%s) ×%d = %d slides each', label, count, len(slide_groups))
    for _ in range(count):
        for group in slide_groups:
            slides.append({'lines': group, 'blank': False,
                           'label': label, 'repeat_in_song': count})


def _split_to_slides(lyrics):
    """
    每一行歌詞 = 一張投影片。
    行內的 | 或 ｜ = 同一張裡的換行（多行文字）。
    """
    slides = []
    for line in lyrics:
        parts = [p.strip() for p in re.split(r'[|｜]', line) if p.strip()]
        if parts:
            slides.append(parts)
    return slides if slides else [[]]


# ─────────────────────────── Merge consecutive ───────────────────────

def merge_consecutive(slides):
    """Merge consecutive identical non-blank slides → add repeat count."""
    if not slides:
        return slides
    result = []
    i = 0
    while i < len(slides):
        s = slides[i]
        if s['blank']:
            result.append(s)
            i += 1
            continue
        count = 1
        while (i + count < len(slides)
               and not slides[i + count]['blank']
               and slides[i + count]['lines'] == s['lines']):
            count += 1
        merged = dict(s)
        merged['merged_repeat'] = count
        result.append(merged)
        i += count
    return result


# ─────────────────────────── Main parse entry ────────────────────────

def parse_file(file_bytes, filename):
    """
    Full pipeline: read → parse sections → expand formula → merge.
    Returns list of slide dicts.
    """
    lines = read_lines(file_bytes, filename)
    songs = parse_songs(lines)

    if not songs:
        raise ValueError('找不到任何歌曲段落（請確認檔案有 (A)(B) 之類的標題）')

    all_slides = []
    for song in songs:
        if not song['sections']:
            log.warning('Song "%s" has no sections, skipping', song['title'])
            continue
        expanded = expand_formula(song['sections'], song['order_line'])
        if not expanded:
            log.warning('Song "%s" formula expanded to 0 slides', song['title'])
            continue
        merged = merge_consecutive(expanded)
        log.info('Song "%s": %d slides after merge', song['title'], len(merged))
        all_slides.extend(merged)

    log.info('Total slides: %d', len(all_slides))
    return all_slides


# ─────────────────────────── PPTX Generation ─────────────────────────

FONT_FACE    = '源泉圓體 B'
COLOR_NORMAL = 'FFFF00'  # 黃色
COLOR_WHITE  = 'FFFFFF'

GENDER_RE = re.compile(r'^(男生|女生|男|女)\s*[：:﹕]?\s*(.*)', re.UNICODE)

SLIDE_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>
      <a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    {shapes}
  </p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>"""

TITLE_SHAPE = """\
<p:sp xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
      xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:nvSpPr>
    <p:cNvPr id="2" name="標題 1"/>
    <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
    <p:nvPr><p:ph type="title"/></p:nvPr>
  </p:nvSpPr>
  <p:spPr/>
  <p:txBody><a:bodyPr/><a:lstStyle/>
    {paragraphs}
  </p:txBody>
</p:sp>"""


def _esc(t):
    return t.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;').replace('"','&quot;')


def _run(text, white=False):
    color = COLOR_WHITE if white else COLOR_NORMAL
    return (f'<a:r xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:rPr lang="zh-TW" altLang="en-US" b="1" i="0" u="none" '
            f'strike="noStrike" baseline="0" dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{FONT_FACE}" panose="020B0800000000000000" pitchFamily="34" charset="-120"/>'
            f'<a:ea typeface="{FONT_FACE}" panose="020B0800000000000000" pitchFamily="34" charset="-120"/>'
            f'</a:rPr><a:t>{_esc(text)}</a:t></a:r>')


def _para(line):
    m = GENDER_RE.match(line)
    if m:
        runs = _run(f'（{m.group(1)}）', white=True)
        if m.group(2):
            runs += _run(m.group(2))
    else:
        runs = _run(line)
    return (f'<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:pPr marR="0" rtl="0"/>{runs}</a:p>')


def _repeat_para(suffix):
    """(x2) 單獨一個段落，黃色顯示。"""
    runs = _run(suffix, white=False)
    return (f'<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:pPr marR="0" rtl="0"/>{runs}</a:p>')


def build_slide_xml(slide):
    if slide['blank']:
        return SLIDE_XML.format(shapes='')
    lines = slide['lines']
    repeat = slide.get('merged_repeat', 1)
    paras = [_para(l) for l in lines]
    if repeat > 1:
        paras.append(_repeat_para(f'(x{repeat})'))
    return SLIDE_XML.format(shapes=TITLE_SHAPE.format(paragraphs='\n'.join(paras)))


def build_pptx(slides):
    with open(TEMPLATE_PATH, 'rb') as f:
        tmpl = f.read()

    with zipfile.ZipFile(io.BytesIO(tmpl), 'r') as src:
        all_names = src.namelist()
        old_slides = sorted(
            [n for n in all_names if re.match(r'^ppt/slides/slide\d+\.xml$', n)],
            key=lambda x: int(re.search(r'\d+', x.split('/')[-1]).group()))
        old_rels = [n for n in all_names
                    if re.match(r'^ppt/slides/_rels/slide\d+\.xml\.rels$', n)]
        slide_rels = src.read('ppt/slides/_rels/slide2.xml.rels')

        skip = (set(old_slides) | set(old_rels)
                | {'ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels',
                   '[Content_Types].xml'})

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as dst:
            for name in all_names:
                if name not in skip:
                    dst.writestr(name, src.read(name))

            for i, slide in enumerate(slides, 1):
                dst.writestr(f'ppt/slides/slide{i}.xml',
                             build_slide_xml(slide).encode('utf-8'))
                dst.writestr(f'ppt/slides/_rels/slide{i}.xml.rels', slide_rels)

            dst.writestr('ppt/presentation.xml',
                         _rewrite_prs_xml(src.read('ppt/presentation.xml').decode(), len(slides)).encode())
            dst.writestr('ppt/_rels/presentation.xml.rels',
                         _rewrite_prs_rels(src, len(slides)))
            dst.writestr('[Content_Types].xml',
                         _rewrite_ct(src.read('[Content_Types].xml').decode(), old_slides, len(slides)).encode())

    buf.seek(0)
    return buf.read()


def _rewrite_prs_xml(xml, n):
    root = etree.fromstring(xml.encode())
    ns_p = 'http://schemas.openxmlformats.org/presentationml/2006/main'
    ns_r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    lst = root.find(f'{{{ns_p}}}sldIdLst')
    if lst is None:
        lst = etree.SubElement(root, f'{{{ns_p}}}sldIdLst')
    for child in list(lst): lst.remove(child)
    for i in range(1, n+1):
        el = etree.SubElement(lst, f'{{{ns_p}}}sldId')
        el.set('id', str(256+i))
        el.set(f'{{{ns_r}}}id', f'rId{i+10}')
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True).decode()


def _rewrite_prs_rels(src, n):
    root = etree.fromstring(src.read('ppt/_rels/presentation.xml.rels'))
    ns = 'http://schemas.openxmlformats.org/package/2006/relationships'
    stype = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'
    for rel in root.findall(f'{{{ns}}}Relationship'):
        if rel.get('Type') == stype: root.remove(rel)
    for i in range(1, n+1):
        el = etree.SubElement(root, f'{{{ns}}}Relationship')
        el.set('Id', f'rId{i+10}')
        el.set('Type', stype)
        el.set('Target', f'slides/slide{i}.xml')
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def _rewrite_ct(xml, old_slides, n):
    root = etree.fromstring(xml.encode())
    ns = 'http://schemas.openxmlformats.org/package/2006/content-types'
    ct = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'
    old_parts = {f'/{s}' for s in old_slides}
    for ov in root.findall(f'{{{ns}}}Override'):
        if ov.get('PartName') in old_parts: root.remove(ov)
    for i in range(1, n+1):
        ov = etree.SubElement(root, f'{{{ns}}}Override')
        ov.set('PartName', f'/ppt/slides/slide{i}.xml')
        ov.set('ContentType', ct)
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True).decode()


# ─────────────────────────── HTML ────────────────────────────────────

HTML = r'''<!DOCTYPE html>
<html lang="zh-TW">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>歌詞 PPT 產生器</title>
<style>
* { box-sizing: border-box; margin: 0; padding: 0; }
body {
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  background: #12131a;
  color: #ddd;
  min-height: 100vh;
  padding: 32px 20px;
}
h1 { font-size: 1.5rem; color: #e0d8ff; margin-bottom: 4px; }
.sub { font-size: 0.82rem; color: #666; margin-bottom: 24px; }

.layout { display: flex; gap: 24px; align-items: flex-start; }
.left { width: 320px; flex-shrink: 0; }
.right { flex: 1; min-width: 0; }

/* Upload card */
.card {
  background: #1a1b26;
  border: 1px solid #2a2b3a;
  border-radius: 12px;
  padding: 20px;
  margin-bottom: 16px;
}
.drop-zone {
  border: 2px dashed #2f3050;
  border-radius: 8px;
  padding: 32px 16px;
  text-align: center;
  cursor: pointer;
  transition: all .2s;
  background: #14152080;
}
.drop-zone:hover, .drop-zone.over { border-color: #7c5cbf; background: #1c1d30; }
.drop-zone input { display: none; }
.drop-icon { font-size: 2rem; margin-bottom: 8px; }
.drop-label { font-size: 0.85rem; color: #666; }
.drop-label span { color: #9d7dea; text-decoration: underline; cursor: pointer; }
.file-info { margin-top: 10px; font-size: 0.8rem; color: #9d7dea; min-height: 18px; }

.btn {
  display: block; width: 100%; padding: 12px;
  background: #5a3fa0; color: #fff; border: none; border-radius: 8px;
  font-size: 0.95rem; cursor: pointer; transition: background .2s; margin-top: 10px;
}
.btn:hover { background: #7c5cbf; }
.btn:disabled { background: #2a2b3a; color: #555; cursor: default; }
.btn.dl { background: #2d6a4f; }
.btn.dl:hover { background: #40916c; }
.btn.dl:disabled { background: #2a2b3a; color: #555; }

.status { margin-top: 10px; font-size: 0.82rem; min-height: 18px; text-align: center; }
.status.err { color: #ff6b6b; }
.status.ok  { color: #69db7c; }

/* Preview */
.preview-header {
  display: flex; align-items: center; gap: 12px;
  margin-bottom: 14px;
}
.preview-header h2 { font-size: 1rem; color: #aaa; }
.badge {
  background: #2a2b3a; border-radius: 20px; padding: 2px 10px;
  font-size: 0.75rem; color: #888;
}
.slides-list {
  display: flex; flex-direction: column; gap: 6px;
  max-height: calc(100vh - 120px); overflow-y: auto;
  padding-right: 4px;
}
.slides-list::-webkit-scrollbar { width: 4px; }
.slides-list::-webkit-scrollbar-thumb { background: #2f3050; border-radius: 4px; }

.slide-card {
  background: #1a1b26;
  border: 1px solid #2a2b3a;
  border-radius: 8px;
  padding: 10px 14px;
  display: flex;
  gap: 12px;
  align-items: flex-start;
}
.slide-card.blank-card { border-color: #1f2030; background: #14151e; }
.slide-num {
  font-size: 0.7rem; color: #444; min-width: 28px;
  padding-top: 2px; text-align: right;
}
.slide-body { flex: 1; }
.slide-label {
  font-size: 0.68rem; color: #7c5cbf;
  margin-bottom: 3px;
}
.slide-lines { font-size: 0.88rem; color: #ccc; line-height: 1.5; }
.slide-lines .white-part { color: #fff; }
.slide-lines .repeat-badge {
  display: inline-block; margin-left: 6px;
  background: #2d2060; border-radius: 4px;
  padding: 0 5px; font-size: 0.7rem; color: #9d7dea;
}
.blank-text { color: #333; font-size: 0.82rem; font-style: italic; }

.empty-state {
  color: #333; font-size: 0.9rem; text-align: center;
  padding: 60px 0;
}

.spinner {
  display: inline-block; width: 12px; height: 12px;
  border: 2px solid #444; border-top-color: #9d7dea;
  border-radius: 50%; animation: spin .7s linear infinite;
  vertical-align: middle; margin-right: 5px;
}
@keyframes spin { to { transform: rotate(360deg); } }

@media (max-width: 700px) {
  .layout { flex-direction: column; }
  .left { width: 100%; }
}
</style>
</head>
<body>
<h1>🎵 歌詞 PPT 產生器</h1>
<p class="sub">上傳含有 (A)(B)… 段落標題與底部順序公式的 DOC/DOCX，預覽後下載 PPTX</p>

<div class="layout">
  <!-- Left: upload -->
  <div class="left">
    <div class="card">
      <div class="drop-zone" id="dropZone">
        <input type="file" id="fileInput" accept=".doc,.docx">
        <div class="drop-icon">📄</div>
        <div class="drop-label">拖曳 DOC / DOCX，或
          <span onclick="document.getElementById('fileInput').click()">點此選擇</span>
        </div>
        <div class="file-info" id="fileInfo"></div>
      </div>
      <button class="btn" id="parseBtn" disabled>解析歌詞順序</button>
      <div class="status" id="parseStatus"></div>
    </div>
    <div class="card">
      <button class="btn dl" id="dlBtn" disabled>下載 PPTX</button>
      <div class="status" id="dlStatus"></div>
    </div>
  </div>

  <!-- Right: preview -->
  <div class="right">
    <div class="preview-header">
      <h2>投影片預覽</h2>
      <span class="badge" id="slideCount">—</span>
    </div>
    <div class="slides-list" id="slidesList">
      <div class="empty-state">上傳並解析後，歌詞順序會顯示在這裡</div>
    </div>
  </div>
</div>

<script>
const dropZone  = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');
const fileInfo  = document.getElementById('fileInfo');
const parseBtn  = document.getElementById('parseBtn');
const parseStatus = document.getElementById('parseStatus');
const dlBtn     = document.getElementById('dlBtn');
const dlStatus  = document.getElementById('dlStatus');
const slidesList = document.getElementById('slidesList');
const slideCount = document.getElementById('slideCount');

let selectedFile = null;
let parsedSlides = null;   // cached parse result for download

// ── Drag & drop ──
dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('over'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('over'));
dropZone.addEventListener('drop', e => {
  e.preventDefault(); dropZone.classList.remove('over');
  if (e.dataTransfer.files[0]) setFile(e.dataTransfer.files[0]);
});
fileInput.addEventListener('change', e => { if (e.target.files[0]) setFile(e.target.files[0]); });

function setFile(f) {
  if (!f.name.match(/\.(doc|docx)$/i)) {
    parseStatus.className = 'status err';
    parseStatus.textContent = '請選 .doc 或 .docx 檔案';
    return;
  }
  selectedFile = f;
  parsedSlides = null;
  fileInfo.textContent = f.name;
  parseBtn.disabled = false;
  dlBtn.disabled = true;
  parseStatus.textContent = '';
  dlStatus.textContent = '';
  slidesList.innerHTML = '<div class="empty-state">按「解析」開始</div>';
  slideCount.textContent = '—';
}

// ── Parse ──
parseBtn.addEventListener('click', async () => {
  if (!selectedFile) return;
  parseBtn.disabled = true;
  dlBtn.disabled = true;
  parseStatus.className = 'status';
  parseStatus.innerHTML = '<span class="spinner"></span>解析中…';
  slidesList.innerHTML = '';

  const fd = new FormData();
  fd.append('file', selectedFile);
  try {
    const res = await fetch('/parse', { method: 'POST', body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || '伺服器錯誤');

    parsedSlides = data.slides;
    renderSlides(parsedSlides);
    parseStatus.className = 'status ok';
    parseStatus.textContent = `✓ 解析完成，共 ${parsedSlides.length} 張投影片`;
    dlBtn.disabled = false;
  } catch(e) {
    parseStatus.className = 'status err';
    parseStatus.textContent = '錯誤：' + e.message;
    slidesList.innerHTML = '<div class="empty-state">解析失敗</div>';
  } finally {
    parseBtn.disabled = false;
  }
});

// ── Render preview ──
function renderSlides(slides) {
  slideCount.textContent = slides.length + ' 張';
  if (!slides.length) {
    slidesList.innerHTML = '<div class="empty-state">沒有投影片</div>';
    return;
  }
  slidesList.innerHTML = slides.map((s, i) => {
    if (s.blank) {
      return `<div class="slide-card blank-card">
        <div class="slide-num">${i+1}</div>
        <div class="slide-body"><div class="blank-text">空白頁</div></div>
      </div>`;
    }
    const label = s.label ? `<div class="slide-label">段落 (${s.label})</div>` : '';
    const repeat = (s.merged_repeat || 1) > 1
      ? `<br><span class="repeat-badge">×${s.merged_repeat}</span>` : '';
    const lines = (s.lines || []).map(l => {
      const m = l.match(/^(（[男女生]+）)(.*)/);
      if (m) return `<span class="white-part">${esc(m[1])}</span>${esc(m[2])}`;
      return esc(l);
    }).join('<br>');
    return `<div class="slide-card">
      <div class="slide-num">${i+1}</div>
      <div class="slide-body">
        ${label}
        <div class="slide-lines">${lines}${repeat}</div>
      </div>
    </div>`;
  }).join('');
}

function esc(s) {
  return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

// ── Download ──
dlBtn.addEventListener('click', async () => {
  if (!selectedFile) return;
  dlBtn.disabled = true;
  dlStatus.className = 'status';
  dlStatus.innerHTML = '<span class="spinner"></span>產生 PPTX…';

  const fd = new FormData();
  fd.append('file', selectedFile);
  try {
    const res = await fetch('/convert', { method: 'POST', body: fd });
    if (!res.ok) { const d = await res.json(); throw new Error(d.error || '伺服器錯誤'); }
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = selectedFile.name.replace(/\.(doc|docx)$/i, '') + '.pptx';
    a.click();
    URL.revokeObjectURL(url);
    dlStatus.className = 'status ok';
    dlStatus.textContent = '✓ 下載完成！';
  } catch(e) {
    dlStatus.className = 'status err';
    dlStatus.textContent = '錯誤：' + e.message;
  } finally {
    dlBtn.disabled = false;
  }
});
</script>
</body>
</html>'''


# ─────────────────────────── Routes ──────────────────────────────────

@app.route('/')
def index():
    return render_template_string(HTML)


def _receive_file():
    if 'file' not in request.files:
        return None, jsonify({'error': '未收到檔案'}), 400
    f = request.files['file']
    ext = os.path.splitext(f.filename)[1].lower()
    if ext not in ('.doc', '.docx'):
        return None, jsonify({'error': '請上傳 .doc 或 .docx'}), 400
    return f, None, None


@app.route('/parse', methods=['POST'])
def parse_route():
    log.info('─── /parse ───')
    f, err, code = _receive_file()
    if err: return err, code

    try:
        slides = parse_file(f.read(), f.filename)
        return jsonify({'slides': slides})
    except ValueError as e:
        log.warning('ValueError: %s', e)
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        import traceback; log.error(traceback.format_exc())
        return jsonify({'error': str(e)}), 500


@app.route('/convert', methods=['POST'])
def convert_route():
    log.info('─── /convert ───')
    f, err, code = _receive_file()
    if err: return err, code

    try:
        slides = parse_file(f.read(), f.filename)
        pptx = build_pptx(slides)
        log.info('PPTX: %d bytes', len(pptx))
    except ValueError as e:
        log.warning('ValueError: %s', e)
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        import traceback; log.error(traceback.format_exc())
        return jsonify({'error': str(e)}), 500

    return send_file(
        io.BytesIO(pptx),
        mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation',
        as_attachment=True,
        download_name='output.pptx'
    )


if __name__ == '__main__':
    app.run(debug=True, port=5000)
