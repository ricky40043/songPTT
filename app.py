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
TEMPLATE_LIME_PATH = os.path.join(os.path.dirname(__file__), 'template-lime.pptx')

# In-memory storage for user uploaded custom templates
user_templates = {}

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
    if len(file_bytes) < 100:
        raise ValueError(f'檔案 "{filename}" 內容過短或損毀 (大小: {len(file_bytes)} bytes)')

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


# ─────────────────────────── Error Analysis ──────────────────────────

class ParseError(ValueError):
    """Custom parse error with line number and context information."""
    def __init__(self, message, line_no=None, line_content=None, suggestion=None):
        self.line_no = line_no
        self.line_content = line_content
        self.suggestion = suggestion
        full_msg = message
        if line_no is not None:
            full_msg = f"第 {line_no} 行: {message}"
        if line_content:
            full_msg += f"\n   內容: {repr(line_content[:80])}"
        if suggestion:
            full_msg += f"\n 💡 {suggestion}"
        super().__init__(full_msg)


def _format_lines_preview(lines, start, end, context=3):
    """Generate a preview of lines around the error location."""
    result = []
    result.append("\n📄 文件預覽（錯誤附近）：")
    result.append("─" * 60)
    for i in range(max(0, start - context), min(len(lines), end + context)):
        marker = ">>> " if start <= i < end else "    "
        line_text = lines[i] if lines[i].strip() else "(空白行)"
        result.append(f"{marker}{i+1:3d}: {line_text[:55]}")
    result.append("─" * 60)
    return "\n".join(result)


def _analyze_no_songs_found(lines):
    """Analyze why no songs were found and provide helpful suggestions."""
    if not lines:
        return "文件似乎是空的，沒有找到任何內容。"

    non_empty_lines = [i for i, l in enumerate(lines) if l.strip()]
    if not non_empty_lines:
        return "文件只包含空白行，沒有實際內容。"

    # Check for common mistakes
    has_parentheses = any(re.search(r'[（(]', l) for l in lines[:50])
    has_colon_labels = any(re.match(r'^[A-Za-zＡ-Ｚａ-ｚ]\s*[:：]', l) for l in lines[:50])
    has_brackets = any(re.search(r'\[[A-Za-z]\]', l) for l in lines[:50])

    analysis = []
    analysis.append(f"已讀取 {len(lines)} 行，其中 {len(non_empty_lines)} 行有內容。")
    analysis.append("但無法識別為歌曲格式。\n")

    if has_brackets:
        analysis.append("⚠️ 發現方括號 [A] [B]，請改為圓括號 (A) (B)")
    elif has_parentheses:
        analysis.append("⚠️ 發現括號，但格式可能不正確。請確認使用 (A)、(B) 格式")
    elif has_colon_labels:
        analysis.append("⚠️ 發現 A: B: 標籤，但目前只支援 (A)、(B) 格式")
    else:
        analysis.append("⚠️ 找不到任何段落標記。歌曲需要有 (A)、(B) 等段落標記")

    return "\n".join(analysis)


CORRECT_FORMAT_EXAMPLE = """
✅ 正確格式範例：

我的歌名
(A)
這是主歌第一段
主歌第二行
(B)
這是副歌第一段
副歌第二行
==============================
A*2 + B*4 + 間奏

格式說明：
1. 段落標記：(A)、(B)、(C)... 使用半形或全形括號都可以
2. 歌詞：每行一句，用 | 符號可在同一張投影片換行
3. 分隔線：五個以上 = 或 - 符號分隔歌曲
4. 順序公式：在最後一行寫入順序，如 A*2 + B*4 + 間奏
"""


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
            log.info(' song[%d]: title=%r sections=%s order=%r',
                     i, song['title'], list(song['sections'].keys()), song['order_line'])
            songs.append(song)

    # If no songs found, provide detailed error analysis
    if not songs and any(l.strip() for l in lines):
        error_msg = _analyze_no_songs_found(lines)
        raise ParseError(
            "找不到任何歌曲段落",
            suggestion=error_msg + CORRECT_FORMAT_EXAMPLE
        )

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

        # ── Blank slide: N個八拍, N*8, 間奏, 前奏 ──
        if re.search(r'([一二三四五六七八]|\d+)\s*(個八拍|[*×xX＊]\s*8)', part, re.IGNORECASE) or re.match(r'^(間奏|前奏)', part):
            m_blank = re.search(r'([一二三四五六七八]|\d+)\s*(個八拍|[*×xX＊]\s*8)', part, re.IGNORECASE)
            if m_blank:
                raw = m_blank.group(1)
                n = CN_NUM.get(raw, int(raw) if raw.isdigit() else 1)
                n_blanks = 1
            else:
                n_blanks = 1
            log.debug('      → %d blank slide(s) (ignoring extra text)', n_blanks)
            for _ in range(n_blanks):
                slides.append({'lines': [], 'blank': True, 'label': '', 'repeat_in_song': 1})
            continue

        # ── Section ref: A*2, A×2, A x 2, A X2, A＊２（全形都支援）──
        # 先把全形字元 normalize，但保留括號等
        part_n = part.translate(str.maketrans('ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ０１２３４５６７８９＊Ｘｘ（）',
                                               'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789*Xx()'))
        m_sec = re.match(r'^([A-Z]+)\s*[*×xX＊]\s*(\d+)(.*)$', part_n, re.IGNORECASE)
        if m_sec:
            label = m_sec.group(1).upper()
            count = int(m_sec.group(2))
            extra_text = m_sec.group(3).strip()
            _append_section(slides, sections, label, count, extra_text)
            continue

        # ── Plain section ref: A, AB ──
        m_plain = re.match(r'^([A-Z]+)(.*)$', part_n, re.IGNORECASE)
        if m_plain:
            label = m_plain.group(1).upper()
            extra_text = m_plain.group(2).strip()
            _append_section(slides, sections, label, 1, extra_text)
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


def _append_section(slides, sections, label, count, extra_text=""):
    if label not in sections:
        log.warning('      section (%s) not found — skipped', label)
        return
    lyrics = sections[label]
    slide_groups = [list(g) for g in _split_to_slides(lyrics)]
    if not slide_groups:
        return

    if extra_text and GENDER_RE.match(extra_text.strip()):
        for g in slide_groups:
            g.append(extra_text)

    log.debug('      → (%s) ×%d = %d slides each', label, count, len(slide_groups))
    for c in range(count):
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

GENDER_RE = re.compile(r'^[（\(]?(男生|女生|男|女)[）\)]?\s*[：:﹕]?\s*(.*)', re.UNICODE)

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


def build_pptx(slides, template_path=None):
    """Build PPTX from slides using specified template."""
    if template_path is None:
        template_path = TEMPLATE_PATH

    with open(template_path, 'rb') as f:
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

HTML = '''<!DOCTYPE html>
<html lang="zh-TW">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>歌詞 PPT 產生器</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft JhengHei",sans-serif;
     background:#0e0f14;color:#ddd;height:100vh;margin:0;overflow:hidden;display:flex;flex-direction:column}

/* ── Step indicator ── */
.steps{display:flex;align-items:center;justify-content:center;gap:0;padding:14px 0;
       background:#13141c;border-bottom:1px solid #1e1f2e;flex-shrink:0}
.step{display:flex;align-items:center;gap:8px;padding:6px 18px;border-radius:20px;
      font-size:.8rem;color:#555;transition:all .2s}
.step.active{background:#2a1f50;color:#b8a0ff}
.step.done{color:#69db7c}
.step-num{width:22px;height:22px;border-radius:50%;background:#222;display:flex;
          align-items:center;justify-content:center;font-size:.7rem;font-weight:700}
.step.active .step-num{background:#7c5cbf;color:#fff}
.step.done .step-num{background:#2d6a4f;color:#fff}
.step-sep{color:#333;font-size:.8rem;margin:0 4px}

/* ── Sub-tabs ── */
.sub-tabs { display:flex; background:#13141c; border-bottom:1px solid #1e1f2e; }
.sub-tab { padding:10px 20px; cursor:pointer; color:#555; border-bottom:2px solid transparent; font-size:0.85rem; font-weight:600; }
.sub-tab.active { color:#b8a0ff; border-bottom-color:#7c5cbf; background:#1a1b26; }
.sub-stage { display:none; flex:1; flex-direction:column; overflow:hidden; }
.sub-stage.active { display:flex; }

/* ── Editable slides ── */
.ppt-inner.editable:hover { outline:3px solid #5a3fa0; cursor:text; z-index:10; }
.ppt-inner textarea.slide-edit-input {
  width:100%; height:100%; position:absolute; top:0; left:0;
  background:rgba(0,0,0,0.8); color:#FFFF00; font-size:52px; font-weight:800; text-align:center;
  border:none; outline:none; padding:54px 80px; resize:none; font-family:inherit;line-height:1.2;
}
.slide-thumb-wrap.modified .ppt-outer { border-color:#5a3fa0; box-shadow:0 0 10px rgba(90,63,160,0.5); }
.slide-delete-btn { position:absolute; top:5px; right:5px; background:#a03f3f; color:white; border:none; border-radius:50%; width:20px; height:20px; font-size:12px; cursor:pointer; z-index:2; display:none; }
.slide-thumb-wrap:hover .slide-delete-btn { display:block; }
.slide-thumb-wrap[draggable="true"] { cursor:grab; }
.slide-thumb-wrap.dragging { opacity:0.5; }

/* ── Stages ── */
.stage{flex:1;display:none;flex-direction:column;overflow:hidden}
.stage.active{display:flex}
#s1{align-items:center;justify-content:center;padding:40px 20px; flex-direction:row; gap:20px}
.upload-card{background:#1a1b26;border:1px solid #2a2b3a;border-radius:16px;
             padding:40px;width:100%;max-width:480px;flex:1}
.rules-card{background:#10111a;border:1px solid #1e1f2e;border-radius:16px;
            padding:30px;width:100%;max-width:380px;font-size:0.85rem;color:#aaa;line-height:1.6}
.rules-card h3{color:#b8a0ff;margin-bottom:12px;font-size:1.05rem}
.rules-card ul{list-style-type:disc;padding-left:20px;margin-bottom:16px}
.rules-card li{margin-bottom:6px}
.rules-card code{background:#2a2b3a;padding:2px 6px;border-radius:4px;color:#ddd}

.upload-card h2{font-size:1.3rem;color:#e0d8ff;margin-bottom:6px}
.upload-card p{font-size:.82rem;color:#555;margin-bottom:24px}
.drop-zone{border:2px dashed #2f3050;border-radius:10px;padding:36px 16px;
           text-align:center;cursor:pointer;transition:all .2s;background:#10111a}
.drop-zone:hover,.drop-zone.over{border-color:#7c5cbf;background:#191a28}
.drop-zone input{display:none}
.drop-icon{font-size:2.2rem;margin-bottom:10px}
.drop-label{font-size:.85rem;color:#555}
.drop-label span{color:#9d7dea;text-decoration:underline;cursor:pointer}
.file-chosen{margin-top:10px;font-size:.8rem;color:#9d7dea;min-height:18px}
.btn{padding:12px 20px;border:none;border-radius:8px;font-size:.9rem;
     cursor:pointer;transition:background .2s;font-weight:600}
.btn-primary{background:#5a3fa0;color:#fff;display:block;width:100%;margin-top:14px}
.btn-primary:hover{background:#7c5cbf}
.btn-primary:disabled{background:#252535;color:#444;cursor:default}
.s1-status{margin-top:12px;font-size:.82rem;text-align:center;min-height:18px}
.s1-status.err{color:#ff6b6b}

/* ══════════ Stage 2: Edit ══════════ */
#s2{flex-direction:column}
.toolbar{display:flex;align-items:center;gap:8px;padding:8px 14px;
         background:#13141c;border-bottom:1px solid #1e1f2e;flex-wrap:wrap;flex-shrink:0}
.toolbar-left{display:flex;gap:8px;flex:1;flex-wrap:wrap;align-items:center}
.toolbar-right{display:flex;gap:8px;align-items:center}
.tb-btn{padding:6px 14px;border:1px solid #2a2b3a;border-radius:6px;
        background:#1a1b26;color:#bbb;font-size:.78rem;cursor:pointer;transition:all .2s}
.tb-btn:hover{background:#2a2b3a;color:#fff}
.tb-btn:disabled{opacity:.4;cursor:default}
.tb-btn.accent{background:#5a3fa0;border-color:#5a3fa0;color:#fff}
.tb-btn.accent:hover{background:#7c5cbf}
.slide-count-badge{font-size:.75rem;color:#666;padding:4px 10px;
                   background:#1a1b26;border:1px solid #2a2b3a;border-radius:12px}

/* Two-column layout */
.edit-layout{display:flex;flex:1;overflow:hidden}

/* ── Left: Source editor ── */
.source-panel{width:420px;flex-shrink:0;overflow-y:auto;padding:16px;
              border-right:1px solid #1e1f2e;display:flex;flex-direction:column;gap:18px}
.source-panel::-webkit-scrollbar{width:4px}
.source-panel::-webkit-scrollbar-thumb{background:#2f3050;border-radius:4px}

.song-block{background:#1a1b26;border:1px solid #2a2b3a;border-radius:10px;padding:14px;
            display:flex;flex-direction:column;gap:12px}
.song-title-row{display:flex;align-items:center;gap:8px}
.song-badge{font-size:.68rem;color:#888;white-space:nowrap}
.song-title-input{flex:1;background:#0e0f14;border:1px solid #2a2b3a;border-radius:5px;
                  color:#ddd;padding:5px 8px;font-size:.82rem;font-family:inherit}
.song-title-input:focus{outline:none;border-color:#5a3fa0}

.sec-block{background:#10111a;border:1px solid #1e1f2e;border-radius:7px;padding:10px}
.sec-header{display:flex;align-items:center;gap:8px;margin-bottom:8px}
.sec-label-badge{background:#2a1f50;color:#b8a0ff;border-radius:4px;
                 padding:2px 8px;font-size:.72rem;font-weight:700}
.sec-label-input{width:46px;background:#1a1b26;border:1px solid #2a2b3a;border-radius:4px;
                 color:#b8a0ff;padding:3px 6px;font-size:.75rem;font-weight:700;text-align:center;
                 font-family:inherit}
.sec-label-input:focus{outline:none;border-color:#7c5cbf}
.sec-del-btn{margin-left:auto;padding:2px 8px;background:transparent;border:1px solid #3a1a1a;
             border-radius:4px;color:#884444;font-size:.7rem;cursor:pointer}
.sec-del-btn:hover{background:#5c1a1a;color:#ff6b6b;border-color:#5c1a1a}
.sec-lyrics-ta{width:100%;background:#0e0f14;border:1px solid #2a2b3a;border-radius:5px;
               color:#ddd;padding:7px 8px;font-size:.82rem;font-family:inherit;
               resize:vertical;min-height:60px;line-height:1.5}
.sec-lyrics-ta:focus{outline:none;border-color:#5a3fa0}

.order-block{display:flex;flex-direction:column;gap:6px}
.order-label{font-size:.72rem;color:#666}
.order-ta{width:100%;background:#0e0f14;border:1px solid #2a2b3a;border-radius:5px;
          color:#ddd;padding:7px 8px;font-size:.82rem;font-family:inherit;
          resize:vertical;min-height:40px}
.order-ta:focus{outline:none;border-color:#5a3fa0}

.add-sec-btn{padding:5px 10px;background:#1a1b26;border:1px solid #2a2b3a;
             border-radius:5px;color:#888;cursor:pointer;font-size:.75rem;
             text-align:center;transition:all .2s}
.add-sec-btn:hover{border-color:#5a3fa0;color:#9d7dea}

.regen-hint{font-size:.72rem;color:#444;text-align:center;padding:4px 0}

/* ── Right: Slide preview ── */
.preview-panel{flex:1;overflow-y:auto;padding:14px;display:flex;flex-direction:column;gap:0}
.preview-panel::-webkit-scrollbar{width:4px}
.preview-panel::-webkit-scrollbar-thumb{background:#2f3050;border-radius:4px}
.preview-header{font-size:.75rem;color:#555;padding-bottom:10px;flex-shrink:0}

/* Slide thumbnail grid */
.slide-grid{display:grid;grid-template-columns:repeat(auto-fill,240px);gap:14px}

.slide-thumb-wrap{display:flex;flex-direction:column;gap:4px}
.slide-num-label{font-size:.65rem;color:#444;text-align:center;display:flex;align-items:center;justify-content:center;gap:4px;flex-wrap:wrap}
.slide-edited-label{color:#9a7fd4}
.slide-reset-btn{font-size:.6rem;padding:1px 5px;background:#3a2e5a;color:#c4b0ff;border:1px solid #5a3fa0;border-radius:3px;cursor:pointer;white-space:nowrap}
.slide-reset-btn:hover{background:#5a3fa0;color:#fff}

/* Scale-trick PPT card:
.ppt-outer = actual display container (proper 16:9 aspect ratio)
.ppt-inner = rendered at 960×540 then CSS-scaled down
→ text wraps at full PPT width, then shrinks proportionally */
.ppt-outer{width:480px;height:270px;overflow:hidden;position:relative;border-radius:5px;
border:1px solid #1a1a1a}
.ppt-inner{width:960px;height:540px;background:#000;
position:absolute;top:0;left:0;transform-origin:top left;
transform:scale(0.5);
display:flex;flex-direction:column;align-items:center;
padding:54px 80px}
.ppt-inner.blank-inner{background:#060606}
.ppt-inner .slide-text{color:#FFFF00;font-weight:800;font-size:52px;
text-align:center;line-height:1.2;width:100%}
.ppt-inner .slide-line{display:block}
.ppt-inner .slide-repeat{color:#FFFF00;font-weight:800;font-size:52px;margin-top:0px}
.ppt-inner .slide-blank-label{color:#1c1c1c;font-size:45px}

/* ══════════ Stage 4: Download ══════════ */
#s4{align-items:center;justify-content:center;padding:40px 20px}
.dl-card{background:#1a1b26;border:1px solid #2a2b3a;border-radius:16px;
         padding:40px;width:100%;max-width:440px;text-align:center}
.dl-card h2{font-size:1.2rem;color:#e0d8ff;margin-bottom:8px}
.dl-card p{font-size:.82rem;color:#666;margin-bottom:28px}
.dl-btns{display:flex;flex-direction:column;gap:12px}
.dl-btn{padding:16px;border:none;border-radius:10px;font-size:1rem;
        cursor:pointer;transition:background .2s;font-weight:700}
.dl-pptx{background:#5a3fa0;color:#fff}
.dl-pptx:hover{background:#7c5cbf}
.dl-docx{background:#1e3a2e;color:#69db7c;border:1px solid #2d6a4f}
.dl-docx:hover{background:#2d6a4f;color:#fff}
.dl-back{background:transparent;color:#555;border:1px solid #2a2b3a;
         font-size:.82rem;padding:10px}
.dl-back:hover{color:#bbb;border-color:#555}
.dl-status{margin-top:14px;font-size:.82rem;min-height:18px}
.dl-status.ok{color:#69db7c}
.dl-status.err{color:#ff6b6b}

/* Spinner */
.spin{display:inline-block;width:12px;height:12px;border:2px solid #444;
      border-top-color:#9d7dea;border-radius:50%;animation:sp .7s linear infinite;
      vertical-align:middle;margin-right:4px}
@keyframes sp{to{transform:rotate(360deg)}}
</style>
</head>
<body>

<!-- Step indicator -->
<nav class="steps">
  <div class="step active" id="st1" onclick="goStage(1)" style="cursor:pointer"><div class="step-num">1</div><span>上傳</span></div>
  <span class="step-sep">›</span>
  <div class="step" id="st2" onclick="goStage(2)" style="cursor:pointer"><div class="step-num">2</div><span>段落編輯</span></div>
  <span class="step-sep">›</span>
  <div class="step" id="st3" onclick="goStage(3)" style="cursor:pointer"><div class="step-num">3</div><span>順序 &amp; 預覽</span></div>
  <span class="step-sep">›</span>
  <div class="step" id="st4" onclick="goStage(4)" style="cursor:pointer"><div class="step-num">4</div><span>下載</span></div>
</nav>

<!-- ══ Stage 1: Upload ══ -->
<div class="stage active" id="s1">
  <div class="upload-card">
    <h2>歌詞 PPT 產生器</h2>
    <p>上傳含 (A)(B)… 段落與順序公式的 DOC / DOCX</p>
<div class="drop-zone" id="dropZone">
<input type="file" id="fileInput" accept=".doc,.docx">
<div class="drop-icon" style="font-size:2rem;margin-bottom:8px">📄</div>
<div class="drop-label">拖曳檔案，或<span>點此選擇</span></div>
<div class="file-chosen" id="fileChosen"></div>
</div>
    <button class="btn btn-primary" id="parseBtn" disabled>解析 →</button>
    <div class="s1-status" id="s1Status"></div>
  </div>

  <div class="rules-card">
    <h3>💡 使用規則與技巧</h3>
    <ul>
      <li><strong>歌詞換行：</strong>請在歌詞中加入 <code>|</code> 符號，例如 <code>第一句歌詞|第二句換行</code>，系統會自動拆分成兩行。</li>
      <li><strong>段落標籤：</strong>文件中的段落請以 <code>(A)</code>、<code>(B)</code> 或 <code>A:</code>、<code>B:</code> 等方式標記，系統會自動抓取。</li>
      <li><strong>重複次數：</strong>在順序公式中輸入 <code>A*2</code> 或 <code>A x 2</code>，表示該段落重複兩次。</li>
      <li><strong>自動保留附註：</strong>您在順序公式中加入的附註，例如 <code>A*2 (女生)</code>，會自動顯示在該投影片的最下方，且自動轉為白色文字。</li>
      <li><strong>空白間奏：</strong>順序公式中寫入 <code>前奏</code>、<code>間奏</code> 或 <code>四個八拍</code>、<code>6*8</code>、<code>6X8</code> (無論數字多少)，都代表產生一張全黑的空白投影片。若帶有後綴如 <code>(15s)</code> 則系統會自動忽略不顯示該附註。</li>
    </ul>
  </div>
</div>

<!-- ══ Stage 2: 段落編輯 ══ -->
<div class="stage" id="s2">
  <div class="toolbar">
    <div class="toolbar-left">
      <button class="tb-btn" onclick="goStage(1)">← 重新上傳</button>
    </div>
    <div class="toolbar-right">
      <button class="tb-btn" style="background:#2d6a4f;border-color:#2d6a4f;color:#fff" onclick="goStage(3)">下一步：順序 &amp; 預覽 →</button>
    </div>
  </div>
  <div class="edit-layout">
    <div class="source-panel" id="sourcePanel2a"></div>
    <div class="preview-panel" id="previewPanel2a">
      <div class="preview-header" id="previewHeader2a">段落即時預覽</div>
      <div class="slide-grid" id="slideGrid2a"></div>
    </div>
  </div>
</div>

<!-- ══ Stage 3: 順序 & 全部預覽 ══ -->
<div class="stage" id="s3">
  <div class="toolbar">
    <div class="toolbar-left">
      <button class="tb-btn" onclick="goStage(2)">← 返回段落</button>
      <button class="tb-btn accent" id="regenBtn" onclick="regenerate()">↺ 重新產生</button>
      <span class="regen-hint" id="regenHint">根據順序重新展開 (拖曳縮圖排序，點擊可直接修改文字)</span>
    </div>
    <div class="toolbar-right">
      <span class="slide-count-badge" id="slideCountBadge">0 張</span>
      <button class="tb-btn" style="background:#2d6a4f;border-color:#2d6a4f;color:#fff" onclick="goStage(4)">下一步：下載 →</button>
    </div>
  </div>
  <div class="edit-layout">
    <div class="source-panel" id="sourcePanel2b"></div>
    <div class="preview-panel" id="previewPanel2b">
      <div class="preview-header" id="previewHeader2b">投影片預覽</div>
      <div class="slide-grid" id="slideGrid2b"></div>
    </div>
  </div>
</div>

<!-- ══ Stage 4: Download ══ -->
<div class="stage" id="s4">
<div class="dl-card">
<h2>準備下載</h2>
<p id="dlInfo">共 0 張投影片</p>

<!-- Template Selection -->
<div style="background:#1a1b26;border:1px solid #2a2b3a;border-radius:10px;padding:16px;margin-bottom:20px;text-align:left;">
  <div style="font-size:.9rem;color:#b8a0ff;margin-bottom:12px;font-weight:600;">選擇輸出模板</div>
  <div style="display:flex;flex-direction:column;gap:10px;">
    <label style="display:flex;align-items:center;gap:8px;cursor:pointer;padding:8px;border-radius:6px;transition:background .2s;" onmouseover="this.style.background='#252636'" onmouseout="this.style.background='transparent'">
      <input type="radio" name="template" value="default" checked style="accent-color:#7c5cbf;">
      <span style="color:#ddd;font-size:.85rem;">預設模板（黑底黃字）</span>
    </label>
    <label style="display:flex;align-items:center;gap:8px;cursor:pointer;padding:8px;border-radius:6px;transition:background .2s;" onmouseover="this.style.background='#252636'" onmouseout="this.style.background='transparent'">
      <input type="radio" name="template" value="lime" style="accent-color:#7c5cbf;">
      <span style="color:#ddd;font-size:.85rem;">萊姆綠背景</span>
    </label>
    <label style="display:flex;align-items:center;gap:8px;cursor:pointer;padding:8px;border-radius:6px;transition:background .2s;" onmouseover="this.style.background='#252636'" onmouseout="this.style.background='transparent'">
      <input type="radio" name="template" value="custom" id="customTemplateRadio" style="accent-color:#7c5cbf;">
      <span style="color:#ddd;font-size:.85rem;">自定義模板</span>
      <input type="file" id="customTemplateInput" accept=".pptx" style="display:none" onchange="handleCustomTemplate(event)">
      <span id="customTemplateName" style="color:#69db7c;font-size:.8rem;margin-left:auto;display:none;"></span>
    </label>
  </div>
</div>

<div class="dl-btns">
<button class="dl-btn dl-pptx" onclick="downloadPptx()">下載 PPTX</button>
<button class="dl-btn dl-docx" onclick="downloadDocx()">下載修改後 DOCX</button>
<button class="dl-btn dl-back" onclick="goStage(3)">← 返回修改</button>
</div>
<div class="dl-status" id="dlStatus"></div>
</div>
</div>

<script>
// ═══════════════════════════════════════════════
//  State
// ═══════════════════════════════════════════════
let songs  = [];   // source: [{title, sections_list:[{label,lines}], order_line}]
let slides = [];   // computed: [{lines, blank, merged_repeat, ...}]
let originalFiles = [];

// ═══════════════════════════════════════════════
//  Util
// ═══════════════════════════════════════════════
function esc(s) {
  return String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

// ═══════════════════════════════════════════════
//  Stage navigation
// ═══════════════════════════════════════════════
function goStage(n) {
  // Save current DOM state globally if leaving stage 2/3
  collectSongsFromDOM();

  ['s1','s2','s3','s4'].forEach((id, idx) => {
    document.getElementById(id).classList.toggle('active', (idx+1) === n);
  });
  
  [1,2,3,4].forEach((num) => {
    const st = document.getElementById('st'+num);
    if(st) {
      st.classList.toggle('active', num === n);
      st.classList.toggle('done', num < n);
    }
  });

  if (n === 2) {
    renderSourcePanel2a();
    if(songs.length > 0 && songs[0].sections_list.length > 0) {
      setTimeout(() => {
        const firstTa = document.querySelector('.sec-lyrics-ta');
        if(firstTa) firstTa.focus();
        else renderSectionPreview(0, 0);
      }, 50);
    } else {
      document.getElementById('slideGrid2a').innerHTML = '';
      document.getElementById('previewHeader2a').textContent = '點擊左側段落開始預覽';
    }
  } else if (n === 3) {
    renderSourcePanel2b();
    renderFullPreview();
  } else if (n === 4) {
    document.getElementById('dlInfo').textContent = `共 ${slides.length} 張投影片`;
    document.getElementById('dlStatus').textContent = '';
  }
}

// ═══════════════════════════════════════════════
//  Stage 1: Upload
// ═══════════════════════════════════════════════
const dropZone = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');
const fileChosen = document.getElementById('fileChosen');
const parseBtn = document.getElementById('parseBtn');
const s1Status = document.getElementById('s1Status');

fileInput.addEventListener('change', e => {
  if (e.target.files.length > 0) setFiles(e.target.files);
});

dropZone.addEventListener('click', () => fileInput.click());
dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('over'); });
dropZone.addEventListener('dragleave', () => { dropZone.classList.remove('over'); });
dropZone.addEventListener('drop', e => {
  e.preventDefault();
  dropZone.classList.remove('over');
  if (e.dataTransfer.files.length > 0) setFiles(e.dataTransfer.files);
});

parseBtn.addEventListener('click', async () => {
  if (originalFiles.length === 0) return;
  parseBtn.disabled = true;
  s1Status.className = 's1-status';
  s1Status.innerHTML = '<span class="spin"></span>解析中…';
  try {
    const fd = new FormData();
    let res;
    if (originalFiles.length === 1) {
      fd.append('file', originalFiles[0]);
      res = await fetch('/parse', { method:'POST', body:fd });
    } else {
      for (let f of originalFiles) fd.append('files', f);
      res = await fetch('/parse-multiple', { method:'POST', body:fd });
    }
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || '解析失敗');
    songs = data.songs;
    slides = data.slides;
    goStage(2);
    s1Status.textContent = '';
  } catch(e) {
    s1Status.className = 's1-status err';
    s1Status.textContent = '錯誤：' + e.message;
  } finally {
    parseBtn.disabled = false;
  }
});

function setFiles(fileList) {
  const validFiles = [];
  const names = [];
  for (let f of fileList) {
    if (f.name.match(/\.(doc|docx)$/i)) {
      validFiles.push(f);
      names.push(f.name);
    }
  }
  if (validFiles.length === 0) {
    s1Status.className = 's1-status err';
    s1Status.textContent = '請選有效的 .doc 或 .docx 檔案';
    return;
  }
  if (validFiles.length > 3) {
    s1Status.className = 's1-status err';
    s1Status.textContent = '最多只能上傳 3 個檔案';
    return;
  }
  originalFiles = validFiles;
  fileChosen.textContent = names.join(', ');
  parseBtn.disabled = false;
  s1Status.textContent = '';
}

// ═══════════════════════════════════════════════
//  Stage 2: Reset single edited slide
// ═══════════════════════════════════════════════
async function resetSlide(slideIdx) {
  collectSongsFromDOM();
  const s = slides[slideIdx];
  const si = s.song_idx;
  const ssi = s.song_slide_idx;
  try {
    const res = await fetch('/regenerate', {
      method: 'POST',
      headers: {'Content-Type':'application/json'},
      body: JSON.stringify({songs})
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || '錯誤');
    const newSlidesForSong = data.slides.filter(ns => ns.song_idx === si);
    const newSlide = newSlidesForSong[ssi] !== undefined
      ? newSlidesForSong[ssi]
      : newSlidesForSong[newSlidesForSong.length - 1];
    if (newSlide) {
      slides[slideIdx] = newSlide;
      renderFullPreview();
    }
  } catch(e) {
    alert('錯誤：' + e.message);
  }
}

// ═══════════════════════════════════════════════
//  Stage 2: Regenerate
// ═══════════════════════════════════════════════
async function regenerate() {
  const hasEdited = slides.some(s => s.edited);
  if (hasEdited) {
    if(!confirm('重新產生會覆蓋您在投影片上的直接修改（段落內容則不會流失），確定嗎？')) return;
  }
  const btn = document.getElementById('regenBtn');
  btn.disabled = true;
  btn.innerHTML = '<span class="spin"></span>產生中…';
  try {
    collectSongsFromDOM();
    const res = await fetch('/regenerate', {
      method: 'POST',
      headers: {'Content-Type':'application/json'},
      body: JSON.stringify({songs})
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || '錯誤');
    slides = data.slides;
    renderFullPreview();
    document.getElementById('regenHint').textContent =
      `已重新展開 ${slides.length} 張投影片`;
  } catch(e) {
    alert('錯誤：' + e.message);
  } finally {
    btn.disabled = false;
    btn.textContent = '↺ 重新產生';
  }
}

// ═══════════════════════════════════════════════
//  Source panel render
// ═══════════════════════════════════════════════
function renderSourcePanel2a() {
  const panel = document.getElementById('sourcePanel2a');
  panel.innerHTML = '';

  // Group songs by source filename
  let lastSourceFile = null;

  songs.forEach((song, si) => {
    const block = document.createElement('div');
    block.className = 'song-block';
    block.dataset.si = si;

    // Show source filename if different from previous
    if (song.source_filename && song.source_filename !== lastSourceFile) {
      const fileHeader = document.createElement('div');
      fileHeader.style.cssText = 'font-size:0.75rem;color:#888;margin-bottom:8px;padding:4px 8px;background:#13141c;border-radius:4px;border-left:3px solid #7c5cbf;';
      fileHeader.textContent = '📁 ' + song.source_filename;
      block.appendChild(fileHeader);
      lastSourceFile = song.source_filename;
    }

    const titleRow = document.createElement('div');
    titleRow.className = 'song-title-row';
    titleRow.innerHTML = `
      <span class="song-badge">第${si+1}首</span>
      <input class="song-title-input" type="text" placeholder="歌名（可選）"
      value="${esc(song.title)}" data-si="${si}" data-field="title">`;
    block.appendChild(titleRow);

    const secsWrap = document.createElement('div');
    secsWrap.className = 'secs-wrap';
    secsWrap.style.cssText = 'display:flex;flex-direction:column;gap:8px';
    secsWrap.dataset.si = si;

    song.sections_list.forEach((sec, seci) => {
      secsWrap.appendChild(buildSecBlock(si, seci, sec));
    });
    block.appendChild(secsWrap);

    const addBtn = document.createElement('button');
    addBtn.className = 'add-sec-btn';
    addBtn.textContent = '＋ 加段落';
    addBtn.onclick = () => addSection(si);
    block.appendChild(addBtn);

    panel.appendChild(block);
  });
}

function buildSecBlock(si, seci, sec) {
  const div = document.createElement('div');
  div.className = 'sec-block';
  div.dataset.si = si;
  div.dataset.seci = seci;

  const header = document.createElement('div');
  header.className = 'sec-header';
  header.innerHTML = `
      <input class="sec-label-input" type="text" maxlength="4"
             value="${esc(sec.label)}" placeholder="A"
             data-si="${si}" data-seci="${seci}" data-field="label">
      <span style="font-size:.7rem;color:#444">段落</span>
      <button class="sec-del-btn" onclick="deleteSection(${si},${seci})">刪除</button>
  `;
  const ta = document.createElement('textarea');
  ta.className = 'sec-lyrics-ta';
  ta.rows = Math.max(3,sec.lines.length+1);
  ta.dataset.si = si;
  ta.dataset.seci = seci;
  ta.dataset.field = 'lines';
  ta.placeholder = '每行一句歌詞';
  ta.value = sec.lines.join('\\n');
  
  ta.addEventListener('focus', () => renderSectionPreview(si, seci));
  ta.addEventListener('input', () => {
    sec.lines = ta.value.split('\\n').map(l=>l.trim()).filter(l=>l);
    renderSectionPreview(si, seci);
  });

  div.appendChild(header);
  div.appendChild(ta);
  return div;
}

function addSection(si) {
  songs[si].sections_list.push({label:'?', lines:[]});
  renderSourcePanel2a();
}

function deleteSection(si, seci) {
  songs[si].sections_list.splice(seci, 1);
  renderSourcePanel2a();
}

function renderSourcePanel2b() {
  const panel = document.getElementById('sourcePanel2b');
  panel.innerHTML = '';
  songs.forEach((song, si) => {
    const block = document.createElement('div');
    block.className = 'song-block';
    
    const titleRow = document.createElement('div');
    titleRow.className = 'song-title-row';
    titleRow.innerHTML = `<span class="song-badge">第${si+1}首：${esc(song.title)}</span>`;
    block.appendChild(titleRow);

    const lyricsBlock = document.createElement('div');
    let html = '';
    song.sections_list.forEach(sec => {
      const inlineText = sec.lines.join(' / ');
      html += `<div style="margin-bottom:6px; font-size:0.85rem; color:#ccc; line-height:1.4;">
                 <strong style="color:#a896ff; display:inline-block; width:30px;">(${esc(sec.label)})</strong>
                 ${esc(inlineText)}
               </div>`;
    });
    lyricsBlock.innerHTML = html;
    lyricsBlock.style.cssText = 'background:#13141f; padding:12px; border-radius:6px; margin-bottom:12px; border:1px solid #2a2b3a;';
    block.appendChild(lyricsBlock);

    const orderBlock = document.createElement('div');
    orderBlock.className = 'order-block';
    orderBlock.innerHTML = `
      <div class="order-label">順序公式（例：A*2 + B*4）</div>
      <textarea class="order-ta" data-si="${si}" data-field="order_line"
                rows="4" style="overflow-y:hidden;resize:none;"
                oninput="this.style.height = ''; this.style.height = this.scrollHeight + 'px'">${esc(song.order_line)}</textarea>`;
    block.appendChild(orderBlock);

    panel.appendChild(block);

    // Initial resize trigger
    setTimeout(() => {
      const ta = orderBlock.querySelector('textarea');
      if(ta) { ta.style.height = ''; ta.style.height = ta.scrollHeight + 'px'; }
    }, 0);
  });
}

function collectSongsFromDOM() {
  document.querySelectorAll('input[data-field="title"]').forEach(el => songs[+el.dataset.si].title = el.value);
  document.querySelectorAll('input[data-field="label"]').forEach(el => songs[+el.dataset.si].sections_list[+el.dataset.seci].label = el.value.toUpperCase());
  document.querySelectorAll('textarea[data-field="lines"]').forEach(el => songs[+el.dataset.si].sections_list[+el.dataset.seci].lines = el.value.split('\\n').map(l => l.trim()).filter(l => l));
  document.querySelectorAll('textarea[data-field="order_line"]').forEach(el => songs[+el.dataset.si].order_line = el.value);
}

// ═══════════════════════════════════════════════
//  Preview render (right panel)
// ═══════════════════════════════════════════════
function renderSectionPreview(si, seci) {
  const grid = document.getElementById('slideGrid2a');
  grid.innerHTML = '';
  const sec = songs[si].sections_list[seci];
  document.getElementById('previewHeader2a').textContent = `第${si+1}首 - (${sec.label}) 即時預覽`;
  
  let tempSlides = [];
  sec.lines.forEach(line => {
    const parts = line.split(/[|｜]/).map(p=>p.trim()).filter(p=>p);
    if(parts.length) tempSlides.push({lines: parts, blank: false});
  });
  if(tempSlides.length===0) tempSlides.push({lines:[], blank:true});

  tempSlides.forEach((s, i) => {
    const wrap = document.createElement('div');
    wrap.className = 'slide-thumb-wrap';
    const numLabel = document.createElement('div');
    numLabel.className = 'slide-num-label';
    numLabel.textContent = i + 1;

    const outer = document.createElement('div');
    outer.className = 'ppt-outer';
    const inner = document.createElement('div');
    inner.className = s.blank ? 'ppt-inner blank-inner' : 'ppt-inner';

if (s.blank) {
      inner.innerHTML = '<div class="slide-blank-label">空白</div>';
    } else {
      const lines = (s.lines||[]).map(l => `<div class="slide-line">${esc(l)}</div>`).join('');
      inner.innerHTML = `<div class="slide-text">${lines}</div>`;
    }
        return `<div class="slide-line">${esc(l)}</div>`;
      }).join('');
      inner.innerHTML = `<div class="slide-text">${lines}</div>`;
    }
    outer.appendChild(inner);
    wrap.appendChild(numLabel);
    wrap.appendChild(outer);
    grid.appendChild(wrap);
  });
}

let draggedIndex = -1;

function renderFullPreview() {
  document.getElementById('slideCountBadge').textContent = slides.length + ' 張';
  document.getElementById('previewHeader2b').textContent = `投影片總覽 — 共 ${slides.length} 張`;
  
  const grid = document.getElementById('slideGrid2b');
  grid.innerHTML = '';

  slides.forEach((s, i) => {
    const wrap = document.createElement('div');
    wrap.className = s.edited ? 'slide-thumb-wrap modified' : 'slide-thumb-wrap';
    wrap.draggable = true;

    wrap.addEventListener('dragstart', (e) => {
      draggedIndex = i;
      wrap.classList.add('dragging');
      setTimeout(()=> wrap.style.opacity='0.5', 0);
    });
    wrap.addEventListener('dragend', () => {
      wrap.classList.remove('dragging');
      wrap.style.opacity='1';
      draggedIndex = -1;
    });
    wrap.addEventListener('dragover', e => e.preventDefault());
    wrap.addEventListener('drop', e => {
      e.preventDefault();
      if(draggedIndex === -1 || draggedIndex === i) return;
      const item = slides.splice(draggedIndex, 1)[0];
      slides.splice(i, 0, item);
      renderFullPreview();
    });

    const numLabel = document.createElement('div');
    numLabel.className = 'slide-num-label';
    if (s.edited) {
      numLabel.innerHTML = `${i + 1} <span class="slide-edited-label">(已手動修改)</span> <button class="slide-reset-btn" onclick="event.stopPropagation();resetSlide(${i})" title="重置為段落內容">↺ 重置</button>`;
    } else {
      numLabel.textContent = i + 1;
    }

    const outer = document.createElement('div');
    outer.className = 'ppt-outer';

    const inner = document.createElement('div');
    inner.className = s.blank ? 'ppt-inner blank-inner editable' : 'ppt-inner editable';
    
    // delete button
    const delBtn = document.createElement('button');
    delBtn.className = 'slide-delete-btn';
    delBtn.textContent = '✕';
    delBtn.onclick = (e) => {
      e.stopPropagation();
      slides.splice(i, 1);
      renderFullPreview();
    };

if (s.blank) {
      inner.innerHTML = '<div class="slide-blank-label">空白</div>';
    } else {
      const lines = (s.lines||[]).map(l => `<div class="slide-line">${esc(l)}</div>`).join('');
      const repeat = s.merged_repeat || 1;
      const rpt = repeat > 1 ? `<div class="slide-repeat">(x${repeat})</div>` : '';
      inner.innerHTML = `<div class="slide-text">${lines}</div>${rpt}`;
    }

    inner.ondblclick = () => {
      const ta = document.createElement('textarea');
      ta.className = 'slide-edit-input';
      ta.value = s.blank ? '' : (s.lines||[]).join('\\n');
      inner.innerHTML = '';
      inner.appendChild(ta);
      ta.focus();
      
      const saveFn = () => {
        const val = ta.value.trim();
        if(val === '') {
          s.blank = true;
          s.lines = [];
        } else {
          s.blank = false;
          s.lines = val.split('\\n').map(l=>l.trim()).filter(l=>l);
        }
        s.edited = true;
        renderFullPreview();
      };
      ta.onblur = saveFn;
      ta.onkeydown = (e) => { if (e.key === 'Enter' && e.shiftKey === false) { e.preventDefault(); ta.blur(); } };
    };

    outer.appendChild(delBtn);
    outer.appendChild(inner);
    wrap.appendChild(numLabel);
    wrap.appendChild(outer);
    grid.appendChild(wrap);
  });
}

// ═══════════════════════════════════════════════
// Stage 3: Download
// ═══════════════════════════════════════════════

// Custom template handling
let uploadedTemplateId = null;

async function handleCustomTemplate(event) {
  const file = event.target.files[0];
  if (!file) return;

  if (!file.name.endsWith('.pptx')) {
    alert('請上傳 .pptx 格式的模板檔案');
    return;
  }

  const st = document.getElementById('dlStatus');
  st.className = 'dl-status';
  st.innerHTML = '<span class="spin"></span>上傳模板中…';

  try {
    const fd = new FormData();
    fd.append('file', file);

    const res = await fetch('/upload-template', { method:'POST', body:fd });
    const data = await res.json();

    if (!res.ok) throw new Error(data.error || '上傳失敗');

    uploadedTemplateId = data.template_id;
    document.getElementById('customTemplateName').textContent = data.filename;
    document.getElementById('customTemplateName').style.display = 'inline';
    st.className = 'dl-status ok';
    st.textContent = '✓ 模板已上傳';
  } catch(e) {
    st.className = 'dl-status err';
    st.textContent = '錯誤：' + e.message;
    document.getElementById('customTemplateRadio').checked = false;
  }
}

// Click custom radio to trigger file upload
document.getElementById('customTemplateRadio')?.addEventListener('click', () => {
  if (!uploadedTemplateId) {
    document.getElementById('customTemplateInput').click();
  }
});

function getSelectedTemplate() {
  const selected = document.querySelector('input[name="template"]:checked');
  if (!selected) return 'default';

  if (selected.value === 'custom') {
    return uploadedTemplateId ? `custom:${uploadedTemplateId}` : 'default';
  }
  return selected.value;
}

async function downloadPptx() {
  const st = document.getElementById('dlStatus');
  st.className = 'dl-status';
  st.innerHTML = '<span class="spin"></span>產生中…';
  try {
    const template = getSelectedTemplate();
    const res = await fetch('/convert-json', {
      method:'POST',
      headers:{'Content-Type':'application/json'},
      body: JSON.stringify({slides, template})
    });
    if (!res.ok) { const d=await res.json(); throw new Error(d.error); }
    const blob = await res.blob();
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = (originalFile ? originalFile.name.replace(/\\.(doc|docx)$/i,'') : 'output') + '.pptx';
    a.click();
    st.className = 'dl-status ok';
    st.textContent = '✓ PPTX 下載完成！';
  } catch(e) {
    st.className = 'dl-status err';
    st.textContent = '錯誤：' + e.message;
  }
}
}

async function downloadDocx() {
  const st = document.getElementById('dlStatus');
  st.className = 'dl-status';
  st.innerHTML = '<span class="spin"></span>產生中…';
  try {
    // Collect latest DOM state before export
    collectSongsFromDOM();
    const res = await fetch('/export-docx', {
      method:'POST',
      headers:{'Content-Type':'application/json'},
      body: JSON.stringify({songs})
    });
    if (!res.ok) { const d=await res.json(); throw new Error(d.error); }
    const blob = await res.blob();
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = (originalFile ? originalFile.name.replace(/\\.(doc|docx)$/i,'') : 'edited') + '_edited.docx';
    a.click();
    st.className = 'dl-status ok';
    st.textContent = '✓ DOCX 下載完成！';
  } catch(e) {
    st.className = 'dl-status err';
    st.textContent = '錯誤：' + e.message;
  }
}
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


def _expand_songs_fe(songs_fe):
    """Expand frontend songs format → merged slides list."""
    all_slides = []
    for song_idx, song in enumerate(songs_fe):
        sections = {s['label']: s['lines'] for s in song['sections_list']}
        expanded = expand_formula(sections, song['order_line'])
        if expanded:
            merged = merge_consecutive(expanded)
            for song_slide_idx, slide in enumerate(merged):
                slide['song_idx'] = song_idx
                slide['song_slide_idx'] = song_slide_idx
            all_slides.extend(merged)
    return all_slides


@app.route('/parse', methods=['POST'])
def parse_route():
    log.info('─── /parse ───')
    f, err, code = _receive_file()
    if err: return err, code

    try:
        file_bytes = f.read()
        lines = read_lines(file_bytes, f.filename)
        songs_raw = parse_songs(lines)
        if not songs_raw:
            raise ValueError('找不到任何歌曲段落（請確認檔案有 (A)(B) 之類的標題）')
        songs_fe = _songs_to_frontend(songs_raw)
        slides = _expand_songs_fe(songs_fe)
        log.info('parse: %d songs, %d slides', len(songs_fe), len(slides))
        return jsonify({'songs': songs_fe, 'slides': slides})
    except ParseError as e:
        log.warning('ParseError: %s', e)
        return jsonify({'error': str(e), 'error_type': 'parse_error'}), 400
    except ValueError as e:
        log.warning('ValueError: %s', e)
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        import traceback; log.error(traceback.format_exc())
        return jsonify({'error': str(e)}), 500


@app.route('/parse-multiple', methods=['POST'])
def parse_multiple_route():
    """Parse multiple DOC/DOCX files and merge results."""
    log.info('─── /parse-multiple ───')

    if 'files' not in request.files:
        return jsonify({'error': '未收到檔案'}), 400

    files = request.files.getlist('files')
    if not files or len(files) == 0:
        return jsonify({'error': '未收到檔案'}), 400

    if len(files) > 3:
        return jsonify({'error': '最多只能上傳 3 個檔案'}), 400

    all_songs = []
    all_slides = []
    song_idx_offset = 0

    for f in files:
        if not f or not f.filename:
            continue

        ext = os.path.splitext(f.filename)[1].lower()
        if ext not in ('.doc', '.docx'):
            return jsonify({'error': f'檔案 "{f.filename}" 不是 .doc 或 .docx 格式'}), 400

        try:
            file_bytes = f.read()
            lines = read_lines(file_bytes, f.filename)
            songs_raw = parse_songs(lines)

            if not songs_raw:
                log.warning('File "%s" contains no songs', f.filename)
                continue

            # Add source filename to each song
            for song in songs_raw:
                song['source_filename'] = f.filename

            songs_fe = _songs_to_frontend(songs_raw, source_filename=f.filename)

            # Adjust song_idx for merged slides
            for song in songs_fe:
                song['source_filename'] = f.filename

            slides = _expand_songs_fe_multi(songs_fe, song_idx_offset)

            all_songs.extend(songs_fe)
            all_slides.extend(slides)
            song_idx_offset += len(songs_fe)

            log.info('Parsed "%s": %d songs, %d slides', f.filename, len(songs_fe), len(slides))

        except ParseError as e:
            log.warning('ParseError in %s: %s', f.filename, e)
            return jsonify({
                'error': f'檔案 "{f.filename}" 解析失敗:\n{str(e)}',
                'error_type': 'parse_error'
            }), 400
        except Exception as e:
            log.error('Error parsing %s: %s', f.filename, e)
            return jsonify({'error': f'檔案 "{f.filename}" 處理失敗: {str(e)}'}), 500

    if not all_songs:
        return jsonify({'error': '所有檔案都未找到歌曲段落'}), 400

    log.info('Total: %d songs, %d slides from %d files', len(all_songs), len(all_slides), len(files))
    return jsonify({'songs': all_songs, 'slides': all_slides, 'file_count': len(files)})


def _songs_to_frontend(songs_raw, source_filename=None):
    """Convert parsed songs list to frontend-editable format."""
    result = []
    for song in songs_raw:
        sections_list = [{'label': k, 'lines': v}
                        for k, v in song['sections'].items()]
        item = {
            'title': song['title'],
            'sections_list': sections_list,
            'order_line': song['order_line'],
        }
        if source_filename:
            item['source_filename'] = source_filename
        result.append(item)
    return result


def _expand_songs_fe_multi(songs_fe, song_idx_offset=0):
    """Expand frontend songs format → merged slides list with offset."""
    all_slides = []
    for song_idx, song in enumerate(songs_fe):
        sections = {s['label']: s['lines'] for s in song['sections_list']}
        expanded = expand_formula(sections, song['order_line'])
        if expanded:
            merged = merge_consecutive(expanded)
            for song_slide_idx, slide in enumerate(merged):
                slide['song_idx'] = song_idx + song_idx_offset
                slide['song_slide_idx'] = song_slide_idx
                if 'source_filename' in song:
                    slide['source_filename'] = song['source_filename']
            all_slides.extend(merged)
    return all_slides


@app.route('/regenerate', methods=['POST'])
def regenerate_route():
    """Re-expand edited songs → slides."""
    log.info('─── /regenerate ───')
    try:
        songs_fe = request.json['songs']
        slides = _expand_songs_fe(songs_fe)
        log.info('regenerate: %d slides', len(slides))
        return jsonify({'slides': slides})
    except Exception as e:
        import traceback; log.error(traceback.format_exc())
        return jsonify({'error': str(e)}), 500


@app.route('/convert', methods=['POST'])
def convert_route():
    """舊版：from file upload（保留相容）"""
    log.info('─── /convert (file) ───')
    f, err, code = _receive_file()
    if err: return err, code
    try:
        slides = parse_file(f.read(), f.filename)
        pptx = build_pptx(slides)
    except ValueError as e:
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        import traceback; log.error(traceback.format_exc())
        return jsonify({'error': str(e)}), 500
    return send_file(io.BytesIO(pptx),
                     mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation',
                     as_attachment=True, download_name='output.pptx')


@app.route('/convert-json', methods=['POST'])
def convert_json_route():
    """從前端編輯後的 slides JSON 產生 PPTX，支援多模板選擇。"""
    log.info('─── /convert-json ───')
    try:
        data = request.json
        slides = data['slides']
        template_choice = data.get('template', 'default')
        log.info('slides count: %d, template: %s', len(slides), template_choice)

        # Determine template path
        template_path = TEMPLATE_PATH
        if template_choice == 'lime':
            template_path = TEMPLATE_LIME_PATH
        elif template_choice.startswith('custom:'):
            template_id = template_choice.replace('custom:', '')
            if template_id in user_templates:
                # Write to temp file
                with tempfile.NamedTemporaryFile(suffix='.pptx', delete=False) as tmp:
                    tmp.write(user_templates[template_id])
                    template_path = tmp.name
            else:
                return jsonify({'error': '自定義模板已過期，請重新上傳'}), 400

        pptx = build_pptx(slides, template_path=template_path)
        log.info('PPTX: %d bytes', len(pptx))

        # Clean up temp file if custom
        if template_choice.startswith('custom:') and template_path != TEMPLATE_PATH:
            try:
                os.unlink(template_path)
            except:
                pass

    except Exception as e:
        import traceback; log.error(traceback.format_exc())
        return jsonify({'error': str(e)}), 500
    return send_file(io.BytesIO(pptx),
                     mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation',
                     as_attachment=True, download_name='output.pptx')


@app.route('/export-docx', methods=['POST'])
def export_docx_route():
    """把編輯後的 songs 重建成原始段落格式 DOCX（可再上傳）。"""
    log.info('─── /export-docx ───')
    try:
        data = request.json
        if 'songs' in data:
            docx_bytes = _build_songs_docx(data['songs'])
        else:
            docx_bytes = _build_flat_docx(data.get('slides', []))
    except Exception as e:
        import traceback; log.error(traceback.format_exc())
        return jsonify({'error': str(e)}), 500
    return send_file(io.BytesIO(docx_bytes),
                     mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                     as_attachment=True, download_name='edited_lyrics.docx')


def _build_songs_docx(songs_fe):
    """重建原始 DOCX：(A)(B)段落標題 + 歌詞 + 順序公式。"""
    doc = Document()
    for si, song in enumerate(songs_fe):
        if si > 0:
            doc.add_paragraph('')
            doc.add_paragraph('')
        if song.get('title'):
            doc.add_paragraph(song['title'])
        for sec in song['sections_list']:
            doc.add_paragraph(f"({sec['label']})")
            for line in sec['lines']:
                if line.strip():
                    doc.add_paragraph(line)
        doc.add_paragraph('==============================')
        if song.get('order_line'):
            doc.add_paragraph(song['order_line'])
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()


def _build_flat_docx(slides):
    """每張投影片 = 一個段落，多行用 | 連接，空白頁 = 空段落。"""
    doc = Document()
    for s in slides:
        if s.get('blank'):
            doc.add_paragraph('')
        else:
            lines = s.get('lines', [])
            text = ' | '.join(lines)
            repeat = s.get('merged_repeat', 1)
            if repeat > 1:
                text += f' (x{repeat})'
            doc.add_paragraph(text)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()


@app.route('/upload-template', methods=['POST'])
def upload_template_route():
    """Upload custom PPTX template."""
    log.info('─── /upload-template ───')
    f, err, code = _receive_file()
    if err:
        return err, code

    try:
        file_bytes = f.read()
        # Validate it's a valid PPTX
        with zipfile.ZipFile(io.BytesIO(file_bytes), 'r') as z:
            names = z.namelist()
            if not any(n.startswith('ppt/slides/') for n in names):
                raise ValueError('上傳的檔案不是有效的 PPTX 格式')

        # Store template with unique ID
        template_id = str(uuid.uuid4())
        user_templates[template_id] = file_bytes

        log.info('Template uploaded: %s (%d bytes)', template_id[:8], len(file_bytes))
        return jsonify({'template_id': template_id, 'filename': f.filename})
    except Exception as e:
        log.error('Template upload failed: %s', e)
        return jsonify({'error': str(e)}), 400


if __name__ == '__main__':
    app.run(debug=True, port=5000)
