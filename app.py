import io
import os
import re
import zipfile
import tempfile
import subprocess
import logging
import uuid
from lxml import etree
from flask import Flask, request, send_file, render_template, jsonify, url_for
from docx import Document
import requests
from dotenv import load_dotenv

load_dotenv()

# ─────────────────────────── Logging ─────────────────────────────────
logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s [%(levelname)s] %(message)s',
    datefmt='%H:%M:%S',
)
log = logging.getLogger('song-ppt')

# ─────────────────────────── 使用紀錄 DB ──────────────────────────────
import time
import usage_db
DATA_DIR = os.getenv('DATA_DIR', os.path.join(os.path.dirname(__file__), 'data'))
usage_db.init_db(os.path.join(DATA_DIR, 'usage.db'))
ADMIN_TOKEN = os.getenv('ADMIN_TOKEN', '')

def client_ip():
    """取真實使用者 IP（經 cloudflare / proxy）。"""
    return (request.headers.get('CF-Connecting-IP')
            or request.headers.get('X-Forwarded-For', '').split(',')[0].strip()
            or request.remote_addr or '')

# ─────────────────────────── AI Error Analysis ──────────────────────
OPENROUTER_API_KEY = os.getenv('OPENROUTER_API_KEY', 'YOUR_API_KEY_HERE')
OPENROUTER_MODEL = os.getenv('OPENROUTER_MODEL', 'deepseek/deepseek-v4-flash')
OPENROUTER_TEMPERATURE = float(os.getenv('OPENROUTER_TEMPERATURE', '0.7'))
OPENROUTER_MAX_TOKENS = int(os.getenv('OPENROUTER_MAX_TOKENS', '1000'))

PROGRAM_RULES = """
這個程式將歌詞從 DOC/DOCX 轉換為 PowerPoint 幻燈片。
規則：
- 支援 .doc 和 .docx 檔案。
- 段落格式：(A), (B) 或 A:, B: — 標籤會被標準化為大寫 ASCII。
- 公式語法：A*2 + B*4 + 間奏 — 擴展邏輯在 expand_formula() 中。
- 特殊規則：
  - | 在歌詞中 = 同一張幻燈片中的換行。
  - N個八拍 / 間奏 / 前奏 = 空白幻燈片。
  - (男生)歌詞 / (女生)歌詞 = 前綴黃色 + 黃色歌詞。
  - 連續相同幻燈片合併，後綴 (xN)。
- PPTX 生成：複製 template.pptx，替換 ppt/slides/slide*.xml，更新 [Content_Types].xml 和 rels。
- 字體硬編碼：源泉圓體 B（黃色 #FFFF00）。
"""

def analyze_error_with_ai(error_message, file_content, rules):
    """Use OpenRouter AI to analyze file parsing errors."""
    if not OPENROUTER_API_KEY or OPENROUTER_API_KEY == 'YOUR_API_KEY_HERE':
        return None  # No API key configured, skip AI analysis
    try:
        url = "https://openrouter.ai/api/v1/chat/completions"
        headers = {
            "Authorization": f"Bearer {OPENROUTER_API_KEY}",
            "Content-Type": "application/json"
        }
        prompt = f"""你是一個歌詞 PowerPoint 產生工具的技術支援 AI。
使用者上傳了一個 DOC/DOCX 歌詞檔案，但解析失敗了。
請根據下面的錯誤訊息和檔案內容，用繁體中文給出：
1. **錯誤原因**：為什麼解析失敗？
2. **解決建議**：使用者應該如何修正他的檔案？

格式規則（供你參考）：
{rules}

錯誤訊息：
{error_message}

檔案純文字內容（前 2000 字元）：
{file_content[:2000]}

請直接給出診斷結果，不要重複規則，語氣要友善、簡潔。"""
        data = {
            "model": OPENROUTER_MODEL,
            "messages": [{"role": "user", "content": prompt}],
            "temperature": OPENROUTER_TEMPERATURE,
            "max_tokens": OPENROUTER_MAX_TOKENS
        }
        response = requests.post(url, headers=headers, json=data, timeout=20)
        response.raise_for_status()
        result = response.json()
        return result['choices'][0]['message']['content']
    except Exception as e:
        log.error(f"AI analysis failed: {e}")
        return None  # Return None so caller can decide fallback

app = Flask(__name__)
TEMPLATE_PATH = os.path.join(os.path.dirname(__file__), 'template.pptx')
TEMPLATE_LIME_PATH = os.path.join(os.path.dirname(__file__), 'template-lime.pptx')

# ─────────────────────────── 後台：使用紀錄 ────────────────────────────
def _admin_ok():
    if not ADMIN_TOKEN:
        return False
    got = request.headers.get('X-Admin-Token') or request.args.get('token', '')
    if not got:
        a = request.headers.get('Authorization', '')
        if a.startswith('Bearer '):
            got = a[7:]
    return got == ADMIN_TOKEN

@app.route('/admin')
def admin_page():
    return send_file(os.path.join(os.path.dirname(__file__), 'admin.html'))

@app.route('/api/admin/usage')
def admin_usage():
    if not _admin_ok():
        return jsonify({'error': 'unauthorized'}), 401
    limit = min(int(request.args.get('limit', 100)), 500)
    offset = int(request.args.get('offset', 0))
    return jsonify({'items': usage_db.list_usage(limit, offset), 'total': usage_db.count_usage()})

@app.route('/api/admin/stats')
def admin_stats():
    if not _admin_ok():
        return jsonify({'error': 'unauthorized'}), 401
    return jsonify(usage_db.get_stats())

# 版本號：每次發版手動 +1（顯示在首頁右下角，方便確認部署有沒有成功）
APP_VERSION = "1.0.3"

# In-memory storage for user uploaded custom templates
user_templates = {}


def versioned_url_for(endpoint, **values):
    """url_for 的包裝：給靜態檔自動加上 ?v=<檔案修改時間>，
    每次部署檔案變動 → 網址變動 → 瀏覽器/代理/CDN 都會抓新檔，不用清快取。"""
    if endpoint == 'static':
        filename = values.get('filename')
        if filename:
            fp = os.path.join(app.root_path, 'static', filename)
            try:
                values['v'] = int(os.stat(fp).st_mtime)
            except OSError:
                pass
    return url_for(endpoint, **values)


@app.context_processor
def inject_template_globals():
    # 覆寫模板裡的 url_for（自動帶版本號），並提供 app_version 顯示用
    return {'url_for': versioned_url_for, 'app_version': APP_VERSION}


@app.after_request
def add_cache_headers(resp):
    # HTML 不長快取（每次都重新驗證），確保使用者一進來就拿到最新頁面與最新的版本號網址
    ctype = resp.headers.get('Content-Type', '')
    if ctype.startswith('text/html'):
        resp.headers['Cache-Control'] = 'no-cache'
    return resp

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
        lines = []
        from docx.text.paragraph import Paragraph as DP
        from docx.table import Table as DT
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
        return lines

    # .doc via textutil
    with tempfile.NamedTemporaryFile(suffix='.doc', delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name
    txt_path = tmp_path.replace('.doc', '.txt')
    try:
        r = subprocess.run(['textutil', '-convert', 'txt', tmp_path, '-output', txt_path],
                           capture_output=True)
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

    return raw.splitlines()


class ParseError(ValueError):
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


def parse_songs(raw_text):
    if isinstance(raw_text, list):
        raw_text = '\n'.join(raw_text)
    if not raw_text: return []
    text = raw_text.replace('\r\n', '\n').replace('\r', '\n')
    
    log.info("開始解析文件區塊...")
    
    # 預處理：確保有數字標題的地方前方有空白行，幫助分塊
    text = re.sub(r'(?m)^(\s*\d+[\.、]\s*\S.*)$', r'\n\n\n\1', text)
    
    if '\n\n\n' in text:
        raw_blocks = [b.strip() for b in text.split('\n\n\n') if b.strip()]
        log.info(f"偵測到三換行分隔，切分為 {len(raw_blocks)} 個區塊")
    else:
        raw_blocks = [b.strip() for b in re.split(r'\n\s*\n', text) if b.strip()]
        log.info(f"使用雙換行分隔，切分為 {len(raw_blocks)} 個區塊")
    
    songs = []
    for i, rb in enumerate(raw_blocks):
        log.info(f"--- 處理第 {i+1} 個區塊 ---")
        lines = rb.splitlines()
        
        # 允許在一個區塊內解析出多首歌（如果偵測到異常的段落重複）
        while lines:
            song, remaining_lines = parse_single_song(lines)
            if song:
                log.info(f"成功解析歌曲: {song['title']} (段落: {list(song['sections'].keys())})")
                songs.append(song)
            
            # 避免無窮迴圈：如果剩下的 lines 沒有減少，強制離開
            if remaining_lines and len(remaining_lines) < len(lines):
                lines = remaining_lines
                log.info(f"  -> 區塊內偵測到新歌曲邊界，繼續解析剩餘 {len(lines)} 行...")
            else:
                break
                
    return songs


ORDER_LINE = re.compile(
    r"[A-Za-z][A-Za-z0-9']*\s*[*×xX\+]\s*\d+"
    r"|[A-Za-z][A-Za-z0-9']*\d+"
    r"|[A-Za-z][A-Za-z0-9']*\s*[*×xX\+]\s*[A-Za-z]"
    r"|\d+個八拍|前奏|間奏|尾奏|結尾|OUTRO|INTRO"
)
SECTION_HDR = re.compile(
    r"^\s*[\(（]([A-Za-z0-9][A-Za-z0-9'‘’ʼ′＇]*)[\)）]\s*(.*)$"
    r"|^\s*([A-Za-z0-9][A-Za-z0-9'‘’ʼ′＇]*)[:：]\s*(.*)$"
)
SEPARATOR = re.compile(r'^[=\-─—*＝＊\s]{5,}$')

def parse_single_song(block_lines):
    title = ''
    sections = {}
    order_line = ''
    cur_label = None
    cur_lyrics = []
    
    # 記錄已經出現過的 label（正規化後）
    seen_labels = set()

    for i, line in enumerate(block_lines):
        stripped = line.strip()
        if not stripped: continue
        
        # Check boundary: Title of NEXT song (Number + Name) right after an order line or sections
        is_numbered_title = re.match(r'^\d+[\.、]\s*\S', stripped)
        if is_numbered_title and (title or sections):
            log.debug(f"  [邊界偵測] 發現疑似下一首歌的標題: {stripped}")
            if cur_label: sections[cur_label] = _clean_lyrics(cur_lyrics)
            return {'title': title, 'sections': sections, 'order_line': order_line}, block_lines[i:]
            
        # Ignore obvious separator lines within the block
        if SEPARATOR.match(line):
            if cur_label:
                sections[cur_label] = _clean_lyrics(cur_lyrics)
                log.debug(f"  [分隔線] 結束段落 {cur_label}, 共 {len(sections[cur_label])} 行")
                cur_label = None; cur_lyrics = []
            continue

        # Check for Section Header (A), [B], C:
        m_hdr = SECTION_HDR.match(line)
        if m_hdr:
            raw_label = m_hdr.group(1) or m_hdr.group(3)
            norm_label = raw_label.translate(str.maketrans(
                'ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ０１２３４５６７８９',
                'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789'
            )).upper()
            norm_label = norm_label.translate(str.maketrans(
                '\u2018\u2019\u02bc\u2032\uff07', "'''''"
            ))
            
            # Check boundary: Redefining a previous section
            if norm_label in seen_labels:
                log.debug(f"  [邊界偵測] 發現重複定義的段落 '{norm_label}'，判斷為下一首歌的開始")
                if cur_label: sections[cur_label] = _clean_lyrics(cur_lyrics)
                return {'title': title, 'sections': sections, 'order_line': order_line}, block_lines[i:]
            
            if cur_label:
                sections[cur_label] = _clean_lyrics(cur_lyrics)
                log.debug(f"  結束舊段落 {cur_label}")
            
            cur_label = norm_label
            seen_labels.add(cur_label)
            
            log.debug(f"  發現新段落標記: {line.strip()} -> Label: {cur_label}")
            
            suffix = (m_hdr.group(2) or m_hdr.group(4) or '').strip()
            if '/' in suffix or '／' in suffix:
                parts = re.split(r'[/／]', suffix)
                cur_lyrics = [p.strip() for p in parts[1:] if p.strip()]
            else:
                cur_lyrics = []
            continue

        # Check for Order Line
        if ORDER_LINE.search(line):
            # If line is very likely a formula (+, *, or short)
            is_strong = '+' in line or '*' in line or 'x' in line.lower()
            cjk_count = len(re.findall(r'[\u4e00-\u9fff]', line))
            if is_strong or (cjk_count < 10 and len(line) < 40):
                log.debug(f"  偵測到順序公式: {line}")
                order_line = (order_line + ' ' + line).strip() if order_line else line
                continue

        # Check boundary: Non-formula text AFTER an order line -> usually next title
        if order_line and not cur_label and not m_hdr:
            log.debug(f"  [邊界偵測] 公式後出現一般文字，判斷為下一首歌的開始: {stripped}")
            if cur_label: sections[cur_label] = _clean_lyrics(cur_lyrics)
            return {'title': title, 'sections': sections, 'order_line': order_line}, block_lines[i:]

        # Not label, not formula -> it's title or lyrics
        if cur_label:
            cur_lyrics.append(line)
        elif not title:
            # First non-empty, non-label line is the title
            title = line.strip()
            log.info(f"  設定歌曲標題: {title}")

    if cur_label:
        sections[cur_label] = _clean_lyrics(cur_lyrics)
        log.debug(f"  結束最後一個段落 {cur_label}")

    if not sections and not order_line: 
        log.debug("  區塊未偵測到有效內容")
        return None, []
    return {'title': title, 'sections': sections, 'order_line': order_line}, []


def _clean_lyrics(lines):
    cleaned = []
    for l in lines:
        l = re.sub(r'\s*[=\-─—]{3,}\s*$', '', l).strip()
        if l and not SEPARATOR.match(l): cleaned.append(l)
    return cleaned


def _normalize_cjk_num(s):
    """Convert Chinese numbers like '四' to '4'."""
    mapping = {'一': '1', '二': '2', '三': '3', '四': '4', '五': '5', '六': '6', '七': '7', '八': '8', '九': '9', '十': '10', '兩': '2'}
    res = s
    for k, v in mapping.items():
        res = res.replace(k, v)
    return res


def _full_to_half(s):
    """Normalize full-width CJK characters to ASCII."""
    return s.translate(str.maketrans(
        'ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ０１２３４５６７８９＋＊×Ｘｘ　',
        'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+**Xx '
    ))


def expand_formula(sections, order_line):
    if not order_line:
        # If no order formula is provided, generate no slides.
        return []

    # Pre-process: split by common delimiters and normalize
    raw_formula = _normalize_cjk_num(order_line)
    raw_formula = _full_to_half(raw_formula)
    log.info(f"開始展開公式: {order_line}")
    
    # Split by common delimiters and spaces (including colons and commas)
    parts = [p.strip() for p in re.split(r'[\+\,，\s\>\:：]+', raw_formula) if p.strip()]
    log.debug(f"  切分公式部分: {parts}")
    
    slides = []
    for part in parts:
        # 1. Check for instrumentals/blank slides first
        blank_keywords = r'^(?:間奏|前奏|結尾|尾奏|引子|INTRO|OUTRO|ENDING|INSTRUMENTAL)$|(?:\d+\s*[個個]?[8八]拍)$|(?:\d+\s*[*xX]\s*8)$'
        if re.search(blank_keywords, part, re.IGNORECASE):
            slides.append({'lines': [], 'blank': True, 'label': ''})
            continue
            
        # 2. Section with repeat: A*2, Ax3, A3, A'*2...
        # Try explicit repeat first: [Label][Separator][Count][Extra]
        m_explicit = re.match(r"^([A-Z0-9'][A-Z0-9']*)\s*[*xX]\s*(\d+)(.*)$", part, re.IGNORECASE)
        if m_explicit:
            label, count, extra = m_explicit.group(1).upper(), int(m_explicit.group(2)), m_explicit.group(3).strip()
            _append_section(slides, sections, label, count, extra)
            continue
            
        # Try label with joined number: A2, A'1 -> Label=A', Count=1
        m_joined = re.match(r"^([A-Za-z][A-Za-z0-9']*)(\d+)(.*)$", part)
        if m_joined:
            label, count, extra = m_joined.group(1).upper(), int(m_joined.group(2)), m_joined.group(3).strip()
            _append_section(slides, sections, label, count, extra)
            continue
            
        # Finally, plain label: A, A', B'(副歌)
        m_plain = re.match(r"^([A-Z0-9'][A-Z0-9']*)(.*)$", part, re.IGNORECASE)
        if m_plain:
            label, count, extra = m_plain.group(1).upper(), 1, m_plain.group(2).strip()
            _append_section(slides, sections, label, count, extra)
            
    return slides


def _append_section(slides, sections, label, count, extra_text=""):
    if label not in sections: return
    lyrics = sections[label]
    groups = _split_to_slides(lyrics)
    for _ in range(count):
        for g in groups:
            final_g = list(g['lines'])
            if extra_text and re.search(r'[（\(]?(男生|女生|男|女)[）\)]?', extra_text):
                final_g.append(extra_text)
            slides.append({'lines': final_g, 'lines2': g.get('lines2'),
                           'blank': False, 'label': label})


def _split_runs(runs, pattern):
    """Split rich runs on a regex into run groups, keeping colors."""
    parts = [[]]
    for r in runs:
        chunks = re.split(pattern, str(r.get('text', '')))
        for ci, c in enumerate(chunks):
            if ci > 0:
                parts.append([])
            if c:
                parts[-1].append({'text': c, 'color': r.get('color')})
    return parts


def _split_to_slides(lyrics):
    """One lyric line = one slide. || splits left/right columns, | splits lines."""
    res = []
    for line in lyrics:
        if isinstance(line, dict) and line.get('runs'):
            cols = [[{'runs': p} for p in _split_runs(cr, r'[|｜]')
                     if ''.join(x['text'] for x in p).strip()]
                    for cr in _split_runs(line['runs'], r'[|｜]{2}')]
        else:
            cols = [[p.strip() for p in re.split(r'[|｜]', c) if p.strip()]
                    for c in re.split(r'[|｜]{2}', str(line))]
        if len(cols) > 1:
            if cols[0] or cols[1]:
                res.append({'lines': cols[0], 'lines2': cols[1]})
        elif cols and cols[0]:
            res.append({'lines': cols[0], 'lines2': None})
    return res


def merge_consecutive(slides):
    if not slides: return []
    res = []
    i = 0
    while i < len(slides):
        s = slides[i]
        count = 1
        if s['blank']:
            # 連續空白（間奏/八拍等）全部合併成一張
            while i + count < len(slides) and slides[i + count]['blank']:
                count += 1
        else:
            # 連續相同歌詞合併
            while (i + count < len(slides)
                   and not slides[i + count]['blank']
                   and slides[i + count]['lines'] == s['lines']
                   and slides[i + count].get('lines2') == s.get('lines2')):
                count += 1
        res.append(dict(s, merged_repeat=count))
        i += count
    return res


# ── PPTX Generation (Simplified Core) ──
def build_pptx(slides, template_path=None):
    if not template_path: template_path = TEMPLATE_PATH
    bg_color = "00FF00" if template_path == TEMPLATE_LIME_PATH else None
    with open(template_path, 'rb') as f:
        tmpl = f.read()

    with zipfile.ZipFile(io.BytesIO(tmpl), 'r') as src:
        all_names = src.namelist()
        rels_name = 'ppt/slides/_rels/slide2.xml.rels' if 'ppt/slides/_rels/slide2.xml.rels' in all_names else 'ppt/slides/_rels/slide1.xml.rels'
        slide_rels = src.read(rels_name)
        old_slides = sorted([n for n in all_names if re.match(r'^ppt/slides/slide\d+\.xml$', n)], key=lambda x: int(re.search(r'\d+', x).group()))

        prs_xml_str = src.read('ppt/presentation.xml').decode()
        m_sz = re.search(r'<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"', prs_xml_str)
        sld_size = (int(m_sz.group(1)), int(m_sz.group(2))) if m_sz else (12192000, 6858000)
        title_geom, title_sz = _title_geom(src, sld_size)

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as dst:
            skip = {'ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels', '[Content_Types].xml'}
            for name in all_names:
                if name not in skip and not name.startswith('ppt/slides/slide'):
                    dst.writestr(name, src.read(name))

            for i, s in enumerate(slides, 1):
                dst.writestr(f'ppt/slides/slide{i}.xml',
                             build_slide_xml(s, bg_color, sld_size, title_geom, title_sz).encode('utf-8'))
                dst.writestr(f'ppt/slides/_rels/slide{i}.xml.rels', slide_rels)

            dst.writestr('ppt/presentation.xml', _rewrite_prs_xml(prs_xml_str, len(slides)).encode())
            dst.writestr('ppt/_rels/presentation.xml.rels', _rewrite_prs_rels(src, len(slides)))
            dst.writestr('[Content_Types].xml', _rewrite_ct(src.read('[Content_Types].xml').decode(), old_slides, len(slides)).encode())
    return buf.getvalue()

def _norm_color(c, default="FFFF00"):
    """Accept '#FFFF00' / 'FFFF00' from frontend; fall back to default yellow."""
    if not c: return default
    c = str(c).lstrip('#').upper()
    return c if re.fullmatch(r'[0-9A-F]{6}', c) else default


def _run_xml(text, color, sz=None):
    sz_attr = f' sz="{sz}"' if sz else ''
    return (f'<a:r><a:rPr lang="zh-TW"{sz_attr} b="1"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="GenSenRounded2TW-B"/><a:ea typeface="GenSenRounded2TW-B"/></a:rPr>'
            f'<a:t>{_esc(text)}</a:t></a:r>')


def _line_para_xml(l, sz=None, ctr=False):
    """A line is either a plain string (legacy: auto white for 男/女聲提示) or
    a rich dict {'runs': [{'text','color'}]} edited in the slide editor."""
    algn = ' algn="ctr"' if ctr else ''
    ppr = f'<a:pPr marR="0" rtl="0"{algn}/>'
    if isinstance(l, dict):
        runs = ''.join(_run_xml(r.get('text', ''), _norm_color(r.get('color')), sz)
                       for r in l.get('runs', []) if r.get('text'))
        if not runs:
            runs = _run_xml('', 'FFFF00', sz)
        return f'<a:p>{ppr}{runs}</a:p>'
    color = "FFFFFF" if re.search(r'[（\(]?(男生|女生|男|女)[）\)]?', l) else "FFFF00"
    return f'<a:p>{ppr}{_run_xml(l, color, sz)}</a:p>'


def _title_geom(src, sld_size):
    """Resolve title placeholder geometry (x, y, cx, cy) and font size from the
    template's layout/master chain, so two-column boxes match the single-column
    title exactly (same top position, same font size)."""
    cx, cy = sld_size
    geom = None
    sz = None
    try:
        names = src.namelist()
        chain = []
        rels_name = 'ppt/slides/_rels/slide1.xml.rels'
        if rels_name in names:
            m = re.search(r'Target="\.\./(slideLayouts/slideLayout\d+\.xml)"',
                          src.read(rels_name).decode())
            if m:
                layout = 'ppt/' + m.group(1)
                chain.append(layout)
                lay_rels = layout.replace('slideLayouts/', 'slideLayouts/_rels/') + '.rels'
                if lay_rels in names:
                    mm = re.search(r'Target="\.\./(slideMasters/slideMaster\d+\.xml)"',
                                   src.read(lay_rels).decode())
                    if mm:
                        chain.append('ppt/' + mm.group(1))
        if not chain:
            chain = [n for n in names if re.match(r'ppt/slideMasters/slideMaster\d+\.xml$', n)]
        for n in chain:
            xml = src.read(n).decode()
            for sp in re.findall(r'<p:sp>.*?</p:sp>', xml, re.S):
                if 'type="title"' not in sp:
                    continue
                if geom is None:
                    off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"', sp)
                    ext = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', sp)
                    if off and ext:
                        geom = (int(off.group(1)), int(off.group(2)),
                                int(ext.group(1)), int(ext.group(2)))
                if sz is None:
                    ms = re.search(r'sz="(\d+)"', sp)
                    if ms:
                        sz = int(ms.group(1))
                break
            if sz is None and 'slideMaster' in n:
                t = re.search(r'<p:titleStyle>(.*?)</p:titleStyle>', xml, re.S)
                if t:
                    ms = re.search(r'sz="(\d+)"', t.group(1))
                    if ms:
                        sz = int(ms.group(1))
            if geom and sz:
                break
    except Exception as e:
        log.warning('title geom parse failed: %s', e)
    if geom is None:
        geom = (0, int(cy * 0.042), cx, int(cy * 0.395))
    if sz is None:
        sz = 6000
    return geom, sz


def _two_col_shapes_xml(slide, title_geom, title_sz):
    """Two half-width *title placeholders*: they inherit exactly the same style
    pipeline (字級、自動縮放、字距、描邊…) as the single-column title, so every
    renderer (PowerPoint / Keynote / QuickLook) treats them identically."""
    tx, ty, tw, th = title_geom
    half = tw // 2

    def box(shape_id, name, x, w, lines, extra=''):
        paras = ''.join(_line_para_xml(l) for l in lines) + extra
        if not paras:
            paras = _line_para_xml('')
        return (f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="{name}"/>'
                f'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
                f'<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
                f'<p:spPr><a:xfrm><a:off x="{x}" y="{ty}"/><a:ext cx="{w}" cy="{th}"/></a:xfrm></p:spPr>'
                f'<p:txBody><a:bodyPr/><a:lstStyle/>{paras}</p:txBody></p:sp>')

    extra = ''
    if slide.get('merged_repeat', 1) > 1:
        rpt_run = _run_xml('(x{})'.format(slide['merged_repeat']), 'FFFF00')
        extra = f'<a:p><a:pPr marR="0" rtl="0"/>{rpt_run}</a:p>'
    left = box(2, 'ColLeft', tx, half, slide.get('lines') or [], extra)
    right = box(3, 'ColRight', tx + half, tw - half, slide.get('lines2') or [])
    return left + right


def build_slide_xml(slide, bg_color=None, sld_size=(12192000, 6858000), title_geom=None, title_sz=None):
    bg = f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_color}"/></a:solidFill></p:bgPr></p:bg>' if bg_color else ''
    shapes = ""
    if not slide['blank']:
        if slide.get('lines2') is not None:
            cx, cy = sld_size
            geom = title_geom or (0, int(cy * 0.042), cx, int(cy * 0.395))
            shapes = _two_col_shapes_xml(slide, geom, title_sz or 6000)
        else:
            paras = [_line_para_xml(l) for l in slide['lines']]
            if slide.get('merged_repeat', 1) > 1:
                rpt_run = _run_xml('(x{})'.format(slide['merged_repeat']), 'FFFF00')
                paras.append(f'<a:p><a:pPr marR="0" rtl="0"/>{rpt_run}</a:p>')
            shapes = f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{" ".join(paras)}</p:txBody></p:sp>'
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld>{bg}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>{shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'

def _esc(t): return t.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;')
def _rewrite_prs_xml(xml, n):
    root = etree.fromstring(xml.encode())
    lst = root.find('{http://schemas.openxmlformats.org/presentationml/2006/main}sldIdLst')
    for child in list(lst): lst.remove(child)
    for i in range(1, n+1):
        el = etree.SubElement(lst, '{http://schemas.openxmlformats.org/presentationml/2006/main}sldId')
        el.set('id', str(256+i))
        el.set('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id', f'rId{i+10}')
    return etree.tostring(root).decode()

def _rewrite_prs_rels(src, n):
    root = etree.fromstring(src.read('ppt/_rels/presentation.xml.rels'))
    ns = '{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'
    for rel in root.findall(ns):
        if rel.get('Type').endswith('/slide'): root.remove(rel)
    for i in range(1, n+1):
        el = etree.SubElement(root, '{http://schemas.openxmlformats.org/package/2006/relationships}Relationship')
        el.set('Id', f'rId{i+10}'); el.set('Target', f'slides/slide{i}.xml')
        el.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide')
    return etree.tostring(root)

def _rewrite_ct(xml, old_slides, n):
    root = etree.fromstring(xml.encode())
    ns = '{http://schemas.openxmlformats.org/package/2006/content-types}Override'
    old_parts = {f'/{s}' for s in old_slides}
    for ov in root.findall(ns):
        if ov.get('PartName') in old_parts: root.remove(ov)
    for i in range(1, n+1):
        ov = etree.SubElement(root, '{http://schemas.openxmlformats.org/package/2006/content-types}Override')
        ov.set('PartName', f'/ppt/slides/slide{i}.xml')
        ov.set('ContentType', 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml')
    return etree.tostring(root).decode()

# ── Routes ──
@app.route('/')
def index():
    # admin-songptt 子網域：顯示後台
    if request.host.startswith('admin'):
        return send_file(os.path.join(os.path.dirname(__file__), 'admin.html'))
    return render_template('index.html')

@app.route('/parse', methods=['POST'])
def parse_route():
    t0 = time.time()
    f = request.files.get('file')
    if not f: return jsonify({'error': '未收到檔案'}), 400

    file_bytes = b''
    try:
        file_bytes = f.read()
        lines = read_lines(file_bytes, f.filename)
        songs_raw = parse_songs(lines)

        # ── 解析成功但結果為空，視為格式錯誤（立即回傳，不做 AI 分析）──
        if not songs_raw:
            raw_text = '\n'.join(lines)
            error_msg = '解析後未找到任何歌曲段落。可能是檔案格式不符、沒有段落標題（如 (A) 或 A:），或順序公式完全缺失。'
            usage_db.log_usage(client_ip(), '/parse', summary=f.filename or '',
                detail={'file': f.filename}, status='error', error=error_msg,
                duration_ms=(time.time()-t0)*1000, user_agent=request.headers.get('User-Agent', ''))
            return jsonify({
                'error': error_msg,
                'file_content': raw_text[:2000]  # 供前端送 /analyze-error
            }), 400

        songs_fe = []
        for s in songs_raw:
            songs_fe.append({'title': s['title'], 'sections_list': [{'label': k, 'lines': v} for k, v in s['sections'].items()], 'order_line': s['order_line']})
        slides = _expand_songs_fe(songs_fe)
        titles = '、'.join(s['title'] for s in songs_fe if s.get('title'))
        usage_db.log_usage(client_ip(), '/parse', summary=titles,
            detail={'num_songs': len(songs_fe), 'num_slides': len(slides), 'file': f.filename},
            status='ok', duration_ms=(time.time()-t0)*1000, user_agent=request.headers.get('User-Agent', ''))
        return jsonify({'songs': songs_fe, 'slides': slides})

    except Exception as e:
        log.error(e, exc_info=True)
        error_msg = str(e)
        usage_db.log_usage(client_ip(), '/parse', summary=(f.filename or ''),
            detail={'file': f.filename}, status='error', error=error_msg,
            duration_ms=(time.time()-t0)*1000, user_agent=request.headers.get('User-Agent', ''))
        # 立即回傳錯誤，附上純文字內容供前端送 AI 分析
        file_content_str = file_bytes.decode('utf-8', errors='ignore')[:2000] if file_bytes else ''
        return jsonify({
            'error': error_msg,
            'file_content': file_content_str
        }), 400

@app.route('/analyze-error', methods=['POST'])
def analyze_error_route():
    data = request.get_json()
    error_message = data.get('error_message', '')
    file_content = data.get('file_content', '')
    ai_analysis = analyze_error_with_ai(error_message, file_content, PROGRAM_RULES)
    return jsonify({'ai_analysis': ai_analysis})

@app.route('/parse-multiple', methods=['POST'])
def parse_multiple_route():
    t0 = time.time()
    files = request.files.getlist('files')
    all_songs, all_slides = [], []
    errors = []
    offset = 0
    for f in files:
        file_bytes = b''
        try:
            file_bytes = f.read()
            lines = read_lines(file_bytes, f.filename)
            songs_raw = parse_songs(lines)
            if not songs_raw:
                errors.append({'filename': f.filename, 'error': '解析後未找到任何歌曲段落'})
                continue
            for s in songs_raw:
                s_fe = {'title': s['title'], 'source_filename': f.filename, 'sections_list': [{'label': k, 'lines': v} for k, v in s['sections'].items()], 'order_line': s['order_line']}
                all_songs.append(s_fe)
                expanded = expand_formula(s['sections'], s['order_line'])
                merged = merge_consecutive(expanded)
                for i, sl in enumerate(merged):
                    sl['song_idx'] = offset; sl['song_slide_idx'] = i
                all_slides.extend(merged)
                offset += 1
        except Exception as e:
            log.error(e)
            errors.append({'filename': f.filename, 'error': str(e)})
    resp = {'songs': all_songs, 'slides': all_slides}
    if errors:
        resp['parse_errors'] = errors
    titles = '、'.join(s['title'] for s in all_songs if s.get('title'))
    usage_db.log_usage(client_ip(), '/parse-multiple', summary=titles,
        detail={'num_files': len(files), 'num_songs': len(all_songs), 'num_slides': len(all_slides), 'errors': errors},
        status=('error' if errors and not all_songs else 'ok'),
        error='；'.join(e['error'] for e in errors) if errors else '',
        duration_ms=(time.time()-t0)*1000, user_agent=request.headers.get('User-Agent', ''))
    return jsonify(resp)

def _expand_songs_fe(songs_fe):
    res = []
    for i, s in enumerate(songs_fe):
        sections = {sl['label']: sl['lines'] for sl in s['sections_list']}
        expanded = expand_formula(sections, s['order_line'])
        merged = merge_consecutive(expanded)
        for j, sl in enumerate(merged):
            sl['song_idx'] = i; sl['song_slide_idx'] = j
        res.extend(merged)
    return res

@app.route('/regenerate', methods=['POST'])
def regenerate_route():
    songs_fe = request.json['songs']
    return jsonify({'slides': _expand_songs_fe(songs_fe)})

@app.route('/convert-json', methods=['POST'])
def convert_json_route():
    t0 = time.time()
    try:
        data = request.json
        template = TEMPLATE_PATH
        if data.get('template') == 'lime': template = TEMPLATE_LIME_PATH
        elif data.get('template', '').startswith('custom:'):
            tid = data['template'].split(':')[1]
            if tid in user_templates:
                with tempfile.NamedTemporaryFile(suffix='.pptx', delete=False) as tmp:
                    tmp.write(user_templates[tid]); template = tmp.name
        pptx = build_pptx(data['slides'], template)
        usage_db.log_usage(client_ip(), '/convert-json（產出 PPT）',
            summary='下載 PPTX', detail={'num_slides': len(data.get('slides', [])), 'template': data.get('template', 'default')},
            status='ok', duration_ms=(time.time()-t0)*1000, user_agent=request.headers.get('User-Agent', ''))
        return send_file(io.BytesIO(pptx), mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation', as_attachment=True, download_name='output.pptx')
    except Exception as e:
        log.error(e, exc_info=True)
        usage_db.log_usage(client_ip(), '/convert-json（產出 PPT）',
            summary='產出 PPTX 失敗', status='error', error=str(e),
            duration_ms=(time.time()-t0)*1000, user_agent=request.headers.get('User-Agent', ''))
        return jsonify({'error': str(e)}), 500

@app.route('/export-docx', methods=['POST'])
def export_docx_route():
    songs_fe = request.json['songs']
    doc = Document()
    for s in songs_fe:
        if s.get('title'): doc.add_paragraph(s['title'])
        for sec in s['sections_list']:
            doc.add_paragraph(f"({sec['label']})")
            for l in sec['lines']:
                if isinstance(l, dict):
                    l = ''.join(r.get('text', '') for r in l.get('runs', []))
                doc.add_paragraph(l)
        doc.add_paragraph('==============================')
        doc.add_paragraph(s['order_line'])
    buf = io.BytesIO(); doc.save(buf)
    return send_file(io.BytesIO(buf.getvalue()), mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document', as_attachment=True, download_name='lyrics.docx')

@app.route('/upload-template', methods=['POST'])
def upload_template_route():
    f = request.files.get('file')
    tid = str(uuid.uuid4())
    user_templates[tid] = f.read()
    return jsonify({'template_id': tid, 'filename': f.filename})

if __name__ == '__main__': app.run(debug=True, port=5000, threaded=True)
