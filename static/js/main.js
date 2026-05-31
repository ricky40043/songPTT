// ═══════════════════════════════════════════════
//  State
// ═══════════════════════════════════════════════
let songs  = [];   // source: [{title, sections_list:[{label,lines}], order_line}]
let slides = [];   // computed: [{lines, blank, merged_repeat, ...}]
let originalFiles = [];
let draggedIndex = -1;
let uploadedTemplateId = null;
let currentAiController = null;  // AbortController for in-flight AI analysis

// DOM Elements
let dropZone, fileInput, fileChosen, parseBtn, s1Status;

// ═══════════════════════════════════════════════
//  Initialization
// ═══════════════════════════════════════════════
document.addEventListener('DOMContentLoaded', () => {
    console.log('DOM Content Loaded. Initializing app...');
    initStage1();

    // 設定初始歷史狀態，讓上一頁可以回到 Stage 1 而不是離開網頁
    history.replaceState({stage: 1}, '');

    // 瀏覽器上一頁 / 下一頁時，還原對應的 stage
    window.addEventListener('popstate', (e) => {
        const stage = (e.state && e.state.stage) ? e.state.stage : 1;
        goStageInternal(stage);
    });

    // 有資料時，重新整理或關分頁前顯示瀏覽器警告
    window.addEventListener('beforeunload', (e) => {
        if (hasDirtyData()) {
            e.preventDefault();
            e.returnValue = '';
        }
    });

    // Initialize custom template events
    const customRadio = document.getElementById('customTemplateRadio');
    if (customRadio) {
        customRadio.addEventListener('click', () => {
            if (!uploadedTemplateId) {
                document.getElementById('customTemplateInput').click();
            }
        });
    }
});

function initStage1() {
    dropZone = document.getElementById('dropZone');
    fileInput = document.getElementById('fileInput');
    fileChosen = document.getElementById('fileChosen');
    parseBtn = document.getElementById('parseBtn');
    s1Status = document.getElementById('s1Status');

    if (fileInput) {
        fileInput.addEventListener('change', e => { 
            if (e.target.files.length > 0) setFiles(e.target.files); 
        });
    }

    if (dropZone) {
        dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('over'); });
        dropZone.addEventListener('dragleave', e => { dropZone.classList.remove('over'); });
        dropZone.addEventListener('drop', e => {
            e.preventDefault();
            dropZone.classList.remove('over');
            if (e.dataTransfer.files.length > 0) setFiles(e.dataTransfer.files);
        });
    }

    if (parseBtn) {
        parseBtn.addEventListener('click', async () => {
            if (originalFiles.length === 0) return;

            // 有編輯中的資料時，先詢問是否確定覆蓋
            if (hasDirtyData()) {
                if (!confirm('目前已有編輯中的資料，重新解析將會覆蓋現有內容。\n確定繼續？')) return;
            }

            // 中斷上一次尚在進行的 AI 分析
            if (currentAiController) {
                currentAiController.abort();
                currentAiController = null;
            }

            parseBtn.disabled = true;
            showParseStatus('loading', '<span class="spin"></span>解析中…');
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

                // ── 多檔部分失敗 ──
                if (data.parse_errors && data.parse_errors.length > 0) {
                    const errLines = data.parse_errors.map(e =>
                        `<li><strong>${esc(e.filename)}</strong>：${esc(e.error)}</li>`
                    ).join('');
                    if (data.songs.length === 0) {
                        showParseStatus('err',
                            `<strong>所有檔案解析失敗：</strong><ul style="margin:6px 0 0 16px">${errLines}</ul>`);
                        parseBtn.disabled = false;
                        return;
                    }
                    showParseStatus('warn',
                        `<strong>⚠️ 部分檔案解析失敗：</strong><ul style="margin:6px 0 0 16px">${errLines}</ul>`);
                }

                if (!res.ok) {
                    // ── 單檔錯誤：立即顯示錯誤，然後非同步起動 AI 分析 ──
                    const errMsg = data.error || '解析失敗';
                    const fileContent = data.file_content || '';
                    showParseError(errMsg, null, true);  // true = 顯示 AI loading
                    parseBtn.disabled = false;
                    startAiAnalysis(errMsg, fileContent);  // 非同步，不阻塞
                    return;
                }

                // ── 成功 ──
                songs = data.songs;
                slides = data.slides;
                if (!data.parse_errors || data.parse_errors.length === 0) {
                    showParseStatus('', '');
                }
                // 偵測全形英文，詢問是否轉換
                if (songsHaveFullWidthEnglish(songs)) {
                    showFullWidthModal({
                        message: '段落標籤或順序公式中含有全形英文字母<br>（例：<code>（Ａ）</code>、<code>Ｂ＊２</code>）。<br>建議轉換為半形以確保正確展開，是否自動轉換？',
                        showSuppress: false,
                        onConfirm: () => { convertSongsFullToHalf(songs); goStage(2); },
                        onSkip:    () => { goStage(2); }
                    });
                } else {
                    goStage(2);
                }
            } catch(e) {
                console.error('Parse error:', e);
                showParseError(getFriendlyError(e), null, false);
            } finally {
                parseBtn.disabled = false;
            }
        });
    }
}

/** 把技術性 JS 錯誤訊息轉成使用者看得懂的中文 */
function getFriendlyError(err) {
    const msg = (err && err.message) ? err.message : String(err);
    if (/Cannot (set|read) propert/.test(msg))  return '解析回應資料時發生格式錯誤，請重新上傳檔案。若問題持續，請確認檔案內容格式是否正確。';
    if (/JSON/.test(msg))                        return '伺服器回傳格式錯誤，請稍後再試。';
    if (/NetworkError|Failed to fetch/.test(msg)) return '網路連線錯誤，請確認網路狀態後重試。';
    return `發生未預期的錯誤，請重新上傳檔案。\n（技術資訊：${msg}）`;
}

/** 非同步發起 AI 分析，支援中斷 */
async function startAiAnalysis(errorMsg, fileContent) {
    if (!fileContent && !errorMsg) return;

    // 建立新的 AbortController
    const controller = new AbortController();
    currentAiController = controller;

    try {
        const res = await fetch('/analyze-error', {
            method: 'POST',
            headers: {'Content-Type': 'application/json'},
            body: JSON.stringify({ error_message: errorMsg, file_content: fileContent }),
            signal: controller.signal
        });
        if (!res.ok) return;
        const data = await res.json();

        // 如果中途被 abort， controller 已被取代，直接放棄
        if (currentAiController !== controller) return;

        if (data.ai_analysis) {
            updateAiSection(data.ai_analysis);
        }
    } catch(e) {
        if (e.name === 'AbortError') {
            console.log('AI analysis aborted (new parse started)');
        } else {
            console.error('AI analysis failed:', e);
            updateAiSection(null);  // 顯示失敗狀態
        }
    } finally {
        if (currentAiController === controller) currentAiController = null;
    }
}

/** 更新已顯示错誤中的 AI 區塊內容 */
function updateAiSection(aiText) {
    const aiContent = document.getElementById('aiAnalysisContent');
    const aiBlock = document.getElementById('aiAnalysisBlock');
    if (!aiContent || !aiBlock) return;

    aiBlock.classList.remove('parse-ai-loading');
    if (aiText) {
        aiContent.style.color = '';
        aiContent.innerHTML = esc(aiText)
            .replace(/\n/g, '<br>')
            .replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>');
    } else {
        aiContent.style.color = '#888';
        aiContent.textContent = 'AI 分析失敗，請稍後再試。';
    }
}

/** 顯示解析狀態（loading / err / warn / ok / ''） */
function showParseStatus(type, html) {
    if (!s1Status) return;
    s1Status.className = 's1-status' + (type ? ' ' + type : '');
    s1Status.innerHTML = html;
}

/**
 * 顯示結構化錯誤訊息（含 AI 分析卡片）
 * @param {string} errorMsg - 錯誤訊息
 * @param {string|null} aiAnalysis - AI 分析結果（null = 顯示 loading）
 * @param {boolean} showAiBlock - 是否顯示 AI 區塊
 */
function showParseError(errorMsg, aiAnalysis, showAiBlock = false) {
    if (!s1Status) return;
    s1Status.className = 's1-status err';
    let html = `<div class="parse-error-main">❌ ${esc(errorMsg).replace(/\n/g, '<br>')}</div>`;
    if (showAiBlock || aiAnalysis) {
        const loadingClass = aiAnalysis ? '' : ' parse-ai-loading';
        const contentHtml = aiAnalysis
            ? esc(aiAnalysis).replace(/\n/g, '<br>').replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>')
            : `<span class="spin"></span><span style="color:#6a90b8">正在等待 AI 診斷中…</span>
               <div style="color:#445;font-size:.75rem;margin-top:6px">可以先重新上傳檔案，AI 分析會自動中斷</div>`;
        html += `<div class="parse-ai-block${loadingClass}" id="aiAnalysisBlock">
            <div class="parse-ai-label">🤖 AI 診斷</div>
            <div class="parse-ai-content" id="aiAnalysisContent">${contentHtml}</div>
        </div>`;
    }
    s1Status.innerHTML = html;
}

// ═══════════════════════════════════════════════
//  Util
// ═══════════════════════════════════════════════
function esc(s) {
    return String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

// ── 全形/半形 helpers ──
function fullToHalf(str) {
    return String(str||'').replace(/[Ａ-Ｚａ-ｚ０-９＋＊]/g, c =>
        String.fromCharCode(c.charCodeAt(0) - 0xFEE0)
    );
}
function hasFullWidthEnglish(str) {
    return /[Ａ-Ｚａ-ｚ]/.test(str||'');
}
function songsHaveFullWidthEnglish(list) {
    return list.some(s =>
        hasFullWidthEnglish(s.order_line) ||
        (s.sections_list||[]).some(sec => hasFullWidthEnglish(sec.label))
    );
}
function orderLinesHaveFullWidth(list) {
    return list.some(s => hasFullWidthEnglish(s.order_line));
}
function convertSongsFullToHalf(list) {
    list.forEach(s => {
        if (s.order_line) s.order_line = fullToHalf(s.order_line);
        (s.sections_list||[]).forEach(sec => {
            if (sec.label) sec.label = fullToHalf(sec.label).toUpperCase();
        });
    });
}
function convertOrderLinesFullToHalf(list) {
    list.forEach(s => {
        if (s.order_line) s.order_line = fullToHalf(s.order_line);
    });
}

/**
 * 顯示全形英文警告 Modal
 * opts.message      - 說明文字（HTML）
 * opts.showSuppress - 是否顯示「不再顯示」checkbox
 * opts.onConfirm(suppress) - 使用者選「是，自動轉換」
 * opts.onSkip(suppress)    - 使用者選「略過」
 */
function showFullWidthModal(opts) {
    const overlay = document.createElement('div');
    overlay.className = 'fw-modal-overlay';

    const suppressId = 'fw-suppress-chk';
    overlay.innerHTML = `
        <div class="fw-modal">
            <div class="fw-modal-title">⚠️ 偵測到全形英文字母</div>
            <div class="fw-modal-msg">${opts.message}</div>
            ${opts.showSuppress ? `
            <label class="fw-modal-suppress">
                <input type="checkbox" id="${suppressId}">
                不再顯示此提示
            </label>` : ''}
            <div class="fw-modal-btns">
                <button class="fw-btn-skip" id="fw-skip">略過</button>
                <button class="fw-btn-confirm" id="fw-confirm">是，自動轉換</button>
            </div>
        </div>`;

    document.body.appendChild(overlay);

    const getSup = () => opts.showSuppress && document.getElementById(suppressId)?.checked;

    document.getElementById('fw-confirm').onclick = () => {
        overlay.remove();
        opts.onConfirm(getSup());
    };
    document.getElementById('fw-skip').onclick = () => {
        overlay.remove();
        opts.onSkip(getSup());
    };
    overlay.addEventListener('click', e => {
        if (e.target === overlay) { overlay.remove(); opts.onSkip(getSup()); }
    });
}

function setFiles(fileList) {
    const validFiles = [];
    const invalidFiles = [];
    const names = [];
    for (let f of fileList) {
        if (f.name.match(/\.(doc|docx)$/i)) {
            validFiles.push(f);
            names.push(f.name);
        } else {
            invalidFiles.push(f.name);
        }
    }
    
    if (validFiles.length === 0) {
        const exts = invalidFiles.map(n => n.split('.').pop().toUpperCase()).join(', ');
        showParseStatus('err', `❌ 不支援的檔案格式（${esc(exts)}）。<br>請上傳 <strong>.doc</strong> 或 <strong>.docx</strong> 格式的歌詞檔案。`);
        return;
    }
    
    if (validFiles.length > 3) {
        showParseStatus('err', '❌ 最多只能同時上傳 3 個檔案。');
        return;
    }

    if (invalidFiles.length > 0) {
        showParseStatus('warn', `⚠️ 已略過 ${invalidFiles.length} 個不支援的檔案（${esc(invalidFiles.join(', '))}）。`);
    } else {
        showParseStatus('', '');
    }

    originalFiles = validFiles;
    fileChosen.textContent = names.join(', ');
    parseBtn.disabled = false;
}

/** 判斷目前是否有值得保留的資料（有歌詞、歌名或順序公式任一不為空） */
function hasDirtyData() {
    return songs.length > 0 && songs.some(s =>
        s.title.trim() ||
        (s.order_line && s.order_line.trim()) ||
        s.sections_list.some(sec => sec.lines.length > 0)
    );
}

function startManual() {
    if (hasDirtyData()) {
        if (!confirm('目前已有資料，手動製作將清空現有內容。\n確定繼續？')) return;
    }
    if (currentAiController) {
        currentAiController.abort();
        currentAiController = null;
    }
    songs = [{title: '', sections_list: [{label: 'A', lines: []}], order_line: ''}];
    slides = [];
    originalFiles = [];
    goStage(2);
}

function addSong() {
    collectSongsFromDOM();
    songs.push({title: '', sections_list: [{label: 'A', lines: []}], order_line: ''});
    renderSourcePanel2a();
    setTimeout(() => {
        const tas = document.querySelectorAll('.sec-lyrics-ta');
        if (tas.length > 0) tas[tas.length - 1].focus();
    }, 50);
}

// ═══════════════════════════════════════════════
//  Stage navigation
// ═══════════════════════════════════════════════

/** 純 DOM 切換，不推 history（供 popstate 回呼使用） */
function goStageInternal(n) {
    // 只有目前已在 Stage 2（歌曲編輯器顯示中）才同步 DOM → songs
    // 從 Stage 1 進入 Stage 2 時不能同步，否則舊 DOM 會覆蓋剛解析的新資料
    const s2 = document.getElementById('s2');
    if (s2 && s2.classList.contains('active')) {
        collectSongsFromDOM();
    }

    ['s1','s2','s3','s4'].forEach((id, idx) => {
        const el = document.getElementById(id);
        if (el) el.classList.toggle('active', (idx+1) === n);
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
        checkOrderWarning();
        if(songs.length > 0 && songs[0].sections_list.length > 0) {
            setTimeout(() => {
                const firstTa = document.querySelector('.sec-lyrics-ta');
                if(firstTa) firstTa.focus();
                else renderSectionPreview(0, 0);
            }, 50);
        } else {
            const grid = document.getElementById('slideGrid2a');
            if (grid) grid.innerHTML = '';
            const header = document.getElementById('previewHeader2a');
            if (header) header.textContent = '點擊左側段落開始預覽';
        }
    } else if (n === 3) {
        renderSourcePanel2b();
        renderFullPreview();
        checkOrderWarning();
    } else if (n === 4) {
        const info = document.getElementById('dlInfo');
        if (info) info.textContent = `共 ${slides.length} 張投影片`;
        const st = document.getElementById('dlStatus');
        if (st) st.textContent = '';
    }
}

/** 切換 stage 並記錄瀏覽器歷史，使上一頁可以回到前一個 stage */
function goStage(n) {
    goStageInternal(n);
    history.pushState({stage: n}, '');
}

// ═══════════════════════════════════════════════
//  Stage 2/3 Actions
// ═══════════════════════════════════════════════
function checkOrderWarning() {
    const hasEmptyOrder = songs.some(s => !s.order_line || s.order_line.trim() === '');
    const w2a = document.getElementById('orderWarning2a');
    const w2b = document.getElementById('orderWarning2b');
    if (w2a) w2a.style.display = hasEmptyOrder ? 'block' : 'none';
    if (w2b) w2b.style.display = hasEmptyOrder ? 'block' : 'none';
}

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

async function doRegenerate() {
    const btn = document.getElementById('regenBtn');
    btn.disabled = true;
    btn.innerHTML = '<span class="spin"></span>產生中…';
    try {
        const res = await fetch('/regenerate', {
            method: 'POST',
            headers: {'Content-Type':'application/json'},
            body: JSON.stringify({songs})
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || '錯誤');
        slides = data.slides;
        renderFullPreview();
        const hint = document.getElementById('regenHint');
        if (hint) hint.textContent = `已重新展開 ${slides.length} 張投影片`;
    } catch(e) {
        alert('錯誤：' + e.message);
    } finally {
        btn.disabled = false;
        btn.textContent = '↺ 重新產生';
    }
}

async function regenerate() {
    const hasEdited = slides.some(s => s.edited);
    if (hasEdited) {
        if(!confirm('重新產生會覆蓋您在投影片上的直接修改（段落內容則不會流失），確定嗎？')) return;
    }
    collectSongsFromDOM();

    const suppressed = localStorage.getItem('suppress_fw_regen') === '1';
    if (!suppressed && orderLinesHaveFullWidth(songs)) {
        showFullWidthModal({
            message: '順序公式中含有全形英文字母<br>（例：<code>Ａ＊２</code>）。<br>是否自動轉換為半形再產生？',
            showSuppress: true,
            onConfirm: (sup) => {
                if (sup) localStorage.setItem('suppress_fw_regen', '1');
                convertOrderLinesFullToHalf(songs);
                renderSourcePanel2b();
                doRegenerate();
            },
            onSkip: (sup) => {
                if (sup) localStorage.setItem('suppress_fw_regen', '1');
                doRegenerate();
            }
        });
        return;
    }
    doRegenerate();
}

// ═══════════════════════════════════════════════
//  Rendering Logic
// ═══════════════════════════════════════════════
function renderSourcePanel2a() {
    const panel = document.getElementById('sourcePanel2a');
    if (!panel) return;
    panel.innerHTML = '';

    let lastSourceFile = null;

    songs.forEach((song, si) => {
        const block = document.createElement('div');
        block.className = 'song-block';
        block.dataset.si = si;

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

    const addSongBtn = document.createElement('button');
    addSongBtn.className = 'add-song-btn';
    addSongBtn.textContent = '＋ 新增歌曲';
    addSongBtn.onclick = () => addSong();
    panel.appendChild(addSongBtn);
}

function buildSecBlock(si, seci, sec) {
    const div = document.createElement('div');
    div.className = 'sec-block';
    div.dataset.si = si;
    div.dataset.seci = seci;

    const header = document.createElement('div');
    header.className = 'sec-header';

    const labelInput = document.createElement('input');
    labelInput.className = 'sec-label-input';
    labelInput.type = 'text';
    labelInput.maxLength = 4;
    labelInput.value = sec.label;
    labelInput.placeholder = 'A';
    labelInput.dataset.si = si;
    labelInput.dataset.seci = seci;
    labelInput.dataset.field = 'label';
    labelInput.addEventListener('input', () => {
        labelInput.value = labelInput.value.toUpperCase();
    });
    labelInput.addEventListener('blur', () => {
        if (hasFullWidthEnglish(labelInput.value)) {
            showFullWidthModal({
                message: '段落標籤含有全形英文字母<br>（例：<code>Ａ</code>、<code>Ｂ</code>）。<br>是否自動轉換為半形？',
                showSuppress: false,
                onConfirm: () => {
                    labelInput.value = fullToHalf(labelInput.value).toUpperCase();
                    // 同步回 songs 資料
                    const s = +labelInput.dataset.si, sec_i = +labelInput.dataset.seci;
                    if (songs[s] && songs[s].sections_list[sec_i]) {
                        songs[s].sections_list[sec_i].label = labelInput.value;
                    }
                },
                onSkip: () => {}
            });
        }
    });

    const secSpan = document.createElement('span');
    secSpan.style.cssText = 'font-size:.7rem;color:#444';
    secSpan.textContent = '段落';

    const delBtn = document.createElement('button');
    delBtn.className = 'sec-del-btn';
    delBtn.textContent = '刪除';
    delBtn.onclick = () => deleteSection(si, seci);

    header.appendChild(labelInput);
    header.appendChild(secSpan);
    header.appendChild(delBtn);

    const ta = document.createElement('textarea');
    ta.className = 'sec-lyrics-ta';
    ta.rows = Math.max(3, sec.lines.length + 1);
    ta.dataset.si = si;
    ta.dataset.seci = seci;
    ta.dataset.field = 'lines';
    ta.placeholder = '每行一句歌詞';
    ta.value = sec.lines.join('\n');
    
    ta.addEventListener('focus', () => renderSectionPreview(si, seci));
    ta.addEventListener('input', () => {
        sec.lines = ta.value.split('\n').map(l=>l.trim()).filter(l=>l);
        renderSectionPreview(si, seci);
    });

    div.appendChild(header);
    div.appendChild(ta);
    return div;
}

function addSection(si) {
    songs[si].sections_list.push({label:'?', lines:[]});
    renderSourcePanel2a();
    // 聚焦到新段落的 label 欄位，讓使用者直接輸入（並觸發 blur 全形偵測）
    setTimeout(() => {
        const labels = document.querySelectorAll(`input.sec-label-input[data-si="${si}"]`);
        if (labels.length > 0) {
            const newLabel = labels[labels.length - 1];
            newLabel.focus();
            newLabel.select();
        }
    }, 50);
}

function deleteSection(si, seci) {
    songs[si].sections_list.splice(seci, 1);
    renderSourcePanel2a();
}

function renderSourcePanel2b() {
    const panel = document.getElementById('sourcePanel2b');
    if (!panel) return;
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

        setTimeout(() => {
            const ta = orderBlock.querySelector('textarea');
            if(ta) { ta.style.height = ''; ta.style.height = ta.scrollHeight + 'px'; }
        }, 0);
    });
}

function collectSongsFromDOM() {
    document.querySelectorAll('input[data-field="title"]').forEach(el => {
        const si = +el.dataset.si;
        if (songs[si]) songs[si].title = el.value;
    });
    document.querySelectorAll('input[data-field="label"]').forEach(el => {
        const si = +el.dataset.si, seci = +el.dataset.seci;
        if (songs[si] && songs[si].sections_list[seci]) songs[si].sections_list[seci].label = el.value.toUpperCase();
    });
    document.querySelectorAll('textarea[data-field="lines"]').forEach(el => {
        const si = +el.dataset.si, seci = +el.dataset.seci;
        if (songs[si] && songs[si].sections_list[seci]) songs[si].sections_list[seci].lines = el.value.split('\n').map(l => l.trim()).filter(l => l);
    });
    document.querySelectorAll('textarea[data-field="order_line"]').forEach(el => {
        const si = +el.dataset.si;
        if (songs[si]) { songs[si].order_line = el.value; checkOrderWarning(); }
    });
}

function renderSectionPreview(si, seci) {
    const grid = document.getElementById('slideGrid2a');
    if (!grid) return;
    grid.innerHTML = '';
    const sec = songs[si].sections_list[seci];
    const header = document.getElementById('previewHeader2a');
    if (header) header.textContent = `第${si+1}首 - (${sec.label}) 即時預覽`;
    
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
            const rpt = (s.merged_repeat || 1) > 1 ? ` (x${s.merged_repeat})` : '';
            inner.innerHTML = `<div class="slide-blank-label">空白${rpt}</div>`;
        } else {
            const lines = (s.lines||[]).map(l => {
                const colorStyle = l.match(/[（\(]?(男生|女生|男|女)[）\)]?/) ? 'color: #FFFFFF;' : '';
                return `<div class="slide-line" style="${colorStyle}">${esc(l)}</div>`;
            }).join('');
            inner.innerHTML = `<div class="slide-text">${lines}</div>`;
        }
        outer.appendChild(inner);
        wrap.appendChild(numLabel);
        wrap.appendChild(outer);
        grid.appendChild(wrap);
    });
}

function renderFullPreview() {
    const countBadge = document.getElementById('slideCountBadge');
    if (countBadge) countBadge.textContent = slides.length + ' 張';
    const header = document.getElementById('previewHeader2b');
    if (header) header.textContent = `投影片總覽 — 共 ${slides.length} 張`;
    
    const grid = document.getElementById('slideGrid2b');
    if (!grid) return;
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
        
        const delBtn = document.createElement('button');
        delBtn.className = 'slide-delete-btn';
        delBtn.textContent = '✕';
        delBtn.onclick = (e) => {
            e.stopPropagation();
            slides.splice(i, 1);
            renderFullPreview();
        };

        if (s.blank) {
            const rpt = (s.merged_repeat || 1) > 1 ? ` (x${s.merged_repeat})` : '';
            inner.innerHTML = `<div class="slide-blank-label">空白${rpt}</div>`;
        } else {
            const lines = (s.lines||[]).map(l => {
                const colorStyle = l.match(/[（\(]?(男生|女生|男|女)[）\)]?/) ? 'color: #FFFFFF;' : '';
                return `<div class="slide-line" style="${colorStyle}">${esc(l)}</div>`;
            }).join('');
            const repeat = s.merged_repeat || 1;
            const rpt = repeat > 1 ? `<div class="slide-repeat">(x${repeat})</div>` : '';
            inner.innerHTML = `<div class="slide-text">${lines}</div>${rpt}`;
        }

        inner.ondblclick = () => {
            const ta = document.createElement('textarea');
            ta.className = 'slide-edit-input';
            ta.value = s.blank ? '' : (s.lines||[]).join('\n');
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
                    s.lines = val.split('\n').map(l=>l.trim()).filter(l=>l);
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
//  Template & Download
// ═══════════════════════════════════════════════
async function handleCustomTemplate(event) {
    const file = event.target.files[0];
    if (!file) return;

    if (!file.name.endsWith('.pptx')) {
        alert('請上傳 .pptx 格式的模板檔案');
        return;
    }

    const st = document.getElementById('dlStatus');
    if (!st) return;
    st.className = 'dl-status';
    st.innerHTML = '<span class="spin"></span>上傳模板中…';

    try {
        const fd = new FormData();
        fd.append('file', file);

        const res = await fetch('/upload-template', { method:'POST', body:fd });
        const data = await res.json();

        if (!res.ok) throw new Error(data.error || '上傳失敗');

        uploadedTemplateId = data.template_id;
        const nameEl = document.getElementById('customTemplateName');
        if (nameEl) {
            nameEl.textContent = data.filename;
            nameEl.style.display = 'inline';
        }
        st.className = 'dl-status ok';
        st.textContent = '✓ 模板已上傳';
    } catch(e) {
        st.className = 'dl-status err';
        st.textContent = '錯誤：' + e.message;
        const radio = document.getElementById('customTemplateRadio');
        if (radio) radio.checked = false;
    }
}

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
    if (!st) return;
    st.className = 'dl-status';
    st.innerHTML = '<span class="spin"></span>產生中…';
    try {
        const template = getSelectedTemplate();
        const res = await fetch('/convert-json', {
            method:'POST',
            headers:{'Content-Type':'application/json'},
            body: JSON.stringify({slides, template})
        });
        if (!res.ok) {
            let errorMsg = '未知錯誤';
            try {
                const d = await res.json();
                errorMsg = d.error || '伺服器錯誤';
            } catch {
                errorMsg = `HTTP ${res.status}: ${res.statusText}`;
            }
            throw new Error(errorMsg);
        }
        const blob = await res.blob();
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        const filename = originalFiles.length > 0 ? originalFiles[0].name.replace(/\.(doc|docx)$/i,'') : 'output';
        a.download = filename + '.pptx';
        a.click();
        st.className = 'dl-status ok';
        st.textContent = '✓ PPTX 下載完成！';
    } catch(e) {
        st.className = 'dl-status err';
        st.textContent = '錯誤：' + e.message;
    }
}

async function downloadDocx() {
    const st = document.getElementById('dlStatus');
    if (!st) return;
    st.className = 'dl-status';
    st.innerHTML = '<span class="spin"></span>產生中…';
    try {
        collectSongsFromDOM();
        const res = await fetch('/export-docx', {
            method:'POST',
            headers:{'Content-Type':'application/json'},
            body: JSON.stringify({songs})
        });
        if (!res.ok) {
            let errorMsg = '未知錯誤';
            try {
                const d = await res.json();
                errorMsg = d.error || '伺服器錯誤';
            } catch {
                errorMsg = `HTTP ${res.status}: ${res.statusText}`;
            }
            throw new Error(errorMsg);
        }
        const blob = await res.blob();
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        const filename = originalFiles.length > 0 ? originalFiles[0].name.replace(/\.(doc|docx)$/i,'') : 'edited';
        a.download = filename + '_edited.docx';
        a.click();
        st.className = 'dl-status ok';
        st.textContent = '✓ DOCX 下載完成！';
    } catch(e) {
        st.className = 'dl-status err';
        st.textContent = '錯誤：' + e.message;
    }
}
