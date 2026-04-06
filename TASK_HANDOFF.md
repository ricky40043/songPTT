# Task Handoff — 歌詞 PPT 產生器

## 專案位置
`/Users/ricky/Desktop/song PPT/`

主要檔案：`app.py`（Flask 單檔應用，約 1400 行）

---

## 已完成的功能

1. 上傳 `.doc` / `.docx` 歌詞檔案
2. 後端解析段落 `(A)(B)(C)...` 與順序公式，展開成投影片序列
3. 規則：`|` = 同一張投影片內換行、換行 = 新投影片、N個八拍 = 1 張空白頁、連續相同投影片合併成 `(xN)`
4. 套用 `template.pptx` 格式輸出 PPTX（黑底、黃字 `#FFFF00`、字體「源泉圓體 B」）
5. 三階段 UI：**上傳 → 編輯 & 預覽 → 下載**
6. Stage 2 左側：編輯 DOCX 原始段落（每段歌詞可直接改，順序公式可改），按「重新產生」重新展開
7. Stage 3：下載 PPTX + 下載修改後 DOCX（重建原始段落格式）

---

## 唯一尚未解決的問題：投影片預覽縮圖比例/字體不如實

### 問題描述

Stage 2 右側的投影片預覽縮圖，文字斷行位置和實際 PPT 不一致。

**實際 PPT（正確）：**
- 「或高處低處任何受造物」顯示在一行
- 「都不能將我與祢愛隔絕」顯示在一行
- 字體大、黑底黃字、置中

**現在的網頁預覽（不正確）：**
- 「或高處低處任何受造」/ 「物」（最後一個字跑到下一行）
- 字體太小導致斷行位置錯誤

### 嘗試過的方法

**方法一（失敗）**：直接在小容器用 `clamp(8px, 1.8cqi, 20px)` 渲染
→ CJK 字元在小字體時斷行位置不對

**方法二（目前程式碼，仍失敗）**：scale trick
- 設定 `.ppt-inner { width: 960px; height: 540px; }` 內部用 38px 字體正常排版
- 用 JS `transform: scale(W/960)` 縮小至顯示寬度
- 用 JS 設定外容器高度 `540 * scale`px
- 問題：視覺上縮圖尺寸還是不對，或字體縮放後看起來不像實際 PPT

---

## 相關程式碼位置

### CSS（`app.py`，約第 666-684 行）
```css
/* Scale-trick PPT card */
.ppt-outer { width:100%; overflow:hidden; position:relative; border-radius:5px; border:1px solid #1a1a1a }
.ppt-inner { width:960px; height:540px; background:#000;
             position:absolute; top:0; left:0; transform-origin:top left;
             display:flex; flex-direction:column; align-items:center; justify-content:center;
             padding:54px 80px }
.ppt-inner .slide-text { color:#FFFF00; font-weight:800; font-size:45px;
                         text-align:center; line-height:1.2; width:100% }
.ppt-inner .slide-line { display:block }
.ppt-inner .slide-repeat { color:#FFFF00; font-weight:800; font-size:30px; margin-top:10px }
.ppt-inner .slide-blank-label { color:#1c1c1c; font-size:45px }
```

### JS renderPreview（`app.py`，約第 1001-1060 行）
```javascript
function renderPreview() {
  // 建立 .ppt-outer > .ppt-inner 結構
  // 呼叫 requestAnimationFrame(applyPreviewScales)
}

function applyPreviewScales() {
  document.querySelectorAll('.ppt-outer').forEach(outer => {
    const inner = outer.querySelector('.ppt-inner');
    const w = outer.offsetWidth;
    const scale = w / 960;
    inner.style.transform = `scale(${scale})`;
    outer.style.height = Math.round(540 * scale) + 'px';
  });
}
```

### HTML（`app.py`，約第 755-762 行）
```html
<div class="preview-panel" id="previewPanel">
  <div class="preview-header" id="previewHeader">投影片預覽</div>
  <div class="slide-grid" id="slideGrid"></div>
</div>
```

---

## 真實 PPT 規格（template.pptx 輸出）

- 投影片尺寸：標準寬螢幕（通常 1280×720 或 1920×1080）
- 字體：「源泉圓體 B」，黃色 `#FFFF00`，粗體
- 背景：純黑 `#000000`
- 文字置中（水平 + 垂直）
- 字體大小：由 template.pptx 的版面配置決定（XML 中沒有強制設定 pt 大小，依 placeholder 自動縮放）

---

## 建議解法方向

### 選項 A：後端產生縮圖圖片
- Python 後端用 `python-pptx` + `Pillow` 或 `LibreOffice headless` 把每張投影片 render 成 PNG
- 前端直接顯示圖片 → 100% 如實呈現
- 缺點：需要額外依賴，每次 regenerate 都要重新 render

### 選項 B：HTML Canvas 模擬
- 用 Canvas API 繪製黑底黃字（指定像素字體大小）
- 可精確控制字體大小和斷行
- 缺點：字體必須是瀏覽器有的，「源泉圓體 B」可能沒有

### 選項 C：修正 scale trick（最快）
- 問題可能是 `requestAnimationFrame` 時 grid 還沒 layout 完成，導致 `offsetWidth` 為 0
- 解法：改用 `ResizeObserver` 監測 `.ppt-outer` 實際寬度後再設 scale
- 或：改用固定欄寬的 grid（例如 `grid-template-columns: repeat(auto-fill, 240px)`），這樣 scale 固定是 `240/960 = 0.25`，不需要 JS 量測

---

## 啟動伺服器指令

```bash
cd "/Users/ricky/Desktop/song PPT"
/opt/homebrew/bin/python3.9 app.py
```

瀏覽器：`http://127.0.0.1:5000`

## 測試檔案

`/Users/ricky/Desktop/song PPT/20151004快歌指引(NEW) (1).docx`
→ 解析結果：2 首歌，83 張投影片
