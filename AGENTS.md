# AGENTS.md — 歌詞 PPT 產生器

## What This Is
Single-file Flask web app (`app.py` ~1550 lines) that converts song lyrics from DOC/DOCX to formatted PowerPoint slides. Frontend is embedded HTML/CSS/JS.

## Tech Stack
- Python 3.9 (pyenv marker: `py39`)
- Flask 3.1.3 + Gunicorn (production)
- lxml 4.6.3 — direct PPTX XML manipulation
- python-docx 1.2.0 — Word file parsing/generation

## Entrypoints
- **App**: `app.py` — contains Flask routes, DOCX parser, PPTX generator, and embedded frontend
- **Template**: `template.pptx` — PPTX format source (black background, yellow text)
- **Local dev**: `/opt/homebrew/bin/python3.9 app.py` → http://127.0.0.1:5000
- **Production**: `gunicorn --bind 0.0.0.0:$PORT app:app` (Render, port 5000)

## Architecture Notes
- **Parser**: Reads `.doc` via macOS `textutil` (non-portable) and `.docx` via python-docx
- **Section format**: `(A)`, `(B)` or `A:`, `B:` — labels are normalized to uppercase ASCII
- **Formula syntax**: `A*2 + B*4 + 間奏` — expansion logic in `expand_formula()`
- **Special rules**:
  - `|` in lyrics = line break within same slide
  - `N個八拍` / `間奏` / `前奏` = blank slide
  - `(男生)歌词` / `(女生)歌词` = white prefix + yellow lyrics
  - Consecutive identical slides merged with `(xN)` suffix
- **PPTX generation**: Clones `template.pptx`, replaces `ppt/slides/slide*.xml` with generated XML, updates `[Content_Types].xml` and presentation rels
- **Font hardcoded**: `源泉圓體 B` (yellow `#FFFF00`)

## API Endpoints
- `POST /parse` — Upload DOC/DOCX → returns `{songs, slides}` JSON
- `POST /regenerate` — Accept edited `{songs}` JSON → returns expanded `{slides}`
- `POST /convert-json` — Accept `{slides}` JSON → returns PPTX binary
- `POST /export-docx` — Accept `{songs}` or `{slides}` → returns DOCX binary

## Workflow Stages (Frontend)
1. **Upload** — drag/drop DOC/DOCX
2. **段落編輯** — Edit song sections and lyrics inline
3. **順序 & 預覽** — Edit order formulas, preview slides (scale trick: 960×540 rendered, CSS scaled to 240px width)
4. **下載** — Get PPTX or edited DOCX

## Known Issues
- **Preview scaling**: CSS transform scale trick at lines ~713-724; text wrapping may not match actual PPTX due to font differences (`TASK_HANDOFF.md` documents attempted fixes)
- **`.doc` dependency**: Requires macOS `textutil` command — will fail on Linux/Windows

## Deployment
- Dockerized (`Dockerfile` installs libxml2-dev, libxslt-dev for lxml)
- Render.com config in `render.yaml` (region: Singapore, plan: free)

## Test File
- `20151004快歌指引(NEW) (1).docx` — Sample input, parses to 2 songs, 83 slides
