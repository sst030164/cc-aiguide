# 社内AI導入スターターキット

For small and mid-sized companies. Templates for someone newly appointed as AI lead who is not an IT specialist.

## Contents

| Folder | Contents |
|---|---|
| `kit/` | Product files (01–06) |
| `marketing/` | Sales page text, sales images, note articles, sample-data sheet for promotion |
| `review/` | Review checklist for the seller (not included in the product) |
| `scripts/` | Generator scripts for each file |
| `tool/` | Source and tests for the AI guideline generator tool |

### kit/

- `01_導入ロードマップ.pdf`
- `02_部署別プロンプト集_50.xlsx`
- `03_AI利用ガイドライン作成ツール.html` — answer the form and it downloads an AI guideline (.docx) matched to your company. Runs offline in the browser.
- `03_AI利用ガイドライン_ひな形_標準型.docx` — the version generated with default answers (business plan)
- `04_社内説明会スライド.pptx`
- `05_効果測定シート.xlsx`
- `06_社内アンケート_ひな形.xlsx`

Plans: ライト (02 + 03) / フル (01–06)

## Build

```bash
npm install
```

```bash
npm run build:tool
```

```bash
npm run build:default-guideline
```

```bash
npm run test:tool
```

- `build:tool`: embeds the docx library and `tool/src/guideline-builder.js` into `tool/src/app.html` and writes the single-file `kit/03_AI利用ガイドライン作成ツール.html`.
- `build:default-guideline`: writes the standard (標準型) docx.
- `test:tool`: Playwright E2E test of 4 scenarios plus input restore (requires Playwright + Chromium).

Run the other generator scripts from the repository root (for example `python3 scripts/make_prompts.py`, `node scripts/roadmap/render.js`). `scripts/slides.js` embeds the theme only when `APPLY_THEME` points to an `apply_theme.js` helper.
