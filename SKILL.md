---
name: ms-office-skill
description: Generate .docx, .xlsx, and .pptx files from a compact JSON/Markdown spec. Use when the user asks to create or export a Word document, Excel spreadsheet/workbook, or PowerPoint deck/slide deck. Prefer this over writing generator code or OOXML.
---

# Office Files

Generate Office files with a small spec (do not write docx/xlsx/pptx code or XML). Node 18+ required; deps are preinstalled in this skill folder.

## Command

Run from the spec's directory (or pass absolute paths). `<skill>` = this skill's folder.

```powershell
node "<skill>/scripts/office.cjs" docx spec.md  -o out.docx
node "<skill>/scripts/office.cjs" xlsx spec.json -o out.xlsx
node "<skill>/scripts/office.cjs" pptx spec.json -o out.pptx
```

- Input: `.json`, or `.md`/`.markdown` for `docx` only. Use `-` for JSON on stdin.
- Output: `-o/--out/--output` (or spec `out`/`output`), else `<spec-stem>.<ext>` next to the spec. Relative paths resolve from the spec dir.
- Images: local path (relative to spec dir) or data/URL; png/jpg/gif/bmp. Missing image => error.

## DOCX (Markdown, preferred)

Frontmatter (YAML-ish) + Markdown body.

```md
---
title: Quarterly Ops Report
subtitle: Q3 FY2026
author: Ops Team
date: 2026-12-23
header: Confidential
footer: Ops
accent: 1F4E79         # hex, no #
font: Calibri
page: letter|a4        # default a4
landscape: false
margins: 1in           # or {top,right,bottom,left} (in)
page_numbers: true     # default true
toc: false             # Word field; user must Update Field in Word
---
# Executive Summary
Intro paragraph with **bold**, *italic*, `code`, [link](https://example.com).

## Results
- Bullet
- Another
  - Nested (indented)

1. First
2. Second

| Metric | Value | Note |
| --- | ---: | --- |
| Revenue | $8.9M | Up |

> Quote/callout text

---
<!-- page break; also: horizontal rule alone on a line -->
```

## DOCX (JSON, for precise blocks)

```json
{
  "title":"Report", "subtitle":"Sub", "author":"A", "date":"2026-01-01",
  "header":"Left header", "footer":"Left footer", "accent":"1F4E79",
  "font":"Calibri", "page":"a4", "landscape":false, "page_numbers":true, "toc":false,
  "blocks":[
    {"type":"h1|h2|h3|h4","text":"Heading"},
    {"type":"p","text":"Paragraph"},
    {"type":"bullets","items":["a","b",{"text":"nested","level":1}]},
    {"type":"numbers","items":["one","two"]},
    {"type":"table","headers":["A","B"],"rows":[["1","2"]],"widths":[50,50]},
    {"type":"kv","items":[{"key":"Status","value":"Green"}]},
    {"type":"callout","title":"Note","text":"Body","tone":"info|warn|success|neutral"},
    {"type":"code","text":"console.log('hi')","language":"js"},
    {"type":"quote","text":"Quoted"},
    {"type":"image","path":"chart.png","caption":"Fig 1","width":5.5},
    {"type":"pagebreak"}, {"type":"divider"}, {"type":"spacer","size":12},
    {"type":"toc"}
  ]
}
```

## XLSX

```json
{
  "title":"Optional (unused in cells, metadata only)", "accent":"1F4E79", "currency":"USD",
  "sheets":[
    {
      "name":"Sales",
      "columns":[
        {"header":"Month","key":"month","type":"date","width":14},
        {"header":"Revenue","key":"revenue","type":"currency"},
        {"header":"Growth","key":"growth","type":"percent"},
        {"header":"Units","key":"units","type":"integer"},
        {"header":"Notes","key":"notes","type":"text","wrap":true}
      ],
      "rows":[
        {"month":"2026-07-01","revenue":1200000,"growth":0.08,"units":1400,"notes":"..."}
      ],
      "totals": true,                // or ["sum","sum","avg","sum",""] per column
      "total_label": "Total",
      "autofilter": true, "freeze": true, "freeze_columns": 0,
      "banded": true, "gridlines": false
    }
  ]
}
```

Notes: column `type` = `text|number|integer|currency|percent|date` (auto-detected if omitted). `rows` may be arrays (positional) or objects (by `key`/header). `totals:true` sums numeric/currency/integer columns. Dates accept ISO strings/numbers. No charts (exceljs limitation); put chart data in a table and note it.

## PPTX

```json
{
  "title":"Deck title", "subtitle":"Subtitle", "author":"Name", "date":"2026-12-23",
  "accent":"1F4E79", "footer":true, "footerText":"Confidential",
  "theme":{"bg":"FFFFFF","cover":"123A5A","accent":"2E75B6","accent2":"D69B2D","text":"1F2937","muted":"6B7280","soft":"F3F6FA","line":"D7DFEA","font":"Calibri"},
  "slides":[
    {"type":"cover","title":"...","subtitle":"...","byline":"Name Â· Date"},
    {"type":"section","eyebrow":"Section 1","title":"Big title","body":"optional"},
    {"type":"bullets","eyebrow":"Overview","title":"Key points","bullets":["**Bold** lead","plain",{"text":"nested","level":1}],"notes":"speaker notes"},
    {"type":"columns","title":"Two columns","columns":[{"heading":"A","bullets":["1"]},{"heading":"B","bullets":["2"]}]},
    {"type":"stats","title":"KPIs","stats":[{"value":"$8.9M","label":"Revenue","delta":"+12%","tone":"good|bad|neutral"}]},
    {"type":"table","title":"Table","headers":["H1","H2"],"rows":[["a","b"]]},
    {"type":"quote","quote":"Text","by":"Name, Title"},
    {"type":"image","title":"Chart","image":"chart.png","caption":"Source: ...","bullets":["point"]},
    {"type":"closing","title":"Thank you","body":"questions@example.com","contact":"Name Â· Role"}
  ]
}
```

Notes: `type` is auto-detected when omitted (`stats`, `quote`, `image`, `columns`, `table`, `bullets`/default). 16:9. Inline `**bold**` in bullets/paragraphs is supported. Keep slide text short; generator auto-sizes but dense slides shrink.

## Workflow

1. Gather content + brand (accent/font) from the user.
2. Write a compact spec (prefer `.md` for prose docs; `.json` for sheets/decks/structured docs). Keep it small.
3. Run the command. Report the output path.
4. If rendering looks off, tweak the spec (shorten text, set widths/column types, adjust image width) and rerun. For docx TOC, tell the user to open in Word and update fields.


