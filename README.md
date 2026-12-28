# ms-office-skill

An OpenCode skill that generates **.docx**, **.xlsx**, and **.pptx** files from a compact spec (JSON, or Markdown for DOCX).

The goal is low token usage: the model writes a small spec describing content/structure, and the skill handles Office layout and styling.

## Requirements

- Node.js 18+ (tested with Node 24)
- Dependencies are included in `node_modules/` in this copy. If missing, run:

```powershell
npm install
```

## Usage

Run the CLI from the spec's directory (or pass absolute paths):

```powershell
node ./scripts/office.cjs docx spec.md  -o out.docx
node ./scripts/office.cjs xlsx spec.json -o out.xlsx
node ./scripts/office.cjs pptx spec.json -o out.pptx
```

- `docx` input: `.md` / `.markdown` (preferred for prose) or `.json`
- `xlsx` / `pptx` input: `.json`
- Output: `-o/--out/--output`, or the spec's `out`/`output` field, otherwise `<spec-name>.<ext>` next to the spec
- Images: local path (relative to the spec file), or data/URL. Supported: png/jpg/gif/bmp

## Spec formats (quick reference)

### DOCX (Markdown)

```md
---
title: Project Status Report
subtitle: Q4 2026
author: Alex Morgan
accent: 1F4E79
page_numbers: true
---

# Summary
Project is **on track**.

## Milestones
| Milestone | Owner | Status |
| --- | --- | --- |
| Beta launch | Sam | Done |
```

### XLSX (JSON)

```json
{
  "accent": "1F4E79",
  "sheets": [
    {
      "name": "Budget",
      "columns": [
        { "header": "Category", "key": "category", "type": "text" },
        { "header": "Planned", "key": "planned", "type": "currency" },
        { "header": "Actual", "key": "actual", "type": "currency" }
      ],
      "rows": [
        { "category": "Engineering", "planned": 250000, "actual": 238000 }
      ],
      "totals": true,
      "autofilter": true,
      "freeze": true
    }
  ]
}
```

### PPTX (JSON)

```json
{
  "title": "Product Pitch",
  "accent": "1F4E79",
  "slides": [
    { "type": "cover", "title": "Project Atlas", "subtitle": "A simpler way to run operations" },
    { "type": "bullets", "title": "Problem", "bullets": ["Manual reporting", "**Slow** updates"] },
    { "type": "stats", "title": "Impact", "stats": [{ "value": "32%", "label": "Faster response" }] },
    { "type": "closing", "title": "Thank you", "body": "Questions?" }
  ]
}
```

See `SKILL.md` for the full spec reference.

## Project structure

```text
ms-office-skill/
  SKILL.md          # OpenCode skill definition + full spec reference
  README.md
  package.json
  scripts/
    office.cjs      # CLI dispatcher
    common.cjs      # shared helpers
    md.cjs          # Markdown -> DOCX blocks parser
    docx.cjs        # DOCX builder
    xlsx.cjs        # XLSX builder
    pptx.cjs        # PPTX builder
```

## Notes

- XLSX charts are not generated (exceljs limitation); include chart data as tables.
- DOCX `toc: true` creates a Word TOC field; open in Word and update fields to populate page numbers.
- PPTX supports inline `**bold**` in bullets/paragraphs and auto-sizes dense slides.
