'use strict';
const fs = require('fs');
const path = require('path');
const { fail, hex, truthy, clamp, loadInput, resolveOut, parseJson, imgDims } = require('./common.cjs');
const { parseMarkdown } = require('./md.cjs');

async function buildDocx(input, outArg) {
  const D = require('docx');
  const { text, dir, stem } = loadInput(input);
  let spec = {};
  if (/^\s*\{/.test(text) && !/\.(md|markdown)$/i.test(input)) {
    spec = parseJson(text, input);
  } else {
    const md = parseMarkdown(text);
    spec = Object.assign({}, md.meta, { content: md.blocks });
  }
  if (typeof spec.markdown === 'string' && !spec.content) {
    const md = parseMarkdown(spec.markdown);
    spec = Object.assign({}, md.meta, spec, { content: md.blocks });
    delete spec.markdown;
  }

  const accent = hex(spec.accent || spec.color || '1F4E79', '1F4E79');
  const font = spec.font || 'Calibri';
  const page = String(spec.page || 'A4').toUpperCase();
  const isLetter = page === 'LETTER' || page === 'US';
  const isLegal = page === 'LEGAL';
  const pw = isLetter || isLegal ? 12240 : 11906;
  const ph = isLegal ? 20160 : isLetter ? 15840 : 16838;
  const landscape = truthy(spec.landscape);
  const margin = Math.round((Number(spec.margin) || 1) * 1440);
  const contentWidth = (landscape ? ph : pw) - 2 * margin;
  const blocks = Array.isArray(spec.content) ? spec.content : [];

  const styles = {
    default: {
      document: {
        run: { font, size: 22, color: '1F2937' },
        paragraph: { spacing: { after: 120, line: 276 } },
      },
      title: { run: { font, size: 46, bold: true, color: accent }, paragraph: { spacing: { after: 70 } } },
      heading1: { run: { font, size: 32, bold: true, color: accent }, paragraph: { spacing: { before: 280, after: 110 }, keepNext: true } },
      heading2: { run: { font, size: 26, bold: true, color: '111827' }, paragraph: { spacing: { before: 220, after: 80 }, keepNext: true } },
      heading3: { run: { font, size: 23, bold: true, color: accent }, paragraph: { spacing: { before: 160, after: 60 }, keepNext: true } },
      heading4: { run: { font, size: 22, bold: true, italics: true, color: '111827' }, paragraph: { spacing: { before: 140, after: 40 }, keepNext: true } },
    },
  };

  function levels(kind) {
    const bulletChars = ['\u2022', '\u25e6', '\u25aa', '\u2013'];
    return [0, 1, 2, 3].map(lv => ({
      level: lv,
      format: kind === 'bullet' ? D.LevelFormat.BULLET : D.LevelFormat.DECIMAL,
      text: kind === 'bullet' ? bulletChars[lv] : `%${lv + 1}.`,
      alignment: D.AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 360 + 360 * lv, hanging: 270 } } },
    }));
  }
  const numberingConfig = [{ reference: 'bullets', levels: levels('bullet') }];
  let numSeq = 0;

  function pushText(out, text, fmt) {
    if (!text) return;
    String(text).split('\n').forEach((part, idx) => {
      if (idx > 0) out.push(new D.TextRun({ break: 1 }));
      if (!part) return;
      const o = { text: part };
      if (fmt.bold) o.bold = true;
      if (fmt.italics) o.italics = true;
      if (fmt.size) o.size = fmt.size;
      if (fmt.color) o.color = fmt.color;
      if (fmt.code) {
        o.font = 'Consolas'; o.size = fmt.size || 19;
        o.shading = { type: D.ShadingType.CLEAR, color: 'auto', fill: 'F1F5F9' };
      }
      out.push(new D.TextRun(o));
    });
  }

  function inlineRuns(text, fmt = {}) {
    const out = [];
    const src = String(text == null ? '' : text);
    const re = /(\*\*[\s\S]+?\*\*|__[\s\S]+?__|\*[^*\n]+?\*|`[^`\n]+?`|\[[^\]]+\]\([^)]+\))/g;
    let last = 0, m;
    while ((m = re.exec(src))) {
      if (m.index > last) pushText(out, src.slice(last, m.index), fmt);
      const t = m[0];
      if (t.startsWith('**') || t.startsWith('__')) out.push(...inlineRuns(t.slice(2, -2), { ...fmt, bold: true }));
      else if (t.startsWith('`')) pushText(out, t.slice(1, -1), { ...fmt, code: true });
      else if (t.startsWith('[')) {
        const mm = /^\[([^\]]+)\]\(([^)]+)\)$/.exec(t);
        out.push(new D.ExternalHyperlink({ link: mm[2], children: [new D.TextRun({ text: mm[1], color: accent, underline: { type: D.UnderlineType.SINGLE } })] }));
      } else out.push(...inlineRuns(t.slice(1, -1), { ...fmt, italics: true }));
      last = m.index + t.length;
    }
    if (last < src.length) pushText(out, src.slice(last), fmt);
    return out;
  }

  const ALIGN = { left: D.AlignmentType.LEFT, center: D.AlignmentType.CENTER, right: D.AlignmentType.RIGHT, justify: D.AlignmentType.JUSTIFIED };
  function alignOf(v) { return v ? ALIGN[String(v).toLowerCase()] : undefined; }
  function numLike(v) { return typeof v === 'number' || (typeof v === 'string' && /^-?[\d,]+(\.\d+)?%?$/.test(v.trim())); }

  function tableFrom(t) {
    if (Array.isArray(t)) t = { headers: t[0], rows: t.slice(1) };
    const headers = t.headers || null;
    const rows = t.rows || [];
    const ncols = headers ? headers.length : Math.max(0, ...rows.map(r => (Array.isArray(r) ? r.length : 1)));
    if (!ncols) return new D.Paragraph({ children: [] });
    const weights = Array.isArray(t.widths) && t.widths.length === ncols ? t.widths.map(Number) : Array(ncols).fill(1);
    const wsum = weights.reduce((a, b) => a + (b > 0 ? b : 1), 0) || 1;
    const colW = weights.map(w => Math.round(contentWidth * (w > 0 ? w : 1) / wsum));
    colW[ncols - 1] += contentWidth - colW.reduce((a, b) => a + b, 0);
    const border = { style: D.BorderStyle.SINGLE, size: 4, color: 'D9DEE5' };
    const borders = { top: border, bottom: border, left: border, right: border };
    const aligns = Array.isArray(t.align) ? t.align : [];

    const makeRow = (cells, ri, isHeader) => new D.TableRow({
      tableHeader: isHeader,
      children: Array.from({ length: ncols }, (_, ci) => {
        const val = cells[ci] == null ? '' : cells[ci];
        const a = aligns[ci] || (isHeader ? 'left' : numLike(val) ? 'right' : 'left');
        return new D.TableCell({
          width: { size: colW[ci], type: D.WidthType.DXA },
          verticalAlign: D.VerticalAlign.CENTER,
          margins: { top: 70, bottom: 70, left: 110, right: 110 },
          shading: isHeader
            ? { type: D.ShadingType.CLEAR, color: 'auto', fill: accent }
            : (ri % 2 === 1 ? { type: D.ShadingType.CLEAR, color: 'auto', fill: 'F3F6FA' } : undefined),
          borders,
          children: [new D.Paragraph({
            spacing: { after: 0, line: 240 },
            alignment: alignOf(a),
            children: inlineRuns(val, isHeader ? { bold: true, color: 'FFFFFF' } : {}),
          })],
        });
      }),
    });

    const trs = [];
    if (headers) trs.push(makeRow(headers, 0, true));
    rows.forEach((r, i) => {
      const cells = Array.isArray(r) ? r : (r && typeof r === 'object' ? Object.values(r) : [r]);
      trs.push(makeRow(cells, i, false));
    });
    return new D.Table({
      width: { size: contentWidth, type: D.WidthType.DXA },
      columnWidths: colW,
      layout: D.TableLayoutType.FIXED,
      rows: trs,
    });
  }

  function kvTable(pairs) {
    let list = [];
    if (Array.isArray(pairs)) {
      if (pairs.length && Array.isArray(pairs[0])) list = pairs;
      else if (pairs.length && pairs[0] && typeof pairs[0] === 'object') list = pairs.map(p => [p.key ?? p.k ?? '', p.value ?? p.v ?? '']);
      else list = pairs.map(p => [String(p), '']);
    } else if (pairs && typeof pairs === 'object') list = Object.entries(pairs);
    const w1 = Math.round(contentWidth * 0.3), w2 = contentWidth - w1;
    const none = { style: D.BorderStyle.NONE, size: 0, color: 'FFFFFF' };
    const line = { style: D.BorderStyle.SINGLE, size: 4, color: 'E5E7EB' };
    const rows = list.map(([k, v]) => new D.TableRow({
      children: [
        new D.TableCell({
          width: { size: w1, type: D.WidthType.DXA }, verticalAlign: D.VerticalAlign.CENTER,
          shading: { type: D.ShadingType.CLEAR, color: 'auto', fill: 'F3F6FA' },
          borders: { top: line, bottom: line, left: none, right: none },
          margins: { top: 80, bottom: 80, left: 120, right: 100 },
          children: [new D.Paragraph({ spacing: { after: 0, line: 240 }, children: inlineRuns(k, { bold: true, color: '374151' }) })],
        }),
        new D.TableCell({
          width: { size: w2, type: D.WidthType.DXA }, verticalAlign: D.VerticalAlign.CENTER,
          borders: { top: line, bottom: line, left: none, right: none },
          margins: { top: 80, bottom: 80, left: 120, right: 100 },
          children: [new D.Paragraph({ spacing: { after: 0, line: 240 }, children: inlineRuns(v) })],
        }),
      ],
    }));
    return new D.Table({ width: { size: contentWidth, type: D.WidthType.DXA }, columnWidths: [w1, w2], layout: D.TableLayoutType.FIXED, rows });
  }

  function calloutTable(text) {
    const none = { style: D.BorderStyle.NONE, size: 0, color: 'FFFFFF' };
    return new D.Table({
      width: { size: contentWidth, type: D.WidthType.DXA },
      columnWidths: [contentWidth],
      layout: D.TableLayoutType.FIXED,
      rows: [new D.TableRow({
        children: [new D.TableCell({
          width: { size: contentWidth, type: D.WidthType.DXA },
          shading: { type: D.ShadingType.CLEAR, color: 'auto', fill: 'EEF3F9' },
          borders: { top: none, bottom: none, right: none, left: { style: D.BorderStyle.SINGLE, size: 24, color: accent } },
          margins: { top: 120, bottom: 120, left: 170, right: 160 },
          children: [new D.Paragraph({ spacing: { after: 0, line: 260 }, children: inlineRuns(text) })],
        })],
      })],
    });
  }

  function imageBlock(b) {
    const p = path.isAbsolute(String(b.image)) ? String(b.image) : path.resolve(dir, String(b.image));
    if (!fs.existsSync(p)) fail('image not found: ' + p);
    const buf = fs.readFileSync(p);
    const dims = imgDims(buf);
    if (!dims) fail('unsupported image (use png/jpg/gif/bmp): ' + p);
    const maxW = Math.floor(contentWidth / 15);
    let w = Math.round(Number(b.width) || Math.min(dims.w, maxW));
    if (!(w > 0)) w = maxW;
    w = Math.min(w, maxW);
    const h = Math.max(1, Math.round(w * dims.h / dims.w));
    const out = [new D.Paragraph({
      alignment: D.AlignmentType.CENTER,
      spacing: { before: 100, after: b.caption ? 40 : 140 },
      children: [new D.ImageRun({ type: dims.type, data: buf, transformation: { width: w, height: h }, altText: { name: b.caption || 'image', description: b.caption || '', title: b.caption || '' } })],
    })];
    if (b.caption) out.push(new D.Paragraph({ alignment: D.AlignmentType.CENTER, spacing: { after: 160 }, children: [new D.TextRun({ text: String(b.caption), size: 18, italics: true, color: '6B7280' })] }));
    return out;
  }

  function tocBlock() {
    return new D.TableOfContents('Contents', { hyperlink: true, headingStyleRange: '1-3' });
  }

  const children = [];
  if (spec.title) {
    children.push(new D.Paragraph({ heading: D.HeadingLevel.TITLE, children: [new D.TextRun(String(spec.title))] }));
    if (spec.subtitle) children.push(new D.Paragraph({ spacing: { after: 160 }, children: [new D.TextRun({ text: String(spec.subtitle), size: 26, color: '4B5563' })] }));
    const meta = [spec.author, spec.date].filter(Boolean).join('  \u00b7  ');
    if (meta) children.push(new D.Paragraph({ spacing: { after: 180 }, children: [new D.TextRun({ text: meta, size: 19, color: '6B7280' })] }));
    children.push(new D.Paragraph({ spacing: { after: 240, line: 120 }, border: { bottom: { style: D.BorderStyle.SINGLE, size: 12, color: accent, space: 4 } }, children: [new D.TextRun({ text: '', size: 2 })] }));
  }
  if (truthy(spec.toc)) {
    children.push(tocBlock());
    if (spec.toc_pagebreak !== false) children.push(new D.Paragraph({ children: [new D.PageBreak()] }));
  }

  for (const raw of blocks) {
    if (raw == null) continue;
    const b = typeof raw === 'string' ? { p: raw } : raw;
    const headingKey = ['h1', 'h2', 'h3', 'h4'].find(k => b[k] != null);
    if (headingKey) {
      children.push(new D.Paragraph({ heading: D.HeadingLevel['HEADING_' + headingKey[1]], children: inlineRuns(b[headingKey]) }));
    } else if (b.title != null) {
      children.push(new D.Paragraph({ heading: D.HeadingLevel.TITLE, children: [new D.TextRun(String(b.title))] }));
    } else if (b.subtitle != null) {
      children.push(new D.Paragraph({ spacing: { after: 160 }, children: [new D.TextRun({ text: String(b.subtitle), size: 26, color: '4B5563' })] }));
    } else if (b.p != null) {
      children.push(new D.Paragraph({ alignment: alignOf(b.align), children: inlineRuns(b.p) }));
    } else if (Array.isArray(b.bullets)) {
      for (const it of b.bullets) {
        const o = it && typeof it === 'object' ? it : { text: it };
        children.push(new D.Paragraph({ numbering: { reference: 'bullets', level: clamp(Number(o.level) || 0, 0, 3) }, children: inlineRuns(o.text ?? '') }));
      }
    } else if (Array.isArray(b.numbers)) {
      const ref = 'num' + (++numSeq);
      numberingConfig.push({ reference: ref, levels: levels('number') });
      for (const it of b.numbers) {
        const o = it && typeof it === 'object' ? it : { text: it };
        children.push(new D.Paragraph({ numbering: { reference: ref, level: clamp(Number(o.level) || 0, 0, 3) }, children: inlineRuns(o.text ?? '') }));
      }
    } else if (b.table != null) {
      children.push(tableFrom(b.table));
    } else if (b.kv != null) {
      children.push(kvTable(b.kv));
    } else if (b.callout != null) {
      children.push(calloutTable(b.callout));
    } else if (b.quote != null) {
      children.push(new D.Paragraph({
        border: { left: { style: D.BorderStyle.SINGLE, size: 18, color: accent, space: 10 } },
        indent: { left: 260 }, spacing: { before: 80, after: 140 },
        children: inlineRuns(b.quote, { italics: true, color: '374151' }),
      }));
    } else if (b.code != null) {
      const lines = String(b.code).replace(/\r\n?/g, '\n').split('\n');
      lines.forEach((ln, li) => children.push(new D.Paragraph({
        shading: { type: D.ShadingType.CLEAR, color: 'auto', fill: 'F6F8FA' },
        spacing: { before: li === 0 ? 80 : 0, after: li === lines.length - 1 ? 140 : 0, line: 240 },
        indent: { left: 180, right: 140 },
        children: [new D.TextRun({ text: ln || ' ', font: 'Consolas', size: 19, color: '1F2937' })],
      })));
    } else if (b.pagebreak) {
      children.push(new D.Paragraph({ children: [new D.PageBreak()] }));
    } else if (b.image != null) {
      children.push(...imageBlock(b));
    } else if (b.divider) {
      children.push(new D.Paragraph({ spacing: { before: 80, after: 160, line: 120 }, border: { bottom: { style: D.BorderStyle.SINGLE, size: 6, color: 'D9DEE5', space: 1 } }, children: [new D.TextRun({ text: '', size: 2 })] }));
    } else if (b.spacer) {
      children.push(new D.Paragraph({ children: [], spacing: { after: 140 } }));
    } else if (b.toc) {
      children.push(tocBlock());
    }
  }
  if (!children.length) children.push(new D.Paragraph({ children: [] }));

  const section = {
    properties: {
      page: {
        size: { width: pw, height: ph, orientation: landscape ? D.PageOrientation.LANDSCAPE : D.PageOrientation.PORTRAIT },
        margin: { top: margin, bottom: margin, left: margin, right: margin },
      },
    },
    children,
  };

  if (spec.header) {
    section.headers = {
      default: new D.Header({
        children: [new D.Paragraph({
          alignment: D.AlignmentType.RIGHT,
          spacing: { after: 0 },
          border: { bottom: { style: D.BorderStyle.SINGLE, size: 4, color: 'D9DEE5', space: 4 } },
          children: [new D.TextRun({ text: String(spec.header), size: 17, color: '8A94A6' })],
        })],
      }),
    };
  }

  const footerLeft = typeof spec.footer === 'string' ? spec.footer : '';
  const pageNums = spec.page_numbers !== false;
  if (footerLeft || pageNums) {
    const runs = [];
    if (footerLeft) runs.push(new D.TextRun({ text: footerLeft, size: 17, color: '8A94A6', font }));
    if (pageNums) {
      if (footerLeft) runs.push(new D.TextRun({ children: [new D.Tab(), 'Page ', D.PageNumber.CURRENT, ' of ', D.PageNumber.TOTAL_PAGES], size: 17, color: '8A94A6', font }));
      else runs.push(new D.TextRun({ children: ['Page ', D.PageNumber.CURRENT, ' of ', D.PageNumber.TOTAL_PAGES], size: 17, color: '8A94A6', font }));
    }
    section.footers = {
      default: new D.Footer({
        children: [new D.Paragraph({
          spacing: { before: 0, after: 0 },
          alignment: footerLeft && pageNums ? undefined : (pageNums ? D.AlignmentType.CENTER : D.AlignmentType.LEFT),
          tabs: footerLeft && pageNums ? [{ type: D.TabStopType.RIGHT, position: contentWidth }] : undefined,
          children: runs,
        })],
      }),
    };
  }

  const doc = new D.Document({
    creator: spec.author || 'OpenCode',
    title: spec.title || stem,
    description: spec.subtitle || '',
    styles,
    numbering: { config: numberingConfig },
    sections: [section],
  });

  const out = resolveOut({ outArg, spec, dir, stem, ext: 'docx' });
  const buf = await D.Packer.toBuffer(doc);
  fs.writeFileSync(out, buf);
  console.log('OK ' + out);
}

module.exports = { buildDocx };
