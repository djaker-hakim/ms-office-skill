'use strict';
const fs = require('fs');
const path = require('path');
const { fail, hex, truthy, clamp, loadInput, resolveOut, parseJson, imgDims } = require('./common.cjs');

async function buildPptx(input, outArg) {
  const PptxGenJS = require('pptxgenjs');
  const { text, dir, stem } = loadInput(input);
  const spec = parseJson(text, input);
  const out = resolveOut({ outArg, spec, dir, stem, ext: 'pptx' });

  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_16x9';
  pptx.author = spec.author || 'OpenCode';
  pptx.title = spec.title || stem;
  pptx.subject = spec.subtitle || '';

  const T = spec.theme || {};
  const theme = {
    bg: hex(T.bg, 'FFFFFF'),
    cover: hex(T.cover || T.dark, '13315C'),
    accent: hex(T.accent || spec.accent, '1F4E79'),
    accent2: hex(T.accent2 || spec.accent2, 'E0A526'),
    title: hex(T.title, '1B2A41'),
    text: hex(T.text, '333F4F'),
    muted: hex(T.muted, '6B7280'),
    soft: hex(T.soft, 'F4F6F9'),
    line: hex(T.line, 'DCE3EA'),
    font: T.font || spec.font || 'Calibri',
  };
  pptx.theme = { headFontFace: theme.font, bodyFontFace: theme.font };

  const H = 5.625;
  const showFooter = spec.footer !== false;
  const footerLeft = spec.footerText != null ? String(spec.footerText) : String(spec.title || '');
  let slides = Array.isArray(spec.slides) ? spec.slides.slice() : [];
  if (spec.cover) slides.unshift(Object.assign({ type: 'cover' }, spec.cover));
  if (!slides.length) slides = [{ type: 'cover', title: spec.title || stem, subtitle: spec.subtitle || '', author: spec.author || '' }];
  const total = slides.length;

  function bar(slide, x, y, w, h, color) {
    slide.addShape(pptx.ShapeType.rect, { x, y, w, h, fill: { color }, line: { color, width: 0 } });
  }

  function chrome(slide, title, pageNo) {
    slide.background = { color: theme.bg };
    bar(slide, 0, 0, 0.12, H, theme.accent);
    if (title) {
      const len = String(title).length;
      slide.addText(String(title), {
        x: 0.6, y: 0.3, w: 8.8, h: 0.8, fontFace: theme.font,
        fontSize: len > 75 ? 22 : len > 50 ? 25 : 28, bold: true, color: theme.title,
        align: 'left', valign: 'middle', margin: 0, fit: 'shrink',
      });
      bar(slide, 0.62, 1.16, 1.05, 0.055, theme.accent2);
    }
    if (showFooter) {
      bar(slide, 0.6, 5.235, 8.8, 0.012, theme.line);
      if (footerLeft) slide.addText(footerLeft, { x: 0.6, y: 5.28, w: 6.6, h: 0.24, fontSize: 8.5, color: theme.muted, fontFace: theme.font, margin: 0, valign: 'middle' });
      if (pageNo) slide.addText(pageNo, { x: 8.0, y: 5.28, w: 1.4, h: 0.24, fontSize: 8.5, color: theme.muted, fontFace: theme.font, align: 'right', margin: 0, valign: 'middle' });
    }
  }

  function bulletsSize(items, box, compact) {
    for (let size = compact ? 16 : 20; size >= 11; size--) {
      let need = 0;
      for (const it of items) {
        const o = it && typeof it === 'object' ? it : { text: it };
        const lvl = clamp(Number(o.level) || 0, 0, 3);
        const fs = lvl === 0 ? size : Math.max(11, size - 3);
        const cpl = Math.max(16, (box.w * 72) / (fs * 0.52) - lvl * 4);
        const lines = String(o.text ?? '').split('\n').reduce((a, ln) => a + Math.max(1, Math.ceil(ln.length / cpl)), 0);
        need += lines * fs * 1.24 + (lvl === 0 ? 8 : 4);
      }
      if (need <= box.h * 72 - 2) return size;
    }
    return 11;
  }

  // "**bold**" -> run list; single backticks are stripped
  function richSegs(text) {
    const src = String(text == null ? '' : text).replace(/`([^`]+)`/g, '$1');
    const marks = src.match(/\*\*/g);
    if (!marks || marks.length % 2 !== 0) return src ? [{ text: src, bold: false }] : [];
    const out = [];
    src.split('**').forEach((seg, i) => { if (seg) out.push({ text: seg, bold: i % 2 === 1 }); });
    return out;
  }

  function addBullets(slide, items, box, opts = {}) {
    const list = (Array.isArray(items) ? items : [items]).map(it => (it && typeof it === 'object' ? it : { text: String(it) }));
    if (!list.length) return;
    const base = opts.size || bulletsSize(list, box, opts.compact);
    const gap = opts.compact ? 4 : 9;
    const objs = [];
    for (const it of list) {
      const lvl = clamp(Number(it.level) || 0, 0, 3);
      const fs = lvl === 0 ? base : Math.max(11, base - 3);
      const color = it.color ? hex(it.color, theme.text) : (lvl === 0 ? theme.text : theme.muted);
      const segs = richSegs(it.text);
      if (!segs.length) segs.push({ text: '', bold: false });
      segs.forEach((seg, si) => {
        const o = { fontSize: fs, color, bold: !!it.bold || seg.bold };
        if (si === 0) {
          o.bullet = { code: lvl === 0 ? '25CF' : '25CB' };
          o.indentLevel = lvl;
          o.align = 'left';
        }
        if (si === segs.length - 1) {
          o.breakLine = true;
          o.paraSpaceAfter = lvl === 0 ? gap : 3;
          o.paraSpaceBefore = 0;
        }
        objs.push({ text: seg.text, options: o });
      });
    }
    slide.addText(objs, { x: box.x, y: box.y, w: box.w, h: box.h, fontFace: theme.font, valign: 'top', margin: 0, fit: 'shrink', lineSpacingMultiple: 1.05 });
  }

  function addParas(slide, text, box, opts = {}) {
    const parts = (Array.isArray(text) ? text.map(String) : String(text).split(/\n\s*\n/)).map(s => s.trim()).filter(Boolean);
    if (!parts.length) return;
    const size = opts.size || 18;
    const objs = [];
    for (const p of parts) {
      const segs = richSegs(p);
      if (!segs.length) continue;
      segs.forEach((seg, si) => {
        const o = { fontSize: size, color: opts.color || theme.text, bold: !!opts.bold || seg.bold };
        if (si === 0) o.align = opts.align || 'left';
        if (si === segs.length - 1) {
          o.breakLine = true;
          o.paraSpaceAfter = opts.gap == null ? 10 : opts.gap;
        }
        objs.push({ text: seg.text, options: o });
      });
    }
    if (!objs.length) return;
    slide.addText(objs, { x: box.x, y: box.y, w: box.w, h: box.h, fontFace: theme.font, valign: opts.valign || 'top', margin: 0, fit: 'shrink', lineSpacingMultiple: 1.1 });
  }

  function addCover(slide, s) {
    slide.background = { color: hex(s.bg || theme.cover, theme.cover) };
    slide.addShape(pptx.ShapeType.ellipse, { x: 7.15, y: -1.35, w: 4.3, h: 4.3, fill: { color: theme.accent2, transparency: 86 }, line: { color: theme.accent2, transparency: 100 } });
    slide.addShape(pptx.ShapeType.ellipse, { x: 8.15, y: 3.7, w: 2.5, h: 2.5, fill: { color: 'FFFFFF', transparency: 93 }, line: { color: 'FFFFFF', transparency: 100 } });
    bar(slide, 0.85, 1.32, 1.15, 0.07, theme.accent2);
    const title = String(s.title || spec.title || '');
    slide.addText(title, { x: 0.85, y: 1.58, w: 8.0, h: 1.6, fontFace: theme.font, fontSize: title.length > 60 ? 34 : 42, bold: true, color: 'FFFFFF', valign: 'middle', margin: 0, fit: 'shrink' });
    if (s.subtitle) slide.addText(String(s.subtitle), { x: 0.85, y: 3.36, w: 7.3, h: 0.9, fontFace: theme.font, fontSize: 20, color: 'C9D8EA', valign: 'top', margin: 0, fit: 'shrink' });
    const meta = [s.author || spec.author, s.date || spec.date].filter(Boolean).join('   |   ');
    if (meta) slide.addText(meta, { x: 0.85, y: 4.72, w: 7.5, h: 0.32, fontFace: theme.font, fontSize: 12, color: 'A9BCD3', margin: 0 });
  }

  function addSection(slide, s) {
    slide.background = { color: hex(s.bg || theme.cover, theme.cover) };
    if (s.eyebrow) slide.addText(String(s.eyebrow).toUpperCase(), { x: 0.85, y: 1.68, w: 7.2, h: 0.34, fontSize: 11, bold: true, color: theme.accent2, fontFace: theme.font, charSpacing: 2, margin: 0 });
    bar(slide, 0.85, 2.16, 1.15, 0.07, theme.accent2);
    slide.addText(String(s.title || ''), { x: 0.85, y: 2.38, w: 8.1, h: 1.05, fontSize: 36, bold: true, color: 'FFFFFF', fontFace: theme.font, valign: 'top', margin: 0, fit: 'shrink' });
    if (s.subtitle) slide.addText(String(s.subtitle), { x: 0.85, y: 3.5, w: 7.6, h: 0.75, fontSize: 18, color: 'C9D8EA', fontFace: theme.font, valign: 'top', margin: 0, fit: 'shrink' });
  }

  function addClosing(slide, s) {
    slide.background = { color: hex(s.bg || theme.cover, theme.cover) };
    bar(slide, 4.47, 1.86, 1.06, 0.07, theme.accent2);
    slide.addText(String(s.title || 'Thank You'), { x: 0.8, y: 2.08, w: 8.4, h: 1.05, fontSize: 38, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle', fontFace: theme.font, margin: 0, fit: 'shrink' });
    if (s.subtitle) slide.addText(String(s.subtitle), { x: 1.2, y: 3.24, w: 7.6, h: 0.7, fontSize: 18, color: 'C9D8EA', align: 'center', valign: 'top', fontFace: theme.font, margin: 0, fit: 'shrink' });
  }

  function addBulletsSlide(slide, s, page) {
    chrome(slide, s.title, page);
    if (s.text && s.bullets) {
      addParas(slide, s.text, { x: 0.6, y: 1.4, w: 8.8, h: 0.66 }, { size: 15, color: theme.muted, gap: 0 });
      addBullets(slide, s.bullets, { x: 0.6, y: 2.12, w: 8.8, h: 2.95 });
    } else if (s.bullets) {
      addBullets(slide, s.bullets, { x: 0.6, y: 1.45, w: 8.8, h: 3.6 });
    } else if (s.text) {
      addParas(slide, s.text, { x: 0.6, y: 1.45, w: 8.8, h: 3.6 }, { size: s.big ? 26 : 18, align: s.center ? 'center' : 'left', valign: s.center ? 'middle' : 'top', color: s.muted ? theme.muted : theme.text, bold: !!s.bold, gap: 12 });
    }
  }

  function addColumnsSlide(slide, s, page) {
    chrome(slide, s.title, page);
    const secs = (s.sections || []).slice(0, 4);
    const n = Math.max(1, secs.length);
    const gap = 0.22, cw = (8.8 - gap * (n - 1)) / n;
    secs.forEach((sec, i) => {
      const x = 0.6 + i * (cw + gap);
      slide.addShape(pptx.ShapeType.roundRect, { x, y: 1.42, w: cw, h: 3.62, fill: { color: theme.soft }, line: { color: theme.line, width: 0.75 }, rectRadius: 0.05 });
      bar(slide, x + 0.22, 1.64, 0.46, 0.05, theme.accent2);
      slide.addText(String(sec.heading || ''), { x: x + 0.22, y: 1.76, w: cw - 0.44, h: 0.45, fontSize: n >= 3 ? 15 : 17, bold: true, color: theme.accent, fontFace: theme.font, margin: 0, valign: 'middle', fit: 'shrink' });
      const box = { x: x + 0.15, y: 2.3, w: cw - 0.3, h: 2.58 };
      const items = sec.bullets || sec.text || [];
      if (Array.isArray(items)) addBullets(slide, items, box, { compact: true });
      else addParas(slide, String(items), box, { size: n >= 3 ? 12 : 14, gap: 6 });
    });
  }

  function addStatsSlide(slide, s, page) {
    chrome(slide, s.title, page);
    const stats = (s.stats || []).slice(0, 4);
    const n = Math.max(1, stats.length);
    const gap = 0.24, cw = (8.8 - gap * (n - 1)) / n;
    if (s.text) addParas(slide, s.text, { x: 0.6, y: 1.36, w: 8.8, h: 0.38 }, { size: 13, color: theme.muted, gap: 0 });
    stats.forEach((st, i) => {
      const x = 0.6 + i * (cw + gap);
      slide.addShape(pptx.ShapeType.roundRect, { x, y: 1.76, w: cw, h: 2.42, fill: { color: theme.soft }, line: { color: theme.line, width: 0.75 }, rectRadius: 0.05 });
      bar(slide, x + cw / 2 - 0.24, 1.98, 0.48, 0.05, theme.accent2);
      const val = String(st.value ?? st.v ?? '');
      slide.addText(val, { x: x + 0.1, y: 2.14, w: cw - 0.2, h: 0.8, fontSize: val.length > 8 ? 26 : 34, bold: true, color: hex(st.color, theme.accent), fontFace: theme.font, align: 'center', valign: 'middle', margin: 0, fit: 'shrink' });
      slide.addText(String(st.label ?? st.l ?? ''), { x: x + 0.14, y: 2.98, w: cw - 0.28, h: 0.62, fontSize: 13, color: theme.text, fontFace: theme.font, align: 'center', valign: 'top', margin: 0, fit: 'shrink' });
      if (st.sub) slide.addText(String(st.sub), { x: x + 0.14, y: 3.66, w: cw - 0.28, h: 0.34, fontSize: 10, color: theme.muted, fontFace: theme.font, align: 'center', valign: 'middle', margin: 0 });
    });
  }

  function addTableSlide(slide, s, page) {
    chrome(slide, s.title, page);
    const t = (s.table && typeof s.table === 'object' && !Array.isArray(s.table) && (s.table.headers || s.table.rows)) ? s.table : s;
    const headers = (t.headers || []).map(String);
    const rows = (t.rows || []).map(r => (Array.isArray(r) ? r : (headers.length ? headers.map(h => (r || {})[h]) : Object.values(r || {}))));
    const ncols = Math.max(headers.length, ...rows.map(r => r.length), 1);
    const wTotal = 8.8;
    let colW;
    if (Array.isArray(t.widths) && t.widths.length === ncols) {
      const sum = t.widths.reduce((a, b) => a + (Number(b) || 0), 0) || 1;
      colW = t.widths.map(w => +(wTotal * (Number(w) || 0) / sum).toFixed(3));
    } else {
      const weights = [];
      for (let c = 0; c < ncols; c++) {
        let mx = (headers[c] || '').length;
        rows.forEach(r => String(r[c] ?? '').split('\n').forEach(x => { mx = Math.max(mx, x.length); }));
        weights.push(clamp(mx, 6, 32));
      }
      const sum = weights.reduce((a, b) => a + b, 0) || 1;
      colW = weights.map(w => +(wTotal * w / sum).toFixed(3));
    }
    const totalRows = rows.length + (headers.length ? 1 : 0);
    const fs = totalRows > 12 ? 9.5 : totalRows > 9 ? 10.5 : totalRows > 6 ? 12 : 13;
    const aligns = Array.isArray(t.align) ? t.align : [];
    const trs = [];
    if (headers.length) {
      trs.push(headers.map((h, c) => ({ text: h, options: { bold: true, color: 'FFFFFF', fill: { color: theme.accent }, align: aligns[c] || 'left' } })));
    }
    rows.forEach((r, ri) => trs.push(Array.from({ length: ncols }, (_, c) => {
      const v = r[c] == null ? '' : r[c];
      const isNum = typeof v === 'number';
      return { text: String(v), options: { color: theme.text, fill: { color: ri % 2 === 1 ? theme.soft : theme.bg }, align: aligns[c] || (isNum && c > 0 ? 'right' : 'left') } };
    })));
    slide.addTable(trs, { x: 0.6, y: 1.45, w: wTotal, colW, fontSize: fs, fontFace: theme.font, color: theme.text, border: { type: 'solid', color: theme.line, pt: 0.75 }, valign: 'middle', margin: 5, autoPage: false });
  }

  function addQuoteSlide(slide, s) {
    slide.background = { color: theme.soft };
    bar(slide, 0, 0, 0.12, H, theme.accent);
    slide.addText('\u201C', { x: 0.85, y: 0.55, w: 1.3, h: 1.2, fontSize: 96, bold: true, color: theme.accent2, fontFace: 'Georgia', margin: 0 });
    const q = String(s.quote || '');
    slide.addText(q, { x: 1.25, y: 1.4, w: 7.55, h: 2.35, fontSize: q.length > 220 ? 19 : q.length > 120 ? 23 : 27, italic: true, color: theme.title, fontFace: 'Georgia', valign: 'middle', margin: 0, fit: 'shrink', lineSpacingMultiple: 1.12 });
    const by = s.author || s.by;
    if (by) slide.addText('\u2014 ' + by, { x: 1.25, y: 3.95, w: 7.4, h: 0.4, fontSize: 14, color: theme.muted, fontFace: theme.font, margin: 0 });
    bar(slide, 8.75, 5.12, 0.65, 0.055, theme.accent);
  }

  function addImageSlide(slide, s, page) {
    chrome(slide, s.title, page);
    const p = path.isAbsolute(String(s.image)) ? String(s.image) : path.resolve(dir, String(s.image));
    if (!fs.existsSync(p)) fail('image not found: ' + p);
    const dims = imgDims(fs.readFileSync(p));
    if (!dims) fail('unsupported image (use png/jpg/gif/bmp): ' + p);
    const hasText = !!(s.bullets || s.text);
    let box;
    if (hasText) {
      addBullets(slide, s.bullets || [String(s.text)], { x: 0.6, y: 1.48, w: 4.0, h: 3.45 }, { size: 15 });
      box = { x: 4.85, y: 1.45, w: 4.55, h: s.caption ? 3.15 : 3.55 };
    } else {
      box = { x: 0.6, y: 1.45, w: 8.8, h: s.caption ? 3.15 : 3.55 };
    }
    const sc = Math.min(box.w / dims.w, box.h / dims.h);
    const w = dims.w * sc, h = dims.h * sc;
    const x = box.x + (box.w - w) / 2, y = box.y + (box.h - h) / 2;
    slide.addShape(pptx.ShapeType.rect, { x: x - 0.04, y: y - 0.04, w: w + 0.08, h: h + 0.08, fill: { color: 'FFFFFF', transparency: 100 }, line: { color: theme.line, width: 0.75 } });
    slide.addImage({ path: p, x, y, w, h });
    if (s.caption) slide.addText(String(s.caption), { x: 0.6, y: Math.min(4.76, box.y + box.h + 0.05), w: 8.8, h: 0.3, fontSize: 10, italic: true, color: theme.muted, align: 'center', fontFace: theme.font, margin: 0 });
  }

  function addBlankSlide(slide, s) {
    slide.background = { color: hex(s.bg || theme.bg, theme.bg) };
    if (s.title) slide.addText(String(s.title), { x: 0.6, y: 0.45, w: 8.8, h: 0.8, fontSize: 26, bold: true, color: theme.title, fontFace: theme.font, margin: 0 });
    if (s.text) addParas(slide, s.text, { x: 0.6, y: 1.4, w: 8.8, h: 3.5 }, { size: 18 });
  }

  slides.forEach((s, idx) => {
    const slide = pptx.addSlide();
    const page = `${idx + 1} / ${total}`;
    let type = s.type ? String(s.type).toLowerCase() : '';
    if (!type) {
      if (s.quote) type = 'quote';
      else if (s.stats) type = 'stats';
      else if (s.table) type = 'table';
      else if (s.sections) type = 'columns';
      else if (s.image) type = 'image';
      else if (s.bullets || s.text) type = 'bullets';
      else if (idx === 0 && (s.title || s.subtitle)) type = 'cover';
      else if (s.subtitle) type = 'closing';
      else type = 'bullets';
    }
    if (type === 'cover' || type === 'title') addCover(slide, s);
    else if (type === 'section' || type === 'divider') addSection(slide, s);
    else if (type === 'closing' || type === 'end') addClosing(slide, s);
    else if (type === 'quote' || type === 'statement') addQuoteSlide(slide, s);
    else if (type === 'stats' || type === 'kpi') addStatsSlide(slide, s, page);
    else if (type === 'table') addTableSlide(slide, s, page);
    else if (type === 'columns' || type === 'two-col' || type === 'grid') addColumnsSlide(slide, s, page);
    else if (type === 'image' || type === 'picture') addImageSlide(slide, s, page);
    else if (type === 'bullets' || type === 'content') addBulletsSlide(slide, s, page);
    else if (type === 'blank') addBlankSlide(slide, s);
    else fail('unknown slide type: ' + s.type);
    if (s.notes) slide.addNotes(String(s.notes));
  });

  await pptx.writeFile({ fileName: out });
  console.log('OK ' + out + ' (' + total + ' slides)');
}

module.exports = { buildPptx };


