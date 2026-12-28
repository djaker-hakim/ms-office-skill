'use strict';
// Minimal markdown -> docx block list. Frontmatter is optional YAML-ish `key: value`.
// Supported: # headings, paragraphs, **bold** *italic* `code` [links](url),
// - bullets (nested by indent), 1. numbers, > quotes, ``` code fences, pipe tables,
// ![caption](image.png), --- page break.

function parseFrontmatter(md) {
  const meta = {};
  const m = /^---\r?\n([\s\S]*?)\r?\n---[ \t]*(?:\r?\n|$)/.exec(md);
  if (!m) return { meta, body: md };
  for (const line of m[1].split(/\r?\n/)) {
    const kv = /^\s*([A-Za-z_][\w-]*)\s*:\s*(.*?)\s*$/.exec(line);
    if (!kv) continue;
    let v = kv[2];
    if ((v.startsWith('"') && v.endsWith('"')) || (v.startsWith("'") && v.endsWith("'"))) v = v.slice(1, -1);
    meta[kv[1]] = v;
  }
  return { meta, body: md.slice(m[0].length) };
}

function splitRow(line) {
  let s = line.trim();
  if (s.startsWith('|')) s = s.slice(1);
  if (s.endsWith('|') && !s.endsWith('\\|')) s = s.slice(0, -1);
  return s.split(/(?<!\\)\|/).map(c => c.replace(/\\\|/g, '|').trim());
}

function isTableStart(lines, i) {
  if (i + 1 >= lines.length) return false;
  if (!lines[i].includes('|')) return false;
  const sep = lines[i + 1].trim();
  if (!/^\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?$/.test(sep)) return false;
  return sep.includes('|') || lines[i].trim().startsWith('|');
}

function isHr(l) {
  return /^\s{0,3}([-*_])(\s*\1){2,}\s*$/.test(l);
}

function isBlockStart(lines, i) {
  const l = lines[i];
  if (l.trim() === '') return true;
  if (/^\s{0,3}#{1,6}\s+/.test(l)) return true;
  if (/^\s{0,3}```/.test(l)) return true;
  if (isHr(l)) return true;
  if (/^\s*[-*+]\s+/.test(l)) return true;
  if (/^\s*\d+[.)]\s+/.test(l)) return true;
  if (/^\s{0,3}>\s?/.test(l)) return true;
  if (/^\s*!\[[^\]]*\]\([^)]+\)\s*$/.test(l)) return true;
  if (isTableStart(lines, i)) return true;
  return false;
}

function parseMarkdown(md) {
  const { meta, body } = parseFrontmatter(md);
  const lines = body.replace(/\r\n?/g, '\n').split('\n');
  const blocks = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i];

    if (line.trim() === '') { i++; continue; }

    // fenced code
    if (/^\s{0,3}```/.test(line)) {
      const buf = [];
      i++;
      while (i < lines.length && !/^\s{0,3}```\s*$/.test(lines[i])) buf.push(lines[i++]);
      if (i < lines.length) i++;
      const ind = Math.min(...buf.filter(l => l.trim()).map(l => l.match(/^\s*/)[0].length), 999);
      blocks.push({ code: buf.map(l => l.slice(Math.min(ind, 999) === 999 ? 0 : ind)).join('\n') });
      continue;
    }

    // heading
    let m = /^\s{0,3}(#{1,6})\s+(.*?)\s*#*\s*$/.exec(line);
    if (m) {
      const lvl = Math.min(4, m[1].length);
      blocks.push({ ['h' + lvl]: m[2] });
      i++;
      continue;
    }

    // horizontal rule -> page break
    if (isHr(line)) { blocks.push({ pagebreak: true }); i++; continue; }

    // image
    m = /^\s*!\[([^\]]*)\]\(\s*([^)\s]+)(?:\s+"[^"]*")?\s*\)\s*$/.exec(line);
    if (m) { blocks.push({ image: m[2], caption: m[1] }); i++; continue; }

    // table
    if (isTableStart(lines, i)) {
      const headers = splitRow(line);
      const aligns = splitRow(lines[i + 1]).map(s => {
        if (/^:.*:$/.test(s)) return 'center';
        if (/:$/.test(s)) return 'right';
        return null;
      });
      const rows = [];
      i += 2;
      while (i < lines.length && lines[i].trim() !== '' && lines[i].includes('|')) rows.push(splitRow(lines[i++]));
      const table = { headers, rows };
      if (aligns.some(Boolean)) table.align = aligns.map(a => a || 'left');
      blocks.push({ table });
      continue;
    }

    // blockquote
    if (/^\s{0,3}>\s?/.test(line)) {
      const buf = [];
      while (i < lines.length && /^\s{0,3}>\s?/.test(lines[i])) buf.push(lines[i++].replace(/^\s{0,3}>\s?/, ''));
      blocks.push({ quote: buf.join(' ').trim() });
      continue;
    }

    // bullet list
    m = /^(\s*)([-*+])\s+(.*)$/.exec(line);
    if (m) {
      const items = [];
      const indents = [];
      while (i < lines.length) {
        const b = /^(\s*)([-*+])\s+(.*)$/.exec(lines[i]);
        if (b) {
          const ind = b[1].replace(/\t/g, '  ').length;
          while (indents.length && ind < indents[indents.length - 1]) indents.pop();
          if (!indents.length || ind > indents[indents.length - 1]) indents.push(ind);
          let txt = b[3].trim();
          txt = txt.replace(/^\[ \]\s+/, '\u2610 ').replace(/^\[[xX]\]\s+/, '\u2611 ');
          items.push({ text: txt, level: Math.min(3, Math.max(0, indents.length - 1)) });
          i++;
        } else if (items.length && lines[i].trim() !== '' && /^\s{2,}\S/.test(lines[i]) && !isBlockStart(lines, i)) {
          items[items.length - 1].text += ' ' + lines[i].trim();
          i++;
        } else break;
      }
      blocks.push({ bullets: items });
      continue;
    }

    // numbered list
    m = /^(\s*)\d+[.)]\s+(.*)$/.exec(line);
    if (m) {
      const items = [];
      const indents = [];
      while (i < lines.length) {
        const b = /^(\s*)\d+[.)]\s+(.*)$/.exec(lines[i]);
        if (b) {
          const ind = b[1].replace(/\t/g, '  ').length;
          while (indents.length && ind < indents[indents.length - 1]) indents.pop();
          if (!indents.length || ind > indents[indents.length - 1]) indents.push(ind);
          items.push({ text: b[2].trim(), level: Math.min(3, Math.max(0, indents.length - 1)) });
          i++;
        } else if (items.length && lines[i].trim() !== '' && /^\s{2,}\S/.test(lines[i]) && !isBlockStart(lines, i)) {
          items[items.length - 1].text += ' ' + lines[i].trim();
          i++;
        } else break;
      }
      blocks.push({ numbers: items });
      continue;
    }

    // paragraph (join soft-wrapped lines; two trailing spaces or trailing \ = hard break)
    let text = '';
    let prevHard = false;
    let first = true;
    while (i < lines.length && lines[i].trim() !== '' && (first || !isBlockStart(lines, i))) {
      first = false;
      let ln = lines[i++].trim();
      let hard = false;
      if (/ {2,}$/.test(lines[i - 1]) || /\\$/.test(ln)) {
        hard = true;
        ln = ln.replace(/\\$/, '').trimEnd();
      } else {
        ln = ln.trim();
      }
      text += (text ? (prevHard ? '\n' : ' ') : '') + ln;
      prevHard = hard;
    }
    if (text) blocks.push({ p: text });
  }

  return { meta, blocks };
}

module.exports = { parseMarkdown };
