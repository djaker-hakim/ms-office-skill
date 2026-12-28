'use strict';
const fs = require('fs');
const path = require('path');

function fail(msg) {
  console.error('office: ' + msg);
  process.exit(1);
}

function hex(v, fb) {
  let s = String(v == null ? '' : v).replace('#', '').trim();
  if (/^[0-9a-fA-F]{3}$/.test(s)) s = s.split('').map(c => c + c).join('');
  return /^[0-9a-fA-F]{6}$/.test(s) ? s.toUpperCase() : fb;
}

function truthy(v) {
  return v === true || v === 1 || v === 'true' || v === 'yes' || v === 'on';
}

function clamp(n, a, b) {
  return Math.max(a, Math.min(b, n));
}

function loadInput(input) {
  if (input === '-') {
    return { text: fs.readFileSync(0, 'utf8').replace(/^\uFEFF/, ''), dir: process.cwd(), stem: 'document' };
  }
  const p = path.resolve(input);
  if (!fs.existsSync(p)) fail('spec not found: ' + p);
  return {
    text: fs.readFileSync(p, 'utf8').replace(/^\uFEFF/, ''),
    dir: path.dirname(p),
    stem: path.basename(p).replace(/\.[^.]+$/, ''),
    file: p,
  };
}

function resolveOut({ outArg, spec, dir, stem, ext }) {
  if (outArg) return path.resolve(outArg);
  const o = spec && (spec.out || spec.output);
  if (o) return path.isAbsolute(o) ? o : path.resolve(dir, o);
  const base = stem.toLowerCase().endsWith('.' + ext.toLowerCase()) ? stem.slice(0, -(ext.length + 1)) : stem;
  return path.join(dir, base + '.' + ext);
}

function parseJson(text, label) {
  try {
    return JSON.parse(text);
  } catch (e) {
    fail('invalid JSON in ' + label + ': ' + e.message);
  }
}

// image dimensions from a Buffer (png / jpg / gif / bmp); returns {w,h,type} or null
function imgDims(buf) {
  if (!buf || buf.length < 10) return null;
  if (buf.length > 24 && buf.readUInt32BE(0) === 0x89504e47) {
    return { w: buf.readUInt32BE(16), h: buf.readUInt32BE(20), type: 'png' };
  }
  if (buf.slice(0, 3).toString('ascii') === 'GIF') {
    return { w: buf.readUInt16LE(6), h: buf.readUInt16LE(8), type: 'gif' };
  }
  if (buf[0] === 0x42 && buf[1] === 0x4d) {
    return { w: buf.readInt32LE(18), h: Math.abs(buf.readInt32LE(22)), type: 'bmp' };
  }
  if (buf[0] === 0xff && buf[1] === 0xd8) {
    let o = 2;
    while (o + 9 < buf.length) {
      if (buf[o] !== 0xff) { o++; continue; }
      const m = buf[o + 1];
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) {
        return { h: buf.readUInt16BE(o + 5), w: buf.readUInt16BE(o + 7), type: 'jpg' };
      }
      const len = buf.readUInt16BE(o + 2);
      if (len < 2) break;
      o += 2 + len;
    }
  }
  return null;
}

module.exports = { fail, hex, truthy, clamp, loadInput, resolveOut, parseJson, imgDims };
