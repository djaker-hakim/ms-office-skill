#!/usr/bin/env node
'use strict';
/*
 * office.cjs - spec-driven generator for .docx / .xlsx / .pptx
 * usage: node office.cjs <docx|xlsx|pptx> <spec.json|spec.md|-> [-o out]
 * All layout/styling lives in the builders so the caller only writes a small spec.
 */
const { fail } = require('./common.cjs');

function parseArgs(argv) {
  const [cmd, input, ...rest] = argv;
  if (!cmd || !['docx', 'xlsx', 'pptx'].includes(cmd)) {
    fail('usage: office.cjs <docx|xlsx|pptx> <spec.json|spec.md|-> [-o out]');
  }
  if (!input) fail('missing input spec (use - for stdin)');
  let out = null;
  for (let i = 0; i < rest.length; i++) {
    const a = rest[i];
    if (a === '-o' || a === '--out' || a === '--output') {
      out = rest[++i];
      if (!out) fail('missing path after ' + a);
    } else if (a.startsWith('--out=')) out = a.slice(6);
    else fail('unknown option ' + a);
  }
  return { cmd, input, out };
}

async function main() {
  const { cmd, input, out } = parseArgs(process.argv.slice(2));
  if (cmd === 'docx') await require('./docx.cjs').buildDocx(input, out);
  else if (cmd === 'xlsx') await require('./xlsx.cjs').buildXlsx(input, out);
  else await require('./pptx.cjs').buildPptx(input, out);
}

main().catch(err => fail(err && err.stack ? err.stack : String(err)));
