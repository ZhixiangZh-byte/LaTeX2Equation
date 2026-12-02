'use strict';
const fs = require('node:fs');
const path = require('node:path');

const directory = process.argv[2];
const destination = process.argv[3];
if (!directory || !destination) throw new Error('Usage: node tests/corpus.cjs MARKDOWN_DIR OUTPUT_JSON');

const extract = source => {
  const fences = /^ {0,3}([~\x60]{3,})[^\n]*\n[\s\S]*?^ {0,3}\1[~\x60]*[ \t]*(?:\r?$)/gm;
  const code = /(\x60+)[^\r\n]*?\1/g;
  const body = source.replace(fences, match => match.replace(/[^\n]/g, ' '));
  const protectedCode = body.replace(code, match => ' '.repeat(match.length));
  const expressions = /(?<![\\$])\$\$((?:\\[\s\S]|[^$]|\$(?!\$))+?)\$\$(?!\$)|(?<![\\$])\$(?![$\s])((?:\\[^\r\n]|[^$\\\r\n])+?)(?<!\s)\$(?!\$)|(?<!\\)\\\[((?:\\(?!\])[\s\S]|[^\\])+?)\\\]|(?<!\\)\\\(((?:\\(?!\))[^\r\n]|[^\\\r\n])+?)\\\)/g;
  return Array.from(protectedCode.matchAll(expressions), match => {
    // Preserve the original formula, including any inline code characters if escaped in math.
    const offset = match.index;
    const display = match[1] !== undefined || match[3] !== undefined;
    const width = match[2] !== undefined ? 1 : 2;
    return { tex: body.slice(offset + width, offset + match[0].length - width).trim(), display,
      line: 1 + (body.slice(0, offset).match(/\n/g) || []).length };
  }).filter(item => item.tex);
};

const cases = [];
const counts = [];
fs.readdirSync(directory).filter(name => name.toLowerCase().endsWith('.md')).sort().forEach((name, index) => {
  const formulas = extract(fs.readFileSync(path.join(directory, name), 'utf8'));
  counts.push({ file: index + 1, count: formulas.length });
  formulas.forEach((item, formulaIndex) => cases.push({
    id: 'document-' + (index + 1) + '-formula-' + (formulaIndex + 1), ...item, file: index + 1,
  }));
});
fs.writeFileSync(destination, JSON.stringify(cases, null, 2));
console.log(JSON.stringify(counts));
