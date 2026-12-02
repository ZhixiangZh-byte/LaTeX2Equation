'use strict';

const readline = require('node:readline');
const temml = require('./temml.cjs');

const MAX_FORMULA = 16000;
const restrictedCommands = /\\(?:includegraphics|href|url|htmlClass|htmlId|htmlStyle|htmlData|class|id|style|data|tag|label|ref|eqref|notag|nonumber)(?![A-Za-z])/;

function render(request) {
  const { tex, display } = request;
  if (typeof tex !== 'string' || !tex.trim()) return { kind: 'input', error: 'Empty formula.' };
  if (tex.length > MAX_FORMULA) return { kind: 'input', error: 'Formula exceeds 16,000 characters.' };
  const blocked = restrictedCommands.exec(tex);
  if (blocked) return { kind: 'policy', error: blocked[0] + ' requires external content or document-level metadata.' };

  try {
    const denied = [];
    const mathml = temml.renderToString(tex.trim(), {
      displayMode: display === true, xml: true, throwOnError: true,
      maxSize: [30, 1000], maxExpand: 1000,
      trust: context => { denied.push(context.command); return false; },
    });
    if (denied.length) return { kind: 'policy', error: denied[0] + ' requires external content.' };
    return { mathml };
  } catch (error) {
    return { kind: 'latex', error: String(error.message).split('\n')[0].slice(0, 300) };
  }
}

module.exports = { render };

if (require.main === module) {
  const input = readline.createInterface({ input: process.stdin, crlfDelay: Infinity });
  input.on('line', line => {
    try {
      process.stdout.write(JSON.stringify(render(JSON.parse(Buffer.from(line, 'base64').toString('utf8')))) + '\n');
    } catch {
      process.stdout.write('{"kind":"protocol","error":"Invalid renderer request."}\n');
    }
  });
}
