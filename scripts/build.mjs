import { readFileSync, writeFileSync } from 'node:fs';
import { Script } from 'node:vm';
import { javascriptSource } from './sources.mjs';

// The markup lives in doc-check.html. Embed the local sources so it also runs offline.
const root = new URL('../', import.meta.url);
const read = file => readFileSync(new URL(file, root), 'utf8').replace(/\r\n?/g, '\n');
const javascript = javascriptSource({ withUi: true });
new Script(javascript, { filename: 'doc-check.html' });

function embed(html, tag, body) {
  const block = new RegExp('^  <' + tag + '>\\n[\\s\\S]*?^  </' + tag + '>', 'gm');
  if (html.match(block)?.length !== 1 || new RegExp('</' + tag + '\\b', 'i').test(body)) {
    throw new Error('Cannot safely embed ' + tag);
  }
  const indented = body.split('\n').map(line => line && '    ' + line).join('\n');
  return html.replace(block, () => '  <' + tag + '>\n' + indented + '\n  </' + tag + '>');
}

const original = read('doc-check.html');
const styled = embed(original, 'style', read('src/styles/app.css').trimEnd());
const built = embed(styled, 'script', javascript);
if (process.argv.includes('--check')) {
  if (original !== built) throw new Error('doc-check.html differs from src/. Run npm run build.');
} else {
  writeFileSync(new URL('doc-check.html', root), built.replace(/\n/g, '\r\n'), 'utf8');
}
