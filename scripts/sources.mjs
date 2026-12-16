import { readFileSync } from 'node:fs';
import { Script } from 'node:vm';

// The browser and the CLI load these classic scripts in the same lexical scope.
const core = [
  'core.js',
  'parser/zip.js',
  'parser/docx.js',
  'parser/formatting.js',
  'parser/media.js',
  'rules/profiles.js',
  'rules/analysis.js',
  'rules/layout.js',
  'rules/formatting.js',
  'rules/structure.js',
  'rules/sources.js',
  'rules/lists.js',
  'rules/illustrations.js',
  'rules/language.js',
  'export/privacy.js',
  'export/markdown.js',
];
const browser = ['export/docx.js', 'ui/report.js', 'ui/viewer.js', 'ui/app.js'];

export function javascriptSource({ withUi = false } = {}) {
  return (withUi ? [...core, ...browser] : core).map(name => {
    const url = new URL('../src/' + name, import.meta.url);
    const code = readFileSync(url, 'utf8').replace(/\r\n?/g, '\n').trimEnd();
    if (withUi) new Script(code, { filename: name });
    return '// src/' + name + '\n' + code;
  }).join('\n\n');
}
