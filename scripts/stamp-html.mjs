import { readFileSync, writeFileSync } from 'node:fs';

const [file, tag] = process.argv.slice(2);
if (!file || !tag) throw new Error('Usage: node scripts/stamp-html.mjs <html-file> <tag>');

const html = readFileSync(file, 'utf8');
const label = /<small class="app-version">[\s\S]*?<\/small>/g;
if (html.match(label)?.length !== 1) {
  throw new Error('Expected exactly one app-version label in ' + file);
}

const version = /^\d/.test(tag) ? 'v' + tag : tag;
const safeVersion = version.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
const isoDate = new Intl.DateTimeFormat('sv-SE', {
  timeZone: 'Europe/Moscow', year: 'numeric', month: '2-digit', day: '2-digit',
}).format(new Date());
const displayDate = isoDate.split('-').reverse().join('.');
const stamp = `<small class="app-version">${safeVersion} (<time datetime="${isoDate}">${displayDate}</time>)</small>`;
writeFileSync(file, html.replace(label, () => stamp), 'utf8');
