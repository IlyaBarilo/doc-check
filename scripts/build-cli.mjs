import { writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild-wasm';
import { javascriptSource } from './sources.mjs';

const output = process.argv[2];
if (!output) throw new Error('Usage: node scripts/build-cli.mjs <output.cjs>');

// Freeze the same core that the source CLI loads from disk, including its original hash.
const result = await build({
  absWorkingDir: fileURLToPath(new URL('../', import.meta.url)),
  entryPoints: ['cli/doc-check.mjs'],
  platform: 'node',
  target: 'node24',
  format: 'cjs',
  charset: 'utf8',
  bundle: true,
  write: false,
  metafile: true,
  plugins: [{
    name: 'embed-doc-check-core',
    setup(builder) {
      builder.onLoad({ filter: /[\\/]scripts[\\/]sources\.mjs$/ }, () => ({
        contents: `export const javascriptSource = () => ${JSON.stringify(javascriptSource())};`
      }));
    }
  }]
});
for (const artifact of Object.values(result.metafile.outputs)) {
  for (const dependency of artifact.imports) {
    if (!dependency.path.startsWith('node:')) throw new Error('Unbundled dependency: ' + dependency.path);
  }
}
writeFileSync(output, result.outputFiles[0].text.replace(/\r?\n/g, '\r\n'), 'utf8');
