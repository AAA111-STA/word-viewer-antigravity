import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as esbuild from 'esbuild';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, '..');
const pluginDistDir = path.join(rootDir, 'plugin', 'dist');
const sidecarDir = path.join(rootDir, 'plugin', 'sidecars', 'viewer');
const sidecarPublicDir = path.join(sidecarDir, 'public');
const webBuiltHtml = path.join(rootDir, 'web', 'dist', 'index.html');
const webSidecarDistDir = path.join(rootDir, 'web', 'dist-sidecar');
const targetHtml = path.join(pluginDistDir, 'app.html');
const targetServer = path.join(pluginDistDir, 'server.mjs');
const targetSidecar = path.join(sidecarDir, 'server.mjs');

async function copyDir(src, dest) {
  await fs.mkdir(dest, { recursive: true });
  const entries = await fs.readdir(src, { withFileTypes: true });
  for (const entry of entries) {
    const s = path.join(src, entry.name);
    const d = path.join(dest, entry.name);
    if (entry.isDirectory()) await copyDir(s, d);
    else if (entry.isFile()) await fs.copyFile(s, d);
  }
}

await fs.mkdir(pluginDistDir, { recursive: true });
await fs.mkdir(sidecarDir, { recursive: true });

// 1. Copy single-file MCP App HTML into plugin/dist/app.html
try {
  await fs.access(webBuiltHtml);
  await fs.access(path.join(webSidecarDistDir, 'index.html'));
} catch {
  console.error('Missing built web bundles. Run "npm run build:web" first.');
  process.exit(1);
}

await fs.copyFile(webBuiltHtml, targetHtml);
const htmlStat = await fs.stat(targetHtml);
const htmlMiB = htmlStat.size / (1024 * 1024);
if (htmlStat.size === 0 || htmlMiB >= 10) {
  console.error(`Invalid app.html size: ${htmlMiB.toFixed(2)} MiB (must be > 0 and < 10 MiB)`);
  process.exit(1);
}

// 2. Copy Sidecar static assets (index.html + wv-app.js + wv-app.css with /preload.js)
await fs.rm(sidecarPublicDir, { recursive: true, force: true });
await copyDir(webSidecarDistDir, sidecarPublicDir);

const commonBanner = {
  js: [
    "import { createRequire as __wvCreateRequire } from 'node:module';",
    'const require = __wvCreateRequire(import.meta.url);',
  ].join('\n'),
};

// 3. Bundle MCP server into a zero-dependency single ESM file
await esbuild.build({
  entryPoints: [path.join(rootDir, 'server', 'src', 'index.ts')],
  outfile: targetServer,
  bundle: true,
  platform: 'node',
  format: 'esm',
  target: 'node20',
  sourcemap: false,
  minify: false,
  banner: commonBanner,
});

// 4. Bundle Sidecar Web UI server (keeps Antigravity's injected `sidecar_sdk` external)
await esbuild.build({
  entryPoints: [path.join(rootDir, 'server', 'src', 'sidecar.ts')],
  outfile: targetSidecar,
  bundle: true,
  platform: 'node',
  format: 'esm',
  target: 'node20',
  external: ['sidecar_sdk'],
  sourcemap: false,
  minify: false,
  banner: commonBanner,
});

const [serverStat, sidecarStat] = await Promise.all([
  fs.stat(targetServer),
  fs.stat(targetSidecar),
]);
console.log(
  `Built plugin bundle:\n` +
    `  - ${path.relative(rootDir, targetServer)} (${(serverStat.size / 1024).toFixed(1)} KB)\n` +
    `  - ${path.relative(rootDir, targetSidecar)} (${(sidecarStat.size / 1024).toFixed(1)} KB)\n` +
    `  - ${path.relative(rootDir, targetHtml)} (${(htmlStat.size / 1024).toFixed(1)} KB)\n` +
    `  - ${path.relative(rootDir, sidecarPublicDir)}/ (index.html + wv-app.js + wv-app.css)`
);
