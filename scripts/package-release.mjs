import { execFileSync } from 'node:child_process';
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, '..');
const pluginSrcDir = path.join(rootDir, 'plugin');
const pluginManifest = JSON.parse(
  await fs.readFile(path.join(pluginSrcDir, 'plugin.json'), 'utf-8')
);
const version = pluginManifest.version || '1.0.0';
const releaseDir = path.join(rootDir, 'release');
const stagingDir = path.join(releaseDir, `word-viewer-v${version}`);
const stagedPluginDir = path.join(stagingDir, 'word-viewer');
const zipPath = path.join(releaseDir, `word-viewer-v${version}.zip`);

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

// Verify build artifacts exist
await fs.access(path.join(pluginSrcDir, 'dist', 'server.mjs'));
await fs.access(path.join(pluginSrcDir, 'dist', 'app.html'));
await fs.access(path.join(pluginSrcDir, 'sidecars', 'viewer', 'server.mjs'));
await fs.access(path.join(pluginSrcDir, 'sidecars', 'viewer', 'public', 'index.html'));

await fs.rm(stagingDir, { recursive: true, force: true });
await fs.rm(zipPath, { force: true });
await fs.mkdir(stagedPluginDir, { recursive: true });

await copyDir(pluginSrcDir, stagedPluginDir);

// One-click Windows PowerShell installer
await fs.writeFile(
  path.join(stagingDir, 'install.ps1'),
  `$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot 'word-viewer'
$dest = Join-Path $env:USERPROFILE '.gemini\\config\\plugins\\word-viewer'

if (-not (Get-Command node -ErrorAction SilentlyContinue)) {
  Write-Error 'Node.js (>=20) is required. Please install Node.js from https://nodejs.org/'
}

New-Item -ItemType Directory -Force -Path (Split-Path $dest -Parent) | Out-Null
if (Test-Path $dest) {
  Remove-Item -Recurse -Force $dest
}
Copy-Item -Recurse -Force $src $dest
Write-Host "Word Viewer installed to: $dest" -ForegroundColor Green
Write-Host 'Please restart Antigravity once so the Word Viewer sidecar starts.' -ForegroundColor Cyan
`,
  'utf-8'
);

// One-click macOS / Linux installer
await fs.writeFile(
  path.join(stagingDir, 'install.sh'),
  `#!/usr/bin/env bash
set -euo pipefail
SCRIPT_DIR="$(cd "$(dirname "\${BASH_SOURCE[0]}")" && pwd)"
SRC="\${SCRIPT_DIR}/word-viewer"
DEST="\${HOME}/.gemini/config/plugins/word-viewer"

if ! command -v node >/dev/null 2>&1; then
  echo "Error: Node.js (>=20) is required. Please install Node.js from https://nodejs.org/" >&2
  exit 1
fi

mkdir -p "$(dirname "\${DEST}")"
rm -rf "\${DEST}"
cp -R "\${SRC}" "\${DEST}"
echo "Word Viewer installed to: \${DEST}"
echo "Please restart Antigravity once so the Word Viewer sidecar starts."
`,
  'utf-8'
);

// Quick installation note
await fs.writeFile(
  path.join(stagingDir, 'INSTALL.md'),
  `# Word Viewer v${version} — Quick Install

Requires **Node.js >= 20** (no \`npm install\` needed).

## Windows (PowerShell)
\`\`\`powershell
powershell -ExecutionPolicy Bypass -File .\\install.ps1
\`\`\`

## macOS / Linux
\`\`\`bash
bash ./install.sh
\`\`\`

## Manual Install
Copy the \`word-viewer/\` folder directly to:
- Windows: \`%USERPROFILE%\\.gemini\\config\\plugins\\word-viewer\`
- macOS / Linux: \`~/.gemini/config/plugins/word-viewer\`

Then **restart Antigravity once** to launch the Word Viewer sidecar.
`,
  'utf-8'
);

if (process.platform === 'win32') {
  execFileSync(
    'powershell',
    [
      '-NoProfile',
      '-Command',
      `Compress-Archive -Path '${stagingDir}\\*' -DestinationPath '${zipPath}' -Force`,
    ],
    { stdio: 'inherit' }
  );
} else {
  execFileSync('zip', ['-r', zipPath, '.'], { cwd: stagingDir, stdio: 'inherit' });
}

const stat = await fs.stat(zipPath);
console.log(
  `Created release archive: ${path.relative(rootDir, zipPath)} (${(stat.size / 1024).toFixed(1)} KB)`
);
