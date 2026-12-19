import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, '..');
const sourcePluginDir = path.join(rootDir, 'plugin');
const targetPluginDir = path.join(os.homedir(), '.gemini', 'config', 'plugins', 'word-viewer');

async function copyDir(src, dest) {
  await fs.mkdir(dest, { recursive: true });
  const entries = await fs.readdir(src, { withFileTypes: true });
  for (const entry of entries) {
    const srcPath = path.join(src, entry.name);
    const destPath = path.join(dest, entry.name);
    if (entry.isDirectory()) {
      await copyDir(srcPath, destPath);
    } else if (entry.isFile()) {
      await fs.copyFile(srcPath, destPath);
    }
  }
}

// Ensure dist and sidecar bundle exist
await fs.access(path.join(sourcePluginDir, 'dist', 'server.mjs'));
await fs.access(path.join(sourcePluginDir, 'dist', 'app.html'));
await fs.access(path.join(sourcePluginDir, 'sidecars', 'viewer', 'server.mjs'));
await fs.access(path.join(sourcePluginDir, 'sidecars', 'viewer', 'public', 'index.html'));

// Clean previous dist & sidecar public before syncing
await fs.rm(path.join(targetPluginDir, 'dist'), { recursive: true, force: true });
await fs.rm(path.join(targetPluginDir, 'sidecars', 'viewer', 'public'), { recursive: true, force: true });
await copyDir(sourcePluginDir, targetPluginDir);

console.log(`Installed word-viewer plugin to: ${targetPluginDir}`);

// Try refreshing the MCP server via Antigravity Language Server if available
const lsAddr = process.env.ANTIGRAVITY_LS_ADDRESS || 'localhost:5387';
const csrf = process.env.ANTIGRAVITY_CSRF_TOKEN;
try {
  const headers = { 'Content-Type': 'application/json' };
  if (csrf) headers['x-codeium-csrf-token'] = csrf;
  const resp = await fetch(
    `http://${lsAddr}/exa.language_server_pb.LanguageServerService/RefreshMcpServers`,
    {
      method: 'POST',
      headers,
      body: JSON.stringify({ serverName: 'word-viewer_word-viewer' }),
    }
  );
  if (resp.ok) {
    console.log('Triggered Antigravity RefreshMcpServers for word-viewer_word-viewer.');
  } else {
    console.log(`RefreshMcpServers returned HTTP ${resp.status} (plugin files are still synced on disk).`);
  }
} catch (err) {
  console.log(
    `Skipped live RefreshMcpServers (${err instanceof Error ? err.message : String(err)}).`
  );
}
