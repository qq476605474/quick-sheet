#!/usr/bin/env node
/**
 * 开发验收辅助：接收浏览器 mock 保存的字节并写入 .tmp/saved/。
 * 用法：node scripts/collect-save.mjs [port]
 */
import { createServer } from 'node:http';
import { mkdir, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = dirname(dirname(fileURLToPath(import.meta.url)));
const outDir = join(root, '.tmp', 'saved');
await mkdir(outDir, { recursive: true });

const port = Number(process.argv[2] || 1430);
const server = createServer(async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'content-type');
  if (req.method === 'OPTIONS') {
    res.writeHead(204).end();
    return;
  }
  if (req.method !== 'POST') {
    res.writeHead(405).end('POST only');
    return;
  }
  const url = new URL(req.url || '/', `http://localhost:${port}`);
  const name = (url.searchParams.get('name') || 'saved.bin').replace(/[^\w.\-一-龥]/g, '_');
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  const bytes = Buffer.concat(chunks);
  await writeFile(join(outDir, name), bytes);
  console.log(`saved ${name} ${bytes.length} bytes`);
  res.writeHead(200, { 'content-type': 'application/json' });
  res.end(JSON.stringify({ name, size: bytes.length }));
});

server.listen(port, '127.0.0.1', () => {
  console.log(`collect-save listening on http://127.0.0.1:${port}, output ${outDir}`);
});