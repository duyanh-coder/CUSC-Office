/**
 * CUSC-OFFICE Lightweight Local Bridge (cusc-bridge)
 * Replaces OnlyOffice's heavy multi-daemon stack (PostgreSQL, RabbitMQ, Redis, DocService, FileConverter)
 * with a single-process, low-memory (<40MB RSS) local file & static asset server.
 */

import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT_DIR = path.resolve(__dirname, '..');
const DIST_DIR = path.join(ROOT_DIR, 'cusc-app', 'dist');
const WORKSPACE_DOCS = path.join(os.homedir(), 'Documents', 'CUSC-Office');
const PORT = Number(process.env.CUSC_PORT || 4178);

fs.mkdirSync(WORKSPACE_DOCS, { recursive: true });

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.ico': 'image/x-icon',
  '.woff2': 'font/woff2',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.pdf': 'application/pdf',
};

function sendJson(res, status, data) {
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type',
  });
  res.end(JSON.stringify(data));
}

function getSafeDocPath(filename) {
  const clean = path.basename(filename);
  return path.join(WORKSPACE_DOCS, clean);
}

const server = http.createServer((req, res) => {
  if (req.method === 'OPTIONS') {
    res.writeHead(204, {
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type',
    });
    res.end();
    return;
  }

  const url = new URL(req.url || '/', `http://127.0.0.1:${PORT}`);

  if (url.pathname === '/api/health') {
    const mem = process.memoryUsage();
    return sendJson(res, 200, {
      app: 'CUSC-OFFICE',
      mode: 'local-direct',
      servicesRemoved: ['postgresql', 'rabbitmq', 'redis', 'spellchecker-daemon', 'metrics', '11-bloat-plugins'],
      memoryMB: {
        rss: Math.round(mem.rss / 1024 / 1024),
        heapUsed: Math.round(mem.heapUsed / 1024 / 1024),
      },
      uptimeSec: Math.round(process.uptime()),
      docsDir: WORKSPACE_DOCS,
    });
  }

  if (url.pathname === '/api/files' && req.method === 'GET') {
    try {
      const files = fs.readdirSync(WORKSPACE_DOCS)
        .filter((f) => /\.(docx|xlsx|pptx|pdf)$/i.test(f))
        .map((f) => {
          const stat = fs.statSync(path.join(WORKSPACE_DOCS, f));
          return {
            name: f,
            sizeBytes: stat.size,
            updatedAt: stat.mtime.toISOString(),
          };
        })
        .sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
      return sendJson(res, 200, { files, docsDir: WORKSPACE_DOCS });
    } catch (err) {
      return sendJson(res, 500, { error: err.message });
    }
  }

  if (url.pathname === '/api/files/save' && req.method === 'POST') {
    const chunks = [];
    let total = 0;
    const MAX_BYTES = 50 * 1024 * 1024; // 50MB resource guard
    req.on('data', (chunk) => {
      total += chunk.length;
      if (total > MAX_BYTES) {
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      try {
        const body = JSON.parse(Buffer.concat(chunks).toString('utf8'));
        if (!body.filename || !body.base64) {
          return sendJson(res, 400, { error: 'filename and base64 are required' });
        }
        const target = getSafeDocPath(body.filename);
        fs.writeFileSync(target, Buffer.from(body.base64, 'base64'));
        return sendJson(res, 200, { ok: true, path: target });
      } catch (err) {
        return sendJson(res, 500, { error: err.message });
      }
    });
    return;
  }

  if (url.pathname === '/api/files/open' && req.method === 'GET') {
    const name = url.searchParams.get('name');
    if (!name) return sendJson(res, 400, { error: 'name query param required' });
    const target = getSafeDocPath(name);
    if (!fs.existsSync(target)) return sendJson(res, 404, { error: 'File not found' });
    const buf = fs.readFileSync(target);
    return sendJson(res, 200, {
      name: path.basename(target),
      base64: buf.toString('base64'),
    });
  }

  // Serve built CUSC-OFFICE frontend
  let filePath = path.join(DIST_DIR, url.pathname === '/' ? 'index.html' : url.pathname);
  if (!filePath.startsWith(DIST_DIR) || !fs.existsSync(filePath) || fs.statSync(filePath).isDirectory()) {
    filePath = path.join(DIST_DIR, 'index.html');
  }

  if (!fs.existsSync(filePath)) {
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('CUSC-OFFICE frontend not built yet. Run: cd cusc-app && npm run build');
    return;
  }

  const ext = path.extname(filePath).toLowerCase();
  res.writeHead(200, { 'Content-Type': MIME_TYPES[ext] || 'application/octet-stream' });
  fs.createReadStream(filePath).pipe(res);
});

server.listen(PORT, '127.0.0.1', () => {
  const mem = Math.round(process.memoryUsage().rss / 1024 / 1024);
  console.log(`[CUSC-OFFICE Bridge] Running on http://127.0.0.1:${PORT} (RAM: ${mem} MB)`);
  console.log(`[CUSC-OFFICE Bridge] Local documents folder: ${WORKSPACE_DOCS}`);
});
