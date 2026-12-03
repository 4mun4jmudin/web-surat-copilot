/**
 * scripts/dev-local.mjs - Server Pengembangan & Review Lokal Penuh
 * Menjalankan frontend statis + backend Netlify Functions (/api/workspace & /verify-letter)
 * beserta penyimpanan persisten lokal (.local-dev-data/) di http://localhost:8787
 * tanpa perlu deploy ke Netlify.
 */

import fs from 'node:fs';
import path from 'node:path';
import http from 'node:http';
import { fileURLToPath } from 'node:url';
import { handleWorkspaceRequest } from '../netlify/functions/workspace.mjs';
import { handleVerifyRequest } from '../netlify/functions/verify-letter.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT_DIR = path.resolve(__dirname, '..');
const DATA_DIR = path.join(ROOT_DIR, '.local-dev-data');
const PORT = Number(process.env.PORT || 8787);
const HOST = process.env.HOST || '127.0.0.1';

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.mjs': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.webmanifest': 'application/manifest+json; charset=utf-8',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
  '.txt': 'text/plain; charset=utf-8',
  '.woff2': 'font/woff2'
};

function parseDotEnvFile(filePath) {
  if (!fs.existsSync(filePath)) return {};
  const out = {};
  const lines = fs.readFileSync(filePath, 'utf8').split(/\r?\n/);
  for (const rawLine of lines) {
    const line = rawLine.trim();
    if (!line || line.startsWith('#')) continue;
    const eq = line.indexOf('=');
    if (eq <= 0) continue;
    const k = line.slice(0, eq).trim();
    let v = line.slice(eq + 1).trim();
    if ((v.startsWith('"') && v.endsWith('"')) || (v.startsWith("'") && v.endsWith("'"))) {
      v = v.slice(1, -1);
    }
    out[k] = v;
  }
  return out;
}

function loadLocalEnv() {
  return {
    ...parseDotEnvFile(path.join(ROOT_DIR, '.env')),
    ...parseDotEnvFile(path.join(ROOT_DIR, '.env.local')),
    ...process.env
  };
}

function createLocalFileBlobStore(storeName) {
  const dir = path.join(DATA_DIR, storeName);
  fs.mkdirSync(dir, { recursive: true });
  const keyToFile = (key) => {
    const safe = Buffer.from(String(key || ''), 'utf8').toString('base64url');
    return path.join(dir, `${safe}.json`);
  };
  return {
    async get(key, opts = {}) {
      const file = keyToFile(key);
      if (!fs.existsSync(file)) return null;
      const raw = fs.readFileSync(file, 'utf8');
      if (opts.type === 'json') {
        try { return JSON.parse(raw); } catch { return null; }
      }
      return raw;
    },
    async setJSON(key, value, opts = {}) {
      const file = keyToFile(key);
      if (opts.onlyIfNew && fs.existsSync(file)) {
        return { modified: false };
      }
      const tmp = `${file}.${process.pid}.${Date.now()}.tmp`;
      fs.writeFileSync(tmp, JSON.stringify(value), 'utf8');
      fs.renameSync(tmp, file);
      return { modified: true, etag: String(Date.now()) };
    },
    async delete(key) {
      const file = keyToFile(key);
      try { fs.rmSync(file, { force: true }); } catch {}
    }
  };
}

const BLOCKED_PREFIXES = ['/API', '/apps-script', '/akunlogin.txt', '/tests', '/scripts', '/functions', '/node_modules', '/.env', '/.git', '/.local-dev-data'];

function isBlockedPath(urlPath) {
  const lower = String(urlPath || '').toLowerCase();
  return BLOCKED_PREFIXES.some(p => {
    const pl = p.toLowerCase();
    return lower === pl || lower.startsWith(`${pl}/`) || lower.startsWith('/.env.');
  });
}

async function readIncomingBody(req) {
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  return Buffer.concat(chunks);
}

async function sendWebResponse(res, webRes) {
  res.statusCode = webRes.status || 200;
  webRes.headers.forEach((value, key) => {
    if (key.toLowerCase() !== 'transfer-encoding') {
      res.setHeader(key, value);
    }
  });
  const ab = await webRes.arrayBuffer();
  res.end(Buffer.from(ab));
}

function serveStaticFile(reqPath, res) {
  if (isBlockedPath(reqPath)) {
    res.statusCode = 404;
    res.setHeader('Content-Type', 'text/plain; charset=utf-8');
    res.end('Not found');
    return;
  }
  const rel = reqPath === '/' ? 'index.html' : reqPath.replace(/^\/+/, '');
  const full = path.resolve(ROOT_DIR, rel);
  if (!full.startsWith(ROOT_DIR)) {
    res.statusCode = 403;
    res.end('Forbidden');
    return;
  }
  const target = (fs.existsSync(full) && fs.statSync(full).isFile())
    ? full
    : (!path.extname(rel) ? path.join(ROOT_DIR, 'index.html') : '');

  if (!target || !fs.existsSync(target)) {
    res.statusCode = 404;
    res.setHeader('Content-Type', 'text/plain; charset=utf-8');
    res.end('404 Not Found');
    return;
  }
  const ext = path.extname(target).toLowerCase();
  res.statusCode = 200;
  res.setHeader('Content-Type', MIME_TYPES[ext] || 'application/octet-stream');
  res.setHeader('Cache-Control', 'no-store');
  fs.createReadStream(target).pipe(res);
}

const localEnv = loadLocalEnv();
const wsStoreFactory = () => createLocalFileBlobStore('school-workspace');
const verifyStoreFactory = () => createLocalFileBlobStore('letter-verifications');

const server = http.createServer(async (req, res) => {
  try {
    const reqUrl = new URL(req.url || '/', `http://${req.headers.host || `${HOST}:${PORT}`}`);
    const pathname = reqUrl.pathname;
    const isWorkspace = pathname === '/api/workspace' || pathname === '/.netlify/functions/workspace';
    const verifyMatch = pathname.match(/^\/(?:verify-letter|api\/verify|\.netlify\/functions\/verify-letter)(?:\/([^/]+))?$/);

    if (isWorkspace || verifyMatch) {
      const method = (req.method || 'GET').toUpperCase();
      const bodyBuf = (method === 'GET' || method === 'HEAD') ? null : await readIncomingBody(req);
      const headers = new Headers();
      for (const [k, v] of Object.entries(req.headers)) {
        if (Array.isArray(v)) headers.set(k, v.join(', '));
        else if (v !== undefined) headers.set(k, String(v));
      }
      const webReq = new Request(reqUrl.toString(), {
        method,
        headers,
        body: bodyBuf && bodyBuf.length > 0 ? bodyBuf : undefined
      });

      if (isWorkspace) {
        const webRes = await handleWorkspaceRequest(webReq, {
          workspaceStoreFactory: wsStoreFactory,
          verificationStoreFactory: verifyStoreFactory,
          env: localEnv
        });
        await sendWebResponse(res, webRes);
        return;
      }

      const webRes = await handleVerifyRequest(
        webReq,
        { params: verifyMatch[1] ? { id: decodeURIComponent(verifyMatch[1]) } : {}, wsStoreFactory, env: localEnv, requireAuth: true },
        verifyStoreFactory
      );
      await sendWebResponse(res, webRes);
      return;
    }

    serveStaticFile(pathname, res);
  } catch (err) {
    console.error('[dev-local] Error:', err);
    res.statusCode = 500;
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.end(JSON.stringify({ ok: false, error: err?.message || 'Local server error' }));
  }
});

server.listen(PORT, HOST, () => {
  console.log(`[dev-local] Server lokal siap di http://localhost:${PORT} (SIMDIK Base: ${localEnv.CORE_API_BASE_URL || 'default'}, Key configured: ${Boolean(localEnv.CORE_API_KEY)})`);
});
