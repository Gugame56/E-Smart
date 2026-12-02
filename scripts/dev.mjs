import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import gasHandler from '../api/gas.js';
import { buildFrontend } from './build.mjs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT_DIR = path.resolve(__dirname, '..');
const DIST_DIR = path.join(ROOT_DIR, 'dist');

/**
 * Loads .env.local or .env variables into process.env without external dependencies.
 */
function loadLocalEnv() {
  for (const envFile of ['.env.local', '.env']) {
    const fullPath = path.join(ROOT_DIR, envFile);
    if (!fs.existsSync(fullPath)) continue;
    const lines = fs.readFileSync(fullPath, 'utf8').split(/\r?\n/);
    for (const rawLine of lines) {
      const line = rawLine.trim();
      if (!line || line.startsWith('#')) continue;
      const eqIdx = line.indexOf('=');
      if (eqIdx === -1) continue;
      const key = line.slice(0, eqIdx).trim();
      let val = line.slice(eqIdx + 1).trim();
      if ((val.startsWith('"') && val.endsWith('"')) || (val.startsWith("'") && val.endsWith("'"))) {
        val = val.slice(1, -1);
      }
      if (!process.env[key]) {
        process.env[key] = val;
      }
    }
  }
}

function wrapResponse(nodeRes) {
  const res = nodeRes;
  res.status = (code) => {
    nodeRes.statusCode = code;
    return res;
  };
  res.json = (payload) => {
    if (!nodeRes.headersSent) {
      nodeRes.setHeader('Content-Type', 'application/json; charset=utf-8');
    }
    nodeRes.end(JSON.stringify(payload));
    return res;
  };
  return res;
}

loadLocalEnv();
const buildInfo = buildFrontend();
console.log(`Built dist/index.html (${buildInfo.includeCount} includes, ${(buildInfo.outputBytes / 1024).toFixed(1)} KB)`);

const port = Number(process.env.PORT || 3000);
const server = http.createServer(async (req, res) => {
  const reqUrl = new URL(req.url || '/', `http://localhost:${port}`);

  if (reqUrl.pathname === '/api/gas') {
    await gasHandler(req, wrapResponse(res));
    return;
  }

  if (reqUrl.pathname === '/gas-bridge.js') {
    res.writeHead(200, { 'Content-Type': 'application/javascript; charset=utf-8' });
    fs.createReadStream(path.join(DIST_DIR, 'gas-bridge.js')).pipe(res);
    return;
  }

  res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
  fs.createReadStream(path.join(DIST_DIR, 'index.html')).pipe(res);
});

server.listen(port, () => {
  console.log(`E-Smart local server running at http://localhost:${port}`);
});
