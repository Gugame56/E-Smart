import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT_DIR = path.resolve(__dirname, '..');
const GAS_DIR = path.join(ROOT_DIR, 'apps-script');
const PUBLIC_DIR = path.join(ROOT_DIR, 'public');
const DIST_DIR = path.join(ROOT_DIR, 'dist');

/**
 * Resolves an Apps Script HtmlService template filename (with or without .html suffix).
 */
function resolveGasHtmlFile(templateName) {
  const candidates = [
    path.join(GAS_DIR, `${templateName}.html`),
    path.join(GAS_DIR, templateName)
  ];
  for (const candidate of candidates) {
    if (fs.existsSync(candidate) && fs.statSync(candidate).isFile()) {
      return candidate;
    }
  }
  throw new Error(`Missing included Apps Script HTML template: ${templateName}`);
}

/**
 * Compiles apps-script/Html/Index.html into dist/index.html with the google.script bridge injected.
 */
export function buildFrontend() {
  const indexPath = path.join(GAS_DIR, 'Html', 'Index.html');
  const bridgePath = path.join(PUBLIC_DIR, 'gas-bridge.js');

  let html = fs.readFileSync(indexPath, 'utf8');
  const bridgeScript = fs.readFileSync(bridgePath, 'utf8');

  const includePattern = /<\?!=\s*HtmlService\.createHtmlOutputFromFile\(\s*['"]([^'"]+)['"]\s*\)\.getContent\(\)\s*\?>/g;
  let includeCount = 0;

  html = html.replace(includePattern, (_match, templateName) => {
    const filePath = resolveGasHtmlFile(templateName);
    includeCount += 1;
    return fs.readFileSync(filePath, 'utf8');
  });

  if (/<\?/.test(html)) {
    throw new Error('Unresolved Apps Script template tag (<?) remained after build.');
  }

  const inlineBridgeTag = `\n        <script>\n${bridgeScript}\n        </script>`;
  if (html.includes('<base target="_top">')) {
    html = html.replace('<base target="_top">', `<base target="_top">${inlineBridgeTag}`);
  } else if (html.includes('<head>')) {
    html = html.replace('<head>', `<head>${inlineBridgeTag}`);
  } else {
    throw new Error('Could not find <head> in Html/Index.html to inject gas-bridge.js.');
  }

  fs.mkdirSync(DIST_DIR, { recursive: true });
  fs.writeFileSync(path.join(DIST_DIR, 'index.html'), html, 'utf8');
  fs.copyFileSync(bridgePath, path.join(DIST_DIR, 'gas-bridge.js'));

  return { includeCount, outputBytes: Buffer.byteLength(html, 'utf8') };
}

const isDirectRun = process.argv[1] && path.resolve(process.argv[1]) === __filename;
if (isDirectRun) {
  const result = buildFrontend();
  console.log(`Built dist/index.html (${result.includeCount} includes resolved, ${(result.outputBytes / 1024).toFixed(1)} KB)`);
}
