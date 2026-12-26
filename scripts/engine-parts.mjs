// Makes the LibreOffice engine fit on free static hosting (Cloudflare Pages: max 25 MiB per file).
// The two huge files are gzipped (236 MB -> ~75 MB) and cut into parts. A small loader, put in front of
// the engine's worker script, downloads the parts and hands the engine the original file again.
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { promisify } from 'node:util';
import zlib from 'node:zlib';

const PART_SIZE = 20 * 1024 * 1024;
const TYPES = { 'soffice.wasm': 'application/wasm', 'soffice.data': 'application/octet-stream' };
const gzip = promisify(zlib.gzip);

// Runs inside the engine worker, before the engine's own code. It must not use anything from this file.
function installPartsLoader(files) {
  const realFetch = self.fetch.bind(self);
  self.fetch = async (input, init) => {
    const url = new URL(typeof input === 'string' ? input : input.url ?? input.href, self.location.href);
    const file = files[url.pathname.split('/').pop()];
    if (!file) return realFetch(input, init);
    // Download every part completely before joining, so no connection is left waiting half-read.
    const parts = await Promise.all(file.parts.map(async (p) => {
      const res = await realFetch(new URL(p, url).href);
      if (!res.ok) throw new Error(`Could not download ${res.url} (${res.status})`);
      return res.blob();
    }));
    return new Response(new Blob(parts).stream().pipeThrough(new DecompressionStream('gzip')), {
      headers: { 'Content-Type': file.type, 'Content-Length': String(file.size) }, // full size: for the progress bar
    });
  };
}

// Copies the engine from officeDir to outDir in parts. Returns an id that changes when the parts do.
export async function writeEngine(officeDir, outDir) {
  const wasmOut = path.join(outDir, 'wasm');
  const workerOut = path.join(outDir, 'dist');
  fs.mkdirSync(wasmOut, { recursive: true });
  fs.mkdirSync(workerOut, { recursive: true });

  for (const name of fs.readdirSync(path.join(officeDir, 'wasm'))) {
    if (!TYPES[name]) fs.copyFileSync(path.join(officeDir, 'wasm', name), path.join(wasmOut, name));
  }

  const files = {};
  await Promise.all(Object.entries(TYPES).map(async ([name, type]) => {
    const raw = fs.readFileSync(path.join(officeDir, 'wasm', name));
    const packed = await gzip(raw, { level: 9 });
    const hash = crypto.createHash('sha256').update(packed).digest('hex').slice(0, 10);
    const parts = [];
    for (let at = 0; at < packed.length; at += PART_SIZE) {
      const part = `${name}.${hash}.part${parts.length}`;
      fs.writeFileSync(path.join(wasmOut, part), packed.subarray(at, at + PART_SIZE));
      parts.push(part);
    }
    files[name] = { type, size: raw.length, parts };
  }));

  const loader = `(${installPartsLoader})(${JSON.stringify(files)});\n`;
  const worker = loader + fs.readFileSync(path.join(officeDir, 'dist', 'browser.worker.global.js'), 'utf8');
  fs.writeFileSync(path.join(workerOut, 'browser.worker.global.js'), worker);
  return crypto.createHash('sha256').update(worker).digest('hex').slice(0, 10);
}

// Cloudflare Pages reads headers from a _headers file. Built from vercel.json, so the rules live in one place.
// Cloudflare joins a header that matches twice, and two joined CSPs would block the engine, so each
// CSP is only set on paths that don't overlap.
export function cloudflareHeaders(vercelRules) {
  const [common, page, engine] = vercelRules.map((r) => r.headers.map((h) => `  ${h.key}: ${h.value}`).join('\n'));
  return [['/*', common], ...['/', '/sw.js', '/assets/*'].map((p) => [p, page]), ...['/wasm/*', '/dist/*'].map((p) => [p, engine])]
    .map(([p, h]) => `${p}\n${h}\n`).join('\n');
}
