// 시험 도구: 웹뷰 흉내 페이지로 문서를 열고, 조작하고, 저장 바이트를 받는다.
//   import { open } from "./lib.mjs";  const t = await open("t.xlsx");  await t.page...;  const bytes = await t.save("out/x.xlsx");  await t.close();
// 바깥(인터넷) 요청은 막고 t.external 에 모은다 — 인터넷 없이 되는지 확인용.
import http from "node:http"; import fs from "node:fs"; import path from "node:path"; import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const { chromium } = require("../build/node_modules/playwright-core");
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const MIME = { ".html": "text/html", ".js": "application/javascript", ".mjs": "application/javascript", ".css": "text/css", ".wasm": "application/wasm", ".json": "application/json", ".svg": "image/svg+xml", ".png": "image/png", ".woff": "font/woff", ".woff2": "font/woff2", ".ttf": "font/ttf" };
let server = null, port = 0;
async function serve() {
  if (server) return;
  server = http.createServer((req, res) => {
    const p = path.join(ROOT, decodeURIComponent(new URL(req.url, "http://x").pathname));
    if (!p.startsWith(ROOT) || !fs.existsSync(p) || fs.statSync(p).isDirectory()) { res.writeHead(404); return res.end(); }
    res.writeHead(200, { "content-type": MIME[path.extname(p)] || "application/octet-stream", "cache-control": "no-store" });
    fs.createReadStream(p).pipe(res);
  });
  await new Promise((ok) => server.listen(0, "127.0.0.1", ok)); port = server.address().port;
}
export async function open(file, { width = 1400, height = 900, headless = true, query = "" } = {}) {
  await serve();
  const browser = await chromium.launch({ executablePath: "/usr/bin/google-chrome", headless, args: ["--no-sandbox"] });
  const page = await browser.newPage({ viewport: { width, height } });
  const t = { page, browser, external: [], logs: [], errors: [] };
  await page.route("**/*", (r) => { const u = r.request().url(); if (u.startsWith(`http://127.0.0.1:${port}/`) || u.startsWith("data:") || u.startsWith("blob:")) return r.continue(); t.external.push(u); return r.abort(); });
  page.on("console", (m) => t.logs.push(`[${m.type()}] ${m.text()}`));
  page.on("pageerror", (e) => t.errors.push(String(e.stack || e)));
  await page.goto(`http://127.0.0.1:${port}/test/harness.html?f=${encodeURIComponent(file)}${query}`);
  try { await page.waitForFunction(() => window.__msgs.some((m) => m.type === "log" && /열기 (끝|실패)/.test(m.msg)), null, { timeout: 60000 }); }
  catch (e) { console.error("열기 시간 초과. 기록:", JSON.stringify(await page.evaluate(() => window.__msgs.map((m) => m.msg || m.type))), "\n오류:", t.errors.join("\n"), "\n콘솔:", t.logs.slice(-20).join("\n")); if (!process.env.KEEP) { await browser.close(); throw e; } }
  t.msgs = () => page.evaluate(() => window.__msgs.filter((m) => m.type !== "bytes"));
  t.dirtyCount = () => page.evaluate(() => window.__msgs.filter((m) => m.type === "dirty").length);
  t.save = async (out) => {
    const arr = await page.evaluate(() => new Promise((ok) => {
      const id = Math.floor(Math.random() * 1e9);
      const prev = window.__onMsg; window.__onMsg = (m) => { if (m.type === "bytes" && m.id === id) { window.__onMsg = prev; ok(m.error ? { error: m.error } : Array.from(m.bytes instanceof Uint8Array ? m.bytes : new Uint8Array(m.bytes))); } };
      window.postMessage({ type: "getBytes", id }, "*");
    }));
    if (arr.error) throw new Error("저장 실패: " + arr.error);
    const b = Buffer.from(arr); if (out) { fs.mkdirSync(path.dirname(path.resolve(ROOT, "test", out)), { recursive: true }); fs.writeFileSync(path.resolve(ROOT, "test", out), b); }
    return b;
  };
  t.dump = async () => console.log(JSON.stringify(await page.evaluate(() => window.__msgs.map((m) => m.msg || m.type))), t.errors, t.logs.slice(-30));
  t.shot = (out) => page.screenshot({ path: path.resolve(ROOT, "test", out) });
  t.close = async () => { await browser.close(); };
  return t;
}
export function stop() { if (server) server.close(); server = null; }
