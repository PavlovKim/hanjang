// PDF 화면 시험: 확장의 pdfHtml 로 만든 페이지를 띄우고 파일을 넣는다 → 화면 찍기
import Module from "node:module"; import fs from "node:fs";
const orig = Module._load; Module._load = function (r, ...a) { return r === "vscode" ? {} : orig.call(this, r, ...a); };
const require = Module.createRequire(import.meta.url);
const { pdfHtml } = require("../ext/extension.js");
const { chromium } = require("../build/node_modules/playwright-core");
import http from "node:http"; import path from "node:path";
const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
const f = process.argv[2] || "t.pdf";
const srv = http.createServer((q, r) => {
  const u = decodeURIComponent(new URL(q.url, "http://x").pathname);
  if (u === "/pdf.html") { let h = fs.readFileSync(ROOT + "/ext/media/pdfjs/web/viewer.html", "utf8"); h = pdfHtml(h, `http://127.0.0.1:${srv.address().port}`, "/ext/media/pdfjs/web/", "/ext/media/pdf-bridge.js", !!process.env.VIEW, { dark: !!process.env.DARK, vsDark: false, paper: process.env.PAPER !== "0" });
    h = h.replace("<head>", `<head><script>window.acquireVsCodeApi=()=>({postMessage(m){(window.__msgs=window.__msgs||[]).push(m);if(m.type==="ready")setTimeout(()=>window.postMessage({type:"load",ext:"pdf",name:"${f}",src:"/test/samples/${f}",bytes:null},"*"),10)},setState(){},getState(){}});</script>`);
    r.writeHead(200, { "content-type": "text/html" }); return r.end(h); }
  const p = path.join(ROOT, u); if (!fs.existsSync(p) || fs.statSync(p).isDirectory()) { r.writeHead(404); return r.end(); }
  const ext = path.extname(p); r.writeHead(200, { "content-type": { ".mjs": "text/javascript", ".js": "text/javascript", ".css": "text/css", ".wasm": "application/wasm", ".svg": "image/svg+xml", ".ftl": "text/plain" }[ext] || "application/octet-stream" }); fs.createReadStream(p).pipe(r);
});
await new Promise((ok) => srv.listen(0, "127.0.0.1", ok));
const b = await chromium.launch({ executablePath: "/usr/bin/google-chrome", headless: true, args: ["--no-sandbox", "--force-dark-mode"] });
const pg = await b.newPage({ viewport: { width: 1400, height: 900 }, colorScheme: "dark" });
const errs = []; pg.on("pageerror", (e) => errs.push(e.message));
await pg.goto(`http://127.0.0.1:${srv.address().port}/pdf.html`);
await pg.waitForTimeout(5000);
fs.mkdirSync(ROOT + "/test/out", { recursive: true }); await pg.screenshot({ path: ROOT + "/test/out/" + (process.env.DARK ? "pdf-dark.png" : "pdf.png") });
console.log("pages", await pg.evaluate(() => window.PDFViewerApplication && PDFViewerApplication.pagesCount), "editorButtons", await pg.evaluate(() => { const e = document.getElementById("editorModeButtons"); return e ? getComputedStyle(e).display : "없음"; }), "editMode", await pg.evaluate(() => PDFViewerApplicationOptions.get("annotationEditorMode")), "dark", await pg.evaluate(() => document.documentElement.classList.contains("fx-dark")), "pageColors", await pg.evaluate(() => PDFViewerApplicationOptions.get("forcePageColors")), "errors", errs);
await b.close(); srv.close();
