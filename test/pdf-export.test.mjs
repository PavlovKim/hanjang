// 공용 인쇄·PDF 내보내기(Fx.exportPdf) 시험 — hwpx 쪽 SVG(한글 글꼴)와 캔버스 쪽을 PDF 로 묶어 pdftoppm 으로 그려 본다
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import { execFileSync } from "node:child_process";
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const t = await open("t.hwpx"); const p = t.page; await p.waitForTimeout(1500);
const r = await p.evaluate(async () => {
  let sent = null;
  window.__onMsg = (m) => { if (m.type === "exportPdf") { sent = m; setTimeout(() => window.postMessage({ type: "exportPdfDone", ok: true, path: "/tmp/x.pdf" }, "*"), 10); } };
  const doc = window.__fraxgenState().doc, n = Math.min(2, doc.pageCount());
  const pages = [];
  for (let i = 0; i < n; i++) pages.push({ w: 595.3, h: 841.9, draw: async () => doc.renderPageSvg(i) });
  pages.push({ w: 841.9, h: 595.3, draw: async ({ wpx, hpx }) => { const c = document.createElement("canvas"); c.width = wpx; c.height = hpx; const g = c.getContext("2d"); g.fillStyle = "#c5221f"; g.fillRect(40, 40, wpx - 80, 60); g.fillStyle = "#000"; g.font = "48px '맑은 고딕'"; g.fillText("가로 쪽 캔버스 시험 가나다", 60, 200); return c; } });
  const res = await window.Fx.exportPdf(pages, { name: "t" });
  return { n: pages.length, ok: res.ok, size: res.bytes.length, sent: !!sent, b: Array.from(sent.bytes instanceof Uint8Array ? sent.bytes : new Uint8Array(sent.bytes)) };
});
fs.writeFileSync("test/out/export.pdf", Buffer.from(r.b));
ok(r.sent && r.ok, "확장에 PDF 보냄·저장 응답");
const info = execFileSync("pdfinfo", ["test/out/export.pdf"]).toString();
ok(new RegExp(`Pages:\\s+${r.n}`).test(info), `PDF ${r.n}쪽 (${Math.round(r.size / 1024)}KB)`);
ok(/Page size:\s+595\.3 x 841\.9/.test(info), "A4 쪽 크기");
execFileSync("pdftoppm", ["-png", "-r", "40", "test/out/export.pdf", "test/out/export"]);
ok(fs.existsSync("test/out/export-1.png") && fs.existsSync(`test/out/export-${r.n}.png`), "pdftoppm 으로 그려짐");
ok(t.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0");
await t.close(); stop();
