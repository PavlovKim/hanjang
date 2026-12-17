// docx 인쇄·PDF 내보내기: 파일 ▸ PDF로 내보내기·인쇄 → 쪽마다 그림 → Fx.exportPdf → 확장에 PDF 전달(하네스가 응답) → pdfinfo/pdftoppm
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import { execFileSync } from "node:child_process";
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const t = await open("t.docx"); const p = t.page; await p.waitForTimeout(1500);
await p.evaluate(() => { window.__pdfSent = null; window.__onMsg = (m) => { if (m.type === "exportPdf") { window.__pdfSent = Array.from(m.bytes instanceof Uint8Array ? m.bytes : new Uint8Array(m.bytes)); setTimeout(() => window.postMessage({ type: "exportPdfDone", ok: true, path: "/tmp/t.pdf" }, "*"), 10); } }; });
const nPages = await p.locator(".layout-page").count();
await p.getByRole("button", { name: "파일", exact: true }).click(); await p.waitForTimeout(200);
ok(await p.getByText("PDF로 내보내기·인쇄").count() > 0, "파일 메뉴에 「PDF로 내보내기·인쇄」");
const t0 = Date.now();
await p.getByText("PDF로 내보내기·인쇄").first().click();
await p.waitForFunction(() => window.__pdfSent, null, { timeout: 120000 });
const ms = Date.now() - t0;
const b = Buffer.from(await p.evaluate(() => window.__pdfSent)); fs.writeFileSync("test/out/docx-export.pdf", b);
const info = execFileSync("pdfinfo", ["test/out/docx-export.pdf"]).toString();
ok(new RegExp(`Pages:\\s+${nPages}\\b`).test(info), `PDF ${nPages}쪽 (${Math.round(b.length / 1024)}KB, ${ms}ms)`);
ok(/Page size:\s+612 x 792/.test(info), "쪽 크기 = 문서 용지(Letter 612×792pt)");
execFileSync("pdftoppm", ["-png", "-r", "60", "-f", "1", "-l", "2", "test/out/docx-export.pdf", "test/out/docx-export"]);
// 첫 쪽이 하얗기만 하지 않은지(글자가 그려졌는지): PNG 크기로 대충
const png = fs.readFileSync(fs.existsSync("test/out/docx-export-1.png") ? "test/out/docx-export-1.png" : "test/out/docx-export-01.png");
ok(png.length > 20000, `첫 쪽에 내용이 그려짐 (${png.length}B)`);
ok(/PDF 저장/.test(await p.locator("#status").textContent()), "상태 줄에 저장 알림");
// Ctrl+P 도 같은 일
await p.evaluate(() => { window.__pdfSent = null; });
await p.getByText("2026-09-07").first().click(); await p.keyboard.press("Control+p");
await p.waitForFunction(() => window.__pdfSent, null, { timeout: 120000 }).then(() => ok(true, "Ctrl+P 로도 PDF"), () => ok(false, "Ctrl+P 로도 PDF"));
ok(t.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0 " + t.errors.join("|") + t.external.join(" "));
await t.close(); stop();
