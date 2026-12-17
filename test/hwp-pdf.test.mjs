// 인쇄 / PDF: Alt+P · 파일 차림표 → 공용 Fx.exportPdf → 쪽 수·용지 크기(pt) 확인 (node test/hwp-pdf.test.mjs)
import { open, ok, finish, D, clickAt, bodyPara, menu } from "./hwp-help.mjs";

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} PDF`);
  const t = await open("t." + ext, { query: process.env.HWP_QUERY || "" }); await t.page.waitForTimeout(300);   // HWP_QUERY="&dark=1" 이면 어두운 화면에서
  // 하네스: 확장 대신 저장 끝을 알린다
  await t.page.evaluate(() => { const prev = window.__onMsg; window.__onMsg = (m) => { if (prev) try { prev(m); } catch {} if (m.type === "exportPdf") setTimeout(() => window.postMessage({ type: "exportPdfDone", ok: true, path: "/tmp/x.pdf" }, "*"), 10); }; });
  await clickAt(t, await bodyPara(t), 0);
  const pc = await D(t, "return doc.pageCount()");
  const pdfInfo = () => t.page.evaluate(() => {
    const m = window.__msgs.filter((x) => x.type === "exportPdf").at(-1); if (!m) return null;
    const b = m.bytes instanceof Uint8Array ? m.bytes : new Uint8Array(m.bytes);
    let s = ""; for (let i = 0; i < b.length; i++) s += String.fromCharCode(b[i]);
    const boxes = [...s.matchAll(/\/MediaBox\s*\[\s*([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+([\d.]+)\s*\]/g)].map((x) => [+x[3] - +x[1], +x[4] - +x[2]]);
    return { head: s.slice(0, 5), size: b.length, pages: (s.match(/\/Type\s*\/Page[^s]/g) || []).length, boxes, n: window.__msgs.filter((x) => x.type === "exportPdf").length };
  });
  // Alt+P (한글: 인쇄) → PDF
  await t.page.keyboard.press("Alt+p");
  await t.page.waitForFunction(() => /저장했습니다|그만뒀/.test(document.querySelector("#status").textContent), null, { timeout: 60000 });
  const a = await pdfInfo();
  ok(a && a.head === "%PDF-", `Alt+P → PDF 만들어 확장에 보냄 (${a && Math.round(a.size / 1024)}KB)`);
  ok(a && a.pages === pc, `쪽 수 같음 (${a && a.pages} / ${pc})`);
  const pi = JSON.parse(await D(t, "return doc.getPageInfo(0)"));
  const w = pi.width * 0.75, h = pi.height * 0.75;
  ok(a && a.boxes.length && Math.abs(a.boxes[0][0] - w) < 1 && Math.abs(a.boxes[0][1] - h) < 1, `용지 크기 pt (${a && a.boxes[0]} ≈ ${w.toFixed(2)}×${h.toFixed(2)})`);
  if (ext === "hwpx") ok(Math.abs(w - 595.28) < 1.5 && Math.abs(h - 841.89) < 1.5, "A4 = 595.28×841.89pt");
  ok(/인쇄용 PDF/.test(await t.page.textContent("#status")), "상태: 인쇄용 PDF 저장 안내");
  // 파일 차림표 → PDF 로 저장
  const n1 = a.n;
  const items = await (async () => { await t.page.click('button[title="파일 차림표"]'); return t.page.$$eval(".fx-menu .fx-item > span:first-child", (x) => x.map((e) => e.textContent.trim())); })();
  const label = items.find((x) => /PDF/.test(x) && !/인쇄/.test(x)) || items.find((x) => /PDF/.test(x));
  await t.page.click(`.fx-menu .fx-item:has(> span:text-is("${label}"))`);
  await t.page.waitForFunction((n) => window.__msgs.filter((x) => x.type === "exportPdf").length > n, n1, { timeout: 60000 });
  await t.page.waitForFunction(() => /^PDF 로 저장했습니다|그만뒀/.test(document.querySelector("#status").textContent), null, { timeout: 60000 });   // 두 번째 저장 끝(공용 pdfBusy 풀림)까지
  ok(true, `파일 차림표 「${label}」 → PDF 한 번 더`);
  // 가로 용지도 쪽 크기를 따른다
  await D(t, "const d=JSON.parse(doc.getPageDef(0)); doc.setPageDef(0, JSON.stringify({...d, landscape:true})); T.renderAll()");
  await D(t, "T.exportPdf(true)");
  await t.page.waitForFunction((n) => window.__msgs.filter((x) => x.type === "exportPdf").length > n + 1, n1, { timeout: 60000 }).catch(async (e) => { console.log("  상태:", await t.page.textContent("#status"), "\n  오류:", t.errors.join(" | ").slice(0, 800), "\n  기록:", t.logs.slice(-6).join(" | ").slice(0, 1500)); throw e; });
  const b = await pdfInfo();
  ok(b.boxes[0][0] > b.boxes[0][1], `가로 용지 → PDF 쪽도 가로 (${b.boxes[0]})`);
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
  await t.close();
}
finish();
