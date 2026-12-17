// 어두운 화면 — 시트(xlsx · csv · 보기 전용): node test/dark-sheet.test.mjs
// 화면(머리글·수식 입력줄·시트 탭·메뉴·대화 상자·자동 완성·찾기 창)은 어둡게, 셀 영역(.xs-scroll.fx-paper)은
// 「종이 어둡게」일 때만 뒤집힘 · 차트는 원래 색 · 편집 · 실시간 전환 · 바깥 요청 0 · 오류 0. 스크린숏 test/out/dark-sheet-*.png
import { open, stop } from "./lib.mjs"; import { darkAudit } from "./dark-lib.mjs";
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
const audit = async (P, label) => {
  const a = await darkAudit(P, { skip: [".xs-prpage"] });
  ok(a.bright.length === 0, `${label} 밝은 바탕 없음 ${a.bright.slice(0, 3).join(" | ")}`);
  ok(a.lowContrast.length === 0, `${label} 글자 대비 ${a.lowContrast.slice(0, 3).join(" | ")}`);
};
// 화면 한 점의 색(스크린숏을 페이지 캔버스로 읽음)
const pixel = async (P, x, y) => {
  const b64 = (await P.screenshot({ clip: { x, y, width: 1, height: 1 } })).toString("base64");
  return P.evaluate(async (b64) => { const im = await createImageBitmap(await (await fetch("data:image/png;base64," + b64)).blob()); const c = new OffscreenCanvas(1, 1), g = c.getContext("2d"); g.drawImage(im, 0, 0); return [...g.getImageData(0, 0, 1, 1).data.slice(0, 3)]; }, b64);
};
const L = (p) => (p[0] * 0.2126 + p[1] * 0.7152 + p[2] * 0.0722);
// 빈 칸 바탕 한 점과 그 칸 오른쪽 격자선 한 점
const cellAndLine = async (P, a) => {
  const r = await P.evaluate((a) => { const q = window.__fxSheet.rect(a); return q; }, a);
  const x = await P.evaluate((a) => { const t = window.__fxSheet.rect(a); return t.x; }, a);
  const body = await pixel(P, Math.round(r.x), Math.round(r.y));
  // 격자선: 칸 가운데에서 오른쪽으로 가며 가장 다른 점
  let best = body, bd = 0;
  for (let dx = 20; dx < 90; dx++) { const p = await pixel(P, Math.round(x + dx), Math.round(r.y)); const d = Math.abs(L(p) - L(body)); if (d > bd) { bd = d; best = p; } }
  return { body, line: best, diff: bd };
};

for (const q of ["&dark=1", "&dark=1&paper=0", ""]) {
  const name = q.includes("paper=0") ? "dark-paperlight" : q ? "dark" : "light";
  const t = await open("t.xlsx", { query: q }); const P = t.page; await P.waitForTimeout(800);
  const info = await P.evaluate(() => { const s = document.querySelector(".xs-scroll"); return { paper: s.classList.contains("fx-paper"), filter: getComputedStyle(s).filter, cls: document.body.className }; });
  ok(info.paper, `${name} 셀 영역이 종이(.fx-paper)`);
  if (name === "dark") ok(/invert/.test(info.filter), `${name} 셀 영역 뒤집힘 (${info.filter})`);
  else ok(info.filter === "none", `${name} 셀 영역 필터 없음`);
  const c = await cellAndLine(P, "H20");
  if (name === "dark") ok(L(c.body) < 60, `${name} 빈 칸 어두움 ${c.body}`);
  else ok(L(c.body) > 240, `${name} 빈 칸 흰색 ${c.body}`);
  ok(c.diff > 25, `${name} 격자선 보임(밝기 차 ${c.diff.toFixed(0)})`);
  if (q) {
    await audit(P, `${name} 처음 화면`);
    const hd = await P.evaluate(() => getComputedStyle(document.querySelector(".xs-colhead")).backgroundColor);
    ok(hd !== "rgb(248, 249, 250)", `${name} 열 머리글 어두움 ${hd}`);
    await t.shot(`out/dark-sheet-${name}.png`);
    // 셀 오른쪽 단추 메뉴
    const r = await P.evaluate(() => window.__fxSheet.rect("C5"));
    await P.mouse.click(r.x, r.y, { button: "right" }); await P.waitForSelector(".fx-menu");
    await audit(P, `${name} 셀 메뉴`); await t.shot(`out/dark-sheet-${name}-menu.png`);
    await P.keyboard.press("Escape"); await P.mouse.click(5, 5); await P.waitForTimeout(100);
    // 셀 서식 대화 상자
    await P.evaluate(() => window.__fxSheet.select("C5")); await P.keyboard.press("Control+1"); await P.waitForSelector(".fx-dlg-back"); await P.waitForTimeout(150);
    await audit(P, `${name} 셀 서식 대화 상자`); await t.shot(`out/dark-sheet-${name}-dialog.png`);
    await P.keyboard.press("Escape"); await P.waitForTimeout(100);
    if (await P.$(".fx-dlg-back")) await P.click('.fx-dlg-back button:has-text("취소")').catch(() => {});
    // 찾기 창
    await P.evaluate(() => window.__fxSheet.select("C5")); await P.keyboard.press("Control+f"); await P.waitForSelector(".xs-find");
    await audit(P, `${name} 찾기 창`); await P.keyboard.press("Escape");
    // 편집 + 함수 자동 완성
    await P.evaluate(() => window.__fxSheet.select("J30")); await P.keyboard.type("=SU");
    await P.waitForFunction(() => { const n = document.querySelector(".xs-ac"); return n && n.style.display !== "none"; });
    await audit(P, `${name} 자동 완성 목록`); await t.shot(`out/dark-sheet-${name}-ac.png`);
    await P.keyboard.press("Escape"); if (await P.evaluate(() => window.__fxSheet.editing())) await P.keyboard.press("Escape");   // 첫 Esc 는 목록만 닫음
    await P.evaluate(() => window.__fxSheet.select("J30")); await P.keyboard.type("=2+3*4"); await P.keyboard.press("Enter");
    ok(await P.evaluate(() => window.__fxSheet.text("J30")) === "14", `${name} 셀 편집 → 계산 14`);
    await P.evaluate(() => window.__fxSheet.select("J31")); await P.keyboard.type("가나다");
    const edc = await P.evaluate(() => { const e = document.querySelector(".xs-ed"); return { cls: e.className, inPaper: !!e.closest(".fx-paper") }; });
    ok(!/idle/.test(edc.cls) && edc.inPaper, `${name} 편집 칸 셀 위에 보임(종이 안)`);
    await t.shot(`out/dark-sheet-${name}-edit.png`);
    await P.keyboard.press("Enter");
    ok(await P.evaluate(() => window.__fxSheet.text("J31")) === "가나다", `${name} 글자 입력`);
    // 저장 파일은 원래 색(셀 채우기·글자색 바뀌지 않음)
    const b = await t.save(`out/dark-sheet-${name}.xlsx`); ok(b.length > 1000, `${name} 저장 ${b.length}B`);
  } else {
    ok(!/fx-dark/.test(info.cls), "밝은 화면 그대로");
  }
  // 테마 메시지로 실시간 전환
  await P.evaluate(() => window.postMessage({ type: "theme", theme: { dark: true, vsDark: true, paper: true } }, "*")); await P.waitForTimeout(150);
  ok(await P.evaluate(() => /invert/.test(getComputedStyle(document.querySelector(".xs-scroll")).filter) && document.body.classList.contains("fx-dark")), `${name} → theme 메시지로 어둡게(종이 어둡게)`);
  await audit(P, `${name} → 전환 뒤`);
  await P.evaluate(() => window.postMessage({ type: "theme", theme: { dark: false, vsDark: false, paper: true } }, "*")); await P.waitForTimeout(150);
  ok(await P.evaluate(() => !document.body.classList.contains("fx-dark") && getComputedStyle(document.querySelector(".xs-scroll")).filter === "none" && getComputedStyle(document.querySelector(".xs-colhead")).backgroundColor === "rgb(248, 249, 250)"), `${name} → theme 메시지로 밝게 되돌림`);
  ok(t.external.length === 0 && t.errors.length === 0, `${name} 바깥 요청·오류 없음 ${t.external.slice(0, 1)} ${t.errors.slice(0, 1)}`);
  await t.close();
}

// 차트: 종이 어둡게여도 원래 색
{
  const t = await open("charts.xlsx", { query: "&dark=1" }); const P = t.page; await P.waitForTimeout(1200);
  const ch = await P.evaluate(() => { const n = document.querySelector(".xs-obj.k-chart .xs-objc"); return n && { noinv: n.classList.contains("fx-noinv"), f: getComputedStyle(n).filter }; });
  ok(ch && ch.noinv && /invert/.test(ch.f), `차트 다시 뒤집어 원래 색 ${JSON.stringify(ch)}`);
  await audit(P, "charts.xlsx 어둡게");
  await t.shot("out/dark-sheet-charts.png");
  ok(t.external.length === 0 && t.errors.length === 0, `charts 바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
  await t.close();
}
// csv · 보기 전용
for (const [f, q, label] of [["utf8bom.csv", "&dark=1", "csv"], ["t.xlsx", "&view=1&dark=1", "보기 전용"], ["styled.xls", "&dark=1", "xls"]]) {
  const t = await open(f, { query: q }); const P = t.page; await P.waitForTimeout(800);
  ok(await P.evaluate(() => /invert/.test(getComputedStyle(document.querySelector(".xs-scroll")).filter)), `${label} 셀 영역 어둡게`);
  await audit(P, `${label} 화면`);
  if (label === "보기 전용") {
    const r = await P.evaluate(() => window.__fxSheet.rect("B3")); await P.mouse.click(r.x, r.y, { button: "right" }); await P.waitForSelector(".fx-menu");
    await audit(P, `${label} 메뉴`); await P.keyboard.press("Escape");
  }
  await t.shot(`out/dark-sheet-${label === "csv" ? "csv" : label === "xls" ? "xls" : "view"}.png`);
  ok(t.external.length === 0 && t.errors.length === 0, `${label} 바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
  await t.close();
}
stop();
console.log(`통과 ${pass} 실패 ${fail}`); process.exit(fail ? 1 : 0);
