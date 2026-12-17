// 어두운 화면 — 공용 도구(lib/fxshape · fxchart · fxai · fxruler): 색 판 · 선 목록 · 도형 격자 · AI 창 · 차트 데이터 창 · 눈금자
//  어두운 화면에서 darkAudit(해당 도구 밖은 건너뜀) 통과, 테마 메시지로 바뀌면 열린 창도 따라감, 바깥 요청·오류 없음
import { open, stop } from "./lib.mjs"; import { darkAudit } from "./dark-lib.mjs";
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
const OUT = new URL("./out/dark-shared", import.meta.url).pathname;   // 실행 위치와 무관하게 test/out/

// 라이브러리가 아직 안 올라온 편집기(한글은 차트 라이브러리를 늦게 부름)면 직접 올린다
const libs = (P) => P.evaluate(() => Promise.all([["fxshape", "FxShape"], ["fxchart", "FxChart"], ["fxai", "FxAI"], ["fxruler", "FxRuler"]].filter(([, g]) => !window[g])
  .map(([n]) => new Promise((ok) => { const s = document.createElement("script"); s.src = "/ext/media/lib/" + n + ".js"; s.onload = ok; document.head.append(s); }))));
// 대상 요소만 검사: body 바로 아래에서 대상을 품지 않은 가지는 건너뛴다
const audit = async (P, sel, extra = []) => {
  await P.evaluate((sel) => { const t = document.querySelector(sel); for (const c of document.body.children) c.toggleAttribute("data-askip", !c.contains(t)); }, sel);
  const r = await darkAudit(P, { skip: ["[data-askip]", ...extra] });
  await P.evaluate(() => document.querySelectorAll("[data-askip]").forEach((e) => e.removeAttribute("data-askip")));
  return r;
};
const check = async (P, sel, name, extra) => {
  const r = await audit(P, sel, extra);
  ok(r.bright.length === 0, `${name} 밝은 바탕 없음 ${r.bright.slice(0, 3).join(" | ")}`);
  ok(r.lowContrast.length === 0, `${name} 글자 대비 ${r.lowContrast.slice(0, 3).join(" | ")}`);
};
const menu = (P) => P.evaluate(() => {
  const m = document.createElement("div"); m.className = "fx-menu fxtest-m"; m.style.cssText = "left:300px;top:120px;display:flex;gap:8px";
  m.append(FxShape.swatches(() => {}, { none: "채우기 없음", cur: "#FF0000" }), FxShape.widthList(() => {}, 1), FxShape.dashList(() => {}, "dash"), FxShape.grid(() => {}));
  document.body.append(m);
});
const aiOpen = (P) => P.evaluate(() => {
  const prev = window.__onMsg;
  window.__onMsg = (m) => { if (m && m.type === "ai") { const R = (x) => window.postMessage({ type: "aiReply", id: m.id, ...x }, "*"); if (m.op === "state") R({ current: { provider: "claudecli", model: "" }, providers: [{ id: "claudecli", name: "Claude", ready: true }] }); else if (m.op === "models") R({ models: [{ id: "", name: "기본 모델" }] }); else R({}); return; } prev && prev(m); };
  FxAI.open({ kind: "text", selection: () => "선택한 글", context: () => "문서", insert: () => {} });
});
const theme = (P, dark) => P.evaluate((dark) => window.postMessage({ type: "theme", theme: { dark, vsDark: dark, paper: false } }, "*"), dark).then(() => P.waitForTimeout(150));
const bg = (P, sel) => P.evaluate((sel) => getComputedStyle(document.querySelector(sel)).backgroundColor, sel);

for (const f of ["t.hwp", "t.docx"]) {
  console.log(f);
  // ── 어두운 화면에서 열기
  {
    const t = await open(f, { query: "&dark=1&paper=0" }); const P = t.page; await P.waitForTimeout(2000); await libs(P); await P.mouse.move(1390, 890);
    // 눈금자
    await check(P, ".fxr-v", "세로 눈금자");
    const rv = await P.evaluate(() => { const v = document.querySelector(".fxr-v"), s = v.querySelector(".fxr-svg"); return { margin: getComputedStyle(v.querySelector(".fxr-vin")).backgroundColor, body: getComputedStyle(v.querySelector(".fxr-body")).backgroundColor, fill: getComputedStyle(s).fill, stroke: getComputedStyle(s).stroke }; });
    ok(rv.margin === "rgb(45, 45, 45)" && rv.body !== "rgb(255, 255, 255)", `눈금자 여백·본문 어둡게 ${rv.margin} / ${rv.body}`);
    ok(rv.fill !== "rgb(95, 99, 104)" && rv.stroke !== "rgb(122, 122, 122)", `눈금·숫자 밝게 ${rv.fill} / ${rv.stroke}`);
    await (await P.$(".fxr-v")).screenshot({ path: `${OUT}-${f}-vruler.png` });
    if (f === "t.hwp") await (await P.$(".hwpruler")).screenshot({ path: `${OUT}-${f}-hruler.png` });
    // 색 판 · 선 굵기 · 선 종류 · 도형 격자
    await menu(P);
    await check(P, ".fxtest-m", "색 판·선 목록·도형 격자", [".fx-swatches"]);   // 색 칸은 실제 색(문서 색)이라 뺀다
    const ico = await P.evaluate(() => { const p = document.querySelector('.fxtest-m .fx-shapebtn[data-prst="line"] path'); return getComputedStyle(p).stroke; });
    ok(ico !== "rgb(60, 74, 99)", `선 도형 아이콘이 바탕에 묻히지 않음 ${ico}`);
    const sw = await P.evaluate(() => [...document.querySelectorAll(".fxtest-m .fx-swatches span")].slice(0, 3).map((s) => getComputedStyle(s).backgroundColor).join(","));
    ok(sw === "rgb(0, 0, 0),rgb(67, 67, 67),rgb(102, 102, 102)", `색 칸은 실제 색 그대로 ${sw}`);
    await (await P.$(".fxtest-m")).screenshot({ path: `${OUT}-${f}-menu.png` });
    await P.evaluate(() => document.querySelector(".fxtest-m").remove());
    // 차트 데이터 창(미리보기 판은 문서 모습 — 흰 종이 그대로라 검사에서 뺀다)
    await P.evaluate(() => { FxChart.editDialog(null, { title: "차트" }); }); await P.waitForTimeout(300);
    const r = await darkAudit(P, { skip: [".fx-dlg-preview", ...(await P.evaluate(() => { for (const c of document.body.children) c.toggleAttribute("data-askip", !c.classList.contains("fx-dlg-back")); return ["[data-askip]"]; }))] });
    ok(r.bright.length === 0, `차트 창 밝은 바탕 없음 ${r.bright.slice(0, 3).join(" | ")}`);
    ok(r.lowContrast.length === 0, `차트 창 글자 대비 ${r.lowContrast.slice(0, 3).join(" | ")}`);
    ok(await bg(P, ".fx-dlg-preview svg rect") !== null && await P.evaluate(() => document.querySelector(".fx-dlg-preview svg rect").getAttribute("fill")) === "#fff", "차트 미리보기는 문서 모습(흰 종이)");
    await (await P.$(".fx-dlg-back .fx-dlg")).screenshot({ path: `${OUT}-${f}-chartdlg.png` });
    await P.keyboard.press("Escape"); await P.waitForTimeout(200);
    // AI 창
    await aiOpen(P); await P.waitForTimeout(600);
    await check(P, ".fxai", "AI 창");
    await (await P.$(".fxai .fx-dlg")).screenshot({ path: `${OUT}-${f}-ai.png` });
    ok(t.external.length === 0 && t.errors.length === 0, `바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
    await t.close();
  }
  // ── 밝은 화면에서 창을 연 채로 테마 메시지 → 따라감 → 되돌림
  {
    const t = await open(f); const P = t.page; await P.waitForTimeout(2000); await libs(P);
    await aiOpen(P); await P.waitForTimeout(600);
    const L = { dlg: await bg(P, ".fxai .fx-dlg"), ta: await bg(P, ".fxai textarea"), ruler: await bg(P, ".fxr-body") };
    ok(L.dlg === "rgb(255, 255, 255)" && L.ta === "rgb(255, 255, 255)" && L.ruler === "rgb(255, 255, 255)", `밝은 화면 그대로 ${JSON.stringify(L)}`);
    await theme(P, true);
    const D = { dlg: await bg(P, ".fxai .fx-dlg"), ta: await bg(P, ".fxai textarea"), ruler: await bg(P, ".fxr-body") };
    ok(D.dlg !== L.dlg && D.ta !== L.ta && D.ruler !== L.ruler, `테마 메시지로 열린 AI 창·눈금자 어둡게 ${JSON.stringify(D)}`);
    await check(P, ".fxai", "바뀐 뒤 AI 창");
    await P.click(".fxai .fx-dlg-foot .fx-btn:last-child").catch(() => P.keyboard.press("Escape")); await P.waitForTimeout(200);
    await P.evaluate(() => { FxChart.editDialog(null, { title: "차트" }); }); await P.waitForTimeout(300);
    const cd = await bg(P, ".fx-dlg-back .fx-dlg");
    await theme(P, false);
    const cl = await bg(P, ".fx-dlg-back .fx-dlg");
    ok(cd !== "rgb(255, 255, 255)" && cl === "rgb(255, 255, 255)", `열린 차트 창도 밝게 되돌아감 ${cd} → ${cl}`);
    ok(t.external.length === 0 && t.errors.length === 0, `바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
    await t.close();
  }
}
stop();
console.log(`통과 ${pass} 실패 ${fail}`); process.exit(fail ? 1 : 0);
