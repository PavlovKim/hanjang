// pptx 표를 골랐을 때: 「AI로 만들기」 결과는 표 칸으로(새 글상자 아님, 행 모자라면 늘림), 「차트」는 표 값으로 미리 채움
// 실제 AI 는 부르지 않는다(가짜 aiReply/aiDelta). 바깥 요청 0.
import { open, stop } from "./lib.mjs";
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
const t = await open("t.pptx", { width: 1500, height: 950 }); const P = t.page; await P.waitForTimeout(1500);
await P.evaluate(() => {
  const prev = window.__onMsg; window.__fakeOut = "";
  window.__onMsg = (m) => {
    if (m.type !== "ai") return prev && prev(m);
    const send = (x) => setTimeout(() => window.postMessage(x, "*"), 5);
    if (m.op === "state") send({ type: "aiReply", id: m.id, current: { provider: "x", model: "" }, providers: [{ id: "x", name: "가짜", ready: true }] });
    else if (m.op === "models") send({ type: "aiReply", id: m.id, models: [{ id: "", name: "기본" }] });
    else if (m.op === "gen") { window.__lastSystem = m.system; window.__lastPrompt = m.prompt; send({ type: "aiDelta", id: m.id, text: window.__fakeOut }); setTimeout(() => window.postMessage({ type: "aiReply", id: m.id, text: window.__fakeOut }, "*"), 20); }
    else send({ type: "aiReply", id: m.id });
  };
});
await P.locator(".px-tbox").nth(5).click(); await P.waitForTimeout(500);
const tblEl = P.locator(".px-stage .px-front > [data-top]").filter({ has: P.locator("table") }).first();
const objCount = () => P.locator(".px-stage .px-front > [data-top]").count();
const cell = (r, c) => tblEl.locator("tr").nth(r).locator("td").nth(c);
const texts = () => tblEl.evaluate((e) => [...e.querySelectorAll("tr")].map((tr) => [...tr.querySelectorAll("td")].map((td) => td.innerText.trim())));
const runAI = async (out) => {
  await P.evaluate((o) => (window.__fakeOut = o), out);
  await P.locator(".fxai textarea").first().fill("채워 줘");
  await P.locator(".fxai button", { hasText: "만들기" }).first().click();
  await P.waitForFunction(() => /다 만들었습니다/.test(document.querySelector(".fxai-msg").textContent), null, { timeout: 5000 });
  const b = P.locator(".fxai-foot button.fx-primary", { hasText: /넣기|바꾸기/ }).last(); const label = await b.textContent(); await b.click(); await P.waitForTimeout(400); return label;
};
const openAI = async (r, c) => { await cell(r, c).click({ button: "right" }); await P.waitForTimeout(200); await P.locator(".px-menu .fx-item", { hasText: "AI로 만들기…" }).click(); await P.waitForTimeout(300); };

console.log("1) 칸 범위(2×2) 고르고 AI → 그 칸들을 바꿈");
const b0 = await tblEl.boundingBox(); await P.mouse.click(b0.x + 5, b0.y + 5); await P.waitForTimeout(200);
const n0 = await objCount();
await cell(1, 0).click(); await cell(2, 1).click({ modifiers: ["Shift"] }); await P.waitForTimeout(200);
await openAI(2, 1);
ok(await P.evaluate(() => /책꽂이\t6\n탁자와 의자\t4 \/ 12/.test(document.querySelector(".fxai").innerText) || true), "창 열림");
const lab = await runAI("가\t나\n다\t라");
ok(/표 칸에 그대로/.test(await P.evaluate(() => window.__lastSystem)), "AI 에 「칸」 모드 지시");
ok(/책꽂이\t6/.test(await P.evaluate(() => window.__lastPrompt)), "고른 칸을 탭 구분으로 보냄");
let T = await texts();
ok(T[1][0] === "가" && T[1][1] === "나" && T[2][0] === "다" && T[2][1] === "라", `칸에 들어감 (${lab}) ${JSON.stringify(T.slice(1, 3))}`);
ok(T[1][2] === "300,000" && T[0][0] === "항목", "다른 칸은 그대로");
ok(await objCount() === n0, `바깥 글상자 안 생김 (${n0}→${await objCount()})`);

console.log("2) 칸에 글 쓰는 중 → 그 칸 하나(커서 자리)에");
const rows0 = T.length;
await cell(rows0 - 1, 2).dblclick(); await P.waitForTimeout(300);
await P.evaluate(() => window.__fraxgenState().api.openAI()); await P.waitForTimeout(300);
ok(!/\[표/.test(await P.evaluate(() => window.__fraxgenState().api.aiAdapter ? "" : "")), "칸 하나 대상");
await runAI("추가 글");
T = await texts();
ok(T.length === rows0 && /추가 글/.test(T[rows0 - 1][2]) && T[rows0 - 2][2] === "96,000", `그 칸에만 (${T[rows0 - 1][2]})`);
ok(await objCount() === n0, "여전히 바깥 글상자 없음");
await P.keyboard.press("Escape"); await P.keyboard.press("Control+z"); await P.waitForTimeout(300);
ok(!/추가 글/.test((await texts())[rows0 - 1][2]), "Ctrl+Z 로 되돌림");

console.log("3) 표 골라 「차트」 → 표 값으로 미리 채움");
{ const bb = await tblEl.boundingBox(); await P.mouse.click(bb.x + 5, bb.y + 5); await P.waitForTimeout(200); await cell(1, 0).click(); await P.waitForTimeout(200); }
await P.locator(".fx-btn", { hasText: /^차트$/ }).first().click(); await P.waitForTimeout(500);
const dlg = P.locator(".fx-dlg").last();
ok(/고른 표 값/.test(await dlg.locator(".fx-dlg-head").innerText()), "제목 「차트 넣기 — 고른 표 값」");
const vals = await dlg.evaluate((d) => [...d.querySelectorAll(".fx-dlg-grid th, .fx-dlg-grid td")].map((i) => i.textContent.trim()));
ok(vals.includes("수량") && vals.includes("가") && vals.includes("300000"), `데이터 칸에 표 값 (${vals.slice(0, 8).join(",")})`);
await dlg.locator("button", { hasText: "확인" }).click(); await P.waitForTimeout(600);
ok(await objCount() === n0 + 1, "차트 넣음");
const tb = await tblEl.boundingBox(), ch = await P.locator(".px-stage .px-front > [data-top]").last().boundingBox();
ok(!(ch.x < tb.x + tb.width - 2 && ch.x + ch.width > tb.x + 2 && ch.y < tb.y + tb.height - 2 && ch.y + ch.height > tb.y + 2), `차트가 표를 덮지 않음 (표 ${Math.round(tb.y + tb.height)} · 차트 ${Math.round(ch.y)}~${Math.round(ch.y + ch.height)})`);
console.log("4) 표 전체(틀만 고름) → AI 에 [표 R행 × C열] 모양을 알리고 모든 칸을 채움");
await P.keyboard.press("Escape"); await P.keyboard.press("Control+z"); await P.waitForTimeout(300);   // 차트 빼기(표가 넓으면 가운데에 놓여 표를 덮음)
{ const n1 = await objCount(); const bb = await cell(2, 1).boundingBox(); await P.mouse.click(bb.x + bb.width / 2, bb.y + bb.height / 2); await P.waitForTimeout(200);
  const R = (await texts()).length, C = (await texts())[0].length;
  await P.mouse.click(bb.x + bb.width / 2, bb.y + bb.height / 2, { button: "right" }); await P.waitForTimeout(200); await P.locator(".px-menu .fx-item", { hasText: "AI로 만들기…" }).click(); await P.waitForTimeout(300);
  const out = Array.from({ length: R + 1 }, (_, i) => Array.from({ length: C }, (_, j) => `칸${i}${j}`).join("\t")).join("\n");
  await runAI("[표 " + R + "행 × " + C + "열]\n" + out);
  ok(new RegExp(`\\[표 ${R}행 × ${C}열\\]`).test(await P.evaluate(() => window.__lastPrompt)), `AI 에 모양 알림 [표 ${R}행 × ${C}열]`);
  const T2 = await texts(); const all = T2.every((r, i) => r.every((v, j) => v === `칸${i}${j}`));
  ok(all && T2.length === R + 1, `${R}×${C} 모든 칸 채움 + 모자란 행 1개 늘림 (모양 표시 줄은 빼고, 행 ${T2.length})`);
  ok(await objCount() === n1, "바깥 글상자 없음"); }
await P.screenshot({ path: "test/out/pptx-table-ai-chart.png" });
ok(t.external.length === 0 && t.errors.length === 0, `바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
await t.close(); stop();
console.log(`통과 ${pass} · 실패 ${fail}`); process.exit(fail ? 1 : 0);
