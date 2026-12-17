// 마크다운: 커서가 표 안이면 「AI로 만들기」 결과를 그 칸부터 표에 채운다(표 밖 문단 아님, 행 늘림, 저장 글도 표)
import { open, stop } from "./lib.mjs";
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
const t = await open("t.md"); const p = t.page; await p.waitForTimeout(1200);
await p.evaluate(() => {
  const prev = window.__onMsg;
  window.__onMsg = (m) => {
    if (m && m.type === "ai") {
      const R = (x) => window.postMessage({ type: "aiReply", id: m.id, ...x }, "*");
      if (m.op === "state") R({ current: { provider: "x", model: "" }, providers: [{ id: "x", name: "가짜", ready: true }] });
      else if (m.op === "models") R({ models: [{ id: "", name: "기본" }] });
      else if (m.op === "gen") { window.__gen = m; window.postMessage({ type: "aiDelta", id: m.id, text: window.__fake }, "*"); setTimeout(() => R({ done: true }), 50); }
      else R({});
      return;
    }
    prev && prev(m);
  };
});
const tbl = p.locator(".mdroot .ProseMirror table.children").first();
ok(await tbl.count() === 1, "표 있음");
const rows0 = await tbl.locator("tr").count(), paras0 = await p.locator(".mdroot .ProseMirror p").count();
const cellLoc = tbl.locator("tr").nth(1).locator("td").first(); await cellLoc.click(); await p.waitForTimeout(200);
await p.evaluate((x) => (window.__fake = x), "가\t나\n다\t라\n마\t바\n사\t아\n자\t차");
await p.evaluate(() => window.postMessage({ type: "aiOpen" }, "*")); await p.waitForSelector(".fxai");
await p.fill(".fxai textarea", "채워 줘"); await p.click(".fxai button:has-text('만들기')");
await p.waitForFunction(() => /다 만들었습니다/.test(document.querySelector(".fxai-msg").textContent));
ok(/표 칸에 그대로/.test(await p.evaluate(() => window.__gen.system)), "AI 에 칸 모드 지시");
await p.locator(".fxai-foot button.fx-primary", { hasText: /넣기|바꾸기/ }).last().click(); await p.waitForTimeout(400);
const T = await tbl.evaluate((e) => [...e.querySelectorAll("tr")].map((tr) => [...tr.querySelectorAll("td,th")].map((c) => c.innerText.trim())));
ok(T[1][0] === "가" && T[1][1] === "나" && T[2][0] === "다" && T[5] && T[5][0] === "자", `칸에 채움 ${JSON.stringify(T.slice(1, 3))}`);
ok(T.length >= 6 && T.length >= rows0, `행 ${rows0}→${T.length}`);
ok(await p.locator(".mdroot .ProseMirror p").count() - paras0 === (T.length - rows0) * 4, "표 밖 문단 안 생김(늘린 행의 칸 문단만 늘어남)");
const md = await p.evaluate(() => new TextDecoder().decode(window.__fraxgenState ? window.__fraxgenState().getBytes() : new Uint8Array()));
ok(!md || /\| *가 *\| *나 *\|/.test(md), "저장 글도 표 줄(| 가 | 나 |)");
await p.keyboard.press("Control+z"); await p.waitForTimeout(300);
ok(await tbl.locator("tr").count() === rows0, "Ctrl+Z 한 번에 되돌림");
ok(t.external.length === 0 && t.errors.length === 0, `바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
await t.close(); stop(); console.log(`통과 ${pass} · 실패 ${fail}`); process.exit(fail ? 1 : 0);
