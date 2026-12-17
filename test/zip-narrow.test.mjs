// zip 좁은 화면: 옆자리가 좁으면 미리보기가 목록 아래로 내려가 화면 폭을 다 쓴다(글자가 세로로 쪼개지지 않음) · 가로 넘침 0 · 넓으면 옆에
import { open, stop } from "./lib.mjs";
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
for (const q of ["", "&dark=1"]) for (const w of [320, 520, 760, 1200]) {
  const t = await open("t.zip", { width: w, height: 800, query: q }); const P = t.page; await P.waitForTimeout(800);
  await P.locator("table.ziplist tr", { hasText: /\.txt/ }).first().click(); await P.waitForTimeout(400);
  const r = await P.evaluate(() => { const p = document.querySelector(".zippre").getBoundingClientRect(), l = document.querySelector(".zipleft").getBoundingClientRect(); return { pw: p.width, below: p.top >= l.bottom - 1, sx: document.documentElement.scrollWidth - innerWidth }; });
  const tag = `${q ? "어둡게" : "밝게"} ${w}px`;
  ok(r.sx <= 0, `${tag}: 가로 넘침 없음 (${r.sx})`);
  ok(r.pw >= Math.min(340, w - 40), `${tag}: 미리보기 폭 ${Math.round(r.pw)}px (세로로 쪼개지지 않음)`);
  if (w >= 1200) ok(!r.below, `${tag}: 넓으면 목록 옆`); else if (w <= 520) ok(r.below, `${tag}: 좁으면 목록 아래`);
  ok(t.errors.length === 0 && t.external.length === 0, `${tag}: 오류·바깥 요청 없음`);
  await t.close();
}
stop(); console.log(`통과 ${pass} 실패 ${fail}`); process.exit(fail ? 1 : 0);
