// pptx 표 옮기기: 표를 고른 뒤(칸 고르기 상태·칸에 글 쓰는 중에도) ✥ 손잡이·테두리 띠로 끌어 옮긴다, 모서리 손잡이 크기 바꾸기는 그대로
import { open, stop } from "./lib.mjs";
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
const t = await open("t.pptx", { width: 1400, height: 900 }); const P = t.page; await P.waitForTimeout(1500);
await P.locator(".px-tbox").nth(5).click(); await P.waitForTimeout(500);
const tblEl = P.locator(".px-stage .px-front > [data-top]").filter({ has: P.locator("table") }).first();
const box = async () => tblEl.boundingBox();
const drag = async (sx, sy, dx, dy) => { await P.mouse.move(sx, sy); await P.mouse.down(); await P.mouse.move(sx + dx / 2, sy + dy / 2, { steps: 4 }); await P.mouse.move(sx + dx, sy + dy, { steps: 4 }); await P.mouse.up(); await P.waitForTimeout(400); };
let b0 = await box(); ok(!!b0, "표 있음");
await P.mouse.click(b0.x + 10, b0.y + 10); await P.waitForTimeout(300);           // 표 고르기
const td = tblEl.locator("td").nth(1); await td.click(); await P.waitForTimeout(300); // 칸 고르기
ok(await P.locator(".px-tmove").count() === 1 && await P.locator(".px-edge").count() === 4, "✥ 손잡이 · 테두리 띠 4개");
// 1) ✥ 손잡이로 옮기기
b0 = await box(); let g = await P.locator(".px-tmove").boundingBox();
await drag(g.x + g.width / 2, g.y + g.height / 2, 80, 50);
let b1 = await box(); ok(Math.abs(b1.x - b0.x - 80) < 4 && Math.abs(b1.y - b0.y - 50) < 4 && Math.abs(b1.width - b0.width) < 1, `✥ 로 옮김 (${(b1.x - b0.x).toFixed(0)}, ${(b1.y - b0.y).toFixed(0)})`);
// 2) 칸에 글 쓰는 중 → 위 테두리 띠로 옮기기
await tblEl.locator("td").nth(2).dblclick(); await P.waitForTimeout(300); await P.keyboard.type("가나"); await P.waitForTimeout(200);
b0 = await box(); const e = await P.locator(".px-edge-t").boundingBox(); ok(!!e, "글 쓰는 중에도 테두리 띠");
await drag(e.x + e.width / 2, e.y + e.height / 2, -60, 30);
b1 = await box(); ok(Math.abs(b1.x - b0.x + 60) < 4 && Math.abs(b1.y - b0.y - 30) < 4, `테두리로 옮김 (${(b1.x - b0.x).toFixed(0)}, ${(b1.y - b0.y).toFixed(0)})`);
ok((await tblEl.innerText()).includes("가나"), "쓴 글 남음");
// 3) 모서리 손잡이(se)는 크기 바꾸기
b0 = await box(); const h = await P.locator(".px-h-se").boundingBox();
await drag(h.x + h.width / 2, h.y + h.height / 2, 40, 0);
b1 = await box(); ok(b1.width > b0.width + 20 && Math.abs(b1.x - b0.x) < 2, `모서리는 크기 바꾸기 (너비 ${b0.width.toFixed(0)}→${b1.width.toFixed(0)})`);
// 4) 되돌리기
await P.keyboard.press("Escape"); await P.keyboard.press("Control+z"); await P.waitForTimeout(300); b0 = await box(); ok(Math.abs(b0.width - b1.width) > 10, "Ctrl+Z 로 되돌림");
await P.screenshot({ path: "test/out/pptx-tablemove.png" });
ok(t.external.length === 0 && t.errors.length === 0, `바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
await t.close(); stop();
console.log(`통과 ${pass} · 실패 ${fail}`); process.exit(fail ? 1 : 0);
