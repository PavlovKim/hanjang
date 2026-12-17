// 한장 뷰어(보기 전용) — 마크다운: 치기·붙여넣기가 안 들어가고 dirty 0, AI 단추 없음
import { open, stop } from "./lib.mjs";
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const t = await open("t.md", { query: "&view=1" }); const p = t.page; await p.waitForTimeout(800);
const txt = () => p.evaluate(() => document.querySelector(".ProseMirror").innerText);
const before = await txt();
ok(before.length > 10, `글 ${before.length}자`);
ok(await p.evaluate(() => document.querySelector(".ProseMirror").getAttribute("contenteditable")) === "false", "편집 불가(contenteditable=false)");
const h = p.locator(".ProseMirror p").first(); await h.click();
await p.keyboard.type("가나다"); await p.keyboard.press("Enter"); await p.keyboard.press("Backspace"); await p.keyboard.press("Control+a"); await p.keyboard.press("Delete");
await p.waitForTimeout(400);
ok((await txt()) === before, "치기·지우기 뒤에도 글 그대로");
ok((await t.dirtyCount()) === 0, "고침 표시 0");
ok(!(await p.getByRole("button", { name: "✦ AI" }).count()), "AI 단추 없음");
ok(!(await p.locator(".mdcolhandle").count()), "열 너비 손잡이 없음");
ok(t.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0 " + t.errors.slice(0, 2).join("|"));
await t.close(); stop();
