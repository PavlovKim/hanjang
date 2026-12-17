// 맞춤법: 입력할 때 빨간 물결 밑줄 · 우클릭 고칠 말 · F8 검사 창(바꾸기·모두 바꾸기·무시) · 표 칸 안 · 칸 블록에서 aiOpen = 블록 평균 (node test/hwp-spell.test.mjs)
import { open, ok, finish, D, clickAt, bodyPara, cellClick } from "./hwp-help.mjs";

const txt = (t, p) => D(t, "return doc.getTextRange(0,arg,0,doc.getParagraphLength(0,arg))", p);
const waitSpell = async (t) => { await t.page.waitForTimeout(200); await D(t, "return T.spRun()"); await D(t, "return T.spRun()"); };

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} 맞춤법`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  await clickAt(t, P, 0);
  await t.page.keyboard.press("Home");
  await t.page.keyboard.press("Enter"); await t.page.keyboard.press("ArrowUp");
  await t.page.keyboard.insertText("I recieve the leter 몇일 뒤에 갈께요. I recieve it.");
  await t.page.waitForTimeout(600);
  await waitSpell(t);
  const errs = await D(t, "return T.spellErrors()");
  ok(errs.includes("recieve") && errs.includes("leter"), `영어 철자 틀린 말 찾음 (${errs.join(",")})`);
  ok(errs.includes("몇일"), "한국어 규칙(ko-rules) — 몇일");
  ok(errs.some((w) => /갈께/.test(w)), "한국어 규칙 — 갈께");
  ok(!errs.includes("the") && !errs.includes("I"), "맞는 말은 표시 안 함");
  ok(await D(t, "return T.spellEls()") >= 4, "빨간 물결 밑줄 그림");
  // 우클릭 → 고칠 말
  const box = await t.page.evaluate(() => { const S = window.__fraxgenState(); const d = [...document.querySelectorAll(".hwpsperr")].find((x) => true); d.scrollIntoView({ block: "center" }); const r = d.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 - 2 }; });
  await t.page.mouse.click(box.x, box.y, { button: "right" });
  await t.page.waitForSelector(".fx-menu");
  const items = await t.page.$$eval(".fx-menu .fx-item > span:first-child", (x) => x.map((e) => e.textContent.trim()));
  ok(items.includes("receive"), `우클릭에 고칠 말 receive (${items.slice(0, 5).join(",")})`);
  ok(items.includes("모두 무시") && items.includes("사전에 추가") && items.includes("글자 모양…"), "무시·사전에 추가·보통 항목 함께");
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("receive"))');
  await t.page.waitForTimeout(200);
  ok((await txt(t, P)).startsWith("I receive the leter"), `고칠 말로 바뀜: ${(await txt(t, P)).slice(0, 30)}`);
  await t.page.keyboard.press("Control+z"); await t.page.waitForTimeout(100);
  ok((await txt(t, P)).startsWith("I recieve the leter"), "Ctrl+Z 로 되돌림");
  // F8 검사 창: 바꾸기 → 모두 바꾸기 → 무시 → 끝
  await clickAt(t, P, 0);
  await t.page.keyboard.press("F8");
  await t.page.waitForSelector(".hwpspdlg");
  await t.page.waitForFunction(() => document.querySelector(".hwpspword")?.textContent);
  const seen = [];
  for (let k = 0; k < 40; k++) {
    const w = await t.page.textContent(".hwpspword");
    if (/마쳤습니다/.test(w)) break;
    seen.push(w);
    if (w === "recieve") await t.page.click('.hwpspdlg button:text-is("모두 바꾸기")');
    else if (w === "leter" || w === "몇일" || /갈께/.test(w)) await t.page.click('.hwpspdlg button:text-is("바꾸기")');
    else await t.page.click('.hwpspdlg button:text-is("이번만 무시")');
    await t.page.waitForFunction((w) => document.querySelector(".hwpspword")?.textContent !== w || /마쳤/.test(document.querySelector(".hwpspword")?.textContent), w, { timeout: 5000 }).catch(() => {});
  }
  const fixed = await txt(t, P);
  ok(/I receive the (letter|later|liter)/.test(fixed) && /며칠 뒤에 갈게요\. I receive it\./.test(fixed), `F8 창으로 고침: ${fixed}`);
  ok(seen[0] === "recieve" || seen.includes("recieve"), `창이 틀린 말을 차례로 보여 줌 (${seen.slice(0, 6).join(",")})`);
  await t.page.click('.hwpspdlg button:text-is("닫기")');
  // 표 칸 안 글도 검사
  const tb = await D(t, "const o=JSON.parse(doc.getObjects()).find(o=>o.kind==='table');return o&&[o.para,o.controlIndex]");
  if (tb) {
    await cellClick(t, tb[0], tb[1], [0, 0]);
    await t.page.keyboard.press("End");
    await t.page.keyboard.insertText(" wrnog");
    await t.page.waitForTimeout(300); await waitSpell(t);
    ok((await D(t, "return T.spellErrors()")).includes("wrnog"), "표 칸 안 틀린 말도 밑줄");
  }
  // 표시 끄기
  await D(t, "T.spellToggle(false)"); await waitSpell(t);
  ok(await D(t, "return T.spellEls()") === 0, "입력할 때 맞춤법 표시 끄기");
  await D(t, "T.spellToggle(true)");
  // 칸 블록에서 VS Code Ctrl+Shift+A(aiOpen) → AI 창 대신 블록 평균
  if (tb) {
    const r = await D(t, "T.cellSelRange(T.pos,0,0,0,0); const before = JSON.parse(doc.getTableDimensionsByPath(0,T.pos.ppi,JSON.stringify(T.pos.path))).rowCount; const ad = window.Fx.aiAdapter(); return [ad === null, before]");
    ok(r[0], "칸 블록에서 Fx.aiAdapter() → null (AI 창 안 엶)");
    await t.page.waitForTimeout(150);
    ok(!(await t.page.$(".fxai")), "AI 창 없음");
  }
  ok(!t.external.length, "바깥 요청 없음");
  ok(!t.errors.length, "페이지 오류 없음 " + t.errors.join("\n").slice(0, 300));
  await t.close();
}
finish();
