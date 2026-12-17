// AI로 만들기: 우클릭 항목 · aiOpen(VS Code Ctrl+Shift+A) · 가짜 응답으로 창의 「넣기」까지 · 바꾸기 · 표 결과 · 되돌리기 · 다시 열기 (node test/hwp-ai.test.mjs)
import { open, ok, finish, D, clickAt, bodyPara, reopen } from "./hwp-help.mjs";

const paraTexts = (t) => D(t, "const o=[];for(let i=0;i<doc.getParagraphCount(0);i++)o.push(doc.getTextRange(0,i,0,doc.getParagraphLength(0,i)));return o");
const tables = (t) => D(t, "return JSON.parse(doc.getObjects()).filter(o=>o.kind==='table').length");
// 하네스: 확장 대신 가짜 AI 가 답한다(gen 은 조각 두 번 + 끝)
const fakeAi = (t, answer) => t.page.evaluate((answer) => {
  window.__aiAnswer = answer;
  if (window.__aiFake) return;   // 한 번만 건다(두 번 걸면 조각이 두 번 옴)
  window.__aiFake = true;
  const prev = window.__onMsg;
  window.__onMsg = (m) => {
    if (prev) try { prev(m); } catch {}
    if (m.type !== "ai") return;
    const send = (x) => setTimeout(() => window.postMessage({ id: m.id, ...x }, "*"), 5);
    if (m.op === "state") send({ type: "aiReply", current: { provider: "x", model: "" }, providers: [{ id: "x", name: "가짜", ready: true }] });
    else if (m.op === "models") send({ type: "aiReply", models: [{ id: "", name: "기본" }] });
    else if (m.op === "gen") { window.__aiPrompt = m.prompt; const a = window.__aiAnswer, h = Math.floor(a.length / 2); send({ type: "aiDelta", text: a.slice(0, h) }); setTimeout(() => send({ type: "aiDelta", text: a.slice(h) }), 10); setTimeout(() => send({ type: "aiReply" }), 30); }
    else send({ type: "aiReply" });
  };
}, answer);
const run = async (t, ask, label) => {
  await t.page.fill(".fxai textarea:not(.fxai-out)", ask);
  await t.page.click('.fxai .fx-foot button:text-is("만들기"), .fxai-foot button:text-is("만들기")');
  await t.page.waitForFunction(() => /다 만들었습니다/.test(document.querySelector(".fxai-msg")?.textContent || ""), null, { timeout: 5000 });
  await t.page.click(`.fxai-foot button:text-is("${label}")`);
  await t.page.waitForTimeout(150);
};

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} AI로 만들기`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  const L = await D(t, "return doc.getParagraphLength(0,arg)", P);
  await clickAt(t, P, L);
  // 우클릭 → 항목
  const c = await D(t, "const r=JSON.parse(doc.getCursorRect(0,arg[0],arg[1]));return r", [P, L]);
  const items = await (async () => {
    const s = await t.page.evaluate(([pg, x, y]) => { const b = document.querySelectorAll(".hwppage")[pg]; let r = b.getBoundingClientRect(); const S = window.__fraxgenState(), k = r.width / S._t.pages[pg].nat.w; window.scrollBy(0, r.top + y * k - innerHeight / 2); r = b.getBoundingClientRect(); return { x: r.left + x * k, y: r.top + y * k }; }, [c.pageIndex, c.x + 1, c.y + c.height / 2]);
    await t.page.mouse.click(s.x, s.y, { button: "right" });
    return t.page.$$eval(".fx-menu .fx-item:not(.hwpoff) > span:first-child", (x) => x.map((e) => e.textContent.trim()));
  })();
  ok(items.includes("AI로 만들기…"), "우클릭 차림표에 「AI로 만들기…」 켜짐");
  await fakeAi(t, "첫째 문단입니다.\n\n- 목록 하나\n- 목록 둘");
  await t.page.click('.fx-menu .fx-item:has(> span:text-is("AI로 만들기…"))');
  await t.page.waitForSelector(".fxai .fx-dlg");
  ok(true, "FxAI 창이 뜸");
  ok(/선택한 글 없음/.test(await t.page.textContent(".fxai-sel")), "선택 없음 안내");
  const before = await paraTexts(t);
  await run(t, "기대효과 써 줘", "넣기");
  ok(!(await t.page.$(".fxai")), "넣기 → 창 닫힘");
  const after = await paraTexts(t);
  const at = after.findIndex((x) => x.endsWith("첫째 문단입니다."));
  ok(at >= 0 && after[at + 1] === "- 목록 하나" && after[at + 2] === "- 목록 둘", "문단 셋으로 나눠 넣음 (빈 줄은 버림)");
  ok(after.length === before.length + 2, `문단 수 +2 (${before.length}→${after.length})`);
  ok(/문서 내용/.test(await D(t, "return window.__aiPrompt")), "문서 내용을 참고로 보냄");
  // 되돌리기 한 번에 모두
  await t.page.keyboard.press("Control+z"); await t.page.waitForTimeout(100);
  ok(JSON.stringify(await paraTexts(t)) === JSON.stringify(before), "Ctrl+Z 한 번에 AI 결과 모두 되돌림");
  await t.page.keyboard.press("Control+y"); await t.page.waitForTimeout(100);
  // 선택 바꾸기: 「목록 하나」 를 골라 Ctrl+Shift+A
  const p1 = (await paraTexts(t)).indexOf("- 목록 하나");
  await D(t, "T.pos={sec:0,para:arg,off:2}; T.anchor={sec:0,para:arg,off:7}", p1);
  await fakeAi(t, "바뀐 항목");
  // VS Code 단축키 Ctrl+Shift+A 는 확장이 웹뷰로 {type:"aiOpen"} 을 보낸다
  ok(await D(t, "return typeof Fx.aiAdapter === 'function' && Fx.aiAdapter().kind === 'text'"), "Fx.aiAdapter 걸림(kind text)");
  await t.page.evaluate(() => window.postMessage({ type: "aiOpen" }, "*"));
  await t.page.waitForSelector(".fxai .fx-dlg");
  ok(/대상: 선택한 글 5자/.test(await t.page.textContent(".fxai-sel")), "선택한 글을 대상으로 잡음");
  await run(t, "다듬어 줘", "선택 바꾸기");
  const rp = await paraTexts(t);
  ok(rp[p1] === "- 바뀐 항목", "선택 바꾸기 → 「- 바뀐 항목」 " + JSON.stringify(rp.slice(p1 - 1, p1 + 2)));
  // 표 모양 결과 → 진짜 표
  const n0 = await tables(t);
  const pe = (await paraTexts(t)).indexOf("- 목록 둘");
  await D(t, "T.pos={sec:0,para:arg,off:doc.getParagraphLength(0,arg)}", pe);
  await D(t, "T.aiAdapter().insert(arg,{replace:false})", "항목\t값\n가\t1\n나\t2");
  ok(await tables(t) === n0 + 1, "탭 결과 → 표 하나 더");
  const tb = await D(t, "return {para:T.pos.ppi,controlIndex:T.pos.path[0].controlIndex}");
  const d = JSON.parse(await D(t, "return doc.getTableDimensionsByPath(0,arg.para,JSON.stringify([{controlIndex:arg.controlIndex,cellIndex:0,cellParaIndex:0}]))", tb));
  const c5 = await D(t, "const p=JSON.stringify([{controlIndex:arg.controlIndex,cellIndex:5,cellParaIndex:0}]);return doc.getTextInCellByPath(0,arg.para,p,0,doc.getCellParagraphLengthByPath(0,arg.para,p))", tb);
  ok(d.rowCount === 3 && d.colCount === 2 && c5 === "2", `3줄×2칸 표, 마지막 칸 「${c5}」`);
  ok((await t.dirtyCount()) > 0, "dirty 표시");
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
  await t.shot(`out/hwp-ai-${ext}.png`);
  await reopen(t, ext, async (u) => {
    const tx = await paraTexts(u);
    ok(tx.some((x) => x.endsWith("첫째 문단입니다.")) && tx.includes("- 바뀐 항목"), "다시 열기: 넣은 글 남음");
    ok(await tables(u) === n0 + 1, "다시 열기: AI 표 남음");
  });
  await t.close();
}
finish();
