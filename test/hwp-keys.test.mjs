// 한글 단축키: 두 단계(Ctrl+N,·Ctrl+K,·Ctrl+Q,) · F1/F5/F6/F7/F8 · Ctrl+F2 · Ctrl+F10 · Alt+C · Alt+L/T · Ctrl+Insert (node test/hwp-keys.test.mjs)
import { open, ok, finish, D, clickAt, bodyPara } from "./hwp-help.mjs";

const t = await open("t.hwpx"); await t.page.waitForTimeout(300);
const P = await bodyPara(t);
const title = () => t.page.$eval(".hwpdlg .hwpdlgt", (e) => e.textContent).catch(() => null);
const esc = async () => { await t.page.keyboard.press("Escape"); await t.page.waitForTimeout(40); await D(t, "document.querySelector('.hwpdlgbg')&&document.querySelector('.hwpdlgbg').remove()"); };
const press = async (keys) => { for (const k of keys) { await t.page.keyboard.press(k); await t.page.waitForTimeout(30); } await t.page.waitForTimeout(80); };
const status = () => t.page.textContent("#status");
const reset = async () => { await esc(); await clickAt(t, P, 1); await D(t, "T.anchor={sec:0,para:arg,off:0}; T.pos={sec:0,para:arg,off:2}; T.anchor={sec:0,para:arg,off:0}", P); };

const DIALOGS = [
  [["Control+n", "t"], "표 만들기"], [["Control+n", "m"], "수식 넣기"], [["Control+n", "p"], "쪽 번호 매기기"], [["Control+n", "h"], "머리말/꼬리말"],
  [["Control+n", "e"], "미주 넣기"], [["Control+n", "k"], "글자 겹치기"], [["Control+n", "r"], "덧말 넣기"], [["Control+n", "o"], "메모 넣기"], [["Control+n", "b"], "책갈피"],
  [["Control+k", "h"], "하이퍼링크"], [["Control+k", "b"], "책갈피"], [["Control+q", "i"], "문서 정보"],
  [["F1"], "단축키 (한글 기본 배치)"], [["F6"], "스타일"], [["F7"], "편집 용지"], [["Control+F2"], "찾아 바꾸기"], [["Alt+l"], "글자 모양"], [["Alt+t"], "문단 모양"],
];
for (const [keys, want] of DIALOGS) {
  await reset();
  await press(keys);
  const got = await title();
  ok(got === want, `${keys.join(",")} → 「${want}」${got === want ? "" : ` (${got})`}`);
}
await esc();
// Ctrl+N,N (본문) → 각주 넣기 창
await reset(); await press(["Control+n", "n"]);
ok(/각주/.test(await title() || ""), "Ctrl+N,N → 각주 넣기");
await esc();
// Ctrl+N,C → 차트 하나 더
const ch0 = await D(t, "return JSON.parse(doc.listCharts()).length");
await reset(); await press(["Control+n", "c"]); await t.page.waitForSelector(".fx-dlg"); await t.page.click('.fx-dlg button:text("확인")'); await t.page.waitForFunction((n) => JSON.parse(window.__fraxgenState().doc.listCharts()).length > n, ch0, { timeout: 5000 }).catch(() => {});
ok(await D(t, "return JSON.parse(doc.listCharts()).length") === ch0 + 1, "Ctrl+N,C → 차트 넣음 ");
await D(t, "T.selObj=null"); await esc();
// 두 단계 키가 아닌 글자는 그냥 무시(창 없음) · 다음 글자는 정상 입력
await reset(); await press(["Control+n", "z"]);
ok(!(await title()), "Ctrl+N,Z → 아무 창 없음");
// F8 맞춤법 안내 · F5 는 본문에서 안내
await reset(); await press(["F8"]);
ok(/맞춤법/.test(await status()), "F8 → 맞춤법 안내");
await reset(); await press(["F5"]);
ok(/표 안에서/.test(await status()), "F5(본문) → 칸 블록 안내");
// Ctrl+F10 문자표 → 눌러 넣기
await reset(); await D(t, "T.anchor=null"); await press(["Control+F10"]);
ok(!!(await t.page.$(".fx-menu .hwpsyms")), "Ctrl+F10 → 문자표");
await t.page.click('.hwpsym:text-is("※")');
ok((await D(t, "return doc.getTextRange(0,arg,0,doc.getParagraphLength(0,arg))", P)).includes("※"), "문자표 ※ 넣음");
// Alt+C 모양 복사: 굵게 문단에서 기억 → 다른 곳에 입힘
await reset();
await D(t, "doc.applyCharFormat(0,arg,0,2,JSON.stringify({bold:true,fontSize:2000}))", P);
await D(t, "T.renderAll(); T.pos={sec:0,para:arg,off:1}", P);
await press(["Alt+c"]);
ok(/기억/.test(await status()), "Alt+C → 모양 기억");
await D(t, "T.pos={sec:0,para:arg,off:doc.getParagraphLength(0,arg)}", P);
await press(["Enter"]); await t.page.keyboard.type("다른 글자입니다"); await t.page.waitForTimeout(100);
const P2 = P + 1;
await D(t, "T.pos={sec:0,para:arg,off:3}; T.anchor={sec:0,para:arg,off:0}", P2);
await press(["Alt+c"]);
const cp = await D(t, "return JSON.parse(doc.getCharPropertiesAt(0,arg,1))", P2);
ok(cp.bold && cp.fontSize === 2000, "Alt+C 다시 → 고른 글자에 굵게·20pt");
// Ctrl+Insert 개요 번호 켬/끔
await D(t, "T.pos={sec:0,para:arg,off:0}", P2);
await press(["Control+Insert"]);
ok(/^개요/.test(await D(t, "return JSON.parse(doc.getStyleAt(0,arg)).name", P2)), "Ctrl+Insert → 개요 문단");
await press(["Control+NumpadAdd"]);
await press(["Control+Insert"]);
ok(await D(t, "return JSON.parse(doc.getStyleAt(0,arg)).name", P2) === "바탕글", "Ctrl+Insert 다시 → 바탕글");
ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
await t.close();
finish();
