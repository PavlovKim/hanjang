// docx 「AI로 만들기…」: 우클릭 메뉴 항목 → 창 → (가짜 확장 응답) 만들기 → 넣기(문단 둘 + 표) · Ctrl+Shift+A · 선택 바꾸기 · 실행 취소 한 번 · 저장 뒤 다시 열기
import { open, stop } from "./lib.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import fs from "node:fs";
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const t = await open("t.docx"); const p = t.page; await p.waitForTimeout(1500);
// 가짜 확장: state·models·use·gen 에 답한다(gen 은 조각 둘로)
await p.evaluate(() => {
  const RESULT = "AI 첫 문단입니다.\n\nAI 둘째 문단입니다.\n\n항목\t값\n사과\t3\n배\t5";
  window.__onMsg = (m) => {
    if (m.type !== "ai") return;
    const send = (x) => setTimeout(() => window.postMessage(x, "*"), 5);
    if (m.op === "state") send({ type: "aiReply", id: m.id, current: { provider: "x", model: "" }, providers: [{ id: "x", name: "가짜", ready: true }] });
    else if (m.op === "models") send({ type: "aiReply", id: m.id, models: [{ id: "", name: "기본" }] });
    else if (m.op === "gen") { send({ type: "aiDelta", id: m.id, text: RESULT.slice(0, 12) }); setTimeout(() => window.postMessage({ type: "aiDelta", id: m.id, text: RESULT.slice(12) }, "*"), 20); setTimeout(() => window.postMessage({ type: "aiReply", id: m.id }, "*"), 40); window.__aiPrompt = m.prompt; }
    else send({ type: "aiReply", id: m.id });
  };
});
const para = p.getByText("세 서비스는 서로 다른 시간에 열린다").first(); const pb = await para.boundingBox();
await p.mouse.click(pb.x + pb.width - 3, pb.y + pb.height / 2); await p.keyboard.press("End");
await p.mouse.click(pb.x + pb.width - 3, pb.y + pb.height / 2, { button: "right" }); await p.waitForTimeout(400);
const item = p.locator(".fxai-item");
ok(await item.count() === 1 && (await item.textContent()) === "AI로 만들기…", "우클릭 메뉴 맨 아래에 「AI로 만들기…」");
await t.shot("out/docx-aimenu.png");
await item.click(); await p.waitForTimeout(500);
ok(await p.locator(".fxai .fx-dlg").count() === 1, "누르면 AI 창이 뜸");
await p.locator(".fxai textarea").first().fill("표 하나와 두 문단");
await p.locator(".fxai button", { hasText: "만들기" }).click();
await p.waitForFunction(() => /사과\t3/.test(document.querySelector(".fxai-out")?.value || ""), null, { timeout: 10000 });
ok(/\[문서 내용/.test(await p.evaluate(() => window.__aiPrompt)), "문서 내용을 참고로 보냄");
await t.shot("out/docx-aidlg.png");
await p.locator(".fxai-foot button", { hasText: /^넣기$/ }).click(); await p.waitForTimeout(800);
ok(await p.locator(".fxai").count() === 0, "넣으면 창이 닫힘");
const txt = await p.evaluate(() => window.__fxDocx.view.state.doc.textContent);
ok(txt.includes("AI 첫 문단입니다.") && txt.includes("AI 둘째 문단입니다."), "문단 둘이 들어감");
const tbl = await p.evaluate(() => { let n = 0, hit = false; window.__fxDocx.view.state.doc.descendants((x) => { if (x.type.name === "table") { n++; if (x.textContent.includes("사과") && x.textContent.includes("5")) hit = true; } }); return { n, hit }; });
ok(tbl.hit && tbl.n === 9, `표 모양 결과가 진짜 표로 (표 ${tbl.n}개)`);
ok((await t.dirtyCount()) > 0, "고침 표시(dirty)");
// 실행 취소 한 번이면 넣은 것 전부 사라짐 → 다시 실행
await p.keyboard.press("Control+z"); await p.waitForTimeout(500);
const afterUndo = await p.evaluate(() => window.__fxDocx.view.state.doc.textContent);
ok(!afterUndo.includes("AI 첫 문단") && !afterUndo.includes("AI 둘째"), "실행 취소 한 번으로 되돌아감");
await p.keyboard.press("Control+y"); await p.waitForTimeout(500);
ok((await p.evaluate(() => window.__fxDocx.view.state.doc.textContent)).includes("AI 둘째 문단입니다."), "다시 실행으로 돌아옴");
// aiOpen · 선택 바꾸기(adapter 직접)
ok(await p.evaluate(() => typeof window.Fx.aiAdapter === "function" && window.Fx.aiAdapter().kind === "text"), "Fx.aiAdapter 등록(kind text)");
await p.evaluate(() => window.postMessage({ type: "aiOpen" }, "*")); await p.waitForTimeout(400);
ok(await p.locator(".fxai .fx-dlg").count() === 1, "aiOpen(Ctrl+Shift+A·명령 팔레트 경로)으로도 창이 한 번 뜸");
await p.keyboard.press("Escape"); await p.waitForTimeout(200);
const rep = await p.evaluate(() => {
  const v = window.__fxDocx.view; let at = -1; v.state.doc.descendants((x, pos) => { if (at < 0 && x.isText && x.text.includes("2026-09-07")) at = pos + x.text.indexOf("2026-09-07"); });
  const S = v.state.selection.constructor; v.dispatch(v.state.tr.setSelection(S.create(v.state.doc, at, at + 10)));
  const ad = window.FraxDocx.aiAdapter(() => v); const sel = ad.selection(), can = ad.canReplace;
  ad.insert("2027년 1월 1일", { replace: true });
  ad.insert(" (덧붙임)", { replace: false });
  return { sel, can, text: v.state.doc.textContent.slice(0, 200) };
});
ok(rep.sel === "2026-09-07" && rep.can, "선택한 글을 adapter.selection 으로 읽음");
ok(rep.text.includes("2027년 1월 1일 (덧붙임)") && !rep.text.includes("2026-09-07"), "선택 바꾸기 · 커서 뒤에 넣기");
const b = await t.save("out/docx-ai.docx"); await t.close();
const x = await (await JSZip.loadAsync(b)).file("word/document.xml").async("string");
ok(x.includes("AI 첫 문단입니다.") && x.includes("2027년 1월 1일") && (x.match(/<w:tbl>/g) || []).length === 9, "저장본에 넣은 문단·표·바꾼 글");
fs.copyFileSync("test/out/docx-ai.docx", "test/samples/ai-rt.docx");
const t2 = await open("ai-rt.docx"); await t2.page.waitForTimeout(1200);
ok(await t2.page.getByText("AI 둘째 문단입니다.").count() > 0 && await t2.page.getByText("사과").count() > 0, "다시 열어도 남아 있음");
await t2.close(); fs.unlinkSync("test/samples/ai-rt.docx");
ok(t.errors.length === 0 && t.external.length === 0 && t2.errors.length === 0, "오류·바깥 요청 0 " + t.errors.join("|"));
stop();
