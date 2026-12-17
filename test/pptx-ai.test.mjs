// pptx 「AI로 만들기…」 연결 시험 — node test/pptx-ai.test.mjs
// 실제 AI 는 부르지 않는다: 하네스에서 확장 대신 가짜 aiReply/aiDelta 를 흘린다.
import { open, stop } from "./lib.mjs";
import { validatePptx } from "./pptx-validate.mjs";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process"; import { fileURLToPath } from "node:url";
const HERE = path.dirname(fileURLToPath(import.meta.url)), OUT = path.join(HERE, "out/pptx-ai");
fs.mkdirSync(OUT, { recursive: true });
let fails = 0;
const ok = (c, m) => { console.log((c ? "  ✓ " : "  ✗ ") + m); if (!c) fails++; };
execFileSync("node", [path.join(HERE, "gen/make-pptx-features.mjs")]);

const t = await open("pptx-features.pptx", { width: 1600, height: 1000 }); const P = t.page;
const api = (fn, ...a) => P.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
const xml = (p) => api("xml", p || "ppt/slides/slide1.xml");
const wait = (ms = 200) => P.waitForTimeout(ms);
// 가짜 확장: state · models · use · gen(조각 둘로 나눠 보냄)
await P.evaluate(() => {
  const prev = window.__onMsg; window.__fakeOut = "";
  window.__onMsg = (m) => {
    if (m.type !== "ai") return prev && prev(m);
    const send = (x) => setTimeout(() => window.postMessage(x, "*"), 5);
    if (m.op === "state") send({ type: "aiReply", id: m.id, current: { provider: "x", model: "" }, providers: [{ id: "x", name: "가짜", ready: true }] });
    else if (m.op === "models") send({ type: "aiReply", id: m.id, models: [{ id: "", name: "기본" }] });
    else if (m.op === "gen") { window.__lastPrompt = m.prompt; const o = window.__fakeOut, h = Math.ceil(o.length / 2); send({ type: "aiDelta", id: m.id, text: o.slice(0, h) }); setTimeout(() => { window.postMessage({ type: "aiDelta", id: m.id, text: o.slice(h) }, "*"); window.postMessage({ type: "aiReply", id: m.id }, "*"); }, 20); }
    else send({ type: "aiReply", id: m.id });
  };
});
const runAI = async (out, btn) => {
  await P.evaluate((o) => (window.__fakeOut = o), out);
  await P.locator(".fxai textarea").first().fill("만들어 줘");
  await P.locator(".fxai button", { hasText: "만들기" }).first().click();
  await P.waitForFunction(() => /다 만들었습니다/.test(document.querySelector(".fxai-msg").textContent), null, { timeout: 5000 });
  await P.locator(".fxai button", { hasText: btn }).first().click(); await wait(300);
};

console.log("우클릭 메뉴 → 창 → 넣기(아무것도 안 골랐으면 새 글상자)");
ok(await P.evaluate(() => !!window.FxAI), "FxAI 읽힘");
{ const b = await P.locator(".px-main-slide").boundingBox(); await P.mouse.click(b.x + 20, b.y + b.height - 20); await P.mouse.click(b.x + 20, b.y + b.height - 20, { button: "right" }); }
const item = P.locator(".px-menu .fx-item", { hasText: "AI로 만들기…" });
ok(await item.count() === 1, "슬라이드 우클릭 메뉴에 「AI로 만들기…」");
ok(await P.evaluate(() => { const its = [...document.querySelectorAll(".px-menu > *")]; const i = its.findIndex((e) => /AI로 만들기/.test(e.textContent)); return i === its.length - 1 && its[i - 1].classList.contains("fx-hr"); }), "맨 아래 · 구분선 위");
await item.click(); await wait(300);
ok(await P.locator(".fxai").count() === 1, "FxAI 창 뜸");
ok(/선택한 글 없음/.test(await P.locator(".fxai-sel").textContent()), "선택 없음 표시");
await P.waitForFunction(() => [...document.querySelectorAll(".fxai select option")].some((o) => o.textContent === "가짜"));
const before = (await xml()).length;
await runAI("요약 제목\n\n- 첫째 요점\n- 둘째 요점\n1. 번호 하나", "넣기");
ok(await P.locator(".fxai").count() === 0, "넣기 → 창 닫힘");
let s = await xml();
ok(/name="TextBox \d+"[\s\S]*<a:t>요약 제목<\/a:t>[\s\S]*<a:buChar char="•"\/>[\s\S]*<a:t>첫째 요점<\/a:t>[\s\S]*<a:t>둘째 요점<\/a:t>[\s\S]*<a:buAutoNum type="arabicPeriod"\/>[\s\S]*<a:t>번호 하나<\/a:t>/.test(s), "새 글상자 · 문단 4개 · 「- 」 은 글머리 · 「1. 」 은 번호");
ok(/<p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit\/><\/a:bodyPr><a:lstStyle\/><a:p>/.test(s), "글상자 구조(bodyPr → lstStyle → p)");
ok((await t.dirtyCount()) > 0, "dirty 표시");
await api("undo"); await wait();
ok((await xml()).length === before && !/요약 제목/.test(await xml()), "실행 취소 한 번 → 새 글상자 통째로 사라짐");
await api("redo"); await wait();
ok(/요약 제목/.test(await xml()), "다시 실행 → 돌아옴");

console.log("글상자 고르고 Ctrl+Shift+A → 선택 바꾸기 / 끝에 넣기");
await api("selectByName", "문단 상자");
await P.locator(".px-main").focus().catch(() => {});
await P.keyboard.press("Control+Shift+A"); await wait(300);
ok(await P.locator(".fxai").count() === 1 && /첫째 문단/.test(await P.locator(".fxai-sel").textContent()), "Ctrl+Shift+A → 창 · 대상 = 고른 글상자 글");
await runAI("바뀐 첫 문단\n바뀐 둘째 문단", "선택 바꾸기");
s = await xml();
ok(/name="문단 상자"[\s\S]*?<a:t>바뀐 첫 문단<\/a:t>[\s\S]*?<a:t>바뀐 둘째 문단<\/a:t>/.test(s) && !/첫째 문단/.test(s), "글상자 글 전체를 바꿈");
ok(await P.evaluate(() => /\[문서 내용 — 참고용\]\n\[슬라이드 1\]/.test(window.__lastPrompt) && /\[슬라이드 4\]/.test(window.__lastPrompt) && /\[선택한 글 — 작업 대상\]\n첫째 문단/.test(window.__lastPrompt)), "context = 모든 슬라이드 글 · selection 전달");
await api("selectByName", "문단 상자");
await P.evaluate(() => window.__fraxgenState().api.aiAdapter().insert("덧붙인 문단", { replace: false })); await wait();
ok(/<a:t>바뀐 둘째 문단<\/a:t>[\s\S]*?<a:t>덧붙인 문단<\/a:t>/.test(await xml()), "adapter.insert(replace:false) → 글상자 끝에 덧붙임");
await api("undo"); await wait();
ok(!/덧붙인 문단/.test(await xml()) && /바뀐 둘째 문단/.test(await xml()), "실행 취소 한 번");

console.log("글 편집 중 고른 글 → 우클릭 → 선택 바꾸기");
await api("selectByName", "제목 1"); await P.keyboard.press("Enter"); await wait();
await P.keyboard.press("Control+a"); await wait();
{ const b = await P.evaluate(() => { const r = getSelection().getRangeAt(0).getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; }); await P.mouse.click(b.x, b.y, { button: "right" }); }   // 고른 글 위에서 우클릭(밖이면 브라우저가 선택을 옮김)
ok(await P.locator(".px-menu .fx-item", { hasText: "AI로 만들기…" }).count() === 1, "편집 중 우클릭에도 항목");
await P.locator(".px-menu .fx-item", { hasText: "AI로 만들기…" }).click(); await wait(300);
ok(/애니메이션 시험/.test(await P.locator(".fxai-sel").textContent()), "대상 = 고른 글");
await runAI("새 제목입니다", "선택 바꾸기");
s = await xml();
ok(/name="제목 1"[\s\S]*?<a:t>새 제목입니다<\/a:t>/.test(s) && !/애니메이션 시험/.test(s) && !(await api("editing")), "고른 글이 바뀌고 편집 끝");
await api("undo"); await wait();
ok(/애니메이션 시험/.test(await xml()), "실행 취소 한 번 → 원래 제목");
// 커서 뒤에 넣기(편집 중, 고른 글 없음)
await api("selectByName", "제목 1"); await P.keyboard.press("Enter"); await wait(); await P.keyboard.press("End");
await P.keyboard.press("Control+Shift+A"); await wait(300);
await runAI(" 덧말", "넣기");
ok(/<a:t>애니메이션 시험 ?덧말<\/a:t>|애니메이션 시험[\s\S]{0,80}덧말/.test(await xml()), "편집 중 커서 자리에 넣기");

console.log("VS Code 단축키 경로(aiOpen → Fx.aiAdapter)");
await P.keyboard.press("Escape"); await api("selectByName", "링크 글");
ok(await P.evaluate(() => typeof window.Fx.aiAdapter === "function" && window.Fx.aiAdapter().kind === "slide"), "Fx.aiAdapter 등록 (kind slide)");
await P.evaluate(() => window.postMessage({ type: "aiOpen" }, "*")); await wait(400);
ok(await P.locator(".fxai").count() === 1 && /3번 슬라이드로/.test(await P.locator(".fxai-sel").textContent()), "aiOpen → 창 · 대상 = 고른 글상자");
await P.keyboard.press("Escape"); await wait();
console.log("표 모양 결과 → 진짜 표");
await api("go", 3); await wait(); await P.keyboard.press("Escape");
await P.evaluate(() => window.__fraxgenState().api.aiAdapter().insert("항목\t값\n가\t1\n나\t2", { replace: false })); await wait();
s = await xml("ppt/slides/slide4.xml");
ok(/<a:tbl>[\s\S]*?(<a:tr [\s\S]*?){3}/.test(s) && /<a:t>항목<\/a:t>[\s\S]*<a:t>나<\/a:t>[\s\S]*<a:t>2<\/a:t>/.test(s), "3행 2열 표로 넣음");

console.log("저장 · 다시 열기");
ok(t.errors.length === 0 && t.external.length === 0, "오류 0 · 바깥 요청 0 " + t.errors.slice(0, 2).join(" | "));
const bytes = await t.save("out/pptx-ai/ai-edited.pptx");
await t.close();
fs.copyFileSync(path.join(OUT, "ai-edited.pptx"), path.join(HERE, "samples/pptx-ai-out.pptx"));
const t2 = await open("pptx-ai-out.pptx"); const P2 = t2.page;
const x1 = await P2.evaluate(() => window.__fraxgenState().api.xml("ppt/slides/slide1.xml")), x4 = await P2.evaluate(() => window.__fraxgenState().api.xml("ppt/slides/slide4.xml"));
ok(/요약 제목/.test(x1) && /바뀐 첫 문단/.test(x1) && /덧말/.test(x1) && /<a:t>항목<\/a:t>/.test(x4), "다시 열어도 남음");
await t2.close(); fs.unlinkSync(path.join(HERE, "samples/pptx-ai-out.pptx"));
const v = await validatePptx(bytes, { lo: true });
ok(!v.problems.length && /^4 /.test(v.info.python || "") && v.info.loPages === 4, "구조 · python-pptx · LibreOffice " + (v.problems[0] || v.info.python + " / " + v.info.loPages));
await stop();
console.log(fails ? `실패 ${fails}개` : "모두 통과");
process.exit(fails ? 1 : 0);
