import { open } from "./lib.mjs";
const t = await open("t.md"); const p = t.page;
await p.evaluate(() => {
  const prev = window.__onMsg;
  window.__onMsg = (m) => {
    if (m && m.type === "ai") {
      const R = (x) => window.postMessage({ type: "aiReply", id: m.id, ...x }, "*");
      if (m.op === "state") R({ current: { provider: "x", model: "" }, providers: [{ id: "x", name: "가짜", ready: true }] });
      else if (m.op === "models") R({ models: [{ id: "", name: "기본" }] });
      else if (m.op === "use") R({});
      else if (m.op === "gen") { window.__gen = m; window.postMessage({ type: "aiDelta", id: m.id, text: "## AI 제목\n\n- 하나\n- **둘**" }, "*"); setTimeout(() => R({ done: true }), 50); }
      return;
    }
    prev && prev(m);
  };
});
// 첫 문단 글 고르기
const para = await p.$(".mdroot .ProseMirror p");
await para.click({ clickCount: 3 });
const btn = await p.$("#tools button:has-text('AI')");
console.log("AI 단추:", !!btn, " 우클릭 표시:", await p.$eval(".mdroot", (e) => e.dataset.vscodeContext));
await p.evaluate(() => window.postMessage({ type: "aiOpen" }, "*"));
await p.waitForSelector(".fxai");
console.log("대상 표시:", await p.$eval(".fxai-sel", (e) => e.textContent.slice(0, 60)));
await p.fill(".fxai textarea", "제목과 목록으로");
await p.click(".fxai button:has-text('만들기')");
await p.waitForFunction(() => /다 만들었습니다/.test(document.querySelector(".fxai-msg").textContent));
console.log("시스템에 마크다운 지시:", /마크다운으로 쓴다/.test(await p.evaluate(() => window.__gen.system)));
await p.click(".fxai button:has-text('선택 바꾸기')");
await p.waitForTimeout(300);
const html = await p.$eval(".mdroot .ProseMirror", (e) => e.innerHTML);
console.log("제목 노드:", /<h2[^>]*>AI 제목/.test(html), "목록:", /<li/.test(html), "굵게:", /<strong>둘<\/strong>/.test(html));
const b = await t.save("out/ai.md"); const txt = new TextDecoder().decode(b);
console.log("저장에 들어감:", txt.includes("## AI 제목"), txt.includes("**둘**"));
await p.click(".mdroot .ProseMirror"); await p.keyboard.press("Control+z"); await p.waitForTimeout(200);
console.log("실행 취소 한 번에 제목 사라짐:", !(await p.$eval(".mdroot .ProseMirror", (e) => e.innerHTML)).includes("AI 제목"));
console.log("errors", t.errors, "external", t.external.length);
await t.browser.close(); process.exit(0);
