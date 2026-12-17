import { open } from "./lib.mjs";
const t = await open("blank.xlsx");
const p = t.page;
await p.evaluate(() => {
  const prev = window.__onMsg;
  window.__onMsg = (m) => {
    if (m && m.type === "ai") {
      const R = (x) => window.postMessage({ type: "aiReply", id: m.id, ...x }, "*");
      if (m.op === "state") R({ current: { provider: "claudecli", model: "" }, providers: [{ id: "claudecli", name: "Claude 로그인 (claude CLI)", ready: true }, { id: "openai", name: "GPT", ready: false }] });
      else if (m.op === "models") R({ models: [{ id: "", name: "claude 기본 모델" }, { id: "claude-opus-5-5", name: "claude-opus-5-5" }] });
      else if (m.op === "use") R({});
      else if (m.op === "gen") { window.__lastGen = m; let i = 0; const parts = ["```\n", "가\t나\n", "1\t2\n", "```"]; const tick = () => { if (i < parts.length) { window.postMessage({ type: "aiDelta", id: m.id, text: parts[i++] }, "*"); setTimeout(tick, 50); } else R({ done: true }); }; tick(); }
      return;
    }
    prev && prev(m);
  };
  window.__ins = [];
  FxAI.open({ kind: "table", selection: () => "기존\t값", context: () => "문서 본문", insert: (t, o) => window.__ins.push([t, o]) });
});
await p.waitForTimeout(400);
await p.fill(".fxai textarea", "표로 만들어");
await p.keyboard.press("Control+Enter");
await p.waitForTimeout(800);
await t.shot("out/fxai.png");
const out = await p.$eval(".fxai-out", (e) => e.value);
const gen = await p.evaluate(() => window.__lastGen);
console.log("결과:", JSON.stringify(out), "\n시스템 종류:", /탭 문자/.test(gen.system), "프롬프트에 선택·문서:", /선택한 글/.test(gen.prompt) && /문서 본문/.test(gen.prompt), "모델:", JSON.stringify(gen.model), gen.provider);
await p.click("text=선택 바꾸기");
console.log("넣기:", JSON.stringify(await p.evaluate(() => window.__ins)), "창 닫힘:", !(await p.$(".fxai")));
console.log("errors", t.errors, "external", t.external.length);
await t.browser.close(); process.exit(0);
