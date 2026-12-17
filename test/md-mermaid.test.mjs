// 마크다운 머메이드: ```mermaid 블록을 그림(SVG)으로 미리 보기 · 한글 라벨 · 문법 오류 표시 · 보통 코드는 그대로 · 어두운 화면 · 보기 전용 · 바깥 요청 0
import { open, stop } from "./lib.mjs";
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
for (const q of ["", "&dark=1", "&dark=1&paper=0", "&view=1"]) {
  console.log("열기 " + (q || "밝은 화면"));
  const t = await open("mermaid.md", { query: q, width: 1300, height: 1000 }); const P = t.page;
  await P.waitForFunction(() => document.querySelectorAll(".mdroot .preview svg").length >= 3 && document.querySelector(".mdroot .md-mmerr"), null, { timeout: 30000 }).catch(() => {});
  const r = await P.evaluate(() => { const sv = [...document.querySelectorAll(".mdroot .preview svg")]; return { n: sv.length, txt: sv.map((s) => s.textContent).join(" | "), w: sv.map((s) => Math.round(s.getBoundingClientRect().width)), err: (document.querySelector(".mdroot .md-mmerr") || {}).textContent || "", prev: document.querySelectorAll(".mdroot .preview").length, bg: getComputedStyle(document.querySelector(".mdroot .preview svg") || document.body).backgroundColor }; });
  ok(r.n === 3, `그림 3개 (${r.n}, 너비 ${r.w})`);
  ok(/시작/.test(r.txt) && /저장/.test(r.txt) && /문서 열기/.test(r.txt) && /가/.test(r.txt), "한글 라벨 보임 (흐름도·순서도·원그래프)");
  ok(r.w.every((w) => w > 60), "그림 크기 있음");
  ok(/머메이드 그림 오류/.test(r.err), `문법 오류 표시 (${r.err.slice(0, 40)})`);
  ok(r.prev === 4, `보통 js 코드 블록엔 미리보기 없음 (미리보기 ${r.prev})`);
  await P.screenshot({ path: `test/out/md-mermaid${q.replace(/[&=]/g, "")}.png`, fullPage: true });
  ok(t.external.length === 0 && t.errors.length === 0, `바깥 요청·오류 없음 ${t.external.slice(0, 1)} ${t.errors.slice(0, 1)}`);
  await t.close();
}
stop(); console.log(`통과 ${pass} · 실패 ${fail}`); process.exit(fail ? 1 : 0);
