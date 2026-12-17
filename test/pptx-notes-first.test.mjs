// 처음 열 때 첫 슬라이드 상태 시험 — node test/pptx-notes-first.test.mjs
// 열자마자(다른 슬라이드에 다녀오지 않고) 노트 칸에 첫 슬라이드 노트가 있는지, 축소판 선택 표시 · 슬라이드 번호가 맞는지,
// 노트를 고치고 저장하면 들어가는지를 본다. 편집 · 보기 전용(&view=1) · 어두운 화면(&dark=1)에서 모두.
import { open, stop } from "./lib.mjs";
import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");

let pass = 0, fails = 0;
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (c) pass++; else fails++; };
const NOTE1 = "인사하고 발표 주제를 한 문장으로 소개한다.";

async function notesOf(bytes, n) {
  const z = await JSZip.loadAsync(bytes);
  const rel = await z.file(`ppt/slides/_rels/slide${n}.xml.rels`).async("string");
  const m = rel.match(/Target="\.\.\/notesSlides\/(notesSlide\d+\.xml)"/); if (!m) return "";
  const x = await z.file("ppt/notesSlides/" + m[1]).async("string");
  return Array.from(x.matchAll(/<a:t>([^<]*)<\/a:t>/g)).map((q) => q[1]).join("\n");
}

async function run(label, query, editable) {
  console.log(`— ${label}`);
  const t = await open("t.pptx", { width: 1400, height: 900, query });
  const P = t.page;
  const api = (fn, ...a) => P.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
  const first = await P.evaluate(() => {
    const ta = document.querySelector(".px-notes textarea");
    const th = Array.from(document.querySelectorAll(".px-thumb"));
    return { v: ta && ta.value, dis: ta && ta.disabled, ro: ta && ta.readOnly, on: th.map((e, i) => (e.classList.contains("on") ? i : -1)).filter((i) => i >= 0), st: document.getElementById("status").textContent };
  });
  ok((await api("cur")) === 0, "처음 슬라이드 = 1번");
  ok(first.v && first.v.includes(NOTE1), `열자마자 노트 칸에 첫 슬라이드 노트 (${JSON.stringify((first.v || "").slice(0, 30))})`);
  ok((await api("notes")) === first.v, "api.notes 와 노트 칸이 같음");
  ok(first.on.length === 1 && first.on[0] === 0, `축소판 선택 표시는 1번 하나 (${first.on.join(",")})`);
  ok(/슬라이드 1 \/ \d+/.test(first.st), `상태 줄 슬라이드 번호 (${first.st})`);
  ok(!first.dis, "노트 칸이 꺼져 있지 않음");
  if (!editable) ok(first.ro, "보기 전용: 노트 칸 읽기만");
  // 다른 슬라이드에 다녀와도 같아야 함
  await api("go", 1); await api("go", 0);
  ok((await api("notes")) === first.v, "다녀온 뒤에도 같은 노트");
  if (editable) {
    await P.locator(".px-notes textarea").click();
    await P.keyboard.press("Control+End"); await P.keyboard.type("\n추가 노트 첫 열기");
    await P.locator(".px-main").click({ position: { x: 4, y: 4 } }); await P.waitForTimeout(100);
    const b = await t.save();
    const s1 = await notesOf(b, 1);
    ok(s1.includes(NOTE1) && s1.includes("추가 노트 첫 열기"), `저장한 파일 첫 슬라이드 노트에 고친 글 (${JSON.stringify(s1.slice(-20))})`);
    ok(!(await notesOf(b, 2)).includes("추가 노트 첫 열기"), "2번 노트에는 안 들어감");
  } else {
    const x0 = await api("xml", "ppt/notesSlides/notesSlide1.xml");
    await P.locator(".px-notes textarea").click(); await P.keyboard.type("XYZ"); await P.locator(".px-main").click({ position: { x: 4, y: 4 } }); await P.waitForTimeout(100);
    ok((await api("notes")) === first.v, "보기 전용: 입력해도 노트 칸 그대로");
    ok((await api("xml", "ppt/notesSlides/notesSlide1.xml")) === x0, "보기 전용: 노트 XML 그대로");
  }
  ok(!t.errors.length, `페이지 오류 없음 ${t.errors.slice(0, 2).join(" | ")}`);
  await t.close();
}

try {
  await run("편집", "", true);
  await run("보기 전용", "&view=1", false);
  await run("어두운 화면", "&dark=1", true);
  await run("어두운 화면 · 보기 전용", "&dark=1&view=1", false);
} finally { stop(); }
console.log(`\n통과 ${pass} · 실패 ${fails}`);
process.exit(fails ? 1 : 0);
