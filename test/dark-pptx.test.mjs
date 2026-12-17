// 어두운 화면 — 파워포인트 편집기: 화면(도구 줄·축소판 목록·노트·창·메뉴·대화 상자)만 어둡게, 슬라이드는 원래 색 그대로
//   node test/dark-pptx.test.mjs   스크린숏: test/out/dark-pptx/
import fs from "node:fs"; import path from "node:path"; import { fileURLToPath } from "node:url";
import { open, stop } from "./lib.mjs"; import { darkAudit } from "./dark-lib.mjs";
const OUT = path.join(path.dirname(fileURLToPath(import.meta.url)), "out", "dark-pptx"); fs.mkdirSync(OUT, { recursive: true });
let pass = 0, fail = 0; const ok = (c, m) => { c ? pass++ : fail++; console.log((c ? "  ✓ " : "  ✗ ") + m); };
// .px-thsw: 테마 색 견본(문서의 실제 색)
const F = "pptx-features.pptx", SKIP = [".px-slide", ".px-tbox", ".px-stage", ".px-thsw"];
// 요소 안쪽만 찍기(소수점 좌표라 가장자리 한 줄에 바깥 책상 색이 섞인다)
const inner = async (P, sel) => { const r = await P.locator(sel).first().boundingBox(); const x = Math.ceil(r.x) + 1, y = Math.ceil(r.y) + 1; return P.screenshot({ clip: { x, y, width: Math.floor(r.x + r.width) - 1 - x, height: Math.floor(r.y + r.height) - 1 - y } }); };
const api = (P, k, ...a) => P.evaluate(([k, a]) => window.__fraxgenState().api[k](...a), [k, a]);
const audit = async (P, tag) => {
  const a = await darkAudit(P, { skip: SKIP });
  ok(a.bright.length === 0, `${tag}: 밝은 바탕 없음 ${a.bright.slice(0, 3).join(" | ")}`);
  ok(a.lowContrast.length === 0, `${tag}: 글자 대비 ${a.lowContrast.slice(0, 3).join(" | ")}`);
};
// 슬라이드 그림(본 화면·축소판)과 PDF 캔버스를 모아 밝은/어두운 화면에서 같은지 본다
const slidePix = async (t) => {
  const stage = await inner(t.page, ".px-stage");
  const thumb = await inner(t.page, ".px-tbox");
  const pdf = await api(t.page, "pdfProbe", "slides", 0, "all", 0);
  const hand = await api(t.page, "pdfProbe", "handout", 3, "all", 0);
  const notes = await api(t.page, "pdfProbe", "notes", 0, "all", 0);
  return { stage, thumb, pdf: JSON.stringify([pdf, hand, notes]) };
};

console.log("밝은 화면 기준");
const L = await open(F); await L.page.waitForTimeout(1000);
const light = await slidePix(L);
ok(!(await L.page.evaluate(() => document.body.classList.contains("fx-dark"))), "밝은 화면: body.fx-dark 없음");
ok(await L.page.evaluate(() => getComputedStyle(document.querySelector(".px-notes textarea")).backgroundColor) === "rgb(255, 255, 255)", "밝은 화면: 노트 칸 흰 바탕 그대로");
ok(L.external.length === 0 && L.errors.length === 0, `밝은 화면: 바깥 요청·오류 없음 ${L.errors.slice(0, 1)}`);
await L.close();

for (const q of ["&dark=1", "&dark=1&paper=0"]) {
  console.log(`어두운 화면 ${q}`);
  const t = await open(F, { query: q }); const P = t.page; await P.waitForTimeout(1000);
  ok(await P.evaluate(() => document.body.classList.contains("fx-dark")), "body.fx-dark");
  ok(await P.evaluate(() => [...document.querySelectorAll(".fx-paperbtn:not(.px-paperbtn)")].every((b) => getComputedStyle(b).display === "none")), "공용 종이 단추 숨김(pptx 는 자기 단추)");
  { const pb = P.locator(".px-paperbtn"); ok(await pb.isVisible() && (await pb.textContent()).includes("다크 테마"), "pptx 다크 테마 단추 · 처음엔 화이트");
    const f0 = await P.evaluate(() => getComputedStyle(document.querySelector(".px-stage .px-slide")).filter);
    await pb.click(); await P.waitForTimeout(200);
    const f1 = await P.evaluate(() => getComputedStyle(document.querySelector(".px-stage .px-slide")).filter);
    ok(f0 === "none" && /brightness/.test(f1) && !/invert/.test(f1) && (await pb.textContent()).includes("화이트 테마"), "다크 테마 = 밝기만 낮춤(반전 없음) " + f1);
    await pb.click(); await P.waitForTimeout(200);
    ok(await P.evaluate(() => getComputedStyle(document.querySelector(".px-stage .px-slide")).filter === "none"), "화이트 테마로 되돌림"); }
  await audit(P, "첫 화면");
  const nb = await P.evaluate(() => getComputedStyle(document.querySelector(".px-notes textarea")).backgroundColor);
  ok(nb !== "rgb(255, 255, 255)", `노트 칸은 화면 색(${nb})`);
  // 슬라이드 색은 밝은 화면과 같다(본 화면·축소판 픽셀, PDF 캔버스)
  const dark = await slidePix(t);
  ok(dark.stage.equals(light.stage), "본 화면 슬라이드 픽셀이 밝은 화면과 같음");
  ok(dark.thumb.equals(light.thumb), "축소판 픽셀이 밝은 화면과 같음");
  ok(dark.pdf === light.pdf, "PDF(슬라이드·유인물·노트) 캔버스가 밝은 화면과 같음");
  if (!q.includes("paper")) await P.screenshot({ path: path.join(OUT, "main.png") });

  // 선택 틀·손잡이
  await api(P, "selectAt", 0); await P.waitForTimeout(150);
  ok(await P.locator(".px-selbox .px-h").count() > 0, "선택 틀·손잡이 그려짐");
  if (!q.includes("paper")) await P.screenshot({ path: path.join(OUT, "select.png") });

  // 메뉴: 표 고르기 · 디자인
  await P.locator("#tools button", { hasText: "표" }).first().click(); await P.waitForTimeout(150);
  ok(await P.locator(".fx-menu").count() > 0, "표 메뉴 열림");
  await audit(P, "표 메뉴");
  if (!q.includes("paper")) await P.screenshot({ path: path.join(OUT, "menu-table.png") });
  await P.keyboard.press("Escape"); await P.mouse.click(5, 880); await P.waitForTimeout(100);
  await P.locator("#tools button", { hasText: "디자인" }).first().click(); await P.waitForTimeout(150);
  await audit(P, "디자인 메뉴");
  // 대화 상자: 배경 서식
  await P.locator(".fx-menu .fx-item", { hasText: "배경 서식" }).first().click(); await P.waitForTimeout(200);
  ok(await P.locator(".px-more-dlg").count() === 1, "배경 서식 대화 상자 열림");
  await audit(P, "배경 서식 대화 상자");
  if (!q.includes("paper")) await P.screenshot({ path: path.join(OUT, "dialog.png") });
  await P.keyboard.press("Escape"); await P.waitForTimeout(100);
  // 오른쪽 창(애니메이션)
  await api(P, "openPane", "anim"); await P.waitForTimeout(200);
  await audit(P, "애니메이션 창");
  if (!q.includes("paper")) await P.screenshot({ path: path.join(OUT, "pane.png") });
  // 발표 모드: 바깥은 검정, 슬라이드는 원래 색
  await api(P, "slideShow", 0); await P.waitForTimeout(600);
  const showBg = await P.evaluate(() => getComputedStyle(document.querySelector(".px-show")).backgroundColor);
  const showSlideBg = await P.evaluate(() => { const s = document.querySelector(".px-show .px-slide"); return s && getComputedStyle(s).filter; });
  ok(showBg === "rgb(0, 0, 0)" && (showSlideBg === "none" || !showSlideBg), `발표 모드 바깥 검정·슬라이드 반전 없음 (${showBg}, ${showSlideBg})`);
  if (!q.includes("paper")) await P.screenshot({ path: path.join(OUT, "show.png") });
  await P.keyboard.press("Escape"); await P.waitForTimeout(300);
  // 창 닫고 선택 풀기 — 아래 슬라이드 픽셀 비교를 처음 화면과 같은 조건으로
  await api(P, "openPane", null); await P.evaluate(() => { const a = window.__fraxgenState().api; a.selectAt(-1); }); await P.waitForTimeout(300);

  // 테마 메시지로 실시간 전환: 밝게 → 슬라이드 그대로 · 화면 밝게 → 다시 어둡게
  await P.evaluate(() => window.postMessage({ type: "theme", theme: { dark: false, vsDark: false, paper: true } }, "*")); await P.waitForTimeout(150);
  const toLight = await P.evaluate(() => ({ dark: document.body.classList.contains("fx-dark"), notes: getComputedStyle(document.querySelector(".px-notes textarea")).backgroundColor }));
  ok(!toLight.dark && toLight.notes === "rgb(255, 255, 255)", `theme 메시지로 밝게 (노트 ${toLight.notes})`);
  await P.evaluate(() => window.postMessage({ type: "theme", theme: { dark: true, vsDark: false, paper: true } }, "*")); await P.waitForTimeout(150);
  ok(await P.evaluate(() => document.body.classList.contains("fx-dark") && getComputedStyle(document.querySelector(".px-notes textarea")).backgroundColor !== "rgb(255, 255, 255)"), "theme 메시지로 다시 어둡게");
  await audit(P, "실시간 전환 뒤");
  ok((await inner(P, ".px-stage")).equals(light.stage), "실시간 전환 뒤에도 슬라이드 원래 색");
  ok(t.external.length === 0 && t.errors.length === 0, `바깥 요청·페이지 오류 없음 ${t.errors.slice(0, 1)} ${t.external.slice(0, 1)}`);
  await t.close();
}

console.log("보기 전용 + 어둡게");
{
  const t = await open(F, { query: "&view=1&dark=1" }); const P = t.page; await P.waitForTimeout(1000);
  ok(await P.evaluate(() => document.body.classList.contains("fx-dark") && !!document.querySelector(".px-vo")), "보기 전용 어둡게 열림");
  await audit(P, "보기 전용");
  const lv = await open(F, { query: "&view=1" }); await lv.page.waitForTimeout(1000); const lightView = await inner(lv.page, ".px-stage"); await lv.close();
  ok((await inner(P, ".px-stage")).equals(lightView), "보기 전용 슬라이드 원래 색(밝은 보기 전용과 같음)");
  await P.screenshot({ path: path.join(OUT, "view.png") });
  ok(t.external.length === 0 && t.errors.length === 0, `보기 전용 바깥 요청·오류 없음 ${t.errors.slice(0, 1)}`);
  await t.close();
}
stop();
console.log(`통과 ${pass} 실패 ${fail}`); process.exit(fail ? 1 : 0);
