// 한장 뷰어(보기 전용) 파워포인트 시험 — node test/view-pptx.test.mjs
// 보기 전용으로 열어 마우스·키보드로 고치려 해도 발표 자료(XML · 노트)가 그대로인지, 이동 · 확대 · 쇼 · 찾기는 되는지 본다.
// 마지막에 보기 전용이 아닐 때는 여전히 고쳐지는지 확인한다.
import { open, stop } from "./lib.mjs";

let pass = 0, fails = 0;
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (c) pass++; else fails++; };

async function viewer(file, label) {
  console.log(`— ${label} (${file}) 보기 전용`);
  const t = await open(file, { width: 1500, height: 950, query: "&view=1" });
  const P = t.page;
  const api = (fn, ...a) => P.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
  // 덱 전체 상태: 슬라이드 순서 + 모든 슬라이드 XML + 지금 노트
  const state = async () => { const ps = await api("slidePaths"); const xs = []; for (const p of ps) xs.push(await api("xml", p)); return JSON.stringify([ps, xs]); };
  const visibleBtns = () => P.evaluate(() => Array.from(document.querySelectorAll("#tools button")).filter((b) => b.offsetParent !== null).map((b) => b.textContent.trim()));
  const menuItems = () => P.evaluate(() => Array.from(document.querySelectorAll(".fx-menu .fx-item")).map((e) => e.firstChild.textContent.trim()));
  // 빈 곳 누르기 — 슬라이드 바깥 회색 바탕(축소판 · 단추가 아닌 곳)
  const neutral = async () => { const b = await P.locator(".px-main").boundingBox(); await P.mouse.click(b.x + 4, b.y + 4); await P.waitForTimeout(60); };
  const closeMenus = async () => { await P.keyboard.press("Escape"); await neutral(); };
  const isEditing = () => api("editing");

  const count = await api("count");
  ok(count >= 2, `슬라이드 ${count}장 열림`);
  ok(await P.evaluate(() => document.body.classList.contains("fx-viewonly")), "body 에 fx-viewonly");
  const s0 = await state();

  // 도구 줄
  const vb = await visibleBtns();
  const mustHide = ["새 슬라이드 ▾", "텍스트 상자", "도형 ▾", "그림", "표 ▾", "삭제", "정렬 ▾", "전환", "애니메이션", "디자인 ▾", "서식 ▾", "보기 ▾", "모두 바꾸기", "가", "가+", "줄 간격 ▾"];
  ok(mustHide.every((b) => !vb.includes(b)), `편집 단추 숨김 (보이는 단추: ${vb.join(" · ")})`);
  ok(["슬라이드 쇼", "노트", "−", "+", "맞춤", "다음 찾기"].every((b) => vb.includes(b)), "보기 단추(쇼 · 노트 · 확대/축소/맞춤 · 다음 찾기) 남음");
  const undoVisible = await P.evaluate(() => Array.from(document.querySelectorAll("#tools button")).some((b) => b.offsetParent !== null && b.title.startsWith("실행 취소")));
  ok(!undoVisible, "실행 취소 · 다시 실행 단추 숨김");
  const inputs = await P.evaluate(() => Array.from(document.querySelectorAll("#tools input, #tools select")).filter((i) => i.offsetParent !== null).map((i) => i.placeholder || i.title || i.tagName));
  ok(inputs.length === 1 && /찾을/.test(inputs[0]), `입력 칸은 찾기 하나만 (${inputs.join(", ")})`);

  // 이동
  await P.locator(".px-thumb").nth(1).click(); await P.waitForTimeout(150);
  ok((await api("cur")) === 1, "축소판 눌러 2번으로 이동");
  await neutral();
  await P.keyboard.press("PageDown"); await P.waitForTimeout(100);
  ok((await api("cur")) === 2, "PageDown 다음 슬라이드");
  await P.keyboard.press("PageUp"); await P.waitForTimeout(100);
  ok((await api("cur")) === 1, "PageUp 앞 슬라이드");
  await P.keyboard.press("ArrowRight"); await P.keyboard.press("ArrowLeft"); await P.waitForTimeout(100);
  ok((await api("cur")) === 1, "화살표로 오가기");

  // 글 상자 누르고 입력 · 두 번 누르기
  const tx = P.locator(".px-main-slide .px-front [data-tx]").first();
  if (await tx.count()) {
    const b = await tx.boundingBox();
    await P.mouse.click(b.x + b.width / 2, b.y + Math.min(10, b.height / 2));
    await P.keyboard.type("가나다abc"); await P.keyboard.press("Enter"); await P.keyboard.press("Backspace"); await P.keyboard.press("Delete");
    ok(!(await isEditing()), "눌러 입력해도 편집 상태가 아님");
    await P.mouse.dblclick(b.x + b.width / 2, b.y + Math.min(10, b.height / 2));
    await P.keyboard.type("XYZ");
    ok(!(await isEditing()), "두 번 눌러도 편집 상태가 아님");
    const ce = await P.evaluate(() => document.querySelectorAll(".px-stage [contenteditable=true]").length);
    ok(ce === 0, "contenteditable 없음");
    const us = await P.evaluate(() => { const e = document.querySelector(".px-main-slide .px-front [data-tx]"); return e ? getComputedStyle(e).userSelect : ""; });
    ok(us === "text", `글자는 골라 복사 가능 (user-select: ${us})`);
  } else ok(true, "글 상자 없음 — 입력 시험 건너뜀");

  // 도형 고른 채(api) 지우기 · 복제 · 잘라내기 · 붙여넣기 · 되돌리기 · 새 슬라이드
  await api("selectAt", 0);
  ok((await P.locator(".px-over .px-h").count()) === 0, "고른 도형에 크기 손잡이 없음");
  for (const k of ["Delete", "Backspace", "Control+d", "Control+x", "Control+v", "Control+z", "Control+y", "Control+m", "Control+g", "Control+b", "Enter", "F2", "a", "Tab", "Control+k", "F7"]) await P.keyboard.press(k);
  await P.waitForTimeout(150);
  ok(!(await isEditing()), "키를 눌러도 편집 상태가 아님");
  ok((await P.locator(".fx-dlg, .px-more-dlg").count()) === 0, "Ctrl+K · F7 대화상자 안 뜸");
  ok((await api("count")) === count, "슬라이드 수 그대로 (Ctrl+M · Delete)");

  // 도형 끌기
  const top = P.locator(".px-main-slide .px-front > [data-top]").first();
  if (await top.count()) {
    const b = await top.boundingBox();
    const from = { x: b.x + b.width / 2, y: b.y + b.height / 2 };
    await P.mouse.move(from.x, from.y); await P.mouse.down(); for (let i = 1; i <= 6; i++) await P.mouse.move(from.x + 20 * i, from.y + 10 * i); await P.mouse.up(); await P.waitForTimeout(150);
  }

  // 축소판 끌어 순서 바꾸기
  const thumbsDraggable = await P.evaluate(() => Array.from(document.querySelectorAll(".px-thumb")).some((t) => t.draggable));
  ok(!thumbsDraggable, "축소판 draggable 꺼짐");
  await P.locator(".px-thumb").nth(0).dragTo(P.locator(".px-thumb").nth(Math.min(2, count - 1))); await P.waitForTimeout(150);
  await P.locator(".px-thumb").nth(1).click(); await P.waitForTimeout(100);

  // 우클릭 메뉴
  const bad = ["잘라내기", "붙여넣기", "복제", "삭제", "새 슬라이드", "슬라이드 복제", "슬라이드 삭제", "슬라이드 숨기기", "위로 옮기기", "아래로 옮기기", "그룹", "칸 합치기", "개체 편집 (한장 편집기)", "AI로 만들기…"];
  const sb = await P.locator(".px-stage").boundingBox();
  await P.mouse.click(sb.x + sb.width / 2, sb.y + sb.height / 2, { button: "right" }); await P.waitForTimeout(100);
  let mi = await menuItems();
  ok(mi.length > 0 && !mi.some((x) => bad.includes(x) || /AI/.test(x)) && mi.some((x) => /슬라이드 쇼/.test(x)), `슬라이드 우클릭 메뉴에 편집 항목 없음 (${mi.join(" · ")})`);
  await closeMenus();
  await P.locator(".px-thumb").nth(1).click({ button: "right" }); await P.waitForTimeout(100);
  mi = await menuItems();
  ok(!mi.some((x) => bad.includes(x)), `축소판 우클릭 메뉴에 편집 항목 없음 (${mi.join(" · ")})`);
  await closeMenus();

  // 노트
  const ro = await P.evaluate(() => document.querySelector(".px-notes textarea").readOnly);
  ok(ro, "노트 칸 읽기 전용");
  const n0 = await api("notes");
  await P.locator(".px-notes textarea").click(); await P.keyboard.type("노트 고치기"); await P.keyboard.press("Enter");
  await neutral(); await P.waitForTimeout(700);
  ok((await api("notes")) === n0, "노트에 입력해도 그대로");

  // 찾기(바꾸기 없음)
  const fi = P.locator("#tools input:visible").first();
  await fi.fill("a"); await fi.press("Enter"); await P.waitForTimeout(150);
  await neutral();

  // 확대 · 맞춤
  const z0 = await api("zoom");
  await P.locator("#tools button", { hasText: /^\+$/ }).first().click(); await P.waitForTimeout(150);
  const z1 = await api("zoom");
  ok(z1 > z0 * 1.1, `확대 ${Math.round(z0 * 100)}% → ${Math.round(z1 * 100)}%`);
  await P.locator("#tools button:visible", { hasText: /^맞춤$/ }).first().click(); await P.waitForTimeout(150);
  ok(Math.abs((await api("zoom")) - z0) < 0.02, "맞춤으로 돌아옴");
  await P.mouse.move(700, 400); await P.keyboard.down("Control"); await P.mouse.wheel(0, -200); await P.keyboard.up("Control"); await P.waitForTimeout(150);
  ok((await api("zoom")) > z0, "Ctrl+휠 확대");
  await P.locator("#tools button:visible", { hasText: /^맞춤$/ }).first().click();

  // 붙여넣기 이벤트(그림) · 끌어 놓기
  await P.evaluate(() => { const dt = new DataTransfer(); dt.items.add(new File([new Uint8Array([137, 80, 78, 71])], "x.png", { type: "image/png" })); document.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true })); });
  await P.waitForTimeout(200);

  // 슬라이드 쇼
  await neutral(); await P.keyboard.press("F5"); await P.waitForTimeout(400);
  ok(!!(await api("showState")), "F5 슬라이드 쇼 열림");
  await api("showStop"); await P.waitForTimeout(200);

  // 끝 상태
  ok((await api("count")) === count, "슬라이드 수 그대로");
  ok((await state()) === s0, "덱 XML · 순서 그대로");
  ok((await t.dirtyCount()) === 0, `dirty 0 (${await t.dirtyCount()})`);
  let saveRefused = false; try { await t.save(); } catch { saveRefused = true; }
  ok(saveRefused, "저장 요청 거절");
  ok(t.errors.length === 0, "페이지 오류 없음" + (t.errors.length ? " — " + t.errors.join(" | ").slice(0, 400) : ""));
  ok(t.external.length === 0, "바깥 요청 없음" + (t.external.length ? " — " + t.external.join(", ") : ""));
  await t.close();
}

async function editorSanity() {
  console.log("— 편집 모드(보기 전용 아님) 확인");
  const t = await open("t.pptx", { width: 1500, height: 950 });
  const P = t.page;
  const api = (fn, ...a) => P.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
  ok(!(await P.evaluate(() => document.body.classList.contains("fx-viewonly"))), "fx-viewonly 없음");
  const vb = await P.evaluate(() => Array.from(document.querySelectorAll("#tools button")).filter((b) => b.offsetParent !== null).map((b) => b.textContent.trim()));
  ok(vb.includes("새 슬라이드 ▾") && vb.includes("모두 바꾸기") && vb.includes("전환"), "편집 단추 보임");
  await P.locator(".px-thumb").nth(1).click(); await P.waitForTimeout(150);
  const p = (await api("slidePaths"))[1], x0 = await api("xml", p);
  const tx = P.locator(".px-main-slide .px-front [data-tx]").first();
  const b = await tx.boundingBox();
  await P.mouse.dblclick(b.x + b.width / 2, b.y + Math.min(10, b.height / 2)); await P.waitForTimeout(100);
  ok(await api("editing"), "두 번 눌러 편집 시작");
  await P.keyboard.type("뷰어시험"); await P.keyboard.press("Escape"); await P.waitForTimeout(150);
  const x1 = await api("xml", p);
  ok(x1 !== x0 && x1.includes("뷰어시험"), "입력한 글이 XML 에 들어감");
  ok((await t.dirtyCount()) > 0, "dirty 알림");
  ok((await P.evaluate(() => document.querySelector(".px-notes textarea").readOnly)) === false, "노트 칸 쓰기 가능");
  ok(t.errors.length === 0, "페이지 오류 없음" + (t.errors.length ? " — " + t.errors.join(" | ").slice(0, 400) : ""));
  await t.close();
}

try {
  await viewer("t.pptx", "기본 덱");
  await viewer("pptx-features.pptx", "기능 덱");
  await editorSanity();
} catch (e) { ok(false, "시험 도중 예외: " + (e.stack || e.message)); }
stop();
console.log(`\n합계 — 통과 ${pass} · 실패 ${fails}`);
if (fails) process.exitCode = 1;
