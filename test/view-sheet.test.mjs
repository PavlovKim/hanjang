// 한장 뷰어(보기 전용) 표 시험 — node test/view-sheet.test.mjs
// 보기 전용으로 열어 마우스·키보드로 고치려 해도 통합 문서(칸 · 시트 · 행/열 · 그림)가 그대로인지,
// 고르기 · 화살표 · 시트 탭 옮겨 가기 · 확대 · 복사 · 찾기는 되는지 본다. 마지막에 보기 전용이 아닐 때는 여전히 입력되는지 확인한다.
import { open, stop } from "./lib.mjs";

let pass = 0, fails = 0;
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (c) pass++; else fails++; };

// 통합 문서 전체 상태(칸 · 시트 이름/순서 · 병합 · 행/열 크기 · 개체 · 필터 · 고정 · 이름)
const STATE = () => {
  const b = window.__fxSheet.book;
  const cells = (sh) => [...sh.cells].map(([k, c]) => [k, c.v instanceof Date ? +c.v : c.v, c.f == null ? null : c.f, c.s ? JSON.stringify(c.s) : null, c.note || null, c.link || null]);
  return JSON.stringify({
    sheets: b.sheets.map((sh) => ({ name: sh.name, hidden: sh.hidden, cells: cells(sh), merges: sh.merges, colMeta: [...sh.colMeta], rowMeta: [...sh.rowMeta], objs: sh.objs.map((o) => [o.kind, o.row, o.col, o.rowOff, o.colOff, o.w, o.h, o.rot || 0]), filter: sh.filter ? [sh.filter.r, sh.filter.c1, sh.filter.c2, sh.filter.crit ? sh.filter.crit.size : 0] : null, freeze: sh.freeze || null, page: sh.page || null, tab: sh.tabColor || null })),
    names: [...b.names.keys()],
  });
};

async function viewer(file, label, { a1, a2, multiSheet }) {
  console.log(`— ${label} (${file}) 보기 전용`);
  const t = await open(file, { width: 1400, height: 900, query: "&view=1" });
  const P = t.page;
  const S = (fn, ...a) => P.evaluate(fn, ...a);
  const rect = (a) => S((a) => window.__fxSheet.rect(a), a);
  const click = async (a, opt) => { const p = await rect(a); await P.mouse.click(p.x, p.y, opt); };
  const text = (a) => S((a) => window.__fxSheet.text(a), a);
  const nameBox = () => P.inputValue(".xs-name");
  const state = () => S(STATE);
  const editing = () => S(() => window.__fxSheet.editing());
  const menuItems = () => S(() => Array.from(document.querySelectorAll(".fx-menu .fx-item")).map((e) => e.firstChild.textContent.trim()));
  const closeMenus = async () => { await P.keyboard.press("Escape"); await P.evaluate(() => document.querySelectorAll(".fx-menu").forEach((m) => m.remove())); };
  const visibleBtns = () => S(() => Array.from(document.querySelectorAll("#tools button")).filter((b) => b.offsetParent !== null).map((b) => b.title));

  ok(await S(() => document.body.classList.contains("fx-viewonly")), "body 에 fx-viewonly");
  const s0 = await state();
  const v1 = await text(a1), v2 = await text(a2);
  ok(v1 !== "" || v2 !== "", `처음 값 읽힘 (${a1}=${JSON.stringify(v1)}, ${a2}=${JSON.stringify(v2)})`);

  // 도구 줄
  const vb = await visibleBtns();
  const editWords = ["되돌리기", "다시 하기", "굵게", "기울임", "글자 색", "채우기 색", "셀 병합", "자동 합계", "정렬", "필터", "행 삽입", "열 삽입", "행·열 삭제", "틀 고정", "그림 넣기", "차트 넣기", "도형 넣기", "조건부 서식", "표 서식", "데이터 도구", "검토", "서식 복사"];
  ok(!vb.some((b) => editWords.some((w) => b.startsWith(w))), `편집 단추 숨김 (보이는 단추: ${vb.join(" · ")})`);
  ok(vb.some((b) => b.startsWith("찾기")), "찾기 단추 남음");
  ok(await S(() => !document.querySelector("#tools select")), "글꼴 · 크기 · 표시 형식 고르기 없음");
  ok(await S(() => getComputedStyle(document.querySelector(".xs-addtab")).display === "none"), "새 시트(+) 단추 숨김");

  // 고르기 · 화살표
  await click(a1); ok((await nameBox()) === a1, `${a1} 눌러 고르기`);
  await P.keyboard.press("ArrowDown"); await P.keyboard.press("ArrowRight");
  const exp = await S((a) => { const s = window.__fxSheet.sel(); return [s.ar, s.ac]; }, a1);
  ok(exp[0] >= 1 && exp[1] >= 1, `화살표로 옮겨 감 (${await nameBox()})`);
  await click(a1);
  await P.keyboard.down("Shift"); await P.keyboard.press("ArrowDown"); await P.keyboard.up("Shift");
  ok(/:/.test(await nameBox()), `Shift+화살표 범위 고르기 (${await nameBox()})`);
  await P.keyboard.press("Control+a");
  ok((await S(() => window.__fxSheet.sel().r2)) > 0, "Ctrl+A 고르기");

  // 입력 · F2 · 두 번 누르기 · Delete · Backspace
  await click(a1); await P.keyboard.type("XYZ"); await P.keyboard.press("Enter");
  ok((await text(a1)) === v1 && !(await editing()), "글자 입력 안 됨");
  await click(a1); await P.keyboard.press("F2"); await P.keyboard.type("9"); await P.keyboard.press("Enter");
  ok((await text(a1)) === v1 && !(await editing()), "F2 편집 안 됨");
  const p1 = await rect(a1); await P.mouse.dblclick(p1.x, p1.y); await P.keyboard.type("77"); await P.keyboard.press("Enter");
  ok((await text(a1)) === v1 && !(await editing()), "두 번 눌러 편집 안 됨");
  await click(a2); await P.keyboard.press("Delete"); await P.keyboard.press("Backspace");
  ok((await text(a2)) === v2, "Delete · Backspace 로 지워지지 않음");
  await click(a1); await P.keyboard.press("Control+d"); await P.keyboard.press("Control+b"); await P.keyboard.press("Control+Shift+L"); await P.keyboard.press("Alt+=");
  ok((await state()) === s0, "Ctrl+D · Ctrl+B · Ctrl+Shift+L · Alt+= 로 바뀌지 않음");
  await P.keyboard.press("Control+Minus"); await P.keyboard.press("Control+Equal"); await P.keyboard.press("Control+Shift+Equal");
  ok((await state()) === s0, "Ctrl+- · Ctrl++ 행/열 삽입·삭제 안 됨");

  // 한글 조합 · 끌어 놓기 흉내(입력 이벤트)
  await click(a1);
  await S(() => { const ed = document.querySelector(".xs-ed"); ed.value = "가"; ed.dispatchEvent(new InputEvent("input", { bubbles: true, data: "가", inputType: "insertText" })); });
  ok((await text(a1)) === v1 && !(await editing()) && (await S(() => document.querySelector(".xs-ed").value)) === "", "입력 이벤트(조합 · 끌어 놓기)로 편집 시작 안 됨");

  // 붙여넣기 · 잘라내기 · 되돌리기
  await click(a1);
  await S(() => { const dt = new DataTransfer(); dt.setData("text/plain", "P1\tP2\nP3\tP4"); document.querySelector(".xs-ed").dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); });
  await P.keyboard.press("Control+v");
  ok((await text(a1)) === v1 && (await state()) === s0, "붙여넣기(paste 이벤트 · Ctrl+V) 안 됨");
  await click(a2); await P.keyboard.press("Control+x");
  await S(() => { const dt = new DataTransfer(); document.querySelector(".xs-ed").dispatchEvent(new ClipboardEvent("cut", { clipboardData: dt, bubbles: true, cancelable: true })); });
  ok((await state()) === s0, "잘라내기 안 됨");
  await P.keyboard.press("Control+z"); await P.keyboard.press("Control+y"); await P.keyboard.press("F4");
  ok((await state()) === s0, "Ctrl+Z · Ctrl+Y · F4 아무 일 없음");

  // 복사는 됨
  await click(a1);
  const copied = await S(() => { const dt = new DataTransfer(); const ev = new ClipboardEvent("copy", { clipboardData: dt, bubbles: true, cancelable: true }); document.querySelector(".xs-ed").dispatchEvent(ev); return dt.getData("text/plain"); });
  ok(copied === v1 || (copied && copied.trim() === String(v1).trim()), `복사(copy 이벤트) 됨 (${JSON.stringify(copied)})`);

  // 채우기 손잡이
  await click(a1);
  ok(!(await P.$(".xs-fillh")), "채우기 손잡이 안 보임");
  { const b = await rect(a1), e = await rect(a2); await P.mouse.move(b.x + 20, b.y + 8); await P.mouse.down(); await P.mouse.move(e.x, e.y + 60, { steps: 5 }); await P.mouse.up(); }
  ok((await state()) === s0, "칸 끌기로 바뀌지 않음");

  // 수식 입력줄
  await click(a2);
  const fv = await P.inputValue(".xs-finput");
  ok(fv !== "" && (await S(() => document.querySelector(".xs-finput").readOnly)), `수식 입력줄은 내용 보여 줌 · 읽기 전용 (${JSON.stringify(fv)})`);
  await P.click(".xs-finput"); await P.keyboard.type("123"); await P.keyboard.press("Enter");
  ok((await text(a2)) === v2 && (await state()) === s0 && !(await editing()), "수식 입력줄 입력 안 됨");
  await P.click(".xs-fx");
  ok(await S(() => !document.querySelector(".fx-dlg-back, .xs-dlg-back")), "fx(함수 삽입) 창 안 열림");

  // 행/열 머리 크기 조절 · 두 번 눌러 맞춤
  {
    const hb = await S(() => { const h = document.querySelector(".xs-colhead").getBoundingClientRect(); return { y: h.top + h.height / 2 }; });
    const b = await rect("A1"); const s = await S(() => window.__fxSheet.cur().defW);
    const ex = b.x + 32; // A 열 오른쪽 끝 근처(기본 64px 기준)
    const colA = await S(() => { const r = window.__fxSheet.rect("A1"), r2 = window.__fxSheet.rect("B1"); return (r.x + r2.x) / 2; });
    await P.mouse.move(colA, hb.y); await P.mouse.down(); await P.mouse.move(colA + 80, hb.y, { steps: 4 }); await P.mouse.up();
    await P.mouse.dblclick(colA, hb.y);
    ok((await state()) === s0, `열 너비 끌기 · 두 번 눌러 맞춤 안 됨 (${s}/${ex | 0})`);
  }

  // 오른쪽 단추 메뉴
  const editMenu = ["잘라내기", "붙여넣기", "선택하여 붙여넣기…", "내용 지우기", "서식 지우기", "셀 병합", "셀 서식…", "그림 넣기…", "새 메모…", "하이퍼링크…", "이름 정의…", "오름차순 정렬", "필터"];
  await click(a1); { const p = await rect(a1); await P.mouse.click(p.x, p.y, { button: "right" }); }
  let mi = await menuItems();
  ok(mi.includes("복사") && !mi.some((x) => editMenu.includes(x) || /삽입|삭제|AI/.test(x)), `칸 메뉴에 편집 항목 없음 (${mi.join(" · ")})`);
  await closeMenus();
  { const h = await S(() => { const r = document.querySelector(".xs-colhead").getBoundingClientRect(), a = window.__fxSheet.rect("B1"); return { x: a.x, y: r.top + r.height / 2 }; }); await P.mouse.click(h.x, h.y, { button: "right" }); }
  mi = await menuItems();
  ok(!mi.some((x) => /삽입|삭제|숨기기|너비|지우기|붙여넣기|잘라내기/.test(x)), `열 머리 메뉴에 편집 항목 없음 (${mi.join(" · ")})`);
  await closeMenus();
  ok((await state()) === s0, "메뉴 열고 닫아도 그대로");

  // 시트 탭
  const tabs = await S(() => Array.from(document.querySelectorAll(".xs-tab")).map((x) => x.textContent));
  await P.locator(".xs-tab").first().dblclick();
  ok(await S(() => !document.querySelector(".xs-tabin")), "탭 두 번 눌러 이름 바꾸기 안 됨");
  await P.locator(".xs-tab").first().click({ button: "right" });
  ok((await menuItems()).length === 0, "탭 오른쪽 단추 메뉴 없음");
  await closeMenus();
  ok(await S(() => Array.from(document.querySelectorAll(".xs-tab")).every((x) => !x.draggable)), "탭 끌어 옮기기 꺼짐");
  if (multiSheet) {
    await P.locator(".xs-tab").nth(1).click(); await P.waitForTimeout(80);
    ok((await S(() => window.__fxSheet.sheet())) === tabs[1], `두 번째 시트 탭으로 옮겨 감 (${tabs[1]})`);
    await P.locator(".xs-tab").first().click(); await P.waitForTimeout(80);
    ok((await S(() => window.__fxSheet.sheet())) === tabs[0], "첫 시트로 돌아옴");
  }

  // 찾기(바꾸기 줄 없음)
  await click(a1); await P.keyboard.press("Control+h");
  ok(await S(() => { const f = document.querySelector(".xs-find"); return f && f.style.display !== "none" && !f.classList.contains("rep"); }), "Ctrl+H 는 찾기만 열림(바꾸기 줄 숨김)");
  await P.fill(".xs-ff", String(v2).slice(0, 2) || "a"); await P.keyboard.press("Enter");
  await P.keyboard.press("Escape");
  ok((await state()) === s0, "찾기 뒤에도 그대로");

  // 확대
  await P.click(".xs-zoomui .xs-zb:last-of-type");
  const z = await S(() => window.__fxSheet.zoom());
  ok(z > 1, `확대 단추 (${Math.round(z * 100)}%)`);
  await P.click(".xs-zoomui .xs-zb:first-of-type");

  // PDF 인쇄: 설정 저장 단추 없음, 내보내도 문서 그대로
  await click(a1); await P.keyboard.press("Control+p"); await P.waitForTimeout(300);
  const pr = await S(() => { const d = document.querySelector(".xs-prdlg"); if (!d) return null; const bs = Array.from(d.querySelectorAll(".fx-dlg-foot button")).filter((b) => b.offsetParent !== null).map((b) => b.textContent); return bs; });
  ok(pr && !pr.includes("설정 저장"), `인쇄 창 열림 · 설정 저장 단추 없음 (${pr && pr.join(" · ")})`);
  if (pr && pr.includes("PDF로 인쇄")) { await P.click(".xs-prdlg .fx-primary"); await P.waitForTimeout(800); }
  else await P.keyboard.press("Escape");
  ok((await state()) === s0 && !(await S(() => document.querySelector(".xs-prdlg"))), "PDF 인쇄 뒤에도 문서 그대로");

  // 마지막: 문서 그대로 · 고침 표시 없음 · 오류/바깥 요청 없음
  ok((await state()) === s0, "통합 문서 상태 처음과 같음");
  ok((await text(a1)) === v1 && (await text(a2)) === v2, "칸 값 그대로");
  ok((await t.dirtyCount()) === 0, `고침 표시(dirty) 0번 (${await t.dirtyCount()})`);
  ok(t.errors.length === 0, "페이지 오류 없음" + (t.errors.length ? ": " + t.errors.join(" | ") : ""));
  ok(t.external.length === 0, "바깥 요청 없음" + (t.external.length ? ": " + t.external.join(" ") : ""));
  await t.close();
}

// 그림·차트가 있는 문서: 끌기 · 크기 조절 · 두 번 누르기 · 메뉴 안 됨
async function viewerObjs(file) {
  console.log(`— 그림·차트 (${file}) 보기 전용`);
  const t = await open(file, { width: 1400, height: 900, query: "&view=1" });
  const P = t.page, S = (fn, ...a) => P.evaluate(fn, ...a);
  const n = await S(() => window.__fxSheet.objs().length);
  ok(n > 0, `개체 ${n}개 보임`);
  if (n) {
    const s0 = await S(STATE);
    const r = await S(() => window.__fxSheet.objRect(0));
    await P.mouse.move(r.x + r.w / 2, r.y + r.h / 2); await P.mouse.down(); await P.mouse.move(r.x + r.w / 2 + 120, r.y + r.h / 2 + 60, { steps: 5 }); await P.mouse.up();
    await P.mouse.move(r.x + r.w - 1, r.y + r.h - 1); await P.mouse.down(); await P.mouse.move(r.x + r.w + 100, r.y + r.h + 100, { steps: 5 }); await P.mouse.up();
    ok((await S(STATE)) === s0, "개체 끌기 · 크기 조절 안 됨");
    await P.mouse.dblclick(r.x + r.w / 2, r.y + r.h / 2);
    ok(await S(() => !document.querySelector(".fx-dlg-back, .xs-dlg-back, .xs-objedit")), "개체 두 번 눌러 편집 창 안 열림");
    await P.mouse.click(r.x + r.w / 2, r.y + r.h / 2, { button: "right" });
    ok(await S(() => !document.querySelector(".fx-menu")), "개체 오른쪽 단추 메뉴 없음");
    await P.keyboard.press("Delete");
    ok((await S(() => window.__fxSheet.objs().length)) === n && (await S(STATE)) === s0, "Delete 로 개체 안 지워짐");
  }
  ok((await t.dirtyCount()) === 0, "고침 표시 0번");
  ok(t.errors.length === 0, "페이지 오류 없음" + (t.errors.length ? ": " + t.errors.join(" | ") : ""));
  ok(t.external.length === 0, "바깥 요청 없음");
  await t.close();
}

await viewer("formulas.xlsx", "xlsx 수식 문서", { a1: "A2", a2: "D2", multiSheet: true });
await viewer("utf8bom.csv", "csv", { a1: "A2", a2: "B2", multiSheet: false });
await viewerObjs("charts.xlsx");

// 보기 전용이 아닐 때는 그대로 고쳐진다
console.log("— 편집기(보기 전용 아님)");
{
  const t = await open("formulas.xlsx");
  const P = t.page, S = (fn, ...a) => P.evaluate(fn, ...a);
  ok(await S(() => !document.body.classList.contains("fx-viewonly")), "fx-viewonly 없음");
  const p = await S(() => window.__fxSheet.rect("A2")); await P.mouse.click(p.x, p.y);
  await P.keyboard.type("바나나"); await P.keyboard.press("Enter");
  ok((await S(() => window.__fxSheet.text("A2"))) === "바나나", "글자 입력됨");
  ok((await t.dirtyCount()) > 0, "고침 표시 보냄");
  await P.keyboard.press("Control+z");
  ok((await S(() => window.__fxSheet.text("A2"))) === "사과", "Ctrl+Z 되돌리기 됨");
  ok(await S(() => Array.from(document.querySelectorAll("#tools button")).some((b) => b.title.startsWith("되돌리기"))), "편집 단추 있음");
  ok(await S(() => getComputedStyle(document.querySelector(".xs-addtab")).display !== "none"), "새 시트 단추 있음");
  ok(t.errors.length === 0, "페이지 오류 없음");
  await t.close();
}

stop();
console.log(`\n뷰어 표 시험: 통과 ${pass} · 실패 ${fails}`);
if (fails) process.exitCode = 1;
