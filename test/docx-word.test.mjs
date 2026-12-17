// docx 라이브러리 기본 Word 기능을 실제로 눌러 확인: 확대 · 바꾸기(모두) · 하이퍼링크 · 번호 목록 + Tab 수준 · 표 셀 병합/분할 · 목차 · 눈금자 들여쓰기 · 변경 추적(제안) · 메모 · 도형 크기 조절 → 저장 XML
import { open, stop } from "./lib.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const t = await open("t.docx"); const p = t.page; await p.waitForTimeout(1500);
const doc = (f, a) => p.evaluate(`(${f})(window.__fxDocx.view, ${JSON.stringify(a ?? null)})`);
const btn = (label) => p.locator(`.ep-root button[aria-label="${label}"], .ep-root button[title="${label}"]`).first();

// 확대
{ const w0 = (await p.locator(".layout-page").first().boundingBox()).width;
  await btn("확대").click(); await p.waitForTimeout(500);
  const w1 = (await p.locator(".layout-page").first().boundingBox()).width;
  ok(w1 > w0 * 1.05, `확대 단추: 쪽 폭 ${Math.round(w0)} → ${Math.round(w1)}`);
  await btn("축소").click(); await p.waitForTimeout(500); }

// 모두 바꾸기
{ const n0 = await doc((v) => (v.state.doc.textContent.match(/열람실/g) || []).length);
  await p.getByText("세 서비스는 서로 다른 시간에 열린다").first().click();
  await p.keyboard.press("Control+h"); await p.waitForTimeout(300);
  await p.locator('input[placeholder="찾을 텍스트 입력..."]').fill("열람실"); await p.locator('input[placeholder="바꿀 텍스트 입력..."]').fill("열람실EMB");
  await p.locator('[role="dialog"] button', { hasText: "모두 바꾸기" }).click(); await p.waitForTimeout(500);
  const n1 = await doc((v) => (v.state.doc.textContent.match(/열람실EMB/g) || []).length);
  ok(n0 > 1 && n1 === n0, `찾기·바꾸기: 「열람실」 ${n0}곳 모두 바꿈`);
  await p.locator(".docx-find-replace-dialog-header button").last().click(); await p.waitForTimeout(300);
  ok(await p.locator(".docx-find-replace-dialog-overlay").count() === 0, "찾기 창 닫기"); }

// 하이퍼링크(Ctrl+K)
{ const a = await doc((v) => { let at = -1; v.state.doc.descendants((x, pos) => { if (at < 0 && x.isText && x.text.includes("2026-09-07")) at = pos + x.text.indexOf("2026-09-07"); }); const S = v.state.selection.constructor; v.dispatch(v.state.tr.setSelection(S.create(v.state.doc, at, at + 10))); v.focus(); return at; });
  await p.keyboard.press("Control+k"); await p.waitForTimeout(300);
  await p.locator('input[placeholder="https://example.com"]').fill("https://fraxgen.com/doc");
  await p.locator('[role="dialog"] button', { hasText: /^삽입$/ }).click(); await p.waitForTimeout(400);
  const href = await doc((v, a) => { const m = v.state.doc.resolve(a + 2).marks().find((k) => k.type.name === "hyperlink"); return m && m.attrs.href; }, a);
  ok(href === "https://fraxgen.com/doc", "하이퍼링크 넣기(Ctrl+K) " + href); }

// 번호 목록 + Tab 으로 수준 내리기
{ await p.getByText("세 서비스는 서로 다른 시간에 열린다").first().click(); await p.keyboard.press("End"); await p.keyboard.press("Enter");
  await p.keyboard.type("목록 첫째"); await btn("번호 매기기 목록").click(); await p.waitForTimeout(200);
  await p.keyboard.press("Enter"); await p.keyboard.type("목록 둘째"); await p.keyboard.press("Home"); await p.keyboard.press("Tab"); await p.waitForTimeout(300);
  const r = await doc((v) => { const o = {}; v.state.doc.descendants((n) => { const m = n.type.name === "paragraph" && /목록 (첫째|둘째)/.exec(n.textContent); if (m) o["목록 " + m[1]] = n.attrs.numPr; }); return o; });
  ok(r["목록 첫째"] && r["목록 둘째"] && (r["목록 첫째"].ilvl || 0) === 0 && r["목록 둘째"].ilvl === 1 && r["목록 둘째"].numId === r["목록 첫째"].numId, "번호 목록 · Tab 으로 2수준 " + JSON.stringify(r)); }

// 표: 두 칸 끌어 고르기 → 우클릭 「셀 병합」 → 「셀 분할」 메뉴로 되돌릴 수 있음
{ await p.getByText("전자책 단말 E-7").first().scrollIntoViewIfNeeded(); await p.waitForTimeout(300);   // 장비 표는 2쪽에 있다
  const a = await p.getByText("전자책 단말 E-7").first().boundingBox(), b = await p.getByText("3.5GB").first().boundingBox();
  await p.mouse.move(a.x + 5, a.y + 5); await p.mouse.down(); await p.mouse.move(b.x + 5, b.y + 5, { steps: 8 }); await p.mouse.up(); await p.waitForTimeout(300);
  ok(await doc((v) => v.state.selection.toJSON().type === "cell"), "표 칸 두 개를 끌어 고름");
  await p.mouse.click(b.x + 5, b.y + 5, { button: "right" }); await p.waitForTimeout(300);
  await p.locator('[role="menu"] >> text=셀 병합').first().click(); await p.waitForTimeout(500);
  const span = await doc((v) => { let o = 0; v.state.doc.descendants((n) => { if (!o && (n.type.name === "tableCell" || n.type.name === "tableHeader") && n.textContent.includes("전자책 단말 E-7")) o = n.attrs.colspan; }); return o; });
  ok(span === 2, "셀 병합 → 두 칸이 한 칸(colspan 2)"); }

// 목차: 제목 문단에 「제목 1」(한국어 Word 스타일 ID "1") → 삽입 ▸ 목차
{ await p.getByText("2. 자료 목록").first().click();
  await p.locator('.ep-root button[aria-label="단락 스타일 선택"]').click(); await p.waitForTimeout(300);
  await p.locator('[role="option"]', { hasText: /^제목 1$/ }).first().click(); await p.waitForTimeout(400);
  await p.getByText("1. 대출 흐름").first().click();
  await p.locator('.ep-root button[aria-label="단락 스타일 선택"]').click(); await p.waitForTimeout(300);
  await p.locator('[role="option"]', { hasText: /^제목 1$/ }).first().click(); await p.waitForTimeout(400);
  ok(await doc((v) => v.state.selection.$from.parent.attrs.styleId) === "1", "스타일 목록에서 「제목 1」 적용");
  await p.getByText("솔숲 도서관 운영 보고서").first().click(); await p.keyboard.press("End"); await p.keyboard.press("Enter");
  await p.getByRole("button", { name: "삽입", exact: true }).click(); await p.waitForTimeout(200);
  await p.locator("button", { hasText: /^목차$/ }).first().click(); await p.waitForTimeout(800);
  const toc = await doc((v) => { const o = []; v.state.doc.descendants((n) => { if (n.type.name === "paragraph" && /^TOC/.test(n.attrs.styleId || "")) o.push(n.attrs.styleId + ":" + n.textContent); }); return o; });
  ok(toc.includes("TOCHeading:목차") && toc.some((x) => x.startsWith("TOC1:1. 대출 흐름")), "목차 넣기(제목 1 → TOC1 링크) " + JSON.stringify(toc));
  // 쪽 번호: 편집기 쪽 배치에서 제목이 놓인 쪽(화면에서 직접 찾은 값)과 같다 · 점선 채움 오른쪽 탭
  const pageOf = (txt) => p.evaluate((txt) => { const pgs = [...document.querySelectorAll(".layout-page:not(.fxd-endpage)")]; let k = 0; pgs.forEach((pg, i) => { if ([...pg.querySelectorAll(".layout-page-content .layout-paragraph")].some((e) => e.textContent.startsWith(txt) && !e.querySelector(".layout-run-tab"))) k = i + 1; }); return k; }, txt);   // 목차 줄(탭 있음)은 빼고 본문 제목
  const tocRows = () => doc((v) => { const o = []; v.state.doc.descendants((n) => { if (n.type.name === "paragraph" && /^TOC\d/.test(n.attrs.styleId || "")) { const parts = []; n.forEach((c) => parts.push(c.type.name === "tab" ? "\t" : c.text || "")); o.push({ text: parts.join(""), tabs: n.attrs.tabs }); } }); return o; });
  await p.waitForTimeout(1500);
  let rows = await tocRows(); const pg1 = await pageOf("1. 대출 흐름"), pg2 = await pageOf("2. 자료 목록");
  ok(rows.length === 2 && rows[0].text === `1. 대출 흐름\t${pg1}` && rows[1].text.startsWith("2. 자료 목록") && rows[1].text.endsWith(`\t${pg2}`) && pg2 > pg1, `목차에 쪽 번호(쪽 배치대로) ${JSON.stringify(rows.map((r) => r.text))} / 화면 ${pg1}·${pg2}`);
  ok(rows.every((r) => (r.tabs || []).some((t) => t.alignment === "right" && t.leader === "dot" && t.position > 8000)), "점선 채움 + 오른쪽 맞춤 탭 " + JSON.stringify(rows[0].tabs));
  const lead = await p.evaluate(() => { const e = [...document.querySelectorAll(".layout-page .layout-run-tab")].find((x) => x.closest(".layout-paragraph")?.textContent.includes("대출 흐름")); return e ? { w: e.getBoundingClientRect().width, t: e.textContent + getComputedStyle(e).backgroundImage + getComputedStyle(e).borderBottomStyle } : null; });
  ok(lead && lead.w > 200, "화면: 제목 뒤 탭이 오른쪽 끝까지(점선 채움) " + JSON.stringify(lead));
  await t.shot("out/docx-toc.png");
  // 제목 2 를 다음 쪽으로 밀고 「목차 업데이트」 → 번호가 따라 바뀜
  await p.getByText("2. 자료 목록").first().click(); await p.keyboard.press("Home");
  for (let i = 0; i < 40; i++) await p.keyboard.press("Enter");
  await p.waitForTimeout(1200);
  const pg2b = await pageOf("2. 자료 목록");
  await p.locator(".fxd-extra .fxd-btn", { hasText: "도구" }).click(); await p.locator(".fxd-tocupdate").click(); await p.waitForTimeout(2500);
  rows = await tocRows();
  ok(pg2b > pg2 && rows[1].text.endsWith(`\t${pg2b}`), `「목차 업데이트」 → 밀린 제목의 쪽 ${pg2} → ${pg2b}: ${rows[1].text}`);
  for (let i = 0; i < 40; i++) await p.keyboard.press("Backspace");
  await p.waitForTimeout(1200); await p.keyboard.press("F9"); await p.waitForTimeout(2500);
  rows = await tocRows();
  ok(rows[1].text.endsWith(`\t${await pageOf("2. 자료 목록")}`), "F9 로도 목차 업데이트: " + rows[1].text); }

// 눈금자 왼쪽 들여쓰기 끌기
{ await p.getByText("세 서비스는 서로 다른 시간에 열린다").first().click();
  const before = await doc((v) => v.state.selection.$from.parent.attrs.indentLeft || 0);
  const h = await p.locator(".docx-ruler-indent[aria-label='왼쪽 들여쓰기'], [aria-label='왼쪽 들여쓰기']").first().boundingBox();
  await p.mouse.move(h.x + h.width / 2, h.y + h.height / 2); await p.mouse.down(); await p.mouse.move(h.x + h.width / 2 + 60, h.y + h.height / 2, { steps: 8 }); await p.mouse.up(); await p.waitForTimeout(400);
  const after = await doc((v) => v.state.selection.$from.parent.attrs.indentLeft || 0);
  ok(after > before + 300, `눈금자로 왼쪽 들여쓰기 ${before} → ${after} twips`); }

// 변경 추적: 편집 모드 ▸ 제안 → 친 글이 삽입 표시
{ const modeBtn = p.locator('.ep-root button[title*="Ctrl+Shift+E"]').first();
  await modeBtn.click(); await p.waitForTimeout(300);
  const sug = p.locator("span", { hasText: /^제안$/ }).first();
  ok(await sug.count() === 1, "편집 모드 목록에 「제안」(변경 추적)");
  await sug.click(); await p.waitForTimeout(300);
  await p.getByText("세 서비스는 서로 다른 시간에 열린다").first().click(); await p.keyboard.press("End"); await p.keyboard.type(" 추적글"); await p.waitForTimeout(400);
  const ins = await doc((v) => { let o = false; v.state.doc.descendants((n) => { if (n.isText && n.text.includes("추적글") && n.marks.some((m) => m.type.name === "insertion")) o = true; }); return o; });
  ok(ins, "제안 모드에서 친 글에 삽입 표시");
  await modeBtn.click(); await p.waitForTimeout(300); await p.locator("span", { hasText: /^편집$/ }).first().click(); await p.waitForTimeout(200); }

// 메모: 글을 고르면 오른쪽 여백에 뜨는 「메모 추가」 단추 → 입력 → 등록
{ await doc((v) => { let at = -1; v.state.doc.descendants((x, pos) => { if (at < 0 && x.isText && x.text.includes("검색과 대출은")) at = pos + x.text.indexOf("검색과 대출은"); }); const S = v.state.selection.constructor; v.dispatch(v.state.tr.setSelection(S.create(v.state.doc, at, at + 6))); v.focus(); });
  await p.waitForTimeout(500);
  const add = await p.evaluate(() => { const b = [...document.querySelectorAll(".ep-root button")].find((b) => b.offsetParent && !b.closest("[role=toolbar]") && !b.innerText.trim() && b.getBoundingClientRect().x > 900); if (!b) return null; const r = b.getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; });
  ok(!!add, "글을 고르면 「메모 추가」 단추");
  if (add) await p.mouse.click(add.x, add.y); await p.waitForTimeout(500);
  const ta = p.locator("textarea:visible").first();
  ok(await ta.count() === 1, "메모 입력 칸");
  await ta.fill("시험 메모입니다"); await p.waitForTimeout(200);
  const send = p.locator("button:visible", { hasText: /^(댓글|메모|추가|저장|게시|확인)/ }).last();
  if (await send.count()) await send.click(); else await p.keyboard.press("Control+Enter");
  await p.waitForTimeout(600);
  ok(await doc((v) => { let o = false; v.state.doc.descendants((n) => { if (n.isText && n.marks.some((m) => m.type.name === "comment")) o = true; }); return o; }), "메모 표시가 글에 붙음"); }

// 도형 크기 조절(모서리 손잡이)
{ await p.keyboard.press("Control+End"); await p.keyboard.press("Enter");
  await p.locator(".fxd-extra button", { hasText: "도형" }).click(); await p.locator('.fxd-shape[title="사각형"]').click(); await p.waitForTimeout(500);
  const im = p.locator('img[alt="rect"]').last(); await im.scrollIntoViewIfNeeded(); await p.waitForTimeout(300); const b = await im.boundingBox(); await p.mouse.click(b.x + b.width / 2, b.y + b.height / 2); await p.waitForTimeout(400);
  const se = await p.evaluate(() => { const e = [...document.querySelectorAll("body *")].find((e) => (e.dataset.handle === "se" || e.dataset.position === "se") && e.getBoundingClientRect().width > 0); if (!e) return null; const r = e.getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; });
  ok(!!se, "도형을 고르면 크기 손잡이(오른쪽 아래)");
  if (se) { await p.mouse.move(se.x, se.y); await p.mouse.down(); await p.mouse.move(se.x + 60, se.y + 40, { steps: 8 }); await p.mouse.up(); await p.waitForTimeout(500); }
  const w = await doc((v) => { let o = null; v.state.doc.descendants((n) => { if (n.type.name === "shape" && n.attrs.shapeType === "rect") o = [n.attrs.width, n.attrs.height]; }); return o; });
  ok(w && w[0] > 150 && w[1] > 100, "모서리를 끌어 도형 크기 바꿈 " + JSON.stringify(w)); }

const buf = await t.save("out/docx-word.docx"); const z = await JSZip.loadAsync(buf);
const x = await z.file("word/document.xml").async("string"), rels = await z.file("word/_rels/document.xml.rels").async("string");
ok(/<w:hyperlink [^>]*r:id="[^"]+"/.test(x) && rels.includes("https://fraxgen.com/doc"), "저장: 하이퍼링크 · 관계");
ok(/<w:gridSpan w:val="2"\/>/.test(x), "저장: 셀 병합 gridSpan 2");
ok(/<w:ilvl w:val="1"\/>/.test(x), "저장: 목록 2수준 ilvl 1");
ok(/<w:instrText[^>]*> TOC \\o "1-9"[^<]*<\/w:instrText>/.test(x) && /<w:fldChar w:fldCharType="separate"\/>/.test(x), "저장: 목차가 TOC 필드(Word 필드 업데이트 가능)");
{ const tp = (x.match(/<w:p\b(?:(?!<\/w:p>)[\s\S])*?<w:pStyle w:val="TOC1"\/>[\s\S]*?<\/w:p>/g) || []);
  ok(tp.length === 2 && tp.every((q) => /<w:tab (?=[^>]*w:val="right")(?=[^>]*w:leader="dot")(?=[^>]*w:pos="\d+")[^>]*\/>/.test(q) && /<w:tab\/>[\s\S]*?<w:t[^>]*>\d+<\/w:t>/.test(q) && /w:anchor="_Toc\d+"/.test(q)), "저장: 목차 줄마다 점선 탭 · 쪽 번호 · 책갈피 링크 " + (tp[0] || "").slice(0, 400)); }
ok(/<w:ins [^>]*>[\s\S]{0,300}추적글/.test(x), "저장: 변경 추적 w:ins");
ok(!!z.file("word/comments.xml") && (await z.file("word/comments.xml").async("string")).includes("시험 메모입니다") && /<w:commentRangeStart/.test(x), "저장: 메모 comments.xml");
ok(/열람실EMB/.test(x), "저장: 바꾼 글");
ok(t.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0 " + t.errors.join("|").slice(0, 300));
await t.close(); stop();
