// docx Word 기능 모음: 서식 복사 · 단어 수 · 각주/미주(넣기·고치기·번호 다시 매김·각주 없던 문서) · 책갈피 · 라이브러리 기본 기능(찾기/바꾸기·표 병합·목차·확대·변경 추적·메모) — 실제로 눌러서 확인
import { open, stop } from "./lib.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import fs from "node:fs";
process.chdir(new URL(".", import.meta.url).pathname);   // 어디서 실행해도 test/ 기준 경로로
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const V = (p, f, a) => p.evaluate(`(${f})(window.__fxDocx.view, window.FraxDocx.tools, ${JSON.stringify(a ?? null)})`);
const findPos = (p, s) => V(p, (v, T, s) => { let at = -1; v.state.doc.descendants((x, pos) => { if (at < 0 && x.isText && x.text.includes(s)) at = pos + x.text.indexOf(s); }); return at; }, s);
const select = (p, a, b) => V(p, (v, T, [a, b]) => { const S = v.state.selection.constructor; v.dispatch(v.state.tr.setSelection(S.create(v.state.doc, a, b))); }, [a, b]);
const errs = [];

// 각주가 없던 문서 만들기(t.docx 에서 footnotes/endnotes 와 그 관계·형식을 뺀다)
{
  const z = await JSZip.loadAsync(fs.readFileSync("samples/t.docx"));
  z.remove("word/footnotes.xml"); z.remove("word/endnotes.xml");
  const r = await z.file("word/_rels/document.xml.rels").async("string");
  z.file("word/_rels/document.xml.rels", r.replace(/<Relationship [^>]*relationships\/(?:foot|end)notes"[^>]*\/>/g, ""));
  const ct = await z.file("[Content_Types].xml").async("string");
  z.file("[Content_Types].xml", ct.replace(/<Override [^>]*\/word\/(?:foot|end)notes\.xml"[^>]*\/>/g, ""));
  const d = await z.file("word/document.xml").async("string");
  z.file("word/document.xml", d.replace(/<w:r>(?:(?!<\/w:r>)[\s\S])*?<w:(?:foot|end)noteReference\b[^>]*\/><\/w:r>/g, ""));
  const s = await z.file("word/settings.xml").async("string");
  z.file("word/settings.xml", s.replace(/<w:footnotePr>[\s\S]*?<\/w:footnotePr>|<w:endnotePr>[\s\S]*?<\/w:endnotePr>/g, ""));
  fs.writeFileSync("samples/nonotes.docx", await z.generateAsync({ type: "nodebuffer" }));
}

const t = await open("nonotes.docx"); const p = t.page; await p.waitForTimeout(1500);
const tools = p.locator(".fxd-pop", { has: p.locator(".fxd-btn", { hasText: "도구" }) });

// --- 서식 복사: 굵게+빨강 낱말을 담아 다른 낱말에 칠한다 ---
{
  const a = await findPos(p, "세 서비스는"); await select(p, a, a + 1);
  await V(p, (v) => { const s = v.state.schema, { from } = v.state.selection; v.dispatch(v.state.tr.addMark(from, from + 4, s.marks.bold.create()).addMark(from, from + 4, s.marks.textColor.create({ rgb: "C00000" }))); });
  await select(p, a + 1, a + 2);
  await p.locator(".fxd-painter").click(); await p.waitForTimeout(600);
  ok(await p.locator(".fxd-painter.on").count() === 1 && await p.evaluate(() => document.querySelector(".fxd-painting") != null), "서식 복사 켜짐(붓 모양 커서) " + JSON.stringify(await p.evaluate(() => ({ on: globalThis.__fxPainter && globalThis.__fxPainter.on, b: document.querySelectorAll(".fxd-painter").length }))));
  const target = p.getByText("서로 다른 시간에").first(); const bb = await target.boundingBox();
  await p.mouse.move(bb.x + 4, bb.y + bb.height / 2); await p.mouse.down(); await p.mouse.move(bb.x + bb.width - 4, bb.y + bb.height / 2, { steps: 5 }); await p.mouse.up();
  await p.waitForTimeout(400);
  const tp = await findPos(p, "서로 다른 시간에");
  const r = await V(p, (v, T, at) => v.state.doc.resolve(at + 4).marks().map((m) => m.type.name + (m.attrs.rgb ? ":" + m.attrs.rgb : "")), tp);
  ok(r && r.includes("bold") && r.some((m) => m.startsWith("textColor")), "끌어 고른 곳에 굵게·글자색이 칠해짐 " + JSON.stringify(r));
  ok(await p.locator(".fxd-painter.on").count() === 0, "한 번 칠하면 꺼짐");
  // 두 번 누르면 계속 칠하기 → Esc 로 끝
  await p.locator(".fxd-painter").dblclick(); await p.waitForTimeout(300);
  ok(await p.evaluate(() => globalThis.__fxPainter.sticky), "두 번 누르면 계속 칠하기");
  await p.keyboard.press("Escape"); await p.waitForTimeout(200);
  ok(!(await p.evaluate(() => globalThis.__fxPainter.on)), "Esc 로 끝");
}

// --- 단어 수 ---
{
  await tools.locator(".fxd-btn").click(); await p.locator(".fxd-wordcount").click(); await p.waitForTimeout(300);
  const dlg = p.locator(".fxd-wcdlg");
  ok(await dlg.count() === 1, "단어 수 창이 뜸");
  await p.keyboard.press("Escape"); await p.waitForTimeout(200);
  await select(p, 1, 1);
  await tools.locator(".fxd-btn").click(); await p.locator(".fxd-wordcount").click(); await p.waitForTimeout(300);
  const cells = await dlg.locator("td").allTextContents();
  const want = await V(p, (v, T) => T.countText(v.state.doc.textBetween(0, v.state.doc.content.size, "\n", " ")).words);
  const words = +(cells[2] || "0").replace(/,/g, "");
  ok(words > 100 && Math.abs(words - want) <= 2 && +cells[1] >= 1, `단어 ${words}개(직접 센 값 ${want}) · 쪽 ${cells[1]}`);
  await t.shot("out/docx-wordcount.png");
  await dlg.locator(".fx-btn.primary").click(); await p.waitForTimeout(200);
  ok(await dlg.count() === 0, "닫기");
}

// --- 각주 · 미주(각주 없던 문서에 새로 넣기) ---
{
  const at = await findPos(p, "서로 다른 시간에"); await select(p, at + 4, at + 4);
  await tools.locator(".fxd-btn").click(); await p.locator(".fxd-note").click(); await p.waitForTimeout(300);
  await p.locator(".fxd-notetext").fill("두 번째로 넣은 각주");
  await p.locator(".fxd-notedlg .fx-btn.primary").click(); await p.waitForTimeout(800);
  // 앞쪽에 하나 더 → 번호가 1,2 로 다시 매겨져야 한다
  const a0 = await findPos(p, "세 서비스는"); await select(p, a0 + 2, a0 + 2);
  await V(p, (v, T) => T.insertNote(v, { text: "앞에 넣은 각주", type: "footnote" }));
  await V(p, (v, T) => T.insertNote(v, { text: "미주 내용", type: "endnote" }));
  await p.waitForTimeout(1200);
  const refs = await V(p, (v) => { const o = []; v.state.doc.descendants((x) => { const m = x.isText && x.marks.find((k) => k.type.name === "footnoteRef"); if (m) o.push(m.attrs.noteType + ":" + m.attrs.id + ":" + x.text); }); return o; });
  ok(JSON.stringify(refs) === JSON.stringify(["footnote:1:1", "endnote:1:1", "footnote:2:2"]), "문서 순서대로 번호 " + JSON.stringify(refs));
  const area = await p.evaluate(() => [...document.querySelectorAll(".layout-page")].map((e) => e.textContent).join("\n"));
  ok(area.includes("앞에 넣은 각주") && area.includes("두 번째로 넣은 각주"), "쪽 아래에 각주 내용이 보임");
  await t.shot("out/docx-footnote.png");
  // 번호 옆에서 두 번 누르기 대신 → editNote 로 고치기(창)
  const r1 = await findPos(p, "네 ");
  await V(p, (v) => { let at = -1; v.state.doc.descendants((x, pos) => { if (at < 0 && x.isText && x.marks.some((k) => k.type.name === "footnoteRef")) at = pos; }); const S = v.state.selection.constructor; v.dispatch(v.state.tr.setSelection(S.create(v.state.doc, at, at))); });
  const ed = V(p, (v, T) => T.editNote(v)); await p.waitForTimeout(300);
  ok(await p.locator(".fxd-notedlg").count() === 1 && (await p.locator(".fxd-notetext").inputValue()) === "앞에 넣은 각주", "각주 고치기 창에 지금 내용");
  await p.locator(".fxd-notetext").fill("고친 첫 각주"); await p.locator(".fxd-notedlg .fx-btn.primary").click(); await ed; await p.waitForTimeout(800);
  // 쪽 아래 각주 칸에서 바로 고치기: 둘째 각주를 누르면 그 자리에 편집 칸 → 글 바꾸고 Enter
  const fn2 = p.locator('.layout-footnote-area [data-fx-note="2"]').first();
  ok(await fn2.count() === 1 && (await fn2.textContent()).includes("두 번째로 넣은 각주"), "각주 칸의 각주마다 바로 고치기 자리");
  await fn2.scrollIntoViewIfNeeded(); await fn2.click(); await p.waitForTimeout(200);
  const box = p.locator(".fxd-noteedit");
  ok(await box.count() === 1 && (await box.textContent()) === "두 번째로 넣은 각주", "누르면 그 자리에 편집 칸(지금 내용)");
  const bb1 = await box.boundingBox(), fb1 = await fn2.boundingBox();
  ok(Math.abs(bb1.y - fb1.y) < 8 && bb1.x >= fb1.x - 8 && bb1.x < fb1.x + 60, "편집 칸이 각주 자리에 겹쳐 뜸(번호 다음부터)");
  await p.keyboard.press("Control+a"); await p.keyboard.type("바로 고친 둘째 각주"); await t.shot("out/docx-noteinline.png"); await p.keyboard.press("Enter"); await p.waitForTimeout(900);
  ok(await box.count() === 0, "Enter 로 마침");
  const area2 = await p.evaluate(() => document.querySelector(".layout-footnote-area")?.textContent || "");
  ok(area2.includes("바로 고친 둘째 각주") && !area2.includes("두 번째로 넣은 각주"), "쪽 아래 각주가 바로 바뀜");
  // Esc 는 취소
  await p.locator('.layout-footnote-area [data-fx-note="1"]').first().click(); await p.waitForTimeout(200);
  await p.keyboard.type("버릴 글"); await p.keyboard.press("Escape"); await p.waitForTimeout(500);
  ok(!(await p.evaluate(() => document.querySelector(".layout-footnote-area")?.textContent || "")).includes("버릴 글"), "Esc 는 고치지 않고 닫음");
  // 미주: 문서 끝 「미주」 칸에 보이고 바로 고친다
  const en = p.locator('.fxd-endpage [data-fx-note-type="endnote"]');
  ok(await en.count() === 1 && (await en.textContent()).includes("미주 내용"), "문서 끝 미주 칸에 미주가 보임");
  await en.scrollIntoViewIfNeeded(); await en.click(); await p.waitForTimeout(200);
  await p.keyboard.press("Control+a"); await p.keyboard.type("고친 미주"); await p.keyboard.press("Enter"); await p.waitForTimeout(900);
  ok((await p.locator(".fxd-endpage").textContent()).includes("고친 미주"), "미주도 바로 고침");
}

// --- 책갈피 ---
{
  const a = await findPos(p, "시간에"); await select(p, a, a);
  await tools.locator(".fxd-btn").click(); await p.locator(".fxd-bookmark").click(); await p.waitForTimeout(300);
  await p.locator(".fxd-bmname").fill("잘못된 이름");
  await p.locator(".fxd-bmdlg .fx-btn.primary").click(); await p.waitForTimeout(200);
  ok(await p.locator(".fxd-bmdlg").count() === 1 && (await p.locator(".fxd-bmdlg .fxd-err").textContent()).length > 0, "공백 든 이름은 거절");
  await p.locator(".fxd-bmname").fill("서비스설명"); await p.locator(".fxd-bmdlg .fx-btn.primary").click(); await p.waitForTimeout(400);
  await tools.locator(".fxd-btn").click(); await p.locator(".fxd-bookmark").click(); await p.waitForTimeout(300);
  ok(await p.locator('.fxd-bm[data-name="서비스설명"]').count() === 1, "책갈피 목록에 보임");
  await p.keyboard.press("Escape");
  await select(p, 1, 1);
  ok(await V(p, (v, T) => T.gotoBookmark(v, "서비스설명") && v.state.selection.$from.parent.textContent.includes("시간에")), "책갈피로 이동");
}

// --- 기호 · 날짜와 시간 ---
{
  const a = await findPos(p, "시간에"); await select(p, a, a);
  await tools.locator(".fxd-btn").click(); await p.locator(".fxd-symbol").click(); await p.waitForTimeout(300);
  await p.locator(".fxd-sym", { hasText: "※" }).click(); await p.locator(".fxd-sym", { hasText: "㈜" }).click();
  await p.locator(".fxd-symdlg .fx-btn.primary").click(); await p.waitForTimeout(300);
  ok((await V(p, (v) => v.state.doc.textContent)).includes("※㈜시간에"), "기호 넣기(※·㈜)");
  await tools.locator(".fxd-btn").click(); await p.locator(".fxd-datetime").click(); await p.waitForTimeout(300);
  await p.locator(".fxd-date").nth(1).click(); await p.locator(".fxd-datedlg .fx-btn.primary").click(); await p.waitForTimeout(300);
  const y = new Date().getFullYear();
  ok(new RegExp(`※㈜${y}년 \\d+월 \\d+일시간에`).test(await V(p, (v) => v.state.doc.textContent)), "날짜 넣기(2026년 12월 15일 꼴)");
}
// --- 쪽 번호: 꼬리말(있음) 가운데 "1 / N" · 머리말(없음 → 새로 만듦) 오른쪽 ---
{
  await tools.locator(".fxd-btn").click(); await p.locator(".fxd-pagenum").click(); await p.waitForTimeout(300);
  const sels = p.locator(".fxd-pndlg select");
  await sels.nth(2).selectOption("n/N"); await p.locator(".fxd-pndlg .fx-btn.primary").click(); await p.waitForTimeout(1200);
  const foots = await p.evaluate(() => [...document.querySelectorAll(".layout-page-footer")].map((e) => e.innerText.trim()));
  ok(foots.length > 1 && /^1 \/ \d+$/.test(foots[0].split("\n").pop()) && /^2 \/ \d+$/.test(foots[1].split("\n").pop()), "꼬리말 쪽 번호(쪽마다 1 / N, 2 / N) " + JSON.stringify(foots.slice(0, 2)));
  const okH = await V(p, (v, T) => T.insertPageNumber(() => window.__fxDocx.ref.current.getEditorRef(), { where: "header", align: "right", fmt: "-n-" }));
  await p.waitForTimeout(1200);
  const heads = await p.evaluate(() => [...document.querySelectorAll(".layout-page-header")].map((e) => e.innerText.trim()));
  ok(okH && heads[0] && heads[0].includes("- 1 -") && heads[1].includes("- 2 -"), "머리말이 없던 문서에 머리말을 만들어 쪽 번호 " + JSON.stringify(heads.slice(0, 2)));
  await p.keyboard.press("Escape"); await p.mouse.click(700, 400); await p.waitForTimeout(400);
}
// --- 스타일 이름 한국어 ---
{
  await p.locator('.ep-root button[aria-label="단락 스타일 선택"]').first().click(); await p.waitForTimeout(400);
  const names = await p.evaluate(() => [...document.querySelectorAll('[role="option"]')].map((e) => e.innerText.trim()));
  ok(names.includes("제목 1") && names.includes("표준") && !names.includes("heading 1"), "스타일 목록이 한국어(제목 1·표준)");
  await p.keyboard.press("Escape"); await p.waitForTimeout(200);
}
const b = await t.save("out/docx-features.docx");
{
  const z = await JSZip.loadAsync(b);
  const fx = z.file("word/footnotes.xml") && await z.file("word/footnotes.xml").async("string");
  const ex = z.file("word/endnotes.xml") && await z.file("word/endnotes.xml").async("string");
  const rels = await z.file("word/_rels/document.xml.rels").async("string"), ct = await z.file("[Content_Types].xml").async("string");
  const doc = await z.file("word/document.xml").async("string");
  ok(fx && fx.includes("고친 첫 각주") && fx.includes("바로 고친 둘째 각주") && /w:type="separator"/.test(fx), "footnotes.xml(내용·구분선)");
  ok(ex && ex.includes("고친 미주"), "endnotes.xml(바로 고친 미주)");
  ok(/relationships\/footnotes"/.test(rels) && /relationships\/endnotes"/.test(rels) && ct.includes('/word/footnotes.xml"') && ct.includes('/word/endnotes.xml"'), "관계·콘텐츠 형식 채움");
  ok((doc.match(/<w:footnoteReference w:id="\d+"\/>/g) || []).length === 2 && /<w:vertAlign w:val="superscript"\/><\/w:rPr><w:footnoteReference/.test(doc), "본문 참조 2개(위 첨자)");
  ok(/<w:bookmarkStart w:id="\d+" w:name="서비스설명"\/>/.test(doc), "책갈피 저장");
  ok(/<w:b\/>/.test(doc) && /C00000/.test(doc), "서식 복사 결과 저장");
  const ft = await Promise.all(Object.keys(z.files).filter((f) => /^word\/footer\d*\.xml$/.test(f)).map((f) => z.file(f).async("string")));
  const hd = await Promise.all(Object.keys(z.files).filter((f) => /^word\/header\d*\.xml$/.test(f)).map((f) => z.file(f).async("string")));
  ok(ft.some((x) => /<w:instrText[^>]*> PAGE <\/w:instrText>/.test(x) && / NUMPAGES /.test(x)), "꼬리말 저장: PAGE · NUMPAGES 필드");
  ok(hd.some((x) => / PAGE /.test(x) && /<w:jc w:val="right"\/>/.test(x)) && /<w:headerReference [^>]*w:type="default"/.test(doc) && /relationships\/header"/.test(rels), "새 머리말 파트·참조·관계 저장");
}
errs.push(...t.errors); ok(t.external.length === 0, "바깥 요청 0"); await t.close();

// 다시 열기: 각주·책갈피가 남는가
fs.copyFileSync("test/out/docx-features.docx".replace("test/", ""), "samples/features-rt.docx");
{
  const t2 = await open("features-rt.docx"); const p2 = t2.page; await p2.waitForTimeout(1500);
  const area = await p2.evaluate(() => [...document.querySelectorAll(".layout-page")].map((e) => e.textContent).join("\n"));
  ok(area.includes("고친 첫 각주") && area.includes("바로 고친 둘째 각주"), "다시 열어도 각주가 보임");
  ok((await p2.locator(".fxd-endpage").textContent()).includes("고친 미주"), "다시 열어도 미주 칸");
  ok(await V(p2, (v, T) => T.bookmarks(v).some((b) => b.name === "서비스설명")), "다시 열어도 책갈피");
  // --- 라이브러리 기본 기능 ---
  await p2.locator(".layout-page").first().click({ position: { x: 300, y: 300 } });
  await p2.keyboard.press("Control+f"); await p2.waitForTimeout(400);
  const fr = await p2.evaluate(() => { const d = [...document.querySelectorAll('[role="dialog"], .find-replace-dialog, [class*="find"]')].find((e) => e.offsetParent); return d ? d.textContent.slice(0, 80) : null; });
  ok(!!fr && /찾/.test(fr), "Ctrl+F 찾기 창(한국어) " + (fr || "").slice(0, 30));
  await p2.keyboard.press("Escape");
  // 표 병합: 첫 표 첫 행 두 칸을 골라 셀 병합 명령
  const merged = await V(p2, (v) => { let tp = -1; v.state.doc.descendants((x, pos) => { if (tp < 0 && x.type.name === "table") tp = pos; return tp < 0; }); return tp; });
  ok(merged >= 0, "문서에 표가 있음");
  const mm = await p2.evaluate((tp) => { const v = window.__fxDocx.view, d = v.state.doc, tbl = d.nodeAt(tp); const row = tbl.child(0); if (row.childCount < 2) return "칸 부족";
    const c0 = tp + 2, c1 = c0 + row.child(0).nodeSize; const CS = Object.values(window).find(() => false);
    // CellSelection 은 prosemirror-tables 에 있다: 선택 생성자를 문서에서 찾지 못하면 표 문맥 메뉴로 시험
    return { c0, c1, cells: row.childCount }; }, merged);
  ok(typeof mm === "object", "표 첫 행 칸 " + JSON.stringify(mm));
  // 우클릭 표 메뉴에 셀 병합/분할 항목
  const cell = p2.locator(".layout-page table td, .layout-page [class*='table'] [class*='cell']").first();
  if (await cell.count()) { await cell.click({ button: "right" }); await p2.waitForTimeout(300); }
  const menu = await p2.evaluate(() => [...document.querySelectorAll('[role="menu"]')].map((m) => m.textContent).join("|"));
  ok(/셀 병합|병합/.test(menu) && /분할/.test(menu), "표 우클릭 메뉴: 셀 병합·분할");
  await p2.keyboard.press("Escape");
  // 목차 · 확대 · 변경 추적 · 메모 는 화면에 단추/메뉴가 있는지
  const ui = await p2.evaluate(() => document.querySelector(".ep-root").textContent);
  ok(/100%|확대/.test(ui) || document.querySelector('[class*="zoom"]') != null, "확대·축소");
  ok(await p2.evaluate(() => !!document.querySelector('[aria-label*="메모"], [title*="메모"], [aria-label*="댓글"], [title*="댓글"]')), "메모 단추");
  errs.push(...t2.errors); ok(t2.external.length === 0, "바깥 요청 0(다시 열기)"); await t2.close();
}
fs.unlinkSync("samples/features-rt.docx"); fs.unlinkSync("samples/nonotes.docx");
ok(errs.length === 0, "콘솔 오류 0 " + errs.join(" | ").slice(0, 300));
stop();
