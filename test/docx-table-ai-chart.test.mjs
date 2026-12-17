// docx 표 + 「AI로 만들기…」·차트: 칸 범위를 골라 AI → 결과가 그 칸들에(표 밖 문단 아님) · 모자란 행은 표 아래로 늘림 · 실행 취소 한 번
//  · 커서 한 칸 바꾸기 · 표 안에서 「차트」 → 표 값이 미리 채워진 창 → 확인하면 표 바로 뒤에 차트
import { open, stop } from "./lib.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const t = await open("t.docx"); const p = t.page; await p.waitForTimeout(1500);
await p.evaluate(() => {
  window.__aiResult = "8권\t15일\n6권\t15일\n22권\t28일\n3권\t7일";
  window.__onMsg = (m) => {
    if (m.type !== "ai") return;
    const send = (x) => setTimeout(() => window.postMessage(x, "*"), 5);
    if (m.op === "state") send({ type: "aiReply", id: m.id, current: { provider: "x", model: "" }, providers: [{ id: "x", name: "가짜", ready: true }] });
    else if (m.op === "models") send({ type: "aiReply", id: m.id, models: [{ id: "", name: "기본" }] });
    else if (m.op === "gen") { window.__aiPrompt = m.prompt; window.__aiSystem = m.system; send({ type: "aiDelta", id: m.id, text: window.__aiResult }); setTimeout(() => window.postMessage({ type: "aiReply", id: m.id }, "*"), 30); }
    else send({ type: "aiReply", id: m.id });
  };
  // 시험 도우미: 셋째 표(회원 종류 …) 찾기 · 칸 위치 · 칸 글
  window.__tbl = () => { const v = window.__fxDocx.view; let at = -1; v.state.doc.descendants((n, pos) => { if (at < 0 && n.type.name === "table" && n.textContent.includes("회원 종류")) at = pos; return at < 0; }); return at; };
  window.__rows = () => { const v = window.__fxDocx.view, n = v.state.doc.nodeAt(window.__tbl()), rows = []; n.forEach((r) => { const c = []; r.forEach((x) => c.push(x.textContent)); rows.push(c); }); return rows; };
  window.__cellPos = (ri, ci) => { const v = window.__fxDocx.view, at = window.__tbl(), n = v.state.doc.nodeAt(at); let pos = at + 1; for (let i = 0; i < ri; i++) pos += n.child(i).nodeSize; pos += 1; const r = n.child(ri); for (let j = 0; j < ci; j++) pos += r.child(j).nodeSize; return pos; };
  window.__tablesCount = () => { let k = 0; window.__fxDocx.view.state.doc.descendants((n) => { if (n.type.name === "table") k++; }); return k; };
});
const before = await p.evaluate(() => ({ rows: window.__rows(), n: window.__tablesCount(), text: window.__fxDocx.view.state.doc.textContent }));
ok(before.rows.length === 4 && before.rows[1][1] === "7권", "견본 표: 4행, (1,1)=7권");
// 1) 칸 범위(1~3행 × 1~2열)를 고른다 → AI 창
await p.evaluate(() => {
  const v = window.__fxDocx.view, Sel = Object.getPrototypeOf(v.state.selection.constructor);
  v.dispatch(v.state.tr.setSelection(Sel.fromJSON(v.state.doc, { type: "cell", anchor: window.__cellPos(1, 1), head: window.__cellPos(3, 2) }))); v.focus();
});
const ad = await p.evaluate(() => { const a = window.Fx.aiAdapter(); return { kind: a.kind, sel: a.selection(), can: a.canReplace, type: window.__fxDocx.view.state.selection.toJSON().type }; });
ok(ad.type === "cell" && ad.kind === "cells" && ad.can, `칸 선택이면 kind cells (${ad.type}/${ad.kind})`);
ok(ad.sel === "[표 3행 × 2열]\n7권\t14일\n5권\t14일\n20권\t21일", "선택 = 고른 칸들의 탭 구분 글 " + JSON.stringify(ad.sel));
await p.evaluate(() => window.postMessage({ type: "aiOpen" }, "*")); await p.waitForTimeout(400);
ok(await p.locator(".fxai .fx-dlg").count() === 1, "AI 창 열림");
await p.locator(".fxai textarea").first().fill("값을 새로 지어 줘, 한 행 더");
await p.locator(".fxai button", { hasText: "만들기" }).click();
await p.waitForFunction(() => /3권\t7일/.test(document.querySelector(".fxai-out")?.value || ""), null, { timeout: 10000 });
const pr = await p.evaluate(() => ({ prompt: window.__aiPrompt, system: window.__aiSystem }));
ok(pr.prompt.includes("7권\t14일\n5권\t14일") && /고른 표 칸/.test(pr.system), "프롬프트에 칸 표 · 칸 규칙(system cells)");
await t.shot("out/docx-tableai-dlg.png");
await p.locator(".fxai-foot button", { hasText: /^선택 바꾸기$/ }).click(); await p.waitForTimeout(800);
ok(await p.locator(".fxai").count() === 0, "넣으면 창이 닫힘");
const after = await p.evaluate(() => ({ rows: window.__rows(), n: window.__tablesCount(), text: window.__fxDocx.view.state.doc.textContent }));
ok(after.rows.length === 5, `결과 4행 → 표가 한 행 늘어남 (${after.rows.length}행)`);
ok(JSON.stringify(after.rows.slice(1).map((r) => r.slice(1, 3))) === JSON.stringify([["8권", "15일"], ["6권", "15일"], ["22권", "28일"], ["3권", "7일"]]), "결과가 고른 칸에 들어감 " + JSON.stringify(after.rows));
ok(after.rows[1][0] === "일반" && after.rows[1][3] === "1회" && after.rows[4][0] === "" && after.rows[4][3] === "", "고르지 않은 칸은 그대로, 새 행 나머지는 빈칸");
ok(after.n === before.n && after.text.length - before.text.length < 20, "표 밖에 글·표가 따로 생기지 않음");
const fmt = await p.evaluate(() => { const v = window.__fxDocx.view, c0 = v.state.doc.nodeAt(window.__cellPos(1, 1)); let m = null; c0.descendants((n) => { if (n.isText && !m) m = n.marks.map((x) => x.type.name).join(","); }); return m; });
ok(fmt != null, "칸 글자 모양 유지(표시: " + fmt + ")");
await t.shot("out/docx-tableai.png");
await p.keyboard.press("Control+z"); await p.waitForTimeout(500);
const undo = await p.evaluate(() => window.__rows());
ok(JSON.stringify(undo) === JSON.stringify(before.rows), "실행 취소 한 번으로 표가 원래대로(행 수 포함)");
await p.keyboard.press("Control+y"); await p.waitForTimeout(500);
ok((await p.evaluate(() => window.__rows())).length === 5, "다시 실행");
// 2) 커서 한 칸: 칸 글 전체를 바꾸기 · 여러 줄 결과는 아래 칸으로
const one = await p.evaluate(() => {
  const v = window.__fxDocx.view, S = v.state.selection.constructor;
  v.dispatch(v.state.tr.setSelection(S.near(v.state.doc.resolve(window.__cellPos(2, 3) + 2)))); const a = window.Fx.aiAdapter();
  const r = { kind: a.kind, sel: a.selection(), can: a.canReplace };
  a.insert("매번 1회", { replace: true }); r.a = window.__rows()[2][3];
  a.insert("가\n나", { replace: true }); r.b = window.__rows().map((x) => x[3]);
  r.n = window.__tablesCount(); return r;
});
ok(one.kind === "cells" && one.sel === "1회" && one.can, "커서만 있으면 그 칸이 선택(1회)");
ok(one.a === "매번 1회", "한 칸 바꾸기");
ok(one.b[2] === "가" && one.b[3] === "나" && one.n === before.n, "여러 줄 결과는 아래 칸으로 " + JSON.stringify(one.b));
// 표 밖에서는 예전처럼 kind text
ok(await p.evaluate(() => { const v = window.__fxDocx.view; let at = -1; v.state.doc.descendants((n, pos) => { if (at < 0 && n.isText && n.text.includes("세 서비스는")) at = pos; }); const S = v.state.selection.constructor; v.dispatch(v.state.tr.setSelection(S.create(v.state.doc, at + 2))); return window.Fx.aiAdapter().kind === "text"; }), "표 밖이면 kind text");
// 3) 표 안 커서 → 「차트」 → 표 값이 미리 채워짐 → 확인 → 표 바로 뒤에 차트
await p.evaluate(() => { const v = window.__fxDocx.view, S = v.state.selection.constructor; v.dispatch(v.state.tr.setSelection(S.near(v.state.doc.resolve(window.__cellPos(1, 0) + 2)))); v.focus(); });
await p.evaluate(() => window.__fxDocx.view.focus());
await p.locator(".fxd-extra button", { hasText: "차트" }).click(); await p.waitForTimeout(500);
ok(await p.locator(".fx-dlg").count() === 1, "차트 넣기 창 열림");
const grid = await p.evaluate(() => [...document.querySelectorAll(".fx-dlg .fx-dlg-grid tr")].map((tr) => [...tr.children].map((c) => c.textContent)));
ok(JSON.stringify(grid[0]) === JSON.stringify(["", "대출 권수", "대출 기간", "연장"]), "머리 행 = 표 첫 행 " + JSON.stringify(grid[0]));
ok(grid.length === 5 && grid[1][0] === "일반" && grid[3][0] === "가족 회원", "항목 = 표 첫 열 " + JSON.stringify(grid.map((r) => r[0])));
await t.shot("out/docx-tablechart-dlg.png");
await p.locator(".fx-dlg button", { hasText: "확인" }).click(); await p.waitForTimeout(900);
ok(await p.locator('img[alt="fxchart:new-1"]').count() > 0, "차트 그려짐");
const place = await p.evaluate(() => { const v = window.__fxDocx.view, at = window.__tbl(), n = v.state.doc.nodeAt(at); const nx = v.state.doc.nodeAt(at + n.nodeSize); let img = false, inTbl = false; nx && nx.descendants((x) => { if (x.type.name === "image" && x.attrs.alt === "fxchart:new-1") img = true; }); n.descendants((x) => { if (x.type.name === "image") inTbl = true; }); return { next: nx && nx.type.name, img, inTbl }; });
ok(place.next === "paragraph" && place.img && !place.inTbl, "차트가 표 안이 아니라 표 바로 뒤 문단에 " + JSON.stringify(place));
await t.shot("out/docx-tablechart.png");
// 저장본: 표 칸 · 차트 데이터
const b = await t.save("out/docx-tableai.docx");
const z = await JSZip.loadAsync(b), xml = await z.file("word/document.xml").async("string");
ok(xml.includes("22권") && xml.includes("28일") && xml.includes("<c:chart "), "저장본에 바뀐 칸 · 차트");
const cf = Object.keys(z.files).filter((f) => /word\/charts\/chart\d+\.xml$/.test(f));
const cx = (await Promise.all(cf.map((f) => z.file(f).async("string")))).join("");
ok(cx.includes("대출 권수") && cx.includes("가족 회원"), "차트 파트에 표의 계열·항목 이름");
ok(t.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0 " + t.errors.join("|"));
await t.close(); stop();
