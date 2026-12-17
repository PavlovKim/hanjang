// docx 수식(OMML): 기존 수식이 수식 모양으로 보임 → 다른 곳 고쳐 저장해도 OMML 유지 → 「수식」으로 넣기(LaTeX·미리보기) → 두 번 눌러 고치기 → 저장 OMML → 검사기·LibreOffice
import { open, stop } from "./lib.mjs";
import { checkDocx } from "./ooxml-check.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import { execSync } from "node:child_process";
import fs from "node:fs";
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
execSync("node test/gen/make-math.mjs");
const t = await open("math.docx"); const p = t.page; await p.waitForTimeout(1800);
const runs = p.locator(".fx-mathrun");
ok(await runs.count() === 3, `기존 수식 3개가 수식으로 그려짐 (${await runs.count()})`);
ok(await p.locator(".fx-mathrun math mfrac").count() >= 1 && await p.locator(".fx-mathrun math msqrt").count() >= 1, "근의 공식: 분수·근호 모양");
const bb = await runs.nth(1).boundingBox(); ok(bb && bb.height > 28 && bb.width > 60, `가운데 수식 크기 ${bb && Math.round(bb.width)}×${bb && Math.round(bb.height)}`);
// 다른 곳만 고쳐 저장 → 원래 OMML 그대로
await p.getByText("2026-09-07").first().click(); await p.keyboard.press("End"); await p.keyboard.insertText(" 수식시험");
await p.waitForTimeout(300);
let x = await (await JSZip.loadAsync(await t.save("out/docx-math0.docx"))).file("word/document.xml").async("string");
ok((x.match(/<m:oMath>/g) || []).length === 3 && x.includes("-4ac") && x.includes("<m:degHide"), "다른 곳만 고쳐 저장해도 OMML 3개 그대로");
// 넣기
await p.getByText("수식시험").first().click(); await p.keyboard.press("End"); await p.keyboard.insertText(" 넣기: ");
await p.locator(".fxd-extra button", { hasText: "수식" }).click(); await p.waitForTimeout(300);
ok(await p.locator(".fxd-mathdlg").count() === 1, "수식 넣기 창 열림");
await p.locator(".fxd-mathdlg textarea").fill("\\frac{a}{b}+\\sqrt{x");
await p.waitForTimeout(200);
ok((await p.locator(".fxd-mathdlg .fxd-err").textContent()).includes("식 오류"), "잘못된 식은 오류 표시");
await p.locator(".fxd-mathdlg textarea").fill("\\sum_{i=1}^{n} i^2 = \\frac{n(n+1)(2n+1)}{6}");
await p.waitForTimeout(200);
ok(await p.locator(".fxd-mathdlg .fxd-mathprev math munderover, .fxd-mathdlg .fxd-mathprev math msubsup").count() >= 1, "미리 보기에 합 기호");
await t.shot("out/docx-mathdlg.png");
await p.locator(".fxd-mathdlg button", { hasText: "확인" }).click(); await p.waitForTimeout(800);
ok(await runs.count() === 4, "넣은 수식이 쪽에 그려짐");
// 고치기: 문장 속 수식(E^2=mc^4, 넣은 수식 다음 두 번째) 두 번 누르기
await runs.nth(1).dblclick(); await p.waitForTimeout(300);
const tex0 = await p.locator(".fxd-mathdlg textarea").inputValue();
ok(/E\^\{?2\}?/.test(tex0) && /c\^\{?4\}?/.test(tex0), "두 번 누르면 기존 식이 LaTeX 로: " + tex0);
await p.locator(".fxd-mathdlg textarea").fill("E=mc^2");
await p.locator(".fxd-mathdlg button", { hasText: "확인" }).click(); await p.waitForTimeout(800);
// 수식 글자 크기: 첫 수식에 20pt 표시를 걸면 더 크게 그려지고, OMML m:r/w:rPr/w:sz 로 저장되며, 다시 열어도 남는다
const h0 = (await runs.nth(0).boundingBox()).height;
await p.evaluate(() => { const v = window.__fxDocx.view; let at = -1, n0; v.state.doc.descendants((n, pos) => { if (at < 0 && n.type.name === "math") { at = pos; n0 = n; } }); v.dispatch(v.state.tr.addMark(at, at + n0.nodeSize, v.state.schema.marks.fontSize.create({ size: 40, sizeCs: 40 }))); });
await p.waitForTimeout(800);
const h1 = (await runs.nth(0).boundingBox()).height;
ok(h1 > h0 * 1.5, `수식 글자 크기 20pt → 더 크게 (${Math.round(h0)} → ${Math.round(h1)}px)`);
await t.shot("out/docx-math.png");
const buf = await t.save("out/docx-math.docx");
x = await (await JSZip.loadAsync(buf)).file("word/document.xml").async("string");
ok((x.match(/<m:oMath[ >]/g) || []).length === 4, "저장: 수식 4개");
ok(/<m:nary>[\s\S]*?<m:chr m:val="∑"\/>/.test(x), "저장: 새 합 수식이 m:nary(∑)");
ok(/<m:sSup>[\s\S]{0,300}<m:t>c<\/m:t>[\s\S]{0,200}<m:t>2<\/m:t>/.test(x) && !/<m:t>4<\/m:t><\/m:r><\/m:sup><\/m:sSup><\/m:oMath>/.test(x), "저장: 고친 식 E=mc²");
ok(/<m:r>(?:<m:rPr>[\s\S]*?<\/m:rPr>)?<w:rPr><w:sz w:val="40"\/><w:szCs w:val="40"\/><\/w:rPr><m:t>/.test(x), "저장: 수식 글자 크기 w:sz=40");
const r = await checkDocx(buf, { xsd: true });
ok(r.errors.filter((e) => /m:|OMML|oMath/i.test(e)).length === 0, "검사기: 수식 관련 오류 없음 " + r.errors.filter((e) => /m:|oMath/.test(e)).join(" / "));
ok(t.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0 " + t.errors.join("|"));
fs.copyFileSync("test/out/docx-math.docx", "test/samples/math-rt.docx");
{ const t2 = await open("math-rt.docx"); await t2.page.waitForTimeout(1500);
  const m = await t2.page.evaluate(() => { let o = null; window.__fxDocx.view.state.doc.descendants((n) => { if (!o && n.type.name === "math") o = n.marks.map((k) => k.type.name + ":" + k.attrs.size); }); return o; });
  const hh = (await t2.page.locator(".fx-mathrun").first().boundingBox()).height;
  ok(m && m.includes("fontSize:40") && Math.abs(hh - h1) < 3, `다시 열어도 수식 크기 ${JSON.stringify(m)} ${Math.round(hh)}px`);
  await t2.close(); fs.unlinkSync("test/samples/math-rt.docx"); }
// 수식 크기가 문단 스타일의 글자 크기(24pt)를 따른다 — 같은 수식이 11pt 문단보다 크게
{ const z = await JSZip.loadAsync(fs.readFileSync("test/samples/math.docx"));
  let st = await z.file("word/styles.xml").async("string");
  st = st.replace("</w:styles>", '<w:style w:type="paragraph" w:customStyle="1" w:styleId="FxBig"><w:name w:val="Fx Big"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="48"/><w:szCs w:val="48"/></w:rPr></w:style></w:styles>');
  z.file("word/styles.xml", st);
  let dx = await z.file("word/document.xml").async("string");
  const om = /<m:oMath>[\s\S]*?<\/m:oMath>/.exec(dx.slice(dx.indexOf("문장 속 수식")))[0];
  dx = dx.replace("<w:body>", `<w:body><w:p><w:r><w:t>큰 문단 </w:t></w:r>${om}</w:p><w:p><w:pPr><w:pStyle w:val="FxBig"/></w:pPr><w:r><w:t>큰 문단 </w:t></w:r>${om}</w:p>`);
  z.file("word/document.xml", dx);
  fs.writeFileSync("test/samples/math-sty.docx", await z.generateAsync({ type: "nodebuffer" }));
  const t3 = await open("math-sty.docx"); await t3.page.waitForTimeout(1500);
  const a = (await t3.page.locator(".fx-mathrun").nth(0).boundingBox()).height, b = (await t3.page.locator(".fx-mathrun").nth(1).boundingBox()).height;
  ok(b > a * 1.8, `문단 스타일 24pt 의 수식이 11pt 문단보다 크게 (${Math.round(a)} → ${Math.round(b)}px)`);
  const fs1 = await t3.page.locator(".fx-mathrun .fx-math").nth(1).evaluate((e) => e.style.fontSize);
  ok(fs1 === "32px", "24pt 문단 수식 글자 크기 32px: " + fs1);
  await t3.close(); fs.unlinkSync("test/samples/math-sty.docx"); }
await t.close(); stop();
execSync("cd test/out && rm -rf lo-math && mkdir lo-math && soffice -env:UserInstallation=file:///tmp/claude-1000/lo-math --headless --convert-to pdf --outdir lo-math docx-math.docx >/dev/null 2>&1 && pdftoppm -png -r 70 -f 1 -l 1 lo-math/docx-math.pdf lo-math/p");
const txt = execSync("pdftotext -f 1 -l 1 test/out/lo-math/docx-math.pdf -").toString();
ok(/4ac/.test(txt.replace(/\s/g, "")) && /∑|∑/.test(txt), "LibreOffice 에서 수식 글자(4ac·∑)가 나옴");
