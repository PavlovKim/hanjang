// docx 쪽 설정: 파일 ▸ 페이지 설정 → 우리 대화 상자(cm) → 가로·여백·머리말 거리·2단 → 화면 반영 → 저장 sectPr → LibreOffice
import { open, stop } from "./lib.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import { execSync } from "node:child_process";
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };
const t = await open("t.docx"); const p = t.page; await p.waitForTimeout(1200);
await p.getByText("2026-09-07").first().click(); await p.keyboard.press("End"); await p.keyboard.insertText(" 쪽설정전입력");
await p.waitForTimeout(300);
const w0 = (await p.locator(".layout-page").first().boundingBox()).width;
await p.getByRole("button", { name: "파일", exact: true }).click(); await p.getByText("페이지 설정", { exact: true }).click(); await p.waitForTimeout(300);
ok(await p.locator(".fxd-pagesetup").count() === 1, "쪽 설정 대화 상자 열림");
const sel = p.locator(".fxd-pagesetup select").first();
ok(await sel.inputValue() === "Letter", "지금 용지를 Letter 로 알아봄(시료는 Letter)");
await sel.selectOption("A4");
await t.shot("out/docx-pagesetup.png");
const field = (lab) => p.locator(".fxd-pagesetup .fxd-row", { has: p.locator(".fxd-lab", { hasText: new RegExp(`^${lab}$`) }) }).locator("input,select").first();
await field("방향").selectOption("landscape");
for (const k of ["위쪽", "아래쪽", "왼쪽", "오른쪽"]) await field(k).fill("2");
await field("머리말").fill("1"); await field("단 수").fill("2"); await field("간격").fill("1");
await field("구분선").check();
await p.locator(".fxd-pagesetup button", { hasText: "적용" }).click(); await p.waitForTimeout(1200);
ok(await p.locator(".fxd-pagesetup").count() === 0, "적용하면 닫힘");
const w1 = (await p.locator(".layout-page").first().boundingBox()).width;
ok(w1 > w0 * 1.25, `화면 쪽이 가로로 (${Math.round(w0)} → ${Math.round(w1)}px)`);
await t.shot("out/docx-pagesetup2.png");
{ // 2단: 가운데 맞춤 제목이 1단 안에서 가운데(전에는 쪽 전체 폭 기준이라 옆 단과 겹쳤다)
  const r = await p.evaluate(() => { const pg = document.querySelector(".layout-page").getBoundingClientRect(); const sep = [...document.querySelectorAll(".layout-page div")].find((e) => e.style.width === "0.5px");
    const span = [...document.querySelectorAll(".layout-page span")].find((e) => e.textContent.includes("도서관 운영 보고서")); const b = span.getBoundingClientRect(); return { right: b.right, sep: sep && sep.getBoundingClientRect().left }; });
  ok(r.sep && r.right < r.sep, `2단: 제목이 1단 안에 (제목 오른쪽 ${Math.round(r.right)} < 단 구분선 ${Math.round(r.sep)})`);
}
// Esc 로 닫기
await p.getByRole("button", { name: "파일", exact: true }).click(); await p.getByText("페이지 설정", { exact: true }).click(); await p.waitForTimeout(200);
ok(await p.locator(".fxd-pagesetup select").nth(1).inputValue() === "landscape", "다시 열면 가로로 보임");
await p.keyboard.press("Escape"); await p.waitForTimeout(200);
ok(await p.locator(".fxd-pagesetup").count() === 0, "Esc 로 닫힘");
const b = await t.save("out/docx-pagesetup.docx"); await t.close();
const x = await (await JSZip.loadAsync(b)).file("word/document.xml").async("string");
const sp = x.slice(x.lastIndexOf("<w:sectPr"));
ok(x.includes("쪽설정전입력"), "적용 전에 입력한 글자 유지");
ok(/<w:pgSz[^>]*w:w="16838"[^>]*w:h="11906"/.test(sp) && /w:orient="landscape"/.test(sp), "저장: A4 가로 pgSz");
ok(/<w:pgMar[^>]*w:top="1134"/.test(sp) && /w:left="1134"/.test(sp) && /w:header="567"/.test(sp), "저장: 여백 2cm · 머리말 1cm");
ok(/<w:cols[^>]*w:num="2"/.test(sp) && /w:sep="1"|w:sep="true"/.test(sp), "저장: 2단 · 구분선 " + (sp.match(/<w:cols[^>]*>/) || [""])[0]);
ok(t.errors.length === 0 && t.external.length === 0, "오류·바깥 요청 0 " + t.errors.join("|"));
stop();
execSync("cd test/out && rm -rf lo-ps && mkdir lo-ps && soffice -env:UserInstallation=file:///tmp/claude-1000/lo-ps --headless --convert-to pdf --outdir lo-ps docx-pagesetup.docx >/dev/null 2>&1");
const info = execSync("pdfinfo test/out/lo-ps/docx-pagesetup.pdf").toString();
ok(/Page size:\s+841\.\d+ x 595\.\d+/.test(info), "LibreOffice: 가로 A4");
execSync("pdftoppm -png -r 40 -f 1 -l 1 test/out/lo-ps/docx-pagesetup.pdf test/out/lo-ps/p");
