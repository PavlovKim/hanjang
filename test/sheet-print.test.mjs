// 표 편집기 인쇄 · 페이지 설정 · PDF 시험: node test/sheet-print.test.mjs
// 인쇄 미리보기(Ctrl+P) · 용지 · 방향 · 한 페이지에 맞추기 · 여백 · 인쇄 영역 · 반복할 행 · 머리글/바닥글 · 눈금선 · 쪽 나누기(미리보기)
// → PDF(Fx.exportPdf) 를 pdfinfo · pdftoppm 으로 확인 → xlsx 저장해 ExcelJS · openpyxl · LibreOffice 로 페이지 설정 확인
import { open, stop } from "./lib.mjs";
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
import { checkOoxml } from "./sheet-ooxml.mjs";
const require = createRequire(import.meta.url);
const ExcelJS = require("../build/node_modules/exceljs"), JSZip = require("../build/node_modules/jszip");
const HERE = path.dirname(fileURLToPath(import.meta.url)), OUT = path.join(HERE, "out", "print"), PY = path.join(HERE, "..", "build", "pyvenv", "bin", "python");
fs.mkdirSync(OUT, { recursive: true });
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };
const eq = (a, b, msg) => ok(JSON.stringify(a) === JSON.stringify(b), `${msg} (${JSON.stringify(a)}${JSON.stringify(a) === JSON.stringify(b) ? "" : " ≠ " + JSON.stringify(b)})`);
// PDF 받기: 확장 쪽 흉내(exportPdf → exportPdfDone)
const pdfStub = (P) => P.evaluate(() => { window.__pdf = null; window.__onMsg = (m) => { if (m.type === "exportPdf") { window.__pdf = Array.from(m.bytes instanceof Uint8Array ? m.bytes : new Uint8Array(m.bytes)); setTimeout(() => window.postMessage({ type: "exportPdfDone", ok: true, path: "/tmp/x.pdf" }, "*"), 10); } }; });
const getPdf = async (P, file) => { await P.waitForFunction(() => !!window.__pdf, null, { timeout: 60000 }); const b = Buffer.from(await P.evaluate(() => window.__pdf)); fs.writeFileSync(file, b); return b; };
const pages = (f) => +/Pages:\s+(\d+)/.exec(execFileSync("pdfinfo", [f]).toString())[1];
const size = (f) => /Page size:\s+([\d.]+) x ([\d.]+)/.exec(execFileSync("pdfinfo", [f]).toString()).slice(1).map(Number);
// 쪽 그림의 어두운 점 비율(빈 쪽이 아닌지)
function ink(pdf, page = 1) {
  const base = path.join(OUT, path.basename(pdf, ".pdf") + "-p");
  execFileSync("pdftoppm", ["-f", String(page), "-l", String(page), "-r", "40", "-gray", pdf, base]);
  const f = fs.readdirSync(OUT).find((x) => x.startsWith(path.basename(base)) && x.endsWith(".pgm"));
  const b = fs.readFileSync(path.join(OUT, f)); fs.unlinkSync(path.join(OUT, f));
  let i = 0, nl = 0; while (nl < 3) { if (b[i] === 10) nl++; i++; }
  let dark = 0, n = 0, color = 0; for (; i < b.length; i++, n++) { if (b[i] < 200) dark++; if (b[i] > 60 && b[i] < 230) color++; }
  return { dark: dark / n, mid: color / n };
}

console.log("[1] 데이터 채우고 Ctrl+P 미리보기");
const t = await open("blank.xlsx"); const P = t.page;
const S = (fn, ...a) => P.evaluate(fn, ...a);
const rows = [["번호", "이름", "부서", "1월", "2월", "3월", "4월", "5월", "6월", "7월", "8월", "9월", "10월", "11월", "12월"]];
for (let i = 1; i <= 150; i++) rows.push([i, "사람" + i, ["영업", "개발", "인사"][i % 3], ...Array.from({ length: 12 }, (_, j) => (i * 7 + j * 13) % 100)]);
await S((tsv) => { window.__fxSheet.select("A1"); const dt = new DataTransfer(); dt.setData("text/plain", tsv); document.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true })); }, rows.map((r) => r.join("\t")).join("\n"));
eq(await S(() => window.__fxSheet.text("O151")), String((150 * 7 + 11 * 13) % 100), "150행 × 15열 붙여넣기");
await S(() => window.__fxSheet.select("A1:O1")); await P.keyboard.press("Control+b");
await P.click('#tools button[title="채우기 색"]'); await P.click('.fx-swatches span[title="#FFFF00"]');
await S(() => window.__fxSheet.select("A1:O151")); await P.click('#tools button[title="테두리"]'); await P.click('.fx-menu .fx-item:has-text("모든 테두리")');
await S(() => window.__fxSheet.select("Q2:R3")); await P.click('#tools button[title^="셀 병합"]');
await S(() => window.__fxSheet.select("Q2")); await P.keyboard.type("병합 칸"); await P.keyboard.press("Enter");
await S(() => window.__fxSheet.select("A1"));
await P.keyboard.press("Control+p"); await P.waitForSelector(".xs-prdlg canvas.xs-prpage", { timeout: 20000 });
const info0 = await S(() => { const i = window.__fxPrint.info(); return { n: i.pages.length, W: i.W, H: i.H }; });
ok(info0.n >= 4, `A4 세로 기본 ${info0.n}쪽`); eq([Math.round(info0.W), Math.round(info0.H)], [595, 842], "A4 크기(pt)");
ok(/1 \/ \d+쪽/.test(await P.textContent(".xs-prlab")), "쪽 표시 " + await P.textContent(".xs-prlab"));
await P.click(".xs-prnav button >> nth=1"); await P.waitForTimeout(200); ok(/^2 \//.test(await P.textContent(".xs-prlab")), "다음 쪽으로");

console.log("[2] 방향 · 맞추기 · 여백 · 반복할 행 · 머리글/바닥글");
const sels = ".xs-prleft select.fx-select";
await P.selectOption(`${sels} >> nth=2`, "landscape"); await P.waitForTimeout(100);
const land = await S(() => { const i = window.__fxPrint.info(); return { n: i.pages.length, W: i.W, H: i.H }; });
ok(land.W > land.H && land.n !== info0.n, `가로 ${land.n}쪽`);
await P.selectOption(`${sels} >> nth=3`, "cols"); await P.waitForTimeout(100);
const cols = await S(() => { const i = window.__fxPrint.info(); return { n: i.pages.length, s: i.s, cb: [...new Set(i.pages.map((p) => p.cb.join("-")))] }; });
ok(cols.cb.length === 1 && cols.s < 1, `모든 열을 한 페이지 너비에 (배율 ${Math.round(cols.s * 100)}%, ${cols.n}쪽)`);
await P.fill('.xs-prleft input[placeholder="예: 1:1"]', "1:1"); await P.waitForTimeout(400);
ok(JSON.stringify(await S(() => window.__fxPrint.info().tr)) === "[0,0]", "반복할 행 1:1");
await P.selectOption(`${sels} >> nth=6`, { label: "1 / ?쪽" }); await P.waitForTimeout(100);
eq(await S(() => window.__fxPrint.tmp().header), "&P / &N 쪽", "머리글 미리 설정");
await P.fill('.xs-prleft input[placeholder="바닥글"]', "&L&A&R&D"); await P.waitForTimeout(400);
await P.click('.xs-prleft label:has-text("눈금선 인쇄") input');
await P.selectOption(`${sels} >> nth=4`, "narrow"); await P.waitForTimeout(100);
ok(Math.abs(await S(() => window.__fxPrint.tmp().margins.left) - 0.25) < 0.01, "좁은 여백 0.25in");
const nPdf = await S(() => window.__fxPrint.info().pages.length);

console.log("[3] PDF로 인쇄 → pdfinfo · pdftoppm");
await pdfStub(P);
await P.click('.xs-prdlg .fx-dlg-foot button:has-text("PDF로 인쇄")');
const pdf1 = path.join(OUT, "sheet-print.pdf"); await getPdf(P, pdf1);
eq(pages(pdf1), nPdf, "PDF 쪽 수 = 미리보기 쪽 수");
{ const [w, h] = size(pdf1); ok(Math.round(w) === 842 && Math.round(h) === 595, `가로 A4 ${w}×${h}`); }
{ const k = ink(pdf1, 1); ok(k.dark > 0.02 && k.mid > 0.005, `1쪽에 글자·선·색이 그려짐 (어두운 점 ${(k.dark * 100).toFixed(1)}%)`); }
{ const k = ink(pdf1, nPdf); ok(k.dark > 0.005, `마지막 쪽도 그려짐 (${(k.dark * 100).toFixed(1)}%)`); }
eq(await S(() => window.__fxSheet.cur().page.orientation), "landscape", "설정이 시트에 남음");

console.log("[4] 인쇄 영역 · 쪽 나누기 · 쪽 나누기 미리보기");
await S(() => window.__fxSheet.select("A1:E40")); await P.click('#tools button[title^="인쇄"]'); await P.click('.fx-menu .fx-item:has-text("인쇄 영역 설정")');
eq(await S(() => window.__fxSheet.cur().page.printArea), "A1:E40", "인쇄 영역");
await S(() => window.__fxSheet.select("A21")); await P.click('#tools button[title^="인쇄"]'); await P.click('.fx-menu .fx-item:has-text("페이지 나누기 삽입")');
eq(await S(() => window.__fxSheet.cur().rowBreaks), [20], "21행 앞에 쪽 나누기");
await S(() => window.__fxSheet.select("C1")); await P.click('#tools button[title^="인쇄"]'); await P.click('.fx-menu .fx-item:has-text("페이지 나누기 삽입")');
eq(await S(() => window.__fxSheet.cur().colBreaks), [2], "C열 앞에 쪽 나누기");
const pz = await S(() => window.__fxSheet.paginate({ fitToPage: false }));
eq(pz.pages.map((p) => p.rb.join("-") + "/" + p.cb.join("-")), ["0-19/0-1", "20-39/0-1", "0-19/2-4", "20-39/2-4"], "맞추기 끄면 인쇄 영역 안에서 수동 나누기대로 4쪽");
const pf = await S(() => window.__fxSheet.paginate());
ok(pf.pages.every((p) => p.cb.join("-") === "0-4"), `맞추기(열 1쪽)면 엑셀처럼 수동 나누기 무시 → ${pf.n}쪽`);
await P.click('#tools button[title^="인쇄"]'); await P.click('.fx-menu .fx-item:has-text("쪽 나누기 미리보기")'); await S(() => window.__fxSheet.render());
eq(await S(() => document.querySelectorAll(".xs-pbpage").length), pf.n, "쪽 나누기 미리보기 쪽 수");
await P.click('#tools button[title^="인쇄"]'); await P.click('.fx-menu .fx-item:has-text("기본 보기")'); await S(() => window.__fxSheet.render());
ok(await S(() => document.querySelectorAll(".xs-pb").length) >= pf.n - 1, "기본 보기 쪽 나누기 점선");
await pdfStub(P); await S(() => window.__fxSheet.exportPdf());
const pdf2 = path.join(OUT, "sheet-print-area.pdf"); await getPdf(P, pdf2);
eq(pages(pdf2), pf.n, "인쇄 영역 PDF 쪽 수");

console.log("[5] 저장 → 페이지 설정이 파일에");
const bytes = await t.save("out/print/sheet-print.xlsx");
const wb = new ExcelJS.Workbook(); await wb.xlsx.load(bytes); const ws = wb.getWorksheet("Sheet1");
eq([ws.pageSetup.orientation, ws.pageSetup.fitToPage, ws.pageSetup.fitToWidth, ws.pageSetup.fitToHeight], ["landscape", true, 1, 0], "방향 · 맞추기");
ok(Math.abs(ws.pageSetup.margins.left - 0.25) < 0.01, "여백");
eq([ws.headerFooter.oddHeader, ws.headerFooter.oddFooter], ["&P / &N 쪽", "&L&A&R&D"], "머리글 · 바닥글");
const z = await JSZip.loadAsync(bytes), wbx = await z.file("xl/workbook.xml").async("string"), sx = await z.file("xl/worksheets/sheet1.xml").async("string");
ok(/<definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!\$A\$1:\$E\$40<\/definedName>/.test(wbx), "인쇄 영역 이름");
ok(/<definedName name="_xlnm.Print_Titles" localSheetId="0">Sheet1!\$1:\$1<\/definedName>/.test(wbx), "인쇄 제목 이름");
ok(/<rowBreaks[^>]*><brk id="20"[^>]*man="1"/.test(sx) && /<colBreaks[^>]*><brk id="2"[^>]*man="1"/.test(sx), "행·열 쪽 나누기");
ok(/<printOptions[^>]*gridLines="1"/.test(sx), "눈금선 인쇄");
const c = await checkOoxml(bytes); ok(c.ok, "구조 검사 " + c.errors.join(" | "));
if (fs.existsSync(PY)) {
  const o = JSON.parse(execFileSync(PY, ["-c", `
import openpyxl,json,sys
ws=openpyxl.load_workbook(sys.argv[1])["Sheet1"]
print(json.dumps({"o":ws.page_setup.orientation,"pa":ws.print_area,"tr":ws.print_title_rows,"rb":[b.id for b in ws.row_breaks.brk],"cb":[b.id for b in ws.col_breaks.brk],"hdr":ws.oddHeader.center.text or ws.oddHeader.left.text,"fit":ws.sheet_properties.pageSetUpPr.fitToPage}))`, path.join(OUT, "sheet-print.xlsx")]).toString());
  ok(o.o === "landscape" && /\$A\$1:\$E\$40/.test(o.pa) && o.tr === "$1:$1" && o.rb[0] === 20 && o.cb[0] === 2 && o.fit, "openpyxl " + JSON.stringify(o));
}
{ // LibreOffice 로 PDF: 인쇄 영역·나누기대로 4쪽
  const prof = "/tmp/claude-1000/s/164572206138/scratchpad/lo-print";
  execFileSync("soffice", [`-env:UserInstallation=file://${prof}`, "--headless", "--convert-to", "pdf", "--outdir", OUT, path.join(OUT, "sheet-print.xlsx")], { stdio: "ignore", timeout: 180000 });
  eq(pages(path.join(OUT, "sheet-print.pdf")), pf.n, "LibreOffice 도 같은 쪽 수로 인쇄");
}
ok(t.errors.length === 0, "페이지 오류 없음 " + t.errors.join("\n")); ok(t.external.length === 0, "바깥 요청 0");
await t.close();

console.log("[6] 그림 · 도형 · 차트 있는 문서 PDF");
const t2 = await open("shapes.xlsx"); const P2 = t2.page;
await pdfStub(P2); await P2.evaluate(() => window.__fxSheet.exportPdf("book"));
const pdf3 = path.join(OUT, "sheet-print-shapes.pdf"); await getPdf(P2, pdf3);
ok(pages(pdf3) >= 1, `도형 문서 ${pages(pdf3)}쪽`);
{ const k = ink(pdf3, 1); ok(k.mid > 0.01, `도형·차트 색이 그려짐 (${(k.mid * 100).toFixed(1)}%)`); }
execFileSync("pdftoppm", ["-f", "1", "-l", "1", "-r", "60", "-png", pdf3, path.join(OUT, "shapes-p")]);
ok(t2.errors.length === 0, "페이지 오류 없음 " + t2.errors.join("\n")); ok(t2.external.length === 0, "바깥 요청 0");
await t2.close(); stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
