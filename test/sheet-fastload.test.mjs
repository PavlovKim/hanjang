// 큰 시트 빠른 읽기 시험: node test/sheet-fastload.test.mjs
// 빠른 길(sheet-core parseSheetData)로 읽은 칸이 ExcelJS 길과 똑같은지 — 손으로 만든 까다로운 xlsx 와 시료 전부를 두 길로 열어 비교한다.
import fs from "node:fs"; import path from "node:path"; import { fileURLToPath } from "node:url"; import { createRequire } from "node:module";
import { open, stop } from "./lib.mjs";
import { ensureBig } from "./gen/ensure-big.mjs"; ensureBig("big20k", "big100k");
const require = createRequire(import.meta.url);
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const JSZip = require(path.join(ROOT, "ext/media/lib/jszip.min.js"));
let fails = 0;
const ok = (c, msg) => { console.log((c ? "  ✓ " : "  ✗ ") + msg); if (!c) fails++; };

// ---- 까다로운 경우를 다 넣은 xlsx ----
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const sheet1 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet ${NS}><dimension ref="A1:H12"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>
<sheetData>
<row r="1" spans="1:8" ht="24" customHeight="1"><c r="A1" s="1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c><c r="E1" s="2"/><c r="F1" t="inlineStr"><is><t>인라인 &amp; 글</t></is></c><c r="G1" t="str"><v>그냥 str</v></c></row>
<row r="2"><c r="A2"><v>1.5</v></c><c r="B2"><f t="shared" ref="B2:B5" si="0">A2*2</f><v>3</v></c><c r="C2" t="b"><v>1</v></c><c r="D2" t="e"><v>#N/A</v></c><c r="E2" s="3"><v>45000</v></c><c r="F2"><v>7</v></c><c r="G2" t="str"><f>_xlfn.CONCAT("a","b")</f><v>ab</v></c></row>
<row r="3" hidden="1"><c r="A3"><v>2</v></c><c r="B3"><f t="shared" si="0"/><v>4</v></c><c r="C3" t="b"><v>0</v></c><c r="D3" t="str"><f>"x"&amp;"y"</f><v>xy</v></c><c r="E3"><f>1/0</f><v>#DIV/0!</v></c><c r="F3" t="e"><f>NA()</f><v>#N/A</v></c></row>
<row r="4" outlineLevel="1"><c r="A4"><v>-3e-2</v></c><c r="B4"><f t="shared" si="0"/><v>-0.06</v></c><c r="C4" t="s" s="4"><v>4</v></c><c r="D4" s="4" t="s"><v>5</v></c><c r="E4"><f t="array" ref="E4:E5">ROW(A1:A2)</f><v>1</v></c><c r="F4"><v>2</v></c></row>
<row r="5"><c r="A5"><v>4</v></c><c r="B5"><f t="shared" si="0"/><v>8</v></c><c r="E5"><v>2</v></c></row>
<row r="6"><c r="A6"><v>11</v></c><c r="B6"><v>12</v></c><c r="E6" s="5" cm="1"><v>13</v></c></row>
<row r="8"><c r="A8" t="s"><v>6</v></c><c r="B8"><v>99</v></c><c r="C8" t="s"><v>7</v></c><c r="E8"><v>5</v></c><c r="F8"><v>6</v></c></row>
<row r="9"><c r="E9"><v>7</v></c></row>
<row r="10" ht="30" customHeight="1"><c r="A10" s="2"><v>7</v></c><c r="B10" t="s"><v>0</v></c></row>
<row r="11"><c r="H11"><f t="shared" ref="H11:H12" si="1">$A$2+A2</f><v>3</v></c></row><row r="12"><c r="H12"><f t="shared" si="1"/><v>3.5</v></c></row>
</sheetData>
<mergeCells count="1"><mergeCell ref="E8:F9"/></mergeCells>
<hyperlinks><hyperlink ref="A8" r:id="rId1"/><hyperlink ref="C8" location="Sheet2!A1" display="안쪽"/></hyperlinks>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
const sheet2 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet ${NS}><sheetData><row r="1"><c r="A1" t="s"><v>1</v></c><c r="B1"><f>Sheet1!A2+1</f><v>2.5</v></c></row></sheetData></worksheet>`;
const sst = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst ${NS} count="8" uniqueCount="8"><si><t>머리</t></si><si><t xml:space="preserve">  앞뒤 빈칸 &lt;b&gt; &#44032;&#x41; </t></si><si><r><rPr><b/><sz val="11"/><color rgb="FFFF0000"/><rFont val="Calibri"/></rPr><t>굵</t></r><r><t>보통</t></r></si><si><t>漢字</t><rPh sb="0" eb="2"><t>かんじ</t></rPh></si><si><t>빈</t></si><si><t>s4</t></si><si><t>링크</t></si><si><t>안쪽</t></si></sst>`;
const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet ${NS}><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="14"/><color rgb="FF0000FF"/><name val="Calibri"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color auto="1"/></left><right/><top/><bottom style="double"/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="0" fillId="2" borderId="1" xfId="0" applyFill="1" applyBorder="1"><alignment horizontal="center" wrapText="1"/></xf><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="10" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
const z = new JSZip();
z.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`);
z.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
z.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook ${NS}><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Sheet2" sheetId="2" r:id="rId2"/></sheets></workbook>`);
z.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
z.file("xl/worksheets/_rels/sheet1.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/a?b=1&amp;c=2" TargetMode="External"/></Relationships>`);
z.file("xl/worksheets/sheet1.xml", sheet1); z.file("xl/worksheets/sheet2.xml", sheet2);
z.file("xl/sharedStrings.xml", sst); z.file("xl/styles.xml", styles);
fs.mkdirSync(path.join(ROOT, "test/out"), { recursive: true });
fs.writeFileSync(path.join(ROOT, "test/out/fast-cases.xlsx"), await z.generateAsync({ type: "nodebuffer" }));

// 책 전체를 비교할 수 있는 모양으로
const DUMP = () => {
  const ser = (x) => x == null ? x : typeof x === "object" ? (x.constructor && x.constructor.name === "FormulaError" ? "FE:" + x.error : JSON.stringify(x)) : x;
  return window.__fxSheet.book.sheets.map((sh) => ({
    name: sh.name,
    cells: [...sh.cells].sort((a, b) => a[0] - b[0]).map(([k, c]) => [k, ser(c.v), c.f ?? null, ser(c.fr), c.s ? JSON.stringify(c.s) : null, c.arr || null, c.link || null, c.note || null]),
    rows: [...sh.rowMeta].sort((a, b) => a[0] - b[0]).map(([k, m]) => [k, JSON.stringify(m)]),
    merges: JSON.stringify(sh.merges), val: sh.val.size,
  }));
};
const WAIT_ALL = () => window.__msgs.some((m) => /나머지 행 다 읽음/.test(m.msg || "")) || !window.__msgs.some((m) => /나머지 행 뒤에서 읽기 시작/.test(m.msg || ""));
async function both(file, extra = "") {
  const t = await open(file); const a = await t.page.evaluate(DUMP);
  const u = t.page.url() + "&sheetFastMin=0" + extra;
  await t.page.goto(u);
  await t.page.waitForFunction(() => window.__msgs.some((m) => m.type === "log" && /열기 (끝|실패)/.test(m.msg)), null, { timeout: 60000 });
  await t.page.waitForFunction(WAIT_ALL, null, { timeout: 60000 });
  const fast = await t.page.evaluate(() => window.__msgs.some((m) => /빠른 읽기 준비/.test(m.msg || "")));
  const b = await t.page.evaluate(DUMP);
  return { t, a, b, fast };
}
const diff = (a, b) => {
  const out = [];
  if (a.length !== b.length) out.push(`시트 수 ${a.length}≠${b.length}`);
  for (let i = 0; i < Math.min(a.length, b.length); i++) {
    const x = a[i], y = b[i];
    for (const key of ["merges", "val"]) if (x[key] !== y[key]) out.push(`${x.name} ${key}: ${x[key]} ≠ ${y[key]}`);
    const m = (p, q, nm) => { const P = new Map(p.map((r) => [r[0], JSON.stringify(r)])), Q = new Map(q.map((r) => [r[0], JSON.stringify(r)])); for (const [k, v] of P) if (Q.get(k) !== v) out.push(`${x.name} ${nm} ${k}: ${v} ≠ ${Q.get(k)}`); for (const k of Q.keys()) if (!P.has(k)) out.push(`${x.name} ${nm} ${k}: 없음 ≠ ${Q.get(k)}`); };
    m(x.cells, y.cells, "칸"); m(x.rows, y.rows, "행");
  }
  return out;
};

console.log("까다로운 경우(손으로 만든 xlsx)");
{
  const { t, a, b, fast } = await both("../out/fast-cases.xlsx");
  ok(fast, "빠른 길로 읽음");
  const d = diff(a, b); ok(!d.length, "ExcelJS 길과 칸·행·병합이 같음" + (d.length ? "\n      " + d.slice(0, 20).join("\n      ") : ""));
  const S = (f) => t.page.evaluate(f);
  ok(await S(() => window.__fxSheet.text("B4")) === "-0.06", "공유 수식 따라 계산 B4 = -0.06");
  ok(await S(() => window.__fxSheet.cur().cells.get(16384 * 3 + 1).f) === "A4*2", "공유 수식 옮겨 씀 A4*2");
  ok(await S(() => window.__fxSheet.cur().cells.get(16384 * 11 + 7).f) === "$A$2+A3", "절대 참조는 그대로");
  ok(await S(() => window.__fxSheet.text("D3")) === "xy", "문자 결과 수식");
  ok(await S(() => window.__fxSheet.cur().cells.get(16384 * 7 + 0).link) === "https://example.com/a?b=1&c=2", "바깥 하이퍼링크");
  ok(await S(() => window.__fxSheet.cur().cells.get(16384 * 7 + 2).link) === "#Sheet2!A1", "문서 안 링크(location) → #Sheet2!A1");
  ok(await S(() => JSON.stringify(window.__fxSheet.cur().cells.get(2).v)).then((s) => /richText/.test(s) && /굵/.test(s)), "서식 있는 공유 문자열(굵게 한 글자)");
  ok(await S(() => window.__fxSheet.cur().cells.get(3).v) === "漢字", "읽는 법 표기(rPh)는 빠짐");
  ok(await S(() => window.__fxSheet.cur().cells.get(1).v) === "  앞뒤 빈칸 <b> 가A ", "엔티티 · 빈칸 보존");
  ok(await S(() => window.__fxSheet.cur().cells.get(16384 * 7 + 5) == null && window.__fxSheet.cur().cells.get(16384 * 8 + 4) == null), "병합 안쪽 칸 값은 지움");
  ok(await S(() => window.__fxSheet.cur().rowMeta.get(2).hidden === true && window.__fxSheet.cur().rowMeta.get(3).outline === 1 && window.__fxSheet.cur().rowMeta.get(9).h === 40), "행 높이 · 숨김 · 개요");
  // 빠른 길로 읽고 저장 → 다시 열기
  const sv = await t.save("out/fast-cases-saved.xlsx"); await t.close();
  { const zz = await JSZip.loadAsync(sv), sx = await zz.file("xl/worksheets/sheet1.xml").async("string"), h = /<hyperlink\b[^>]*ref="C8"[^>]*>/.exec(sx);
    ok(h && /location="Sheet2!A1"/.test(h[0]) && !/r:id=/.test(h[0]), "문서 안 링크는 location 으로 저장(# 없이, r:id 없이) " + (h && h[0])); }
  const t2 = await open("../out/fast-cases-saved.xlsx"); const c = await t2.page.evaluate(DUMP); await t2.close();
  const d2 = diff(b.map((s) => ({ ...s, cells: s.cells.map((r) => r.slice(0, 3)), rows: [] })), c.map((s) => ({ ...s, cells: s.cells.map((r) => r.slice(0, 3)), rows: [] })));
  ok(!d2.length, "빠른 길로 읽어 저장한 파일을 다시 열어도 값·수식이 같음" + (d2.length ? "\n      " + d2.slice(0, 10).join("\n      ") : ""));
}

console.log("앞 2행만 먼저 · 나머지는 뒤에서(sheetFastFirst=2)");
{
  const { t, a, b, fast } = await both("../out/fast-cases.xlsx", "&sheetFastFirst=2");
  const bg = await t.page.evaluate(() => window.__msgs.some((m) => /나머지 행 다 읽음/.test(m.msg || "")));
  ok(fast && bg, "뒤에서 읽기를 거침");
  const d = diff(a.map((x) => ({ ...x, val: 0 })), b.map((x) => ({ ...x, val: 0 }))); ok(!d.length, "다 읽은 뒤 ExcelJS 길과 같음(뒤 행의 링크 자리표도 진짜 칸에 붙음)" + (d.length ? "\n      " + d.slice(0, 20).join("\n      ") : ""));
  await t.close();
}

console.log("sheet-core 직접(브라우저 없이)");
{
  globalThis.window = globalThis.window || {}; require(path.join(ROOT, "ext/media/ed/sheet-core.js")); const C = globalThis.window.FxSheetCore;
  const cells = new Map(), rowMeta = new Map(), val = new Map();
  const xml = '<sheetData><row><c><v>11</v></c><c t="s"><v>0</v></c></row><row ht="15"><c s="1"/><c r="C2" t="b"><v>1</v></c></row><row r="5" s="2" customFormat="1"><c r="A5"><v>1</v></c><c r="D5"><v>2</v></c></row></sheetData>';
  const n = C.parseSheetData(xml, 0, xml.length, { cells, rowMeta, val, sst: ["가"], style: (i) => (i ? { id: i } : undefined), FE: Error, gap: (rs, c) => (rs ? { row: +rs, c } : undefined) });
  ok(cells.get(0).v === 11 && cells.get(1).v === "가", "r 없는 행·칸은 차례로(1행 A·B)");
  ok(cells.get(C.K(1, 0)).s.id === 1 && cells.get(C.K(1, 2)).v === true && rowMeta.get(1).h === 20, "2행: 서식만 있는 칸 · 참거짓 · 높이 15pt → 20px");
  ok(cells.get(C.K(4, 1)).s.row === 2 && cells.get(C.K(4, 2)).s.c === 2 && !cells.has(C.K(4, 4)), "행 서식 빈자리 채움(B5·C5), 마지막 칸 뒤는 안 채움");
  ok(n === cells.size, "돌려준 칸 수 = 넣은 칸 수");
  const sst = C.parseSst('<sst><si><t>a</t></si><si/><si><r><t>b</t></r><r><t>c</t></r></si></sst>');
  ok(JSON.stringify(sst) === '{"list":["a","","bc"],"rich":[2]}', "공유 문자열: 빈 항목 · 서식 있는 항목 번호");
  const c2 = new Map(), x2 = '<sheetData><row r="1"><c r="A1" t="d"><v>2024-01-02T00:00:00Z</v></c><c r="B1" t="str"><f>"a"</f><v></v></c><c r="C1"><f>1-1</f><v>0</v></c></row></sheetData>';
  C.parseSheetData(x2, 0, x2.length, { cells: c2, rowMeta: new Map(), val: new Map(), sst: [], style: () => undefined, FE: Error });
  ok(c2.get(0).v === 45293 && c2.get(1).fr === "" && c2.get(2).fr === 0, "날짜형(t=d) → 일련번호, 빈 문자 결과 · 0 결과 유지(ExcelJS 는 둘 다 버림)");
}

console.log("시료 전부를 두 길로");
for (const f of fs.readdirSync(path.join(ROOT, "test/samples")).filter((x) => x.endsWith(".xlsx") && x !== "big100k.xlsx")) {
  const { t, a, b, fast } = await both(f); await t.close();
  const d = diff(a, b); ok((fast || f === "blank.xlsx") && !d.length, `${f}: 같음` + (d.length ? "\n      " + d.slice(0, 8).join("\n      ") : ""));
}

console.log("큰 파일(10만 행 × 30열)");
{
  const ts = Date.now(); const t = await open("big100k.xlsx"); const ms = Date.now() - ts;
  const m = await t.msgs(); const fast = m.some((x) => /빠른 읽기 준비/.test(x.msg || ""));
  ok(fast, "큰 파일은 저절로 빠른 길");
  ok(ms < 5000, `열기(첫 화면) ${ms}ms (목표 5초 아래)`);
  const n0 = await t.page.evaluate(() => window.__fxSheet.book.sheets[0].cells.size);
  // 다 읽기 전에 키를 누르면 그 자리에서 나머지를 다 읽고 처리한다
  await t.page.keyboard.press("Control+End");
  const n1 = await t.page.evaluate(() => window.__fxSheet.book.sheets[0].cells.size);
  ok(n0 < 3000030 && n1 === 3000030, `키 누르면 바로 다 읽음(${n0} → ${n1})`);
  ok(await t.page.inputValue(".xs-name") === "AD100001", "Ctrl+End → AD100001");
  ok(await t.page.evaluate(() => window.__fxSheet.text("AD100001")) === String(Array.from({ length: 26 }, (_, j) => (100000 * 31 + j * 17) % 1000).reduce((x, y) => x + y, 0)), "끝 행 수식 계산");
  ok(!t.errors.length && !t.external.length, "오류 · 바깥 요청 없음");
  await t.close();
}
stop();
console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
process.exit(fails ? 1 : 0);
