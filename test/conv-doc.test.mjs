// 옛 Word(.doc) → docx 변환기(ext/media/lib/conv-doc.js) 시험.
//   node test/conv-doc.test.mjs          (견본이 없으면: node test/gen/make-doc-samples.mjs)
// ① node 에서 변환 → docx 구조 검사(ooxml-check: XSD·python-docx)
// ② 내용 대조: LibreOffice 가 같은 .doc 를 docx 로 바꾼 것과 글(문단 순서·표 칸)·그림 수·각주·머리말 비교 + 서식 몇 개
// ③ 원본 .doc 와 결과 docx 를 LibreOffice 로 PDF 로 바꿔 쪽 수 비교
// ④ 결과를 samples/_conv-*.docx 로 써서 우리 편집기로 열기(오류 0·바깥 요청 0·한글 보임), 스크린숏 test/out/
// ⑤ 큰 문서(big200.docx → .doc) 변환 시간
import fs from "node:fs"; import path from "node:path"; import vm from "node:vm"; import os from "node:os";
import { createRequire } from "node:module"; import { fileURLToPath } from "node:url"; import { execFileSync } from "node:child_process";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import { checkDocx, parseXml } from "./ooxml-check.mjs";
import { open, stop } from "./lib.mjs";
import { soffice } from "./gen/make-doc-samples.mjs";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const SAMPLES = path.join(HERE, "samples"), OUT = path.join(HERE, "out"), TMP = path.join(HERE, "tmp", "conv-doc");
fs.mkdirSync(OUT, { recursive: true }); fs.rmSync(TMP, { recursive: true, force: true }); fs.mkdirSync(TMP, { recursive: true });
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (!c) process.exitCode = 1; };

// 웹뷰처럼 전역 라이브러리를 깔고 변환기를 읽는다
const require = createRequire(import.meta.url);
const LIB = path.join(HERE, "../ext/media/lib/");
globalThis.XLSX = require(LIB + "xlsx.full.min.js"); globalThis.JSZip = require(LIB + "jszip.min.js"); globalThis.pako = require(LIB + "pako_inflate.min.js");
vm.runInThisContext(fs.readFileSync(LIB + "conv-doc.js", "utf8"), { filename: "conv-doc.js" });
const conv = globalThis.FxConv.doc2docx;

// ───── docx 에서 글·구조 뽑기 ─────
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const kids = (n, l) => n.children.filter((c) => c.ns === W && c.local === l);
const attr = (n, l) => { const a = n.attrs.find((x) => x.local === l); return a ? a.value : undefined; };
function walkText(n, skipTx) {
  let s = "";
  for (const c of n.children) {
    if (skipTx && (c.local === "txbxContent" || c.local === "fallback" || c.local === "Fallback")) continue;
    if (c.ns === W && c.local === "t") s += c.text;
    else if (c.ns === W && c.local === "tab") s += "\t";
    else if (c.ns === W && c.local === "br" && /page|column/.test(attr(c, "type") || "")) s += "\n";
    else if (c.ns === W && (c.local === "instrText" || c.local === "delText")) continue;
    else s += walkText(c, skipTx);
  }
  return s;
}
// 본문 문단 글(표 안 포함, 글상자 제외) · 표 칸 글
function bodyInfo(root) {
  const body = root.children.find((c) => c.local === "body");
  const paras = [], tables = [];
  const visit = (n) => {
    for (const c of n.children) {
      if (c.ns !== W) continue;
      if (c.local === "p") for (const part of walkText(c, true).split("\n")) { const t = part.replace(/\s+/g, " ").trim(); if (t) paras.push(t); }
      else if (c.local === "tbl") { const rows = kids(c, "tr").map((tr) => kids(tr, "tc").map((tc) => walkText(tc, true).replace(/\s+/g, " ").trim())); tables.push(rows); visit({ children: kids(c, "tr").flatMap((tr) => kids(tr, "tc")).flatMap((tc) => tc.children) }); }
      else if (c.local === "sdt" || c.local === "sdtContent" || c.local === "customXml") visit(c);
    }
  };
  visit(body);
  return { paras, tables };
}
async function info(bytes) {
  const z = await JSZip.loadAsync(bytes);
  const get = async (n) => (z.file(n) ? z.file(n).async("string") : null);
  const doc = await get("word/document.xml"); const root = parseXml(doc);
  const b = bodyInfo(root);
  const notes = async (k) => { const x = await get(`word/${k}s.xml`); if (!x) return []; return [...parseXml(x).children].filter((n) => !attr(n, "type") || attr(n, "type") === "normal").map((n) => walkText(n).replace(/\s+/g, " ").trim()); };
  const hf = []; for (const n of Object.keys(z.files).filter((f) => /^word\/(header|footer)\d*\.xml$/.test(f))) hf.push(walkText(parseXml(await get(n))).replace(/\s+/g, " ").trim());
  const tx = [...doc.matchAll(/<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/g)].map((m) => m[1].replace(/<[^>]+>/g, "").trim()).filter(Boolean);
  return { doc, z, ...b, footnotes: await notes("footnote"), endnotes: await notes("endnote"), hf, pics: (doc.match(/<a:blip\b/g) || []).length + (doc.match(/<v:imagedata\b/g) || []).length, tx, get };
}
// 문단 목록 비슷함(LCS 비율)
function lcsRatio(a, b) {
  const n = a.length, m = b.length; let prev = new Array(m + 1).fill(0);
  for (let i = 1; i <= n; i++) { const cur = [0]; for (let j = 1; j <= m; j++) cur[j] = a[i - 1] === b[j - 1] ? prev[j - 1] + 1 : Math.max(prev[j], cur[j - 1]); prev = cur; }
  return prev[m] / Math.max(n, m, 1);
}
const norm = (s) => s.replace(/[   ]/g, " ").replace(/\s+/g, " ").trim();
const pages = (pdf) => Number(/Pages:\s+(\d+)/.exec(execFileSync("pdfinfo", [pdf]).toString())[1]);
function lo(file, to) { const d = path.dirname(file); soffice(["--convert-to", to, "--outdir", d, file], d); return file.replace(/\.[^.]+$/, "." + to.split(":")[0]); }

const SETS = [["t.doc", "솔숲 도서관 운영 보고서"], ["doc-rich.doc", "바람숲 마을 소식지"]];
const results = {};
for (const [name, title] of SETS) {
  const src = path.join(SAMPLES, name);
  if (!fs.existsSync(src)) { ok(false, `견본 ${name} 없음 — node test/gen/make-doc-samples.mjs 먼저`); continue; }
  console.log(`\n── ${name} ──`);
  const u8 = new Uint8Array(fs.readFileSync(src));
  const t0 = performance.now(); const r = await conv(u8); const ms = performance.now() - t0;
  ok(r.bytes instanceof Uint8Array && r.bytes.length > 1000, `변환됨 (${ms.toFixed(0)}ms, ${(r.bytes.length / 1024).toFixed(1)}KB, 경고 ${r.warnings.length}${r.warnings.length ? ": " + r.warnings.join(" / ") : ""})`);
  const outName = `_conv-${name}.docx`; fs.writeFileSync(path.join(SAMPLES, outName), r.bytes);
  // ① 구조
  const chk = await checkDocx(Buffer.from(r.bytes), { pydocx: true });
  ok(chk.errors.length === 0, `docx 구조 오류 0 (오류 ${chk.errors.length}, 경고 ${chk.warnings.length}, XSD ${chk.info.xsd?.validated ?? 0}파트)` + (chk.errors.length ? "\n    " + chk.errors.slice(0, 8).join("\n    ") : ""));
  ok(chk.info.pydocx?.ok, `python-docx 로 열림 (문단 ${chk.info.pydocx?.paragraphs}, 표 ${chk.info.pydocx?.tables})`);
  // ② LibreOffice 결과와 대조
  const work = path.join(TMP, name.replace(/\./g, "_")); fs.mkdirSync(work, { recursive: true });
  fs.copyFileSync(src, path.join(work, "orig.doc")); fs.writeFileSync(path.join(work, "conv.docx"), r.bytes);
  const loDocx = lo(path.join(work, "orig.doc"), "docx:MS Word 2007 XML");
  const A = await info(r.bytes), B = await info(fs.readFileSync(loDocx));
  const pa = A.paras.map(norm), pb = B.paras.map(norm);
  const pr = lcsRatio(pa, pb);
  ok(pr >= 0.97, `문단 글·순서 일치 ${(pr * 100).toFixed(1)}% (우리 ${pa.length} · LibreOffice ${pb.length})`);
  if (pr < 1) { const sb = new Set(pb), sa = new Set(pa); console.log("    우리만:", pa.filter((x) => !sb.has(x)).slice(0, 5)); console.log("    LO 만 :", pb.filter((x) => !sa.has(x)).slice(0, 5)); }
  ok(A.tables.length === B.tables.length, `표 수 같음 (${A.tables.length})`);
  const cellsA = A.tables.flat(2).map(norm).filter(Boolean), cellsB = B.tables.flat(2).map(norm).filter(Boolean);
  const cr = lcsRatio(cellsA, cellsB); ok(cr >= 0.98, `표 칸 글 일치 ${(cr * 100).toFixed(1)}% (${cellsA.length}칸)`);
  ok(A.pics === B.pics, `그림 수 같음 (우리 ${A.pics} · LibreOffice ${B.pics})`);
  ok(JSON.stringify(A.footnotes.map(norm)) === JSON.stringify(B.footnotes.map(norm)), `각주 같음 (${A.footnotes.length}개)`);
  ok(JSON.stringify(A.endnotes.map(norm)) === JSON.stringify(B.endnotes.map(norm)), `미주 같음 (${A.endnotes.length}개)`);
  // 필드 결과(쪽 번호)는 저장 때 값이라 숫자는 빼고 비교
  const hfA = new Set(A.hf.filter(Boolean).map((x) => x.replace(/\d+/g, "#"))), hfB = new Set(B.hf.filter(Boolean).map((x) => x.replace(/\d+/g, "#")));
  ok([...hfB].every((x) => hfA.has(x)) && [...hfA].every((x) => hfB.has(x)), `머리말·꼬리말 글 같음 (${[...hfA].join(" | ")})`);
  // 한글
  const all = pa.join("\n");
  ok(all.includes(title) && !/�/.test(all) && !/[ÀÁÂÃÄÅÆÇÈÉÊËìíîïðñòóôõö]{3}/.test(all), `한글이 깨지지 않음 ("${title}")`);
  // ③ 쪽 수
  const pdfO = lo(path.join(work, "orig.doc"), "pdf"), pdfC = lo(path.join(work, "conv.docx"), "pdf");
  const po = pages(pdfO), pc = pages(pdfC);
  // doc-rich: LibreOffice 는 docx 의 「미주 구역 끝(sectEnd)」을 무시해 미주 쪽이 하나 늘어난다(Word 는 지킴)
  const slack = name === "doc-rich.doc" ? 1 : 0;
  ok(Math.abs(po - pc) <= slack, `쪽 수 원본 ${po} · 변환 ${pc}${slack ? " (미주 위치 차이 1쪽 허용)" : ""}`);
  execFileSync("pdftoppm", ["-r", "60", "-png", "-f", "1", "-l", "2", pdfO, path.join(OUT, `conv-doc-${name.replace(".doc", "")}-lo-orig`)]);
  execFileSync("pdftoppm", ["-r", "60", "-png", "-f", "1", "-l", "2", pdfC, path.join(OUT, `conv-doc-${name.replace(".doc", "")}-lo-conv`)]);
  results[name] = { A, outName, title };
}

// 서식 몇 개(doc-rich: 원본 docx 에 넣은 값)
{
  const R = results["doc-rich.doc"];
  if (R) {
    console.log("\n── doc-rich 서식 ──");
    const d = R.A.doc;
    const run = (txt) => { const m = new RegExp(`<w:r>(<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?<w:t xml:space="preserve">${txt}</w:t>`).exec(d); return m ? m[1] || "" : null; };
    ok(/<w:b\/>/.test(run("굵게") || ""), "굵게");
    ok(/<w:i\/>/.test(run("기울임") || ""), "기울임");
    ok(/w:u w:val="single"/.test(run("밑줄") || ""), "밑줄");
    ok(/w:u w:val="double"/.test(run("두 줄 밑줄") || ""), "두 줄 밑줄");
    ok(/<w:strike\/>/.test(run("취소선") || ""), "취소선");
    ok(/<w:dstrike\/>/.test(run("두 줄 취소선") || ""), "두 줄 취소선");
    ok(/w:color w:val="C00000"/.test(run("빨간 글") || ""), "글자 색 C00000");
    ok(/w:highlight w:val="yellow"/.test(run("형광 노랑") || ""), "형광 노랑");
    ok(/w:vertAlign w:val="subscript"/.test(d), "아래 첨자");
    ok(/w:vertAlign w:val="superscript"/.test(d), "위 첨자");
    ok(/<w:smallCaps\/>/.test(run("Small Caps") || ""), "작은 대문자");
    ok(/w:sz w:val="32"/.test(run("큰 글 16pt") || ""), "글자 크기 16pt");
    ok(/w:ascii="Times New Roman"/.test(run("Times New Roman") || ""), "글꼴 Times New Roman");
    ok(/w:eastAsia="Batang"/.test(run("바탕체 한글") || ""), "동아시아 글꼴 → w:eastAsia(Batang)");
    ok(/<w:pStyle w:val="Heading1"\/>/.test(d), "제목 1 스타일");
    ok(/w:jc w:val="center"/.test(d) && /w:jc w:val="right"/.test(d) && /w:jc w:val="both"/.test(d), "문단 정렬(가운데·오른쪽·양쪽)");
    ok(/w:line="360" w:lineRule="auto"/.test(d) && /w:line="360" w:lineRule="exact"/.test(d), "줄 간격(1.5줄 · 고정 18pt)");
    ok(/<w:ind w:left="1440" w:hanging="360"\/>/.test(d), "들여쓰기·내어쓰기");
    ok(/<w:tab w:val="right" w:leader="dot" w:pos="\d+"\/>/.test(d), "오른쪽 탭 + 점 채움");
    ok((d.match(/<w:numPr>/g) || []).length >= 7, "목록 문단 numPr");
    const num = (await R.A.get("word/numbering.xml")) || "";
    ok(/numFmt w:val="bullet"/.test(num) && /numFmt w:val="decimal"/.test(num) && /numFmt w:val="ganada"/.test(num) && /lvlText w:val="%1\."/.test(num), "번호 형식(글머리·숫자·가나다, %1.)");
    ok(/<w:gridSpan w:val="2"\/>/.test(d) && /<w:vMerge w:val="restart"\/>/.test(d), "표 칸 합치기(가로·세로)");
    ok(/w:fill="DCE6F0"/.test(d) && /w:fill="FFF2CC"/.test(d), "표 칸 음영");
    ok(/<w:tblBorders>|<w:tcBorders>/.test(d), "표 테두리");
    ok(/<w:hyperlink r:id="[^"]+"/.test(d) && /example\.com\/news/.test((await R.A.get("word/_rels/document.xml.rels")) || ""), "하이퍼링크(HYPERLINK 필드 → w:hyperlink)");
    const ftr = R.A.hf.join(" "); ok(/쪽/.test(ftr), "꼬리말 글");
    const ftrXml = (await Promise.all(Object.keys(R.A.z.files).filter((f) => /footer\d+\.xml$/.test(f)).map((f) => R.A.get(f)))).join("");
    ok(/instrText[^>]*> PAGE /.test(ftrXml) && /NUMPAGES/.test(ftrXml), "쪽 번호 필드(PAGE · NUMPAGES)");
    const sects = d.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/g) || [];
    ok(sects.length === 3, `구역 3개 (${sects.length})`);
    ok(/w:orient="landscape"/.test(sects[1] || "") && /w:num="2"/.test(sects[1] || ""), "둘째 구역: 가로 쪽 · 2단");
    ok(/w:w="11906" w:h="16838"/.test(sects[0] || ""), "첫 구역: A4 세로");
    ok((/<w:br w:type="page"\/>/.test(d) || /<w:pageBreakBefore\/>/.test(d)) && /<w:br w:type="column"\/>/.test(d), "쪽 나눔 · 단 나눔");
    ok((d.match(/<wp:inline/g) || []).length === 2 && (d.match(/<wp:anchor/g) || []).length === 2, "인라인 그림 2 · 떠 있는 개체 2(그림·글상자)");
    ok(R.A.tx.some((x) => x.includes("글상자 안의 글")), "글상자 글");
    const media = Object.keys(R.A.z.files).filter((f) => f.startsWith("word/media/"));
    ok(media.some((f) => f.endsWith(".png")) && media.some((f) => f.endsWith(".jpeg")), `그림 형식 png·jpeg (${media.join(", ")})`);
  }
}

// 못 여는 파일 — 알아볼 수 있는 오류
{
  console.log("\n── 못 여는 파일 ──");
  const msg = async (u8) => { try { await conv(u8); return ""; } catch (e) { return e.message; } };
  ok(/zip|docx/.test(await msg(fs.readFileSync(path.join(SAMPLES, "t.docx")))), "docx 를 .doc 로 열면: zip(docx) 안내");
  ok(/Word 97–2003 문서\(\.doc\)가 아닙니다|너무 작아/.test(await msg(new Uint8Array(2000))), "엉뚱한 바이트: Word 문서 아님");
  ok(/엑셀/.test(await msg(fs.readFileSync(path.join(SAMPLES, "formulas.xls")))), "xls 를 .doc 로 열면: 엑셀 안내");
  // 암호 표시(fEncrypted) · Word 95(nFib 104) 흉내 — FIB 의 비트만 바꿔 CFB 로 다시 묶는다
  const X = globalThis.XLSX.CFB; const base = X.read(fs.readFileSync(path.join(SAMPLES, "t.doc")), { type: "buffer" });
  const patch = (fn) => { const c = X.read(fs.readFileSync(path.join(SAMPLES, "t.doc")), { type: "buffer" }); const e = X.find(c, "WordDocument"); const b = Buffer.from(e.content); fn(b); e.content = b; return new Uint8Array(X.write(c, { type: "buffer" })); };
  void base;
  ok(/암호/.test(await msg(patch((b) => b.writeUInt16LE(b.readUInt16LE(10) | 0x100, 10)))), "암호 걸린 문서: 암호 안내");
  ok(/Word 6\.0\/95/.test(await msg(patch((b) => b.writeUInt16LE(104, 2)))), "Word 95 문서: 옛 형식 안내");
}

// Word 가 흔히 쓰는 「압축(cp1252) 조각 + 유니코드 조각」 섞인 글 — LibreOffice 는 유니코드만 써서 손으로 만든다
{
  console.log("\n── 압축 조각(cp1252) + 유니코드 조각 ──");
  const X = globalThis.XLSX.CFB;
  const wd = Buffer.alloc(1536); const fib = (o, v, n = 2) => (n === 2 ? wd.writeUInt16LE(v, o) : wd.writeUInt32LE(v >>> 0, o));
  fib(0, 0xA5EC); fib(2, 0xC1); fib(10, 0x0200); fib(32, 14); fib(62, 22); fib(152, 93);
  const A1 = Buffer.from([0x48, 0x65, 0x6C, 0x6C, 0x6F, 0x20, 0x63, 0x61, 0x66, 0xE9, 0x20, 0x97, 0x20, 0x93, 0x71, 0x94, 0x0D]); // Hello café — “q”\r
  const U1 = Buffer.from("한글 조각\r", "utf16le");
  A1.copy(wd, 1024); U1.copy(wd, 1200);
  const nA = A1.length, nU = U1.length / 2;
  const tbl = Buffer.alloc(64); tbl[0] = 2; tbl.writeUInt32LE(4 * 3 + 8 * 2, 1);
  tbl.writeInt32LE(0, 5); tbl.writeInt32LE(nA, 9); tbl.writeInt32LE(nA + nU, 13);
  tbl.writeUInt32LE(((1024 * 2) | 0x40000000) >>> 0, 17 + 2); tbl.writeUInt32LE(1200, 25 + 2);
  const fa = 154; wd.writeUInt32LE(0, fa + 33 * 8); wd.writeUInt32LE(5 + 12 + 16, fa + 33 * 8 + 4);
  wd.writeInt32LE(nA + nU, 64 + 3 * 4);
  const c = X.utils.cfb_new(); X.utils.cfb_add(c, "/WordDocument", wd); X.utils.cfb_add(c, "/1Table", tbl);
  const r = await conv(new Uint8Array(X.write(c, { type: "buffer" })));
  const I = await info(r.bytes);
  ok(I.paras[0] === "Hello café — “q”" && I.paras[1] === "한글 조각", `압축·유니코드 조각 글 (${JSON.stringify(I.paras)})`);
}

// ④ 우리 편집기로 열기
for (const name of Object.keys(results)) {
  const R = results[name];
  console.log(`\n── 편집기: ${R.outName} ──`);
  const t = await open(R.outName); const p = t.page;
  await p.waitForTimeout(2500);
  const msgs = await t.msgs();
  ok(msgs.some((m) => m.type === "log" && /열기 끝/.test(m.msg)), "열기 끝");
  const vis = await p.getByText(R.title).first().isVisible().catch(() => false);
  ok(vis, `제목 글 "${R.title}" 보임`);
  ok(t.errors.length === 0, "페이지 오류 0 " + t.errors.join(" | ").slice(0, 400));
  ok(t.external.length === 0, "바깥 요청 0 " + t.external.join(" "));
  if (name === "t.doc") {
    // 웹뷰처럼 script 태그로 읽어 브라우저 안에서 변환
    for (const f of ["xlsx.full.min.js", "jszip.min.js", "pako_inflate.min.js", "conv-doc.js"]) await p.addScriptTag({ url: "/ext/media/lib/" + f });
    const br = await p.evaluate(async () => { const u8 = new Uint8Array(await (await fetch("/test/samples/doc-rich.doc")).arrayBuffer()); const t = performance.now(); const r = await FxConv.doc2docx(u8); return { n: r.bytes.length, pk: r.bytes[0] === 0x50 && r.bytes[1] === 0x4B, w: r.warnings.length, ms: performance.now() - t }; });
    ok(br.pk && br.n > 1000, `브라우저 안 변환(script 태그, doc-rich.doc → ${(br.n / 1024).toFixed(1)}KB, ${br.ms.toFixed(0)}ms)`);
  }
  const shot = `out/conv-doc-${name.replace(".doc", "")}-editor.png`; await t.shot(shot); console.log("    스크린숏 test/" + shot);
  if (name === "doc-rich.doc") {
    const imgs = await p.evaluate(() => [...document.querySelectorAll("#view img")].filter((i) => i.naturalWidth > 0 && i.getBoundingClientRect().width > 4).length);
    ok(imgs >= 3, `편집기에 그림 그려짐 (${imgs}개)`);
    for (const txt of ["형광 노랑", "물놀이와 수확 잔치", "글상자 안의 글"]) ok(await p.getByText(txt).first().isVisible().catch(() => false), `"${txt}" 보임`);
    await p.getByText("6. 가로 쪽, 2단").first().scrollIntoViewIfNeeded().catch(() => {}); await p.waitForTimeout(600);
    await t.shot("out/conv-doc-doc-rich-editor-p4.png"); console.log("    스크린숏 test/out/conv-doc-doc-rich-editor-p4.png");
  }
  await t.close();
}
stop();

// ⑤ 큰 문서 변환 시간(big200.docx → .doc, 시험 때만 만든다)
{
  console.log("\n── 큰 문서 ──");
  let big = path.join(SAMPLES, "big200.docx");
  if (!fs.existsSync(big)) { try { execFileSync("node", [path.join(HERE, "gen", "make-big.mjs")], { stdio: "ignore" }); } catch (e) { /* 없으면 건너뜀 */ } }
  if (fs.existsSync(big)) {
    const d = path.join(TMP, "big"); fs.mkdirSync(d, { recursive: true }); fs.copyFileSync(big, path.join(d, "big200.docx"));
    soffice(["--convert-to", "doc:MS Word 97", "--outdir", d, path.join(d, "big200.docx")], d);
    const u8 = new Uint8Array(fs.readFileSync(path.join(d, "big200.doc")));
    const t0 = performance.now(); const r = await conv(u8); const ms = performance.now() - t0;
    const I = await info(r.bytes);
    ok(ms < 15000, `big200.doc (${(u8.length / 1024).toFixed(0)}KB, 문단 ${I.paras.length}, 표 ${I.tables.length}) 변환 ${ms.toFixed(0)}ms`);
    const chk = await checkDocx(Buffer.from(r.bytes), { xsd: false });
    ok(chk.errors.length === 0, `큰 문서 docx 구조 오류 0 (${chk.errors.length})`);
  } else console.log("big200.docx 없음 — 건너뜀");
}
