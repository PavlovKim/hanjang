// OpenDocument 발표(.odp) → .pptx 변환기 시험 — node test/conv-odp.test.mjs
// ① node 에서 변환 → pptx 구조 검사(pptx-validate: 구조 · python-pptx · LibreOffice)
// ② 내용 대조(슬라이드 수 · 글 · 그림 · 표 · 노트 · 숨김 · 전환 · 차트)
// ③ 결과 pptx 와 원본 odp 를 LibreOffice 로 PNG 로 그려 쪽마다 픽셀 차이 비교 + 나란히 놓은 그림(test/out/odp/)
// ④ 결과를 test/samples/_conv-*.pptx 로 쓰고 우리 편집기에서 열어 오류 0 · 바깥 요청 0 · 슬라이드 보임(스크린숏 test/out/odp/)
// ⑤ 손으로 짠 작은 odp(꺾은선·다각형·사각형·원·호·선·draw:points) · 평면 .fodp · 깨진 입력
// 견본이 없으면 test/gen/make-odp-samples.mjs 로 만든다(LibreOffice 필요). LibreOffice 는 시험 도구로만, 혼자 쓰는 프로필로.
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import vm from "node:vm";
import { execFileSync } from "node:child_process"; import { createRequire } from "node:module"; import { fileURLToPath } from "node:url";
import { validatePptx } from "./pptx-validate.mjs";
import { open, stop } from "./lib.mjs";
const require = createRequire(import.meta.url);
const HERE = path.dirname(fileURLToPath(import.meta.url)), ROOT = path.resolve(HERE, ".."), SAM = path.join(HERE, "samples"), OUT = path.join(HERE, "out/odp");
fs.mkdirSync(OUT, { recursive: true });
const JSZip = require("../build/node_modules/jszip");
globalThis.JSZip = JSZip;
vm.runInThisContext(fs.readFileSync(path.join(ROOT, "ext/media/lib/xlsx.full.min.js"), "utf8"));
vm.runInThisContext(fs.readFileSync(path.join(ROOT, "ext/media/lib/conv-odp.js"), "utf8"));
const conv = globalThis.FxConv.odp2pptx;
const PROFILE = "file:///tmp/claude-1000/lo-odp";
let pass = 0, fails = 0;
const ok = (c, m) => { console.log((c ? "  ✓ " : "  ✗ ") + m); if (c) pass++; else fails++; };

if (!fs.existsSync(path.join(SAM, "t.odp")) || !fs.existsSync(path.join(SAM, "odp-features.odp"))) execFileSync("node", [path.join(HERE, "gen/make-odp-samples.mjs")], { stdio: "inherit" });

const strip = (s) => s.replace(/\s+/g, "");
const xmlText = (x) => (x.match(/<a:t>([^<]*)<\/a:t>/g) || []).map((t) => t.slice(5, -6)).join("").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&");
// odp 쪽마다 보이는 글(노트 제외)
async function odpFacts(buf) {
  const z = await JSZip.loadAsync(buf), c = await z.file("content.xml").async("string");
  const pages = c.split(/<draw:page /).slice(1).map((p) => p.split("</draw:page>")[0].replace(/^[^>]*>/, ""));
  const txt = (s) => s.replace(/<text:s text:c="(\d+)"\/>/g, (m, n) => " ".repeat(+n)).replace(/<text:s\/>/g, " ").replace(/<(?!\/?text:(p|span|a|s|h)\b)[^>]+>/g, "").replace(/<[^>]+>/g, "").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&").replace(/&quot;/g, '"');
  return pages.map((p) => {
    const notes = (p.match(/<presentation:notes[\s\S]*?<\/presentation:notes>/) || [""])[0], body = p.replace(notes, "").replace(/<anim:par[\s\S]*<\/anim:par>/, "").replace(/<svg:(desc|title)>[\s\S]*?<\/svg:(desc|title)>/g, "").replace(/<draw:object\b[\s\S]*?<\/draw:object>/g, "<draw:object/>");
    const nf = (notes.match(/presentation:class="notes"[\s\S]*?<\/draw:frame>/) || [""])[0];
    return { text: strip(txt(body.replace(/<text:page-number>[^<]*<\/text:page-number>/g, ""))), notes: strip(txt(nf.replace(/^[^>]*>/, ""))), images: (body.match(/<draw:frame[^>]*><draw:image/g) || []).length, tables: (body.match(/<table:table[ >]/g) || []).length, hidden: false };
  });
}
async function pptxFacts(buf) {
  const z = await JSZip.loadAsync(buf), n = Object.keys(z.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f)).length, out = [];
  for (let i = 1; i <= n; i++) {
    const s = await z.file(`ppt/slides/slide${i}.xml`).async("string"), rel = await z.file(`ppt/slides/_rels/slide${i}.xml.rels`).async("string");
    const nm = /notesSlides\/(notesSlide\d+\.xml)/.exec(rel), notes = nm ? xmlText(await z.file("ppt/notesSlides/" + nm[1]).async("string")) : "";
    const body = s.replace(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*?<p:ph type="(sldNum|ftr|dt)"[\s\S]*?<\/p:sp>/g, "");
    out.push({ xml: s, text: strip(xmlText(body)), notes: strip(notes), images: (s.match(/<p:pic>/g) || []).length, tables: (s.match(/<a:tbl>/g) || []).length, hidden: /<p:sld [^>]*show="0"/.test(s), transition: (/<p:transition[^>]*>(<p:\w+)/.exec(s) || [])[1], charts: (s.match(/<c:chart /g) || []).length });
  }
  return out;
}
function loRender(file, prefix) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "odpcmp-")), base = path.basename(file).replace(/\.\w+$/, "");
  execFileSync("soffice", [`-env:UserInstallation=${PROFILE}`, "--headless", "--convert-to", "pdf", "--outdir", dir, file], { stdio: "ignore", timeout: 180000 });
  execFileSync("pdftoppm", ["-png", "-r", "40", path.join(dir, base + ".pdf"), path.join(OUT, prefix)]);
  fs.rmSync(dir, { recursive: true, force: true });
  return fs.readdirSync(OUT).filter((f) => f.startsWith(prefix + "-") && f.endsWith(".png")).sort((a, b) => +a.match(/-(\d+)\.png$/)[1] - +b.match(/-(\d+)\.png$/)[1]).map((f) => path.join(OUT, f));
}
// 쪽마다 평균 픽셀 차이(0~255) 와 나란히 놓은 그림 — 파이썬 PIL
function compare(a, b, sideBySide) {
  const py = `import sys,json\nfrom PIL import Image, ImageChops, ImageStat\nA=json.loads(sys.argv[1]);B=json.loads(sys.argv[2]);out=[];rows=[]\nfor x,y in zip(A,B):\n  i=Image.open(x).convert('L');j=Image.open(y).convert('L').resize(i.size)\n  out.append(round(ImageStat.Stat(ImageChops.difference(i,j)).mean[0],2))\n  r=Image.new('RGB',(i.width*2+8,i.height),'gray');r.paste(Image.open(x).convert('RGB'),(0,0));r.paste(Image.open(y).convert('RGB').resize(i.size),(i.width+8,0));rows.append(r)\nif rows:\n  g=Image.new('RGB',(rows[0].width,sum(r.height+6 for r in rows)),'black');yy=0\n  for r in rows: g.paste(r,(0,yy));yy+=r.height+6\n  g.save(sys.argv[3])\nprint(json.dumps(out))`;
  return JSON.parse(execFileSync("python3", ["-c", py, JSON.stringify(a), JSON.stringify(b), sideBySide]).toString());
}

const times = {};
for (const [src, outName, expect] of [["t.odp", "_conv-t.pptx", { slides: 11 }], ["odp-features.odp", "_conv-odp-features.pptx", { slides: 7 }]]) {
  console.log(`\n■ ${src}`);
  const buf = fs.readFileSync(path.join(SAM, src));
  const t0 = performance.now(); const r = await conv(new Uint8Array(buf)); const ms = Math.round(performance.now() - t0); times[src] = ms;
  console.log(`  변환 ${ms}ms · ${buf.length}B → ${r.bytes.length}B · 경고: ${r.warnings.length ? r.warnings.join(" / ") : "없음"}`);
  ok(r.bytes instanceof Uint8Array && r.bytes.length > 1000, "pptx 바이트(Uint8Array)");
  ok(Array.isArray(r.warnings), "warnings 배열");
  fs.writeFileSync(path.join(SAM, outName), r.bytes);
  // ① 구조
  console.log(" ① 구조 검사");
  const v = await validatePptx(Buffer.from(r.bytes), { python: true, lo: true });
  ok(v.problems.length === 0, `구조 문제 없음 ${v.problems.slice(0, 5).join(" | ")}`);
  ok(v.info.slides === expect.slides, `슬라이드 ${v.info.slides}장`);
  ok(/^\d+ \d+$/.test(v.info.python || "") || /건너뜀/.test(v.info.python || ""), `python-pptx 열기 (${v.info.python})`);
  ok(v.info.loPages >= 1, `LibreOffice PDF ${v.info.loPages}쪽`);
  // ② 내용
  console.log(" ② 내용 대조");
  const A = await odpFacts(buf), B = await pptxFacts(r.bytes);
  ok(A.length === B.length, `쪽 수 같음 ${A.length}=${B.length}`);
  let textOk = 0, notesOk = 0, imgOk = 0, tblOk = 0;
  for (let i = 0; i < A.length; i++) {
    const a = A[i], b = B[i]; if (!b) continue;
    const missing = [...a.text].filter((ch, k) => !b.text.includes(a.text.slice(k, k + 4))).length;   // 4글자 조각이 모두 있는지
    if (a.text.length === 0 || missing <= 3) textOk++; else console.log(`    ${i + 1}쪽 글 차이: odp「${a.text.slice(0, 80)}」 pptx「${b.text.slice(0, 80)}」`);
    if (a.notes === b.notes) notesOk++; else console.log(`    ${i + 1}쪽 노트 차이: 「${a.notes}」 ≠ 「${b.notes}」`);
    if (a.images === b.images) imgOk++; else console.log(`    ${i + 1}쪽 그림 수 ${a.images} ≠ ${b.images}`);
    if (a.tables === b.tables) tblOk++; else console.log(`    ${i + 1}쪽 표 수 ${a.tables} ≠ ${b.tables}`);
  }
  ok(textOk === A.length, `글 일치 ${textOk}/${A.length}쪽`);
  ok(notesOk === A.length, `노트 일치 ${notesOk}/${A.length}쪽`);
  ok(imgOk === A.length, `그림 수 일치 ${imgOk}/${A.length}쪽 (모두 ${B.reduce((s, x) => s + x.images, 0)}개)`);
  ok(tblOk === A.length, `표 수 일치 ${tblOk}/${A.length}쪽`);
  if (src === "odp-features.odp") {
    const z = await JSZip.loadAsync(r.bytes), names = Object.keys(z.files);
    ok(B[6].hidden && !B[0].hidden, "숨긴 슬라이드(7쪽) show=0");
    ok(B[0].transition === "<p:fade" && B[1].transition === "<p:push" && B[2].transition === "<p:wipe", `전환 페이드·밀기·닦아내기 (${B.slice(0, 3).map((x) => x.transition).join(",")})`);
    ok(/advTm="8000"/.test(B[0].xml), "자동 넘김 8초");
    ok(B[5].charts === 1 && names.some((n) => /charts\/chart1\.xml$/.test(n)) && names.some((n) => /embeddings\/.*\.xlsx$/.test(n)), "차트 → c:chart + 내장 통합 문서");
    const ch = await z.file("ppt/charts/chart1.xml").async("string");
    ok(/<c:barChart>/.test(ch) && (ch.match(/<c:ser>/g) || []).length === 2 && /어린이/.test(ch) && /<c:v>31<\/c:v>/.test(ch) && /2F6B4F/.test(ch), "차트 계열 2개 · 이름 · 값 · 색");
    ok(/<p:ph type="ctrTitle"\/>/.test(B[0].xml) && /<p:ph type="subTitle" idx="1"\/>/.test(B[0].xml), "제목 슬라이드 자리표시자 ctrTitle · subTitle");
    ok(/<p:ph idx="1"\/>/.test(B[1].xml) && /lvl="2"[^>]*>[\s\S]*?셋째 수준/.test(B[1].xml), "본문 자리표시자 · 3수준 글머리");
    ok(/<a:buAutoNum type="arabicPeriod"\/>/.test(B[1].xml), "번호 목록 arabicPeriod");
    ok(/<a:hlinkClick r:id="rId\d+"\/>/.test(B[1].xml), "하이퍼링크");
    ok(/baseline="33000"/.test(B[1].xml) && /strike="sngStrike"/.test(B[1].xml) && /u="sng"/.test(B[1].xml), "위 첨자 · 취소선 · 밑줄");
    ok(/<a:ea typeface="Noto Serif CJK KR"\/>/.test(B[1].xml), "한글 글꼴은 ea 로");
    ok(/<p:ph type="sldNum"[^>]*>[\s\S]*?<a:fld [^>]*type="slidenum"/.test(B[1].xml) && /<p:ph type="ftr"[\s\S]*?견본마을 작은 도서관/.test(B[1].xml), "쪽 번호 필드 · 바닥글");
    ok(/rot="19800000"/.test(B[2].xml), "회전 30°(반시계) → rot 330°");
    ok(/flipH="1"[\s\S]*?prst="rtTriangle"/.test(B[2].xml), "뒤집은 직각삼각형 flipH");
    ok(/<a:path path="circle">/.test(B[0].xml) && /<a:lin ang=/.test(B[2].xml), "방사·선형 그라데이션");
    ok(/<a:pattFill prst="(wdUpDiag|upDiag)"/.test(B[2].xml) && /<a:alpha val="50000"\/>/.test(B[2].xml) && /<a:outerShdw/.test(B[2].xml), "빗금 · 반투명 · 그림자");
    ok(/<a:blipFill[^>]*><a:blip r:embed/.test(B[2].xml) && /<a:custGeom>/.test(B[2].xml), "그림 채우기 · 사용자 모양(custGeom: 웃는 얼굴)");
    ok(/<a:tailEnd type="triangle"/.test(B[3].xml) && /<a:headEnd type="oval"/.test(B[3].xml) && /prstDash val="(sysDash|dash|lgDash)"/.test(B[3].xml), "화살촉 · 동그라미 끝 · 점선");
    ok(/<p:cxnSp>[\s\S]*?<a:stCxn id="\d+" idx="3"\/><a:endCxn id="\d+" idx="0"\/>/.test(B[3].xml), "연결선 이음(오른쪽→위)");
    ok(/<a:srcRect l="2\d\d\d\d"[^>]*r="2\d\d\d\d"/.test(B[4].xml) && /flipH="1"[\s\S]*?<\/p:pic>/.test(B[4].xml), "그림 자르기 · 좌우 뒤집기");
    ok(/gridSpan="2"/.test(B[4].xml) && /rowSpan="2"/.test(B[4].xml) && /hMerge="1"/.test(B[4].xml) && /vMerge="1"/.test(B[4].xml), "표 칸 합치기(가로·세로)");
    ok(/<a:lnT w="2\d{4}"[^>]*><a:solidFill><a:srgbClr val="C46A00"/.test(B[4].xml) && /FFF3C4/.test(B[4].xml), "표 칸 테두리 · 칸 색");
    ok(/<p:grpSp>/.test(B[5].xml), "묶음 grpSp");
    ok(/showMasterSp="0"/.test(B[6].xml) && /<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFF8E7"/.test(B[6].xml), "숨긴 슬라이드: 마스터 도형 숨김 · 자체 배경");
    const m1 = await z.file("ppt/slideMasters/slideMaster1.xml").async("string"), m2 = await z.file("ppt/slideMasters/slideMaster2.xml").async("string");
    ok(/<p:bg><p:bgPr><a:gradFill/.test(m1) && /1E2A38/.test(m2) && /prst="donut"|<a:custGeom>/.test(m2), "마스터 둘: 그라데이션 배경 · 어두운 배경 · 장식 도형");
    ok(/<p:titleStyle><a:lvl1pPr[^>]*algn="ctr"[\s\S]*?2F6B4F/.test(m1) && /<p:bodyStyle>[\s\S]*?<a:buChar char="●"\/>/.test(m1), "마스터 글 스타일(제목 색 · 본문 글머리)");
  }
  // ③ 렌더 비교
  console.log(" ③ LibreOffice 렌더 비교");
  const tag = src.replace(/\.odp$/, "");
  for (const f of fs.readdirSync(OUT)) if (f.startsWith(`${tag}-src-`) || f.startsWith(`${tag}-conv-`)) fs.unlinkSync(path.join(OUT, f));
  const pa = loRender(path.join(SAM, src), `${tag}-src`), pb = loRender(path.join(SAM, outName), `${tag}-conv`);
  ok(pa.length === pb.length && pa.length > 0, `렌더 쪽 수 같음 ${pa.length}=${pb.length}`);
  const diffs = compare(pa, pb, path.join(OUT, `${tag}-side.png`));
  console.log(`    쪽별 평균 픽셀 차이(0~255): ${diffs.join(" · ")} — 나란히: test/out/odp/${tag}-side.png`);
  // odp-features 는 LibreOffice 자신의 렌더 차이(자체 차트 꾸밈 · 바닥글 자리 · 경로 없는 구름을 안 그림)가 섞여 문턱을 조금 높인다
  const lim = src === "t.odp" ? 3 : 12;
  ok(diffs.every((d) => d < lim), `모든 쪽 차이 < ${lim} (가장 큰 ${Math.max(...diffs)})`);
  // ④ 우리 편집기에서 열기
  console.log(" ④ 편집기에서 열기");
  const t = await open(outName, { width: 1500, height: 950 });
  const api = (fn, ...a) => t.page.evaluate(([fn, a]) => { const x = window.__fraxgenState().api; return typeof x[fn] === "function" ? x[fn](...a) : x[fn]; }, [fn, a]);
  await t.page.waitForTimeout(600);
  const msgs = await t.msgs();
  ok(msgs.some((m) => m.type === "log" && /열기 끝/.test(m.msg)), "열기 끝");
  ok(t.errors.length === 0, `페이지 오류 0 ${t.errors.slice(0, 2).join(" | ")}`);
  ok(t.external.length === 0, `바깥 요청 0 ${t.external.slice(0, 2).join(" ")}`);
  ok((await api("count")) === expect.slides, `편집기 슬라이드 ${await api("count")}장`);
  const vis = await t.page.evaluate(() => { const s = document.querySelectorAll(".px-sh"); let n = 0; for (const e of s) { const r = e.getBoundingClientRect(); if (r.width > 2 && r.height > 2) n++; } return { shapes: n, thumbs: document.querySelectorAll(".px-thumb").length }; });
  ok(vis.shapes > 2 && vis.thumbs === expect.slides, `슬라이드 보임(도형 ${vis.shapes}개 · 축소판 ${vis.thumbs}개)`);
  await t.shot(`out/odp/${tag}-editor-1.png`);
  const shotIdx = src === "t.odp" ? [1, 5] : [1, 2, 3, 4, 5];
  for (const k of shotIdx) { await t.page.locator(".px-thumb").nth(k).click(); await t.page.waitForTimeout(300); await t.shot(`out/odp/${tag}-editor-${k + 1}.png`); }
  ok(t.errors.length === 0, `쪽 넘기는 동안 오류 0`);
  const saved = await t.save();
  const v2 = await validatePptx(saved, { python: false });
  ok(v2.problems.length === 0 && v2.info.slides === expect.slides, `편집기에서 다시 저장해도 구조 문제 없음 (${v2.info.slides}장)`);
  await t.close();
}
stop();

// ⑤ 손 odp · 평면 · 깨진 입력
console.log("\n■ 손으로 짠 odp · 평면 fodp · 깨진 입력");
const NS = `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"`;
const autoSt = `<office:automatic-styles><style:page-layout style:name="PM1"><style:page-layout-properties fo:page-width="25.4cm" fo:page-height="19.05cm"/></style:page-layout><style:style style:name="g1" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#ff0000" draw:stroke="solid" svg:stroke-color="#0000ff" svg:stroke-width="0.1cm"/></style:style></office:automatic-styles>`;
const masters = `<office:master-styles><style:master-page style:name="M" style:page-layout-name="PM1"/></office:master-styles>`;
const pageBody = `<draw:page draw:name="p1" draw:master-page-name="M">
<draw:polygon draw:style-name="g1" svg:x="1cm" svg:y="1cm" svg:width="4cm" svg:height="3cm" svg:viewBox="0 0 4000 3000" draw:points="0,3000 2000,0 4000,3000"/>
<draw:polyline draw:style-name="g1" svg:x="6cm" svg:y="1cm" svg:width="4cm" svg:height="3cm" svg:viewBox="0 0 4000 3000" svg:points="0,0 4000,3000"/>
<draw:rect draw:style-name="g1" svg:x="1cm" svg:y="5cm" svg:width="4cm" svg:height="2cm" draw:corner-radius="0.5cm"><text:p>사각 <text:s text:c="2"/>글</text:p></draw:rect>
<draw:ellipse draw:style-name="g1" svg:x="6cm" svg:y="5cm" svg:width="4cm" svg:height="2cm"/>
<draw:circle draw:style-name="g1" draw:kind="section" draw:start-angle="0" draw:end-angle="90" svg:x="11cm" svg:y="5cm" svg:width="3cm" svg:height="3cm"/>
<draw:line draw:style-name="g1" svg:x1="10cm" svg:y1="10cm" svg:x2="2cm" svg:y2="9cm"/>
<draw:custom-shape draw:style-name="g1" svg:x="12cm" svg:y="1cm" svg:width="4cm" svg:height="3cm"><draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:type="mso-spt9999" draw:enhanced-path="M 0 0 L ?f0 21600 W 0 0 21600 21600 21600 10800 0 10800 Z N" ><draw:equation draw:name="f0" draw:formula="width/2+$0 " /></draw:enhanced-geometry></draw:custom-shape>
</draw:page>`;
const zip = new JSZip(); zip.file("mimetype", "application/vnd.oasis.opendocument.presentation");
zip.file("content.xml", `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS} office:version="1.3">${autoSt}<office:body><office:presentation>${pageBody}</office:presentation></office:body></office:document-content>`);
zip.file("styles.xml", `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS} office:version="1.3"><office:styles/>${autoSt}${masters}</office:document-styles>`);
const hand = await conv(await zip.generateAsync({ type: "uint8array" }));
const hz = await JSZip.loadAsync(hand.bytes), hs = await hz.file("ppt/slides/slide1.xml").async("string"), hp = await hz.file("ppt/presentation.xml").async("string");
ok(/<p:sldSz cx="9144000" cy="6858000"\/>/.test(hp), "쪽 크기 25.4×19.05cm → 9144000×6858000");
ok((hs.match(/<a:custGeom>/g) || []).length === 3, `다각형 · 꺾은선 · 수식 경로 → custGeom 3개 (${(hs.match(/<a:custGeom>/g) || []).length})`);
ok(/<a:path w="1440000" h="1080000"><a:moveTo><a:pt x="0" y="1080000"\/><\/a:moveTo><a:lnTo><a:pt x="720000" y="0"\/>/.test(hs), "draw:points 좌표 → EMU");
ok(/fill="none"/.test(hs), "꺾은선은 채우지 않음");
ok(/prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 25000"\/>/.test(hs), "모서리 반지름 → roundRect adj");
ok(/prst="ellipse"/.test(hs) && /prst="pie"/.test(hs), "원 · 부채꼴");
ok(/<p:cxnSp>[\s\S]*?flipH="1"[^>]*><a:off x="720000" y="3240000"\/>/.test(hs), "선 방향(오른쪽→왼쪽) flipH");
ok(/<a:arcTo /.test(hs), "W(시계 호) → arcTo");
ok(xmlText(hs).includes("사각   글"), "text:s 공백 유지");
const v3 = await validatePptx(Buffer.from(hand.bytes), { python: true });
ok(v3.problems.length === 0, `손 odp 결과 구조 문제 없음 ${v3.problems.join(" | ")}`);
// 평면 fodp
const fodp = `<?xml version="1.0" encoding="UTF-8"?><office:document ${NS} office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.presentation">${autoSt}${masters}<office:body><office:presentation>${pageBody}</office:presentation></office:body></office:document>`;
const fl = await conv(new TextEncoder().encode(fodp));
const fz = await JSZip.loadAsync(fl.bytes);
ok((await fz.file("ppt/slides/slide1.xml").async("string")).includes("사각"), "평면 .fodp 도 변환");
let threw = ""; try { await conv(new Uint8Array([1, 2, 3, 4, 5])); } catch (e) { threw = e.message; }
ok(/OpenDocument/.test(threw), `깨진 입력은 한국어 오류 (${threw})`);
const ez = new JSZip(); ez.file("mimetype", "x"); ez.file("META-INF/manifest.xml", '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="content.xml"><manifest:encryption-data/></manifest:file-entry></manifest:manifest>'); ez.file("content.xml", "x");
threw = ""; try { await conv(await ez.generateAsync({ type: "uint8array" })); } catch (e) { threw = e.message; }
ok(/암호/.test(threw), `암호 문서 오류 (${threw})`);

console.log(`\n변환 시간: ${Object.entries(times).map(([k, v]) => `${k} ${v}ms`).join(" · ")}`);
console.log(fails ? `\n실패 ${fails}개 / 통과 ${pass}개` : `\n모두 통과 (${pass}개)`);
process.exit(fails ? 1 : 0);
