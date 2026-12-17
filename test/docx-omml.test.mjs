// Word 수식(OMML) 변환 모듈 시험: LaTeX → temml → OMML → LaTeX 왕복, Word 가 저장한 모양 읽기, LibreOffice 로 그려지는지
import fs from "node:fs"; import path from "node:path"; import os from "node:os"; import { execFileSync } from "node:child_process";
import temml from "../build/node_modules/temml/dist/temml.mjs";
import JSZip from "../build/node_modules/jszip/lib/index.js";
import { ommlToLatex, mathmlToOmml, latexToOmml, parseXml, OMML_NS } from "../build/fx-omml.mjs";

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
const OUT = path.join(ROOT, "test/out"); fs.mkdirSync(OUT, { recursive: true });
let pass = 0, fail = 0;
const ok = (c, m) => { console.log((c ? "통과 " : "실패 ") + m); if (c) pass++; else { fail++; process.exitCode = 1; } };

// 태그 짝 검사(직접): 여는/닫는 태그가 스택으로 맞는지
function wellFormed(xml) {
  const st = [], re = /<(\/?)([A-Za-z_][\w:.-]*)([^>]*?)(\/?)>/g; let m, last = 0;
  while ((m = re.exec(xml))) {
    if (/[<>]/.test(xml.slice(last, m.index))) return "꺾쇠가 이스케이프 안 됨";
    last = re.lastIndex;
    if (m[1]) { if (st.pop() !== m[2]) return "닫는 태그 어긋남: " + m[2]; }
    else if (!m[4]) st.push(m[2]);
  }
  return st.length ? "안 닫힌 태그: " + st.join(",") : "";
}
// ECMA-376 자식 순서 검사(주요 요소만)
const ORDER = {
  f: /^(fPr,)?num,den$/, nary: /^(naryPr,)?sub,sup,e$/, sSup: /^(sSupPr,)?e,sup$/, sSub: /^(sSubPr,)?e,sub$/, sSubSup: /^(sSubSupPr,)?e,sub,sup$/,
  sPre: /^(sPrePr,)?sub,sup,e$/, rad: /^(radPr,)?deg,e$/, d: /^(dPr,)?e(,e)*$/, acc: /^(accPr,)?e$/, bar: /^(barPr,)?e$/, func: /^(funcPr,)?fName,e$/,
  limLow: /^(limLowPr,)?e,lim$/, limUpp: /^(limUppPr,)?e,lim$/, groupChr: /^(groupChrPr,)?e$/, m: /^(mPr,)?mr(,mr)*$/, mr: /^e(,e)*$/,
  eqArr: /^(eqArrPr,)?e(,e)*$/, borderBox: /^(borderBoxPr,)?e$/, box: /^(boxPr,)?e$/, phant: /^(phantPr,)?e$/,
  naryPr: /^(chr,)?(limLoc,)?(grow,)?(subHide,)?(supHide,)?$/, dPr: /^(begChr,)?(sepChr,)?(endChr,)?(grow,)?(shp,)?$/, r: /^(rPr,)?(t)?$/,
};
function schemaErr(xml) {
  const bad = [];
  (function walk(n) {
    for (const k of n.kids) if (k.local) {
      const seq = k.kids.filter((x) => x.local).map((x) => x.local).join(",");
      const re = k.prefix === "m" && ORDER[k.local];
      if (re && !re.test(seq + (k.local.endsWith("Pr") ? "," : ""))) bad.push(`${k.local}[${seq}]`);
      walk(k);
    }
  })(parseXml(xml));
  return bad.join(" ");
}
// 보이는 글자열: temml 이 그린 MathML 의 글자에서 보이지 않는 문자·공백을 뺀 것
const glyphs = (tex) => temml.renderToString(tex, { xml: true, throwOnError: true }).replace(/<annotation[\s\S]*?<\/annotation>/g, "")
  .replace(/<[^>]+>/g, "").replace(/&gt;/g, ">").replace(/&lt;/g, "<").replace(/&amp;/g, "&").replace(/[\s⁡-⁤​]/g, "");
const parses = (tex) => { try { temml.renderToString(tex, { throwOnError: true }); return true; } catch (e) { return e.message; } };

/* ── 1. 왕복 ── */
const CASES = [
  ["\\frac{a}{b}", ["\\frac"]], ["x^2+y^2=z^2", []], ["\\sqrt{x}", ["\\sqrt"]], ["\\sqrt[3]{x}", ["\\sqrt["]],
  ["\\sum_{i=1}^{n} i^2", ["\\sum"]], ["\\int_0^1 f(x)\\,dx", ["\\int"]], ["\\lim_{x\\to 0}\\frac{\\sin x}{x}", ["\\lim", "\\sin", "\\frac"]],
  ["\\left(\\frac{a}{b}\\right)", ["\\left(", "\\frac"]], ["\\begin{pmatrix}1&2\\\\3&4\\end{pmatrix}", ["pmatrix"]], ["\\hat{x}", ["\\hat"]],
  ["\\overline{AB}", ["\\overline"]], ["\\alpha+\\beta\\le\\gamma", ["\\alpha", "\\beta", "\\gamma"]], ["e^{i\\pi}+1=0", ["\\pi"]],
  ["x_{i}^{2}", []], ["\\binom{n}{k}", ["\\binom"]], ["\\mathrm{d}x", ["\\mathrm{d}"]], ["\\sin\\theta", ["\\sin", "\\theta"]],
  ["a\\cdot b", ["\\cdot"]], ["\\infty", ["\\infty"]], ["\\{x\\mid x>0\\}", ["\\{", "\\mid"]], ["\\vec{v}+\\tilde{a}+\\bar{b}+\\dot{c}", ["\\vec", "\\tilde", "\\bar", "\\dot"]],
  ["\\underbrace{a+b}_{n}", ["\\underbrace"]], ["\\overbrace{x+y}^{k}", ["\\overbrace"]], ["\\begin{aligned}a&=b+c\\\\d&=e\\end{aligned}", ["aligned", "&"]],
  ["\\begin{bmatrix}a&b\\\\c&d\\end{bmatrix}", ["bmatrix"]], ["\\begin{vmatrix}a&b\\\\c&d\\end{vmatrix}", ["vmatrix"]],
  ["f(x)=\\begin{cases}1&x>0\\\\0&x\\le 0\\end{cases}", ["cases"]], ["\\boxed{E=mc^2}", ["\\boxed"]], ["\\log_2 x+\\ln y", ["\\log", "\\ln"]],
  ["\\prod_{k=1}^{n} k \\cdot \\oint_C F", ["\\prod", "\\oint"]], ["\\forall x\\in\\mathbb{R},\\ \\exists y", ["\\forall", "\\in", "\\mathbb{R}", "\\exists"]],
  ["\\nabla\\cdot\\vec{E}=\\frac{\\rho}{\\varepsilon_0}", ["\\nabla", "\\vec", "\\frac", "\\rho"]], ["\\partial_t u = \\Delta u", ["\\partial", "\\Delta"]],
  ["a\\pm b\\times c\\div d\\neq e\\ge f\\to g", ["\\pm", "\\times", "\\div", "\\ne", "\\ge", "\\to"]], ["\\text{if } x<1", ["\\text{if"]],
  ["\\operatorname{foo}(x)", ["\\operatorname{foo}"]], ["\\left[0,1\\right)", ["\\left[", "\\right)"]], ["\\sin^2\\theta+\\cos^2\\theta=1", ["\\sin", "\\cos"]],
  ["x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}", ["\\frac", "\\sqrt", "\\pm"]], ["\\int\\limits_a^b g", ["\\int\\limits"]],
];
const sumOmml = [];
for (const [tex, keys] of CASES) {
  let om = "", back = "", err = "";
  try { om = latexToOmml(tex, temml, { display: false }); back = ommlToLatex(om); } catch (e) { err = e.message; }
  const wf = om ? wellFormed(om) : "만들지 못함";
  const sc = om ? schemaErr(om) : "";
  const p = back ? parses(back) : "빈 결과";
  let same = false;
  if (p === true) { try { same = glyphs(tex) === glyphs(back); } catch { same = false; } }
  const keep = keys.every((k) => back.includes(k));
  ok(!err && !wf && !sc && p === true && same && keep,
    `왕복 ${tex}  →  ${back}` + (err ? ` [오류 ${err}]` : "") + (wf ? ` [XML ${wf}]` : "") + (sc ? ` [순서 ${sc}]` : "") +
    (p !== true ? ` [temml ${p}]` : "") + (p === true && !same ? ` [글자 다름 ${glyphs(tex)} / ${glyphs(back)}]` : "") + (!keep ? " [핵심 토큰 빠짐]" : ""));
  sumOmml.push([tex, om]);
}
// 표시(display) 형식과 이름공간
const disp = latexToOmml("\\sum_{i=1}^{n} i", temml, { display: true });
ok(disp.startsWith(`<m:oMathPara xmlns:m="${OMML_NS}"><m:oMath>`) && disp.endsWith("</m:oMath></m:oMathPara>"), "display 는 oMathPara + 이름공간");
ok(/<m:limLoc m:val="undOvr"\/>/.test(disp) && /<m:sub>.*<\/m:sub><m:sup>.*<\/m:sup><m:e>/.test(disp), "display 합은 nary undOvr, sub·sup·e 순서");
const inl = latexToOmml("x", temml);
ok(inl === `<m:oMath xmlns:m="${OMML_NS}"><m:r><m:t>x</m:t></m:r></m:oMath>`, "inline 은 oMath 하나, 글자 런 모양");
ok(/<m:r><m:rPr><m:sty m:val="p"\/><\/m:rPr><m:t>2<\/m:t><\/m:r>/.test(latexToOmml("2", temml)), "숫자는 직립 런");
ok(latexToOmml("a<b \\& c", temml).includes("&lt;") && latexToOmml("a \\& b", temml).includes("&amp;"), "글자 XML 이스케이프");
ok(/<m:f><m:fPr><m:type m:val="noBar"\/><\/m:fPr>/.test(latexToOmml("\\binom{n}{k}", temml)), "binom 은 noBar 분수 + 괄호");
ok(/<m:radPr><m:degHide m:val="1"\/><\/m:radPr><m:deg><\/m:deg>/.test(latexToOmml("\\sqrt{x}", temml)), "sqrt 는 degHide + 빈 deg");
ok(/<m:func><m:fName><m:limLow><m:e><m:r><m:rPr><m:sty m:val="p"\/><\/m:rPr><m:t>lim/.test(latexToOmml("\\lim_{x\\to 0} x", temml)), "lim 은 func + limLow");
let threw = false; try { latexToOmml("\\frac{a", temml); } catch { threw = true; }
ok(threw, "LaTeX 문법 오류는 예외로 알림");
ok(mathmlToOmml('<math xmlns="http://www.w3.org/1998/Math/MathML" display="block"><mi>y</mi></math>').startsWith("<m:oMathPara"), "math display=block 이면 기본 display");

/* ── 2. Word 가 저장한 OMML 읽기 ── */
const W = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const CM = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>';
const r = (t, sty) => `<m:r>${sty ? `<m:rPr><m:sty m:val="${sty}"/></m:rPr>` : ""}${CM}<m:t>${t}</m:t></m:r>`;
const WORD = {
  근의공식: `<m:oMathPara ${W}><m:oMath>${r("x")}${r("=")}<m:f><m:fPr><m:ctrlPr>${CM}</m:ctrlPr></m:fPr><m:num>${r("-b±")}<m:rad><m:radPr><m:degHide m:val="1"/><m:ctrlPr>${CM}</m:ctrlPr></m:radPr><m:deg/><m:e><m:sSup><m:sSupPr><m:ctrlPr>${CM}</m:ctrlPr></m:sSupPr><m:e>${r("b")}</m:e><m:sup>${r("2")}</m:sup></m:sSup>${r("-4ac")}</m:e></m:rad></m:num><m:den>${r("2a")}</m:den></m:f></m:oMath></m:oMathPara>`,
  적분: `<m:oMath ${W}><m:nary><m:naryPr><m:limLoc m:val="subSup"/><m:ctrlPr>${CM}</m:ctrlPr></m:naryPr><m:sub>${r("0")}</m:sub><m:sup>${r("∞")}</m:sup><m:e><m:sSup><m:e>${r("e")}</m:e><m:sup>${r("-")}<m:sSup><m:e>${r("x")}</m:e><m:sup>${r("2")}</m:sup></m:sSup></m:sup></m:sSup><m:r><m:t>d</m:t></m:r>${r("x")}</m:e></m:nary>${r("=")}<m:f><m:num><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${r("π")}</m:e></m:rad></m:num><m:den>${r("2")}</m:den></m:f></m:oMath>`,
  합: `<m:oMath ${W}><m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr><m:sub>${r("k=1")}</m:sub><m:sup>${r("n")}</m:sup><m:e>${r("k")}</m:e></m:nary></m:oMath>`,
  행렬: `<m:oMath ${W}>${r("A")}${r("=")}<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/><m:ctrlPr>${CM}</m:ctrlPr></m:dPr><m:e><m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="2"/><m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs><m:ctrlPr>${CM}</m:ctrlPr></m:mPr><m:mr><m:e>${r("1")}</m:e><m:e>${r("0")}</m:e></m:mr><m:mr><m:e>${r("0")}</m:e><m:e>${r("1")}</m:e></m:mr></m:m></m:e></m:d></m:oMath>`,
  연립: `<m:oMathPara ${W}><m:oMath><m:eqArr><m:eqArrPr><m:ctrlPr>${CM}</m:ctrlPr></m:eqArrPr><m:e>${r("2x+y&amp;=5")}</m:e><m:e>${r("x-y&amp;=1")}</m:e></m:eqArr></m:oMath></m:oMathPara>`,
  함수극한: `<m:oMath ${W}><m:func><m:funcPr><m:ctrlPr>${CM}</m:ctrlPr></m:funcPr><m:fName><m:limLow><m:e>${r("lim", "p")}</m:e><m:lim>${r("n→∞")}</m:lim></m:limLow></m:fName><m:e><m:sSup><m:e><m:d><m:e>${r("1+")}<m:f><m:fPr><m:type m:val="lin"/></m:fPr><m:num>${r("1")}</m:num><m:den>${r("n")}</m:den></m:f></m:e></m:d></m:e><m:sup>${r("n")}</m:sup></m:sSup></m:e></m:func></m:oMath>`,
  악센트묶음: `<m:oMath ${W}><m:acc><m:e>${r("θ")}</m:e></m:acc>${r("+")}<m:acc><m:accPr><m:chr m:val="⃗"/></m:accPr><m:e>${r("F")}</m:e></m:acc>${r("+")}<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${r("z")}</m:e></m:bar>${r("+")}<m:limLow><m:e><m:groupChr><m:e>${r("a+b")}</m:e></m:groupChr></m:e><m:lim>${r("2")}</m:lim></m:limLow>${r("+")}<m:func><m:fName>${r("sin", "p")}</m:fName><m:e>${r("x")}</m:e></m:func></m:oMath>`,
  기타: `<m:oMath ${W}><m:sPre><m:sub>${r("1")}</m:sub><m:sup>${r("2")}</m:sup><m:e>${r("X")}</m:e></m:sPre><m:borderBox><m:e>${r("y")}</m:e></m:borderBox><m:phant><m:phantPr><m:show m:val="off"/></m:phantPr><m:e>${r("w")}</m:e></m:phant><m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr><m:e><m:eqArr><m:e>${r("1,&amp;x&gt;0")}</m:e><m:e>${r("0,&amp;x≤0")}</m:e></m:eqArr></m:e></m:d><m:d><m:dPr><m:begChr m:val="⟨"/><m:sepChr m:val="|"/><m:endChr m:val="⟩"/></m:dPr><m:e>${r("a")}</m:e><m:e>${r("b")}</m:e></m:d><m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>${r("p")}</m:num><m:den>${r("q")}</m:den></m:f><w:proofErr w:type="spellStart"/><m:unknownThing>${r("Q")}</m:unknownThing></m:oMath>`,
};
const WANT = {
  근의공식: ["\\frac{-b\\pm\\sqrt{b^{2}-4ac}}{2a}"], 적분: ["\\int_{0}^{\\infty}", "e^{-x^{2}}", "\\frac{\\sqrt{\\pi}}{2}"], 합: ["\\sum_{k=1}^{n} k"],
  행렬: ["\\begin{bmatrix}1 & 0 \\\\ 0 & 1\\end{bmatrix}"], 연립: ["\\begin{aligned}2x+y&=5 \\\\ x-y&=1\\end{aligned}"],
  함수극한: ["\\lim_{n\\to\\infty}", "1/n"], 악센트묶음: ["\\hat{\\theta}", "\\vec{F}", "\\overline{z}", "\\underbrace{a+b}_{2}", "\\sin x"],
  기타: ["{}_{1}^{2}X", "\\boxed{y}", "\\phantom{w}", "\\begin{cases}", "\\langle", "\\middle|", "\\genfrac", "Q"],
};
for (const [name, xml] of Object.entries(WORD)) {
  const tex = ommlToLatex(xml), p = parses(tex), miss = WANT[name].filter((w) => !tex.replace(/\s+/g, " ").includes(w));
  ok(p === true && !miss.length, `Word ${name}: ${tex}` + (p !== true ? ` [temml ${p}]` : "") + (miss.length ? ` [빠짐 ${miss.join(" , ")}]` : ""));
}
ok(ommlToLatex(WORD.근의공식 + WORD.근의공식.replace("<m:oMathPara", "<x")) !== "", "여러 조각이 와도 첫 수식을 읽음");
ok(ommlToLatex(`<m:oMathPara><m:oMath>${r("a")}</m:oMath><m:oMath>${r("b")}</m:oMath></m:oMathPara>`) === "a \\\\ b", "oMathPara 여러 줄은 \\\\ 로 잇기");
let safe = true; for (const junk of ["", "<m:oMath><m:f><m:num>", "<<>>&&", null, "<m:oMath><m:nary/></m:oMath>", "<m:d><m:dPr><m:begChr/></m:dPr></m:d>"]) { try { ommlToLatex(junk); } catch { safe = false; } }
ok(safe, "깨진 입력에도 예외 없음");
ok(ommlToLatex(`<m:oMath><m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>d</m:t></m:r><m:r><m:t>x</m:t></m:r></m:oMath>`) === "\\mathrm{d}x", "sty=p 는 \\mathrm");
ok(ommlToLatex(`<m:oMath><m:r><m:rPr><m:nor/></m:rPr><m:t>if x</m:t></m:r></m:oMath>`) === "\\text{if x}", "m:nor 는 \\text");
ok(ommlToLatex(`<m:oMath><m:r><m:t>𝐯∈ℝ</m:t></m:r></m:oMath>`) === "\\mathbf{v}\\in\\mathbb{R}", "수학 영숫자 → \\mathbf·\\mathbb");

/* ── 3. LibreOffice 로 그려지는지 ── */
const soffice = ["/usr/bin/soffice", "/usr/bin/libreoffice"].find((p) => fs.existsSync(p));
if (!soffice) ok(false, "LibreOffice(soffice) 없음");
else {
  const paras = [
    ["근의공식", latexToOmml("x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}", temml, { display: true })],
    ["적분", latexToOmml("\\int_0^1 f(x)\\,dx", temml, { display: true })],
    ["행렬", latexToOmml("\\begin{pmatrix}7&8\\\\9&5\\end{pmatrix}", temml, { display: true })],
    ["문장 속", latexToOmml("\\sum_{q=1}^{z} q^3", temml)],
    ["Word 저장본", WORD.행렬.replace(` ${W}`, "")],
  ];
  const body = paras.map(([lab, om]) => om.startsWith("<m:oMathPara") ? `<w:p><w:r><w:t>${lab}:</w:t></w:r></w:p><w:p>${om}</w:p>` : `<w:p><w:r><w:t xml:space="preserve">${lab}: </w:t></w:r>${om}</w:p>`).join("");
  const zip = new JSZip();
  zip.file("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="${OMML_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`);
  const docx = path.join(OUT, "docx-omml.docx"), pdf = path.join(OUT, "docx-omml.pdf");
  fs.writeFileSync(docx, await zip.generateAsync({ type: "nodebuffer" })); fs.rmSync(pdf, { force: true });
  const prof = fs.mkdtempSync(path.join(os.tmpdir(), "omml-lo-"));
  try {
    // 따로 만든 프로필로 띄워 이미 떠 있는 LibreOffice 와 섞이지 않게 한다(끝나면 스스로 닫힘)
    execFileSync(soffice, [`-env:UserInstallation=file://${prof}`, "--headless", "--convert-to", "pdf", "--outdir", OUT, docx], { timeout: 120000, stdio: "pipe" });
  } catch (e) { console.log("soffice 오류", e.message); }
  fs.rmSync(prof, { recursive: true, force: true });
  ok(fs.existsSync(pdf), "docx → pdf 변환");
  if (fs.existsSync(pdf)) {
    const raw = execFileSync("pdftotext", [pdf, "-"]).toString();
    fs.writeFileSync(path.join(OUT, "docx-omml.txt"), raw);
    // 수학 이탤릭 글자(𝑏 등)는 보통 글자로, 공백 제거
    const txt = [...raw.normalize("NFKC")].join("").replace(/\s+/g, "");
    console.log("  pdftotext:", raw.replace(/\s+/g, " ").slice(0, 200));
    for (const w of ["4ac", "2a", "b2", "±"]) ok(txt.includes(w), `PDF 에 근의 공식 글자 '${w}'`);
    ok(/dx/.test(txt) && txt.includes("f(x)") || txt.includes("f") && txt.includes("x"), "PDF 에 적분 글자");
    ok(txt.includes("78") || /7.*8.*9.*5/.test(txt), "PDF 에 행렬 원소");
    ok(txt.includes("q3") || /q.*3/.test(txt), "PDF 에 문장 속 수식");
  }
}
console.log(`\n합계: 통과 ${pass} / 실패 ${fail}`);
