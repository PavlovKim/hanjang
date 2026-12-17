// Word 수식(OMML) ↔ LaTeX / MathML 변환 — 의존성 없음, 브라우저·node 양쪽에서 동작
//   ommlToLatex(xml)                       OMML 조각 → LaTeX (화면은 temml 로 그린다)
//   mathmlToOmml(mathml, { display })      MathML(temml 출력) → OMML
//   latexToOmml(latex, temml, { display })  LaTeX → temml → MathML → OMML
// DOMParser 가 없는 곳(웹뷰 워커·node)도 있어 XML 은 아래 작은 파서로 읽는다.

export const OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";

/* ───────────── 작은 XML 파서 ───────────── */
const ENT = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'", nbsp: " " };
const unent = (s) => s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, e) =>
  e[0] === "#" ? String.fromCodePoint(e[1] === "x" || e[1] === "X" ? parseInt(e.slice(2), 16) : +e.slice(1)) : ENT[e] ?? m);

function mkEl(name, attrs) {
  const k = name.indexOf(":");
  return { name, prefix: k < 0 ? "" : name.slice(0, k), local: k < 0 ? name : name.slice(k + 1), attrs, kids: [] };
}

/** XML 문자열 → { local, prefix, attrs, kids } 나무. 짝이 안 맞아도 최대한 읽고 넘어간다. */
export function parseXml(src) {
  const root = mkEl("#root", {}), stack = [root], n = src.length;
  const addText = (t) => { if (t) stack[stack.length - 1].kids.push({ text: t }); };
  let i = 0;
  while (i < n) {
    const lt = src.indexOf("<", i);
    if (lt < 0) { addText(unent(src.slice(i))); break; }
    if (lt > i) addText(unent(src.slice(i, lt)));
    if (src.startsWith("<!--", lt)) { const e = src.indexOf("-->", lt + 4); i = e < 0 ? n : e + 3; continue; }
    if (src.startsWith("<![CDATA[", lt)) { const e = src.indexOf("]]>", lt + 9); addText(src.slice(lt + 9, e < 0 ? n : e)); i = e < 0 ? n : e + 3; continue; }
    if (src[lt + 1] === "?" || src[lt + 1] === "!") { const e = src.indexOf(">", lt); i = e < 0 ? n : e + 1; continue; }
    let j = lt + 1, q = null;
    for (; j < n; j++) { const c = src[j]; if (q) { if (c === q) q = null; } else if (c === '"' || c === "'") q = c; else if (c === ">") break; }
    let body = src.slice(lt + 1, j); i = j + 1;
    if (body[0] === "/") {
      const nm = body.slice(1).trim();
      let k = stack.length - 1; while (k > 0 && stack[k].name !== nm) k--;
      if (k > 0) stack.length = k; // 맞는 여는 태그까지 닫는다(없으면 무시)
      continue;
    }
    const self = body.endsWith("/"); if (self) body = body.slice(0, -1);
    const m = /^[^\s/>]+/.exec(body); if (!m) continue;
    const attrs = {}, re = /([^\s=]+)\s*=\s*("([^"]*)"|'([^']*)')/g; let a;
    while ((a = re.exec(body.slice(m[0].length)))) attrs[a[1]] = unent(a[3] ?? a[4]);
    const el = mkEl(m[0], attrs); stack[stack.length - 1].kids.push(el);
    if (!self) stack.push(el);
  }
  return root;
}

const els = (n) => (n?.kids || []).filter((k) => k.local);
const kid = (n, local) => els(n).find((k) => k.local === local && k.prefix !== "w");
const textOf = (n) => n.text != null ? n.text : (n.kids || []).map(textOf).join("");
const attr = (n, local) => { if (!n) return null; for (const k in n.attrs) if (k === local || k.endsWith(":" + local)) return n.attrs[k]; return null; };
const find = (n, ok) => { if (ok(n)) return n; for (const k of els(n)) { const r = find(k, ok); if (r) return r; } return null; };
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/* ───────────── 기호표 ───────────── */
const SYM = {};
(`α\\alpha β\\beta γ\\gamma δ\\delta ε\\varepsilon ϵ\\epsilon ζ\\zeta η\\eta θ\\theta ϑ\\vartheta ι\\iota κ\\kappa λ\\lambda μ\\mu ν\\nu ξ\\xi π\\pi ϖ\\varpi ρ\\rho ϱ\\varrho σ\\sigma ς\\varsigma τ\\tau υ\\upsilon φ\\varphi ϕ\\phi χ\\chi ψ\\psi ω\\omega ` +
 `Γ\\Gamma Δ\\Delta Θ\\Theta Λ\\Lambda Ξ\\Xi Π\\Pi Σ\\Sigma Υ\\Upsilon Φ\\Phi Ψ\\Psi Ω\\Omega ` +
 `±\\pm ∓\\mp ×\\times ÷\\div ⋅\\cdot ·\\cdot ∗* ∘\\circ ∙\\bullet ⊕\\oplus ⊗\\otimes ⊖\\ominus ⊙\\odot ∩\\cap ∪\\cup ∧\\wedge ∨\\vee ¬\\neg ∖\\setminus ⊎\\uplus ⊓\\sqcap ⊔\\sqcup ⋆\\star †\\dagger ‡\\ddagger −- ∶: ` +
 `≤\\le ≥\\ge ≦\\leqq ≧\\geqq ≠\\ne ≈\\approx ≡\\equiv ≅\\cong ∼\\sim ≃\\simeq ∝\\propto ≪\\ll ≫\\gg ≺\\prec ≻\\succ ⪯\\preceq ⪰\\succeq ⊂\\subset ⊃\\supset ⊆\\subseteq ⊇\\supseteq ⊊\\subsetneq ⊋\\supsetneq ∈\\in ∉\\notin ∋\\ni ⊥\\perp ∥\\parallel ∣\\mid ∤\\nmid ⊢\\vdash ⊨\\models ≐\\doteq ≔\\coloneqq ≍\\asymp ⋈\\bowtie ` +
 `→\\to ←\\leftarrow ↔\\leftrightarrow ⇒\\Rightarrow ⇐\\Leftarrow ⇔\\Leftrightarrow ↦\\mapsto ↑\\uparrow ↓\\downarrow ↕\\updownarrow ⇑\\Uparrow ⇓\\Downarrow ⟶\\longrightarrow ⟵\\longleftarrow ⟷\\longleftrightarrow ⟹\\Longrightarrow ⟸\\Longleftarrow ⟺\\Longleftrightarrow ⟼\\longmapsto ↗\\nearrow ↘\\searrow ↙\\swarrow ↖\\nwarrow ↪\\hookrightarrow ↩\\hookleftarrow ⇀\\rightharpoonup ⇌\\rightleftharpoons ` +
 `∞\\infty ∂\\partial ∇\\nabla ∀\\forall ∃\\exists ∄\\nexists ∅\\emptyset ∠\\angle ℏ\\hbar ℓ\\ell ℘\\wp ℜ\\Re ℑ\\Im ℵ\\aleph ′\\prime ″\\prime\\prime …\\ldots ⋯\\cdots ⋮\\vdots ⋱\\ddots △\\triangle ∴\\therefore ∵\\because ⊤\\top √\\surd ♠\\spadesuit ♡\\heartsuit ♢\\diamondsuit ♣\\clubsuit ` +
 `∑\\sum ∏\\prod ∐\\coprod ∫\\int ∬\\iint ∭\\iiint ∮\\oint ⋃\\bigcup ⋂\\bigcap ⋁\\bigvee ⋀\\bigwedge ⨁\\bigoplus ⨂\\bigotimes ⨀\\bigodot ⟨\\langle ⟩\\rangle ⌊\\lfloor ⌋\\rfloor ⌈\\lceil ⌉\\rceil ‖\\| °{}^{\\circ}`)
  .split(" ").forEach((p) => { const c = String.fromCodePoint(p.codePointAt(0)); SYM[c] = p.slice(c.length); });
Object.assign(SYM, { "#": "\\#", $: "\\$", "%": "\\%", _: "\\_", "{": "\\{", "}": "\\}", "~": "\\sim", "^": "\\hat{}", "\\": "\\backslash",
  " ": "\\,", " ": "\\:", " ": "\\;", " ": "\\enspace", " ": "\\quad", " ": " " });

// 수학 영숫자 블록(U+1D400…) → \mathbf 류
const ALPHA = [[0x1d400, "mathbf"], [0x1d434, ""], [0x1d468, "boldsymbol"], [0x1d49c, "mathcal"], [0x1d4d0, "mathcal"], [0x1d504, "mathfrak"],
  [0x1d538, "mathbb"], [0x1d56c, "mathfrak"], [0x1d5a0, "mathsf"], [0x1d5d4, "mathsf"], [0x1d608, "mathsf"], [0x1d63c, "mathsf"], [0x1d670, "mathtt"]];
const DIGIT = [[0x1d7ce, "mathbf"], [0x1d7d8, "mathbb"], [0x1d7e2, "mathsf"], [0x1d7ec, "mathsf"], [0x1d7f6, "mathtt"]];
const LETTERLIKE = { "ℂ": "\\mathbb{C}", "ℍ": "\\mathbb{H}", "ℕ": "\\mathbb{N}", "ℙ": "\\mathbb{P}", "ℚ": "\\mathbb{Q}", "ℝ": "\\mathbb{R}", "ℤ": "\\mathbb{Z}",
  "ℬ": "\\mathcal{B}", "ℰ": "\\mathcal{E}", "ℱ": "\\mathcal{F}", "ℋ": "\\mathcal{H}", "ℐ": "\\mathcal{I}", "ℒ": "\\mathcal{L}", "ℳ": "\\mathcal{M}", "ℛ": "\\mathcal{R}",
  "ℌ": "\\mathfrak{H}", "ℨ": "\\mathfrak{Z}", "ℭ": "\\mathfrak{C}", "ℎ": "h", "ℯ": "e", "ℊ": "g", "ℴ": "o" };
function alpha(cp) {
  for (const [b, f] of ALPHA) if (cp >= b && cp < b + 52) { const k = cp - b, ch = String.fromCharCode(k < 26 ? 65 + k : 71 + k); return f ? `\\${f}{${ch}}` : ch; }
  for (const [b, f] of DIGIT) if (cp >= b && cp < b + 10) return `\\${f}{${cp - b}}`;
  return null;
}

const FUNCS = new Set("sin cos tan cot sec csc arcsin arccos arctan sinh cosh tanh coth log ln lg exp lim liminf limsup max min sup inf det gcd deg dim ker hom arg Pr".split(" "));
const LIMS = new Set("lim liminf limsup max min sup inf det gcd Pr".split(" "));
const DELIM = { "(": "(", ")": ")", "[": "[", "]": "]", "{": "\\{", "}": "\\}", "|": "|", "‖": "\\|", "⟨": "\\langle", "⟩": "\\rangle", "〈": "\\langle", "〉": "\\rangle",
  "⌊": "\\lfloor", "⌋": "\\rfloor", "⌈": "\\lceil", "⌉": "\\rceil", "/": "/", "": "." };
const NARY = { "∑": "\\sum", "∏": "\\prod", "∐": "\\coprod", "∫": "\\int", "∬": "\\iint", "∭": "\\iiint", "∮": "\\oint", "∯": "\\oiint", "∰": "\\oiiint",
  "⋃": "\\bigcup", "⋂": "\\bigcap", "⋁": "\\bigvee", "⋀": "\\bigwedge", "⨁": "\\bigoplus", "⨂": "\\bigotimes", "⨀": "\\bigodot", "⨄": "\\biguplus", "⨆": "\\bigsqcup" };
const INTEGRALS = new Set("∫∬∭∮∯∰");
const ACC = { "̂": "hat", "^": "hat", "ˆ": "hat", "̃": "tilde", "~": "tilde", "˜": "tilde", "̄": "bar", "̅": "bar", "¯": "bar", "‾": "bar",
  "⃗": "vec", "→": "vec", "̇": "dot", "˙": "dot", "̈": "ddot", "¨": "ddot", "⃛": "dddot", "̌": "check", "ˇ": "check",
  "̆": "breve", "˘": "breve", "́": "acute", "´": "acute", "̀": "grave", "`": "grave" };
// OMML 에 쓸 결합 악센트 문자
const ACC_CHR = { hat: "̂", tilde: "̃", bar: "̄", vec: "⃗", dot: "̇", ddot: "̈", dddot: "⃛", check: "̌", breve: "̆", acute: "́", grave: "̀" };

/* ───────────── OMML → LaTeX ───────────── */
// 명령 뒤에 글자가 붙으면 띄어 쓴다(\alpha x)
const cat = (a, b) => (!b ? a : !a ? b : /\\[a-zA-Z]+$/.test(a) && /^[a-zA-Z0-9]/.test(b) ? a + " " + b : a + b);
const off = (v) => v != null && /^(0|off|false)$/i.test(v);
const pr = (n, prName, p) => { const e = kid(kid(n, prName), p); return e ? attr(e, "val") ?? "" : null; };
const on = (n, prName, p) => { const v = pr(n, prName, p); return v != null && !off(v); };
const simple = (s) => [...s].length === 1 || /^\\[a-zA-Z]+$/.test(s) || /^\\[a-zA-Z]+\{[^{}]*\}$/.test(s);
const base = (s) => (s === "" ? "{}" : simple(s) ? s : `{${s}}`);
const isHangul = (c) => /[ᄀ-ᇿ　-鿿가-힯豈-﫿＀-￯]/.test(c);
const escText = (s) => s.replace(/[\\{}$&#^_%~]/g, (c) => ({ "\\": "\\textbackslash{}", "^": "\\^{}", "~": "\\~{}" })[c] || "\\" + c);

function mathText(txt, upright, cx) {
  let out = "";
  const word = /^[A-Za-z]+/;
  for (let i = 0; i < txt.length;) {
    const w = word.exec(txt.slice(i));
    if (w) {
      const s = w[0]; i += s.length;
      if ((upright || cx.fname) && FUNCS.has(s)) out = cat(out, "\\" + s);
      else if (cx.fname && s.length > 1) out = cat(out, `\\operatorname{${s}}`);
      else out = cat(out, upright ? `\\mathrm{${s}}` : s);
      continue;
    }
    const cp = txt.codePointAt(i), c = String.fromCodePoint(cp); i += c.length;
    let t;
    if (c === "&") t = cx.amp ? "&" : "\\&";
    else if (c === " " || c === "\n" || c === "\t") t = " ";
    else if (SYM[c] != null) t = SYM[c];
    else if (LETTERLIKE[c]) t = LETTERLIKE[c];
    else if (cp >= 0x1d400 && (t = alpha(cp))) { /* 수학 영숫자 */ }
    else if (isHangul(c)) t = `\\text{${c}}`;
    else if (/[ -‏⁠-⁤]/.test(c)) t = ""; // 보이지 않는 글자
    else t = c;
    out = t === " " ? out + " " : cat(out, t);
  }
  return out;
}

function Lrun(n, cx) {
  const rPr = kid(n, "rPr");
  const txt = els(n).filter((k) => k.local === "t").map(textOf).join("");
  if (!txt) return "";
  const nor = n.prefix === "w" || (kid(rPr, "nor") && !off(attr(kid(rPr, "nor"), "val")));
  if (nor) return /[A-Za-z\u0080-￿]/.test(txt) ? `\\text{${escText(txt)}}` : mathText(txt, false, cx);
  const sty = attr(kid(rPr, "sty"), "val") || "i", scr = attr(kid(rPr, "scr"), "val");
  let s = mathText(txt, sty === "p" || sty === "b", cx);
  if (!s.trim()) return s;
  const SCR = { "double-struck": "mathbb", script: "mathcal", fraktur: "mathfrak", "sans-serif": "mathsf", monospace: "mathtt" };
  if (SCR[scr]) s = `\\${SCR[scr]}{${s.replace(/\\mathrm\{([^{}]*)\}/g, "$1")}}`;
  if (sty === "b") s = `\\mathbf{${s.replace(/\\mathrm\{([^{}]*)\}/g, "$1")}}`;
  else if (sty === "bi") s = `\\boldsymbol{${s}}`;
  return s;
}

function Lkids(n, cx) { let s = ""; for (const k of els(n)) s = cat(s, L(k, cx)); return s; }
const part = (n, local, cx) => { const p = kid(n, local); return p ? Lkids(p, cx).trim() : ""; };
const delim = (c) => DELIM[c] ?? ".";

function matrixRows(m, cx) {
  return els(m).filter((r) => r.local === "mr").map((r) => els(r).filter((e) => e.local === "e").map((e) => Lkids(e, cx).trim()).join(" & ")).join(" \\\\ ");
}

function L(n, cx) {
  if (n.text != null) return "";
  if (n.prefix === "w" && n.local !== "r") return /^(del|moveFrom|pPr)$/.test(n.local) ? "" : Lkids(n, cx);
  if (/Pr$/.test(n.local)) return "";
  const E = (local = "e", c = cx) => part(n, local, c);
  switch (n.local) {
    case "r": return Lrun(n, cx);
    case "f": {
      const t = pr(n, "fPr", "type"), a = E("num"), b = E("den");
      if (t === "lin") return `${base(a)}/${base(b)}`;
      if (t === "skw") return `{}^{${a}}\\!/{}_{${b}}`;
      if (t === "noBar") return `\\genfrac{}{}{0pt}{}{${a}}{${b}}`;
      return `\\frac{${a}}{${b}}`;
    }
    case "sSup": return `${base(E())}^{${E("sup")}}`;
    case "sSub": return `${base(E())}_{${E("sub")}}`;
    case "sSubSup": return `${base(E())}_{${E("sub")}}^{${E("sup")}}`;
    case "sPre": return `{}_{${E("sub")}}^{${E("sup")}}${base(E())}`;
    case "rad": { const d = E("deg"); return on(n, "radPr", "degHide") || !d ? `\\sqrt{${E()}}` : `\\sqrt[${d}]{${E()}}`; }
    case "nary": {
      const chr = pr(n, "naryPr", "chr") || "∫", loc = pr(n, "naryPr", "limLoc");
      let s = NARY[chr] || `\\mathop{${mathText(chr, false, cx)}}`;
      if (INTEGRALS.has(chr) && loc === "undOvr") s += "\\limits";
      const sub = on(n, "naryPr", "subHide") ? "" : E("sub"), sup = on(n, "naryPr", "supHide") ? "" : E("sup");
      if (sub) s += `_{${sub}}`;
      if (sup) s += `^{${sup}}`;
      return `${s} ${E()}`;
    }
    case "d": {
      const beg = pr(n, "dPr", "begChr") ?? "(", end = pr(n, "dPr", "endChr") ?? ")", sep = pr(n, "dPr", "sepChr") ?? "|";
      const es = els(n).filter((k) => k.local === "e");
      const only = es.length === 1 ? els(es[0]).filter((k) => !/Pr$/.test(k.local)) : [];
      if (only.length === 1 && (only[0].local === "m" || only[0].local === "eqArr")) {
        const inner = only[0].local === "m" ? matrixRows(only[0], cx)
          : els(only[0]).filter((k) => k.local === "e").map((e) => Lkids(e, { ...cx, amp: true }).trim()).join(" \\\\ ");
        const env = { "()": "pmatrix", "[]": "bmatrix", "{}": "Bmatrix", "||": "vmatrix", "‖‖": "Vmatrix", "{": "cases" }[beg + end];
        if (env) return `\\begin{${env}}${inner}\\end{${env}}`;
        return `\\left${delim(beg)}\\begin{matrix}${inner}\\end{matrix}\\right${delim(end)}`;
      }
      if (only.length === 1 && only[0].local === "f" && pr(only[0], "fPr", "type") === "noBar" && beg === "(" && end === ")")
        return `\\binom{${part(only[0], "num", cx)}}{${part(only[0], "den", cx)}}`;
      const body = es.map((e) => Lkids(e, cx).trim()).join(` \\middle${delim(sep)} `);
      return `\\left${delim(beg)} ${body} \\right${delim(end)}`;
    }
    case "func": return `${E("fName", { ...cx, fname: true })} ${E()}`;
    case "acc": {
      const chr = pr(n, "accPr", "chr") ?? "̂", a = ACC[chr];
      return a ? `\\${a}{${E()}}` : `\\overset{${mathText(chr, false, cx)}}{${E()}}`;
    }
    case "bar": return pr(n, "barPr", "pos") === "top" ? `\\overline{${E()}}` : `\\underline{${E()}}`;
    case "limLow": case "limUpp": {
      const e = E(), lim = E("lim"), low = n.local === "limLow";
      const op = /^\\(lim|liminf|limsup|max|min|sup|inf|det|gcd|Pr|operatorname\{[^{}]*\})$/.test(e) || /^\\(under|over)brace\{/.test(e);
      return op ? `${e}${low ? "_" : "^"}{${lim}}` : `\\${low ? "under" : "over"}set{${lim}}{${e}}`;
    }
    case "groupChr": {
      const chr = pr(n, "groupChrPr", "chr") ?? "⏟", pos = pr(n, "groupChrPr", "pos");
      if (chr === "⏟") return `\\underbrace{${E()}}`;
      if (chr === "⏞") return `\\overbrace{${E()}}`;
      return `\\${pos === "top" ? "over" : "under"}set{${mathText(chr, false, cx)}}{${E()}}`;
    }
    case "m": return `\\begin{matrix}${matrixRows(n, cx)}\\end{matrix}`;
    case "eqArr": {
      const rows = els(n).filter((k) => k.local === "e").map((e) => Lkids(e, { ...cx, amp: true }).trim());
      const env = rows.some((r) => /(^|[^\\])&/.test(r)) ? "aligned" : "gathered";
      return `\\begin{${env}}${rows.join(" \\\\ ")}\\end{${env}}`;
    }
    case "box": return E();
    case "borderBox": return `\\boxed{${E()}}`;
    case "phant": return off(pr(n, "phantPr", "show")) ? `\\phantom{${E()}}` : E();
    case "oMathPara": return els(n).filter((k) => k.local === "oMath").map((k) => Lkids(k, cx).trim()).join(" \\\\ ");
    default: return Lkids(n, cx); // 모르는 요소: 안의 글자만 이어 붙인다
  }
}

/** OMML(<m:oMath> 또는 <m:oMathPara>) 조각 → LaTeX. 어떤 입력에도 예외를 던지지 않는다. */
export function ommlToLatex(xml) {
  let root;
  try {
    root = parseXml(String(xml ?? ""));
    const top = find(root, (k) => k.local === "oMathPara") || find(root, (k) => k.local === "oMath") || root;
    return L(top, {}).replace(/\s+/g, " ").trim();
  } catch {
    try { return mathText(root ? textOf(root) : "", false, {}).trim(); } catch { return ""; }
  }
}

/* ───────────── MathML → OMML ───────────── */
const BIG = new Set(Object.keys(NARY));
const STOP = new Set("+ - − = < > ≤ ≥ ≠ ≈ ≡ ≅ ∼ ≃ ∝ ≪ ≫ → ← ↔ ⇒ ⇐ ⇔ ⟹ ↦ ± ∓ , ; ∈ ∉ ⊂ ⊆ ⊃ ⊇ ∣".split(" "));
const OPEN = "([{⟨⌊⌈〈", CLOSE = ")]}⟩⌋⌉〉";
const INVIS = /[⁡-⁤]/g;

const mtxt = (n) => textOf(n).replace(INVIS, "").trim();
const isMo = (n, set) => n && n.local === "mo" && (!set || set.has(mtxt(n)));
const isApply = (n) => n && n.local === "mo" && /^[⁡-⁤]$/.test(textOf(n).trim());
const isSpace = (n) => n && n.local === "mspace";
const cls = (n, c) => (attr(n, "class") || "").split(/\s+/).includes(c);
const SCRIPTS = new Set(["msub", "msup", "msubsup", "munder", "mover", "munderover"]);
function baseOf(n) { let b = els(n)[0]; while (b && b.local === "mrow" && els(b).length === 1) b = els(b)[0]; return b; }
const isNaryHead = (n) => n && (isMo(n, BIG) || (SCRIPTS.has(n.local) && isMo(baseOf(n), BIG)));
const isFuncName = (n) => n && n.local === "mi" && /^[A-Za-z]{2,}$/.test(mtxt(n));
const isFuncHead = (n) => n && (isFuncName(n) || (SCRIPTS.has(n.local) && isFuncName(baseOf(n))));

function run(t, sty) {
  if (!t) return "";
  const rPr = sty === "nor" ? "<m:rPr><m:nor/></m:rPr>" : sty ? `<m:rPr><m:sty m:val="${sty}"/></m:rPr>` : "";
  const sp = /^\s|\s$/.test(t) ? ' xml:space="preserve"' : "";
  return `<m:r>${rPr}<m:t${sp}>${esc(t)}</m:t></m:r>`;
}
const wrap = (tag, inner, prXml = "") => `<m:${tag}>${prXml}${inner}</m:${tag}>`;

// mrow·mstyle 등은 풀어 한 줄로 만든다(테두리 있는 mrow 는 상자로 남김)
function flatten(nodes) {
  const out = [];
  for (const n of nodes) {
    if (!n.local) continue;
    if (n.local === "semantics") { out.push(...flatten(els(n).slice(0, 1))); continue; }
    if (/^(mrow|mstyle|mpadded|maction)$/.test(n.local) && !/border/.test(attr(n, "style") || "")) { out.push(...flatten(n.kids)); continue; }
    out.push(n);
  }
  return out;
}

// fence 표시된 mo 끼리 짝을 지어 { fence, open, close, list } 묶음으로
function group(items) {
  const root = { list: [] }, stack = [root];
  for (const n of items) {
    const top = stack[stack.length - 1];
    if (n.local === "mo" && attr(n, "fence") === "true") {
      const c = mtxt(n), form = attr(n, "form");
      const kind = form === "prefix" ? "open" : form === "postfix" ? "close"
        : OPEN.includes(c) && c ? "open" : CLOSE.includes(c) && c ? "close" : top.fence && top.open === c ? "close" : "open";
      if (kind === "open") { const g = { fence: true, open: c, list: [] }; top.list.push(g); stack.push(g); continue; }
      if (stack.length > 1) { stack.pop().close = c; continue; }
    }
    top.list.push(n);
  }
  for (let k = 1; k < stack.length; k++) stack[k].unclosed = true;
  return root.list;
}

const row = (nodes) => seq(group(flatten(nodes)));
const cv = (n) => (n ? row([n]) : "");

function seq(items) {
  let out = "";
  for (let i = 0; i < items.length; i++) {
    const n = items[i];
    if (n.fence) { out += n.unclosed ? run(n.open) + seq(n.list) : fenced(n); continue; }
    if (isApply(n)) continue;
    if (isNaryHead(n)) {
      let j = i + 1; while (j < items.length && !(isMo(items[j], STOP))) j++;
      out += nary(n, items.slice(i + 1, j)); i = j - 1; continue;
    }
    if (isFuncHead(n) && isApply(items[i + 1])) {
      let j = i + 2; while (j < items.length && isSpace(items[j])) j++;
      const arg = j < items.length && !isMo(items[j], STOP) ? [items[j]] : [];
      out += `<m:func><m:fName>${node(n)}</m:fName><m:e>${seq(arg)}</m:e></m:func>`;
      i = arg.length ? j : j - 1; continue;
    }
    out += node(n);
  }
  return out;
}

function fenced(g) {
  const inner = g.list.filter((k) => !isSpace(k));
  const body = inner.length === 1 && inner[0].local === "mtable" ? matrix(inner[0]) : seq(g.list);
  return wrap("d", `<m:e>${body}</m:e>`, `<m:dPr><m:begChr m:val="${esc(g.open)}"/><m:endChr m:val="${esc(g.close ?? "")}"/></m:dPr>`);
}

function nary(n, body) {
  let chr, sub = "", sup = "", loc;
  if (n.local === "mo") { chr = mtxt(n); loc = INTEGRALS.has(chr) ? "subSup" : "undOvr"; }
  else {
    const [, a, b] = els(n); chr = mtxt(baseOf(n));
    if (/^(msub|munder)$/.test(n.local)) sub = cv(a);
    else if (/^(msup|mover)$/.test(n.local)) sup = cv(a);
    else { sub = cv(a); sup = cv(b); }
    loc = n.local.startsWith("mu") || n.local.startsWith("mo") || !INTEGRALS.has(chr) ? "undOvr" : "subSup";
  }
  const p = `<m:chr m:val="${esc(chr)}"/><m:limLoc m:val="${loc}"/>` + (sub ? "" : '<m:subHide m:val="1"/>') + (sup ? "" : '<m:supHide m:val="1"/>');
  return `<m:nary><m:naryPr>${p}</m:naryPr><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup><m:e>${seq(body)}</m:e></m:nary>`;
}

function matrix(t) {
  const rows = els(t).filter((r) => /^(mtr|mlabeledtr)$/.test(r.local)).map((r) => els(r).filter((c) => c.local === "mtd"));
  const cols = Math.max(1, ...rows.map((r) => r.length));
  const mPr = `<m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="${cols}"/><m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs></m:mPr>`;
  return wrap("m", rows.map((r) => wrap("mr", Array.from({ length: cols }, (_, k) => `<m:e>${r[k] ? row(r[k].kids) : ""}</m:e>`).join(""))).join(""), mPr);
}

function eqArr(t) {
  const AMP = "<m:r><m:t>&amp;</m:t></m:r>";
  const rows = els(t).filter((r) => /^(mtr|mlabeledtr)$/.test(r.local));
  return wrap("eqArr", rows.map((r) => `<m:e>${els(r).filter((c) => c.local === "mtd").map((c) => row(c.kids)).join(AMP)}</m:e>`).join(""));
}

function spaceRun(n) {
  const m = /^(-?[\d.]+)\s*(em|ex|pt|px|mu)?$/.exec((attr(n, "width") || "0").trim());
  const v = m ? parseFloat(m[1]) / ({ ex: 2, pt: 10, px: 16, mu: 18 }[m[2]] || 1) : 0;
  const ch = v <= 0.05 ? "" : v < 0.2 ? " " : v < 0.25 ? " " : v < 0.4 ? " " : v < 0.75 ? " " : v < 1.5 ? " " : "  ";
  return ch ? `<m:r><m:t xml:space="preserve">${ch}</m:t></m:r>` : "";
}

function underOver(n) {
  const [b, a, c] = els(n), top = n.local === "mover";
  if (n.local === "munderover") return wrap("limUpp", `<m:e>${wrap("limLow", `<m:e>${cv(b)}</m:e><m:lim>${cv(a)}</m:lim>`)}</m:e><m:lim>${cv(c)}</m:lim>`);
  if (!top && isFuncName(baseOf(n))) return wrap("limLow", `<m:e>${cv(b)}</m:e><m:lim>${cv(a)}</m:lim>`);
  const mk = a && a.local === "mo" ? mtxt(a) : null;
  if (mk === "⏞" || mk === "⏟")
    return wrap("groupChr", `<m:e>${cv(b)}</m:e>`, `<m:groupChrPr><m:chr m:val="${mk}"/><m:pos m:val="${top ? "top" : "bot"}"/><m:vertJc m:val="${top ? "bot" : "top"}"/></m:groupChrPr>`);
  const stretch = attr(a, "stretchy") === "true";
  if ((mk === "‾" || mk === "_" || mk === "¯") && (stretch || cls(n, "tml-overline") || cls(n, "tml-underline") || !top))
    return wrap("bar", `<m:e>${cv(b)}</m:e>`, `<m:barPr><m:pos m:val="${top ? "top" : "bot"}"/></m:barPr>`);
  if (top && mk != null && ACC[mk] && (mk !== "→" || cls(a, "tml-vec")))
    return wrap("acc", `<m:e>${cv(b)}</m:e>`, `<m:accPr><m:chr m:val="${ACC_CHR[ACC[mk]]}"/></m:accPr>`);
  return wrap(top ? "limUpp" : "limLow", `<m:e>${cv(b)}</m:e><m:lim>${cv(a)}</m:lim>`);
}

function node(n) {
  if (n.fence || !n.local) return n.fence ? fenced(n) : "";
  const k = els(n), t = () => textOf(n).replace(INVIS, "");
  switch (n.local) {
    case "mi": {
      const s = t().trim(), v = attr(n, "mathvariant");
      return run(s, v === "normal" || /^[A-Za-z]{2,}$/.test(s) ? "p" : v === "bold" ? "b" : v === "bold-italic" ? "bi" : null);
    }
    case "mn": return run(t().trim(), "p");
    case "mo": { // \mid 는 temml 이 앞뒤 간격 붙은 | 로 내므로 ∣ 로 바꿔 둔다
      let s = t().trim(); if (s === "|" && attr(n, "lspace") && attr(n, "fence") !== "true" && attr(n, "stretchy") !== "true") s = "∣";
      return run(s, /[A-Za-z]/.test(s) ? "p" : null);
    }
    case "mtext": case "ms": return run(t(), "nor");
    case "mspace": return spaceRun(n);
    case "mfrac": {
      const z = /^0(\.0*)?([a-z]*)$/.test((attr(n, "linethickness") || "").trim());
      return wrap("f", `<m:num>${cv(k[0])}</m:num><m:den>${cv(k[1])}</m:den>`, z ? '<m:fPr><m:type m:val="noBar"/></m:fPr>' : "");
    }
    case "msqrt": return wrap("rad", `<m:deg></m:deg><m:e>${row(n.kids)}</m:e>`, '<m:radPr><m:degHide m:val="1"/></m:radPr>');
    case "mroot": return wrap("rad", `<m:deg>${cv(k[1])}</m:deg><m:e>${cv(k[0])}</m:e>`);
    case "msub": case "msup": case "msubsup": {
      if (isNaryHead(n)) return nary(n, []);
      if (n.local === "msub" && isFuncName(baseOf(n)) && LIMS.has(mtxt(baseOf(n)))) return wrap("limLow", `<m:e>${cv(k[0])}</m:e><m:lim>${cv(k[1])}</m:lim>`);
      const tag = { msub: "sSub", msup: "sSup", msubsup: "sSubSup" }[n.local];
      const parts = n.local === "msub" ? ["sub"] : n.local === "msup" ? ["sup"] : ["sub", "sup"];
      return wrap(tag, `<m:e>${cv(k[0])}</m:e>` + parts.map((p, i) => `<m:${p}>${cv(k[i + 1])}</m:${p}>`).join(""));
    }
    case "munder": case "mover": case "munderover": return isNaryHead(n) ? nary(n, []) : underOver(n);
    case "mtable": return cls(n, "tml-jot") ? eqArr(n) : matrix(n);
    case "menclose": return /box|^$/.test(attr(n, "notation") || "") ? wrap("borderBox", `<m:e>${row(n.kids)}</m:e>`) : row(n.kids);
    case "mrow": return /border/.test(attr(n, "style") || "") ? wrap("borderBox", `<m:e>${row(n.kids)}</m:e>`) : row(n.kids);
    case "mphantom": return wrap("phant", `<m:e>${row(n.kids)}</m:e>`, '<m:phantPr><m:show m:val="off"/></m:phantPr>');
    case "semantics": return cv(k[0]);
    case "annotation": case "annotation-xml": case "none": case "mprescripts": return "";
    case "merror": return run(t(), "nor");
    default: return row(n.kids);
  }
}

/** MathML 문자열(또는 DOM Element) → OMML. display 가 참이면 <m:oMathPara> 로 감싼다. */
export function mathmlToOmml(mathml, { display } = {}) {
  let src = mathml;
  if (typeof src !== "string") src = typeof XMLSerializer !== "undefined" ? new XMLSerializer().serializeToString(src) : src?.outerHTML ?? "";
  const root = parseXml(src);
  const math = find(root, (k) => k.local === "math") || root;
  if (display == null) display = attr(math, "display") === "block";
  const body = row(math.kids);
  return display ? `<m:oMathPara xmlns:m="${OMML_NS}"><m:oMath>${body}</m:oMath></m:oMathPara>` : `<m:oMath xmlns:m="${OMML_NS}">${body}</m:oMath>`;
}

/** LaTeX → OMML. temml 객체를 인자로 받는다. 문법 오류면 temml 의 ParseError 를 그대로 던진다. */
export function latexToOmml(latex, temml, { display = false, throwOnError = true } = {}) {
  if (!temml?.renderToString) throw new Error("latexToOmml: temml 객체가 필요합니다");
  const ml = temml.renderToString(String(latex ?? ""), { displayMode: !!display, xml: true, throwOnError });
  return mathmlToOmml(ml, { display: !!display });
}
