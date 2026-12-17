// docx 수식(OMML): 화면에 보이기(OMML → LaTeX → temml MathML) · 넣기/고치기 대화 상자(LaTeX 줄 입력 → 미리보기 → OMML)
import temml from "temml";
import { ommlToLatex, latexToOmml } from "./fx-omml.mjs";
import { E, dialog, row } from "./docx-dialogs.mjs";

const cache = new Map();
let meas = null;
const FONT_PX = 14.67;   // 11pt — 수식에 글자 크기 표시가 없으면 Word 기본 크기
export function latexOf(omml) { try { return ommlToLatex(omml || ""); } catch { return ""; } }
export function mathml(latex, display) { return temml.renderToString(latex, { displayMode: !!display, throwOnError: false, annotate: false }); }
// 쪽 배치용: 수식 노드 → 크기(px)와 화면용 HTML. 실패하면 null(라이브러리 기본: 글자로 그림)
// 크기: 수식에 건 글자 크기 표시 > 문단(스타일·문서 기본값을 따라 푼) 글자 크기(para.fontSize, pt) > 11pt
export function mathRun(attrs, marks, para) {
  const fm = marks && marks.find((m) => m.type.name === "fontSize" && (m.attrs.size || m.attrs.sizeCs));
  const PX = fm ? (fm.attrs.size || fm.attrs.sizeCs) / 2 * 4 / 3 : para && para.fontSize > 0 ? para.fontSize * 4 / 3 : FONT_PX;
  const key = PX + "\u0000" + (attrs.display || "") + "\u0000" + (attrs.ommlXml || "");
  if (cache.has(key)) return cache.get(key);
  let out = null;
  try {
    const tex = latexOf(attrs.ommlXml);
    if (tex.trim()) {
      const html = mathml(tex, false);   // 문단 안에서 그리므로 display 수식도 줄 안 크기로 재고, 모양만 displaystyle
      const full = attrs.display === "block" ? html.replace("<math", '<math displaystyle="true"') : html;
      if (!meas) { meas = document.createElement("div"); meas.className = "fx-math-meas"; meas.setAttribute("aria-hidden", "true"); document.body.append(meas); }
      meas.innerHTML = `<span class="fx-math" style="font-size:${PX}px">${full}</span>`;
      const sp = meas.firstChild, r = sp.getBoundingClientRect();
      // 기준선: 글자 기준선과 맞추려고 같은 줄에 넣은 빈 inline-block 의 아래 끝을 잰다
      const probe = document.createElement("span"); probe.style.cssText = "display:inline-block;width:0;height:0;vertical-align:baseline"; sp.append(probe);
      const base = probe.getBoundingClientRect().top - r.top; probe.remove();
      const w = Math.ceil(r.width) + 2, h = Math.ceil(r.height) + 1;
      if (w > 2 && h > 2) out = { width: w, height: h, depth: Math.max(0, h - base), fxHtml: `<span class="fx-math" style="font-size:${PX}px">${full}</span>`, alt: "fxmath", latex: tex };
    }
  } catch (e) { out = null; }
  if (cache.size > 500) cache.clear();
  cache.set(key, out);
  return out;
}
// 넣기·고치기 대화 상자 → { omml, plainText, display } | null
export function mathDialog({ latex = "", display = false, title = "수식" } = {}) {
  return new Promise((done) => {
    const ta = E("textarea", "fx-input fxd-tex"); ta.value = latex; ta.rows = 3; ta.spellcheck = false;
    ta.placeholder = "LaTeX 로 입력  예) x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}";
    const disp = E("input"); disp.type = "checkbox"; disp.checked = !!display;
    const prev = E("div", "fxd-mathprev"), err = E("div", "fxd-err");
    const pal = E("div", "fxd-pal");
    for (const [t, ins] of [["분수", "\\frac{a}{b}"], ["거듭제곱", "x^{2}"], ["아래첨자", "x_{i}"], ["제곱근", "\\sqrt{x}"], ["n제곱근", "\\sqrt[n]{x}"], ["합", "\\sum_{i=1}^{n}"], ["적분", "\\int_{a}^{b}"], ["극한", "\\lim_{x \\to 0}"],
      ["괄호", "\\left( x \\right)"], ["행렬", "\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}"], ["α", "\\alpha"], ["β", "\\beta"], ["π", "\\pi"], ["θ", "\\theta"], ["∞", "\\infty"], ["±", "\\pm"], ["×", "\\times"], ["≤", "\\le"], ["≥", "\\ge"], ["≠", "\\ne"], ["→", "\\to"]]) {
      const b = E("button", "fx-btn fxd-palbtn", t); b.type = "button"; b.title = ins;
      b.onclick = () => { const a = ta.selectionStart, z = ta.selectionEnd; ta.value = ta.value.slice(0, a) + ins + ta.value.slice(z); ta.focus(); ta.selectionStart = ta.selectionEnd = a + ins.length; upd(); };
      pal.append(b);
    }
    const upd = () => {
      try { prev.innerHTML = ta.value.trim() ? temml.renderToString(ta.value, { displayMode: disp.checked, throwOnError: true }) : ""; err.textContent = ""; }
      catch (e) { err.textContent = "식 오류: " + String(e.message || e).replace(/^Temml parse error:\s*/i, ""); }
    };
    ta.oninput = upd; disp.onchange = upd; upd();
    const body = E("div", "fxd-mathform"); body.append(pal, ta, row("가운데 줄", disp), E("div", "fxd-sub2", "미리 보기"), prev, err);
    dialog(title, body, { cls: "fxd-mathdlg", onOk: () => {
      const tex = ta.value.trim(); if (!tex) { done(null); return true; }
      try {
        const omml = latexToOmml(tex, temml, { display: disp.checked, throwOnError: true });
        done({ omml, plainText: tex, display: disp.checked, latex: tex }); return true;
      } catch (e) { err.textContent = "식 오류: " + (e.message || e); return false; }
    }, onClose: (v) => { if (!v) done(null); } });
  });
}

// 수식 글자 크기 저장: 각 m:r 의 w:rPr 에 w:sz(반 포인트) — 표시가 없으면 그대로
export function mathSz(xml, marks) {
  const fm = marks && marks.find((m) => m.type.name === "fontSize" && m.attrs.size);
  if (!fm || !xml) return xml;
  const sz = `<w:sz w:val="${Math.round(fm.attrs.size)}"/><w:szCs w:val="${Math.round(fm.attrs.sizeCs || fm.attrs.size)}"/>`;
  return xml.replace(/<m:r>([\s\S]*?)<\/m:r>/g, (all, body) => {
    if (/<w:rPr>/.test(body)) return `<m:r>${body.replace(/<w:rPr>([\s\S]*?)<\/w:rPr>/, (a, inner) => `<w:rPr>${inner.replace(/<w:sz\b[^>]*\/>|<w:szCs\b[^>]*\/>/g, "")}${sz}</w:rPr>`)}</m:r>`;
    const m = /^(<m:rPr>[\s\S]*?<\/m:rPr>)?([\s\S]*)$/.exec(body);
    return `<m:r>${m[1] || ""}<w:rPr>${sz}</w:rPr>${m[2]}</m:r>`;
  });
}
// 수식 글자 크기 읽기: OMML 의 첫 w:sz → 글자 크기 표시
export function mathMarks(b, xml) {
  const m = /<w:sz w:val="(\d+)"/.exec(xml || ""); if (!m) return undefined;
  try { return [b.mark("fontSize", { size: +m[1], sizeCs: +m[1] })]; } catch { return undefined; }
}
