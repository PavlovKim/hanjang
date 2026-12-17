// FraxGen 한국어 맞춤법 규칙 검사기(공용 — docx·pptx·hwp). 인터넷·사전 없이 ko-rules.json 의 규칙만 본다.
//   const ko = FxKoSpell.compile(await (await fetch(media + "/lib/spell/ko-rules.json")).json());
//   ko.check("몇일 뒤에 할수있다") → [{ a, b, word, fix: ["며칠"], cat, msg }, …]   (a·b 는 글 안 글자 위치, b 는 끝 다음)
//   ko.count → 규칙 수
// 규칙 형식은 build/make-ko-rules.mjs 머리말 참고. 겹치는 결과는 앞에서 시작하는 것 → 더 긴 것 하나만 남긴다.
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  root.FxKoSpell = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const HANGUL = /[가-힣]/;
  // 정규식에서 꼭 들어가야 하는 한글 글자열(빨리 거르기용): 묶음·글자 모음·되돌아보기를 빼고 남은 가장 긴 한글 덩어리
  function needleOf(src) {
    let s = src.replace(/\\./g, " ").replace(/\[[^\]]*\]/g, " ");
    for (let k = 0; k < 6; k++) s = s.replace(/\([^()]*\)/g, " ");
    s = s.replace(/[가-힣][?*]/g, " ").replace(/\{\w+\}/g, " ");
    const runs = s.match(/[가-힣]+/g) || [];
    return runs.sort((a, b) => b.length - a.length)[0] || "";
  }
  function compile(data) {
    const macros = (data && data.macros) || {};
    const expand = (p) => p.replace(/\{(\w+)\}/g, (m, k) => (macros[k] != null ? macros[k] : m));
    const lit = [], res = [];
    for (const r of (data && data.rules) || []) {
      if (typeof r.w === "string" && r.w) lit.push(r);
      else if (typeof r.re === "string") { try { res.push({ r, rx: new RegExp(expand(r.re), "gu"), n: r.n != null ? (String(r.n).includes("{") ? "" : r.n) : needleOf(r.re) }); } catch (e) { /* 이 브라우저에서 안 되는 정규식은 건너뜀 */ } }
    }
    // 바늘이 정규식 안에서 실제로 꼭 나오는지 모르면(선택 묶음 안 등) 거르지 않는다 — 바늘이 원래 식의 어느 묶음 밖에 있을 때만 씀
    for (const x of res) if (x.n && !x.r.re.replace(/\([^()]*\)/g, "").includes(x.n)) x.n = "";
    const litMap = new Map(lit.map((r) => [r.w, r]));
    const litRe = lit.length ? new RegExp(lit.map((r) => esc(r.w)).sort((a, b) => b.length - a.length).join("|"), "g") : null;
    const arr = (t) => (Array.isArray(t) ? t : t == null ? [] : [t]);
    function check(text) {
      const out = [];
      if (!text || !HANGUL.test(text)) return out;
      if (litRe) {
        litRe.lastIndex = 0;
        for (const m of text.matchAll(litRe)) {
          if (m[0].includes(" ") && m.index > 0 && HANGUL.test(text[m.index - 1])) continue;
          const r = litMap.get(m[0]);
          out.push({ a: m.index, b: m.index + m[0].length, word: m[0], fix: arr(r.t), cat: r.c || "맞춤법", msg: r.m || "" });
        }
      }
      for (const x of res) {
        if (x.n && !text.includes(x.n)) continue;
        x.rx.lastIndex = 0;
        for (const m of text.matchAll(x.rx)) {
          if (!m[0]) continue;
          const sub = (t) => t.replace(/\$(\d)/g, (_, i) => m[+i] || "");
          const fix = arr(x.r.t).map(sub).filter((f) => f !== m[0]);
          if (!fix.length) continue;
          out.push({ a: m.index, b: m.index + m[0].length, word: m[0], fix, cat: x.r.c || "맞춤법", msg: x.r.m || "" });
        }
      }
      if (out.length < 2) return out;
      out.sort((p, q) => p.a - q.a || (q.b - q.a) - (p.b - p.a));
      const keep = [];
      for (const e of out) { const last = keep[keep.length - 1]; if (last && e.a < last.b) continue; keep.push(e); }
      return keep;
    }
    return { check, count: lit.length + res.length };
  }
  return { compile, needleOf };
});
