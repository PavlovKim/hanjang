// 어두운 화면 검사 도구 — 종이(.fx-paper·문서 내용) 밖의 화면(도구 줄·메뉴·대화 상자·떠 있는 창)에
//  ① 밝은 바탕이 남았는지 ② 글자와 바탕의 대비가 낮은지 찾는다.
//   import { darkAudit } from "./dark-lib.mjs";  const r = await darkAudit(t.page, { skip: [".px-slide"] });  r.bright / r.lowContrast
// 대비는 WCAG 비율(4.5 이상 권장, 3 미만은 실패로 본다). 보이는 요소만, 종이 안·skip 선택자 안은 건너뛴다.
export async function darkAudit(page, { skip = [], minContrast = 3, brightL = 0.6, limit = 40 } = {}) {
  return page.evaluate(({ skip, minContrast, brightL, limit }) => {
    const parse = (c) => { const m = c.match(/rgba?\(([^)]+)\)/); if (!m) return null; const p = m[1].split(/[ ,/]+/).filter(Boolean).map(Number); return { r: p[0], g: p[1], b: p[2], a: p.length > 3 ? p[3] : 1 }; };
    const lum = (c) => { const f = (v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; }; return 0.2126 * f(c.r) + 0.7152 * f(c.g) + 0.0722 * f(c.b); };
    const blend = (top, bot) => ({ r: top.r * top.a + bot.r * (1 - top.a), g: top.g * top.a + bot.g * (1 - top.a), b: top.b * top.a + bot.b * (1 - top.a), a: 1 });
    const skipSel = [".fx-paper", ...skip].join(",");
    // 요소의 실제 바탕색: 위로 올라가며 반투명을 겹친다
    const bgOf = (el) => { const chain = []; for (let e = el; e && e.nodeType === 1; e = e.parentElement) { const c = parse(getComputedStyle(e).backgroundColor); if (c && c.a > 0) { chain.push(c); if (c.a >= 1) break; } } let out = { r: 0, g: 0, b: 0, a: 1 }; if (!chain.length || chain[chain.length - 1].a < 1) out = { r: 31, g: 31, b: 31, a: 1 }; for (let i = chain.length - 1; i >= 0; i--) out = blend(chain[i], out); return out; };
    const name = (e) => e.tagName.toLowerCase() + (e.id ? "#" + e.id : "") + (e.className && typeof e.className === "string" ? "." + e.className.trim().split(/\s+/).slice(0, 2).join(".") : "");
    const path = (e) => { const p = []; for (let x = e; x && x !== document.body && p.length < 4; x = x.parentElement) p.unshift(name(x)); return p.join(" > "); };
    const bright = [], low = [];
    for (const e of document.body.querySelectorAll("*")) {
      if (e.closest(skipSel)) continue;
      if (/^(svg|path|g|line|rect|circle|text|tspan|polyline|polygon|ellipse|defs|use|image|canvas|img|video|option|script|style)$/i.test(e.tagName)) continue;
      const r = e.getBoundingClientRect(); if (r.width < 2 || r.height < 2) continue;
      const cs = getComputedStyle(e); if (cs.visibility === "hidden" || cs.display === "none" || +cs.opacity < 0.05) continue;
      if (r.bottom < 0 || r.right < 0 || r.top > innerHeight || r.left > innerWidth) continue;
      const own = parse(cs.backgroundColor);
      if (own && own.a > 0.5 && lum(own) > brightL && r.width * r.height > 64) bright.push(`${path(e)} bg=${cs.backgroundColor}`);
      // 글자가 직접 있는 요소만 대비 검사
      const txt = [...e.childNodes].some((n) => n.nodeType === 3 && n.textContent.trim());
      if (txt && !(e.closest("button:disabled,[aria-disabled=true],.disabled"))) {
        const fg = parse(cs.color); if (!fg) continue; const bg = bgOf(e); const f = blend(fg, bg);
        const L1 = lum(f), L2 = lum(bg), ratio = (Math.max(L1, L2) + 0.05) / (Math.min(L1, L2) + 0.05);
        if (ratio < minContrast) low.push(`${path(e)} "${e.textContent.trim().slice(0, 20)}" ${ratio.toFixed(2)} fg=${cs.color}`);
      }
    }
    return { bright: bright.slice(0, limit), lowContrast: low.slice(0, limit), counts: [bright.length, low.length] };
  }, { skip, minContrast, brightL, limit });
}
