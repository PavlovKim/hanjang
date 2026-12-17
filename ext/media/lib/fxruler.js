// FraxGen 공용 눈금자(한글 · 워드 편집기가 함께 쓴다)
//  · FxRuler.svg(len, k, vert)  — cm 눈금 SVG 문자열(0.25cm 짧은 눈금 · 0.5cm 중간 · 1cm 마다 숫자, 쪽 끝부터)
//  · FxRuler.vertical(opt)      — 창 왼쪽에 붙은 세로 눈금자. 보고 있는 쪽(커서가 있는 쪽이 보이면 그 쪽)의 위아래 여백은 회색,
//                                 본문은 흰색. 위·아래 여백 표시를 끌면 opt.onMargin, 두 번 누르면 opt.onDblClick(쪽 여백 창)
//      opt = { pages: () => [Element],            쪽 요소들(화면 순서)
//              margins: (i, el) => { top, bottom } 그 쪽의 위·아래 여백(화면 px, 쪽 요소 기준)
//              k: (i, el) => 배율(화면 px / 96dpi px)
//              current: () => 커서가 있는 쪽 번호 또는 -1
//              top: () => 눈금자 위 끝(창 기준 px — 위 도구 줄·가로 눈금자 아래)
//              onMargin(which "top"|"bottom", i, deltaPx96)   끌어 옮긴 만큼(96dpi px, 아래로 +)
//              onDblClick() , scrollRoot: 굴림 이벤트를 받을 곳(기본 window, 붙잡기 단계라 안쪽 굴림도 받음) }
//      → { el, sync(), set hidden(v), destroy() }
(function (root) {
  const cache = new Map();
  function svg(len, k, vert) {
    const key = `${Math.round(len)}|${k.toFixed(3)}|${vert ? 1 : 0}`; let h = cache.get(key); if (h) return h;
    const cm = 96 / 2.54 * k, n = Math.floor(len / cm * 4 + 1e-6), W = 18, out = [];
    for (let i = 1; i <= n; i++) {
      const a = Math.round(i * cm / 4 * 10) / 10;
      if (i % 4 === 0) {
        const t = String(i / 4), fit = vert && t.length > 1 ? ' textLength="13" lengthAdjust="spacingAndGlyphs"' : "";
        out.push(vert ? `<text x="${W / 2}" y="${a}" text-anchor="middle" dominant-baseline="central"${fit}>${t}</text>` : `<text x="${a}" y="${W / 2}" text-anchor="middle" dominant-baseline="central">${t}</text>`);
      } else {
        const l = i % 2 === 0 ? 5 : 3;
        out.push(vert ? `<line x1="${(W - l) / 2}" x2="${(W + l) / 2}" y1="${a}" y2="${a}"/>` : `<line y1="${(W - l) / 2}" y2="${(W + l) / 2}" x1="${a}" x2="${a}"/>`);
      }
    }
    h = `<svg xmlns="http://www.w3.org/2000/svg" class="fxr-svg" width="${vert ? W : len}" height="${vert ? len : W}" stroke="#7a7a7a" stroke-width="1" fill="#5f6368" font-size="9" font-family="sans-serif">${out.join("")}</svg>`;
    if (cache.size > 40) cache.clear(); cache.set(key, h); return h;
  }

  function vertical(opt) {
    const E = (c) => { const d = document.createElement("div"); d.className = c; return d; };
    const el = E("fxr-v"), inn = E("fxr-vin"), body = E("fxr-body"), mT = E("fxr-mk fxr-mk-t"), mB = E("fxr-mk fxr-mk-b");
    mT.title = "위쪽 여백 (끌기 · 두 번 누르면 쪽 여백 창)"; mB.title = "아래쪽 여백 (끌기 · 두 번 누르면 쪽 여백 창)";
    inn.append(body, mT, mB); el.append(inn); document.body.append(el);
    let hidden = false, cur = -1, curK = 1, drag = null, tick = 0, key = "";
    const sync = () => {
      const pages = opt.pages() || [];
      el.hidden = hidden || !pages.length; if (el.hidden) return;
      el.style.top = Math.max(0, opt.top ? opt.top() : 0) + "px";
      const vr = el.getBoundingClientRect(), mid = (vr.top + vr.bottom) / 2;
      let i = opt.current ? opt.current() : -1;
      if (i >= 0 && pages[i]) { const b = pages[i].getBoundingClientRect(); if (!(b.bottom > vr.top && b.top < vr.bottom)) i = -1; } else i = -1;
      if (i < 0) { let best = 1e9; pages.forEach((p, j) => { const b = p.getBoundingClientRect(); const d = b.top <= mid && b.bottom >= mid ? 0 : Math.min(Math.abs(b.top - mid), Math.abs(b.bottom - mid)); if (d < best) { best = d; i = j; } }); }
      const pg = pages[i]; if (!pg) return;
      const b = pg.getBoundingClientRect(), k = (opt.k && opt.k(i, pg)) || 1, m = (opt.margins && opt.margins(i, pg)) || { top: 0, bottom: 0 };
      cur = i; curK = k;
      Object.assign(inn.style, { top: (b.top - vr.top) + "px", height: b.height + "px" });
      if (!drag) { Object.assign(body.style, { top: m.top + "px", height: Math.max(0, b.height - m.top - m.bottom) + "px" }); mT.style.top = m.top + "px"; mB.style.top = (b.height - m.bottom) + "px"; }
      const kk = `${Math.round(b.height)}|${k.toFixed(3)}`;
      if (kk !== key) { key = kk; inn.querySelectorAll(".fxr-svg").forEach((x) => x.remove()); body.insertAdjacentHTML("afterend", svg(b.height, k, true)); }
    };
    const later = () => { if (tick) return; tick = requestAnimationFrame(() => { tick = 0; sync(); }); };
    const sr = opt.scrollRoot || window;
    sr.addEventListener("scroll", later, true); window.addEventListener("resize", later);
    const ro = new ResizeObserver(later); ro.observe(document.body);
    const down = (which) => (e) => { if (e.button !== 0 || !opt.onMargin) return; e.preventDefault(); e.stopPropagation(); drag = { which, y: e.clientY, el: which === "top" ? mT : mB, y0: parseFloat((which === "top" ? mT : mB).style.top) || 0 }; el.classList.add("fxr-drag"); };
    mT.addEventListener("mousedown", down("top")); mB.addEventListener("mousedown", down("bottom"));
    const move = (e) => { if (!drag) return; drag.dy = e.clientY - drag.y; drag.el.style.top = drag.y0 + drag.dy + "px"; };
    const up = () => {
      const d = drag; drag = null; el.classList.remove("fxr-drag"); if (!d) return;
      if (Math.abs(d.dy || 0) >= 2) opt.onMargin(d.which, cur, (d.which === "top" ? d.dy : -d.dy) / curK);
      sync();
    };
    window.addEventListener("mousemove", move); window.addEventListener("mouseup", up);
    el.addEventListener("dblclick", (e) => { if (opt.onDblClick) { e.preventDefault(); opt.onDblClick(); } });
    sync();
    return {
      el, sync,
      get page() { return cur; },
      set hidden(v) { hidden = !!v; sync(); }, get hidden() { return hidden; },
      destroy() { sr.removeEventListener("scroll", later, true); window.removeEventListener("resize", later); window.removeEventListener("mousemove", move); window.removeEventListener("mouseup", up); ro.disconnect(); el.remove(); },
    };
  }
  root.FxRuler = { svg, vertical };
})(typeof globalThis !== "undefined" ? globalThis : this);
