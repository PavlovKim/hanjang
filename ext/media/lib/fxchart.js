// FraxGen 공용 차트 — 엑셀·파워포인트·워드가 같이 쓰는 DrawingML 차트(c:chartSpace) 읽기 · SVG 그리기 · XML 쓰기.
// 외부 라이브러리 없이 동작(인터넷 불필요).
//   FxChart.parse(xml) → spec   ·   FxChart.render(el, spec, {width, height})   ·   FxChart.toXml(spec) → 문자열
//   spec = { type, barDir, grouping, title, legendPos(null=범례 없음), varyColors, dataLabels: {val, pct, cat}, axisTitles: {cat, val}, radarStyle,
//            series: [{ name, nameRef, catRef, valRef, xRef, categories, values, color, type }] }   (계열마다 type 이 다르면 콤보)
(function () {
  const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const PALETTE = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#264478", "#9E480E", "#636363", "#997300", "#255E91", "#43682B"];
  const SCHEME = { accent1: 0, accent2: 1, accent3: 2, accent4: 3, accent5: 4, accent6: 5, tx1: "#000000", dk1: "#000000", bg1: "#FFFFFF", lt1: "#FFFFFF", tx2: "#44546A", dk2: "#44546A", bg2: "#E7E6E6", lt2: "#E7E6E6" };
  const TYPES = [
    { id: "col", label: "세로 막대형", spec: { type: "bar", barDir: "col", grouping: "clustered" } },
    { id: "colStacked", label: "누적 세로 막대형", spec: { type: "bar", barDir: "col", grouping: "stacked" } },
    { id: "bar", label: "가로 막대형", spec: { type: "bar", barDir: "bar", grouping: "clustered" } },
    { id: "line", label: "꺾은선형", spec: { type: "line", grouping: "standard" } },
    { id: "area", label: "영역형", spec: { type: "area", grouping: "standard" } },
    { id: "pie", label: "원형", spec: { type: "pie" } },
    { id: "doughnut", label: "도넛형", spec: { type: "doughnut" } },
    { id: "scatter", label: "분산형", spec: { type: "scatter" } },
    { id: "radar", label: "방사형", spec: { type: "radar", radarStyle: "marker" } },
    { id: "radarFilled", label: "채워진 방사형", spec: { type: "radar", radarStyle: "filled" } },
    { id: "combo", label: "콤보(막대+꺾은선)", spec: { type: "bar", barDir: "col", grouping: "clustered", combo: true } },
  ];

  // ---------------- 읽기 ----------------
  const kids = (n, name, ns = C) => n ? [...n.childNodes].filter((x) => x.nodeType === 1 && x.localName === name && x.namespaceURI === ns) : [];
  const kid = (n, name, ns = C) => kids(n, name, ns)[0] || null;
  const val = (n) => (n ? n.getAttribute("val") : null);
  function color(spPr, preferLine) {
    if (!spPr) return null;
    const fill = preferLine ? (kid(kid(spPr, "ln", A), "solidFill", A) || kid(spPr, "solidFill", A)) : (kid(spPr, "solidFill", A) || kid(kid(spPr, "ln", A), "solidFill", A));
    if (!fill) return null;
    const s = kid(fill, "srgbClr", A); if (s) return "#" + s.getAttribute("val");
    const sc = kid(fill, "schemeClr", A);
    if (sc) { const v = SCHEME[sc.getAttribute("val")]; if (typeof v === "number") return shade(PALETTE[v], sc); if (v) return v; }
    return null;
  }
  function shade(hex, el) {
    // lumMod/lumOff 만 대강 반영
    const lm = kid(el, "lumMod", A), lo = kid(el, "lumOff", A);
    if (!lm && !lo) return hex;
    let [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
    const mod = lm ? +lm.getAttribute("val") / 1e5 : 1, off = lo ? +lo.getAttribute("val") / 1e5 : 0;
    [r, g, b] = [r, g, b].map((x) => Math.min(1, x * mod + off));
    return "#" + [r, g, b].map((x) => Math.round(x * 255).toString(16).padStart(2, "0")).join("");
  }
  function cache(ref) {
    // c:strRef / c:numRef / c:multiLvlStrRef / c:strLit / c:numLit → { f, pts[] }
    if (!ref) return { f: null, pts: [] };
    const inner = kid(ref, "strRef") || kid(ref, "numRef") || kid(ref, "multiLvlStrRef") || kid(ref, "strLit") || kid(ref, "numLit");
    if (!inner) { const v = kid(ref, "v"); return { f: null, pts: v ? [v.textContent] : [] }; }
    const f = kid(inner, "f");
    let c = kid(inner, "strCache") || kid(inner, "numCache") || kid(inner, "multiLvlStrCache") || inner;
    if (c.localName === "multiLvlStrCache") c = kid(c, "lvl") || c;
    const n = +(val(kid(c, "ptCount")) || 0), pts = new Array(n).fill(null);
    for (const p of kids(c, "pt")) { const i = +p.getAttribute("idx"); const v = kid(p, "v"); pts[i] = v ? v.textContent : null; }
    return { f: f ? f.textContent : null, pts };
  }
  const num = (x) => (x == null || x === "" || isNaN(+x) ? null : +x);
  const GROUPS = { barChart: "bar", bar3DChart: "bar", lineChart: "line", line3DChart: "line", stockChart: "line", radarChart: "radar", areaChart: "area", area3DChart: "area", pieChart: "pie", pie3DChart: "pie", ofPieChart: "pie", doughnutChart: "doughnut", scatterChart: "scatter", bubbleChart: "scatter" };
  function parse(xml) {
    const doc = typeof xml === "string" ? new DOMParser().parseFromString(xml, "application/xml") : xml;
    const chart = doc.getElementsByTagNameNS(C, "chart")[0];
    const plot = chart && kid(chart, "plotArea");
    if (!plot) throw new Error("차트 XML 이 아닙니다");
    const spec = { type: null, barDir: "col", grouping: "clustered", title: "", legendPos: null, varyColors: false, series: [] };
    const t = kid(chart, "title");
    if (t && val(kid(chart, "autoTitleDeleted")) !== "1") spec.title = [...t.getElementsByTagNameNS(A, "t")].map((x) => x.textContent).join("") || cache(kid(t, "tx")).pts.join("");
    const lg = kid(chart, "legend"); if (lg) spec.legendPos = val(kid(lg, "legendPos")) || "r";
    for (const g of [...plot.childNodes].filter((x) => x.nodeType === 1 && GROUPS[x.localName])) {
      const type = GROUPS[g.localName];
      if (!spec.type) {
        spec.type = type;
        if (type === "bar") { spec.barDir = val(kid(g, "barDir")) || "col"; spec.grouping = val(kid(g, "grouping")) || "clustered"; }
        else if (type === "line" || type === "area") spec.grouping = val(kid(g, "grouping")) || "standard";
        spec.varyColors = val(kid(g, "varyColors")) === "1";
        if (type === "doughnut") spec.holeSize = +(val(kid(g, "holeSize")) || 50);
        if (type === "radar") spec.radarStyle = val(kid(g, "radarStyle")) || "marker";
      }
      const dl = kid(g, "dLbls") || (kid(g, "ser") && kid(kid(g, "ser"), "dLbls"));
      if (dl && val(kid(dl, "delete")) !== "1") { const on = (n) => val(kid(dl, n)) === "1"; if (on("showVal") || on("showPercent") || on("showCatName")) spec.dataLabels = { val: on("showVal"), pct: on("showPercent"), cat: on("showCatName") }; }
      for (const s of kids(g, "ser")) {
        const tx = cache(kid(s, "tx")), cat = cache(kid(s, "cat") || kid(s, "xVal")), v = cache(kid(s, "val") || kid(s, "yVal"));
        const ser = {
          name: tx.pts.join(" ") || `계열${spec.series.length + 1}`, nameRef: tx.f,
          categories: cat.pts.map((x) => (x == null ? "" : x)), catRef: cat.f,
          values: v.pts.map(num), valRef: v.f,
          color: color(kid(s, "spPr"), type === "line" || type === "scatter"),
        };
        if (type !== spec.type) ser.type = type;
        if (type === "pie" || type === "doughnut") ser.pointColors = kids(s, "dPt").reduce((o, d) => { o[+val(kid(d, "idx"))] = color(kid(d, "spPr")); return o; }, {});
        spec.series.push(ser);
      }
    }
    if (!spec.type) spec.type = "bar";
    const axT = (ax) => { const tt = ax && kid(ax, "title"); return tt ? [...tt.getElementsByTagNameNS(A, "t")].map((q) => q.textContent).join("") : ""; };
    const cA = kid(plot, "catAx") || kid(plot, "dateAx"), vAs = kids(plot, "valAx");
    const catT = axT(cA || (spec.type === "scatter" ? vAs[0] : null)), valT = axT(cA ? vAs[0] : vAs[1] || vAs[0]);
    if (catT || valT) spec.axisTitles = { cat: catT, val: valT };
    if (new Set(spec.series.map((q) => q.type || spec.type)).size > 1) spec.combo = true;
    return spec;
  }

  // ---------------- 그리기 ----------------
  const esc = (s) => String(s == null ? "" : s).replace(/[<>&"]/g, (c) => ({ "<": "&lt;", ">": "&gt;", "&": "&amp;", '"': "&quot;" })[c]);
  const FONT = `font-family="'Malgun Gothic','맑은 고딕','Noto Sans KR','Segoe UI',sans-serif"`;
  function nice(lo, hi, n = 5) {
    if (lo === hi) { hi = lo + 1; lo = Math.min(0, lo); }
    const span = hi - lo, raw = span / n, mag = Math.pow(10, Math.floor(Math.log10(raw)));
    const step = [1, 2, 2.5, 5, 10].map((k) => k * mag).find((s) => s >= raw) || 10 * mag;
    return { lo: Math.floor(lo / step) * step, hi: Math.ceil(hi / step) * step, step };
  }
  const fmt = (v) => { const a = Math.abs(v); if (a >= 1e9) return +(v / 1e9).toFixed(1) + "B"; if (a >= 1e6) return +(v / 1e6).toFixed(1) + "M"; if (a >= 1e4) return +(v / 1e3).toFixed(0) + "K"; return String(+v.toFixed(2)); };
  const textW = (s, px) => [...String(s)].reduce((w, ch) => w + (ch.charCodeAt(0) > 255 ? px : px * 0.58), 0);
  function render(el, spec, opt = {}) {
    const W = Math.max(120, opt.width || el.clientWidth || 480), H = Math.max(90, opt.height || el.clientHeight || 300);
    const out = [], fs = Math.max(9, Math.min(13, Math.round(Math.min(W, H) / 28)));
    const col = (i, s) => (s && s.color) || PALETTE[i % PALETTE.length];
    out.push(`<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" ${FONT} font-size="${fs}"><rect width="${W}" height="${H}" fill="#fff"/>`);
    let top = 8, bottom = H - 8, left = 8, right = W - 8;
    if (spec.title) { out.push(`<text x="${W / 2}" y="${top + fs * 1.3}" text-anchor="middle" font-size="${Math.round(fs * 1.35)}" fill="#404040">${esc(spec.title)}</text>`); top += fs * 2; }
    const series = (spec.series || []).filter((s) => s.values && s.values.length);
    const isPie = spec.type === "pie" || spec.type === "doughnut";
    // 범례
    const legendItems = isPie && series[0] ? (series[0].categories.length ? series[0].categories : series[0].values.map((_, i) => String(i + 1))).map((c, i) => [c, (series[0].pointColors && series[0].pointColors[i]) || PALETTE[i % PALETTE.length]]) : series.map((s, i) => [s.name, col(i, s)]);
    const lp = spec.legendPos === null ? null : (spec.legendPos || (isPie ? "r" : "b"));
    if (lp && legendItems.length) {
      if (lp === "r" || lp === "l") {
        const lw = Math.min(W * 0.35, Math.max(...legendItems.map(([n]) => textW(n, fs))) + fs * 2);
        const x0 = lp === "r" ? right - lw : left;
        const y0 = (top + bottom) / 2 - legendItems.length * fs * 0.75;
        legendItems.forEach(([n, c], i) => { const y = y0 + i * fs * 1.5; out.push(`<rect x="${x0}" y="${y - fs * 0.75}" width="${fs * 0.8}" height="${fs * 0.8}" fill="${c}"/><text x="${x0 + fs * 1.2}" y="${y}" fill="#595959">${esc(n)}</text>`); });
        if (lp === "r") right -= lw + 6; else left += lw + 6;
      } else {
        let x = 0; const items = legendItems.map(([n, c]) => { const w = textW(n, fs) + fs * 2; const it = { n, c, x }; x += w; return it; });
        const x0 = Math.max(left, (W - x) / 2), y = lp === "t" ? top + fs : bottom - 2;
        items.forEach((it) => out.push(`<rect x="${x0 + it.x}" y="${y - fs * 0.75}" width="${fs * 0.8}" height="${fs * 0.8}" fill="${it.c}"/><text x="${x0 + it.x + fs * 1.1}" y="${y}" fill="#595959">${esc(it.n)}</text>`));
        if (lp === "t") top += fs * 1.8; else bottom -= fs * 1.8;
      }
    }
    if (!series.length) { out.push(`<text x="${W / 2}" y="${H / 2}" text-anchor="middle" fill="#999">데이터 없음</text></svg>`); el.innerHTML = out.join(""); return; }

    if (isPie) {
      const s = series[0], vals = s.values.map((v) => Math.max(0, v || 0)), sum = vals.reduce((a, b) => a + b, 0) || 1;
      const cx = (left + right) / 2, cy = (top + bottom) / 2, r = Math.max(10, Math.min(right - left, bottom - top) / 2 - 4), hole = spec.type === "doughnut" ? r * (spec.holeSize || 50) / 100 : 0;
      let a0 = -Math.PI / 2;
      vals.forEach((v, i) => {
        const a1 = a0 + (v / sum) * Math.PI * 2, c = (s.pointColors && s.pointColors[i]) || PALETTE[i % PALETTE.length];
        const big = a1 - a0 > Math.PI ? 1 : 0, P = (rr, a) => `${(cx + rr * Math.cos(a)).toFixed(2)} ${(cy + rr * Math.sin(a)).toFixed(2)}`;
        const d = v >= sum ? (hole ? `M${P(r, 0)}A${r} ${r} 0 1 1 ${P(r, Math.PI)}A${r} ${r} 0 1 1 ${P(r, 0)}M${P(hole, 0)}A${hole} ${hole} 0 1 0 ${P(hole, Math.PI)}A${hole} ${hole} 0 1 0 ${P(hole, 0)}Z` : `M${P(r, 0)}A${r} ${r} 0 1 1 ${P(r, Math.PI)}A${r} ${r} 0 1 1 ${P(r, 0)}Z`)
          : hole ? `M${P(r, a0)}A${r} ${r} 0 ${big} 1 ${P(r, a1)}L${P(hole, a1)}A${hole} ${hole} 0 ${big} 0 ${P(hole, a0)}Z` : `M${cx} ${cy}L${P(r, a0)}A${r} ${r} 0 ${big} 1 ${P(r, a1)}Z`;
        out.push(`<path d="${d}" fill="${c}" stroke="#fff" stroke-width="1.5" fill-rule="evenodd"/>`);
        const dlab = spec.dataLabels ? [spec.dataLabels.cat ? s.categories[i] : "", spec.dataLabels.val ? fmt(v) : "", spec.dataLabels.pct ? Math.round((v / sum) * 100) + "%" : ""].filter(Boolean).join(" ") : Math.round((v / sum) * 100) + "%";
        if (dlab && v / sum > 0.04) { const am = (a0 + a1) / 2, rl = hole ? (r + hole) / 2 : r * 0.65; out.push(`<text x="${cx + rl * Math.cos(am)}" y="${cy + rl * Math.sin(am) + fs * 0.35}" text-anchor="middle" fill="#fff" font-weight="600">${esc(dlab)}</text>`); }
        a0 = a1;
      });
      out.push("</svg>"); el.innerHTML = out.join(""); return;
    }

    if (spec.type === "radar") { radar(out, spec, series, { left, right, top, bottom, fs, col }); out.push("</svg>"); el.innerHTML = out.join(""); return; }
    const scatter = spec.type === "scatter";
    const horiz = spec.type === "bar" && spec.barDir === "bar";
    const stacked = /stacked/i.test(spec.grouping || ""), percent = /percent/i.test(spec.grouping || "");
    const n = Math.max(...series.map((s) => s.values.length));
    const cats = (series.find((s) => s.categories && s.categories.some((c) => c !== "")) || { categories: [] }).categories;
    // 값 범위
    let lo = 0, hi = 0, xlo = Infinity, xhi = -Infinity;
    if (stacked && !scatter) {
      for (let i = 0; i < n; i++) { let p = 0, m = 0, tot = 0; for (const s of series) { const v = s.values[i] || 0; tot += Math.abs(v); v >= 0 ? (p += v) : (m += v); } if (percent) { p = 100; m = m < 0 ? -100 : 0; } hi = Math.max(hi, p); lo = Math.min(lo, m); }
    } else for (const s of series) for (const v of s.values) if (v != null) { hi = Math.max(hi, v); lo = Math.min(lo, v); }
    // 분산형: X 가 숫자가 아니면 순번(1, 2, …)을 X 로 쓴다
    const xOf = (s, i) => { const v = num(s.categories[i]); return v != null ? v : i + 1; };
    if (scatter) for (const s of series) s.values.forEach((_, i) => { const xv = xOf(s, i); xlo = Math.min(xlo, xv); xhi = Math.max(xhi, xv); });
    const yr = nice(lo, hi), xr = scatter && isFinite(xlo) ? nice(Math.min(0, xlo), xhi) : null;
    // 축 글자 자리
    const tickLabels = []; for (let v = yr.lo; v <= yr.hi + yr.step / 2; v += yr.step) tickLabels.push(percent ? v + "%" : fmt(v));
    const catW = Math.max(0, ...cats.map((c) => textW(c, fs)));
    const at = spec.axisTitles || {}, vT = horiz ? at.cat : at.val, hT = horiz ? at.val : at.cat;
    if (vT) { out.push(`<text transform="translate(${left + fs * 0.9} ${(top + bottom) / 2}) rotate(-90)" text-anchor="middle" fill="#595959" font-weight="600">${esc(vT)}</text>`); left += fs * 1.6; }
    if (hT) { out.push(`<text x="${(left + right) / 2}" y="${bottom - 2}" text-anchor="middle" fill="#595959" font-weight="600">${esc(hT)}</text>`); bottom -= fs * 1.6; }
    if (horiz) { left += Math.min(W * 0.3, catW + 6); bottom -= fs * 1.6; }
    else { left += Math.max(...tickLabels.map((t) => textW(t, fs))) + 8; bottom -= fs * 1.6; }
    right -= 6; top += 4;
    const PW = right - left, PH = bottom - top;
    const vpos = (v) => horiz ? left + ((v - yr.lo) / (yr.hi - yr.lo)) * PW : bottom - ((v - yr.lo) / (yr.hi - yr.lo)) * PH;
    // 눈금·격자
    tickLabels.forEach((t, k) => {
      const v = yr.lo + k * yr.step, p = vpos(v);
      if (horiz) out.push(`<line x1="${p}" y1="${top}" x2="${p}" y2="${bottom}" stroke="#d9d9d9"/><text x="${p}" y="${bottom + fs * 1.3}" text-anchor="middle" fill="#595959">${t}</text>`);
      else out.push(`<line x1="${left}" y1="${p}" x2="${right}" y2="${p}" stroke="#d9d9d9"/><text x="${left - 5}" y="${p + fs * 0.35}" text-anchor="end" fill="#595959">${t}</text>`);
    });
    const zero = vpos(Math.max(yr.lo, Math.min(0, yr.hi)));
    out.push(horiz ? `<line x1="${zero}" y1="${top}" x2="${zero}" y2="${bottom}" stroke="#a6a6a6"/>` : `<line x1="${left}" y1="${zero}" x2="${right}" y2="${zero}" stroke="#a6a6a6"/>`);
    if (scatter && xr) {
      const xpos = (x) => left + ((x - xr.lo) / (xr.hi - xr.lo)) * PW;
      for (let x = xr.lo; x <= xr.hi + xr.step / 2; x += xr.step) out.push(`<text x="${xpos(x)}" y="${bottom + fs * 1.3}" text-anchor="middle" fill="#595959">${fmt(x)}</text>`);
      series.forEach((s, si) => s.values.forEach((v, i) => { const x = xOf(s, i); if (v == null) return; out.push(`<circle cx="${xpos(x)}" cy="${vpos(v)}" r="${Math.max(2.5, fs * 0.3)}" fill="${col(si, s)}"/>`); }));
      out.push("</svg>"); el.innerHTML = out.join(""); return;
    }
    // 항목 글자
    const band = (horiz ? PH : PW) / Math.max(1, n);
    const step = Math.max(1, Math.ceil((horiz ? fs * 1.4 : catW + 8) / band));
    for (let i = 0; i < n; i += horiz ? 1 : step) {
      const c = cats[i] != null ? cats[i] : String(i + 1), mid = (horiz ? top : left) + band * (i + 0.5);
      if (horiz) out.push(`<text x="${left - 5}" y="${top + PH - band * (i + 0.5) + fs * 0.35}" text-anchor="end" fill="#595959">${esc(c)}</text>`);
      else out.push(`<text x="${mid}" y="${bottom + fs * 1.3}" text-anchor="middle" fill="#595959">${esc(c)}</text>`);
    }
    // 계열 — 막대 먼저, 선·영역은 위에
    const dLab = (s, i, v) => { const d = spec.dataLabels; if (!d || s.values[i] == null) return ""; return [d.cat ? cats[i] : "", d.val ? (percent ? Math.round(v) + "%" : fmt(s.values[i])) : ""].filter(Boolean).join(" "); };
    const barS = series.filter((s) => (s.type || spec.type) === "bar");
    const pos0 = new Array(n).fill(0), neg0 = new Array(n).fill(0);
    const totals = new Array(n).fill(0).map((_, i) => series.reduce((a, s) => a + Math.abs(s.values[i] || 0), 0) || 1);
    const pv = (s, i) => { const v = s.values[i] || 0; return percent ? (v / totals[i]) * 100 : v; };
    barS.forEach((s) => {
      const si = series.indexOf(s), k = barS.indexOf(s);
      for (let i = 0; i < n; i++) {
        const v = pv(s, i); if (s.values[i] == null) continue;
        let a, b;
        if (stacked) { const base = v >= 0 ? pos0[i] : neg0[i]; a = vpos(base); b = vpos(base + v); v >= 0 ? (pos0[i] += v) : (neg0[i] += v); }
        else { a = zero; b = vpos(v); }
        const gw = band * 0.7, w = stacked ? gw : gw / barS.length, off = band * 0.15 + (stacked ? 0 : k * w);
        const lab = dLab(s, i, v);
        if (horiz) { const y = top + PH - band * (i + 1) + off; out.push(`<rect x="${Math.min(a, b)}" y="${y}" width="${Math.abs(b - a)}" height="${w * 0.95}" fill="${col(si, s)}"/>`); if (lab) out.push(stacked ? `<text x="${(a + b) / 2}" y="${y + w * 0.5 + fs * 0.35}" text-anchor="middle" fill="#fff">${esc(lab)}</text>` : `<text x="${Math.max(a, b) + 3}" y="${y + w * 0.5 + fs * 0.35}" fill="#404040">${esc(lab)}</text>`); }
        else { const x = left + band * i + off; out.push(`<rect x="${x}" y="${Math.min(a, b)}" width="${w * 0.95}" height="${Math.abs(b - a)}" fill="${col(si, s)}"/>`); if (lab) out.push(stacked ? `<text x="${x + w * 0.475}" y="${(a + b) / 2 + fs * 0.35}" text-anchor="middle" fill="#fff">${esc(lab)}</text>` : `<text x="${x + w * 0.475}" y="${Math.min(a, b) - 3}" text-anchor="middle" fill="#404040">${esc(lab)}</text>`); }
      }
    });
    const lineS = series.filter((s) => (s.type || spec.type) !== "bar");
    const acc = new Array(n).fill(0);
    lineS.forEach((s) => {
      const si = series.indexOf(s), area = (s.type || spec.type) === "area", c = col(si, s);
      const pts = [];
      for (let i = 0; i < n; i++) { if (s.values[i] == null) continue; let v = pv(s, i); if (stacked) { acc[i] += v; v = acc[i]; } pts.push([left + band * (i + 0.5), vpos(v), i]); }
      if (!pts.length) return;
      const d = pts.map((p, j) => (j ? "L" : "M") + p[0].toFixed(1) + " " + p[1].toFixed(1)).join("");
      if (area) out.push(`<path d="${d}L${pts[pts.length - 1][0]} ${zero}L${pts[0][0]} ${zero}Z" fill="${c}" fill-opacity=".75"/>`);
      else { out.push(`<path d="${d}" fill="none" stroke="${c}" stroke-width="2.25" stroke-linejoin="round"/>`); pts.forEach((p) => out.push(`<circle cx="${p[0]}" cy="${p[1]}" r="${Math.max(2, fs * 0.25)}" fill="${c}"/>`)); }
      pts.forEach((p) => { const lab = dLab(s, p[2], s.values[p[2]]); if (lab) out.push(`<text x="${p[0]}" y="${p[1] - fs * 0.6}" text-anchor="middle" fill="#404040">${esc(lab)}</text>`); });
    });
    out.push("</svg>");
    el.innerHTML = out.join("");
  }

  function radar(out, spec, series, { left, right, top, bottom, fs, col }) {
    const n = Math.max(...series.map((s) => s.values.length)), cats = (series[0] && series[0].categories) || [];
    let hi = 0, lo = 0; for (const s of series) for (const v of s.values) if (v != null) { hi = Math.max(hi, v); lo = Math.min(lo, v); }
    const yr = nice(lo, hi, 4), cx = (left + right) / 2, cy = (top + bottom) / 2 + fs * 0.3;
    const R = Math.max(10, Math.min(right - left - fs * 8, bottom - top - fs * 3) / 2);
    const ang = (i) => -Math.PI / 2 + (i / Math.max(1, n)) * Math.PI * 2, rr = (v) => ((v - yr.lo) / (yr.hi - yr.lo)) * R;
    const P = (i, r) => `${(cx + r * Math.cos(ang(i))).toFixed(1)} ${(cy + r * Math.sin(ang(i))).toFixed(1)}`;
    for (let v = yr.lo + yr.step; v <= yr.hi + yr.step / 2; v += yr.step) { const r = rr(v); out.push(`<path d="M${[...Array(n).keys()].map((i) => P(i, r)).join("L")}Z" fill="none" stroke="#d9d9d9"/><text x="${cx + 3}" y="${cy - r + fs * 0.35}" fill="#8c8c8c">${fmt(v)}</text>`); }
    for (let i = 0; i < n; i++) {
      out.push(`<line x1="${cx}" y1="${cy}" x2="${P(i, R).split(" ")[0]}" y2="${P(i, R).split(" ")[1]}" stroke="#d9d9d9"/>`);
      const [lx, ly] = P(i, R + fs * 0.9).split(" ").map(Number), c = Math.cos(ang(i));
      out.push(`<text x="${lx}" y="${ly + fs * 0.35}" text-anchor="${Math.abs(c) < 0.2 ? "middle" : c > 0 ? "start" : "end"}" fill="#595959">${esc(cats[i] != null ? cats[i] : i + 1)}</text>`);
    }
    series.forEach((s, si) => {
      const c = col(si, s), pts = s.values.map((v, i) => P(i, rr(v || 0)));
      out.push(`<path d="M${pts.join("L")}Z" fill="${spec.radarStyle === "filled" ? c : "none"}" fill-opacity="${spec.radarStyle === "filled" ? 0.45 : 0}" stroke="${c}" stroke-width="2"/>`);
      if (spec.radarStyle !== "filled") pts.forEach((p) => { const [x0, y0] = p.split(" "); out.push(`<circle cx="${x0}" cy="${y0}" r="${Math.max(2, fs * 0.25)}" fill="${c}"/>`); });
      if (spec.dataLabels && spec.dataLabels.val) s.values.forEach((v, i) => { if (v == null) return; const [x0, y0] = P(i, rr(v)).split(" ").map(Number); out.push(`<text x="${x0}" y="${y0 - fs * 0.5}" text-anchor="middle" fill="#404040">${fmt(v)}</text>`); });
    });
  }

  // ---------------- 쓰기 ----------------
  const x = (s) => String(s == null ? "" : s).replace(/[<>&"']/g, (c) => ({ "<": "&lt;", ">": "&gt;", "&": "&amp;", '"': "&quot;", "'": "&apos;" })[c]);
  const strData = (ref, pts) => {
    const cacheXml = `<c:ptCount val="${pts.length}"/>` + pts.map((p, i) => `<c:pt idx="${i}"><c:v>${x(p)}</c:v></c:pt>`).join("");
    return ref ? `<c:strRef><c:f>${x(ref)}</c:f><c:strCache>${cacheXml}</c:strCache></c:strRef>` : `<c:strLit>${cacheXml}</c:strLit>`;
  };
  const numData = (ref, vals) => {
    const cacheXml = `<c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>` + vals.map((v, i) => (v == null || isNaN(v) ? "" : `<c:pt idx="${i}"><c:v>${+v}</c:v></c:pt>`)).join("");
    return ref ? `<c:numRef><c:f>${x(ref)}</c:f><c:numCache>${cacheXml}</c:numCache></c:numRef>` : `<c:numLit>${cacheXml}</c:numLit>`;
  };
  const solid = (c) => `<a:solidFill><a:srgbClr val="${String(c).replace("#", "").toUpperCase()}"/></a:solidFill>`;
  const txPr = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="595959"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:defRPr></a:pPr><a:endParaRPr lang="ko-KR"/></a:p></c:txPr>`;
  function toXml(spec) {
    const type = spec.type || "bar", isPie = type === "pie" || type === "doughnut", scatter = type === "scatter";
    const grouping = spec.grouping || (type === "bar" ? "clustered" : "standard");
    const serT = (s) => (spec.combo || s.type ? s.type || type : type);
    const serX = (s, i, type) => {
      const scatter = type === "scatter", isPie = type === "pie" || type === "doughnut";
      const c = s.color || PALETTE[i % PALETTE.length];
      const tx = s.nameRef ? `<c:tx>${strData(s.nameRef, [s.name])}</c:tx>` : `<c:tx><c:v>${x(s.name || `계열${i + 1}`)}</c:v></c:tx>`;
      let sp = "", extra = "";
      if (type === "line" || type === "radar" || scatter) sp = `<c:spPr><a:ln w="28575" cap="rnd">${solid(c)}<a:round/></a:ln></c:spPr>`;
      if (type === "radar" && spec.radarStyle === "filled") sp = `<c:spPr><a:solidFill><a:srgbClr val="${String(c).replace("#", "").toUpperCase()}"><a:alpha val="50000"/></a:srgbClr></a:solidFill><a:ln w="19050">${solid(c)}</a:ln></c:spPr>`;
      else if (!isPie) sp = `<c:spPr>${solid(c)}<a:ln><a:noFill/></a:ln></c:spPr>`;
      if (type === "line" || (type === "radar" && spec.radarStyle !== "filled")) extra = `<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${solid(c)}</c:spPr></c:marker>`;
      if (scatter) extra = `<c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>${solid(c)}</c:spPr></c:marker>`;
      if (type === "bar") extra = `<c:invertIfNegative val="0"/>`;
      const dpts = isPie ? (s.values || []).map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr>${solid((s.pointColors && s.pointColors[k]) || PALETTE[k % PALETTE.length])}<a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>`).join("") : "";
      const cats = s.categories || [];
      const catXml = scatter ? `<c:xVal>${numData(s.catRef, cats.map(num))}</c:xVal>` : cats.length ? `<c:cat>${strData(s.catRef, cats)}</c:cat>` : "";
      const valXml = scatter ? `<c:yVal>${numData(s.valRef, s.values || [])}</c:yVal>` : `<c:val>${numData(s.valRef, s.values || [])}</c:val>`;
      const smooth = type === "line" || scatter ? `<c:smooth val="0"/>` : "";
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${sp}${extra}${dpts}${catXml}${valXml}${smooth}</c:ser>`;
    };
    const all = (spec.series || []).map((s, i) => ({ s, i, t: serT(s) }));
    const serOf = (t) => all.filter((q) => q.t === t || (t === "bar" && !["line", "area", "scatter", "radar", "pie", "doughnut"].includes(q.t))).map((q) => serX(q.s, q.i, t)).join("");
    const d = spec.dataLabels, dl = d && (d.val || d.pct || d.cat) ? `<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${txPr}<c:showLegendKey val="0"/><c:showVal val="${d.val ? 1 : 0}"/><c:showCatName val="${d.cat ? 1 : 0}"/><c:showSerName val="0"/><c:showPercent val="${d.pct ? 1 : 0}"/><c:showBubbleSize val="0"/></c:dLbls>` : "";
    const ax = `<c:axId val="111111111"/><c:axId val="222222222"/>`;
    const mk = (t) => {
      const ser = serOf(t); if (!ser) return "";
      const g = t === type ? grouping : t === "bar" ? "clustered" : "standard";
      if (t === "bar") return `<c:barChart><c:barDir val="${spec.barDir === "bar" ? "bar" : "col"}"/><c:grouping val="${g}"/><c:varyColors val="0"/>${ser}${dl}<c:gapWidth val="150"/>${/stacked/i.test(g) ? '<c:overlap val="100"/>' : ""}${ax}</c:barChart>`;
      if (t === "line") return `<c:lineChart><c:grouping val="${g}"/><c:varyColors val="0"/>${ser}${dl}<c:marker val="1"/>${ax}</c:lineChart>`;
      if (t === "area") return `<c:areaChart><c:grouping val="${g}"/><c:varyColors val="0"/>${ser}${dl}${ax}</c:areaChart>`;
      if (t === "pie") return `<c:pieChart><c:varyColors val="1"/>${ser}${dl}<c:firstSliceAng val="0"/></c:pieChart>`;
      if (t === "doughnut") return `<c:doughnutChart><c:varyColors val="1"/>${ser}${dl}<c:firstSliceAng val="0"/><c:holeSize val="${spec.holeSize || 50}"/></c:doughnutChart>`;
      if (t === "radar") return `<c:radarChart><c:radarStyle val="${spec.radarStyle === "filled" ? "filled" : "marker"}"/><c:varyColors val="0"/>${ser}${dl}${ax}</c:radarChart>`;
      return `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser}${dl}${ax}</c:scatterChart>`;
    };
    // 콤보: 막대 묶음 먼저, 그다음 선·영역 묶음(같은 축을 같이 쓴다)
    const group = isPie || scatter || type === "radar" ? mk(type) : ["bar", "area", "line"].filter((t) => t === type || all.some((q) => q.t === t)).map(mk).join("");
    const lineAx = `<c:spPr><a:ln w="9525">${solid("D9D9D9")}</a:ln></c:spPr>`;
    const grid = `<c:majorGridlines><c:spPr><a:ln w="9525">${solid("D9D9D9")}</a:ln></c:spPr></c:majorGridlines>`;
    const horiz = type === "bar" && spec.barDir === "bar";
    const at = spec.axisTitles || {};
    const axTitle = (t, rot) => t ? `<c:title><c:tx><c:rich><a:bodyPr${rot ? ' rot="-5400000" vert="horz"' : ""}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000" b="1"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:defRPr></a:pPr><a:r><a:rPr lang="ko-KR" sz="1000" b="1"/><a:t>${x(t)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : "";
    const catTitle = axTitle(at.cat, horiz), valTitle = axTitle(at.val, !horiz);
    const axes = isPie ? "" : scatter
      ? `<c:valAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${catTitle}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${lineAx}${txPr}<c:crossAx val="222222222"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>` +
        `<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>${grid}${valTitle}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr>${txPr}<c:crossAx val="111111111"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`
      : `<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horiz ? "l" : "b"}"/>${catTitle}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${lineAx}${txPr}<c:crossAx val="222222222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
        `<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horiz ? "b" : "l"}"/>${grid}${valTitle}<c:numFmt formatCode="${/percent/i.test(grouping) ? "0%" : "General"}" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr>${txPr}<c:crossAx val="111111111"/><c:crosses val="autoZero"/><c:crossBetween val="${type === "area" && !all.some((q) => q.t === "bar") ? "midCat" : "between"}"/></c:valAx>`;
    const title = spec.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="0"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:defRPr></a:pPr><a:r><a:rPr lang="ko-KR" sz="1400" b="0"/><a:t>${x(spec.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>` : `<c:autoTitleDeleted val="1"/>`;
    const lp = spec.legendPos === null ? null : (spec.legendPos || (isPie ? "r" : "b"));
    const legend = lp ? `<c:legend><c:legendPos val="${lp}"/><c:overlay val="0"/>${txPr}</c:legend>` : "";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:date1904 val="0"/><c:lang val="ko-KR"/><c:roundedCorners val="0"/>` +
      `<c:chart>${title}<c:plotArea><c:layout/>${group}${axes}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
      `<c:spPr>${solid("FFFFFF")}<a:ln w="9525">${solid("D9D9D9")}</a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="ko-KR"/></a:p></c:txPr></c:chartSpace>`;
  }

  // 표(2차원 배열, 첫 행=계열 이름, 첫 열=항목)로 spec 만들기 — 편집기의 「차트 넣기」에서 쓴다
  function fromTable(rows, base = {}) {
    const head = rows[0] || [], body = rows.slice(1);
    // 문서 표 글: 「300,000」「12%」「1,200원」「$5」 같은 칸도 숫자로(천 단위 쉼표·앞뒤 단위 빼고)
    const cellNum = (x) => { if (typeof x === "number") return x; const m = /^[^\d.+-]*([+-]?[\d,]*\.?\d+)[^\d]*$/.exec(String(x == null ? "" : x).trim()); return m ? num(m[1].replace(/,/g, "")) : null; };
    const series = head.slice(1).map((name, j) => ({ name: String(name || `계열${j + 1}`), categories: body.map((r) => String(r[0] == null ? "" : r[0])), values: body.map((r) => cellNum(r[j + 1])) }));
    const out = { type: "bar", barDir: "col", grouping: "clustered", title: "", ...base, series };
    if (out.combo) series.forEach((q, j) => { if (series.length > 1 && j === series.length - 1) q.type = "line"; else delete q.type; });
    else series.forEach((q) => delete q.type);
    return out;
  }
  // spec → 편집용 표
  function toTable(spec) {
    const s = spec.series || [], n = Math.max(0, ...s.map((x) => x.values.length));
    const rows = [["", ...s.map((x) => x.name)]];
    for (let i = 0; i < n; i++) rows.push([(s[0] && s[0].categories[i]) || "", ...s.map((x) => (x.values[i] == null ? "" : x.values[i]))]);
    return rows;
  }
  const SAMPLE = [["", "계열1", "계열2", "계열3"], ["항목 1", 4.3, 2.4, 2], ["항목 2", 2.5, 4.4, 2], ["항목 3", 3.5, 1.8, 3], ["항목 4", 4.5, 2.8, 5]];

  // 차트 그림(PNG data URL) — 그림으로 대신 보여 줘야 하는 편집기(docx)용. 2배 해상도.
  function toPng(spec, w, h) {
    return new Promise((ok, no) => {
      const box = document.createElement("div"); render(box, spec, { width: Math.round(w), height: Math.round(h) });
      const img = new Image(), k = 2;
      img.onload = () => { const c = document.createElement("canvas"); c.width = Math.round(w * k); c.height = Math.round(h * k); const g = c.getContext("2d"); g.scale(k, k); g.drawImage(img, 0, 0, w, h); ok(c.toDataURL("image/png")); };
      img.onerror = () => no(new Error("차트 그림을 만들지 못했습니다"));
      img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(box.innerHTML);
    });
  }

  // 차트 데이터 편집 창 — 종류·제목·표(첫 행=계열, 첫 열=항목)를 고치고 미리 본다. 확인 → 새 spec, 취소 → null
  function editDialog(spec, { title = "차트", dataOnly = false } = {}) {
    return new Promise((done) => {
      const rows = toTable(spec && spec.series && spec.series.length ? spec : fromTable(SAMPLE));
      let cur = { ...(spec || {}), type: (spec && spec.type) || "bar", barDir: (spec && spec.barDir) || "col", grouping: (spec && spec.grouping) || "clustered" };
      const E = (t, c, x) => { const e = document.createElement(t); if (c) e.className = c; if (x != null) e.textContent = x; return e; };
      const back = E("div", "fx-dlg-back"), dlg = E("div", "fx-dlg");
      const head = E("div", "fx-dlg-head", title), body = E("div", "fx-dlg-body"), foot = E("div", "fx-dlg-foot");
      const left = E("div", "fx-dlg-col"), right = E("div", "fx-dlg-col");
      const sel = E("select", "fx-select fx-chart-type");
      const curId = (cur.combo && TYPES.find((t) => t.id === "combo")) ? "combo" : (TYPES.find((t) => !t.spec.combo && t.spec.type === cur.type && (t.spec.barDir || "col") === (cur.barDir || "col") && (t.spec.type !== "radar" || (t.spec.radarStyle === "filled") === (cur.radarStyle === "filled")) && (!t.spec.grouping || /stacked/i.test(t.spec.grouping) === /stacked/i.test(cur.grouping || ""))) || TYPES[0]).id;
      for (const t of TYPES) { const o = E("option", null, t.label); o.value = t.id; if (t.id === curId) o.selected = true; sel.append(o); }
      const ttl = E("input", "fx-input fx-chart-title"); ttl.placeholder = "차트 제목"; ttl.value = cur.title || "";
      const leg = E("select", "fx-select fx-chart-legend"); for (const [v, n] of [["", "자동"], ["r", "오른쪽"], ["b", "아래"], ["t", "위"], ["l", "왼쪽"], ["none", "없음"]]) { const o = E("option", null, n); o.value = v; leg.append(o); }
      leg.value = cur.legendPos === null ? "none" : cur.legendPos || "";
      const dlBox = Object.assign(E("span", "fx-dlg-tools"), { style: "display:flex;flex-wrap:wrap;gap:4px 12px;min-width:0" }), chk = (n, on) => { const l = E("label"); l.style.whiteSpace = "nowrap"; const c = E("input"); c.type = "checkbox"; c.checked = !!on; l.append(c, document.createTextNode(" " + n)); dlBox.append(l); return c; };
      const dV = chk("값", cur.dataLabels && cur.dataLabels.val), dP = chk("백분율", cur.dataLabels && cur.dataLabels.pct), dC = chk("항목 이름", cur.dataLabels && cur.dataLabels.cat);
      const axC = E("input", "fx-input"), axV = E("input", "fx-input"); axC.placeholder = "가로(항목) 축 제목"; axV.placeholder = "세로(값) 축 제목";
      axC.value = (cur.axisTitles && cur.axisTitles.cat) || ""; axV.value = (cur.axisTitles && cur.axisTitles.val) || "";
      const tbl = E("table", "fx-dlg-grid"), preview = E("div", "fx-dlg-preview");
      const draw = () => {
        tbl.innerHTML = "";
        rows.forEach((r, i) => { const tr = E("tr"); r.forEach((v, j) => { const td = E(i === 0 || j === 0 ? "th" : "td"); td.contentEditable = !(i === 0 && j === 0); td.textContent = v; td.oninput = () => { rows[i][j] = td.textContent; upd(); }; tr.append(td); }); tbl.append(tr); });
      };
      const build = () => {
        if (dataOnly) return fromTable(rows, cur);
        const t = TYPES.find((x) => x.id === sel.value) || TYPES[0];
        const o = { ...cur, combo: false, ...t.spec, title: ttl.value.trim(), legendPos: leg.value === "none" ? null : leg.value || undefined };
        o.dataLabels = dV.checked || dP.checked || dC.checked ? { val: dV.checked, pct: dP.checked, cat: dC.checked } : undefined;
        o.axisTitles = axC.value.trim() || axV.value.trim() ? { cat: axC.value.trim(), val: axV.value.trim() } : undefined;
        return fromTable(rows, o);
      };
      const upd = () => render(preview, build(), { width: 360, height: 240 });
      const btn = (label, fn, cls) => { const b = E("button", "fx-btn" + (cls ? " " + cls : ""), label); b.type = "button"; b.onclick = fn; return b; };
      const tools = E("div", "fx-dlg-tools");
      tools.append(btn("+ 항목", () => { rows.push(rows[0].map((_, j) => (j ? "0" : `항목 ${rows.length}`))); draw(); upd(); }),
        btn("+ 계열", () => { rows.forEach((r, i) => r.push(i ? "0" : `계열${r.length}`)); draw(); upd(); }),
        btn("- 항목", () => { if (rows.length > 2) { rows.pop(); draw(); upd(); } }),
        btn("- 계열", () => { if (rows[0].length > 2) { rows.forEach((r) => r.pop()); draw(); upd(); } }));
      const lab = (t, el) => { const d = E("label", "fx-dlg-row"); d.append(E("span", null, t), el); return d; };
      if (!dataOnly) left.append(lab("종류", sel), lab("제목", ttl), lab("범례", leg), lab("레이블", dlBox), lab("축", axC), lab("", axV));
      left.append(tools, E("div", "fx-dlg-scroll"));
      left.lastChild.append(tbl);
      right.append(preview);
      body.append(left, right);
      const close = (v) => { back.remove(); document.removeEventListener("keydown", key, true); done(v); };
      const key = (e) => { if (e.key === "Escape") { e.stopPropagation(); close(null); } };
      foot.append(btn("취소", () => close(null)), btn("확인", () => close(build()), "fx-primary"));
      dlg.append(head, body, foot); back.append(dlg); document.body.append(back);
      sel.onchange = upd; ttl.oninput = upd; leg.onchange = upd; axC.oninput = upd; axV.oninput = upd; for (const c of [dV, dP, dC]) c.onchange = upd;
      document.addEventListener("keydown", key, true);
      draw(); upd();
    });
  }

  window.FxChart = { parse, render, toXml, toPng, editDialog, fromTable, toTable, TYPES, PALETTE, SAMPLE, CONTENT_TYPE: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", REL_TYPE: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart", URI: "http://schemas.openxmlformats.org/drawingml/2006/chart" };
})();
