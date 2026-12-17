// FraxGen 공용 도형 — 모든 편집기(docx·pptx·엑셀)가 같은 도형 모양·메뉴·색 견본·선 종류를 쓴다
// FxShape.path(prst, w, h, adj) → SVG 경로, adj 는 { adj, adj1, adj2… } (OOXML 1/100000 단위, 없으면 기본값)
(function () {
  if (window.FxShape) return;
  const P = (pts) => "M" + pts.map((p) => p[0].toFixed(2) + " " + p[1].toFixed(2)).join("L") + "Z";
  const PRST = {
    rect: (w, h) => `M0 0H${w}V${h}H0Z`,
    roundRect: (w, h, a) => { const r = Math.min(w, h) * a(0, 16667); return `M${r} 0H${w - r}A${r} ${r} 0 0 1 ${w} ${r}V${h - r}A${r} ${r} 0 0 1 ${w - r} ${h}H${r}A${r} ${r} 0 0 1 0 ${h - r}V${r}A${r} ${r} 0 0 1 ${r} 0Z`; },
    ellipse: (w, h) => `M0 ${h / 2}A${w / 2} ${h / 2} 0 1 1 ${w} ${h / 2}A${w / 2} ${h / 2} 0 1 1 0 ${h / 2}Z`,
    triangle: (w, h, a) => P([[w * a(0, 50000), 0], [w, h], [0, h]]),
    rtTriangle: (w, h) => P([[0, h], [0, 0], [w, h]]),
    diamond: (w, h) => P([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]),
    parallelogram: (w, h, a) => { const x = Math.min(w, h) * a(0, 25000); return P([[0, h], [x, 0], [w, 0], [w - x, h]]); },
    trapezoid: (w, h, a) => { const x = Math.min(w, h) * a(0, 25000); return P([[0, h], [x, 0], [w - x, 0], [w, h]]); },
    pentagon: (w, h) => P([[w / 2, 0], [w, h * 0.382], [w * 0.809, h], [w * 0.191, h], [0, h * 0.382]]),
    hexagon: (w, h, a) => { const x = Math.min(w, h) * a(0, 25000); return P([[0, h / 2], [x, 0], [w - x, 0], [w, h / 2], [w - x, h], [x, h]]); },
    octagon: (w, h, a) => { const x = Math.min(w, h) * a(0, 29289); return P([[x, 0], [w - x, 0], [w, x], [w, h - x], [w - x, h], [x, h], [0, h - x], [0, x]]); },
    star5: (w, h, a) => star(w, h, 5, a(0, 19098) / 0.5 * 1.0),
    star4: (w, h, a) => star(w, h, 4, a(0, 12500) / 0.5),
    star6: (w, h, a) => star(w, h, 6, a(0, 28868) / 0.5),
    rightArrow: (w, h, a) => { const t = h * a(0, 50000) / 2, x = w - Math.min(w, h) * a(1, 50000); return P([[0, h / 2 - t], [x, h / 2 - t], [x, 0], [w, h / 2], [x, h], [x, h / 2 + t], [0, h / 2 + t]]); },
    leftArrow: (w, h, a) => { const t = h * a(0, 50000) / 2, x = Math.min(w, h) * a(1, 50000); return P([[w, h / 2 - t], [x, h / 2 - t], [x, 0], [0, h / 2], [x, h], [x, h / 2 + t], [w, h / 2 + t]]); },
    upArrow: (w, h, a) => { const t = w * a(0, 50000) / 2, y = Math.min(w, h) * a(1, 50000); return P([[w / 2 - t, h], [w / 2 - t, y], [0, y], [w / 2, 0], [w, y], [w / 2 + t, y], [w / 2 + t, h]]); },
    downArrow: (w, h, a) => { const t = w * a(0, 50000) / 2, y = h - Math.min(w, h) * a(1, 50000); return P([[w / 2 - t, 0], [w / 2 - t, y], [0, y], [w / 2, h], [w, y], [w / 2 + t, y], [w / 2 + t, 0]]); },
    leftRightArrow: (w, h, a) => { const t = h * a(0, 50000) / 2, x = Math.min(w, h) * a(1, 50000); return P([[0, h / 2], [x, 0], [x, h / 2 - t], [w - x, h / 2 - t], [w - x, 0], [w, h / 2], [w - x, h], [w - x, h / 2 + t], [x, h / 2 + t], [x, h]]); },
    upDownArrow: (w, h, a) => { const t = w * a(0, 50000) / 2, y = Math.min(w, h) * a(1, 50000); return P([[w / 2, 0], [w, y], [w / 2 + t, y], [w / 2 + t, h - y], [w, h - y], [w / 2, h], [0, h - y], [w / 2 - t, h - y], [w / 2 - t, y], [0, y]]); },
    chevron: (w, h, a) => { const x = Math.min(w, h) * a(0, 50000); return P([[0, 0], [w - x, 0], [w, h / 2], [w - x, h], [0, h], [x, h / 2]]); },
    homePlate: (w, h, a) => { const x = Math.min(w, h) * a(0, 50000); return P([[0, 0], [w - x, 0], [w, h / 2], [w - x, h], [0, h]]); },
    plus: (w, h, a) => { const x = Math.min(w, h) * a(0, 25000); return P([[x, 0], [w - x, 0], [w - x, x], [w, x], [w, h - x], [w - x, h - x], [w - x, h], [x, h], [x, h - x], [0, h - x], [0, x], [x, x]]); },
    snip1Rect: (w, h, a) => { const x = Math.min(w, h) * a(0, 16667); return P([[0, 0], [w - x, 0], [w, x], [w, h], [0, h]]); },
    frame: (w, h, a) => { const x = Math.min(w, h) * a(0, 12500); return `M0 0H${w}V${h}H0Z M${x} ${x}V${h - x}H${w - x}V${x}Z`; },
    donut: (w, h, a) => { const d = Math.min(w, h) * a(0, 25000); return PRST.ellipse(w, h) + `M${d} ${h / 2}A${w / 2 - d} ${h / 2 - d} 0 1 0 ${w - d} ${h / 2}A${w / 2 - d} ${h / 2 - d} 0 1 0 ${d} ${h / 2}Z`; },
    heart: (w, h) => `M${w / 2} ${h / 4}C${w * 0.5} ${-h * 0.1} ${-w * 0.1} ${0} ${w * 0.05} ${h * 0.45}C${w * 0.15} ${h * 0.7} ${w * 0.4} ${h * 0.85} ${w / 2} ${h}C${w * 0.6} ${h * 0.85} ${w * 0.85} ${h * 0.7} ${w * 0.95} ${h * 0.45}C${w * 1.1} 0 ${w * 0.5} ${-h * 0.1} ${w / 2} ${h / 4}Z`,
    can: (w, h, a) => { const y = Math.min(w, h) * a(0, 25000) / 2; return `M0 ${y}A${w / 2} ${y} 0 0 1 ${w} ${y}V${h - y}A${w / 2} ${y} 0 0 1 0 ${h - y}Z M0 ${y}A${w / 2} ${y} 0 0 0 ${w} ${y}`; },
    flowChartTerminator: (w, h) => { const r = Math.min(w, h) / 2; return `M${r} 0H${w - r}A${r} ${r} 0 0 1 ${w - r} ${h}H${r}A${r} ${r} 0 0 1 ${r} 0Z`; },
    line: (w, h) => `M0 0L${w} ${h}`,
    bentConnector3: (w, h) => `M0 0H${w / 2}V${h}H${w}`,
    curvedConnector3: (w, h) => `M0 0C${w / 2} 0 ${w / 2} ${h} ${w} ${h}`,
  };
  PRST.straightConnector1 = PRST.line; PRST.bentConnector2 = (w, h) => `M0 0H${w}V${h}`;
  PRST.flowChartProcess = PRST.rect; PRST.flowChartDecision = PRST.diamond; PRST.flowChartAlternateProcess = PRST.roundRect;
  PRST.flowChartConnector = PRST.ellipse; PRST.round2SameRect = PRST.roundRect; PRST.round1Rect = PRST.roundRect; PRST.cloud = PRST.ellipse;
  PRST.wedgeRectCallout = PRST.rect; PRST.wedgeRoundRectCallout = PRST.roundRect; PRST.wedgeEllipseCallout = PRST.ellipse; PRST.flowChartInputOutput = PRST.parallelogram;
  const LINES = new Set(["line", "straightConnector1", "bentConnector2", "bentConnector3", "curvedConnector3", "arc"]);
  function star(w, h, n, ratio) {
    const pts = [], rx = w / 2, ry = h / 2, ir = Math.max(0.05, Math.min(1, ratio));
    for (let i = 0; i < n * 2; i++) { const ang = -Math.PI / 2 + i * Math.PI / n, r = i % 2 ? ir : 1; pts.push([rx + rx * r * Math.cos(ang), ry + ry * r * Math.sin(ang) * (n === 5 ? 1.05 : 1) + (n === 5 ? h * 0.025 : 0)]); }
    return P(pts);
  }
  // 더 많은 별·순서도·말풍선(꼬리 있음)
  for (const n of [7, 8, 10, 12, 16, 24, 32]) PRST["star" + n] = (w, h, a) => star(w, h, n, a(0, n <= 8 ? 37500 : 42533) / 0.5);
  PRST.flowChartExtract = (w, h) => P([[w / 2, 0], [w, h], [0, h]]);
  PRST.flowChartMerge = (w, h) => P([[0, 0], [w, 0], [w / 2, h]]);
  PRST.arrowLine = PRST.line; LINES.add("arrowLine");
  PRST.mathPlus = PRST.plus; PRST.flowChartMagneticDisk = PRST.can; PRST.flowChartPredefinedProcess = PRST.rect;
  const callout = (base) => (w, h, a) => {
    const tx = w / 2 + w * a(0, -20833), ty = h / 2 + h * a(1, 62500);
    if (ty <= h && ty >= 0 && tx >= 0 && tx <= w) return base(w, h, a);
    // 꼬리가 아래로 나가면 밑변에, 위로 나가면 윗변에, 옆이면 옆변에 붙인다
    if (ty > h) { const c = Math.min(Math.max(tx, w * 0.2), w * 0.8), d = w * 0.08; return base(w, h, a) + P([[c - d, h - 0.5], [tx, ty], [c + d, h - 0.5]]); }
    if (ty < 0) { const c = Math.min(Math.max(tx, w * 0.2), w * 0.8), d = w * 0.08; return base(w, h, a) + P([[c - d, 0.5], [tx, ty], [c + d, 0.5]]); }
    const c = Math.min(Math.max(ty, h * 0.2), h * 0.8), d = h * 0.1, x = tx < 0 ? 0.5 : w - 0.5; return base(w, h, a) + P([[x, c - d], [tx, ty], [x, c + d]]);
  };
  PRST.wedgeRectCallout = callout(PRST.rect); PRST.wedgeRoundRectCallout = callout(PRST.roundRect); PRST.wedgeEllipseCallout = callout(PRST.ellipse);

  // 경로 하나 — adj 는 객체({adj1:…}) 또는 이미 만든 a(i, 기본값) 함수
  function path(prst, w, h, adj) {
    const fn = PRST[prst] || PRST.rect, av = adj || {};
    const a = typeof adj === "function" ? adj : (i, d) => { const k = i === 0 ? (av.adj != null ? "adj" : "adj1") : "adj" + (i + 1); return (av[k] != null ? av[k] : d) / 100000; };
    return fn(Math.max(w, 0), Math.max(h, 0), a);
  }
  const isLine = (prst) => LINES.has(prst) || /Connector/.test(prst || "") || prst === "arrowLine";

  // 넣기 메뉴 — 모든 편집기가 같은 차례·같은 이름
  const MENU = [["rect", "사각형"], ["roundRect", "둥근 사각형"], ["ellipse", "타원"], ["triangle", "삼각형"], ["rtTriangle", "직각 삼각형"], ["diamond", "마름모"],
    ["parallelogram", "평행 사변형"], ["trapezoid", "사다리꼴"], ["pentagon", "오각형"], ["hexagon", "육각형"], ["octagon", "팔각형"], ["star5", "별"],
    ["rightArrow", "오른쪽 화살표"], ["leftArrow", "왼쪽 화살표"], ["upArrow", "위쪽 화살표"], ["downArrow", "아래쪽 화살표"], ["chevron", "갈매기형"], ["homePlate", "오각형 화살표"],
    ["heart", "하트"], ["wedgeRectCallout", "말풍선"], ["line", "선"], ["arrowLine", "화살표 선"]];
  const NAME = Object.fromEntries(MENU);
  // 메뉴 아이콘(SVG 문자열)
  function icon(prst, size = 20) {
    const w = size, h = Math.round(size * 0.7), ln = isLine(prst);
    const d = prst === "arrowLine" || prst === "line" ? `M1 ${h - 1}L${w - 1} 1` : path(prst, w - 2, h - 2);
    const mk = prst === "arrowLine" ? `<path d="M${w - 1} 1l-5 1 3 3z" fill="#3c4a63"/>` : "";
    return `<svg class="fxs-ico" width="${w}" height="${h}" viewBox="-1 -1 ${w} ${h}" style="overflow:visible"><path d="${d}" fill="${ln ? "none" : "#c9d7ee"}" stroke="#3c4a63" stroke-width="1.2"/>${mk}</svg>`;
  }

  // 색 견본(10열 × 6줄, 엑셀·한컴과 같은 배치) · 선 굵기 · 선 종류
  const COLORS = ["#000000", "#434343", "#666666", "#999999", "#B7B7B7", "#CCCCCC", "#D9D9D9", "#EFEFEF", "#F3F3F3", "#FFFFFF",
    "#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0", "#0070C0", "#002060", "#7030A0",
    "#F4CCCC", "#FCE5CD", "#FFF2CC", "#D9EAD3", "#D0E0E3", "#C9DAF8", "#CFE2F3", "#D9D2E9", "#EAD1DC", "#E6B8AF",
    "#E06666", "#F6B26B", "#FFD966", "#93C47D", "#76A5AF", "#6D9EEB", "#6FA8DC", "#8E7CC3", "#C27BA0", "#DD7E6B",
    "#4472C4", "#ED7D31", "#A5A5A5", "#5B9BD5", "#70AD47", "#264478", "#9E480E", "#636363", "#997300", "#43682B",
    "#1F4E78", "#2E75B6", "#217346", "#548235", "#BF8F00", "#C55A11", "#833C0B", "#305496", "#980000", "#674EA7"];
  const WIDTHS = [0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];       // pt
  const DASHES = [["solid", "실선"], ["sysDot", "점선"], ["dash", "파선"], ["lgDash", "긴 파선"], ["dashDot", "파선-점선"]];   // OOXML prstDash 값
  const DASH = { solid: null, dot: [1, 2], sysDot: [1, 1], dotted: [1, 1], dash: [4, 3], dashed: [4, 3], sysDash: [3, 1], lgDash: [8, 3], dashDot: [4, 3, 1, 3], sysDashDot: [3, 1, 1, 1], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDotDot: [3, 1, 1, 1, 1, 1] };
  const dashArray = (dash, lw) => (DASH[dash] ? DASH[dash].map((v) => +(v * Math.max(1, lw)).toFixed(2)).join(" ") : "");

  // DOM 도우미 — 공통 디자인(.fx-swatches · .fx-item · .fx-hr)으로 만든다
  const E = (t, c, x) => { const e = document.createElement(t); if (c) e.className = c; if (x != null) e.textContent = x; return e; };
  const keep = (e) => { e.onmousedown = (ev) => ev.preventDefault(); return e; };
  // 색 고르기 판: onPick("#RRGGBB" | null)
  //   opts.none = "채우기 없음" 같은 글(주면 맨 위에), opts.more = 「다른 색…」(기본 켬), opts.lead = 맨 앞에 더할 색 줄(테마 색 등), opts.cur = 지금 색
  function swatches(onPick, { none = null, more = true, lead = null, cur = null } = {}) {
    const box = E("div", "fx-colorpick");
    if (none) { const n = keep(E("div", "fx-item", none)); n.onclick = () => onPick(null); box.append(n); }
    const sw = E("div", "fx-swatches");
    for (const c of [...(lead || []), ...COLORS]) { const h = (c[0] === "#" ? c : "#" + c).toUpperCase(); const s = keep(E("span")); s.style.background = h; s.title = h; s.dataset.c = h; if (cur && cur.toUpperCase() === h) s.className = "on"; s.onclick = () => onPick(h); sw.append(s); }
    box.append(sw);
    if (more) {
      box.append(E("div", "fx-hr"));
      const m = keep(E("div", "fx-item", "다른 색…")), i = E("input"); i.type = "color"; i.style.cssText = "position:absolute;opacity:0;width:0;height:0"; if (cur) i.value = cur.length === 7 ? cur.toLowerCase() : "#000000";
      m.append(i); m.onclick = (e) => { if (e.target !== i) i.click(); }; i.onchange = () => onPick(i.value.toUpperCase()); box.append(m);
    }
    return box;
  }
  // 선 굵기 목록: onPick(pt)
  function widthList(onPick, cur) {
    const box = E("div", "fx-lines");
    for (const pt of WIDTHS) { const b = keep(E("button", "fx-line" + (cur != null && Math.abs(cur - pt) < 0.05 ? " on" : ""))); b.type = "button"; b.append(E("span", null, pt + "pt"), Object.assign(E("i"), { style: `border-top-width:${Math.max(1, pt * 4 / 3)}px` })); b.onclick = () => onPick(pt); box.append(b); }
    return box;
  }
  // 선 종류 목록: onPick(OOXML 값)
  function dashList(onPick, cur) {
    const box = E("div", "fx-lines");
    for (const [v, n] of DASHES) { const b = keep(E("button", "fx-line" + ((cur || "solid") === v ? " on" : ""))); b.type = "button"; const i = E("i"); i.style.borderTop = `2px ${v === "solid" ? "solid" : /Dot$|^sysDot/.test(v) ? "dotted" : "dashed"} currentColor`; b.append(E("span", null, n), i); b.onclick = () => onPick(v); box.append(b); }
    return box;
  }
  // 도형 고르기 격자: onPick(prst)
  function grid(onPick, list = MENU) {
    const box = E("div", "fx-shapegrid");
    for (const [p, n] of list) { const b = keep(E("button", "fx-shapebtn")); b.type = "button"; b.title = n; b.dataset.prst = p; b.innerHTML = icon(p); b.onclick = () => onPick(p); box.append(b); }
    return box;
  }

  window.FxShape = { PRST, LINES, path, isLine, star, MENU, NAME, icon, COLORS, WIDTHS, DASHES, DASH, dashArray, swatches, widthList, dashList, grid };
})();
