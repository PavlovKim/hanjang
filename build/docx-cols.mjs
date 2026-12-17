// 다단·단 나눔·번호 형식 (build-docx.mjs 의 패치가 부르는 전역 함수들)
//  · 쪽 나누기(paginator)를 다시 짠다: 단마다 폭·위치(w:col 로 폭이 다른 단 포함), 구역(쪽 안의 다단 영역)마다 단 위치·구분선(w:sep) 기록,
//    연속 구역 나누기 앞 다단 구역은 단 높이를 맞춘다(단 균형: 단 높이를 바꿔 가며 시험 배치 → 들어맞는 가장 낮은 높이).
//  · 배치 흐름(layoutDocument 의 블록 순회)도 다시 짠다: 구역마다 단 균형 여부를 정하고 구역 나누기를 처리한다.
//  · 단 나눔(w:br w:type="column"): 줄 바꿈 노드(hardBreak)에 fxBreak="column" 을 달아 읽고·저장하고, 배치에서 그 줄 뒤로 다음 단(단이 하나면 다음 쪽)으로.
//  · 번호 형식: 가나다·ㄱㄴㄷ·①·한글/한자 수 등 동아시아 형식과 Word 식 문자 반복(aa, bb …)
const T2PX = (v) => (v || 0) / 1440 * 96;

// ───── 단 모양 ─────
// 구역 속성(sectPr 모델) → 배치용 단 정보 {count, gap, equalWidth, separator, fxCols?:[{w,sp}]}(px)
globalThis.__fxColsOf = (sp, count, toPx = T2PX) => {
  const list = Array.isArray(sp && sp.columns) ? sp.columns : null;
  const n = Math.max(count || 1, sp && sp.equalWidth === false && list ? list.length : 0);
  if (n <= 1) return undefined;
  const c = { count: n, gap: toPx(sp.columnSpace ?? 720), equalWidth: sp.equalWidth ?? true, separator: sp.separator };
  if (sp.equalWidth === false && list && list.length >= n && list.some((x) => x && x.width > 0)) c.fxCols = list.slice(0, n).map((x) => ({ w: toPx((x && x.width) || 0), sp: toPx((x && x.space) ?? sp.columnSpace ?? 720) }));
  return c;
};
// 단마다 왼쪽 위치(본문 왼쪽 기준)·폭·사이 간격. 폭이 다른 단은 합이 본문 폭과 다르면 비율로 맞춘다
export function colGeom(cw, cols) {
  const n = Math.max(1, (cols && cols.count) | 0 || 1);
  if (n > 1 && cols.fxCols && cols.fxCols.length >= n) {
    let ws = cols.fxCols.slice(0, n).map((c) => Math.max(1, c.w)), gs = cols.fxCols.slice(0, n - 1).map((c) => Math.max(0, c.sp));
    const tot = ws.reduce((a, b) => a + b, 0) + gs.reduce((a, b) => a + b, 0);
    if (tot > 0 && Math.abs(tot - cw) > 1) { const k = cw / tot; ws = ws.map((x) => x * k); gs = gs.map((x) => x * k); }
    const xs = []; let x = 0;
    for (let i = 0; i < n; i++) { xs.push(x); x += ws[i] + (gs[i] || 0); }
    return { n, ws, xs, gs };
  }
  const gap = n > 1 ? (cols.gap || 0) : 0, w = (cw - (n - 1) * gap) / n;
  return { n, ws: Array(n).fill(w), xs: Array.from({ length: n }, (_, i) => i * (w + gap)), gs: Array(Math.max(0, n - 1)).fill(gap) };
}
// 미리 재기(measure)에 쓰는 폭: 폭이 다른 단이면 가장 좁은 단(넘치지 않게). 같은 폭이면 라이브러리 계산 그대로(null)
globalThis.__fxMeasColW = (cw, cols) => (cols && cols.fxCols && cols.count > 1 ? Math.floor(Math.min(...colGeom(cw, cols).ws)) : null);

// ───── 쪽 나누기 ─────
const TRIAL = { fxTrial: true };
globalThis.__fxPaginator = (e) => {
  let t = { ...e.pageSize }, n = { ...e.margins }, r = e.columns ?? { count: 1, gap: 0 }, warned = false, pendSize, pendMarg;
  const pages = [], states = [];
  const bottom = () => t.h - n.bottom, ch = () => bottom() - n.top, cw = () => t.w - n.left - n.right;
  if (ch() <= 0) throw new Error(`Paginator: page size and margins yield no content area (pageSize=${Math.round(t.w)}x${Math.round(t.h)})`);
  let G = colGeom(cw(), r), S = n.top, trial = false;
  const X = (i) => n.left + (G.xs[i] ?? G.xs[G.n - 1] ?? 0);
  // 쪽 안의 다단 영역 기록(구분선 그리기·단 균형용)
  const openRegion = (st) => {
    st.fxReg = null;
    if (r.count > 1) { const reg = { top: S, bottom: S, cols: { ...r }, xs: G.xs.slice(), ws: G.ws.slice(), gs: G.gs.slice() }; (st.page.fxCols || (st.page.fxCols = [])).push(reg); st.fxReg = reg; }
  };
  function newPage() {
    if (trial) throw TRIAL;
    if (pendSize || pendMarg) { if (pendSize) t = pendSize; if (pendMarg) n = pendMarg; pendSize = pendMarg = undefined; G = colGeom(cw(), r); }
    const num = pages.length + 1, top = n.top, fr = e.footnoteReservedHeights?.get(num) ?? 0;
    const page = { number: num, fragments: [], margins: { ...n }, size: { ...t }, footnoteReservedHeight: fr > 0 ? fr : undefined, columns: r.count > 1 ? { ...r } : undefined };
    const st = { page, cursorY: top, columnIndex: 0, topMargin: top, contentBottom: bottom() - fr, trailingSpacing: 0, fxMax: top };
    pages.push(page); states.push(st); S = top; openRegion(st);
    e.onNewPage && e.onNewPage(st);
    return st;
  }
  const cur = () => (states.length ? states[states.length - 1] : newPage());
  const avail = (st) => st.contentBottom - st.cursorY;
  const fits = (h, st) => avail(st || cur()) >= h;
  function nextCol(st) {
    if (st.columnIndex < r.count - 1) { st.columnIndex += 1; st.cursorY = S; st.trailingSpacing = 0; return st; }
    return newPage();
  }
  function ensure(h) {
    let st = cur(); const v = Number.isFinite(h) && h > 0 ? h : 0;
    while (!fits(v, st)) {
      const m = st.contentBottom - st.topMargin;
      if (v > m) {
        if (trial) throw TRIAL;
        if (!warned) { warned = true; console.warn(`Paginator: fragment height ${v.toFixed(0)}px exceeds page content height ${m.toFixed(0)}px; placing with overflow.`); }
        if (st.cursorY !== st.topMargin) st = nextCol(st);
        return st;
      }
      st = nextCol(st);
    }
    return st;
  }
  function add(frag, h, before = 0, after = 0) {
    const sp = Math.max(before, cur().trailingSpacing), st = ensure(sp + h), y = st.cursorY + sp, x = X(st.columnIndex);
    frag.x = x; frag.y = y;
    // 폭이 다른 단: 문단 조각 폭을 놓인 단 폭으로
    if (r.count > 1 && frag.kind === "paragraph" && r.fxCols) frag.width = G.ws[st.columnIndex] ?? frag.width;
    st.page.fragments.push(frag); st.cursorY = y + h; st.trailingSpacing = after;
    if (st.cursorY > st.fxMax) st.fxMax = st.cursorY;
    if (st.fxReg && st.cursorY > st.fxReg.bottom) st.fxReg.bottom = st.cursorY;
    return { state: st, x, y };
  }
  function forcePage() {
    if (states.length) { const st = states[states.length - 1]; if (st.page.fragments.length === 0 && st.cursorY === st.topMargin) return st; }
    return newPage();
  }
  // 구역의 단 수가 바뀜: 앞 다단 영역은 가장 긴 단 아래에서 끝나고, 새 영역은 거기서 시작한다
  function setCols(c) {
    const st = cur();
    if (st.fxReg && st.fxReg.bottom <= st.fxReg.top && st.page.fxCols) { const i = st.page.fxCols.indexOf(st.fxReg); if (i >= 0) st.page.fxCols.splice(i, 1); }
    r = c; G = colGeom(cw(), r);
    st.page.columns = r.count > 1 ? { ...r } : undefined;
    S = Math.max(st.cursorY, st.fxMax ?? st.cursorY); st.cursorY = S; st.columnIndex = 0;
    openRegion(st);
  }
  function setLayout(size, marg, now = true) {
    if (!now) { pendSize = size ? { ...size } : pendSize; pendMarg = marg ? { ...marg } : pendMarg; return; }
    if (size) t = { ...size }; if (marg) n = { ...marg };
    if (ch() <= 0) throw new Error("Paginator: section page size and margins yield no content area");
    G = colGeom(cw(), r); pendSize = pendMarg = undefined;
  }
  const snap = () => {
    const st = cur();
    return { np: pages.length, ns: states.length, st: { cursorY: st.cursorY, columnIndex: st.columnIndex, contentBottom: st.contentBottom, trailingSpacing: st.trailingSpacing, fxMax: st.fxMax },
      nf: st.page.fragments.length, S, reg: st.fxReg, rb: st.fxReg && st.fxReg.bottom, nr: (st.page.fxCols || []).length };
  };
  const restore = (s) => {
    pages.length = s.np; states.length = s.ns;
    const st = states[states.length - 1]; Object.assign(st, s.st); st.page.fragments.length = s.nf; S = s.S;
    st.fxReg = s.reg; if (s.reg) s.reg.bottom = s.rb; if (st.page.fxCols) st.page.fxCols.length = s.nr;
  };
  return {
    pages, states,
    get columnWidth() { return G.ws[states.length ? states[states.length - 1].columnIndex : 0] ?? G.ws[0]; },
    get columns() { return { ...r }; },
    getCurrentState: cur, getAvailableHeight: () => avail(cur()), getContentWidth: cw, fits: (h) => fits(h), ensureFits: ensure, addFragment: add,
    forcePageBreak: forcePage, forceColumnBreak: () => nextCol(cur()), getColumnX: X, updateColumns: setCols, updatePageLayout: setLayout,
    fxSnap: snap, fxRestore: restore, fxSetTrial: (v) => { trial = !!v; }, get fxTop() { return S; },
  };
};

// ───── 배치 흐름 ─────
// c: {e: 블록, t: 잰 값, M: 쪽 나누기, g: 구역 설정들, d: 구역 나누기 블록 위치들, S: 구역 시작 종류들, P: 첫 구역, fn: 라이브러리 배치 함수들}
globalThis.__fxRunLayout = (c) => {
  const { e, t, M, g, d, S: types, P, fn } = c;
  const B = fn.pe(e), T = fn.he(B);
  const one = (w) => {
    const C = e[w], R = t[w];
    fn.be(C) && M.forcePageBreak();
    const f = B.get(w);
    if (f && !T.has(w)) {
      const L = fn.de(f, e, t), W = M.getCurrentState(), H = M.getAvailableHeight(), h = W.contentBottom - W.topMargin;
      // 다음 문단과 함께: 다단이면 다음 단으로(Word), 아니면 다음 쪽으로
      L <= h && L > H && W.page.fragments.length > 0 && (M.columns.count > 1 && W.columnIndex < M.columns.count - 1 ? M.forceColumnBreak() : M.forcePageBreak());
    }
    switch (C.kind) {
      case "paragraph": fn.Ut(C, R, M, M.columnWidth); break;
      case "table": C.floating ? fn.$t(C, R, M, M.getContentWidth()) : fn.Kt(C, R, M); break;
      case "image": fn.jt(C, R, M); break;
      case "textBox": fn.qt(C, R, M); break;
      case "pageBreak": M.forcePageBreak(); break;
      case "columnBreak": M.forceColumnBreak(); break;
      default: fn.c$1(C, "runLayoutPipeline");
    }
  };
  const run = (a, b) => { for (let w = a; w < b; w++) one(w); };
  // 단 균형: 이 쪽 안에서 끝나는 다단 영역이면, 단 높이를 줄여 가며 시험 배치해 다 들어가는 가장 낮은 높이로 배치한다
  const balanced = (a, b) => {
    if (a >= b || !M.fxSnap) return run(a, b);
    const st0 = M.getCurrentState(), cols = M.columns.count, s0 = M.fxSnap(), top = M.fxTop, real = st0.contentBottom;
    const tryH = (H) => {
      M.fxRestore(s0); st0.contentBottom = H == null ? real : Math.min(real, top + H); M.fxSetTrial(true);
      try { run(a, b); return true; } catch (x) { if (x !== TRIAL) { M.fxSetTrial(false); throw x; } return false; } finally { M.fxSetTrial(false); }
    };
    if (cols <= 1 || !tryH(null)) { M.fxRestore(s0); st0.contentBottom = real; return run(a, b); }
    const used = (st0.fxReg ? st0.fxReg.bottom : st0.fxMax) - top;
    let lo = Math.max(0, Math.floor(used / cols) - 1), hi = Math.ceil(used);
    if (lo > 0 && tryH(lo)) hi = lo, lo = 0;
    for (let k = 0; k < 14 && hi - lo > 1; k++) { const mid = Math.floor((lo + hi) / 2); if (tryH(mid)) hi = mid; else lo = mid; }
    M.fxRestore(s0); st0.contentBottom = Math.min(real, top + hi + 0.01);
    try { run(a, b); } finally { const st = M.getCurrentState(); if (st === st0) st0.contentBottom = real; }
  };
  let w = 0;
  for (let k = 0; ; k++) {
    const end = d[k] !== undefined ? d[k] : e.length, conf = k === 0 ? P : g[k] ?? P, ncol = (conf.columns && conf.columns.count) || 1;
    // Word: 연속 구역 나누기 바로 앞 다단 구역은 단 높이를 맞춘다. 마지막 구역은 라이브러리처럼 그 구역이 연속으로 시작할 때
    const bal = ncol > 1 && (d[k] !== undefined ? types[k + 1] === "continuous" : k > 0 && types[k] === "continuous");
    bal ? balanced(w, end) : run(w, end);
    if (end >= e.length) break;
    const L = types[k + 1] ?? types[k], W = g[k + 1] ?? P;
    fn.Jt(e[end], M, W, L);
    w = end + 1;
  }
};

// 단 나눔: 이 줄이 단 나눔으로 끝나는가(줄 끝 런이 fxCol 줄 바꿈)
globalThis.__fxColBrkLine = (blk, line) => { const r = blk.runs && blk.runs[line.toRun]; return !!(r && r.kind === "lineBreak" && r.fxCol); };

// 구분선(w:sep): 쪽 안의 다단 영역마다 단 사이 가운데에 영역 높이만큼. 처리했으면 true
globalThis.__fxColSep = (page, box, doc) => {
  if (!page.fxCols) return false;
  for (const reg of page.fxCols) {
    if (!reg.cols || !reg.cols.separator || reg.xs.length < 2 || reg.bottom - reg.top < 1) continue;
    for (let k = 0; k < reg.xs.length - 1; k++) {
      const x = reg.xs[k] + reg.ws[k] + (reg.gs[k] || 0) / 2, el = doc.createElement("div");
      el.className = "fx-colsep";
      el.style.cssText = `position:absolute;left:${x}px;top:${reg.top - page.margins.top}px;height:${reg.bottom - reg.top}px;width:0.5px;background-color:#000;pointer-events:none`;
      box.appendChild(el);
    }
  }
  return true;
};
globalThis.__fxColPrint = (page) => (page.fxCols ? "fc:" + page.fxCols.map((r) => `${r.top},${r.bottom},${r.cols && r.cols.separator ? 1 : 0},${r.xs.join("/")}`).join(";") : "");

// ───── 번호 형식 ─────
const cyc = (s) => (n) => s[(n - 1) % s.length];
const rep = (s) => (n) => s[(n - 1) % s.length].repeat(Math.floor((n - 1) / s.length) + 1);   // Word 식: a…z, aa…zz, aaa…
const digits = (zero) => (n) => String(n).replace(/\d/g, (d) => String.fromCodePoint(zero + +d));
const posDigits = (ds) => (n) => String(n).replace(/\d/g, (d) => ds[+d]);
// 한자·한글 수 읽기(만 단위까지): units = [십, 백, 천], big = 만, one = 일 생략 여부
function counting(n, ds, [ten, hundred, thousand, tenThousand], omitOne = true) {
  if (n <= 0) return ds[0];
  const four = (v) => {
    let s = "";
    for (const [u, p] of [[thousand, 1000], [hundred, 100], [ten, 10]]) { const q = Math.floor(v / p) % 10; if (q) s += (q === 1 && omitOne ? "" : ds[q]) + u; }
    const o = v % 10; if (o) s += ds[o];
    return s;
  };
  if (n < 10000 || !tenThousand) return four(n % (tenThousand ? 10000 : 1e9));
  const hi = Math.floor(n / 10000), lo = n % 10000;
  return (hi === 1 && omitOne ? "" : four(hi)) + tenThousand + four(lo);
}
const HAN = ["〇", "一", "二", "三", "四", "五", "六", "七", "八", "九"], HANGUL_D = ["영", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"];
const KO_NATIVE_1 = ["", "하나", "둘", "셋", "넷", "다섯", "여섯", "일곱", "여덟", "아홉"], KO_NATIVE_10 = ["", "열", "스물", "서른", "마흔", "쉰", "예순", "일흔", "여든", "아흔"];
const enclosed = (ranges, fb) => (n) => { for (const [a, b, cp] of ranges) if (n >= a && n <= b) return String.fromCodePoint(cp + n - a); return fb(n); };
const EN1 = ["zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten", "eleven", "twelve", "thirteen", "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"];
const EN10 = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"];
const enCard = (n) => {
  if (n < 20) return EN1[n];
  if (n < 100) return EN10[Math.floor(n / 10)] + (n % 10 ? "-" + EN1[n % 10] : "");
  if (n < 1000) return EN1[Math.floor(n / 100)] + " hundred" + (n % 100 ? " " + enCard(n % 100) : "");
  return enCard(Math.floor(n / 1000)) + " thousand" + (n % 1000 ? " " + enCard(n % 1000) : "");
};
const ORD_IRR = { one: "first", two: "second", three: "third", five: "fifth", eight: "eighth", nine: "ninth", twelve: "twelfth" };
const enOrd = (n) => { const c = enCard(n), m = /([a-z]+)$/.exec(c), w = m[1]; const o = ORD_IRR[w] || (w.endsWith("y") ? w.slice(0, -1) + "ieth" : w + "th"); return c.slice(0, c.length - w.length) + o; };
const cap = (s) => s.charAt(0).toUpperCase() + s.slice(1);
const AIUEO = "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン";
const IROHA = "イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセス";
const half = (s) => s.replace(/[ァ-ン]/g, (ch) => { const i = "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲンヰヱ".indexOf(ch); return i < 0 ? ch : "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｲｴ"[i]; });
const FMT = {
  ganada: cyc("가나다라마바사아자차카타파하"),
  chosung: cyc("ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ"),
  koreanDigital: posDigits(HANGUL_D),
  koreanCounting: (n) => counting(n, HANGUL_D, ["십", "백", "천", "만"]),
  koreanLegal: (n) => (n < 100 ? KO_NATIVE_10[Math.floor(n / 10)] + KO_NATIVE_1[n % 10] : counting(n, HANGUL_D, ["십", "백", "천", "만"])),
  koreanDigital2: (n) => counting(n, HAN, ["十", "百", "千", "万"]),
  ideographDigital: posDigits(HAN),
  taiwaneseDigital: posDigits(HAN),
  japaneseDigitalTenThousand: posDigits(HAN),
  chineseCounting: (n) => counting(n, HAN, ["十", "百", "千", "万"]),
  chineseCountingThousand: (n) => counting(n, HAN, ["十", "百", "千", "万"]),
  taiwaneseCounting: (n) => counting(n, HAN, ["十", "百", "千", "萬"]),
  taiwaneseCountingThousand: (n) => counting(n, HAN, ["十", "百", "千", "萬"]),
  japaneseCounting: (n) => counting(n, HAN, ["十", "百", "千", "万"]),
  ideographLegalTraditional: (n) => counting(n, ["零", "壹", "貳", "參", "肆", "伍", "陸", "柒", "捌", "玖"], ["拾", "佰", "仟", "萬"], false),
  chineseLegalSimplified: (n) => counting(n, ["零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖"], ["拾", "佰", "仟", "万"], false),
  japaneseLegal: (n) => counting(n, ["〇", "壱", "弐", "参", "四", "伍", "六", "七", "八", "九"], ["拾", "百", "阡", "萬"], false),
  ideographTraditional: cyc("甲乙丙丁戊己庚辛壬癸"),
  ideographZodiac: cyc("子丑寅卯辰巳午未申酉戌亥"),
  ideographZodiacTraditional: cyc(["甲子", "乙丑", "丙寅", "丁卯", "戊辰", "己巳", "庚午", "辛未", "壬申", "癸酉"]),
  decimalEnclosedCircle: enclosed([[1, 20, 0x2460], [21, 35, 0x3251], [36, 50, 0x32b1]], String),
  decimalEnclosedCircleChinese: enclosed([[1, 20, 0x2460], [21, 35, 0x3251], [36, 50, 0x32b1]], String),
  ideographEnclosedCircle: enclosed([[1, 10, 0x3280]], String),
  decimalEnclosedFullstop: enclosed([[1, 20, 0x2488]], (n) => n + "."),
  decimalEnclosedParen: enclosed([[1, 20, 0x2474]], (n) => `(${n})`),
  decimalFullWidth: digits(0xff10), decimalFullWidth2: digits(0xff10), decimalHalfWidth: String,
  aiueoFullWidth: cyc(AIUEO), aiueo: (n) => half(cyc(AIUEO)(n)), irohaFullWidth: cyc(IROHA), iroha: (n) => half(cyc(IROHA)(n)),
  upperLetter: (n) => rep("ABCDEFGHIJKLMNOPQRSTUVWXYZ")(n), lowerLetter: (n) => rep("abcdefghijklmnopqrstuvwxyz")(n),
  russianLower: rep("абвгдежзиклмнопрстуфхцчшщэюя"), russianUpper: rep("АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЭЮЯ"),
  hex: (n) => n.toString(16).toUpperCase(),
  ordinal: (n) => n + (n % 100 >= 11 && n % 100 <= 13 ? "th" : ["th", "st", "nd", "rd"][n % 10] || "th"),
  cardinalText: (n) => cap(enCard(n)), ordinalText: (n) => cap(enOrd(n)),
  chicago: (n) => ["*", "†", "‡", "§"][(n - 1) % 4].repeat(Math.floor((n - 1) / 4) + 1),
  numberInDash: (n) => `- ${n} -`,
  thaiNumbers: digits(0x0e50), hindiNumbers: digits(0x0966), arabicAlpha: cyc("أبتثجحخدذرزسشصضطظعغفقكلمنهوي"),
  thaiLetters: cyc("กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ"), hindiConsonants: cyc("कखगघङचछजझञटठडढणतथदधनपफबभमयरलवशषसह"), hindiVowels: cyc("अआइईउऊऋएऐओऔ"),
  vietnameseCounting: (n) => (n <= 10 ? ["", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín", "mười"][n] : String(n)),
};
// 번호 하나를 형식대로. 모르는 형식은 null(라이브러리 처리: 숫자·로마 숫자 등)
globalThis.__fxNumFmt = (n, fmt) => { const f = FMT[fmt]; if (!f || !(n > 0)) return null; try { return f(n); } catch { return null; } };
export const numFmt = (n, fmt) => globalThis.__fxNumFmt(n, fmt);
