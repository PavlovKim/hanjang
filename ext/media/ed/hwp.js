// hwp · hwpx 편집기 — rhwp(WASM, MIT)로 쪽을 SVG 로 그리고, 그 위 덧층에서 캐럿·선택·개체 조작을 한다.
// window.FxEd.hwp = async ({ bytes, ext }) => ({ getBytes })
(function () {
  const HU = 75;   // 1px(96dpi) = 75 HWPUNIT
  const FONTS = ["함초롬바탕", "함초롬돋움", "맑은 고딕", "나눔고딕", "나눔명조", "바탕", "돋움", "굴림", "궁서"];
  const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 60, 72];
  const SPACINGS = [100, 130, 150, 160, 180, 200, 250, 300];

  // rhwp 는 한 번만 읽는다(파일을 바꿔 열어도 같은 것)
  async function loadRhwp(media) {
    if (window.__fxRhwp) return window.__fxRhwp;
    return (window.__fxRhwp = (async () => {
      let c = null, last = "";
      globalThis.measureTextWidth = (font, text) => { if (!c) c = document.createElement("canvas").getContext("2d"); if (font !== last) { c.font = font; last = font; } return c.measureText(text).width; };
      const m = await import(media + "/lib/rhwp/rhwp.js");
      await m.default({ module_or_path: media + "/lib/rhwp/rhwp_bg.wasm" });
      return m;
    })());
  }
  function loadCss(media) {
    if (document.getElementById("fx-hwp-css")) return;
    const l = document.createElement("link"); l.id = "fx-hwp-css"; l.rel = "stylesheet"; l.href = media + "/ed/hwp.css"; document.head.append(l);
  }

  window.FxEd = window.FxEd || {};
  window.FxEd.hwp = async (ctx) => {
    const Fx = window.Fx, { el, view, bar, showBanner, L } = Fx;
    // 보기 전용(「한장 뷰어」): 문서를 바꾸는 모든 입구를 막는다. false 이면 예전과 똑같이 동작한다.
    const VO = !!ctx.viewOnly;
    const VO_MSG = "보기 전용 문서라 고칠 수 없습니다";
    // 보기 전용이면 상태 줄 앞에 늘 "보기 전용" 을 붙인다
    const status = VO ? (t) => Fx.status(t ? "보기 전용 · " + t : "보기 전용") : Fx.status;
    const dirty = () => Fx.dirty();
    loadCss(Fx.media);
    const rhwp = await loadRhwp(Fx.media);
    let doc = new rhwp.HwpDocument(ctx.bytes);
    const ext = ctx.ext;
    const J = (s) => { try { return typeof s === "string" ? JSON.parse(s) : s; } catch { return null; } };
    const NONE = 0xFFFFFFFF;
    const offs = [];   // 정리할 이벤트
    const on = (t, ev, fn, o) => { t.addEventListener(ev, fn, o); offs.push(() => t.removeEventListener(ev, fn, o)); };

    // ---- 쪽 그리기 ----
    // 큰 문서: 쪽 상자는 모두 만들되(크기만 잡아 둠) SVG 는 화면에 보이는 쪽부터 그리고, 나머지는 쉴 때 조금씩 그린다.
    const pages = [];
    let fullTimer = 0, idleTimer = 0;
    // 쪽마다 SVG 를 이어 붙이면 clipPath 등의 id 가 쪽끼리 겹친다 → id 에 쪽 번호를 붙인다
    // rhwp SVG 는 글자마다 <text> 에 280자쯤 되는 글꼴 목록을 단다(한 쪽 1MB 넘음) → 쪽마다 class 하나로 묶어
    // 문자열·해석·글꼴 찾기 비용을 줄인다(200쪽 문서 굴리기 한 걸음 약 40% 빨라짐).
    const slimSvg = (svg, i) => {
      const fams = new Map();
      // 좌표의 소수 16자리를 2자리로(화면 1/100px 이면 충분) — 문자열이 40% 가까이 준다
      svg = svg.replace(/(\d\.\d\d)\d{3,}/g, "$1");
      const out = svg.replace(/ font-family="([^"]*)"/g, (m, f) => { let k = fams.get(f); if (k == null) { k = fams.size; fams.set(f, k); } return ` class="hf${i}-${k}"`; });
      if (!fams.size) return svg;
      const css = [...fams].map(([f, k]) => `.hf${i}-${k}{font-family:${f.replace(/&apos;/g, "'").replace(/&quot;/g, '"').replace(/&amp;/g, "&").replace(/[<>{}]/g, "")}}`).join("");
      return out.replace(/(<svg\b[^>]*>)/, `$1<style>${css}</style>`);
    };
    const uniqIds = (svg, i) => svg
      .replace(/\bid="([^"]+)"/g, (m, id) => `id="p${i}-${id}"`)
      .replace(/url\(#([^)]+)\)/g, (m, id) => `url(#p${i}-${id})`)
      .replace(/(xlink:href|href)="#([^"]+)"/g, (m, a, id) => `${a}="#p${i}-${id}"`);
    const ctrlCache = [], tblCache = [];
    const natOf = (i) => { try { const g = J(doc.getPageInfo(i)); if (g && g.width) return { w: Math.round(g.width * 100) / 100, h: Math.round(g.height * 100) / 100 }; } catch {} return { w: 794, h: 1123 }; };
    const drawPage = (i) => {
      const p = pages[i]; if (!p) return;
      // 쪽 수가 줄었는데 아직 layout() 전인 예약 그리기(타이머·고른 개체의 옛 쪽)가 없는 쪽을 부르지 않게
      if (i >= doc.pageCount()) { layout(); return; }
      p.svgBox.innerHTML = slimSvg(uniqIds(doc.renderPageSvg(i), i), i);
      p.stale = false;
      ctrlCache[i] = null; tblCache[i] = null;
      const svg = p.svgBox.firstElementChild;
      if (svg) { const w = +svg.getAttribute("width"), h = +svg.getAttribute("height"); p.nat = { w, h }; p.box.style.aspectRatio = `${w} / ${h}`; applyZoom(p); svg.style.width = "100%"; svg.style.height = "auto"; }
    };
    const ensure = (i) => { const p = pages[i]; if (p && p.stale) drawPage(i); return p; };
    // 확대: "width"(폭 맞춤, 원래 크기 넘지 않음) · "page"(쪽 맞춤) · 숫자(배율) · 여러 쪽 보기(multi: 한 줄에 여러 쪽)
    let zoom = "width", multi = 0;
    const applyZoom = (p) => {
      const n = p.nat; if (!n || !n.w) return;
      if (multi) { const z = Math.min((view.clientWidth - 30 - multi * 16) / multi / n.w, 1.5); p.box.style.maxWidth = "none"; p.box.style.width = Math.max(80, Math.floor(n.w * z)) + "px"; return; }
      if (zoom === "width") { p.box.style.maxWidth = n.w + "px"; p.box.style.width = ""; }
      else {
        const z = zoom === "page" ? Math.min((innerHeight - 120) / n.h, (view.clientWidth - 30) / n.w) : zoom;
        p.box.style.maxWidth = "none"; p.box.style.width = Math.round(n.w * z) + "px";
      }
    };
    const setZoom = (z) => {
      if (typeof z === "string" && /^multi/.test(z)) { multi = +z.slice(5) || 2; view.classList.add("hwpmulti"); }
      else { multi = 0; view.classList.remove("hwpmulti"); zoom = typeof z === "number" ? Math.max(0.25, Math.min(4, z)) : z; }
      pages.forEach(applyZoom);
      if (multi) zSel.value = "multi" + multi;
      else if (typeof zoom === "number") { const v = String(Math.round(zoom * 100) / 100); if (![...zSel.options].some((o) => o.value === v)) { const o = el("option", null, Math.round(zoom * 100) + "%"); o.value = v; zSel.append(o); } zSel.value = v; } else zSel.value = zoom;
      drawVisible(); if (pos) showCaret(false); if (selObj) showObj();
      status(multi ? `여러 쪽 보기 (한 줄에 ${multi}쪽)` : typeof zoom === "number" ? `확대 ${Math.round(zoom * 100)}%` : zoom === "page" ? "쪽 맞춤" : "폭 맞춤");
    };
    on(view, "wheel", (e) => {
      if (!e.ctrlKey) return;
      e.preventDefault();
      const cur = typeof zoom === "number" && !multi ? zoom : (pages[0] ? scaleOf(0) : 1);
      setZoom(cur * (e.deltaY < 0 ? 1.1 : 1 / 1.1));
    }, { passive: false });
    // 보이는 쪽(위아래 한 화면 여유)
    const visibleRange = (top = -innerHeight, bot = innerHeight * 2) => {
      const out = [];
      // 쪽 상자는 차례로 쌓이므로 이분 탐색으로 첫 쪽을 찾는다(200쪽에서 상자 200개를 다 재지 않게)
      let lo = 0, hi = pages.length - 1;
      while (lo < hi) { const m = (lo + hi) >> 1; if (pages[m].box.getBoundingClientRect().bottom < top) lo = m + 1; else hi = m; }
      for (let i = Math.max(0, lo - (multi || 1)); i < pages.length; i++) { const r = pages[i].box.getBoundingClientRect(); if (r.bottom >= top && r.top <= bot) out.push(i); else if (out.length && r.top > bot) break; }
      return out;
    };
    // 화면에 보이는 쪽은 바로, 위아래 한 화면 여유는 조금 뒤에 그린다. 쪽이 많으면 멀리 떨어진 쪽 그림은 비워 DOM 을 가볍게.
    let marginTimer = 0;
    const drawn = new Set();
    const drawVisible = () => {
      let any = false;
      const now = visibleRange(0, innerHeight);
      for (const i of now) if (pages[i].stale) { drawPage(i); drawn.add(i); any = true; }
      clearTimeout(marginTimer);
      marginTimer = setTimeout(() => {
        let more = false;
        for (const i of visibleRange()) if (pages[i] && pages[i].stale) { drawPage(i); drawn.add(i); more = true; }
        if (pages.length > 40 && now.length) {
          const c = now[0];
          for (const i of [...drawn]) if (Math.abs(i - c) > 8 && pages[i] && !(pos && (rectOf(pos) || {}).pageIndex === i)) { pages[i].svgBox.textContent = ""; pages[i].stale = true; drawn.delete(i); }
        }
        if (more && pos) showCaret(false);
      }, 60);
      if (any && selObj) showObj();
      return any;
    };
    // 쉴 때 그리기: 캐럿 쪽에서 가까운 차례로, 한 번에 12ms 안팎
    const idleFill = () => {
      clearTimeout(idleTimer);
      idleTimer = setTimeout(() => {
        const t0 = performance.now(), c = (rectOf(pos) || {}).pageIndex || 0;
        const order = pages.map((p, i) => i).filter((i) => pages[i].stale).sort((a, b) => Math.abs(a - c) - Math.abs(b - c));
        for (const i of order) { drawPage(i); if (performance.now() - t0 > 12) break; }
        if (pages.some((p) => p.stale)) idleFill();
      }, 30);
    };
    let scrollTick = 0;
    on(window, "scroll", () => { if (scrollTick) return; scrollTick = requestAnimationFrame(() => { scrollTick = 0; if (drawVisible() && pos) showCaret(false); if (spHook) spHook(true, 250); }); }, { passive: true });
    const layout = () => {
      const n = doc.pageCount();
      while (pages.length > n) pages.pop().box.remove();
      while (pages.length < n) {
        const i = pages.length, box = el("div", "page hwppage fx-paper"), svgBox = el("div"), layer = el("div", "hwplayer");
        box.append(svgBox, layer); box.dataset.i = i; view.append(box);
        const p = { box, svgBox, layer, stale: true, nat: natOf(i) };
        box.style.aspectRatio = `${p.nat.w} / ${p.nat.h}`; applyZoom(p);
        pages.push(p);
      }
      ctrlCache.length = n;
      return n;
    };
    let spHook = null, blockKeyAt = 0;   // 맞춤법 다시 검사(아래 맞춤법 부분이 채움)
    const renderAll = () => {
      clearTimeout(fullTimer); const n = layout(); if (spHook) spHook(true);
      for (let i = 0; i < n; i++) { pages[i].stale = true; ctrlCache[i] = tblCache[i] = null; const nn = natOf(i); pages[i].nat = nn; pages[i].box.style.aspectRatio = `${nn.w} / ${nn.h}`; applyZoom(pages[i]); }
      drawVisible(); if (n <= 3) for (let i = 0; i < n; i++) ensure(i);
      if (n <= 40) idleFill(); status(`${n}쪽`);
    };
    const renderAfterEdit = () => {
      if (spHook) spHook(false);
      const before = pages.length, n = layout();
      if (n !== before) { renderAll(); return; }
      const cur = rectOf(pos); const pi = Math.min(n - 1, Math.max(0, cur ? cur.pageIndex : (selObj ? selObj.page : 0)));
      drawPage(pi); if (pi + 1 < n) drawPage(pi + 1); if (pi > 0) drawPage(pi - 1);
      for (let i = 0; i < n; i++) if (Math.abs(i - pi) > 1) { ctrlCache[i] = tblCache[i] = null; pages[i].stale = true; }
      clearTimeout(fullTimer); fullTimer = setTimeout(() => { for (const p of pages) p.stale = true; drawVisible(); if (pages.length <= 40) idleFill(); if (selObj) showObj(); }, 500);
    };
    const scaleOf = (i) => { const p = pages[i]; if (!p || !p.nat || !p.nat.w) return 1; return p.box.getBoundingClientRect().width / p.nat.w || 1; };
    // 쪽의 개체(도형·그림) 배치 — 표는 칸 편집으로 다룬다
    const ctrlsOf = (i) => {
      if (!ctrlCache[i]) { let c = []; try { c = (J(doc.getPageControlLayout(i)) || {}).controls || []; } catch {} ctrlCache[i] = c.filter((x) => x.type === "shape" || x.type === "image" || x.type === "line").map((x) => (x.type === "line" ? { ...x, type: "shape" } : x)); }
      return ctrlCache[i];
    };

    // ---- 위치 (본문: sec·para·off / 표 칸·글상자: sec·ppi·path·off) ----
    let pos = null, anchor = null, prefX = -1;
    const fromHit = (h) => !h ? null : h.cellPath && h.cellPath.length
      ? { sec: h.sectionIndex, ppi: h.parentParaIndex, path: h.cellPath.map((c) => ({ ...c })), off: h.charOffset }
      : { sec: h.sectionIndex, para: h.paragraphIndex, off: h.charOffset };
    const isCell = (p) => !!(p && p.path);
    const P = (p) => JSON.stringify(p.path);
    const cpara = (p) => p.path[p.path.length - 1].cellParaIndex;
    const withPara = (p, i, off) => isCell(p) ? { ...p, path: p.path.map((c, k) => k === p.path.length - 1 ? { ...c, cellParaIndex: i } : c), off } : { ...p, para: i, off };
    const paraIdx = (p) => isCell(p) ? cpara(p) : p.para;
    const sameList = (a, b) => a && b && a.sec === b.sec && isCell(a) === isCell(b) && (!isCell(a) || (a.ppi === b.ppi && JSON.stringify(a.path.map((c) => [c.controlIndex, c.cellIndex])) === JSON.stringify(b.path.map((c) => [c.controlIndex, c.cellIndex]))));
    const cmp = (a, b) => paraIdx(a) - paraIdx(b) || a.off - b.off;
    const rectOf = (p) => { if (!p) return null; try { return J(isCell(p) ? doc.getCursorRectByPath(p.sec, p.ppi, P(p), p.off) : doc.getCursorRect(p.sec, p.para, p.off)); } catch { return null; } };
    const lenOf = (p) => isCell(p) ? doc.getCellParagraphLengthByPath(p.sec, p.ppi, P(p)) : doc.getParagraphLength(p.sec, p.para);
    const countOf = (p) => isCell(p) ? doc.getCellParagraphCountByPath(p.sec, p.ppi, P(p)) : doc.getParagraphCount(p.sec);
    const charProps = (p, off) => { try { return J(isCell(p) ? doc.getCellCharPropertiesAtByPath(p.sec, p.ppi, P(p), off) : doc.getCharPropertiesAt(p.sec, p.para, off)); } catch { return null; } };
    const paraProps = (p) => { try { return J(isCell(p) ? doc.getCellParaPropertiesAtByPath(p.sec, p.ppi, P(p)) : doc.getParaPropertiesAt(p.sec, p.para)); } catch { return null; } };

    // ---- 캐럿 · 선택 표시 ----
    const caret = el("div", "hwpcaret"), ime = el("textarea", "hwpime"), comp = el("span", "hwpcomp");
    ime.setAttribute("autocomplete", "off"); ime.spellcheck = false;
    if (VO) ime.readOnly = true;   // 보기 전용: 글자·한글 조합 입력 자체를 받지 않는다(복사 이벤트는 그대로)
    let selEls = [];
    const place = (node, r, extra = {}) => {
      const pg = ensure(r.pageIndex); if (!pg) return 1;
      const k = scaleOf(r.pageIndex);
      if (node.parentNode !== pg.layer) { const had = document.activeElement === node; pg.layer.append(node); if (had) node.focus({ preventScroll: true }); }
      Object.assign(node.style, { left: r.x * k + "px", top: r.y * k + "px", height: (r.height || 14) * k + "px" }, extra.width != null ? { width: extra.width * k + "px" } : {});
      return k;
    };
    const selRange = () => {
      if (!anchor || !pos || !sameList(anchor, pos) || cmp(anchor, pos) === 0) return null;
      return cmp(anchor, pos) < 0 ? [anchor, pos] : [pos, anchor];
    };
    const showCaret = (scroll) => {
      selEls.forEach((x) => x.remove()); selEls = [];
      const r = rectOf(pos); if (!r) return;
      const k = place(caret, r);
      place(ime, r); place(comp, r);
      caret.hidden = !!selObj;
      ime.style.fontSize = comp.style.fontSize = Math.max(10, (r.height || 14) * k * 0.8) + "px";
      const sr = selRange();
      if (sr) {
        const [a, b] = sr;
        let rects = [];
        try {
          rects = J(isCell(a)
            ? doc.getSelectionRectsInCellByPathEx(JSON.stringify({ sectionIdx: a.sec, parentParaIdx: a.ppi, path: P(a), startCellParaIdx: cpara(a), startCharOffset: a.off, endCellParaIdx: cpara(b), endCharOffset: b.off }))
            : doc.getSelectionRects(a.sec, a.para, a.off, b.para, b.off)) || [];
        } catch {}
        for (const q of rects) { const d = el("div", "hwpsel"); place(d, q, { width: q.width }); selEls.push(d); }
      }
      if (cellSel) for (const q of cellSel.boxes) { const d = el("div", "hwpsel hwpcellsel"); place(d, { pageIndex: q.pageIndex, x: q.x, y: q.y, height: q.h }, { width: q.w }); selEls.push(d); }
      if (scroll) caret.scrollIntoView({ block: "nearest" });
      syncTools();
    };
    const focusIme = () => { ime.focus({ preventScroll: true }); };

    // ---- 되돌리기 (문서 스냅샷) ----
    const undo = [], redo = []; let lastKind = "", lastAt = 0;
    const snap = (kind) => {
      const now = Date.now();
      if (kind === "type" && lastKind === "type" && now - lastAt < 1500) { lastAt = now; return; }
      undo.push({ id: doc.saveSnapshot(), pos: pos && { ...pos } });
      while (undo.length > 100) { const o = undo.shift(); try { doc.discardSnapshot(o.id); } catch {} }
      redo.forEach((o) => { try { doc.discardSnapshot(o.id); } catch {} }); redo.length = 0;
      lastKind = kind; lastAt = now;
    };
    // 문서를 통째로 바꾸는 편집(차트 개체 넣기 등 저장 파일 수준 고침)은 스냅샷 대신 저장 바이트로 되돌린다
    const curBytes = () => { flushLag(); return ext === "hwpx" ? doc.exportHwpx() : doc.exportHwp(); };
    const swapDoc = (bytes) => {
      const nd = new rhwp.HwpDocument(bytes), old = doc; doc = nd; try { old.free(); } catch {}
      // 옛 문서의 스냅샷은 더 못 쓴다 → 바이트 되돌리기만 남긴다
      for (const st of [undo, redo]) { const keep = st.filter((o) => o.bytes); st.length = 0; st.push(...keep); }
      ctrlCache.fill(null); tblCache.fill(null);
    };
    const snapBytes = (bytes) => { undo.push({ bytes: bytes || curBytes(), pos: pos && { ...pos } }); redo.length = 0; lastKind = ""; };
    const travel = (from, to) => {
      if (VO) return;
      const o = from.pop(); if (!o) return;
      if (o.bytes) { to.push({ bytes: curBytes(), pos: pos && { ...pos } }); swapDoc(o.bytes); }
      else { to.push({ id: doc.saveSnapshot(), pos: pos && { ...pos } }); doc.restoreSnapshot(o.id); try { doc.discardSnapshot(o.id); } catch {} }
      pos = o.pos; anchor = null; lastKind = ""; selObj = null; cellSel = null; hideObj(); renderAll(); fixPos(); showCaret(true); dirty();
    };
    // 구조가 바뀐 뒤 캐럿 자리가 사라졌으면 가까운 곳으로
    const fixPos = () => {
      if (pos && rectOf(pos)) return;
      if (pos && !isCell(pos)) { try { const n = doc.getParagraphCount(Math.min(pos.sec, doc.getSectionCount() - 1)); const sec = Math.min(pos.sec, doc.getSectionCount() - 1), para = Math.min(pos.para, n - 1); const q = { sec, para, off: Math.min(pos.off, doc.getParagraphLength(sec, para)) }; if (rectOf(q)) { pos = q; return; } } catch {} }
      if (pos && isCell(pos)) { const q = { sec: pos.sec, para: Math.min(pos.ppi, doc.getParagraphCount(pos.sec) - 1), off: 0 }; if (rectOf(q)) { pos = q; return; } }
      try { pos = fromHit(J(doc.hitTest(0, 0, 0))); } catch { pos = { sec: 0, para: 0, off: 0 }; }
    };

    // ---- 편집 동작 ----
    const changed = () => { anchor = null; renderAfterEdit(); showCaret(true); dirty(); };
    const delSel = () => {
      const sr = selRange(); if (!sr) return false;
      const [a, b] = sr;
      if (isCell(a)) {
        if (cpara(a) === cpara(b)) doc.deleteTextInCellByPath(a.sec, a.ppi, P(a), a.off, b.off - a.off);
        else {
          // 칸 안 여러 문단: 뒤 문단부터 지우고 합친다
          doc.deleteTextInCellByPath(b.sec, b.ppi, P(b), 0, b.off);
          for (let i = cpara(b) - 1; i > cpara(a); i--) { const q = withPara(a, i, 0); doc.deleteTextInCellByPath(q.sec, q.ppi, P(q), 0, lenOf(q)); doc.mergeParagraphInCellByPath(q.sec, q.ppi, P(withPara(a, i + 1, 0))); }
          doc.deleteTextInCellByPath(a.sec, a.ppi, P(a), a.off, lenOf(a) - a.off);
          doc.mergeParagraphInCellByPath(a.sec, a.ppi, P(withPara(a, cpara(a) + 1, 0)));
        }
      } else doc.deleteRange(a.sec, a.para, a.off, b.para, b.off);
      pos = { ...a }; anchor = null; return true;
    };
    const splitHere = () => {
      if (isCell(pos)) { const r = J(doc.splitParagraphInCellByPath(pos.sec, pos.ppi, P(pos), pos.off, undefined)); pos = withPara(pos, r.cellParaIndex, r.charOffset || 0); }
      else { const r = J(doc.splitParagraph(pos.sec, pos.para, pos.off, undefined)); pos = { ...pos, para: r.paraIdx, off: r.charOffset || 0 }; }
    };
    const insertPlain = (text) => {
      const lines = text.replace(/\r\n?/g, "\n").split("\n");
      lines.forEach((ln, i) => {
        if (i > 0) splitHere();
        if (ln) {
          const r = J(isCell(pos) ? doc.insertTextInCellByPath(pos.sec, pos.ppi, P(pos), pos.off, ln) : doc.insertText(pos.sec, pos.para, pos.off, ln));
          pos = { ...pos, off: r && r.charOffset != null ? r.charOffset : pos.off + ln.length };
        }
      });
    };
    // 고른 글자 없이 서식을 고르면 다음에 치는 글자에 입힌다
    let pend = null;
    const applyCharRange = (a, b, props) => {
      const s = JSON.stringify(props);
      for (let i = paraIdx(a); i <= paraIdx(b); i++) {
        const q = withPara(a, i, 0), st = i === paraIdx(a) ? a.off : 0, en = i === paraIdx(b) ? b.off : lenOf(q);
        if (en <= st) continue;
        isCell(a) ? doc.applyCharFormatInCellByPath(q.sec, q.ppi, P(q), st, en, s) : doc.applyCharFormat(q.sec, i, st, en, s);
      }
    };
    // ---- 큰 문서 입력 모아 넣기 ----
    // 엔진(FraxGen 패치 rhwp)은 고친 문단만 다시 서식하므로 200쪽에서도 글자 하나가 수십 ms 다.
    // 그래도 편집 한 번이 80ms 를 넘게 걸린 문서에서는 친 글자를 캐럿 자리에 먼저 보여 주고, 잠깐 멈추거나 다른 키·누르기·저장 때 한 번에 넣는다.
    let lag = "", lagTimer = 0, compText = "";
    let slowEdit = 0;
    const lagShow = () => {
      comp.textContent = lag + compText; comp.classList.toggle("hwplag", !!lag);
      caret.hidden = !!lag || !!selObj;
      if (lag || compText) { const r = rectOf(pos); if (r) { const k = place(comp, r); comp.style.fontSize = Math.max(10, (r.height || 14) * k * 0.8) + "px"; } }
    };
    const flushLag = () => {
      clearTimeout(lagTimer); if (!lag) return;
      const t = lag; lag = ""; comp.classList.remove("hwplag"); comp.textContent = compText;
      realType(t);
    };
    const typeText = (text) => {
      if (VO || !pos || !text) return;
      if (slowEdit > 80 && !selRange() && !selObj && !cellSel) {
        lag += text; lagShow(); clearTimeout(lagTimer); lagTimer = setTimeout(flushLag, 450);
        return;
      }
      flushLag(); realType(text);
    };
    const realType = (text) => {
      if (VO || !pos || !text) return;
      const t0 = performance.now();
      if (selObj) { selObj = null; hideObj(); }
      cellSel = null;
      snap("type"); delSel();
      const start = { ...pos };
      insertPlain(text);
      if (pend && sameList(start, pend.at) && cmp(start, pend.at) === 0 && paraIdx(start) === paraIdx(pos)) {
        try { applyCharRange(start, pos, pend.props); } catch (e) { L("서식 입히기 실패 " + e.message); }
        pend.at = { ...pos };
      } else pend = null;
      changed();
      // 엔진 편집 + 쪽 다시 그리기까지 잰다(글이 꽉 찬 쪽은 그리기가 더 걸려, 엔진만 재면 모아 넣기가 안 켜졌다)
      slowEdit = performance.now() - t0;
    };
    const backspace = () => {
      if (VO) return;
      snap("del"); if (delSel()) return changed();
      if (pos.off > 0) { isCell(pos) ? doc.deleteTextInCellByPath(pos.sec, pos.ppi, P(pos), pos.off - 1, 1) : doc.deleteText(pos.sec, pos.para, pos.off - 1, 1); pos = { ...pos, off: pos.off - 1 }; }
      else if (paraIdx(pos) > 0) {
        if (isCell(pos)) { const prevLen = lenOf(withPara(pos, cpara(pos) - 1, 0)); doc.mergeParagraphInCellByPath(pos.sec, pos.ppi, P(pos)); pos = withPara(pos, cpara(pos) - 1, prevLen); }
        else { const r = J(doc.mergeParagraph(pos.sec, pos.para)); pos = { ...pos, para: r.paraIdx, off: r.charOffset }; }
      } else return;
      changed();
    };
    const del = () => {
      if (VO) return;
      snap("del"); if (delSel()) return changed();
      if (pos.off < lenOf(pos)) isCell(pos) ? doc.deleteTextInCellByPath(pos.sec, pos.ppi, P(pos), pos.off, 1) : doc.deleteText(pos.sec, pos.para, pos.off, 1);
      else if (paraIdx(pos) + 1 < countOf(pos)) { const nx = withPara(pos, paraIdx(pos) + 1, 0); isCell(pos) ? doc.mergeParagraphInCellByPath(nx.sec, nx.ppi, P(nx)) : doc.mergeParagraph(nx.sec, nx.para); }
      else return;
      changed();
    };
    // 글자 서식: 고른 범위에 입히고, 고른 것이 없으면 다음 입력에
    const charFmt = (props) => {
      if (VO || !pos) return;
      const sr = selRange();
      if (!sr) { pend = { at: { ...pos }, props: { ...(pend && sameList(pend.at, pos) && cmp(pend.at, pos) === 0 ? pend.props : {}), ...props } }; status("다음에 치는 글자에 적용됩니다"); syncTools(); return; }
      snap("fmt");
      try { applyCharRange(sr[0], sr[1], props); } catch (e) { status("서식 실패: " + e.message); return; }
      const keep = anchor; renderAfterEdit(); anchor = keep; showCaret(false); dirty();
    };
    const toggle = (key) => {
      const sr = selRange();
      const pr = (sr ? charProps(sr[0], sr[0].off) : charProps(pos, Math.max(0, pos.off - 1))) || {};
      const cur = pend && pend.props[key] != null ? pend.props[key] : !!pr[key];
      charFmt({ [key]: !cur });
    };
    const sizeOf = () => { const sr = selRange(); const pr = (sr ? charProps(sr[0], sr[0].off) : charProps(pos, Math.max(0, pos.off - 1))) || {}; return (pend && pend.props.fontSize) || pr.fontSize || 1000; };
    // 문단 서식: 고른 범위(없으면 캐럿 문단)의 모든 문단
    const paraFmt = (propsOf) => {
      if (VO || !pos) return;
      const sr = selRange() || [pos, pos];
      snap("para");
      try {
        for (let i = paraIdx(sr[0]); i <= paraIdx(sr[1]); i++) {
          const q = withPara(sr[0], i, 0);
          const props = JSON.stringify(typeof propsOf === "function" ? propsOf(paraProps(q) || {}) : propsOf);
          isCell(q) ? doc.applyParaFormatInCellByPath(q.sec, q.ppi, P(q), props) : doc.applyParaFormat(q.sec, i, props);
        }
      } catch (e) { status("문단 서식 실패: " + e.message); return; }
      const keep = anchor; renderAfterEdit(); anchor = keep; showCaret(false); dirty();
    };
    const selText = () => {
      const sr = selRange(); if (!sr) return "";
      const [a, b] = sr; const out = [];
      for (let i = paraIdx(a); i <= paraIdx(b); i++) {
        const q = withPara(a, i, 0), s = i === paraIdx(a) ? a.off : 0, e = i === paraIdx(b) ? b.off : lenOf(q);
        try { out.push(isCell(a) ? doc.getTextInCellByPath(q.sec, q.ppi, P(q), s, e - s) : doc.getTextRange(a.sec, i, s, e - s)); } catch { out.push(""); }
      }
      return out.join("\n");
    };
    const pageBreak = () => {
      if (VO || !pos) return;
      if (isCell(pos)) { status("표 안에서는 쪽을 나눌 수 없습니다"); return; }
      snap("break"); delSel();
      try { const r = J(doc.insertPageBreak(pos.sec, pos.para, pos.off)); pos = { sec: pos.sec, para: r.paraIdx, off: r.charOffset || 0 }; }
      catch (e) { status("쪽 나누기 실패: " + e.message); return; }
      changed();
    };
    const selectAll = () => { if (!pos) return; const a = withPara(pos, 0, 0); const b = withPara(pos, countOf(pos) - 1, 0); anchor = a; pos = { ...b, off: lenOf(b) }; showCaret(false); };

    // ---- 커서 이동 ----
    const move = (dir, shift) => {
      pend = null;
      if (shift && !anchor) anchor = { ...pos };
      if (!shift) { const sr = selRange(); anchor = null; if (sr && (dir === "left" || dir === "right")) { pos = { ...(dir === "left" ? sr[0] : sr[1]) }; prefX = -1; return showCaret(true); } }
      if (dir === "left") { if (pos.off > 0) pos = { ...pos, off: pos.off - 1 }; else if (paraIdx(pos) > 0) { const q = withPara(pos, paraIdx(pos) - 1, 0); pos = { ...q, off: lenOf(q) }; } prefX = -1; }
      else if (dir === "right") { if (pos.off < lenOf(pos)) pos = { ...pos, off: pos.off + 1 }; else if (paraIdx(pos) + 1 < countOf(pos)) pos = withPara(pos, paraIdx(pos) + 1, 0); prefX = -1; }
      else if (dir === "home") { pos = { ...pos, off: 0 }; prefX = -1; }
      else if (dir === "end") { pos = { ...pos, off: lenOf(pos) }; prefX = -1; }
      else {
        const d = dir === "up" ? -1 : 1;
        const r = J(isCell(pos) ? doc.moveVerticalByPath(pos.sec, pos.ppi, P(pos), pos.off, d, prefX) : doc.moveVertical(pos.sec, pos.para, pos.off, d, prefX, NONE, NONE, NONE, NONE));
        if (r) { const np = r.cellPath && r.cellPath.length ? fromHit(r) : r.parentParaIndex != null && r.parentParaIndex !== NONE && r.controlIndex != null ? { sec: r.sectionIndex, ppi: r.parentParaIndex, path: [{ controlIndex: r.controlIndex, cellIndex: r.cellIndex, cellParaIndex: r.cellParaIndex }], off: r.charOffset } : fromHit(r); if (np) { if (shift && !sameList(anchor, np)) {} else pos = np; } prefX = r.preferredX ?? prefX; }
      }
      showCaret(true);
    };

    // ---- 개체(도형·그림) 고르기 · 옮기기 · 크기 ----
    let selObj = null;   // { sec, ppi, ci, type:'shape'|'image', page }
    const objBox = el("div", "hwpobj");
    const HANDLES = ["nw", "n", "ne", "e", "se", "s", "sw", "w"];
    for (const h of HANDLES) { const d = el("div", "hwphandle h-" + h); d.dataset.h = h; objBox.append(d); }
    const rotH = el("div", "hwprot"); rotH.dataset.h = "rot"; rotH.title = "끌어 돌리기 (Shift: 15° 씩)"; objBox.append(rotH, el("div", "hwprotline"));
    const objGet = (o) => J(o.type === "image" ? doc.getPictureProperties(o.sec, o.ppi, o.ci) : doc.getShapeProperties(o.sec, o.ppi, o.ci));
    const objSet = (o, props) => J(o.type === "image" ? doc.setPictureProperties(o.sec, o.ppi, o.ci, JSON.stringify(props)) : doc.setShapeProperties(o.sec, o.ppi, o.ci, JSON.stringify(props)));
    const objRect = (o) => {
      for (let i = 0; i < pages.length; i++) {
        const c = ctrlsOf(i).find((x) => (x.secIdx ?? 0) === o.sec && x.paraIdx === o.ppi && x.controlIdx === o.ci && (x.type === o.type));
        if (c) return { page: i, x: c.x, y: c.y, w: c.w, h: c.h };
      }
      return null;
    };
    const hideObj = () => { objBox.remove(); };
    const drawBox = (page, x, y, w, h) => {
      const pg = pages[page]; if (!pg) return;
      const k = scaleOf(page);
      if (objBox.parentNode !== pg.layer) pg.layer.append(objBox);
      Object.assign(objBox.style, { left: x * k + "px", top: y * k + "px", width: Math.max(1, w * k) + "px", height: Math.max(1, h * k) + "px" });
    };
    const showObj = () => {
      if (!selObj) return hideObj();
      const r = objRect(selObj); if (!r) { selObj = null; return hideObj(); }
      selObj.page = r.page; selObj.rect = r;
      let ang = 0; try { const p = objGet(selObj); ang = p.rotationAngle || 0; selObj.inline = !!p.treatAsChar; } catch {}
      selObj.angle = ang;
      drawBox(r.page, r.x, r.y, r.w, r.h); objBox.style.transform = ang ? `rotate(${ang}deg)` : "";
      caret.hidden = true; syncTools();
    };
    const pickObj = (o) => {
      selObj = o; anchor = null; pend = null;
      selEls.forEach((x) => x.remove()); selEls = [];
      showObj();
      let p = null; try { p = objGet(o); } catch {}
      if (!selObj) return;
      selObj.inline = !!(p && p.treatAsChar);
      status(`${o.type === "image" ? "그림" : (p && p.description || "도형").replace(/입니다\.?$/, "")} 고름 — 끌어 옮기기 · 모서리로 크기 · Delete 지우기`);
    };
    const dropObj = () => { if (!selObj) return; selObj = null; hideObj(); caret.hidden = false; syncTools(); };
    // 쪽 좌표 (x,y) 에 있는 개체 — 위에 있는 것(z 큰 것) 먼저
    const objAt = (page, x, y) => {
      const pad = 4;
      const hits = ctrlsOf(page).filter((c) => x >= c.x - pad && x <= c.x + c.w + pad && y >= c.y - pad && y <= c.y + c.h + pad);
      if (!hits.length) return null;
      hits.sort((a, b) => (b.zOrder || 0) - (a.zOrder || 0));
      const c = hits[0];
      return { sec: c.secIdx ?? 0, ppi: c.paraIdx, ci: c.controlIdx, type: c.type, page, inner: x > c.x + 6 && x < c.x + c.w - 6 && y > c.y + 6 && y < c.y + c.h - 6 };
    };
    const isTextBox = (o) => { try { return J(doc.getObjects()).some((x) => x.para === o.ppi && x.controlIndex === o.ci && x.kind === "shape" && x.listId != null); } catch { return false; } };
    // 글상자 안에서 (x,y) 에 가장 가까운 글자 자리
    const textBoxPos = (o, page, pt) => {
      const base = { sec: o.sec, ppi: o.ppi, path: [{ controlIndex: o.ci, cellIndex: 0, cellParaIndex: 0 }], off: 0 };
      let best = null, bd = Infinity;
      try {
        const n = countOf(base);
        for (let k = 0; k < n; k++) {
          const q = withPara(base, k, 0), len = Math.min(lenOf(q), 2000);
          for (let off = 0; off <= len; off++) {
            const r = rectOf({ ...q, off }); if (!r || r.pageIndex !== page) continue;
            const dy = pt.y < r.y ? r.y - pt.y : pt.y > r.y + r.height ? pt.y - r.y - r.height : 0;
            const d = dy * 1000 + Math.abs(r.x - pt.x);
            if (d < bd) { bd = d; best = { ...q, off }; }
          }
        }
      } catch {}
      return best;
    };
    const objEdit = (kind, fn) => {
      if (VO || !selObj) return;
      snap(kind);
      try { fn(selObj); } catch (e) { status("개체 바꾸기 실패: " + e.message); return; }
      ctrlCache.fill(null); renderAfterEdit(); showObj(); dirty();
    };
    const objDelete = () => {
      if (VO || !selObj) return;
      const o = selObj; snap("objdel");
      try { o.type === "image" ? doc.deletePictureControl(o.sec, o.ppi, o.ci) : doc.deleteShapeControl(o.sec, o.ppi, o.ci); }
      catch (e) { status("지우기 실패: " + e.message); return; }
      selObj = null; hideObj(); caret.hidden = false;
      if (pos && !isCell(pos) && pos.para === o.ppi) pos = { ...pos, off: Math.min(pos.off, lenOf(pos)) };
      ctrlCache.fill(null); renderAll(); showCaret(false); dirty(); status("개체를 지웠습니다");
    };
    const objMoveBy = (dxHu, dyHu) => {
      if (!selObj) return;
      if (selObj.inline) { status("글자처럼 놓인 개체는 끌어 옮길 수 없습니다"); return; }
      objEdit("objmove", (o) => { const p = objGet(o); objSet(o, { horzOffset: Math.round(p.horzOffset + dxHu), vertOffset: Math.round(p.vertOffset + dyHu) }); });
    };
    // 회전 · 반전 · 채우기 · 선
    const objRotate = (deg) => objEdit("objrot", (o) => { const p = objGet(o); objSet(o, { rotationAngle: (((p.rotationAngle || 0) + deg) % 360 + 360) % 360 }); });
    const objFlip = (key) => objEdit("objflip", (o) => { const p = objGet(o); objSet(o, { [key]: !p[key] }); });
    const bgr = (hex) => { const n = parseInt(hex.slice(1), 16); return ((n & 0xff) << 16) | (n & 0xff00) | ((n >> 16) & 0xff); };   // rhwp 색 = 0xBBGGRR
    const objFill = (hex) => {
      if (selObj && selObj.type !== "shape") { status("채우기 색은 도형만 됩니다"); return; }
      objEdit("objfill", (o) => objSet(o, hex ? { fillType: "solid", fillBgColor: bgr(hex), fillAlpha: 0 } : { fillType: "none", fillBgColor: -1 }));
    };
    const objLine = (props) => {
      if (selObj && selObj.type !== "shape" && props.lineType != null) { status("선 종류는 도형만 됩니다"); return; }
      objEdit("objline", (o) => objSet(o, props.borderColor != null ? { ...props, borderColor: bgr(props.borderColor) } : props));
    };
    // 그림 앞뒤: setControlZOrderAt 는 그림 z 만 바꾸고(같은 z 면 문서 순서가 이김) 배치를 바로 다시 짜지 않는다.
    // 같은 쪽 도형 z 를 한꺼번에 밀어(서로 순서는 유지) 그림이 정말 맨 앞·맨 뒤가 되게 한다.
    const picZ = (o, op) => {
      const r = J(doc.setControlZOrderAt(o.ppi, o.ci, op));
      try { doc.applyShapeZOrderPairs(o.sec, "[]"); } catch {}
      if (op !== "front" && op !== "back") return r;
      let L = [];
      try { L = J(doc.getPageControlLayout(o.page ?? 0)).controls || []; } catch {}
      const me = L.find((c) => c.type === "image" && c.paraIdx === o.ppi && c.controlIdx === o.ci);
      const sh = L.filter((c) => (c.type === "shape" || c.type === "line") && (c.secIdx ?? o.sec) === o.sec && typeof c.zOrder === "number");
      if (!me || !sh.length) return r;
      const zs = sh.map((c) => c.zOrder), lo = Math.min(...zs), hi = Math.max(...zs);
      let d = 0;
      if (op === "back" && lo <= me.zOrder) d = me.zOrder - lo + 1;
      if (op === "front" && hi >= me.zOrder) d = -(hi - me.zOrder + 1);
      if (d) {
        doc.applyShapeZOrderPairs(o.sec, JSON.stringify(sh.map((c) => ({ ppi: c.paraIdx, ci: c.controlIdx, z: c.zOrder + d }))));
        r.moved = true;
      }
      return r;
    };
    const objZ = (op) => {
      if (!selObj) return;
      // 도형은 changeShapeZOrder, 그림은 문단 안 개체 순서(setControlZOrderAt)
      objEdit("objz", (o) => {
        const r = J(o.type === "shape" ? doc.changeShapeZOrder(o.sec, o.ppi, o.ci, op) : picZ(o, op));
        if (!r || !r.ok) throw new Error("순서 못 바꿈");
        if (r.moved === false) status("이미 " + ({ front: "맨 앞", back: "맨 뒤", forward: "앞", backward: "뒤" }[op] || "") + "입니다");
      });
    };
    // 끌기 상태
    let drag = null;
    const pagePt = (e, i) => { ensure(i); const r = pages[i].box.getBoundingClientRect(), k = scaleOf(i); return { x: (e.clientX - r.left) / k, y: (e.clientY - r.top) / k }; };
    const dragMove = (e) => {
      if (!drag) return;
      const p = pagePt(e, drag.page), dx = p.x - drag.x0, dy = p.y - drag.y0;
      if (Math.abs(dx) + Math.abs(dy) > 2) drag.moved = true;
      if (drag.mode === "col") {
        const k = scaleOf(drag.page), x2 = Math.max(drag.cb.minX + 4, Math.min(drag.cb.maxX - 4, drag.cb.x + dx));
        if (guide.parentNode !== pages[drag.page].layer) pages[drag.page].layer.append(guide);
        Object.assign(guide.style, { left: x2 * k + "px", top: drag.cb.y * k + "px" }); drag.dx = x2 - drag.cb.x; drag.moved = Math.abs(drag.dx) > 1; return;
      }
      let { x, y, w, h } = drag.r;
      if (drag.mode === "rot") {
        const cx = x + w / 2, cy = y + h / 2;
        let a = Math.atan2(p.y - cy, p.x - cx) * 180 / Math.PI + 90;
        if (e.shiftKey) a = Math.round(a / 15) * 15;
        drag.angle = Math.round((a % 360 + 360) % 360);
        objBox.style.transform = `rotate(${drag.angle}deg)`; drag.nr = drag.r; return;
      }
      if (drag.mode === "move") { x += dx; y += dy; }
      else {
        const hd = drag.mode;
        if (hd.includes("e")) w = Math.max(4, w + dx);
        if (hd.includes("s")) h = Math.max(4, h + dy);
        if (hd.includes("w")) { const nw = Math.max(4, w - dx); x += w - nw; w = nw; }
        if (hd.includes("n")) { const nh = Math.max(4, h - dy); y += h - nh; h = nh; }
        if (e.shiftKey && drag.r.w && drag.r.h) { const ratio = drag.r.w / drag.r.h; if (w / h > ratio) w = h * ratio; else h = w / ratio; }
      }
      drag.nr = { x, y, w, h };
      drawBox(drag.page, x, y, w, h);
    };
    const dragEnd = () => {
      const d = drag; drag = null;
      if (d && d.mode === "col") { guide.remove(); if (d.moved) colResize(d.cb, d.dx); return; }
      if (!d || !d.moved || !d.nr || !selObj) return;
      const r = d.r, n = d.nr;
      if (d.mode === "rot") { if (d.angle != null) objEdit("objrot", (o) => objSet(o, { rotationAngle: d.angle })); return; }
      if (d.mode === "move") objMoveBy((n.x - r.x) * HU, (n.y - r.y) * HU);
      else objEdit("objsize", (o) => {
        const p = objGet(o);
        const props = { width: Math.round(n.w * HU), height: Math.round(n.h * HU) };
        if (!p.treatAsChar) { props.horzOffset = Math.round(p.horzOffset + (n.x - r.x) * HU); props.vertOffset = Math.round(p.vertOffset + (n.y - r.y) * HU); }
        objSet(o, props);
      });
    };

    // ---- 칸 블록 ----
    let cellSel = null;   // { sec, ppi, path, r1, c1, r2, c2, boxes }
    const sameTable = (a, b) => a && b && isCell(a) && isCell(b) && a.sec === b.sec && a.ppi === b.ppi && a.path.length === b.path.length
      && a.path.slice(0, -1).every((c, k) => c.controlIndex === b.path[k].controlIndex && c.cellIndex === b.path[k].cellIndex) && a.path[a.path.length - 1].controlIndex === b.path[b.path.length - 1].controlIndex;
    const setCellSel = (a, b) => {
      let bx = []; try { bx = J(doc.getTableCellBboxesByPath(a.sec, a.ppi, P(a))) || []; } catch {}
      let ca, cb2; try { ca = J(doc.getCellInfoByPath(a.sec, a.ppi, P(a))); cb2 = J(doc.getCellInfoByPath(b.sec, b.ppi, P(b))); } catch {}
      if (!ca || !cb2) return;
      let r1 = Math.min(ca.row, cb2.row), c1 = Math.min(ca.col, cb2.col), r2 = Math.max(ca.row + ca.rowSpan - 1, cb2.row + cb2.rowSpan - 1), c2 = Math.max(ca.col + ca.colSpan - 1, cb2.col + cb2.colSpan - 1);
      cellSel = { sec: a.sec, ppi: a.ppi, path: a.path.map((c) => ({ ...c })), r1, c1, r2, c2, boxes: bx.filter((c) => c.row <= r2 && c.row + c.rowSpan - 1 >= r1 && c.col <= c2 && c.col + c.colSpan - 1 >= c1) };
      pos = { ...b }; showCaret(false);
      status(`칸 블록 ${r2 - r1 + 1}줄 × ${c2 - c1 + 1}칸 — 오른쪽 단추: 칸 합치기·배경색·테두리`);
    };
    // 낱말(두 번 누름)·문단(세 번 누름) 고르기
    const paraText = (p) => { const q = withPara(p, paraIdx(p), 0), n = lenOf(q); try { return isCell(p) ? doc.getTextInCellByPath(q.sec, q.ppi, P(q), 0, n) : doc.getTextRange(p.sec, p.para, 0, n); } catch { return ""; } };
    const selectUnit = (p, whole) => {
      const t = paraText(p), W = /[\p{L}\p{N}_]/u;
      let a = 0, b = t.length;
      if (!whole) {
        a = b = Math.min(p.off, t.length);
        if (!W.test(t[a] || "") && a > 0 && W.test(t[a - 1])) a = b = a - 1;
        if (W.test(t[a] || "")) { while (a > 0 && W.test(t[a - 1])) a--; while (b < t.length && W.test(t[b])) b++; }
        else b = Math.min(t.length, a + 1);
      }
      anchor = { ...p, off: a }; pos = { ...p, off: b }; prefX = -1; showCaret(false);
    };
    // 표 칸 경계 찾기(쪽 좌표) — 본문 바로 아래 표만
    const guide = el("div", "hwpcolguide");
    const colBorderAt = (page, pt) => {
      if (!tblCache[page]) { try { tblCache[page] = ((J(doc.getPageControlLayout(page)) || {}).controls || []).filter((c) => c.type === "table" && c.cells); } catch { tblCache[page] = []; } }
      const ts = tblCache[page];
      for (const t of ts) {
        if (pt.y < t.y || pt.y > t.y + t.h || pt.x < t.x - 3 || pt.x > t.x + t.w + 3) continue;
        const edges = [...new Set(t.cells.map((c) => Math.round((c.x + c.w) * 10) / 10))].filter((x) => x > t.x + 2);
        const x = edges.find((x) => Math.abs(pt.x - x) <= 3); if (x == null) continue;
        const left = t.cells.filter((c) => Math.abs(c.x + c.w - x) < 0.6), right = t.cells.filter((c) => Math.abs(c.x - x) < 0.6);
        const minX = Math.max(...left.map((c) => c.x)), maxX = right.length ? Math.min(...right.map((c) => c.x + c.w)) : x + 400;
        return { sec: t.secIdx ?? 0, ppi: t.paraIdx, ci: t.controlIdx, x, y: t.y, h: t.h, left, right, minX, maxX };
      }
      return null;
    };
    const colResize = (cb, dxPx) => {
      const d = Math.round(dxPx * HU); if (VO || !d) return;
      snap("colwidth");
      try {
        const list = [...cb.left.map((c) => ({ cellIdx: c.cellIdx, widthDelta: d })), ...cb.right.map((c) => ({ cellIdx: c.cellIdx, widthDelta: -d }))];
        const r = J(doc.resizeTableCells(cb.sec, cb.ppi, cb.ci, JSON.stringify(list))); if (!r || !r.ok) throw new Error("못 바꿈");
      } catch (e) { status("칸 너비 바꾸기 실패: " + e.message); return; }
      renderAfterEdit(); if (pos) showCaret(false); dirty(); status("칸 너비를 바꿨습니다");
    };

    // ---- 마우스 ----
    let dragging = false;
    const hitAt = (e) => {
      const box = e.target.closest && e.target.closest(".hwppage"); if (!box) return null;
      const i = +box.dataset.i; if (!ensure(i)) return null;
      const r = pages[i].box.getBoundingClientRect(), k = scaleOf(i);
      try { return fromHit(J(doc.hitTest(i, (e.clientX - r.left) / k, (e.clientY - r.top) / k))); } catch { return null; }
    };
    on(view, "mousedown", (e) => {
      if (e.button === 2) return;
      closePop();
      const box = e.target.closest(".hwppage"); if (!box) return;
      const i = +box.dataset.i; if (!pages[i]) return;
      // 고른 개체의 손잡이
      const h = e.target.dataset && e.target.dataset.h;
      if (h && selObj && selObj.rect && !VO) { e.preventDefault(); drag = { mode: h, page: selObj.page, r: { ...selObj.rect }, ...pt0(pagePt(e, i)) }; focusIme(); return; }
      const pt = pagePt(e, i), o = objAt(i, pt.x, pt.y);
      if (o) {
        // 글상자 안쪽은 글자 편집
        let th = null;
        if (o.inner && o.type === "shape") { try { th = J(doc.hitTest(i, pt.x, pt.y)); } catch {} }
        let tp = th && th.isTextBox && th.controlIndex === o.ci && th.parentParaIndex === o.ppi ? fromHit(th) : null;
        // hitTest 가 밑의 표 칸을 돌려줄 때가 있다 → 글상자 안 자리를 직접 찾는다
        if (!tp && o.inner && o.type === "shape" && isTextBox(o)) tp = textBoxPos(o, i, pt);
        if (tp) {
          e.preventDefault(); dropObj(); pend = null;
          pos = tp; anchor = { ...tp }; prefX = -1; dragging = true; showCaret(false); focusIme(); return;
        }
        // 보기 전용: 개체를 고르거나 끌지 않고 아래 글자 자리로 캐럿만 옮긴다
        if (!VO) {
          e.preventDefault();
          const same = selObj && selObj.sec === o.sec && selObj.ppi === o.ppi && selObj.ci === o.ci && selObj.type === o.type;
          if (!same) pickObj(o);
          if (selObj && selObj.rect && !selObj.inline) drag = { mode: "move", page: selObj.page, r: { ...selObj.rect }, ...pt0(pt) };
          focusIme(); return;
        }
      }
      // 표 칸 경계 끌기(칸 너비)
      const cb = !VO && colBorderAt(i, pt);
      if (cb) { e.preventDefault(); dropObj(); drag = { mode: "col", page: i, cb, ...pt0(pt) }; guide.style.height = cb.h * scaleOf(i) + "px"; return; }
      const p = hitAt(e); if (!p) return;
      e.preventDefault();
      dropObj(); pend = null;
      if (e.detail >= 2 && !e.shiftKey) { cellSel = null; selectUnit(p, e.detail >= 3); dragging = false; focusIme(); return; }
      if (e.shiftKey && pos) { const a0 = cellSel ? anchor : anchor || pos; if (a0 && sameTable(a0, p) && !sameList(a0, p)) { anchor = a0; setCellSel(a0, p); focusIme(); return; } }
      cellSel = null;
      if (e.shiftKey && pos) { if (!anchor) anchor = { ...pos }; if (sameList(anchor, p)) pos = p; }
      else { pos = p; anchor = { ...p }; }
      prefX = -1; dragging = true; showCaret(false); focusIme();
    });
    const pt0 = (p) => ({ x0: p.x, y0: p.y });
    on(view, "mousemove", (e) => {
      if (drag) return;
      if (dragging) { const p = hitAt(e); if (!p) return; if (sameList(anchor, p)) { if (cellSel) cellSel = null; pos = p; showCaret(false); } else if (sameTable(anchor, p)) setCellSel(anchor, p); return; }
      // 개체 위에서는 끌기 모양
      const box = e.target.closest && e.target.closest(".hwppage"); if (!box || !pages[+box.dataset.i]) return;
      const i = +box.dataset.i, pt = pagePt(e, i), o = objAt(i, pt.x, pt.y);
      box.style.cursor = VO ? "" : o && !o.inner ? "move" : o && o.type === "image" ? "move" : !o && colBorderAt(i, pt) ? "col-resize" : "";
    });
    on(window, "mousemove", dragMove);
    on(window, "mouseup", () => {
      if (drag) { dragEnd(); return; }
      if (dragging && anchor && pos && cmp(anchor, pos) === 0 && sameList(anchor, pos)) anchor = null; dragging = false;
    });
    on(window, "resize", () => { if (pos) showCaret(false); if (selObj) showObj(); });

    // ---- 오른쪽 단추 메뉴 ----
    let pop = null;
    const closePop = () => { if (pop) { pop.remove(); pop = null; } };
    const openPop = (x, y, build) => {
      closePop();
      pop = el("div", "fx-menu hwpmenu"); build(pop); document.body.append(pop);
      const r = pop.getBoundingClientRect();
      pop.style.left = Math.max(4, Math.min(x, innerWidth - r.width - 4)) + "px";
      pop.style.top = Math.max(4, Math.min(y, innerHeight - r.height - 4)) + "px";
      return pop;
    };
    const item = (box, label, fn, disabled) => {
      const b = el("div", "fx-item" + (disabled ? " hwpoff" : ""));
      const parts = label.split(" (");   // "이름 (단축키)" → 오른쪽에 단축키
      b.append(el("span", null, parts[0])); if (parts[1]) b.append(el("span", "fx-key", parts[1].replace(/\)$/, "")));
      b.onmousedown = (e) => e.preventDefault();
      b.onclick = () => { if (disabled) return; closePop(); fn(); focusIme(); };
      box.append(b); return b;
    };
    const sepItem = (box) => box.append(el("div", "fx-hr"));
    on(document, "mousedown", () => flushLag(), true);
    on(ime, "blur", () => flushLag());
    on(document, "mousedown", (e) => { if (pop && !pop.contains(e.target) && !e.target.closest(".hwppopbtn")) closePop(); });
    on(view, "contextmenu", (e) => {
      const box = e.target.closest(".hwppage"); if (!box) return;
      e.preventDefault();
      if (VO) { viewMenu(e); return; }
      const i = +box.dataset.i, pt = pagePt(e, i), o = objAt(i, pt.x, pt.y);
      if (o && !(selObj && selObj.ci === o.ci && selObj.ppi === o.ppi)) pickObj(o);
      if (!o && !selRange() && !cellSel) { const p = hitAt(e); if (p) { dropObj(); pos = p; anchor = null; showCaret(false); } }
      const sp = !o && spHit(e);
      const build = (m, spList) => {
        if (sp) spMenuItems(m, sp, spList || []);
        if (o && selObj) {
          item(m, "맨 앞으로", () => objZ("front"));
          item(m, "앞으로", () => objZ("forward"));
          item(m, "뒤로", () => objZ("backward"));
          item(m, "맨 뒤로", () => objZ("back"));
          sepItem(m);
          item(m, "오른쪽으로 90° 돌리기", () => objRotate(90));
          item(m, "왼쪽으로 90° 돌리기", () => objRotate(-90));
          item(m, "좌우 반전", () => objFlip("horzFlip"));
          item(m, "상하 반전", () => objFlip("vertFlip"));
          if (selObj.type === "image") { sepItem(m); item(m, "그림 효과·자르기…", picFxDlg); }
          sepItem(m); item(m, "개체 지우기 (Delete)", objDelete);
          return;
        }
        item(m, "잘라내기 (Ctrl+X)", () => { focusIme(); document.execCommand("cut"); }, !selRange());
        item(m, "복사하기 (Ctrl+C)", () => { focusIme(); document.execCommand("copy"); }, !selRange());
        item(m, "붙이기 (Ctrl+V)", menuPaste);
        sepItem(m);
        item(m, "글자 모양… (Alt+L)", charDlg);
        item(m, "문단 모양… (Alt+T)", paraDlg);
        item(m, "스타일… (F6)", styleDlg);
        item(m, "모양 복사 (Alt+C)", shapeCopy);
        sepItem(m);
        item(m, "하이퍼링크… (Ctrl+K,H)", linkDlg);
        item(m, "메모 넣기… (Ctrl+N,O)", memoDlg);
        if (!isCell(pos) && selRange()) item(m, "글을 표로…", textToTable);
        if (isCell(pos)) { sepItem(m); tableItems(m); }
        sepItem(m);
        item(m, "모두 고르기 (Ctrl+A)", selectAll);
        item(m, "쪽 나누기 (Ctrl+Enter)", pageBreak, isCell(pos));
        sepItem(m);
        item(m, ((window.FxAI && FxAI.menuLabel) || "AI로 만들기…") + (cellSel ? "" : " (Ctrl+Shift+A)"), aiOpen, !window.FxAI);   // 칸 블록에서 Ctrl+Shift+A 는 블록 평균
      };
      const x = e.clientX, y = e.clientY;
      if (sp) spSuggest(sp).then((list) => openPop(x, y, (m) => build(m, list)), () => openPop(x, y, (m) => build(m, [])));
      else openPop(x, y, build);
      focusIme();
    });

    // 보기 전용 오른쪽 단추 메뉴: 읽기·복사·찾기·PDF 만
    const viewMenu = (e) => {
      if (!selRange() && !cellSel) { const p = hitAt(e); if (p) { pos = p; anchor = null; showCaret(false); } }
      openPop(e.clientX, e.clientY, (m) => {
        item(m, "복사하기 (Ctrl+C)", () => { focusIme(); document.execCommand("copy"); }, !selRange());
        item(m, "모두 고르기 (Ctrl+A)", selectAll);
        item(m, "찾기 (Ctrl+F)", () => { fIn.focus(); fIn.select(); });
        sepItem(m);
        item(m, "PDF로 저장하기…", () => exportPdf(false), typeof Fx.exportPdf !== "function");
        item(m, "인쇄… (Alt+P)", () => exportPdf(true), typeof Fx.exportPdf !== "function");
      });
      focusIme();
    };
    // ---- 표 ----
    const cellCtx = () => {
      if (!isCell(pos)) return null;
      try { const info = J(doc.getCellInfoByPath(pos.sec, pos.ppi, P(pos))); const dim = J(doc.getTableDimensionsByPath(pos.sec, pos.ppi, P(pos))); return { ...info, ...dim }; } catch { return null; }
    };
    const toFirstCell = (keepRow, keepCol) => {
      // 줄·칸을 바꾼 뒤 캐럿을 같은 표의 안전한 칸으로
      const last = pos.path[pos.path.length - 1];
      let ci = 0;
      // 칸 상자의 cellIdx 는 나눈 뒤 어긋날 때가 있어 getCellInfoByPath 로 직접 찾는다
      try {
        const n = J(doc.getTableDimensionsByPath(pos.sec, pos.ppi, P(pos))).cellCount;
        const info = (i) => J(doc.getCellInfoByPath(pos.sec, pos.ppi, JSON.stringify([...pos.path.slice(0, -1), { ...last, cellIndex: i, cellParaIndex: 0 }])));
        let best = 0, bd = Infinity;
        for (let i = 0; i < Math.min(n, 4000); i++) {
          const c = info(i); if (!c) continue;
          if (keepRow >= c.row && keepRow < c.row + c.rowSpan && keepCol >= c.col && keepCol < c.col + c.colSpan) { best = i; bd = -1; break; }
          const d = Math.abs(c.row - keepRow) * 1000 + Math.abs(c.col - keepCol); if (d < bd) { bd = d; best = i; }
        }
        ci = best;
      } catch {}
      pos = { ...pos, path: [...pos.path.slice(0, -1), { ...last, cellIndex: ci, cellParaIndex: 0 }], off: 0 };
      if (!rectOf(pos)) pos = { ...pos, path: [...pos.path.slice(0, -1), { ...last, cellIndex: 0, cellParaIndex: 0 }], off: 0 };
    };
    const tableOp = (kind) => {
      const c = cellCtx(); if (!c) { status("표 칸 안에 캐럿을 두세요"); return; }
      snap("table");
      try {
        const path = P(pos);
        if (kind === "rowAbove") doc.insertTableRowByPath(pos.sec, pos.ppi, path, c.row, false);
        else if (kind === "rowBelow") doc.insertTableRowByPath(pos.sec, pos.ppi, path, c.row, true);
        else if (kind === "colLeft") doc.insertTableColumnByPath(pos.sec, pos.ppi, path, c.col, false);
        else if (kind === "colRight") doc.insertTableColumnByPath(pos.sec, pos.ppi, path, c.col, true);
        else if (kind === "rowDel") { if (c.rowCount <= 1) throw new Error("줄이 하나뿐입니다"); doc.deleteTableRowByPath(pos.sec, pos.ppi, path, c.row); }
        else if (kind === "colDel") { if (c.colCount <= 1) throw new Error("칸이 하나뿐입니다"); doc.deleteTableColumnByPath(pos.sec, pos.ppi, path, c.col); }
        else if (kind === "tableDel") {
          if (pos.path.length > 1) {
            // 표 안의 표: 바깥 칸 경로 + 안쪽 표 번호
            const outer = pos.path.slice(0, -1), inner = pos.path[pos.path.length - 1].controlIndex;
            const r = J(doc.deleteCellTableControlByPath(pos.sec, pos.ppi, JSON.stringify(outer), inner)); if (r && r.ok === false) throw new Error(r.error || "못 지움");
            pos = { sec: pos.sec, ppi: pos.ppi, path: outer.map((c) => ({ ...c })), off: 0 }; anchor = null;
            return changed();
          }
          doc.deleteTableControl(pos.sec, pos.ppi, pos.path[0].controlIndex);
          pos = { sec: pos.sec, para: Math.min(pos.ppi, doc.getParagraphCount(pos.sec) - 1), off: 0 }; anchor = null;
          return changed();
        }
      } catch (e) { status("표 바꾸기 실패: " + e.message); return; }
      const nr = kind === "rowBelow" ? c.row + 1 : kind === "rowDel" ? Math.min(c.row, c.rowCount - 2) : c.row;
      const nc = kind === "colRight" ? c.col + 1 : kind === "colDel" ? Math.min(c.col, c.colCount - 2) : c.col;
      toFirstCell(nr, nc); changed();
    };
    const tableItems = (m) => {
      const inCell = !!cellCtx();
      item(m, "위에 줄 넣기", () => tableOp("rowAbove"), !inCell);
      item(m, "아래에 줄 넣기", () => tableOp("rowBelow"), !inCell);
      item(m, "왼쪽에 칸 넣기", () => tableOp("colLeft"), !inCell);
      item(m, "오른쪽에 칸 넣기", () => tableOp("colRight"), !inCell);
      item(m, "줄 지우기", () => tableOp("rowDel"), !inCell);
      item(m, "칸 지우기", () => tableOp("colDel"), !inCell);
      sepItem(m);
      item(m, "칸 합치기 (M)", cellMerge, !inCell);
      item(m, "칸 나누기… (S)", cellSplitDlg, !inCell);
      item(m, "칸 배경색…", () => cellColorDlg(), !inCell);
      item(m, "칸 테두리 모두", () => cellBorder(true), !inCell);
      item(m, "칸 테두리 없애기", () => cellBorder(false), !inCell);
      item(m, "표/셀 속성… (L)", tablePropsDlg, !inCell);
      sepItem(m);
      item(m, "블록 합계 (Ctrl+Shift+S)", () => blockCalc("sum"), !inCell);
      item(m, "블록 평균 (Ctrl+Shift+A)", () => blockCalc("avg"), !inCell);
      item(m, "계산식…", formulaDlg, !inCell);
      item(m, "표를 글로", tableToText, !inCell);
      sepItem(m);
      item(m, "표 지우기", () => tableOp("tableDel"), !inCell);
    };
    // 칸 범위: 칸 블록(cellSel) 또는 캐럿 칸
    const cellRange = () => {
      if (cellSel) return cellSel;
      const c = cellCtx(); if (!c) return null;
      return { sec: pos.sec, ppi: pos.ppi, path: pos.path, r1: c.row, c1: c.col, r2: c.row + (c.rowSpan || 1) - 1, c2: c.col + (c.colSpan || 1) - 1 };
    };
    const cellZone = (kind, props) => {
      const r = cellRange(); if (!r) { status("표 칸 안에 캐럿을 두세요"); return; }
      snap(kind);
      // 칸마다 따로 — 칸 영역(zone) 적용은 배경·테두리를 한 벌로 덮어써 앞서 넣은 것이 사라진다
      try {
        const pj = JSON.stringify(r.path), n = J(doc.getTableDimensionsByPath(r.sec, r.ppi, pj)).cellCount, last = r.path[r.path.length - 1];
        let hit = 0;
        for (let i = 0; i < Math.min(n, 4000); i++) {
          const c = J(doc.getCellInfoByPath(r.sec, r.ppi, JSON.stringify([...r.path.slice(0, -1), { ...last, cellIndex: i, cellParaIndex: 0 }])));
          if (!c || c.row > r.r2 || c.row + c.rowSpan - 1 < r.r1 || c.col > r.c2 || c.col + c.colSpan - 1 < r.c1) continue;
          const res = J(doc.setCellPropertiesByPath(r.sec, r.ppi, pj, i, JSON.stringify(props))); if (!res || !res.ok) throw new Error("적용 못 함"); hit++;
        }
        if (!hit) throw new Error("칸을 못 찾음");
      }
      catch (e) { status("칸 바꾸기 실패: " + e.message); return; }
      const keep = cellSel; renderAfterEdit(); cellSel = keep; showCaret(false); dirty();
    };
    const cellBorder = (onOff) => { const b = { type: onOff ? 1 : 0, width: 1, color: "#000000" }; cellZone("cellborder", { borderLeft: b, borderRight: b, borderTop: b, borderBottom: b }); };
    const cellFill = (hex) => cellZone("cellfill", hex ? { fillType: "solid", fillColor: hex } : { fillType: "none" });
    const cellColorDlg = () => { const r = pos && pos.path ? rectOf(pos) : null; const cr = caret.getBoundingClientRect(); openPop(cr.left, cr.bottom + 4, (m) => { m.append(el("div", "hwpgridlab", "칸 배경색")); swatches(m, (c) => cellFill(c), () => "#fff2cc", "배경 없음", () => cellFill(null)); }); };
    const cellMerge = () => {
      const r = cellRange(); if (!r) { status("표 칸 안에 캐럿을 두세요"); return; }
      if (r.r1 === r.r2 && r.c1 === r.c2) { status("합칠 칸들을 끌어서 고르세요(칸 블록)"); return; }
      snap("merge");
      try { doc.mergeTableCellsByPath(r.sec, r.ppi, JSON.stringify(r.path), r.r1, r.c1, r.r2, r.c2); }
      catch (e) { status("칸 합치기 실패: " + e.message); return; }
      cellSel = null; pos = { sec: r.sec, ppi: r.ppi, path: r.path.map((c) => ({ ...c })), off: 0 }; toFirstCell(r.r1, r.c1); changed(); status("칸을 합쳤습니다");
    };
    const cellSplitDlg = () => {
      const c = cellCtx(); if (!c) { status("표 칸 안에 캐럿을 두세요"); return; }
      dialog("칸 나누기", [{ key: "rows", label: "줄 수", type: "number", value: 1, min: 1 }, { key: "cols", label: "칸 수", type: "number", value: 2, min: 1 }], (v) => {
        const nr = Math.max(1, v.rows | 0), nc = Math.max(1, v.cols | 0); if (nr === 1 && nc === 1) return;
        snap("split");
        try { const res = J(doc.splitTableCellIntoByPath(pos.sec, pos.ppi, P(pos), c.row, c.col, nr, nc, true, false)); if (!res || !res.ok) throw new Error("나누지 못함"); }
        catch (e) { status("칸 나누기 실패: " + e.message); return; }
        toFirstCell(c.row, c.col); changed(); status(`칸을 ${nr}×${nc} 로 나눴습니다`);
      });
    };
    const insertTable = (rows, cols) => {
      if (!pos) return;
      dropObj(); snap("table"); delSel();
      try {
        if (isCell(pos)) {
          const r = J(doc.createTableInCellByPath(pos.sec, pos.ppi, P(pos), pos.off, JSON.stringify({ rowCount: rows, colCount: cols })));
          pos = { sec: pos.sec, ppi: pos.ppi, path: r.cellPath, off: 0 };
        } else {
          const r = J(doc.createTableEx(JSON.stringify({ sectionIdx: pos.sec, paraIdx: pos.para, charOffset: pos.off, rowCount: rows, colCount: cols, treatAsChar: false })));
          pos = { sec: pos.sec, ppi: r.paraIdx, path: [{ controlIndex: r.controlIdx, cellIndex: 0, cellParaIndex: 0 }], off: 0 };
        }
        // 칸 문단은 바깥 문단의 글머리표·번호를 물려받지 않게
        const hp = paraProps(pos);
        if (hp && hp.headType && hp.headType !== "None") for (let i = 0; i < rows * cols; i++) {
          try { doc.applyParaFormatInCellByPath(pos.sec, pos.ppi, JSON.stringify([...pos.path.slice(0, -1), { ...pos.path[pos.path.length - 1], cellIndex: i, cellParaIndex: 0 }]), JSON.stringify({ headType: "None" })); } catch {}
        }
      } catch (e) { status("표 넣기 실패: " + e.message); return; }
      changed(); status(`${rows}×${cols} 표를 넣었습니다`);
    };
    const tablePicker = (m) => {
      const R = 10, C = 10, lab = el("div", "hwpgridlab", "표 넣기"), g = el("div", "hwpgrid");
      const cells = [];
      for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) {
        const d = el("div", "hwpgc"); d.dataset.r = r; d.dataset.c = c; cells.push(d); g.append(d);
        d.onmouseenter = () => { cells.forEach((x) => x.classList.toggle("on", +x.dataset.r <= r && +x.dataset.c <= c)); lab.textContent = `${r + 1}줄 × ${c + 1}칸`; };
        d.onmousedown = (e) => e.preventDefault();
        d.onclick = () => { closePop(); insertTable(r + 1, c + 1); focusIme(); };
      }
      m.append(lab, g); sepItem(m);
      tableItems(m);
    };

    // ---- 그림 ----
    const pageContentW = () => { try { const d = J(doc.getPageDef(pos ? pos.sec : 0)); return (d.width - d.marginLeft - d.marginRight) || 40000; } catch { return 40000; } };
    const insertPictureBytes = async (bytes, name, type, k = 1) => {
      if (!pos) return;
      const extn = ((name || "").split(".").pop() || "png").toLowerCase().replace("jpeg", "jpg");
      let nw = 0, nh = 0;
      try { const bmp = await createImageBitmap(new Blob([bytes], { type: type || "image/" + extn })); nw = bmp.width; nh = bmp.height; bmp.close && bmp.close(); }
      catch { status("그림을 읽지 못했습니다"); return; }
      let w = nw * HU / k, h = nh * HU / k; const maxW = pageContentW();
      if (w > maxW) { h = Math.round(h * maxW / w); w = maxW; }
      const r = rectOf(pos);
      dropObj(); snap("picture"); delSel();
      let res;
      try {
        const opt = { sectionIdx: pos.sec, paraIdx: isCell(pos) ? pos.ppi : pos.para, charOffset: pos.off, width: Math.round(w), height: Math.round(h), naturalWidthPx: nw, naturalHeightPx: nh, extension: extn, description: name || "그림" };
        if (isCell(pos)) opt.cellPath = P(pos);
        else if (r) { opt.paperOffsetXHu = Math.round(r.x * HU); opt.paperOffsetYHu = Math.round((r.y + (r.height || 0)) * HU); }
        res = J(doc.insertPictureEx(JSON.stringify(opt), bytes));
      } catch (e) { status("그림 넣기 실패: " + e.message); return; }
      ctrlCache.fill(null); renderAfterEdit(); showCaret(false); dirty();
      if (res && res.ok) { pickObj({ sec: pos.sec, ppi: res.paraIdx, ci: res.controlIdx, type: "image" }); }
    };
    const insertPicture = async () => { const f = await Fx.pickFile("image/*"); if (f) await insertPictureBytes(f.bytes, f.name, f.type); };

    // ---- 도형 ----
    const SHAPES = [["rectangle", "사각형"], ["ellipse", "타원"], ["line", "선"], ["textbox", "글상자"], ["arc", "호"]];
    // kind = rhwp 도형 종류(rectangle·ellipse·line·textbox·arc·polygon), opt = { w, h, create(추가 생성 값), props(만든 뒤 setShapeProperties) }
    const insertShape = (kind, opt = {}) => {
      if (!pos) return;
      const r = rectOf(pos) || { x: 100, y: 100, height: 0 };
      const w = opt.w || 8504, h = opt.h || (kind === "line" ? 2835 : 5669);   // 30mm × 20mm (선 10mm)
      dropObj(); snap("shape");
      let res;
      try {
        res = J(doc.createShapeControl(JSON.stringify({ sectionIdx: pos.sec, paraIdx: isCell(pos) ? pos.ppi : pos.para, charOffset: isCell(pos) ? 0 : pos.off, width: w, height: h,
          horzOffset: Math.round(r.x * HU), vertOffset: Math.round((r.y + (r.height || 0)) * HU), treatAsChar: false, textWrap: "InFrontOfText", shapeType: kind, ...(opt.create || {}) })));
        if (res && res.ok && opt.props) doc.setShapeProperties(pos.sec, res.paraIdx, res.controlIdx, JSON.stringify(opt.props));
      } catch (e) { status("도형 넣기 실패: " + e.message); return; }
      ctrlCache.fill(null); renderAfterEdit(); showCaret(false); dirty();
      if (res && res.ok) pickObj({ sec: pos.sec, ppi: res.paraIdx, ci: res.controlIdx, type: "shape" });
    };
    const shapePicker = (m) => {
      for (const [k, label] of SHAPES) item(m, label, () => insertShape(k));
      sepItem(m); m.append(el("div", "hwpgridlab", "모양 (다각형으로 넣음)"));
      m.append(FxShape.grid((prst) => { closePop(); insertPrst(prst); focusIme(); }));
      sepItem(m);
      const so = !selObj;
      item(m, "맨 앞으로", () => objZ("front"), so);
      item(m, "맨 뒤로", () => objZ("back"), so);
      item(m, "개체 지우기", objDelete, !selObj);
    };

    const ALKEY = { KeyL: "left", KeyC: "center", KeyR: "right", KeyM: "justify", KeyT: "distribute" };
    // PageUp/PageDown — 창 높이만큼 캐럿과 화면을 옮긴다
    const pageMove = (d) => {
      const cr = caret.getBoundingClientRect(), dy = d * Math.max(100, innerHeight * 0.85);
      const y = cr.top + cr.height / 2 + dy, x = cr.left + 1;
      // 옮기기 전 화면 좌표로 목표 쪽을 찾는다
      let i = pages.findIndex((p) => { const r = p.box.getBoundingClientRect(); return y >= r.top && y <= r.bottom + 14; });
      if (i < 0) i = d > 0 ? pages.length - 1 : 0;
      if (ensure(i)) {
        const r = pages[i].box.getBoundingClientRect(), k = scaleOf(i), py = Math.max(0, Math.min(r.height / k - 1, (y - r.top) / k));
        try {
          let p = fromHit(J(doc.hitTest(i, Math.max(0, (x - r.left) / k), py)));
          // 쪽 아래 빈 곳이면 위쪽 글자가 잡힌다 → 아래로 갈 때는 다음 쪽 첫 줄로
          const rr = p && rectOf(p);
          if (d > 0 && rr && (rr.pageIndex < i || (rr.pageIndex === i && (py - rr.y) * k > innerHeight * 0.4)) && i + 1 < pages.length) p = fromHit(J(doc.hitTest(i + 1, Math.max(0, (x - r.left) / k), 1))) || p;
          if (p) { pos = p; anchor = null; dropObj(); cellSel = null; }
        } catch {}
      }
      window.scrollBy(0, dy);
      showCaret(true);
    };

    // ---- 키보드 · 한글 입력(IME) ----
    let composing = false;
    on(ime, "compositionstart", () => { composing = true; compText = ""; clearTimeout(lagTimer); comp.textContent = lag; });
    on(ime, "compositionupdate", (e) => { compText = e.data || ""; if (lag) lagShow(); else comp.textContent = compText; });
    on(ime, "compositionend", (e) => { composing = false; compText = ""; comp.textContent = lag; ime.value = ""; if (VO) return; typeText(e.data || ""); });
    on(ime, "input", (e) => { if (VO) { ime.value = ""; return; } if (composing || e.isComposing) return; const t = ime.value; ime.value = ""; if (t) typeText(t); });
    let chord = null, chordTimer = 0;
    const CHORDS = {
      N: { T: () => tableNewDlg(), I: () => insertPicture(), C: () => insertChart(), M: () => equationDlg(), P: () => pageNumDlg(), H: () => hfFullDlg(true), N: () => noteIn(false), E: () => noteIn(true), K: () => overlapDlg(), R: () => rubyDlg(), O: () => memoDlg(), B: () => bookmarkDlg() },
      K: { H: () => linkDlg(), B: () => bookmarkDlg(), M: () => memoListDlg() },
      Q: { I: () => docInfo(), F: () => { fIn.focus(); fIn.select(); } },
    };
    // 보기 전용 글쇠: 캐럿 옮기기·고르기·복사·찾기·PDF 만 하고, 고치는 글쇠는 삼킨다(Ctrl+S 같은 모르는 글쇠는 그대로 흘려보낸다)
    const viewKey = (e) => {
      const c = e.ctrlKey || e.metaKey, k = e.key, code = e.code;
      const stop = () => { e.preventDefault(); e.stopPropagation(); };
      const refuse = () => { stop(); status(VO_MSG); };
      if (chord) {
        const pre = chord; chord = null; clearTimeout(chordTimer);
        if (["Control", "Shift", "Alt", "Meta"].includes(k)) { chord = pre; return; }
        stop();
        if (pre === "Q" && code === "KeyI") docInfo(); else if (pre === "Q" && code === "KeyF") { fIn.focus(); fIn.select(); } else status(VO_MSG);
        return;
      }
      if (c && !e.shiftKey && !e.altKey && code === "KeyQ") { stop(); chord = "Q"; chordTimer = setTimeout(() => { chord = null; }, 2500); status("Ctrl+Q, … (다음 글쇠)"); return; }
      if (k === "Escape") { stop(); anchor = null; cellSel = null; showCaret(false); return; }
      if (k === "F1") { stop(); keysHelp(); return; }
      if ((e.altKey && !c && code === "KeyP") || (c && !e.shiftKey && code === "KeyP")) { stop(); exportPdf(true); return; }
      if (c && !e.shiftKey && (k === "a" || k === "A")) { stop(); selectAll(); return; }
      if (c && !e.shiftKey && (code === "KeyF" || code === "KeyH")) { stop(); fIn.focus(); fIn.select(); return; }
      if (c && (code === "KeyC" || k === "Insert")) return;   // 복사: 브라우저 copy 이벤트 → copyOut
      if (c && k === "Home") { stop(); pos = { sec: 0, para: 0, off: 0 }; anchor = null; showCaret(true); return; }
      if (c && k === "End") { stop(); const sc = doc.getSectionCount() - 1, pc = doc.getParagraphCount(sc) - 1; pos = { sec: sc, para: pc, off: doc.getParagraphLength(sc, pc) }; anchor = null; showCaret(true); return; }
      if (k === "PageDown" || k === "PageUp") { stop(); pageMove(k === "PageDown" ? 1 : -1); return; }
      const MV = { ArrowLeft: "left", ArrowRight: "right", ArrowUp: "up", ArrowDown: "down", Home: "home", End: "end" };
      if (MV[k] && !e.altKey) { stop(); if (cellSel) cellSel = null; move(MV[k], e.shiftKey); return; }
      // 고치는 글쇠: 글자·지우기·줄바꿈·탭·서식·되돌리기·붙이기·잘라내기·넣기 단축키·F2~F12
      if (["Backspace", "Delete", "Enter", "Tab"].includes(k) || /^F([2-9]|1[0-2])$/.test(k)) { refuse(); return; }
      if (k.length === 1 && !c && !e.altKey) { refuse(); return; }
      if (c && /^(Key[ZYXVBIUNKG]|Digit\d|Bracket(Left|Right)|Comma|Period|Numpad(Add|Subtract))$/.test(code)) { refuse(); return; }
      if (c && e.shiftKey && (ALKEY[code] || (cellSel && /^Key[SAP]$/.test(code)))) { refuse(); return; }
      if (e.altKey && !c && /^Key[CLTER]$/.test(code)) { refuse(); return; }
    };
    on(ime, "keydown", (e) => {
      if (e.isComposing || e.keyCode === 229 || !pos) return;
      if (VO) { viewKey(e); return; }
      const c = e.ctrlKey || e.metaKey, k = e.key;
      const stop = () => { e.preventDefault(); e.stopPropagation(); };
      if (lag) {
        if (k === "Backspace" && !c && !e.altKey) { stop(); lag = [...lag].slice(0, -1).join(""); lagShow(); clearTimeout(lagTimer); lagTimer = setTimeout(flushLag, 450); if (!lag) { caret.hidden = !!selObj; showCaret(false); } return; }
        if (k.length > 1 || c || e.altKey) flushLag();
      }
      if (c && (k === "z" || k === "Z") && !e.shiftKey) { stop(); travel(undo, redo); return; }
      if (c && (k === "y" || ((k === "z" || k === "Z") && e.shiftKey))) { stop(); travel(redo, undo); return; }
      // 개체를 고른 동안
      if (selObj) {
        const step = e.shiftKey ? 1417 : 283;   // 1mm · 5mm
        if (k === "Delete" || k === "Backspace") { stop(); objDelete(); return; }
        if (k === "Escape") { stop(); dropObj(); showCaret(false); return; }
        if (k.startsWith("Arrow")) { stop(); objMoveBy(k === "ArrowLeft" ? -step : k === "ArrowRight" ? step : 0, k === "ArrowUp" ? -step : k === "ArrowDown" ? step : 0); return; }
        if (c || k.length > 1) { if (k !== "Enter") return; }
        dropObj();
      }
      // 두 단계 단축키(한글 기본): Ctrl+N,? · Ctrl+K,? · Ctrl+Q,?
      if (chord) {
        const pre = chord; chord = null; clearTimeout(chordTimer);
        if (["Control", "Shift", "Alt", "Meta"].includes(k)) { chord = pre; return; }
        const fn = (CHORDS[pre] || {})[e.code.replace(/^Key/, "")];
        stop(); if (fn) fn(); else status(`Ctrl+${pre}, ${k} — 없는 단축키`); return;
      }
      if (c && !e.shiftKey && !e.altKey && ["KeyN", "KeyK", "KeyQ"].includes(e.code)) { stop(); chord = e.code.slice(3); chordTimer = setTimeout(() => { chord = null; }, 2500); status(`Ctrl+${chord}, … (다음 글쇠)`); return; }
      // 칸 블록
      if (cellSel && !c && !e.altKey) {
        if (k.startsWith("Arrow")) { stop(); cellArrow(k, cellExt || e.shiftKey); return; }
        if (k === "Escape") { stop(); cellSel = null; f5n = 0; cellExt = false; showCaret(false); return; }
        if (k === "h" || k === "H") { stop(); cellEqual("height"); return; }
        if (k === "w" || k === "W") { stop(); cellEqual("width"); return; }
        if (k === "l" || k === "L") { stop(); tablePropsDlg(); return; }
        if (k === "Delete" || k === "Backspace") { stop(); cellClear(); return; }
      }
      if (cellSel && c && e.shiftKey && ["KeyS", "KeyA", "KeyP"].includes(e.code)) { stop(); blockKeyAt = Date.now(); blockCalc({ KeyS: "sum", KeyA: "avg", KeyP: "prod" }[e.code]); return; }
      if (k === "F5") { stop(); cellBlockKey(); return; }
      if (k === "F6") { stop(); styleDlg(); return; }
      if (k === "F7") { stop(); pageSetupDlg(); return; }
      if (k === "F8") { stop(); spellDialog(); return; }
      if (k === "F1") { stop(); keysHelp(); return; }
      if (c && k === "F10") { stop(); symbolPop(); return; }
      if (c && k === "F2") { stop(); replaceDlg(); return; }
      if (e.altKey && !c && e.code === "KeyC") { stop(); shapeCopy(); return; }
      if ((e.altKey && !c && e.code === "KeyP") || (c && !e.shiftKey && e.code === "KeyP")) { stop(); exportPdf(true); return; }
      if (c && !e.shiftKey && !e.altKey && /^Digit[1-9]$/.test(e.code)) { stop(); const n = +e.code.slice(5); applyStyleName(n === 1 ? "바탕글" : n === 2 ? "본문" : "개요 " + (n - 2)); return; }
      if (c && k === "Insert") { stop(); e.shiftKey ? listFmt("Number") : outlineToggle(); return; }
      if (c && e.shiftKey && k === "Delete") { stop(); listFmt("Bullet"); return; }
      if (c && (e.code === "NumpadSubtract" || e.code === "NumpadAdd")) { stop(); outlineLevel(e.code === "NumpadSubtract" ? 1 : -1); return; }
      if (c && e.shiftKey && k === "Enter") { stop(); columnBreak(); return; }
      if (e.altKey && e.shiftKey && k === "Enter") { stop(); sectionBreak(); return; }
      if (c && (k === "b" || k === "B")) { stop(); toggle("bold"); }
      else if (c && (k === "i" || k === "I")) { stop(); toggle("italic"); }
      else if (c && (k === "u" || k === "U")) { stop(); toggle("underline"); }
      // Ctrl+Shift+A(AI로 만들기)는 VS Code 단축키 → {type:"aiOpen"} → Fx.aiAdapter 로 열린다(웹뷰에서 따로 안 붙임)
      else if (c && (k === "a" || k === "A")) { stop(); selectAll(); }
      else if (c && k === "Enter") { stop(); pageBreak(); }
      else if (c && e.shiftKey && ALKEY[e.code]) { stop(); paraFmt({ alignment: ALKEY[e.code] }); }
      else if (e.altKey && !c && e.code === "KeyL") { stop(); charDlg(); }
      else if (e.altKey && !c && e.code === "KeyT") { stop(); paraDlg(); }
      else if (e.altKey && e.shiftKey && e.code === "KeyE") { stop(); bump(1); }
      else if (e.altKey && e.shiftKey && e.code === "KeyR") { stop(); bump(-1); }
      else if (c && (k === "]" || k === ">")) { stop(); bump(1); }
      else if (c && (k === "[" || k === "<")) { stop(); bump(-1); }
      else if (c && (k === "f" || k === "F")) { stop(); fIn.focus(); fIn.select(); }
      else if (c && (k === "h" || k === "H")) { stop(); if (!fIn.value) fIn.focus(); else { rIn.focus(); rIn.select(); } }
      else if (c && k === "Home") { stop(); pos = { sec: 0, para: 0, off: 0 }; anchor = e.shiftKey ? anchor : null; showCaret(true); }
      else if (c && k === "End") { stop(); const sc = doc.getSectionCount() - 1, pc = doc.getParagraphCount(sc) - 1; pos = { sec: sc, para: pc, off: doc.getParagraphLength(sc, pc) }; anchor = null; showCaret(true); }
      else if (k === "PageDown" || k === "PageUp") { stop(); pageMove(k === "PageDown" ? 1 : -1); }
      else if (cellSel && (k === "m" || k === "M") && !c) { stop(); cellMerge(); }
      else if (cellSel && (k === "s" || k === "S") && !c) { stop(); cellSplitDlg(); }
      else if (k === "Backspace") { stop(); backspace(); }
      else if (k === "Delete") { stop(); del(); }
      else if (k === "Enter") { stop(); snap("enter"); delSel(); splitHere(); changed(); }
      else if (k === "Tab") { stop(); typeText("\t"); }
      else if (k === "ArrowLeft") { stop(); move("left", e.shiftKey); }
      else if (k === "ArrowRight") { stop(); move("right", e.shiftKey); }
      else if (k === "ArrowUp") { stop(); move("up", e.shiftKey); }
      else if (k === "ArrowDown") { stop(); move("down", e.shiftKey); }
      else if (k === "Home") { stop(); move("home", e.shiftKey); }
      else if (k === "End") { stop(); move("end", e.shiftKey); }
    });
    // 복사·붙이기 — rhwp 내부 클립보드(서식 그대로) + text/html + text/plain
    let lastCopy = null;
    const copyOut = (cd) => {
      const sr = selRange(); if (!sr) return false;
      const [a, b] = sr; let html = "", text = selText();
      try {
        if (isCell(a)) { doc.copySelectionInCellByPath(a.sec, a.ppi, P(a), cpara(a), a.off, cpara(b), b.off); html = doc.exportSelectionInCellHtmlByPath(a.sec, a.ppi, P(a), cpara(a), a.off, cpara(b), b.off); }
        else { const r = J(doc.copySelection(a.sec, a.para, a.off, b.para, b.off)); if (r && r.text) text = r.text; html = doc.exportSelectionHtml(a.sec, a.para, a.off, b.para, b.off); }
      } catch (e) { L("복사 서식 실패 " + e.message); }
      cd.setData("text/plain", text); if (html) cd.setData("text/html", html);
      lastCopy = text; return true;
    };
    // 논리 위치(컨트롤 포함) ↔ 글자 위치
    const logicalOf = (sec, para, off) => { for (let L2 = off; L2 < off + 400; L2++) { try { if (doc.logicalToTextOffset(sec, para, L2) >= off) return L2; } catch { break; } } return off; };
    const pasteIn = (text, html) => {
      if (VO) return;
      if (selObj) dropObj();
      snap("paste"); delSel(); cellSel = null;
      try {
        if (text && text === lastCopy && doc.hasInternalClipboard()) {
          if (isCell(pos)) { const r = J(doc.pasteInternalInCellByPath(pos.sec, pos.ppi, P(pos), pos.off)); if (r && r.cellParaIndex != null) pos = withPara(pos, r.cellParaIndex, r.charOffset); else if (r && r.charOffset != null) pos = { ...pos, off: r.charOffset }; }
          else { const r = J(doc.pasteInternal(pos.sec, pos.para, pos.off)); pos = { ...pos, para: r.paraIdx, off: r.charOffset }; }
          return changed();
        }
        if (html && /<(p|span|b|i|u|table|div|br|strong|em)\b/i.test(html)) {
          if (isCell(pos)) { const r = J(doc.pasteHtmlInCellByPath(pos.sec, pos.ppi, P(pos), pos.off, html)); if (r && r.cellParaIndex != null) pos = withPara(pos, r.cellParaIndex, r.charOffset); else if (r && r.charOffset != null) pos = { ...pos, off: r.charOffset }; }
          else { const r = J(doc.pasteHtml(pos.sec, pos.para, logicalOf(pos.sec, pos.para, pos.off), html)); const np = r.paraIdx ?? pos.para; pos = { ...pos, para: np, off: Math.min(doc.logicalToTextOffset(pos.sec, np, r.charOffset), doc.getParagraphLength(pos.sec, np)) }; }
          return changed();
        }
      } catch (e) { L("서식 붙이기 실패 → 글자만 " + e.message); }
      if (text) insertPlain(text);
      changed();
    };
    const menuPaste = async () => {
      let t = null; try { t = await navigator.clipboard.readText(); } catch {}
      if (t != null) return pasteIn(t, "");
      if (doc.hasInternalClipboard()) return pasteIn(lastCopy, "");
      status("붙이기: Ctrl+V 를 쓰세요(클립보드 읽기 권한 없음)");
    };
    on(ime, "copy", (e) => { if (copyOut(e.clipboardData)) e.preventDefault(); });
    on(ime, "cut", (e) => { if (VO) { e.preventDefault(); status(VO_MSG); return; } if (copyOut(e.clipboardData)) { e.preventDefault(); snap("del"); delSel(); changed(); } });
    on(ime, "paste", (e) => {
      e.preventDefault();
      if (VO) { status(VO_MSG); return; }
      const img = [...(e.clipboardData.items || [])].find((x) => x.kind === "file" && /^image\//.test(x.type));
      if (img) { const f = img.getAsFile(); if (f) f.arrayBuffer().then((b) => insertPictureBytes(new Uint8Array(b), "붙인그림." + (f.type.split("/")[1] || "png"), f.type)); return; }
      const t = e.clipboardData.getData("text/plain"), h = e.clipboardData.getData("text/html");
      if (t || h) pasteIn(t, h);
    });
    on(ime, "blur", () => caret.classList.add("off"));
    on(ime, "focus", () => caret.classList.remove("off"));

    // ---- 대화상자 ----
    let dlg = null;
    const closeDlg = () => { if (dlg) { dlg.remove(); dlg = null; } };
    const dialog = (title, fields, onOk, opt = {}) => {
      // 보기 전용: 보기용 창(opt.view)만 열고, 그것도 칸은 못 고치며 확인 대신 "닫기" 하나
      if (VO && !opt.view) { status(VO_MSG); return el("div"); }
      if (VO) { opt = { okLabel: "닫기" }; onOk = () => {}; }
      closeDlg(); closePop();
      const bg = el("div", "hwpdlgbg"), d = el("div", "hwpdlg"); bg.append(d); dlg = bg;
      d.append(el("div", "hwpdlgt", title));
      const ins = {};
      for (const f of fields) {
        if (f.type === "note") { d.append(el("div", "hwpdlgnote", f.label)); continue; }
        if (f.type === "head") { d.append(el("div", "hwpdlgh", f.label)); continue; }
        const row = el("label", "hwpdlgr"); row.append(el("span", null, f.label));
        let inp;
        if (f.type === "select") { inp = el("select", "fx-select"); for (const [v, t] of f.options) { const o = el("option", null, t); o.value = v; inp.append(o); } inp.value = String(f.value); }
        else if (f.type === "check") { inp = el("input"); inp.type = "checkbox"; inp.checked = !!f.value; }
        else if (f.type === "textarea") { inp = el("textarea", "fx-input hwpdlgta"); inp.value = f.value ?? ""; inp.rows = f.rows || 6; }
        else { inp = el("input", "fx-input"); inp.type = f.type || "text"; inp.value = f.value ?? ""; if (f.step) inp.step = f.step; if (f.min != null) inp.min = f.min; }
        inp.name = f.key; ins[f.key] = inp; if (VO && inp.tagName !== "SELECT") { if (inp.type === "checkbox" || inp.type === "color") inp.disabled = true; else inp.readOnly = true; } row.append(inp); d.append(row);
        if (f.onChange) inp.addEventListener("change", () => f.onChange(inp, ins));
      }
      const btns = el("div", "hwpdlgb"), ok = el("button", "fx-btn fx-primary", "확인"), no = el("button", "fx-btn", "취소");
      if (opt.okLabel) ok.textContent = opt.okLabel;
      const vals = () => { const v = {}; for (const f of fields) { const i = ins[f.key]; if (!i) continue; v[f.key] = f.type === "check" ? i.checked : f.type === "number" ? parseFloat(i.value) : i.value; } return v; };
      for (const [label, fn] of opt.buttons || []) { const b = el("button", "fx-btn", label); b.onclick = () => { const v = vals(); closeDlg(); focusIme(); fn(v); }; btns.append(b); }
      if (VO) btns.append(ok); else btns.append(ok, no); d.append(btns);
      const done = (go) => {
        const v = vals();
        closeDlg(); focusIme(); if (go) onOk(v);
      };
      ok.onclick = () => done(true); no.onclick = () => done(false);
      d.onkeydown = (e) => { if (e.key === "Enter" && e.target.tagName !== "SELECT" && e.target.tagName !== "TEXTAREA") { e.preventDefault(); done(true); } else if (e.key === "Escape") { e.preventDefault(); done(false); } };
      document.body.append(bg);
      const first = VO ? ok : d.querySelector("input,select"); if (first) first.focus();
      return d;
    };
    const curChar = () => { const sr = selRange(); const pr = (sr ? charProps(sr[0], sr[0].off) : pos ? charProps(pos, Math.max(0, pos.off - 1)) : null) || {}; return { ...pr, ...(pend && pos && sameList(pend.at, pos) && cmp(pend.at, pos) === 0 ? pend.props : {}) }; };
    // 글자 모양 (Alt+L)
    const charDlg = () => {
      if (!pos) return;
      const c = curChar(), fam = c.fontName || c.fontFamily || FONTS[0];
      const fonts = FONTS.includes(fam) ? FONTS : [fam, ...FONTS];
      dialog("글자 모양", [
        { key: "font", label: "글꼴", type: "select", options: fonts.map((f) => [f, f]), value: fam },
        { key: "size", label: "크기(pt)", type: "number", value: (c.fontSize || 1000) / 100, step: 0.5, min: 1 },
        { key: "bold", label: "굵게", type: "check", value: c.bold }, { key: "italic", label: "기울임", type: "check", value: c.italic },
        { key: "underline", label: "밑줄", type: "check", value: c.underline }, { key: "strike", label: "취소선", type: "check", value: c.strikethrough },
        { key: "script", label: "위치", type: "select", options: [["n", "보통"], ["sup", "위 첨자"], ["sub", "아래 첨자"]], value: c.superscript ? "sup" : c.subscript ? "sub" : "n" },
        { key: "color", label: "글자 색", type: "color", value: c.textColor || "#000000" },
        { key: "shade", label: "음영(형광펜) 색", type: "color", value: c.shadeColor || "#ffffff" },
        { type: "head", label: "장평 · 자간 · 꾸밈" },
        { key: "ratio", label: "장평(%)", type: "number", value: (c.ratios && c.ratios[0]) || 100, step: 1, min: 50 },
        { key: "spacing", label: "자간(%)", type: "number", value: (c.spacings && c.spacings[0]) || 0, step: 1, min: -50 },
        { key: "outline", label: "외곽선", type: "check", value: !!c.outlineType }, { key: "shadow", label: "그림자", type: "check", value: !!c.shadowType },
        { key: "relief", label: "양각/음각", type: "select", options: [["n", "없음"], ["emboss", "양각"], ["engrave", "음각"]], value: c.emboss ? "emboss" : c.engrave ? "engrave" : "n" },
        { key: "dot", label: "강조점", type: "select", options: [["0", "없음"], ["1", "● 위"], ["2", "○ 위"]], value: String(c.emphasisDot || 0) },
      ], (v) => {
        const r = Math.max(50, Math.min(200, Math.round(+v.ratio || 100))), sp = Math.max(-50, Math.min(50, Math.round(+v.spacing || 0)));
        charFmt({ fontName: v.font, fontSize: Math.round((v.size || 10) * 100), bold: v.bold, italic: v.italic, underline: v.underline, strikethrough: v.strike, superscript: v.script === "sup", subscript: v.script === "sub", textColor: v.color, shadeColor: v.shade,
          ratios: Array(7).fill(r), spacings: Array(7).fill(sp), outlineType: v.outline ? 1 : 0, shadowType: v.shadow ? 1 : 0, emboss: v.relief === "emboss", engrave: v.relief === "engrave", emphasisDot: +v.dot });
      });
    };
    // 문단 모양 (Alt+T) — 여백·들여쓰기 raw = pt×200, 문단 간격 raw = pt×100
    const pt1 = (x) => Math.round((x || 0) * 0.75 * 10) / 10;
    const paraDlg = () => {
      if (!pos) return;
      const p = paraProps(pos) || {};
      const ind = p.indentRaw || 0;
      dialog("문단 모양", [
        { key: "align", label: "정렬", type: "select", options: [["justify", "양쪽"], ["left", "왼쪽"], ["center", "가운데"], ["right", "오른쪽"], ["distribute", "배분"]], value: p.alignment || "justify" },
        { key: "ml", label: "왼쪽 여백(pt)", type: "number", value: pt1(p.marginLeftPx), step: 1 },
        { key: "mr", label: "오른쪽 여백(pt)", type: "number", value: pt1(p.marginRightPx), step: 1 },
        { key: "first", label: "첫 줄", type: "select", options: [["n", "보통"], ["in", "들여쓰기"], ["out", "내어쓰기"]], value: ind > 0 ? "in" : ind < 0 ? "out" : "n" },
        { key: "fv", label: "첫 줄 값(pt)", type: "number", value: Math.abs(pt1(p.indentPx)) || 10, step: 1, min: 0 },
        { key: "lst", label: "줄 간격 종류", type: "select", options: [["Percent", "글자에 따라(%)"], ["Fixed", "고정 값(pt)"], ["SpaceOnly", "여백만 지정(pt)"], ["Minimum", "최소(pt)"]], value: p.lineSpacingType || "Percent" },
        { key: "ls", label: "줄 간격 값", type: "number", value: (p.lineSpacingType || "Percent") === "Percent" ? Math.round(p.lineSpacing || 160) : pt1(p.lineSpacing), step: 1, min: 0 },
        { key: "sb", label: "문단 위(pt)", type: "number", value: pt1(p.spacingBeforePx), step: 1, min: 0 },
        { key: "sa", label: "문단 아래(pt)", type: "number", value: pt1(p.spacingAfterPx), step: 1, min: 0 },
        { type: "head", label: "줄 나눔 · 쪽 나눔" },
        { key: "wo", label: "외톨이줄 보호", type: "check", value: !!p.widowOrphan }, { key: "kwn", label: "다음 문단과 함께", type: "check", value: !!p.keepWithNext },
        { key: "kl", label: "문단 보호(나누지 않음)", type: "check", value: !!p.keepLines }, { key: "pbb", label: "문단 앞에서 항상 쪽 나눔", type: "check", value: !!p.pageBreakBefore },
      ], (v) => paraFmt({ alignment: v.align, marginLeft: Math.round((v.ml || 0) * 200), marginRight: Math.round((v.mr || 0) * 200),
        indent: v.first === "n" ? 0 : Math.round((v.fv || 0) * 200) * (v.first === "out" ? -1 : 1),
        lineSpacing: v.lst === "Percent" ? (v.ls || 160) : Math.round((v.ls || 10) * 200), lineSpacingType: v.lst,
        spacingBefore: Math.round((v.sb || 0) * 100), spacingAfter: Math.round((v.sa || 0) * 100),
        widowOrphan: !!v.wo, keepWithNext: !!v.kwn, keepLines: !!v.kl, pageBreakBefore: !!v.pbb }));
    };
    // 글머리표 · 문단 번호
    const listFmt = (kind) => {
      if (!pos) return;
      const p = paraProps(pos) || {};
      if (p.headType === kind) return paraFmt({ headType: "None" });
      let id = 0; try { id = kind === "Bullet" ? doc.ensureDefaultBullet("●") : doc.ensureDefaultNumbering(); } catch (e) { status("글머리 만들기 실패: " + e.message); return; }
      paraFmt({ headType: kind, numberingId: id });
    };
    // 머리말 · 꼬리말
    const hfDlg = (isHeader) => {
      const sec = pos ? pos.sec : 0, name = isHeader ? "머리말" : "꼬리말";
      let cur = null; try { cur = J(doc.getHeaderFooter(sec, isHeader, 0)); } catch {}
      dialog(name + " (모든 쪽)", [{ key: "text", label: name + " 글자(비우면 없앰)", type: "text", value: cur && cur.exists ? cur.text || "" : "" }], (v) => {
        snap("hf");
        try {
          if (!v.text) { if (cur && cur.exists) doc.deleteHeaderFooter(sec, isHeader, 0); }
          else {
            if (!(cur && cur.exists)) doc.createHeaderFooter(sec, isHeader, 0);
            else { const n = (cur.text || "").length; if (n) doc.deleteTextInHeaderFooter(sec, isHeader, 0, 0, 0, n); }
            doc.insertTextInHeaderFooter(sec, isHeader, 0, 0, 0, v.text);
          }
        } catch (e) { status(name + " 실패: " + e.message); return; }
        renderAll(); if (pos) showCaret(false); dirty(); status(v.text ? name + "을 넣었습니다" : name + "을 없앴습니다");
      });
    };
    const pageNumDlg = () => {
      const sec = pos ? pos.sec : 0;
      dialog("쪽 번호 매기기", [
        { key: "where", label: "자리", type: "select", options: [["5", "아래 가운데"], ["4", "아래 왼쪽"], ["6", "아래 오른쪽"], ["2", "위 가운데"], ["1", "위 왼쪽"], ["3", "위 오른쪽"], ["0", "없음"]], value: "5" },
        { key: "fmt", label: "번호 모양", type: "select", options: PN_FMT, value: "0" },
        { key: "dash", label: "줄표 넣기 (- 1 -)", type: "check", value: false },
      ], (v) => {
        snap("pagenum");
        try { const r = J(doc.setPageNumberPosition(sec, +v.where, +v.fmt || 0, !!v.dash)); if (!r || !r.ok) throw new Error("못 넣음"); }
        catch (e) { status("쪽 번호 실패: " + e.message); return; }
        renderAll(); if (pos) showCaret(false); dirty(); status(+v.where ? "쪽 번호를 넣었습니다" : "쪽 번호를 없앴습니다");
      });
    };
    const footnoteDlg = () => {
      if (!pos || isCell(pos)) { status("각주는 본문에서 넣습니다"); return; }
      dialog("각주 넣기", [{ key: "text", label: "각주 글자", type: "text", value: "" }], (v) => {
        snap("footnote"); delSel();
        try {
          const r = J(doc.insertFootnote(pos.sec, pos.para, pos.off));
          if (v.text) doc.insertTextInFootnote(pos.sec, r.paraIdx ?? pos.para, r.controlIdx, 0, NOTE_AT, v.text);
        } catch (e) { status("각주 실패: " + e.message); return; }
        changed(); status("각주를 넣었습니다");
      });
    };

    // ---- 차트: 두 번 눌러 데이터 고치기 (rhwp getChartData*/setChartData*) ----
    const chartAt = (page, pt) => {
      let c = []; try { c = ((J(doc.getPageControlLayout(page)) || {}).controls || []).filter((x) => x.type === "ole"); } catch {}
      const o = c.find((x) => pt.x >= x.x && pt.x <= x.x + x.w && pt.y >= x.y && pt.y <= x.y + x.h); if (!o) return null;
      let list = []; try { list = J(doc.listCharts()) || []; } catch {}
      return list.find((ch) => ch.section === (o.secIdx ?? 0) && ch.paragraph === o.paraIdx && ch.control === o.controlIdx) || null;
    };
    // (차트 고치기·넣기는 아래 '차트 개체' 묶음)
    on(view, "dblclick", (e) => {
      const box = e.target.closest && e.target.closest(".hwppage"); if (!box || !pages[+box.dataset.i]) return;
      if (VO) return;
      const i = +box.dataset.i, ch = chartAt(i, pagePt(e, i)); if (ch) { e.preventDefault(); chartDlg(ch); }
    });

    // ================= 한컴 한글처럼 — 더 넣은 기능 =================
    const mm2hu = (mm) => Math.round((mm || 0) * 7200 / 25.4);   // 1mm = 283.46 HWPUNIT
    const hu2mm = (hu) => Math.round((hu || 0) * 2540 / 7200) / 100;
    const refresh = (msg) => { ctrlCache.fill(null); tblCache.fill(null); renderAll(); fixPos(); if (pos) showCaret(false); if (selObj) showObj(); dirty(); if (msg) status(msg); };
    // 한 번의 편집: 스냅샷 → fn → (ok:false 이면 실패) → 다시 그리기
    const act = (kind, fail, fn, okMsg) => {
      if (VO) { status(VO_MSG); return false; }   // 보기 전용: 어떤 편집도 하지 않는다(마지막 방어선)
      snap(kind);
      try { const r = fn(); const j = typeof r === "string" ? J(r) : null; if (j && j.ok === false) throw new Error(j.error || j.message || j.reason || "못 함"); }
      catch (e) { status(fail + ": " + (e.message || e)); return false; }
      refresh(okMsg); return true;
    };
    const bodyPara = () => (pos ? (isCell(pos) ? pos.ppi : pos.para) : 0);
    const place3 = (p) => ({ section: p.sec, para: isCell(p) ? p.ppi : p.para, cellPath: isCell(p) ? p.path.map((c) => [c.controlIndex, c.cellIndex, c.cellParaIndex]) : [] });
    const BORDER_TYPES = [[0, "없음"], [1, "실선"], [2, "파선"], [3, "점선"], [4, "일점 쇄선"], [5, "이점 쇄선"], [8, "이중 실선"], [9, "얇고 굵은 이중선"], [11, "삼중선"]];
    const SEP_TYPES = [[0, "없음"], [1, "실선"], [2, "파선"], [3, "점선"], [4, "일점 쇄선"], [5, "이점 쇄선"], [6, "긴 파선"]];
    const hexOfBgr = (n) => "#" + [n & 0xff, (n >> 8) & 0xff, (n >> 16) & 0xff].map((x) => x.toString(16).padStart(2, "0")).join("");
    const BORDER_WIDTHS = [[0, "0.1mm"], [1, "0.12mm"], [2, "0.15mm"], [3, "0.2mm"], [4, "0.25mm"], [5, "0.3mm"], [6, "0.4mm"], [7, "0.5mm"], [8, "0.6mm"], [9, "0.7mm"], [10, "1.0mm"], [11, "1.5mm"], [12, "2.0mm"], [13, "3.0mm"]];
    const opts = (list) => list.map(([v, t]) => [String(v), t]);

    // ---------- 차트 개체 (hwpx: 저장 파일 수준으로 진짜 차트를 넣는다) ----------
    const CHART_NS = "http://www.hancom.co.kr/hwpml/2016/ooxmlchart";
    const zipLibs = async () => { await Fx.script("jszip.min.js"); await Fx.script("xlsx.full.min.js"); await Fx.script("fxchart.js"); };
    // 한컴 차트 OLE 대체본: OOXMLChartContents 스트림 하나를 든 CFB
    // hwpx 의 OLE BinData 는 한글(·rhwp)과 같이 앞에 4바이트 길이를 붙인다
    // 루트 CLSID 는 한컴 차트 OLE 실물과 같은 {4C3DA137-DC90-47B9-9BED-59DAE352A280}.
    // SheetJS 는 파일 끝 너머 FAT 칸을 ENDOFCHAIN 으로 채워 엄격한 CFB 읽개(rhwp 의 cfb)가 거부하므로 FREE 로 고친다.
    const CHART_CLSID = "37a13d4c90dcb9479bed59dae352a280";
    const cfbFixFat = (c) => {
      const v = new DataView(c.buffer, c.byteOffset, c.byteLength), ss = 1 << v.getUint16(0x1e, true), nsec = Math.floor((c.length - ss) / ss), per = ss >> 2;
      const fats = []; for (let i = 0; i < Math.min(109, v.getUint32(0x2c, true)); i++) fats.push(v.getUint32(0x4c + i * 4, true));
      fats.forEach((s, k) => { for (let j = 0; j < per; j++) { const idx = k * per + j, at = ss + s * ss + j * 4; if (idx >= nsec && at + 4 <= c.length) v.setUint32(at, 0xffffffff, true); } });
      return c;
    };
    // 미리보기 \u0002OlePres000: 한컴 차트 실물과 같은 꼴 — CF_METAFILEPICT(3) 머리 40바이트 + WMF(창 원점·크기 + StretchDIB 24비트)
    const olePres = async (spec, wpx, hpx) => {
      wpx = Math.max(16, Math.round(wpx || 400)); hpx = Math.max(16, Math.round(hpx || 240));
      const img = new Image(); img.src = await FxChart.toPng(spec, wpx, hpx); await img.decode();
      const cv = document.createElement("canvas"); cv.width = wpx; cv.height = hpx; const g = cv.getContext("2d");
      g.fillStyle = "#fff"; g.fillRect(0, 0, wpx, hpx); g.drawImage(img, 0, 0, wpx, hpx);
      const px = g.getImageData(0, 0, wpx, hpx).data, row = (wpx * 3 + 3) & ~3, dib = new Uint8Array(40 + row * hpx), dd = new DataView(dib.buffer);
      dd.setUint32(0, 40, true); dd.setInt32(4, wpx, true); dd.setInt32(8, hpx, true); dd.setUint16(12, 1, true); dd.setUint16(14, 24, true); dd.setUint32(20, row * hpx, true);
      for (let y = 0; y < hpx; y++) { const sy = hpx - 1 - y; for (let x = 0; x < wpx; x++) { const o = 40 + y * row + x * 3, i = (sy * wpx + x) * 4; dib[o] = px[i + 2]; dib[o + 1] = px[i + 1]; dib[o + 2] = px[i]; } }
      const sdib = 28 + dib.length, wmfLen = 18 + 8 + 10 + 10 + sdib + 6, out = new Uint8Array(40 + wmfLen), v = new DataView(out.buffer); let p = 0;
      const u16 = (x) => { v.setUint16(p, x & 0xffff, true); p += 2; }, u32 = (x) => { v.setUint32(p, x >>> 0, true); p += 4; };
      u32(0xffffffff); u32(3); u32(4); u32(1); u32(0xffffffff); u32(0); u32(0); u32(wpx); u32(hpx); u32(wmfLen);   // OLE 표현 머리
      u16(1); u16(9); u16(0x0300); u32(wmfLen / 2); u16(0); u32(sdib / 2); u16(0);                                  // WMF 머리
      u32(4); u16(0x0103); u16(8);                                                                                  // SETMAPMODE(MM_ANISOTROPIC) — 한컴 실물과 같이
      u32(5); u16(0x020b); u16(0); u16(0);                                                                          // SETWINDOWORG
      u32(5); u16(0x020c); u16(hpx); u16(wpx);                                                                      // SETWINDOWEXT
      u32(sdib / 2); u16(0x0f43); u32(0x00cc0020); u16(0); u16(hpx); u16(wpx); u16(0); u16(0); u16(hpx); u16(wpx); u16(0); u16(0);   // STRETCHDIB
      out.set(dib, p); p += dib.length;
      u32(3); u16(0);                                                                                               // EOF
      return out;
    };
    // SheetJS 는 쓸 때 늘 「\x01Sh33tJ5」 스트림을 끼운다 → 그 자리에 미리보기를 담아 쓰고 디렉터리 이름만
    // 「\x02OlePres000」 으로 바꾼다(이름 길이 8→11, 형제 OOXMLChartContents(18)보다 짧아 트리 순서 그대로).
    // 그래서 한컴 실물처럼 스트림은 OlePres000 · OOXMLChartContents 둘뿐이다.
    const renameSeed = (o) => {
      const pat = [1, 0, 83, 0, 104, 0, 51, 0, 51, 0, 116, 0, 74, 0, 53, 0, 0, 0], nm = "\u0002OlePres000";
      for (let p = 512; p + 128 <= o.length; p += 128) if (pat.every((b, i) => o[p + i] === b)) { o.fill(0, p, p + 64); for (let i = 0; i < nm.length; i++) o[p + 2 * i] = nm.charCodeAt(i); o[p + 64] = (nm.length + 1) * 2; o[p + 65] = 0; return o; }
      return o;
    };
    const chartCfb = (xml, pres) => {
      const cfb = XLSX.CFB.utils.cfb_new(); cfb.FileIndex[0].clsid = CHART_CLSID;
      if (pres) XLSX.CFB.utils.cfb_add(cfb, "/\u0001Sh33tJ5", pres);
      XLSX.CFB.utils.cfb_add(cfb, "/OOXMLChartContents", new TextEncoder().encode(xml));
      let c = cfbFixFat(new Uint8Array(XLSX.CFB.write(cfb, { type: "array" }))); if (pres) c = renameSeed(c);
      const o = new Uint8Array(c.length + 4); new DataView(o.buffer).setUint32(0, c.length, true); o.set(c, 4); return o;
    };
    const cfbBody = (b) => (b[0] === 0xd0 && b[1] === 0xcf ? b : b.subarray(4));
    const sectionFiles = (zip) => Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/.test(n)).sort((a, b) => +a.match(/\d+/)[0] - +b.match(/\d+/)[0]);
    const zipOut = async (zip) => {
      const mt = zip.file("mimetype"); if (mt) zip.file("mimetype", await mt.async("string"), { compression: "STORE" });
      return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/hwp+zip" });
    };
    const RENDER_ID = '<hp:renderingInfo><hc:transMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/><hc:scaMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/><hc:rotMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/></hp:renderingInfo>';
    // 자리 표시 그림(설명 = tag)을 한컴과 같은 꼴 <hp:switch>(case: hp:chart + Chart/chartN.xml, default: hp:ole + CFB 대체본)으로 바꾼다
    async function chartIntoHwpx(bytes, tag, xml, w, h, pres) {
      const zip = await JSZip.loadAsync(bytes);
      let hpf = await zip.file("Contents/content.hpf").async("string");
      let n = 1; while (zip.file(`Chart/chart${n}.xml`)) n++;
      let oid = "ole" + n; while (hpf.includes(`id="${oid}"`)) oid += "x";
      for (const name of sectionFiles(zip)) {
        let sec = await zip.file(name).async("string");
        const m = sec.match(new RegExp(`<hp:pic\\b[^>]*>(?:(?!<hp:pic\\b)[\\s\\S])*?<hp:shapeComment>${tag}</hp:shapeComment></hp:pic>`)); if (!m) continue;
        const pic = m[0], attrs = pic.match(/^<hp:pic\b([^>]*)>/)[1], img = (pic.match(/binaryItemIDRef="([^"]+)"/) || [])[1];
        const common = (attrs.match(/\b(id|zOrder|numberingType|textWrap|textFlow|lock|dropcapstyle)="[^"]*"/g) || []).join(" ").replace(/textWrap="[^"]*"/, 'textWrap="TOP_AND_BOTTOM"');
        const tail = `<hp:sz width="${w}" widthRelTo="ABSOLUTE" height="${h}" heightRelTo="ABSOLUTE" protect="0"/><hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/><hp:outMargin left="0" right="0" top="0" bottom="0"/>`;
        const chart = `<hp:chart ${common} chartIDRef="Chart/chart${n}.xml">${tail}</hp:chart>`;
        const ole = `<hp:ole ${common} href="" groupLevel="0" instid="0" objectType="EMBEDDED" binaryItemIDRef="${oid}" hasMoniker="0" drawAspect="CONTENT" eqBaseLine="0"><hp:offset x="0" y="0"/><hp:orgSz width="${w}" height="${h}"/><hp:curSz width="${w}" height="${h}"/><hp:flip horizontal="0" vertical="0"/><hp:rotationInfo angle="0" centerX="${w >> 1}" centerY="${h >> 1}" rotateimage="1"/>${RENDER_ID}<hc:extent x="${w}" y="${h}"/><hp:lineShape color="#000000" width="0" style="NONE" endCap="FLAT" headStyle="NORMAL" tailStyle="NORMAL" headfill="1" tailfill="1" headSz="MEDIUM_MEDIUM" tailSz="MEDIUM_MEDIUM" outlineStyle="NORMAL" alpha="0"/>${tail}</hp:ole>`;
        zip.file(name, sec.replace(pic, `<hp:switch><hp:case hp:required-namespace="${CHART_NS}">${chart}</hp:case><hp:default>${ole}</hp:default></hp:switch>`));
        if (img) hpf = hpf.replace(new RegExp(`<opf:item id="${img}" href="([^"]+)"[^>]*/>`), (mm, href) => { zip.remove(href); return ""; });
        zip.file(`Chart/chart${n}.xml`, xml); zip.file(`BinData/${oid}.ole`, chartCfb(xml, pres));
        if (!/xmlns:ooxmlchart=/.test(hpf)) hpf = hpf.replace("<opf:package ", `<opf:package xmlns:ooxmlchart="${CHART_NS}" `);
        hpf = hpf.replace("</opf:manifest>", `<opf:item id="chart${n}" href="Chart/chart${n}.xml" media-type="application/xml"/><opf:item id="${oid}" href="BinData/${oid}.ole" media-type="application/ole" isEmbeded="1"/></opf:manifest>`);
        zip.file("Contents/content.hpf", hpf);
        return zipOut(zip);
      }
      throw new Error("자리 표시 그림을 못 찾음");
    }
    // 문서 차례로 k 번째 차트의 Chart/chartN.xml 과(있으면) 대체 OLE 를 새 XML 로
    async function chartPart(zip, k) {
      let i = 0;
      for (const name of sectionFiles(zip)) {
        const sec = await zip.file(name).async("string"), re = /<hp:chart\b[^>]*chartIDRef="([^"]+)"[\s\S]*?<\/hp:chart>(\s*<\/hp:case>\s*<hp:default>[\s\S]*?binaryItemIDRef="([^"]+)")?/g;
        let m; while ((m = re.exec(sec))) { if (i++ === k) return { part: m[1].replace(/^\//, ""), ole: m[3] || null }; }
      }
      return null;
    }
    async function patchChartHwpx(bytes, k, xml, pres) {
      const zip = await JSZip.loadAsync(bytes), c = await chartPart(zip, k); if (!c) throw new Error("차트 부품을 못 찾음");
      zip.file(c.part, xml);
      if (c.ole) {
        const hpf = await zip.file("Contents/content.hpf").async("string"), href = (hpf.match(new RegExp(`<opf:item id="${c.ole}" href="([^"]+)"`)) || [])[1];
        const f = href && zip.file(href);
        if (f) { try { const cfb = XLSX.CFB.read(cfbBody(await f.async("uint8array")), { type: "array" }); const names = cfb.FullPaths.filter((p) => !p.endsWith("/")); if (names.some((x) => /OOXMLChartContents$/.test(x)) && names.every((x) => /OOXMLChartContents$|OlePres000$|Sh33tJ5$/.test(x))) zip.file(href, chartCfb(xml, pres)); } catch {} }
      }
      return zipOut(zip);
    }
    const chartOrdinal = (ch) => { let list = []; try { list = J(doc.listCharts()) || []; } catch {} list.sort((a, b) => a.section - b.section || a.paragraph - b.paragraph || a.control - b.control); return list.findIndex((x) => x.index === ch.index); };
    const plotSpec = (p) => /pie/i.test(p) ? { type: "pie" } : /doughnut/i.test(p) ? { type: "doughnut" } : /line/i.test(p) ? { type: "line" } : /area/i.test(p) ? { type: "area" } : /scatter/i.test(p) ? { type: "scatter" } : { type: "bar", barDir: /bar/i.test(p) && !/col/i.test(p) && /hor/i.test(p) ? "bar" : "col", grouping: "clustered" };
    // 두 번 눌러 고치기: 종류·제목·데이터(공용 차트 창). hwpx 는 파일 수준, hwp 는 엔진의 차트 XML 교체
    const chartDlg = async (ch) => {
      if (VO) { status(VO_MSG); return; }
      let d = null; try { d = J(doc.getChartDataByIndex(ch.index)); } catch (e) { status("차트 데이터를 못 읽음: " + e.message); return; }
      if (!d || !d.ok) { status("차트 데이터를 못 읽음"); return; }
      const zipped = ext === "hwpx", full = zipped || typeof doc.getChartXmlByIndex === "function";
      if (zipped) await zipLibs(); else await Fx.script("fxchart.js");
      let base = { ...plotSpec(d.plot || ""), series: d.series.map((x) => ({ name: x.name, categories: d.labels.map(String), values: x.values.map(Number) })) };
      const k = chartOrdinal(ch);
      if (!zipped && full) { try { const sp = FxChart.parse(doc.getChartXmlByIndex(ch.index)); if (sp && sp.series && sp.series.length) base = sp; } catch (e) { L("차트 XML 못 읽음 " + e.message); } }
      if (zipped) { try { const zip = await JSZip.loadAsync(doc.exportHwpx()), c = await chartPart(zip, k); const f = c && zip.file(c.part); if (f) { const sp = FxChart.parse(await f.async("string")); if (sp && sp.series && sp.series.length) base = sp; } } catch (e) { L("차트 XML 못 읽음 " + e.message); } }
      const spec = await FxChart.editDialog(base, { title: full ? "차트 고치기" : "차트 데이터", dataOnly: !full });
      if (!spec) return;
      // 미리보기(OlePres000)는 개체 크기대로 새로 그린다
      let bw = 400, bh = 240; try { for (let i = 0; i < doc.pageCount(); i++) { const o = (J(doc.getPageControlLayout(i)).controls || []).find((x) => x.type === "ole" && x.paraIdx === ch.paragraph && x.controlIdx === ch.control); if (o) { bw = o.w; bh = o.h; break; } } } catch {}
      let pres = null; try { pres = await olePres(spec, bw, bh); } catch (e) { L("차트 미리보기 못 그림 " + e.message); }
      const same = !full || (spec.type === base.type && (spec.title || "") === (base.title || "") && (spec.barDir || "") === (base.barDir || "") && (spec.grouping || "") === (base.grouping || ""));
      if (same) {
        const labels = spec.series[0] ? spec.series[0].categories : [];
        const series = spec.series.map((x) => ({ name: x.name, values: x.values.map((v) => (v == null || isNaN(v) ? "" : String(v))) }));
        const id = doc.saveSnapshot();
        let r = null; try { r = J(doc.setChartDataByIndex(ch.index, JSON.stringify({ labels, series }))); } catch (e) { r = { ok: false, invalid: [{ message: e.message }] }; }
        if (r && r.ok) {
          if (pres && typeof doc.setChartXmlByIndex === "function") { try { doc.setChartXmlByIndex(ch.index, doc.getChartXmlByIndex(ch.index), pres); } catch (e) { L("차트 미리보기 못 바꿈 " + e.message); } }
          undo.push({ id, pos: pos && { ...pos } }); redo.length = 0; refresh("차트 데이터를 바꿨습니다"); focusIme(); return;
        }
        try { doc.discardSnapshot(id); } catch {}
        if (!zipped) { const why = r && r.invalid && r.invalid[0] && r.invalid[0].message || "알 수 없음"; status("차트를 고치지 못함: " + why); L("차트 고치기 실패 " + JSON.stringify(r)); return; }
        L("rhwp 차트 고치기 거부 → 파일 수준으로 고침 " + JSON.stringify(r).slice(0, 200));
      }
      if (!zipped) {
        const id = doc.saveSnapshot(); let r = null;
        try { r = J(doc.setChartXmlByIndex(ch.index, FxChart.toXml(spec), pres || new Uint8Array(0))); } catch (e) { r = { ok: false, message: e.message || String(e) }; }
        if (r && r.ok) { undo.push({ id, pos: pos && { ...pos } }); redo.length = 0; refresh("차트를 바꿨습니다"); focusIme(); return; }
        try { doc.discardSnapshot(id); } catch {} status("차트를 고치지 못함: " + (r && r.message || "알 수 없음")); return;
      }
      try { const before = curBytes(), patched = await patchChartHwpx(before, k, FxChart.toXml(spec), pres); snapBytes(before); swapDoc(patched); }
      catch (e) { status("차트를 고치지 못함: " + e.message); return; }
      refresh("차트를 바꿨습니다"); focusIme();
    };
    // 차트 데이터로 쓸 표 값: 칸 블록이 2칸 이상이면 그 범위, 아니면 캐럿이 든 표 전체. 2줄×2칸이 안 되면 null(보기 데이터)
    const chartTableRows = () => {
      if (!isCell(pos) && !cellSel) return null;
      try {
        const base = cellSel || { sec: pos.sec, ppi: pos.ppi, path: pos.path };
        let r;
        if (cellSel && (cellSel.r2 > cellSel.r1 || cellSel.c2 > cellSel.c1)) r = { ...cellSel };
        else { const d = J(doc.getTableDimensionsByPath(base.sec, base.ppi, JSON.stringify(base.path))); r = { sec: base.sec, ppi: base.ppi, path: base.path, r1: 0, c1: 0, r2: d.rowCount - 1, c2: d.colCount - 1 }; }
        const rows = cellGrid(r).map((l) => l.map((x) => (x && x.own ? cellText(r, x.c.i).replace(/\s+/g, " ").trim() : "")));
        if (rows.length < 2 || rows[0].length < 2) return null;
        return { rows, r };
      } catch (e) { L("표 값 읽기 실패 " + e.message); return null; }
    };
    const insertChart = async () => {
      if (!pos) return;
      await Fx.script("fxchart.js");
      const hwpx = ext === "hwpx";
      // 표 안이면 그 표 값(칸 블록이 여러 칸이면 그 범위, 아니면 표 전체)을 차트 데이터로 미리 채운다
      const tv = chartTableRows();
      const spec = await FxChart.editDialog(tv ? FxChart.fromTable(tv.rows) : null, { title: "차트 넣기" }); if (!spec) return;
      const url = await FxChart.toPng(spec, 480, 288);
      const bin = atob(url.split(",")[1]), u8 = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
      await zipLibs();
      const before = curBytes(), tag = "FXCHART" + Date.now().toString(36);
      // 표에서 만든 차트는 칸 안이 아니라 (바깥) 표 바로 아래 새 문단에 넣는다
      if (tv && isCell(pos)) {
        try {
          const sec = pos.sec, ppi = pos.ppi;
          dropObj(); cellSel = null; anchor = null;
          pos = { sec, para: ppi, off: doc.getParagraphLength(sec, ppi) }; splitHere();
        } catch (e) { L("차트 자리(표 아래) 못 만듦 " + e.message); }
      }
      const w = Math.min(pageContentW(), 30000), h = Math.round(w * 0.6), cellAt = isCell(pos) ? P(pos) : "", sec = pos.sec;
      dropObj(); delSel();
      try {
        const opt = { sectionIdx: pos.sec, paraIdx: bodyPara(), charOffset: pos.off, width: w, height: h, naturalWidthPx: 480, naturalHeightPx: 288, extension: "png", description: tag };
        if (cellAt) opt.cellPath = cellAt;
        const r = J(doc.insertPictureEx(JSON.stringify(opt), u8)); if (!r || !r.ok) throw new Error("자리 표시를 못 넣음");
        if (hwpx) { const patched = await chartIntoHwpx(doc.exportHwpx(), tag, FxChart.toXml(spec), w, h, await olePres(spec, w / 75, h / 75)); snapBytes(before); swapDoc(patched); }
        else {
          // hwp: 자리 표시 그림을 엔진에서 한컴 차트 OLE(OOXMLChartContents 를 든 CFB)로 바꾼다
          const cfb = chartCfb(FxChart.toXml(spec), await olePres(spec, w / 75, h / 75)); let c = null;
          if (!cellAt) { try { doc.setPictureProperties(sec, r.paraIdx, r.controlIdx, JSON.stringify({ treatAsChar: true })); } catch (e) { L("차트 자리 인라인 실패 " + e.message); } }
          if (cellAt) { try { c = J(doc.convertPictureToChartOle(sec, r.paraIdx, cellAt, r.controlIdx, cfb)); } catch {} }
          if (!c || !c.ok) c = J(doc.convertPictureToChartOle(sec, r.paraIdx, "", r.controlIdx, cfb));
          if (!c || !c.ok) throw new Error("차트 개체로 못 바꿈");
          snapBytes(before);
        }
      } catch (e) { swapDoc(before); refresh(); status("차트 넣기 실패: " + e.message); return; }
      refresh("차트를 넣었습니다 — 두 번 눌러 데이터·종류·제목을 고칩니다"); focusIme();
    };

    // ---------- 도형 (FxShape 의 모양을 다각형으로) ----------
    const polyPoints = (prst, W, H) => {
      let pts = [];
      if (/Callout$/.test(prst)) {   // 말풍선: 사각형 + 아래 꼬리 하나의 다각형
        const tx = W * 0.29, ty = H * 1.25, c = W * 0.29, d = W * 0.08;
        pts = [[0, 0], [W, 0], [W, H], [c + d, H], [tx, ty], [c - d, H], [0, H]];
      } else {
        const dd = FxShape.path(prst, W, H, null);
        if (/^[MLHVZ\d\s.,eE+-]+$/.test(dd) && (dd.match(/M/g) || []).length === 1) {
          const tok = dd.match(/[MLHVZ]|-?[\d.]+(?:e[-+]?\d+)?/gi); let cmd = null, x = 0, y = 0;
          for (let i = 0; i < tok.length;) {
            const t = tok[i]; if (/^[MLHVZ]$/i.test(t)) { cmd = t.toUpperCase(); i++; continue; }
            if (cmd === "M" || cmd === "L") { x = +tok[i]; y = +tok[i + 1]; i += 2; } else if (cmd === "H") x = +tok[i++]; else if (cmd === "V") y = +tok[i++]; else { i++; continue; }
            pts.push([x, y]);
          }
        } else {   // 곡선 → 촘촘히 따기
          const NS = "http://www.w3.org/2000/svg", sv = document.createElementNS(NS, "svg"), pa = document.createElementNS(NS, "path");
          pa.setAttribute("d", dd.split(/(?=M)/)[0]); sv.append(pa); sv.style.cssText = "position:absolute;left:-9999px;width:1px;height:1px"; document.body.append(sv);
          const L2 = pa.getTotalLength(); for (let i = 0; i < 72; i++) { const q = pa.getPointAtLength(L2 * i / 72); pts.push([q.x, q.y]); }
          sv.remove();
        }
      }
      // 상자 [0,W]×[0,H] 에 맞추고 닫는다
      const xs = pts.map((p) => p[0]), ys = pts.map((p) => p[1]), x0 = Math.min(...xs), y0 = Math.min(...ys), sx = W / ((Math.max(...xs) - x0) || 1), sy = H / ((Math.max(...ys) - y0) || 1);
      const out = pts.map(([x, y]) => ({ x: Math.round((x - x0) * sx), y: Math.round((y - y0) * sy) }));
      if (out.length && (out[0].x !== out[out.length - 1].x || out[0].y !== out[out.length - 1].y)) out.push({ ...out[0] });
      return out;
    };
    const insertPrst = (prst) => {
      const W = 8504, H = 5669;
      if (prst === "rect") return insertShape("rectangle");
      if (prst === "roundRect") return insertShape("rectangle", { props: { roundRate: 20 } });
      if (prst === "ellipse") return insertShape("ellipse");
      if (prst === "line") return insertShape("line");
      if (prst === "arrowLine") return insertShape("line", { props: { arrowEnd: 1, arrowEndSize: 4 } });
      let pts; try { pts = polyPoints(prst, W, H); } catch (e) { status("모양 계산 실패: " + e.message); return; }
      insertShape("polygon", { w: W, h: H, create: { polygonPoints: pts }, props: { description: (FxShape.NAME[prst] || "다각형") + "입니다." } });
    };
    const ARROWS = [[0, "없음"], [1, "화살표"], [2, "창 모양"], [3, "오목 화살표"], [4, "속 빈 마름모"], [5, "속 빈 원"], [6, "속 빈 사각형"]];

    // ---------- 그림 효과 · 순서 ----------
    const PIC_LINES = [[0, "없음"], [1, "실선"], [2, "점선"], [3, "파선"], [4, "일점 쇄선"], [5, "이점 쇄선"]];
    const picFxDlg = () => {
      if (!selObj || selObj.type !== "image") { status("그림을 먼저 고르세요"); return; }
      const p = objGet(selObj) || {};
      dialog("그림 효과", [
        { key: "effect", label: "그림 효과", type: "select", options: [["RealPic", "원래 그림"], ["GrayScale", "회색조"], ["BlackWhite", "흑백"]], value: p.effect || "RealPic" },
        { key: "bright", label: "밝기(-100~100)", type: "number", value: p.brightness || 0, min: -100 },
        { key: "contrast", label: "대비(-100~100)", type: "number", value: p.contrast || 0, min: -100 },
        { key: "alpha", label: "투명도(%)", type: "number", value: p.transparency || 0, min: 0 },
        { type: "head", label: "자르기(mm)" },
        { key: "cl", label: "왼쪽", type: "number", value: hu2mm(p.cropLeft), step: 0.5, min: 0 },
        { key: "cr", label: "오른쪽", type: "number", value: hu2mm(p.cropRight), step: 0.5, min: 0 },
        { key: "ct", label: "위", type: "number", value: hu2mm(p.cropTop), step: 0.5, min: 0 },
        { key: "cb", label: "아래", type: "number", value: hu2mm(p.cropBottom), step: 0.5, min: 0 },
        { type: "head", label: "테두리" },
        { key: "lt", label: "선 종류", type: "select", options: opts(PIC_LINES), value: String(p.lineType != null ? p.lineType : (p.borderWidth ? 1 : 0)) },
        { key: "bw", label: "선 굵기(mm)", type: "number", value: hu2mm(p.borderWidth), step: 0.1, min: 0 },
        { key: "bc", label: "선 색", type: "color", value: hexOfBgr(p.borderColor || 0) },
      ], (v) => objEdit("picfx", (o) => objSet(o, { effect: v.effect, brightness: Math.max(-100, Math.min(100, v.bright | 0)), contrast: Math.max(-100, Math.min(100, v.contrast | 0)), transparency: Math.max(0, Math.min(100, v.alpha | 0)),
        cropLeft: mm2hu(v.cl), cropRight: mm2hu(v.cr), cropTop: mm2hu(v.ct), cropBottom: mm2hu(v.cb), borderWidth: mm2hu(v.bw), borderColor: bgr(v.bc), lineType: +v.lt })));
    };

    // ---------- 표: 속성 · 블록 계산 · 표↔글 · 표 안 표 ----------
    const cellPathOf = (r, i) => JSON.stringify([...r.path.slice(0, -1), { ...r.path[r.path.length - 1], cellIndex: i, cellParaIndex: 0 }]);
    // 표 r 의 칸 목록 [{ i, row, col, rowSpan, colSpan }]
    const cellsOf = (r) => {
      const out = []; let n = 0; try { n = J(doc.getTableDimensionsByPath(r.sec, r.ppi, JSON.stringify(r.path))).cellCount; } catch { return out; }
      for (let i = 0; i < Math.min(n, 4000); i++) { const c = J(doc.getCellInfoByPath(r.sec, r.ppi, cellPathOf(r, i))); if (c) out.push({ i, ...c }); }
      return out;
    };
    const inRange = (c, r) => !(c.row > r.r2 || c.row + c.rowSpan - 1 < r.r1 || c.col > r.c2 || c.col + c.colSpan - 1 < r.c1);
    const cellText = (r, i) => {
      const pj = cellPathOf(r, i), out = [];
      try { const n = doc.getCellParagraphCountByPath(r.sec, r.ppi, pj); for (let k = 0; k < n; k++) { const q = JSON.stringify([...J(pj).slice(0, -1), { ...J(pj).at(-1), cellParaIndex: k }]); out.push(doc.getTextInCellByPath(r.sec, r.ppi, q, 0, doc.getCellParagraphLengthByPath(r.sec, r.ppi, q))); } } catch {}
      return out.join("\n");
    };
    const setCellText = (r, i, text) => {
      const pj = cellPathOf(r, i), base = J(pj);
      const n = doc.getCellParagraphCountByPath(r.sec, r.ppi, pj);
      for (let k = n - 1; k >= 1; k--) { const q = JSON.stringify([...base.slice(0, -1), { ...base.at(-1), cellParaIndex: k }]); const len = doc.getCellParagraphLengthByPath(r.sec, r.ppi, q); if (len) doc.deleteTextInCellByPath(r.sec, r.ppi, q, 0, len); doc.mergeParagraphInCellByPath(r.sec, r.ppi, q); }
      const len0 = doc.getCellParagraphLengthByPath(r.sec, r.ppi, pj); if (len0) doc.deleteTextInCellByPath(r.sec, r.ppi, pj, 0, len0);
      if (text) doc.insertTextInCellByPath(r.sec, r.ppi, pj, 0, text);
    };
    const tableRange = () => { const r = cellRange(); if (!r) status("표 칸 안에 캐럿을 두세요"); return r; };
    // 표·칸 속성 (Hancom: 표/셀 속성, 칸 블록에서 L)
    const tablePropsDlg = () => {
      const r = tableRange(); if (!r) return;
      const cells = cellsOf(r).filter((c) => inRange(c, r)); if (!cells.length) return;
      let cp = {}; try { cp = J(doc.getCellPropertiesByPath(r.sec, r.ppi, cellPathOf(r, cells[0].i), cells[0].i)) || {}; } catch {}
      let tp = {}; try { tp = J(doc.getTablePropertiesByPath(r.sec, r.ppi, JSON.stringify(r.path))) || {}; } catch {}
      const b = cp.borderLeft || { type: 1, width: 1, color: "#000000" };
      const diag = cp.diagonalSlash && cp.diagonalBackSlash ? "x" : cp.diagonalSlash ? "slash" : cp.diagonalBackSlash ? "back" : "none";
      dialog(`표/셀 속성 — 고른 칸 ${cells.length}개`, [
        { type: "head", label: "칸 크기(mm, 비우면 그대로)" },
        { key: "w", label: "너비", type: "number", value: "", step: 0.5, min: 1 },
        { key: "h", label: "높이", type: "number", value: "", step: 0.5, min: 1 },
        { type: "head", label: "칸 안 여백(mm)" },
        { key: "pl", label: "왼쪽", type: "number", value: hu2mm(cp.paddingLeft), step: 0.1, min: 0 },
        { key: "pr", label: "오른쪽", type: "number", value: hu2mm(cp.paddingRight), step: 0.1, min: 0 },
        { key: "pt", label: "위", type: "number", value: hu2mm(cp.paddingTop), step: 0.1, min: 0 },
        { key: "pb", label: "아래", type: "number", value: hu2mm(cp.paddingBottom), step: 0.1, min: 0 },
        { key: "va", label: "세로 정렬", type: "select", options: [["0", "위"], ["1", "가운데"], ["2", "아래"]], value: String(cp.verticalAlign ?? 1) },
        { type: "head", label: "테두리" },
        { key: "bwhere", label: "적용", type: "select", options: [["keep", "바꾸지 않음"], ["all", "모두"], ["outer", "바깥쪽만"], ["inner", "안쪽만"]], value: "keep" },
        { key: "btype", label: "종류", type: "select", options: opts(BORDER_TYPES), value: String(b.type ?? 1) },
        { key: "bwidth", label: "굵기", type: "select", options: opts(BORDER_WIDTHS), value: String(b.width ?? 1) },
        { key: "bcolor", label: "색", type: "color", value: b.color || "#000000" },
        { key: "diag", label: "대각선", type: "select", options: [["none", "없음"], ["back", "╲ (왼쪽 위→오른쪽 아래)"], ["slash", "╱ (오른쪽 위→왼쪽 아래)"], ["x", "╳ (둘 다)"]], value: diag },
        { key: "fill", label: "배경색 넣기", type: "check", value: cp.fillType === "solid" },
        { key: "fc", label: "배경색", type: "color", value: cp.fillType === "solid" ? cp.fillColor : "#ffffff" },
        { type: "head", label: "표 전체" },
        { key: "rep", label: "제목 줄 반복", type: "check", value: !!tp.repeatHeader },
        { key: "om", label: "바깥 여백(mm)", type: "number", value: hu2mm(tp.outerLeft), step: 0.5, min: 0 },
      ], (v) => {
        snap("tableprops");
        try {
          const pj = JSON.stringify(r.path), bd = { type: +v.btype, width: +v.bwidth, color: v.bcolor };
          const none = { type: 0, width: 0, color: v.bcolor };
          for (const c of cells) {
            const props = { paddingLeft: mm2hu(v.pl), paddingRight: mm2hu(v.pr), paddingTop: mm2hu(v.pt), paddingBottom: mm2hu(v.pb), verticalAlign: +v.va,
              diagonalSlash: v.diag === "slash" || v.diag === "x" ? 1 : 0, diagonalBackSlash: v.diag === "back" || v.diag === "x" ? 1 : 0, diagonalLine: 1, diagonalWidth: +v.bwidth, diagonalColor: v.bcolor };
            if (v.fill) { props.fillType = "solid"; props.fillColor = v.fc; } else props.fillType = "none";
            if (v.bwhere !== "keep") {
              const edge = { borderLeft: c.col <= r.c1, borderRight: c.col + c.colSpan - 1 >= r.c2, borderTop: c.row <= r.r1, borderBottom: c.row + c.rowSpan - 1 >= r.r2 };
              for (const k in edge) { if (v.bwhere === "all") props[k] = bd; else if (v.bwhere === "outer") { if (edge[k]) props[k] = bd; } else if (v.bwhere === "inner") { if (!edge[k]) props[k] = bd; } }
              if (+v.btype === 0) for (const k in edge) if (props[k]) props[k] = none;
            }
            const res = J(doc.setCellPropertiesByPath(r.sec, r.ppi, pj, c.i, JSON.stringify(props))); if (!res || !res.ok) throw new Error("칸 속성을 못 바꿈");
          }
          // 너비·높이는 한글처럼 고른 칸이 걸친 칸(세로줄)·줄 전체에 준다 — 줄마다 칸 경계가 어긋나지 않게
          if (v.w > 0 || v.h > 0) for (const c of cellsOf(r)) {
            const sz = {};
            if (v.w > 0 && c.col >= r.c1 && c.col + c.colSpan - 1 <= r.c2) sz.width = mm2hu(v.w) * c.colSpan;
            if (v.h > 0 && c.row >= r.r1 && c.row + c.rowSpan - 1 <= r.r2) sz.height = mm2hu(v.h) * c.rowSpan;
            if (Object.keys(sz).length) doc.setCellPropertiesByPath(r.sec, r.ppi, pj, c.i, JSON.stringify(sz));
          }
          doc.setTablePropertiesByPath(r.sec, r.ppi, pj, JSON.stringify({ repeatHeader: !!v.rep, outerLeft: mm2hu(v.om), outerRight: mm2hu(v.om), outerTop: mm2hu(v.om), outerBottom: mm2hu(v.om) }));
        } catch (e) { status("표 속성 실패: " + e.message); return; }
        const keep = cellSel; refresh("표/셀 속성을 바꿨습니다"); cellSel = keep && { ...keep, boxes: keep.boxes }; showCaret(false);
      });
    };
    // 블록 합계·평균·곱 — 블록 맨 아래 줄이 비었으면 거기에, 아니면 아래에 줄을 넣어 칸마다 계산
    const num = (t) => { const s = String(t).replace(/[,\s원%]/g, ""); return s !== "" && !isNaN(+s) ? +s : null; };
    const fmtNum = (x) => (+x.toFixed(4)).toLocaleString("en-US", { maximumFractionDigits: 4 });
    const blockCalc = (kind) => {
      const r = tableRange(); if (!r) return;
      if (r.r1 === r.r2 && r.c1 === r.c2) { status("계산할 칸들을 칸 블록으로 고르세요(F5 · Shift+누름)"); return; }
      snap("calc");
      try {
        let cells = cellsOf(r);
        const at = (row, col) => cells.find((c) => c.row === row && c.col === col);
        const lastEmpty = r.r2 > r.r1 && cells.filter((c) => c.row === r.r2 && c.col >= r.c1 && c.col <= r.c2).every((c) => !cellText(r, c.i).trim());
        let target = r.r2, top = r.r1, bot = lastEmpty ? r.r2 - 1 : r.r2;
        if (!lastEmpty) { doc.insertTableRowByPath(r.sec, r.ppi, JSON.stringify(r.path), r.r2, true); target = r.r2 + 1; cells = cellsOf(r); }
        let n = 0;
        for (let col = r.c1; col <= r.c2; col++) {
          const vals = []; for (let row = top; row <= bot; row++) { const c = at(row, col); if (c) { const x = num(cellText(r, c.i)); if (x != null) vals.push(x); } }
          const t = at(target, col); if (!t || !vals.length) continue;
          const res = kind === "sum" ? vals.reduce((a, b) => a + b, 0) : kind === "avg" ? vals.reduce((a, b) => a + b, 0) / vals.length : vals.reduce((a, b) => a * b, 1);
          setCellText(r, t.i, fmtNum(res)); n++;
        }
        if (!n) throw new Error("숫자가 든 칸이 없습니다");
      } catch (e) { status("블록 계산 실패: " + e.message); return; }
      cellSel = null; refresh({ sum: "블록 합계", avg: "블록 평균", prod: "블록 곱" }[kind] + "를 넣었습니다");
    };
    // 계산식(캐럿 칸에 =SUM(A1:A3) 등) — 바깥 표만
    const formulaDlg = () => {
      const c = cellCtx(); if (!c) { status("표 칸 안에 캐럿을 두세요"); return; }
      if (pos.path.length > 1) { status("표 안의 표에는 계산식을 못 넣습니다"); return; }
      dialog("계산식", [{ key: "f", label: "계산식 (예: =SUM(A1:A3), =AVG(B2:B4))", type: "text", value: "=SUM(" + String.fromCharCode(65 + c.col) + "1:" + String.fromCharCode(65 + c.col) + Math.max(1, c.row) + ")" }], (v) => {
        act("formula", "계산식 실패", () => { const r = J(doc.evaluateTableFormula(pos.sec, pos.ppi, pos.path[0].controlIndex, c.row, c.col, v.f, true)); if (!r || !r.ok) throw new Error((r && r.error) || "계산 못 함"); return null; }, "계산 결과를 넣었습니다");
      });
    };
    const tableToText = () => {
      if (!isCell(pos)) { status("표 칸 안에 캐럿을 두세요"); return; }
      if (pos.path.length > 1) { status("표 안의 표는 글로 바꿀 수 없습니다(바깥 표만)"); return; }
      const r = { sec: pos.sec, ppi: pos.ppi, path: pos.path };
      const cells = cellsOf(r), rows = {};
      for (const c of cells) (rows[c.row] = rows[c.row] || []).push(c);
      const lines = Object.keys(rows).sort((a, b) => a - b).map((k) => rows[k].sort((a, b) => a.col - b.col).map((c) => cellText(r, c.i).replace(/\n/g, " ")).join("\t"));
      act("table2text", "표를 글로 바꾸기 실패", () => {
        doc.deleteTableControl(r.sec, r.ppi, r.path[0].controlIndex);
        pos = { sec: r.sec, para: Math.min(r.ppi, doc.getParagraphCount(r.sec) - 1), off: 0 }; anchor = null;
        pos = { ...pos, off: lenOf(pos) };
        if (pos.off > 0) splitHere();
        insertPlain(lines.join("\n"));
      }, `표를 글 ${lines.length}줄로 바꿨습니다(칸은 탭으로 나눔)`);
    };
    const textToTable = () => {
      const sr = selRange();
      if (!sr || isCell(sr[0])) { status("표로 바꿀 문단들을 본문에서 고르세요"); return; }
      dialog("글을 표로", [{ key: "sep", label: "칸 나누는 글자", type: "select", options: [["tab", "탭"], ["comma", "쉼표"], ["space", "빈칸"]], value: "tab" }], (v) => {
        const [a, b] = sr, lines = [];
        for (let i = a.para; i <= b.para; i++) lines.push(doc.getTextRange(a.sec, i, 0, doc.getParagraphLength(a.sec, i)));
        const re = v.sep === "comma" ? /\s*,\s*/ : v.sep === "space" ? /\s+/ : /\t/;
        const rows = lines.map((l) => l.split(re)), cols = Math.max(1, ...rows.map((x) => x.length));
        act("text2table", "글을 표로 바꾸기 실패", () => {
          doc.deleteRange(a.sec, a.para, 0, b.para, doc.getParagraphLength(a.sec, b.para));
          const t = J(doc.createTableEx(JSON.stringify({ sectionIdx: a.sec, paraIdx: a.para, charOffset: 0, rowCount: rows.length, colCount: cols, treatAsChar: false })));
          const r = { sec: a.sec, ppi: t.paraIdx, path: [{ controlIndex: t.controlIdx, cellIndex: 0, cellParaIndex: 0 }] };
          rows.forEach((cells, ri) => cells.forEach((tx, ci) => { if (tx) doc.insertTextInCellByPath(r.sec, r.ppi, cellPathOf(r, ri * cols + ci), 0, tx); }));
          pos = { ...r, path: r.path.map((c) => ({ ...c })), off: 0 }; anchor = null;
        }, `${rows.length}줄 × ${cols}칸 표로 바꿨습니다`);
      });
    };
    const cellEqual = (axis) => {
      const r = tableRange(); if (!r) return;
      if (r.path.length > 1) { status("표 안의 표는 아직 못 합니다"); return; }
      act("cellequal", "칸 크기 같게 실패", () => doc.equalizeTableCellSizes(r.sec, r.ppi, r.path[0].controlIndex, r.r1, r.c1, r.r2, r.c2, axis), axis === "width" ? "칸 너비를 같게 했습니다" : "칸 높이를 같게 했습니다");
    };
    const cellClear = () => {
      const r = tableRange(); if (!r) return;
      snap("cellclear");
      try { for (const c of cellsOf(r)) if (inRange(c, r)) setCellText(r, c.i, ""); } catch (e) { status("칸 지우기 실패: " + e.message); return; }
      const keep = cellSel; refresh("칸 내용을 지웠습니다"); cellSel = keep; showCaret(false);
    };

    // ---------- 머리말·꼬리말 · 쪽 번호 · 감추기 · 각주/미주 ----------
    const HF_KIND = [["0", "양 쪽"], ["2", "홀수 쪽"], ["1", "짝수 쪽"]];
    const hfText = (sec, isHeader, at) => { try { const c = J(doc.getHeaderFooter(sec, isHeader, at)); return c && c.exists ? (c.text || "").replace(/\u0015/g, "{쪽}").replace(/\u0016/g, "{전체}") : ""; } catch { return ""; } };
    // 여러 줄 · {쪽}/{전체} 자리 · 글자 크기 · 굵게 · 정렬
    const writeHf = (sec, isHeader, at, text, fmt) => {
      let cur = null; try { cur = J(doc.getHeaderFooter(sec, isHeader, at)); } catch {}
      if (cur && cur.exists) doc.deleteHeaderFooter(sec, isHeader, at);
      if (!text) return;
      doc.createHeaderFooter(sec, isHeader, at);
      const lines = text.replace(/\r\n?/g, "\n").split("\n");
      lines.forEach((ln, i) => {
        if (i > 0) doc.splitParagraphInHeaderFooter(sec, isHeader, at, i - 1, hfLen(sec, isHeader, at, i - 1));
        let off = 0;
        for (const part of ln.split(/(\{쪽\}|\{전체\})/)) {
          if (!part) continue;
          if (part === "{쪽}" || part === "{전체}") { doc.insertFieldInHf(sec, isHeader, at, i, off, part === "{쪽}" ? 1 : 2); off += 1; }
          else { doc.insertTextInHeaderFooter(sec, isHeader, at, i, off, part); off += part.length; }
        }
        if (fmt) {
          const n = hfLen(sec, isHeader, at, i);
          if (n) doc.applyCharFormatInHeaderFooter(sec, isHeader, at, i, 0, i, n, JSON.stringify(fmt.char));
          doc.applyParaFormatInHf(sec, isHeader, at, i, JSON.stringify({ alignment: fmt.align }));
        }
      });
    };
    const hfLen = (sec, isHeader, at, i) => { try { const c = J(doc.getHeaderFooter(sec, isHeader, at)); return ((c.text || "").split("\n")[i] || "").length; } catch { return 0; } };
    const hfFullDlg = (isHeader0 = true) => {
      const sec = pos ? pos.sec : 0;
      const fields = [
        { key: "which", label: "종류", type: "select", options: [["h", "머리말"], ["f", "꼬리말"]], value: isHeader0 ? "h" : "f", onChange: (i, ins) => { ins.text.value = hfText(sec, ins.which.value === "h", +ins.at.value); } },
        { key: "at", label: "쪽", type: "select", options: HF_KIND, value: "0", onChange: (i, ins) => { ins.text.value = hfText(sec, ins.which.value === "h", +ins.at.value); } },
        { key: "text", label: "내용 (여러 줄 · {쪽} 쪽 번호 · {전체} 전체 쪽 수 · 비우면 없앰)", type: "textarea", rows: 4, value: hfText(sec, isHeader0, 0) },
        { key: "align", label: "정렬", type: "select", options: [["left", "왼쪽"], ["center", "가운데"], ["right", "오른쪽"]], value: "center" },
        { key: "size", label: "글자 크기(pt)", type: "number", value: 9, step: 0.5, min: 1 },
        { key: "bold", label: "굵게", type: "check", value: false },
        { key: "color", label: "글자 색", type: "color", value: "#000000" },
      ];
      dialog("머리말/꼬리말", fields, (v) => {
        const isHeader = v.which === "h", at = +v.at, name = isHeader ? "머리말" : "꼬리말";
        act("hf", name + " 실패", () => writeHf(sec, isHeader, at, v.text.trim() ? v.text : "", { align: v.align, char: { fontSize: Math.round((v.size || 9) * 100), bold: !!v.bold, textColor: v.color } }),
          v.text.trim() ? `${name}(${HF_KIND.find((k) => k[0] === v.at)[1]})을 넣었습니다` : name + "을 없앴습니다");
      });
    };
    const PN_FMT = [["0", "1, 2, 3"], ["1", "①, ②, ③"], ["2", "I, II, III"], ["3", "i, ii, iii"], ["4", "A, B, C"], ["5", "a, b, c"], ["6", "Ⓐ, Ⓑ, Ⓒ"], ["7", "ⓐ, ⓑ, ⓒ"], ["8", "가, 나, 다"]];
    const hideDlg = () => {
      if (!pos) return;
      const sec = pos.sec, para = bodyPara();
      let h = {}; try { h = J(doc.getPageHide(sec, para)) || {}; } catch {}
      dialog("감추기 (이 쪽만)", [
        { type: "note", label: "캐럿이 있는 쪽에서 고른 것을 감춥니다." },
        { key: "hh", label: "머리말", type: "check", value: !!h.hideHeader }, { key: "hf", label: "꼬리말", type: "check", value: !!h.hideFooter },
        { key: "hm", label: "바탕쪽", type: "check", value: !!h.hideMasterPage }, { key: "hb", label: "쪽 테두리", type: "check", value: !!h.hideBorder },
        { key: "hfl", label: "쪽 배경", type: "check", value: !!h.hideFill }, { key: "hp", label: "쪽 번호", type: "check", value: !!h.hidePageNum },
      ], (v) => act("hide", "감추기 실패", () => doc.setPageHide(sec, para, v.hh, v.hf, v.hm, v.hb, v.hfl, v.hp), "감추기를 바꿨습니다"));
    };
    // 미주 · (칸 안) 각주 — 칸 안 주석 글은 FraxGen 패치 API insertTextInFootnoteByPath 로 쓴다
    // 새 주석 문단은 [번호 자리][빈칸] 두 글자로 시작한다 → 글은 그 뒤(2)에 넣어 한컴처럼 「1) 글」이 되게
    const NOTE_AT = 2;
    const noteIn = (isEnd) => {
      if (!pos) return;
      const name = isEnd ? "미주" : "각주";
      dialog(name + " 넣기", [{ key: "text", label: name + " 글자", type: "text", value: "" }], (v) => {
        if (isCell(pos)) {
          act("note", name + " 실패", () => {
            delSel();
            const at = { ...pos }, r = J(isEnd ? doc.insertEndnoteByPath(at.sec, at.ppi, P(at), at.off) : doc.insertFootnoteByPath(at.sec, at.ppi, P(at), at.off));
            if (r && r.ok === false) return r;
            if (v.text) {
              if (r && r.controlIdx != null) doc.insertTextInFootnoteByPath(at.sec, at.ppi, P(at), r.controlIdx, 0, NOTE_AT, v.text);
            }
            pos = { ...at, off: at.off + 1 };
          }, name + "를 넣었습니다");
          return;
        }
        act("note", name + " 실패", () => {
          delSel();
          const r = J(isEnd ? doc.insertEndnote(pos.sec, pos.para, pos.off) : doc.insertFootnote(pos.sec, pos.para, pos.off));
          if (v.text) doc.insertTextInFootnote(pos.sec, r.paraIdx ?? pos.para, r.controlIdx, 0, NOTE_AT, v.text);
          pos = { ...pos, off: pos.off + 1 };
        }, name + "를 넣었습니다");
      });
    };

    // ---------- 편집 용지(F7) · 다단 · 쪽 테두리/배경 · 구역/단 나누기 · 바탕쪽 ----------
    const PAPERS = [["A4", 210, 297], ["A3", 297, 420], ["A5", 148, 210], ["B4", 257, 364], ["B5", 182, 257], ["Letter", 215.9, 279.4], ["Legal", 215.9, 355.6]];
    const pageSetupDlg = () => {
      const sec = pos ? pos.sec : 0; let d = {}; try { d = J(doc.getPageDef(sec)) || {}; } catch {}
      const wmm = hu2mm(d.width), hmm = hu2mm(d.height);
      const cur = (PAPERS.find(([, w, h]) => Math.abs(w - wmm) < 1 && Math.abs(h - hmm) < 1) || ["custom"])[0];
      dialog("편집 용지", [
        { key: "paper", label: "용지 종류", type: "select", options: [...PAPERS.map(([n, w, h]) => [n, `${n} (${w}×${h}mm)`]), ["custom", "사용자 정의"]], value: cur,
          onChange: (i, ins) => { const p = PAPERS.find((x) => x[0] === i.value); if (p) { ins.w.value = p[1]; ins.h.value = p[2]; } } },
        { key: "w", label: "폭(mm)", type: "number", value: wmm, step: 0.1, min: 10 }, { key: "h", label: "길이(mm)", type: "number", value: hmm, step: 0.1, min: 10 },
        { key: "land", label: "용지 방향", type: "select", options: [["0", "세로"], ["1", "가로"]], value: d.landscape ? "1" : "0" },
        { key: "bind", label: "제본", type: "select", options: [["0", "한쪽"], ["1", "맞쪽"], ["2", "위로"]], value: String(d.binding || 0) },
        { type: "head", label: "용지 여백(mm)" },
        { key: "mt", label: "위쪽", type: "number", value: hu2mm(d.marginTop), step: 0.5, min: 0 }, { key: "mb", label: "아래쪽", type: "number", value: hu2mm(d.marginBottom), step: 0.5, min: 0 },
        { key: "ml", label: "왼쪽", type: "number", value: hu2mm(d.marginLeft), step: 0.5, min: 0 }, { key: "mr", label: "오른쪽", type: "number", value: hu2mm(d.marginRight), step: 0.5, min: 0 },
        { key: "mh", label: "머리말", type: "number", value: hu2mm(d.marginHeader), step: 0.5, min: 0 }, { key: "mf", label: "꼬리말", type: "number", value: hu2mm(d.marginFooter), step: 0.5, min: 0 },
        { key: "mg", label: "제본", type: "number", value: hu2mm(d.marginGutter), step: 0.5, min: 0 },
      ], (v) => act("pagedef", "편집 용지 실패", () => doc.setPageDef(sec, JSON.stringify({ width: mm2hu(v.w), height: mm2hu(v.h), landscape: v.land === "1", binding: +v.bind,
        marginTop: mm2hu(v.mt), marginBottom: mm2hu(v.mb), marginLeft: mm2hu(v.ml), marginRight: mm2hu(v.mr), marginHeader: mm2hu(v.mh), marginFooter: mm2hu(v.mf), marginGutter: mm2hu(v.mg) })), "편집 용지를 바꿨습니다"));
    };
    const columnsDlg = () => {
      const sec = pos ? pos.sec : 0; let c = {}; try { c = J(doc.getColumnDef(sec)) || {}; } catch {}
      dialog("단 설정", [
        { key: "n", label: "단 수", type: "number", value: c.columnCount || 1, min: 1 },
        { key: "type", label: "단 종류", type: "select", options: [["0", "일반 다단"], ["1", "배분 다단"], ["2", "평행 다단"]], value: String(c.columnType || 0) },
        { key: "same", label: "너비 같게", type: "check", value: c.sameWidth !== false },
        { key: "gap", label: "단 간격(mm)", type: "number", value: hu2mm(c.spacing || 1134), step: 0.5, min: 0 },
        { type: "head", label: "구분선" },
        { key: "st", label: "종류", type: "select", options: opts(SEP_TYPES), value: String(c.separatorType || 0) },
        { key: "sw", label: "굵기", type: "select", options: opts(BORDER_WIDTHS), value: String(c.separatorWidth || 0) },
        { key: "sc", label: "색", type: "color", value: hexOfBgr(c.separatorColor || 0) },
      ], (v) => act("columns", "단 설정 실패", () => {
        const r = doc.setColumnDef(sec, Math.max(1, Math.min(255, v.n | 0)), +v.type, v.same ? 1 : 0, mm2hu(v.gap));
        if (doc.setColumnSeparator) doc.setColumnSeparator(sec, +v.st, +v.sw, bgr(v.sc));
        return r;
      }, `${Math.max(1, v.n | 0)}단으로 바꿨습니다` + (+v.st ? " (구분선 넣음)" : "")));
    };
    const pageBorderDlg = () => {
      const sec = pos ? pos.sec : 0; let p = {}; try { p = J(doc.getPageBorderFill(sec)) || {}; } catch {}
      const b = p.borderLeft || { type: 0, width: 1, color: "#000000" };
      dialog("쪽 테두리/배경", [
        { key: "bt", label: "테두리 종류", type: "select", options: opts(BORDER_TYPES), value: String(b.type || 0) },
        { key: "bw", label: "굵기", type: "select", options: opts(BORDER_WIDTHS), value: String(b.width || 1) },
        { key: "bc", label: "색", type: "color", value: b.color || "#000000" },
        { key: "sp", label: "쪽 끝과 간격(mm)", type: "number", value: hu2mm(p.spacingLeft ?? 1417), step: 0.5, min: 0 },
        { key: "fill", label: "배경색 넣기", type: "check", value: p.fillType === "solid" },
        { key: "fc", label: "배경색", type: "color", value: p.fillType === "solid" ? p.fillColor : "#ffffff" },
      ], (v) => {
        const bd = { type: +v.bt, width: +v.bw, color: v.bc }, s = mm2hu(v.sp);
        act("pageborder", "쪽 테두리 실패", () => doc.setPageBorderFill(sec, JSON.stringify({ borderLeft: bd, borderRight: bd, borderTop: bd, borderBottom: bd, spacingLeft: s, spacingRight: s, spacingTop: s, spacingBottom: s, fillType: v.fill ? "solid" : "none", fillColor: v.fc })), "쪽 테두리/배경을 바꿨습니다");
      });
    };
    const sectionBreak = () => {
      if (!pos || isCell(pos)) { status("구역은 본문에서 나눕니다"); return; }
      act("section", "구역 나누기 실패", () => { delSel(); const r = J(doc.splitSection(pos.sec, pos.para, logicalOf(pos.sec, pos.para, pos.off))); if (!r || !r.ok) throw new Error("못 나눔"); pos = { sec: r.section, para: r.para || 0, off: 0 }; return null; }, "구역을 나눴습니다");
    };
    const columnBreak = () => {
      if (!pos || isCell(pos)) { status("단은 본문에서 나눕니다"); return; }
      act("colbreak", "단 나누기 실패", () => { delSel(); const r = J(doc.insertColumnBreak(pos.sec, pos.para, pos.off)); pos = { sec: pos.sec, para: r.paraIdx, off: r.charOffset || 0 }; return null; }, "단을 나눴습니다");
    };
    const masterDlg = () => {
      const sec = pos ? pos.sec : 0;
      let list = []; try { list = (J(doc.getMasterPages(sec)) || {}).masterPages || []; } catch {}
      const textOf = (at) => { const m = list.find((x) => x.applyTo === at); return m ? hfText(sec, true, 16 + m.index) : ""; };
      dialog("바탕쪽", [
        { type: "note", label: "바탕쪽 글은 모든 쪽 뒤에 깔립니다(머리말과 같은 글 편집)." },
        { key: "at", label: "쪽", type: "select", options: HF_KIND, value: "0", onChange: (i, ins) => { ins.text.value = textOf(+i.value); } },
        { key: "text", label: "내용 (여러 줄 · {쪽} · {전체})", type: "textarea", rows: 4, value: textOf(0) },
        { key: "align", label: "정렬", type: "select", options: [["left", "왼쪽"], ["center", "가운데"], ["right", "오른쪽"]], value: "center" },
        { key: "size", label: "글자 크기(pt)", type: "number", value: 10, step: 0.5, min: 1 },
        { key: "color", label: "글자 색", type: "color", value: "#999999" },
      ], (v) => act("master", "바탕쪽 실패", () => {
        let m = list.find((x) => x.applyTo === +v.at);
        if (!m) { const r = J(doc.createMasterPage(sec, JSON.stringify({ applyTo: +v.at }))); if (!r || !r.ok) throw new Error("못 만듦"); m = { index: r.applyTo - 16 }; }
        const at = 16 + m.index;
        // 바탕쪽 문단 비우고 다시 쓰기
        let c = J(doc.getHeaderFooter(sec, true, at)); const nPara = (c && c.paraCount) || 1;
        for (let i = nPara - 1; i >= 1; i--) { const n = hfLen(sec, true, at, i); if (n) doc.deleteTextInHeaderFooter(sec, true, at, i, 0, n); doc.mergeParagraphInHeaderFooter(sec, true, at, i); }
        const n0 = hfLen(sec, true, at, 0); if (n0) doc.deleteTextInHeaderFooter(sec, true, at, 0, 0, n0);
        v.text.replace(/\r\n?/g, "\n").split("\n").forEach((ln, i) => {
          if (i > 0) doc.splitParagraphInHeaderFooter(sec, true, at, i - 1, hfLen(sec, true, at, i - 1));
          let off = 0; for (const part of ln.split(/(\{쪽\}|\{전체\})/)) { if (!part) continue; if (/^\{/.test(part)) { doc.insertFieldInHf(sec, true, at, i, off, part === "{쪽}" ? 1 : 2); off++; } else { doc.insertTextInHeaderFooter(sec, true, at, i, off, part); off += part.length; } }
          const n = hfLen(sec, true, at, i); if (n) doc.applyCharFormatInHeaderFooter(sec, true, at, i, 0, i, n, JSON.stringify({ fontSize: Math.round((v.size || 10) * 100), textColor: v.color }));
          doc.applyParaFormatInHf(sec, true, at, i, JSON.stringify({ alignment: v.align }));
        });
        return null;
      }, "바탕쪽을 고쳤습니다"));
    };

    // ---------- 스타일 (F6 · Ctrl+1~9) ----------
    const styles = () => { try { return J(doc.getStyleList()) || []; } catch { return []; } };
    const styleAt = () => {
      if (!pos) return null;
      try { if (!isCell(pos)) return J(doc.getStyleAt(pos.sec, pos.para)); if (pos.path.length === 1) { const l = pos.path[0]; return J(doc.getCellStyleAt(pos.sec, pos.ppi, l.controlIndex, l.cellIndex, l.cellParaIndex)); } } catch {}
      return null;
    };
    const applyStyleId = (id) => {
      if (!pos) return;
      const sr = selRange() || [pos, pos], st = styles().find((s) => s.id === id);
      if (isCell(pos) && pos.path.length > 1) { status("표 안의 표에는 스타일을 못 입힙니다"); return; }
      snap("style");
      try {
        for (let i = paraIdx(sr[0]); i <= paraIdx(sr[1]); i++) {
          if (isCell(pos)) { const l = pos.path[0]; doc.applyCellStyle(pos.sec, pos.ppi, l.controlIndex, l.cellIndex, i, id); }
          else doc.applyStyle(pos.sec, i, id);
        }
        // 한글처럼 문단 스타일의 글자 모양이 문단 글자 전체에 다시 입혀지게(글자마다 따로 준 모양을 덮음)
        let c = null; try { c = (J(doc.getStyleDetail(id)) || {}).charProps; } catch {}
        if (c) {
          const props = { fontName: c.fontFamily, fontSize: c.fontSize, bold: !!c.bold, italic: !!c.italic, underline: !!c.underline, strikethrough: !!c.strikethrough, textColor: c.textColor, superscript: !!c.superscript, subscript: !!c.subscript };
          for (let i = paraIdx(sr[0]); i <= paraIdx(sr[1]); i++) { const q = withPara(pos, i, 0), n = lenOf(q); if (n) applyCharRange(q, { ...q, off: n }, props); }
        }
      } catch (e) { status("스타일 실패: " + e.message); return; }
      const keep = anchor; renderAfterEdit(); anchor = keep; showCaret(false); dirty(); status(`스타일 "${st ? st.name : id}"`);
    };
    const applyStyleName = (name) => { const s = styles().find((x) => x.name === name); if (s) applyStyleId(s.id); else status(`스타일 "${name}"이 문서에 없습니다`); };
    const styleDlg = () => {
      const list = styles().filter((s) => s.type === 0), cur = styleAt();
      const detail = (id) => { try { return J(doc.getStyleDetail(id)) || {}; } catch { return {}; } };
      const fill = (ins) => { const d = detail(+ins.id.value), c = d.charProps || {}, p = d.paraProps || {}; const s = list.find((x) => x.id === +ins.id.value) || {}; ins.name.value = s.name || ""; ins.font.value = c.fontFamily || ""; ins.size.value = (c.fontSize || 1000) / 100; ins.bold.checked = !!c.bold; ins.italic.checked = !!c.italic; ins.color.value = c.textColor || "#000000"; ins.align.value = p.alignment || "justify"; ins.ls.value = Math.round(p.lineSpacing || 160); ins.ml.value = Math.round((p.marginLeftRaw || 0) / 200); };
      const d0 = detail(cur ? cur.id : 0), c0 = d0.charProps || {}, p0 = d0.paraProps || {};
      const box = dialog("스타일", [
        { key: "id", label: "스타일", type: "select", options: list.map((s) => [String(s.id), s.name]), value: String(cur ? cur.id : 0), onChange: (i, ins) => fill(ins) },
        { type: "head", label: "고쳐서 저장(스타일 고치기)" },
        { key: "name", label: "이름", type: "text", value: (list.find((s) => s.id === (cur ? cur.id : 0)) || {}).name || "" },
        { key: "font", label: "글꼴", type: "text", value: c0.fontFamily || "" },
        { key: "size", label: "크기(pt)", type: "number", value: (c0.fontSize || 1000) / 100, step: 0.5, min: 1 },
        { key: "bold", label: "굵게", type: "check", value: !!c0.bold }, { key: "italic", label: "기울임", type: "check", value: !!c0.italic },
        { key: "color", label: "글자 색", type: "color", value: c0.textColor || "#000000" },
        { key: "align", label: "정렬", type: "select", options: [["justify", "양쪽"], ["left", "왼쪽"], ["center", "가운데"], ["right", "오른쪽"], ["distribute", "배분"]], value: p0.alignment || "justify" },
        { key: "ls", label: "줄 간격(%)", type: "number", value: Math.round(p0.lineSpacing || 160), step: 5, min: 50 },
        { key: "ml", label: "왼쪽 여백(pt)", type: "number", value: Math.round((p0.marginLeftRaw || 0) / 200), step: 1, min: 0 },
      ], (v) => applyStyleId(+v.id), { okLabel: "설정(적용)", buttons: [
        ["고친 내용 저장", (v) => act("styleedit", "스타일 고치기 실패", () => {
          const id = +v.id; doc.updateStyle(id, JSON.stringify({ name: v.name }));
          doc.updateStyleShapes(id, JSON.stringify({ fontName: v.font || undefined, fontSize: Math.round((v.size || 10) * 100), bold: !!v.bold, italic: !!v.italic, textColor: v.color }), JSON.stringify({ alignment: v.align, lineSpacing: v.ls || 160, lineSpacingType: "Percent", marginLeft: Math.round((v.ml || 0) * 200) }));
          return null;
        }, `스타일 "${v.name}"을 고쳤습니다`)],
        ["새 스타일", (v) => act("stylenew", "새 스타일 실패", () => {
          const name = (v.name || "새 스타일") + (list.some((s) => s.name === v.name) ? " 2" : "");
          const id = doc.createStyle(JSON.stringify({ name, englishName: name, type: 0, nextStyleId: 0 })); if (id < 0) throw new Error("못 만듦");
          doc.updateStyleShapes(id, JSON.stringify({ fontSize: Math.round((v.size || 10) * 100), bold: !!v.bold, italic: !!v.italic, textColor: v.color }), JSON.stringify({ alignment: v.align, lineSpacing: v.ls || 160, lineSpacingType: "Percent" }));
          if (pos && !isCell(pos)) doc.applyStyle(pos.sec, pos.para, id);
          return null;
        }, "새 스타일을 만들어 입혔습니다")],
      ] });
      return box;
    };

    // ---------- 모양 복사(Alt+C) ----------
    let shapeClip = null;
    const shapeCopy = () => {
      if (!pos) return;
      const sr = selRange();
      if (!sr || !shapeClip) {
        const c = curChar(), p = paraProps(pos) || {};
        shapeClip = { char: { fontName: c.fontFamily, fontSize: c.fontSize, bold: !!c.bold, italic: !!c.italic, underline: !!c.underline, strikethrough: !!c.strikethrough, textColor: c.textColor, shadeColor: c.shadeColor, superscript: !!c.superscript, subscript: !!c.subscript },
          para: { alignment: p.alignment, lineSpacing: p.lineSpacing, lineSpacingType: p.lineSpacingType || "Percent", marginLeft: p.marginLeftRaw || 0, marginRight: p.marginRightRaw || 0, indent: p.indentRaw || 0, spacingBefore: p.spacingBeforeRaw || 0, spacingAfter: p.spacingAfterRaw || 0 } };
        status("모양 복사: 글자·문단 모양을 기억했습니다 — 블록을 고르고 Alt+C 를 다시 누르면 입힙니다");
        return;
      }
      snap("shapecopy");
      try {
        applyCharRange(sr[0], sr[1], shapeClip.char);
        for (let i = paraIdx(sr[0]); i <= paraIdx(sr[1]); i++) { const q = withPara(sr[0], i, 0); isCell(q) ? doc.applyParaFormatInCellByPath(q.sec, q.ppi, P(q), JSON.stringify(shapeClip.para)) : doc.applyParaFormat(q.sec, i, JSON.stringify(shapeClip.para)); }
      } catch (e) { status("모양 입히기 실패: " + e.message); return; }
      const keep = anchor; renderAfterEdit(); anchor = keep; showCaret(false); dirty(); status("기억한 모양을 입혔습니다");
    };

    // ---------- 글자 겹치기 · 덧말 · 하이퍼링크 · 책갈피 · 메모 · 수식 · 문자표 ----------
    const OVERLAP = [["0", "모양 없음(겹치기만)"], ["1", "원"], ["2", "반전 원"], ["3", "사각형"], ["4", "반전 사각형"], ["5", "삼각형"], ["6", "반전 삼각형"], ["8", "마름모"], ["9", "반전 마름모"], ["10", "둥근 사각형"]];
    const overlapDlg = () => {
      if (!pos) return;
      dialog("글자 겹치기", [{ key: "text", label: "겹칠 글자(1~9자)", type: "text", value: selText().slice(0, 9) || "1" }, { key: "shape", label: "테두리 모양", type: "select", options: OVERLAP, value: "1" }], (v) => {
        if (!v.text) return;
        act("overlap", "글자 겹치기 실패", () => { delSel(); const j = JSON.stringify({ text: v.text.slice(0, 9), shape: +v.shape }); const r = isCell(pos) ? doc.insertCharOverlapByPath(pos.sec, pos.ppi, P(pos), pos.off, j) : doc.insertCharOverlap(pos.sec, pos.para, pos.off, j); pos = { ...pos, off: pos.off + 1 }; return r; }, "글자 겹치기를 넣었습니다");
      });
    };
    const rubyDlg = () => {
      if (!pos) return;
      dialog("덧말 넣기", [{ key: "main", label: "본말", type: "text", value: selText() }, { key: "ruby", label: "덧말", type: "text", value: "" }, { key: "below", label: "덧말 위치", type: "select", options: [["0", "위"], ["1", "아래"]], value: "0" }], (v) => {
        if (!v.main || !v.ruby) { status("본말과 덧말을 모두 쓰세요"); return; }
        act("ruby", "덧말 실패", () => { delSel(); const j = JSON.stringify({ mainText: v.main, rubyText: v.ruby, below: v.below === "1" }); const r = isCell(pos) ? doc.insertRubyByPath(pos.sec, pos.ppi, P(pos), pos.off, j) : doc.insertRuby(pos.sec, pos.para, pos.off, j); pos = { ...pos, off: pos.off + 1 }; return r; }, "덧말을 넣었습니다");
      });
    };
    const linkDlg = () => {
      if (!pos) return;
      let sr = selRange();
      if (!sr && !isCell(pos)) { try { const c = J(doc.getHyperlinkContext(JSON.stringify({ ...place3(pos), charOffset: pos.off }))); const l = c && c.links && c.links.find((x) => pos.off >= x.start && pos.off <= x.end); if (l) sr = [{ ...pos, off: l.start }, { ...pos, off: l.end }]; } catch {} }
      if (!sr) { status("링크를 걸 글자를 먼저 고르세요"); return; }
      if (paraIdx(sr[0]) !== paraIdx(sr[1])) { status("링크는 한 문단 안에서만 걸 수 있습니다"); return; }
      let bms = []; try { bms = J(doc.getBookmarks()) || []; } catch {}
      dialog("하이퍼링크", [
        { key: "uri", label: "웹 주소·파일 (비우면 책갈피로)", type: "text", value: "https://" },
        { key: "bm", label: "또는 책갈피", type: "select", options: [["", "(없음)"], ...bms.map((b) => [b.name, b.name])], value: "" },
      ], (v) => {
        const target = place3(sr[0]), body = { target, start: sr[0].off, end: sr[1].off };
        if (v.bm) body.bookmark = v.bm; else if (v.uri && v.uri !== "https://") body.uri = v.uri; else return;
        act("link", "하이퍼링크 실패", () => { const r = doc.insertHyperlinkEx(JSON.stringify(body)); if (!(+r > 0) && !/ok/.test(r)) throw new Error(r); return null; }, "하이퍼링크를 걸었습니다");
      }, { buttons: [["링크 없애기", () => act("unlink", "링크 없애기 실패", () => doc.removeHyperlinkEx(JSON.stringify({ target: place3(sr[0]), start: sr[0].off, end: sr[1].off })), "링크를 없앴습니다")]] });
    };
    const bookmarkDlg = () => {
      if (!pos) return;
      let bms = []; try { bms = J(doc.getBookmarks()) || []; } catch {}
      dialog("책갈피", [
        { key: "name", label: "새 책갈피 이름", type: "text", value: selText().slice(0, 20) || "책갈피" + (bms.length + 1) },
        { key: "pick", label: "있는 책갈피", type: "select", options: [["", "(고르기)"], ...bms.map((b) => [b.name, `${b.name} (${b.sec + 1}구역 ${b.para + 1}문단)`])], value: "" },
      ], (v) => act("bookmark", "책갈피 실패", () => { if (!v.name) throw new Error("이름이 비었음"); return isCell(pos) ? doc.addBookmarkAt(JSON.stringify(place3(pos)), pos.off, v.name) : doc.addBookmark(pos.sec, pos.para, pos.off, v.name); }, `책갈피 "${v.name}"을 넣었습니다`), { okLabel: "넣기", buttons: [
        ["이동", (v) => { const b = bms.find((x) => x.name === v.pick); if (!b) return status("이동할 책갈피를 고르세요"); dropObj(); cellSel = null; anchor = null; pos = { sec: b.sec, para: b.para, off: Math.min(b.charPos || 0, doc.getParagraphLength(b.sec, b.para)) }; fixPos(); showCaret(true); status(`책갈피 "${b.name}"로 왔습니다`); }],
        ["지우기", (v) => { const b = bms.find((x) => x.name === v.pick); if (!b) return status("지울 책갈피를 고르세요"); act("bookmarkdel", "책갈피 지우기 실패", () => doc.deleteBookmark(b.sec, b.para, b.ctrlIdx), `책갈피 "${b.name}"을 지웠습니다`); }],
      ] });
    };
    const memoDlg = () => {
      if (!pos) return;
      const sr = selRange() || (() => { const n = lenOf(pos); return n ? [{ ...pos, off: Math.max(0, Math.min(pos.off, n - 1)) }, { ...pos, off: Math.min(n, Math.max(pos.off, 0) + 1) }] : null; })();
      if (!sr) { status("메모를 달 글자를 고르세요"); return; }
      if (paraIdx(sr[0]) !== paraIdx(sr[1])) { status("메모는 한 문단 안에서만 달 수 있습니다"); return; }
      dialog("메모 넣기", [{ key: "text", label: "메모 내용", type: "textarea", rows: 3, value: "" }, { key: "author", label: "쓴 사람", type: "text", value: "" }], (v) => {
        if (!v.text) return;
        const j = JSON.stringify({ text: v.text, author: v.author || undefined });
        act("memo", "메모 실패", () => isCell(sr[0]) ? doc.insertMemoByPath(sr[0].sec, sr[0].ppi, P(sr[0]), sr[0].off, sr[1].off, j) : doc.insertMemo(sr[0].sec, sr[0].para, sr[0].off, sr[1].off, j), "메모를 넣었습니다");
      });
    };
    const memoListDlg = () => {
      let list = []; try { list = J(doc.getMemoList()) || []; } catch {}
      if (!list.length) { status("메모가 없습니다"); return; }
      dialog(`메모 ${list.length}개`, [
        { key: "id", label: "메모", type: "select", options: list.map((m) => [String(m.id), `${m.page || "?"}쪽 · ${(m.text || "").slice(0, 24)}`]), value: String(list[0].id), onChange: (i, ins) => { const m = list.find((x) => x.id === +i.value); ins.text.value = m ? m.text : ""; } },
        { key: "text", label: "내용", type: "textarea", rows: 3, value: list[0].text || "" },
      ], (v) => act("memoedit", "메모 고치기 실패", () => doc.setMemoText(+v.id, v.text), "메모를 고쳤습니다"), { view: true, okLabel: "고치기", buttons: [["지우기", (v) => act("memodel", "메모 지우기 실패", () => doc.removeMemo(+v.id), "메모를 지웠습니다")]] });
    };
    const equationDlg = () => {
      if (!pos || isCell(pos)) { status("수식은 본문에 넣습니다"); return; }
      dialog("수식 넣기", [{ key: "s", label: "수식 (한글 수식 문법, 예: a over b, sqrt {x^2+1})", type: "text", value: "" }, { key: "size", label: "크기(pt)", type: "number", value: 10, min: 1 }], (v) => {
        if (!v.s) return;
        act("equation", "수식 실패", () => { delSel(); const r = J(doc.insertEquation(pos.sec, pos.para, pos.off, v.s, Math.round((v.size || 10) * 100), "#000000")); pos = { ...pos, off: pos.off + 1 }; return r && r.ok === false ? JSON.stringify(r) : null; }, "수식을 넣었습니다");
      });
    };
    const SYMBOLS = "※★☆○●◎◇◆□■△▲▽▼→←↑↓↔⇒⇔〒㈜℃℉‰±×÷≠≤≥∞∴∵♂♀♠♣♥♦♪♬☎☞①②③④⑤⑥⑦⑧⑨⑩㉠㉡㉢㉣㉤ⅠⅡⅢⅣⅤ「」『』【】《》〈〉·…‘’“”¶§†‡㎜㎝㎞㎏㎖㎡㎥€£¥©®™";
    const symbolPop = () => {
      const cr = caret.getBoundingClientRect();
      openPop(cr.left, cr.bottom + 4, (m) => {
        m.append(el("div", "hwpgridlab", "문자표 — 눌러 넣기"));
        const g = el("div", "hwpsyms");
        for (const ch of SYMBOLS) { const b = el("span", "hwpsym", ch); b.onmousedown = (e) => e.preventDefault(); b.onclick = () => { closePop(); typeText(ch); focusIme(); }; g.append(b); }
        m.append(g);
      });
    };

    // ---------- 개요 번호 · 차례 · 문서 정보(글자 수) · 맞춤법 ----------
    const outlineToggle = () => { const s = styleAt(); if (s && /^개요/.test(s.name)) applyStyleName("바탕글"); else applyStyleName("개요 1"); };
    const outlineLevel = (d) => { const s = styleAt(); const m = s && s.name.match(/^개요 (\d+)/); if (!m) return status("개요 문단이 아닙니다(Ctrl+Insert 로 개요 번호)"); applyStyleName("개요 " + Math.max(1, Math.min(7, +m[1] + d))); };
    const tocInsert = () => {
      if (!pos || isCell(pos)) { status("차례는 본문에 넣습니다"); return; }
      let items = []; try { items = (J(doc.getOutlineNavigation()) || {}).outline || []; } catch {}
      // rhwp 개요 목록이 비면(문단 모양에 개요 머리가 없는 문서) 개요 스타일 이름으로 직접 모은다
      if (!items.length) {
        for (let sc = 0; sc < doc.getSectionCount(); sc++) for (let i = 0; i < doc.getParagraphCount(sc); i++) {
          let st = null; try { st = J(doc.getStyleAt(sc, i)); } catch {}
          const m = st && st.name && st.name.match(/^개요 (\d+)/); if (!m) continue;
          const title = doc.getTextRange(sc, i, 0, doc.getParagraphLength(sc, i)).trim(); if (!title) continue;
          let page = 1; try { page = J(doc.getCursorRect(sc, i, 0)).pageIndex + 1; } catch {}
          items.push({ level: +m[1], title, page });
        }
      }
      if (!items.length) { status("개요 문단이 없습니다 — 제목에 개요 스타일(Ctrl+3~)을 입히세요"); return; }
      const lines = ["차례", ...items.map((x) => "  ".repeat(Math.max(0, x.level - 1)) + (x.number ? x.number + " " : "") + x.title + "\t" + x.page)];
      act("toc", "차례 만들기 실패", () => {
        delSel(); if (pos.off > 0) { pos = { ...pos, off: lenOf(pos) }; splitHere(); }
        const first = pos.para; insertPlain(lines.join("\n")); splitHere();
        const right = pageContentW();
        for (let i = first + 1; i < first + lines.length; i++) doc.applyParaFormat(pos.sec, i, JSON.stringify({ tabStops: [{ position: right - 200, type: 1, fill: 3 }] }));
        doc.applyCharFormat(pos.sec, first, 0, 2, JSON.stringify({ bold: true, fontSize: 1400 }));
        return null;
      }, `차례 ${items.length}줄을 넣었습니다`);
    };
    const docInfo = () => {
      let text = ""; const pc = doc.pageCount();
      for (let i = 0; i < pc; i++) { try { const t = J(doc.getPageText(i)); text += (typeof t === "string" ? t : "") + "\n"; } catch {} }
      let paras = 0; for (let s = 0; s < doc.getSectionCount(); s++) paras += doc.getParagraphCount(s);
      const clean = text.replace(/[\r\u0000-\u0008\u000b-\u001f]/g, "");
      const chars = [...clean.replace(/\n/g, "")].length, noSpace = [...clean.replace(/\s/g, "")].length, words = (clean.match(/\S+/g) || []).length;
      const hangul = (clean.match(/[가-힣]/g) || []).length;
      let sm = {}; try { sm = J(doc.getDocumentSummary()) || {}; } catch {}
      dialog("문서 정보", [
        { type: "note", label: `쪽 ${pc} · 구역 ${doc.getSectionCount()} · 문단 ${paras}` },
        { type: "note", label: `글자(빈칸 포함) ${chars.toLocaleString()} · 글자(빈칸 뺌) ${noSpace.toLocaleString()} · 낱말 ${words.toLocaleString()} · 한글 ${hangul.toLocaleString()}자` },
        { type: "note", label: `원고지(200자) 약 ${Math.ceil(chars / 200)}매` },
        { key: "title", label: "제목", type: "text", value: sm.title || "" }, { key: "author", label: "지은이", type: "text", value: sm.author || "" },
        { key: "subject", label: "주제", type: "text", value: sm.subject || "" }, { key: "keywords", label: "키워드", type: "text", value: sm.keywords || "" },
      ], (v) => act("summary", "문서 정보 실패", () => doc.setDocumentSummary(JSON.stringify({ title: v.title, author: v.author, subject: v.subject, keywords: v.keywords })), "문서 정보를 고쳤습니다"), { view: true });
      return { chars, noSpace, words, pages: pc };
    };

    // ---------- 문단 테두리/배경 · 탭 ----------
    const paraBorderDlg = () => {
      if (!pos) return; const p = paraProps(pos) || {}, b = p.borderLeft || { type: 0, width: 1, color: "#000000" };
      dialog("문단 테두리/배경", [
        { key: "bt", label: "테두리 종류", type: "select", options: opts(BORDER_TYPES), value: String(b.type || 0) },
        { key: "bw", label: "굵기", type: "select", options: opts(BORDER_WIDTHS), value: String(b.width || 1) },
        { key: "bc", label: "색", type: "color", value: b.color || "#000000" },
        { key: "fill", label: "배경색 넣기", type: "check", value: p.fillType === "solid" },
        { key: "fc", label: "배경색", type: "color", value: p.fillType === "solid" ? p.fillColor : "#fff2cc" },
        { key: "conn", label: "이웃 문단과 테두리 잇기", type: "check", value: !!p.borderConnect },
      ], (v) => { const bd = { type: +v.bt, width: +v.bw, color: v.bc }; paraFmt({ borderLeft: bd, borderRight: bd, borderTop: bd, borderBottom: bd, fillType: v.fill ? "solid" : "none", fillColor: v.fc, borderConnect: !!v.conn }); });
    };
    const TAB_TYPES = [["0", "왼쪽"], ["1", "오른쪽"], ["2", "가운데"], ["3", "소수점"]], TAB_FILLS = [["0", "없음"], ["1", "실선"], ["2", "파선"], ["3", "점선"]];
    const tabDlg = () => {
      if (!pos) return; const p = paraProps(pos) || {}, ts = p.tabStops || [];
      dialog("탭 설정", [
        { type: "note", label: "지금 탭: " + (ts.length ? ts.map((t) => `${hu2mm(t.position)}mm ${TAB_TYPES[t.type] ? TAB_TYPES[t.type][1] : ""}`).join(", ") : "없음") },
        { key: "list", label: "탭 위치(mm, 쉼표로 여럿)", type: "text", value: ts.map((t) => hu2mm(t.position)).join(", ") },
        { key: "type", label: "종류", type: "select", options: TAB_TYPES, value: String((ts[0] || {}).type || 0) },
        { key: "fill", label: "채울 모양", type: "select", options: TAB_FILLS, value: String((ts[0] || {}).fill || 0) },
      ], (v) => { const list = String(v.list).split(/[,\s]+/).map(parseFloat).filter((x) => x > 0).sort((a, b) => a - b); paraFmt({ tabStops: list.map((mm) => ({ position: mm2hu(mm), type: +v.type, fill: +v.fill })) }); });
    };

    // ---------- 찾아 바꾸기(서식 포함) ----------
    const replaceDlg = () => {
      dialog("찾아 바꾸기", [
        { key: "q", label: "찾을 내용", type: "text", value: fIn.value || selText() }, { key: "r", label: "바꿀 내용", type: "text", value: rIn.value },
        { key: "cs", label: "대소문자 구별", type: "check", value: false },
        { type: "head", label: "바꾼 글자에 입힐 서식(고른 것만)" },
        { key: "b", label: "굵게", type: "check", value: false }, { key: "i", label: "기울임", type: "check", value: false }, { key: "u", label: "밑줄", type: "check", value: false },
        { key: "useColor", label: "글자 색 바꾸기", type: "check", value: false }, { key: "color", label: "글자 색", type: "color", value: "#c00000" },
        { key: "useShade", label: "형광펜", type: "check", value: false }, { key: "shade", label: "형광펜 색", type: "color", value: "#ffff00" },
      ], (v) => {
        if (!v.q) return;
        fIn.value = v.q; rIn.value = v.r;
        const fmt = {}; if (v.b) fmt.bold = true; if (v.i) fmt.italic = true; if (v.u) fmt.underline = true; if (v.useColor) fmt.textColor = v.color; if (v.useShade) fmt.shadeColor = v.shade;
        const n = replaceWithFormat(v.q, v.r, !!v.cs, fmt);
        status(n ? `${n}곳 바꿈${Object.keys(fmt).length ? " (서식 입힘)" : ""}` : `"${v.q}" 없음`);
      }, { okLabel: "모두 바꾸기" });
    };
    // 본문·칸 안을 모두 찾아 뒤에서부터 바꾸고 서식을 입힌다
    const replaceWithFormat = (q, rep, cs, fmt) => {
      if (VO) return 0;
      let hits = []; try { hits = J(doc.searchAllText(q, cs, true)) || []; } catch { return 0; }
      if (!hits.length) return 0;
      snap("replace");
      const fj = JSON.stringify(fmt), has = Object.keys(fmt).length > 0;
      const key = (h) => { const c = h.cellContext; return [h.sec, c ? c.parentPara : h.para, c ? c.ctrlIdx : -1, c ? c.cellIdx : -1, c ? c.cellPara : -1, h.charOffset]; };
      hits.sort((a, b) => { const x = key(a), y = key(b); for (let i = 0; i < x.length; i++) if (x[i] !== y[i]) return y[i] - x[i]; return 0; });
      let n = 0;
      for (const h of hits) {
        try {
          const c = h.cellContext;
          if (c) {
            const pj = JSON.stringify([{ controlIndex: c.ctrlIdx, cellIndex: c.cellIdx, cellParaIndex: c.cellPara }]);
            doc.deleteTextInCellByPath(h.sec, c.parentPara, pj, h.charOffset, h.length); if (rep) doc.insertTextInCellByPath(h.sec, c.parentPara, pj, h.charOffset, rep);
            if (has && rep) doc.applyCharFormatInCellByPath(h.sec, c.parentPara, pj, h.charOffset, h.charOffset + rep.length, fj);
          } else {
            doc.replaceText(h.sec, h.para, h.charOffset, h.length, rep);
            if (has && rep) doc.applyCharFormat(h.sec, h.para, h.charOffset, h.charOffset + rep.length, fj);
          }
          n++;
        } catch (e) { L("바꾸기 건너뜀 " + e.message); }
      }
      dropObj(); anchor = null; refresh();
      return n;
    };

    // ---------- 인쇄 · PDF ----------
    const pdfPages = () => {
      const out = [];
      for (let i = 0; i < doc.pageCount(); i++) {
        let g = null; try { g = J(doc.getPageInfo(i)); } catch {}
        // 쪽 크기 px(96dpi) → pt: × 0.75 (= HWPUNIT ÷ 100)
        out.push({ w: Math.round((g ? g.width : 793.7) * 75) / 100, h: Math.round((g ? g.height : 1122.5) * 75) / 100, draw: async ({ wpx }) => {
          // rhwp 의 캔버스 그리기가 SVG → 그림 변환보다 몇 배 빠르다(그림 많은 쪽 4초 → 1초 안). 안 되면 SVG.
          try {
            const c = document.createElement("canvas"), k = wpx / (g ? g.width : 793.7);
            doc.renderPageToCanvas(i, c, k);
            if (c.width > 1 && c.height > 1) return c;
          } catch {}
          return doc.renderPageSvg(i);
        } });
      }
      return out;
    };
    const exportPdf = async (printing) => {
      if (typeof Fx.exportPdf !== "function") { status("PDF 내보내기를 쓸 수 없습니다(확장이 너무 오래됨)"); return; }
      const name = (ctx.name || "문서").replace(/\.(hwpx?|HWPX?)$/, "") + ".pdf";
      try { const r = await Fx.exportPdf(pdfPages(), { name }); if (r && r.ok) status((printing ? "인쇄용 PDF 를 저장했습니다 — PDF 보기에서 인쇄하세요: " : "PDF 로 저장했습니다: ") + (r.path || name)); else status("PDF 저장을 그만뒀습니다"); }
      catch (e) { status("PDF 내보내기 실패: " + e.message); }
    };

    // ---------- 눈금자(들여쓰기·여백 끌기) ----------
    // 워드처럼: 위 눈금자는 쪽 전체 폭(여백은 회색, 본문은 흰색, cm 숫자는 쪽 왼쪽 끝부터), 왼쪽 세로 눈금자는 보고 있는 쪽의 위아래
    const ruler = el("div", "hwpruler"), rulerIn = el("div", "hwprulerin"); ruler.append(rulerIn);
    const rulerSvg = (len, k, vert) => FxRuler.svg(len, k, vert);   // 공용(lib/fxruler.js — 워드 편집기와 같은 눈금)
    const pageGeo = (i) => { let g = null; try { g = J(doc.getPageInfo(i)); } catch {} return g; };
    // 위·아래 여백 끌기: 한글은 본문 위 끝 = 위쪽 여백 + 머리말이므로 위쪽(아래쪽) 여백만 바꾼다. 1px(96dpi) = 75 HWPUNIT
    const marginDrag = (which, i, dpx) => {
      const g = pageGeo(i), sec = g ? g.sectionIndex || 0 : 0; let d = null; try { d = J(doc.getPageDef(sec)); } catch {} if (!d) return;
      const k = which === "top" ? "marginTop" : "marginBottom", v = Math.max(0, Math.round((d[k] || 0) + dpx * 75));
      const nd = { width: d.width, height: d.height, landscape: !!d.landscape, binding: d.binding || 0, marginTop: d.marginTop, marginBottom: d.marginBottom, marginLeft: d.marginLeft, marginRight: d.marginRight, marginHeader: d.marginHeader, marginFooter: d.marginFooter, marginGutter: d.marginGutter, [k]: v };
      act("pagedef", "여백 바꾸기 실패", () => doc.setPageDef(sec, JSON.stringify(nd)), (which === "top" ? "위쪽" : "아래쪽") + ` 여백 ${(v / 283.46).toFixed(1)}mm`);
    };
    const vr = FxRuler.vertical({
      pages: () => pages.map((p) => p.box), k: (i) => scaleOf(i),
      current: () => { const r = pos && rectOf(pos); return r ? r.pageIndex : -1; },
      margins: (i) => { const g = pageGeo(i), k = scaleOf(i); return g ? { top: ((g.marginTop || 0) + (g.marginHeader || 0)) * k, bottom: ((g.marginBottom || 0) + (g.marginFooter || 0)) * k } : { top: 0, bottom: 0 }; },
      top: () => (ruler.hidden ? (document.getElementById("top") || document.body).getBoundingClientRect().bottom : ruler.getBoundingClientRect().bottom),
      onMargin: VO ? null : marginDrag, onDblClick: VO ? null : () => pageSetupDlg(),
    });
    if (VO) vr.el.classList.add("hwp-vo");   // 보기 전용: 위·아래 여백 표시를 숨긴다(hwp.css)
    // 쪽 단위로 옮기기(보기 전용 도구 줄): 지금 맨 위에 보이는 쪽에서 앞뒤 쪽 첫머리로 굴리고 캐럿도 옮긴다
    const gotoPage = (d) => {
      if (!pages.length) return;
      const topY = ruler.hidden ? (document.getElementById("top") || document.body).getBoundingClientRect().bottom : ruler.getBoundingClientRect().bottom;
      let cur = pages.findIndex((p) => p.box.getBoundingClientRect().bottom > topY + 10); if (cur < 0) cur = pages.length - 1;
      const t = Math.max(0, Math.min(pages.length - 1, d < 0 && pages[cur].box.getBoundingClientRect().top < topY - 5 ? cur : cur + d));
      window.scrollBy(0, pages[t].box.getBoundingClientRect().top - topY - 8); drawVisible();
      try { const p = fromHit(J(doc.hitTest(t, 0, 0))); if (p) { pos = p; anchor = null; cellSel = null; showCaret(false); } } catch {}
      status(`${t + 1} / ${pages.length}쪽`);
    };
    const vrulerSync = () => { vr.hidden = !rulerOn; view.classList.toggle("hwp-vr", rulerOn); };
    // 가로 눈금자를 두 번 누르면 편집 용지(여백) 창 — 들여쓰기 표시 위는 빼고
    on(ruler, "dblclick", (e) => { if (VO || e.target.closest(".hwprk")) return; e.preventDefault(); pageSetupDlg(); });
    on(window, "resize", () => rulerSync());
    const mk = (cls, title) => { const d = el("div", "hwprk " + cls); d.title = title; rulerIn.append(d); return d; };
    const rkL = mk("hwprk-l", "왼쪽 여백 (끌기)"), rkI = mk("hwprk-i", "첫 줄 들여쓰기 (끌기)"), rkR = mk("hwprk-r", "오른쪽 여백 (끌기)");
    let rulerOn = true, rulerDrag = null;
    const rulerSync = () => {
      vrulerSync();
      if (!rulerOn) { ruler.hidden = true; return; }
      ruler.hidden = false;
      const r = (pos && rectOf(pos)) || { pageIndex: 0, x: -1 };
      const pg = pages[r.pageIndex]; if (!pg) return;
      const g = pageGeo(r.pageIndex); if (!g) return;
      const k = scaleOf(r.pageIndex), br = pg.box.getBoundingClientRect(), vr = ruler.getBoundingClientRect();
      const col = (g.columns || []).find((c) => r.x >= c.x - 2 && r.x <= c.x + c.width + 2) || { x: g.bodyLeft, width: g.bodyRight - g.bodyLeft };
      const p = (pos && paraProps(pos)) || {}, ml = (p.marginLeftPx || 0), mr = (p.marginRightPx || 0), ind = (p.indentPx || 0);
      const x0 = br.left - vr.left + col.x * k;
      Object.assign(rulerIn.style, { left: (br.left - vr.left) + "px", width: br.width + "px" });
      rulerIn.style.setProperty("--body-l", col.x * k + "px"); rulerIn.style.setProperty("--body-w", col.width * k + "px");
      rkL.style.left = (col.x + ml) * k + "px"; rkI.style.left = (col.x + ml + ind) * k + "px"; rkR.style.left = (col.x + col.width - mr) * k + "px";
      ruler.dataset.k = k; ruler.dataset.x0 = x0;
      // 흰 본문 칸 + cm 눈금(쪽 왼쪽 끝부터)
      const body = rulerIn.querySelector(".hwprbody") || rulerIn.insertBefore(el("div", "hwprbody"), rulerIn.firstChild);
      Object.assign(body.style, { left: col.x * k + "px", width: col.width * k + "px" });
      const key = `${Math.round(br.width)}|${k.toFixed(3)}`;
      if (rulerIn.dataset.key !== key) { rulerIn.dataset.key = key; rulerIn.querySelectorAll(".fxr-svg").forEach((x) => x.remove()); body.insertAdjacentHTML("afterend", rulerSvg(br.width, k, false)); }
      for (const m of [rkL, rkI, rkR]) { const x = parseFloat(m.style.left) || 0; m.hidden = VO || !pos || x < 0 || x > br.width; }   // 표 칸 안 등 쪽 밖으로 나가는 표시는 숨김
    };
    for (const [h, kind] of [[rkL, "l"], [rkI, "i"], [rkR, "r"]]) on(h, "mousedown", (e) => { e.preventDefault(); e.stopPropagation(); if (VO) return; rulerDrag = { kind, x: e.clientX, p: paraProps(pos) || {}, k: +ruler.dataset.k || 1 }; });
    on(window, "mousemove", (e) => { if (!rulerDrag) return; const dx = (e.clientX - rulerDrag.x) / rulerDrag.k, el2 = { l: rkL, i: rkI, r: rkR }[rulerDrag.kind]; el2.style.transform = `translateX(${dx * rulerDrag.k}px)`; rulerDrag.dx = dx; });
    on(window, "mouseup", () => {
      const d = rulerDrag; rulerDrag = null; if (!d) return;
      for (const x of [rkL, rkI, rkR]) x.style.transform = "";
      if (!d.dx || Math.abs(d.dx) < 1) return;
      const raw = (px) => Math.round(px * 150);   // px → 문단 여백 단위(pt×200 = px×150)
      const p = d.p;
      if (d.kind === "l") paraFmt({ marginLeft: Math.max(0, (p.marginLeftRaw || 0) + raw(d.dx)) });
      else if (d.kind === "i") paraFmt({ indent: (p.indentRaw || 0) + raw(d.dx) });
      else paraFmt({ marginRight: Math.max(0, (p.marginRightRaw || 0) - raw(d.dx)) });
      focusIme();
    });


    // ---------- 표 만들기 대화상자 · 칸 블록(F5) · 단축키 목록 ----------
    const tableNewDlg = () => dialog("표 만들기", [{ key: "r", label: "줄 수", type: "number", value: 3, min: 1 }, { key: "c", label: "칸 수", type: "number", value: 3, min: 1 }],
      (v) => insertTable(Math.max(1, Math.min(200, v.r | 0)), Math.max(1, Math.min(60, v.c | 0))));
    // 칸 블록을 줄·칸 범위로 바로 만든다
    const cellSelRange = (base, r1, c1, r2, c2) => {
      let bx = []; try { bx = J(doc.getTableCellBboxesByPath(base.sec, base.ppi, P(base))) || []; } catch {}
      cellSel = { sec: base.sec, ppi: base.ppi, path: base.path.map((c) => ({ ...c })), r1, c1, r2, c2, boxes: bx.filter((c) => c.row <= r2 && c.row + c.rowSpan - 1 >= r1 && c.col <= c2 && c.col + c.colSpan - 1 >= c1) };
      anchor = null; showCaret(false);
      status(`칸 블록 ${r2 - r1 + 1}줄 × ${c2 - c1 + 1}칸 — M 합치기 · S 나누기 · H/W 높이/너비 같게 · L 표/셀 속성 · Ctrl+Shift+S 합계`);
    };
    let f5n = 0, cellExt = false, cellAnchor = null;
    const cellBlockKey = () => {
      const c = cellCtx(); if (!c) { status("F5 칸 블록은 표 안에서 씁니다"); return; }
      if (!cellSel) { f5n = 1; cellExt = false; cellAnchor = { row: c.row, col: c.col }; cellSelRange(pos, c.row, c.col, c.row + c.rowSpan - 1, c.col + c.colSpan - 1); return; }
      f5n++;
      if (f5n === 2) { cellExt = true; status("칸 블록 넓히기 — 화살표로 넓힙니다 (F5 한 번 더: 표 전체)"); }
      else { cellSelRange(pos, 0, 0, c.rowCount - 1, c.colCount - 1); f5n = 0; cellExt = false; }
    };
    // 칸 블록에서 화살표: 넓히기 모드(F5 두 번·Shift)면 늘리고, 아니면 칸을 옮긴다
    const cellArrow = (k, extend) => {
      const c = cellCtx(); if (!c || !cellSel) return false;
      const d = { ArrowLeft: [0, -1], ArrowRight: [0, 1], ArrowUp: [-1, 0], ArrowDown: [1, 0] }[k]; if (!d) return false;
      const a = cellAnchor || { row: cellSel.r1, col: cellSel.c1 };
      if (extend) {
        let r2 = (cellSel.r1 < a.row ? cellSel.r1 : cellSel.r2) + d[0], c2 = (cellSel.c1 < a.col ? cellSel.c1 : cellSel.c2) + d[1];
        r2 = Math.max(0, Math.min(c.rowCount - 1, r2)); c2 = Math.max(0, Math.min(c.colCount - 1, c2));
        cellSelRange(pos, Math.min(a.row, r2), Math.min(a.col, c2), Math.max(a.row, r2), Math.max(a.col, c2));
      } else {
        const row = Math.max(0, Math.min(c.rowCount - 1, cellSel.r1 + d[0])), col = Math.max(0, Math.min(c.colCount - 1, cellSel.c1 + d[1]));
        cellAnchor = { row, col }; toFirstCell(row, col); cellSelRange(pos, row, col, row, col);
      }
      return true;
    };
    // ---- 맞춤법(인터넷 없이) ----
    // 영어: nspell(MIT) + hunspell 영어 사전(SCOWL)을 웹 워커(lib/spell/spell-worker.js)에서 · 한국어: 공용 규칙 lib/spell/ko-rules.json(ko-spell.js)
    // 개인 사전은 docx·pptx 와 같은 저장소 키. 화면에 보이는 쪽의 글(getPageTextLayout 의 run)을 문단별로 이어 붙여 검사하고 빨간 물결 밑줄을 그린다.
    const SP = { on: !VO, eng: null, errs: [], els: [], timer: 0, gen: 0 };
    // 공용 엔진(lib/spell/fxspell.js — docx·pptx 와 같은 사전 · 규칙 · 개인 사전)
    const spBoot = async () => { if (!SP.eng) { await Fx.script("spell/fxspell.js"); SP.eng = window.FxSpell.engine({ media: Fx.media, log: L }); } return SP.eng.boot(); };
    const spWords = (text) => (SP.eng ? SP.eng.words(text) : []);
    const spKnow = async (words) => { await spBoot(); return SP.eng.know(words); };
    const spBad = (x) => SP.eng.isBad(x);
    // 한 쪽의 글 → 문단별 [{loc, text, runs}] (본문·표 칸·글상자 모두. run.charStart 는 문단 안 글자 위치)
    const spParas = (i) => {
      let runs = []; try { runs = (J(doc.getPageTextLayout(i)) || {}).runs || []; } catch {}
      const by = new Map();
      for (const r of runs) {
        if (!r.text || r.charStart == null || r.paraIdx == null) continue;
        const cell = r.cellPath && r.cellPath.length;
        const key = cell ? `${r.secIdx}|${r.parentParaIdx}|${JSON.stringify(r.cellPath)}` : `${r.secIdx}|${r.paraIdx}`;
        let g = by.get(key);
        if (!g) by.set(key, (g = { loc: cell ? { sec: r.secIdx, ppi: r.parentParaIdx, path: r.cellPath.map((c) => ({ ...c })) } : { sec: r.secIdx, para: r.paraIdx }, runs: [] }));
        g.runs.push(r);
      }
      const out = [];
      for (const g of by.values()) {
        g.runs.sort((p, q) => p.charStart - q.charStart);
        let text = "";
        for (const r of g.runs) { if (r.charStart < text.length) continue; text += " ".repeat(r.charStart - text.length) + r.text; }
        out.push({ ...g, text, page: i });
      }
      return out;
    };
    const spCands = (i) => { const out = []; for (const g of spParas(i)) for (const w of spWords(g.text)) out.push(Object.assign(w, { g })); return out; };
    // [a,b) 글자의 쪽 위 사각형들
    const spBoxes = (x) => {
      const out = [];
      for (const r of x.g.runs) {
        const s = Math.max(x.a, r.charStart) - r.charStart, e = Math.min(x.b, r.charStart + r.text.length) - r.charStart;
        if (e <= s || !r.charX) continue;
        out.push({ pageIndex: x.g.page, x: r.x + (r.charX[s] || 0), y: r.y, height: r.h, w: (r.charX[e] ?? r.w) - (r.charX[s] || 0) });
      }
      return out;
    };
    const spClear = () => { SP.els.forEach((d) => d.remove()); SP.els = []; };
    const spDraw = () => {
      spClear();
      if (!SP.on) return;
      SP.errs.forEach((er, k) => { for (const q of spBoxes(er)) { const d = el("div", "hwpsperr"); d.dataset.k = k; place(d, q, { width: q.w }); SP.els.push(d); } });
    };
    const spSchedule = (ms = 500, keep) => { if (!keep) spClear(); clearTimeout(SP.timer); SP.timer = setTimeout(() => spRun().catch((e) => L("맞춤법 검사 실패 " + e.message)), ms); };
    const spRun = async () => {
      const my = ++SP.gen;
      if (!SP.on || !pages.length) { SP.errs = []; spDraw(); return true; }
      await spBoot();
      if (my !== SP.gen) return false;
      const cand = []; for (const i of visibleRange()) cand.push(...spCands(i));
      await spKnow(cand.filter((x) => !x.ko).map((x) => x.word));
      if (my !== SP.gen) return false;
      SP.errs = cand.filter(spBad);
      spDraw(); return true;
    };
    const spHit = (e) => { for (const d of SP.els) { const r = d.getBoundingClientRect(); if (e.clientX >= r.left && e.clientX <= r.right && e.clientY >= r.top - 2 && e.clientY <= r.bottom + 3) return SP.errs[+d.dataset.k]; } return null; };
    const spSuggest = async (er) => { await spBoot(); return SP.eng.suggest(er); };
    const spAddPersonal = (w) => SP.eng.addPersonal(w);
    // 그 자리에 그 낱말이 그대로 있을 때만 바꾼다(되돌리기 한 번)
    const spAt = (er, off) => isCell(er.g.loc) ? { ...er.g.loc, path: er.g.loc.path.map((c) => ({ ...c })), off } : { ...er.g.loc, off };
    const spNow = (er) => { const a = spAt(er, er.a); try { return isCell(a) ? doc.getTextInCellByPath(a.sec, a.ppi, P(a), er.a, er.b - er.a) : doc.getTextRange(a.sec, a.para, er.a, er.b - er.a); } catch { return null; } };
    const spReplace = (er, to, quiet) => {
      if (spNow(er) == null || spNow(er).replace(/’/g, "'") !== er.word) { if (!quiet) status("글이 바뀌어 고치지 못했습니다 — 다시 검사합니다"); return false; }
      flushLag(); dropObj(); cellSel = null;
      if (!quiet) snap("spell");
      anchor = spAt(er, er.a); pos = spAt(er, er.b); delSel(); insertPlain(to);
      return true;
    };
    const spMenuItems = (m, er, list) => {
      m.append(el("div", "hwpgridlab", (er.ko ? "맞춤법" : "철자") + (er.msg ? " — " + er.msg : "") + ": 고칠 말"));
      if (list.length) for (const s of list) item(m, s, () => { if (spReplace(er, s)) { changed(); status(`"${er.word}" → "${s}"`); } spSchedule(10); });
      else m.append(el("div", "hwpgridlab", "고칠 말 없음"));
      item(m, "모두 무시", () => { SP.eng.ignore(er.word); spSchedule(10, true); });
      item(m, "사전에 추가", () => { spAddPersonal(er.word); spSchedule(10, true); });
      item(m, "맞춤법 검사… (F8)", spellDialog);
      sepItem(m);
    };
    // 맞춤법 검사 창(F8) — 지금 쪽부터 문서 끝, 다시 처음으로 하나씩
    const spellDialog = async () => {
      if (VO) { status(VO_MSG); return; }
      flushLag(); closeDlg(); closePop();
      await spBoot();
      const bg = el("div", "hwpdlgbg hwpspbg"), d = el("div", "hwpdlg hwpspdlg"); bg.append(d); dlg = bg;
      d.append(el("div", "hwpdlgt", "맞춤법 검사"));
      const where = el("div", "hwpdlgnote"), word = el("div", "hwpspword"), lst = el("select", "fx-select hwpsplist"); lst.size = 6;
      d.append(where, word, lst);
      const btns = el("div", "hwpdlgb"); d.append(btns);
      const B = (t, fn, pri) => { const b = el("button", "fx-btn" + (pri ? " fx-primary" : ""), t); b.onclick = fn; btns.append(b); return b; };
      const start = (rectOf(pos) || {}).pageIndex || 0, n = pages.length;
      let pg = 0, queue = [], cur0 = null, changedAny = false;
      const skip = new Set(), sk = (x) => `${JSON.stringify(x.g.loc)}|${x.a}|${x.word}`;
      const close = () => { closeDlg(); if (changedAny) changed(); focusIme(); spSchedule(10); };
      const next = async () => {
        cur0 = null;
        while (!cur0) {
          if (!queue.length) {
            if (pg >= n) break;
            const i = (start + pg) % n; pg++;
            const c = spCands(i); await spKnow(c.filter((x) => !x.ko).map((x) => x.word));
            queue = c.filter((x) => spBad(x) && !skip.has(sk(x)));
            continue;
          }
          const x = queue.shift();
          if (spBad(x) && !skip.has(sk(x)) && spNow(x) === x.word) cur0 = x;
        }
        if (!cur0) { word.textContent = "맞춤법 검사를 마쳤습니다."; where.textContent = ""; lst.innerHTML = ""; for (const b of [bIgn, bIgnAll, bAdd, bCh, bChAll]) b.disabled = true; status("맞춤법 검사를 마쳤습니다"); return; }
        where.textContent = `${cur0.g.page + 1}쪽 — ${cur0.ko ? "맞춤법" + (cur0.msg ? " (" + cur0.msg + ")" : "") : "사전에 없는 낱말"}`;
        word.textContent = cur0.word;
        dropObj(); cellSel = null; anchor = spAt(cur0, cur0.a); pos = spAt(cur0, cur0.b); showCaret(true);
        const sug = await spSuggest(cur0); lst.innerHTML = ""; for (const s of sug) lst.append(new Option(s, s)); if (sug.length) lst.selectedIndex = 0;
        bCh.disabled = bChAll.disabled = !sug.length;
      };
      const fix = async (all) => {
        const to = lst.value; if (!to || !cur0) return;
        snap("spell");
        if (!all) { if (spReplace(cur0, to, true)) changedAny = true; }
        else {
          // 문서 전체에서 같은 낱말을 모아 뒤에서부터(같은 문단 안 위치가 안 밀리게) 바꾼다
          const w = cur0.word, hits = [], seen = new Set();
          for (let i = 0; i < pages.length; i++) for (const x of spCands(i)) if (x.word === w && (x.ko || SP.eng.badWord(w))) { const k = sk(x); if (!seen.has(k)) { seen.add(k); hits.push(x); } }
          hits.sort((p, q) => (JSON.stringify(q.g.loc) > JSON.stringify(p.g.loc) ? 1 : JSON.stringify(q.g.loc) < JSON.stringify(p.g.loc) ? -1 : q.a - p.a));
          let k = 0; for (const x of hits) if (spReplace(x, to, true)) k++;
          if (k) changedAny = true; status(`"${w}" ${k}곳을 "${to}"(으)로 바꿨습니다`);
        }
        renderAfterEdit(); dirty();
        queue = []; pg = Math.max(0, pg - 1); await next();
      };
      const bIgn = B("이번만 무시", () => { skip.add(sk(cur0)); next(); });
      const bIgnAll = B("모두 무시", () => { SP.eng.ignore(cur0.word); next(); });
      const bAdd = B("사전에 추가", () => { spAddPersonal(cur0.word); next(); });
      const bCh = B("바꾸기", () => fix(false), true), bChAll = B("모두 바꾸기", () => fix(true));
      B("닫기", close);
      d.onkeydown = (e) => { if (e.key === "Escape") { e.preventDefault(); close(); } else if (e.key === "Enter" && !bCh.disabled) { e.preventDefault(); fix(false); } };
      lst.ondblclick = () => fix(false);
      document.body.append(bg);
      await next(); lst.focus();
      return { next, fix, close };
    };
    spHook = (keep, ms) => spSchedule(ms || (keep ? 300 : 700), keep);
    const spellToggle = (v) => { if (VO) return false; SP.on = v == null ? !SP.on : !!v; spSchedule(10); status(SP.on ? "입력할 때 맞춤법 표시를 켰습니다" : "입력할 때 맞춤법 표시를 껐습니다"); return SP.on; };
    const KEYS = [
      ["Ctrl+N,T", "표 만들기"], ["Ctrl+N,I", "그림 넣기"], ["Ctrl+N,C", "차트"], ["Ctrl+N,M", "수식"], ["Ctrl+N,P", "쪽 번호 매기기"], ["Ctrl+N,H", "머리말/꼬리말"],
      ["Ctrl+N,N", "각주"], ["Ctrl+N,E", "미주"], ["Ctrl+N,K", "글자 겹치기"], ["Ctrl+N,R", "덧말"], ["Ctrl+N,O", "메모"], ["Ctrl+K,H", "하이퍼링크"], ["Ctrl+K,B", "책갈피"],
      ["Ctrl+Q,I", "문서 정보·글자 수"], ["F5", "칸 블록(두 번 넓히기, 세 번 표 전체)"], ["F6", "스타일"], ["F7", "편집 용지"], ["F8", "맞춤법 검사"], ["Alt+C", "모양 복사"], ["Alt+L / Alt+T", "글자 / 문단 모양"],
      ["Ctrl+F10", "문자표"], ["Ctrl+1 · 2 · 3~9", "바탕글 · 본문 · 개요 1~7"], ["Ctrl+Insert", "개요 번호"], ["Ctrl+Shift+Insert / Delete", "문단 번호 / 글머리표"],
      ["Ctrl+Enter", "쪽 나누기"], ["Ctrl+Shift+Enter", "단 나누기"], ["Alt+Shift+Enter", "구역 나누기"], ["Ctrl+F · Ctrl+F2 · Ctrl+H", "찾기 · 찾아 바꾸기 · 바꾸기"],
      ["Alt+P · Ctrl+P", "인쇄(PDF)"], ["Ctrl+Shift+A", "AI로 만들기(칸 블록에서는 블록 평균)"], ["칸 블록: M · S · H · W · L", "합치기 · 나누기 · 높이/너비 같게 · 표/셀 속성"], ["칸 블록: Ctrl+Shift+S · A · P", "블록 합계 · 평균 · 곱"],
    ];
    const VKEYS = [["화살표 · Home · End · PageUp/PageDown", "캐럿 옮기기(Shift: 고르기)"], ["Ctrl+Home / End", "문서 처음 / 끝"], ["Ctrl+A · Ctrl+C", "모두 고르기 · 복사"], ["Ctrl+F", "찾기"],
      ["Ctrl+휠", "확대 · 축소"], ["Alt+P · Ctrl+P", "인쇄(PDF)"], ["Ctrl+Q,I", "문서 정보·글자 수"]];
    const keysHelp = () => VO ? dialog("단축키 (보기 전용)", VKEYS.map(([k, t]) => ({ type: "note", label: `${k} — ${t}` })), () => {}, { view: true })
      : dialog("단축키 (한글 기본 배치)", KEYS.map(([k, t]) => ({ type: "note", label: `${k} — ${t}` })), () => {});
    // ---------- hwp 저장 보정 ----------
    // rhwp 가 새로 만든 표의 개체 공통 머리(CTRL_HEADER 'tbl ')를 42바이트로 써서 설명문(BSTR) 자리가 빠진다.
    // 한글이 쓰는 꼴(46바이트: 쪽나눔 방지 INT32 + 빈 설명문)으로 4바이트를 채운다 — pyhwp 같은 엄격한 읽개도 읽게.
    const hwpFix = async (bytes) => {
      try {
        if (!window.XLSX) await Fx.script("xlsx.full.min.js");
        const pipe = async (u8, st) => new Uint8Array(await new Response(new Blob([u8]).stream().pipeThrough(st)).arrayBuffer());
        const cfb = XLSX.CFB.read(bytes, { type: "array" });
        const fh = XLSX.CFB.find(cfb, "/FileHeader"), comp = fh && (fh.content[36] & 1);
        let n = 0;
        for (let i = 0; i < cfb.FullPaths.length; i++) {
          if (!/\/BodyText\/Section\d+$/.test(cfb.FullPaths[i])) continue;
          const ent = cfb.FileIndex[i]; let d = Uint8Array.from(ent.content);
          if (comp) d = await pipe(d, new DecompressionStream("deflate-raw"));
          const dv = new DataView(d.buffer, d.byteOffset, d.byteLength), out = []; let p = 0, ch = 0;
          while (p + 4 <= d.length) {
            const h = dv.getUint32(p, true), tag = h & 0x3ff; let size = h >>> 20, hl = 4;
            if (size === 0xfff) { size = dv.getUint32(p + 4, true); hl = 8; }
            const body = d.subarray(p + hl, p + hl + size);
            const chid = tag === 71 && size >= 4 ? String.fromCharCode(body[3], body[2], body[1], body[0]) : "";
            if (tag === 71 && (chid === "tbl " || chid === "gso ") && size === 42) {
              const nh = new Uint8Array(4), nb = new Uint8Array(46); new DataView(nh.buffer).setUint32(0, (h & 0xfffff) | (46 << 20), true); nb.set(body); out.push(nh, nb); ch++;
            } else out.push(d.subarray(p, p + hl + size));
            p += hl + size;
          }
          if (!ch) continue;
          let nd = new Uint8Array(out.reduce((a, b) => a + b.length, 0)), o = 0; for (const b of out) { nd.set(b, o); o += b.length; }
          if (comp) nd = await pipe(nd, new CompressionStream("deflate-raw"));
          ent.content = nd; ent.size = nd.length; n += ch;
        }
        if (!n) return bytes;
        const fixed = new Uint8Array(XLSX.CFB.write(cfb, { type: "array" }));
        // 보정한 파일을 rhwp 가 다시 읽는지 확인하고, 아니면 원래 것을 쓴다
        try { const t = new rhwp.HwpDocument(fixed); const ok = t.pageCount() > 0; t.free(); if (!ok) return bytes; } catch { return bytes; }
        L(`hwp 저장 보정: 표 머리 ${n}개`);
        return fixed;
      } catch (e) { L("hwp 저장 보정 건너뜀 " + e.message); return bytes; }
    };
    // ---------- AI로 만들기 (공용 FxAI 창) ----------
    const docPlain = () => {
      const out = []; let n = 0;
      try {
        for (let sc = 0; sc < doc.getSectionCount(); sc++) for (let i = 0; i < doc.getParagraphCount(sc); i++) {
          const t = doc.getTextRange(sc, i, 0, doc.getParagraphLength(sc, i)); out.push(t); n += t.length + 1; if (n > 80000) return out.join("\n");
        }
      } catch {}
      return out.join("\n");
    };
    // 빈 줄로 나뉜 문단 · 목록 줄 → 줄마다 한 문단(빈 줄은 버림)
    const aiParas = (text) => text.replace(/\r\n?/g, "\n").split("\n").map((l) => l.replace(/\s+$/, "")).filter((l) => l.trim());
    const aiInsert = (text, { replace } = {}) => {
      if (!pos) throw new Error("캐럿이 없습니다");
      if (selObj) { selObj = null; hideObj(); }
      cellSel = null;
      const sr = selRange();
      snap("ai");
      try {
        if (replace && sr) delSel();
        else if (sr) { pos = { ...sr[1] }; anchor = null; }
        const lines = text.replace(/\r\n?/g, "\n").split("\n").filter((l) => l.trim());
        const isTable = lines.length >= 1 && lines.every((l) => l.includes("\t")) && !isCell(pos);
        if (isTable) {
          const rows = window.FxAI ? FxAI.rows(text) : lines.map((l) => l.split("\t")), cols = Math.max(1, ...rows.map((r) => r.length));
          // 표는 빈 문단에 둔다: 글 중간이면 나누고, 글이 있는 문단이면 앞에 빈 문단을 만든다
          if (pos.off > 0) splitHere();
          let at = pos.para;
          if (lenOf(pos) > 0) { splitHere(); at = pos.para - 1; }
          const t = J(doc.createTableEx(JSON.stringify({ sectionIdx: pos.sec, paraIdx: at, charOffset: 0, rowCount: rows.length, colCount: cols, treatAsChar: false })));
          if (!t || t.ok === false) throw new Error("표를 못 만듦");
          const r = { sec: pos.sec, ppi: t.paraIdx, path: [{ controlIndex: t.controlIdx, cellIndex: 0, cellParaIndex: 0 }] };
          rows.forEach((cells, ri) => cells.forEach((tx, ci) => { tx = tx.trim(); if (tx) doc.insertTextInCellByPath(r.sec, r.ppi, cellPathOf(r, ri * cols + ci), 0, tx); }));
          pos = { ...r, path: r.path.map((c) => ({ ...c })), off: 0 };
        } else {
          const ps = aiParas(text);
          if (!ps.length) throw new Error("넣을 글이 없습니다");
          insertPlain(ps.join("\n"));
        }
      } catch (e) {
        // 반쯤 넣은 것은 되돌린다
        const o = undo.pop(); if (o && o.id != null) { try { doc.restoreSnapshot(o.id); doc.discardSnapshot(o.id); } catch {} pos = o.pos; }
        anchor = null; renderAll(); fixPos(); showCaret(false);
        throw e;
      }
      lastKind = ""; ctrlCache.fill(null); tblCache.fill(null);
      changed(); focusIme();
      status("AI 결과를 넣었습니다 (Ctrl+Z 로 되돌리기)");
    };
    // ---- 표 칸 AI: 칸 블록(cellSel) 또는 칸 안 캐럿(글 선택 없음) → kind "cells", 결과는 칸에 채운다 ----
    // 칸 [줄,칸] 격자: 합친 칸은 왼쪽 위 자리에만 글, 덮인 자리는 null
    const cellGrid = (r) => {
      const cells = cellsOf(r), g = [];
      for (let row = r.r1; row <= r.r2; row++) {
        const line = [];
        for (let col = r.c1; col <= r.c2; col++) { const c = cells.find((x) => x.row <= row && x.row + x.rowSpan - 1 >= row && x.col <= col && x.col + x.colSpan - 1 >= col); line.push(c ? { c, own: c.row === row && c.col === col } : null); }
        g.push(line);
      }
      return g;
    };
    const aiCellRange = () => {
      if (cellSel) return { ...cellSel, path: cellSel.path.map((c) => ({ ...c })), block: true };
      if (!isCell(pos) || selRange()) return null;
      const c = cellCtx(); if (!c) return null;
      return { sec: pos.sec, ppi: pos.ppi, path: pos.path.map((x) => ({ ...x })), r1: c.row, c1: c.col, r2: c.row + (c.rowSpan || 1) - 1, c2: c.col + (c.colSpan || 1) - 1, block: false };
    };
    const aiCellsSel = (r) => window.FxAI.tsv(cellGrid(r).map((l) => l.map((x) => (x && x.own ? cellText(r, x.c.i) : ""))));
    const aiCellsInsert = (r, text, replace) => {
      const grid = window.FxAI.cellsOf(text).map((l) => l.map((x) => String(x == null ? "" : x).trim()));
      if (!grid.length || grid.every((l) => l.every((x) => !x))) throw new Error("넣을 글이 없습니다");
      // 칸 하나(캐럿 칸)에 한 칸짜리 결과 + 「커서 뒤에 넣기」 → 캐럿 자리에 글로(줄은 칸 안 문단으로)
      if (!r.block && !replace && grid.length === 1 && grid[0].length === 1) return aiInsert(text, { replace: false });
      if (selObj) { selObj = null; hideObj(); }
      snap("ai");
      let clipped = 0, added = 0;
      try {
        const pj = JSON.stringify(r.path);
        let dim = J(doc.getTableDimensionsByPath(r.sec, r.ppi, pj));
        const need = r.r1 + grid.length - dim.rowCount;
        for (let k = 0; k < need; k++) { doc.insertTableRowByPath(r.sec, r.ppi, pj, dim.rowCount - 1 + k, true); added++; }
        if (added) dim = J(doc.getTableDimensionsByPath(r.sec, r.ppi, pj));
        const cells = cellsOf(r), done = new Set();
        grid.forEach((line, i) => line.forEach((tx, j) => {
          const row = r.r1 + i, col = r.c1 + j;
          if (col >= dim.colCount) { if (tx) clipped++; return; }
          const c = cells.find((x) => x.row <= row && x.row + x.rowSpan - 1 >= row && x.col <= col && x.col + x.colSpan - 1 >= col);
          if (!c || done.has(c.i)) return;
          done.add(c.i);
          const old = cellText(r, c.i);
          // 바꾸기 → 칸 글을 통째로, 넣기 → 빈 칸은 채우고 글 있는 칸은 뒤에 붙임
          if (replace || !old.trim()) setCellText(r, c.i, tx);
          else if (tx) setCellText(r, c.i, old + " " + tx);
        }));
      } catch (e) {
        const o = undo.pop(); if (o && o.id != null) { try { doc.restoreSnapshot(o.id); doc.discardSnapshot(o.id); } catch {} pos = o.pos; }
        anchor = null; renderAll(); fixPos(); showCaret(false);
        throw e;
      }
      // 캐럿은 채운 범위 왼쪽 위 칸
      const first = cellsOf(r).find((x) => x.row <= r.r1 && x.row + x.rowSpan - 1 >= r.r1 && x.col <= r.c1 && x.col + x.colSpan - 1 >= r.c1);
      if (first) pos = { sec: r.sec, ppi: r.ppi, path: J(cellPathOf(r, first.i)), off: 0 };
      cellSel = null; anchor = null; lastKind = "";
      refresh(`AI 결과를 표 칸 ${grid.length}줄에 넣었습니다` + (added ? ` — 줄 ${added}개 늘림` : "") + (clipped ? ` — 표보다 넓은 ${clipped}칸은 버림` : "") + " (Ctrl+Z 로 되돌리기)");
      focusIme();
    };
    const aiAdapter = () => {
      flushLag();
      const cr = aiCellRange();
      if (cr) return { kind: "cells", selection: () => aiCellsSel(cr), context: docPlain, insert: (text, { replace } = {}) => aiCellsInsert(cr, text, !!replace), canReplace: true };
      return { kind: "text", selection: () => selText(), context: docPlain, insert: aiInsert, canReplace: !!selRange() };
    };
    const aiOpen = () => {
      if (VO) { status(VO_MSG); return; }
      if (!window.FxAI) { status("AI 기능을 불러오지 못했습니다"); return; }
      if (!pos) { status("본문을 먼저 누르세요"); return; }
      FxAI.open(aiAdapter());
    };
    // VS Code 단축키·명령 팔레트(app.js 의 aiOpen)가 쓰는 어댑터. 칸 블록에서 Ctrl+Shift+A 는 한글처럼 블록 평균 → null 을 돌려 AI 창을 안 연다
    if (window.Fx && !VO) Fx.aiAdapter = () => { if (cellSel) { if (Date.now() - blockKeyAt > 600) blockCalc("avg"); return null; } return aiAdapter(); };   // 웹뷰 키로 이미 했으면 두 번 안 함
    // ---- 도구 줄 ----
    // 묶음(.fx-group) 단위로 도구 줄을 채운다
    let grp = null;
    // ed=true 인 묶음은 고치는 도구 — 보기 전용이면 도구 줄에 붙이지 않는다(syncTools 가 쓰므로 만들기는 한다)
    const group = (ed) => { grp = el("div", "fx-group"); if (!(VO && ed)) bar.append(grp); return grp; };
    const tb = (label, title, fn) => { const b = el("button", "fx-btn", label); b.title = title; b.onmousedown = (e) => e.preventDefault(); b.onclick = () => { fn(); focusIme(); }; grp.append(b); return b; };
    const popBtn = (label, title, build) => {
      const b = el("button", "fx-btn hwppopbtn", label); b.title = title; b.onmousedown = (e) => e.preventDefault();
      b.onclick = () => { if (pop && pop.dataset.of === title) return closePop(); const r = b.getBoundingClientRect(); openPop(r.left, r.bottom + 2, build).dataset.of = title; };
      grp.append(b); return b;
    };
    const svgIcon = (d) => `<svg viewBox="0 0 16 16" width="16" height="16"><path d="${d}" stroke="currentColor" stroke-width="1.5" fill="none"/></svg>`;
    // 차림표(한글의 파일·편집·보기·입력·서식·쪽·표·도구)
    group().classList.add("hwpmenubar");
    const mi = (m, label, fn, off) => item(m, label, fn, off);
    if (VO) {
      // 보기 전용 차림표: 파일(PDF·인쇄·문서 정보) · 편집(고르기·복사·찾기) · 보기(눈금자·확대·쪽 옮기기) · 도구(문서 정보·메모·단축키)
      popBtn("파일", "파일 차림표", (m) => {
        mi(m, "PDF로 저장하기…", () => exportPdf(false), typeof Fx.exportPdf !== "function");
        mi(m, "인쇄… (Alt+P)", () => exportPdf(true), typeof Fx.exportPdf !== "function");
        sepItem(m); mi(m, "문서 정보·글자 수… (Ctrl+Q,I)", docInfo);
      });
      popBtn("편집", "편집 차림표", (m) => {
        mi(m, "복사하기 (Ctrl+C)", () => { focusIme(); document.execCommand("copy"); }, !selRange());
        mi(m, "모두 고르기 (Ctrl+A)", selectAll); sepItem(m);
        mi(m, "찾기 (Ctrl+F)", () => { fIn.focus(); fIn.select(); });
      });
      popBtn("보기", "보기 차림표", (m) => {
        mi(m, (rulerOn ? "✓ " : "") + "눈금자", () => { rulerOn = !rulerOn; rulerSync(); });
        sepItem(m);
        for (const [v, t] of [["width", "폭 맞춤"], ["page", "쪽 맞춤"], ["multi2", "여러 쪽: 두 쪽"], ["multi3", "여러 쪽: 세 쪽"], ["multi4", "여러 쪽: 네 쪽"]]) mi(m, t, () => setZoom(v));
        sepItem(m);
        mi(m, "앞 쪽", () => gotoPage(-1)); mi(m, "다음 쪽", () => gotoPage(1));
      });
      popBtn("도구", "도구 차림표", (m) => {
        mi(m, "글자 수 세기·문서 정보… (Ctrl+Q,I)", docInfo); mi(m, "메모 목록…", memoListDlg);
        sepItem(m); mi(m, "단축키 목록 (F1)", keysHelp);
      });
    } else {
    popBtn("파일", "파일 차림표", (m) => {
      mi(m, "PDF로 저장하기…", () => exportPdf(false), typeof Fx.exportPdf !== "function");
      mi(m, "인쇄… (Alt+P)", () => exportPdf(true), typeof Fx.exportPdf !== "function");
      sepItem(m); mi(m, "문서 정보·글자 수… (Ctrl+Q,I)", docInfo);
    });
    popBtn("편집", "편집 차림표", (m) => {
      mi(m, "되돌리기 (Ctrl+Z)", () => travel(undo, redo)); mi(m, "다시 실행 (Ctrl+Y)", () => travel(redo, undo)); sepItem(m);
      mi(m, "모두 고르기 (Ctrl+A)", selectAll); mi(m, "모양 복사 (Alt+C)", shapeCopy); sepItem(m);
      mi(m, "찾기 (Ctrl+F)", () => { fIn.focus(); fIn.select(); }); mi(m, "찾아 바꾸기… (Ctrl+F2)", replaceDlg);
    });
    popBtn("보기", "보기 차림표", (m) => {
      mi(m, (rulerOn ? "✓ " : "") + "눈금자", () => { rulerOn = !rulerOn; rulerSync(); });
      sepItem(m);
      for (const [v, t] of [["width", "폭 맞춤"], ["page", "쪽 맞춤"], ["multi2", "여러 쪽: 두 쪽"], ["multi3", "여러 쪽: 세 쪽"], ["multi4", "여러 쪽: 네 쪽"]]) mi(m, t, () => setZoom(v));
    });
    popBtn("입력", "입력 차림표", (m) => {
      mi(m, "표 만들기… (Ctrl+N,T)", tableNewDlg); mi(m, "그림 (Ctrl+N,I)", () => insertPicture()); mi(m, "차트 (Ctrl+N,C)", () => insertChart());
      mi(m, "수식… (Ctrl+N,M)", equationDlg); mi(m, "문자표… (Ctrl+F10)", symbolPop); sepItem(m);
      mi(m, "각주… (Ctrl+N,N)", () => noteIn(false)); mi(m, "미주… (Ctrl+N,E)", () => noteIn(true)); sepItem(m);
      mi(m, "글자 겹치기… (Ctrl+N,K)", overlapDlg); mi(m, "덧말 넣기… (Ctrl+N,R)", rubyDlg);
      mi(m, "하이퍼링크… (Ctrl+K,H)", linkDlg); mi(m, "책갈피… (Ctrl+K,B)", bookmarkDlg);
      mi(m, "메모 넣기… (Ctrl+N,O)", memoDlg); mi(m, "메모 목록…", memoListDlg); sepItem(m);
      mi(m, "차례 만들기", tocInsert);
    });
    popBtn("서식", "서식 차림표", (m) => {
      mi(m, "글자 모양… (Alt+L)", charDlg); mi(m, "문단 모양… (Alt+T)", paraDlg); mi(m, "스타일… (F6)", styleDlg); sepItem(m);
      mi(m, "문단 테두리/배경…", paraBorderDlg); mi(m, "탭 설정…", tabDlg); sepItem(m);
      mi(m, "개요 번호 (Ctrl+Insert)", outlineToggle); mi(m, "한 수준 아래로 (Ctrl+Num -)", () => outlineLevel(1)); mi(m, "한 수준 위로 (Ctrl+Num +)", () => outlineLevel(-1));
      mi(m, "문단 번호 (Ctrl+Shift+Insert)", () => listFmt("Number")); mi(m, "글머리표 (Ctrl+Shift+Delete)", () => listFmt("Bullet"));
    });
    popBtn("쪽", "쪽 차림표", (m) => {
      mi(m, "편집 용지… (F7)", pageSetupDlg); mi(m, "단… ", columnsDlg); mi(m, "쪽 테두리/배경…", pageBorderDlg); sepItem(m);
      mi(m, "머리말/꼬리말… (Ctrl+N,H)", () => hfFullDlg(true)); mi(m, "쪽 번호 매기기… (Ctrl+N,P)", pageNumDlg); mi(m, "현재 쪽만 감추기…", hideDlg); mi(m, "바탕쪽…", masterDlg); sepItem(m);
      mi(m, "쪽 나누기 (Ctrl+Enter)", pageBreak, !pos || isCell(pos)); mi(m, "단 나누기 (Ctrl+Shift+Enter)", columnBreak, !pos || isCell(pos)); mi(m, "구역 나누기 (Alt+Shift+Enter)", sectionBreak, !pos || isCell(pos));
    });
    popBtn("표", "표 차림표", (m) => {
      const inCell = isCell(pos);
      mi(m, "표 만들기… (Ctrl+N,T)", tableNewDlg); mi(m, "표/셀 속성… (칸 블록에서 L)", tablePropsDlg, !inCell); sepItem(m);
      mi(m, "칸 블록 (F5)", cellBlockKey, !inCell); mi(m, "칸 너비를 같게 (W)", () => cellEqual("width"), !inCell); mi(m, "칸 높이를 같게 (H)", () => cellEqual("height"), !inCell);
      mi(m, "칸 내용 지우기 (Delete)", cellClear, !inCell); sepItem(m);
      mi(m, "블록 합계 (Ctrl+Shift+S)", () => blockCalc("sum"), !inCell); mi(m, "블록 평균 (Ctrl+Shift+A)", () => blockCalc("avg"), !inCell); mi(m, "블록 곱 (Ctrl+Shift+P)", () => blockCalc("prod"), !inCell); mi(m, "계산식…", formulaDlg, !inCell); sepItem(m);
      mi(m, "표를 글로", tableToText, !inCell); mi(m, "글을 표로…", textToTable, inCell || !selRange()); sepItem(m);
      mi(m, "표 지우기", () => tableOp("tableDel"), !inCell);
    });
    popBtn("도구", "도구 차림표", (m) => {
      mi(m, "글자 수 세기·문서 정보… (Ctrl+Q,I)", docInfo); mi(m, "맞춤법 검사… (F8)", spellDialog); mi(m, (SP.on ? "✓ " : "") + "입력할 때 맞춤법 표시", () => spellToggle());
      sepItem(m); mi(m, "단축키 목록 (F1)", keysHelp);
    });
    }
    group(true);
    const styleSel = el("select", "fx-select hwpstyle"); styleSel.title = "스타일 (F6 · Ctrl+1 바탕글 · Ctrl+2 본문 · Ctrl+3~9 개요 1~7)";
    const fillStyles = () => { const cur = styleSel.value; styleSel.innerHTML = ""; for (const st of styles().filter((x) => x.type === 0)) { const o = el("option", null, st.name); o.value = st.id; styleSel.append(o); } if (cur) styleSel.value = cur; };
    fillStyles();
    styleSel.onmousedown = () => fillStyles();
    styleSel.onchange = () => { applyStyleId(+styleSel.value); focusIme(); };
    grp.append(styleSel);
    tb("↶", "되돌리기 (Ctrl+Z)", () => travel(undo, redo));
    tb("↷", "다시 하기 (Ctrl+Y)", () => travel(redo, undo));
    // 글자
    group(true);
    const fontSel = el("select", "fx-select hwpfont"); fontSel.title = "글꼴";
    for (const f of FONTS) { const o = el("option", null, f); o.value = f; fontSel.append(o); }
    fontSel.onchange = () => { charFmt({ fontName: fontSel.value }); focusIme(); };
    grp.append(fontSel);
    const sizeIn = el("input", "fx-input hwpsize"); sizeIn.title = "글자 크기(pt)"; sizeIn.setAttribute("list", "hwpsizes"); sizeIn.size = 3;
    const dl = el("datalist"); dl.id = "hwpsizes"; for (const s of SIZES) { const o = el("option"); o.value = s; dl.append(o); }
    const applySize = () => { const v = parseFloat(sizeIn.value); if (v > 0 && v < 1000) charFmt({ fontSize: Math.round(v * 100) }); focusIme(); };
    sizeIn.onchange = applySize; sizeIn.onkeydown = (e) => { if (e.key === "Enter") { e.preventDefault(); applySize(); } };
    grp.append(sizeIn, dl);
    const bump = (d) => { const cur = sizeOf() / 100; const i = d > 0 ? SIZES.find((s) => s > cur) : [...SIZES].reverse().find((s) => s < cur); charFmt({ fontSize: Math.round((i || Math.max(1, cur + d)) * 100) }); };
    tb("가+", "글자 크게 (Ctrl+])", () => bump(1));
    tb("가-", "글자 작게 (Ctrl+[)", () => bump(-1));
    const bB = tb("가", "굵게 (Ctrl+B)", () => toggle("bold")); bB.style.fontWeight = "bold";
    const bI = tb("가", "기울임 (Ctrl+I)", () => toggle("italic")); bI.style.fontStyle = "italic";
    const bU = tb("가", "밑줄 (Ctrl+U)", () => toggle("underline")); bU.style.textDecoration = "underline";
    const bS = tb("가", "취소선", () => toggle("strikethrough")); bS.style.textDecoration = "line-through";
    const bSup = tb("", "위 첨자", () => charFmt({ superscript: !curChar().superscript, subscript: false })); bSup.innerHTML = "x<sup>2</sup>";
    const bSub = tb("", "아래 첨자", () => charFmt({ subscript: !curChar().subscript, superscript: false })); bSub.innerHTML = "x<sub>2</sub>";
    // 색: 단추는 마지막 색을 바로 입히고, ▾ 는 색판(.fx-swatches)
    // 색 판은 공용(lib/fxshape.js) — set("#rrggbb"), 없음은 onNone
    const swatches = (m, set, cur, noneLabel, onNone) => {
      m.append(window.FxShape.swatches((c) => { closePop(); if (c) set(c.toLowerCase()); else onNone && onNone(); focusIme(); }, { none: noneLabel, cur: cur && cur() }));
    };
    const colorBtn = (label, title, key, init, noneLabel) => {
      let cur = init;
      const b = tb("", title, () => charFmt({ [key]: cur }));
      const t = el("span", "hwpclrt", label), cb = el("span", "hwpclrbar"); cb.style.background = cur; t.append(cb); b.append(t);
      const set = (c) => { cur = c; cb.style.background = c; charFmt({ [key]: c }); };
      popBtn("▾", title + " 고르기", (m) => swatches(m, set, () => cur, noneLabel, noneLabel && (() => set("#ffffff")))).classList.add("hwpdrop");
      return b;
    };
    colorBtn("가", "글자 색", "textColor", "#c00000");
    colorBtn("형", "형광펜", "shadeColor", "#ffff00", "형광펜 없음");
    // 문단
    group(true);
    const AL = [["left", "왼쪽 맞춤", "M2 3h12M2 6.5h8M2 10h12M2 13.5h8"], ["center", "가운데 맞춤", "M2 3h12M4 6.5h8M2 10h12M4 13.5h8"], ["right", "오른쪽 맞춤", "M2 3h12M6 6.5h8M2 10h12M6 13.5h8"], ["justify", "양쪽 맞춤", "M2 3h12M2 6.5h12M2 10h12M2 13.5h12"], ["distribute", "배분 맞춤", "M2 3h12M2 6.5h12M2 10h12M2 13.5h2M7 13.5h2M12 13.5h2"]];
    const alBtns = {};
    for (const [k, t, d] of AL) { const b = tb("", t, () => paraFmt({ alignment: k })); b.innerHTML = svgIcon(d); alBtns[k] = b; }
    const lsSel = el("select", "fx-select hwpls"); lsSel.title = "줄 간격";
    for (const s of SPACINGS) { const o = el("option", null, `줄 ${s}%`); o.value = s; lsSel.append(o); }
    lsSel.onchange = () => { paraFmt({ lineSpacing: +lsSel.value, lineSpacingType: "Percent" }); focusIme(); };
    grp.append(lsSel);
    tb("", "왼쪽 여백 줄이기", () => paraFmt((p) => ({ marginLeft: Math.max(0, (p.marginLeftRaw || 0) - 2000) }))).innerHTML = svgIcon("M7 3h7M7 6.5h7M7 10h7M2 13.5h12M5 5L2 8l3 3");
    tb("", "왼쪽 여백 늘리기", () => paraFmt((p) => ({ marginLeft: (p.marginLeftRaw || 0) + 2000 }))).innerHTML = svgIcon("M7 3h7M7 6.5h7M7 10h7M2 13.5h12M2 5l3 3-3 3");
    const bBul = tb("", "글머리표 (다시 누르면 없앰)", () => listFmt("Bullet")); bBul.innerHTML = svgIcon("M6 4h8M6 8h8M6 12h8") .replace("</svg>", '<circle cx="3" cy="4" r="1.2" fill="currentColor"/><circle cx="3" cy="8" r="1.2" fill="currentColor"/><circle cx="3" cy="12" r="1.2" fill="currentColor"/></svg>');
    const bNum = tb("", "문단 번호 (다시 누르면 없앰)", () => listFmt("Number")); bNum.innerHTML = svgIcon("M7 4h7M7 8h7M7 12h7").replace("</svg>", '<text x="1" y="6" font-size="5" fill="currentColor">1</text><text x="1" y="10" font-size="5" fill="currentColor">2</text><text x="1" y="14" font-size="5" fill="currentColor">3</text></svg>');
    tb("", "문단 모양… (Alt+T)", () => paraDlg()).textContent = "문단…";
    tb("", "첫 줄 들여쓰기 (다시 누르면 없앰)", () => paraFmt((p) => ({ indent: (p.indentRaw || 0) > 0 ? 0 : 2000 }))).innerHTML = svgIcon("M6 3h8M2 6.5h12M2 10h12M2 13.5h12");
    // 넣기
    group(true);
    popBtn("표 ▾", "표", tablePicker);
    tb("그림", "그림 넣기 (파일에서)", () => insertPicture());
    tb("차트", "차트 넣기 — 진짜 차트 개체(두 번 눌러 고침)", () => insertChart());
    popBtn("도형 ▾", "도형", shapePicker);
    popBtn("쪽 ▾", "쪽", (m) => {
      item(m, "머리말…", () => hfDlg(true));
      item(m, "꼬리말…", () => hfDlg(false));
      item(m, "쪽 번호…", pageNumDlg);
      item(m, "각주…", () => noteIn(false), !pos);
      item(m, "미주…", () => noteIn(true), !pos);
      item(m, "머리말/꼬리말 여러 줄·서식…", () => hfFullDlg(true));
      item(m, "편집 용지… (F7)", pageSetupDlg);
      sepItem(m);
      item(m, "쪽 나누기 (Ctrl+Enter)", pageBreak, !pos || isCell(pos));
    });
    // 개체(고른 도형·그림)
    group(true);
    const objBtns = [];
    const ob = (b) => (objBtns.push(b), b);
    ob(tb("", "오른쪽으로 90° 돌리기", () => objRotate(90))).innerHTML = svgIcon("M12.5 5.5A5 5 0 1 0 13 9M13 2v3.5H9.5");
    ob(tb("", "왼쪽으로 90° 돌리기", () => objRotate(-90))).innerHTML = svgIcon("M3.5 5.5A5 5 0 1 1 3 9M3 2v3.5h3.5");
    ob(tb("", "좌우 반전", () => objFlip("horzFlip"))).innerHTML = svgIcon("M8 1v14M6 4L2 12h4zM10 4l4 8h-4z");
    ob(tb("", "상하 반전", () => objFlip("vertFlip"))).innerHTML = svgIcon("M1 8h14M4 6L12 2v4zM4 10l8 4v-4z");
    let lastFill = "#fff2cc", lastLine = "#000000";
    ob(popBtn("채우기 ▾", "채우기 색", (m) => swatches(m, (c) => { lastFill = c; objFill(c); }, () => lastFill, "채우기 없음", () => objFill(null))));
    const WIDTHS = [[33, "0.12mm"], [85, "0.3mm"], [142, "0.5mm"], [283, "1mm"], [567, "2mm"]];
    const LTYPES = [[1, "실선"], [2, "파선"], [3, "점선"]];
    ob(popBtn("선 ▾", "선 색·굵기·종류", (m) => {
      m.append(el("div", "hwpgridlab", "선 색"));
      swatches(m, (c) => { lastLine = c; objLine({ borderColor: c }); }, () => lastLine);
      sepItem(m); m.append(el("div", "hwpgridlab", "선 굵기"));
      for (const [w, t] of WIDTHS) item(m, t, () => objLine({ borderWidth: w }));
      sepItem(m); m.append(el("div", "hwpgridlab", "선 종류"));
      for (const [v, t] of LTYPES) item(m, t, () => objLine({ lineType: v }), selObj && selObj.type !== "shape");
      sepItem(m); m.append(el("div", "hwpgridlab", "화살표 (선·호)"));
      for (const [v, t] of [["none", "없음"], ["end", "끝 화살표"], ["start", "시작 화살표"], ["both", "양쪽 화살표"]]) item(m, t, () => objLine({ arrowStart: v === "start" || v === "both" ? 1 : 0, arrowEnd: v === "end" || v === "both" ? 1 : 0 }), selObj && selObj.type !== "shape");
      for (const [v, t] of ARROWS.slice(2)) item(m, "끝 모양: " + t, () => objLine({ arrowEnd: v }), selObj && selObj.type !== "shape");
    }));
    ob(tb("효과", "그림 효과·자르기 (밝기·대비·회색조·흑백)", picFxDlg));
    // 찾기 · 바꾸기 (Ctrl+F · Ctrl+H)
    group();
    const fIn = el("input", "fx-input hwpfind"); fIn.placeholder = "찾을 글자 (Ctrl+F)"; fIn.size = 12;
    const rIn = el("input", "fx-input hwpfind"); rIn.placeholder = "바꿀 글자 (Ctrl+H)"; rIn.size = 12;
    if (VO) grp.append(fIn); else grp.append(fIn, rIn);   // 보기 전용: 찾기만
    const findNext = () => {
      const q = fIn.value; if (!q || !pos) return false;
      const sr = selRange(), from = sr ? sr[1] : pos;
      const fs = from.sec, fp = isCell(from) ? from.ppi : from.para, fo = isCell(from) ? 1 : from.off;
      let r = null; try { r = J(doc.searchText(q, fs, fp, fo, true, false, true)); } catch (e) { status("찾기 실패: " + e.message); return false; }
      if (!r || !r.found) { status(`"${q}" 없음`); return false; }
      const cc = r.cellContext;
      const at = cc ? { sec: r.sec, ppi: cc.parentPara, path: [{ controlIndex: cc.ctrlIdx, cellIndex: cc.cellIdx, cellParaIndex: cc.cellPara }], off: r.charOffset } : { sec: r.sec, para: r.para, off: r.charOffset };
      dropObj(); cellSel = null; anchor = at; pos = { ...at, off: at.off + r.length }; showCaret(true);
      status(`찾음${r.wrapped ? " (처음부터 다시)" : ""} — 모두 ${r.totalMatchCount ?? "?"}곳`);
      return true;
    };
    const replaceNext = () => {
      if (VO) { findNext(); return; }
      const q = fIn.value; if (!q) return;
      if (selRange() && selText() === q) { snap("replace"); delSel(); insertPlain(rIn.value); changed(); }
      findNext();
    };
    const replaceAll = () => {
      const q = fIn.value; if (VO || !q) return;
      snap("replace");
      const res = doc.replaceAll(q, rIn.value, true);
      let n = 0;
      try { const j = JSON.parse(res); n = j.count ?? j.replaced ?? j.n ?? (j.ok ? 1 : 0); } catch { n = /\d+/.test(res) ? +res.match(/\d+/)[0] : 0; }
      if (n) { dropObj(); anchor = null; renderAll(); if (pos) { try { pos = { ...pos, off: Math.min(pos.off, lenOf(pos)) }; } catch {} showCaret(false); } dirty(); }
      status(n ? `${n}곳 바꿈` : `"${q}" 없음`);
    };
    const fb = (label, title, fn) => { const b = el("button", "fx-btn", label); b.title = title; b.onmousedown = (e) => e.preventDefault(); b.onclick = fn; grp.append(b); return b; };
    fb("다음", "다음 찾기 (Enter)", () => findNext());
    if (!VO) { fb("바꾸기", "하나씩 바꾸기", replaceNext); fb("모두 바꾸기", "모두 바꾸기", replaceAll); }
    fIn.onkeydown = (e) => { if (e.key === "Enter") { e.preventDefault(); findNext(); } else if (e.key === "Escape") { e.preventDefault(); focusIme(); } };
    rIn.onkeydown = (e) => { if (e.key === "Enter") { e.preventDefault(); replaceNext(); } else if (e.key === "Escape") { e.preventDefault(); focusIme(); } };
    // 확대 · 축소
    group();
    const zSel = el("select", "fx-select hwpzoom"); zSel.title = "확대 (Ctrl+휠)";
    for (const [v, t] of [["width", "폭 맞춤"], ["page", "쪽 맞춤"], ["0.5", "50%"], ["0.75", "75%"], ["1", "100%"], ["1.25", "125%"], ["1.5", "150%"], ["2", "200%"], ["multi2", "두 쪽"], ["multi3", "세 쪽"], ["multi4", "네 쪽"]]) { const o = el("option", null, t); o.value = v; zSel.append(o); }
    zSel.onchange = () => { setZoom(zSel.value === "width" || zSel.value === "page" || /^multi/.test(zSel.value) ? zSel.value : +zSel.value); focusIme(); };
    grp.append(zSel);
    if (VO) {
      // 보기 전용: 쪽 옮기기 · PDF 단추(고치는 묶음이 빠진 자리를 보기 도구로)
      group();
      tb("", "앞 쪽", () => gotoPage(-1)).innerHTML = svgIcon("M4 10l4-4 4 4");
      tb("", "다음 쪽", () => gotoPage(1)).innerHTML = svgIcon("M4 6l4 4 4-4");
      group();
      tb("PDF", "PDF로 저장하기", () => exportPdf(false)).disabled = typeof Fx.exportPdf !== "function";
    }

    // 캐럿 자리의 서식을 도구 줄에 보여 준다
    function syncTools() {
      if (!pos) return;
      const sr = selRange();
      const pr = (sr ? charProps(sr[0], sr[0].off) : charProps(pos, Math.max(0, pos.off - 1))) || {};
      const pp = pend && sameList(pend.at, pos) && cmp(pend.at, pos) === 0 ? pend.props : {};
      const v = (k) => pp[k] != null ? pp[k] : pr[k];
      for (const b of objBtns) b.disabled = !selObj;
      bS.classList.toggle("on", !!v("strikethrough")); bSup.classList.toggle("on", !!v("superscript")); bSub.classList.toggle("on", !!v("subscript"));
      bB.classList.toggle("on", !!v("bold")); bI.classList.toggle("on", !!v("italic")); bU.classList.toggle("on", !!v("underline"));
      const fam = pp.fontName || pr.fontFamily || "";
      if (fam && document.activeElement !== fontSel) {
        if (![...fontSel.options].some((o) => o.value === fam)) { const o = el("option", null, fam); o.value = fam; o.dataset.extra = "1"; fontSel.append(o); }
        fontSel.value = fam;
      }
      const sz = v("fontSize"); if (sz && document.activeElement !== sizeIn) sizeIn.value = String(Math.round(sz) / 100);
      const ppr = paraProps(pos) || {};
      for (const k in alBtns) alBtns[k].classList.toggle("on", ppr.alignment === k);
      bBul.classList.toggle("on", ppr.headType === "Bullet"); bNum.classList.toggle("on", ppr.headType === "Number");
      if (ppr.lineSpacing && ppr.lineSpacingType === "Percent" && document.activeElement !== lsSel) {
        const ls = Math.round(ppr.lineSpacing);
        if (![...lsSel.options].some((o) => +o.value === ls)) { const o = el("option", null, `줄 ${ls}%`); o.value = ls; lsSel.append(o); }
        lsSel.value = String(ls);
      }
      if (document.activeElement !== styleSel) { const st = styleAt(); if (st) { if (![...styleSel.options].some((o) => +o.value === st.id)) fillStyles(); styleSel.value = String(st.id); } }
      rulerSync();
    }

    if (VO) showBanner("보기 전용 — 읽기·찾기·복사·확대·PDF 저장만 됩니다. 문서는 바뀌지 않습니다.");
    else showBanner("쪽 위를 눌러 바로 고칩니다 — 차림표(파일·편집·보기·입력·서식·쪽·표·도구)와 한글 단축키(Ctrl+N,T 표 · F5 칸 블록 · F7 편집 용지 · Alt+C 모양 복사 · F1 단축키 목록)를 씁니다. 개체는 눌러 고른 뒤 끌어 옮기고 모서리로 크기, Ctrl+S 저장.");
    view.innerHTML = "";
    view.append(ruler);
    renderAll();
    pos = fromHit(J(doc.hitTest(0, 0, 0))); anchor = null;
    if (pos) { showCaret(false); focusIme(); }
    rulerSync(); requestAnimationFrame(() => rulerSync());

    window.__fxCleanup = () => { offs.forEach((f) => f()); if (SP.eng) SP.eng.destroy(); vr.destroy(); view.classList.remove("hwp-vr"); closePop(); closeDlg(); clearTimeout(fullTimer); clearTimeout(idleTimer); view.classList.remove("hwpmulti"); try { doc.free(); } catch {} };
    const state = {
      get doc() { return doc; },
      getBytes: async () => { flushLag(); return ext === "hwpx" ? doc.exportHwpx() : await hwpFix(doc.exportHwp()); },
      // 시험용
      _t: { get pos() { return pos; }, set pos(v) { pos = v; anchor = null; showCaret(false); }, get anchor() { return anchor; }, set anchor(v) { anchor = v; showCaret(false); }, get selObj() { return selObj; }, set selObj(v) { if (v) pickObj(v); else dropObj(); }, get cellSel() { return cellSel; }, get pages() { return pages; }, insertPictureBytes, insertShape, insertPrst, insertTable, tableOp, objZ, insertChart, chartDlg, blockCalc, tableToText, textToTable, tablePropsDlg, cellSelRange, docInfo, pdfPages, exportPdf, replaceWithFormat, applyStyleId, applyStyleName, setZoom, polyPoints, aiAdapter, flushLag, get lag() { return lag; }, aiOpen, spellDialog, spellToggle, spRun, spellErrors: () => SP.errs.map((x) => x.word), spellEls: () => SP.els.length, undo: () => travel(undo, redo), redo: () => travel(redo, undo), renderAll, drawVisible },
    };
    return state;
  };
})();
