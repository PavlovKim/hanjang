// docx 맞춤법 검사 — 인터넷 없이.
//  · 영어: nspell(MIT) + 영어 hunspell 사전(SCOWL en_US, MIT/BSD) 을 웹 워커에서(lib/spell/).
//  · 한국어: 자유 라이선스(MIT·Apache 등)로 쓸 수 있는 한국어 hunspell 사전이 없다(hunspell-dict-ko 완성본은 GPL-3.0) →
//    규칙 기반(흔한 오기·혼동어·띄어쓰기·사이시옷 등 수백 개, 직접 작성)만 본다. 규칙에 없는 말은 표시하지 않는다(틀린 경고보다 낫다).
//  · 틀린 낱말은 쪽 위 겹침층에 빨간 물결 밑줄, 우클릭하면 고칠 말 · 사전에 추가 · 모두 무시.

// 한국어 규칙은 공용 파일 lib/spell/ko-rules.json(직접 작성, build/make-ko-rules.mjs 로 만듦)과 검사기 lib/spell/ko-spell.js — pptx·hwp 도 같은 것을 쓴다
import "../ext/media/lib/spell/ko-spell.js";
import "../ext/media/lib/spell/fxspell.js";   // 공용 엔진(사전 일꾼 · 한국어 규칙 · 개인 사전 · 낱말 나누기) — pptx·hwp 와 같은 것
const WAVE = "url(\"data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='6' height='3'%3E%3Cpath d='M0 2.5 Q1.5 0 3 1.5 T6 0.5' fill='none' stroke='%23e0281e' stroke-width='0.9'/%3E%3C/svg%3E\")";
export function startSpell({ getView, host, media, log = () => {}, onCount = () => {} }) {
  let on = true, errors = [], timer = 0, drawTimer = 0, gen = 0;
  const eng = globalThis.FxSpell.engine({ media, log });
  const boot = () => eng.boot();
  // 문서 → 검사할 낱말. 문단(글자 덩어리) 노드마다 결과를 기억해 두고(노드는 바뀌지 않는 값) 바뀐 문단만 다시 본다
  const blockCache = new WeakMap();
  function scanBlock(node) {
    let hit = blockCache.get(node); if (hit) return hit;
    let text = "", map = [];
    node.forEach((ch, off) => {
      if (ch.isText) { for (let i = 0; i < ch.text.length; i++) map.push(1 + off + i); text += ch.text; }
      else { map.push(1 + off); text += "\uFFFC"; }
    });
    const en = [], ko_ = [];
    if (text.trim()) {
      for (const w of eng.enWords(text)) en.push({ word: w.word, from: map[w.a], to: map[w.b - 1] + 1 });
      for (const e of eng.koWords(text)) ko_.push({ ...e, from: map[e.a], to: map[e.b - 1] + 1 });
    }
    hit = { en, ko: ko_ }; blockCache.set(node, hit); return hit;
  }
  function scan(doc) {
    const en = [], ko = [];
    doc.descendants((node, pos) => {
      if (!node.isTextblock) return true;
      const r = scanBlock(node);
      for (const x of r.en) en.push({ ...x, from: pos + x.from, to: pos + x.to });
      for (const x of r.ko) ko.push({ ...x, from: pos + x.from, to: pos + x.to });
      return false;
    });
    return { en, ko };
  }
  async function check() {
    const v = getView(); if (!on || !v) { errors = []; draw(); return; }
    await boot();
    const my = ++gen, { en, ko } = scan(v.state.doc);
    await eng.know(en.map((x) => x.word));
    if (my !== gen) return;
    errors = [...en, ...ko].filter((x) => eng.isBad(x) && x.from != null && x.to > x.from);
    onCount(errors.length);
    draw();
  }
  const schedule = (ms = 700) => { clearTimeout(timer); timer = setTimeout(() => check().catch((e) => log("맞춤법 검사 실패 " + e.message)), ms); };

  // ---- 그리기: 쪽마다 겹침층 ----
  // 보이는 쪽(앞뒤 한 쪽 더)만 그린다 — 200쪽 문서에서도 가볍게. 굴리면 다시 그린다
  function visiblePages() {
    const out = [], H = innerHeight;
    for (const pg of host.querySelectorAll(".layout-page")) { const r = pg.getBoundingClientRect(); if (r.bottom > -H && r.top < 2 * H) out.push(pg); }
    return out;
  }
  function draw() {
    for (const l of host.querySelectorAll(".fxsp-layer")) l.remove();
    if (!on || !errors.length) return;
    const sorted = errors.map((e, k) => [e, k]).sort((a, b) => a[0].from - b[0].from);
    for (const page of visiblePages()) {
      const idx = [];
      for (const sp of page.querySelectorAll(".layout-run-text[data-pm-start]")) idx.push([+sp.dataset.pmStart, +sp.dataset.pmEnd, sp]);
      if (!idx.length) continue;
      idx.sort((a, b) => a[0] - b[0]);
      const p0 = idx[0][0], p1 = Math.max(...idx.map((x) => x[1]));
      const lo = (p) => { let a = 0, b = idx.length; while (a < b) { const m = (a + b) >> 1; if (idx[m][1] <= p) a = m + 1; else b = m; } return a; };
      let layer = null; const pr = page.getBoundingClientRect(), kz = pr.width / (page.offsetWidth || pr.width) || 1;
      for (const [er, k] of sorted) {
        if (er.to <= p0) continue; if (er.from >= p1) break;
        for (let i = lo(er.from); i < idx.length && idx[i][0] < er.to; i++) {
          const [s0, , el] = idx[i], tn = el.firstChild; if (!tn || tn.nodeType !== 3) continue;
          const a = Math.max(0, er.from - s0), b = Math.min(tn.length, er.to - s0); if (b <= a) continue;
          if (!layer) { layer = document.createElement("div"); layer.className = "fxsp-layer"; page.append(layer); }
          const rg = document.createRange(); rg.setStart(tn, a); rg.setEnd(tn, b);
          for (const r of rg.getClientRects()) {
            const d = document.createElement("div"); d.className = "fxsp-err"; d.dataset.k = k;
            Object.assign(d.style, { left: (r.left - pr.left) / kz + "px", top: (r.top - pr.top) / kz + "px", width: r.width / kz + "px", height: r.height / kz + "px" });
            layer.append(d);
          }
        }
      }
    }
  }
  const onScroll = () => { clearTimeout(drawTimer); drawTimer = setTimeout(draw, 120); };
  host.addEventListener("scroll", onScroll, true);
  // 편집기가 쪽을 다시 그리면 겹침층이 지워진다 → 다시 그린다
  const mo = new MutationObserver((list) => {
    if (list.every((m) => [...m.addedNodes, ...m.removedNodes].every((n) => n.classList && (n.classList.contains("fxsp-layer") || n.classList.contains("fxsp-err"))))) return;
    clearTimeout(drawTimer); drawTimer = setTimeout(draw, 80);
  });
  mo.observe(host, { childList: true, subtree: true });

  // ---- 우클릭 메뉴 ----
  let menu = null;
  const closeMenu = () => { if (menu) { menu.remove(); menu = null; } };
  const hit = (x, y) => {
    for (const d of host.querySelectorAll(".fxsp-err")) { const r = d.getBoundingClientRect(); if (x >= r.left && x <= r.right && y >= r.top - 2 && y <= r.bottom + 2) return errors[+d.dataset.k]; }
    return null;
  };
  const replace = (er, text) => {
    const v = getView(); if (!v) return;
    const cur = v.state.doc.textBetween(er.from, er.to, "￼");
    if (cur !== er.word.replace(/'/g, cur.includes("’") ? "’" : "'") && cur !== er.word) { schedule(10); return; }
    v.dispatch(v.state.tr.insertText(text, er.from, er.to)); v.focus();
  };
  const onCtx = async (e) => {
    if (!on) return;
    const er = hit(e.clientX, e.clientY); if (!er) return;
    e.preventDefault(); e.stopPropagation(); e.stopImmediatePropagation();
    closeMenu();
    menu = document.createElement("div"); menu.className = "fxsp-menu";
    Object.assign(menu.style, { left: Math.min(e.clientX, innerWidth - 230) + "px", top: Math.min(e.clientY, innerHeight - 260) + "px" });
    const item = (t, fn, cls) => { const b = document.createElement("button"); b.type = "button"; b.className = "fxsp-item" + (cls ? " " + cls : ""); b.textContent = t; b.onmousedown = (ev) => ev.preventDefault(); b.onclick = () => { closeMenu(); fn(); }; menu.append(b); return b; };
    const head = document.createElement("div"); head.className = "fxsp-head"; head.textContent = er.ko ? `${er.cat || "맞춤법"}: 고칠 말` : "철자: 고칠 말"; menu.append(head);
    if (er.ko && er.msg) { const d = document.createElement("div"); d.className = "fxsp-msg"; d.textContent = er.msg; menu.append(d); }
    const box = document.createElement("div"); menu.append(box);
    const sep = () => { const s = document.createElement("div"); s.className = "fxsp-sep"; menu.append(s); };
    sep();
    item("사전에 추가", () => { eng.addPersonal(er.word); errors = errors.filter((x) => x.word !== er.word); onCount(errors.length); draw(); });
    item("모두 무시", () => { eng.ignore(er.word); errors = errors.filter((x) => x.word !== er.word); onCount(errors.length); draw(); });
    document.body.append(menu);
    const list = await eng.suggest(er);
    if (!menu) return;
    if (!list.length) { const n = document.createElement("div"); n.className = "fxsp-none"; n.textContent = "고칠 말 없음"; box.append(n); }
    for (const s of list) { const b = document.createElement("button"); b.type = "button"; b.className = "fxsp-item fxsp-sugg"; b.textContent = s; b.onmousedown = (ev) => ev.preventDefault(); b.onclick = () => { closeMenu(); replace(er, s); }; box.append(b); }
  };
  window.addEventListener("contextmenu", onCtx, true);
  const onDown = (e) => { if (menu && !menu.contains(e.target)) closeMenu(); };
  const onKey = (e) => { if (e.key === "Escape") closeMenu(); };
  document.addEventListener("mousedown", onDown, true); document.addEventListener("keydown", onKey, true);
  schedule(300);
  return {
    get on() { return on; }, get errors() { return errors; },
    toggle(v) { on = v == null ? !on : !!v; if (on) schedule(10); else { errors = []; onCount(0); draw(); } return on; },
    changed: () => on && schedule(),
    recheck: () => check(),
    destroy() { host.removeEventListener("scroll", onScroll, true); mo.disconnect(); clearTimeout(timer); clearTimeout(drawTimer); closeMenu(); window.removeEventListener("contextmenu", onCtx, true); document.removeEventListener("mousedown", onDown, true); document.removeEventListener("keydown", onKey, true); eng.destroy(); for (const l of host.querySelectorAll(".fxsp-layer")) l.remove(); },
    WAVE,
  };
}
