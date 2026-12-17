// 그림 자르기 손잡이(Word·pptx 와 같은 동작): 그림을 고르고 「자르기」 → 원래 그림 전체가 흐리게(점선) 보이고, 보이는 틀 가장자리에 검은 꺾쇠·막대 손잡이 8개.
// 손잡이를 끌면 그쪽을 잘라 내고(배율은 그대로, 보이는 틀만 줄어듦), Shift+모서리는 가로세로 비율 유지. Enter·Esc·그림 밖을 누르면 끝.
// 노드 속성: cropTop/Right/Bottom/Left = 원본에서 잘라 낸 비율(0~1, 저장 a:srcRect), width/height = 보이는 틀(px)
import { NodeSelection } from "prosemirror-state";

const HS = ["nw", "n", "ne", "e", "se", "s", "sw", "w"];
let active = null;
const E = (tag, cls) => { const e = document.createElement(tag); if (cls) e.className = cls; return e; };
const fr = (v) => Math.max(0, Math.min(0.95, v || 0));

export function cropping() { return !!active; }
export function stopCrop() { if (active) active.stop(); }

export function startCrop(getView, log = () => {}) {
  const view = getView(); if (!view) return false;
  const sel = view.state.selection;
  if (!(sel instanceof NodeSelection) || !sel.node || sel.node.type.name !== "image") return false;
  stopCrop();
  let pos = sel.from, raf = 0, drag = null;
  const node = () => { const v = getView(); const n = v && v.state.doc.nodeAt(pos); return n && n.type.name === "image" ? n : null; };
  const crop0 = (a) => ({ l: fr(a.cropLeft), t: fr(a.cropTop), r: fr(a.cropRight), b: fr(a.cropBottom) });
  // 원래(자르기 전) 그림 크기 px
  const full = (a, c) => ({ W: (a.width || 100) / Math.max(0.05, 1 - c.l - c.r), H: (a.height || 100) / Math.max(0.05, 1 - c.t - c.b) });

  const ov = E("div", "fxd-cropov"), ghost = E("img", "fxd-cropghost"), keep = E("img", "fxd-cropkeep"), frame = E("div", "fxd-cropframe");
  for (const h of HS) { const d = E("div", "fxd-croph fxd-croph-" + h); d.dataset.h = h; frame.append(d); }
  ov.append(ghost, keep, frame); document.body.append(ov); document.body.classList.add("fxd-cropping");
  const elOf = () => {
    const im = document.querySelector(`.layout-page img[data-pm-start="${pos}"]`) || document.querySelector(`.layout-page [data-pm-start="${pos}"] img`);
    return im && im.getBoundingClientRect().width > 0 ? im : null;
  };
  // 화면 배치: 보이는 틀(r) + 자르기 값(c) → 원래 그림 자리
  function draw(r, c, a) {
    const f = full(a, c), s = r.width / Math.max(1, f.W * (1 - c.l - c.r));
    const gx = r.left - c.l * f.W * s, gy = r.top - c.t * f.H * s, gw = f.W * s, gh = f.H * s;
    for (const im of [ghost, keep]) { if (im.getAttribute("src") !== a.src) im.src = a.src; Object.assign(im.style, { left: gx + "px", top: gy + "px", width: gw + "px", height: gh + "px" }); }
    keep.style.clipPath = `inset(${c.t * 100}% ${c.r * 100}% ${c.b * 100}% ${c.l * 100}%)`;
    Object.assign(frame.style, { left: r.left + "px", top: r.top + "px", width: r.width + "px", height: r.height + "px" });
    return { s, f, gx, gy };
  }
  let last = null;
  function tick() {
    raf = requestAnimationFrame(tick);
    if (drag) return;
    const n = node(), v = getView();
    if (!n || !v || !(v.state.selection instanceof NodeSelection) || v.state.selection.from !== pos) { stop(); return; }
    const im = elOf(); if (!im) { ov.style.display = "none"; return; }
    ov.style.display = "";
    const r = im.getBoundingClientRect(), c = crop0(n.attrs);
    last = { r, c, a: n.attrs, ...draw(r, c, n.attrs) };
  }
  function onDown(e) {
    const hd = e.target.closest && e.target.closest(".fxd-croph");
    if (hd && last) {
      e.preventDefault(); e.stopPropagation();
      const h = hd.dataset.h, x0 = e.clientX, y0 = e.clientY, st = last, { s, f } = st, c0 = st.c, minF = 0.05;
      drag = { h, c: c0 };
      const move = (ev) => {
        let dx = (ev.clientX - x0) / (f.W * s), dy = (ev.clientY - y0) / (f.H * s);
        const c = { ...c0 };
        if (ev.shiftKey && h.length === 2) {   // 모서리 + Shift: 보이는 틀의 가로세로 비율 유지
          const vw = 1 - c0.l - c0.r, vh = 1 - c0.t - c0.b, sx = /w/.test(h) ? -1 : 1, sy = /^n/.test(h) ? -1 : 1;
          const ax = sx * dx / vw, ay = sy * dy / vh, k = Math.abs(ax) >= Math.abs(ay) ? ax : ay;   // 더 많이 움직인 쪽을 따른다
          dx = sx * k * vw; dy = sy * k * vh;
        }
        if (/w/.test(h)) c.l = Math.max(0, Math.min(c0.l + dx, 1 - c0.r - minF));
        if (/e/.test(h)) c.r = Math.max(0, Math.min(c0.r - dx, 1 - c0.l - minF));
        if (/^n/.test(h)) c.t = Math.max(0, Math.min(c0.t + dy, 1 - c0.b - minF));
        if (/^s/.test(h)) c.b = Math.max(0, Math.min(c0.b - dy, 1 - c0.t - minF));
        drag.c = c;
        // 미리 보기: 원래 그림 자리는 그대로, 보이는 틀만 옮긴다
        const r = { left: st.gx + c.l * f.W * s, top: st.gy + c.t * f.H * s, width: (1 - c.l - c.r) * f.W * s, height: (1 - c.t - c.b) * f.H * s };
        Object.assign(frame.style, { left: r.left + "px", top: r.top + "px", width: r.width + "px", height: r.height + "px" });
        keep.style.clipPath = `inset(${c.t * 100}% ${c.r * 100}% ${c.b * 100}% ${c.l * 100}%)`;
      };
      const up = () => {
        removeEventListener("pointermove", move, true); removeEventListener("pointerup", up, true);
        const c = drag.c; drag = null;
        if (["l", "t", "r", "b"].every((k) => Math.abs(c[k] - c0[k]) < 1e-4)) return;
        const v = getView(), n = node(); if (!v || !n) return;
        const fz = full(n.attrs, crop0(n.attrs));
        const attrs = { ...n.attrs, cropLeft: c.l > 1e-4 ? c.l : null, cropTop: c.t > 1e-4 ? c.t : null, cropRight: c.r > 1e-4 ? c.r : null, cropBottom: c.b > 1e-4 ? c.b : null,
          width: Math.max(4, Math.round(fz.W * (1 - c.l - c.r))), height: Math.max(4, Math.round(fz.H * (1 - c.t - c.b))) };
        const tr = v.state.tr.setNodeMarkup(pos, undefined, attrs); tr.setSelection(NodeSelection.create(tr.doc, pos)); v.dispatch(tr);
        log(`그림 자르기 위 ${Math.round(c.t * 100)}% 아래 ${Math.round(c.b * 100)}% 왼쪽 ${Math.round(c.l * 100)}% 오른쪽 ${Math.round(c.r * 100)}%`);
      };
      addEventListener("pointermove", move, true); addEventListener("pointerup", up, true);
      return;
    }
    // 손잡이 밖을 누르면 자르기 끝(Word 와 같음)
    stop();
  }
  const onKey = (e) => { if (e.key === "Escape" || e.key === "Enter") { e.preventDefault(); e.stopPropagation(); stop(); } };
  function stop() {
    if (active !== api) return;
    cancelAnimationFrame(raf); ov.remove(); active = null; document.body.classList.remove("fxd-cropping");
    removeEventListener("pointerdown", onDown, true); removeEventListener("keydown", onKey, true);
    if (globalThis.Fx && Fx.status) Fx.status("");
  }
  const api = { stop };
  active = api;
  addEventListener("pointerdown", onDown, true); addEventListener("keydown", onKey, true);
  tick();
  if (globalThis.Fx && Fx.status) Fx.status("자르기 — 검은 손잡이를 끄세요 · Shift+모서리는 비율 유지 · Enter/Esc 로 끝");
  return true;
}
