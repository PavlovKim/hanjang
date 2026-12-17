// docx 편집기에 덧붙인 대화 상자들(쪽 설정 등) — 공용 대화 상자 모양(.fx-dlg, app.css)을 쓴다
export const E = (t, c, x) => { const e = document.createElement(t); if (c) e.className = c; if (x != null) e.textContent = x; return e; };

// 대화 상자 틀: body 를 채우고 [확인]을 누르면 onOk() 가 참이 아닌 값(false)을 돌려주지 않는 한 닫힌다. Esc·바깥 누르기 = 취소
export function dialog(title, body, { ok = "확인", cancel = "취소", onOk, onClose, extra, cls } = {}) {
  const back = E("div", "fx-dlg-back"), dlg = E("div", "fx-dlg fxd-dlg" + (cls ? " " + cls : ""));
  const head = E("div", "fx-dlg-head", title), foot = E("div", "fx-dlg-foot");
  const wrap = E("div", "fxd-dlg-body"); wrap.append(body);
  const close = (v) => { back.remove(); document.removeEventListener("keydown", key, true); onClose && onClose(v); };
  const okBtn = E("button", "fx-btn primary", ok); okBtn.type = "button";
  okBtn.onclick = async () => { if (onOk && (await onOk()) === false) return; close(true); };
  const noBtn = E("button", "fx-btn", cancel); noBtn.type = "button"; noBtn.onclick = () => close(false);
  if (extra) foot.append(...extra);
  foot.append(E("span", "fxd-grow"), noBtn, okBtn);
  dlg.append(head, wrap, foot); back.append(dlg);
  back.addEventListener("mousedown", (e) => { if (e.target === back) close(false); });
  const key = (e) => {
    if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); close(false); }
    else if (e.key === "Enter" && e.target.tagName !== "TEXTAREA" && e.target.tagName !== "BUTTON") { e.preventDefault(); okBtn.click(); }
  };
  document.addEventListener("keydown", key, true);
  document.body.append(back);
  setTimeout(() => { const f = dlg.querySelector("input,select,textarea"); f && f.focus(); }, 0);
  return { back, dlg, close, okBtn };
}
export const row = (label, ...els) => { const r = E("label", "fxd-row"); r.append(E("span", "fxd-lab", label), ...els); return r; };
export const num = (v, step = 0.01, min = 0) => { const i = E("input", "fx-input fxd-num"); i.type = "number"; i.step = step; i.min = min; i.value = v; return i; };
export const select = (opts, v) => { const s = E("select", "fx-select"); for (const [k, n] of opts) { const o = E("option", null, n); o.value = k; if (k === v) o.selected = true; s.append(o); } return s; };

// ---------- 쪽 설정(용지·방향·여백·제본·머리말/꼬리말 거리·단) ----------
const TW_CM = 1440 / 2.54;                      // 1cm = 566.9 twips
const PAPERS = [["A4", "A4 (21 × 29.7 cm)", 11906, 16838], ["A3", "A3 (29.7 × 42 cm)", 16838, 23811], ["A5", "A5 (14.8 × 21 cm)", 8391, 11906],
  ["B4", "B4 (25.7 × 36.4 cm)", 14570, 20636], ["B5", "B5 (18.2 × 25.7 cm)", 10319, 14571], ["Letter", "Letter (21.59 × 27.94 cm)", 12240, 15840],
  ["Legal", "Legal (21.59 × 35.56 cm)", 12240, 20160], ["custom", "사용자 지정", 0, 0]];
const cm = (tw) => (tw == null ? "" : String(Math.round(tw / TW_CM * 100) / 100));
const tw = (v) => Math.max(0, Math.round(parseFloat(v || "0") * TW_CM));
export function paperOf(w, h) {
  const a = Math.min(w, h), b = Math.max(w, h);
  const p = PAPERS.find(([, , pw, ph]) => pw && Math.abs(pw - a) < 40 && Math.abs(ph - b) < 40);
  return p ? p[0] : "custom";
}
// sp: 지금 구역 속성(twips) → 바꿀 값 객체를 돌려준다(취소면 null)
export function pageSetupDialog(sp) {
  return new Promise((done) => {
    const W0 = sp.pageWidth || 11906, H0 = sp.pageHeight || 16838;
    const land0 = sp.orientation === "landscape" || W0 > H0;
    const paper = select(PAPERS.map(([k, n]) => [k, n]), paperOf(W0, H0));
    const pw = num(cm(Math.min(W0, H0))), ph = num(cm(Math.max(W0, H0)));
    const orient = select([["portrait", "세로"], ["landscape", "가로"]], land0 ? "landscape" : "portrait");
    const mt = num(cm(sp.marginTop ?? 1440)), mb = num(cm(sp.marginBottom ?? 1440)), ml = num(cm(sp.marginLeft ?? 1440)), mr = num(cm(sp.marginRight ?? 1440));
    const gut = num(cm(sp.gutter || 0)), hd = num(cm(sp.headerDistance ?? 708)), fd = num(cm(sp.footerDistance ?? 708));
    const cols = num(sp.columnCount || 1, 1, 1); cols.max = 12;
    const cs = num(cm(sp.columnSpace ?? 425)), sep = E("input"); sep.type = "checkbox"; sep.checked = !!sp.separator;
    const scope = select([["all", "문서 전체"], ["last", "마지막 구역만"]], "all");
    const sync = () => { const p = PAPERS.find(([k]) => k === paper.value); if (p && p[2]) { pw.value = cm(p[2]); ph.value = cm(p[3]); } pw.disabled = ph.disabled = paper.value !== "custom"; };
    paper.onchange = sync; sync();
    const body = E("div", "fxd-form");
    const grid = (title, ...rows) => { const g = E("fieldset", "fxd-fs"); g.append(E("legend", null, title), ...rows); return g; };
    const u = () => E("span", "fxd-unit", "cm");
    body.append(
      grid("용지", row("크기", paper), row("너비", pw, u()), row("높이", ph, u()), row("방향", orient)),
      grid("여백", row("위쪽", mt, u()), row("아래쪽", mb, u()), row("왼쪽", ml, u()), row("오른쪽", mr, u()), row("제본", gut, u())),
      grid("머리말·꼬리말", row("머리말", hd, u()), row("꼬리말", fd, u())),
      grid("단", row("단 수", cols), row("간격", cs, u()), row("구분선", sep)),
      grid("적용", row("대상", scope)));
    dialog("쪽 설정", body, {
      ok: "적용", cls: "fxd-pagesetup",
      onOk: () => {
        let a = tw(pw.value), b = tw(ph.value); if (a < 1440 || b < 1440) { alert("용지 크기가 너무 작습니다"); return false; }
        const land = orient.value === "landscape";
        const [w, h] = land ? [Math.max(a, b), Math.min(a, b)] : [Math.min(a, b), Math.max(a, b)];
        const r = { pageWidth: w, pageHeight: h, orientation: land ? "landscape" : "portrait",
          marginTop: tw(mt.value), marginBottom: tw(mb.value), marginLeft: tw(ml.value), marginRight: tw(mr.value), gutter: tw(gut.value),
          headerDistance: tw(hd.value), footerDistance: tw(fd.value),
          columnCount: Math.max(1, Math.min(12, parseInt(cols.value, 10) || 1)), columnSpace: tw(cs.value), equalWidth: true, separator: sep.checked, columns: undefined };
        if (w - r.marginLeft - r.marginRight < 720 || h - r.marginTop - r.marginBottom < 720) { alert("여백이 너무 커서 본문 자리가 없습니다"); return false; }
        done({ props: r, scope: scope.value }); return true;
      },
      onClose: (v) => { if (!v) done(null); },
    });
  });
}

// ---------- 그림 자르기 ----------
// cropTop/Right/Bottom/Left = 원본에서 잘라낼 비율(0~1, a:srcRect). Word 처럼 배율은 그대로 두고 보이는 틀 크기만 줄인다.
const fr = (v) => Math.max(0, Math.min(0.95, v || 0));
export function uncrop(a) {
  const l = fr(a.cropLeft), r = fr(a.cropRight), t = fr(a.cropTop), b = fr(a.cropBottom);
  return { cropTop: null, cropRight: null, cropBottom: null, cropLeft: null,
    width: a.width ? Math.round(a.width / Math.max(0.05, 1 - l - r)) : a.width, height: a.height ? Math.round(a.height / Math.max(0.05, 1 - t - b)) : a.height };
}
export function cropDialog(a) {
  return new Promise((done) => {
    const full = uncrop(a);
    const pct = (v) => num(Math.round(fr(v) * 1000) / 10, 1, 0);
    const it = { top: pct(a.cropTop), bottom: pct(a.cropBottom), left: pct(a.cropLeft), right: pct(a.cropRight) };
    for (const i of Object.values(it)) i.max = 90;
    const prev = E("div", "fxd-cropprev"), pic = E("img"), mask = E("div", "fxd-cropbox");
    pic.src = a.src; prev.append(pic, mask);
    const PW = 220, PH = full.width && full.height ? Math.round(PW * full.height / full.width) : 160;
    prev.style.width = PW + "px"; prev.style.height = PH + "px";
    const val = () => { const g = (k) => Math.max(0, Math.min(90, parseFloat(it[k].value) || 0)) / 100; return { t: g("top"), b: g("bottom"), l: g("left"), r: g("right") }; };
    const draw = () => { const v = val(); Object.assign(mask.style, { left: v.l * PW + "px", top: v.t * PH + "px", width: Math.max(0, (1 - v.l - v.r)) * PW + "px", height: Math.max(0, (1 - v.t - v.b)) * PH + "px" }); };
    for (const i of Object.values(it)) i.oninput = draw;
    draw();
    const u = () => E("span", "fxd-unit", "%");
    const form = E("div", "fxd-form fxd-cropform");
    form.append(prev, row("위", it.top, u()), row("아래", it.bottom, u()), row("왼쪽", it.left, u()), row("오른쪽", it.right, u()));
    let res = null;
    dialog("그림 자르기", form, { cls: "fxd-cropdlg", onOk: () => {
      const v = val(); if (v.l + v.r >= 0.95 || v.t + v.b >= 0.95) return false;
      res = { cropTop: v.t || null, cropBottom: v.b || null, cropLeft: v.l || null, cropRight: v.r || null,
        width: full.width ? Math.max(4, Math.round(full.width * (1 - v.l - v.r))) : a.width, height: full.height ? Math.max(4, Math.round(full.height * (1 - v.t - v.b))) : a.height };
    }, onClose: () => done(res) });
  });
}
