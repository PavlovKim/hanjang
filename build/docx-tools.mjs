// docx 편집기에 덧붙인 Word 기능: 서식 복사 · 단어 수 · 각주/미주 넣기·고치기 · 책갈피
import { E, dialog, row, select } from "./docx-dialogs.mjs";

// ---------- 서식 복사(Word 의 붓) ----------
// 누르면 지금 자리의 글자 서식(+ 커서만 있거나 문단 전체를 골랐으면 문단 서식)을 담고, 다음에 고르는(끌거나 누르는) 곳에 칠한다.
// 두 번 누르면 계속 칠하기(Esc 나 단추를 다시 누르면 끝). 빈 자리를 누르면 그 낱말에 칠한다.
const CHAR_MARKS = ["bold", "italic", "underline", "strike", "textColor", "highlight", "fontSize", "fontFamily", "superscript", "subscript", "allCaps", "smallCaps",
  "characterSpacing", "emboss", "imprint", "textShadow", "emphasisMark", "textOutline", "hidden", "runStyle", "textEffect"];
const PARA_SKIP = new Set(["bookmarks", "_sectionProperties", "sectionBreakType", "paraId", "textId", "_originalRunBoundaries", "pPrIns", "pPrDel"]);

export function formatPainter(getView, host) {
  let src = null, sticky = false, onChange = null;
  const markSet = (s) => CHAR_MARKS.filter((n) => s.marks[n]);
  function pick(view) {
    const { state } = view, sel = state.selection, { $from } = sel;
    let marks;
    if (sel.empty) marks = state.storedMarks || $from.marks();
    else { let m = null; state.doc.nodesBetween(sel.from, sel.to, (n) => { if (!m && n.isText) m = n.marks; return !m; }); marks = m || $from.marks(); }
    const names = new Set(markSet(state.schema));
    const para = $from.parent.isTextblock && (sel.empty || (sel.$from.parentOffset === 0 && sel.$to.parentOffset === sel.$to.parent.content.size));
    const pa = {};
    if (para) for (const [k, v] of Object.entries($from.parent.attrs)) if (!PARA_SKIP.has(k)) pa[k] = v;
    return { marks: marks.filter((m) => names.has(m.type.name)), para: para ? pa : null, type: $from.parent.type };
  }
  function wordAt(state) {
    const { $from } = state.selection, t = $from.parent.textContent, o = $from.parentOffset;
    let a = o, b = o; while (a > 0 && /[\p{L}\p{N}_]/u.test(t[a - 1])) a--; while (b < t.length && /[\p{L}\p{N}_]/u.test(t[b])) b++;
    return a === b ? null : [$from.start() + a, $from.start() + b];
  }
  function apply(view) {
    if (!src) return;
    const { state } = view; let { from, to, empty } = state.selection;
    if (empty) { const w = wordAt(state); if (w && !src.para) [from, to] = w; }
    let tr = state.tr;
    if (from < to) {
      for (const n of markSet(state.schema)) tr = tr.removeMark(from, to, state.schema.marks[n]);
      for (const m of src.marks) tr = tr.addMark(from, to, m);
    }
    if (src.para) state.doc.nodesBetween(state.selection.from, state.selection.to, (n, pos) => {
      if (n.type !== src.type) return true;
      tr = tr.setNodeMarkup(pos, undefined, { ...n.attrs, ...src.para }); return false;
    });
    if (tr.docChanged) view.dispatch(tr.scrollIntoView());
    if (!sticky) stop();
  }
  const up = (e) => e.target.closest && e.target.closest(".layout-page") && setTimeout(() => { const v = getView(); v && apply(v); }, 40);
  const key = (e) => { if (e.key === "Escape" && src) { e.preventDefault(); stop(); } };
  function start(view, keep) {
    src = pick(view); sticky = !!keep;
    host.classList.add("fxd-painting");
    host.addEventListener("mouseup", up, true); document.addEventListener("keydown", key, true);
    onChange && onChange();
  }
  function stop() {
    src = null; sticky = false; host.classList.remove("fxd-painting");
    host.removeEventListener("mouseup", up, true); document.removeEventListener("keydown", key, true);
    onChange && onChange();
  }
  return {
    get on() { return !!src; }, get sticky() { return sticky; },
    click(view) { if (src) stop(); else start(view, false); },
    dbl(view) { if (src && !sticky) { sticky = true; onChange && onChange(); } else { stop(); start(view, true); } },
    stop, apply, set onChange(f) { onChange = f; },
  };
}

// ---------- 단어 수 ----------
export function countText(text) {
  const words = (text.match(/\S+/g) || []).length;
  return { words, chars: [...text.replace(/\n/g, "")].length, charsNoSpace: [...text.replace(/\s/g, "")].length };
}
export function wordCount(view, pages) {
  const st = view.state, paras = [];
  st.doc.descendants((n) => { if (n.isTextblock) { paras.push(n.textContent); return false; } return true; });
  const all = countText(paras.join("\n")), np = paras.filter((t) => t.trim()).length;
  const sel = st.selection.empty ? null : countText(st.doc.textBetween(st.selection.from, st.selection.to, "\n", " "));
  const tbl = E("table", "fxd-wc");
  const tr = (k, a, b) => { const r = E("tr"); r.append(E("th", null, k), E("td", null, a), ...(sel ? [E("td", null, b)] : [])); tbl.append(r); };
  const h = E("tr"); h.append(E("th"), E("td", "fxd-wch", "문서 전체"), ...(sel ? [E("td", "fxd-wch", "고른 곳")] : [])); tbl.append(h);
  const f = (n) => n.toLocaleString("ko-KR");
  tr("쪽", f(pages), sel ? "" : "");
  tr("단어(어절)", f(all.words), sel && f(sel.words));
  tr("글자(공백 포함)", f(all.chars), sel && f(sel.chars));
  tr("글자(공백 제외)", f(all.charsNoSpace), sel && f(sel.charsNoSpace));
  tr("문단", f(np), sel && "");
  const body = E("div", "fxd-form"); body.append(tbl);
  dialog("단어 수", body, { ok: "닫기", cancel: "", cls: "fxd-wcdlg" }).dlg.querySelector(".fx-dlg-foot .fx-btn:not(.primary)").remove();
  return { ...all, paragraphs: np, pages, selection: sel };
}

// ---------- 각주 · 미주 ----------
// 모델: package.footnotes / endnotes 에 {type, id, noteType:"normal", content:[문단]} · 본문에는 footnoteRef 표시가 붙은 번호 글자.
// 넣거나 지우면 문서 순서대로 1,2,3… 다시 매긴다(Word 처럼). 저장은 전체 저장(__fxFullSave) + docx.js fixNotes 가 관계·구분선을 채운다.
// 각주 목록은 globalThis.__fxNotes 하나에 두고(처음 손댈 때 지금 문서 것을 복사), 문서 모델 변환이 이것을 싣는다(build-docx 패치)
const pkg = () => {
  if (!globalThis.__fxNotes) {
    globalThis.__fxFlushDoc && globalThis.__fxFlushDoc();
    const p = globalThis.__fxPS && globalThis.__fxPS.doc && globalThis.__fxPS.doc.package; if (!p) return null;
    globalThis.__fxNotes = { footnotes: [...(p.footnotes || [])], endnotes: [...(p.endnotes || [])] };
  }
  return globalThis.__fxNotes;
};
const listKey = (t) => (t === "endnote" ? "endnotes" : "footnotes");
function noteModel(type, id, text) {
  const paras = String(text).split(/\n/);
  return { type, id, noteType: "normal", content: paras.map((t, i) => ({ type: "paragraph", formatting: { styleId: type === "endnote" ? "EndnoteText" : "FootnoteText" },
    content: [...(i === 0 ? [{ type: "run", formatting: { vertAlign: "superscript" }, content: [{ type: type === "endnote" ? "endnoteRefMark" : "footnoteRefMark" }] }, { type: "run", content: [{ type: "text", text: " ", preserveSpace: true }] }] : []),
      ...(t ? [{ type: "run", content: [{ type: "text", text: t, preserveSpace: true }] }] : [])] })) };
}
export function noteText(note) {
  return (note.content || []).map((p) => (p.content || []).flatMap((r) => (r.content || []).filter((c) => c.type === "text").map((c) => c.text)).join("")).join("\n").replace(/^ /, "");
}
// 본문의 참조를 문서 순서대로 1..n 으로 다시 매기고 모델 목록 순서도 맞춘다
function renumber(view, tr, pk) {
  const S = view.state.schema, mt = S.marks.footnoteRef, refs = { footnote: [], endnote: [] }, m0 = tr.steps.length;
  tr.doc.descendants((n, pos) => { if (n.isText) { const m = n.marks.find((x) => x.type === mt); if (m) refs[m.attrs.noteType === "endnote" ? "endnote" : "footnote"].push({ pos, n, m }); } });
  for (const t of ["footnote", "endnote"]) {
    const key = listKey(t), old = pk[key] || [], out = [];
    refs[t].forEach((r, i) => { const note = old.find((x) => String(x.id) === String(r.m.attrs.id)); if (note && !out.includes(note)) out.push(note); });
    const idMap = new Map(); out.forEach((note, i) => { idMap.set(String(note.id), i + 1); });
    for (const r of refs[t].reverse()) {
      const nid = idMap.get(String(r.m.attrs.id)); if (!nid) continue;
      if (String(nid) === r.n.text && String(nid) === String(r.m.attrs.id)) continue;
      const marks = r.n.marks.filter((x) => x.type !== mt).concat(mt.create({ id: String(nid), noteType: t }));
      const mp = tr.mapping.slice(m0); tr.replaceWith(mp.map(r.pos), mp.map(r.pos + r.n.nodeSize), S.text(String(nid), marks));
    }
    out.forEach((note, i) => { note.id = i + 1; });
    pk[key].splice(0, pk[key].length, ...out);
  }
  return tr;
}
export function noteDialog({ title, text = "", type = "footnote", typeFixed = false }) {
  return new Promise((done) => {
    const ta = E("textarea", "fx-input fxd-notetext"); ta.rows = 4; ta.value = text; ta.placeholder = "각주 내용";
    const kind = E("select", "fx-select"); for (const [k, n] of [["footnote", "각주(쪽 아래)"], ["endnote", "미주(문서 끝)"]]) { const o = E("option", null, n); o.value = k; o.selected = k === type; kind.append(o); }
    kind.disabled = typeFixed;
    const body = E("div", "fxd-form"); body.append(row("종류", kind), ta);
    let r = null;
    dialog(title, body, { ok: typeFixed ? "고치기" : "넣기", cls: "fxd-notedlg", onOk: () => { if (!ta.value.trim()) { ta.focus(); return false; } r = { text: ta.value.trim(), type: kind.value }; }, onClose: () => done(r) });
  });
}
export async function insertNote(view, preset) {
  if (!view) return null;
  const r = preset || await noteDialog({ title: "각주 · 미주 넣기" }); if (!r) return null;
  const pk = pkg(); if (!pk) return null;
  const key = listKey(r.type);
  const id = Math.max(0, ...pk[key].map((n) => +n.id || 0)) + 1 + 1000;   // 임시 번호(다시 매김에서 1..n 이 된다)
  pk[key].push(noteModel(r.type, id, r.text));
  const S = view.state.schema, mark = S.marks.footnoteRef.create({ id: String(id), noteType: r.type });
  let tr = view.state.tr; const at = tr.selection.to;
  tr.insert(at, S.text(String(id), [...view.state.selection.$to.marks().filter((m) => m.type !== S.marks.footnoteRef), mark]));
  tr = renumber(view, tr, pk);
  globalThis.__fxFullSave = true;
  view.dispatch(tr.scrollIntoView()); view.focus();
  return r;
}
// 참조 번호 위/옆에 커서가 있으면 그 각주를 고친다(빈 내용 = 지우기)
export function noteAt(view) {
  const { $from } = view.state.selection, mt = view.state.schema.marks.footnoteRef;
  for (const n of [$from.nodeAfter, $from.nodeBefore]) { const m = n && n.isText && n.marks.find((x) => x.type === mt); if (m) return m.attrs; }
  return null;
}
export async function editNote(view, at, preset) {
  const a = at || noteAt(view); if (!a) return false;
  const pk = pkg(); if (!pk) return false;
  const t = a.noteType === "endnote" ? "endnote" : "footnote", list = pk[listKey(t)] || [];
  const note = list.find((n) => String(n.id) === String(a.id)); if (!note) return false;
  const r = preset || await noteDialog({ title: t === "endnote" ? "미주 고치기" : "각주 고치기", text: noteText(note), type: t, typeFixed: true }); if (!r) return false;
  if (noteText(note) === r.text) return true;
  setNoteText(note, t, r.text);
  globalThis.__fxFullSave = true;
  // 모델만 바뀌었다 → 같은 글자에 표시를 다시 걸어 문서 변경으로 알린다(고침 표시·다시 배치)
  const { state } = view; let tr = state.tr;
  state.doc.descendants((n, pos) => { const m = n.isText && n.marks.find((x) => x.type.name === "footnoteRef" && String(x.attrs.id) === String(a.id) && x.attrs.noteType === a.noteType); if (m) tr = tr.removeMark(pos, pos + n.nodeSize, m).addMark(pos, pos + n.nodeSize, m); });
  tr.setMeta("addToHistory", false); tr.docChanged || tr.setMeta("fxNote", 1);
  view.dispatch(tr);
  return true;
}
// 참조 글자를 지운 뒤 남는 각주 모델 정리 + 번호 다시 매기기(저장 직전에 부른다)
export function tidyNotes(view) {
  if (!globalThis.__fxNotes || !view) return; const pk = globalThis.__fxNotes;
  const before = JSON.stringify([(pk.footnotes || []).map((n) => n.id), (pk.endnotes || []).map((n) => n.id)]);
  const tr = renumber(view, view.state.tr, pk);
  const after = JSON.stringify([(pk.footnotes || []).map((n) => n.id), (pk.endnotes || []).map((n) => n.id)]);
  if (before !== after) globalThis.__fxFullSave = true;
  if (tr.docChanged) view.dispatch(tr.setMeta("addToHistory", false));
}

// ---------- 책갈피 ----------
// 문단 attrs.bookmarks = [{id,name}] (라이브러리가 w:bookmarkStart/End 로 저장). 이름 규칙은 Word 와 같다: 글자로 시작, 공백 없음, 40자까지
export function bookmarks(view) {
  const out = [];
  view.state.doc.descendants((n, pos) => { if (n.type.name === "paragraph") { for (const b of n.attrs.bookmarks || []) if (!b.name.startsWith("_")) out.push({ ...b, pos, text: n.textContent.slice(0, 40) }); return false; } return true; });
  return out;
}
export const validBookmark = (s) => /^[\p{L}][\p{L}\p{N}_]{0,39}$/u.test(s);
export function addBookmark(view, name) {
  if (!validBookmark(name)) return false;
  const { state } = view, $f = state.selection.$from;
  let tr = state.tr;
  // 같은 이름이 있으면 옮긴다(Word 와 같음)
  state.doc.descendants((n, pos) => { if (n.type.name === "paragraph" && (n.attrs.bookmarks || []).some((b) => b.name === name)) { tr = tr.setNodeMarkup(pos, undefined, { ...n.attrs, bookmarks: n.attrs.bookmarks.filter((b) => b.name !== name) }); return false; } return true; });
  let d = $f.depth; while (d > 0 && $f.node(d).type.name !== "paragraph") d--;
  if (d === 0) return false;
  const pos = $f.before(d), node = tr.doc.nodeAt(pos);
  tr = tr.setNodeMarkup(pos, undefined, { ...node.attrs, bookmarks: [...(node.attrs.bookmarks || []), { id: Math.floor(Math.random() * 2147483647), name }] });
  view.dispatch(tr); return true;
}
export function removeBookmark(view, name) {
  const { state } = view; let tr = state.tr;
  state.doc.descendants((n, pos) => { if (n.type.name === "paragraph" && (n.attrs.bookmarks || []).some((b) => b.name === name)) { tr = tr.setNodeMarkup(pos, undefined, { ...n.attrs, bookmarks: n.attrs.bookmarks.filter((b) => b.name !== name) }); return false; } return true; });
  if (tr.docChanged) view.dispatch(tr);
}
export function gotoBookmark(view, name) {
  const b = bookmarks(view).find((x) => x.name === name); if (!b) return false;
  const S = view.state.selection.constructor;
  view.dispatch(view.state.tr.setSelection(S.near(view.state.doc.resolve(b.pos + 1))).scrollIntoView()); view.focus(); return true;
}
export function bookmarkDialog(view) {
  const name = E("input", "fx-input fxd-bmname"); name.placeholder = "책갈피 이름(글자로 시작, 공백 없이)";
  const err = E("div", "fxd-err");
  const list = E("div", "fxd-bmlist");
  const draw = () => {
    list.textContent = "";
    const bs = bookmarks(view);
    if (!bs.length) list.append(E("div", "fxd-bmnone", "아직 책갈피가 없습니다"));
    for (const b of bs) {
      const r = E("div", "fxd-bm"); r.dataset.name = b.name;
      const go = E("button", "fx-btn fxd-bmgo", "이동"), del = E("button", "fx-btn fxd-bmdel", "지우기");
      go.type = del.type = "button";
      go.onclick = () => { h.close(true); gotoBookmark(view, b.name); };
      del.onclick = () => { removeBookmark(view, b.name); draw(); };
      r.append(E("b", null, b.name), E("span", "fxd-bmtext", b.text), go, del); list.append(r);
    }
  };
  draw();
  const body = E("div", "fxd-form"); body.append(name, err, E("div", "fxd-sub2", "책갈피 목록"), list);
  const h = dialog("책갈피", body, { ok: "추가", cancel: "닫기", cls: "fxd-bmdlg", onOk: () => {
    const v = name.value.trim();
    if (!validBookmark(v)) { err.textContent = "이름은 글자로 시작하고 공백 없이 40자까지(글자·숫자·_)"; name.focus(); return false; }
    addBookmark(view, v);
  } });
  return h;
}

// ---------- 쪽 번호 ----------
// 머리말/꼬리말 편집기(getHfPmViews)에 PAGE(·NUMPAGES) 필드를 담은 문단을 붙인다. 머리말·꼬리말이 없으면 그 자리를 두 번 눌러 라이브러리가 만들게 한다.
const PN_FORMATS = [["n", "1"], ["n/N", "1 / 3"], ["-n-", "- 1 -"], ["p n", "1쪽"]];
export function pageNumberDialog() {
  return new Promise((done) => {
    const where = select([["footer", "아래쪽(꼬리말)"], ["header", "위쪽(머리말)"]], "footer");
    const align = select([["center", "가운데"], ["right", "오른쪽"], ["left", "왼쪽"]], "center");
    const fmt = select(PN_FORMATS, "n");
    const body = E("div", "fxd-form"); body.append(row("위치", where), row("맞춤", align), row("모양", fmt));
    let r = null;
    dialog("쪽 번호 넣기", body, { ok: "넣기", cls: "fxd-pndlg", onOk: () => { r = { where: where.value, align: align.value, fmt: fmt.value }; }, onClose: () => done(r) });
  });
}
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
function hfRid(kind) {
  const d = globalThis.__fxPS && globalThis.__fxPS.doc, fsp = d && d.package.document && d.package.document.finalSectionProperties;
  const refs = (fsp && fsp[kind === "header" ? "headerReferences" : "footerReferences"]) || [];
  const r = refs.find((x) => x.type === "default") || refs[0];
  return r && r.rId;
}
export async function insertPageNumber(getPaged, preset) {
  // 만들고 나면 머리말 편집 상태로 들어간다 → 쪽 번호를 넣은 뒤 본문으로 돌아온다(handleBodyClick 은 편집 중인 머리말을 저장 모델에 반영)
  const r = preset || await pageNumberDialog(); if (!r) return false;
  const pe = getPaged(); if (!pe || !pe.getHfPmViews) return false;
  let rid = hfRid(r.where);
  if (!rid || !pe.getHfPmViews().get(rid)) {
    // 없으면 라이브러리의 머리말/꼬리말 두 번 누르기 처리(handleHeaderFooterDoubleClick)로 새로 만든다
    if (!globalThis.__fxHfOpen) return false;
    globalThis.__fxHfOpen(r.where, 1);
    for (let i = 0; i < 40 && !(rid = hfRid(r.where), rid && pe.getHfPmViews().get(rid)); i++) await sleep(50);
    if (!rid || !pe.getHfPmViews().get(rid)) return false;
  }
  const v = pe.getHfPmViews().get(rid), S = v.state.schema;
  const f = (t) => S.nodes.field.create({ fieldType: t, instruction: ` ${t} ` });
  const parts = r.fmt === "n/N" ? [f("PAGE"), S.text(" / "), f("NUMPAGES")] : r.fmt === "-n-" ? [S.text("- "), f("PAGE"), S.text(" -")] : r.fmt === "p n" ? [f("PAGE"), S.text("쪽")] : [f("PAGE")];
  const para = S.nodes.paragraph.create({ alignment: r.align === "left" ? "left" : r.align }, parts);
  // 빈 문단 하나뿐이면 그 자리에, 아니면 끝에 붙인다
  const d = v.state.doc, only = d.childCount === 1 && d.firstChild.type.name === "paragraph" && d.firstChild.content.size === 0;
  v.dispatch(only ? v.state.tr.replaceWith(0, d.content.size, para) : v.state.tr.insert(d.content.size, para));
  globalThis.__fxHfChanged && globalThis.__fxHfChanged();
  return true;
}

// ---------- 기호 · 날짜와 시간 ----------
const SYMBOLS = "※★☆○●◎◇◆□■△▲▽▼→←↑↓↔⇒⇔∀∃∈∑∏√∞≠≤≥±×÷°℃‰€£¥₩©®™§¶†‡·…「」『』【】〈〉《》①②③④⑤⑥⑦⑧⑨⑩㉠㉡㉢㉣㈜㎏㎡㎝㎜㎞αβγδεθλμπσφωΩ♠♥♣♦♪✓✔✗☎☞";
export function symbolDialog(view) {
  const grid = E("div", "fxd-symgrid");
  for (const ch of SYMBOLS) {
    const b = E("button", "fxd-sym", ch); b.type = "button"; b.title = "U+" + ch.codePointAt(0).toString(16).toUpperCase().padStart(4, "0");
    b.onmousedown = (e) => e.preventDefault();
    b.onclick = () => { view.dispatch(view.state.tr.insertText(ch).scrollIntoView()); };
    grid.append(b);
  }
  const body = E("div", "fxd-form"); body.append(E("div", "fxd-sub2", "누르면 커서 자리에 들어갑니다"), grid);
  const h = dialog("기호 넣기", body, { ok: "닫기", cls: "fxd-symdlg" });
  h.dlg.querySelector(".fx-dlg-foot .fx-btn:not(.primary)").remove();
  return h;
}
export function dateFormats(d = new Date()) {
  const p2 = (n) => String(n).padStart(2, "0"), Y = d.getFullYear(), M = d.getMonth() + 1, D = d.getDate(), wd = "일월화수목금토"[d.getDay()];
  const h = d.getHours(), ap = h < 12 ? "오전" : "오후", h12 = h % 12 || 12;
  return [`${Y}-${p2(M)}-${p2(D)}`, `${Y}년 ${M}월 ${D}일`, `${Y}년 ${M}월 ${D}일 ${wd}요일`, `${Y}. ${M}. ${D}.`, `${Y}/${p2(M)}/${p2(D)}`,
    `${ap} ${h12}:${p2(d.getMinutes())}`, `${Y}-${p2(M)}-${p2(D)} ${p2(h)}:${p2(d.getMinutes())}`];
}
export function dateDialog(view) {
  const list = E("div", "fxd-datelist"); let pick = dateFormats()[0];
  for (const f of dateFormats()) {
    const b = E("button", "fxd-date", f); b.type = "button"; b.onmousedown = (e) => e.preventDefault();
    b.onclick = () => { pick = f; list.querySelectorAll(".on").forEach((x) => x.classList.remove("on")); b.classList.add("on"); };
    b.ondblclick = () => h.okBtn.click();
    list.append(b);
  }
  list.firstChild.classList.add("on");
  const body = E("div", "fxd-form"); body.append(list);
  const h = dialog("날짜와 시간", body, { ok: "넣기", cls: "fxd-datedlg", onOk: () => { view.dispatch(view.state.tr.insertText(pick).scrollIntoView()); view.focus(); } });
  return h;
}

// ---------- 각주·미주 바로 고치기(쪽 아래 각주 칸 · 문서 끝 미주 칸에서) ----------
// 글을 바꿔도 문단 서식·첫 글자 서식·번호 표시는 그대로 둔다
export function setNoteText(note, type, text) {
  const old = note.content && note.content.length ? note.content : noteModel(type, note.id, "").content, lines = String(text).split("\n");
  const isRef = (r) => r && r.type === "run" && (r.content || []).some((c) => /RefMark$/.test(c.type));
  const fmtOf = (p) => { for (const r of (p && p.content) || []) if (r.type === "run" && !isRef(r) && (r.content || []).some((c) => c.type === "text" && c.text.trim())) return r.formatting; return undefined; };
  const ref = (old[0].content || []).find(isRef) || noteModel(type, note.id, "").content[0].content[0];
  const f0 = fmtOf(old[0]);
  note.content = lines.map((t, i) => {
    const p0 = old[Math.min(i, old.length - 1)], f = fmtOf(p0) || f0, run = (x) => ({ type: "run", ...(f ? { formatting: f } : {}), content: [{ type: "text", text: x, preserveSpace: true }] });
    return { ...p0, type: "paragraph", content: [...(i === 0 ? [ref, run(" ")] : []), ...(t ? [run(i === 0 ? t.replace(/^ /, "") : t)] : [])] };
  });
}
const notesNow = () => globalThis.__fxNotes || (globalThis.__fxPS && globalThis.__fxPS.doc && globalThis.__fxPS.doc.package) || {};
// 미주: 편집기 쪽 배치는 미주를 그리지 않는다 → Word 처럼 문서 끝(마지막 쪽 다음)에 「미주」 칸을 그리고 바로 고치게 한다
function endnotePage(host) {
  const pages = host.querySelectorAll(".layout-page:not(.fxd-endpage)"), last = pages[pages.length - 1];
  const list = (notesNow().endnotes || []).filter((n) => n.noteType == null || n.noteType === "normal");
  let pg = host.querySelector(".fxd-endpage");
  if (!last || !list.length) { if (pg) pg.remove(); return; }
  const sig = JSON.stringify(list.map((n) => [n.id, noteText(n)])) + "|" + last.offsetWidth;
  if (pg && pg.nextElementSibling == null && pg.previousElementSibling === last && pg.dataset.sig === sig) return;
  if (!pg) { pg = E("div", "layout-page fxd-endpage"); }
  pg.dataset.sig = sig; pg.innerHTML = "";
  const cs = getComputedStyle(last);
  Object.assign(pg.style, { width: last.offsetWidth + "px", minHeight: "120px", background: cs.backgroundColor || "#fff", boxShadow: cs.boxShadow, margin: cs.margin, position: "relative", boxSizing: "border-box", padding: "56px 96px" });
  pg.append(E("div", "fxd-endhead", "미주"), E("div", "fxd-endsep"));
  for (const n of list) {
    const it = E("div", "fxd-endnote"); it.dataset.fxNote = n.id; it.dataset.fxNoteType = "endnote";
    it.append(E("sup", "fxd-endno", String(n.id)), document.createTextNode(" " + (noteText(n) || "")));
    pg.append(it);
  }
  last.after(pg);
}
export function notesInline(host, getView, log = () => {}) {
  let ed = null, raf = 0;
  const find = (id, type) => [...host.querySelectorAll(`[data-fx-note="${id}"]`)].find((e) => (e.dataset.fxNoteType || "footnote") === type);
  function place() {
    if (!ed) return; raf = requestAnimationFrame(place);
    const el = find(ed.id, ed.type); if (!el) return;
    const r = el.getBoundingClientRect();
    Object.assign(ed.box.style, { left: r.left + ed.indent - 3 + "px", top: r.top - 2 + "px", width: Math.max(120, r.width - ed.indent + 6) + "px", minHeight: r.height + 4 + "px" });
  }
  function close(commit) {
    if (!ed) return; const e = ed; ed = null; cancelAnimationFrame(raf);
    const text = e.box.innerText.replace(/\u00a0/g, " ").replace(/\n+$/, "");
    e.box.remove();
    if (!commit || text === e.text) return;
    const v = getView(); if (!v) return;
    editNote(v, { id: String(e.id), noteType: e.type }, { text, type: e.type }).then((ok) => { ok && log(`${e.type === "endnote" ? "미주" : "각주"} ${e.id} 고침`); });
  }
  function open(el) {
    close(true);
    const type = el.dataset.fxNoteType || "footnote", id = el.dataset.fxNote, list = notesNow()[listKey(type)] || [];
    const note = list.find((n) => String(n.id) === String(id)); if (!note) return false;
    const txt = [...el.querySelectorAll("span")].find((x) => !x.closest("sup") && x.childElementCount === 0 && x.textContent.trim().length > 1) || el, cs = getComputedStyle(txt);
    // 번호는 그대로 보이게: 편집 칸은 글자가 시작하는 곳부터
    const tr0 = txt !== el ? txt.getBoundingClientRect() : null, er0 = el.getBoundingClientRect(), indent = tr0 ? Math.max(0, tr0.left - er0.left) : 0;
    const box = E("div", "fxd-noteedit"); box.contentEditable = "plaintext-only"; box.spellcheck = false;
    box.style.fontSize = cs.fontSize; box.style.fontFamily = cs.fontFamily; box.style.lineHeight = cs.lineHeight === "normal" ? "1.3" : cs.lineHeight;
    box.dataset.no = String(id); box.title = `${type === "endnote" ? "미주" : "각주"} ${id} — Enter 로 마침 · Shift+Enter 줄 바꿈 · Esc 취소`;
    const text = noteText(note); box.textContent = text;
    document.body.append(box);
    ed = { el, id, type, box, text, indent };
    box.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") { e.preventDefault(); close(false); }
      else if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); close(true); }
    });
    box.addEventListener("blur", () => setTimeout(() => ed && ed.box === box && close(true), 0));
    place(); box.focus();
    const sel = getSelection(), rg = document.createRange(); rg.selectNodeContents(box); rg.collapse(false); sel.removeAllRanges(); sel.addRange(rg);
    return true;
  }
  const onDown = (e) => {
    if (e.button !== 0) return;
    const el = e.target.closest && e.target.closest("[data-fx-note]");
    if (!el || !host.contains(el)) return;
    e.preventDefault(); e.stopPropagation(); open(el);
  };
  host.addEventListener("mousedown", onDown, true);
  let t = 0;
  const mo = new MutationObserver((ms) => {
    if (ms.every((m) => m.target.closest && m.target.closest(".fxd-endpage"))) return;
    clearTimeout(t); t = setTimeout(() => endnotePage(host), 30);
  });
  mo.observe(host, { childList: true, subtree: true });
  setTimeout(() => endnotePage(host), 50);
  return { open, close, refresh: () => endnotePage(host), get editing() { return ed && { id: ed.id, type: ed.type }; }, stop() { close(true); mo.disconnect(); host.removeEventListener("mousedown", onDown, true); const p = host.querySelector(".fxd-endpage"); p && p.remove(); } };
}

// ---------- 목차 쪽 번호 · 목차 업데이트 ----------
// 편집기의 쪽 배치 결과(.layout-page 안 본문 조각의 위치값)로 각 제목이 놓인 쪽을 찾아, 목차 줄을 「제목 ……… 쪽」(점선 채움 + 오른쪽 맞춤 탭)으로 만든다.
// 저장 때는 docx.js 가 목차 줄들을 TOC 필드로 감싸므로 Word 의 「필드 업데이트」도 그대로 된다.
export function pageStarts(host = document) {
  const out = [];
  [...host.querySelectorAll(".layout-page:not(.fxd-endpage)")].forEach((pg, i) => {
    let lo = Infinity, hi = -Infinity;
    for (const f of pg.querySelectorAll(".layout-page-content [data-pm-start]")) {
      if (f.closest(".layout-footnote-area,.layout-page-header,.layout-page-footer")) continue;
      const a = +f.dataset.pmStart, b = +(f.dataset.pmEnd || a); if (!isNaN(a)) { lo = Math.min(lo, a); hi = Math.max(hi, b); }
    }
    out.push({ page: i + 1, lo, hi });
  });
  return out;
}
export function pageOfPos(starts, pos) {
  let best = null;
  for (const s of starts) { if (s.lo === Infinity) continue; if (s.lo <= pos + 1) best = s.page; else break; }
  return best;
}
const isTocStyle = (id) => typeof id === "string" && /^TOC\d$/i.test(id);
export function tocEntries(view) {
  const { doc, schema } = view.state, hl = schema.marks.hyperlink, marks = new Map(), out = [];
  doc.descendants((n, pos) => {
    if (n.type.name !== "paragraph") return true;
    for (const b of n.attrs.bookmarks || []) if (b && b.name) marks.set(b.name, pos);
    if (isTocStyle(n.attrs.styleId)) {
      let href = null; n.forEach((c) => { const m = c.isText && hl && c.marks.find((k) => k.type === hl && /^#/.test(k.attrs.href || "")); if (m && !href) href = m.attrs.href.slice(1); });
      if (href) out.push({ pos, node: n, anchor: href });
    }
    return false;
  });
  for (const e of out) e.target = marks.has(e.anchor) ? marks.get(e.anchor) : null;
  return out;
}
const contentTwips = () => {
  const sp = (globalThis.__fxPS && globalThis.__fxPS.doc && globalThis.__fxPS.doc.package.document.finalSectionProperties) || {};
  return Math.max(1440, (sp.pageWidth || 11906) - (sp.marginLeft ?? 1440) - (sp.marginRight ?? 1440));
};
// 한 번 적용: 바뀐 줄 수를 돌려준다
function tocApply(view, host) {
  const ents = tocEntries(view); if (!ents.length) return { entries: 0, changed: 0 };
  const starts = pageStarts(host), S = view.state.schema, hl = S.marks.hyperlink, W = contentTwips();
  let tr = view.state.tr, changed = 0;
  for (const e of ents.reverse()) {
    const n = e.node, page = e.target != null ? pageOfPos(starts, e.target) : null;
    // 제목 글자: 탭 앞까지(이미 번호가 붙어 있으면 뗀다)
    let title = "", link = null, tabSeen = false;
    n.forEach((c) => { if (tabSeen) return; if (c.type.name === "tab") { tabSeen = true; return; } if (c.isText) { title += c.text; link = link || c.marks.find((k) => k.type === hl); } });
    title = title.trimEnd();
    const lm = link || hl.create({ href: "#" + e.anchor });
    const kids = [S.text(title || " ", [lm])];
    if (page != null && S.nodes.tab) kids.push(S.nodes.tab.create(null, null, [lm]), S.text(String(page), [lm]));
    const tabs = [...(n.attrs.tabs || []).filter((t) => !(t.alignment === "right" && t.leader === "dot")), { position: W, alignment: "right", leader: "dot" }].sort((a, b) => a.position - b.position);
    const nn = S.nodes.paragraph.create({ ...n.attrs, tabs }, kids);
    if (nn.eq(n)) continue;
    changed++;
    tr = tr.replaceWith(tr.mapping.map(e.pos), tr.mapping.map(e.pos + n.nodeSize), nn);
  }
  if (changed) view.dispatch(tr);
  return { entries: ents.length, changed };
}
const frame = () => new Promise((ok) => requestAnimationFrame(() => setTimeout(ok, 30)));
// 번호를 넣으면 줄이 길어져 쪽이 밀릴 수 있다 → 배치가 끝나기를 기다려 바뀌지 않을 때까지(최대 4번)
export async function updateToc(view, host = document, { quiet = false } = {}) {
  if (!view) return null;
  globalThis.__fxFlushDoc && globalThis.__fxFlushDoc();
  let r = { entries: 0, changed: 0 }, total = 0;
  for (let i = 0; i < 4; i++) {
    await frame(); await frame();
    for (let k = 0; k < 40 && (globalThis.__fxLayPending ? globalThis.__fxLayPending() : false); k++) await frame();
    r = tocApply(view, host); total += r.changed;
    if (!r.changed) break;
  }
  if (!quiet && globalThis.Fx && Fx.status) Fx.status(r.entries ? `목차 업데이트: ${r.entries}줄 (쪽 번호 ${total ? "새로 매김" : "그대로"})` : "목차가 없습니다 — 삽입 ▸ 목차로 먼저 넣으세요");
  return { entries: r.entries, changed: total };
}
