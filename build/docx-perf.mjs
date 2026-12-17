// 큰 문서 입력 속도: 글자 하나 칠 때마다 라이브러리가 문서 전체를 다시 바꾸고(쪽 배치용 블록) 다시 재던 것을 바뀐 문단만 하게 한다.
//  · 배치 블록 캐시: 맨 위 문서 노드(ProseMirror 노드는 바뀌지 않는 값) → 그 노드에서 나온 블록들. 앞쪽 글이 늘거나 줄어 위치만 밀렸으면
//    위치값(pmStart/pmEnd)만 옮긴 사본을 쓴다(블록 id 는 그대로 → 쪽 지문·잰 값이 그대로 맞는다).
//    번호 목록 문단(앞 번호를 이어 세야 함)·구역 나누기·내용 컨트롤은 캐시하지 않고 늘 새로 만든다.
//  · 잰 값 캐시: 블록 객체 → 잰 값(같은 폭일 때). 위치만 옮긴 사본에는 원본의 잰 값을 그대로 넘긴다.
//  · 쪽 그리기: 위치만 밀린 쪽(그려져 있는 쪽)은 다시 그리지 않고 data-pm-start/end 값만 옮긴다.
//  · 글자마다 문서 전체를 훑던 것들(문단 세기·문단 id 검사·변경 추적 목록·댓글 정리·각주 참조·표 행 나눔)을 맨 위 노드/블록마다 기억.
//  · 그 밖(build-docx.mjs): React 가 커밋마다 편집 영역 글자를 처음부터 세던 것 끔, 배치 지연 없앰, 숨은 편집 영역 content-visibility(docx.css).
//  200쪽 한 자 반영(페이지 안): 처음 약 0.36초 → 약 0.05~0.09초(서버 부하 높을 때).
const FLOW = new WeakMap(), MEAS = new WeakMap(), BAD = new WeakMap();
export const stats = { hit: 0, shift: 0, miss: 0, mhit: 0, mmiss: 0, pshift: 0, prender: 0 };
const ctxKey = (n) => n.__fxk || (n.__fxk = `${n.pageContentHeight}|${n.defaultTabStopTwips}|${n.defaultFont}|${n.defaultSize}`);
// 캐시해도 되는 노드인가(앞뒤 문맥에 따라 결과가 달라지는 것은 안 됨)
//  번호 목록 문단은 맨 위 문단일 때만 캐시하고, 꺼낼 때 번호를 다시 세어 맞춰 본다(listPara).
const listPara = (n) => n.type.name === "paragraph" && n.attrs.numPr && !n.attrs._sectionProperties && !n.attrs.sectionBreakType;
function cacheable(node) {
  let v = BAD.get(node); if (v !== undefined) return v;
  v = true;
  const bad = (n) => n.type.name === "blockSdt" || n.type.name === "sdt" || (n.type.name === "paragraph" && (n.attrs.numPr || n.attrs._sectionProperties || n.attrs.sectionBreakType));
  if (listPara(node)) node.descendants((n) => { if (!v) return false; if (bad(n)) { v = false; return false; } return true; });
  else if (bad(node)) v = false; else node.descendants((n) => { if (!v) return false; if (bad(n)) { v = false; return false; } return true; });
  BAD.set(node, v); return v;
}
function shift(o, d) {
  if (Array.isArray(o)) return o.map((x) => shift(x, d));
  if (!o || typeof o !== "object") return o;
  let c = null;
  if (typeof o.pmStart === "number") { c = { ...o }; c.pmStart = o.pmStart + d; if (typeof o.pmEnd === "number") c.pmEnd = o.pmEnd + d; }
  for (const k of ["runs", "rows", "cells", "blocks", "content"]) if (Array.isArray(o[k])) { c = c || { ...o }; c[k] = o[k].map((x) => shift(x, d)); }
  if (c) { const m = MEAS.get(o); if (m) MEAS.set(c, m); }
  return c || o;
}
// 제자리 옮기기: 사본을 만들지 않고 위치값만 더한다(블록 객체·잰 값·id 그대로). 이 블록들은 캐시만 가지고 있고
//  쪽 조각(fragment)은 위치를 따로 복사해 두므로 지난 배치 결과는 영향받지 않는다.
function shiftIn(o, d) {
  if (typeof o.pmStart === "number") o.pmStart += d;
  if (typeof o.pmEnd === "number") o.pmEnd += d;
  const r = o.runs; if (r) for (let i = 0; i < r.length; i++) { const x = r[i]; if (x && typeof x === "object") shiftIn(x, d); }
  if (o.rows) for (const x of o.rows) shiftIn(x, d);
  if (o.cells) for (const x of o.cells) shiftIn(x, d);
  if (o.blocks) for (const x of o.blocks) shiftIn(x, d);
  if (Array.isArray(o.content)) for (const x of o.content) if (x && typeof x === "object") shiftIn(x, d);
}
// xe(toFlowBlocks) 맨 위 반복에서: 캐시에 있으면 블록을 넣고 true
globalThis.__fxFlowHit = (node, pos, out, ctx) => {
  if (globalThis.__fxNoFlowCache) return false;
  const e = FLOW.get(node); if (!e || e.ctx !== ctxKey(ctx) || e.theme !== ctx.theme) { stats.miss++; return false; }
  if (e.base !== pos) { const d = pos - e.base; if (globalThis.__fxShiftCopy) e.blocks = e.blocks.map((b) => shift(b, d)); else for (const b of e.blocks) shiftIn(b, d); e.base = pos; stats.shift++; } else stats.hit++;
  if (e.list) {
    // A() 가 하던 번호 세기를 그대로 한 번 해서(뒤 문단 번호가 맞도록) 표시가 달라졌으면 새 id 로 바꾼다(다시 재고 다시 그림)
    const b = e.blocks[0], p = globalThis.__fxListMark(node.attrs, ctx.listCounters, ctx.listSeenNumIds);
    const want = p != null ? p : node.attrs.listMarker;
    if (b && b.attrs && b.attrs.listMarker !== want) { const nb = { ...b, id: globalThis.__fxNewId(), attrs: { ...b.attrs } }; if (want == null) delete nb.attrs.listMarker; else nb.attrs.listMarker = want; e.blocks = [nb, ...e.blocks.slice(1)]; stats.relist = (stats.relist || 0) + 1; }
  }
  for (const b of e.blocks) out.push(b);
  return true;
};
globalThis.__fxFlowPut = (node, pos, out, from, ctx) => {
  if (globalThis.__fxNoFlowCache) return;
  const W = stats.why || (stats.why = {}), why = (k) => { W[k] = (W[k] || 0) + 1; };
  if (out.length === from) return why("empty:" + node.type.name);
  if (!cacheable(node)) return why("bad:" + node.type.name);
  const blocks = out.slice(from);
  if (blocks.some((b) => b.sdtGroups || (b.runs && b.runs.some((r) => r.inlineSdtWidget)))) return why("sdt");
  const list = !!listPara(node);
  if (list && (blocks.length !== 1 || !globalThis.__fxListMark || !ctx.listCounters)) return why("list");
  FLOW.set(node, { blocks, base: pos, ctx: ctxKey(ctx), theme: ctx.theme, list });
};
// 재기: 떠 있는 글상자 영역이 없을 때만 캐시
globalThis.__fxMeasWrap = (rs) => rs.__fx || (rs.__fx = (b, w, zones, yoff) => {
  if (zones && zones.length) return rs(b, w, zones, yoff);
  const m = MEAS.get(b); if (m && m.w === w) { stats.mhit++; return m.m; }
  stats.mmiss++;
  const r = rs(b, w, zones, yoff); MEAS.set(b, { w, m: r }); return r;
});

// 댓글·변경 추적 표시가 하나도 없는 노드인가(노드마다 한 번만 훑는다)
const ANCH = new WeakMap();
const revAttrs = (x) => x && (x.trIns || x.trDel || x.pPrIns || x.pPrDel || (x.cellMarker && x.cellMarker.info && x.cellMarker.info.revisionId != null) || [x.pPrChange, x.trPrChange, x.tcPrChange, x.tblPrChange].some((a) => Array.isArray(a) && a.length));
globalThis.__fxNoAnch = (node, cm, im, dm) => {
  let v = ANCH.get(node); if (v !== undefined) return v;
  v = !revAttrs(node.attrs);
  if (v) node.descendants((n) => { if (!v) return false; if (revAttrs(n.attrs) || (n.isInline && n.marks.some((m) => m.type === cm || m.type === im || m.type === dm))) { v = false; return false; } return true; });
  ANCH.set(node, v); return v;
};
// 문서 모델 변환(getDocument) 기억: 타자가 멈춘 뒤 도는 변환에서만 쓴다(저장·쪽 설정 등은 늘 새로)
const DOCM = new WeakMap();
globalThis.__fxDocMemo = (node, fn, fresh) => {
  if (!globalThis.__fxDocMemoOn || fresh) return fn(node);
  let r = DOCM.get(node); if (r === undefined) { r = fn(node); DOCM.set(node, r); stats.dmiss = (stats.dmiss || 0) + 1; } else stats.dhit = (stats.dhit || 0) + 1;
  return r;
};

// 맨 위 노드마다 한 번만 계산해 두는 도우미(노드는 바뀌지 않는 값이라 WeakMap 으로 충분)
const memoTop = (fn) => { const m = new WeakMap(); return (node, ...a) => { let v = m.get(node); if (v === undefined) { v = fn(node, ...a); m.set(node, v); } return v; }; };
// 문단 수(문단 변경 추적 플러그인이 거래마다 셈)
const paraCnt = memoTop((n) => { if (n.type.name === "paragraph") return 1; let c = 0; n.descendants((x) => { if (x.type.name === "paragraph") { c++; return false; } return true; }); return c; });
globalThis.__fxParaCount = (doc) => { let t = 0; doc.forEach((c) => { t += paraCnt(c); }); return t; };
// 문단 id: 모두 있고 겹치지 않으면 true(아니면 라이브러리 원래 코드가 고친다)
const paraIds = memoTop((n) => { const ids = []; let ok = true; const one = (x) => { const id = x.attrs.paraId; if (!id) ok = false; else ids.push(id); };
  if (n.type.name === "paragraph") one(n); else n.descendants((x) => { if (x.type.name === "paragraph") { one(x); return false; } return true; });
  return ok ? ids : null; });
globalThis.__fxParaIdsOk = (doc) => { const seen = new Set(); let ok = true;
  doc.forEach((c) => { if (!ok) return; const ids = paraIds(c); if (!ids) { ok = false; return; } for (const id of ids) { if (seen.has(id)) { ok = false; return; } seen.add(id); } });
  return ok; };
// 변경 추적 표시(삽입·삭제 글자, 문단·표 속성 변경)가 문서에 하나도 없는가
const noRevMemo = new WeakMap();
globalThis.__fxNoRev = (doc, ins, del) => { let ok = true;
  doc.forEach((c) => { if (!ok) return; let v = noRevMemo.get(c);
    if (v === undefined) { v = !revAttrs(c.attrs); if (v) c.descendants((n) => { if (!v) return false; if (revAttrs(n.attrs) || (n.isInline && n.marks.some((m) => m.type === ins || m.type === del))) { v = false; return false; } return true; }); noRevMemo.set(c, v); }
    if (!v) ok = false; });
  return ok; };
// 댓글 id 목록(지워진 댓글 정리용)
const cmtMemo = new WeakMap();
globalThis.__fxCmtIds = (doc, cm) => { const out = [];
  doc.forEach((c) => { let v = cmtMemo.get(c); if (!v || v.cm !== cm) { const ids = []; const add = (n) => { for (const m of n.marks) if (m.type === cm) ids.push(m.attrs.commentId); }; add(c); c.descendants(add); v = { cm, ids }; cmtMemo.set(c, v); } for (const id of v.ids) out.push(id); });
  return out; };

// 쪽 지문(크기·여백·쪽 번호·조각 id·좌표 + 조각마다 ps:/pe: 위치)에서 위치만 같은 값만큼 밀렸는가
const fpSplit = (fp) => { const nums = []; const geo = fp.replace(/,(ps|pe):(-?\d+)/g, (m, k, v) => { nums.push(+v); return "," + k; }); return { geo, nums }; };
globalThis.__fxPageShift = (oldFp, newFp, el, rendered) => {
  // 그려지지 않은 쪽은 라이브러리가 지문만 바꾸면 되므로(싸다) 맡기고, 각주 칸이 있는 쪽은 그냥 다시 그린다
  if (!rendered || globalThis.__fxNoPageShift || !oldFp || oldFp.includes("|fn:")) return false;
  const a = fpSplit(oldFp), b = fpSplit(newFp);
  if (a.geo !== b.geo || a.nums.length !== b.nums.length || !a.nums.length) return false;
  const d = b.nums[0] - a.nums[0]; if (!d) return false;
  for (let i = 1; i < a.nums.length; i++) if (b.nums[i] - a.nums[i] !== d) return false;
  stats.pshift++;
  const content = el.querySelector(".layout-page-content"); if (!content) return false;
  for (const x of content.querySelectorAll("[data-pm-start],[data-pm-end]")) {
    if (x.closest(".layout-page-header,.layout-page-footer,[data-fx-note]")) continue;
    if (x.dataset.pmStart != null && x.dataset.pmStart !== "") x.dataset.pmStart = String(+x.dataset.pmStart + d);
    if (x.dataset.pmEnd != null && x.dataset.pmEnd !== "") x.dataset.pmEnd = String(+x.dataset.pmEnd + d);
  }
  return true;
};

// 표 행 나눔 위치(ve): 표 블록 + 잰 값이 같으면 같은 결과(읽기만 함)
const VE = new WeakMap();
globalThis.__fxVe = (fn, block, meas) => { const c = VE.get(block); if (c && c.m === meas) return c.r; const r = fn(block, meas); VE.set(block, { m: meas, r }); return r; };
// 각주 참조가 있는 블록만(블록은 내용이 같으면 같은 객체라 한 번만 본다)
const FNREF = new WeakMap();
const hasFnRef = (b) => { let v = FNREF.get(b); if (v !== undefined) return v;
  v = false;
  if (b.kind === "paragraph") v = (b.runs || []).some((r) => r.kind === "text" && r.footnoteRefId != null);
  else if (b.kind === "table") v = (b.rows || []).some((row) => (row.cells || []).some((c) => (c.blocks || []).some(hasFnRef)));
  else if (b.kind === "textBox") v = (b.content || []).some(hasFnRef);
  FNREF.set(b, v); return v; };
globalThis.__fxFnRefBlocks = (blocks) => blocks.filter(hasFnRef);
