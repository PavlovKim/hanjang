// 「AI로 만들기…」(공용 lib/fxai.js) 에 넘길 docx 어댑터. kind "text"(표 안이면 "cells").
//  표 안(커서·칸 선택): 고른 칸들을 탭 구분 글로 보내고, 결과(FxAI.cellsOf)를 왼쪽 위 칸부터 채운다. 모자란 행은 표 아래에 늘리고, 열은 있는 만큼만.
//  넣기: 여러 문단이면 문단을 나눠 한 번의 거래로 넣는다(실행 취소 한 번). 모든 줄에 탭이 있으면 진짜 표로 넣는다.
import { Fragment, Slice } from "prosemirror-model";
import { TextSelection } from "prosemirror-state";
import { TableMap } from "prosemirror-tables";

const isTable = (lines) => lines.length >= 2 && lines.every((l) => l.includes("\t"));
function paraOf(schema, text, attrs) { return schema.nodes.paragraph.create(attrs, text ? schema.text(text) : null); }
function tableOf(schema, rows) {
  const n = schema.nodes, cols = Math.max(...rows.map((r) => r.length));
  const cell = (t, head) => n.tableCell.createAndFill(null, paraOf(schema, t || "", null)) || n.tableCell.create(null, paraOf(schema, t || "", null));
  const trs = rows.map((r, i) => n.tableRow.create(null, Array.from({ length: cols }, (_, j) => cell(r[j], i === 0))));
  return n.table.createAndFill(null, trs) || n.table.create(null, trs);
}
const isCell = (n) => n && /^(cell|header_cell)$/.test(n.type.spec.tableRole || "");
const cellDepth = ($p) => { for (let d = $p.depth; d > 0; d--) if (isCell($p.node(d))) return d; return -1; };
const cellText = (n) => { const ps = []; n.forEach((c) => ps.push(c.textContent)); return ps.join(" ").replace(/\s+/g, " ").trim(); };
// 지금 선택이 표 안이면 { table, tablePos, map, rect, single, caret } — 칸 선택(CellSelection)·한 칸 안 커서·여러 칸에 걸친 글 선택
export function tableSel(state) {
  const sel = state.selection;
  let $a, $b;
  if (sel.$anchorCell && sel.$headCell) { $a = sel.$anchorCell; $b = sel.$headCell; }
  else {
    const da = cellDepth(sel.$from), db = cellDepth(sel.$to); if (da < 0 || db < 0) return null;
    $a = state.doc.resolve(sel.$from.before(da)); $b = state.doc.resolve(sel.$to.before(db));
    if ($a.depth < 2 || $b.depth < 2 || $a.before($a.depth - 1) !== $b.before($b.depth - 1)) return null;   // 다른 표
  }
  const table = $a.node(-1), tablePos = $a.before(-1), start = tablePos + 1, map = TableMap.get(table);
  const rect = map.rectBetween($a.pos - start, $b.pos - start);
  const single = rect.right - rect.left === 1 && rect.bottom - rect.top === 1;
  return { table, tablePos, map, rect, single, caret: !sel.$anchorCell };
}
// 표의 칸 글자 → 2차원 배열(rect 를 주면 그 범위만). 병합 칸은 첫 자리에만 글, 나머지는 빈칸
export function tableRows(table, rect) {
  const map = TableMap.get(table), r = rect || { left: 0, top: 0, right: map.width, bottom: map.height }, out = [];
  const seen = new Set();
  for (let y = r.top; y < r.bottom; y++) {
    const row = [];
    for (let x = r.left; x < r.right; x++) { const p = map.map[y * map.width + x]; row.push(seen.has(p) ? "" : cellText(table.nodeAt(p))); seen.add(p); }
    out.push(row);
  }
  return out;
}
const tsvOf = (rows) => window.FxAI && window.FxAI.tsv ? window.FxAI.tsv(rows) : rows.map((r) => r.join("\t")).join("\n");
const gridOf = (text) => window.FxAI && window.FxAI.cellsOf ? window.FxAI.cellsOf(text) : String(text).split(/\r?\n/).filter((l) => l.trim()).map((l) => l.includes("\t") ? l.split("\t") : [l]);
// 칸 글자 모양 유지: 칸 첫 문단의 속성 + 첫 글자 조각의 표시(굵게·크기 등)
function cellStyle(cell) {
  const p = cell.firstChild && cell.firstChild.type.name === "paragraph" ? cell.firstChild : null; let marks = null;
  cell.descendants((n) => { if (marks) return false; if (n.isText) { marks = n.marks; return false; } return true; });
  return { pAttrs: p ? p.attrs : null, marks: marks || [] };
}
// keepId 가 아니면 문단 id(paraId·textId)는 비운다(같은 id 가 둘 생기지 않게)
const styledPara = (schema, st, t, keepId) => schema.nodes.paragraph.create(st.pAttrs && !keepId ? { ...st.pAttrs, paraId: null, textId: null } : st.pAttrs, t ? schema.text(t, st.marks) : null);
// 결과를 표 칸에 채운다(한 거래). replace: 칸 글을 바꾼다 / 아니면 첫 칸은 커서 자리에, 나머지 칸은 비었으면 채우고 글이 있으면 문단을 덧붙인다
function fillCells(view, ts, grid, replace) {
  const { state } = view, schema = state.schema, sel = state.selection;
  let tr = state.tr;
  const { tablePos, rect } = ts; let { table, map } = ts;
  const cols = Math.max(1, Math.min(Math.max(...grid.map((r) => r.length)), map.width - rect.left));
  // 모자란 행: 마지막 행을 본떠(같은 칸 종류·속성·글자 모양, 빈 글) 표 아래에 붙인다
  const need = rect.top + grid.length - map.height;
  if (need > 0) {
    const last = table.lastChild, rows = [];
    for (let k = 0; k < need; k++) {
      const cells = []; last.forEach((c) => cells.push(c.type.create({ ...c.attrs, rowspan: 1 }, styledPara(schema, cellStyle(c), ""))));
      rows.push(last.type.create(last.attrs, cells));
    }
    tr = tr.insert(tablePos + table.nodeSize - 1, rows);
    table = tr.doc.nodeAt(tablePos); map = TableMap.get(table);
  }
  const start = tablePos + 1, jobs = [], seen = new Set();
  for (let i = 0; i < grid.length; i++) for (let j = 0; j < cols; j++) {
    const y = rect.top + i, x = rect.left + j; if (y >= map.height || x >= map.width) continue;
    const rel = map.map[y * map.width + x]; if (seen.has(rel)) continue; seen.add(rel);
    jobs.push({ pos: start + rel, text: String(grid[i][j] == null ? "" : grid[i][j]).trim(), first: i === 0 && j === 0 });
  }
  jobs.sort((a, b) => b.pos - a.pos);   // 뒤에서부터 고쳐 앞 칸 위치가 밀리지 않게
  let firstPos = null;
  for (const jb of jobs) {
    const cell = tr.doc.nodeAt(jb.pos), st = cellStyle(cell), from = jb.pos + 1, to = jb.pos + cell.nodeSize - 1;
    if (jb.first) firstPos = jb.pos;
    if (jb.first && ts.caret && !(replace && sel.empty)) {
      // 첫 칸: 커서 자리(글을 골랐으면 그 글을 바꾸거나 그 뒤)에 넣는다
      if (!jb.text) continue;
      const a = replace ? sel.from : sel.to, b = replace ? sel.to : sel.to;
      tr = tr.insertText(jb.text, a, b); continue;
    }
    if (replace || !cellText(cell)) tr = tr.replaceWith(from, to, styledPara(schema, st, jb.text, true));
    else if (jb.text) tr = tr.insert(to, styledPara(schema, st, jb.text));
  }
  if (firstPos != null) { const c = tr.doc.nodeAt(firstPos); if (c && c.firstChild) tr = tr.setSelection(TextSelection.create(tr.doc, firstPos + 1 + c.firstChild.nodeSize - 1)); }
  view.dispatch(tr.scrollIntoView()); view.focus();
}
export function aiAdapter(getView) {
  const v = () => getView();
  const ts = () => { const x = v(); return x ? tableSel(x.state) : null; };
  return {
    get kind() { return ts() ? "cells" : "text"; },
    get canReplace() { const x = v(); if (!x) return false; const t = tableSel(x.state); return t ? (t.caret && t.single && x.state.selection.empty ? !!cellText(x.state.doc.nodeAt(x.state.selection.$from.before(cellDepth(x.state.selection.$from)))) : true) : !x.state.selection.empty; },
    selection: () => {
      const x = v(); if (!x) return ""; const { from, to, empty } = x.state.selection, t = tableSel(x.state);
      if (t) {
        if (t.caret && t.single && !empty) return x.state.doc.textBetween(from, to, " ", " ");   // 한 칸 안 글 일부
        return tsvOf(tableRows(t.table, t.rect));   // 칸 범위 · 커서만 있으면 그 칸
      }
      return from === to ? "" : x.state.doc.textBetween(from, to, "\n\n", " ");
    },
    context: () => {
      const x = v(); if (!x) return ""; const all = x.state.doc.textBetween(0, x.state.doc.content.size, "\n\n", " "), t = tableSel(x.state);
      return t ? `[커서가 있는 표 — 탭 구분]\n${tsvOf(tableRows(t.table))}\n\n${all}` : all;
    },
    insert(text, { replace } = {}) {
      const view = v(); if (!view) throw new Error("편집기가 준비되지 않았습니다");
      const { state } = view, schema = state.schema;
      const t = tableSel(state);
      if (t) {
        const grid = gridOf(String(text).replace(/\r\n?/g, "\n").replace(/\n+$/, ""));
        if (!grid.length) return;
        // 한 칸 · 한 줄 결과 · 커서/글 선택: 지금처럼 그 자리에 글로(칸 하나만 바꾸기는 아래 fillCells 가 칸 전체를)
        if (!(t.single && grid.length === 1 && grid[0].length === 1 && t.caret && (!replace || !state.selection.empty))) return fillCells(view, t, grid, replace);
      }
      let tr = state.tr;
      if (!replace) tr = tr.setSelection(TextSelection.create(tr.doc, state.selection.to));
      const lines = String(text).replace(/\r\n?/g, "\n").replace(/\n+$/, "").split("\n");
      const blocks = [];
      // 빈 줄로 나뉜 덩어리마다: 표 모양이면 표, 아니면 줄마다 문단(목록 줄 "- ", "1. " 은 글자 그대로)
      let chunk = [];
      const flush = () => {
        if (!chunk.length) return;
        if (isTable(chunk)) { try { blocks.push(tableOf(schema, window.FxAI ? window.FxAI.rows(chunk.join("\n")) : chunk.map((l) => l.split("\t")))); chunk = []; return; } catch {} }
        for (const l of chunk) blocks.push(paraOf(schema, l, null));
        chunk = [];
      };
      for (const l of lines) { if (l.trim()) chunk.push(l); else flush(); }
      flush();
      if (!blocks.length) return;
      if (blocks.length === 1 && blocks[0].type.name === "paragraph") tr = tr.insertText(blocks[0].textContent, tr.selection.from, tr.selection.to);
      else {
        const hasTable = blocks.some((b) => b.type.name !== "paragraph");
        // 문단만이면 앞뒤를 지금 문단에 이어 붙이고(open 1), 표가 있으면 블록째 넣는다
        tr = tr.replaceSelection(hasTable ? new Slice(Fragment.from(blocks), 0, 0) : new Slice(Fragment.from(blocks), 1, 1));
      }
      view.dispatch(tr.scrollIntoView()); view.focus();
    },
  };
}
