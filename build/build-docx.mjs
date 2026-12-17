// docx 편집기 묶기: node build-docx.mjs → ext/media/lib/docx-editor.js(.css)
// 고친 점: 쪽 배치 엔진이 글 안 도형(shape 노드)을 건너뛰어 화면에 안 보였다 → 도형을 SVG 그림(image 런)으로 바꿔 그린다.
import * as esbuild from "esbuild";
import fs from "node:fs";
const KO_LABELS = [["Paste as Plain Text", "텍스트만 붙여넣기"], ["Cut", "잘라내기"], ["Copy", "복사"], ["Paste", "붙여넣기"], ["Select All", "모두 선택"], ["Delete", "삭제"],
  ["Insert row above", "위에 행 삽입"], ["Insert row below", "아래에 행 삽입"], ["Delete row", "행 삭제"], ["Insert column left", "왼쪽에 열 삽입"], ["Insert column right", "오른쪽에 열 삽입"],
  ["Delete column", "열 삭제"], ["Comment", "메모"], ["Single", "한 줄"], ["Double", "두 줄"], ["Justify", "양쪽 맞춤"], ["Center", "가운데 맞춤"], ["Align Right", "오른쪽 맞춤"], ["Align Left", "왼쪽 맞춤"]];
// 그림 밝기·대비(a:blip 안 a:lum): 불투명도(opacity)가 흐르는 길을 따라 fxLum={bright,contrast}(%) 를 싣는다 — 읽기·노드·배치·그리기·저장
const LUM = {
  "chunk-FXS2N2FV": [["T=se(c$1),", "T=se(c$1),fxL1=globalThis.__fxLumOf(c$1),"], ["T!==void 0&&(h$1.opacity=T)", "T!==void 0&&(h$1.opacity=T),fxL1&&(h$1.fxLum=fxL1)"],
    ["j$1=se(h$1),", "j$1=se(h$1),fxL2=globalThis.__fxLumOf(h$1),"], ["j$1!==void 0&&(I.opacity=j$1)", "j$1!==void 0&&(I.opacity=j$1),fxL2&&(I.fxLum=fxL2)"]],
  "chunk-JHTTIFGA": [["opacity:e.opacity,effectExtentTop:", "opacity:e.opacity,fxLum:e.fxLum||null,effectExtentTop:"],
    // 수식 글자 크기 읽기: OMML 안 w:sz 를 글자 크기 표시로
    ['function oe(e){return b.node("math",{display:e.display,ommlXml:e.ommlXml,plainText:e.plainText||""})}', 'function oe(e){return b.node("math",{display:e.display,ommlXml:e.ommlXml,plainText:e.plainText||""},void 0,globalThis.__fxMathMarks?globalThis.__fxMathMarks(b,e.ommlXml):void 0)}']],
  "chunk-EHNE3TOH": [["opacity:{default:null},effectExtentTop:", "opacity:{default:null},fxLum:{default:null},effectExtentTop:"],
    // 큰 문서 속도: 글자 하나마다 문서 전체를 훑던 문단 세기·문단 id 중복 검사 → 맨 위 노드마다 기억(docx-perf.mjs)
    ['function pt(n){let t=0;return n.descendants(', 'function pt(n){if(globalThis.__fxParaCount)return globalThis.__fxParaCount(n);let t=0;return n.descendants('],
    ['function ft(n){let t=new Set,e=[];return n.descendants(', 'function ft(n){if(globalThis.__fxParaIdsOk&&globalThis.__fxParaIdsOk(n))return [];let t=new Set,e=[];return n.descendants('],
    // 목차: 넣을 제목이 없으면 말없이 끝나던 것 → 안내 · 제목 글자 한국어
    ["if(a$1.length===0)return  false;if(!r)return  true;let{schema:o}=e", "if(a$1.length===0)return r&&globalThis.__fxNoToc&&globalThis.__fxNoToc(),false;if(!r)return  true;let{schema:o}=e"],
    ['o.text("Table of Contents",', 'o.text("목차",'],
    // 목차를 넣은 뒤 쪽 배치가 끝나면 쪽 번호를 채운다(점선 채움 + 오른쪽 맞춤 탭)
    ["return s.insert(d,Fragment.from(l)),r(s.scrollIntoView()),true}", "return s.insert(d,Fragment.from(l)),r(s.scrollIntoView()),globalThis.__fxTocInserted&&setTimeout(globalThis.__fxTocInserted,0),true}"]],
  // 목차 제목 찾기: HeadingN 이름만 보던 것 → 스타일의 개요 수준(outlineLvl, basedOn 따라)도. 한국어 Word 는 제목 스타일 ID 가 "1","2"…
  "chunk-OZMNIX6U": [["if(e==null&&i){let t=i.match(/^[Hh]eading(\\d)$/);t&&(e=parseInt(t[1],10)-1);}", "if(e==null&&i){let t=i.match(/^[Hh]eading(\\d)$/);t&&(e=parseInt(t[1],10)-1);}e==null&&i&&globalThis.__fxOutlineOf&&(e=globalThis.__fxOutlineOf(i));"]],
  "chunk-VMUZMA65": [["e.opacity<1&&(r.opacity=e.opacity),", "e.opacity<1&&(r.opacity=e.opacity),e.fxLum&&(r.fxLum=e.fxLum),"],
    // 큰 문서 속도: 타자 중 문서 모델 변환(getDocument)을 맨 위 노드마다 기억(docx-perf.mjs, 타자 멈춤 때 도는 변환에서만)
    ['return t.forEach(r=>{if(r.type.name==="paragraph"){let o=T(r);n.length>0&&(o.content=[...n,...o.content],n=[]),e.push(o);}else if(r.type.name==="table")i(),e.push(F(r));',
     'return t.forEach(r=>{if(r.type.name==="paragraph"){let o=globalThis.__fxDocMemo?globalThis.__fxDocMemo(r,T,n.length>0):T(r);n.length>0&&(o.content=[...n,...o.content],n=[]),e.push(o);}else if(r.type.name==="table")i(),e.push(globalThis.__fxDocMemo?globalThis.__fxDocMemo(r,F,false):F(r));'],
    // 수식 글자 크기: 수식에 걸린 글자 크기 표시를 OMML 의 m:r/w:rPr/w:sz 로 저장
    ['return {type:"mathEquation",display:e.display||"inline",ommlXml:e.ommlXml,', 'return {type:"mathEquation",display:e.display||"inline",ommlXml:globalThis.__fxMathSz?globalThis.__fxMathSz(e.ommlXml,t.marks):e.ommlXml,']],
  "chunk-4STCT4ZH": [["f=u?`<a:blip r:embed=\"${i}\">${u}</a:blip>`", "fxU=(u||\"\")+globalThis.__fxLumXml(e.fxLum),f=fxU?`<a:blip r:embed=\"${i}\">${fxU}</a:blip>`"]],
  // 큰 문서 속도: 변경 추적 목록(글자마다 문서 전체를 훑음) → 변경 표시가 하나도 없으면 바로 빈 목록
  "chunk-HJE46MS3": [["if(!b&&!g)return K;let d=[]", "if(!b&&!g)return K;if(globalThis.__fxNoRev&&globalThis.__fxNoRev(U,b,g))return K;let d=[]"]],
  "chunk-5UCYRCUV": [["opacity:a.opacity,isInsertion:", "opacity:a.opacity,fxLum:a.fxLum,isInsertion:"],
    // 큰 문서 속도: 쪽 배치 블록을 맨 위 노드마다 캐시(docx-perf.mjs)
    // 번호 목록 문단도 캐시: 번호 세기 함수(_)와 블록 id 함수(c)를 밖에서 부를 수 있게
    ["}function _(e,s$1,i){let n=e.numPr;", "}globalThis.__fxListMark=_;globalThis.__fxNewId=c;function _(e,s$1,i){let n=e.numPr;"],
    ["return e.forEach((d,f)=>{g(d,r+f,[]);}),t}", "return e.forEach((d,f)=>{if(globalThis.__fxFlowHit&&globalThis.__fxFlowHit(d,r+f,t,n))return;let fx0=t.length;g(d,r+f,[]);globalThis.__fxFlowPut&&globalThis.__fxFlowPut(d,r+f,t,fx0,n);}),t}"]],
  // 큰 문서 속도: 표마다 행 나눔 위치 계산(쪽 배치 때마다 모든 표) → 표 블록·잰 값이 같으면 지난 결과
  "chunk-L7HQCG64": [["let o=Xt(e),i=Gt(t,o),s=ve(e,t),a=0", "let o=Xt(e),i=Gt(t,o),s=globalThis.__fxVe?globalThis.__fxVe(ve,e,t):ve(e,t),a=0"]],
  "chunk-G2ADB4YD": [
    // 큰 문서 속도: 각주 참조 찾기(배치마다 모든 글자 조각) → 각주 참조가 없는 블록은 건너뜀
    ["return n(e),t}function Se(e,t){", "return n(globalThis.__fxFnRefBlocks?globalThis.__fxFnRefBlocks(e):e),t}function Se(e,t){"],
    // 큰 문서 속도: 앞쪽 글이 늘거나 줄어 위치만 밀린 쪽은 다시 그리지 않고 data-pm-start/end 값만 옮긴다(docx-perf.mjs)
    ["if(k.fingerprint===R&&!h){let P=I.get(k.element);P&&(P.page=e[w]);continue}", "if(k.fingerprint===R&&!h){let P=I.get(k.element);P&&(P.page=e[w]);continue}if(!h&&globalThis.__fxPageShift){let P=I.get(k.element);if(globalThis.__fxPageShift(k.fingerprint,R,k.element,P&&P.rendered)){k.fingerprint=R;P&&(P.page=e[w]);continue}}"],["cropLeft:i.cropLeft,opacity:i.opacity});", "cropLeft:i.cropLeft,opacity:i.opacity,fxLum:i.fxLum});"], ["function ie(e){return !!(", "function ie(e){return !!(e.fxLum||"],
    ["function ae(e,t){", "function ae(e,t){t.fxLum&&(e.style.filter=globalThis.__fxLumCss(t.fxLum));"],
    // 자르기: object-fit:cover 근사(비율이 다르게 자르면 어긋남) → Chromium object-view-box 로 a:srcRect 그대로
    ['e.style.objectFit="cover",e.style.objectPosition=`${i}% ${d}%`;', 'CSS.supports("object-view-box","inset(1% 1% 1% 1%)")?(e.style.objectFit="fill",e.style.setProperty("object-view-box",`inset(${n*100}% ${o*100}% ${r*100}% ${a*100}%)`)):(e.style.objectFit="cover",e.style.objectPosition=`${i}% ${d}%`);']],
};
// 다단·단 나눔·번호 형식(docx-cols.mjs): 쪽 나누기·배치 흐름을 우리 것으로, 단 폭·구분선, 단 나눔 읽기·저장·배치, 동아시아 번호 형식
const COLS = {
  "chunk-L7HQCG64": [["function me(e){", "function me(e){if(globalThis.__fxPaginator)return globalThis.__fxPaginator(e);"],
    ["nt(e);let B=pe(e),T=he(B),I=0;for(", "if(globalThis.__fxRunLayout){nt(e);globalThis.__fxRunLayout({e,t,M,g,d,S,P,fn:{pe,he,de,be,Ut,Kt,$t,jt,qt,Jt,c$1}});return M.pages.length===0&&M.getCurrentState(),{pageSize:r,pages:M.pages,columns:n.columns,pageGap:n.pageGap}}nt(e);let B=pe(e),T=he(B),I=0;for("],
    // 단 나눔으로 끝나는 줄 뒤에서 조각을 끊고 다음 단(단이 하나면 다음 쪽)으로
    ["let i=J(e),s=Q(e),a=0;for(;a<o.length;){", "let i=J(e),s=Q(e),a=0,fxCB=0;for(;a<o.length;){"],
    ["if(f<=c||d===0)g=f,d++;else break}", "if(f<=c||d===0){g=f,d++;if(globalThis.__fxColBrkLine&&globalThis.__fxColBrkLine(e,o[C])){fxCB=1;break}}else break}"],
    ["I.y=w.y,a+=d,a<o.length&&n.ensureFits(o[a].lineHeight)", "I.y=w.y,a+=d,fxCB&&(fxCB=0,n.forceColumnBreak()),a<o.length&&n.ensureFits(o[a].lineHeight)"]],
  "chunk-5UCYRCUV": [['else if(u.type.name==="hardBreak")n.push({kind:"lineBreak",pmStart:m,pmEnd:m+u.nodeSize});', 'else if(u.type.name==="hardBreak")n.push({kind:"lineBreak",fxCol:u.attrs.fxBreak==="column"||void 0,pmStart:m,pmEnd:m+u.nodeSize});'],
    ["let h=o.columnCount??1;if(h>1){let k={count:h,gap:a$1(o.columnSpace??720),equalWidth:o.equalWidth??true,separator:o.separator};c$1.columns=k;}", "let h=o.columnCount??1;{let k=globalThis.__fxColsOf(o,h,a$1);k&&(c$1.columns=k);}"],
    ['function K(e,s){if(e<=0)return "";switch(s){', 'function K(e,s){if(e<=0)return "";{let fx=globalThis.__fxNumFmt&&globalThis.__fxNumFmt(e,s);if(fx!=null)return fx}switch(s){']],
  // 번호 시작 값: 수준(w:lvl)의 w:start 를 안 보고 lvlOverride 의 startOverride 만 보던 것 → 수준 시작 값도(1 이 아닐 때)
  "chunk-VJFIAFZ5": [["startOverride:o?.startOverride}}", "startOverride:o?.startOverride??(i.start!=null&&i.start!==1?i.start:void 0)}}"]],
  "chunk-ZVLJ5D3Q": [["function xt(e){let n=e?.columnCount??1;", "function xt(e){if(globalThis.__fxColsOf)return e?globalThis.__fxColsOf(e,e.columnCount??1,$):void 0;let n=e?.columnCount??1;"],
    ["function ve(e){let n=e.pageSize.w-e.margins.left-e.margins.right,i=e.columns;", "function ve(e){let n=e.pageSize.w-e.margins.left-e.margins.right,i=e.columns;{let fx=globalThis.__fxMeasColW&&globalThis.__fxMeasColW(n,i);if(fx!=null)return fx}"]],
  "chunk-G2ADB4YD": [["if(e.columns&&e.columns.separator&&e.columns.count>1){", "if(globalThis.__fxColSep&&globalThis.__fxColSep(e,i,o));else if(e.columns&&e.columns.separator&&e.columns.count>1){"],
    ["function Tt(e){let t=[];", "function Tt(e){let t=[];e.fxCols&&t.push(globalThis.__fxColPrint(e));"]],
  "chunk-EHNE3TOH": [['var qt=c({name:"hardBreak",schemaNodeName:"hardBreak",nodeSpec:{inline:true,group:"inline",selectable:false,parseDOM:[{tag:"br"}],toDOM(){return ["br"]}}', 'var qt=c({name:"hardBreak",schemaNodeName:"hardBreak",nodeSpec:{inline:true,group:"inline",selectable:false,attrs:{fxBreak:{default:null}},parseDOM:[{tag:"br.fx-colbr",getAttrs:()=>({fxBreak:"column"})},{tag:"br"}],toDOM(n){return n.attrs.fxBreak==="column"?["br",{class:"fx-colbr"}]:["br"]}}']],
  "chunk-JHTTIFGA": [['case "break":return e.breakType==="textWrapping"||!e.breakType?[b.node("hardBreak",null,void 0,n)]:[];', 'case "break":return e.breakType==="textWrapping"||!e.breakType?[b.node("hardBreak",null,void 0,n)]:e.breakType==="column"?[b.node("hardBreak",{fxBreak:"column"},void 0,n)]:[];']],
  "chunk-VMUZMA65": [['function w(){return {type:"run",content:[{type:"break",breakType:"textWrapping"}]}}', 'function w(fxn){return {type:"run",content:[{type:"break",breakType:fxn&&fxn.attrs&&fxn.attrs.fxBreak==="column"?"column":"textWrapping"}]}}'],
    ['e.type.name==="hardBreak"&&t.children.push(w())', 'e.type.name==="hardBreak"&&t.children.push(w(e))'],
    ['o.type.name==="hardBreak"?(n&&(e.push(n),n=null,i=null),e.push(w())', 'o.type.name==="hardBreak"?(n&&(e.push(n),n=null,i=null),e.push(w(o))']],
};
function fxApply(s, path) {
  for (const [k, list] of Object.entries(COLS)) if (path.endsWith(k + ".mjs")) for (const [f, t] of list) {
    if (s.split(f).length !== 2) throw new Error("다단·번호 패치 자리를 못 찾음: " + k + " " + f); s = s.replace(f, t);
  }
  for (const [k, list] of Object.entries(LUM)) if (path.endsWith(k + ".mjs")) for (const [f, t] of list) {
    if (s.split(f).length !== 2) throw new Error("그림 밝기 패치 자리를 못 찾음: " + k + " " + f); s = s.replace(f, t);
  }
  return s;
}
const patch = {
  name: "fx-patch",
  setup(b) {
    // 큰 문서 속도: React 는 커밋마다 포커스된 contentEditable 의 글자를 처음부터 세어 선택 위치를 기억한다(200쪽이면 커밋마다 수십 ms).
    //  ProseMirror 는 선택을 스스로 관리하고, React 는 포커스가 바뀐 경우에만 되살리므로 ProseMirror 편집 영역에서는 세지 않는다.
    b.onLoad({ filter: /react-dom\/cjs\/react-dom\.production\.min\.js$/ }, async (a) => {
      const s = fs.readFileSync(a.path, "utf8"), f = 'if(Ne(a)){if("selectionStart"in a)';
      if (s.split(f).length !== 2) throw new Error("React 선택 기억 패치 자리를 못 찾음");
      return { contents: s.replace(f, 'if(Ne(a)&&!(a.classList&&a.classList.contains("ProseMirror"))){if("selectionStart"in a)'), loader: "js" };
    });
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-5UCYRCUV\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      const tb = '{kind:"textBox",id:c(),width:n.width??b,';
      if (!s.includes(tb)) throw new Error("글상자 배치 패치 자리를 못 찾음");
      s = s.replace(tb, tb + "fxGeom:n.fxGeom,");
      const from = 'else if(u.type.name==="image"){let a=u.attrs';
      if (!s.includes(from)) throw new Error("docx 도형 패치 자리를 못 찾음");
      s = s.replace(from, 'else if(u.type.name==="image"||u.type.name==="shape"){let a=u.type.name==="shape"?globalThis.__fxShapeAsImage(u.attrs):u.attrs');
      // 수식: 기울인 글자(plainText) 대신 MathML 로 그린 상자(크기는 미리 잰 값)
      const m0 = 'else if(u.type.name==="math"){let a=u.attrs.plainText||"[equation]";n.push({kind:"text",text:a,italic:true,fontFamily:"Cambria Math",pmStart:m,pmEnd:m+u.nodeSize});}';
      if (!s.includes(m0)) throw new Error("수식 배치 패치 자리를 못 찾음");
      s = s.replace(m0, 'else if(u.type.name==="math"){let fxm=globalThis.__fxMathRun&&globalThis.__fxMathRun(u.attrs,u.marks,l);if(fxm){n.push({kind:"image",src:"data:image/gif;base64,R0lGODlhAQABAAAAACw=",width:fxm.width,height:fxm.height,alt:"fxmath",fxHtml:fxm.fxHtml,fxDepth:fxm.depth,pmStart:m,pmEnd:m+u.nodeSize});}else{let a=u.attrs.plainText||"[equation]";n.push({kind:"text",text:a,italic:true,fontFamily:"Cambria Math",pmStart:m,pmEnd:m+u.nodeSize});}}');
      return { contents: s, loader: "js" };
    });
    // 글상자(textBox 노드)를 저장 모델로 바꿀 때 shapeType 을 "rect" 로 넘겨 안 글자(w:txbxContent)가 빠지던 결함
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-VMUZMA65\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      const from = '{type:"shape",shapeType:"rect",id:e.textBoxId';
      if (!s.includes(from)) throw new Error("글상자 패치 자리를 못 찾음");
      s = s.replace(from, '{type:"shape",shapeType:"textBox",id:e.textBoxId');
      s = s.replace('{type:"shape",shapeType:"textBox",id:e.textBoxId', '{type:"shape",shapeType:"textBox",fxGeom:e.fxGeom||void 0,id:e.textBoxId');
      // 각주·미주: 편집기에서 넣거나 고친 목록(__fxNotes)을 문서 모델에 싣는다(얕은 복사라 원래 없던 목록은 사라지던 것)
      const nf = "package:{...e.package,document:i";
      if (!s.includes(nf)) throw new Error("각주 모델 패치 자리를 못 찾음");
      s = s.replace(nf, "package:{...e.package,...(globalThis.__fxNotes||{}),document:i");
      // 도형 저장: 회전·반전·배치·위치를 저장 모델에 넘긴다(원래는 크기·색만 넘겼다)
      const f2 = 'return {type:"run",content:[{type:"shape",shape:n}]}}';
      if (!s.includes(f2)) throw new Error("도형 저장 패치 자리를 못 찾음");
      s = s.replace(f2, 'return globalThis.__fxShapeWrapOut(e,n),{type:"run",content:[{type:"shape",shape:n}]}}');
      // 선 종류: 읽은 값(dash·sysDot 등)이 저장 때 실선으로 바뀌던 것 → 모르는 값은 그대로 넘긴다
      const f3 = 'style:e.outlineStyle&&r[e.outlineStyle]||"solid"';
      if (!s.includes(f3)) throw new Error("선 종류 패치 자리를 못 찾음");
      s = s.replace(f3, 'style:e.outlineStyle&&(r[e.outlineStyle]||e.outlineStyle)||"solid"');
      return { contents: s, loader: "js" };
    });
    // 시간 재기(FX_PROF=1 로 묶을 때만): 쪽 배치 단계별 ms → globalThis.__fxT
    if (process.env.FX_PROF) b.onLoad({ filter: /docx-editor-core\/dist\/editor\/index\.mjs$/ }, async (a) => {
      let s = fs.readFileSync(a.path, "utf8");
      const r = [["ie=e$1.h-t.top-t.bottom,a=c(o.doc,{theme:F$1,pageContentHeight:ie}),", "ie=e$1.h-t.top-t.bottom,fxt0=performance.now(),a=c(o.doc,{theme:F$1,pageContentHeight:ie}),fxt1=performance.now(),"],
        ["b(a,x,m$1);let p=h(a,x,f({size:e$1,margins:t})),", "b(a,x,m$1);let p=h(a,x,f({size:e$1,margins:t})),fxt2=performance.now(),"],
        ["L=X(a,p,b$1);let O=H?m(", "L=X(a,p,b$1);globalThis.__fxT={flow:fxt1-fxt0,measure:fxt2-fxt1,paginate:performance.now()-fxt2};let O=H?m("]];
      for (const [f, t] of r) { if (!s.includes(f)) throw new Error("시간 재기 자리 " + f); s = s.replace(f, t); }
      return { contents: s, loader: "js" };
    });
    // 댓글·변경 추적 위치 계산(쪽 배치마다 문서 전체를 훑음) → 댓글·변경 표시가 없는 맨 위 노드는 건너뛴다
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-HJE46MS3\.mjs$/ }, async (a) => ({ contents: fxApply(fs.readFileSync(a.path, "utf8"), a.path), loader: "js" }));
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-VJFIAFZ5\.mjs$/ }, async (a) => ({ contents: fxApply(fs.readFileSync(a.path, "utf8"), a.path), loader: "js" }));
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-ZVLJ5D3Q\.mjs$/ }, async (a) => ({ contents: fxApply(fs.readFileSync(a.path, "utf8"), a.path), loader: "js" }));
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-OZMNIX6U\.mjs$/ }, async (a) => ({ contents: fxApply(fs.readFileSync(a.path, "utf8"), a.path), loader: "js" }));
    // 다단: 문단 조각 폭을 본문 전체 폭으로 줘서 가운데 맞춤 제목·문단 음영이 옆 단까지 넘어가던 결함 → 단 폭(1단이면 본문 폭과 같다)
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-L7HQCG64\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      const f = 'case "paragraph":Ut(C,R,M,M.getContentWidth());';
      if (!s.includes(f)) throw new Error("다단 문단 폭 패치 자리를 못 찾음");
      return { contents: s.replace(f, 'case "paragraph":Ut(C,R,M,M.columnWidth);'), loader: "js" };
    });
    // 도형 안 글자 읽기: wps:txbx 가 든 도형의 모양(a:prstGeom)을 글상자 모델에 남긴다
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-FXS2N2FV\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      for (const [f, t] of [['y={type:"textBox",size:b,content:[]};', 'y={type:"textBox",size:b,content:[],fxGeom:globalThis.__fxGeomOf&&globalThis.__fxGeomOf(c)};'],
        ['T={type:"textBox",size:n,content:[]};', 'T={type:"textBox",size:n,content:[],fxGeom:globalThis.__fxGeomOf&&globalThis.__fxGeomOf(l)};']]) {
        if (!s.includes(f)) throw new Error("글상자 모양 읽기 패치 자리를 못 찾음"); s = s.replace(f, t);
      }
      return { contents: s, loader: "js" };
    });
    // 도형 안 글자 저장: 글상자의 a:prstGeom 을 rect 고정 대신 그 모양으로
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-4STCT4ZH\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      const f = 't.shapeType==="textBox"?"rect":t.shapeType';
      if (!s.includes(f)) throw new Error("글상자 모양 저장 패치 자리를 못 찾음");
      return { contents: s.replace(f, 't.shapeType==="textBox"?(t.fxGeom||"rect"):t.shapeType'), loader: "js" };
    });
    // 도형 읽기: 배치(글 앞/뒤·위치·여백)를 노드에 남긴다(원래는 버려서 떠 있는 도형이 저장 때 줄 안으로 붙었다)
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-JHTTIFGA\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      const from = 'outlineStyle:c,transform:f$1})}function $(';
      if (!s.includes(from)) throw new Error("도형 읽기 패치 자리를 못 찾음");
      const tx = 'n.push({type:"textBox",id:t.id,size:t.size,';
      if (!s.includes(tx)) throw new Error("도형→글상자 모양 패치 자리를 못 찾음");
      s = s.replace(tx, 'n.push({type:"textBox",id:t.id,fxGeom:t.fxGeom,size:t.size,');
      const tn = 'b.node("textBox",{width:o,height:l,textBoxId:e.id,';
      if (!s.includes(tn)) throw new Error("글상자 노드 패치 자리를 못 찾음");
      s = s.replace(tn, tn + "fxGeom:e.fxGeom||null,");
      return { contents: s.replace(from, 'outlineStyle:c,transform:f$1,...globalThis.__fxShapeWrapIn(e)})}function $('), loader: "js" };
    });
    // 도형 노드 속성에 배치 값 자리 추가 + 그림 끌어 옮기기 플러그인이 도형도 다루게
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-EHNE3TOH\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      const from = 'glowRadius:{default:null}},parseDOM:[{tag:"span.docx-shape"';
      // 도형 안 글자: 글상자 노드가 도형 모양(prst)을 가진다(타원·둥근 사각형 등에 글 쓰기)
      const tg = 'attrs:{width:{default:200},height:{default:null},textBoxId:{default:null},';
      if (!s.includes(tg)) throw new Error("글상자 속성 패치 자리를 못 찾음");
      s = s.replace(tg, tg + "fxGeom:{default:null},");
      if (!s.includes(from)) throw new Error("도형 속성 패치 자리를 못 찾음");
      s = s.replace(from, 'glowRadius:{default:null},position:{default:null},distTop:{default:null},distBottom:{default:null},distLeft:{default:null},distRight:{default:null},wrapText:{default:null},headEnd:{default:null},tailEnd:{default:null}},parseDOM:[{tag:"span.docx-shape"');
      s = s.replace(/([\w$.]+)\.type\.name==="image"/g, "$1.type.__fxImg");
      // 배치(텍스트 앞/뒤/정사각형) 바꾸기 명령도 도형에 쓰게
      const f3 = 'if(!l||l.type!==t)return  false;let d=l.attrs,c=nn(';
      if (!s.includes(f3)) throw new Error("배치 명령 패치 자리를 못 찾음");
      s = s.replace(f3, 'if(!l||!l.type.__fxImg)return  false;let d=l.attrs,c=nn(');
      return { contents: s, loader: "js" };
    });
    // 회전·반전한 그림(도형)은 위치 값(data-pm-start)이 감싼 요소에만 있어 눌러도 선택이 안 됐다 → 조상에서 찾는다
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-3RWJJNBU\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      const from = "let o=e.dataset.pmStart;if(o===void 0)return null;";
      if (!s.includes(from)) throw new Error("그림 적중 패치 자리를 못 찾음");
      s = s.replace(from, 'let o=e.dataset.pmStart??e.parentElement?.closest("[data-pm-start]")?.dataset.pmStart;if(o===void 0)return null;');
      return { contents: s, loader: "js" };
    });
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-G2ADB4YD\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      const from = "W(a,e.pmStart,e.pmEnd),a.appendChild(n),a}";
      if (!s.includes(from)) throw new Error("회전 그림 위치 패치 자리를 못 찾음");
      s = s.replace(from, "W(a,e.pmStart,e.pmEnd),W(n,e.pmStart,e.pmEnd),a.appendChild(n),a}");
      // 각주 칸: 각주마다 id 를 달아(data-fx-note) 쪽 아래에서 바로 고치게
      const fn0 = "let g=(u,p)=>u.content?mn(u.content,p,n,o):un(u,o)";
      if (!s.includes(fn0)) throw new Error("각주 칸 패치 자리를 못 찾음");
      s = s.replace(fn0, "let g=(u,p)=>{let el=u.content?mn(u.content,p,n,o):un(u,o);u.content&&u.content.id!=null&&(el.dataset.fxNote=u.content.id,el.dataset.fxNoteType=\"footnote\");return el}");
      // 도형 모양 글상자: 테두리·채우기를 도형 SVG 로 그린다
      const tp = "let d=t.margins??a$1;i.style.padding=";
      if (!s.includes(tp)) throw new Error("글상자 그리기 패치 자리를 못 찾음");
      s = s.replace(tp, "globalThis.__fxTbGeom&&globalThis.__fxTbGeom(i,t,e);" + tp);
      // 수식 상자: 그림 대신 MathML 을 그대로 넣는다(기준선은 수식 아래 깊이만큼 내린다)
      const z0 = 'function zt(e,t){let n=t.createElement("img");';
      if (!s.includes(z0)) throw new Error("수식 그리기 패치 자리를 못 찾음");
      s = s.replace(z0, 'function zt(e,t){if(e.fxHtml){let s=t.createElement("span");s.className=`${H.run} fx-mathrun`;s.style.display="inline-block";s.style.width=`${e.width}px`;s.style.height=`${e.height}px`;s.style.verticalAlign=`${-(e.fxDepth||0)}px`;s.innerHTML=e.fxHtml;W(s,e.pmStart,e.pmEnd);return s}let n=t.createElement("img");');
      return { contents: s, loader: "js" };
    });
    // 그림 선택·크기 손잡이·이동이 image 노드만 보던 것을 도형(shape)에도 쓰게 한다
    // 도형 읽기: w:drawing 안의 도형을 그림이 아니라 도형으로
    b.onLoad({ filter: /docx-editor-core\/dist\/chunk-TNQDZQ6K\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      const from = 'function rt(e,t,n){let o=A(e,t??void 0,n??void 0);';
      if (!s.includes(from)) throw new Error("도형 읽기 패치 자리를 못 찾음");
      const tg = 'let C={type:"shape",shapeType:"rect",size:p.size,';
      if (!s.includes(tg)) throw new Error("글상자 모양 넘기기 패치 자리를 못 찾음");
      s = s.replace(tg, 'let C={type:"shape",shapeType:"rect",fxGeom:p.fxGeom,size:p.size,');
      return { contents: s.replace(from, 'function rt(e,t,n){let fx=globalThis.__fxParseShape&&globalThis.__fxParseShape(e);if(fx)return fx;let o=A(e,t??void 0,n??void 0);'), loader: "js" };
    });
    // 큰 문서 속도: 문서 기록(undo) 훅이 글자 하나 칠 때마다 문서 전체를 JSON.stringify 두 번으로 비교했다(200쪽에서 한 글자 0.6초) → 참조 비교만
    b.onLoad({ filter: /docx-editor-react\/dist\/chunk-BWGNQQOL\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      const f = "m?.package?.document!==t?.package?.document&&JSON.stringify(m?.package?.document)!==JSON.stringify(t?.package?.document)";
      if (!s.includes(f)) throw new Error("문서 비교 패치 자리를 못 찾음");
      return { contents: s.replace(f, "m?.package?.document!==t?.package?.document"), loader: "js" };
    });
    // 배치 단추 툴팁의 영어 접두어 · 표 우클릭 메뉴의 영어 글자(라이브러리에 박혀 있어 번역 파일로 안 바뀐다)
    b.onLoad({ filter: /docx-editor-react\/dist\/chunk-Z3X4KBNE\.mjs$/ }, async (a) => {
      let s = fxApply(fs.readFileSync(a.path, "utf8"), a.path);
      // 스타일 목록: 문서 스타일 이름(heading 1, Normal…)을 한국어 Word 이름(제목 1, 표준…)으로 보여 준다(저장되는 이름은 그대로)
      const sn = "a=f=>f.nameKey?i(f.nameKey):f.name";
      if (!s.includes(sn)) throw new Error("스타일 이름 패치 자리를 못 찾음");
      s = s.replace(sn, "a=f=>globalThis.__fxStyleName?globalThis.__fxStyleName(f.name,f.nameKey?i(f.nameKey):f.name):f.nameKey?i(f.nameKey):f.name");
      if (!s.includes("`Wrap: ${i.label}`")) throw new Error("배치 툴팁 패치 자리를 못 찾음");
      s = s.replace("`Wrap: ${i.label}`", "`배치: ${i.label}`");
      const f = '{cut:"Cut",copy:"Copy",paste:"Paste",pasteAsPlainText:"Paste as Plain Text",selectAll:"Select All",delete:"Delete",';
      if (!s.includes(f)) throw new Error("표 메뉴 글자 패치 자리를 못 찾음");
      for (const [en, ko] of KO_LABELS) s = s.split(`:"${en}"`).join(`:"${ko}"`);
      return { contents: s, loader: "js" };
    });
    b.onLoad({ filter: /(docx-editor-react\/dist\/index|docx-editor-core\/dist\/prosemirror\/imageCommit)\.mjs$/ }, async (a) => {
      let s = fs.readFileSync(a.path, "utf8"), n = 0;
      if (a.path.includes("docx-editor-react/dist/index")) {
        for (const [en, ko] of KO_LABELS) s = s.split(`label:"${en}"`).join(`label:"${ko}"`);
        // 큰 문서 속도: 글자 하나마다 ProseMirror 문서 전체를 docx 모델로 되돌리던 것(getDocument) → 타자가 멈춘 뒤 한 번(250ms). 저장·쪽 설정 전에는 바로 비운다(__fxFlushDoc)
        // 쪽 배치는 다음 화면 그리기(rAF) 때 한 번: 그 사이 친 글자는 한 번에 배치된다. 배치 시간 재기(__fxLayMs)·배치 대기 표시(__fxLayP)
        // 화면 굴림 되돌리기: 쪽 배치 전에 찍어 둔 굴림 자리로 배치 뒤 되돌리는데, 그 사이 사용자가 굴렸으면(타자 직후 바로 굴림) 화면이 커서 쪽으로 튀어 돌아갔다
        // → 찍어 둔 뒤 굴림 자리가 바뀌었고(쪽이 줄어 잘린 것 말고) 그것이 사용자 굴림이면 되돌리지 않는다(__fxUserScrolled, docx-entry)
        for (const [f, t] of [
          ["return {renderKind:e,ratio:r,scrollTopSnapshot:n,domAnchorPmStart:o.domAnchorPmStart,", "return {renderKind:e,ratio:r,scrollTopSnapshot:n,fxPre:e===\"incremental\"?n:o.fxPre,domAnchorPmStart:o.domAnchorPmStart,"],
          ["return {scrollRestoreRatioPre:n,domAnchorPmStart:d,", "return {scrollRestoreRatioPre:n,fxPre:t.scrollTop,domAnchorPmStart:d,"],
          ["function wr(e,t,o){let{renderKind:r", "function wr(e,t,o){if(e&&globalThis.__fxUserScrolled&&globalThis.__fxUserScrolled(e,o))return;try{return fxWr(e,t,o)}finally{e&&(e.fxPre=o.scrollTop)}}function fxWr(e,t,o){let{renderKind:r"],
          ["function cs(e,t,o,r){if(", "function cs(e,t,o,r){if(e&&t&&globalThis.__fxUserScrolled&&globalThis.__fxUserScrolled(e,t))return;try{return fxCs(e,t,o,r)}finally{e&&t&&(e.fxPre=t.scrollTop)}}function fxCs(e,t,o,r){if("],
        ]) { if (s.split(f).length !== 2) throw new Error("굴림 되돌리기 패치 자리를 못 찾음: " + f); s = s.replace(f, t); }
        const l0 = "createLayoutScheduler(K=>A.current(K))";
        if (!s.includes(l0)) throw new Error("배치 예약 패치 자리를 못 찾음");
        s = s.replace(l0, "createLayoutScheduler(K=>{let t0=performance.now();A.current(K);globalThis.__fxLayP=0;globalThis.__fxLayEnd=performance.now();globalThis.__fxLayMs=globalThis.__fxLayEnd-t0;},cb=>{globalThis.__fxLayP=1;return {r:requestAnimationFrame(cb)}},h=>{h&&cancelAnimationFrame(h.r)})");
        if (process.env.FX_PROF) {
          for (const [f, t] of [["let fe=renderPages(Re.pages", "let fxr0=performance.now(),fe=renderPages(Re.pages"], ["resolvedCommentIds:b}),Xe=f.current;", "resolvedCommentIds:b}),fxr1=(globalThis.__fxT&&(globalThis.__fxT.render=performance.now()-fxr0)),Xe=f.current;"],
            ["try{let{blocks:ue,measures:me,layout:Re,", "try{var fxa=performance.now(),fxb=0;let{blocks:ue,measures:me,layout:Re,"],
            ["getHfPmDoc:Y=>U.current?.(Y)??null});if(k(ue),I(me),v(Re),i.current&&L.current){", "getHfPmDoc:Y=>U.current?.(Y)??null});fxb=performance.now();if(k(ue),I(me),v(Re),i.current&&L.current){"],
            ["Z(!1);let ee=performance.now()-de;", "Z(!1);globalThis.__fxT&&(globalThis.__fxT.cl=fxb-fxa,globalThis.__fxT.after=performance.now()-fxb,globalThis.__fxT.t0=de);let ee=performance.now()-de;"]]) {
            if (!s.includes(f)) throw new Error("시간 재기 자리 " + f); s = s.replace(f, t);
          }
        }
        const ms0 = "function is(e,t,o){return measureBlocksWithFloats(e,t,rs,o)}";
        if (!s.includes(ms0)) throw new Error("재기 캐시 패치 자리를 못 찾음");
        s = s.replace(ms0, "function is(e,t,o){return measureBlocksWithFloats(e,t,globalThis.__fxMeasWrap?globalThis.__fxMeasWrap(rs):rs,o)}");
        // 큰 문서 속도: 지워진 댓글 정리가 문서 전체 글자 표시를 훑던 것 → 맨 위 노드마다 기억한 댓글 id
        const cm0 = "P.descendants(H=>{for(let O of H.marks)if(O.type===E){let B=O.attrs.commentId;B!==PENDING_COMMENT_ID&&I.add(B);}});";
        if (!s.includes(cm0)) throw new Error("댓글 정리 패치 자리를 못 찾음");
        s = s.replace(cm0, "if(globalThis.__fxCmtIds){for(let B of globalThis.__fxCmtIds(P,E))B!==PENDING_COMMENT_ID&&I.add(B);}else " + cm0);
        const an0 = "return p.descendants((f,h)=>{let x=f.attrs;";
        if (!s.includes(an0)) throw new Error("댓글 위치 패치 자리를 못 찾음");
        s = s.replace(an0, "return p.descendants((f,h,fxp)=>{if(fxp===p&&globalThis.__fxNoAnch&&globalThis.__fxNoAnch(f,u,c,a))return false;let x=f.attrs;");
        const d0 = "if(tt(),$.docChanged){De.incrementStateSeq(),ee(Ce);let he=A.current?.getDocument();he&&oe.current?.(he);}";
        if (!s.includes(d0)) throw new Error("문서 변환 지연 패치 자리를 못 찾음");
        s = s.replace(d0, "if(tt(),$.docChanged){De.incrementStateSeq(),ee(Ce);globalThis.__fxDebDoc(()=>{let he=A.current?.getDocument();he&&oe.current?.(he);});}");
        // 각주·미주를 새로 넣거나 고치면 선택 저장(document.xml 만 고침)으로는 footnotes.xml 이 안 바뀐다 → 그때는 전체 저장
        // 머리말·꼬리말: 저장은 처음 읽은 문서(에이전트)의 머리말·꼬리말을 써서 편집한 내용이 빠졌다 → 편집기 상태 문서의 것으로 바꾸고, 바뀌었으면 전체 저장
        const hd0 = "return {headerContent:a,footerContent:m,firstPageHeaderContent:g,firstPageFooterContent:b,handleHeaderFooterDoubleClick:i,";
        if (!s.includes(hd0)) throw new Error("머리말 만들기 패치 자리를 못 찾음");
        s = s.replace(hd0, "return globalThis.__fxHfOpen=i," + hd0.slice(7));
        const hc0 = "E&&(E.content=proseDocToBlocks(S.doc));";
        if (!s.includes(hc0)) throw new Error("머리말 변경 알림 패치 자리를 못 찾음");
        s = s.replace(hc0, "E&&(E.content=proseDocToBlocks(S.doc),globalThis.__fxHfChanged&&globalThis.__fxHfChanged());");
        const hs0 = "P?.package?.document&&(v.package.document.content=P.package.document.content),";
        if (!s.includes(hs0)) throw new Error("머리말 저장 패치 자리를 못 찾음");
        s = s.replace(hs0, hs0 + "globalThis.__fxSyncPkg&&globalThis.__fxSyncPkg(v),");
        const fs0 = "let k=S?.selective!==!1,";
        if (!s.includes(fs0)) throw new Error("전체 저장 패치 자리를 못 찾음");
        s = s.replace(fs0, "let k=S?.selective!==!1&&!globalThis.__fxFullSave,");
        // 쪽 설정: 라이브러리 대화 상자(용지·여백뿐, inch) 대신 우리 대화 상자(cm·제본·머리말 거리·단)를 연다
        const f1 = "function Hi({document:e,readOnly:t,handleDocumentChange:o,getActiveEditorView:r}){let[n,d]=useState(false),p=useCallback(()=>d(true),[])";
        if (!s.includes(f1)) throw new Error("쪽 설정 패치 자리를 못 찾음");
        s = s.replace(f1, f1.replace("p=useCallback(()=>d(true),[])", "p=useCallback(()=>globalThis.__fxOpenPageSetup?globalThis.__fxOpenPageSetup():d(true),[])"));
        const f2 = "return {showPageSetup:n,setShowPageSetup:d,handleOpenPageSetup:p,";
        if (!s.includes(f2)) throw new Error("쪽 설정 노출 패치 자리를 못 찾음");
        s = s.replace(f2, "return (globalThis.__fxHfSnap==null&&e?.package&&globalThis.__fxHfSnapOf&&(globalThis.__fxHfSnap=globalThis.__fxHfSnapOf(e.package))),globalThis.__fxPS={doc:e,apply:g,readOnly:t},{showPageSetup:n,setShowPageSetup:d,handleOpenPageSetup:p,");
      }
      s = s.replace(/([\w$]+)\.type\.name!=="image"/g, (m, x) => (n++, `!${x}.type.__fxImg`));
      s = s.replace(/([\w$.]+\??)\.type\.name==="image"/g, (m, x) => (n++, `${x}.type.__fxImg`));
      if (n < 1) throw new Error("docx 그림 조건 패치 수가 이상함 " + n);
      console.log("그림 조건 패치", n);
      return { contents: s, loader: "js" };
    });
  },
};
const R = await esbuild.build({
  entryPoints: ["docx-entry.jsx"], bundle: true, format: "iife", minify: !process.env.FX_NOMIN, target: "chrome110",
  define: { "process.env.NODE_ENV": '"production"' }, outfile: "../ext/media/lib/docx-editor.js", plugins: [patch], logLevel: "warning", metafile: true,
});
console.log("묶음 끝", fs.statSync("../ext/media/lib/docx-editor.js").size);
// 맞춤법 일꾼(웹 워커) — 따로 묶는다. 쓸 때 본체가 글자로 읽어 Blob 워커로 띄운다(웹뷰는 다른 출처 워커를 못 띄움)
await esbuild.build({ entryPoints: ["spell-worker.mjs"], bundle: true, format: "iife", minify: true, target: "chrome110", outfile: "../ext/media/lib/spell/spell-worker.js", logLevel: "warning" });
console.log("맞춤법 일꾼", fs.statSync("../ext/media/lib/spell/spell-worker.js").size);
fs.writeFileSync("docx-meta.json", JSON.stringify(R.metafile));
