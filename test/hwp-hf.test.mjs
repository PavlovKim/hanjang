// 머리말·꼬리말(여러 줄·서식·양쪽/홀수/짝수) · 쪽 번호 모양 · 현재 쪽 감추기 · 미주 · 칸 안 각주 (node test/hwp-hf.test.mjs)
import { open, ok, finish, D, DJ, clickAt, bodyPara, reopen, menu, dlgFill, dlgOk } from "./hwp-help.mjs";

const pageText = (t, i) => D(t, "return doc.renderPageSvg(arg).replace(/<[^>]+>/g,'').replace(/\\s+/g,'')", i);  // 글자마다 <text> 라 빈칸은 모두 뺀다
const chord = async (t, k) => { await t.page.keyboard.press("Control+n"); await t.page.keyboard.press(k); await t.page.waitForSelector(".hwpdlg"); };

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} 머리말·꼬리말`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  await clickAt(t, P, await D(t, "return doc.getParagraphLength(0,arg)", P));
  // 쪽 나누기 두 번 → 3쪽 이상
  await t.page.keyboard.press("Control+Enter"); await t.page.keyboard.type("둘째 쪽");
  await t.page.keyboard.press("Control+Enter"); await t.page.keyboard.type("셋째 쪽");
  const pc = await D(t, "return doc.pageCount()");
  ok(pc >= 3, `쪽 나누기 → ${pc}쪽`);
  // 머리말: 양 쪽, 두 줄, {쪽}/{전체}, 오른쪽 · 12pt · 굵게
  await chord(t, "h");
  await dlgFill(t, { which: "h", at: "0", text: "머리 첫 줄\n쪽 {쪽} / {전체}", align: "right", size: 12, bold: true });
  await dlgOk(t); await t.page.waitForTimeout(150);
  const hf = await DJ(t, "return doc.getHeaderFooter(0,true,0)");
  ok(hf.exists && hf.text === "머리 첫 줄\n쪽 \u0015 / \u0016", `머리말 두 줄 + 쪽 번호·전체 쪽 필드 (${JSON.stringify(hf.text)})`);
  const t0 = await pageText(t, 0), t1 = await pageText(t, 1);
  ok(t0.includes("머리첫줄") && t0.includes(`쪽1/${pc}`), "1쪽 머리말에 「쪽 1 / N」 " + t0.slice(0, 120));
  ok(t1.includes(`쪽2/${pc}`), "2쪽 머리말에 「쪽 2 / N」");
  const fmt = await D(t, "const s=doc.renderPageSvg(0);const i=s.indexOf('머');return s.slice(Math.max(0,s.lastIndexOf('<text',i)),i)");
  ok(/font-weight="bold"/.test(fmt) && /font-size="16/.test(fmt), "머리말 굵게 · 12pt(16px)");
  // 꼬리말: 홀수 쪽 / 짝수 쪽 따로
  await menu(t, "쪽", "머리말/꼬리말…");
  await dlgFill(t, { which: "f" }); await t.page.waitForTimeout(50);
  await dlgFill(t, { at: "2", text: "홀수 꼬리" }); await dlgOk(t);
  await menu(t, "쪽", "머리말/꼬리말…");
  await dlgFill(t, { which: "f" }); await dlgFill(t, { at: "1", text: "짝수 꼬리" }); await dlgOk(t);
  const f0 = await pageText(t, 0), f1 = await pageText(t, 1), f2 = await pageText(t, 2);
  ok(f0.includes("홀수꼬리") && !f0.includes("짝수꼬리"), "1쪽(홀수) → 홀수 꼬리말");
  ok(f1.includes("짝수꼬리") && !f1.includes("홀수꼬리"), "2쪽(짝수) → 짝수 꼬리말");
  ok(f2.includes("홀수꼬리"), "3쪽(홀수) → 홀수 꼬리말");
  // 쪽 번호: 아래 가운데 · 로마 숫자 · 줄표
  await t.page.keyboard.press("Control+n"); await t.page.keyboard.press("p"); await t.page.waitForSelector(".hwpdlg");
  await dlgFill(t, { where: "5", fmt: "2", dash: true }); await dlgOk(t);
  const pn = await DJ(t, "return doc.getPageNumberPosition(0)");
  ok(pn && pn.format === 2, `쪽 번호 모양 I·II·III (${JSON.stringify(pn)})`);
  ok((await pageText(t, 1)).includes("-II-"), "2쪽에 「- II -」");
  // 현재 쪽만 감추기: 2쪽에서 머리말 감춤
  const p2 = await D(t, "for(let i=0;i<doc.getParagraphCount(0);i++)if(doc.getTextRange(0,i,0,doc.getParagraphLength(0,i)).includes('둘째 쪽'))return i;return -1");
  await D(t, "T.pos={sec:0,para:arg,off:1}", p2);
  await menu(t, "쪽", "현재 쪽만 감추기…");
  await dlgFill(t, { hh: true }); await dlgOk(t);
  const h1 = await pageText(t, 1), h0 = await pageText(t, 0);
  ok(!h1.includes("머리첫줄") && h0.includes("머리첫줄"), "2쪽만 머리말 감춤");
  // 미주 (Ctrl+N,E)
  await D(t, "T.pos={sec:0,para:arg,off:2}", p2);
  await chord(t, "e"); await dlgFill(t, { text: "미주 글입니다" }); await dlgOk(t);
  let all = ""; for (let i = 0; i < await D(t, "return doc.pageCount()"); i++) all += await pageText(t, i);
  ok(all.includes("미주글입니다"), "미주 넣기 → 문서 끝에 미주 글");
  ok(/[0-9ivx]+\)미주글입니다/.test(all) && !/미주글입니다[0-9ivx]+\)/.test(all), "미주 글은 번호·빈칸 뒤에 (「1) 글」)");
  // 칸 안 각주 (Ctrl+N,N) — 번호와 각주 글
  const tbl = await D(t, "return JSON.parse(doc.getObjects()).find(o=>o.kind==='table')");
  if (tbl) {
    const cp = JSON.stringify([{ controlIndex: tbl.controlIndex, cellIndex: 0, cellParaIndex: 0 }]);
    await D(t, "T.pos={sec:0,ppi:arg[0],path:[{controlIndex:arg[1],cellIndex:0,cellParaIndex:0}],off:0}", [tbl.para, tbl.controlIndex]);
    const allT = async () => { let a = ""; for (let i = 0; i < await D(t, "return doc.pageCount()"); i++) a += await pageText(t, i); return a; };
    // 각주 번호 「n)」 수(표본에 이미 각주가 있으면 새 각주 번호가 1 이 아닐 수 있어 번호 전체를 센다)
    const marks = (s) => (s.match(/[0-9]+\)/g) || []).length;
    const fn0 = marks(await allT());
    await t.page.keyboard.press("Control+n"); await t.page.keyboard.press("n"); await t.page.waitForSelector(".hwpdlg");
    await dlgFill(t, { text: "칸각주글" }); await dlgOk(t); await t.page.waitForTimeout(150);
    const st = await t.page.textContent("#status"), a1 = await allT(), fn1 = marks(a1);
    ok(/각주를 넣었습니다/.test(st) && fn1 >= fn0 + 2, `칸 안 각주 번호 넣음 (문서의 「n)」 ${fn0}→${fn1}, 본문 번호+각주 글 번호) ${st}`);
    ok(a1.includes("칸각주글"), "칸 안 각주 글이 쪽 아래에 그려짐");
    ok(/[0-9]+\)칸각주글/.test(a1), "칸 안 각주 글은 번호·빈칸 뒤에 (「n) 글」)");
    const ft = await D(t, "const o=[];for(let c=0;c<12;c++){try{const r=JSON.parse(doc.getFootnoteTextByPath(0,arg[0],arg[1],c));if(r.ok)return r;o.push(r)}catch(e){o.push(String(e))}}return {ok:false,o}", [tbl.para, cp]);
    ok(ft.ok && ft.paragraphs[0] === "  칸각주글", "칸 안 각주 글 읽기(번호·빈칸 뒤에 글) (getFootnoteTextByPath) " + JSON.stringify(ft).slice(0, 200));
  }
  // 본문 각주 (Ctrl+N,N) — 글이 번호 뒤에
  await D(t, "T.pos={sec:0,para:arg,off:1}", p2);
  await t.page.keyboard.press("Control+n"); await t.page.keyboard.press("n"); await t.page.waitForSelector(".hwpdlg");
  await dlgFill(t, { text: "본문각주글" }); await dlgOk(t); await t.page.waitForTimeout(150);
  all = ""; for (let i = 0; i < await D(t, "return doc.pageCount()"); i++) all += await pageText(t, i);
  ok(/[0-9]+\)본문각주글/.test(all) && !/본문각주글[0-9]+\)/.test(all), "본문 각주 글은 번호·빈칸 뒤에 (「1) 글」)");
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
  await t.shot(`out/hwp-hf-${ext}.png`);
  await reopen(t, ext, async (u) => {
    // (다시 연 뒤 getHeaderFooter 글에서 쪽 번호 필드는 빈칸으로 보이므로 그려진 글로 본다)
    const pcu = await D(u, "return doc.pageCount()");
    ok((await pageText(u, 0)).includes(`머리첫줄쪽1/${pcu}`), "다시 열기: 머리말·쪽 번호 필드 남음");
    ok((await pageText(u, 1)).includes("짝수꼬리") && (await pageText(u, 0)).includes("홀수꼬리"), "다시 열기: 홀수/짝수 꼬리말 남음");
    const n = JSON.parse(await D(u, "return doc.getPageNumberPosition(0)"));
    ok(n && n.format === 2, "다시 열기: 쪽 번호 모양 남음");
    ok(!(await pageText(u, 1)).includes("머리첫줄"), "다시 열기: 2쪽 감추기 남음");
    let au = ""; for (let i = 0; i < await D(u, "return doc.pageCount()"); i++) au += await pageText(u, i);
    ok(au.includes("칸각주글"), "다시 열기: 칸 안 각주 글 남음");
  });
  await t.close();
}
finish();
