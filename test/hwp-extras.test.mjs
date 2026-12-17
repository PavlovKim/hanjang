// 자주 쓰는 기능: 글자 겹치기 · 덧말 · 하이퍼링크 · 책갈피 · 메모 · 차례 · 글자 수 · 문단 테두리/배경 · 탭 · 서식 찾아 바꾸기 · 여러 쪽 보기 · 눈금자 끌기
//                 + 도구 줄 고정: 3000px 굴린 뒤에도 #top 은 맨 위, 눈금자는 #top 바로 아래 (node test/hwp-extras.test.mjs)
import { open, ok, finish, D, DJ, clickAt, bodyPara, reopen, menu, dlgFill, dlgOk } from "./hwp-help.mjs";

const txt = (t, p) => D(t, "return doc.getTextRange(0,arg,0,doc.getParagraphLength(0,arg))", p);
const sel = (t, p, a, b) => D(t, "T.pos={sec:0,para:arg[0],off:arg[2]}; T.anchor={sec:0,para:arg[0],off:arg[1]}", [p, a, b]);
const chord = async (t, a, b) => { await t.page.keyboard.press("Control+" + a); await t.page.keyboard.press(b); await t.page.waitForTimeout(60); };

for (const ext of ["hwpx", "hwp"]) {
  console.log(`\n== t.${ext} 부가 기능`);
  const t = await open("t." + ext); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  await clickAt(t, P, await D(t, "return doc.getParagraphLength(0,arg)", P));
  await t.page.keyboard.press("Enter"); await t.page.keyboard.type("가나다 사과 바나나 사과");
  const Q = P + 1;
  ok((await txt(t, Q)) === "가나다 사과 바나나 사과", "새 문단 입력");
  // 하이퍼링크(「가나다」)
  const base = (await txt(t, Q)).indexOf("가나다");
  await sel(t, Q, base, base + 3);
  await chord(t, "k", "h"); await dlgFill(t, { uri: "https://example.com/" }); await dlgOk(t);
  const hl = await DJ(t, "return doc.getHyperlinkContext(JSON.stringify({section:0,para:arg[0],cellPath:[],charOffset:arg[1]}))", [Q, base + 1]).catch(() => null);
  ok(hl && JSON.stringify(hl).includes("example.com"), "하이퍼링크 걸림");
  // 책갈피
  await D(t, "T.pos={sec:0,para:arg,off:2}", Q);
  await chord(t, "k", "b"); await dlgFill(t, { name: "여기" }); await dlgOk(t, "넣기");
  const bms = await DJ(t, "return doc.getBookmarks()");
  ok(bms.some((b) => b.name === "여기"), "책갈피 「여기」");
  // 메모 (「바나나」)
  const bn = (await txt(t, Q)).indexOf("바나나");
  await sel(t, Q, bn, bn + 3);
  await chord(t, "n", "o"); await dlgFill(t, { text: "확인 필요", author: "검토" }); await dlgOk(t);
  const memos = await DJ(t, "return doc.getMemoList()");
  ok(memos.some((m) => m.text === "확인 필요"), `메모 넣음 (${memos.length})`);
  await chord(t, "k", "m");
  ok(/메모/.test(await t.page.$eval(".hwpdlg .hwpdlgt", (e) => e.textContent)), "Ctrl+K,M → 메모 목록"); await t.page.keyboard.press("Escape");
  await D(t, "document.querySelector('.hwpdlgbg')&&document.querySelector('.hwpdlgbg').remove()");
  // 글자 겹치기 · 덧말 (문단 길이에는 개체가 안 잡히므로 그려진 글로 본다. 겹친 뒤에도 메모를 단다)
  const drawn = () => D(t, "let s='';for(let i=0;i<doc.pageCount();i++)s+=doc.renderPageSvg(i).replace(/<[^>]+>/g,'');return s.replace(/\\s+/g,'')");
  const d0 = await drawn();
  await D(t, "T.pos={sec:0,para:arg,off:0}", Q);
  await chord(t, "n", "k"); await dlgFill(t, { text: "37", shape: "1" }); await dlgOk(t);
  ok(/글자 겹치기를 넣었습니다/.test(await t.page.textContent("#status")) && (await drawn()).split("37").length > d0.split("37").length, "글자 겹치기 「37」 넣고 그려짐");
  await chord(t, "n", "r"); await dlgFill(t, { main: "漢字", ruby: "한자" }); await dlgOk(t);
  const d2 = await drawn();
  ok(d2.includes("漢字") && d2.includes("한자"), "덧말 「漢字(한자)」 그려짐");
  await D(t, "document.querySelector('.hwpdlgbg')&&document.querySelector('.hwpdlgbg').remove()");
  // 겹치기·덧말이 든 문단에도 메모(엔진 고침: 예전엔 「원시 위치 확인 불가」)
  const qlen = await D(t, "return doc.getParagraphLength(0,arg)", Q);
  await sel(t, Q, qlen - 2, qlen);
  await chord(t, "n", "o"); await dlgFill(t, { text: "겹침 문단 메모", author: "검토" }); await dlgOk(t);
  ok((await DJ(t, "return doc.getMemoList()")).some((m) => m.text === "겹침 문단 메모"), "겹치기·덧말 든 문단에 메모 넣음: " + await t.page.textContent("#status"));
  await D(t, "document.querySelector('.hwpdlgbg')&&document.querySelector('.hwpdlgbg').remove()");
  // 글자 수
  const info = await D(t, "const r=T.docInfo(); document.querySelector('.hwpdlgbg').remove(); return r");
  ok(info.chars > 10 && info.noSpace < info.chars && info.pages >= 1, `글자 수 (빈칸 포함 ${info.chars}, 뺌 ${info.noSpace}, 낱말 ${info.words})`);
  // 서식 찾아 바꾸기: 사과 → 배(굵게·빨강)
  await clickAt(t, Q, 1);
  await t.page.keyboard.press("Control+F2"); await t.page.waitForSelector(".hwpdlg");
  await dlgFill(t, { q: "사과", r: "배", b: true, useColor: true, color: "#c00000" }); await dlgOk(t);
  const qt = await txt(t, Q);
  ok(!qt.includes("사과") && (qt.match(/배/g) || []).length >= 2, "사과 두 곳 → 배");
  const cp = await DJ(t, "return doc.getCharPropertiesAt(0,arg[0],arg[1])", [Q, (await txt(t, Q)).lastIndexOf("배")]);
  ok(cp.bold && /c00000/i.test(cp.textColor), "바꾼 글자에 굵게·빨강");
  // 문단 테두리/배경 · 탭
  await D(t, "T.pos={sec:0,para:arg,off:1}", Q);
  await menu(t, "서식", "문단 테두리/배경…");
  await dlgFill(t, { bt: "1", fill: true, fc: "#fff2cc" }); await dlgOk(t);
  const pp = await DJ(t, "return doc.getParaPropertiesAt(0,arg)", Q);
  ok(pp.borderLeft && pp.borderLeft.type === 1 && pp.fillType === "solid", "문단 테두리·배경");
  await menu(t, "서식", "탭 설정…");
  await dlgFill(t, { list: "40, 80", type: "1", fill: "3" }); await dlgOk(t);
  const tabs = (await DJ(t, "return doc.getParaPropertiesAt(0,arg)", Q)).tabStops || [];
  ok(tabs.length === 2 && tabs[0].type === 1, `탭 두 개(오른쪽·점선) (${tabs.length})`);
  // 차례: 개요 1 문단을 만들고 차례 넣기
  await D(t, "T.pos={sec:0,para:arg,off:0}", Q);
  await t.page.keyboard.press("Control+3");
  await D(t, "T.pos={sec:0,para:arg,off:0}", P);
  await menu(t, "입력", "차례 만들기");
  const toc = await D(t, "const o=[];for(let i=0;i<doc.getParagraphCount(0);i++)o.push(doc.getTextRange(0,i,0,doc.getParagraphLength(0,i)));return o.join('\\n')");
  ok(/^차례$/m.test(toc) && /가나다[^\n]*\t\d+/.test(toc), "차례 넣음(개요 문단 제목 · 탭 · 쪽 번호)");
  // 여러 쪽 보기
  await D(t, "T.setZoom('multi2')");
  ok(await t.page.$eval("#view", (v) => v.classList.contains("hwpmulti")), "여러 쪽 보기(두 쪽)");
  await D(t, "T.setZoom('width')");
  // 눈금자: 왼쪽 여백 끌기 → 문단 왼쪽 여백
  await clickAt(t, Q, 1);
  const ml0 = (await DJ(t, "return doc.getParaPropertiesAt(0,arg)", Q)).marginLeftRaw || 0;
  const h = await t.page.$eval(".hwprk-l", (e) => { const r = e.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
  await t.page.mouse.move(h.x, h.y); await t.page.mouse.down(); await t.page.mouse.move(h.x + 40, h.y, { steps: 4 }); await t.page.mouse.up();
  const ml1 = (await DJ(t, "return doc.getParaPropertiesAt(0,arg)", Q)).marginLeftRaw || 0;
  ok(ml1 > ml0, `눈금자 끌기 → 왼쪽 여백 늘어남 (${ml0}→${ml1})`);
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 200));
  await t.shot(`out/hwp-extras-${ext}.png`);
  await reopen(t, ext, async (u) => {
    ok(JSON.parse(await D(u, "return doc.getBookmarks()")).some((b) => b.name === "여기"), "다시 열기: 책갈피 남음");
    ok(JSON.parse(await D(u, "return doc.getMemoList()")).some((m) => m.text === "확인 필요"), "다시 열기: 메모 남음");
    ok(JSON.parse(await D(u, "return doc.getMemoList()")).some((m) => m.text === "겹침 문단 메모"), "다시 열기: 겹침 문단 메모 남음");
  });
  await t.close();
}

// 도구 줄 고정(총괄 요청): 긴 문서에서 3000px 굴린 뒤
{
  console.log("\n== zz-ax.hwp 도구 줄 고정");
  const t = await open("zz-ax.hwp"); await t.page.waitForTimeout(500);
  await clickAt(t, await bodyPara(t), 0);
  await t.page.evaluate(() => window.scrollTo(0, 3000)); await t.page.waitForTimeout(200);
  const g = await t.page.evaluate(() => { const top = document.querySelector("#top").getBoundingClientRect(), r = document.querySelector(".hwpruler").getBoundingClientRect(); return { y: scrollY, top: top.top, bottom: top.bottom, rt: r.top, hidden: document.querySelector(".hwpruler").hidden }; });
  ok(g.y >= 2900, `3000px 굴림 (${g.y})`);
  ok(Math.abs(g.top) < 1, `#top 의 top=0 (${g.top})`);
  ok(!g.hidden && Math.abs(g.rt - g.bottom) < 2, `눈금자가 #top 바로 아래 (눈금자 ${g.rt}, #top 아래 ${g.bottom})`);
  ok(t.errors.length === 0, "오류 없음");
  await t.close();
}
finish();
