// 새 차트를 진짜 차트 개체로 (node test/hwp-chart-new.test.mjs)
// hwpx: 넣기 → <hp:switch>(hp:chart + Chart/chartN.xml, 대체 OLE) → 다시 열어도 차트 · 두 번 눌러 종류·제목 바꾸기 · 되돌리기
// hwp: 자리 표시 그림을 엔진에서 한컴 차트 OLE(OOXMLChartContents CFB)로 바꿈 → 다시 열어도 차트 · 종류·제목 고치기
import { open, ok, finish, D, DJ, clickAt, bodyPara, reopen, fs, path, HERE } from "./hwp-help.mjs";
import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const JSZip = require("../build/node_modules/jszip");


// 저장한 hwp 의 BinData OLE 들을 풀어 안쪽 스트림 이름·루트 CLSID·OlePres000 머리를 돌려준다(페이지 안 SheetJS CFB)
const oleStreams = (t, bytes) => t.page.evaluate(async (arr) => {
  if (!window.XLSX) await window.Fx.script("xlsx.full.min.js");
  const u8 = new Uint8Array(arr), cfb = XLSX.CFB.read(u8, { type: "array" });
  const comp = XLSX.CFB.find(cfb, "/FileHeader").content[36] & 1, out = [];
  for (let i = 0; i < cfb.FullPaths.length; i++) {
    if (!/BinData\/.+\.OLE$/i.test(cfb.FullPaths[i])) continue;
    let d = Uint8Array.from(cfb.FileIndex[i].content);
    if (comp) d = new Uint8Array(await new Response(new Blob([d]).stream().pipeThrough(new DecompressionStream("deflate-raw"))).arrayBuffer());
    const o = d[0] === 0xd0 ? 0 : 4, c = XLSX.CFB.read(d.subarray(o), { type: "array" });
    const names = c.FileIndex.filter((e) => e.type === 2).map((e) => e.name);
    const pres = c.FileIndex.find((e) => /OlePres000$/.test(e.name)), pc = pres && Uint8Array.from(pres.content);
    const dv = pc && new DataView(pc.buffer);
    out.push({ path: cfb.FullPaths[i], names, clsid: c.FileIndex[0].clsid || "", pres: pc ? { len: pc.length, fmt: dv.getUint32(4, true), w: dv.getUint32(28, true), h: dv.getUint32(32, true), size: dv.getUint32(36, true), wmf: dv.getUint16(40, true) === 1 && dv.getUint16(42, true) === 9, stretchDib: [...pc.subarray(40)].some((_, k, a) => a[k] === 0x43 && a[k + 1] === 0x0f) } : null });
  }
  return out;
}, Array.from(bytes));
async function insertVia(t) {
  await t.page.locator(".fx-btn", { hasText: /^차트$/ }).click(); await t.page.waitForSelector(".fx-dlg");
  await t.page.click('.fx-dlg button:text("확인")'); await t.page.waitForTimeout(1500);
}
{
  console.log("\n== t.hwpx 새 차트");
  const t = await open("t.hwpx"); await t.page.waitForTimeout(300);
  const P = await bodyPara(t);
  await clickAt(t, P, 2);
  const n0 = (await DJ(t, "return doc.listCharts()")).length;
  await insertVia(t);
  const list = await DJ(t, "return doc.listCharts()");
  ok(list.length === n0 + 1, `차트 개체가 하나 생김 (${n0}→${list.length})`);
  const data = await DJ(t, "return doc.getChartDataByIndex(arg)", list.at(-1).index);
  ok(data.ok && data.series.length >= 1 && data.labels.length >= 2, `차트 데이터 읽힘 (계열 ${data.series && data.series.length})`);
  ok((await D(t, "let n=0;for(let i=0;i<doc.pageCount();i++)n+=(doc.renderPageSvg(i).match(/hwp-chart/g)||[]).length;return n")) > 0, "차트가 쪽에 그려짐");
  ok((await D(t, "let n=0;for(let p=0;p<doc.pageCount();p++)n+=JSON.parse(doc.getPageControlLayout(p)).controls.filter(x=>x.type==='image').length;return n")) === 1, "자리 표시 그림은 남지 않음(원래 그림 1개)");
  // 저장 파일 구조
  const bytes = await t.save("out/chart-new.hwpx");
  const zip = await JSZip.loadAsync(bytes);
  const sec = await zip.file("Contents/section0.xml").async("string"), hpf = await zip.file("Contents/content.hpf").async("string");
  const m = sec.match(/<hp:switch><hp:case hp:required-namespace="http:\/\/www\.hancom\.co\.kr\/hwpml\/2016\/ooxmlchart"><hp:chart\b[^>]*chartIDRef="([^"]+)"[\s\S]*?<hp:default><hp:ole\b[^>]*binaryItemIDRef="([^"]+)"/);
  ok(!!m, "section0.xml 에 hp:switch(case=hp:chart, default=hp:ole)");
  ok(m && !!zip.file(m[1]), `차트 부품 ${m && m[1]} 있음`);
  const oleHref = m && (hpf.match(new RegExp(`<opf:item id="${m[2]}" href="([^"]+)"`)) || [])[1];
  ok(!!oleHref && !!zip.file(oleHref), `대체 OLE 가 content.hpf 에 등록되고 파일 있음 (${oleHref})`);
  if (oleHref) { const b = await zip.file(oleHref).async("uint8array"); const o = b[0] === 0xd0 ? 0 : 4; ok(b[o] === 0xd0 && b[o + 1] === 0xcf && b[o + 2] === 0x11 && b[o + 3] === 0xe0, "대체 OLE 는 (4바이트 길이 +) CFB 복합 문서"); }
  const xml = m && await zip.file(m[1]).async("string");
  ok(/<c:chartSpace/.test(xml || "") && /<c:barChart|<c:lineChart|<c:pieChart/.test(xml || ""), "차트 부품은 OOXML chartSpace");
  ok((await zip.file("mimetype").async("string")) === "application/hwp+zip" && Object.keys(zip.files)[0] === "mimetype", "mimetype 맨 앞");
  // 두 번 눌러 종류·제목 바꾸기
  const ch = await D(t, "const c=JSON.parse(doc.listCharts()).at(-1);const p=JSON.parse(doc.getPageControlLayout(0)).controls;for(let i=0;i<doc.pageCount();i++){const o=JSON.parse(doc.getPageControlLayout(i)).controls.find(x=>x.type==='ole'&&x.paraIdx===c.paragraph&&x.controlIdx===c.control);if(o)return {i,x:o.x+o.w/2,y:o.y+o.h/2}}return null");
  const box = await t.page.evaluate((ch) => { const b = document.querySelectorAll(".hwppage")[ch.i]; b.scrollIntoView(); const r = b.getBoundingClientRect(), S = window.__fraxgenState(), k = r.width / S._t.pages[ch.i].nat.w; return { x: r.left + ch.x * k, y: r.top + ch.y * k }; }, ch);
  await t.page.mouse.dblclick(box.x, box.y);
  await t.page.waitForSelector(".fx-dlg", { timeout: 5000 });
  const typeSel = await t.page.$('.fx-dlg select.fx-chart-type');
  if (typeSel) { const vals = await t.page.$$eval(".fx-dlg select.fx-chart-type option", (o) => o.map((x) => x.value)); const lineV = vals.find((v) => /line/.test(v)); if (lineV) await t.page.selectOption(".fx-dlg select.fx-chart-type >> nth=0", lineV); }
  const titleIn = await t.page.$('.fx-dlg input.fx-chart-title'); if (titleIn) await titleIn.fill("새 제목");
  await t.page.click('.fx-dlg button:text("확인")'); await t.page.waitForTimeout(1200);
  ok(/차트/.test(await t.page.textContent("#status")), "차트 고침 알림: " + await t.page.textContent("#status"));
  await reopen(t, "hwpx", async (u, b2) => {
    const l2 = await DJ(u, "return doc.listCharts()");
    ok(l2.length === n0 + 1, `다시 열기: 차트 ${l2.length}개`);
    const z2 = await JSZip.loadAsync(b2); const s2 = await z2.file("Contents/section0.xml").async("string");
    const parts = [...s2.matchAll(/chartIDRef="([^"]+)"/g)].map((x) => x[1]); const last = await z2.file(parts.at(-1)).async("string");
    ok(/<c:lineChart/.test(last) && /새 제목/.test(last), "다시 열기: 종류(꺾은선)·제목 저장됨");
  });
  // 되돌리기 → 차트 없어짐
  await t.page.keyboard.press("Control+z"); await t.page.keyboard.press("Control+z");
  ok((await DJ(t, "return doc.listCharts()")).length === n0, "되돌리기 두 번 → 차트 넣기 전");
  await t.page.keyboard.press("Control+y");
  ok((await DJ(t, "return doc.listCharts()")).length === n0 + 1, "다시 하기 → 차트 다시 생김");
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 300));
  ok(t.external.length === 0, "바깥 요청 없음");
  await t.shot("out/hwp-chart-new.png");
  await t.close();
}
{
  console.log("\n== 기존 차트(hwp-chart.hwpx) 데이터 고치고 저장");
  const t = await open("hwp-chart.hwpx");
  await t.page.evaluate(() => { const S = window.__fraxgenState(); S._t.chartDlg(JSON.parse(S.doc.listCharts())[0]); });
  await t.page.waitForSelector(".fx-dlg");
  await t.page.evaluate(() => { const td = [...document.querySelectorAll(".fx-dlg-grid td")].find((c) => c.textContent === "20"); if (td) { const i = td.querySelector("input") || td; if (i.tagName === "INPUT") { i.value = "77"; i.dispatchEvent(new Event("input", { bubbles: true })); i.dispatchEvent(new Event("change", { bubbles: true })); } else { td.textContent = "77"; td.dispatchEvent(new Event("input", { bubbles: true })); } } });
  await t.page.click('.fx-dlg button:text("확인")'); await t.page.waitForTimeout(1000);
  const d = await DJ(t, "return doc.getChartDataByIndex(0)");
  ok(d.ok && d.series[0].values.includes("77"), `데이터 바뀜 (${d.series[0].values})`);
  await reopen(t, "hwpx", async (u) => { const d2 = await DJ(u, "return doc.getChartDataByIndex(0)"); ok(d2.series[0].values.includes("77"), "다시 열기: 바뀐 데이터"); });
  await t.close();
}
{
  console.log("\n== t.hwp 새 차트 (한컴 차트 OLE)");
  const t = await open("t.hwp"); await t.page.waitForTimeout(300);
  await clickAt(t, await bodyPara(t), 1);
  const n0 = (await DJ(t, "return doc.listCharts()")).length;
  const p0 = await D(t, "return JSON.parse(doc.getObjects()).filter(o=>o.kind==='picture').length");
  await insertVia(t);
  const list = await DJ(t, "return doc.listCharts()");
  ok(list.length === n0 + 1 && list.at(-1).nestedCopy != null, `hwp: 차트 개체가 하나 생김 (${n0}→${list.length}, 중첩 CFB)`);
  ok((await D(t, "return JSON.parse(doc.getObjects()).filter(o=>o.kind==='picture').length")) === p0, "hwp: 자리 표시 그림은 남지 않음");
  const data = await DJ(t, "return doc.getChartDataByIndex(arg)", list.at(-1).index);
  ok(data.ok && data.series.length >= 1 && data.labels.length >= 2, "hwp: 차트 데이터 읽힘");
  ok((await D(t, "let n=0;for(let i=0;i<doc.pageCount();i++)n+=(doc.renderPageSvg(i).match(/hwp-chart/g)||[]).length;return n")) > 0, "hwp: 차트가 쪽에 그려짐");
  ok(/차트를 넣었습니다/.test(await t.page.textContent("#status")), "hwp: 넣음 알림");
  // 저장 파일: BinData 가 Storage OLE(4바이트 길이 + CFB, 루트 CLSID = 한컴 차트) + 미리보기 OlePres000
  const oles = await oleStreams(t, await t.save("out/chart-new.hwp"));
  const mine = oles.find((o) => o.names.includes("OOXMLChartContents"));
  ok(!!mine, "hwp: BinData OLE 안에 OOXMLChartContents " + JSON.stringify(oles.map((o) => o.names)));
  ok(mine && mine.names.some((n) => /OlePres000$/.test(n)), "hwp: 미리보기 \\x02OlePres000 스트림 있음");
  ok(mine && JSON.stringify([...mine.names].sort()) === JSON.stringify(["\u0002OlePres000", "OOXMLChartContents"]), "hwp: 스트림은 한컴 실물처럼 OlePres000·OOXMLChartContents 뿐(쓰개 흔적 없음) " + JSON.stringify(mine && mine.names));
  ok(mine && mine.pres && mine.pres.fmt === 3 && mine.pres.wmf && mine.pres.stretchDib && mine.pres.size + 40 === mine.pres.len, `hwp: OlePres000 = CF_METAFILEPICT 머리(40B) + WMF(STRETCHDIB 그림) ${mine && JSON.stringify(mine.pres)}`);
  ok(mine && /4c3da137|37a13d4c/i.test(mine.clsid.replace(/-/g, "")), "hwp: 루트 CLSID 한컴 차트 " + (mine && mine.clsid));
  await reopen(t, "hwp", async (u) => {
    const l2 = await DJ(u, "return doc.listCharts()");
    ok(l2.length === n0 + 1, `hwp 다시 열기: 차트 ${l2.length}개`);
    const d2 = await DJ(u, "return doc.getChartDataByIndex(arg)", l2.at(-1).index);
    ok(d2.ok && JSON.stringify(d2.series) === JSON.stringify(data.series), "hwp 다시 열기: 같은 데이터");
  });
  // 두 번 눌러 종류·제목 바꾸기
  const ch = await D(t, "const c=JSON.parse(doc.listCharts()).at(-1);for(let i=0;i<doc.pageCount();i++){const o=JSON.parse(doc.getPageControlLayout(i)).controls.find(x=>x.type==='ole'&&x.paraIdx===c.paragraph&&x.controlIdx===c.control);if(o)return {i,x:o.x+o.w/2,y:o.y+o.h/2}}return null");
  ok(!!ch, "hwp: 차트 개체 자리 찾음");
  if (ch) {
    const box = await t.page.evaluate((ch) => { const b = document.querySelectorAll(".hwppage")[ch.i]; b.scrollIntoView(); const r = b.getBoundingClientRect(), S = window.__fraxgenState(), k = r.width / S._t.pages[ch.i].nat.w; return { x: r.left + ch.x * k, y: r.top + ch.y * k }; }, ch);
    await t.page.mouse.dblclick(box.x, box.y);
    await t.page.waitForSelector(".fx-dlg", { timeout: 5000 });
    const typeSel = await t.page.$('.fx-dlg select.fx-chart-type');
    ok(!!typeSel, "hwp: 고치기 창에 종류 고르기 있음");
    if (typeSel) { const vals = await t.page.$$eval(".fx-dlg select.fx-chart-type option", (o) => o.map((x) => x.value)); const lineV = vals.find((v) => /line/.test(v)); if (lineV) await t.page.selectOption(".fx-dlg select.fx-chart-type >> nth=0", lineV); }
    const titleIn = await t.page.$('.fx-dlg input.fx-chart-title'); if (titleIn) await titleIn.fill("새 제목");
    await t.page.click('.fx-dlg button:text("확인")'); await t.page.waitForTimeout(1200);
    ok(/차트를 바꿨습니다/.test(await t.page.textContent("#status")), "hwp: 차트 고침 알림: " + await t.page.textContent("#status"));
    const o2 = (await oleStreams(t, await t.save("out/chart-edit.hwp"))).find((o) => o.names.includes("OOXMLChartContents"));
    ok(o2 && o2.pres && o2.pres.stretchDib && JSON.stringify([...o2.names].sort()) === JSON.stringify(["\u0002OlePres000", "OOXMLChartContents"]), "hwp: 고친 뒤에도 미리보기 OlePres000 있음 " + JSON.stringify(o2 && o2.names));
    await reopen(t, "hwp", async (u) => {
      const l2 = await DJ(u, "return doc.listCharts()"); const x = await D(u, "return doc.getChartXmlByIndex(arg)", l2.at(-1).index);
      ok(/<c:lineChart/.test(x) && /새 제목/.test(x), "hwp 다시 열기: 종류(꺾은선)·제목 저장됨");
    });
    await t.page.keyboard.press("Control+z");
    ok(!/<c:lineChart/.test(await D(t, "return doc.getChartXmlByIndex(JSON.parse(doc.listCharts()).at(-1).index)")), "hwp: 되돌리기 → 고치기 전 종류");
    await t.page.keyboard.press("Control+z");
    ok((await DJ(t, "return doc.listCharts()")).length === n0, "hwp: 되돌리기 → 차트 넣기 전");
  }
  ok(t.errors.length === 0, "오류 없음 " + t.errors.join(" | ").slice(0, 300));
  ok(t.external.length === 0, "바깥 요청 없음");
  await t.close();
}
{
  console.log("\n== hwp-chart.hwpx → hwp 저장 → 다시 열기 (대체 OLE 없는 차트)");
  const t = await open("hwp-chart.hwpx"); await t.page.waitForTimeout(300);
  const l0 = await DJ(t, "return doc.listCharts()");
  const x0 = await D(t, "return doc.getChartXmlByIndex ? doc.getChartXmlByIndex(0) : ''");
  const d0 = await DJ(t, "return doc.getChartDataByIndex(0)");
  ok(l0.length >= 1 && d0.ok, `hwpx 차트 ${l0.length}개, 데이터 읽힘`);
  const hwp = await t.page.evaluate(() => Array.from(window.__fraxgenState().doc.exportHwp()));
  const oles = await oleStreams(t, hwp);
  ok(oles.some((o) => o.names.includes("OOXMLChartContents") && /4c3da137|37a13d4c/i.test(o.clsid.replace(/-/g, ""))), "hwp 로 바꾼 파일에 차트 OLE(OOXMLChartContents·한컴 차트 CLSID) " + JSON.stringify(oles.map((o) => o.names)));
  const name = `_re${Date.now() % 100000}.hwp`; fs.writeFileSync(path.join(HERE, "samples", name), Buffer.from(hwp));
  try {
    const u = await open(name); await u.page.waitForTimeout(300);
    const l2 = await DJ(u, "return doc.listCharts()");
    ok(l2.length === l0.length, `다시 열기: 차트 ${l2.length}개 (원본 ${l0.length})`);
    const d2 = await DJ(u, "return doc.getChartDataByIndex(arg)", l2[0] && l2[0].index);
    ok(d2.ok && JSON.stringify(d2.labels) === JSON.stringify(d0.labels) && JSON.stringify(d2.series) === JSON.stringify(d0.series), `다시 열기: 같은 데이터 (${d2.labels} / ${(d2.series || []).map((s) => s.name)})`);
    const x2 = await D(u, "return doc.getChartXmlByIndex(arg)", l2[0] && l2[0].index);
    const kind = (x) => ((x || "").match(/<c:(bar|line|pie|area|scatter|doughnut|radar)Chart\b/) || [])[1];
    ok(kind(x2) && kind(x2) === kind(x0), `다시 열기: 같은 종류 (${kind(x0)} → ${kind(x2)})`);
    ok((await D(u, "let n=0;for(let i=0;i<doc.pageCount();i++)n+=(doc.renderPageSvg(i).match(/hwp-chart/g)||[]).length;return n")) > 0, "다시 열기: 차트가 쪽에 그려짐");
    ok(u.errors.length === 0, "다시 연 문서 오류 없음 " + u.errors.join(" | ").slice(0, 300));
    await u.close();
  } finally { fs.unlinkSync(path.join(HERE, "samples", name)); }
  await t.close();
}
finish();
