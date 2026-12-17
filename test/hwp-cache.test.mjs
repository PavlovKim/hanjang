// 서식 캐시 켜고/끄고 같은 무작위 편집 순서 → 모든 쪽 SVG 가 같은지 (node test/hwp-cache.test.mjs [표본,…])
import { open, D, finish, ok } from "./hwp-help.mjs";
const files = (process.argv[2] || "t.hwp,zz-ax.hwp,t.hwpx,hwp-chart.hwpx").split(",");
for (const f of files) {
  const t = await open(f); await t.page.waitForTimeout(200);
  const r = await D(t, `const C=Object.getPrototypeOf(doc).constructor; const src=doc.exportHwp ? (${JSON.stringify(f)}.endsWith('x')?doc.exportHwpx():doc.exportHwp()) : null;
    const run=(on)=>{ C.setFormatCacheEnabled(on); const d=new C(src); const out=[]; const n=d.getParagraphCount(0);
      const snap=()=>{const o=[];for(let i=0;i<d.pageCount();i++)o.push(d.renderPageSvg(i));return o};
      let seed=7; const rnd=(m)=>{seed=(seed*1103515245+12345)&0x7fffffff;return seed%m};
      for(let k=0;k<40;k++){ const p=rnd(d.getParagraphCount(0)); let len=0; try{len=d.getParagraphLength(0,p)}catch{continue}
        const op=rnd(4);
        try{ if(op===0) d.insertText(0,p,Math.min(len,rnd(len+1)),'가나다라 마바사 아자차카타파하 '.repeat(1+rnd(6)));
          else if(op===1&&len>2) d.deleteText(0,p,rnd(len-1),1+rnd(Math.min(5,len-1)));
          else if(op===2) d.splitParagraph(0,p,Math.min(len,rnd(len+1)));
          else if(op===3&&p>0) d.mergeParagraph(0,p);
        }catch(e){}
        if(k%10===9) out.push(snap()); }
      out.push(snap()); return out; };
    const a=run(false), b=run(true); C.setFormatCacheEnabled(true);
    let diff=0, tot=0, pages=[]; for(let s=0;s<a.length;s++){ if(a[s].length!==b[s].length) pages.push('n'+s+':'+a[s].length+'/'+b[s].length); for(let i=0;i<Math.min(a[s].length,b[s].length);i++){tot++; if(a[s][i]!==b[s][i]) diff++;} }
    return {diff,tot,pages};`);
  console.log(f, JSON.stringify(r));
  ok(r.diff === 0 && r.pages.length === 0, f + " 캐시 켜고 끈 결과 같음");
  await t.close();
}
finish();
