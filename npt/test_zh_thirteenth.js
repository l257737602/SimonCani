// Check the two readings against the original paragraphs in the offline chapter.
const {chromium}=require('playwright');
const path=require('node:path');
const assert=require('node:assert/strict');
const {pathToFileURL}=require('node:url');

(async()=>{
  const work=path.join(__dirname,'work');
  const browser=await chromium.launch({channel:'chrome',headless:true});
  try{
    const page=await browser.newPage({viewport:{width:1280,height:850},offline:true});
    const errors=[];
    page.on('pageerror',err=>errors.push(err.message));
    await page.route(/^https?:/,r=>{errors.push(r.request().url());return r.abort()});
    await page.goto(pathToFileURL(path.join(work,'NPT-ZH-13.html')).href,{timeout:120000});
    const got=await page.evaluate(async()=>{
      const all=s=>Array.from(document.querySelectorAll(s));
      for(const im of all('figure img')){
        im.loading='eager';
        await im.decode();
      }
      await document.fonts.ready;
      const pages=new Map(all('[data-page]').map(b=>[b.dataset.page,b]));
      for(const b of pages.values()){
        b.click();
        const shown=all('#facsimile img:not([hidden])');
        if(shown.length!==1||shown[0].id!=='p'+b.dataset.page)throw Error(b.dataset.page);
        await shown[0].decode();
        if(!document.querySelector('#toSource').href.endsWith('NPT-Main.html#'+b.dataset.ref))
          throw Error(b.dataset.ref);
        document.querySelector('#dismiss').click();
      }
      const rows=all('#questions13 .contrast');
      for(const [n,mark] of ['MAIN_203_2918','MAIN_204_1205'].entries()){
        const original=all('#'+mark+' .zh .phon');
        if(original.length!==5||rows.length!==5)throw Error(mark);
        rows.forEach((row,i)=>{
          const signs=row.querySelectorAll('.phon');
          if(signs.length!==2||signs[n].outerHTML!==original[i].outerHTML)throw Error(mark+' '+i);
        });
      }
      return [all('article').length,all('.section').length,all('article .phon').length,all('figure').length,
              all('.ornament').length,all('#jump option[value]:not([value=""])').length,all('p.reading').length,
              Array.from(pages.keys()).sort()];
    });
    assert.deepEqual(got,[202,36,275,12,1,47,35,Array.from({length:24},(_,i)=>'1-'+(194+i))]);
    await page.locator('#questions13 summary').click();
    for(const width of [1280,390]){
      await page.setViewportSize({width,height:820});
      for(const mode of ['zh','en','both']){
        await page.click('[data-view='+mode+']');
        const result=await page.evaluate(async()=>{
          await document.fonts.ready;
          const all=s=>Array.from(document.querySelectorAll(s));
          const visible=s=>all(s).filter(el=>el.offsetHeight).length;
          const aligned=all('.contrast').filter(row=>{
            const [a,b]=Array.from(row.querySelectorAll('div'),d=>d.getBoundingClientRect());
            return a.width&&(innerWidth>760?a.top===b.top&&a.right<=b.left:a.bottom<=b.top&&a.left===b.left);
          });
          return [visible('article .zh'),visible('article .en'),visible('p.reading'),aligned.length,
            document.documentElement.scrollWidth>innerWidth,
            all('article,.contrast div').filter(el=>el.scrollWidth>el.clientWidth+1).map(el=>el.id)];
        });
        assert.deepEqual(result,[mode==='en'?0:202,mode==='zh'?0:202,mode==='en'?0:35,mode==='en'?0:5,false,[]]);
      }
      for(const mark of ['MAIN_198_2571','MAIN_217_75','MAIN_194_47']){
        await page.selectOption('#jump',mark);
        assert.equal(new URL(page.url()).hash,'#'+mark);
      }
    }
    await page.fill('#filter','antetonic');
    assert.equal(await page.locator('#terms tbody tr:visible').count(),1);
    assert.match(await page.locator('#terms tbody tr:visible').textContent(),/起首非重读音节/);
    assert.deepEqual(errors,[]);
    console.log('Chapter 13 OK. Verified 24 originals, 12 images, 275 examples, 5 question pairs and three modes at 1280 and 390.');
  }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
