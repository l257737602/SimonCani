// Exercise the chapter and the two-column symbol key without network access.
const {chromium}=require('playwright');
const path=require('node:path');
const assert=require('node:assert/strict');
const {pathToFileURL}=require('node:url');

(async()=>{
  const work=path.join(__dirname,'work');
  const browser=await chromium.launch({channel:'chrome',headless:true});
  try{
    const page=await browser.newPage({viewport:{width:1280,height:850}});
    const errors=[];
    page.on('pageerror',err=>errors.push(err.message));
    await page.route(/^https?:/,r=>{errors.push(r.request().url());return r.abort()});
    await page.goto(pathToFileURL(path.join(work,'NPT-ZH-11.html')).href);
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
        shown[0].closest('dialog').close();
      }
      const variants=[];
      for(const link of all('.zh .varform')){
        link.click();
        const strip=document.querySelector('#forms[open] .strip img:not([hidden])');
        await strip.decode();
        variants.push([link.textContent,link.dataset.print,strip.id.slice(6)===link.dataset.place]);
        document.querySelector('#closeForms').click();
      }
      return [all('article').length,all('.section').length,all('.phon').length,all('figure').length,
              pages.size,all('#jump option[value]:not([value=""])').length,
              all('.generic').map(g=>g.children.length),all('.zh sub').length,all('.zh sup').length,
              all('p.reading').length,variants];
    });
    assert.deepEqual(got,[294,24,615,14,22,38,[84,66],54,29,27,[['ɟ','207',true],['ɣ','209',true]]]);
    for(const width of [1280,390]){
      await page.setViewportSize({width,height:820});
      for(const mode of ['zh','en','both']){
        await page.click('[data-view='+mode+']');
        const result=await page.evaluate(async()=>{
          await document.fonts.ready;
          const all=s=>Array.from(document.querySelectorAll(s));
          const cells=all('.generic .cell');
          const visible=lang=>all('.generic .cell .'+lang).filter(el=>el.offsetHeight).length;
          return [visible('zh'),visible('en'),document.documentElement.scrollWidth>innerWidth,
            cells.filter(el=>el.scrollWidth>el.clientWidth+1).map(el=>el.id)];
        });
        assert.deepEqual(result,[mode==='en'?0:150,mode==='zh'?0:150,false,[]]);
      }
      await page.selectOption('#jump','grid2088');
      assert.equal(new URL(page.url()).hash,'#grid2088');
      await page.selectOption('#jump','grid2001');
      assert.equal(new URL(page.url()).hash,'#grid2001');
    }
    await page.fill('#filter','启动闭塞');
    assert.equal(await page.locator('#terms tbody tr:visible').count(),1);
    assert.deepEqual(errors,[]);
    console.log('Chapter 11 OK. Verified 22 originals, 14 images, 2 variants, 150 key entries and three reading modes at 1280 and 390.');
  }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
