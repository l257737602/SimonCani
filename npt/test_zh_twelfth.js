// Exercise the chapter and the syllabicity scale without network access.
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
    await page.goto(pathToFileURL(path.join(work,'NPT-ZH-12.html')).href);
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
              all('.syllables').map(g=>g.children.length),all('.zh sub').length,all('.zh sup').length,
              all('p.reading').length,variants];
    });
    assert.deepEqual(got,[212,27,594,9,26,34,[36],0,10,26,[['ɣ','4',true],['ɟ','4',true],['ɣ','20',true]]]);
    const firstGroup=page.locator('.syllables [data-scale=header] .en').first();
    assert.match(await firstGroup.textContent(),/VOCALIC/);
    for(const width of [1280,390]){
      await page.setViewportSize({width,height:820});
      for(const mode of ['zh','en','both']){
        await page.click('[data-view='+mode+']');
        const result=await page.evaluate(async()=>{
          await document.fonts.ready;
          const all=s=>Array.from(document.querySelectorAll(s));
          const cells=all('.syllables .cell');
          const visible=lang=>all('.syllables .cell .'+lang).filter(el=>el.offsetHeight).length;
          const pairs=all('[data-scale=label]').map(label=>{
            const example=label.nextElementSibling;
            if(example.dataset.scale!=='example')return false;
            const l=label.getBoundingClientRect(), r=example.getBoundingClientRect();
            return innerWidth>600 ? l.top===r.top&&l.right<=r.left : l.bottom<=r.top&&l.left===r.left;
          });
          return [pairs.filter(Boolean).length,visible('zh'),visible('en'),document.documentElement.scrollWidth>innerWidth,
            cells.filter(el=>el.scrollWidth>el.clientWidth+1).map(el=>el.id)];
        });
        assert.deepEqual(result,[16,mode==='en'?0:36,mode==='zh'?0:mode==='en'?36:20,false,[]]);
      }
      await page.selectOption('#jump','MAIN_180_995');
      assert.equal(new URL(page.url()).hash,'#MAIN_180_995');
      await page.selectOption('#jump','MAIN_171_1773');
      assert.equal(new URL(page.url()).hash,'#MAIN_171_1773');
    }
    await page.fill('#filter','dynogram');
    assert.equal(await page.locator('#terms tbody tr:visible').count(),1);
    assert.deepEqual(errors,[]);
    console.log('Chapter 12 OK. Verified 26 originals, 9 images, 3 variants, 36 syllabicity cells and three reading modes at 1280 and 390.');
  }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
