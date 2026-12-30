// Check the two source volumes, three reading modes and original letter forms offline.
const {chromium}=require('playwright');
const path=require('node:path');
const {pathToFileURL}=require('node:url');
const assert=require('node:assert/strict');

(async()=>{
  const browser=await chromium.launch({channel:'chrome',headless:true});
  try{
    const page=await browser.newPage({viewport:{width:1280,height:850},offline:true});
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.route(/^https?:/,r=>{errors.push(r.request().url());return r.abort()});
    await page.goto(pathToFileURL(path.join(__dirname,'work','NPT-ZH-22.html')).href,{timeout:120000});
    const got=await page.evaluate(async()=>{
      const all=s=>Array.from(document.querySelectorAll(s));
      const q=s=>document.querySelector(s);
      await document.fonts.ready;
      for(const img of all('figure img')){
        img.loading='eager';
        await img.decode();
        if(!img.alt.startsWith('§22.'))throw Error(img.alt);
      }
      const pages=new Map(all('[data-page]').map(b=>[b.dataset.page,b]));
      for(const [id,b] of pages){
        b.click();
        const pic=all('#facsimile img:not([hidden])');
        if(pic.length!==1||pic[0].id!=='p'+id)throw Error(id);
        await pic[0].decode();
        const n=Number(b.dataset.ref.split('_')[1]);
        if(id!==(n>26?'3-'+(n-26):'2-'+n)||!b.textContent.includes(438+n))throw Error(b.textContent);
        if(!q('#toSource').href.endsWith('NPT-22.html#'+b.dataset.ref))throw Error(b.dataset.ref);
        q('#dismiss').click();
      }
      for(const variant of all('article .varform')){
        variant.click();
        const strip=q('.strip img:not([hidden])');
        await strip.decode();
        if(strip.id!=='strip-'+variant.dataset.place||
           q('.designs .current').dataset.design!==variant.dataset.sid||
           !q('#formLocation').textContent.includes(438+Number(variant.dataset.place.split('-')[0])))
          throw Error(variant.outerHTML);
        q('#closeForms').click();
      }
      for(const o of all('#jump option[value]:not([value=""])')){
        q('#jump').value=o.value;
        q('#jump').dispatchEvent(new Event('change'));
        if(location.hash!=='#'+o.value)throw Error(o.value);
      }
      return ['article','.section','article .phon','figure','p.reading','.greek article',
              '.greek [data-gloss]','.varform','#jump optgroup:first-of-type option','#jump optgroup:last-child option']
             .map(s=>all(s).length).concat(pages.size);
    });
    assert.deepEqual(got,[217,84,781,94,16,104,7,44,84,81,44]);
    for(const width of [1280,390]){
      await page.setViewportSize({width,height:820});
      for(const mode of ['zh','en','both']){
        await page.click('[data-view='+mode+']');
        const result=await page.evaluate(async()=>{
          await document.fonts.ready;
          const all=s=>Array.from(document.querySelectorAll(s));
          const visible=s=>all(s).filter(el=>el.offsetHeight).length;
          const cells=all('.greek .cell');
          const positions=cells.map(el=>getComputedStyle(el).gridArea);
          return [visible('article .zh'),visible('article .en'),visible('p.reading'),
                  new Set(positions).size,document.documentElement.scrollWidth>innerWidth,
                  all('article,.greek').filter(el=>el.scrollWidth>el.clientWidth+1).map(el=>el.id)];
        });
        assert.deepEqual(result,[mode==='en'?0:217,mode==='zh'?0:mode==='en'?217:120,
                                  mode==='en'?0:16,104,false,[]]);
      }
    }
    assert.deepEqual(errors,[]);
    console.log('Chapter 22 verified offline at 1280 and 390 px:',got);
  }finally{
    await browser.close();
  }
})().catch(e=>{console.error(e);process.exitCode=1});
