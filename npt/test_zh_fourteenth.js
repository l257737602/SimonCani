// Read all ten facsimiles and check the 65 voice-chart links offline.
const {chromium}=require('playwright');
const assert=require('node:assert/strict');
const path=require('node:path');
const {pathToFileURL}=require('node:url');

(async()=>{
  const browser=await chromium.launch({channel:'chrome',headless:true});
  try{
    const page=await browser.newPage({viewport:{width:1280,height:850},offline:true});
    const errors=[];
    page.on('pageerror',err=>errors.push(err.message));
    await page.route(/^https?:/,r=>{errors.push(r.request().url());return r.abort()});
    await page.goto(pathToFileURL(path.join(__dirname,'work','NPT-ZH-14.html')).href,{timeout:90000});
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
      return [all('article').length,all('.section').length,all('article .phon').length,
              all('figure').length,all('.ornament').length,all('p.reading').length,
              all('#jump option[value]:not([value=""])').length,
              all('.voicelist').map(g=>g.childElementCount),Array.from(pages.keys()).sort()];
    });
    assert.deepEqual(got,[60,9,51,12,1,23,20,[33,32],Array.from({length:10},(_,i)=>'1-'+(218+i))]);
    assert.match(await page.locator('#MAIN_224_281 .zh').textContent(),/^图 14\.7/);
    assert.match(await page.locator('#MAIN_224_281 .en').textContent(),/4\.7\./);
    for(const width of [1280,390]){
      await page.setViewportSize({width,height:820});
      for(const mode of ['zh','en','both']){
        await page.click('[data-view='+mode+']');
        const result=await page.evaluate(async()=>{
          await document.fonts.ready;
          const all=s=>Array.from(document.querySelectorAll(s));
          const visible=s=>all(s).filter(el=>el.offsetHeight).length;
          return [visible('article .zh'),visible('article .en'),visible('.voicelist button'),
                  visible('p.reading'),document.documentElement.scrollWidth>innerWidth,
                  all('article,.voicelist button').filter(el=>el.scrollWidth>el.clientWidth+1).map(el=>el.id)];
        });
        assert.deepEqual(result,[mode==='en'?0:60,mode==='zh'?0:60,mode==='en'?0:65,mode==='en'?0:23,false,[]]);
      }
      const verified=await page.evaluate(async()=>{
        const q=s=>document.querySelector(s);
        const frame=()=>new Promise(resolve=>requestAnimationFrame(resolve));
        const links=Array.from(document.querySelectorAll('.voicelist button'));
        const locations=new Set();
        for(const [i,btn] of links.entries()){
          const n=i+1;
          if(+btn.dataset.number!==n||btn.dataset.go!==(n<=33?'MAIN_225_889':'MAIN_226_947'))throw Error('index '+n);
          btn.click();
          await q('#drawing img').decode();
          await frame();
          if(!q('#diagram[open]')||q('#diagramTitle').textContent!==btn.title)throw Error('dialog '+n);
          const target=q('#spot span');
          locations.add(btn.dataset.go+' '+btn.dataset.box);
          for(const zoom of [false,true]){
            if(zoom){
              q('#scaleDiagram').click();
              await frame();
            }
            const r=target.getBoundingClientRect(),p=q('#pan').getBoundingClientRect();
            if(!r.width||!r.height||r.top<p.top-1||r.left<p.left-1||r.right>p.right+1||r.bottom>p.bottom+1)
              throw Error('clipped marker '+n+' at '+innerWidth+', zoom '+zoom);
          }
          q('#closeDiagram').click();
        }
        return [locations.size,links.filter(b=>b.title.endsWith('明亮')).length];
      });
      assert.deepEqual(verified,[65,21]);
      for(const mark of ['MAIN_222_2588','MAIN_223_2442','MAIN_224_281','MAIN_225_1614','MAIN_226_1639','MAIN_218_57']){
        await page.selectOption('#jump',mark);
        assert.equal(new URL(page.url()).hash,'#'+mark);
      }
    }
    await page.fill('#filter','idiophonogram');
    assert.equal(await page.locator('#terms tbody tr:visible').count(),1);
    assert.match(await page.locator('#terms tbody tr:visible').textContent(),/个人嗓音图/);
    assert.deepEqual(errors,[]);
    console.log('Chapter 14 OK. 10 facsimiles, 12 images, 51 groups, 65 markers at both zoom levels, 3 modes at 1280 and 390.');
  }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
