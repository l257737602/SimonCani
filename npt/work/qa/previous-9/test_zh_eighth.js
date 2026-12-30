// Offline regression checks for chapter 8. Never fetch fonts or reference pages.
const {chromium} = require('playwright');
const path = require('node:path');
const fs = require('node:fs');
const assert = require('node:assert/strict');
const {pathToFileURL} = require('node:url');

(async () => {
  const browser=await chromium.launch({channel:'chrome',headless:true});
  const work=path.join(__dirname,'work');
  const qa=path.join(work,'qa');
  const expected=fs.readFileSync(path.join(qa,'NPT-ZH-8-variants.tsv'),'utf8')
    .trim().split(/\r?\n/).slice(1).map(s=>s.split('\t')).map(r=>[r[3]+'-'+r[4],r[7]]);
  try {
    const page=await browser.newPage({viewport:{width:1280,height:860}});
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.route(/https?:\/\//,route=>route.abort());
    await page.goto(pathToFileURL(path.join(work,'NPT-ZH-8.html')).href);
    const result=await page.evaluate(async () => {
      await document.fonts.ready;
      await document.fonts.load('18px SimonProof');
      const all=s=>[...document.querySelectorAll(s)];
      const variants=[];
      for(const lang of ['zh','en']){
        const checked=[];
        for(const link of all('.'+lang+' .varform')){
          link.click();
          const panel=all('#forms .forms:not([hidden])');
          const strip=all('#forms .strip img:not([hidden])');
          if(!document.getElementById('forms').open||panel.length!==1||strip.length!==1)
            throw Error('No unique original for '+link.dataset.place);
          const images=[strip[0],...panel[0].querySelectorAll('img')];
          await Promise.all(images.map(im=>im.decode()));
          if(images.length!==3||images.some(im=>im.naturalWidth<40))throw Error('Missing original form');
          checked.push([strip[0].id.slice(6),panel[0].querySelector('.current').dataset.design]);
          document.querySelector('#closeForms').click();
        }
        variants.push(checked);
      }
      const pages=all('#facsimile img');
      if(pages.length!==37)throw Error("Incomplete set of originals");
      const options=all('#jump option').filter(o=>o.value);
      for(const o of options){
        if(!document.getElementById(o.value))throw Error('Missing '+o.value);
      }
      const buttons=all('[data-page]');
      const sources=new Map();
      for(const b of buttons){
        b.click();
        const im=document.querySelector('#facsimile img:not([hidden])');
        await im.decode();
        if(!im.naturalWidth||im.id!=='p'+b.dataset.page||
            document.getElementById('toSource').getAttribute('href')!==b.dataset.url)
          throw Error('Reference mismatch '+b.dataset.ref);
        document.getElementById('dismiss').click();
        sources.set(b.dataset.ref,b.dataset.url);
      }
      return {
        variants, pages:pages.length, references:[...sources.values()],
        sections:options.filter(o=>o.text.startsWith('§')).length,
        repeated:options.filter(o=>o.text.startsWith('§8.38')).map(o=>o.text),
        sizes:all('.symbolgrid').map(g=>g.children.length),
        notes:all('.reading').length, spans:all('.zh .phon').length
      };
    });
    console.log('Original page links and printed variants checked');
    assert.equal(expected.length,26);
    for(const side of result.variants)assert.deepEqual(side,expected);
    assert.equal(result.pages,37);
    assert.equal(result.sections,39);
    assert.deepEqual(result.repeated,['§8.38　半软腭化元音音素','§8.38　男声、女声与童声']);
    assert.deepEqual(result.sizes,[54,47,78]);
    assert.equal(result.spans,773);
    assert.equal(result.notes,35);
    const master=fs.readFileSync(path.join(work,'../../../NPT-Main.html'),'utf8');
    for(const url of result.references){
      const [file,key]=url.split('#');
      assert.equal(file,'NPT-Main.html');
      assert.ok(master.includes('"k":"'+key+'"'),key);
    }
    for(const width of [1280,390]){
      await page.setViewportSize({width,height:870});
      for(const mode of ['zh','en','both']){
        await page.locator('[data-view='+mode+']').click();
        const layout=await page.evaluate(()=>{
          const grid=document.querySelector('.metric');
          const visible=sel=>getComputedStyle(document.querySelector(sel)).display!=='none';
          return [document.documentElement.scrollWidth<=innerWidth+1,
                  getComputedStyle(grid).gridTemplateColumns.split(' ').length,
                  visible('.examples .en'),visible('.examples .zh'),
                  visible('.equivalences .en'),visible('.equivalences .zh')];
        });
        assert.deepEqual(layout,[true,6,mode!=='zh',mode!=='en',mode==='en',mode!=='en']);
      }
      for(const grid of [472,554,628]){
        await page.selectOption('#jump','grid'+grid);
        assert.ok(page.url().endsWith('#grid'+grid));
        await page.screenshot({path:path.join(qa,'NPT-ZH-8-grid'+grid+'-'+width+'.png')});
        if(width===390 && grid===554){
          assert.ok(await page.evaluate(()=>{
            const grid=document.querySelector('.metric');
            const label=grid.querySelector('.cell:nth-child(12)');
            const left=label.getBoundingClientRect().left;
            grid.scrollLeft=grid.scrollWidth;
            const ok=grid.scrollLeft>0&&label.getBoundingClientRect().left===left;
            grid.scrollLeft=0;
            return ok;
          }));
        }
      }
      const link=page.locator('.equivalences .zh [data-place="60-1359"]');
      await link.focus();
      await link.press('Enter');
      assert.equal(await page.locator('#forms .current').getAttribute('data-design'),'962');
      await page.screenshot({path:path.join(qa,'NPT-ZH-8-form-'+width+'.png')});
      await page.keyboard.press('Escape');
      await page.fill('#filter','半圆唇');
      assert.ok(await page.locator('#terms tbody tr:not([hidden])').count()>0);
      await page.fill('#filter','');
    }
    assert.deepEqual(errors,[]);
    console.log(result.references.length,'references, 37 pages, 39 sections, 773 spans, 26 × 2 form links and 3 tables verified');
  } finally {await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
