// Chapter 9 is self-contained except for the optional line-by-line reader.
const {chromium}=require('playwright');
const path=require('node:path');
const fs=require('node:fs');
const assert=require('node:assert/strict');
const {pathToFileURL}=require('node:url');

(async()=>{
  const work=path.join(__dirname,'work');
  const qa=path.join(work,'qa');
  const expected=fs.readFileSync(path.join(qa,'NPT-ZH-9-variants.tsv'),'utf8')
    .trim().split(/\r?\n/).slice(1).map(line=>line.split('\t'))
    .map(r=>[r[5],r[3]+'-'+r[4],r[7],'本处原文　原书第 '+(Number(r[3])+74)+' 页']);
  assert.equal(expected.length,21);
  const browser=await chromium.launch({channel:'chrome',headless:true});
  try {
    const page=await browser.newPage({viewport:{width:1280,height:870}});
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.route(/^https?:/,route=>{errors.push(route.request().url());return route.abort()});
    await page.goto(pathToFileURL(path.join(work,'NPT-ZH-9.html')).href);
    const result=await page.evaluate(async()=>{
      const $=s=>document.querySelector(s),all=s=>[...document.querySelectorAll(s)];
      // Exercise off-screen plates as well, without waiting for scroll events.
      for(const im of all('figure img'))im.loading='eager';
      await document.fonts.ready;
      if(!(await document.fonts.load('18px SimonProof')).length)throw Error('Font unavailable');
      const variants=[];
      for(const side of ['zh','en']){
        const records=[];
        for(const link of all('.'+side+' .varform')){
          link.click();
          const panel=all('#forms .forms:not([hidden])');
          const strips=all('#forms .strip img:not([hidden])');
          if(!$('#forms').open||panel.length!==1||strips.length!==1)throw Error(link.dataset.place);
          const images=[strips[0],...panel[0].querySelectorAll('img')];
          await Promise.all(images.map(im=>im.decode()));
          if(images.length!==3||images.some(im=>im.naturalWidth<40))throw Error('Missing sample');
          records.push([link.textContent,strips[0].id.slice(6),panel[0].querySelector('.current').dataset.design,
                        $('#formLocation').textContent]);
          $('#closeForms').click();
        }
        variants.push(records);
      }
      const labels=all('#jump optgroup').map(group=>[...group.children].map(o=>{
        if(!document.getElementById(o.value))throw Error('Missing '+o.value);
        return o.text.split('　')[0];
      }));
      const references=new Set();
      for(const button of all('[data-page]')){
        button.click();
        const {page,ref,url}=button.dataset;
        const im=$('#facsimile img:not([hidden])');
        await im.decode();
        if(!im.naturalWidth||im.id!=='p'+page||page!=='1-'+ref.split('_')[1]||
           !url.endsWith('#'+ref)||$('#toSource').getAttribute('href')!==url)
          throw Error('Wrong original '+ref);
        $('#dismiss').click();
        references.add(url);
      }
      const plates=all('figure img');
      await Promise.all(plates.map(im=>im.decode()));
      return {variants,labels,references:[...references],
              pages:all('#facsimile img').map(im=>im.id).sort(),
              counts:['article .pair','.zh .phon','.reading','figure img','[data-icon]'].map(s=>all(s).length),
              buttons:all('#key95 button').map(b=>Number(b.dataset.pick))};
    });
    assert.deepEqual(result.variants,[expected,expected]);
    assert.deepEqual(result.labels,[Array.from({length:33},(_,i)=>'§9.'+(i+1)),
      ['对照表','图 9.1','图 9.2.1','图 9.2.2','图 9.2.3','图 9.2.4']]);
    assert.deepEqual(result.pages,Array.from({length:23},(_,i)=>'p1-'+(i+68)));
    assert.deepEqual(result.counts,[164,812,21,5,36]);
    assert.deepEqual(result.buttons,[6,2,9,4,1,5,8,3,7]);
    const master=fs.readFileSync(path.join(work,'NPT-Main.html'),'utf8');
    for(const url of result.references){
      const [file,key]=url.split('#');
      assert.equal(file,'NPT-Main.html');
      assert.ok(master.includes('"k":"'+key+'"'),key);
    }
    for(const width of [1280,390]){
      await page.setViewportSize({width,height:870});
      for(const mode of ['both','zh','en']){
        await page.locator('[data-view='+mode+']').click();
        const layout=await page.evaluate(()=>{
          const visible=s=>document.querySelector(s).getClientRects().length>0;
          return [document.documentElement.scrollWidth<=innerWidth+1,visible('.pair .en'),
                  visible('.pair .zh'),visible('#key95'),visible('.reading')];
        });
        assert.deepEqual(layout,[true,mode!=='zh',mode!=='en',mode!=='en',mode!=='en']);
      }
      await page.selectOption('#jump','key95');
      assert.ok(page.url().endsWith('#key95'));
      assert.equal(await page.locator('body').getAttribute('data-mode'),'both');
      for(const num of result.buttons){
        const button=page.locator('[data-pick="'+num+'"]');
        await button.click();
        assert.equal(await button.getAttribute('aria-pressed'),'true');
        assert.equal(await page.locator('#key95 [aria-pressed=true]').count(),1);
        const icon=await button.locator('.npt').textContent();
        assert.deepEqual(await page.locator('.zh .phon.picked').allTextContents(),[icon,icon]);
        assert.deepEqual(await page.locator('.en .picked').allTextContents(),[icon,icon]);
      }
      await page.screenshot({path:path.join(qa,'NPT-ZH-9-key-'+width+'.png')});
      await page.locator('#key95 [aria-pressed=true]').press('Enter');
      assert.equal(await page.locator('.picked,#key95 [aria-pressed=true]').count(),0);
      await page.locator('.zh [data-place="86-1194"]').press('Enter');
      assert.equal(await page.locator('#forms .current').getAttribute('data-design'),'670');
      await page.locator('#forms').screenshot({path:path.join(qa,'NPT-ZH-9-form-'+width+'.png')});
      await page.keyboard.press('Escape');
      await page.locator('#forms').waitFor({state:'hidden'});
      await page.fill('#filter','塞半狭音');
      assert.ok(await page.locator('#terms tbody tr:not([hidden])').count()>0);
      await page.fill('#filter','');
      assert.ok(await page.locator('#terms tbody tr:not([hidden])').count()>=311);
    }
    assert.deepEqual(errors,[]);
    console.log(result.references.length,'references, 23 pages, 33 sections, 5 plates, 812 groups, 21 × 2 form links and all 9 icons verified');
  } finally {await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
