// Chapter 10 is self-contained except for the optional line-by-line reader.
const {chromium}=require('playwright');
const path=require('node:path');
const fs=require('node:fs');
const assert=require('node:assert/strict');
const {pathToFileURL}=require('node:url');

(async()=>{
  const work=path.join(__dirname,'work');
  const qa=path.join(work,'qa');
  const expected=fs.readFileSync(path.join(qa,'NPT-ZH-10-variants.tsv'),'utf8')
    .trim().split(/\r?\n/).slice(1).map(line=>line.split('\t'))
    .map(r=>[r[5],r[3]+'-'+r[4],r[7],'本处原文　原书第 '+(Number(r[3])+74)+' 页']);
  assert.equal(expected.length,50);
  const browser=await chromium.launch({channel:'chrome',headless:true});
  try {
    const page=await browser.newPage({viewport:{width:1280,height:870}});
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.route(/^https?:/,route=>{errors.push(route.request().url());return route.abort()});
    await page.goto(pathToFileURL(path.join(work,'NPT-ZH-10.html')).href);
    page.setDefaultTimeout(60000);
    const pairs=fs.readFileSync(path.join(qa,'NPT-ZH-10-links.tsv'),'utf8')
      .trim().split(/\r?\n/).slice(1).map(line=>line.split('\t'));
    assert.equal(pairs.length,651);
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
          records.push([panel[0].querySelector('h2 .npt').textContent,strips[0].id.slice(6),panel[0].querySelector('.current').dataset.design,
                        $('#formLocation').textContent]);
          $('#closeForms').click();
        }
        variants.push(records);
      }
      const labels=all('#jump optgroup').map(group=>[...group.children].map(o=>{
        if(!document.getElementById(o.value))throw Error('Missing '+o.value);
        return o.text.split('　')[0];
      }));
      const references=new Set(),pages=new Set();
      for(const button of all('[data-page]')){
        const {page,ref,url}=button.dataset;
        const im=document.getElementById('p'+page);
        if(!im||page!=='1-'+ref.split('_')[1]||!url.endsWith('#'+ref))
          throw Error('Wrong original '+ref);
        references.add(url);
        if(pages.has(page))continue;
        pages.add(page);
        button.click();
        await im.decode();
        if(!im.naturalWidth||im.hidden||$('#toSource').getAttribute('href')!==url)
          throw Error('Failed to open '+ref);
        $('#dismiss').click();
      }
      const plates=all('figure img');
      await Promise.all(plates.map(im=>im.decode()));
      const entries=all('[data-go]').map(button=>{
        const {go,box,number,entry}=button.dataset;
        const figure=document.getElementById(go);
        if(!figure?.querySelector('img')?.naturalWidth)throw Error(go);
        if(box)for(const coords of box.split(' ')){
          const [x,y,w,h]=coords.split(',').map(Number);
          if(!(x>=0&&y>=0&&w>0&&h>0&&x+w<=100.01&&y+h<=100.01))throw Error(coords);
        }
        return [button.closest('article').id,entry,number,go,box];
      });
      return {variants,labels,references:[...references],pages:[...pages],entries,
              counts:['article .pair','.zh .phon','.reading','figure img','.ornament','article.item',
                      '#facsimile img'].map(s=>all(s).length)};
    });
    assert.deepEqual(result.variants,[expected,expected]);
    assert.deepEqual(result.labels.map(g=>g.length),[74,64]);
    assert.equal(new Set(result.labels.flat()).size,138);
    assert.equal(result.labels[0].at(-1),'§10.9.22');
    assert.equal(result.labels[1].at(-1),'图 10.9.18');
    assert.deepEqual(result.pages,Array.from({length:55},(_,i)=>'1-'+(i+91)));
    assert.deepEqual(result.counts,[837,1949,94,78,11,650,55]);
    assert.deepEqual(result.entries,pairs.map(r=>[r[2],r[3],r[5],r[6],r[11]]));
    assert.equal(result.entries.filter(r=>r[4].includes(' ')).length,8);
    assert.equal(result.entries.filter(r=>!r[4]).length,5);
    assert.equal(result.entries.filter(r=>r[1]&&r[1]!==r[2]).length,122);
    const master=fs.readFileSync(path.join(work,'NPT-Main.html'),'utf8');
    const keys=new Set([...master.matchAll(/"k":"([^"]+)"/g)].map(m=>m[1]));
    for(const url of result.references){
      const [file,key]=url.split('#');
      assert.equal(file,'NPT-Main.html');
      assert.ok(keys.has(key),key);
    }
    console.log('All source pages, variants and plate links verified');
    for(const width of [1280,390]){
      await page.setViewportSize({width,height:870});
      for(const mode of ['both','zh','en']){
        await page.locator('[data-view='+mode+']').click();
        const layout=await page.evaluate(()=>{
          const visible=s=>document.querySelector(s).getClientRects().length>0;
          return [document.documentElement.scrollWidth<=innerWidth+1,visible('.pair .en'),
                  visible('.pair .zh'),visible('.reading')];
        });
        assert.deepEqual(layout,[true,mode!=='zh',mode!=='en',mode!=='en']);
      }
      await page.locator('[data-view=both]').click();
      await page.selectOption('#jump',{label:await page.locator('#jump optgroup').first().locator('option').nth(5).textContent()});
      assert.ok(page.url().endsWith('#'+await page.locator('#jump optgroup').first().locator('option').nth(5).getAttribute('value')));
      await page.screenshot({path:path.join(qa,'NPT-ZH-10-list-'+width+'.png')});
      for(const group of ['M996','M1361','M1577','M1751','M1379']){
        const r=pairs.find(row=>row[1]===group);
        const button=page.locator('#'+r[2]+' [data-go]');
        await button.click();
        await page.waitForFunction(()=>document.querySelector('#drawing img')?.naturalWidth>0);
        const panel=page.locator('#diagram');
        assert.ok(await panel.isVisible());
        assert.equal(await panel.locator('#spot span').count(),r[11]?r[11].split(' ').length:0);
        if(group==='M996')assert.match(await panel.locator('#diagramTitle').textContent(),/清单 40.*图 10\.2\.2.*第 39 项/);
        for(const wide of [false,true]){
          if(wide)await page.locator('#scaleDiagram').click();
          const ok=await panel.evaluate(el=>{
            const pan=el.querySelector('#pan').getBoundingClientRect();
            const tags=[...el.querySelectorAll('#spot span')].map(s=>s.getBoundingClientRect());
            return el.scrollWidth<=innerWidth+1&&tags.every(t=>t.width>3&&t.height>3&&
              t.left>=pan.left-1&&t.right<=pan.right+1&&t.top>=pan.top-1&&t.bottom<=pan.bottom+1);
          });
          assert.ok(ok,group+' '+width+' '+wide);
          if((!wide&&['M996','M1361','M1577'].includes(group))||(wide&&group==='M1379'))
            await panel.screenshot({path:path.join(qa,'NPT-ZH-10-'+group+'-'+width+'.png')});
        }
        await page.keyboard.press('Escape');
        await panel.waitFor({state:'hidden'});
      }
      await page.locator('.zh [data-place="112-2140"]').press('Enter');
      assert.equal(await page.locator('#forms .current').getAttribute('data-design'),'936');
      await page.locator('#forms').screenshot({path:path.join(qa,'NPT-ZH-10-form-'+width+'.png')});
      await page.keyboard.press('Escape');
      await page.fill('#filter','闭塞较松的半塞狭音');
      assert.ok(await page.locator('#terms tbody tr:not([hidden])').count()>0);
      await page.fill('#filter','');
      assert.ok(await page.locator('#terms tbody tr:not([hidden])').count()>=335);
    }
    assert.deepEqual(errors,[]);
    console.log(result.references.length,'references, 55 pages, 74 sections, 78 plates, 1949 groups, 50 × 2 form links and 651 diagram links verified');
  } finally {await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
