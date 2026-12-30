// Offline regression checks for original printed variants and the two lookup tables.
const {chromium} = require('playwright');
const path = require('node:path');
const fs = require('node:fs');
const assert = require('node:assert/strict');
const {pathToFileURL} = require('node:url');

(async () => {
  const browser = await chromium.launch({channel:'chrome',headless:true});
  const work=path.join(__dirname,'work');
  const qa=path.join(work,'qa');
  const records=fs.readFileSync(path.join(qa,'NPT-ZH-7-variants.tsv'),'utf8')
    .trim().split(/\r?\n/).slice(1).map(line=>line.split('\t'));
  try {
    const page=await browser.newPage({viewport:{width:1280,height:850}});
    const errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.route(/https?:\/\//,route=>route.abort());
    await page.goto(pathToFileURL(path.join(work,'NPT-ZH-7.html')).href);
    const result=await page.evaluate(async () => {
      await document.fonts.ready;
      const records=[];
      for (const lang of ['zh','en']) {
        const letters=document.querySelectorAll('.'+lang+' .varform');
        const rows=[];
        for (const link of letters) {
          link.click();
          const dlg=document.getElementById('forms');
          const shown=dlg.querySelectorAll('.forms:not([hidden])');
          const here=dlg.querySelectorAll('.strip img:not([hidden])');
          if (!dlg.open||here.length!==1||shown.length!==1) throw Error('wrong panel');
          const picked=shown[0].querySelector('.current');
          const images=[here[0],...shown[0].querySelectorAll('img')];
          await Promise.all(images.map(img=>img.decode()));
          if (images.length!==3||images.some(im=>im.naturalWidth<40)) throw Error('missing PDF sample');
          rows.push([link.textContent,picked.dataset.design,here[0].id.slice(6)]);
          document.querySelector('#closeForms').click();
        }
        records.push(rows);
      }
      return records;
    });
    const expected=records.map(r=>[r[5],r[7],r[3]+'-'+r[4]]);
    assert.equal(expected.length,57);
    assert.deepEqual(result,[expected,expected]);
    for (const width of [1280,390]) {
      await page.setViewportSize({width,height:850});
      for (const mode of ['zh','en','both']) {
        await page.locator('[data-view="'+mode+'"]').click();
        const grids=await page.evaluate(()=>{
          return [...document.querySelectorAll('.symbolgrid')].map(grid=>{
            const cells=[...grid.querySelectorAll('article')];
            const displayed=cells.filter(c=>[...c.querySelectorAll('.zh,.en')].filter(t=>t.clientWidth).length===1);
            const sequence=cells.map(c=>[Number(c.style.order),c.getBoundingClientRect().top]);
            sequence.sort((a,b)=>a[0]-b[0]);
            if(innerWidth<880&&sequence.some((r,i)=>i&&r[1]<=sequence[i-1][1]))throw Error('column order');
            if(grid.scrollWidth>grid.clientWidth+1)throw Error('table overflow');
            return displayed.length;
          });
        });
        assert.deepEqual(grids,[80,107]);
      }
      await page.locator('#jump').selectOption('grid202');
      await page.screenshot({path:path.join(qa,'7-grid-'+width+'.png')});
      for (const id of [929,492,653,962]) {
        const letter=page.locator('.zh .varform[data-sid="'+id+'"]').first();
        await letter.focus();
        await page.keyboard.press('Enter');
        const popup=page.locator('#forms');
        await popup.waitFor({state:'visible'});
        assert.equal(await popup.locator('.current').getAttribute('data-design'),String(id));
        await popup.screenshot({path:path.join(qa,'7-form-'+width+'-'+id+'.png')});
        await page.keyboard.press('Escape');
        await popup.waitFor({state:'hidden'});
      }
    }
    assert.deepEqual(errors,[]);
    console.log('Verified 57 printed forms in both languages, all 187 cells, 3 display modes, 2 widths.');
  } finally {
    await browser.close();
  }
})().catch(e=>{console.error(e);process.exitCode=1;});
