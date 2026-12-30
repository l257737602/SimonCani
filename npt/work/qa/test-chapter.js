const path=require('node:path'),assert=require('node:assert/strict'),fs=require('node:fs');
const {pathToFileURL}=require('node:url');
const {chromium}=require('playwright');
(async()=>{
 const browser=await chromium.launch({channel:'chrome',headless:true});
 try{
 const [stem,keyword]=process.argv.slice(2);
 const work=path.resolve('npt','work');
 const file=path.join(work,stem+'.html');
 const page=await browser.newPage({viewport:{width:1320,height:920}});
 const errors=[];
 page.on('pageerror',e=>errors.push(String(e)));
 await page.route(/https?:\/\//, route=>route.abort());
 await page.goto(pathToFileURL(file).href);
 const stats=await page.evaluate(async()=>{
  await document.fonts.load('18px SimonProof');
  await document.fonts.ready;
  const buttons=[...document.querySelectorAll('[data-page]')];
  const links=[];
  const navigate=document.getElementById('jump');
  const options=[...navigate.options].filter(o=>o.value);
  for(const o of options){
    navigate.value=o.value;
    navigate.dispatchEvent(new Event('change'));
    if(location.hash!=='#'+o.value||navigate.selectedIndex!==0)throw Error(o.text);
  }
  for(const b of buttons){
    b.click();
    const pic=document.querySelector('#facsimile img:not([hidden])');
    if(!document.querySelector('dialog').open||pic.id!=='p'+b.dataset.page||!document.getElementById('ref').textContent.includes(b.dataset.ref))throw Error(b.dataset.ref);
    await pic.decode();
    if(pic.naturalWidth<1000)throw Error('image width '+pic.naturalWidth);
    const jump=document.getElementById('toSource').getAttribute('href');
    if(jump!==b.dataset.url)throw Error(jump);
    links.push(jump);
    document.getElementById('zoom').click();
    if(!document.getElementById('facsimile').classList.contains('wide'))throw Error('zoom');
    document.getElementById('dismiss').click();
  }
  return {links,options:options.length,marks:document.querySelectorAll('.phon').length,pages:document.querySelectorAll('#facsimile img').length,font:document.fonts.check('18px SimonProof')};
 });
 const targets=new Map();
 for(const url of stats.links){
   const [f,mark]=url.split('#');
   if(!targets.has(f))targets.set(f,fs.readFileSync(path.join(work,f),'utf8'));
   assert.ok(targets.get(f).includes('"k":"'+mark+'"'),mark);
 }
 console.log(stem,stats.links.length,'links',stats.options,'jumps',stats.marks,'groups',stats.pages,'pages',stats.font,'font');
 for(const width of [1320,390]){
   await page.setViewportSize({width,height:920});
   for(const mode of ['zh','en','both']){
     await page.locator('[data-view='+mode+']').click();
     const ok=await page.evaluate(m=>{
       const visible=s=>getComputedStyle(document.querySelector(s)).display!=='none';
       return visible('.en')===(m!=='zh')&&visible('.zh')===(m!=='en')&&document.documentElement.scrollWidth<=innerWidth+1;
     },mode);
     assert.ok(ok,'mode '+mode+' at '+width);
   }
   await page.locator('#filter').fill(keyword);
   assert.ok(await page.locator('#terms tbody tr:not([hidden])').count()>0);
   await page.locator('#filter').fill('');
   await page.locator('#jump').selectOption({index:width===1320?10:1});
   await page.screenshot({path:path.join(work,'qa',stem+'-web'+width+'.png')});
 }
 assert.deepEqual(errors,[]);
 }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1})
