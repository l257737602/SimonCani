// Check embedded fonts with the browser offline, including hidden notes and captions.
const {chromium}=require('playwright');
const path=require('node:path');
const fs=require('node:fs');
const assert=require('node:assert/strict');
const {pathToFileURL}=require('node:url');
const {createHash}=require('node:crypto');

(async()=>{
  const work=process.argv[2]||path.join(__dirname,'work');
  const qa=path.join(__dirname,'work','qa','font-1805');
  fs.mkdirSync(qa,{recursive:true});
  const paths=fs.readdirSync(work).filter(n=>/^NPT-ZH.*\.html$/.test(n));
  assert.ok(paths.length);
  const browser=await chromium.launch({channel:'chrome',headless:true});
  try{
    for(const file of paths){
      const doc=fs.readFileSync(path.join(work,file),'utf8');
      const data=doc.match(/font-family:ChillRoundM;src:url\(data:font\/otf;base64,([A-Za-z0-9+/=]+)\)/);
      assert.ok(data,file);
      assert.equal(createHash('sha256').update(Buffer.from(data[1],'base64')).digest('hex'),
                   '2c8da065414e3cab951744f15c25b17a9ab4ae93e48def22004bc917550d1219');
      const page=await browser.newPage({viewport:{width:1240,height:870},offline:true});
      const errors=[];
      page.on('pageerror',e=>errors.push(e.message));
      await page.goto(pathToFileURL(path.resolve(work,file)).href,{timeout:120000});
      const result=await page.evaluate(async()=>{
        await document.fonts.ready;
        if(!(await document.fonts.load('18px ChillRoundM','译文')).length)throw Error('No Chinese webfont');
        if(!(await document.fonts.load('18px SimonProof')).length)throw Error('No phonetic webfont');
        const walker=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT);
        const used=new Set(), errors=[];
        let chars=0;
        for(let t=walker.nextNode();t;t=walker.nextNode()){
          if(t.parentNode.closest('script,style'))continue;
          const cn=t.textContent.match(/[\u2e80-\u303f\u31c0-\u31ef\u3400-\u9fff\uf900-\ufaff\ufe10-\ufe1f\ufe30-\ufe4f\uff01-\uff60\u{20000}-\u{323af}]/gu);
          if(!cn)continue;
          cn.forEach(c=>used.add(c));
          chars+=cn.length;
          const face=getComputedStyle(t.parentNode).fontFamily;
          if(!face.includes('ChillRoundM'))errors.push([t.parentNode.tagName,t.textContent.slice(0,14),face]);
        }
        const test=document.createElement('div');
        test.className='zh';
        test.id='font-check';
        test.textContent=[...used].join('');
        document.body.appendChild(test);
        await document.fonts.ready;
        return {chars,errors:errors.slice(0,5),distinct:used.size};
      });
      assert.deepEqual(result.errors,[],file+JSON.stringify(result.errors));
      const session=await page.context().newCDPSession(page);
      await session.send('DOM.enable');
      await session.send('CSS.enable');
      const {root}=await session.send('DOM.getDocument');
      const {nodeId}=await session.send('DOM.querySelector',{nodeId:root.nodeId,selector:'#font-check'});
      const {fonts}=await session.send('CSS.getPlatformFontsForNode',{nodeId});
      assert.ok(fonts.length>0&&fonts.every(f=>f.isCustomFont&&f.postScriptName==='ChillRoundM'),JSON.stringify(fonts));
      await page.evaluate(()=>document.getElementById('font-check').remove());
      for(const width of [1240,390]){
        await page.setViewportSize({width,height:870});
        const over=await page.evaluate(()=>document.documentElement.scrollWidth-innerWidth);
        assert.ok(over<2,file+' '+width+' '+over);
        if(['NPT-ZH-10.html','NPT-ZH-0-6.html','NPT-ZH.html'].includes(file))
          await page.screenshot({path:path.join(qa,file.slice(0,-5)+'-'+width+'.png')});
      }
      assert.deepEqual(errors,[]);
      console.log(file,result.chars,result.distinct,'ChillRoundM');
      await page.close();
    }
  } finally {await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
