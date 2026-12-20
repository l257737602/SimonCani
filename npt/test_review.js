// Offline smoke test for the generated catalogue, using only Node's standard library.
const fs=require('node:fs'),path=require('node:path'),assert=require('node:assert/strict');
const html=fs.readFileSync(path.join(__dirname,'work','review.html'),'utf8');
const script=html.split('<script>')[1].split('</script>')[0];
function element(){
 return {children:[],value:'',dataset:{},appendChild(e){this.children.push(e)},
         classList:{toggle(){}},replaceChildren(){this.children=[]},add(){},
         querySelector(){return {}},querySelectorAll(){return []}}
}
const nodes={},dom={getElementById(k){return nodes[k]??=element()},createElement:element};
const verify=String.raw`
assert.equal(crops.length,10906);
assert.equal(DB.rows.length,3160);
assert.equal(matches.length,5);
assert.ok($('cards').children[0].innerHTML.includes('U+F014D'));
const test=(key,n,sum)=>{
  let button=$('quick').children.find(e=>e.dataset.key===key);button.onclick();
  assert.equal(matches.length,n,key);
  if(sum)assert.equal(matches.reduce((acc,m)=>acc+m.n,0),sum,key);
  for (const m of matches)assert.ok(crops[m.ids[0]].startsWith("UklGR"));
};
test('Ç',18,857);test('#333',1,90);test('8.3',60);test('10.1',574);test('12.3',33);test('',3160,874279);
$('mode').value='finish';$('mode').onchange();assert.equal(matches.length,93);
assert.equal(matches.reduce((acc,m)=>acc+m.n,0),171);
assert.ok(DB.rows.every(r=>r.f!=='PDF'));
$('mode').value='scope';$('mode').onchange();assert.equal(matches.length,365);
assert.equal(matches.reduce((acc,m)=>acc+m.n,0),43053);
$('mode').value='print';$('mode').onchange();assert.equal(matches.length,346);
assert.equal(matches.reduce((a,m)=>a+m.n,0),200347);
$('mode').value='outside';$('mode').onchange();assert.equal(matches.length,88);
assert.ok(matches.every(({r})=>r.t.length===1&&r.c===null&&r.refs.some(t=>t.includes('Arial'))));
assert.equal(matches.reduce((a,m)=>a+m.n,0),204);
assert.ok($('cards').children[0].innerHTML.includes('SimonCani-Cover.docx'));
$('mode').value='main';$('mode').onchange();assert.equal(matches.length,3072);
$('q').value='#2139';$('q').oninput();assert.equal(matches.length,1);
assert.ok($('cards').children[0].innerHTML.includes('scripts.html#MAIN-86-3072'));
assert.ok($('cards').children[0].innerHTML.includes('复制候选'));
$('q').value='#299';$('q').oninput();assert.equal(matches[0].r.t,'Wi');
assert.ok($('cards').children[0].innerHTML.includes('ss15'));
$('q').value='U+2013';$('q').oninput();
assert.equal(matches.length,1);assert.equal(matches[0].r.i,244);assert.equal(matches[0].n,755);
$('q').value='';$('q').oninput();
$('mode').value='';$('ch').value='10';$('ch').onchange();assert.equal(matches.length,1658);
$('ch').value='';$('q').value='0xC7';$('q').oninput();assert.ok(matches.length>=18);
$('q').value='U+203A';$('q').oninput();assert.ok(matches.some(m=>m.r.i===201));
console.log('review filters, links, demo and counts OK');
`;
new Function('document','Option','assert',script+'\n'+verify)(dom,element,assert);
