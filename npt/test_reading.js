// Smoke-test the actual offline table and filter code without a browser.
const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path');
const file=fs.readFileSync(path.join(__dirname,'work','reading.html'),'utf8');
const htmlRows=[...file.matchAll(/<tr id="r(\d+)" data-ref="([^"]+)" data-kind="([^"]+)" data-shapes="([^"]+)">([\s\S]*?)<\/tr>/g)];
const table=htmlRows.map(([,id,ref,kind,shapes,body])=>{
    assert.ok(body.includes('data:image/png;base64,iVBOR'));
    return {id,dataset:{ref,kind,shapes},textContent:body.replace(/<[^>]+>/g,' ')}
});
assert.equal(table.length,8294);
assert.equal(new Set(table.map(x=>x.id)).size,table.length);
const controls={},dom={getElementById(id){return controls[id]??={value:'',add(){}}},querySelectorAll(sel){
    assert.equal(sel,'tbody tr');return table;
}};
const script=file.split('<script>')[1].split('</script>')[0];
new Function('document','Option',script)(dom,function Option(){});
function count(){return table.filter(t=>!t.hidden).length}
function query(v){controls.query.value=v;controls.query.oninput()}
assert.equal(count(),8294);
for(const [name,n] of [['chapters',46],['cells',24],['generic',149],['clicks',104],['principal',33],['tunes',30],['para',59]]){
    controls[name].onclick();assert.equal(count(),n,name);
}
controls.reset.onclick();query('#1476');assert.equal(count(),1);
assert.match(table.find(r=>!r.hidden).textContent,/U\+0079 U\+0307/);
controls.cedilla.onclick();assert.equal(count(),10);
controls.chapters.onclick();query('dlig=1');assert.equal(count(),46);
assert.equal(htmlRows.filter(r=>r[5].includes('class="font abbrev">Ch</div>')).length,46);
controls.reset.onclick();query('#333');assert.equal(count(),46);
controls.principal.onclick();query('#2960');assert.equal(count(),1);
controls.reset.onclick();controls.section.value='11.5';controls.section.oninput();assert.equal(count(),69);
controls.cells.onclick();query('假声');assert.equal(count(),2);
controls.variants.onclick();assert.equal(count(),10);
controls.pending.onclick();assert.equal(count(),244);
const split=table.find(r=>r.id==='2842');assert.ok(!split.hidden && split.textContent.includes('保留行末短横'));
assert.equal(htmlRows.filter(r=>r[5].includes('alt="按原页坐标复排"')).length,244);
controls.alphabets.onclick();assert.equal(count(),36);
controls.phones.onclick();assert.equal(count(),158);
controls.nasals.onclick();assert.equal(count(),14);
query("标题列 23");assert.equal(count(),56);
controls.stops.onclick();assert.equal(count(),64);
query("图与正文双括号内的另写相同");assert.equal(count(),36);
controls.stops.onclick();
controls.section.value='10.3.2';controls.section.oninput();assert.equal(count(),6);
controls.dots.onclick();assert.equal(count(),15);
controls.section.value='§10.3.4';controls.section.oninput();assert.equal(count(),15);
controls.reset.onclick();query('#2231');assert.equal(count(),3);
controls.detail.onclick();assert.equal(count(),44);
controls.signs.onclick();assert.equal(count(),106);
controls.appendix.onclick();assert.equal(count(),891);
controls.section.value='10.9.13';controls.section.oninput();assert.equal(count(),90);
query('ss01=1');assert.equal(count(),30);
controls.reset.onclick();query('#2748');assert.equal(count(),2);
controls.reset.onclick();query('#2719');assert.equal(count(),1);
controls.chart.onclick();assert.equal(count(),603);
query('跨清浊行');assert.equal(count(),2);
controls.reset.onclick();query('#477');
let uses=table.filter(t=>!t.hidden&&t.dataset.ref==='§9.30');
assert.ok(uses.some(t=>t.textContent.includes('flap')));
assert.ok(uses.some(t=>t.textContent.includes('trill')));
controls.reset.onclick();query('跨 PDF');assert.equal(count(),2);
controls.issues.onclick();assert.equal(count(),4);
controls.between.onclick();assert.equal(count(),43);
controls.reset.onclick();query('#919');assert.equal(count(),2);
let samples=table.filter(t=>!t.hidden);
assert.ok(samples.some(t=>t.dataset.ref==='§7.28'&&t.textContent.includes('U+1DC9')));
assert.ok(samples.some(t=>t.dataset.ref==='7.1'&&t.textContent.includes('U+1DC8')));
query('#873');assert.equal(count(),3);
assert.ok(table.some(t=>!t.hidden&&t.textContent.includes('U+0334')));
assert.ok(table.some(t=>!t.hidden&&t.textContent.includes('U+0303')));
query('ss01=1');assert.equal(count(),126);
controls.section.value='8.21';controls.section.oninput();assert.equal(count(),30);
query('#0');assert.equal(count(),0);assert.equal(controls.empty.hidden,false);
controls.reset.onclick();assert.equal(count(),8294);
console.log('Reading proof images, anchors, filters and ambiguous cases OK');

const paired=fs.readFileSync(path.join(__dirname,'work','stops.html'),'utf8');
const entries=[...paired.matchAll(/<article id="([^"]+)" data-sec="([^"]+)" data-status="([^"]+)">([\s\S]+?)<\/article>/g)].map(([,id,sec,status,content])=>{
    assert.equal((content.match(/data:image\/png;base64,iVBOR/g)||[]).length,2);
    for(const [,target] of content.matchAll(/href="reading.html#r(\d+)"/g))
        assert.ok(table.some(t=>t.id===target));
    return {id,dataset:{sec,status},textContent:content.replace(/<[^>]+>/g,' ')};
});
assert.equal(entries.length,192);
assert.equal(new Set(entries.map(t=>t.id)).size,192);
const buttons={},pairDoc={getElementById(id){return buttons[id]??={value:''}},querySelectorAll(sel){
    assert.equal(sel,'article');return entries;
}};
new Function('document',paired.split('<script>')[1].split('</script>')[0])(pairDoc);
function total(){return entries.filter(t=>!t.hidden).length}
for(const [status,n] of [['待核',6],['另写',6],['主符号',180]]){
    buttons.status.value=status;buttons.status.oninput();assert.equal(total(),n);
}
buttons.reset.onclick();buttons.section.value='10.3.4';buttons.section.oninput();assert.equal(total(),8);
buttons.reset.onclick();buttons.q.value='#2231';buttons.q.oninput();assert.equal(total(),2);
buttons.q.value='U+F08B7';buttons.q.oninput();assert.equal(total(),2);
buttons.reset.onclick();assert.equal(total(),192);
console.log('Paired lists, plate images and links OK');

// Later series use local list positions. The figures repeat numbers, so
// neither side's printed number can be used as the key.
const detailPage=fs.readFileSync(path.join(__dirname,'work','details.html'),'utf8');
const known=new Set(table.map(row=>row.id));
const articles=[...detailPage.matchAll(/<article id="([^"]+)" data-sec="([^"]+)" data-status="([^"]+)">([\s\S]+?)<\/article>/g)].map(([,id,sec,status,content])=>{
    assert.equal((content.match(/data:image\/png;base64,iVBOR/g)||[]).length,2);
    const targets=[...content.matchAll(/href="reading.html#r(\d+)"/g)];
    assert.ok(targets.length >= (status==='共用图'?2:4));
    for(const [,target] of targets)assert.ok(known.has(target));
    return {id,dataset:{sec,status},textContent:content.replace(/<[^>]+>/g,' ')};
});
assert.equal(articles.length,351);
assert.equal(new Set(articles.map(t=>t.id)).size,351);
assert.ok(!detailPage.includes('@@'));
const inputs={},detailDoc={getElementById(id){return inputs[id]??={value:''}},querySelectorAll(sel){
    assert.equal(sel,'article');return articles;
}};
new Function('document',detailPage.split('<script>')[1].split('</script>')[0])(detailDoc);
function visible(){return articles.filter(t=>!t.hidden)}
for(const [status,n] of [['待核',11],['另写',6],['简记',2],['共用图',5],['主符号',327]]){
    inputs.status.value=status;inputs.status.oninput();assert.equal(visible().length,n);
}
inputs.reset.onclick();inputs.section.value='10.5.4';inputs.section.oninput();assert.equal(visible().length,20);
inputs.reset.onclick();inputs.section.value='10.6.2';inputs.section.oninput();assert.equal(visible().length,44);
inputs.reset.onclick();inputs.status.value='待核';inputs.q.value='#2505';inputs.q.oninput();
assert.deepEqual(visible().map(r=>r.id),['d10.5.2-3']);
assert.match(visible()[0].textContent,/#2504 #2504/);
inputs.reset.onclick();inputs.q.value='#2676';inputs.q.oninput();
assert.deepEqual(visible().map(r=>r.id),['d10.6.7-2','d10.6.7-3']);
console.log('351 paired entries, original labels, cross-links and filters OK');


// Each reference uses the actual page occurrence, including repeated forms
// in the same font object. Test the controls from both generated pages.
function proofCards(filename,re,convert){
    const page=fs.readFileSync(path.join(__dirname,'work',filename),'utf8');
    assert.ok(!page.includes('@@') && page.includes('data:font/otf;base64,'));
    const rows=Array.from(page.matchAll(re),convert);
    const controls={},body={classList:{toggle(k,value){this[k]=value}}};
    const doc={getElementById(id){return controls[id]??={value:'',checked:false}},
        body,querySelectorAll(sel){assert.equal(sel,'article');return rows}};
    new Function('document',page.split('<script>')[1].split('</script>')[0])(doc);
    assert.equal(new Set(rows.map(r=>r.id)).size,rows.length);
    return {rows,controls,body,visible:()=>rows.filter(r=>!r.hidden)};
}
const finished=proofCards('finished.html',/<article id="([^"]+)" data-sid="(\d+)" data-doc="(\d)" data-raw="([^"]*)">([\s\S]*?)<\/article>/g,
    ([,id,sid,doc,raw,body])=>{
        assert.ok(body.includes('data:image/png;base64,iVBOR'));
        assert.ok(body.includes(String.fromCodePoint(0xf0000+Number(sid))));
        const rid=body.match(/reading.html#r(\d+)/);
        if(doc==='1'){
            const record=table.find(r=>r.id===rid[1]);
            assert.equal(record.dataset.shapes,'#'+sid);
            assert.ok(record.textContent.includes('U+'+(0xf0000+Number(sid)).toString(16).toUpperCase()));
        }else assert.ok(!rid);
        return {id,dataset:{sid,doc,raw},textContent:body.replace(/<[^>]+>/g,' ')};
    });
assert.equal(finished.visible().length,171);
assert.equal(new Set(finished.rows.map(r=>r.dataset.sid)).size,93);
const fc=finished.controls;
fc.same.onclick();assert.equal(finished.visible().length,8);
assert.deepEqual([...new Set(finished.visible().map(r=>Number(r.dataset.sid)))],[821,1150,1588]);
fc.book.value='1';fc.book.onchange();assert.equal(finished.visible().length,6);
fc.reset.onclick();
for(const [value,n] of [['#1549',2],['U+F060D',2],['0xED',8],[String.fromCodePoint(0xf060d),2],['#0',0]]){
    fc.find.value=value;fc.find.oninput();assert.equal(finished.visible().length,n,value);
}
assert.equal(fc.none.hidden,false);
fc.reset.onclick();assert.equal(finished.visible().length,171);
const chapter=proofCards('chapter-refs.html',/<article id="([^"]+)" data-doc="(\d)" data-flow="([^"]+)">([\s\S]*?)<\/article>/g,
    ([,id,doc,flow,body])=>{
        assert.equal((body.match(/data:image\/png;base64,iVBOR/g)||[]).length,flow==='同行'?1:2);
        assert.match(body,/<span>Ch<\/span> \d/);
        if(doc==='1')assert.ok(known.has(body.match(/reading.html#r(\d+)/)[1]));
        return {id,dataset:{doc,flow},body};
    });
assert.equal(chapter.visible().length,90);
const cc=chapter.controls;
cc.breaks.onclick();assert.equal(chapter.visible().length,7);
cc.flow.value='跨页';cc.flow.onchange();assert.equal(chapter.visible().length,1);
const [splitRef]=chapter.visible();
assert.equal(splitRef.id,'p1-181-3287');
assert.match(splitRef.body,/<span>Ch<\/span> 13/);assert.match(splitRef.body,/#page=182/);
cc.plain.checked=true;cc.plain.onchange();assert.equal(chapter.body.classList.plain,true);
cc.reset.onclick();
for (const [v,n] of [['0',41],['1',46],['2',3]]){
    cc.book.value=v;cc.book.onchange();assert.equal(chapter.visible().length,n);
}
console.log('All 93 forms, 171 occurrences, 90 chapter references and 7 continuations OK');


// Check the actual copy payloads, including supplementary-plane characters.
const inputsHTML=fs.readFileSync(path.join(__dirname,'work','inputs.html'),'utf8');
const [header,...inputRows]=fs.readFileSync(path.join(__dirname,'input-review.tsv'),'utf8')
    .replace(/^\uFEFF/,'').trimEnd().split(/\r?\n/).map(line=>line.split('\t'));
const reviewed=new Map(inputRows.map(values=>{
    const r=Object.fromEntries(header.map((field,i)=>[field,values[i]]));
    return [r.reading_id,r];
}));
const sampleRows=[...inputsHTML.matchAll(/<tr id="r(\d+)" data-ref="([^"]+)" data-kind="([^"]+)" data-shapes="([^"]+)">([\s\S]*?)<\/tr>/g)];
assert.equal(sampleRows.length,244);
assert.equal(reviewed.size,244);
const compact=sampleRows.map(([,id,ref,kind,shapes,body])=>{
    const r=reviewed.get(id);
    const buttons=[...body.matchAll(/<button data-code="([^"]+)">/g)].map(m=>m[1]);
    assert.deepEqual(buttons,r.features?[r.word_codes,r.input_codes]:[r.word_codes]);
    assert.ok(body.includes('记录 '+id+' · 本批输入'));
    assert.equal(htmlRows.find(m=>m[1]===id)[5],body);
    return {id:'r'+id,dataset:{ref,kind,shapes},textContent:body.replace(/<[^>]+>/g,' ')};
});
const fields={},localDom={getElementById(id){return fields[id]??={value:'',add(){}}},querySelectorAll(){return compact}};
const codec=new Function('document','Option',inputsHTML.split('<script>')[1].split('</script>')[0]+'\nreturn spelling;')(localDom,function Option(){});
for(const r of reviewed.values()){
    assert.equal(codec(r.input_codes),r.input_text);
    assert.equal(codec(r.word_codes),r.word_text);
}
for(const [term,expected] of [['2842',1],['dilution',2],['#755',20],['双点在上',3],['ss06=1',50],['ss07=1',43],['ss08=1',6]]){
    fields.query.value=term;fields.query.oninput();
    assert.equal(compact.filter(r=>!r.hidden).length,expected,term);
}
fields.reset.onclick();assert.ok(compact.every(r=>!r.hidden));
console.log('244 offline examples, recording IDs, 343 copy payloads and filters OK');
