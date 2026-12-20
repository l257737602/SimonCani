// Test the same embedded data, filters and links as the local proof.
const fs = require('node:fs'), path = require('node:path'), assert = require('node:assert/strict');
function verify(name,checks){
    const html=fs.readFileSync(path.join(__dirname,'work',name+'.html'),'utf8');
    assert.ok(!html.includes('@@'));
    const script=html.split('<script>')[1].split('</script>')[0];
    function element(){
        return {value:'',children:[],add(){},scrollIntoView(){},appendChild(e){this.children.push(e)}}
    }
    const nodes={},dom={getElementById(id){return nodes[id]??=element()},createElement:element};
    const common=String.raw`
        const expect=(k,q,n)=>{select(k,q);assert.equal(matches.length,n,k+' '+q)};
        assert.ok(list.innerHTML.includes('data:image/'));
        $('next').onclick();assert.equal(page,1);$('prev').onclick();assert.equal(page,0);
    `;
    new Function('document','Option','location','assert',script+'\n'+common+checks)(dom,element,{hash:''},assert);
}
verify('scope',String.raw`
    expect('','',799);
    assert.equal(new Set(matches.map(r=>r.id)).size,799);
    assert.ok(matches.every(r=>r.clip.startsWith('UklGR')));
    assert.equal(matches.reduce((a,b)=>a+b.n,0),243604);
    assert.equal(matches.reduce((a,b)=>a+b.slots,0),3394);
    expect('add','',365);
    assert.equal(matches.reduce((a,b)=>a+b.n,0),43053);
    expect('examples','',40);
    assert.equal(matches.reduce((a,b)=>a+b.n,0),257);
    expect('outside','',434);expect('table','',258);expect('public','',23);expect('','ss05',7);expect('italic','',26);
    expect('','§7.40',17);assert.equal(matches.flatMap(r=>r.pairs).length,18);
    expect('','#1405',1);assert.deepEqual(matches[0].pairs.map(a=>a[0]),[495,799]);
    expect('','图 4.4',10);expect('','§7.39',5);
    expect('','U+00ED',1);
    assert.deepEqual([matches[0].id,matches[0].raw,matches[0].seq],[321,'ì',2952]);
    expect('','#205',1);assert.ok(list.innerHTML.includes('romance.html#23-001'));
    $('reset').onclick();assert.equal(matches.length,799);
`);
verify('romance',String.raw`
    expect('','',181);
    const keys=new Set(),ids=new Set();
    for(const r of matches){
        for(const [col,n,src,font,marks] of r[2]){
            assert.ok(src.startsWith('iVBOR')&&font.startsWith('iVBOR')&&src!==font);
            for(const [s,c,q] of marks){
                assert.ok(c>0);const key=r[1]+'/'+q;
                assert.ok(!keys.has(key));keys.add(key);ids.add(s)
            }
        }
    }
    assert.equal(keys.size,1468);assert.equal(ids.size,424);
    expect('23','',80);assert.equal(matches.flatMap(allMarks).length,542);
    expect('24','',101);assert.equal(matches.flatMap(allMarks).length,926);
    expect('tail','',5);expect('carry','',6);expect('cross','',1);
    assert.equal(matches[0][0],'24-068');
    assert.deepEqual(matches[0][2].map(line=>line.slice(0,2)),[[2,36],[3,1]]);
    assert.equal(allMarks(matches[0]).length,24);
    expect('','1858',1);expect('','24-068',1);expect('','#1154',1);expect('','U+F00CD',DB.rows.filter(r=>allMarks(r).some(m=>m[0]===205)).length);
`);
console.log('799 forms, 181 comparison entries, 6 continuations and 1,468 unique paints OK');
