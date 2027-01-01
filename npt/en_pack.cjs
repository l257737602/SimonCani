// Local-only assembly. No dependencies outside Node 24. Reads the validated raw.json.
'use strict';
const fs=require('node:fs'),path=require('node:path'),z=require('node:zlib'),{DatabaseSync}=require('node:sqlite');
const assert=require('node:assert/strict');
const work=path.join(__dirname,'work'),out=path.join(work,'english'),fontName='SimonCani-NPT-Main.otf';
const get=p=>fs.readFileSync(p,'utf8').replace(/^\uFEFF/,'');
const read=n=>JSON.parse(get(n));
const [pages,draw]=read(process.argv[2]);
const figs=read(path.join(out,'inventory.json'));
const db=new DatabaseSync(path.join(work,'pages.sqlite'),{readOnly:true});
const alias={},shapes={};
for(const r of db.prepare('select cp,chart_text,status,sid from decisions where cp is not null').all()){
 const ch=String.fromCodePoint(r.cp);
 if(r.status==='print-variant'&&r.chart_text)alias[ch]=r.chart_text;
 if(r.cp!==32)shapes[ch]=r.sid;
}
db.close();
const src=read(path.join(work,'books.json')).map(b=>'Natural Phonetics & Tonetics (2 pdf)/'+b.file);
const font=fs.readFileSync(path.join(work,fontName));
const css=url=>'@font-face{font-family:"SimonCani NPT Main";src:'+url+' format("opentype")}'+
 'text{font-family:"SimonCani NPT Main",serif;white-space:pre;font-kerning:none;font-variant-ligatures:none;font-feature-settings:"liga" 0,"clig" 0,"calt" 0,"mark" 0,"mkmk" 0;direction:ltr;unicode-bidi:bidi-override}'+
 'text.ar{font-family:Arial,sans-serif}.bd{font-weight:bold}.it{font-style:italic}';
const shared=css('local("SimonCani NPT Main"),url("../'+fontName+'")');
const full=css('url(data:font/otf;base64,'+font.toString('base64')+')');
const xml=s=>s.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
const svg=(title,v,body)=>'<svg xmlns="http://www.w3.org/2000/svg" viewBox="'+v.join(' ')+'" width="'+v[2]+'pt" height="'+v[3]+'pt" xml:space="preserve"><title>'+xml(title)+'</title><style>'+shared+'</style>'+body+'</svg>';
const starts=new Map();
for(const vol of ['First','Main','22']){
 for(const line of get(path.join(work,'NPT-'+vol+'.tsv')).split(/\r?\n/)){
  const [page,,,mark]=line.split('\t',4),k=vol+'/'+page;
  if(/^\d+$/.test(page)&&mark&&!starts.has(k))starts.set(k,mark);
 }
}
for(const p of pages){p.mark=starts.get(p.vol+'/'+p.q);assert(p.mark)}
const serialized=JSON.stringify({pages,figs,alias,shapes,src}).replaceAll('<','\\u003c');
const tpl=get(path.join(__dirname,'english_editor.html'));
assert.equal(pages.length,361);assert.equal(figs.length,303);assert.equal(Object.keys(draw).length,303);
const result=tpl.replace('@FONT_STYLE@',()=>full).replace('@PAGES@',()=>serialized);
fs.writeFileSync(path.join(out,'NPT-English.html'),result,'utf8');
// Reproducible ZIP, UTF-8 names, no timestamps from the host.
const parts=[],cd=[];let offset=0;
function add(name,raw){
 const key=Buffer.from(name),input=Buffer.isBuffer(raw)?raw:Buffer.from(raw);
 const data=z.deflateRawSync(input,{level:6}),rec=Buffer.alloc(30),dir=Buffer.alloc(46);
 rec.writeUInt32LE(0x04034b50); rec.writeUInt16LE(20,4);rec.writeUInt16LE(0x800,6);rec.writeUInt16LE(8,8);
 rec.writeUInt16LE(((2027-1980)<<9)+34,12);
 rec.writeUInt32LE(z.crc32(input),14);rec.writeUInt32LE(data.length,18);
 rec.writeUInt32LE(input.length,22);rec.writeUInt16LE(key.length,26);
 dir.writeUInt32LE(0x02014b50);dir.writeUInt16LE(20,4);rec.copy(dir,6,4);dir.writeUInt32LE(offset,42);
 cd.push(dir,key);parts.push(rec,key,data);offset+=30+key.length+data.length;
}
add('README.txt','\ufeffNPT · English / E02a\r\n\r\n'+
 '请整包解压。SVG 文件夹按英文母稿书签命名。Pages 文件夹按来源和 PDF 页码命名。图题、页眉与正文可在整页编辑。\r\n'+
 'figures.tsv 记录图名、书签、来源、跨页分块、图内文字、核验状态与中文处理建议。图表与整页共用包内字体。\r\n'+
 '矢量软件或浏览器若不支持相对路径字体，请安装包内 SimonCani-NPT-Main.otf。保留文字对象和逐字坐标，私用码记录原印形。\r\n'+
 '配套 NPT-English.html 可独立离线编辑并导出内嵌字体的 SVG。图线和阴影可以在矢量软件中修改。字体与内容供项目校订使用。\r\n');
add(fontName,font);
add('figures.tsv',fs.readFileSync(path.join(out,'figures.tsv')));
for(const f of figs){
 const [l,b,r,t]=f.box;assert(Object.hasOwn(draw,f.id));
 add('SVG/'+f.id+'.svg',svg(f.label+' · '+f.caption,[l,842-t,r-l,t-b],draw[f.id]));
}
for(const p of pages)add('Pages/'+p.id+'.svg',svg(p.id+' · '+p.printed,[0,0,595,842],p.body));
const end=Buffer.alloc(22),index=Buffer.concat(cd);
end.writeUInt32LE(0x06054b50);end.writeUInt16LE(cd.length/2,8);end.writeUInt16LE(cd.length/2,10);
end.writeUInt32LE(index.length,12);end.writeUInt32LE(offset,16);
fs.writeFileSync(path.join(out,'NPT-English-Figures.zip'),Buffer.concat([...parts,index,end]));
console.log(pages.length,'pages,',figs.length,'figures,',Buffer.byteLength(result),'HTML bytes,',offset+index.length+22,'zip bytes');
