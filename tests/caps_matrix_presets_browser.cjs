const {chromium}=require('playwright');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path');
const root=path.resolve(process.env.XY_SITE_ROOT||'prototype');
(async()=>{
 const browser=await chromium.launch({channel:'chrome'});
 try{
  const page=await browser.newPage({viewport:{width:390,height:844}});
  const errors=[];page.on('pageerror',error=>errors.push(error.message));
  await page.route('**/*',r=>{
   const u=new URL(r.request().url());
   if(u.hostname!=='localhost'||!u.pathname.startsWith('/Word-to-Table/'))return r.abort();
   const f=path.resolve(root,decodeURIComponent(u.pathname.slice('/Word-to-Table/'.length))||'index.html');
   return f.startsWith(root+path.sep)&&fs.existsSync(f)&&fs.statSync(f).isFile()?r.fulfill({body:fs.readFileSync(f),
    contentType:f.endsWith('.js')?'application/javascript':f.endsWith('.css')?'text/css':'text/html'}):r.fulfill({status:404});
  });
  await page.goto('http://localhost/Word-to-Table/');
  await page.getByRole('button',{name:'Docx to CAPS conversion'}).click();
  const form=page.locator('#caps-map-form');
  const field=name=>form.locator('[name="'+name+'"]');
  const bar=form.getByRole('group',{name:'Recommended presets'});
  const states=[
   ['DN columns','matrix','suffixWidth','mescColumn'],
   ['Run × branch','pair','runColumn','maxColumn'],
   ['Branch + run range','range','runSizes','runColumn'],
   ['Bolts: variant column','bolt','variantColumn','contextColumn'],
   ['Bolts: variant heading','bolt','contextColumn','variantColumn'],
   ['Thermowell lengths','thermowell','stemLengthColumn','variantColumn'],
   ['Assembly uses','assembly','useQuantityColumn','stemLengthColumn'],
  ];
  assert.equal(await bar.locator('button.matrix-preset').count(),states.length);
  assert.equal(await bar.locator('svg[aria-hidden="true"]').count(),states.length);
  assert.equal(await field('profile').inputValue(),'');
  await field('profile').selectOption('caps-30');
  await field('firstRow').fill('12');await field('family').fill('EXPLICIT');
  await field('marker').fill('N/A');
  for(const [name,mode,shown,hidden] of states){
   const button=bar.getByRole('button',{name,exact:true});
   await button.focus();await page.keyboard.press('Enter');
   assert.equal(await button.getAttribute('aria-pressed'),'true',name);
   assert.equal(await bar.locator('[aria-pressed="true"]').count(),1,name);
   assert.equal(await field('sourceMode').inputValue(),mode,name);
   assert.equal(await field(shown).isEnabled(),true,name);
   assert.equal(await field(hidden).isDisabled(),true,name);
   assert.equal(await field(shown).inputValue(),'',name+' does not guess inputs');
  }
  assert.equal(await field('profile').inputValue(),'caps-30');
  assert.equal(await field('firstRow').inputValue(),'12');
  assert.equal(await field('family').inputValue(),'EXPLICIT');
  assert.equal(await field('marker').inputValue(),'N/A');
  await field('sourceMode').selectOption('pair');
  assert.equal(await bar.getByRole('button',{name:'Run × branch'}).getAttribute('aria-pressed'),'true');
  const bounds=await bar.boundingBox();
  assert.ok(bounds.x+bounds.width<=391,'preset frame fits 390 px');
  assert.equal(await form.evaluate(f=>f.querySelector('legend').textContent),'Piping class profile (optional)');
  const fixture=await page.evaluate(async()=>{
   const zip=new JSZip(), cell=s=>'<w:tc><w:p><w:r><w:t>'+s+'</w:t></w:r></w:p></w:tc>';
   const row=(...values)=>'<w:tr>'+values.map(cell).join('')+'</w:tr>';
   const table=(...rows)=>'<w:tbl>'+rows.join('')+'</w:tbl>';
   const doc=table(row('Full MESC','Run DN','Branch DN','Family','Component'),
       row('0123456789','100','50','REDUCER','Concentric'),row('N/A','100','40','REDUCER','Concentric'),
       row('bad','100','32','REDUCER','Concentric'),row('1123456789','80','25','REDUCER','Concentric'))+
    table(row('Family: PIPE'),row('Component','MESC prefix','25','40'),row('PIPE','0123456','031','071'))+
    table(row('Run DN series: 25, 40, 50'),row('Weldolet','Component'),row('MESC','Branch DN','Min run DN','Max run DN'),row('1234567890','15','25','50'))+
    table(row('MESC','Pipe DN','Bolt variant'),row('1234567890','50','A'))+
    table(row('Bolt variant: B'),row('MESC','Pipe DN'),row('1234567890','50'))+
    table(row('Thermowell DN 40'),row('Length (mm)','MESC number'),row('60','1234567890'))+
    table(row('Assembly components'),row('Component','MESC number','Quantity'),row('Stud bolt','1234567890','2'));
   zip.file('word/document.xml','<w:document xmlns:w="'+XYInventory.W+'"><w:body>'+doc+'</w:body></w:document>');
   return zip.generateAsync({type:'base64'});
  });
  await page.locator('#fileInput').setInputFiles({name:'presets.docx',mimeType:'application/octet-stream',buffer:Buffer.from(fixture,'base64')});
  await page.locator('#word-preserve-run').click();
  await page.waitForFunction(()=>!document.getElementById('conversion-continue').disabled);
  await page.locator('#conversion-continue').click();
  await page.waitForFunction(()=>document.getElementById('caps-map-table').options.length===8);
  const btn=label=>bar.getByRole('button',{name:label,exact:true});
  const tbl=page.locator('#caps-map-table');
  const convert=async()=>{
   await form.getByRole('button',{name:'Convert this section to CAPS'}).click();
   await page.waitForFunction(()=>!!CapsMappingUI.get());
   return page.evaluate(()=>CapsMappingUI.get());
  };
  // A click without a physical table selects the sole matching explicit section.
  await btn('Run × branch').click();
  assert.equal(await tbl.evaluate(x=>x.selectedIndex),1);
  for(const [name,want] of Object.entries({firstRow:'2',lastRow:'5',mescColumn:'1',runColumn:'2',branchColumn:'3',
      familyColumn:'4',componentColumn:'5',marker:'N/A',profile:'caps-30'}))assert.equal(await field(name).inputValue(),want,name);
  let v=await convert();
  assert.deepEqual(v.records.map(r=>[r.mesc,r.dn,r.branchDn,r.family,r.component]),
    [['0123456789',100,50,'REDUCER','Concentric'],['1123456789',80,25,'REDUCER','Concentric']]);
  assert.equal(v.issues.length,1);assert.equal(v.exclusions.length,1);
  assert.match(v.presetEvidence.evidence,/headings in row 1/);
  const partial=[
   ['DN columns',2,{suffixWidth:'3',firstSizeColumn:'3',lastSizeColumn:'4',family:'PIPE'},2],
   ['Branch + run range',3,{runSizes:'25, 40, 50',minColumn:'3',maxColumn:'4',componentHeaderRow:'2'},3],
   ['Bolts: variant column',4,{variantColumn:'3',pipeColumn:'2'},1],
   ['Bolts: variant heading',5,{contextColumn:'1',pipeColumn:'2'},1],
   ['Thermowell lengths',6,{stemHeaderRow:'2',stemLengthColumn:'1'},1],
   ['Assembly uses',7,{useQuantityColumn:'3',componentColumn:'1'},0]
  ];
  for(const [name,index,expect,count] of partial){
   await tbl.selectOption({index:0});await btn(name).click();
   assert.equal(await tbl.evaluate(x=>x.selectedIndex),index,name);
   for(const [key,want] of Object.entries(expect))assert.equal(await field(key).inputValue(),want,name+' '+key);
   v=await convert();assert.equal(v.records.length,count,name);
   if(index===7)assert.equal(v.assemblyUses.length,1);
  }
  const revision=await page.evaluate(()=>WordPreservationUI.get().report.revision);
  const pack={schema:'caps-selection-set/v1',layout:'caps-28',sourceSha:revision,plans:[
    {tableIndex:1,mode:'pair',firstRow:2,lastRow:2,mescColumn:1,runColumn:2,branchColumn:3,componentColumn:5,family:'REDUCER',marker:'N/A'},
    {tableIndex:1,mode:'pair',firstRow:5,lastRow:5,mescColumn:1,runColumn:2,branchColumn:3,componentColumn:5,family:'REDUCER',marker:'N/A'}
  ]};
  const selectFile=async data=>page.locator('#caps-preset-file').setInputFiles({name:'rules.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(data))});
  await selectFile({...pack,sourceSha:'wrong'});
  await page.getByText('Saved preset mappings must match this exact Word revision', {exact:false}).waitFor();
  await selectFile(pack);
  await page.getByText('2 exact-source presets loaded', {exact:false}).waitFor();
  await tbl.selectOption({index:0});await btn('Run × branch').click();
  const picker=page.locator('#caps-preset-section');
  assert.equal(await picker.isVisible(),true);
  assert.equal(await field('firstRow').inputValue(),'');
  await picker.selectOption('2');
  assert.equal(await field('profile').inputValue(),'caps-28');
  v=await convert();assert.deepEqual(v.records.map(r=>r.mesc),['1123456789']);
  assert.match(v.presetEvidence.evidence,/Saved mapping/);
  await field('firstRow').fill('4');
  assert.equal(await page.locator('#caps-map-evidence').isDisabled(),true);
  assert.deepEqual(errors,[]);

  console.log('Seven presets verified at 390 px: icon, keyboard, selected state, correct fields, blank state, exact-source refill, conflict and ambiguity handling, and conversion outputs.');
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
