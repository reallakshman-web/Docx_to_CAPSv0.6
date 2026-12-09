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
  assert.equal(await form.isVisible(),false);
  assert.equal(await page.getByRole('button',{name:'Choose DOCX and load tables'}).isVisible(),true);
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
  const file={name:'presets.docx',mimeType:'application/octet-stream',buffer:Buffer.from(fixture,'base64')};
  const choosing=page.waitForEvent('filechooser');
  await page.getByRole('button',{name:'Choose DOCX and load tables'}).click();
  await (await choosing).setFiles(file);
  await page.waitForFunction(()=>document.getElementById('caps-map-table').options.length===8);
  await page.getByText('presets.docx: 7 tables ready.',{exact:false}).waitFor();
  assert.equal(await form.isVisible(),true);
  assert.equal(await bar.locator('button.matrix-preset').count(),states.length);
  assert.equal(await bar.locator('svg[aria-hidden="true"]').count(),states.length);
  const btn=label=>bar.getByRole('button',{name:label,exact:true});
  const tbl=page.locator('#caps-map-table');
  const convert=async()=>{
   await form.getByRole('button',{name:'Convert this section to CAPS'}).click();
   await page.waitForFunction(()=>!!CapsMappingUI.get());
   return page.evaluate(()=>CapsMappingUI.get());
  };
  // A click without a physical table selects the sole matching explicit section.
  await btn('Run × branch').focus();await page.keyboard.press('Enter');
  assert.equal(await page.locator('#caps-matrix-settings').evaluate(x=>x.open),false);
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
   await btn(name).click();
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
  await btn('Run × branch').click();
  const picker=page.locator('#caps-preset-section');
  assert.equal(await picker.isVisible(),true);
  assert.equal(await field('firstRow').inputValue(),'');
  await picker.selectOption('2');
  assert.equal(await field('profile').inputValue(),'caps-28');
  v=await convert();assert.deepEqual(v.records.map(r=>r.mesc),['1123456789']);
  assert.match(v.presetEvidence.evidence,/Saved mapping/);
  await page.locator('#caps-matrix-settings summary').click();
  await field('firstRow').fill('4');
  assert.equal(await page.locator('#caps-map-evidence').isDisabled(),true);
  await page.locator('#fileInput').setInputFiles({...file,name:'replacement.docx'});
  assert.equal(await form.isVisible(),false);
  assert.equal(await page.locator('#caps-map-evidence').isDisabled(),true);
  const split=await page.evaluate(async()=>{
   const zip=new JSZip(), cell=(s,span=1)=>'<w:tc><w:tcPr><w:gridSpan w:val="'+span+'"/></w:tcPr><w:p><w:r><w:t>'+s+'</w:t></w:r></w:p></w:tc>';
   const row=(...items)=>'<w:tr>'+items.map(x=>Array.isArray(x)?cell(...x):cell(x)).join('')+'</w:tr>';
   const table=(...rows)=>'<w:tbl>'+rows.join('')+'</w:tbl>';
   zip.file('word/document.xml','<w:document xmlns:w="'+XYInventory.W+'"><w:body>'+
    table(row(['Pipes',2],['Nominal Diameter (DN)',2]),row('Item Description','MESC','25','40'),
     row('Pipe','0123456','031','-'))+
    table(row('Run','x','Branch','','WELD','FORG'),row('(DN)','','(DN)','','',''),
     row('50','x','25','','1234567890','-'),row('80','x','40','','-','2234567890'))+
    table(row('Thermowell DN 40',''))+table(row('Length (mm)','MESC number'))+
    table(row('60','3234567890'))+
    table(row('Instrument connection DN 40 Fig.NL DN 150-1200',''))+
    table(row('Branch: exact note',''))+
    table(row('Lap joint flange','1','4234567890'),row('Thermowell assembly variant','2','5234567890'),
      row('Broken quantity','unknown','6234567890'))+
    table(row('Instrument connection DN 40 Fig.NS DN 80-100',''))+
    table(row('Other note: not a branch label',''))+
    table(row('Unrelated lookalike','4','7234567890'))+
    '</w:body></w:document>');
   return zip.generateAsync({type:'base64'});
  });
  const pick2=page.waitForEvent('filechooser');
  await page.getByRole('button',{name:'Choose DOCX and load tables'}).click();
  await (await pick2).setFiles({name:'split-headings.docx',mimeType:file.mimeType,buffer:Buffer.from(split,'base64')});
  await page.getByText('split-headings.docx: 11 tables ready.',{exact:false}).waitFor();
  await btn('DN columns').click();
  v=await convert();
  assert.deepEqual(v.records.map(x=>[x.mesc,x.dn,x.family]),[['0123456031',25,'Pipes']]);
  assert.equal(v.exclusions.length,1);
  await btn('Run × branch').click();
  const sections=page.locator('#caps-preset-section');
  assert.equal(await sections.locator('option').count(),3);
  await sections.selectOption('2');
  v=await convert();
  assert.deepEqual(v.records.map(x=>[x.mesc,x.component,x.dn,x.branchDn]),[['2234567890','FORG',80,40]]);
  await btn('Thermowell lengths').click();
  v=await convert();
  assert.deepEqual(v.records.map(x=>[x.mesc,x.dn,x.stemLengthMm]),[['3234567890',40,60]]);
  await btn('Assembly uses').click();
  v=await convert();
  assert.equal(v.records.length,0,'Assembly title DN must not invent a catalog row');
  assert.deepEqual(v.assemblyUses.map(x=>[x.mesc,x.component,x.quantity,x.catalogDn,x.disposition]),[
    ['4234567890','Lap joint flange',1,null,'approved-catalog-required'],
    ['5234567890','Thermowell assembly variant',2,null,'approved-catalog-required']
  ]);
  assert.equal(v.issues.length,1,'Malformed quantity remains in the selected assembly section');
  assert.match(v.issues[0].reason,/quantity/);
  assert.match(v.presetEvidence.evidence,/Native Word assembly/);
  assert.equal(await tbl.evaluate(x=>x.selectedIndex),8,'Do not suggest a numeric lookalike without a Branch note');
  if(process.env.CAPS_NATIVE_ASSEMBLY_DOCX){
   // Local-only real-source replay. No fixture data or output is committed.
   const picked=page.waitForEvent('filechooser');
   await page.getByRole('button',{name:'Choose DOCX and load tables'}).click();
   await (await picked).setFiles(process.env.CAPS_NATIVE_ASSEMBLY_DOCX);
   await page.waitForFunction(()=>document.getElementById('caps-map-table').options.length>100);
   await btn('Assembly uses').click();
   assert.equal(await sections.locator('option').count(),18);
   const actual=await page.evaluate(async()=>{
    const current=WordPreservationUI.get();
    const source=await CapsExplicit.readSource(current.converted.html,current.report);
    const matches=CapsSectionPresets.detect(source,'assembly');
    const previews=matches.map(({rule})=>CapsExplicit.map(source,{...rule,profile:'caps-30'}));
    const uses=previews.flatMap(value=>value.assemblyUses);
    return {suggestions:matches.length,uses:uses.length,rows:previews.flatMap(v=>v.records).length,
      issues:previews.flatMap(v=>v.issues).length,exact:uses.every(x=>x.quantity>0&&x.source.length===4&&
        x.source.every(f=>source.ledger.get(f.id)?.status==='preserved')&&x.disposition==='approved-catalog-required')};
   });
   assert.deepEqual(actual,{suggestions:17,uses:61,rows:0,issues:0,exact:true});
   console.log('Local native assembly replay: 17 blocks, 61 source-backed uses, 0 invented catalog rows.');
  }
  assert.deepEqual(errors,[]);

  console.log('Seven presets verified at 390 px: source-first file picker, compact review, keyboard, exact-source refill, ambiguity, source replacement, and conversion outputs.');
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
