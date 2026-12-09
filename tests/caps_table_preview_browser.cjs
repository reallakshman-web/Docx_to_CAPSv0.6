const {chromium}=require('playwright'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path');
const root=path.resolve(process.env.XY_SITE_ROOT||'prototype');
(async()=>{
 const browser=await chromium.launch({channel:'chrome'});
 try {
  const p=await browser.newPage({viewport:{width:390,height:840}}),errors=[];
  p.on('pageerror',e=>errors.push(e.message));
  await p.route('**/*',r=>{
   const u=new URL(r.request().url()),prefix='/Word-to-Table/';
   if(u.hostname!=='localhost'||!u.pathname.startsWith(prefix))return r.abort();
   const f=path.resolve(root,decodeURIComponent(u.pathname.slice(prefix.length))||'index.html');
   return f.startsWith(root+path.sep)&&fs.existsSync(f)&&fs.statSync(f).isFile()?r.fulfill({body:fs.readFileSync(f),
    contentType:f.endsWith('.js')?'application/javascript':f.endsWith('.css')?'text/css':'text/html'}):r.fulfill({status:404});
  });
  await p.goto('http://localhost/Word-to-Table/');
  await p.getByRole('button',{name:'Docx to CAPS conversion'}).click();
  const panel=p.getByRole('region',{name:'Selected Word table preview'});
  assert.equal(await panel.isVisible(),false);
  const data=await p.evaluate(async()=>{
   const z=new JSZip(),cell=x=>'<w:tc><w:p><w:r><w:t>'+x+'</w:t></w:r></w:p></w:tc>',
     row=(...v)=>'<w:tr>'+v.map(cell).join('')+'</w:tr>',table=(...v)=>'<w:tbl>'+v.join('')+'</w:tbl>';
   const entries=Array.from({length:15},(_,i)=>row('0123456'+String(i+1).padStart(3,'0'),'50','25'));
   z.file('word/document.xml','<w:document xmlns:w="'+XYInventory.W+'"><w:body>'+
    table(row('Description','Notes'),row('Table one','&lt;quoted&gt;'))+
    table(row('Full MESC','Run DN','Branch DN'),...entries)+
    table(row('Full MESC','Run DN','Branch DN'),row('9876540001','80','40'))+'</w:body></w:document>');
   return z.generateAsync({type:'base64'});
  });
  const file={name:'preview.docx',mimeType:'application/octet-stream',buffer:Buffer.from(data,'base64')};
  const choose=p.waitForEvent('filechooser');await p.getByRole('button',{name:'Choose DOCX and load tables'}).click();await(await choose).setFiles(file);
  await p.waitForFunction(()=>!document.getElementById('caps-map-form').hidden);
  const select=p.locator('#caps-map-table');
  await select.selectOption({index:1});
  assert.match(await panel.textContent(),/Table 1/);
  assert.equal(await panel.getByText('<quoted>',{exact:true}).count(),1);
  await select.selectOption({index:0});
  assert.equal(await panel.isVisible(),false);
  await p.getByRole('button',{name:'Run × branch',exact:true}).click();
  assert.equal(await panel.isVisible(),false);
  const section=p.locator('#caps-preset-section');
  await section.selectOption('1');
  assert.match(await panel.textContent(),/Table 2.*Showing rows 1 to 12 of 16.*code column 1/s);
  const codeCell=(row,column)=>panel.locator('[data-preview-row="'+row+'"] [data-preview-column="'+column+'"]');
  assert.equal(await codeCell(1,1).textContent(),'Full MESC');
  assert.match(await codeCell(2,1).getAttribute('class'),/caps-preview-mapped-code/);
  assert.equal(await codeCell(2,1).textContent(),'0123456001');
  assert.equal(await codeCell(2,2).getAttribute('class'),null);
  await panel.getByRole('button',{name:'Next rows'}).click();
  assert.match(await panel.textContent(),/Showing rows 13 to 16 of 16/);
  assert.equal(await codeCell(16,1).textContent(),'0123456015');
  assert.ok(await panel.getByRole('button',{name:'Next rows'}).isDisabled());
  await panel.getByRole('button',{name:'Go to mapped rows'}).click();
  assert.equal(await codeCell(1,1).textContent(),'Full MESC');
  await section.selectOption('2');
  assert.match(await panel.textContent(),/Table 3.*Showing rows 1 to 2 of 2/s);
  assert.equal(await codeCell(2,1).textContent(),'9876540001');
  assert.ok(await panel.getByRole('button',{name:'Previous rows'}).isDisabled());
  const box=await panel.boundingBox();
  assert.ok(box.x>=0&&box.x+box.width<=390.5,JSON.stringify({preview:box,viewport:390}));
  assert.ok(await panel.getByRole('region',{name:'Source table rows'}).evaluate(x=>x.clientWidth<=x.closest('section').clientWidth));
  await p.getByRole('button',{name:'Convert this section to CAPS'}).click();
  await p.waitForFunction(()=>CapsMappingUI.get()?.records.length===1);
  assert.equal(await p.evaluate(()=>CapsMappingUI.get().records[0].mesc),'9876540001');
  await p.locator('#fileInput').setInputFiles({...file,name:'replacement.docx'});
  assert.equal(await panel.isVisible(),false);
  assert.deepEqual(errors,[]);
  console.log('Selected table preview verified: manual and preset selection, exact preserved text, row/column highlighting, paging, mobile containment, and no stale preview.');
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
