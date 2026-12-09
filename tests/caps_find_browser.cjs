const {chromium}=require('playwright'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path');
const root=path.resolve(process.env.XY_SITE_ROOT||'prototype');
(async()=>{
 const browser=await chromium.launch({channel:'chrome'});
 try{
  const page=await browser.newPage({viewport:{width:1366,height:900}});
  const errors=[];page.on('pageerror',e=>errors.push(e.message));
  await page.route('**/*',r=>{
   const u=new URL(r.request().url());
   if(u.hostname!=='localhost'||!u.pathname.startsWith('/Word-to-Table/'))return r.abort();
   const f=path.resolve(root,decodeURIComponent(u.pathname.slice('/Word-to-Table/'.length))||'index.html');
   return f.startsWith(root+path.sep)&&fs.existsSync(f)&&fs.statSync(f).isFile()?r.fulfill({body:fs.readFileSync(f),
     contentType:f.endsWith('.js')?'application/javascript':f.endsWith('.css')?'text/css':'text/html'}):r.fulfill({status:404});
  });
  await page.goto('http://localhost/Word-to-Table/');
  await page.getByRole('button',{name:'Docx to CAPS conversion'}).click();

  const fixture=await page.evaluate(async()=>{
    const zip=new JSZip(),cell=s=>'<w:tc><w:p><w:r><w:t>'+s+'</w:t></w:r></w:p></w:tc>',
      row=(...v)=>'<w:tr>'+v.map(cell).join('')+'</w:tr>',tab=(...v)=>'<w:tbl>'+v.join('')+'</w:tbl>';
    zip.file('word/document.xml','<w:document xmlns:w="'+XYInventory.W+'"><w:body>'+
      tab(row('MESC prefix','25'),row('0123456','031'))+
      tab(row('Valve inventory'),row('0012345678'),row('9001234567899'),...Array.from({length:13},(_,i)=>row('Valve '+(i+1))))+
      '</w:body></w:document>');
    return zip.generateAsync({type:'base64'});
  });
  const open=page.locator('#conversion-open-find'), input=page.locator('#caps-find-query'),
    state=page.locator('#caps-find-state'), result=page.locator('#caps-find-results button'),
    context=page.locator('#caps-find-context'), scope=page.locator('#caps-find-scope');
  const search=async q=>{await input.fill(q);await input.press('Enter');};
  await open.click();
  assert.match(await state.textContent(),/Load a Word document/);
  const load=async(name,bytes)=>{
    const choice=page.waitForEvent('filechooser');
    await page.getByRole('button',{name:'Choose DOCX and load tables'}).click();
    await(await choice).setFiles({name,mimeType:'application/octet-stream',buffer:Buffer.from(bytes,'base64')});
    await page.getByText(name+':',{exact:false}).filter({hasText:'tables ready'}).waitFor();
  };
  await load('Find test.docx',fixture);
  await search('0012345678');
  assert.equal(await result.count(),1);
  await result.first().click();
  assert.match(await context.locator('h5').textContent(),/Table 2.*Row 2.*Column 1/);
  assert.equal(await context.locator('.caps-find-target').textContent(),'0012345678');
  assert.equal(await page.locator('#caps-map-table').inputValue(),'');
  await context.getByRole('button',{name:'Back to result'}).click();
  assert.ok(await result.first().evaluate(el=>document.activeElement===el));

  await search('table 2 row 3');
  await result.first().click();
  assert.match(await context.locator('h5').textContent(),/Table 2.*Row 3/);
  await search('9001234567');assert.equal(await result.count(),0);
  await search('valve');assert.equal(await result.count(),10);
  await page.locator('#caps-find-next').click();assert.match(await state.textContent(),/11[–-]15 of 15 matches/);
  await page.locator('#caps-find-prev').click();assert.match(await state.textContent(),/1[–-]10 of 15 matches/);
  await search('0123456031');assert.equal(await result.count(),0);
  await page.getByRole('button',{name:'DN columns',exact:true}).click();
  await page.locator('#caps-map-convert').click();
  await page.waitForFunction(()=>!!CapsMappingUI.get());
  await scope.selectOption('mapped');await search('0123456031');
  assert.equal(await result.count(),1);
  const mapping=await page.evaluate(()=>JSON.stringify(CapsMappingUI.get().selection));
  await result.first().click();
  assert.equal(await context.locator('.caps-find-target').textContent(),'031');
  assert.equal(await page.evaluate(()=>JSON.stringify(CapsMappingUI.get().selection)),mapping);
  assert.equal(await page.locator('#caps-map-evidence').isDisabled(),false);
  await context.locator('h5').press('Escape');
  assert.equal(await page.locator('#conversion-find').isHidden(),true);
  assert.ok(await open.evaluate(el=>document.activeElement===el));

  await open.click();
  await load('New copy.docx',fixture);
  assert.match(await state.textContent(),/No current CAPS mapping/);
  assert.equal(await result.count(),0);
  assert.deepEqual(errors,[]);
  console.log('CAPS Find: exact leading-zero identifier, digit boundaries, row locator, ranked and paged results, split code from mapping, focus and source invalidation.');
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
