const {chromium}=require('playwright'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path');
const root=path.resolve(process.env.XY_SITE_ROOT||'prototype');
(async()=>{
 const browser=await chromium.launch({channel:'chrome'});
 try{
  const page=await browser.newPage({viewport:{width:390,height:844}});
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
  const source=await page.evaluate(async()=>{
   const zip=new JSZip(), w=XYInventory.W, cell=s=>'<w:tc><w:p><w:r><w:t>'+s+'</w:t></w:r></w:p></w:tc>',
      row=(...v)=>'<w:tr>'+v.map(cell).join('')+'</w:tr>', tab=(...v)=>'<w:tbl>'+v.join('')+'</w:tbl>';
   const metadata=(classId,revision,rating)=>tab(row('Class no.',classId),row('Revision letter',revision),row('ASME rating',rating));
   const matrix=tab(row('MESC prefix','25'),row('0123456','031'));
   const pressure=tab(row('Design pressure','300 bar'),row('Flange rating','Class 600'));
   const base=x=>'<w:document xmlns:w="'+w+'"><w:body>'+x+'</w:body></w:document>';
   zip.file('word/document.xml',base(metadata('T100','L','Class 150')+pressure+matrix));
   return zip.generateAsync({type:'base64'});
  });
  const want=page.waitForEvent('filechooser');
  await page.getByRole('button',{name:'Choose DOCX and load tables'}).click();
  await(await want).setFiles({name:'class.docx',mimeType:'application/octet-stream',buffer:Buffer.from(source,'base64')});
  await page.getByText('Word states Class 150 for piping class T100 (revision L).',{exact:false}).waitFor();
  await page.getByRole('button',{name:'DN columns',exact:true}).click();
  await page.getByRole('button',{name:'Convert this section to CAPS'}).click();
  await page.waitForFunction(()=>!!CapsMappingUI.get());
  const result=await page.evaluate(async()=>{
   const current=CapsMappingUI.get(), {converted,report}=WordPreservationUI.get(), src=await CapsExplicit.readSource(converted.html,report);
   const ref=v=>v.records[0].fields.find(x=>x.column==='Rating'), basic=ref(current);
   const profile={schema:'caps-class/v1',layout:'caps-30',classId:'T100',revision:'L',authority:'Test only',version:'1',caMm:'0',rating:null,caInPlaces:null};
   const same=CapsExplicit.map(src,{...current.plan,classProfile:profile});
   const override=CapsExplicit.map(src,{...current.plan,classProfile:{...profile,rating:'300'}});
   const mismatch=CapsExplicit.map(src,{...current.plan,classProfile:{...profile,revision:'K'}});
   const short=CapsExplicit.map(src,{...current.plan,profile:'caps-28'});
   const zip=await JSZip.loadAsync(await document.getElementById('fileInput').files[0].arrayBuffer());
   const body=await zip.file('word/document.xml').async('string');
   zip.file('word/document.xml',body.replace('</w:body>',body.match(/<w:tbl>.*?<\/w:tbl>/)[0].replace('Class 150','Class 300')+'</w:body>'));
   const mixed=await WordPreservation.convert(await zip.generateAsync({type:'uint8array'}));
   const ambiguous=await CapsExplicit.readSource(mixed.html,await mixed.review());
   return {rating:basic.value,word:basic.sources[0].raw,scope:basic.evidence.scope,same:ref(same).value,
     overridden:ref(override).value,overrideWarning:override.warnings.some(x=>x.includes('overrides')),
     mismatched:ref(mismatch).status,mismatchWarning:mismatch.warnings.some(x=>x.includes('differs')),
     shortRating:short.columns.includes('Rating'),ambiguous:ambiguous.classRating.status,
     irrelevant:current.records[0].fields.find(x=>x.column==='Number of bolts').status};
  });
  assert.deepEqual(result,{rating:150,word:'Class 150',scope:'piping class',same:150,overridden:300,overrideWarning:true,
    mismatched:'profile-value-unresolved',mismatchWarning:true,shortRating:false,ambiguous:'ambiguous',irrelevant:'explicit-source-null'});
  await page.getByRole('button',{name:'Continue to export'}).click();
  const check=page.getByRole('region',{name:'Data check before export'});
  assert.ok(await check.isVisible());
  assert.match(await check.textContent(),/No catalog is loaded/);
  assert.match(await check.textContent(),/Check Piping class profile/);
  assert.doesNotMatch(await check.textContent(),/Rating: 1 rows/);
  assert.ok(await page.locator('#caps-typed-csv').isDisabled());
  assert.deepEqual(errors,[]);
  console.log('Source rating verified: exact Word 150, matching class, explicit override warning, mismatched revision, conflicting headers, 28-column omission, and pre-export issue summary.');
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
