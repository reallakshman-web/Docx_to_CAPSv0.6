const {chromium}=require('playwright');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path');
const root=path.resolve(process.env.XY_SITE_ROOT||'prototype');
const checks=[];
const check=(label,pass)=>{assert.ok(pass,label);checks.push(label);};
(async()=>{
 const browser=await chromium.launch({channel:'chrome'});
 try{
  const p=await browser.newPage({acceptDownloads:true});
  const errors=[];p.on('pageerror',e=>errors.push(e.message));
  await p.route('**/*',r=>{
   const u=new URL(r.request().url());
   if(u.hostname!=='localhost'||!u.pathname.startsWith('/Word-to-Table/'))return r.abort();
   const f=path.resolve(root,decodeURIComponent(u.pathname.slice('/Word-to-Table/'.length))||'index.html');
   return f.startsWith(root+path.sep)&&fs.existsSync(f)&&fs.statSync(f).isFile()?r.fulfill({body:fs.readFileSync(f),
    contentType:f.endsWith('.js')?'application/javascript':f.endsWith('.css')?'text/css':'text/html'}):r.fulfill({status:404});
  });
  await p.goto('http://localhost/Word-to-Table/');
  await p.getByRole('button',{name:'Docx to CAPS conversion'}).click();
  check('conversion workspace presents source, mapping and export in one place',
    await p.locator('#conversion-source #word-preserve-panel[open]').isVisible()&&
    await p.locator('#conversion-map #caps-explicit-panel[open]').isVisible()&&
    await p.locator('#conversion-export #caps-typed-prepare').isVisible()&&
    await p.locator('#conversion-continue').isDisabled());
  await p.locator('#conversion-export-next').click();
  check('Continue opens export even before mapping and explains what is missing',
    await p.locator('#conversion-export h3').evaluate(n=>n===document.activeElement)&&
    await p.getByText('No current mapping. Go back to Step 2 and select Convert this section to CAPS.',{exact:true}).isVisible()&&
    await p.locator('#caps-typed-csv').isDisabled());
  await p.locator('#conversion-back-map').click();
  check('Back to mapping returns focus to Step 2',
    await p.locator('#conversion-map h3').evaluate(n=>n===document.activeElement));
  const fixture=await p.evaluate(async ()=>{
   const zip=new JSZip();
   const cell=t=>'<w:tc><w:p><w:r><w:t>'+t+'</w:t></w:r></w:p></w:tc>';
   const row=(...t)=>'<w:tr>'+t.map(cell).join('')+'</w:tr>';
   const auditParagraphs=Array.from({length:65},(_,i)=>'<w:p><w:r><w:t>Audit evidence '+i+'</w:t></w:r></w:p>').join('');
   zip.file('word/document.xml','<w:document xmlns:w="'+XYInventory.W+'"><w:body>'+auditParagraphs+'<w:tbl>'+
    row('Pipes','Group','DN')+row('Name','MESC','25','40')+
    row('Pipe','0123456','031','-')+row('Pipe','7654321','','071')+row('Pipe','7654321','-','071')+
    '</w:tbl></w:body></w:document>');
   return zip.generateAsync({type:'base64'});
  });
  await p.locator('#fileInput').setInputFiles({name:'matrix.docx',mimeType:'application/octet-stream',buffer:Buffer.from(fixture,'base64')});
  await p.locator('#word-preserve-run').click();
  await p.waitForFunction(()=>!document.getElementById('word-preserve-html').disabled);
  const frame=p.getByRole('region',{name:'Audit status',exact:true});
  check('audit frame keeps four visible status choices',await frame.getByRole('radio').count()===4);
  await frame.getByText('All',{exact:true}).click();
  check('All is selected by its visible label',await frame.getByRole('radio',{name:'All',exact:true}).isChecked());
  const firstRange=await frame.getByRole('status').textContent();
  check('first audit page has a result range: '+firstRange,/^1\D50 of /.test(firstRange));
  await frame.getByRole('button',{name:'Next',exact:true}).click();
  check('Next advances audit results',/^51\D/.test(await frame.getByRole('status').textContent()));
  await frame.getByRole('button',{name:'Previous',exact:true}).click();
  check('Previous returns to the first page',/^1\D50 of /.test(await frame.getByRole('status').textContent()));
  await frame.getByRole('searchbox').fill('value not in this document');
  check('search resets paging and shows an honest empty state',
    await frame.getByRole('status').textContent()==='No matching occurrences'&&await frame.getByRole('button',{name:'Next',exact:true}).isDisabled());
  await frame.getByRole('searchbox').fill('');
  await p.locator('#conversion-continue').click();
  await p.waitForFunction(()=>document.getElementById('caps-map-table').options.length>1);
  check('source handoff keeps a single live mapping panel and focuses the mapping step',
    await p.locator('#conversion-map h3').evaluate(n=>n===document.activeElement)&&await p.locator('#caps-map-form').count()===1);
  await p.locator('#xy-tab-caps').click();await p.locator('#caps-explicit-panel > summary').click();
  check('legacy CAPS reuses the loaded source and same form',
    await p.locator('#caps-map-table').evaluate(n=>n.options.length>1)&&await p.locator('#caps-map-form').isVisible());
  await p.locator('#xy-tab-diffhtml').click();
  await p.locator('#word-preserve-panel summary').click();
  check('legacy Word/HTML diff can still open its source panel',await p.locator('#word-preserve-run').isVisible());
  await p.locator('#xy-tab-docx-caps').click();
  async function configure(table,last,lastCol,profile='caps-30'){
   await p.locator('#caps-map-table').selectOption({index:table});
   await p.locator('#caps-map-profile').selectOption(profile);
   const plan={headerRow:2,firstRow:3,lastRow:last,prefixColumn:2,firstSizeColumn:3,lastSizeColumn:lastCol,suffixWidth:3,marker:'-'};
   for(const [k,v] of Object.entries(plan))await p.locator('#caps-map-form [name="'+k+'"]').fill(String(v));
  }
  async function preview(){
   await p.getByRole('button',{name:'Convert this section to CAPS'}).click();
   await p.waitForFunction(()=>!document.getElementById('caps-map-evidence').disabled);
   const request=p.waitForEvent('download');await p.locator('#caps-map-evidence').click();
   return JSON.parse(fs.readFileSync(await(await request).path(),'utf8'));
  }
  check('a new mapping starts with 30 columns',await p.locator('#caps-map-profile').inputValue()==='caps-30');
  await configure(1,5,4);
  let v=await preview();
  check('matrix emits ordered 30-field preview, not a CAPS file',v.columns.length===30&&v.records.length===3);
  await p.locator('#conversion-export-next').click();
  check('mapping evidence unlocks navigation, not the workbook download',
    await p.locator('#conversion-export h3').evaluate(n=>n===document.activeElement)&&await p.locator('#caps-typed-xlsx').isDisabled());
  await p.locator('#xy-tab-caps').click();
  check('leading zeros preserved in both matrix inputs and output',
      v.records[0].mesc==='0123456031'&&v.records[0].source[1].raw==='031');
  check('blank is unresolved; explicit marker excluded',v.issues.length===1&&v.exclusions.length===2);
  check('duplicate source keys both visible and unresolved',
      v.records.filter(r=>r.disposition==='duplicate-source-key').length===2);
  check('mapped values carry raw Word occurrences and two source digests',
      v.records[0].fields.find(f=>f.column==='MESC number').sources.length===2&&
      v.records[0].fields.find(f=>f.column==='Size 1 (DN)').sources.length===1&&!!v.wordSha&&!!v.htmlSha);
  await p.locator('#caps-map-profile').selectOption('caps-28');
  check('changing the schema invalidates an old evidence download',await p.locator('#caps-map-evidence').isDisabled());
  v=await preview();
  check('28-column reference omits only Rating and Ca inches',v.columns.length===28&&!v.columns.includes('Rating')&&!v.columns.includes('Ca (in)'));
  const fields={allowance:0,material:null};
  async function database(rows){
   await p.locator('#caps-map-db').setInputFiles({name:'db.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify({
    schema:'caps-db/v1',authority:'Browser test catalog',version:'v1',rows
   }))});
   await p.waitForFunction(()=>document.getElementById('caps-catalog-import-status').textContent.startsWith('Loaded Browser test catalog'));
   await p.locator('[data-caps-column="Ca (mm)"]').selectOption('allowance');
   await p.locator('[data-caps-column="Mat Description"]').selectOption('material');
  }
  await database([{mesc:'0123456031',dn:25,values:fields}]);
  v=await preview();
  check('zero, catalog null, and unmatched key stay distinct',
      v.records[0].fields.find(f=>f.column==='Ca (mm)').value===0&&
      v.records[0].fields.find(f=>f.column==='Mat Description').status==='explicit-db-null'&&
      v.records[1].fields.find(f=>f.column==='Ca (mm)').status==='no-db-match');
  check('database proof uses version, authority, digest and record index',
      v.records[0].fields.find(f=>f.column==='Ca (mm)').evidence.records[0]===1&&v.db.version==='v1'&&!!v.db.digest);
  await database([{mesc:'0123456031',dn:25,values:fields},{mesc:'0123456031',dn:25,values:{...fields,allowance:5}}]);
  v=await preview();
  check('duplicate DB matches remain ambiguous, not first-row-wins',
      v.records[0].fields.find(f=>f.column==='Ca (mm)').status==='ambiguous-db-key');
  check('mismatched source report cannot bind HTML',await p.evaluate(async()=>{
    const {converted,report}=WordPreservationUI.get();
    try {await CapsExplicit.readSource(converted.html+' ',report);return false;}catch{return true;}
  }));
  await p.locator('#caps-map-profile').selectOption('caps-30');
  const columns=await p.evaluate(()=>CapsExplicit.profiles['caps-30']);
  const label='Heat, "grade"\nB';
  const opts=columns.filter(x=>!['MESC number','Size 1 (DN)'].includes(x));
  const entries=Object.fromEntries(opts.map(x=>[x,x==='Ca (mm)'?0:x==='Short name bolts'?null:x==='Mat Description'?label:'Fixture text']));
  await p.locator('#caps-map-db').setInputFiles({name:'fixture-db.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify({
    schema:'caps-db/v1',authority:'Test fixture catalog',version:'v1',rows:[{mesc:'0123456031',dn:25,values:entries,units:{'Ca (mm)':'mm'}}]
  }))});
  await p.waitForFunction(()=>document.getElementById('caps-catalog-import-status').textContent.startsWith('Loaded Test fixture catalog'));
  for(const name of opts) await p.locator('[data-caps-column]').filter({}).evaluateAll((nodes,name)=>{
   const s=nodes.find(n=>n.dataset.capsColumn===name);s.value=name;s.dispatchEvent(new Event('input',{bubbles:true}));
  },name);
  await preview();
  const profile={schema:'caps-export/v1',profile:'caps-30',authority:'Test fixture authority',name:'Browser fixture',version:'v1',
   fields:columns.map(column=>({column,type:column==='MESC number'?'identifier':['Size 1 (DN)','Ca (mm)'].includes(column)?'integer':'text',
    allowBlank:column==='Short name bolts',...(column==='Size 1 (DN)'?{unit:'DN'}:column==='Ca (mm)'?{unit:'mm'}:{})}))};
  await p.locator('#xy-tab-docx-caps').click();
  await p.locator('#conversion-export-slot > details').evaluate(el=>el.open=false);
  await p.locator('#conversion-export-next').click();
  check('Continue reopens the export controls and scrolls Step 3 into view',
    await p.locator('#conversion-export-slot > details[open]').count()===1&&
    await p.locator('#conversion-export h3').evaluate(n=>n===document.activeElement&&n.getBoundingClientRect().top>=0&&n.getBoundingClientRect().top<innerHeight));
  await p.locator('#caps-typed-prepare').click();
  check('missing export policy is explained before download',
    /Choose an approved export profile/.test(await p.locator('#caps-typed-state').textContent())&&await p.locator('#caps-typed-csv').isDisabled());
  await p.getByRole('button',{name:'28-column export preset'}).click();
  check('28-column export preset matches its ordered schema and omits Rating and inch allowance',
    await p.locator('#caps-policy-fields tr').count()===28&&
    !/Rating|Ca \(in\)/.test(await p.locator('#caps-policy-fields').textContent()));
  await p.getByRole('button',{name:'30-column export preset'}).click();
  check('30-column export preset retains identifier and DN constraints',
    await p.locator('#caps-policy-fields tr').count()===30&&
    await p.getByLabel('Value type for MESC number',{exact:true}).inputValue()==='identifier'&&
    await p.getByLabel('Verified unit for Size 1 (DN)',{exact:true}).inputValue()==='DN');
  await p.locator('#caps-policy-authority').fill(profile.authority);
  await p.locator('#caps-policy-version').fill(profile.version);
  await p.locator('#caps-typed-prepare').click();
  check('preset alone does not approve or permit export',
    /Review and confirm/.test(await p.locator('#caps-typed-state').textContent())&&await p.locator('#caps-typed-csv').isDisabled());
  await p.getByText('Review or edit column rules',{exact:true}).click();
  for(const field of profile.fields){
   const select=p.getByLabel('Value type for '+field.column,{exact:true});
   if(await select.isEnabled())await select.selectOption(field.type);
   const unit=p.getByLabel('Verified unit for '+field.column,{exact:true});
   if(await unit.isEditable())await unit.fill(field.unit||'');
   const blank=p.getByLabel('Allow blank for '+field.column,{exact:true});
   if(await blank.isEnabled())await blank.setChecked(field.allowBlank);
  }
  await p.locator('#caps-policy-confirm').check();
  const profileDownload=p.waitForEvent('download');await p.locator('#caps-policy-download').click();
  const savedPolicy=JSON.parse(fs.readFileSync(await(await profileDownload).path(),'utf8'));
  check('confirmed preset produces a reusable file accepted by the same contract',
    savedPolicy.authority===profile.authority&&savedPolicy.version===profile.version&&
    assert.deepEqual(savedPolicy.fields,profile.fields)===undefined);
  await p.locator('#caps-typed-prepare').click();
  await p.waitForFunction(()=>!document.getElementById('caps-typed-csv').disabled);
  const builderCsv=p.waitForEvent('download');await p.locator('#caps-typed-csv').click();
  check('profile authored in the app downloads an actual CSV with the original identifier',
    fs.readFileSync(await(await builderCsv).path(),'utf8').includes('0123456031'));
  await p.locator('#caps-policy-version').fill('2');
  check('edition invalidates approval and prepared exports',
    !await p.locator('#caps-policy-confirm').isChecked()&&await p.locator('#caps-typed-csv').isDisabled());
  await p.locator('#caps-typed-policy').setInputFiles({name:'fixture-policy.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(profile))});
  await p.locator('#caps-typed-prepare').click();
  await p.waitForFunction(()=>!document.getElementById('caps-typed-csv').disabled);
  const transferButton=p.locator('#caps-typed-word-review');
  async function reviewColors(){
   const wait=p.waitForEvent('download');await transferButton.click();const d=await wait;
   const bytes=fs.readFileSync(await d.path());
   return p.evaluate(async({source,out})=>{
    const z=async b=>JSZip.loadAsync(b,{base64:true});
    const sourceDoc=await z(source), reviewDoc=await z(out);
    const original=await sourceDoc.file('word/document.xml').async('string');
    const xml=await reviewDoc.file('word/document.xml').async('string');
    const parse=s=>new DOMParser().parseFromString(s,'text/xml');
    const visible=s=>[...parse(s).getElementsByTagNameNS(XYInventory.W,'t')].map(x=>x.textContent);
    const colors=[...parse(xml).getElementsByTagNameNS(XYInventory.W,'r')].flatMap(r=>{
      const t=r.getElementsByTagNameNS(XYInventory.W,'t')[0];
      return t?[[t.textContent,r.getElementsByTagNameNS(XYInventory.W,'highlight')[0]?.getAttributeNS(XYInventory.W,'val')??null]]:[];
    });
    return {colors,sameText:JSON.stringify(visible(original))===JSON.stringify(visible(xml))};
   },{source:fixture,out:bytes.toString('base64')});
  }
  const beforeExport=await reviewColors();
  check('prepared preview cannot paint a Word run green',beforeExport.sameText&&
    !beforeExport.colors.some(([,color])=>color==='green')&&beforeExport.colors.some(([t,c])=>t==='031'&&c==='yellow'));
  const files={};
  for(const format of ['csv','xlsx','audit']){
   const request=p.waitForEvent('download');await p.locator('#caps-typed-'+format).click();
   const file=await request;files[format]={name:file.suggestedFilename(),data:fs.readFileSync(await file.path())};
  }
  const afterExport=await reviewColors();
  const greens=afterExport.colors.filter(([,c])=>c==='green').map(([t])=>t).sort();
  check('review marks only exported split MESC and matching DN green, without modifying text',
    afterExport.sameText&&assert.deepEqual(greens,['0123456','031','25'])===undefined);
  check('rejected duplicate and skipped cells remain yellow while empty content stays unmarked',
    afterExport.colors.filter(([t])=>t==='071').every(([,c])=>c==='yellow')&&
    afterExport.colors.filter(([t])=>t==='-').every(([,c])=>c==='yellow')&&
    afterExport.colors.some(([t,c])=>t===''&&c===null));
  check('partial reuse stays yellow, separate exact text stays green, and lost Word content is marked separately',await p.evaluate(async()=>{
    const W=XYInventory.W, zip=new JSZip();
    const row=(t,extra='')=>'<w:tr><w:tc><w:p><w:r><w:t>'+t+'</w:t>'+extra+'</w:r></w:p></w:tc></w:tr>';
    zip.file('word/document.xml','<w:document xmlns:w="'+W+'"><w:body><w:tbl>'+
       row('031')+row('040')+row('051','<w:drawing/>')+'</w:tbl></w:body></w:document>');
    const converted=await WordPreservation.convert(await zip.generateAsync({type:'uint8array'}));
    const report=await converted.review();
    const cells=report.dispositions.filter(r=>r.kind==='cell').map((x,i)=>({...x,raw:['031','040','051'][i]}));
    const result=await converted.capsHighlighted({wordSha:report.revision,htmlSha:report.htmlSha256,
        exported:cells,notExported:[cells[0]]},report);
    const review=await JSZip.loadAsync(result.bytes), doc=new DOMParser().parseFromString(await review.file('word/document.xml').async('string'),'application/xml');
    const runs=[...doc.getElementsByTagNameNS(W,'r')];
    const colors=runs.map(e=>e.getElementsByTagNameNS(W,'highlight')[0]?.getAttributeNS(W,'val'));
    const shading=[...doc.getElementsByTagNameNS(W,'p')].map(e=>e.getElementsByTagNameNS(W,'shd')[0]?.getAttributeNS(W,'fill'));
    return result.counts.green===1&&result.counts.yellow===2&&result.counts.magenta===1&&result.counts.unmarked===0&&
        colors.join(',')==='yellow,green,yellow'&&shading.join(',')===',,FFB6D9';
  }));
  const proof=JSON.parse(files.audit.data);
  await p.evaluate(x=>{window.testCapsProof=x;},proof);
  const originalFixture=await p.evaluate(async input=>{
   const zip=await JSZip.loadAsync(input,{base64:true});
   const xml=await zip.file('word/document.xml').async('string');
   zip.file('word/document.xml',xml.replace('</w:body>','<w:p><w:r><w:t>Original-only note</w:t></w:r></w:p></w:body>'));
   const bytes=await zip.generateAsync({type:'arraybuffer'}), converted=await WordPreservation.convert(bytes);
   const report=await converted.review(), cells=report.dispositions.filter(f=>f.kind==='cell');
   const current=WordPreservationUI.get().report;
   const links=CapsTypedExport.wordTransferEvidence(window.testCapsProof).exportedGroups.map(g=>({
    column:g.column,workingIds:g.sources.map(x=>x.id),
    originalIds:g.sources.map(x=>cells.find(c=>c.path===x.path&&c.part===x.part)?.id)
   }));
   return {docx:await zip.generateAsync({type:'base64'}),link:{schema:'caps-original-link/v1',
    originalWordSha:report.revision,originalHtmlSha:report.htmlSha256,workingWordSha:current.revision,workingHtmlSha:current.htmlSha256,links}};
  },fixture);
  await p.locator('#caps-original-options summary').click();
  await p.locator('#caps-original-docx').setInputFiles({name:'original.docx',mimeType:'application/octet-stream',buffer:Buffer.from(originalFixture.docx,'base64')});
  const linkFile=async link=>p.locator('#caps-original-links').setInputFiles({name:'links.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(link))});
  await linkFile({...originalFixture.link,originalWordSha:'a'.repeat(64)});
  await p.locator('#caps-typed-original-review').click();
  await p.waitForFunction(()=>document.querySelector('#caps-original-status').textContent.includes('must match both'));
  check('wrong original document hash refuses source-link review',!(await p.locator('#caps-typed-original-review').isDisabled()));
  await linkFile(originalFixture.link);
  const originalDownload=p.waitForEvent('download');
  await p.locator('#caps-typed-original-review').click();
  const od=await originalDownload;
  check('linked original filename uses the original source filename',od.suggestedFilename()==='original-CAPS-original-review.docx');
  check('linked review retains original-only content and paints transferred fields on original XML',await p.evaluate(async raw=>{
    const z=await JSZip.loadAsync(raw,{base64:true});
    const a=new DOMParser().parseFromString(await z.file('word/document.xml').async('string'),'text/xml');
    const rs=[...a.getElementsByTagNameNS(XYInventory.W,'r')];
    const look=t=>rs.find(e=>e.textContent===t)?.getElementsByTagNameNS(XYInventory.W,'highlight')[0]?.getAttributeNS(XYInventory.W,'val');
    return look('Original-only note')==='yellow'&&look('031')==='green'&&look('071')==='yellow';
  },fs.readFileSync(await od.path()).toString('base64')));
  const expectedDigest=require('node:crypto').createHash;
  check('typed export keeps one proven row and explicitly reports two rejected rows',
      proof.accepted.length===1&&proof.rejected.length===2&&proof.partial);
  check('both exports use partial filenames and match the audit hashes',
      ['csv','xlsx'].every(f=>files[f].name==='CAPS_PARTIAL.'+f&&proof.outputs[f].digest===expectedDigest('sha256').update(files[f].data).digest('hex')));
  check('CSV keeps identifier, literal zero, and multiline quotes',files.csv.data.toString().includes('"0123456031"')&&
      files.csv.data.toString().includes('"Heat, ""grade""\nB"')&&files.csv.data.toString().includes(',0,'));
  check('XLSX encodes identifiers as strings and numeric zero as a number',await p.evaluate(async b64=>{
   const zip=await JSZip.loadAsync(b64,{base64:true});
   const sheet=await zip.file('xl/worksheets/sheet1.xml').async('string');
   return sheet.includes('<c r="AA2" t="inlineStr"><is><t xml:space="preserve">0123456031</t>')&&
       sheet.includes('<c r="C2" t="n"><v>0</v>')&&!sheet.includes('<f>');
  },files.xlsx.data.toString('base64')));
  check('writer refuses risky CSV formula-like text while allowing literal XLSX',await p.evaluate(async proof=>{
   proof.accepted[0].cells[1]='=1+1';
   try{CapsTypedExport.csv(proof);return false;}catch{
    const z=await JSZip.loadAsync(await CapsTypedExport.xlsx(proof));
    const x=await z.file('xl/worksheets/sheet1.xml').async('string');
    return x.includes('>=1+1</t>')&&!x.includes('<f>');
   }
  },proof));
  if(process.env.WORD_PRESERVATION_OUTPUT) for(const {name,data} of Object.values(files))
   fs.writeFileSync(path.join(process.env.WORD_PRESERVATION_OUTPUT,name),data);
  await p.locator('#caps-map-profile').selectOption('caps-28');
  check('changing mapping disables previous typed output and Word transfer review',await p.locator('#caps-typed-xlsx').isDisabled()&&await transferButton.isDisabled());

  if(process.env.WORD_PRESERVATION_NATIVE){
   if(await p.locator('#caps-map-remove-db').isVisible())await p.locator('#caps-map-remove-db').click();
   await p.locator('#xy-tab-diffhtml').click();
   await p.locator('#fileInput').setInputFiles(process.env.WORD_PRESERVATION_NATIVE);
   await p.locator('#word-preserve-run').click();
   await p.waitForFunction(()=>!document.getElementById('word-preserve-html').disabled);
   await p.locator('#xy-tab-caps').click();
   await p.locator('#caps-map-use-current').click();
   await p.waitForFunction(()=>document.getElementById('caps-map-table').options.length>140);
   await p.locator('#caps-map-profile').selectOption('caps-30');
   await configure(33,8,22);
   const v=await preview();
   check('real pipe matrix yields 20 candidates and 100 explicit exclusions without DB',v.records.length===20&&v.exclusions.length===100&&
    v.issues.length===0&&v.records.every(x=>x.disposition==='incomplete'&&
      ['MESC number','Size 1 (DN)'].every(c=>x.fields.some(f=>f.column===c&&f.status==='mapped'))&&
      Object.entries({'Class number':'13421T0','Rev.':'L',Rating:150,'Ca (mm)':0,'Ca (in)':0})
        .every(([c,v])=>x.fields.some(f=>f.column===c&&f.status==='mapped'&&f.value===v))));
   if(process.env.WORD_PRESERVATION_OUTPUT)fs.writeFileSync(path.join(process.env.WORD_PRESERVATION_OUTPUT,'native-pipes-mapping.json'),JSON.stringify(v));
   const expanded=await p.evaluate(async()=>{
    const {converted,report}=WordPreservationUI.get();
    const source=await CapsExplicit.readSource(converted.html,report);
    return [[33,8,3],[35,11,4],[37,10,4],[39,18,4],[41,8,4]].map(([n,lastRow,suffixWidth])=>{
     const table=source.tables.find(t=>t.number===n);
     return CapsExplicit.map(source,{profile:'caps-30',tableId:table.id,headerRow:2,firstRow:3,lastRow,
      prefixColumn:2,firstSizeColumn:3,lastSizeColumn:22,suffixWidth,marker:'-'});
    });
   });
   check('five native matrices keep 322 numeric pairs, 546 exclusions and 32 unresolved alphanumeric positions',
      expanded.reduce((a,x)=>a+x.records.length,0)===322&&expanded.reduce((a,x)=>a+x.exclusions.length,0)===546&&
      expanded.reduce((a,x)=>a+x.issues.length,0)===32&&expanded[3].issues.length===32);
   for(const [n,last,width] of [[33,8,3],[35,11,4],[37,10,4],[39,18,4],[41,8,4]]){
    await configure(n,last,22);
    await p.locator('#caps-map-form [name="suffixWidth"]').fill(String(width));
    await p.getByRole('button',{name:'Convert this section to CAPS'}).click();
    await p.locator('#caps-map-add').click();
   }
   await p.locator('#caps-map-combine').click();
   const combined=await p.evaluate(()=>CapsMappingUI.get());
   check('UI combines five saved matrices with one identity and keeps unselected tables visible',
    combined.plan.matrices.length===5&&combined.records.length===322&&combined.unclassifiedTables.length===171&&
    combined.issues.length===32&&combined.exclusions.length===546);
   if(process.env.WORD_PRESERVATION_OUTPUT)fs.writeFileSync(path.join(process.env.WORD_PRESERVATION_OUTPUT,'native-five-matrices.json'),
      JSON.stringify(expanded.map(x=>({table:x.plan.tableId,records:x.records.map(r=>({mesc:r.mesc,dn:r.dn})),issues:x.issues.length,excluded:x.exclusions.length}))));
  }

  // Actual entry point: Word conversion -> CAPS form -> downloadable evidence.
  if(await p.locator('#caps-map-remove-db').isVisible())await p.locator('#caps-map-remove-db').click();
  const contextual=await p.evaluate(async()=>{
   const zip=new JSZip(), cell=t=>'<w:tc><w:p><w:r><w:t>'+t+'</w:t></w:r></w:p></w:tc>';
   const row=x=>'<w:tr>'+x.map(cell).join('')+'</w:tr>', table=(rows)=>'<w:tbl>'+rows.map(row).join('')+'</w:tbl>';
   zip.file('word/document.xml','<w:document xmlns:w="'+XYInventory.W+'"><w:body>'+
     table([['0123456031','25','15','RED'],['0123456031','25','20','RED']])+
     table([['1234567891','15','25','50','BRANCH'],['-','20','25','50','BRANCH']])+
     table([['1234567892','25','COATED','4','60','1/2'],['1234567892','25','STANDARD','4','60','1/2']])+
     table([['Separate bolt variant','']])+
     table([['1234567893','25','8','75','5/8']])+
     table([['Run','Branch','RED A','RED B','RED C'],['25','15','0123456041','0123456041','-'],['25','20','-','-','-']])+
     '</w:body></w:document>');
   return zip.generateAsync({type:'base64'});
  });
  await p.locator('#fileInput').setInputFiles({name:'context.docx',mimeType:'application/octet-stream',buffer:Buffer.from(contextual,'base64')});
  await p.locator('#xy-tab-diffhtml').click();
  await p.locator('#word-preserve-run').click();
  await p.waitForFunction(()=>!document.getElementById('word-preserve-html').disabled);
  await p.locator('#xy-tab-caps').click();await p.locator('#caps-map-use-current').click();
  await p.waitForFunction(()=>document.getElementById('caps-map-table').options.length===7);
  const fill=(k,v)=>p.locator('#caps-map-form [name="'+k+'"]').fill(String(v));
  const profileData={schema:'caps-class/v1',layout:'caps-30',classId:'TEST',revision:'M',
    authority:'Fixture designer',version:'1',caMm:'0',rating:'150',caInPlaces:null};
  async function profileImport(profile){
   await p.locator('#caps-class-import').setInputFiles({name:'caps-profile.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(profile))});
   await p.waitForFunction(v=>document.getElementById('caps-map-form').elements.classVersion.value===v,profile.version);
  }
  await profileImport(profileData);
  check('profile upload exposes one allowance and one rating in editable textboxes',
    await p.locator('[name=classCa]').inputValue()==='0'&&await p.locator('[name=classRevision]').inputValue()==='M'&&
    await p.locator('[name=ratingValue]').inputValue()==='150'&&await p.locator('[name=ratingValue]').count()===1);
  const download=p.waitForEvent('download');await p.locator('#caps-class-download').click();
  check('downloaded class profile preserves explicit zero and literal rating input',
    assert.deepEqual(JSON.parse(fs.readFileSync(await(await download).path(),'utf8')),profileData)===undefined);
  async function configureRows(index,mode,inputs){
   await p.locator('#caps-map-table').selectOption({index});
   await p.locator('[name=sourceMode]').selectOption(mode);
   for(const [k,v] of Object.entries({firstRow:1,lastRow:2,mescColumn:1,marker:'-',...inputs}))await fill(k,v);
  }
  const field=(r,c)=>r.fields.find(f=>f.column===c);
  const keyTuple=r=>[r.mesc,r.dn,r.branchDn,r.pipeDn,r.variant];
  await configureRows(1,'pair',{family:'RF',runColumn:2,branchColumn:3,componentColumn:4});
  v=await preview();
  check('same MESC and same run DN retain distinct branch records',
    assert.deepEqual(v.records.map(keyTuple),[['0123456031',25,15,null,null],['0123456031',25,20,null,null]])===undefined&&
    v.records.every(r=>r.disposition!=='duplicate-source-key'&&field(r,'Size 2 (DN)').sources[0].raw===String(r.branchDn)));
  check('class zero is mapped, and rating does not originate from a material or pressure field',
    v.records.every(r=>field(r,'Ca (mm)').value===0&&field(r,'Ca (in)').value===0&&field(r,'Rating').value===150&&
    field(r,'Mat. code').status==='unmapped'));
  await p.locator('#caps-map-add').click();
  await configureRows(2,'range',{family:'RF',branchColumn:2,minColumn:3,maxColumn:4,componentColumn:5,runSizes:'20, 25, 40, 50, 65'});
  v=await preview();
  check('range uses only explicit in-bound sizes; marker remains an exclusion',
   assert.deepEqual(v.records.map(r=>r.dn),[25,40,50])===undefined&&v.exclusions.length===1&&v.issues.length===0);
  check('range rows all inherit one piping-class allowance and rating',
   v.records.every(r=>field(r,'Ca (mm)').value===0&&field(r,'Ca (in)').value===0&&field(r,'Rating').value===150));
  await p.locator('#caps-map-add').click();
  await configureRows(3,'bolt',{family:'OT',componentColumn:'',pipeColumn:2,variantColumn:3,boltCountColumn:4,boltLengthColumn:5,boltDiameterColumn:6});
  v=await preview();
  check('bolt variant, sizes and source values stay separate',v.records.length===2&&v.records.every(r=>
    r.dn===null&&r.disposition!=='duplicate-source-key'&&field(r,'Size 1 (DN)').status==='explicit-source-null'&&
    field(r,'Pipe dia (DN)').value===25&&field(r,'Number of bolts').value===4&&field(r,'Bolt length (mm)').value===60&&field(r,'Bolt dia (in)').value==='1/2'));
  await p.locator('#caps-map-add').click();await p.locator('#caps-map-combine').click();
  check('combining different layouts retains all contextual occurrences',await p.evaluate(()=>CapsMappingUI.get()?.records.length===7));
  await fill('classCa','');
  check('changing class settings clears saved previews and invalidates exports',await p.locator('#caps-map-combine').isDisabled()&&await p.locator('#caps-map-evidence').isDisabled());
  const cat=async(rows,revision='M')=>{
   await p.locator('#caps-map-db').setInputFiles({name:'catalog.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify({
    schema:'caps-db/v2',classId:'TEST',revision,authority:'Fixture catalog',version:'1',rows
   }))});
   if(revision!=='M'){
    await p.waitForFunction(()=>document.getElementById('caps-catalog-import-status').textContent.includes('Load one for TEST Rev M'));
    return;
   }
   await p.waitForFunction(()=>document.getElementById('caps-catalog-import-status').textContent.startsWith('Loaded Fixture catalog'));
   await p.locator('[data-caps-column="Mat. code"]').selectOption('Material');
  };
  const bolt=(variant,Material)=>({kind:'bolt',family:'OT',mesc:'1234567892',pipeDn:25,variant,values:{Material}});
  await profileImport({...profileData,version:'2',caMm:'3',caInPlaces:2,rating:null});
  await cat([bolt('COATED','A'),bolt('STANDARD','B')]);
  v=await preview();
  check('exact catalog lookup distinguishes coating variants and does not assume a rating',
   assert.deepEqual(v.records.map(r=>field(r,'Mat. code').value),['A','B'])===undefined&&
   v.records.every(r=>field(r,'Rating').status==='profile-value-unresolved'&&
     field(r,'Ca (mm)').value===3&&field(r,'Ca (in)').value===0.12));
  await cat([bolt('COATED','A'),bolt('COATED','C')]);
  v=await preview();
  check('duplicate contextual catalog and missing variant never auto-select',
   assert.deepEqual(v.records.map(r=>field(r,'Mat. code').status),['ambiguous-db-key','no-db-match'])===undefined);
  await cat([bolt('STANDARD','B')],'K');
  check('a different revision cannot replace the active catalogue or result',await p.evaluate(()=>CapsMappingUI.get()?.db?.version==='1'&&
    CapsMappingUI.get().records.map(r=>r.fields.find(f=>f.column==='Mat. code').status).join(',')==='ambiguous-db-key,no-db-match'));
  check('blank allowance and nonexact unrounded inches stay unresolved; 28 columns omit inches and rating',await p.evaluate(profile=>{
    const blank={...profile,caMm:null}, unrounded={...profile,caMm:'3',caInPlaces:null};
    return CapsClassProfile.resolve(blank,{},'Ca (mm)').status==='profile-value-unresolved'&&
      CapsClassProfile.resolve(unrounded,{},'Ca (in)').status==='profile-precision-required'&&
      !CapsExplicit.profiles['caps-28'].some(c=>c==='Ca (in)'||c==='Rating');
  },profileData));
  const onlyChanged=await p.evaluate(async plan=>{
    const {converted,report}=WordPreservationUI.get();
    const source=await CapsExplicit.readSource(converted.html,report);
    const base={profile:'caps-30',firstRow:1,lastRow:2,marker:'-',mescColumn:1,kind:'pair',mode:'pair',
       tableId:source.tables[0].id,runColumn:2,branchColumn:3,componentColumn:4,family:'RF'};
    const a=CapsExplicit.map(source,{...base,classProfile:plan});
    const b=CapsExplicit.map(source,{...base,classProfile:{...plan,caMm:'2.54'}});
    return a.records.every((r,i)=>JSON.stringify(r.fields.filter((f,j)=>f.value!==b.records[i].fields[j].value).map(f=>f.column))===
        JSON.stringify(['Ca (mm)','Ca (in)']));
  },profileData);
  check('editing only allowance changes exactly the two allowance columns for each row',onlyChanged);

  if(await p.locator('#caps-map-remove-db').isVisible())await p.locator('#caps-map-remove-db').click();
  await p.locator('[name=variantSource]').selectOption('heading');
  await configureRows(5,'bolt',{family:'OT',componentColumn:'',lastRow:1,pipeColumn:2,boltCountColumn:3,boltLengthColumn:4,boltDiameterColumn:5,contextRow:1,contextColumn:1});
  await p.locator('[name=contextTableId]').selectOption({index:4});
  v=await preview();
  check('bolt heading mode disables the data variant column and keeps exact heading provenance',
    await p.locator('[name=variantColumn]').isDisabled()&&v.records.length===1&&
    v.records[0].variant==='Separate bolt variant'&&
    v.records[0].source.some(x=>x.raw==='Separate bolt variant'&&x.part==='word/document.xml')&&
    field(v.records[0],'Number of bolts').value===8&&field(v.records[0],'Bolt length (mm)').value===75);
  await p.locator('[name=contextTableId]').selectOption({index:6});
  await p.getByRole('button',{name:'Convert this section to CAPS'}).click();
  check('a heading after the data is refused',/earlier title/.test(await p.locator('#caps-map-status').textContent())&&
    await p.locator('#caps-map-evidence').isDisabled());
  await p.locator('[name=variantSource]').selectOption('column');
  check('switching back restores row-variant input and disables heading input',
    await p.locator('[name=variantColumn]').isEnabled()&&await p.locator('[name=contextTableId]').isDisabled());
  await configureRows(6,'pair',{family:'RF',firstRow:2,lastRow:3,mescColumn:3,runColumn:1,branchColumn:2,componentHeaderRow:1,componentColumn:''});
  v=await preview();
  check('selected MESC column header is explicit component evidence',
    v.records[0].component==='RED A'&&v.records[0].source.some(x=>x.raw==='RED A'));
  await p.locator('#caps-map-add').click();
  await fill('mescColumn',4);
  await preview();await p.locator('#caps-map-add').click();
  await fill('firstRow',3);
  await preview();await p.locator('#caps-map-add').click();
  check('selection overlap is refused even if the shared cell only has a not-applicable marker',
    /overlap/.test(await p.locator('#caps-map-status').textContent())&&/^2 /.test(await p.locator('#caps-map-saved').textContent()));
  await p.locator('#caps-map-combine').click();
  v=await p.evaluate(()=>CapsMappingUI.get());
  check('UI combines two distinct columns from one physical table without collapsing matching MESCs with distinct component headers',
    v.selections.length===2&&v.records.length===2&&v.exclusions.length===2&&
    v.records.every(r=>r.disposition!=='duplicate-source-key')&&
    assert.deepEqual(v.records.map(r=>r.component),['RED A','RED B'])===undefined);
  check('core rejects partial overlap and allows non-overlapping row slices sharing a column',await p.evaluate(async()=>{
    const {converted,report}=WordPreservationUI.get(), src=await CapsExplicit.readSource(converted.html,report);
    const base={tableId:src.tables[5].id,profile:'caps-30',mode:'pair',firstRow:2,lastRow:3,runColumn:1,branchColumn:2,mescColumn:3,componentHeaderRow:1,marker:'-'};
    const make=x=>CapsExplicit.map(src,{...base,...x});
    let blocked=false;
    try{CapsExplicit.combine([make(),make({firstRow:3})]);}catch(e){blocked=/overlap/.test(e.message);}
    return blocked&&CapsExplicit.combine([make({lastRow:2}),make({firstRow:3})]).records.length===1;
  }));

  // Structured Word can store title, headings and data as independent physical tables.
  if(await p.locator('#caps-map-remove-db').isVisible())await p.locator('#caps-map-remove-db').click();
  const roleDoc=await p.evaluate(async()=>{
   const z=new JSZip(),cell=t=>'<w:tc><w:p><w:r><w:t>'+t+'</w:t></w:r></w:p></w:tc>';
   const tbl=(...rows)=>'<w:tbl>'+rows.map(r=>'<w:tr>'+r.map(cell).join('')+'</w:tr>').join('')+'</w:tbl>';
   z.file('word/document.xml','<w:document xmlns:w="'+XYInventory.W+'"><w:body>'+
    tbl(['Thermowell DN 40',''])+tbl(['Length (mm)','MESC number'])+
    tbl(['230','0123450071'],['255','0123450072'],['','0123450073'])+
    tbl(['Assembly DN 25',''])+tbl(['Lap joint flange','2','0123450074'])+
    tbl(['Assembly DN 50',''])+tbl(['Lap joint flange','1','0123450074'])+
    tbl(['Other thermowell DN 40-50',''])+'</w:body></w:document>');
   return z.generateAsync({type:'base64'});
  });
  await p.locator('#fileInput').setInputFiles({name:'roles.docx',mimeType:'application/octet-stream',buffer:Buffer.from(roleDoc,'base64')});
  await p.locator('#xy-tab-diffhtml').click();await p.locator('#word-preserve-run').click();
  await p.waitForFunction(()=>!document.getElementById('word-preserve-html').disabled);
  await p.locator('#xy-tab-caps').click();await p.locator('#caps-map-use-current').click();
  await p.waitForFunction(()=>document.getElementById('caps-map-table').options.length===9);
  await profileImport({...profileData,version:'3'});
  const contextByIndex=n=>p.locator('[name=contextTableId]').selectOption({index:n});
  await configureRows(3,'thermowell',{family:'LI',mescColumn:2,lastRow:3,componentColumn:'',contextRow:1,contextColumn:1,stemLengthColumn:1,stemHeaderRow:1});
  await contextByIndex(1);await p.locator('[name=stemHeaderTableId]').selectOption({index:2});
  v=await preview();
  check('thermowell retains its explicit 40 DN, literal MESC, length and title/header evidence',
    v.records.length===2&&v.issues.length===1&&v.records[0].mesc==='0123450071'&&
    v.records[0].stemLengthMm===230&&v.records[1].stemLengthMm===255&&v.records.every(r=>
      field(r,'Size 1 (DN)').value===40&&field(r,'Size 1 (DN)').sources[0].raw==='Thermowell DN 40'&&
      r.source.some(x=>x.raw==='Length (mm)')&&field(r,'Mat. code').status==='unmapped'));
  check('a range, decimal nominal size or missing DN is not accepted as a single thermowell DN',await p.evaluate(()=>
    ['Thermowell DN 40-50','Thermowell DN 40.5','Thermowell','Thermowell DN 40 and 50'].every(t=>capsThermowellDN(t)===null)));
  check('legacy adapter never assumes 50 or supplied-looking material for a thermowell',await p.evaluate(()=>{
    const html=t=>'<table><thead><tr><th>'+t+'</th><th>MESC number</th></tr></thead><tbody><tr><td>255</td><td>0123450072</td></tr></tbody></table>';
    const run=t=>XYCapsEngine.transform(XYCapsAdapter.adapt(html(t)).html,{}).records[0];
    const a=run('Thermowell DN 40'),b=run('Thermowell');
    return a['Size 1 (DN)']===40&&b['Size 1 (DN)']===null&&a['MESC number']==='0123450072'&&a['Mat. code']==='';
  }));
  await configureRows(5,'assembly',{family:'FL',lastRow:1,mescColumn:3,componentColumn:1,useQuantityColumn:2,contextRow:1,contextColumn:1});
  await contextByIndex(4);v=await preview();
  check('unmatched lap-flange remains a quantity-bearing assembly use, not an invented CAPS record',
    v.records.length===0&&v.assemblyUses.length===1&&v.assemblyUses[0].quantity===2&&
    v.assemblyUses[0].disposition==='approved-catalog-required');
  const joint=(dn,Material='EXAMPLE')=>({kind:'single',family:'FL',mesc:'0123450074',dn,component:'Lap joint flange',values:{Material}});
  await cat([joint(80)]);v=await preview();
  check('assembly uses the exact class catalog DN, not title DN, and no bolt quantity is invented',
    v.records.length===1&&v.assemblyUses[0].assemblyTitle==='Assembly DN 25'&&
    field(v.records[0],'Size 1 (DN)').value===80&&field(v.records[0],'Number of bolts').status==='unmapped'&&
    field(v.records[0],'Mat. code').value==='EXAMPLE');
  await p.locator('#caps-map-add').click();
  await configureRows(7,'assembly',{family:'FL',lastRow:1,mescColumn:3,componentColumn:1,useQuantityColumn:2,contextRow:1,contextColumn:1});
  await contextByIndex(6);await preview();await p.locator('#caps-map-add').click();await p.locator('#caps-map-combine').click();
  const uses=await p.evaluate(()=>CapsMappingUI.get());
  check('two separate assembly uses remain auditable, with one exact catalog record',
    uses.records.length===1&&uses.records[0].assemblyUses.length===2&&uses.assemblyUses.length===2&&
    assert.deepEqual(uses.assemblyUses.map(x=>x.quantity),[2,1])===undefined);
  await fill('family','');v=await preview();
  check('a mixed assembly needs no family guess when its exact catalog occurrence is unique',
    v.records.length===1&&v.assemblyUses[0].family===null&&v.assemblyUses[0].catalogFamily==='FL');
  await cat([joint(80),{...joint(80),family:'OTHER'}]);v=await preview();
  check('same identifier and description across different catalog families stays ambiguous',
    v.records.length===0&&v.assemblyUses[0].disposition==='ambiguous-catalog-component');
  await fill('family','FL');
  await cat([joint(80),joint(100)]);v=await preview();
  check('two exact description candidates with different DNs stay ambiguous',v.records.length===0&&
    v.assemblyUses[0].disposition==='ambiguous-catalog-component'&&v.assemblyUses[0].catalogRecords.length===2);
  const provisional=await p.evaluate(async()=>{
    const {converted,report}=WordPreservationUI.get(), src=await CapsExplicit.readSource(converted.html,report);
    const base={profile:'caps-30',firstRow:1,lastRow:2,marker:'-',mode:'thermowell',family:'LI',mescColumn:2,stemLengthColumn:1,
      tableId:src.tables[2].id,contextTableId:src.tables[0].id,contextRow:1,contextColumn:1,
      stemHeaderTableId:src.tables[1].id,stemHeaderRow:1,
      classProfile:{schema:'caps-class/v1',layout:'caps-30',classId:'TEST',revision:'M',authority:'Fixture',version:'1',caMm:'0',rating:'150',caInPlaces:null},
      dbBindings:{'Short name':'code'}};
    const spec={schema:'caps-db/v2',basis:'benchmark-provisional',sourceSha:src.revision,referenceSha:'b'.repeat(64),referenceRevision:'L',
      classId:'TEST',revision:'M',authority:'Benchmark fixture',version:'1',
      rows:[{mesc:'0123450071',family:'LI',kind:'single',dn:40,component:'Thermowell DN 40',referenceRow:17,values:{code:'TEST-CODE'}}]};
    const db=await CapsExplicit.readDb(JSON.stringify(spec)), ok=CapsExplicit.map(src,base,db);
    const wrong=CapsExplicit.map(src,base,await CapsExplicit.readDb(JSON.stringify({...spec,sourceSha:'a'.repeat(64)})));
    const f=r=>r.records[0].fields.find(x=>x.column==='Short name');
    const policy={schema:'caps-export/v1',profile:'caps-30',name:'Fixture',authority:'Fixture',version:'1',fields:ok.columns.map(column=>({column,
      type:column==='MESC number'?'identifier':column==='Size 1 (DN)'?'integer':'text',allowBlank:true,...(column==='Size 1 (DN)'?{unit:'DN'}:{})}))};
    let refused=false;
    try{await CapsTypedExport.prepare(ok,JSON.stringify(policy));}catch(e){refused=/matching provisional/.test(e.message);}
    const run=await CapsTypedExport.prepare(ok,JSON.stringify({...policy,basis:'benchmark-provisional'}));
    return [f(ok).value,f(ok).evidence.referenceRows[0],f(wrong).status,refused,run.provisional,run.partial,db.assemblies.size];
  });
  check('provisional catalog binds the exact source and workbook row, does not resolve assemblies, and needs the provisional policy',
    assert.deepEqual(provisional,['TEST-CODE',17,'benchmark-source-mismatch',true,true,true,0])===undefined);
  const remember={classId:'RECENT',classRevision:'R2',classAuthority:'Test authority',classVersion:'1',classCa:'0',classCaPlaces:'3',ratingValue:'150'};
  if(!await p.locator('#caps-class-enabled').isChecked())await p.locator('#caps-class-enabled').check();
  await p.locator('#caps-map-profile').selectOption('caps-30');
  const inches=p.locator('#caps-class-format');
  if(!await inches.evaluate(x=>x.open))await inches.locator('summary').click();
  for(const [key,value] of Object.entries(remember))await p.locator('[name="'+key+'"]').fill(value);
  await p.locator('#caps-map-profile').selectOption('caps-28');
  await p.reload();
  await p.getByRole('button',{name:'Docx to CAPS conversion'}).click();
  await p.locator('#fileInput').setInputFiles({name:'matrix.docx',mimeType:'application/octet-stream',buffer:Buffer.from(fixture,'base64')});
  await p.locator('#caps-map-use-current').click();
  await p.waitForFunction(()=>!document.getElementById('caps-map-form').hidden);
  check('reload restores the class draft without applying it or overriding the 30-column default',
    /Last class values restored/.test(await p.locator('#caps-class-memory-status').textContent())&&
    !await p.locator('#caps-class-enabled').isChecked()&&await p.locator('#caps-map-profile').inputValue()==='caps-30');
  await p.locator('#caps-class-enabled').check();
  for(const [key,value] of Object.entries(remember))assert.equal(await p.locator('[name="'+key+'"]').inputValue(),value,key);
  await p.locator('#caps-class-forget').click();
  check('clear remembered class values removes exact zero and other values',
    await p.locator('#caps-class-forget').isHidden()&&!await p.locator('#caps-class-enabled').isChecked()&&
    await p.locator('[name=classCa]').inputValue()==='');
  check('no uncaught browser errors',!errors.length);
  console.log(JSON.stringify({checks,total:checks.length}));
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
