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
  assert.equal(await bar.getByRole('button').count(),states.length);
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
  assert.deepEqual(errors,[]);
  console.log('Seven presets verified at 390 px: icon, keyboard, selected state, correct fields, no guessed input, manual sync.');
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
