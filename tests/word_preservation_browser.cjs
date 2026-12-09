const { chromium } = require('playwright');
const assert = require('node:assert/strict');
const { createHash } = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');

const root=path.resolve(process.env.XY_SITE_ROOT||path.join(__dirname,'../prototype'));
const sample=process.env.WORD_PRESERVATION_NATIVE;
const out=process.env.WORD_PRESERVATION_OUTPUT;
const sha=b=>createHash('sha256').update(b).digest('hex');
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const checks=[];
const check=(title,ok)=>{assert.ok(ok,title);checks.push(title);};
(async()=>{
    const browser=await chromium.launch(process.env.WORD_CHROME ? {executablePath:process.env.WORD_CHROME} : {channel:'chrome'});
    try {
        const page=await browser.newPage({acceptDownloads:true});
        const errors=[];
        page.on('pageerror',e=>errors.push(e.message));
        await page.route('**/*',r=>{
            const u=new URL(r.request().url());
            if(u.host!=='localhost'||!u.pathname.startsWith('/Word-to-Table/'))return r.abort();
            const file=path.resolve(root,decodeURIComponent(u.pathname.slice('/Word-to-Table/'.length))||'index.html');
            if(!file.startsWith(root+path.sep)||!fs.existsSync(file)||!fs.statSync(file).isFile())return r.fulfill({status:404});
            return r.fulfill({body:fs.readFileSync(file),contentType:file.endsWith('.js')?'application/javascript':
                file.endsWith('.css')?'text/css':'text/html'});
        });
        await page.goto('http://localhost/Word-to-Table/');
        const f=await page.evaluate(async W=>{
            const z=new JSZip();
            const p=t=>'<w:p><w:r><w:t>'+t+'</w:t></w:r></w:p>';
            const row=t=>'<w:tr><w:tc>'+p(t)+'</w:tc></w:tr>';
            const doc=(root,content)=>'<w:'+root+' xmlns:w="'+W+'">'+content+'</w:'+root+'>';
            z.file('word/document.xml',doc('document','<w:body>'+
                '<w:p><w:r><w:t>  Note</w:t></w:r><w:r><w:tab/><w:t>CHANGE</w:t></w:r><w:r><w:t>REMOVE</w:t></w:r><w:r><w:t>KEEP  </w:t></w:r></w:p>'+
                '<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>'+p('Parent')+
                '<w:tbl>'+row('031')+'</w:tbl>'+p('After')+'</w:tc></w:tr>'+row('031')+'</w:tbl>'+
                '<w:sdt><w:sdtContent>'+p('Control &amp; &lt;tag&gt;')+'</w:sdtContent></w:sdt>'+
                '<w:p><w:r><w:t>Visible</w:t><w:drawing/></w:r></w:p>'+
                '</w:body>'));
            z.file('word/header1.xml',doc('hdr',p('Header')+'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:t>7</w:t></w:r></w:p>'));
            z.file('word/footer1.xml',doc('ftr',p('Footer')));
            z.file('customXml/item.bin',new Uint8Array([18,31]));
            return z.generateAsync({type:'base64'});
        },W);
        await page.locator('#fileInput').setInputFiles({name:'witness.docx',mimeType:'application/octet-stream',buffer:Buffer.from(f,'base64')});
        await page.locator('#xy-tab-diffhtml').click();
        await page.locator('#word-preserve-panel summary').click();
        await page.locator('#word-preserve-run').click();
        await page.waitForFunction(()=>!document.getElementById('word-preserve-html').disabled);
        const grab=async id=>{
            const requested=page.waitForEvent('download');
            await page.locator('#'+id).click();
            const download=await requested;
            return fs.readFileSync(await download.path());
        };
        const html=await grab('word-preserve-html');
        let report=JSON.parse(await grab('word-preserve-audit'));
        const entries=report.dispositions;
        const actualReview=await grab('word-preserve-docx');
        const reread=JSON.parse(await grab('word-preserve-audit'));
        check('downloaded Word copy reports actual visible colors for invisible Word field controls',
            reread.dispositions.filter(x=>x.part==='word/header1.xml'&&x.kind==='exception').length===2&&
            reread.dispositions.filter(x=>x.part==='word/header1.xml'&&x.kind==='exception').every(x=>
                x.wordMarker?.style==='shd'&&x.wordMarker.color==='magenta'&&x.wordMarker.path.endsWith('/p[2]'))&&
            !reread.dispositions.some(x=>x.wordMarker?.color==='yellow')&&actualReview.byteLength>0);
        check('UI audit binds input and HTML hashes',report.revision===sha(Buffer.from(f,'base64'))&&report.htmlSha256===sha(html));
        check('nested table owns its own row and cell',entries.filter(x=>x.kind==='table').length===2&&
            entries.filter(x=>x.kind==='cell').length===3&&entries.find(x=>x.kind==='cell'&&x.span===2)?.status==='preserved');
        check('raw text, control text, tab, and header/footer preserved',
            ['  Note','\t','KEEP  ','Control & <tag>','Header','Footer'].every(t=>entries.some(x=>x.text===t&&x.status==='preserved')));
        check('opaque drawing reported, not silently accepted',entries.some(x=>x.kind==='exception'&&x.reason.includes('drawing')&&x.status==='not-converted'));
        const result=await page.evaluate(async ({f,W})=>{
            const bytes=Uint8Array.from(atob(f),s=>s.charCodeAt(0));
            const c=await WordPreservation.convert(bytes), d=new DOMParser().parseFromString(c.html,'text/html');
            const spans=[...d.querySelectorAll('span[data-kind="text"]')];
            spans.find(s=>s.textContent==='CHANGE').textContent='ALTERED';
            spans.find(s=>s.textContent==='REMOVE').remove();
            const h=await c.highlighted(d.documentElement.outerHTML);
            const copy=await JSZip.loadAsync(h.bytes), source=await JSZip.loadAsync(bytes);
            const m=new DOMParser().parseFromString(await copy.file('word/document.xml').async('string'),'application/xml');
            const highlights=[...m.getElementsByTagNameNS(W,'r')].flatMap(r=>{
                const h=r.getElementsByTagNameNS(W,'highlight')[0];
                return h?[[r.getElementsByTagNameNS(W,'t')[0]?.textContent,h.getAttributeNS(W,'val')]]:[];
            });
            const move=new DOMParser().parseFromString(c.html,'text/html');
            const tables=[...move.querySelectorAll('table')];
            tables[0].tBodies[0].append(tables[1].rows[0]);
            const wrong=await c.review(move.documentElement.outerHTML);
            const changedStructure=await c.highlighted(move.documentElement.outerHTML);
            const header=new DOMParser().parseFromString(await copy.file('word/header1.xml').async('string'),'application/xml');
            return {highlights,counts:h.counts, tableMarks:changedStructure.report.dispositions.filter(r=>
                    r.status==='changed'&&r.kind==='row').flatMap(r=>r.wordMarkers||[]),
                headerFieldShade:header.getElementsByTagNameNS(W,'shd')[0]?.getAttributeNS(W,'fill'),
                wrongOwnership:wrong.dispositions.filter(x=>x.reason==='HTML ownership or sibling order differs.').length,
                untouched:['word/header1.xml','word/footer1.xml','customXml/item.bin'].every(n=>!!copy.file(n)),
                originalHeader:await source.file('word/footer1.xml').async('string'),copyHeader:await copy.file('word/footer1.xml').async('string'),
                altered:h.report.dispositions.filter(x=>x.status==='changed').map(x=>[x.text,x.htmlText]),
                missing:h.report.dispositions.filter(x=>x.status==='not-converted'&&x.kind==='text').map(x=>x.text)};
        },{f,W});
        check('mutation flags only changed text and missing text',JSON.stringify(result.altered)===JSON.stringify([['CHANGE','ALTERED']])&&
            JSON.stringify(result.missing)===JSON.stringify(['REMOVE']));
        check('copy marks changed yellow and missing pink without modifying original text',
            JSON.stringify(result.highlights)===JSON.stringify([['CHANGE','yellow'],['REMOVE','magenta'],['Visible','magenta']]));
        check('mis-owned nested row fails audit despite same text and visibly shades its physical cell',
            result.wrongOwnership>0&&result.tableMarks.some(x=>x.kind==='tc'&&x.style==='shd'&&x.color==='yellow'));
        check('Word field controls share one magenta marker; counts are visible colors, not duplicate issues',
            result.headerFieldShade==='FFB6D9'&&result.counts.yellow===1&&result.counts.magenta===3&&result.counts.unmarked===0);
        check('review copy retains unchanged OPC parts byte-for-byte',result.untouched&&result.originalHeader===result.copyHeader);
        let benchmark=null;
        if(sample) {
            const original=fs.readFileSync(sample);
            await page.locator('#fileInput').setInputFiles(sample);
            check('new document invalidates previous download buttons',await page.locator('#word-preserve-html').isDisabled());
            await page.locator('#word-preserve-run').click();
            await page.waitForFunction(()=>!document.getElementById('word-preserve-html').disabled,{},{timeout:90000});
            const target=await grab('word-preserve-html'), review=await grab('word-preserve-docx');
            report=JSON.parse(await grab('word-preserve-audit'));
            const body=report.dispositions.filter(r=>r.part==='word/document.xml');
            const tables=body.filter(x=>x.kind==='table'), cells=body.filter(x=>x.kind==='cell');
            check('native has 140 tables and 9 owned nested tables',tables.length===140&&tables.filter(x=>x.owner).length===9);
            check('all 4,196 physical body cells preserved once',cells.length===4196&&cells.every(x=>x.status==='preserved')&&
                new Set(cells.map(x=>x.htmlId)).size===4196);
            check('all 2,744 nested native cells retain nested ownership',cells.filter(x=>x.path.split('/tbl[').length===3).length===2744);
            check('36 native populated header/footer parts preserved',new Set(report.dispositions.filter(r=>r.kind==='text'&&r.text.trim()&&
                /^word\/(?:header|footer)/.test(r.part)&&r.status==='preserved').map(r=>r.part)).size===36);
            check('sample never modified and artifacts bound to sample and HTML',sha(original)===sha(fs.readFileSync(sample))&&
                report.revision===sha(original)&&report.htmlSha256===sha(target));
            benchmark={tables:tables.length,cells:cells.length,counts:report.dispositions.reduce((a,r)=>(a[r.status]=(a[r.status]||0)+1,a),{}),
                assets:report.assets.length,wordMarked:report.dispositions.filter(r=>r.wordMarked).length,
                distinctReviewMarkers:new Set(report.dispositions.flatMap(r=>(r.wordMarkers||[]).map(m=>r.part+':'+m.path+':'+m.color))).size};
            if(out) {
                for(const [name,data] of [['native-structure.html',target],['native-audit.json',JSON.stringify(report)],['native-review.docx',review]]) {
                    fs.writeFileSync(path.join(out,name),data);
                }
            }
        }
        check('no uncaught browser errors',!errors.length);
        console.log(JSON.stringify({checks,benchmark}));
    }finally{await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
