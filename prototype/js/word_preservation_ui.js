const WordPreservationUI = (() => {
    'use strict';
    const $=id=>document.getElementById(id);
    document.getElementById('xy-audit').before(document.getElementById('word-preserve-template').content.cloneNode(true));
    const button=$('word-preserve-run'), fileInput=$('fileInput'), status=$('word-preserve-status');
    const filter=$('word-preserve-filter'), search=$('word-preserve-search'), result=$('word-preserve-results');
    const actions=['word-preserve-html','word-preserve-audit','word-preserve-docx'].map($);
    const pageSize=50;
    let version=0, current=null, offset=0, selectedFile=fileInput.files[0], pending=null;
    const download=(name,data,type)=>{
        const anchor=document.createElement('a'), url=URL.createObjectURL(new Blob([data],{type}));
        anchor.href=url;anchor.download=name;anchor.click();setTimeout(()=>URL.revokeObjectURL(url),30000);
    };

    const statusLabel={preserved:'Preserved',changed:'Changed','not-converted':'Not converted'};
    const kindLabel={table:'Table',row:'Table row',cell:'Table cell',paragraph:'Paragraph',text:'Text',story:'Word story',exception:'Word feature',asset:'Word resource'};
    const layoutReason={
        'Source occurrence missing from HTML.':'This item is missing from the converted HTML.',
        'Duplicate output occurrence.':'This item appears more than once in the converted HTML.',
        'HTML ownership or sibling order differs.':'The converted item moved to a different location or order.',
        'HTML type, text or span differs.':'The converted text or structure differs from Word.'
    };
    const partLabel=part=>{
        if (part==='word/document.xml') return 'Document body';
        const match=/^word\/(header|footer)(\d*)\.xml$/i.exec(part);
        if (match) return (match[1].toLowerCase()==='header'?'Header':'Footer')+(match[2]?' '+match[2]:'');
        return {'word/footnotes.xml':'Footnotes','word/endnotes.xml':'Endnotes','word/comments.xml':'Comments'}[part]||'Word document resource';
    };
    function sourceLocation(x) {
        const labels={tbl:'table',tr:'row',tc:'cell',p:'paragraph',footnote:'note',endnote:'note',comment:'comment'};
        return [partLabel(x.part),...[...(x.path||'').matchAll(/\/(tbl|tr|tc|p|footnote|endnote|comment)\[(\d+)\]/g)]
            .map(([,key,index])=>labels[key]+' '+index)].join(' › ');
    }
    function fieldControl(x) {
        return x.status==='not-converted' && /\/(?:fldChar|instrText)\[\d+\]$/.test(x.path||'');
    }
    function humanReason(x) {
        if (fieldControl(x)) return 'Word field instructions were not carried into HTML. Any displayed field text is audited separately.';
        if (!x.reason) return 'Matched the source in converted HTML.';
        if (layoutReason[x.reason]) return layoutReason[x.reason];
        const object=/^Unsupported Word object: (\w+)\.$/.exec(x.reason)?.[1];
        if (object) {
            const names={drawing:'drawing or image',pict:'legacy picture',object:'embedded object',sym:'Word symbol',
                del:'tracked deletion',ins:'tracked insertion',footnoteReference:'footnote reference',endnoteReference:'endnote reference'};
            return 'Conversion does not support this '+(names[object]||'type of Word item')+'.';
        }
        return x.reason;
    }
    function node(tag, value, className) {
        const element=document.createElement(tag);
        element.textContent=value;
        if(className) element.className=className;
        return element;
    }
    const textValue=value=>value==='\t'?'Tab':value==='\n'?'Line break':
        value && !value.trim()?'Whitespace ('+value.length+' characters)':value;
    function renderAuditRow(group) {
        const x=group[0];
        const title=fieldControl(x)?'Word field instructions':kindLabel[x.kind]||(x.path?'Word item':'Word resource');
        const li=document.createElement('li');
        const heading=node('div','','word-audit-item-heading');
        heading.append(node('span',statusLabel[x.status]||'Audit note','word-audit-state'),node('strong',title));
        if (group.length>1) heading.append(node('span',group.length+' internal entries','word-audit-location'));
        li.append(heading,node('div',sourceLocation(x),'word-audit-location'),node('div',humanReason(x),'word-audit-reason'));
        if(x.text) li.append(node('div',(x.status==='changed'?'In Word: ':'')+textValue(x.text),'word-audit-excerpt'));
        if(x.status==='changed' && typeof x.htmlText==='string' && x.htmlText!==x.text)
            li.append(node('div','In HTML: '+(textValue(x.htmlText)||'(empty)'),'word-audit-excerpt'));
        const details=node('div','','word-audit-evidence');
        const reveal=node('button','Technical details');
        reveal.type='button';
        reveal.setAttribute('aria-expanded','false');
        const evidence=document.createElement('ul');
        evidence.hidden=true;
        reveal.onclick=()=>{
            evidence.hidden=!evidence.hidden;
            reveal.setAttribute('aria-expanded',String(!evidence.hidden));
        };
        details.append(reveal);
        for(const entry of group) {
            const item=document.createElement('li');
            item.append(node('code',entry.part+(entry.path||'')));
            if(entry.reason) item.append(node('div',entry.reason));
            evidence.append(item);
        }
        details.append(evidence);li.append(details);
        return li;
    }
    function refresh() {
        const q=search.value.trim().toLowerCase();
        const selected=filter.querySelector('input:checked')?.value||'all';
        const entries=current?.report.dispositions.concat(current.report.assets).filter(x=>(selected==='all'||x.status===selected)&&
            (!q||[x.part,x.path,x.kind,x.text,x.htmlText,x.reason,statusLabel[x.status],sourceLocation(x),humanReason(x),
                fieldControl(x)?'Word field instructions':kindLabel[x.kind]].some(v=>typeof v==='string' && v.toLowerCase().includes(q))))||[];
        const rows=[], fieldGroups=new Map();
        for(const x of entries) {
            const paragraph=x.path?.match(/^.*\/p\[\d+\](?=\/)/)?.[0];
            if(fieldControl(x)&&paragraph) {
                const key=x.part+paragraph;
                if(fieldGroups.has(key)) {fieldGroups.get(key).push(x);continue;}
                const group=[x];fieldGroups.set(key,group);rows.push(group);
            } else rows.push([x]);
        }
        offset=Math.min(offset,Math.max(0,Math.floor((rows.length-1)/pageSize)*pageSize));
        result.replaceChildren(...rows.slice(offset,offset+pageSize).map(renderAuditRow));
        result.scrollTop=0;
        $('word-preserve-range').textContent=rows.length
            ? (offset+1)+'–'+Math.min(offset+pageSize,rows.length)+' of '+rows.length : current ? 'No matching occurrences' : 'Convert a DOCX to see audit results';
        $('word-preserve-prev').disabled=!offset;
        $('word-preserve-next').disabled=offset+pageSize>=rows.length;
    }
    function invalidate() {
        ++version; current=null;offset=0;button.disabled=false;
        actions.forEach(x=>x.disabled=true);refresh();
        status.textContent='Choose a DOCX, then convert its structure.';
        document.dispatchEvent(new Event('word-preservation-invalidated'));
    }
    const select=file=>{
        selectedFile=file;invalidate();
        document.dispatchEvent(new Event('word-preservation-file'));
    };
    fileInput.addEventListener('change',()=>select(fileInput.files[0]));
    document.body.addEventListener('drop',e=>{
        const candidate=e.dataTransfer?.files?.[0];
        if (candidate && /\.docx$/i.test(candidate.name)) select(candidate);
    },true);
    async function convertSelected(){
        const original=selectedFile;
        if (!original || !original.name.toLowerCase().endsWith('.docx')) {
            status.textContent='Choose a .docx file above first.';return;
        }
        invalidate();
        const token=version;
        button.disabled=true;status.textContent='Reading Word structure locally…';
        try {
            if (original.size>32*1024*1024) throw Error('DOCX exceeds the 32 MiB input limit.');
            const converted=await WordPreservation.convert(await original.arrayBuffer());
            const report=await converted.review();
            if (token!==version) return;
            current={converted,report,name:original.name.replace(/\.docx$/i,'')};
            const counts={};
            for (const x of report.dispositions) counts[x.status]=(counts[x.status]||0)+1;
            const excluded=(counts['not-converted']||0)+report.assets.length;
            status.textContent=(counts.preserved||0)+' preserved occurrences · '+(counts.changed||0)+
                ' changed · '+excluded+' not converted (including resources) · '+report.extras.length+' unexpected HTML IDs';
            actions.forEach(x=>x.disabled=false);
            const suggested=excluded?'not-converted':counts.changed?'changed':'all';
            filter.querySelector('input[value="'+suggested+'"]').checked=true;
            refresh();
        } catch (error) {
            if (token===version) status.textContent='Conversion failed: '+error.message;
        } finally {if (token===version) button.disabled=false;}
    }
    function prepare(){
        if(current)return Promise.resolve(current);
        if(pending&&pending.file===selectedFile)return pending.promise;
        const entry={file:selectedFile};
        entry.promise=convertSelected().then(()=>entry.file===selectedFile?current:null).finally(()=>{
            if(pending===entry)pending=null;
        });
        pending=entry;
        return entry.promise;
    }
    button.onclick=()=>prepare();
    actions[0].onclick=()=>{if(current)download(current.name+'-structure.html',current.converted.html,'text/html;charset=utf-8');};
    actions[1].onclick=()=>{if(current)download(current.name+'-audit.json',JSON.stringify(current.report,null,2),'application/json');};
    actions[2].onclick=async ()=>{
        const run=current;
        if (!run) return;
        actions[2].disabled=true;
        status.textContent='Preparing the separate Word review copy…';
        try {
            const review=await run.converted.highlighted();
            if (current!==run) return;
            run.report=review.report;
            download(run.name+'-review.docx',review.bytes,'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
            const counts=review.counts;
            const summary=counts
                ? counts.yellow+' yellow (changed), '+counts.magenta+' magenta (not converted), '+counts.unmarked+' without a printable mark.'
                : review.marked+' issues marked.';
            status.textContent='Word to HTML review: '+summary+' For text that reached HTML but not CAPS, use Step 3: Export and verify.';
            refresh();
        } catch(error) {
            if (current===run) status.textContent='Word review copy failed: '+error.message;
        } finally {if(current===run)actions[2].disabled=false;}
    };
    filter.addEventListener('change',()=>{offset=0;refresh();});
    search.addEventListener('input',()=>{offset=0;refresh();});
    $('word-preserve-prev').onclick=()=>{offset-=pageSize;refresh();};
    $('word-preserve-next').onclick=()=>{offset+=pageSize;refresh();};
    invalidate();
    return {get:()=>current,prepare,selected:()=>selectedFile};
})();
