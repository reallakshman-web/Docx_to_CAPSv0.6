const WordPreservationUI = (() => {
    'use strict';
    const $=id=>document.getElementById(id);
    document.getElementById('xy-audit').before(document.getElementById('word-preserve-template').content.cloneNode(true));
    const button=$('word-preserve-run'), fileInput=$('fileInput'), status=$('word-preserve-status');
    const filter=$('word-preserve-filter'), search=$('word-preserve-search'), result=$('word-preserve-results');
    const actions=['word-preserve-html','word-preserve-audit','word-preserve-docx'].map($);
    const pageSize=50;
    let version=0, current=null, offset=0, selectedFile=fileInput.files[0];
    const download=(name,data,type)=>{
        const anchor=document.createElement('a'), url=URL.createObjectURL(new Blob([data],{type}));
        anchor.href=url;anchor.download=name;anchor.click();setTimeout(()=>URL.revokeObjectURL(url),30000);
    };
    function refresh() {
        const q=search.value.trim().toLowerCase();
        const selected=filter.querySelector('input:checked')?.value||'all';
        const rows=current?.report.dispositions.concat(current.report.assets).filter(x=>(selected==='all'||x.status===selected)&&
            (!q||[x.part,x.path,x.kind,x.text,x.reason].some(v=>v?.toLowerCase().includes(q))))||[];
        offset=Math.min(offset,Math.max(0,Math.floor((rows.length-1)/pageSize)*pageSize));
        result.replaceChildren(...rows.slice(offset,offset+pageSize).map(x=>{
            const li=document.createElement('li');
            li.textContent=x.status+' | '+x.part+(x.path||'')+' | '+(x.reason || x.kind)+(x.text?' | '+x.text:'');
            return li;
        }));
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
    fileInput.addEventListener('change',()=>{selectedFile=fileInput.files[0];invalidate();});
    document.body.addEventListener('drop',e=>{
        const candidate=e.dataTransfer?.files?.[0];
        if (candidate && /\.docx$/i.test(candidate.name)) {selectedFile=candidate;invalidate();}
    },true);
    button.onclick=async ()=>{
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
    };
    actions[0].onclick=()=>{if(current)download(current.name+'-structure.html',current.converted.html,'text/html;charset=utf-8');};
    actions[1].onclick=()=>{if(current)download(current.name+'-audit.json',JSON.stringify(current.report,null,2),'application/json');};
    actions[2].onclick=async ()=>{
        const run=current;
        if (!run) return;
        actions[2].disabled=true;
        const prior=status.textContent;
        status.textContent='Preparing the separate Word review copy…';
        try {
            const review=await run.converted.highlighted();
            if (current!==run) return;
            run.report=review.report;
            download(run.name+'-review.docx',review.bytes,'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
            status.textContent='Review copy: '+review.marked+' issues marked. '+prior;
        } catch(error) {
            if (current===run) status.textContent='Word review copy failed: '+error.message;
        } finally {if(current===run)actions[2].disabled=false;}
    };
    filter.addEventListener('change',()=>{offset=0;refresh();});
    search.addEventListener('input',()=>{offset=0;refresh();});
    $('word-preserve-prev').onclick=()=>{offset-=pageSize;refresh();};
    $('word-preserve-next').onclick=()=>{offset+=pageSize;refresh();};
    invalidate();
    return {get:()=>current};
})();
