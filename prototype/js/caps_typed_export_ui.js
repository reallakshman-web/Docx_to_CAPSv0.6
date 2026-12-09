(() => {
    'use strict';
    const $=s=>document.getElementById(s);
    const panel=$('caps-typed-export-template').content.firstElementChild.cloneNode(true);
    $('caps-explicit-panel').append(panel);
    const message=$('caps-typed-state'), policy=$('caps-typed-policy');
    const buttons=['caps-typed-csv','caps-typed-xlsx','caps-typed-audit'].map($);
    const wordButton=$('caps-typed-word-review'), originalButton=$('caps-typed-original-review');
    const originalInput=$('caps-original-docx'), linksInput=$('caps-original-links'), originalStatus=$('caps-original-status');
    const linkAuditButton=$('caps-typed-original-link-audit');
    let linking=false, linkAudit=null;
    function resetLinkAudit(){
        linkAudit=null;linkAuditButton.disabled=true;
    }
    function refreshOriginal(){
        originalButton.disabled=linking||!pending||!originalInput.files[0]||!linksInput.files[0];
    }
    originalInput.onchange=linksInput.onchange=()=>{
        originalStatus.textContent='';resetLinkAudit();refreshOriginal();
    };
    let pending=null, generation=0, checkedLayout=null;
    const publish=()=>document.dispatchEvent(new Event('caps-export-progress'));
    window.CapsExportProgress={get:()=>pending?{
        rows:pending.evidence.accepted.length,rejected:pending.evidence.rejected.length,
        downloaded:!!pending.evidence.outputs,provisional:pending.evidence.provisional
    }:null, rejectedLayout:()=>checkedLayout};
    const describeMarks=({green,yellow,magenta,unmarked})=>green+' green and '+yellow+' yellow text runs. '+
        magenta+' pink Word-to-HTML omission locations. '+
        (unmarked?unmarked+' other omissions have no separate visible location; see the Word-to-HTML audit. ':'');
    const matchingWord=run=>{
        const word=WordPreservationUI.get();
        return word&&run&&word.report.revision===run.evidence.wordSha&&word.report.htmlSha256===run.evidence.htmlSha?word:null;
    };
    const remove=()=>{
        pending=null;checkedLayout=null;generation++;
        buttons.forEach(b=>b.disabled=true);wordButton.disabled=true;originalStatus.textContent='';resetLinkAudit();refreshOriginal();
        message.textContent='Run explicit mapping, then apply the current export profile.';publish();
    };
    const profileEditor=CapsExportProfileUI.attach(panel,remove);
    policy.onchange=()=>{profileEditor.useFile();remove();};
    document.addEventListener('caps-mapping-invalidated',remove);
    $('caps-typed-prepare').onclick=async ()=>{
        remove();const attempt=generation;
        try {
            const preview=CapsMappingUI.get(), file=policy.files[0];
            if(!preview)throw Error('No current mapping. Convert a section in Step 2 before checking exportable rows.');
            let raw;
            if(profileEditor.active())raw=profileEditor.serialize();
            else {
                if(!file)throw Error('Choose an approved export profile for the current CAPS layout, or create one from a preset above.');
                if(file.size>1048576)throw Error('Export profile exceeds the allowed size.');
                raw=await file.text();
            }
            const layout=JSON.parse(raw)?.profile;
            if(attempt!==generation||preview!==CapsMappingUI.get())return;
            if(layout&&layout!==preview.profile)checkedLayout=layout;
            const evidence=await CapsTypedExport.prepare(preview,raw);
            if(attempt!==generation||preview!==CapsMappingUI.get())return;
            pending={preview,evidence};wordButton.disabled=!matchingWord(pending);refreshOriginal();
            message.textContent=evidence.accepted.length+' rows exportable · '+evidence.rejected.length+' rejected · '+
                evidence.issues.length+' source issues · '+evidence.unclassifiedTables.length+' unmapped tables. '+
                (evidence.provisional?'Provisional benchmark output, not approved for production. ':'')+
                (evidence.partial?'Partial output, not a complete conversion. ':'Selected scope accounted for. ')+
                (evidence.accepted.length?'CSV and XLSX are ready to download.':'No CSV or XLSX is available. Download the export audit to see why rows were skipped.');
            buttons[0].disabled=buttons[1].disabled=!evidence.accepted.length;
            buttons[2].disabled=false;
        }catch(error){if(attempt===generation)message.textContent=error.message;}
        finally{if(attempt===generation)publish();}
    };
    function download(name,data,mime){
        const url=URL.createObjectURL(new Blob([data],{type:mime})), a=document.createElement('a');
        a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),30000);
    }
    async function write(format){
        const run=pending;
        if(!run||run.preview!==CapsMappingUI.get()){remove();return;}
        const stem=run.evidence.provisional?(run.evidence.partial?'CAPS_PROVISIONAL_PARTIAL':'CAPS_PROVISIONAL'):(run.evidence.partial?'CAPS_PARTIAL':'CAPS');
        try {
            const file=format==='xlsx'?await CapsTypedExport.xlsx(run.evidence):CapsTypedExport.csv(run.evidence);
            const bytes=typeof file==='string'?new TextEncoder().encode(file):file;
            const digest=await XYInventory.hash(bytes);
            if(run!==pending||run.preview!==CapsMappingUI.get())return;
            const name=stem+'.'+format;
            download(name,bytes,format==='xlsx'?'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':'text/csv;charset=utf-8');
            run.evidence.outputs={...run.evidence.outputs,[format]:{file:name,digest,rows:run.evidence.accepted.length}};
            publish();
            if(linkAudit){resetLinkAudit();originalStatus.textContent='Export changed. Download the original Word review again to refresh source links.';}
        }catch(error){if(run===pending)message.textContent=error.message;}
    }
    originalButton.onclick=async()=>{
        const run=pending, original=originalInput.files[0], links=linksInput.files[0];
        if(!run||run.preview!==CapsMappingUI.get()||!original||!links||linking)return;
        const outputs=run.evidence.outputs;
        const current=()=>run===pending&&run.preview===CapsMappingUI.get()&&run.evidence.outputs===outputs&&
            originalInput.files[0]===original&&linksInput.files[0]===links;
        linking=true;resetLinkAudit();refreshOriginal();originalStatus.textContent='Checking the original Word file and source links.';
        try{
            if(!/\.docx$/i.test(original.name)||original.size>32*1024*1024||links.size>8*1024*1024)
                throw Error('Select a DOCX up to 32 MiB and its JSON source links up to 8 MiB.');
            const converted=await WordPreservation.convert(await original.arrayBuffer());
            const report=await converted.review();
            const transfer=CapsTypedExport.linkOriginalWord(CapsTypedExport.wordTransferEvidence(run.evidence),report,JSON.parse(await links.text()));
            if(!current())return;
            const result=await converted.capsHighlighted(transfer,report);
            if(!current())return;
            const name=original.name.replace(/\.docx$/i,'');
            download(name+(run.evidence.provisional?'-provisional':'')+'-CAPS-original-review.docx',result.bytes,
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
            const count=transfer.linkBreakdown;
            originalStatus.textContent='Original review: '+describeMarks(result.counts)+
                (outputs?count.direct+' direct, '+count.point+' exact point-range, '+(count.rangeEndpoint+count.rangeInterior)+
                    ' interval-derived (not marked green), '+count.unlinked+' untraced Word-backed fields.':
                    'Download CSV or XLSX first to mark exported values green.');
            if(outputs){
                linkAudit={schema:'caps-original-link-audit/v1',outputs,originalWordSha:report.revision,
                    originalHtmlSha:report.htmlSha256,workingWordSha:run.evidence.wordSha,workingHtmlSha:run.evidence.htmlSha,
                    provisional:run.evidence.provisional,counts:count,directSources:transfer.exported,derived:transfer.derivedGroups,unresolved:transfer.unresolved};
                linkAuditButton.disabled=false;
            }
        }catch(error){if(current())originalStatus.textContent=error.message;}
        finally{if(!current()&&run===pending&&!originalStatus.textContent)originalStatus.textContent='Inputs changed; run the original review again.';
            linking=false;refreshOriginal();}
    };
    linkAuditButton.onclick=()=>{
        if(linkAudit)download('CAPS-original-source-link-audit.json',JSON.stringify(linkAudit,null,2),'application/json');
    };
    wordButton.onclick=async()=>{
        const run=pending, word=matchingWord(run);
        if(!word||run.preview!==CapsMappingUI.get()){wordButton.disabled=true;return;}
        const outputs=run.evidence.outputs;
        wordButton.disabled=true;
        try {
            const result=await word.converted.capsHighlighted(CapsTypedExport.wordTransferEvidence(run.evidence),word.report);
            if(run!==pending||word!==matchingWord(run)||run.preview!==CapsMappingUI.get())return;
            if(run.evidence.outputs!==outputs){
                message.textContent='An export changed while the review was being made. Download the Word review again.';return;
            }
            download(word.name+(run.evidence.provisional?'-provisional':'')+'-CAPS-transfer-review.docx',
                result.bytes,'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
            message.textContent='Word review: '+describeMarks(result.counts)+
                (run.evidence.provisional?'CAPS export is provisional. ':'')+
                (!outputs?'Download CSV or XLSX first to mark exported values green.':'');
        }catch(error){if(run===pending)message.textContent=error.message;}
        finally{if(run===pending)wordButton.disabled=!matchingWord(run);}
    };
    buttons[0].onclick=()=>write('csv');
    buttons[1].onclick=()=>write('xlsx');
    buttons[2].onclick=()=>{
        if(!pending||pending.preview!==CapsMappingUI.get()){remove();return;}
        download('CAPS_export_audit.json',JSON.stringify(pending.evidence,null,2),'application/json');
    };
})();
