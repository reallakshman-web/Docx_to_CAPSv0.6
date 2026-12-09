(() => {
    'use strict';
    const $=id=>document.getElementById(id);
    const root=$('tab-docx-caps');
    root.innerHTML=`
      <header class="conversion-intro">
        <h2>Docx to CAPS conversion</h2>
        <p>Review what Word contributed, map the fields explicitly, then export CAPS and its audit.</p>
        <button type="button" id="conversion-open">Choose Word document</button>
        <nav aria-label="Conversion steps" class="conversion-steps">
          <a href="#conversion-source">1. Review Word</a>
          <a href="#conversion-map" aria-current="step">2. Map to CAPS</a>
          <a href="#conversion-export">3. Export and verify</a>
        </nav>
      </header>
      <section id="conversion-source" class="conversion-step">
        <h3 tabindex="-1">1. Review the Word conversion</h3>
        <p>Check the Word-to-HTML audit here. To review what reached CAPS in yellow and green, use the Word transfer review in Step 3.</p>
        <div id="conversion-source-slot"></div>
        <button type="button" id="conversion-continue" disabled>Use this conversion for CAPS mapping</button>
      </section>
      <section id="conversion-map" class="conversion-step">
        <h3 tabindex="-1">2. Map the tables to CAPS</h3>
        <p>Load a Word source, then choose a preset. Only fields supported by that source are filled.</p>
        <button type="button" id="conversion-open-find" aria-controls="conversion-find" aria-expanded="false">Find in Word or CAPS mapping</button>
        <div id="conversion-find" hidden></div>
        <div id="conversion-map-slot"></div>
        <section id="conversion-next-card" class="caps-source-card conversion-next-card" aria-labelledby="conversion-next-heading">
          <h4 id="conversion-next-heading">Next step</h4>
          <p id="conversion-export-readiness" role="status"></p>
          <button type="button" id="conversion-recommended"></button>
        </section>
        <button type="button" id="conversion-export-next">Continue to export</button>
      </section>
      <section id="conversion-export" class="conversion-step">
        <h3 tabindex="-1">3. Export and verify</h3>
        <p>Review the eligible rows and download CSV or XLSX, then download the Word transfer review. Yellow means preserved in HTML but not fully exported to CAPS; green means traced to the exported file; pink flags Word content that did not reach HTML.</p>
        <section class="caps-source-card conversion-next-card" aria-labelledby="conversion-export-next-heading">
          <h4 id="conversion-export-next-heading">Next step for export</h4>
          <p id="conversion-export-guide" role="status"></p>
          <div class="conversion-export-actions">
            <button type="button" id="conversion-export-action"></button>
            <button type="button" id="conversion-export-secondary" hidden></button>
          </div>
        </section>
        <section id="conversion-data-check" class="caps-source-card" aria-labelledby="conversion-data-heading" hidden>
          <h4 id="conversion-data-heading" tabindex="-1">Data check before export</h4>
          <p id="conversion-data-summary" role="status"></p>
          <ul id="conversion-data-gaps"></ul>
          <details id="conversion-data-details"><summary>See unresolved fields</summary><ul id="conversion-data-fields"></ul></details>
        </section>
        <button type="button" id="conversion-back-map" hidden>Back to mapping</button>
        <div id="conversion-export-slot"></div>
      </section>`;
    const find=CapsFind.mount($('conversion-find'),$('conversion-open-find'));
    const panes=[
        ['conversion-source-slot',$('word-preserve-panel')],
        ['conversion-map-slot',$('caps-explicit-panel')],
        ['conversion-export-slot',$('caps-typed-prepare').closest('details')],
    ].map(([slot,pane])=>{
        const home=document.createComment('Legacy location of shared conversion panel');
        pane.before(home);
        return {slot:$(slot),pane,home,wasOpen:false};
    });
    let mounted=false;
    document.addEventListener('doc2table-view',({detail})=>{
        const active=detail==='docx-caps';
        if(active===mounted)return;
        mounted=active;
        for(const {slot,pane,home} of panes) {
            if(active)slot.append(pane);
            else home.after(pane);
        }
        if(active)$('caps-map-status').after($('conversion-next-card'));
        else $('conversion-export-next').before($('conversion-next-card'));
        for(const entry of panes) {
            if(active){entry.wasOpen=entry.pane.open;entry.pane.open=true;}
            else entry.pane.open=entry.wasOpen;
        }
        sync();
    });
    function go(section){
        for(const link of root.querySelectorAll('.conversion-steps a')){
            if(link.getAttribute('href')==='#'+section)link.setAttribute('aria-current','step');
            else link.removeAttribute('aria-current');
        }
        const heading=$(section).querySelector('h3');
        heading.focus({preventScroll:true});
        heading.scrollIntoView({block:'start'});
    }
    function focusControl(id){
        const el=$(id);
        if(!el)return;
        if(el.closest('#conversion-export'))$('conversion-export-slot').querySelector('details').open=true;
        for(let p=el.parentElement;p;p=p.parentElement)if(p.tagName==='DETAILS')p.open=true;
        el.focus({preventScroll:true});el.scrollIntoView({block:'center'});
    }
    function goExport(){
        $('conversion-export-slot').querySelector('details').open=true;
        sync();
        go('conversion-export');
    }
    $('conversion-open').onclick=()=>$('fileInput').click();
    const sourceReady=$('word-preserve-html'), previewReady=$('caps-map-evidence');
    const classFields=new Set(['Class number','Rev.','Ca (mm)','Ca (in)','Rating']);
    const known=new Set(['mapped','explicit-db-null','explicit-source-null']);
    function renderDataCheck(preview){
        const box=$('conversion-data-check'), gaps=$('conversion-data-gaps'), fields=$('conversion-data-fields');
        box.hidden=!preview;
        gaps.replaceChildren();fields.replaceChildren();
        if(!preview)return null;
        const li=(text,host)=>{const node=document.createElement('li');node.textContent=text;host.append(node);};
        const unresolved=new Map(), duplicates=new Set();
        let affected=0;
        for(const row of preview.records){
            const missing=row.fields.filter(field=>!known.has(field.status));
            if(missing.length||row.disposition==='duplicate-source-key')affected++;
            if(row.disposition==='duplicate-source-key')duplicates.add(row);
            for(const f of missing)unresolved.set(f.column,(unresolved.get(f.column)||0)+1);
        }
        const classes=[...unresolved.keys()].filter(x=>classFields.has(x)), catalog=[...unresolved.keys()].filter(x=>!classFields.has(x));
        const summary=$('conversion-data-summary');
        summary.textContent=preview.records.length
            ? preview.records.length+' mapped candidate rows; '+affected+' have unresolved data or duplicate keys before export rules are applied.'
            : 'No CSV rows mapped in this selection. Check source issues or assembly uses below.';
        if(classes.length)li('Check Piping class profile: '+classes.join(', '),gaps);
        if(catalog.length)li(preview.db
            ? 'Review catalog bindings, missing values, or nonunique catalog keys for '+catalog.length+' fields.'
            : 'No catalog is loaded. Load and bind a catalog for '+catalog.length+' unresolved component fields.',gaps);
        if(duplicates.size)li(duplicates.size+' rows carry a duplicate source key.',gaps);
        if(preview.issues.length)li(preview.issues.length+' source issues need review.',gaps);
        if(preview.unclassifiedTables.length)li(preview.unclassifiedTables.length+' source tables are outside this mapping.',gaps);
        for(const warning of preview.warnings||[])li(warning,gaps);
        for(const [column,count] of unresolved)li(column+': '+count+' rows.',fields);
        $('conversion-data-details').hidden=!unresolved.size;
        return {classes,catalog,duplicates:duplicates.size,affected,precision:preview.records.some(r=>
            r.fields.some(f=>f.status==='profile-precision-required'))};
    }
    let recommendation=null;
    const recommend=(label,action)=>{recommendation=action;$('conversion-recommended').textContent=label;};
    $('conversion-recommended').onclick=()=>recommendation?.();
    const sync=()=>{
        // Legacy tabs temporarily own the controls; reconcile when this workspace remounts.
        if(!mounted)return;
        find.refresh();
        $('conversion-continue').disabled=sourceReady.disabled;
        const preview=CapsMappingUI.get(),ready=!!preview;
        const gaps=renderDataCheck(preview), state=CapsMappingUI.progress(), csv=$('caps-typed-csv'), audit=$('caps-typed-audit');
        const summary=$('conversion-export-readiness');
        if(!ready){
            summary.textContent=state.selected?'Convert the current selection to see which rows are ready.':
                state.source?'Pick a preset and a matching section to map.':'Load Word to find its tables and class data.';
            if(!state.source)recommend('Go to Word file picker',()=>focusControl('caps-map-choose-word'));
            else if(!state.selected)recommend('Choose a mapping preset',()=>{
                const first=$('caps-matrix-presets').querySelector('button');first.focus({preventScroll:true});first.scrollIntoView({block:'center'});
            });
            else recommend('Review and map selection',()=>focusControl('caps-map-convert'));
        }else{
            const format=$('caps-word-ca-format'), explicit=$('caps-class-enabled').checked;
            summary.textContent=preview.records.length+' mapped · '+gaps.affected+' need review before export'+
                (preview.unclassifiedTables.length?' · '+preview.unclassifiedTables.length+' other tables outside this selection':'')+'.';
            if(!csv.disabled)recommend('Go to CSV / XLSX downloads',()=>focusControl('caps-typed-csv'));
            else if(gaps.classes.length){
                const canEnterCa=state.identity&&gaps.classes.some(x=>x==='Ca (mm)'||x==='Ca (in)');
                if(gaps.catalog.length&&!state.catalog)summary.textContent+=' Also needed: approved catalogue.';
                if(canEnterCa&&!explicit){
                    recommend(gaps.precision?'Set inch output precision':'Confirm corrosion allowance',()=>{
                        if(gaps.precision){format.open=true;focusControl('caps-word-ca-places');}else focusControl('caps-word-ca');
                    });
                }else{
                    recommend('Review piping class inputs',()=>focusControl(explicit?'caps-class-fields':'caps-class-enabled'));
                }
            }else if(gaps.catalog.length&&!state.catalog)recommend('Load approved catalogue',()=>focusControl('caps-map-db'));
            else if(gaps.catalog.length&&state.catalog&&[...$('caps-map-bindings').querySelectorAll('select')].some(el=>
                !el.value&&gaps.catalog.includes(el.dataset.capsColumn))){
                recommend('Review catalogue bindings',()=>{
                    const select=[...$('caps-map-bindings').querySelectorAll('select')].find(el=>
                        !el.value&&gaps.catalog.includes(el.dataset.capsColumn));
                    if(select)focusControl(select.id);
                });
            }else if(gaps.catalog.length||gaps.duplicates||!preview.records.length){
                recommend('Review mapping and unresolved fields',()=>{goExport();$('conversion-data-details').open=true;focusControl('conversion-data-heading');});
            }else if(!audit.disabled){
                recommend('Review why rows were rejected',()=>focusControl('caps-typed-audit'));
            }else if(CapsExportProgress.rejectedLayout()||root.querySelector(
                '[data-caps-export-layout]:not([data-caps-export-layout="'+preview.profile+'"])[aria-pressed="true"]')){
                recommend('Go to matching export preset',()=>focusControl(
                    root.querySelector('[data-caps-export-layout="'+preview.profile+'"]').id));
            }else if($('caps-policy-confirm').checked||$('caps-typed-policy').files.length){
                recommend('Go to export check',()=>focusControl('caps-typed-prepare'));
            }else{
                recommend('Set up export profile',()=>{
                    goExport();
                    const active=$('caps-policy-draft').hidden?root.querySelector('[data-caps-export-layout="'+preview.profile+'"]'):$('caps-policy-authority');
                    if(active)focusControl(active.id);
                });
            }
        }
        renderExportNext(preview,gaps);

        $('conversion-back-map').hidden=ready&&!gaps?.affected;
    };
    function renderExportNext(preview,gaps){
        const guide=$('conversion-export-guide'), next=$('conversion-export-action'), secondary=$('conversion-export-secondary');
        const use=(label,id,desc)=>{next.textContent=label;next.onclick=()=>focusControl(id);guide.textContent=desc;};
        secondary.hidden=true;
        if(!preview){
            if(!$('caps-map-recheck').hidden){
                use('Go to recheck mapped rows','caps-map-recheck',CapsMappingUI.progress().catalog?'Catalogue loaded. Your selections were kept. Review column bindings and recheck the mapped rows before exporting.':
                    'Catalogue removed. Your selections were kept. Recheck the mapped rows to see what Word alone supports.');
                return;
            }
            use('Back to mapping options','conversion-recommended','No current mapping. Go back to Step 2 and select Convert this section to CAPS.');
            return;
        }
        const result=CapsExportProgress.get();
        if(result?.rows){
            const summary=result.rows+' rows ready to download'+(result.rejected?' · '+result.rejected+' rejected':'')+'.'+
                (result.provisional?' Provisional benchmark; not for production.':'');
            if(result.downloaded&&!$('caps-typed-word-review').disabled){
                use('Go to Word transfer review','caps-typed-word-review',summary+' The downloaded rows can now be marked in Word.');
            }else use('Go to XLSX download','caps-typed-xlsx',summary+' Choose XLSX to preserve identifiers.');
            secondary.textContent='Go to export audit';secondary.hidden=false;
            secondary.onclick=()=>focusControl('caps-typed-audit');
            return;
        }
        if(result){
            if(!preview.db&&gaps.catalog.length){
                use('Go to catalogue picker','caps-map-db','0 of '+result.rejected+' checked rows can export. No component catalogue is loaded. '+
                    gaps.catalog.length+' component fields are unresolved. The export preset does not supply these values.');
                secondary.hidden=false;secondary.textContent='Go to export audit';
                secondary.onclick=()=>focusControl('caps-typed-audit');
                return;
            }
            use('Go to export audit','caps-typed-audit','0 rows are exportable. The audit lists why each row was rejected.');
            if(gaps.affected){
                secondary.hidden=false;secondary.textContent='Return to mapping fixes';
                secondary.onclick=()=>focusControl('conversion-recommended');
            }
            return;
        }
        const preset=root.querySelector('[data-caps-export-layout="'+preview.profile+'"]');
        const draft=root.querySelector('[data-caps-export-layout][aria-pressed="true"]');
        const policyFile=$('caps-typed-policy').files.length>0;
        if(CapsExportProgress.rejectedLayout()||draft&&draft!==preset){
            use('Go to matching export preset',preset.id,'The mapping uses '+(preview.profile==='caps-30'?'30':'28')+
                ' columns. Select the matching preset or upload a matching policy.');
        }else if(draft&&!$('caps-policy-confirm').checked){
            const field=['caps-policy-authority','caps-policy-version'].find(id=>!$(id).value.trim());
            use(field?'Go to approval details':'Go to rule confirmation',field||'caps-policy-confirm',
                'Review and confirm this export profile. It does not supply component data.');
        }else if(draft||policyFile){
            use('Go to export row check','caps-typed-prepare',
                (gaps.affected?gaps.affected+' rows still need data review. The check will show what can be exported.':'Check which rows meet this export profile.'));
        }else{
            use('Go to matching export preset',preset.id,'Choose the matching preset or load an approved export policy.');
        }
        if(gaps.affected){
            secondary.hidden=false;
            if(!preview.db&&gaps.catalog.length){
                secondary.textContent='Go to catalogue picker';
                secondary.onclick=()=>focusControl('caps-map-db');
            }else{
                secondary.textContent='Go to mapping fixes';
                secondary.onclick=()=>focusControl('conversion-recommended');
            }
        }
    }
    const observer=new MutationObserver(sync);
    for(const button of [sourceReady,previewReady,$('caps-typed-csv'),$('caps-typed-audit')])
        observer.observe(button,{attributes:true,attributeFilter:['disabled']});
    document.addEventListener('caps-mapping-invalidated',()=>queueMicrotask(sync));
    document.addEventListener('caps-export-progress',()=>queueMicrotask(sync));
    document.addEventListener('caps-catalog-changed',()=>queueMicrotask(sync));
    document.addEventListener('caps-catalog-rechecked',()=>{if(mounted)goExport();});
    $('conversion-export-slot').addEventListener('input',()=>queueMicrotask(sync));
    $('conversion-export-slot').addEventListener('change',()=>queueMicrotask(sync));
    $('conversion-export-slot').addEventListener('click',e=>{
        if(e.target.closest('[data-caps-export-layout]'))queueMicrotask(sync);
    });
    sync();
    $('conversion-continue').onclick=()=>{$('caps-map-use-current').click();go('conversion-map');};
    $('conversion-export-next').onclick=goExport;
    $('conversion-back-map').onclick=()=>go('conversion-map');
    for(const link of root.querySelectorAll('.conversion-steps a'))link.addEventListener('click',e=>{
        e.preventDefault();
        const section=link.getAttribute('href').slice(1);
        if(section==='conversion-map'&&WordPreservationUI.selected())$('caps-map-use-current').click();
        if(section==='conversion-export')goExport();else go(section);
    });
})();
