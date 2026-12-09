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
          <a href="#conversion-map">2. Map to CAPS</a>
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
        <div id="conversion-map-slot"></div>
        <p id="conversion-export-readiness" role="status"></p>
        <button type="button" id="conversion-export-next">Continue to export</button>
      </section>
      <section id="conversion-export" class="conversion-step">
        <h3 tabindex="-1">3. Export and verify</h3>
        <p>Review the eligible rows and download CSV or XLSX, then download the Word transfer review. Yellow means preserved in HTML but not fully exported to CAPS; green means traced to the exported file; pink flags Word content that did not reach HTML.</p>
        <p id="conversion-export-guide" role="status"></p>
        <section id="conversion-data-check" class="caps-source-card" aria-labelledby="conversion-data-heading" hidden>
          <h4 id="conversion-data-heading">Data check before export</h4>
          <p id="conversion-data-summary" role="status"></p>
          <ul id="conversion-data-gaps"></ul>
          <details id="conversion-data-details"><summary>See unresolved fields</summary><ul id="conversion-data-fields"></ul></details>
        </section>
        <button type="button" id="conversion-back-map" hidden>Back to mapping</button>
        <div id="conversion-export-slot"></div>
      </section>`;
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
        for(const entry of panes) {
            if(active){entry.wasOpen=entry.pane.open;entry.pane.open=true;}
            else entry.pane.open=entry.wasOpen;
        }
    });
    function go(section){
        const heading=$(section).querySelector('h3');
        heading.focus({preventScroll:true});
        heading.scrollIntoView({block:'start'});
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
        if(!preview)return;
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
    }
    const sync=()=>{
        $('conversion-continue').disabled=sourceReady.disabled;
        const preview=CapsMappingUI.get(),ready=!!preview;
        renderDataCheck(preview);
        $('conversion-export-readiness').textContent=ready?'Mapping ready for export review.':
            'No current mapping. Convert a section first to make its rows available for export.';
        $('conversion-export-guide').textContent=ready?'Create or load an approved export profile, then check rows and download.':
            'No current mapping. Go back to Step 2 and select Convert this section to CAPS.';
        $('conversion-back-map').hidden=ready;
    };
    const observer=new MutationObserver(sync);
    for(const button of [sourceReady,previewReady]) observer.observe(button,{attributes:true,attributeFilter:['disabled']});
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
