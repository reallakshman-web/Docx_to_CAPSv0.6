const CapsMappingUI = (() => {
    'use strict';
    const $=id=>document.getElementById(id);
    const root=$('tab-caps'), template=$('caps-mapping-template');
    const panel=template.content.firstElementChild.cloneNode(true);
    root.before(panel);
    panel.hidden=true;
    document.addEventListener('doc2table-view',e=>{panel.hidden=!['caps','docx-caps'].includes(e.detail);});
    const form=$('caps-map-form'), message=$('caps-map-status'), preview=$('caps-map-preview');
    const table=$('caps-map-table'), bindingArea=$('caps-map-bindings');
    const sourceState=$('caps-source-state'), fileInput=$('fileInput'), useCurrent=$('caps-map-use-current'),
        mappingSettings=$('caps-matrix-settings'), chooseWord=$('caps-map-choose-word');
    let choosingWord=false, loadingWord=0;
    function syncFileChoice(){useCurrent.hidden=!WordPreservationUI.selected();}
    chooseWord.onclick=()=>{choosingWord=true;fileInput.click();};
    fileInput.addEventListener('cancel',()=>{choosingWord=false;});
    document.addEventListener('word-preservation-file',()=>{
        syncFileChoice();
        if(choosingWord){choosingWord=false;if(WordPreservationUI.selected())loadSource(true);return;}
        if(loadingWord){++sourceVersion;loadingWord=0;sourceControls(null);}
        if(!source)sourceState.textContent=WordPreservationUI.selected()
            ?'Word file selected. Use it to find tables and start mapping.'
            :'Choose a Word document to find tables and fill a preset.';
    });
    syncFileChoice();
    form.addEventListener('invalid',e=>{
        if(mappingSettings.contains(e.target))mappingSettings.open=true;
    },true);
    let source=null, database=null, result=null, sourceVersion=0, dbVersion=0, liveRun=null, sourcePreset=null;
    const saved=[];
    const catalogueNotice=$('caps-catalog-import-status'), recheck=$('caps-map-recheck');
    let pendingRecheck=null;
    const clearRecheck=()=>{pendingRecheck=null;recheck.hidden=true;};
    function bindings(){
        return Object.fromEntries([...bindingArea.querySelectorAll('select')]
            .filter(node=>node.value).map(node=>[node.dataset.capsColumn,node.value]));
    }
    let recipes=[], presetChoices=[], userTable='', activePreset=null, recipeAttempt=0, suggestedFields=new Set();
    const presetFile=$('caps-preset-file'), sectionChoice=$('caps-preset-section'), sectionLabel=$('caps-preset-section-label'),
        presetResult=$('caps-preset-result');
    const option=(list,label,value)=>list.append(new Option(label,value));
    const fail=e=>{message.textContent=e.message;};
    const tablePreview=$('caps-table-preview'), tableHead=$('caps-table-preview-head'), tableBody=$('caps-table-preview-body'),
        tableSummary=$('caps-table-preview-summary'), back=$('caps-table-preview-previous'), forward=$('caps-table-preview-next'),
        jump=$('caps-table-preview-mapped');
    const previewPageSize=12;
    let previewOffset=0;
    const whole=s=>/^\d+$/.test(s??'')&&Number(s)>0?Number(s):null;
    function renderTable(reset=false){
        if(reset)previewOffset=0;
        const selected=source?.tables.find(t=>t.id===table.value);
        tablePreview.hidden=!selected;
        tableHead.replaceChildren();tableBody.replaceChildren();
        if(!selected)return;
        const length=selected.rows.length;
        previewOffset=Math.min(previewOffset,Math.floor(Math.max(0,length-1)/previewPageSize)*previewPageSize);
        const rows=CapsExplicit.previewRows(source,selected,previewOffset,previewPageSize);
        const first=whole(value('firstRow')),last=whole(value('lastRow'));
        const mode=value('sourceMode'),codeFirst=whole(value(mode==='matrix'?'firstSizeColumn':'mescColumn')),
            codeLast=mode==='matrix'?whole(value('lastSizeColumn')):codeFirst;
        const mapped=first!==null&&last!==null&&last>=first&&last<=length;
        const width=Math.max(0,...rows.map(row=>row.length));
        const push=(row,tag,text)=>{const cell=document.createElement(tag);cell.textContent=text;row.append(cell);return cell;};
        const header=tableHead.insertRow();
        push(header,'th','Word row').scope='col';
        for(let j=1;j<=width;j++)push(header,'th',String(j)).scope='col';
        rows.forEach((cells,i)=>{
            const row=tableBody.insertRow(),number=previewOffset+i+1;
            row.dataset.previewRow=String(number);
            const inScope=mapped&&number>=first&&number<=last;
            if(inScope)row.classList.add('caps-preview-mapped-row');
            push(row,'th',String(number)).scope='row';
            for(let j=0;j<width;j++){
                const fact=cells[j];
                const cell=push(row,'td',fact?(fact.text??'Not preserved'):'');
                cell.dataset.previewColumn=String(j+1);
                if(fact?.span>1)push(cell,'small','Spans '+fact.span+' grid columns');
                if(fact?.text===null)cell.classList.add('caps-preview-unsupported');
                if(inScope&&codeFirst!==null&&codeLast!==null&&j+1>=codeFirst&&j+1<=codeLast)
                    cell.classList.add('caps-preview-mapped-code');
            }
        });
        const range=rows.length?'Showing rows '+(previewOffset+1)+' to '+(previewOffset+rows.length)+' of '+length+'.':'No rows to preview.';
        tableSummary.textContent='Table '+selected.number+'. '+range+(mapped?' Mapping rows '+first+' to '+last+
            (codeFirst!==null&&codeLast!==null?'; code column'+(codeFirst===codeLast?' '+codeFirst:'s '+codeFirst+' to '+codeLast):'')+'.':'');
        back.disabled=previewOffset===0;
        forward.disabled=previewOffset+previewPageSize>=length;
        jump.hidden=!mapped||first>previewOffset&&first<=previewOffset+rows.length;
    }
    back.onclick=()=>{previewOffset-=previewPageSize;renderTable();};
    forward.onclick=()=>{previewOffset+=previewPageSize;renderTable();};
    jump.onclick=()=>{
        const first=whole(value('firstRow'));
        if(first){previewOffset=Math.floor((first-1)/previewPageSize)*previewPageSize;renderTable();}
    };

    function clearResult(){clearRecheck();result=null;$('caps-map-evidence').disabled=true;preview.replaceChildren();document.dispatchEvent(new Event('caps-mapping-invalidated'));}
    const changed=()=>{sourcePreset=null;clearResult();if(source)message.textContent='Ready to preview the current settings.';};
    function sourceControls(s) {
        saved.length=0;showSaved();source=s;form.hidden=!s?.tables.length;mappingSettings.open=true;
        recipes=[];++recipeAttempt;presetChoices=[];userTable='';sectionLabel.hidden=true;
        presetFile.value='';
        clearSuggested();
        for(const key of [...CapsSectionPresets.numeric,'family','marker','runSizes'])form.elements.namedItem(key).value='';
        presetResult.textContent='';
        catalogueNotice.textContent='';
        for(const select of [table,form.elements.contextTableId,form.elements.stemHeaderTableId]){
            select.replaceChildren();option(select,'Select a preserved table','');
            if(s)for(const t of s.tables)option(select,t.number+' / '+t.part+' / '+(t.title||'(untitled)'),t.id);
        }
        syncSourceClass();refreshBindings(true);changed();renderTable(true);
    }
    async function loadSource(fromCurrent) {
        if(fromCurrent&&source&&liveRun&&liveRun===WordPreservationUI.get())return;
        const token=++sourceVersion;
        sourceControls(null);liveRun=null;message.textContent='Reading source evidence…';
        try {
            let html,ledger,current=null;
            if(fromCurrent) {
                const selected=WordPreservationUI.selected();
                current=WordPreservationUI.get()||await WordPreservationUI.prepare();
                if(token!==sourceVersion||selected!==WordPreservationUI.selected())return;
                if(!current)throw Error(selected?$('word-preserve-status').textContent:'Choose a Word document first.');
                html=current.converted.html;ledger=current.report;
            } else {
                const hf=$('caps-map-html').files[0],af=$('caps-map-audit').files[0];
                if(!hf||!af)throw Error('Select the matching structured HTML and audit JSON files.');
                if(hf.size>32*1024*1024||af.size>64*1024*1024)throw Error('Source review files exceed the import limit.');
                html=await hf.text();ledger=JSON.parse(await af.text());
            }
            const candidate=await CapsExplicit.readSource(html,ledger);
            if(token!==sourceVersion||(current && WordPreservationUI.get()!==current))return;
            liveRun=current;sourceControls(candidate);
            sourceState.textContent=candidate.tables.length
                ? (current?current.name+'.docx: ':'')+candidate.tables.length+' tables ready. Choose a preset below.'
                : 'No preserved tables were found. Review the Word audit or choose another document.';
            message.textContent='';
            updateLayout();
            if(activePreset)suggest(...activePreset);
        } catch(e){if(token===sourceVersion)sourceState.textContent=e.message;}
        finally{if(loadingWord===token)loadingWord=0;}
    }
    function refreshBindings(auto=false,retain=true) {
        const previous=retain?Object.fromEntries([...bindingArea.querySelectorAll('select')].map(s=>[s.dataset.capsColumn,s.value])):{};
        bindingArea.replaceChildren();
        const cols=CapsExplicit.profiles[$('caps-map-profile').value]||[];
        const basis=$('caps-catalog-basis');
        if(!database){basis.textContent='';return;}
        const manual=$('caps-class-enabled').checked, identity=source?.classIdentity;
        const classId=manual?value('classId'):identity?.classId;
        const revision=manual?value('classRevision'):identity?.classRevision;
        const scoped=database.schema==='caps-db/v2'&&!database.basis&&classId===database.classId&&revision===database.revision;
        let exact=0;
        for(const name of cols) {
            if(['MESC number','Size 1 (DN)'].includes(name)||
                ($('caps-class-enabled').checked&&['Class number','Rev.','Ca (mm)','Ca (in)','Rating'].includes(name)))continue;
            const label=document.createElement('label'), select=document.createElement('select');
            label.append(name+' ',select); label.style.display='block';
            select.id='caps-db-column-'+cols.indexOf(name);select.dataset.capsColumn=name;option(select,'Unmapped','');
            for(const k of database.fields)option(select,k,k);
            if(database.fields.has(previous[name]))select.value=previous[name];
            else if(auto&&scoped&&previous[name]===undefined&&database.fields.has(name)&&
                !['Class number','Rev.','Ca (mm)','Ca (in)','Rating'].includes(name)){
                select.value=name;exact++;
            }
            bindingArea.append(label);
        }
        basis.textContent=database.authority+' / version '+database.version+(database.basis?' (provisional; not approved for production)':'')+
            (exact?' · '+exact+' exact column names bound. Rows still require unique contextual matches.':' · Review bindings below.');
    }
    $('caps-map-use-current').onclick=()=>loadSource(true);
    $('caps-map-load').onclick=()=>loadSource(false);
    for(const id of ['caps-map-html','caps-map-audit']) $(id).addEventListener('change',()=>{
        ++sourceVersion;liveRun=null;sourceControls(null);
        sourceState.textContent=message.textContent='Load the matching HTML and audit files.';
    });
    $('caps-map-profile').onchange=()=>{updateLayout();refreshBindings();};
    $('caps-map-db').onchange=async e=>{
        const f=e.target.files[0],token=++dbVersion,currentSource=source;
        e.target.value='';
        if(!f)return;
        catalogueNotice.textContent='Reading catalogue…';
        try {
            if(f.size>32*1024*1024)throw Error('DB snapshot exceeds the import limit.');
            const next=await CapsExplicit.readDb(await f.text());
            if(token!==dbVersion)return;
            if(source!==currentSource)throw Error('The Word source changed during import. Choose the catalogue again.');
            const profile=activeProfile(), identity=source?.classIdentity;
            const classId=profile?.classId??identity?.classId, revision=profile?.revision??identity?.classRevision;
            if(next.schema==='caps-db/v2'&&(!classId||next.classId!==classId||next.revision!==revision)){
                throw Error(classId&&revision
                    ?'This catalogue is for '+next.classId+' Rev '+next.revision+'. Load one for '+classId+' Rev '+revision+'.'
                    :'Confirm the piping class and revision before loading a class-specific catalogue.');
            }
            if(next.basis&&next.sourceSha!==source?.revision)
                throw Error('This benchmark catalogue belongs to another Word document.');
            const label='Loaded '+next.authority+' · version '+next.version+'. ';
            if(database?.digest===next.digest){catalogueNotice.textContent=label+'This catalogue is already in use.';return;}
            installCatalogue(next,label);
        }catch(error){
            if(token===dbVersion)catalogueNotice.textContent='Catalogue not loaded. '+error.message+' Existing selections and results were kept.';
        }
    };
    const removeCatalogue=$('caps-map-remove-db');
    function installCatalogue(next,label){
        const previous=result??pendingRecheck?.mapping;
        const replay=previous&&!previous.plan.matrices?.some(p=>p.benchmarkCatalogue&&p.benchmarkCatalogue!==next?.digest);
        clearResult();
        database=next;refreshBindings(!!next,false);removeCatalogue.hidden=!next;
        if(replay){pendingRecheck={mapping:previous,source};recheck.hidden=false;}
        const locked=saved.some(p=>p.plan.benchmarkCatalogue&&p.plan.benchmarkCatalogue!==next?.digest);
        const instruction=replay?(next?'Review the column bindings, then recheck mapped rows.':'Recheck mapped rows without the catalogue.'):
            (next?'Review the column bindings, then convert the section.':'Convert a section to preview Word-only mapping.');
        catalogueNotice.textContent=label+instruction+
            (locked?' Imported benchmark selections remain tied to their original catalogue.':'');
        message.textContent=instruction;
        document.dispatchEvent(new Event('caps-catalog-changed'));
    }
    removeCatalogue.onclick=()=>{
        ++dbVersion;
        if(database)installCatalogue(null,'Catalogue removed. ');
    };
    form.addEventListener('input',e=>{
        if(e.target.id==='caps-map-db')return;
        if(bindingArea.contains(e.target)&&pendingRecheck)return;
        if(e.target.name)suggestedFields.delete(e.target.name);
        if(e.target.closest('#caps-class-fields')||e.target.id==='caps-class-enabled'){
            ++profileLoad;saved.length=0;showSaved();
            if(e.target.name&&classKeys.includes(e.target.name))rememberClass();
        }
        changed();
        if(['firstRow','lastRow','firstSizeColumn','lastSizeColumn','mescColumn','sourceMode'].includes(e.target.name))renderTable();
    });
    const classFields=$('caps-class-fields');
    const named=n=>form.elements.namedItem(n);
    function updateLayout(){
        const mode=named('sourceMode').value;
        for(const label of form.querySelectorAll('[data-mode]')){
            const active=label.dataset.mode.split(' ').includes(mode)&&
                (mode!=='bolt'||!label.dataset.variantSource||label.dataset.variantSource===named('variantSource').value);
            label.hidden=!active;label.querySelector('input,select').disabled=!active;
            label.style.display=active?'inline-block':'none';
        }
        classFields.disabled=!$('caps-class-enabled').checked;
        classFields.hidden=classFields.disabled;
        renderSourceClass();
        $('caps-class-format').hidden=value('profile')!=='caps-30';
        const detected=source?.classRating, note=$('caps-class-source-rating');
        if(value('profile')!=='caps-30'||!detected){note.textContent='';return;}
        note.textContent=detected.status==='mapped'
            ? 'Word states Class '+detected.rating+' for piping class '+detected.classId+' (revision '+detected.classRevision+'). Used when the active class matches and no rating override is entered.'
            : detected.status==='ambiguous'?'Word has ambiguous class rating data. Enter an explicit rating if needed.'
            : 'No explicit class rating found in Word. Enter a rating if required.';
    }
    const value=n=>named(n).value;
    const caInput=$('caps-word-ca'),caUnit=$('caps-word-ca-unit'),caPlaces=$('caps-word-ca-places');
    let sourceAllowanceEdited=false;
    function syncSourceClass(){
        const ca=source?.classAllowance;
        sourceAllowanceEdited=false;
        caInput.value=ca?.status==='mapped'?ca.raw:'';
        caUnit.value=ca?.status==='mapped'?ca.unit:'mm';
        caPlaces.value='';
        renderSourceClass();
    }
    function renderSourceClass(){
        const id=source?.classIdentity, rating=source?.classRating, ca=source?.classAllowance;
        $('caps-class-from-word').hidden=!id;
        $('caps-word-allowance').hidden=$('caps-class-enabled').checked;
        $('caps-word-ca-format').hidden=value('profile')!=='caps-30';
        $('caps-word-class').textContent=id?id.classId+' · From Word':'';
        $('caps-word-revision').textContent=id?id.classRevision+' · From Word':'';
        $('caps-word-rating').textContent=value('profile')==='caps-28'?'Not in 28-column layout':
            rating?.status==='mapped'?rating.rating+' · From Word':'Not confirmed in Word';
        const raw=caInput.value.trim(), mm=CapsClassProfile.metric(raw,caUnit.value);
        const places=caPlaces.value===''?null:caPlaces.valueAsNumber;
        const inch=mm===null?null:caUnit.value==='in'?Number(raw):CapsClassProfile.inches(mm,
            Number.isInteger(places)&&places>=0&&places<=6?places:null);
        $('caps-word-ca-origin').textContent=!raw
            ? ca?.status==='ambiguous'?'Review Word allowance'+(ca.options.length?': '+ca.options.map(x=>x.raw+' '+x.unit).join(' / '):'; a value or unit could not be read')+'. Enter the confirmed value.'
                :'No confirmed allowance in Word. Enter a value only when known.'
            : mm===null?'Enter an allowance representable to six decimal places in mm.'
            : (sourceAllowanceEdited?'Entered for this document':'From Word')+' · '+mm+' mm'+
                (value('profile')==='caps-28'?'':inch===null?' · Inch output needs explicit rounding precision.':' · '+inch+' in');
    }
    for(const control of [caInput,caUnit,caPlaces]) control.addEventListener('input',()=>{
        if(control!==caPlaces)sourceAllowanceEdited=true;
        saved.length=0;showSaved();renderSourceClass();
    });
    function guidedAllowance(){
        if($('caps-class-enabled').checked||!source?.classIdentity||(!sourceAllowanceEdited&&!caPlaces.value))return null;
        const raw=caInput.value.trim();
        if(!raw){
            // An explicitly emptied source field must not quietly restore the detected value.
            return source?.classAllowance?.status==='mapped'?{wordSha:source.revision,cleared:true}:null;
        }
        return {wordSha:source.revision,raw,unit:caUnit.value,places:caPlaces.value===''?null:Number(caPlaces.value),fromWord:!sourceAllowanceEdited};
    }
    const presetHost=$('caps-matrix-presets'),presetHelp=$('caps-matrix-preset-help');
    const presets=[
        ['matrix','', 'DN columns','Sizes run across the top; each data cell supplies a MESC suffix.',
            'M3 4h18v16H3zM3 9h18M9 4v16m6-11v11'],
        ['pair','', 'Run × branch','One row per run and branch DN, with a full MESC code.',
            'M3 12h18M12 3v9M9 6l3-3 3 3'],
        ['range','', 'Branch + run range','Enter the run DN series explicitly and map each branch, minimum, and maximum column.',
            'M4 6v12m16-12v12M4 12h16m-9 4v4'],
        ['bolt','column', 'Bolts: variant column','Each data row supplies a pipe DN, full MESC code, and bolt variant.',
            'm7 4-3 4 3 4h6l3-4-3-4zM12 12l7 7m-6-6 3-3m0 6 3-3'],
        ['bolt','heading', 'Bolts: variant heading','Choose the heading cell that names the bolt variant for these rows.',
            'M3 4h18v4H3zM5 12h14M5 16h10m-10 4h8'],
        ['thermowell','', 'Thermowell lengths','Select the title and length/MESC header, then map the stem lengths.',
            'M5 5h8v4H5zM9 9v9a2 2 0 0 0 4 0V9m4-3h3m-3 4h3m-3 4h3'],
        ['assembly','', 'Assembly uses','Choose the assembly title and map the component codes and quantities.',
            'M3 4h7v6H3zM14 4h7v6h-7zM8 15h8v5H8zM6 10v2h12v-2m-6 2v3'],
    ];
    const presetButtons=presets.map(([mode,variant,title,help,d])=>{
        const b=document.createElement('button'), label=document.createElement('span');
        const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');
        const path=document.createElementNS(svg.namespaceURI,'path');
        for(const [k,v] of Object.entries({viewBox:'0 0 24 24',fill:'none',stroke:'currentColor','stroke-width':'1.6','stroke-linecap':'round','stroke-linejoin':'round','aria-hidden':'true'}))
            svg.setAttribute(k,v);
        path.setAttribute('d',d);svg.append(path);
        b.type='button';b.className='matrix-preset';b.title=help;label.textContent=title;b.append(svg,label);
        b.onclick=()=>{
            const same=value('sourceMode')===mode&&(!variant||value('variantSource')===variant);
            if(!same){
                named('sourceMode').value=mode;
                if(variant)named('variantSource').value=variant;
                updateLayout();changed();
            }
            refreshPresets();activePreset=[mode,variant];suggest(mode,variant);
        };
        presetHost.append(b);return b;
    });
    function refreshPresets(){
        const mode=value('sourceMode'),variant=value('variantSource');
        for(const [i,[m,v,,help]] of presets.entries()){
            const active=m===mode&&(!v||v===variant);
            presetButtons[i].setAttribute('aria-pressed',String(active));
            if(active)presetHelp.textContent=help;
        }
    }
    function clearSuggested(){
        for(const name of suggestedFields)named(name).value='';
        suggestedFields.clear();
    }
    function applySection(candidate){
        const {rule,evidence}=candidate;
        const picker=value('profile');
        if(rule.profile&&$('caps-class-enabled').checked&&picker&&picker!==rule.profile){
            presetResult.textContent='This saved rule uses a different CAPS layout from the active class profile. Choose a matching profile or map manually.';
            return;
        }
        clearSuggested();
        named('profile').value=rule.profile||picker||'caps-30';
        named('sourceMode').value=rule.mode;
        if(rule.mode==='bolt')named('variantSource').value=rule.variantSource||'column';
        table.value=rule.tableId;
        for(const name of [...CapsSectionPresets.numeric,'family','marker','contextTableId','stemHeaderTableId','runSizes']){
            const v=rule[name];
            named(name).value=Array.isArray(v)?v.join(', '):v??'';
            suggestedFields.add(name);
        }
        updateLayout();refreshPresets();refreshBindings();changed();
        sourcePreset={evidence,tableId:rule.tableId,revision:source.revision};
        renderTable(true);
        mappingSettings.open=[...mappingSettings.querySelectorAll('[required]')].some(field=>!field.disabled&&!field.value);
        const missing=rule.mode==='range'&&!rule.runSizes?' Enter the run DN series before converting.':' Review the fields and click Convert this section to CAPS.';
        const t=source.tables.find(x=>x.id===rule.tableId);
        presetResult.textContent=evidence+': Table '+t.number+', rows '+rule.firstRow+' to '+rule.lastRow+'.'+missing;
    }
    function choiceName(candidate){
        const {rule}=candidate,t=source.tables.find(x=>x.id===rule.tableId);
        return 'Table '+t.number+' · rows '+rule.firstRow+'–'+rule.lastRow+
            (rule.mescColumn?' · MESC column '+rule.mescColumn:' · DN columns '+rule.firstSizeColumn+'–'+rule.lastSizeColumn)+
            (rule.family?' · '+rule.family:'')+(t.title?' · '+t.title.trim().slice(0,65):'');
    }
    function suggest(mode,variant,within=userTable){
        sectionLabel.hidden=true;presetChoices=[];
        if(!source){presetResult.textContent='Load a Word conversion before filling preset values.';return;}
        const applicable=recipes.filter(({rule})=>rule.mode===mode&&(mode!=='bolt'||(rule.variantSource||'column')===variant));
        let available=applicable.length?applicable:CapsSectionPresets.detect(source,mode,variant);
        if(within){
            const onTable=available.filter(({rule})=>rule.tableId===within);
            if(onTable.length)available=onTable;
            else {
                const detected=applicable.length?CapsSectionPresets.detect(source,mode,variant).filter(({rule})=>rule.tableId===within):[];
                available=detected;
            }
        }
        const previousLayout=value('profile');
        clearSuggested();
        if(!value('profile')&&previousLayout)named('profile').value=previousLayout;
        changed();
        if(available.length!==1){
            if(!within)table.value='';
            renderTable(true);
        }
        if(!available.length){
            presetResult.textContent='No unambiguous section matched'+(within?' in the selected table':' in this source')+'. Choose another table, load exact-source preset mappings, or map manually.';
            return;
        }
        if(available.length===1){applySection(available[0]);return;}
        presetChoices=available;
        sectionChoice.replaceChildren();option(sectionChoice,'Choose a section','');
        available.forEach((candidate,i)=>option(sectionChoice,choiceName(candidate),String(i+1)));
        sectionLabel.hidden=false;presetResult.textContent=available.length+' matching sections. Choose one to fill its fields.';
    }
    sectionChoice.onchange=()=>{
        const v=presetChoices[Number(sectionChoice.value)-1];
        if(v&&source)applySection(v);
    };
    table.addEventListener('change',()=>{
        userTable=table.value;
        if(activePreset)suggest(...activePreset,userTable);
        else renderTable(true);
    });
    presetFile.onchange=async()=>{
        const file=presetFile.files[0], current=source, attempt=++recipeAttempt;
        recipes=[];sectionLabel.hidden=true;presetChoices=[];
        if(!file||!current){presetResult.textContent='Load the matching Word conversion before importing preset mappings.';return;}
        try{
            if(file.size>1048576)throw Error('Saved preset file exceeds 1 MiB.');
            const parsed=JSON.parse(await file.text());
            if(attempt!==recipeAttempt||current!==source)return;
            recipes=CapsSectionPresets.given(current,parsed);
            presetResult.textContent=recipes.length+' exact-source presets loaded. Choose a preset icon.';
        }catch(e){if(attempt===recipeAttempt)presetResult.textContent=e.message;}
    };
    const classKeys=['classId','classRevision','classAuthority','classVersion','classCa','classCaPlaces','ratingValue'];
    const classStore='doc2table:caps-class-draft:v1:'+new URL('.',document.baseURI).pathname;
    const classMemory=$('caps-class-memory-status'),classForget=$('caps-class-forget');
    function rememberClass(){
        const values=Object.fromEntries(classKeys.map(key=>[key,value(key)]));
        try{
            if(Object.values(values).some(Boolean)){
                localStorage.setItem(classStore,JSON.stringify(values));
                classForget.hidden=false;
                classMemory.textContent='Remembered in this browser. Check class and revision before applying to another document.';
            }else{
                localStorage.removeItem(classStore);classForget.hidden=true;classMemory.textContent='';
            }
        }catch{classMemory.textContent='Browser storage is unavailable. The values still work for this session.';}
    }
    function restoreClass(){
        try{
            const values=JSON.parse(localStorage.getItem(classStore)||'null');
            if(!values||!classKeys.some(key=>typeof values[key]==='string'&&values[key]))return;
            for(const key of classKeys)if(typeof values[key]==='string')named(key).value=values[key];
            classForget.hidden=false;
            classMemory.textContent='Last class values restored. Enable Apply explicit class values only if they match this document.';
        }catch{}
    }
    classForget.onclick=()=>{
        ++profileLoad;
        for(const key of classKeys)named(key).value='';
        $('caps-class-enabled').checked=false;
        saved.length=0;showSaved();updateLayout();refreshBindings();changed();rememberClass();
    };
    function activeProfile(){
        if(!$('caps-class-enabled').checked)return null;
        const places=value('classCaPlaces');
        return CapsClassProfile.check({schema:'caps-class/v1',layout:value('profile'),classId:value('classId'),
            revision:value('classRevision'),authority:value('classAuthority'),version:value('classVersion'),
            caMm:value('classCa')||null,rating:value('ratingValue')||null,caInPlaces:places===''?null:Number(places)});
    }
    for(const n of ['sourceMode','variantSource'])named(n).onchange=()=>{activePreset=null;sectionLabel.hidden=true;presetChoices=[];presetResult.textContent='';updateLayout();refreshPresets();};
    $('caps-class-enabled').onchange=()=>{updateLayout();refreshBindings();};
    $('caps-class-download').onclick=()=>{
        try{
            const profile=activeProfile();if(!profile)throw Error('Enable class profile first.');
            const a=document.createElement('a');
            const url=URL.createObjectURL(new Blob([JSON.stringify(profile,null,2)],{type:'application/json'}));
            a.href=url;a.download='caps-class-profile.json';a.click();setTimeout(()=>URL.revokeObjectURL(url),30000);
        }catch(error){fail(error);}
    };
    let profileLoad=0;
    $('caps-class-import').onchange=async e=>{
        const f=e.target.files[0],token=++profileLoad;if(!f)return;
        try{
            if(f.size>1048576)throw Error('Class profile exceeds the size limit.');
            const p=CapsClassProfile.check(JSON.parse(await f.text()));
            if(token!==profileLoad)return;
            for(const [k,v] of Object.entries({profile:p.layout,classId:p.classId,classRevision:p.revision,classAuthority:p.authority,classVersion:p.version,
                classCa:p.caMm,classCaPlaces:p.caInPlaces,ratingValue:p.rating})){
                named(k).value=v??'';
            }
            $('caps-class-enabled').checked=true;
            saved.length=0;showSaved();updateLayout();refreshBindings();changed();rememberClass();
        }catch(error){if(token===profileLoad)fail(error);}
    };
    restoreClass();updateLayout();refreshPresets();

    document.addEventListener('word-preservation-invalidated',()=>{
        if(liveRun) {
            ++sourceVersion;liveRun=null;sourceControls(null);
            sourceState.textContent='Word source changed. Load the current file to continue.';
        }
    });
    form.onsubmit=e=>{
        e.preventDefault();clearResult();
        try {
            if(!source||(liveRun&&WordPreservationUI.get()!==liveRun))
                throw Error('Load or refresh the structured source.');
            const inputs=new FormData(form);
            const allowance=guidedAllowance();
            const numeric=['headerRow','firstRow','lastRow','prefixColumn','firstSizeColumn','lastSizeColumn','suffixWidth','familyColumn','componentColumn','componentHeaderRow','boltCountColumn','boltLengthColumn','boltDiameterColumn','contextRow','contextColumn','stemHeaderRow','stemLengthColumn','useQuantityColumn','mescColumn','runColumn','branchColumn','minColumn','maxColumn','pipeColumn','variantColumn'];
            const plan={profile:inputs.get('profile'),tableId:table.value,marker:inputs.get('marker')||null,mode:inputs.get('sourceMode'),
                family:inputs.get('family')||null,classProfile:activeProfile(),dbBindings:{},...(allowance?{guidedAllowance:allowance}:{})};
            for(const k of numeric)if(inputs.get(k))plan[k]=Number(inputs.get(k));
            for(const k of ['contextTableId','stemHeaderTableId','variantSource'])if(inputs.get(k))plan[k]=inputs.get(k);
            if(plan.mode==='range'){
                const raw=inputs.get('runSizes').split(',').map(x=>x.trim());
                if(raw.some(x=>!/^\d+$/.test(x)))throw Error('Run size series needs comma-separated whole DN values.');
                plan.runSizes=raw.map(Number);
            }
            plan.dbBindings=bindings();
            showResult(mapPlan(plan,sourcePreset));
        }catch(err){fail(err);}
    };
    function mapPlan(plan,preset){
        const mapped=CapsExplicit.map(source,plan,database);
        if(preset?.tableId===plan.tableId)mapped.presetEvidence=preset;
        return mapped;
    }
    function replayPart(part){
        if(part.plan.benchmarkCatalogue&&part.plan.benchmarkCatalogue!==database?.digest)
            throw Error('Imported benchmark selections require their original provisional catalogue.');
        return part.db?.digest===database?.digest?part:
            mapPlan({...part.plan,dbBindings:bindings()},part.presetEvidence);
    }
    function showResult(next){
        result=next;
        if(result.plan.matrices){
            showUses(result);
            message.textContent=result.records.length+' combined candidates · '+result.issues.length+
                ' input issues · '+result.exclusions.length+' explicit exclusions · '+result.unclassifiedTables.length+
                ' tables not mapped. Field evidence is in the download.'+(result.warnings?.length?' '+result.warnings.join(' '):'');
        }else{
            const incomplete=result.records.filter(r=>r.disposition!=='mapped-preview').length;
            message.textContent=result.records.length+' mapped candidates · '+incomplete+' incomplete or conflicting · '+result.issues.length+
                ' input issues · '+result.exclusions.length+' explicit exclusions · '+result.unclassifiedTables.length+' tables not mapped.'+(result.warnings?.length?' '+result.warnings.join(' '):'');
            const list=document.createElement('ol');
            for(const x of result.records.slice(0,40)) {
                const item=document.createElement('li'), heading=document.createElement('strong');
                heading.textContent=x.mesc+' · '+(x.kind==='bolt'?'pipe DN '+x.pipeDn+' · '+x.variant:'DN '+x.dn+(x.branchDn?' × '+x.branchDn:''))+' · '+x.disposition;
                const d=document.createElement('details'),s=document.createElement('summary'),p=document.createElement('pre');
                s.textContent='Source and field evidence';p.textContent=JSON.stringify({source:x.source,fields:x.fields},null,2);
                p.style.overflow='auto';d.append(s,p);item.append(heading,d);list.append(item);
            }
            preview.append(list);showUses(result);
        }
        $('caps-map-evidence').disabled=false;
    }
    recheck.onclick=()=>{
        const entry=pendingRecheck;
        if(!entry||entry.source!==source||(liveRun&&WordPreservationUI.get()!==liveRun))return;
        try{
            const old=entry.mapping;
            const next=old.plan.matrices
                ?CapsExplicit.combine(saved.map(replayPart))
                :mapPlan({...old.plan,dbBindings:bindings()},old.presetEvidence);
            clearResult();showResult(next);
            catalogueNotice.textContent=database?'Mapped rows rechecked with '+database.authority+' / '+database.version+'.':'Mapped rows rechecked without a catalogue.';
            document.dispatchEvent(new Event('caps-catalog-rechecked'));
        }catch(error){catalogueNotice.textContent=error.message;}
    };
    $('caps-map-evidence').onclick=()=>{
        if(!result||(liveRun&&WordPreservationUI.get()!==liveRun)){clearResult();return;}
        const url=URL.createObjectURL(new Blob([JSON.stringify(result,null,2)],{type:'application/json'}));
        const a=document.createElement('a');a.href=url;a.download='caps-mapping-evidence.json';a.click();
        setTimeout(()=>URL.revokeObjectURL(url),30000);
    };
    function showUses(r){
        const uses=r.assemblyUses||[];if(!uses.length)return;
        const d=document.createElement('details'),s=document.createElement('summary'),list=document.createElement('ol');
        const linked=uses.filter(u=>u.disposition==='catalog-linked').length;
        s.textContent=uses.length+' assembly uses / '+linked+' catalog-linked';d.append(s,list);
        for(const use of uses.slice(0,100)){
            const li=document.createElement('li');
            li.textContent=use.assemblyTitle+' / '+use.component+' / quantity '+use.quantity+' / '+use.disposition;
            list.append(li);
        }
        if(uses.length>100)d.append('All uses are in the evidence download.');
        preview.append(d);
    }
    function showSaved() {
        $('caps-map-saved').textContent=saved.length+' reviewed selections saved.';
        $('caps-map-combine').disabled=!saved.length;
        $('caps-map-clear-saved').disabled=!saved.length;
    }
    $('caps-map-add').onclick=()=>{
        const x=result;
        if(!x?.plan?.tableId||(liveRun&&WordPreservationUI.get()!==liveRun))return;
        try {
            CapsExplicit.validateSelections([...saved.map(replayPart),x]);
            saved.push(x);showSaved();
        } catch(e){fail(e);}
    };
    $('caps-map-load-selections').onclick=async()=>{
        const file=$('caps-map-selection-file').files[0], current=source, db=database, currentDB=dbVersion;
        if(!file||!current){fail(Error('Load a structured source and a saved selections file first.'));return;}
        try{
            if(file.size>1048576)throw Error('Saved selections exceed the allowed size.');
            const snapshot=JSON.stringify(activeProfile()), pack=JSON.parse(await file.text());
            if(source!==current||dbVersion!==currentDB||snapshot!==JSON.stringify(activeProfile()))return;
            const profile=activeProfile();
            if(pack?.schema!=='caps-selection-set/v1'||pack.sourceSha!==current.revision||pack.layout!==value('profile')||
                !profile||db?.basis!=='benchmark-provisional'||db.sourceSha!==current.revision||db.classId!==profile.classId||db.revision!==profile.revision||
                !Array.isArray(pack.plans)||!pack.plans.length||pack.plans.length>250||!pack.bindings||typeof pack.bindings!=='object'||Array.isArray(pack.bindings))
                throw Error('Saved selections, class profile, provisional catalog and structured source must match.');
            const tableId=n=>current.tables.find(t=>t.number===n)?.id;
            const parts=pack.plans.map(({tableIndex,contextIndex,headerIndex,...rule})=>CapsExplicit.map(current,
                {...rule,tableId:tableId(tableIndex),contextTableId:contextIndex===undefined?undefined:tableId(contextIndex),
                    stemHeaderTableId:headerIndex===undefined?undefined:tableId(headerIndex),profile:pack.layout,classProfile:profile,dbBindings:pack.bindings,benchmarkCatalogue:db.digest},db));
            CapsExplicit.validateSelections(parts);
            saved.splice(0,saved.length,...parts);showSaved();
            $('caps-map-combine').click();
        }catch(e){fail(e);}
    };
    $('caps-map-clear-saved').onclick=()=>{saved.length=0;showSaved();clearResult();};
    $('caps-map-combine').onclick=()=>{
        clearResult();
        try {
            if(!source||(liveRun&&WordPreservationUI.get()!==liveRun))throw Error('Load or refresh the structured source.');
            if(saved.some(p=>p.profile!==$('caps-map-profile').value))
                throw Error('Saved matrices use a different layout. Use that layout or clear the saved selection.');
            showResult(CapsExplicit.combine(saved.map(replayPart)));
        }catch(error){fail(error);}
    };
    showSaved();

    return {findSource:()=>source&&(!liveRun||WordPreservationUI.get()===liveRun)?source:null,
        get:()=>result&&(!liveRun||WordPreservationUI.get()===liveRun)?result:null,
        progress:()=>({source:!!source?.tables.length,identity:!!source?.classIdentity,
            selected:!!table.value, catalog:!!database})};
})();
