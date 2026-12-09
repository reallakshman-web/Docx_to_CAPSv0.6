/* Explicit CAPS mapping. No legacy table detection, inferred defaults or fuzzy joins. */
const CapsExplicit = (() => {
    'use strict';
    const integer = s => /^[0-9]+$/.test(s) && Number.isSafeInteger(Number(s));
    const position = (value,name,min=1) => {
        if (!Number.isSafeInteger(value)||value<min) throw Error(name+' must be an integer ≥ '+min+'.');
        return value;
    };
    const key=(id,dn)=>JSON.stringify([id,dn]);
    const contextKey=r=>JSON.stringify([r.mesc,r.kind||'single',r.family??null,r.dn??null,
        r.branchDn??null,r.pipeDn??null,r.variant??null,r.component??null]);
    const assemblyKey=(mesc,family,component)=>JSON.stringify([mesc,family,component]);
    const profiles = Object.freeze({
        'caps-30': Object.freeze(XYCapsColumns.slice()),
        'caps-28': Object.freeze(XYCapsColumns.filter(c=>!['Ca (in)','Rating'].includes(c)))
    });
    const owned=(parent,kind)=>[...parent.querySelectorAll('[data-kind="'+kind+'"][data-source-id]')]
        .filter(e=>e.parentElement.closest('[data-source-id]')===parent);
    const id=e=>e?.getAttribute('data-source-id')??null;
    function cellText(cell) {
        const paragraphs=owned(cell,'paragraph');
        return paragraphs.map(p=>owned(p,'text').map(s=>s.textContent).join('')).join('\n');
    }
    function sectionCells(row) { return owned(row,'cell'); }
    async function readSource(html,report) {
        if (typeof html!=='string' || !html || html.length>32*1024*1024) throw Error('Structured HTML is missing or too large.');
        if (report?.schema!=='word-preservation/v1' || typeof report.revision!=='string' ||
            await XYInventory.hash(html)!==report.htmlSha256) throw Error('Audit and HTML do not describe the same conversion.');
        const template=document.createElement('template');
        template.innerHTML=html;
        const dom=template.content;
        const ledger=new Map(report.dispositions.map(r=>[r.id,r]));
        const sourceIds=[...dom.querySelectorAll('[data-source-id]')].map(id);
        if(new Set(sourceIds).size!==sourceIds.length||ledger.size!==report.dispositions.length)
            throw Error('Duplicate source occurrence in HTML or audit.');
        const tables=[...dom.querySelectorAll('table[data-source-id]')].map((table,i)=>{
            const source=ledger.get(id(table));
            if(source?.kind!=='table'||source?.status!=='preserved')return null;
            const rows=owned(table,'row');
            const first=rows.length?sectionCells(rows[0])[0]:null;
            return {table,rows,id:id(table),number:i+1,part:source.part,path:source.path,title:first?cellText(first):''};
        }).filter(Boolean);
        const source={tables,ledger,revision:report.revision,htmlSha256:report.htmlSha256};
        const metadata=readClassMetadata(source);
        source.classRating=metadata.rating;
        source.classIdentity=metadata.identity;
        source.classAllowance=metadata.allowance;
        return source;
    }
    async function readDb(raw) {
        if(raw.length>32*1024*1024)throw Error('DB snapshot exceeds the import limit.');
        const value=JSON.parse(raw);
        if(!['caps-db/v1','caps-db/v2'].includes(value?.schema) || typeof value.version!=='string' || !value.version.trim() ||
            typeof value.authority!=='string' || !value.authority.trim() || !Array.isArray(value.rows))
            throw Error('DB snapshot must declare schema, version, authority, and rows.');
        const contextual=value.schema==='caps-db/v2';
        const provisional=value.basis==='benchmark-provisional';
        const digestPattern=/^[a-f0-9]{64}$/;
        if(value.basis!==undefined&&(!contextual||!provisional||!digestPattern.test(value.sourceSha??'')||
            !digestPattern.test(value.referenceSha??'')||typeof value.referenceRevision!=='string'||!value.referenceRevision.trim()))
            throw Error('A provisional catalog needs a pinned source, reference workbook, and reference revision.');
        const exactText=x=>typeof x==='string'&&x.length>0&&x===x.trim();
        const positive=x=>Number.isSafeInteger(x)&&x>0;
        if(contextual&&(!exactText(value.classId)||!exactText(value.revision)))
            throw Error('Contextual catalog must declare its class and revision.');
        const rows=new Map(), assemblies=new Map(), assembliesAcrossFamilies=new Map(), fields=new Set();
        value.rows.forEach((record,index)=>{
            if(typeof record?.mesc!=='string'||!/^[0-9]{10}$/.test(record.mesc)||
                (contextual?(!exactText(record.family)||
                    (record.component!=null&&!exactText(record.component))||!(record.kind==='single'&&positive(record.dn)&&record.branchDn==null&&record.pipeDn==null&&record.variant==null ||
                      record.kind==='pair'&&positive(record.dn)&&positive(record.branchDn)&&record.pipeDn==null&&record.variant==null ||
                      record.kind==='bolt'&&record.dn==null&&record.branchDn==null&&positive(record.pipeDn)&&exactText(record.variant))):
                    !positive(record.dn)) || !record.values ||
                typeof record.values!=='object' || Array.isArray(record.values))
                throw Error('Invalid DB record '+(index+1)+'. Keys require 10-character MESC and positive DN.');
            for(const [name,v] of Object.entries(record.values)) {
                if(v!==null&&typeof v!=='string'&&(typeof v!=='number'||!Number.isFinite(v)||
                    (Number.isInteger(v)&&!Number.isSafeInteger(v))))throw Error('Invalid DB field '+name+' on record '+(index+1)+'.');
                fields.add(name);
            }
            for(const [name,unit] of Object.entries(record.units||{})) {
                if(!Object.hasOwn(record.values,name)||typeof unit!=='string'||!unit.trim())throw Error('Invalid DB unit for '+name+' on record '+(index+1)+'.');
            }
            const k=contextual?contextKey(record):key(record.mesc,record.dn), matches=rows.get(k)||[];
            if(provisional&&(!Number.isSafeInteger(record.referenceRow)||record.referenceRow<2))
                throw Error('A provisional catalog row needs its workbook row number.');
            const entry={record,index:index+1};
            matches.push(entry);rows.set(k,matches);
            if(contextual&&!provisional&&record.kind==='single'&&record.component){
                const a=assemblyKey(record.mesc,record.family,record.component);
                const candidates=assemblies.get(a)||[];
                candidates.push(entry);assemblies.set(a,candidates);
                const across=assemblyKey(record.mesc,null,record.component);
                const other=assembliesAcrossFamilies.get(across)||[];
                other.push(entry);assembliesAcrossFamilies.set(across,other);
            }
        });
        return {schema:value.schema,classId:value.classId,revision:value.revision,version:value.version,authority:value.authority,digest:await XYInventory.hash(raw),rows,assemblies,assembliesAcrossFamilies,fields,
            ...(provisional?{basis:value.basis,sourceSha:value.sourceSha,referenceSha:value.referenceSha,referenceRevision:value.referenceRevision}:{})};
    }
    function cellFacts(source,cell,context=false){
        const row=cell?.parentElement;
        const fact=source.ledger.get(id(cell));
        if(!cell||fact?.kind!=='cell'||fact.status!=='preserved'||fact.owner!==id(row)||
            (!context&&cell.colSpan!==1)||cell.hasAttribute('data-vertical-merge')||row.hasAttribute('data-grid-before')||
            row.hasAttribute('data-grid-after')||cell.querySelector('table, [data-kind="story"]'))return null;
        return {id:fact.id,part:fact.part,path:fact.path,raw:cellText(cell)};
    }
    function readClassMetadata(source){
        const label={
            classId:/^(?:piping class(?: no| number)?|class no|class number)$/i,
            classRevision:/^(?:revision letter|revision|rev)$/i,
            rating:/^(?:asme rating|piping class rating|class pressure rating)$/i,
            caMm:/^(?:corrosion allowance|ca)\s*\(mm\)$/i,
            caIn:/^(?:corrosion allowance|ca)\s*\(in\)$/i,
            ca:/^corrosion allowance$/i
        };
        const matches=[], scopes=new Map(), allowances=[], normalize=s=>s.trim().replace(/\s+/g,' ').replace(/[.:]+$/,'');
        let unresolved=false, allowanceConflict=false;
        for(const table of source.tables){
            if(!/^word\/(?:document|header\d*)\.xml$/i.test(table.part))continue;
            const meta=Object.fromEntries(Object.keys(label).map(k=>[k,[]]));
            for(const row of table.rows){
                const cells=sectionCells(row);
                for(let k=0;k<cells.length-1;k++){
                    const key=cellFacts(source,cells[k],true);
                    if(!key?.raw)continue;
                    for(const [field,phrase] of Object.entries(label))if(phrase.test(normalize(key.raw))){
                        const value=cellFacts(source,cells[k+1],true);
                        if(value?.raw.trim())meta[field].push({label:key,value});
                    }
                }
            }
            // Component or flange ratings are not piping-class evidence.
            if(!meta.classId.length||!meta.classRevision.length)continue;
            for(const id of meta.classId)for(const rev of meta.classRevision){
                const classId=id.value.raw.trim(),classRevision=rev.value.raw.trim();
                scopes.set(JSON.stringify([classId,classRevision]),{classId,classRevision,tableId:table.id,
                    sources:{classId:id.value,classRevision:rev.value}});
            }
            for(const field of ['ca','caMm','caIn'])for(const {value} of meta[field]){
                const m=/^((?:0|[1-9]\d{0,5})(?:\.\d{1,6})?)\s*(mm|in)?$/i.exec(value.raw.trim());
                const unit=field==='caMm'?'mm':field==='caIn'?'in':m?.[2]?.toLowerCase();
                if(!m||!unit||m[2]&&m[2].toLowerCase()!==unit){allowanceConflict=true;continue;}
                const mm=CapsClassProfile.metric(m[1],unit);
                if(mm===null){allowanceConflict=true;continue;}
                allowances.push({raw:m[1],unit,mm,source:value,tableId:table.id});
            }
            if(!meta.rating.length)continue;
            if(['classId','classRevision','rating'].some(k=>new Set(meta[k].map(x=>x.value.raw.trim())).size!==1)) {
                unresolved=true;continue;
            }
            const raw=meta.rating[0].value.raw.trim(), number=/^(?:Class\s+)?([1-9]\d{0,5})$/i.exec(raw);
            if(!number){unresolved=true;continue;}
            matches.push({classId:meta.classId[0].value.raw.trim(),classRevision:meta.classRevision[0].value.raw.trim(),
                rating:Number(number[1]),tableId:table.id,source:meta.rating[0].value,
                context:[meta.classId[0],meta.classRevision[0],meta.rating[0]]});
        }
        const identity=scopes.size===1?[...scopes.values()][0]:null;
        const rating=unresolved||scopes.size>1||new Set(matches.map(x=>JSON.stringify([x.classId,x.classRevision,x.rating]))).size>1
            ?{status:'ambiguous'}:matches.length?{status:'mapped',...matches[0]}:{status:'unavailable'};
        const allowance=allowanceConflict||new Set(allowances.map(x=>x.mm)).size>1
            ?{status:'ambiguous',options:allowances}:identity&&allowances.length?{status:'mapped',...allowances[0]}:null;
        return {identity,rating,allowance};
    }
    function previewRows(source,table,offset,count){
        return table.rows.slice(offset,offset+count).map(row=>sectionCells(row).map(cell=>{
            const facts=cellFacts(source,cell,true);
            return {text:facts?.raw??null,span:cell.colSpan};
        }));
    }
    function inspect(source,table){
        return table.rows.map(row=>sectionCells(row).map(cell=>({
            text:cellFacts(source,cell)?.raw??null,
            heading:cellFacts(source,cell,true)?.raw??null
        })));
    }
    function map(source, plan, db=null) {
        const columns=profiles[plan.profile];
        if(!columns)throw Error('Select a CAPS layout.');
        const classProfile=plan.classProfile?CapsClassProfile.check(plan.classProfile):null;
        if(classProfile&&classProfile.layout!==plan.profile)throw Error('Class profile uses a different CAPS layout.');
        const sourceRating=source.classRating?.status==='mapped'?source.classRating:null;
        const matchingRatingScope=sourceRating&&(!classProfile||
            classProfile.classId===sourceRating.classId&&classProfile.revision===sourceRating.classRevision);
        const useSourceRating=matchingRatingScope&&classProfile?.rating==null;

        const identity=source.classIdentity;
        const classId=classProfile?.classId??identity?.classId, revision=classProfile?.revision??identity?.classRevision;
        const sameScope=identity&&classId===identity.classId&&revision===identity.classRevision;
        const wordCa=sameScope&&source.classAllowance?.status==='mapped'?source.classAllowance:null;
        const entered=plan.guidedAllowance;
        if(entered&&(!sameScope||classProfile||entered.wordSha!==source.revision||
            !entered.cleared&&(CapsClassProfile.metric(entered.raw,entered.unit)===null||entered.places!==null&&
            (!Number.isInteger(entered.places)||entered.places<0||entered.places>6))||
            entered.fromWord&&(!wordCa||entered.raw!==wordCa.raw||entered.unit!==wordCa.unit)))
            throw Error('Review corrosion allowance for the current Word class and revision.');
        const allowance=entered?.cleared?null:entered?.fromWord?wordCa:entered?{...entered,mm:CapsClassProfile.metric(entered.raw,entered.unit)}:wordCa;
        const catalogMismatch=db?.schema==='caps-db/v2'&&(!classId||db.classId!==classId||db.revision!==revision);
        const provisionalMismatch=db?.basis==='benchmark-provisional'&&db.sourceSha!==source.revision;
        const invalidCatalog=catalogMismatch||provisionalMismatch;
        const mode=plan.mode||'matrix';
        if(!['matrix','pair','range','bolt','thermowell','assembly'].includes(mode))throw Error('Select a supported source layout.');
        const chosen=source.tables.find(t=>t.id===plan.tableId);
        if(!chosen)throw Error('Select a preserved table from the current Word revision.');
        const first=position(plan.firstRow,'First data row'), last=position(plan.lastRow,'Last data row');
        if(last<first||last>chosen.rows.length)throw Error('Data rows do not fit the selected table.');
        const width=mode==='matrix'?position(plan.suffixWidth,'Suffix digit count'):null;
        const prefixCol=mode==='matrix'?position(plan.prefixColumn,'MESC prefix column'):null;
        const h=mode==='matrix'?position(plan.headerRow,'DN header row'):null;
        const left=mode==='matrix'?position(plan.firstSizeColumn,'First DN column'):position(plan.mescColumn,'Full MESC column');
        const right=mode==='matrix'?position(plan.lastSizeColumn,'Last DN column'):left;
        if(mode==='matrix'&&(first<=h||right<left||prefixCol>=left||width>=10||right>sectionCells(chosen.rows[h-1]).length))
            throw Error('Row/column ranges or suffix length do not fit the selected matrix.');
        const boltTitle=mode==='bolt'&&(plan.variantSource??'column')==='heading';
        if(mode==='bolt'&&!['column','heading'].includes(plan.variantSource??'column'))
            throw Error('Choose where the bolt variant is written.');
        if(mode==='bolt'&&(boltTitle?plan.variantColumn!=null:plan.contextTableId!=null))
            throw Error('Choose only one source for the bolt variant.');
        const controls=mode==='pair'?['runColumn','branchColumn']:mode==='range'?['branchColumn','minColumn','maxColumn']:
            mode==='bolt'?(boltTitle?['pipeColumn']:['pipeColumn','variantColumn']):mode==='thermowell'?['stemLengthColumn']:mode==='assembly'?['useQuantityColumn']:[], distinct=[left];
        if(mode==='matrix')distinct.push(prefixCol);
        for(const n of controls)distinct.push(position(plan[n],n));
        if(mode==='assembly'&&!plan.componentColumn)throw Error('Select the assembly component description column.');
        const contextualColumns=['familyColumn','componentColumn'];
        if(mode==='bolt')contextualColumns.push('boltCountColumn','boltLengthColumn','boltDiameterColumn');
        for(const k of contextualColumns)if(plan[k])distinct.push(position(plan[k],k));
        if(mode==='matrix'&&contextualColumns.some(k=>plan[k]>=left&&plan[k]<=right))
            throw Error('Family or component token must not overlap the DN matrix.');
        if(new Set(distinct).size!==distinct.length||(mode==='matrix'&&plan.familyColumn>=left&&plan.familyColumn<=right))
            throw Error('Source roles must use distinct columns.');
        const runSizes=plan.runSizes||[];
        if(mode==='range'&&(!Array.isArray(runSizes)||!runSizes.length||runSizes.length>500||
            runSizes.some(x=>!Number.isSafeInteger(x)||x<=0)||new Set(runSizes).size!==runSizes.length))
            throw Error('Enter the explicit, unique run DN series for range expansion.');
        if(plan.marker!=null&&(typeof plan.marker!=='string'||!plan.marker||/^[0-9]+$/.test(plan.marker)))
            throw Error('Declare the exact non-applicable marker used by this source.');
        const bindings=plan.dbBindings||{};
        for(const [field,name] of Object.entries(bindings)) {
            if(!columns.includes(field)||['MESC number','Size 1 (DN)'].includes(field)||typeof name!=='string'||!name||
                !db?.fields.has(name))throw Error('Invalid or unavailable DB binding for '+field+'.');
        }
        const fact=(cell,context=false)=>cellFacts(source,cell,context);
        const read=(cells,n)=>fact(cells[n-1]);
        let componentHeading=null;
        if(plan.componentHeaderRow!=null){
            const row=position(plan.componentHeaderRow,'Component header row');
            if(!['pair','range'].includes(mode)||plan.componentColumn||row>=first)
                throw Error('Select a component header above the data, instead of a component column.');
            componentHeading=fact(sectionCells(chosen.rows[row-1])[left-1],true);
            if(!componentHeading?.raw.trim())
                throw Error('The selected MESC column needs a preserved component heading.');
        }
        let context, thermowellDN=null;
        if(mode==='thermowell'||mode==='assembly'||boltTitle){
            const t=source.tables.find(x=>x.id===plan.contextTableId);
            const contextRow=position(plan.contextRow,'Title row'), contextColumn=position(plan.contextColumn,'Title cell');
            if(!t||t.part!==chosen.part||t.table.parentElement.closest('[data-source-id]')!==chosen.table.parentElement.closest('[data-source-id]')||
                t.number>chosen.number||(t.id===chosen.id&&contextRow>=first))
                throw Error('Select an earlier title in the same Word story or table, before the data rows.');
            context=fact(t.rows[contextRow-1]?sectionCells(t.rows[contextRow-1])[contextColumn-1]:null,true);
            if(!context?.raw.trim())throw Error('Selected title cell must contain preserved text.');
            if(mode==='thermowell'){
                thermowellDN=capsThermowellDN(context.raw);
                if(thermowellDN===null)
                    throw Error('Choose a thermowell title with one explicit DN, not an absent DN or a range.');
            }
        }
        let typedHeaders=[];
        if(mode==='thermowell'){
            const head=source.tables.find(x=>x.id===plan.stemHeaderTableId);
            const title=source.tables.find(x=>x.id===plan.contextTableId);
            const ri=position(plan.stemHeaderRow,'Thermowell column header row');
            if(!head||head.number<title.number||head.number>chosen.number||
                head.part!==chosen.part||head.table.parentElement.closest('[data-source-id]')!==chosen.table.parentElement.closest('[data-source-id]')||
                (head.id===title.id&&ri<plan.contextRow)||(head.id===chosen.id&&ri>=first))
                throw Error('Select the thermowell column headers between the title and data rows.');
            const cells=head.rows[ri-1]?sectionCells(head.rows[ri-1]):[];
            typedHeaders=[read(cells,plan.stemLengthColumn),read(cells,left)];
            if(!/^length\s*\(\s*mm\s*\)$/i.test(typedHeaders[0]?.raw.trim()??'')||
                !/^MESC(?:\s+(?:number|no\.?))?$/i.test(typedHeaders[1]?.raw.trim()??''))
                throw Error('The selected physical columns must be headed Length (mm) and MESC number.');
        }
        const uses=[];
        const header=h?sectionCells(chosen.rows[h-1]):[], exclusions=[], issues=[], candidates=[];
        const validDN=f=>f&&integer(f.raw)&&Number(f.raw)>0;
        for(let row=first;row<=last;row++){
            const cells=sectionCells(chosen.rows[row-1]);
            for(let col=left;col<=right;col++){
                const kind=['matrix','thermowell','assembly'].includes(mode)?'single':mode==='bolt'?'bolt':'pair';
                const token=read(cells,col), prefix=mode==='matrix'?read(cells,prefixCol):null;
                const familyCell=plan.familyColumn?read(cells,plan.familyColumn):null;
                const component=plan.componentColumn?read(cells,plan.componentColumn):componentHeading;
                const boltCount=mode==='bolt'&&plan.boltCountColumn?read(cells,plan.boltCountColumn):null;
                const boltLength=mode==='bolt'&&plan.boltLengthColumn?read(cells,plan.boltLengthColumn):null;
                const boltDiameter=mode==='bolt'&&plan.boltDiameterColumn?read(cells,plan.boltDiameterColumn):null;
                const family=familyCell?.raw??(plan.familyColumn?null:plan.family||null);
                const run=mode==='matrix'?read(header,col):mode==='pair'?read(cells,plan.runColumn):null;
                const branch=kind==='pair'?read(cells,plan.branchColumn):null;
                const min=mode==='range'?read(cells,plan.minColumn):null,max=mode==='range'?read(cells,plan.maxColumn):null;
                const pipe=mode==='bolt'?read(cells,plan.pipeColumn):null,variant=mode==='bolt'?(boltTitle?context:read(cells,plan.variantColumn)):null;
                const stemLength=mode==='thermowell'?read(cells,plan.stemLengthColumn):null;
                const quantity=mode==='assembly'?read(cells,plan.useQuantityColumn):null;
                const source=[prefix,token,run,branch,min,max,pipe,variant,familyCell,component,boltCount,boltLength,boltDiameter,stemLength,quantity,boltTitle?null:context,...typedHeaders].filter(Boolean);
                const witness={row,column:col,source};
                if(plan.marker!=null&&token?.raw===plan.marker){exclusions.push({...witness,reason:'Explicit not-applicable marker',status:'excluded'});continue;}
                const mesc=mode==='matrix'?prefix&&token&&token.raw.length===width?prefix.raw+token.raw:null:token?.raw;
                if(!mesc||!/^[0-9]{10}$/.test(mesc)||(mode==='matrix'&&(!/^\d+$/.test(prefix.raw)||!/^\d+$/.test(token.raw)))||
                    (plan.familyColumn&&!family)||(plan.componentColumn&&!component?.raw.trim())||((mode==='matrix'||mode==='pair')&&!validDN(run))||
                    (kind==='pair'&&!validDN(branch))||(mode==='range'&&(!validDN(min)||!validDN(max)||+min.raw>+max.raw))||
                    (kind==='bolt'&&(!validDN(pipe)||!variant?.raw||(plan.boltCountColumn&&!validDN(boltCount))||
                        (plan.boltLengthColumn&&!validDN(boltLength))||(plan.boltDiameterColumn&&!boltDiameter?.raw)))){
                    issues.push({...witness,reason:'Missing or unsupported physical cell, exact MESC, DN, family or bolt variant; no inference applied.'});continue;
                }
                if(mode==='thermowell'&&!validDN(stemLength)){
                    issues.push({...witness,reason:'Thermowell stem length must be an explicit positive whole number in millimetres.'});continue;
                }
                if(mode==='assembly'){
                    if(!validDN(quantity)){
                        issues.push({...witness,reason:'Assembly quantity must be an explicit positive whole number.'});continue;
                    }
                    const index=family?db?.assemblies:db?.assembliesAcrossFamilies;
                    const hits=invalidCatalog?[]:index?.get(assemblyKey(mesc,family,component.raw))||[];
                    const disposition=provisionalMismatch?'benchmark-source-mismatch':catalogMismatch?'catalog-class-revision-mismatch':
                        db?.basis==='benchmark-provisional'?'approved-catalog-required':db?.schema!=='caps-db/v2'?'approved-catalog-required':hits.length===1?'catalog-linked':
                        hits.length?'ambiguous-catalog-component':'no-exact-catalog-component';
                    const selection=hits.length===1?hits[0]:null;
                    const use={...witness,tableId:chosen.id,mesc,family,component:component.raw,quantity:+quantity.raw,
                        catalogFamily:selection?.record.family??null,
                        assemblyTitle:context.raw,disposition,catalogRecords:hits.map(x=>x.index),catalogDn:selection?.record.dn??null,
                        catalog:db?{authority:db.authority,version:db.version,digest:db.digest}:null};
                    uses.push(use);
                    if(selection)candidates.push({...witness,mesc,dn:selection.record.dn,kind:'single',family:selection.record.family,component:component.raw,
                        branchDn:null,pipeDn:null,variant:null,boltCount:null,boltLength:null,boltDiameter:null,
                        assemblyDerived:true,assemblyUses:[use],witnesses:{mesc:[token],run:[]}});
                    continue;
                }
                const sizes=mode==='range'?runSizes.filter(n=>n>=+min.raw&&n<=+max.raw).sort((a,b)=>a-b):[mode==='thermowell'?thermowellDN:run?+run.raw:null];
                if(!sizes.length){issues.push({...witness,reason:'No configured run sizes within this range.'});continue;}
                for(const dn of sizes)candidates.push({...witness,mesc,dn,kind,family,branchDn:branch?+branch.raw:null,
                    pipeDn:pipe?+pipe.raw:null,variant:variant?.raw??null,component:component?.raw??(mode==='thermowell'?context.raw:null),
                    ...(mode==='thermowell'?{stemLengthMm:+stemLength.raw}:{}),
                    boltCount:boltCount?+boltCount.raw:null,boltLength:boltLength?+boltLength.raw:null,boltDiameter:boltDiameter?.raw??null,witnesses:{mesc:[prefix,token].filter(Boolean),
                        run:[run,min,max,mode==='thermowell'?context:null].filter(Boolean),branch:branch?[branch]:[],pipe:pipe?[pipe]:[],variant:variant?[variant]:[],boltCount,boltLength,boltDiameter}});
            }
        }
        const counts=new Map();
        candidates.filter(x=>!x.assemblyDerived).forEach(x=>{const k=contextKey(x);counts.set(k,(counts.get(k)||0)+1);});
        const records=candidates.map(candidate=>{
            const matchKey=contextKey(candidate), duplicate=counts.get(matchKey)>1;
            const contextual=db?.schema==='caps-db/v2';
            const useV1=!classProfile&&candidate.kind==='single'&&!candidate.family&&!candidate.component;
            const matches=contextual?(invalidCatalog?[]:db.rows.get(matchKey)||[]):useV1?db?.rows.get(key(candidate.mesc,candidate.dn))||[]:[];
            const fields=columns.map(column=>{
                const explicit=(value,type,rule,sources,unit)=>({column,status:'mapped',type,value,rule,sources,...(unit?{unit}:{})});
                const notApplicable=()=>({column,status:'explicit-source-null',value:null,rule:'not applicable for confirmed row layout'});
                if(column==='MESC number')return explicit(candidate.mesc,'identifier','literal MESC',candidate.witnesses.mesc);
                if(column==='Size 1 (DN)'&&candidate.assemblyDerived)return {column,status:'mapped',type:'integer',unit:'DN',
                    value:candidate.dn,rule:'DN of the unique exact approved catalog component, not assembly title DN',
                    evidence:{...candidate.assemblyUses[0].catalog,records:candidate.assemblyUses[0].catalogRecords}};
                if(column==='Size 1 (DN)')return candidate.dn===null?notApplicable():explicit(candidate.dn,'integer',
                    mode==='range'?'configured run series within explicit inclusive bounds':mode==='thermowell'?'explicit DN in thermowell title':'explicit run or DN header',candidate.witnesses.run,'DN');
                // Layout semantics establish non-applicability. Preserve an explicit
                // ordinary catalog mapping when one was supplied for the column.
                if((db?.basis==='benchmark-provisional'||!candidate.assemblyDerived&&!bindings[column])&&(
                    (column==='Size 2 (DN)'&&candidate.kind!=='pair')||
                    (['Pipe dia (DN)','Number of bolts','Bolt length (mm)','Bolt dia (in)'].includes(column)&&candidate.kind!=='bolt')))
                    return notApplicable();
                if(column==='Size 2 (DN)'&&candidate.kind==='pair')return explicit(candidate.branchDn,'integer','explicit branch DN',candidate.witnesses.branch,'DN');
                if(column==='Pipe dia (DN)'&&candidate.kind==='bolt')return explicit(candidate.pipeDn,'integer','explicit bolt table pipe DN',candidate.witnesses.pipe,'DN');
                if(column==='Number of bolts'&&candidate.boltCount!==null)return explicit(candidate.boltCount,'integer','explicit bolt count',[candidate.witnesses.boltCount]);
                if(column==='Bolt length (mm)'&&candidate.boltLength!==null)return explicit(candidate.boltLength,'integer','explicit metric bolt length',[candidate.witnesses.boltLength],'mm');
                if(column==='Bolt dia (in)'&&candidate.boltDiameter!==null)return explicit(candidate.boltDiameter,'text','literal inch diameter token',[candidate.witnesses.boltDiameter],'in');
                if(column==='Rating'&&useSourceRating)return {
                    column,status:'mapped',value:sourceRating.rating,type:'number',
                    rule:'explicit Word piping-class ASME rating',sources:[sourceRating.source],
                    evidence:{classId:sourceRating.classId,revision:sourceRating.classRevision,
                        scope:'piping class',tableId:sourceRating.tableId,raw:sourceRating.source.raw,context:sourceRating.context}
                };
                const identityField=column==='Class number'?'classId':column==='Rev.'?'classRevision':null;
                if(identityField&&sameScope)return explicit(identity[identityField],'string','explicit Word piping-class header',[identity.sources[identityField]]);
                if((column==='Ca (mm)'||column==='Ca (in)')&&allowance&&classProfile?.caMm==null){
                    const unit=column==='Ca (mm)'?'mm':'in', direct=unit===allowance.unit;
                    const value=unit==='mm'?Number(allowance.mm):direct?Number(allowance.raw):CapsClassProfile.inches(allowance.mm,entered?.places??null);
                    const evidence={classId,revision,origin:allowance.source?'Word':'user entry',input:allowance.raw,inputUnit:allowance.unit,
                        ...(allowance.source?{source:allowance.source,tableId:allowance.tableId}:{}),decimalPlaces:entered?.places??null};
                    if(value===null)return {column,status:'profile-precision-required',value:null,evidence};
                    return {column,status:'mapped',value,type:'number',unit,evidence,
                        rule:direct?'explicit corrosion allowance':unit==='in'&&entered?.places!=null?'converted mm to inch with explicit rounding':'exact corrosion allowance conversion',
                        ...(direct&&allowance.source?{sources:[allowance.source]}:{})};
                }
                const declared=CapsClassProfile.resolve(classProfile,candidate,column);
                if(declared)return declared;
                const bind=bindings[column];
                if(!bind)return {column,status:'unmapped',value:null};
                const evidence={authority:db.authority,version:db.version,digest:db.digest,column:bind,
                    sourceKey:contextual?JSON.parse(matchKey):{mesc:candidate.mesc,dn:candidate.dn},
                    records:matches.map(m=>m.index),
                    ...(db.basis?{basis:db.basis,referenceSha:db.referenceSha,referenceRevision:db.referenceRevision,referenceRows:matches.map(m=>m.record.referenceRow)}:{}),unit:matches.length===1?matches[0].record.units?.[bind]??null:null};
                if(provisionalMismatch)return {column,status:'benchmark-source-mismatch',value:null,evidence};
                if(catalogMismatch)return {column,status:'catalog-class-revision-mismatch',value:null,evidence};
                if(!contextual&&!useV1)return {column,status:'contextual-catalog-required',value:null,evidence};
                if(matches.length!==1)return {column,status:matches.length?'ambiguous-db-key':'no-db-match',value:null,evidence};
                const values=matches[0].record.values;
                if(!Object.hasOwn(values,bind))return {column,status:'no-db-field',value:null,evidence};
                return {column,status:values[bind]===null?'explicit-db-null':'mapped',type:values[bind]===null?'blank':typeof values[bind],value:values[bind],evidence};
            });
            const complete=!duplicate&&fields.every(f=>['mapped','explicit-db-null','explicit-source-null'].includes(f.status));
            const {witnesses,...preview}=candidate;
            return {...preview,fields,disposition:duplicate?'duplicate-source-key':complete?'mapped-preview':'incomplete'};
        });
        const selection={tableId:chosen.id,firstRow:first,lastRow:last,firstColumn:left,lastColumn:right};
        return {schema:'caps-explicit-preview/v1',profile:plan.profile,classProfile,selection,wordSha:source.revision,htmlSha:source.htmlSha256,
            plan,columns,records:reconcile(records),issues,exclusions,assemblyUses:uses,
            warnings:[...(catalogMismatch?['Catalog class or revision differs from this profile; catalog fields remain unresolved.']:[]),
                ...(entered&&wordCa&&entered.raw&&allowance.mm!==wordCa.mm?['The entered corrosion allowance overrides a different value in Word.']:[]),
                ...(source.classAllowance?.status==='ambiguous'&&!entered&&classProfile?.caMm==null?['Word corrosion allowance is inconsistent or lacks a supported unit. Confirm the value.']:[]),
                ...(provisionalMismatch?['Provisional catalog belongs to a different source document.']:[]),
                ...(db?.basis?['Benchmark catalog: provisional values only, not approved for production.']:[]),
                ...(plan.profile==='caps-30'&&source.classRating?.status==='ambiguous'&&classProfile?.rating==null
                    ?['Word class rating is ambiguous. No rating inferred.']:[]),
                ...(plan.profile==='caps-30'&&sourceRating&&classProfile&&!matchingRatingScope
                    ?['Word class or revision differs from the enabled class profile. The Word rating was not used.']:[]),
                ...(plan.profile==='caps-30'&&matchingRatingScope&&classProfile?.rating!=null&&String(sourceRating.rating)!==classProfile.rating
                    ?['The explicit class-profile rating overrides a different rating in Word. Verify the override.']:[])],
            unclassifiedTables:source.tables.filter(t=>t.id!==chosen.id&&t.id!==plan.contextTableId&&t.id!==plan.stemHeaderTableId).map(({id,part,path})=>({id,part,path})),
            db:db?{digest:db.digest,authority:db.authority,version:db.version,basis:db.basis,referenceSha:db.referenceSha,sourceSha:db.sourceSha,referenceRevision:db.referenceRevision}:null};
    }
    function reconcile(records){
        const byKey=new Map(), result=[];
        for(const row of records){
            const k=contextKey(row);
            if(!byKey.has(k))byKey.set(k,[]);
            byKey.get(k).push({...row});
        }
        for(const group of byKey.values()){
            if(group.length===1){result.push(group[0]);continue;}
            const direct=group.filter(r=>!r.assemblyDerived), derived=group.filter(r=>r.assemblyDerived);
            const values=new Map();
            let compatible=true;
            for(const row of group)for(const f of row.fields)if(f.status==='mapped'||f.status==='explicit-db-null'||f.status==='explicit-source-null'){
                if(values.has(f.column)&&values.get(f.column)!==f.value)compatible=false;
                values.set(f.column,f.value);
            }
            if(derived.length&&direct.length<=1&&compatible){
                // A data-table occurrence takes precedence over an assembly use. The use still remains independently auditable.
                const first=direct[0]??derived[0];
                result.push({...first,assemblyUses:derived.flatMap(r=>r.assemblyUses||[])});
            }else for(const row of group)result.push({...row,disposition:'duplicate-source-key'});
        }
        return result;
    }
    function validateSelections(previews) {
        if(!Array.isArray(previews)||previews.length===0)throw Error('Add at least one reviewed selection.');
        const base=previews[0], selected=new Map();
        for(const part of previews) {
            if(part.schema!=='caps-explicit-preview/v1'||part.wordSha!==base.wordSha||part.htmlSha!==base.htmlSha||
                part.profile!==base.profile||JSON.stringify(part.plan?.guidedAllowance??null)!==JSON.stringify(base.plan?.guidedAllowance??null)||JSON.stringify(part.classProfile)!==JSON.stringify(base.classProfile)||part.db?.digest!==base.db?.digest||!part.plan?.tableId)
                throw Error('Reviewed matrices must use one current source, CAPS layout, and DB snapshot.');
            const s=part.selection;
            if(!s||s.tableId!==part.plan.tableId||![s.firstRow,s.lastRow,s.firstColumn,s.lastColumn].every(n=>Number.isSafeInteger(n)&&n>0)||
                s.lastRow<s.firstRow||s.lastColumn<s.firstColumn)
                throw Error('Preview the physical selection again before combining.');
            const prior=selected.get(s.tableId)||[];
            // Shared DN columns and headings are evidence, not claimed MESC cells.
            // Reject intersecting claims even when the overlap contains no output rows.
            if(prior.some(x=>s.firstRow<=x.lastRow&&s.lastRow>=x.firstRow&&s.firstColumn<=x.lastColumn&&s.lastColumn>=x.firstColumn))
                throw Error('Selections overlap in the same table: choose different MESC columns or non-overlapping rows.');
            prior.push(s);selected.set(s.tableId,prior);
        }
    }
    function combine(previews) {
        validateSelections(previews);
        const base=previews[0];
        const records=reconcile(previews.flatMap(part=>part.records.map(r=>({...r,tableId:part.plan.tableId}))));
        const consumed=new Set(previews.flatMap(p=>[p.plan.tableId,p.plan.contextTableId,p.plan.stemHeaderTableId]).filter(Boolean));
        return {...base,selection:undefined,plan:{profile:base.profile,matrices:previews.map(p=>p.plan)},selections:previews.map(p=>p.selection),records,
            assemblyUses:previews.flatMap(part=>part.assemblyUses||[]),
            issues:previews.flatMap(part=>part.issues.map(x=>({...x,tableId:part.plan.tableId}))),
            exclusions:previews.flatMap(part=>part.exclusions.map(x=>({...x,tableId:part.plan.tableId}))),
            unclassifiedTables:base.unclassifiedTables.filter(x=>!consumed.has(x.id))};
    }

    return {profiles,readSource,readDb,inspect,previewRows,map,combine,validateSelections};
})();
