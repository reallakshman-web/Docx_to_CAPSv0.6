/* Local, read-only locator. The CAPS mapping remains the only conversion authority. */
const CapsFind=(()=>{
    'use strict';
    const normalize=value=>String(value??'').normalize('NFKC').toLowerCase()
        .replace(/[\u2010-\u2015]/g,'-').replace(/\s+/g,' ').trim();
    function parse(query){
        const raw=normalize(query), location=/^table\s+#?(\d+)(?:\s+row\s+(\d+))?(?:\s|$)/.exec(raw);
        const terms=(location?raw.slice(location[0].length):raw).match(/"[^"]+"|[^\s"]+/g)||[];
        return {table:location?Number(location[1]):null,row:location?.[2]?Number(location[2]):null,
            terms:terms.map(t=>t.replace(/^"|"$/g,''))};
    }
    function contains(value,term){
        // Full codes must match as complete identifiers, retaining leading zeros.
        return /^\d{10}$/.test(term)?(value.match(/\d+/g)||[]).includes(term):value.includes(term);
    }
    function indexWord(source){
        const entries=[];
        for(const t of source.tables){
            entries.push({kind:'table',table:t,row:1,column:null,name:t.title||'Untitled table',search:normalize(t.title)});
            for(const [i,row] of CapsExplicit.previewRows(source,t,0,t.rows.length).entries()){
                for(const [j,cell] of row.entries())if(cell.text?.trim())
                    entries.push({kind:'word',table:t,row:i+1,column:j+1,name:cell.text,search:normalize(cell.text)});
            }
        }
        return entries;
    }
    const plainStatus={
        'mapped-preview':'Mapped candidate','incomplete':'Missing data','duplicate-source-key':'Duplicate source key',
        'catalog-linked':'Catalogue linked','approved-catalog-required':'Approved catalogue needed',
        'ambiguous-catalog-component':'Conflicting catalogue matches','no-exact-catalog-component':'No exact catalogue match',
        'catalog-class-revision-mismatch':'Catalogue class or revision differs','benchmark-source-mismatch':'Benchmark source differs'
    };
    function indexMapping(source,preview){
        if(!preview||preview.wordSha!==source.revision||preview.htmlSha!==source.htmlSha256)return [];
        const tables=new Map(source.tables.map(t=>[t.id,t])), entries=[];
        for(const [group,list] of [['mapped',preview.records],['issue',preview.issues],['assembly',preview.assemblyUses||[]]]){
            for(const r of list){
                const table=tables.get(r.tableId??preview.selection?.tableId);
                if(!table||!Number.isInteger(r.row)||!Number.isInteger(r.column))continue;
                const size=r.pipeDn?'Pipe DN '+r.pipeDn:r.dn?'DN '+r.dn+(r.branchDn?' × '+r.branchDn:''):'';
                const status=plainStatus[r.disposition]||(group==='issue'?'Source issue':'Assembly use');
                const name=group==='issue'?r.reason:[r.mesc,r.component||r.family,r.variant,size].filter(Boolean).join(' · ');
                entries.push({kind:group,table,row:r.row,column:r.column,name,status,
                    search:normalize([name,status,r.assemblyTitle,...(r.source||[]).map(s=>s.raw)].filter(Boolean).join(' '))});
            }
        }
        return entries;
    }
    function mount(host,toggle){
        host.innerHTML='<section class="caps-source-card caps-find" aria-labelledby="caps-find-title">'+
          '<div class="caps-find-heading"><h4 id="caps-find-title">Find in Word or CAPS mapping</h4><button type="button" id="caps-find-close">Close Find</button></div>'+
          '<form class="caps-find-search" role="search" aria-label="Find source evidence">'+
          '<label>Search <input type="search" id="caps-find-query" maxlength="180" placeholder="e.g. valve, 7680020701, table 44"></label>'+
          '<label>Look in <select id="caps-find-scope"><option value="all">Word + current mapping</option><option value="word">Word tables</option><option value="mapped">Mapped candidates</option><option value="issues">Issues and assembly uses</option></select></label>'+
          '<button type="submit">Find</button></form>'+
          '<p class="caps-find-help">Search a component, MESC code, or table number. Open a result to see its Word cell without changing the mapping.</p>'+
          '<p id="caps-find-state" role="status"></p>'+
          '<div class="caps-find-grid"><div><ol id="caps-find-results"></ol><div class="caps-find-paging">'+
          '<button type="button" id="caps-find-prev" disabled>Previous results</button><button type="button" id="caps-find-next" disabled>Next results</button></div></div>'+
          '<section id="caps-find-context" aria-labelledby="caps-find-location" hidden><h5 id="caps-find-location" tabindex="-1"></h5>'+
          '<p id="caps-find-evidence"></p><div class="caps-table-preview-scroll" tabindex="0" aria-label="Source table around the selected result">'+
          '<table id="caps-find-table"></table></div><button type="button" id="caps-find-back">Back to result</button></section></div></section>';
        const $=id=>host.querySelector('#'+id);
        const query=$('caps-find-query'),scope=$('caps-find-scope'),list=$('caps-find-results'),context=$('caps-find-context'),state=$('caps-find-state');
        const prev=$('caps-find-prev'),next=$('caps-find-next'), pageSize=10;
        let source=null,mapping=null,wordIndex=null,mappedIndex=null,hits=[],offset=0,active=null,timer;
        const add=(parent,tag,label)=>{const node=document.createElement(tag);node.textContent=label;parent.append(node);return node;};
        function detail(entry,button){
            active=button;context.hidden=false;
            const loc=$('caps-find-location');
            loc.textContent='Table '+entry.table.number+(entry.kind==='table'?'':' · Row '+entry.row+' · Column '+entry.column);
            $('caps-find-evidence').textContent=(entry.status?entry.status+' · ':'')+entry.table.part+
                (entry.kind==='table'?' · First rows of this preserved table.':' · Highlighted cell in the preserved Word table.');
            const table=$('caps-find-table');
            table.replaceChildren();
            const start=Math.max(0,entry.row-3), rows=CapsExplicit.previewRows(source,entry.table,start,5);
            const width=Math.max(0,...rows.map(r=>r.length)), header=table.createTHead().insertRow();
            add(header,'th','Row').scope='col';
            for(let c=1;c<=width;c++)add(header,'th',String(c)).scope='col';
            const body=table.createTBody();let target=null;
            rows.forEach((row,i)=>{
                const tr=body.insertRow();add(tr,'th',String(start+i+1)).scope='row';
                for(let j=0;j<width;j++){
                    const cell=row[j], td=add(tr,'td',cell?(cell.text??'Not preserved'):'');
                    if(cell?.span>1)add(td,'small','Spans '+cell.span+' grid columns');
                    if(start+i+1===entry.row&&j+1===entry.column){
                        td.classList.add('caps-find-target');td.setAttribute('aria-label','Located Word cell: '+td.textContent);
                        target=td;
                    }
                }
            });
            loc.focus({preventScroll:true});
            loc.scrollIntoView({block:'nearest'});
            if(target)target.scrollIntoView({block:'nearest',inline:'nearest'});
        }
        function render(){
            list.replaceChildren();context.hidden=true;active=null;
            const range=hits.slice(offset,offset+pageSize);
            for(const entry of range){
                const li=add(list,'li',''), b=add(li,'button','');
                b.type='button';b.className='caps-find-result';
                add(b,'strong',entry.name.length>150?entry.name.slice(0,147)+'…':entry.name);
                add(b,'small','Table '+entry.table.number+(entry.kind==='table'?'':' · Row '+entry.row+' · Column '+entry.column)+
                    ' · '+(entry.status||'Word '+(entry.kind==='table'?'table':'cell')));
                b.onclick=()=>detail(entry,b);
            }
            prev.disabled=offset===0;next.disabled=offset+pageSize>=hits.length;
            const proceed=offset?prev:next;
            if(hits.length)state.textContent=(offset+1)+'–'+(offset+range.length)+' of '+hits.length+' matches.';
            if(document.activeElement===proceed&&proceed.disabled)query.focus();
        }
        function search(){
            clearTimeout(timer);offset=0;hits=[];
            const {table,row,terms}=parse(query.value);
            if(!source?.tables.length)state.textContent='Load a Word document in Step 2 to search its preserved tables.';
            else if(table===null&&!terms.length)state.textContent='Enter a search term or a location such as table 44 row 3.';
            else {
                const mode=scope.value;
                if((mode==='all'||mode==='word')&&!wordIndex)wordIndex=indexWord(source);
                if((mode==='all'||mode==='mapped'||mode==='issues')&&!mappedIndex)mappedIndex=indexMapping(source,mapping);
                const lookup=mode==='all'?[...wordIndex,...mappedIndex]:mode==='word'?wordIndex:
                    mappedIndex.filter(e=>mode==='mapped'?e.kind==='mapped':e.kind!=='mapped');
                hits=lookup.filter(e=>(table===null||e.table.number===table)&&(row===null||e.row===row&&e.kind!=='table')&&
                    (terms.length?terms.every(t=>contains(e.search,t)):row!==null||e.kind==='table'||mode==='mapped'||mode==='issues'));
                // Prefer an exact code or title over substring hits; preserve source order on ties.
                if(terms.length===1)hits.sort((a,b)=>Number(b.search===terms[0])-Number(a.search===terms[0]));
                if(!hits.length)state.textContent=(mode==='mapped'||mode==='issues')&&!mapping
                    ?'No current CAPS mapping. Convert a section first, or search Word tables.'
                    :'No matches in this scope. A split MESC code can be found in current mapping only after its section is converted.';
            }
            render();
        }
        const refresh=()=>{
            const s=CapsMappingUI.findSource(), m=CapsMappingUI.get();
            if(s===source&&m===mapping)return;
            if(s!==source)wordIndex=null;
            source=s;mapping=m;mappedIndex=null;
            if(!host.hidden)search();else {list.replaceChildren();hits=[];context.hidden=true;active=null;}
        };
        host.querySelector('form').onsubmit=e=>{e.preventDefault();search();};
        query.oninput=()=>{clearTimeout(timer);timer=setTimeout(search,150);};
        scope.onchange=search;
        const step=delta=>{offset+=delta*pageSize;render();list.querySelector('button')?.focus();};
        prev.onclick=()=>step(-1);next.onclick=()=>step(1);
        $('caps-find-back').onclick=()=>active?.focus();
        function close(){
            clearTimeout(timer);
            host.hidden=true;toggle.setAttribute('aria-expanded','false');toggle.focus();
        }
        $('caps-find-close').onclick=close;
        host.addEventListener('keydown',e=>{if(e.key==='Escape'){e.preventDefault();close();}});
        toggle.onclick=()=>{
            if(!host.hidden){close();return;}
            host.hidden=false;toggle.setAttribute('aria-expanded','true');refresh();search();query.focus();
        };
        return {refresh};
    }
    return {mount};
})();
