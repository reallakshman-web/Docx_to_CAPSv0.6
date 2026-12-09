/* Suggested rules are tied to preserved cells or to an exact-source saved recipe.
   The explicit mapper remains the only conversion and validation authority. */
const CapsSectionPresets = (() => {
    'use strict';
    const aliases={
        prefix:/^(?:mesc prefix|mesc base|mesc number prefix)$/,
        mesc:/^(?:full )?mesc(?: (?:code|number|no))?$/,
        run:/^(?:run (?:dn|size|diameter)|dn run|main dn|header dn|size 1 dn)$/,
        branch:/^(?:branch (?:dn|size|diameter)|dn branch|outlet dn|size 2 dn)$/,
        min:/^(?:minimum|minimum run|run min|min|min run) dn$/,
        max:/^(?:maximum|maximum run|run max|max|max run) dn$/,
        pipe:/^(?:pipe dn|dn pipe|pipe size|dn)$/,
        variant:/^(?:bolt variant|bolt type|variant)$/,
        count:/^(?:bolt count|number of bolts|bolt quantity)$/,
        length:/^(?:bolt length mm|metric bolt length)$/,
        diameter:/^(?:bolt diameter in|bolt diameter inch|inch bolt diameter)$/,
        stem:/^length mm$/,
        quantity:/^(?:quantity|qty|use quantity)$/,
        family:/^(?:family|component family)$/,
        component:/^(?:component|component identifier|component description|item description|description)$/
    };
    const numeric=['headerRow','firstRow','lastRow','prefixColumn','firstSizeColumn','lastSizeColumn','suffixWidth','familyColumn','componentColumn','componentHeaderRow','contextRow','contextColumn','stemHeaderRow','stemLengthColumn','useQuantityColumn','mescColumn','runColumn','branchColumn','minColumn','maxColumn','pipeColumn','variantColumn','boltCountColumn','boltLengthColumn','boltDiameterColumn'];
    const modes=['matrix','pair','range','bolt','thermowell','assembly'];
    const phrase=s=>(s??'').toLowerCase().replace(/[().\n\t]+/g,' ').replace(/\s+/g,' ').trim();
    const dn=s=>typeof s==='string'&&/^\d+$/.test(s)&&Number.isSafeInteger(+s)&&+s>0;
    const mesc=s=>typeof s==='string'&&/^\d{10}$/.test(s);
    const marker=s=>typeof s==='string'&&/^(?:-|—|–|N\/?A|NOT APPLICABLE)$/i.test(s);
    function given(source, pack){
        if(pack?.schema!=='caps-selection-set/v1'||pack.sourceSha!==source.revision||
            !Object.hasOwn(CapsExplicit.profiles,pack.layout)||!Array.isArray(pack.plans)||!pack.plans.length||pack.plans.length>250)
            throw Error('Saved preset mappings must match this exact Word revision and declare a CAPS layout.');
        const tableId=n=>source.tables.find(table=>table.number===n)?.id;
        return pack.plans.map(p=>{
            const rule={mode:p.mode,profile:pack.layout,tableId:tableId(p.tableIndex)};
            if(!rule.tableId||!modes.includes(rule.mode))throw Error('A saved preset has an invalid source table or layout.');
            for(const name of numeric)if(p[name]!=null){
                if(!Number.isSafeInteger(p[name])||p[name]<1)throw Error('A saved preset has an invalid '+name+'.');
                rule[name]=p[name];
            }
            for(const name of ['family','marker','variantSource'])if(p[name]!=null){
                if(typeof p[name]!=='string')throw Error('A saved preset has an invalid '+name+'.');
                rule[name]=p[name];
            }
            for(const [key,n] of [['contextTableId',p.contextIndex],['stemHeaderTableId',p.headerIndex]])if(n!=null){
                rule[key]=tableId(n);
                if(!rule[key])throw Error('A saved preset refers to a missing title or header table.');
            }
            if(p.runSizes!=null){
                if(!Array.isArray(p.runSizes)||!p.runSizes.length||!p.runSizes.every(x=>Number.isSafeInteger(x)&&x>0))
                    throw Error('A saved preset has an invalid run DN series.');
                rule.runSizes=p.runSizes.slice();
            }
            return {rule,evidence:'Saved mapping for this exact Word file'};
        });
    }
    const grids=new WeakMap();
    function inspect(source,table){
        if(!grids.has(source))grids.set(source,new Map());
        const byTable=grids.get(source);
        if(!byTable.has(table.id))byTable.set(table.id,CapsExplicit.inspect(source,table));
        return byTable.get(table.id);
    }
    function detect(source,mode,variant){
        const grid=t=>inspect(source,t);
        const candidates=[];
        const role=(row,key)=>{
            const found=row.map((c,i)=>aliases[key].test(phrase(c.text))?i+1:0).filter(Boolean);
            return found.length===1?found[0]:0;
        };
        function context(t, first, title){
            const owner=t.table.parentElement.closest('[data-source-id]');
            const choices=[];
            for(const peer of source.tables.filter(x=>x.number<=t.number&&x.number>=t.number-2&&x.part===t.part&&x.table.parentElement.closest('[data-source-id]')===owner)){
                grid(peer).slice(0,peer===t?first-1:grid(peer).length).forEach((row,i)=>row.forEach((c,j)=>{
                    if(title.test(phrase(c.heading)))choices.push({contextTableId:peer.id,contextRow:i+1,contextColumn:j+1});
                }));
            }
            return choices.length===1?choices[0]:null;
        }
        for(const table of source.tables){
            const rows=grid(table);
            for(let h=0;h<rows.length-1;h++){
                const headings=rows[h];
                const read=(row,col)=>row[col-1]?.text??null;
                const rule={mode,tableId:table.id,firstRow:h+2};
                for(const [key,prop] of [['family','familyColumn'],['component','componentColumn']]){
                    const col=role(headings,key);if(col)rule[prop]=col;
                    if(!col&&headings.filter(cell=>aliases[key].test(phrase(cell.text))).length>1) rule.ambiguous=true;
                }
                if(rule.ambiguous)continue;
                const lead=rows.slice(0,h).map((cells,i)=>({cells,row:i+1}));
                const prior=lead.findLastIndex(({cells})=>role(cells,'mesc')||role(cells,'prefix'));
                if(prior>=0)lead.splice(0,prior+1);
                if(!rule.familyColumn){
                    const families=lead.flatMap(({cells})=>cells.map(c=>/^\s*family\s*:\s*(\S.*?)\s*$/i.exec(c.heading??'')).filter(Boolean));
                    if(families.length===1)rule.family=families[0][1];
                }
                let inputs=[],tokens=[],check;
                if(mode==='matrix'){
                    const prefix=role(headings,'prefix');
                    const sizes=headings.map((c,i)=>i+1>prefix&&dn(c.text)?i+1:0).filter(Boolean);
                    if(!prefix||!sizes.length||sizes.some((n,i)=>n!==sizes[0]+i)||
                        new Set(sizes.map(n=>Number(read(headings,n)))).size!==sizes.length)continue;
                    Object.assign(rule,{headerRow:h+1,prefixColumn:prefix,firstSizeColumn:sizes[0],lastSizeColumn:sizes.at(-1)});
                    inputs=[prefix,...sizes];tokens=sizes;
                    check=row=>/^\d{1,9}$/.test(read(row,prefix)??'')&&sizes.some(col=>/^\d+$/.test(read(row,col)??'')||marker(read(row,col)));
                }else{
                    const full=role(headings,'mesc');if(!full)continue;
                    rule.mescColumn=full;tokens=[full];inputs=[full];
                    if((mode==='pair'||mode==='range')&&!rule.componentColumn){
                        const named=lead.filter(({cells})=>cells.some((c,i)=>i!==full-1&&/^component(?: name)?$/.test(phrase(c.heading)))&&
                            cells[full-1]?.heading?.trim());
                        if(named.length===1)rule.componentHeaderRow=named[0].row;
                    }
                    const needed={pair:[['run','runColumn'],['branch','branchColumn']],
                        range:[['branch','branchColumn'],['min','minColumn'],['max','maxColumn']],
                        bolt:[['pipe','pipeColumn'],...(variant==='heading'?[]:[['variant','variantColumn']])],
                        thermowell:[['stem','stemLengthColumn']],assembly:[['quantity','useQuantityColumn']]}[mode];
                    if(!needed)continue;
                    for(const [key,prop] of needed){rule[prop]=role(headings,key);inputs.push(rule[prop]);}
                    if(inputs.includes(0)||(mode==='assembly'&&!rule.componentColumn))continue;
                    if(mode==='bolt'){
                        rule.variantSource=variant;
                        for(const [key,prop] of [['count','boltCountColumn'],['length','boltLengthColumn'],['diameter','boltDiameterColumn']]){
                            const col=role(headings,key);if(col){rule[prop]=col;inputs.push(col);}
                        }
                    }
                    if(mode==='thermowell'||mode==='assembly'||mode==='bolt'&&variant==='heading'){
                        const title=mode==='thermowell'?/^thermowell\b.*\bdn\s*\d+\b/:mode==='assembly'?/^assembly(?:\s|:|$)/:/^(?:bolt variant|bolt type)\s*:\s*\S/;
                        const found=context(table,rule.firstRow,title);
                        if(!found)continue;
                        Object.assign(rule,found);
                        if(mode==='thermowell')Object.assign(rule,{stemHeaderTableId:table.id,stemHeaderRow:h+1});
                    }
                    if(mode==='range'){
                        const explicit=rows.slice(0,h).flatMap(row=>row.map(c=>/^run dn series\s*:\s*(\d+(?:\s*,\s*\d+)*)$/i.exec(c.heading??'')).filter(Boolean));
                        if(explicit.length===1){
                            const values=explicit[0][1].split(',').map(x=>Number(x.trim()));
                            if(values.every(x=>Number.isSafeInteger(x)&&x>0)&&new Set(values).size===values.length)rule.runSizes=values;
                        }
                    }
                    check=row=>mesc(read(row,full))||marker(read(row,full));
                }
                const roles=[...inputs,...[rule.familyColumn,rule.componentColumn].filter(Boolean)];
                if(new Set(roles).size!==roles.length||!check(rows[h+1]))continue;
                // An invalid MESC row remains in scope, where the mapper
                // will report it. Only another explicit matching header
                // terminates the section; an empty or malformed row does not.
                const nextHeader=(row)=>mode==='matrix'
                    ?!!role(row,'prefix')&&row.some((c,i)=>i+1>role(row,'prefix')&&dn(c.text))
                    :!!role(row,'mesc');
                let last=h+1;
                while(last<rows.length&&!nextHeader(rows[last]))last++;
                const data=rows.slice(h+1,last);
                const possibleMarkers=[...new Set(data.flatMap(row=>tokens.map(col=>read(row,col))).filter(marker))];
                if(possibleMarkers.length>1)continue;
                if(possibleMarkers.length)rule.marker=possibleMarkers[0];
                if(mode==='matrix'){
                    const widths=new Set(data.flatMap(row=>tokens.flatMap(col=>{
                        const raw=read(row,col),prefix=read(row,rule.prefixColumn);
                        return /^\d+$/.test(raw??'')&&(prefix?.length??0)+raw.length===10?[raw.length]:[];
                    })));
                    if(widths.size!==1)continue;
                    rule.suffixWidth=[...widths][0];
                }
                if(!data.some(row=>tokens.some(col=>{
                    const raw=read(row,col);return mode==='matrix'?/^\d+$/.test(raw??''):mesc(raw);
                })))continue;
                rule.lastRow=last;
                candidates.push({rule,evidence:'Matching source headings in row '+(h+1)});
            }
        }
        return candidates;
    }
    function detectNative(source,mode,variant){
        if(mode==='bolt'&&variant!=='heading')return [];
        const result=[], owner=t=>t.table.parentElement.closest('[data-source-id]');
        const same=(a,b)=>b&&a.part===b.part&&owner(a)===owner(b);
        const n=(row,i)=>row[i]?.text??null;
        const at=t=>inspect(source,t);
        function add(table,rows,rule,tokenColumns,note){
            const data=rows.slice(rule.firstRow-1,rule.lastRow);
            const markers=[...new Set(data.flatMap(row=>tokenColumns.map(c=>n(row,c-1))).filter(marker))];
            if(markers.length>1)return;
            result.push({rule:{mode,tableId:table.id,...rule,...(markers.length?{marker:markers[0]}:{})},evidence:note});
        }
        for(let i=0;i<source.tables.length;i++){
            const table=source.tables[i];
            const rows=at(table);if(!rows.length)continue;
            const h0=rows[0], h1=rows[1]||[];
            const data=rows.slice(2);
            if(mode==='matrix'&&h0.length===2&&/^nominal diameter dn$/.test(phrase(h0[1].heading))&&
                phrase(n(h1,0))==='item description'&&phrase(n(h1,1))==='mesc'&&h1.length>2&&
                h1.slice(2).every(c=>dn(c.text))&&new Set(h1.slice(2).map(c=>+c.text)).size===h1.length-2){
                const codes=h1.slice(2).map((_,ix)=>ix+3),widths=new Set(), family=h0[0].heading?.trim();
                for(const row of data)for(const column of codes){
                    const prefix=n(row,1), suffix=n(row,column-1);
                    if(/^\d+$/.test(prefix??'')&&/^\d+$/.test(suffix??'')&&prefix.length+suffix.length===10)
                        widths.add(suffix.length);
                }
                if(widths.size===1)add(table,rows,{headerRow:2,firstRow:3,lastRow:rows.length,prefixColumn:2,
                    firstSizeColumn:3,lastSizeColumn:h1.length,suffixWidth:[...widths][0],componentColumn:1,...(family?{family}:{})},
                    codes,'Native Word MESC / Nominal Diameter heading');
            }
            const pair=mode==='pair'&&['run','x','branch',''].every((s,k)=>phrase(n(h0,k))===s)&&
                [0,2].every(k=>phrase(n(h1,k))==='dn');
            const range=mode==='range'&&['branch','run min','-','run max',''].every((s,k)=>phrase(n(h0,k))===s)&&
                [0,1,3].every(k=>phrase(n(h1,k))==='dn');
            if(data.length&&(pair||range)){
                const cols=pair?{runColumn:1,branchColumn:3}:{branchColumn:1,minColumn:2,maxColumn:4};
                const sizes=Object.values(cols);
                // Explicit DN axes and named component columns. Never use the separator column
                // or a numeric-looking cell alone as an identifier.
                if(!data.some(row=>sizes.every(c=>dn(n(row,c-1)))))continue;
                for(let col=pair?4:5;col<h0.length;col++){
                    if(!/^[A-Za-z][A-Za-z0-9]{1,12}$/.test(n(h0,col)??'')||phrase(n(h1,col))!==''||
                        !data.some(row=>mesc(n(row,col)))||
                        !data.every(row=>mesc(n(row,col))||marker(n(row,col))||n(row,col)===''))continue;
                    add(table,rows,{...cols,firstRow:3,lastRow:rows.length,mescColumn:col+1,componentHeaderRow:1},
                        [col+1],'Native Word '+(pair?'run and branch':'branch and run limits')+' DN headings');
                }
            }
            if(mode==='assembly'){
                // Native assembly sheets carry a figure/DN title, a separate Branch note, then
                // the quantity-bearing list without column headers. Anchor the whole triplet
                // within one Word story; numbers alone are not evidence of an assembly.
                const branch=source.tables[i-1], title=source.tables[i-2];
                if(!same(table,branch)||!same(table,title)||branch.rows.length!==1||title.rows.length!==1)continue;
                const heading=at(title)[0], note=at(branch)[0];
                const singleLabel=row=>row[0]?.heading&&row.slice(1).every(c=>!c.heading?.trim()&&!c.text?.trim());
                if(!singleLabel(heading)||!singleLabel(note)||
                    !/^\D.+\bdn\s+\d+\s+fig\s+[a-z0-9]+\s+dn\s+\d+\s*[-–]\s*\d+$/.test(phrase(heading[0].heading))||
                    !/^branch\s*:\s*\S/.test(phrase(note[0].heading)))continue;
                const componentRows=rows.filter(row=>row.length===3&&!!n(row,0)?.trim()&&dn(n(row,1))&&
                    (mesc(n(row,2))||marker(n(row,2))));
                // Keep a malformed following row visible to the explicit mapper; do not trim
                // the selected component range to only the rows that happen to parse cleanly.
                if(!componentRows.includes(h0)||!componentRows.some(row=>mesc(n(row,2))))continue;
                add(table,rows,{firstRow:1,lastRow:rows.length,contextTableId:title.id,contextRow:1,
                    contextColumn:1,componentColumn:1,useQuantityColumn:2,mescColumn:3},[3],
                    'Native Word assembly figure, Branch note and component quantities');
                continue;
            }
            if(mode!=='thermowell'&&!(mode==='bolt'&&variant==='heading'))continue;
            const heading=source.tables[i-1], title=source.tables[i-2];
            if(!same(table,heading)||!same(table,title)||heading.rows.length!==1||title.rows.length!==1)continue;
            const headingRow=at(heading)[0], titleRow=at(title)[0], titleText=phrase(titleRow[0]?.heading);
            const context={contextTableId:title.id,contextRow:1,contextColumn:1};
            if(mode==='thermowell'&&/^thermowell\b.*\bdn\s*\d+\b/.test(titleText)&&
                headingRow.length===2&&phrase(n(headingRow,0))==='length mm'&&aliases.mesc.test(phrase(n(headingRow,1)))&&
                rows.every(row=>row.length===2&&dn(n(row,0))&&(mesc(n(row,1))||marker(n(row,1))))){
                add(table,rows,{...context,firstRow:1,lastRow:rows.length,mescColumn:2,stemLengthColumn:1,
                    stemHeaderTableId:heading.id,stemHeaderRow:1},[2],'Native Word thermowell title and separate length header');
            }
            if(mode==='bolt'&&/\bbolt\s*set\b/.test(titleText)&&headingRow.length===6&&
                ['dn','nr','inch','x','mm'].every((s,k)=>phrase(n(headingRow,k))===s)&&aliases.mesc.test(phrase(n(headingRow,5)))&&
                rows.every(row=>row.length===6&&dn(n(row,0))&&dn(n(row,1))&&n(row,3)==='x'&&dn(n(row,4))&&
                    (mesc(n(row,5))||marker(n(row,5))))){
                add(table,rows,{...context,variantSource:'heading',firstRow:1,lastRow:rows.length,pipeColumn:1,
                    boltCountColumn:2,boltDiameterColumn:3,boltLengthColumn:5,mescColumn:6},
                    [6],'Native Word bolt-set title and separate dimension header');
            }
        }
        return result;
    }
    return {detect:(source,mode,variant)=>[...detect(source,mode,variant),...detectNative(source,mode,variant)],given,numeric};
})();
