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
    function detect(source,mode,variant){
        const inspected=new Map();
        const grid=t=>{
            if(!inspected.has(t.id))inspected.set(t.id,CapsExplicit.inspect(source,t));
            return inspected.get(t.id);
        };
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
    return {detect,given,numeric};
})();
