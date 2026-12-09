/* Two serializations of the same explicit typed CAPS rows. No inferred blanks. */
const CapsTypedExport = (() => {
    'use strict';
    const types=new Set(['text','identifier','integer','decimal']);
    const illegalXml=/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/;
    const xml=s=>String(s).replace(/[&<>"'\r]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;','\r':'&#13;'})[c]);
    function checkPolicy(spec,columns,profile){
        if(spec?.schema!=='caps-export/v1'||spec.profile!==profile||typeof spec.name!=='string'||!spec.name.trim()||
            typeof spec.authority!=='string'||!spec.authority.trim()||typeof spec.version!=='string'||!spec.version.trim()||!Array.isArray(spec.fields)||
            spec.fields.length!==columns.length)throw Error('Supply a named and versioned authority profile for the selected layout.');
        spec.fields.forEach((f,i)=>{
            if(f?.column!==columns[i]||!types.has(f.type)||typeof f.allowBlank!=='boolean'||
                (f.unit!==undefined&&(typeof f.unit!=='string'||!f.unit.trim())))
                throw Error('Invalid policy for ordered column '+columns[i]+'.');
            if((f.column==='MESC number'&&f.type!=='identifier')||
                (f.column==='Size 1 (DN)'&&(f.type!=='integer'||f.unit!=='DN')))
                throw Error('MESC must be an identifier; Size 1 (DN) must be an integer in DN.');
        });
    }
    function validatePolicy(spec) {
        const columns=CapsExplicit.profiles[spec?.profile];
        if(!Array.isArray(columns))throw Error('Choose a supported CAPS export layout.');
        checkPolicy(spec,columns,spec.profile);
        return spec;
    }
    const wellFormedText=s=>typeof s==='string'&&!illegalXml.test(s)&&s.length<=32767;
    function validScalar(value,type){
        if (type==='identifier') return wellFormedText(value)&&value.trim().length>0;
        if (type==='text') return wellFormedText(value);
        if (typeof value!=='number'||!Number.isFinite(value)||Object.is(value,-0))return false;
        if (type==='integer'&&!Number.isSafeInteger(value))return false;
        // Excel reliably preserves 15 significant digits. Do not silently round.
        return String(Math.abs(value)).split('e')[0].replace('.','').replace(/^0+|0+$/g,'').length<=15;
    }
    async function prepare(preview,raw){
        if(preview?.schema!=='caps-explicit-preview/v1')throw Error('Run current explicit mapping first.');
        if(typeof raw!=='string'||raw.length>1048576)throw Error('Export profile exceeds the allowed size.');
        const spec=JSON.parse(raw);
        if(spec?.schema==='caps-export/v1'&&spec.profile!==preview.profile)
            throw Error('Export profile layout does not match the current CAPS mapping. Choose the matching 30- or 28-column profile.');
        checkPolicy(spec,preview.columns,preview.profile);
        const provisional=preview.db?.basis==='benchmark-provisional';
        if(provisional!==(spec.basis==='benchmark-provisional'))
            throw Error('Use the matching provisional export profile with a benchmark catalog, or use ordinary inputs for an ordinary export.');
        const accepted=[], rejected=[];
        for (const r of preview.records){
            const problems=[];
            if(r.disposition==='duplicate-source-key')problems.push({reason:'Duplicate source key.'});
            const cells=spec.fields.map(f=>{
                const x=r.fields.find(e=>e.column===f.column);
                if(['explicit-db-null','explicit-source-null'].includes(x?.status)&&f.allowBlank)return null;
                if(x?.status!=='mapped'||(x.value===''&&!f.allowBlank)||!validScalar(x.value,f.type)||
                    (f.unit!==undefined&&(x.unit??x.evidence?.unit)!==f.unit)){
                    problems.push({column:f.column,reason:'Unresolved value, disallowed blank, type mismatch, or unverified unit.',evidence:x});
                    return null;
                }
                return x.value;
            });
            if(problems.length)rejected.push({mesc:r.mesc,dn:r.dn,source:r.source,fieldEvidence:r.fields,problems});
            else accepted.push({mesc:r.mesc,dn:r.dn,branchDn:r.branchDn,pipeDn:r.pipeDn,variant:r.variant,family:r.family,cells,fieldEvidence:r.fields,assemblyUses:r.assemblyUses??[]});
        }
        const uses=preview.assemblyUses??[];
        return {schema:'caps-export-evidence/v1',wordSha:preview.wordSha,htmlSha:preview.htmlSha,db:preview.db,classProfile:preview.classProfile??null,
            ...(preview.presetEvidence?{presetEvidence:preview.presetEvidence}:{}),
            policy:{name:spec.name,authority:spec.authority,version:spec.version,digest:await XYInventory.hash(raw),fields:spec.fields},
            columns:preview.columns,accepted,rejected,assemblyUses:uses,issues:preview.issues,explicitExclusions:preview.exclusions,
            unclassifiedTables:preview.unclassifiedTables,
            provisional,partial:!!(provisional||uses.some(x=>x.disposition!=='catalog-linked')||rejected.length||preview.issues.length||preview.unclassifiedTables.length)};
    }
    const sameLiteral=(raw,value,column,rule)=>{
        if(typeof raw!=='string')return false;
        if(column==='Rating'&&rule==='explicit Word piping-class ASME rating')
            return typeof value==='number'&&/^Class [1-9][0-9]*$/.test(raw.trim())&&Number(raw.trim().slice(6))===value;
        if(rule==='explicit corrosion allowance'&&typeof value==='number'){
            const match=/^([0-9]+(?:\.[0-9]+)?)\s*(mm|in)$/i.exec(raw.trim());
            if(match)return match[2].toLowerCase()===(column==='Ca (mm)'?'mm':'in')&&Number(match[1])===value;
        }
        return typeof value==='number'? /^\d+(?:\.\d+)?$/.test(raw)&&Number(raw)===value:raw===value;
    };
    const tableRowPath=source=>source?.path?.replace(/\/tc\[\d+\]$/,'');
    function wordTransferEvidence(run) {
        const serialized=Object.values(run.outputs||{}).some(x=>x.rows===run.accepted.length&&x.rows>0&&
            /^[0-9a-f]{64}$/.test(x.digest??''));
        const transferSources=rows=>rows.flatMap(row=>{
            const groups=(row.fieldEvidence||[]).flatMap(field=>{
                if(field.status!=='mapped'||field.value==null||field.value==='')return [];
                const sources=field.sources||[];
                // Range limits and titles can explain a value without being exported as that value.
                if(field.rule==='configured run series within explicit inclusive bounds')return [];
                const direct=field.column==='MESC number'
                    ? (sources.map(x=>x.raw).join('')===field.value?sources:[])
                    : sources.filter(x=>sameLiteral(x.raw,field.value,field.column,field.rule));
                return direct.length?[{column:field.column,value:field.value,sources:direct,
                    ...(field.rule?{rule:field.rule}:{})}]:[];
            });
            const sameRow=(x,y)=>x.part===y.part&&/\/tr\[\d+\]$/.test(tableRowPath(x)||'')&&tableRowPath(x)===tableRowPath(y);
            const runDn=groups.find(x=>x.column==='Size 1 (DN)'&&x.rule==='explicit run or DN header');
            const branch=groups.find(x=>x.column==='Size 2 (DN)'&&x.rule==='explicit branch DN');
            const mesc=groups.find(x=>x.column==='MESC number'&&x.rule==='literal MESC');
            if([runDn,branch,mesc].every(x=>x?.sources.length===1)){
                const [d,b,m]=[runDn,branch,mesc].map(x=>x.sources[0]);
                if(new Set([d.id,b.id,m.id]).size===3&&sameRow(d,b)&&sameRow(d,m))runDn.reducingAnchors={branch,mesc};
            }
            return groups;
        });
        const exportedGroups=serialized?transferSources(run.accepted):[];
        const rejectedGroups=transferSources(run.rejected);
        return {wordSha:run.wordSha,htmlSha:run.htmlSha,exportedGroups,rejectedGroups,
            exported:exportedGroups.flatMap(x=>x.sources),notExported:rejectedGroups.flatMap(x=>x.sources)};
    }
    function linkOriginalWord(transfer,report,link){
        if(link?.schema!=='caps-original-link/v1'||link.workingWordSha!==transfer.wordSha||
            link.workingHtmlSha!==transfer.htmlSha||link.originalWordSha!==report?.revision||
            link.originalHtmlSha!==report?.htmlSha256||link.workingWordSha===link.originalWordSha||
            !Array.isArray(link.links)||!link.links.length||link.links.length>60000)
            throw Error('The source link must match both the working conversion and the selected original Word document.');
        const facts=new Map(report.dispositions.map(x=>[x.id,x])), children=new Map();
        for(const fact of facts.values()){
            const items=children.get(fact.owner)||[];items.push(fact);children.set(fact.owner,items);
        }
        function occurrence(id){
            const f=facts.get(id);
            if(f?.kind!=='cell'||f.status!=='preserved'||!f.htmlId)return null;
            const ps=(children.get(id)||[]).filter(x=>x.kind==='paragraph');
            const tx=ps.map(p=>(children.get(p.id)||[]).filter(x=>x.kind==='text'));
            if(tx.flat().some(x=>x.status!=='preserved'))return null;
            return {id:f.id,part:f.part,path:f.path,raw:tx.map(p=>p.map(x=>x.text).join('')).join('\n')};
        }
        const key=(col,ids)=>JSON.stringify([col,ids]);
        const links=new Map(), validIds=ids=>Array.isArray(ids)&&ids.length>0&&ids.length<=8&&
            new Set(ids).size===ids.length&&ids.every(id=>typeof id==='string'&&id.length<=400);
        for(const row of link.links){
            if(typeof row?.column!=='string'||!validIds(row.workingIds)||!validIds(row.originalIds)||
                row.workingIds.some(id=>!id.startsWith(link.workingWordSha+':')))
                throw Error('The source link contains an invalid cell group.');
            const k=key(row.column,row.workingIds);
            if(links.has(k))throw Error('The source link contains conflicting or repeated working-cell groups.');
            const originals=row.originalIds.map(occurrence);
            if(originals.some(x=>!x))throw Error('The source link points to a missing or unpreserved original cell.');
            links.set(k,originals);
        }
        const linkBreakdown={direct:0,point:0,rangeEndpoint:0,rangeInterior:0,unlinked:0}, derivedGroups=[], unresolved=[];
        const originalsFor=field=>links.get(key(field.column,field.sources.map(x=>x.id)));
        function direct(field,originals){
            const value=field.value, compact=s=>s.replace(/\s+/g,'');
            return field.column==='MESC number'?typeof value==='string'&&/^\d{10}$/.test(value)&&
                originals.map(x=>compact(x.raw)).join('')===value:originals.length===1&&
                sameLiteral(originals[0].raw.trim(),typeof value==='string'?value.trim():value,field.column,field.rule);
        }
        const cleanCells=row=>{
            if(row?.kind!=='row'||row.status!=='preserved'||row.gridBefore!=null||row.gridAfter!=null)return [];
            const cells=(children.get(row.id)||[]).filter(x=>x.kind==='cell');
            if(cells.some(x=>x.status!=='preserved'||x.verticalMerge!=null||(x.span??1)!==1))return [];
            return cells.map(x=>occurrence(x.id));
        };
        const reducingLayouts=new Map();
        function reducingLayout(table){
            if(table?.kind!=='table'||table.status!=='preserved')return null;
            if(reducingLayouts.has(table.id))return reducingLayouts.get(table.id);
            const rows=(children.get(table.id)||[]).filter(x=>x.kind==='row');
            const first=cleanCells(rows[0]), units=cleanCells(rows[1]);
            const labels=first.map(x=>x?.raw.trim());
            const bounded=label=>labels.filter(x=>x===label).length===1?labels.indexOf(label):-1;
            const branch=bounded('Branch'), min=bounded('Run min.'), max=bounded('Run max.');
            const layout=first.length===units.length&&[branch,min,max].every(i=>i>=0&&units[i]?.raw.trim()==='(DN)')
                ? {branch,min,max,width:first.length,rows:rows.slice(0,2).map(r=>r.id)}:null;
            reducingLayouts.set(table.id,layout);
            return layout;
        }
        function traceReducing(field){
            const anchors=field.reducingAnchors;
            if(field.column!=='Size 1 (DN)'||field.rule!=='explicit run or DN header'||!anchors||
                !Number.isSafeInteger(field.value)||field.value<=0)return null;
            const {mesc,branch}=anchors, originalMesc=originalsFor(mesc), originalBranch=originalsFor(branch);
            if(originalMesc?.length!==1||originalBranch?.length!==1||
                !direct(mesc,originalMesc)||!direct(branch,originalBranch)||originalMesc[0].id===originalBranch[0].id)return null;
            const row=facts.get(facts.get(originalMesc[0].id)?.owner);
            if(!row||facts.get(originalBranch[0].id)?.owner!==row.id)return null;
            const table=facts.get(row.owner), layout=reducingLayout(table), cells=cleanCells(row);
            if(!layout||layout.rows.includes(row.id)||cells.length!==layout.width||
                cells[layout.branch]?.id!==originalBranch[0].id)return null;
            const low=cells[layout.min], high=cells[layout.max];
            if(!low||!high||[low.id,high.id].includes(originalMesc[0].id))return null;
            const parse=x=>/^[0-9]+$/.test(x.raw.trim())?Number(x.raw.trim()):NaN;
            const min=parse(low),max=parse(high);
            if(![min,max].every(n=>Number.isSafeInteger(n)&&n>0)||min>max)return null;
            const category=field.value<min||field.value>max?'outsideRange':min===max?'point':
                field.value===min||field.value===max?'rangeEndpoint':'rangeInterior';
            return {category,bounds:[low,high],anchor:{mesc:originalMesc[0],branch:originalBranch[0]}};
        }
        const resolve=(groups,exported)=>groups.flatMap(field=>{
            const originals=originalsFor(field);
            if(originals){
                if(!direct(field,originals))throw Error('An original cell does not match the transferred value for '+field.column+'.');
                if(exported)linkBreakdown.direct++;
                return originals;
            }
            const trace=traceReducing(field);
            if(trace?.category==='point'){
                if(exported)linkBreakdown.point++;
                return trace.bounds;
            }
            if(!exported)return [];
            if(trace&&trace.category!=='outsideRange'){
                linkBreakdown[trace.category]++;
                derivedGroups.push({...field,...trace});
            }else{
                linkBreakdown.unlinked++;
                unresolved.push({column:field.column,value:field.value,sources:field.sources,
                    reason:trace?'outside-original-run-range':'no-exact-original-link',...(trace?{...trace}:{})});
            }
            return [];
        });
        const exported=resolve(transfer.exportedGroups,true),notExported=resolve(transfer.rejectedGroups,false);
        return {wordSha:report.revision,htmlSha:report.htmlSha256,exported,notExported,
            linked:linkBreakdown.direct+linkBreakdown.point,unlinked:linkBreakdown.unlinked,linkBreakdown,derivedGroups,unresolved};
    }
    function matrix(run){
        if(!run.accepted.length)throw Error('No rows satisfy the selected export policy; use the exception report.');
        return [run.columns,...run.accepted.map(x=>x.cells)];
    }
    function csv(run){
        const rows=matrix(run);
        // Do not alter data with apostrophe prefixes or emit spreadsheet formulas.
        if(rows.some(r=>r.some(x=>typeof x==='string'&&/^\s*[=+\-@]/u.test(x))))
            throw Error('CSV includes text that spreadsheet apps may interpret as formulas. XLSX retains it as literal text.');
        const field=v=>v===null?'':typeof v==='number'?String(v):'"'+v.replace(/"/g,'""')+'"';
        return '\uFEFF'+rows.map(r=>r.map(field).join(',')).join('\r\n')+'\r\n';
    }
    const colRef=i=>{
        let out='';
        for(let col=i+1;col;col=Math.floor((col-1)/26))out=String.fromCharCode(65+(col-1)%26)+out;
        return out;
    };
    async function xlsx(run){
        const rows=matrix(run);
        if(rows.length>1048576)throw Error('The selected result exceeds one Excel sheet.');
        const zip=new JSZip(), main='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
        const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
        const pkg='http://schemas.openxmlformats.org/package/2006/relationships';
        zip.file('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+
            '<Default Extension="xml" ContentType="application/xml"/>'+
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
        zip.file('_rels/.rels','<Relationships xmlns="'+pkg+'"><Relationship Id="rId1" Type="'+rel+'/officeDocument" Target="xl/workbook.xml"/></Relationships>');
        zip.file('xl/workbook.xml','<workbook xmlns="'+main+'" xmlns:r="'+rel+'"><sheets><sheet name="CAPS" sheetId="1" r:id="rId1"/></sheets></workbook>');
        zip.file('xl/_rels/workbook.xml.rels','<Relationships xmlns="'+pkg+'"><Relationship Id="rId1" Type="'+rel+'/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
        zip.file('xl/worksheets/sheet1.xml','<worksheet xmlns="'+main+'"><sheetData>'+
            rows.map((row,ri)=>'<row r="'+(ri+1)+'">'+row.map((v,ci)=>{
                const at=' r="'+colRef(ci)+(ri+1)+'"';
                return v===null?'<c'+at+'/>':typeof v==='number'?'<c'+at+' t="n"><v>'+v+'</v></c>':
                    '<c'+at+' t="inlineStr"><is><t xml:space="preserve">'+xml(v.replace(/_x[0-9a-fA-F]{4}_/g,x=>'_x005F_'+x.slice(1)))+'</t></is></c>';
            }).join('')+'</row>').join('')+'</sheetData></worksheet>');
        return zip.generateAsync({type:'uint8array',compression:'DEFLATE'});
    }
    return {validatePolicy,prepare,csv,xlsx,wordTransferEvidence,linkOriginalWord};
})();
