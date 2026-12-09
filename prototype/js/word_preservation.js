/* Structural DOCX preservation. No inferred headers, values, or lookups. */
const WordPreservation = (() => {
    'use strict';
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
    const limit = 32 * 1024 * 1024;
    const tag = (node, name) => node?.namespaceURI === W && node.localName === name;
    const prop = (node, name) => Array.from(node?.children || []).find(e => tag(e, name));
    const wval = node => node?.getAttributeNS(W, 'val');
    const esc = s => String(s).replace(/[&<>"'\r]/g, c => ({
        '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;', '\r':'&#13;'
    })[c]);
    const zipPart = /^word\/(?:document|header[^/]*|footer[^/]*|footnotes|endnotes|comments)\.xml$/i;
    const auxiliary = /^word\/(?:media|embeddings|charts|diagrams)\//i;
    const transparent = new Set(['sdt','sdtContent','customXml','hyperlink','smartTag','r','fldSimple']);
    const ignored = new Set(['pPr','rPr','tblPr','tblGrid','trPr','tcPr','sectPr','sdtPr','sdtEndPr',
        'customXmlPr','bookmarkStart','bookmarkEnd','proofErr','permStart','permEnd','lastRenderedPageBreak',
        'commentRangeStart','commentRangeEnd','commentReference','footnoteRef','endnoteRef']);
    const xml = s => {
        const parsed = new DOMParser().parseFromString(s, 'application/xml');
        if (parsed.getElementsByTagName('parsererror').length) throw Error('Malformed Word XML.');
        return parsed;
    };
    const sha256 = XYInventory.hash;
    const locate = node => {
        const path = [];
        for (let e = node; e; e = e.parentElement) {
            let index = 1;
            for (let p = e.previousElementSibling; p; p = p.previousElementSibling)
                if (p.localName === e.localName && p.namespaceURI === e.namespaceURI) index++;
            path.unshift(e.localName + '[' + index + ']');
        }
        return '/' + path.join('/');
    };
    function collectPart(doc, part, revision) {
        const root = doc.documentElement;
        const body = prop(root,'body') || root;
        const records = [], diagnostics = [], byNode = new Map();
        let ordinal = 0;
        function record(node, kind, parent, value = '') {
            const occurrence = {
                id: revision + ':' + part + ':' + ++ordinal, part, path: locate(node),
                kind, owner: parent?.id ?? null, text: value, nodes: []
            };
            records.push(occurrence); byNode.set(occurrence.id, node);
            if (parent) parent.nodes.push(occurrence);
            return occurrence;
        }
        function unsupported(node, parent, reason) {
            const issue = record(node, 'exception', parent);
            issue.reason = reason;
            // Diagnostic only: retain the exact XML for independent interpretation.
            issue.xml = new XMLSerializer().serializeToString(node);
            diagnostics.push(issue);
        }
        function walk(node, parent) {
            const name = node.localName;
            if (node.namespaceURI !== W) {
                unsupported(node,parent,node.namespaceURI===M ? 'Equation representation is not converted.' :
                    'Non-Word structure is not converted.');
                return;
            }
            if (ignored.has(name)) return;
            if (name === 'tbl' || name === 'tr' || name === 'tc' || name === 'p') {
                const kind = {tbl:'table',tr:'row',tc:'cell',p:'paragraph'}[name];
                const here = record(node,kind,parent);
                if (kind === 'cell') {
                    const pr = prop(node,'tcPr');
                    const span = Number(wval(prop(pr,'gridSpan')) ?? '1');
                    if (Number.isSafeInteger(span) && span > 0 && span <= 1000) here.span=span;
                    else unsupported(prop(pr,'gridSpan'),here,'Invalid horizontal cell span.');
                    const vm = prop(pr,'vMerge');
                    if (vm) {
                        here.verticalMerge = wval(vm) ?? 'continue';
                        unsupported(vm,here,'Vertical merge recorded; visual rowspan interpretation is not applied.');
                    }
                    const hm = prop(pr,'hMerge');
                    if (hm) unsupported(hm,here,'Legacy horizontal merge is not interpreted.');
                }
                if (kind === 'row') {
                    for (const n of ['gridBefore','gridAfter']) {
                        const layout = prop(prop(node,'trPr'),n);
                        if (layout) {
                            here[n] = wval(layout);
                            unsupported(layout,here,'Grid offset is recorded but not rendered as implied cells.');
                        }
                    }
                }
                if (kind === 'paragraph') {
                    const num = prop(prop(node,'pPr'),'numPr');
                    if (num) unsupported(num,here,'List numbering labels are not generated.');
                }
                for (const child of node.children) walk(child,here);
                return;
            }
            if (['t','tab','br','cr','noBreakHyphen','softHyphen'].includes(name)) {
                const values = {tab:'\t',br:'\n',cr:'\n',noBreakHyphen:'\u2011',softHyphen:'\u00ad'};
                const raw = name === 't' ? node.textContent : values[name];
                const t = record(node,'text',parent,raw);
                t.token = name;
                t.breakType = node.getAttributeNS(W,'type') || null;
                if (name==='br' && t.breakType && t.breakType!=='textWrapping')
                    t.note = 'Break type retained as metadata; Word pagination is not reproduced.';
                return;
            }
            if (transparent.has(name) || ['footnote','endnote','comment'].includes(name)) {
                // Preserve story sub-ownership; the carrier cannot be promoted to a business row.
                const here = ['footnote','endnote','comment'].includes(name) ? record(node,'story',parent) : parent;
                if (name === 'hyperlink' || name === 'fldSimple') {
                    unsupported(node,parent,name==='hyperlink' ? 'Link relationship not activated in semantic HTML; label preserved.' :
                        'Live Word field is not evaluated; cached display text is preserved.');
                }
                for (const child of node.children) walk(child,here);
                return;
            }
            unsupported(node,parent,'Unsupported Word object: '+name+'.');
        }
        for (const child of body.children) walk(child,null);
        return {part,doc,records,byNode,diagnostics};
    }
    function render(parts) {
        const tags = {table:'table', row:'tr', cell:'td', paragraph:'p', text:'span',story:'div'};
        const renderItem = r => {
            if (r.kind==='exception') return '';
            const name=tags[r.kind];
            const attrs=' data-source-id="'+esc(r.id)+'" data-kind="'+r.kind+'"'+
                (r.span>1?' colspan="'+r.span+'"':'')+
                (r.verticalMerge?' data-vertical-merge="'+esc(r.verticalMerge)+'"':'')+
                (r.token?' data-word-token="'+r.token+'"':'')+
                (r.breakType?' data-break-type="'+esc(r.breakType)+'"':'')+
                (r.gridBefore?' data-grid-before="'+esc(r.gridBefore)+'"':'')+
                (r.gridAfter?' data-grid-after="'+esc(r.gridAfter)+'"':'');
            // A real table owns only rows; the browser supplies tbody. No artificial header/blank row.
            return '<'+name+attrs+'>'+(r.kind==='text'?esc(r.text):r.nodes.map(renderItem).join(''))+'</'+name+'>';
        };
        return '<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Word structure</title>'+
            '<style>body{font:16px system-ui;margin:1rem}table{border-collapse:collapse;max-width:100%}td{border:1px solid #888;padding:.25rem;vertical-align:top}p{white-space:pre-wrap;margin:.3rem 0}section{padding:1rem 0;overflow:auto}</style>'+
            '</head><body>'+parts.map(p=>'<section data-word-part="'+esc(p.part)+'"><h2>'+esc(p.part)+
            '</h2>'+p.records.filter(r=>!r.owner).map(renderItem).join('')+'</section>').join('')+'</body></html>';
    }
    function audit(parts, html, assets=[]) {
        const dom = new DOMParser().parseFromString(html,'text/html');
        const found = new Map(), order = new Map(), ids = new Set();
        for (const e of dom.querySelectorAll('[data-source-id]')) {
            const id=e.getAttribute('data-source-id');
            const group=found.get(id)||[];
            group.push(e);found.set(id,group);
            const section=e.closest('[data-word-part]')?.getAttribute('data-word-part');
            const owner=e.parentElement.closest('[data-source-id]')?.getAttribute('data-source-id')||null;
            const scope=JSON.stringify([section,owner]);
            const siblings=order.get(scope)||[];
            siblings.push(e);order.set(scope,siblings);
        }
        const expectedById=new Map(parts.flatMap(p=>p.records.map(r=>[r.id,r])));
        const expectedOwner=(e,r)=>!!r &&
            (e.parentElement.closest('[data-source-id]')?.getAttribute('data-source-id')||null)===r.owner &&
            e.closest('[data-word-part]')?.getAttribute('data-word-part')===r.part;
        const rankable=e=>{
            const id=e.getAttribute('data-source-id');
            return found.get(id).length===1 && expectedOwner(e,expectedById.get(id));
        };
        const positions=new Map();
        for (const siblings of order.values()) siblings.filter(rankable).forEach((e,i)=>positions.set(e,i));
        const dispositions=[];
        for (const p of parts) {
            const expected=new Map();
            for (const {nodes,...r} of p.records) {
                ids.add(r.id);
                if (r.kind==='exception') {
                    dispositions.push({...r,status:'not-converted'});
                    continue;
                }
                const want = expected.get(r.owner)||0;
                const copies=found.get(r.id)||[], e=copies[0];
                if (e && rankable(e)) expected.set(r.owner,want+1);
                let status='preserved', reason=null;
                if (!e) {status='not-converted';reason='Source occurrence missing from HTML.';}
                else if (copies.length!==1) {status='changed';reason='Duplicate output occurrence.';}
                else if ((e.parentElement.closest('[data-source-id]')?.getAttribute('data-source-id')||null)!==r.owner ||
                    e.closest('[data-word-part]')?.getAttribute('data-word-part')!==r.part ||
                    positions.get(e)!==want) {status='changed';reason='HTML ownership or sibling order differs.';}
                else if (e.localName!=={table:'table',row:'tr',cell:'td',paragraph:'p',text:'span',story:'div'}[r.kind] ||
                    e.getAttribute('data-kind')!==r.kind || (r.kind==='cell' && (
                    e.colSpan!==(r.span??1)||e.getAttribute('data-vertical-merge')!==(r.verticalMerge??null))) ||
                    (r.kind==='text' && (e.textContent!==r.text||e.getAttribute('data-word-token')!==r.token ||
                        e.getAttribute('data-break-type')!==r.breakType))) {
                    status='changed';reason='HTML type, text or span differs.';
                }
                dispositions.push({...r,status,reason,htmlId:e?r.id:null,
                    ...(r.kind==='text' ? {htmlText:e?.textContent??null} : {})});
            }
        }
        const extras=[...found.keys()].filter(id=>!ids.has(id));
        return {schema:'word-preservation/v1', dispositions, extras, assets,
            scope:'Semantic Word text and table structure. Visual Word styling and pagination are not reproduced.'};
    }
    function markerOwners(node, useTextRun=true) {
        const ancestor = name => {
            for (let e=node;e;e=e.parentElement) if (tag(e,name)) return e;
            return null;
        };
        // A text highlight cannot show up on an instruction, a tab, a break,
        // or an empty run. Mark its physical paragraph or cell instead.
        const sourceRun=ancestor('r');
        if (useTextRun && sourceRun && [...sourceRun.children].some(e=>tag(e,'t')&&e.textContent.trim()||
            tag(e,'noBreakHyphen'))) return [sourceRun];
        const cell=ancestor('tc');
        const paragraph=ancestor('p');
        if (paragraph) return [paragraph];
        if (cell) return [cell];
        // A changed row/table is not just its first paragraph: shade its own
        // cells, not cells in nested tables.
        const structure=ancestor('tr')||ancestor('tbl');
        if (structure) {
            const closest=(e,name)=>{
                for(let p=e.parentElement;p;p=p.parentElement)if(tag(p,name))return p;
                return null;
            };
            return [...structure.getElementsByTagNameNS(W,'tc')].filter(e=>
                closest(e,structure.localName)===structure &&
                (tag(structure,'tbl')||closest(e,'tbl')===closest(structure,'tbl')));
        }
        return [...node.getElementsByTagNameNS(W,'p')].slice(0,1);
    }
    function markOwner(doc, owner, value) {
        const child = name => doc.createElementNS(W,'w:'+name);
        const run=tag(owner,'r'), cell=tag(owner,'tc');
        const name=run?'rPr':cell?'tcPr':'pPr';
        let pr=prop(owner,name);
        if (!pr) {pr=child(name);owner.prepend(pr);}
        const marker=run?'highlight':'shd';
        let style=prop(pr,marker);
        if (!style) {
            style=child(marker);
            const later = run ? new Set(['u','effect','bdr','shd','fitText','vertAlign','rtl','cs','em','lang','eastAsianLayout','specVanish','oMath','rPrChange']) :
                cell ? new Set(['noWrap','tcMar','textDirection','tcFitText','vAlign','hideMark','cellIns','cellDel','cellMerge','tcPrChange']) :
                new Set(['tabs','suppressAutoHyphens','kinsoku','wordWrap','overflowPunct','topLinePunct','autoSpaceDE','autoSpaceDN','bidi','adjustRightInd','snapToGrid','spacing','ind','contextualSpacing','mirrorIndents','suppressOverlap','jc','textDirection','textAlignment','textboxTightWrap','outlineLvl','divId','cnfStyle','rPr','sectPr','pPrChange']);
            pr.insertBefore(style,[...pr.children].find(e=>later.has(e.localName))||null);
        }
        const color=value==='caps-exported'?'green':['changed','html-only'].includes(value)?'yellow':'magenta';
        if (run) style.setAttributeNS(W,'w:val',color);
        else {
            style.setAttributeNS(W,'w:val','clear');
            style.setAttributeNS(W,'w:color','auto');
            style.setAttributeNS(W,'w:fill',color==='yellow'?'FFF59D':'FFB6D9');
            for (const key of ['themeColor','themeTint','themeShade','themeFill','themeFillTint','themeFillShade'])
                style.removeAttributeNS(W,key);
        }
        return {path:locate(owner),kind:owner.localName,style:marker,color};
    }
    async function convert(bytes) {
        if (!crypto.subtle) throw Error('Open the app on HTTPS or localhost for source verification.');
        if (bytes.byteLength>limit) throw Error('DOCX exceeds the 32 MiB input limit.');
        const revision=await sha256(bytes), zip=await JSZip.loadAsync(bytes);
        if (!zip.file('word/document.xml')) throw Error('DOCX main document part is missing.');
        const fileNames=Object.keys(zip.files).filter(name=>!zip.files[name].dir);
        const paths=fileNames.filter(n=>zipPart.test(n)).sort();
        paths.splice(paths.indexOf('word/document.xml'),1);paths.unshift('word/document.xml');
        const parts=[];
        let total=0;
        for (const path of paths) {
            const content=await zip.file(path).async('uint8array');
            total+=content.byteLength;
            if (total>limit) throw Error('Expanded Word XML exceeds the 32 MiB processing limit.');
            parts.push(collectPart(xml(new TextDecoder('utf-8',{fatal:true}).decode(content)),path,revision));
        }
        const assets=fileNames.filter(n=>auxiliary.test(n)).map(part=>({part,status:'not-converted',
            reason:'Binary or drawing resource retained in the original DOCX, not in HTML.'}));
        const html=render(parts);
        const review=async (target=html)=>{
            const report=audit(parts,target,assets);
            report.revision=revision;report.htmlSha256=await sha256(new TextEncoder().encode(target));
            return report;
        };
        async function highlighted(target=html) {
            const report=await review(target), copy=await JSZip.loadAsync(bytes);
            let marked=0;
            const counts={yellow:0,magenta:0,unmarked:report.assets.length};
            const affected=new Map();
            for (const r of report.dispositions) {
                if (!['changed','not-converted'].includes(r.status)) continue;
                const list=affected.get(r.part)||[];
                list.push(r);affected.set(r.part,list);
            }
            for (const p of parts) {
                const list=affected.get(p.part)||[];
                if (!list.length) continue;
                const clone=xml(await copy.file(p.part).async('string'));
                const index=collectPart(clone,p.part,revision);
                const marks=new Map(), targets=new Map();
                for (const issue of list) {
                    const node=index.byNode.get(issue.id);
                    const owners=node?markerOwners(node):[];
                    targets.set(issue,owners);
                    for (const owner of owners)
                        if (!marks.has(owner)||issue.status==='changed') marks.set(owner,issue.status);
                }
                // One Word owner has one annotation color. Report the actual
                // rendered color to both issues when they share an owner.
                for (const [owner,kind] of marks) {
                    const marker=markOwner(clone,owner,kind);
                    counts[marker.color]++;
                    marks.set(owner,marker);
                }
                for (const [issue,owners] of targets) {
                    issue.wordMarkers=owners.map(owner=>marks.get(owner));
                    issue.wordMarker=issue.wordMarkers[0]||null;
                    issue.wordMarked=!!issue.wordMarker;
                    if (issue.wordMarked) marked++;
                    else counts.unmarked++;
                }
                if (marks.size) copy.file(p.part,new XMLSerializer().serializeToString(clone));
            }
            return {bytes:await copy.generateAsync({type:'uint8array',compression:'DEFLATE'}),report,marked,counts};
        }
        async function capsHighlighted(evidence,report) {
            if(evidence?.wordSha!==revision||report?.revision!==revision||
                evidence.htmlSha!==report.htmlSha256||report.htmlSha256!==await sha256(new TextEncoder().encode(html)))
                throw Error('The Word document, structured HTML and CAPS export are not from the same conversion.');
            const facts=new Map(report.dispositions.map(x=>[x.id,x]));
            const children=new Map();
            for(const x of facts.values()){
                const list=children.get(x.owner)||[];list.push(x);children.set(x.owner,list);
            }
            const tokens=source=>{
                const f=facts.get(source?.id);
                if(f?.kind!=='cell'||f.status!=='preserved'||f.part!==source.part||f.path!==source.path)return [];
                const paragraphs=(children.get(f.id)||[]).filter(x=>x.kind==='paragraph');
                const groups=paragraphs.map(p=>(children.get(p.id)||[]).filter(x=>x.kind==='text'));
                if(groups.map(t=>t.map(x=>x.text).join('')).join('\n')!==source.raw)return [];
                return groups.flat().filter(x=>x.status==='preserved').map(x=>x.id);
            };
            const green=new Set(evidence.exported.flatMap(tokens));
            for(const id of evidence.notExported.flatMap(tokens))green.delete(id);
            const copied=await JSZip.loadAsync(bytes);
            const counts={green:0,yellow:0,magenta:0,unmarked:report.assets?.length||0};
            for(const p of parts){
                const clone=xml(await copied.file(p.part).async('string'));
                const index=collectPart(clone,p.part,revision), runs=new Map();
                for(const r of index.records){
                    if((r.kind!=='text'||!r.text.trim())&&r.kind!=='exception')continue;
                    const node=index.byNode.get(r.id);
                    let run=node;
                    while(run&&!tag(run,'r'))run=run.parentElement;
                    if(!run)continue;
                    const list=runs.get(run)||[];list.push(r);runs.set(run,list);
                }
                let dirty=false;
                // CAPS color does not conceal Word features lost in the first
                // conversion. Mark that distinct condition on paragraph/cell
                // shading so it cannot overwrite green/yellow for a text run.
                const omitted=new Set();
                for(const r of index.records){
                    if(facts.get(r.id)?.status!=='not-converted')continue;
                    const owners=markerOwners(index.byNode.get(r.id),false);
                    if(!owners.length)counts.unmarked++;
                    for(const owner of owners)omitted.add(owner);
                }
                for(const owner of omitted){
                    markOwner(clone,owner,'not-converted');
                    counts.magenta++;dirty=true;
                }
                for(const [run,list] of runs){
                    const visible=list.filter(x=>x.kind==='text');
                    if(!visible.length||visible.some(x=>facts.get(x.id)?.status!=='preserved')||
                        !run.getElementsByTagNameNS(W,'t').length)continue;
                    // Word applies highlight to the entire run. Never paint a mixed run green.
                    const exported=list.every(x=>x.kind==='text'&&green.has(x.id));
                    if(markOwner(clone,run,exported?'caps-exported':'html-only')){
                        counts[exported?'green':'yellow']++;dirty=true;
                    }
                }
                if(dirty)copied.file(p.part,new XMLSerializer().serializeToString(clone));
            }
            return {bytes:await copied.generateAsync({type:'uint8array',compression:'DEFLATE'}),counts};
        }
        return {html,revision,review,highlighted,capsHighlighted};
    }
    return {convert};
})();
