const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const engine = vm.runInNewContext(
    fs.readFileSync(path.join(__dirname,'../prototype/js/caps_typed_export.js'),'utf8')+'\nCapsTypedExport');
const old = 'a'.repeat(64), original = 'b'.repeat(64);
const audit = [];
function record(kind, owner, p, text) {
    const o = {kind, owner:owner?.id ?? null,path:p,text,part:'word/document.xml',status:'preserved',
        id:original+':word/document.xml:'+(audit.length+1),htmlId:'preserved'};
    audit.push(o);
    return o;
}
const tbl=record('table',null,'/document[1]/body[1]/tbl[1]');
function row(n, values) {
    const r=record('row',tbl,tbl.path+'/tr['+n+']');
    return values.map((text,i)=>{
        const cell=record('cell',r,r.path+'/tc['+(i+1)+']');
        const p=record('paragraph',cell,cell.path+'/p[1]');
        const t=record('text',p,p.path+'/r[1]/t[1]',text);
        return {cell,t};
    });
}
const heading=row(1,['Branch','Run min.','-','Run max.','MESC']);
const units=row(2,['(DN)','(DN)','','(DN)','']);
const point=row(3,['15','40','-','40','0123456789']);
const interval=row(4,['15','50','-','80','1123456789']);
const unrelated=row(5,['15','50','-','80','2123456789']);
const ratingRow=row(6,['Class 150','','','','']);
const review={revision:original,htmlSha256:'original-html',dispositions:audit};
const manifest={schema:'caps-original-link/v1',workingWordSha:old,workingHtmlSha:'working-html',
    originalWordSha:original,originalHtmlSha:'original-html',links:[]};
let ordinal=0;
function working(n,c,raw) {
    return {id:old+':word/document.xml:'+(++ordinal),
        part:'word/document.xml',path:'/document[1]/body[1]/tbl[1]/tr['+n+']/tc['+c+']',raw};
}
function accept(column,value,rule,source) {
    return {column,value,rule,sources:source?[source]:[],status:'mapped'};
}
function addLink(field, originalCell) {
    manifest.links.push({column:field.column,workingIds:field.sources.map(s=>s.id),originalIds:[originalCell.id]});
}
function reducing(n,dn,target) {
    const isPoint=target===point;
    const mescValue=(isPoint?'0':'1')+'123456789';
    const m=accept('MESC number',mescValue,'literal MESC',working(n,1,mescValue));
    const b=accept('Size 2 (DN)',15,'explicit branch DN',working(n,3,'15'));
    const d=accept('Size 1 (DN)',dn,'explicit run or DN header',working(n,2,String(dn)));
    addLink(m,target[4].cell);
    addLink(b,target[0].cell);
    return {fieldEvidence:[m,b,d]};
}
const rows=[reducing(3,40,point),reducing(4,50,interval),reducing(5,65,interval),reducing(6,100,interval)];
const rating=accept('Rating',150,'explicit Word piping-class ASME rating',working(7,1,'Class 150'));
const fakeRating=accept('Rating',150,'user-entered class rating (not design pressure)',working(8,1,'Class 150'));
addLink(rating,ratingRow[0].cell);
rows.push({fieldEvidence:[rating,fakeRating,accept('Rev.','L','catalog only')]});
const run={wordSha:old,htmlSha:'working-html',accepted:rows,rejected:[],
    outputs:{csv:{rows:rows.length,digest:'c'.repeat(64)}}};
function result(m=manifest,r=review) {
    return engine.linkOriginalWord(engine.wordTransferEvidence(run),r,m);
}
const proof=result();
assert.deepEqual(JSON.parse(JSON.stringify(proof.linkBreakdown)),
    {direct:9,point:1,rangeEndpoint:1,rangeInterior:1,unlinked:1});
assert.equal(proof.linked,10);
assert.equal(proof.derivedGroups.length,2);
assert.equal(proof.unresolved[0].reason,'outside-original-run-range');
assert.ok(proof.exported.some(x=>x.id===point[1].cell.id)&&proof.exported.some(x=>x.id===point[3].cell.id));
assert.ok(!proof.exported.some(x=>[interval[1].cell.id,interval[3].cell.id].includes(x.id)));
assert.ok(proof.exported.some(x=>x.id===ratingRow[0].cell.id));
assert.ok(!engine.wordTransferEvidence(run).exportedGroups.some(x=>x.rule===fakeRating.rule||x.rule==='catalog only'));
const wrongRow=structuredClone(manifest);
wrongRow.links[1].originalIds=[unrelated[0].cell.id];
assert.equal(result(wrongRow).linkBreakdown.point,0,'repeated branch text in another row is not evidence');
const duplicateHeading=structuredClone(review);
duplicateHeading.dispositions.find(x=>x.id===heading[2].t.id).text='Run min.';
assert.equal(result(manifest,duplicateHeading).linkBreakdown.point,0,'ambiguous column roles refuse recovery');
const wrongUnit=structuredClone(review);
wrongUnit.dispositions.find(x=>x.id===units[1].t.id).text='mm';
assert.equal(result(manifest,wrongUnit).linkBreakdown.point,0,'precision does not substitute for the explicit DN unit');
const badGrade=structuredClone(review);
badGrade.dispositions.find(x=>x.id===ratingRow[0].t.id).text='Design 150';
assert.throws(()=>result(manifest,badGrade),/does not match the transferred value for Rating/);
assert.equal(engine.wordTransferEvidence({...run,outputs:{}}).exportedGroups.length,0);
console.log('CAPS exact original linkage falsifiers passed.');
