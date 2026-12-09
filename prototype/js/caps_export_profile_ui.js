/* Authoring for the same ordered policy used by file-based CAPS exports. */
const CapsExportProfileUI = (() => {
    'use strict';
    const values={text:'Text',identifier:'Identifier',integer:'Whole number',decimal:'Number'};
    const integers=new Set(['Size 1 (DN)','Size 2 (DN)','Pipe dia (DN)','Number of bolts','Rating']);
    const decimals=new Set(['Ca (mm)','Ca (in)','Bolt length (mm)']);
    const required=new Set(['MESC number','Class number','Rev.','Ca (mm)','Ca (in)','Rating']);
    function attach(panel,invalidate) {
        const $=id=>panel.querySelector('#'+id);
        const draft=$('caps-policy-draft'), tbody=$('caps-policy-fields'), message=$('caps-policy-status');
        const selected=[...panel.querySelectorAll('[data-caps-export-layout]')];
        const name=$('caps-policy-name'),authority=$('caps-policy-authority'),version=$('caps-policy-version');
        const purpose=$('caps-policy-purpose'), confirm=$('caps-policy-confirm'), upload=$('caps-typed-policy');
        let layout=null, fields=[];
        function setActive(value){
            layout=value;
            draft.hidden=!value;
            for(const b of selected)b.setAttribute('aria-pressed',String(b.dataset.capsExportLayout===value));
        }
        function controls(column){
            const row=tbody.insertRow(), head=document.createElement('th');
            head.scope='row';head.textContent=column;row.append(head);
            const type=document.createElement('select'), unit=document.createElement('input'), blank=document.createElement('input');
            type.setAttribute('aria-label','Value type for '+column);
            for(const [key,label] of Object.entries(values))type.add(new Option(label,key));
            type.value=column==='MESC number'?'identifier':integers.has(column)?'integer':decimals.has(column)?'decimal':'text';
            unit.type='text';unit.maxLength=32;unit.setAttribute('aria-label','Verified unit for '+column);
            if(column==='Size 1 (DN)'){unit.value='DN';unit.readOnly=true;type.disabled=true;}
            if(column==='MESC number')type.disabled=true;
            blank.type='checkbox';blank.checked=!required.has(column);blank.setAttribute('aria-label','Allow blank for '+column);
            if(column==='MESC number')blank.disabled=true;
            for(const node of [type,unit,blank])row.insertCell().append(node);
            return {column,type,unit,blank};
        }
        for(const button of selected)button.onclick=()=>{
            const next=button.dataset.capsExportLayout;
            if(layout===next)return;
            setActive(next);upload.value='';tbody.replaceChildren();
            name.value=next==='caps-30'?'CAPS 30-column export':'CAPS 28-column export';
            purpose.value=CapsMappingUI.get()?.db?.basis==='benchmark-provisional'?'benchmark-provisional':'ordinary';
            confirm.checked=false;
            fields=CapsExplicit.profiles[next].map(controls);
            message.textContent='Preset selected. Enter the approver and revision, then review and confirm the rules.';
            invalidate();
        };
        draft.addEventListener('input',e=>{
            if(e.target!==confirm){
                confirm.checked=false;
                message.textContent='Profile changed. Review and confirm the current rules.';
            }else message.textContent=confirm.checked?'Rules confirmed. Check exportable rows to continue.':'Confirm the field rules before using this draft.';
            invalidate();
        });
        function serialize(){
            if(!layout)throw Error('Select an export profile preset first.');
            const spec={schema:'caps-export/v1',profile:layout,name:name.value.trim(),authority:authority.value.trim(),
                version:version.value.trim(),fields:fields.map(({column,type,unit,blank})=>({column,type:type.value,
                    allowBlank:blank.checked,...(unit.value.trim()?{unit:unit.value.trim()}:{} )})),
                ...(purpose.value==='benchmark-provisional'?{basis:purpose.value}:{})};
            CapsTypedExport.validatePolicy(spec);
            if(!confirm.checked)throw Error('Review and confirm the field rules before using this export preset.');
            return JSON.stringify(spec,null,2);
        }
        $('caps-policy-download').onclick=()=>{
            try{
                const data=serialize(), url=URL.createObjectURL(new Blob([data],{type:'application/json'}));
                const a=document.createElement('a');a.href=url;a.download=layout+'-export-profile.json';a.click();
                setTimeout(()=>URL.revokeObjectURL(url),30000);
                message.textContent='Profile JSON downloaded. It can be loaded for a later export.';
            }catch(e){message.textContent=e.message;}
        };
        setActive(null);
        return {active:()=>!!layout,serialize,useFile:()=>{
            setActive(null);confirm.checked=false;
            message.textContent=upload.files[0]?'Uploaded profile selected. Check exportable rows to validate it.':'';
        }};
    }
    return {attach};
})();
