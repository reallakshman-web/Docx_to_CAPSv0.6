/* User-entered class values, separate from contextual catalog codes. */
const CapsClassProfile = (() => {
    'use strict';
    const text=v=>typeof v==='string'&&v.trim()===v&&v.length>0&&v.length<=200;
    const amount=v=>typeof v==='string'&&/^(?:0|[1-9]\d{0,5})(?:\.\d{1,6})?$/.test(v);
    function check(raw){
        if(raw?.schema!=='caps-class/v1'||!['caps-28','caps-30'].includes(raw.layout)||
            !text(raw.classId)||!text(raw.revision)||!text(raw.authority)||!text(raw.version))
            throw Error('Enter class, revision, authority and version.');
        if(Object.hasOwn(raw,'exceptions')||Object.hasOwn(raw,'ratingScope'))
            throw Error('Corrosion allowance and rating must be single class-wide values.');
        if(raw.caMm!==null&&!amount(raw.caMm))throw Error('Corrosion allowance must be a nonnegative decimal in mm.');
        if(raw.rating!==null&&!text(raw.rating))throw Error('Enter a rating label or whole number.');
        if(raw.caInPlaces!==null&&(!Number.isInteger(raw.caInPlaces)||raw.caInPlaces<0||raw.caInPlaces>6))
            throw Error('Inch output precision must be a whole number from 0 to 6.');
        return {schema:raw.schema,layout:raw.layout,classId:raw.classId,revision:raw.revision,
            authority:raw.authority,version:raw.version,caMm:raw.caMm,rating:raw.rating,caInPlaces:raw.caInPlaces};
    }
    function metric(raw,unit){
        if(!amount(raw)||!['mm','in'].includes(unit))return null;
        const [whole,fraction='']=raw.split('.');
        const scale=1000000n, digits=BigInt(whole+fraction.padEnd(6,'0'));
        const numerator=unit==='in'?digits*254n:digits*10n;
        if(numerator%10n!==0n)return null;
        const mm=numerator/10n;
        if(mm>=1000000n*scale)return null;
        return String(mm/scale)+(mm%scale?'.'+String(mm%scale).padStart(6,'0').replace(/0+$/,''):'');
    }
    function inches(mm,places){
        const [whole,fraction='']=mm.split('.');
        const numerator=BigInt(whole+fraction)*5n, base=10n**BigInt(fraction.length);
        if(places===null)return numerator%127n===0n?Number(numerator/127n)/Number(base):null;
        const scale=10n**BigInt(places), den=base*127n;
        return Number((2n*numerator*scale+den)/(2n*den))/Number(scale);
    }
    function resolve(profile,row,column){
        if(!profile||!['Class number','Rev.','Ca (mm)','Ca (in)','Rating'].includes(column))return null;
        const info={authority:profile.authority,version:profile.version,classId:profile.classId,revision:profile.revision,scope:'piping class'};
        const mapped=(value,rule,evidence={},unit)=>({column,status:'mapped',value,type:typeof value,rule,evidence:{...info,...evidence},...(unit?{unit}:{})});
        const issue=(status,evidence={})=>({column,status,value:null,evidence:{...info,...evidence}});
        if(column==='Class number')return mapped(profile.classId,'explicit class profile');
        if(column==='Rev.')return mapped(profile.revision,'explicit class profile');
        if(column==='Rating'){
            if(profile.rating===null)return issue('profile-value-unresolved');
            const raw=profile.rating, numeric=/^[1-9]\d*$/.test(raw)&&Number.isSafeInteger(Number(raw));
            return mapped(numeric?Number(raw):raw,'user-entered class rating (not design pressure)',{raw});
        }
        if(profile.caMm===null)return issue('profile-value-unresolved');
        if(column==='Ca (mm)')return mapped(Number(profile.caMm),'user-entered class corrosion allowance',{raw:profile.caMm},'mm');
        const value=inches(profile.caMm,profile.caInPlaces);
        if(value===null)return issue('profile-precision-required',{inputMm:profile.caMm});
        return mapped(value,profile.caInPlaces===null?'exact mm to inch conversion':'mm to inch conversion with decimal half-up rounding',
            {inputMm:profile.caMm,decimalPlaces:profile.caInPlaces},'in');
    }
    return {check,resolve,metric,inches};
})();
