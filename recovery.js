"use strict";
// Registry equations; L and RT are volume fractions. LC is the corrected loss fraction.
function optionalNumber(v,name){
 if(v===null||v===undefined||String(v).trim()==="")return null;
 const n=Number(v);if(!Number.isFinite(n))throw Error(name+" must be numeric");return n;
}
function correctedLoss(loss,pressure){
 const L=optionalNumber(loss,"Observed loss");if(L===null||L===0)return {fraction:null,percent:null};
 const P=optionalNumber(pressure,"Barometric pressure");
 if(P===null) return {fraction:null,percent:null};
 const denominator=1+(101.3-P)/8.00;
 if(P<=0||denominator<=0)throw Error("Pressure outside supported loss correction range");
 const percent=0.5+(L*100-0.5)/denominator;
 return {fraction:percent/100,percent};
}
function correctedRecovery(rt,loss,lc){
 const RT=optionalNumber(rt,"Observed recovery"),L=optionalNumber(loss,"Observed loss");
 if(RT===null||L===null)return null;
 if(L===0)return RT;
 const LC=optionalNumber(lc,"Corrected loss");return LC===null?null:RT+(L-LC);
}
function recoveryResults({recoveredMl,residueMl,lossMl,pressure,cracked=false}){
 const toFraction=(v,label)=>{const n=optionalNumber(v,label);if(n===null)return null;if(n<0||n>100)throw Error(label+" must be between 0 and 100 mL");return n/100;};
 const RT=toFraction(recoveredMl,"Observed recovery"),L=toFraction(lossMl,"Observed loss"),residue=toFraction(residueMl,"Observed residue");
 const lc=correctedLoss(L,pressure),recovery=correctedRecovery(RT,L,lc.fraction);
 const warnings=[];
 if(RT!==null&&L!==null&&residue!==null&&Math.abs(RT+L+residue-1)>1e-8)warnings.push(cracked?"Cracked run: entered recovery, residue and loss do not total 100 mL. Unaccounted volume is not automatically treated as loss.":"Observed recovery, residue and loss do not total 100 mL.");
 if(L!==null&&L!==0&&lc.fraction===null)warnings.push("Enter pressure for corrected loss and recovery.");
 if(recovery!==null&&(recovery<0||recovery>1)||lc.fraction!==null&&(lc.fraction<0||lc.fraction>1))warnings.push("Corrected result outside physical volume fraction range; verify inputs.");
 return {observedRecoveryFraction:RT,observedLossFraction:L,correctedRecoveryFraction:recovery,correctedRecoveryPercent:recovery===null?null:recovery*100,correctedLossFraction:lc.fraction,correctedLossPercent:lc.percent,residueReadingFraction:residue,residueReadingPercent:residue===null?null:residue*100,residueCalculatedFraction:residue===0?null:residue,residueCalculatedPercent:residue===null||residue===0?null:residue*100,warnings};
}
// Technician workflow: loss is derived only on a completed non-cracked run.
function runRecovery({recoveredMl,residueMl,pressure,cracked=false,hasFbp=false}){
 const RT=optionalNumber(recoveredMl,"Observed recovery");
 if(RT!==null&&(RT<0||RT>100))throw Error("Observed recovery must be between 0 and 100 mL");
 if(cracked){
  const r=recoveryResults({recoveredMl:RT,residueMl:null,lossMl:0,pressure,cracked:true});
  return {...r,observedLossFraction:null,lossInputForLims:0,residueInputForLims:0,completion:"cracked",warnings:hasFbp?["Both cracking and FBP entered; cracking takes precedence."]:[]};
 }
 if(!hasFbp){
  return {...recoveryResults({recoveredMl:RT,residueMl:null,lossMl:null,pressure}),completion:"incomplete",lossInputForLims:null,residueInputForLims:null};
 }
 const residue=optionalNumber(residueMl,"Observed residue");
 if(residue!==null&&(residue<0||residue>100))throw Error("Observed residue must be between 0 and 100 mL");
 let loss=RT===null||residue===null?null:100-RT-residue;
 if(loss!==null&&Math.abs(loss)<1e-10)loss=0;
 if(loss!==null&&loss<0)throw Error("Recovery and residue exceed 100 mL");
 return {...recoveryResults({recoveredMl:RT,residueMl:residue,lossMl:loss,pressure}),completion:"completed",lossInputForLims:loss===null?null:loss/100,residueInputForLims:residue===null?null:residue/100};
}
const D86Recovery={correctedLoss,correctedRecovery,recoveryResults,runRecovery};
if(typeof module!=="undefined")module.exports=D86Recovery;
if(typeof window!=="undefined")window.D86Recovery=D86Recovery;
