"use strict";
// Pressure and optional quadratic stem correction. All temperatures are °C, pressure is kPa.
// Reference D86 3C profile, verified against the supplied LIMS IBP result.
const referenceProfile=Object.freeze({stemCorrectionGroup:76,slope:0.0001955,timm:76,tamb:33});
function requiredNumber(value,name){
  if(value===null||value===undefined||String(value).trim()==="")throw new Error(name+" is required");
  const n=Number(value);
  if(!Number.isFinite(n))throw new Error(name+" must be finite");
  return n;
}
function correctTemperature(reading,options={}){
  if(reading===null||reading===undefined||String(reading).trim()===""||Number(reading)===0)
    return {raw:null,pressureCorrected:null,stemAdjustment:null,corrected:null,appliesStemCorrection:false};
  const raw=requiredNumber(reading,"Reading");
  const p=requiredNumber(options.pressure,"Calculated barometric pressure");
  if(p<=0)throw new Error("Barometric pressure must be positive (kPa)");
  const therm=requiredNumber(options.thermometer,"Calculated thermometer ID");
  const group=requiredNumber(options.stemCorrectionGroup,"Stem correction group");
  if(therm<0||group<0||!Number.isInteger(group))throw new Error("Invalid thermometer group");
  const pressureCorrected=raw+0.0009*(101.3-p)*(273+raw);
  const appliesStemCorrection=Math.round(therm)===group;
  let stemAdjustment=0;
  if(appliesStemCorrection){
    const slope=requiredNumber(options.slope,"Slope");
    const timm=requiredNumber(options.timm,"Timm");
    const tamb=requiredNumber(options.tamb,"Tamb");
    stemAdjustment=slope*(pressureCorrected-timm)*(pressureCorrected-tamb);
  }
  const corrected=pressureCorrected-stemAdjustment;
  if(!Number.isFinite(corrected))throw new Error("Correction result is not finite");
  return {raw,pressureCorrected,stemAdjustment,corrected,appliesStemCorrection};
}
const D86Correction={correctTemperature,referenceProfile};
if(typeof module!=="undefined")module.exports=D86Correction;
if(typeof window!=="undefined")window.D86Correction=D86Correction;
