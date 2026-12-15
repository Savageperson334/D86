"use strict";
// Portable, monochrome report rendering; no calculation logic or external dependencies.
function compactSvg(points,result){
  const data=points.map(p=>({v:p.volume,t:p.corrected===null||p.corrected===undefined||String(p.corrected).trim()===""||Number(p.corrected)===0?null:Number(p.corrected)}));
  if(data.some(p=>!Number.isFinite(p.v)||p.v<0||p.v>100||(p.t!==null&&!Number.isFinite(p.t))))throw new Error("Invalid graph data");
  const valid=data.filter(p=>p.t!==null);
  if(!valid.length)throw new Error("Enter corrected temperatures before exporting a graph.");
  const lo=Math.min(0,...valid.map(p=>p.t)),hi=Math.max(400,...valid.map(p=>p.t));
  const tick=Math.max(50,Math.ceil((hi-lo)/4/50)*50),bottom=Math.floor(lo/tick)*tick,top=Math.ceil(hi/tick)*tick;
  if(!Number.isFinite(top-bottom)||top<=bottom)throw new Error("Temperature range is too large to plot.");
  const x=v=>(38+v*2.92).toFixed(2),y=t=>(177-(t-bottom)/(top-bottom)*149).toFixed(2);
  const s=['<svg xmlns="http://www.w3.org/2000/svg" width="360" height="220" viewBox="0 0 360 220" role="img" aria-label="Corrected distillation curve">','<rect width="360" height="220" fill="#ffffff"/>','<g font-family="Arial, Helvetica, sans-serif" font-size="10" fill="#202020">','<text x="180" y="15" text-anchor="middle" font-size="12" font-weight="bold">Corrected distillation curve</text>','<text x="7" y="24">°C</text>'];
  for(let i=0;i<=100;i+=20){s.push(`<path d="M${x(i)} 177v3" stroke="#555" fill="none"/><text x="${x(i)}" y="191" text-anchor="middle">${i}</text>`);}
  const count=Math.round((top-bottom)/tick);
  for(let i=0;i<=count;i++){const t=bottom+i*tick;s.push(`<path d="M38 ${y(t)}H330" stroke="#d9d9d9" stroke-width=".7" fill="none"/><text x="32" y="${(+y(t)+3.5).toFixed(2)}" text-anchor="end">${t}</text>`);}
  s.push('<path d="M38 28V177H330" stroke="#444" fill="none"/>');
  let path="",connected=false;
  for(const p of data){if(p.t===null){connected=false;continue;}path+=(connected?"L":"M")+x(p.v)+" "+y(p.t)+" ";connected=true;}
  const bad=result.warnings.length>0;
  [200,275,350].forEach((target,i)=>{const b=result.boundaries[i];s.push(`<path d="M38 ${y(target)}H330" stroke="#999" stroke-dasharray="3 3" stroke-width=".7" fill="none"/><text x="334" y="${(+y(target)+3).toFixed(2)}" font-size="9">${target}</text>`);if(!bad&&b.value!==null&&b.status!=="below_or_at_ibp"){s.push(`<path d="M${x(b.value*100)} ${y(target)}V177" stroke="#888" stroke-dasharray="2 3" fill="none"/>`);}});
  s.push(`<path d="${path}" stroke="#222" stroke-width="1.7" stroke-linejoin="round" fill="none"/>`);
  for(const p of valid)s.push(`<circle cx="${x(p.v)}" cy="${y(p.t)}" r="1.8" fill="#222"/>`);
  [200,275,350].forEach((t,i)=>{const b=result.boundaries[i];if(!bad&&b.value!==null&&b.status!=="below_or_at_ibp")s.push(`<circle cx="${x(b.value*100)}" cy="${y(t)}" r="3" stroke="#222" fill="#fff" stroke-width="1.2"/>`);});
  s.push('<text x="184" y="205" text-anchor="middle" font-size="10">Recovered volume (mL)</text>');
  s.push(`<text x="180" y="216" text-anchor="middle" font-size="8" fill="#555">${bad?"Invalid curve — cut markers withheld": "Measured corrected temperatures only"}</text></g></svg>`);
  return s.join("\n");
}
if(typeof module!=="undefined")module.exports={compactSvg};
if(typeof window!=="undefined")window.D86Report={compactSvg};
