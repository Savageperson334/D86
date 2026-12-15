"use strict";
const fs=require("node:fs");
const path=require("node:path");
let html=fs.readFileSync(path.join(__dirname,"index.html"),"utf8");
for(const file of ["engine.js","corrections.js","recovery.js","report-graph.js"]){
 const tag='<script src="'+file+'"></script>';
 if(!html.includes(tag))throw Error("Missing "+file);
 html=html.replace(tag,()=>"<script>\n"+fs.readFileSync(path.join(__dirname,file),"utf8")+"\n</script>");
}
fs.writeFileSync(path.join(__dirname,"D86.html"),html);
console.log("D86.html updated");
