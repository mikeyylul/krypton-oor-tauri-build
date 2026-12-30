import assert from "node:assert/strict";
import fs from "node:fs";
import { stripTypeScriptTypes } from "node:module";

const review = "This is the shortage list for this project. Please review and provide any necessary comments on the HIGHLIGHTED ITEMS. Components that are not highlighted do not affect the dock date.";
const longest = "Based on the longest lead item, Krypton's Dock Date will be 01/15/2027.";
const production = "Based on the remaining production turn time, Krypton's Dock Date will be 01/15/2027.";
const items = [
  {pnNumber:"OPEN-PN",quantity:"2",dueDate:"2027-01-12",comments:"Pending supplier ETA",complete:false},
  {pnNumber:"RECEIVED-PN",quantity:"1",dueDate:"2027-01-10",comments:"Received",complete:true},
];
for (const path of ["../app/page.tsx","src/App.tsx"]) {
  const source=fs.readFileSync(path,"utf8");
  const start=source.indexOf("  async function copyCustomerTable() {");
  const end=source.indexOf("\n  function importPastedShortages(",start);
  assert(start>=0 && end>start,path);
  const code=stripTypeScriptTypes(source.slice(start,end));
  const run=new Function("job","jobs","allComplete","hasPendingComment","hasObsoleteComment","requiresCustomerAction","dateLabel","confirmationDateLabel","jobKryptonDockDate","isPartKit","jobBuildLevel","escapeEmailHtml","ClipboardItem","navigator","notify",code+"\nreturn copyCustomerTable();");
  async function copy({pcbArrived=false,complete=false,pcbDockDate="2027-01-08",dock="2027-01-15",buildLevel="PCBA",projectType="New",noShortageList=false,shortages=complete?items.map(i=>({...i,complete:true})):items,plainOnly=false}={}) {
    const job={pcbArrived,pcbDockDate,buildLevel,projectType,noShortageList,shortages};
    const allComplete=noShortageList || (shortages.length>0 && shortages.every(i=>i.complete));
    const date=v=>v.split("-").slice(1).join("/")+"/"+v.slice(0,4);
    const result={};
    class Item {constructor(parts){this.parts=parts;}}
    const navigator={clipboard:{writeText:async s=>{result.plain=s;},...(plainOnly?{}:{write:async data=>{result.html=await data[0].parts["text/html"].text();result.plain=await data[0].parts["text/plain"].text();}})}};
    await run(job,[],allComplete,i=>/\bpending\b/i.test(i.comments),()=>false,()=>false,date,date,()=>dock,j=>j.projectType==="Part Kit",j=>j.buildLevel,v=>v.replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;").replaceAll("'","&#39;"),Item,navigator,m=>{result.notification=m;});
    assert.match(result.notification,/copied/);
    return result;
  }
  const cases=[
    [{},review+" PCBs are expected to arrive on 01/08/2027. "+longest,true],
    [{complete:true},"Shortage list is completed! PCBs are to arrive on 01/08/2027. "+longest,false],
    [{pcbArrived:true},"PCBs have been received! "+review+" "+longest,true],
    [{pcbArrived:true,complete:true},"Shortage list is completed and PCBs have been received! All materials are available for assembly. "+production,false],
    [{pcbArrived:true,noShortageList:true},"Shortage list is completed and PCBs have been received! All materials are available for assembly. "+production,false],
    [{pcbDockDate:"",dock:""},review+" PCB arrival date is not yet set. Krypton's Dock Date is not yet set.",true],
    [{projectType:"Part Kit",complete:true},"Shortage list is completed! Krypton's Dock Date is 01/15/2027.",false],
    [{buildLevel:"CCA"},review+" "+longest,true],
    [{buildLevel:"LRU",complete:true},"Shortage list is completed! "+production,false],
    [{shortages:[]},review+" PCBs are expected to arrive on 01/08/2027. "+longest,false],
  ];
  for(const [input,expected,table] of cases){
    const r=await copy(input);
    assert.equal(r.plain.split("\n\n")[0],expected);
    assert.equal((r.html.match(/<p\b/g)||[]).length,1);
    assert.equal(r.html.includes("<table"),table);
    assert.equal(r.plain.includes("\n\nPN#"),table);
    if(table){assert.match(r.html,/#fff2a8/);assert.match(r.html,/OPEN-PN/);assert(!r.html.includes("RECEIVED-PN"));assert(!r.plain.includes("RECEIVED-PN"));assert.match(r.html,/<strong>HIGHLIGHTED ITEMS<\/strong>/);}
    else assert.equal(r.plain,expected);
    assert(!r.plain.includes("The remaining shortage items are expected to arrive by"));
    const fallback=await copy({...input,plainOnly:true});
    assert.equal(fallback.plain,r.plain);
  }
  console.log("PASS "+path+": four approved formats, single paragraph, missing dates, no PCB text for mechanical/Part Kit, pending highlighting, exclusion of received items, text fallback.");
}
