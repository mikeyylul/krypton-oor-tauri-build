import assert from "node:assert/strict";
import fs from "node:fs";
import { spawn } from "node:child_process";
import { chromium } from "@playwright/test";
import XLSX from "xlsx";

const source = fs.readFileSync("../app/page.tsx", "utf8");
const template = Function("return " + source.match(/const starterJobs: Job\[\] = (\[[\s\S]*?\n\]);/)[1])()[0];
const today = new Date().toISOString().slice(0,10);
const mk = (id, status, customer="V84 Demo") => ({
  ...structuredClone(template), id, familyId:id, buildLevel:"PCBA", jobNumber:id, division:"Commercial",
  customer, pnName:"Test job "+id, pn:"PN"+id, rev:"Rev A", ksid:"KS"+id, quantity:"12", poNumber:"PO"+id,
  projectType:"New", status, createdDate:today, dueDate:"2027-01-15", customerDueDate:"2027-01-15",
  pcbDockDate:"2027-01-08", pcbArrived:true, assemblyTurnDays:5, specialProcesses:[], specialProcessOrder:[],
  workflowCompleted:["project-creation"], notes:[{id:"note"+id,date:today,createdAt:today+"T13:00:00Z",text:"Latest status "+id}],
  shortages:[], noShortageList:false, allPartsReceivedDate:"", acceptedPartials:false, partialDeliveries:[],
});
const part=(id,complete=false,comments="")=>({id, kspNumber:"KSP"+id,pnNumber:"PART"+id,quantity:"1",dueDate:"2027-01-12",comments,customerSupplied:false,complete});
const jobs=[mk("84001","Kitting"),mk("84002","Waiting on Parts"),mk("84003","Complete"),mk("84004","SMT","Other Customer")];
jobs[0].shortages=[part("pending",false,"Pending supplier ETA"),part("received",true,"Previously received"),part("normal")];
jobs[0].specialProcesses=["FAI Report","Other"];jobs[0].otherSpecialProcess="Custom process"; jobs[0].faiReportTurnDays=0; jobs[0].otherSpecialProcessTurnDays=0;
const server=spawn(process.platform==="win32"?"npm.cmd":"npm",["exec","--","vite","preview","--host","127.0.0.1","--port","1424"],{shell:true,stdio:"ignore"});
let browser;
try {
  for(let tries=0;tries<60;tries++){try{if((await fetch("http://127.0.0.1:1424")).ok)break;}catch{} await new Promise(r=>setTimeout(r,500));}
  browser=await chromium.launch({headless:true, ...(process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH?{executablePath:process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH,args:["--no-sandbox","--disable-dev-shm-usage"]}:{})});
  const ctx=await browser.newContext({acceptDownloads:true,timezoneId:"America/Chicago"});
  await ctx.addInitScript(jobs=>{
    if(!localStorage.getItem("v84seed")){localStorage.setItem("projectflow-manufacturing-v3",JSON.stringify(jobs));localStorage.setItem("v84seed","1")}
    window.__KRYPTON_TEST__=true;
    Object.defineProperty(navigator,"clipboard",{configurable:true,value:{write:async items=>{window.__html=await(await items[0].getType("text/html")).text();window.__plain=await(await items[0].getType("text/plain")).text();},writeText:async text=>{window.__plain=text}}});
  },jobs);
  const page=await ctx.newPage();const errors=[];page.on("pageerror",e=>errors.push(e.message));
  await page.goto("http://127.0.0.1:1424/?job=84001");
  const comments=page.getByLabel("Shortage comments",{exact:true}).first();
  await comments.waitFor();
  assert.equal(await page.locator(".shortage-row.pending-row").count(),1);
  assert.equal(await page.locator(".shortage-row.pending-row").evaluate(e=>getComputedStyle(e).backgroundColor),"rgb(255, 242, 168)");
  await page.getByRole("button",{name:"Copy Customer Table",exact:true}).click();
  await page.waitForFunction(()=>typeof window.__html==="string");
  const html=await page.evaluate(()=>window.__html);
  assert.match(html,/This is the shortage list/);assert.match(html,/HIGHLIGHTED ITEMS/);assert.match(html,/PCBs have been received!/);assert(!html.includes("01/08/2027"));assert.match(html,/#fff2a8/);assert.match(html,/PARTpending/);assert(!html.includes("PARTreceived"));
  await comments.fill("No issue");await comments.blur();await page.waitForFunction(()=>document.querySelectorAll(".shortage-row.pending-row").length===0);
  await comments.fill("PENDING confirmation");await comments.blur();await page.waitForFunction(()=>document.querySelectorAll(".shortage-row.pending-row").length===1);
  await page.getByRole("button",{name:"Complete Kitting Assembly",exact:true}).click();
  const status=page.locator("label.drawer-field").filter({hasText:"Status filter value"}).locator("select");
  assert.equal(await status.inputValue(),"SMT");
  const dock0=await page.locator(".milestone-list article").filter({hasText:"Krypton Dock Date"}).innerText();
  await page.getByLabel("FAI Report Turn Time",{exact:false}).fill("3");
  await page.getByLabel("Other Process Turn Time",{exact:false}).fill("2");
  const dock1=await page.locator(".milestone-list article").filter({hasText:"Krypton Dock Date"}).innerText();
  assert.notEqual(dock0,dock1);
  await page.waitForTimeout(700);
  await page.evaluate(()=>performance.clearMarks());
  await page.getByLabel("Shortage due date",{exact:true}).first().fill("2027-01-20");
  assert.equal(await page.getByLabel("Shortage due date",{exact:true}).first().inputValue(),"2027-01-20");
  assert.equal(await page.evaluate(()=>performance.getEntriesByName("krypton-graph-recalculation").length),0);
  await page.evaluate(()=>window.dispatchEvent(new Event("blur")));
  await page.reload();await comments.waitFor();
  assert.equal(await page.getByLabel("Shortage due date",{exact:true}).first().inputValue(),"2027-01-20");
  assert.equal(await page.getByLabel("FAI Report Turn Time",{exact:false}).inputValue(),"3");
  await page.getByRole("button",{name:"Close",exact:true}).click();
  await page.getByRole("button",{name:/V84 Demo/}).first().click();
  const excelButton=page.getByRole("button",{name:"Job Excel Format",exact:true});
  const checkboxes=page.locator(".job-copy-checkbox");
  const selectAll=page.getByRole("button",{name:"Select all shown",exact:true});
  const clear=page.getByRole("button",{name:"Clear selection",exact:true});
  assert.equal(await checkboxes.count(),0);
  assert.equal(await selectAll.count(),0);
  assert.equal(await excelButton.getAttribute("aria-pressed"),"false");
  await excelButton.click();
  assert.equal(await excelButton.getAttribute("aria-pressed"),"true");
  assert.equal(await checkboxes.count(),2);
  await selectAll.click();
  assert.equal(await page.locator(".job-copy-checkbox:checked").count(),2);
  await clear.click();
  assert.equal(await page.locator(".job-copy-checkbox:checked").count(),0);
  const beforeCancel=await page.evaluate(()=>window.__html);
  await excelButton.click();
  assert.equal(await checkboxes.count(),0);
  assert.equal(await selectAll.count(),0);
  assert.equal(await page.evaluate(()=>window.__html),beforeCancel);
  await excelButton.click();
  await page.getByLabel("Select Job #84001",{exact:true}).check();
  await page.getByRole("button",{name:/Other Customer/}).first().click();
  assert.equal(await checkboxes.count(),0);
  await page.getByRole("button",{name:/V84 Demo/}).first().click();
  assert.equal(await checkboxes.count(),0);
  await excelButton.click();
  assert.equal(await page.locator(".job-copy-checkbox:checked").count(),0);
  await page.getByLabel("Select Job #84001",{exact:true}).check();
  await page.getByLabel("Select Job #84002",{exact:true}).check();
  assert.equal(await page.getByLabel("Select Job #84003",{exact:true}).count(),0);
  await page.getByRole("button",{name:"Job Excel Format",exact:true}).click();
  await page.waitForFunction(()=>window.__html?.includes("84002"));
  assert.match(await page.evaluate(()=>window.__html),/84001/);
  assert(! (await page.evaluate(()=>window.__html)).includes("84003"));
  await page.waitForFunction(()=>document.querySelectorAll(".job-copy-checkbox").length===0);
  assert.equal(await excelButton.getAttribute("aria-pressed"),"false");
  assert.equal(await clear.count(),0);
  await excelButton.click();
  assert.equal(await page.locator(".job-copy-checkbox:checked").count(),0);
  await excelButton.click();
  const waitDownload=page.waitForEvent("download");await page.getByRole("button",{name:"V84 Demo OOR",exact:true}).click();
  const dl=await waitDownload;const wb=XLSX.readFile(await dl.path());
  assert.deepEqual(wb.SheetNames,["On Schedule Jobs","On Production Jobs"]);
  const schedule=XLSX.utils.sheet_to_json(wb.Sheets["On Schedule Jobs"],{header:1,range:"B8:J9"});
  const prod=XLSX.utils.sheet_to_json(wb.Sheets["On Production Jobs"],{header:1,range:"B8:K9"});
  assert.deepEqual(schedule[0],["Job#","KSID","PN Name","PN# and Rev","QTY","PO#","Level/Type","Krypton Dock Date","Comments"]);
  assert.deepEqual(prod[0],["Job#","KSID","PN Name","PN# and Rev","QTY","PO#","Level/Type","Status","Krypton Dock Date","Comments"]);
  assert.equal(schedule[1][0],"84002");assert.equal(prod[1][0],"84001");assert.equal(prod[1][7],"SMT");assert.equal(prod[1][3],"PN84001 Rev A");assert.equal(typeof prod[1][8],"number");assert.match(prod[1][9],/Latest status 84001/);assert.match(prod[1][9],/PARTpending \(component\).*01\/20\/2027/);assert.match(prod[1][9],/Refer to Project Confirmation Shortage List/);assert(!prod[1][9].includes("KSP"));assert(!prod[1][9].includes("PARTreceived"));assert.equal(wb.Sheets["On Schedule Jobs"].B2.v,"V84 Demo OOR");assert.equal(wb.Sheets["On Schedule Jobs"].G6.v,"1 job");const zip=XLSX.CFB.read(fs.readFileSync(await dl.path()),{type:"buffer"});assert(zip.FullPaths.some(p=>p.endsWith("/xl/media/image.png")));assert(zip.FullPaths.some(p=>p.endsWith("/xl/tables/table1.xml")));assert(zip.FullPaths.some(p=>p.endsWith("/xl/tables/table2.xml")));assert.equal(schedule.length,2);assert.equal(prod.length,2);
  await page.evaluate(()=>{window.__TAURI_INTERNALS__={invoke:async(command,args)=>{window.__native={command,args};return "C:\\Test\\OOR.xlsx"}}});
  await page.getByRole("button",{name:"V84 Demo OOR",exact:true}).click();
  await page.waitForFunction(()=>window.__native?.command==="save_export_file");
  const native=await page.evaluate(()=>window.__native);
  const nativeWb=XLSX.read(Buffer.from(native.args.contentsBase64,"base64"));assert.deepEqual(nativeWb.SheetNames,wb.SheetNames);
  await page.evaluate(()=>delete window.__TAURI_INTERNALS__);
  // Create a real Part Kit through the production UI, not a pre-seeded kit.
  await page.getByRole("button",{name:"New project",exact:true}).click();
  const form=page.locator(".new-job-modal.enhanced-job-form");
  for(const [label,value] of [["Customer Sub-Category / Folder","V84 Demo"],["Job #","84005"],["KSID","KS84005"],["PN Name","Test kit"],["PN","KIT84005"],["Rev","A"],["QTY","2"],["Contact","Tester"]]){
    const field=form.getByLabel(label,{exact:true}); if(await field.count()!==1){console.log("Missing label",label);console.log(await form.locator("label").allTextContents());} await field.fill(value);
  }
  await form.getByLabel("Project Type",{exact:true}).selectOption("Part Kit");
  await form.getByRole("button",{name:"Create Part Kit",exact:true}).click();
  await page.locator(".part-kit-drawer").waitFor();
  assert.equal(await page.locator(".part-kit-drawer .pcb-dock-subsection").count(),0);
  assert.equal(await page.getByRole("button",{name:"Complete Kitting Assembly",exact:true}).count(),0);
  const add=page.locator(".shortage-add");
  await add.getByLabel("KSP#",{exact:true}).fill("KSPKIT");await add.getByLabel("PN#",{exact:true}).fill("KITCOMP");await add.getByLabel("QTY",{exact:true}).fill("2");await add.getByRole("button",{name:"Add",exact:true}).click();
  await page.getByRole("button",{name:"Mark KITCOMP received",exact:true}).click();
  assert.equal(await status.inputValue(),"Complete");
  await page.evaluate(()=>window.dispatchEvent(new Event("blur")));
  const stored=await page.evaluate(()=>JSON.parse(localStorage.getItem("projectflow-manufacturing-v3")).find(j=>j.jobNumber==="84005"));
  assert.equal(stored.projectType,"Part Kit");assert.equal(stored.status,"Complete");assert.equal(stored.assemblyTurnDays,0);assert.equal(stored.fabricationTurnDays,0);assert.equal(stored.completedQuantity,2);
  await page.getByRole("button",{name:"Mark KITCOMP not received",exact:true}).click();
  assert.equal(await status.inputValue(),"Waiting on Parts");
  assert.deepEqual(errors,[]);
  console.log("PASS Version 84: customer OOR native save and download, inline selection, Pending HTML/row, Kitting to SMT, FAI/Other dates, no graph recalculation on date edit, persistence, new Part Kit receive/reopen.");
} finally {await browser?.close();if(process.platform==="win32")spawn("taskkill",["/pid",String(server.pid),"/T","/F"]);else server.kill();}
