const MONTH_SHEETS=["Jan - 2027","Feb - 2027","Mar - 2027","Apr - 2027","May - 2027","Jun - 2027","Jul - 2027","Aug - 2027","Sep - 2027","Oct - 2027","Nov - 2027","Dec - 2027"];
const TEAL="#B7DEE8", STRIPE="#F7F9FB";
let registered=false;
let lookupGuardUntil=0;
function ui(msg,detail="",err=false){const s=document.getElementById("status"),d=document.getElementById("detail");if(s){s.textContent=msg;s.className=err?"err":"ok";}if(d)d.textContent=detail;}
Office.onReady(async info=>{if(info.host!==Office.HostType.Excel)return;document.getElementById("enable").addEventListener("click",enable);try{await register();await refreshCurrent();ui("JOB FOCUS ready.");}catch(e){ui("JOB FOCUS error",String(e.message||e),true);}});
async function enable(){try{await Office.addin.setStartupBehavior(Office.StartupBehavior.load);await register();await refreshCurrent();ui("JOB FOCUS enabled. You can close this pane.");}catch(e){ui("Enable failed",String(e.message||e),true);}}
async function register(){if(registered)return;await Excel.run(async c=>{c.workbook.worksheets.onSelectionChanged.add(onSelectionChanged);c.workbook.worksheets.onActivated.add(onActivated);c.workbook.worksheets.onChanged.add(onChanged);await c.sync();registered=true;});}
function topLeft(address){const a=(address.includes("!")?address.split("!").pop():address).split(":")[0].replace(/\$/g,"");const m=/^([A-Z]+)(\d+)$/i.exec(a);if(!m)return null;let col=0;for(const ch of m[1].toUpperCase())col=col*26+ch.charCodeAt(0)-64;return{row:+m[2],col};}
async function onSelectionChanged(args){if(Date.now()<lookupGuardUntil)return;try{await updateByEvent(args.worksheetId,args.address);}catch(e){ui("Selection error",String(e.message||e),true);}}

async function onChanged(args){try{if(args.address&&args.address.replace(/\$/g,"").toUpperCase()==="AG11"){lookupGuardUntil=Date.now()+1500;}}catch(e){ui("Change error",String(e.message||e),true);}}
async function onActivated(args){try{await Excel.run(async c=>{const sheet=c.workbook.worksheets.getItem(args.worksheetId);sheet.load("name");const sel=c.workbook.getSelectedRange();sel.load("address");await c.sync();await updateWithin(c,sheet,sel.address);});}catch(e){ui("Activation error",String(e.message||e),true);}}
async function refreshCurrent(){await Excel.run(async c=>{const sheet=c.workbook.worksheets.getActiveWorksheet();sheet.load("name");const sel=c.workbook.getSelectedRange();sel.load("address");await c.sync();await updateWithin(c,sheet,sel.address);});}
async function updateByEvent(id,address){await Excel.run(async c=>{const sheets=c.workbook.worksheets;sheets.load("items/id,items/name");await c.sync();const sheet=sheets.items.find(s=>s.id===id);if(!sheet)throw new Error("Selected worksheet not found.");await updateWithin(c,sheet,address);});}
function restoreBands(sheet){for(let r=3;r<=42;r++){const rng=sheet.getRange(`A${r}:AD${r}`);if(r%2===1)rng.format.fill.color=STRIPE;else rng.format.fill.clear();}}
async function updateWithin(c,sheet,address){sheet.load("name");await c.sync();if(!MONTH_SHEETS.includes(sheet.name)){ui("JOB FOCUS ready.","Outside monthly claim sheet.");return;}
 const p=topLeft(address);let job="";const jobs=sheet.getRange("A3:A42");jobs.load("values");await c.sync();
 if(p&&p.row>=3&&p.row<=42&&p.col>=1&&p.col<=30){const v=jobs.values[p.row-3][0];if(typeof v==="number"&&Number.isInteger(v)&&v>=100000000&&v<=999999999)job=v;else if(typeof v==="string"&&/^[1-9]\d{8}$/.test(v))job=Number(v);}
 restoreBands(sheet);
 if(job){for(let i=0;i<jobs.values.length;i++){const v=jobs.values[i][0];if(String(v)===String(job))sheet.getRange(`A${i+3}:AD${i+3}`).format.fill.color=TEAL;}}
 await c.sync();
 if(job)ui("JOB FOCUS active",`${sheet.name} | Job ${job}`);else ui("JOB FOCUS ready.",`${sheet.name} | No valid Job Number on selected claim row.`);
}
