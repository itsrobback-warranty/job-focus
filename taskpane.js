const MONTH_SHEETS = ["Jan - 2027","Feb - 2027","Mar - 2027","Apr - 2027","May - 2027","Jun - 2027","Jul - 2027","Aug - 2027","Sep - 2027","Oct - 2027","Nov - 2027","Dec - 2027"];
let handlersRegistered = false;

Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Excel) return;
  document.getElementById("enable").addEventListener("click", enableJobFocus);
  await registerHandlers();
  document.getElementById("status").textContent = "JOB FOCUS is ready.";
  document.getElementById("status").className = "ok";
});

async function enableJobFocus() {
  await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
  await registerHandlers();
  document.getElementById("status").textContent = "JOB FOCUS enabled. You can close this pane.";
  document.getElementById("status").className = "ok";
}

async function registerHandlers() {
  if (handlersRegistered) return;
  await Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.load("items/name");
    await context.sync();
    for (const sheet of sheets.items) {
      sheet.onSelectionChanged.add(onSelectionChanged);
      sheet.onActivated.add(onWorksheetActivated);
    }
    await context.sync();
    handlersRegistered = true;
  });
}

function parseTopLeft(address) {
  const tail = address.includes("!") ? address.split("!").pop() : address;
  const first = tail.split(":")[0].replace(/\$/g, "");
  const m = /^([A-Z]+)(\d+)$/i.exec(first);
  if (!m) return null;
  let col=0;
  for (const ch of m[1].toUpperCase()) col=col*26+(ch.charCodeAt(0)-64);
  return {col,row:Number(m[2])};
}

async function onWorksheetActivated() {
  await updateFromCurrentSelection();
}

async function onSelectionChanged(args) {
  const pos=parseTopLeft(args.address);
  await Excel.run(async (context) => {
    const active=context.workbook.worksheets.getActiveWorksheet();
    active.load("name");
    await context.sync();
    let job="";
    if (MONTH_SHEETS.includes(active.name) && pos && pos.row>=3 && pos.row<=42 && pos.col>=1 && pos.col<=30) {
      const a=active.getRange(`A${pos.row}`);
      a.load("values");
      await context.sync();
      const value=a.values[0][0];
      if (typeof value === "number" && Number.isInteger(value) && value>=100000000 && value<=999999999) job=value;
      if (typeof value === "string" && /^[1-9]\d{8}$/.test(value)) job=Number(value);
    }
    await writeFocus(context, job);
  });
}

async function updateFromCurrentSelection() {
  await Excel.run(async (context) => {
    const sheet=context.workbook.worksheets.getActiveWorksheet();
    const selected=context.workbook.getSelectedRange();
    sheet.load("name"); selected.load("address,rowIndex,columnIndex");
    await context.sync();
    let job="";
    const row=selected.rowIndex+1, col=selected.columnIndex+1;
    if (MONTH_SHEETS.includes(sheet.name) && row>=3 && row<=42 && col>=1 && col<=30) {
      const a=sheet.getRange(`A${row}`); a.load("values"); await context.sync();
      const value=a.values[0][0];
      if (typeof value === "number" && Number.isInteger(value) && value>=100000000 && value<=999999999) job=value;
      if (typeof value === "string" && /^[1-9]\d{8}$/.test(value)) job=Number(value);
    }
    await writeFocus(context, job);
  });
}

async function writeFocus(context, job) {
  const control=context.workbook.names.getItem("JOB_FOCUS_ID").getRange();
  control.values=[[job || ""]];
  await context.sync();
}
