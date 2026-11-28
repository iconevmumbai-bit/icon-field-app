// Paste into: Google Sheet > Extensions > Apps Script. Change KEY, then Deploy > New deployment > Web app
// (Execute as: Me, Who has access: Anyone). Copy the Web app URL into index.html (CFG.api).
const KEY = "CHANGE-THIS-TEAM-CODE";
const ROOT = "Field Reports";

function out(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sub(p, n){ const it = p.getFoldersByName(n); return it.hasNext() ? it.next() : p.createFolder(n); }
function dirFor(m, rid){
  const it = DriveApp.getFoldersByName(ROOT);
  const root = it.hasNext() ? it.next() : DriveApp.createFolder(ROOT);
  const clean = x => String(x||"").replace(/[\\\/:*?"<>|]/g, "").slice(0,80);
  return sub(sub(sub(sub(root, clean((m.date||"").slice(0,7)) || "undated"), clean(m.site) || "site"), m.type), rid);
}
function sheet(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("Reports");
  if (!sh){ sh = ss.insertSheet("Reports");
    sh.appendRow(["Received","Month","Type","Site code","Site","Date","Technician","Activity/Ticket","PM type","Punch points","Resolution","Folder","RID"]); }
  return sh;
}
function doPost(e){
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try{
    const o = JSON.parse(e.postData.contents);
    if (o.k !== KEY) return out({ok:false, e:"key"});
    const d = dirFor(o.m, o.rid);
    if (o.a === "photo"){
      if (!d.getFilesByName(o.n).hasNext())
        d.createFile(Utilities.newBlob(Utilities.base64Decode(o.d.split(",")[1]), "image/jpeg", o.n));
    } else {
      const old = d.getFilesByName("report.html"); while (old.hasNext()) old.next().setTrashed(true);
      d.createFile("report.html", o.h, "text/html");
      const sh = sheet(), ids = sh.getRange(1,13,sh.getLastRow(),1).getValues().flat();
      if (ids.indexOf(o.rid) < 0){ const m = o.m;
        sh.appendRow([new Date(), (m.date||"").slice(0,7), m.type, m.code, m.site, m.date, m.tech, m.ref, m.pmType||"", m.punch||"", m.res||"", d.getUrl(), o.rid]); }
    }
    return out({ok:true});
  } catch(x){ return out({ok:false, e:String(x)}); }
  finally { lock.releaseLock(); }
}
function doGet(e){
  if (e.parameter.k !== KEY) return out({ok:false, e:"key"});
  const v = sheet().getDataRange().getValues().slice(1);
  const done = v.filter(r => r[2]==="PM" && r[1]===e.parameter.mo).map(r => r[3]);
  return out({ok:true, done:done});
}
