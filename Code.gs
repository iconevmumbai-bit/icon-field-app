// Google Sheet > Extensions > Apps Script. Keep KEY the same as your team code.
// After pasting: Deploy > Manage deployments > pencil > Version: New version > Deploy (URL stays the same).
const KEY = "JioBPcalls27";
const ROOT = "Field Reports";
const SITES = "Site Details";   // your site sheet (header names are matched, column positions don't matter)

function out(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sub(p, n){ const it = p.getFoldersByName(n); return it.hasNext() ? it.next() : p.createFolder(n); }
function dirFor(m, rid){
  const it = DriveApp.getFoldersByName(ROOT);
  const root = it.hasNext() ? it.next() : DriveApp.createFolder(ROOT);
  const clean = x => String(x||"").replace(/[\\\/:*?"<>|]/g, "").slice(0,80);
  return sub(sub(sub(sub(root, clean((m.date||"").slice(0,7)) || "undated"), clean(m.site) || "site"), m.type), rid);
}
function logSheet(){            // history log of every PM and service call
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("Reports");
  if (!sh){ sh = ss.insertSheet("Reports");
    sh.appendRow(["Received","Month","Type","Site code","Site","Date","Technician","Activity/Ticket","PM type","Punch points","Resolution","Folder","RID"]); }
  return sh;
}
function hdr(sh){               // find the header row and the columns we need, by name
  const v = sh.getDataRange().getValues();
  for (let r = 0; r < Math.min(v.length, 10); r++){
    const row = v[r].map(x => String(x).toLowerCase().replace(/\s+/g," ").trim());
    if (row.indexOf("site code") >= 0){
      const f = re => row.findIndex(x => re.test(x));
      return {r:r, v:v, c:{code:f(/^site code/), name:f(/^station name|^site name/), city:f(/^city/), status:f(/^status$/),
        ac:f(/^ac\b|ac charger/), tech:f(/^technician/), date:f(/^date$/), done:f(/^pm done/), rem:f(/^remarks/), link:f(/^report link/)}};
    }
  }
  throw new Error("Header row with 'Site Code' not found in " + SITES);
}
function monthOf(x, tz){
  if (x instanceof Date) return Utilities.formatDate(x, tz, "yyyy-MM");
  const s = String(x||"").trim(); let m;
  if ((m = s.match(/^(\d{4})-(\d{2})/))) return m[1] + "-" + m[2];
  if ((m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/))) return m[3] + "-" + ("0" + m[2]).slice(-2);
  return "";
}
function updateSite(m, url){    // fills Technician, Date, PM Done, Remarks (+ Report Link) on the site's row
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SITES); if (!sh) return;
  const H = hdr(sh), c = H.c;
  for (let r = H.r + 1; r < H.v.length; r++){
    if (String(H.v[r][c.code]).trim() !== m.code) continue;
    const put = (col, val) => { if (col >= 0) sh.getRange(r+1, col+1).setValue(val); };
    put(c.tech, m.tech || "");
    if (c.date >= 0){ const g = sh.getRange(r+1, c.date+1); g.setValue(m.date); g.setNumberFormat("dd-mmm-yy"); }
    put(c.done, "Yes"); put(c.rem, m.rem || "");
    let lc = c.link;
    if (lc < 0){ lc = sh.getLastColumn(); sh.getRange(H.r+1, lc+1).setValue("Report Link"); }
    sh.getRange(r+1, lc+1).setValue(url);
    return;
  }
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
      const sh = logSheet(), ids = sh.getRange(1,13,sh.getLastRow(),1).getValues().flat();
      if (ids.indexOf(o.rid) < 0){ const m = o.m;
        sh.appendRow([new Date(), (m.date||"").slice(0,7), m.type, m.code, m.site, m.date, m.tech, m.ref, m.pmType||"", m.punch||"", m.res||"", d.getUrl(), o.rid]); }
      if (o.m.type === "PM") updateSite(o.m, d.getUrl());
    }
    return out({ok:true});
  } catch(x){ return out({ok:false, e:String(x)}); }
  finally { lock.releaseLock(); }
}
function doGet(e){              // gives the app the site list + which sites are done this month
  if (e.parameter.k !== KEY) return out({ok:false, e:"key"});
  try{
    const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(SITES);
    if (!sh) return out({ok:false, e:"No sheet named " + SITES});
    const H = hdr(sh), c = H.c, tz = ss.getSpreadsheetTimeZone(), mo = e.parameter.mo, sites = [], done = [];
    for (let r = H.r + 1; r < H.v.length; r++){
      const row = H.v[r], code = String(row[c.code]).trim(); if (!code) continue;
      const st = c.status >= 0 ? String(row[c.status]).trim().toLowerCase() : "active";
      if (st && st !== "active") continue;
      const ac = c.ac >= 0 ? String(row[c.ac]).trim() : "";
      sites.push([code, String(row[c.name]).trim(), c.city >= 0 ? String(row[c.city]).trim() : "", "Y", ac || "Y", ""]);
      if (c.done >= 0 && /^y/i.test(String(row[c.done]).trim()) && monthOf(row[c.date], tz) === mo) done.push(code);
    }
    return out({ok:true, sites:sites, done:done});
  } catch(x){ return out({ok:false, e:String(x)}); }
}
