// KALENDER TABUNGAN BERSAMA 2027 — Google Apps Script backend
// 1) Buat Google Sheet kosong, Extensions > Apps Script, tempel kode ini.
// 2) Ganti ACCESS_CODE dengan kode rahasia yang sama di website.
// 3) Deploy > New deployment > Web app, Execute as: Me, access: Anyone.
// Catatan: akses "Anyone" diperlukan untuk endpoint JSONP. Lindungi URL dan kode akses.

const ACCESS_CODE = "GANTI_DENGAN_KODE_RAHASIA";
const SHEET_NAME = "Tabungan2027";
const YEAR = 2027;

function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = String(p.callback || "");
  let result;
  try {
    if (p.code !== ACCESS_CODE) throw new Error("Kode akses salah.");
    const action = p.action || "get";
    if (action === "get") result = getAll();
    else if (action === "set") result = setCheck(p);
    else if (action === "ping") result = {ok:true,message:"Koneksi berhasil"};
    else throw new Error("Action tidak dikenal.");
  } catch (err) {
    result = {ok:false,error:String(err.message || err)};
  }
  const output = JSON.stringify(result);
  if (callback && /^[A-Za-z_$][A-Za-z0-9_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + "(" + output + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(output).setMimeType(ContentService.MimeType.JSON);
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(["Tanggal","Ineu","Saya","IneuUpdated","SayaUpdated"]);
    sh.setFrozenRows(1);
    sh.getRange("A:A").setNumberFormat("@");
  }
  return sh;
}

function getAll() {
  const sh = getSheet();
  const values = sh.getDataRange().getValues();
  const data = {};
  const history = [];
  for (let i=1; i<values.length; i++) {
    const row = values[i];
    const date = String(row[0] || "");
    if (!date.match(/^2027-\d{2}-\d{2}$/)) continue;
    const ineu = row[1] === true || String(row[1]).toLowerCase() === "true";
    const me = row[2] === true || String(row[2]).toLowerCase() === "true";
    data[date] = {ineu:ineu,me:me,ineuUpdated:row[3]||"",meUpdated:row[4]||""};
    if (ineu) history.push({date:date,user:"ineu",updated:row[3]||""});
    if (me) history.push({date:date,user:"me",updated:row[4]||""});
  }
  return {ok:true,data:data,history:history,serverTime:new Date().toISOString()};
}

function setCheck(p) {
  const date = String(p.date || "");
  const user = String(p.user || "");
  const value = String(p.value || "") === "1";
  if (!/^2027-(0[1-9]|1[0-2])-([0-2]\d|3[01])$/.test(date)) throw new Error("Tanggal tidak valid.");
  if (user !== "ineu" && user !== "me") throw new Error("Pengguna tidak valid.");
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet();
    const values = sh.getDataRange().getValues();
    let rowNum = -1;
    for (let i=1; i<values.length; i++) if (String(values[i][0]) === date) { rowNum=i+1; break; }
    if (rowNum < 0) {
      rowNum = sh.getLastRow()+1;
      sh.getRange(rowNum,1,1,5).setValues([[date,false,false,"",""]]);
    }
    const col = user === "ineu" ? 2 : 3;
    const updatedCol = user === "ineu" ? 4 : 5;
    sh.getRange(rowNum,col).setValue(value);
    sh.getRange(rowNum,updatedCol).setValue(new Date().toISOString());
    SpreadsheetApp.flush();
    return getAll();
  } finally {
    lock.releaseLock();
  }
}
