// ================================================================
//  AC STATUS 2026  –  Google Apps Script Backend
//  Sheet ID: 1qwIPuTgZtvXt8ILVFqt8vaFTpHaRjo0nymcdkiFqGoE
// ================================================================
var SHEET_ID    = '1qwIPuTgZtvXt8ILVFqt8vaFTpHaRjo0nymcdkiFqGoE';
var USERS_SHEET = 'Users';

// ── Entry Point ─────────────────────────────────────────────────
function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('index')
    .setTitle('AC Status 2026')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ── Helpers ─────────────────────────────────────────────────────
function getSS()  { return SpreadsheetApp.openById(SHEET_ID); }

function getOrCreate(name) {
  var ss = getSS(), sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function hashPwd(pwd) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, pwd, Utilities.Charset.UTF_8);
  return b.map(function(x){ return ('0'+(x&0xFF).toString(16)).slice(-2); }).join('');
}

function fmtDate(v, tz) {
  return (v instanceof Date) ? Utilities.formatDate(v, tz, 'dd/MM/yyyy') : '';
}

// ── USER: Register ──────────────────────────────────────────────
function registerUser(d) {
  try {
    var sh = getOrCreate(USERS_SHEET);
    if (sh.getLastRow() === 0)
      sh.appendRow(['ยศ','ชื่อ','นามสกุล','สังกัด','บทบาท','Email','เบอร์','รหัสผ่าน','วันที่สมัคร','สถานะ']);
    var rows = sh.getDataRange().getValues();
    for (var i=1;i<rows.length;i++)
      if (rows[i][5].toString().toLowerCase()===d.email.toLowerCase())
        return {ok:false,msg:'Email นี้ถูกใช้งานแล้ว'};
    sh.appendRow([d.rank,d.firstName,d.lastName,d.unit,d.role,d.email,d.phone,
      hashPwd(d.password), new Date().toLocaleString('th-TH'),'active']);
    return {ok:true};
  } catch(e){ return {ok:false,msg:e.message}; }
}

// ── USER: Login ─────────────────────────────────────────────────
function loginUser(email, pwd) {
  try {
    var sh = getOrCreate(USERS_SHEET);
    if (sh.getLastRow()<2) return {ok:false,msg:'ไม่พบผู้ใช้งาน'};
    var rows = sh.getDataRange().getValues();
    var h = hashPwd(pwd);
    for (var i=1;i<rows.length;i++){
      var r=rows[i];
      if (r[5].toString().toLowerCase()===email.toLowerCase() && r[7]===h){
        if (r[9]!=='active') return {ok:false,msg:'บัญชีถูกระงับ'};
        return {ok:true, user:{rank:r[0],firstName:r[1],lastName:r[2],unit:r[3],role:r[4],email:r[5],phone:r[6]}};
      }
    }
    return {ok:false,msg:'Email หรือรหัสผ่านไม่ถูกต้อง'};
  } catch(e){ return {ok:false,msg:e.message}; }
}

// ── DATA: Load all sheets ────────────────────────────────────────
function getAllData() {
  try {
    var ss    = getSpreadsheet();
    var sheets = ss.getSheets();
    var tz    = Session.getScriptTimeZone();
    var result = {};

    sheets.forEach(function(sh) {
      var name = sh.getName();
      if (name === USERS_SHEET) return;

      var lr = sh.getLastRow(), lc = sh.getLastColumn();
      if (lr < 2 || lc < 1) { result[name]={headers:[],rows:[]}; return; }

      var raw  = sh.getRange(1,1,lr,Math.min(lc,80)).getValues();
      var hdrs = raw[0].map(function(h){ return String(h).trim(); });
      var validCols = 0;
      hdrs.forEach(function(h){ if(h) validCols++; });
      if (!validCols) validCols = hdrs.length;

      var rows = [];
      for (var i=1;i<raw.length;i++){
        var row=raw[i], empty=true;
        for(var j=0;j<validCols;j++) if(row[j]!==''&&row[j]!==null&&row[j]!==undefined){empty=false;break;}
        if(empty) continue;
        var obj={_ri:i+1,_sh:name};
        hdrs.forEach(function(h,j){
          var v=row[j];
          if (v instanceof Date) obj[h]=fmtDate(v,tz);
          else if (typeof v==='boolean') obj[h]=v;
          else obj[h]=(v===null||v===undefined)?'':String(v);
        });
        rows.push(obj);
      }
      result[name]={headers:hdrs,rows:rows};
    });

    return {ok:true, data:result};
  } catch(e){ return {ok:false,msg:'getAllData: '+e.message}; }
}

function getSpreadsheet(){ return SpreadsheetApp.openById(SHEET_ID); }

// ── DATA: Update row ─────────────────────────────────────────────
function updateRow(sheetName, rowIndex, rowData, headers) {
  try {
    var sh = getSpreadsheet().getSheetByName(sheetName);
    if (!sh) return {ok:false,msg:'ไม่พบชีท: '+sheetName};
    var vals = headers.map(function(h){ return rowData[h]!==undefined?rowData[h]:''; });
    sh.getRange(rowIndex,1,1,vals.length).setValues([vals]);
    return {ok:true};
  } catch(e){ return {ok:false,msg:e.message}; }
}

// ── Sheet names ──────────────────────────────────────────────────
function getSheetNames() {
  try {
    var names = getSpreadsheet().getSheets()
      .map(function(s){return s.getName();})
      .filter(function(n){return n!==USERS_SHEET;});
    return {ok:true,names:names};
  } catch(e){ return {ok:false,msg:e.message}; }
}
