/***** ===================[  KONFIG  ]=================== *****/
const SPREADSHEET_ID  = "1yKOCCDv6h2z7BXz76MYgLfRxcgsoXlhmMW-UMc1FRpU";
const SHEET_NAME      = "Sheet_DB";      // Baris1: Nama | Email | DeviceId | Absen Waktu Koordinat | ...
const LOG_SHEET_NAME  = "Sheet_Log";     // Opsional: arsip log absen
const TZ              = "Asia/Jakarta";
const ADMIN_EMAIL     = "heriprastiio@gmail.com"; // ganti ke email admin

// Kolom minimal untuk fitur absen
const COL = { NAMA:1, EMAIL:2, DEVICE:3, FIRST_ABSEN_COL:4 };
const ATT_HEADER    = "Absen Waktu Koordinat";
const DEVICE_HEADER = "DeviceId";

/***** ===================[  UTIL UMUM ]=================== *****/
function _nowStr_(){ return Utilities.formatDate(new Date(), TZ, "EEEE, dd MMMM yyyy HH:mm:ss") + " WIB"; }
function _todayKey_(){ return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd"); }
function _normalizeEmail_(raw){
  let e = String(raw||"").trim().toLowerCase(); if(!e) return "";
  const at = e.indexOf("@"); if(at<0) return e;
  let local = e.slice(0,at), domain = e.slice(at+1);
  if (domain==="googlemail.com") domain="gmail.com";
  if (domain==="gmail.com"){ const p=local.indexOf("+"); if(p>=0) local=local.slice(0,p); local=local.replace(/\./g,""); }
  return local+"@"+domain;
}
function _getActiveEmailRaw_(){ return (Session.getActiveUser().getEmail()||"").trim().toLowerCase(); }
function _colToA1_(col){ let s=""; while(col>0){const m=(col-1)%26; s=String.fromCharCode(65+m)+s; col=Math.floor((col-1)/26);} return s; }

/***** ============ [ SHEET HELPERS ] ============ *****/
function _getSheet_(){ const ss=SpreadsheetApp.openById(SPREADSHEET_ID); const sh=ss.getSheetByName(SHEET_NAME); if(!sh) throw new Error(`Sheet "${SHEET_NAME}" tidak ditemukan.`); return sh; }
function _getLogSheet_(){
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh=ss.getSheetByName(LOG_SHEET_NAME);
  if(!sh){
    sh=ss.insertSheet(LOG_SHEET_NAME);
    sh.getRange(1,1,1,8).setValues([["Timestamp","Email","Nama","Lat","Lon","DeviceId","DateKey","Flags"]]);
  }
  return sh;
}
function _ensureHeaders_(){
  try{
    const sh=_getSheet_();
    const current=String(sh.getRange(1, COL.DEVICE).getValue()||"").trim();
    if(current!==DEVICE_HEADER){
      try{ sh.getRange(1, COL.DEVICE).setValue(DEVICE_HEADER); }catch(_){}
    }
  }catch(_){}
}
function _findRowByEmailKey_(emailKey){
  const sh=_getSheet_(); const last=sh.getLastRow(); if(last<=1) return null;
  const vals=sh.getRange(2, COL.EMAIL, last-1, 1).getValues();
  for (let i=0;i<vals.length;i++){
    const row=i+2;
    const emailRaw=String(vals[i][0]||"").trim().toLowerCase();
    if(_normalizeEmail_(emailRaw)===emailKey) return row;
  }
  return null;
}
function _getNameByRow_(row){ return String(_getSheet_().getRange(row, COL.NAMA).getValue()||"").trim(); }

/***** ============ [ BLOK KOLOM ABSEN D.. ] ============ *****/
const PROP = { ATT_COL:"ATT_COL", ATT_DATE:"ATT_DATE" };
function _readAttState_(){ const p=PropertiesService.getScriptProperties(); return { col:Number(p.getProperty(PROP.ATT_COL)||0), dateKey:String(p.getProperty(PROP.ATT_DATE)||"") }; }
function _writeAttState_(col, dateKey){ PropertiesService.getScriptProperties().setProperties({[PROP.ATT_COL]:String(col), [PROP.ATT_DATE]:String(dateKey)}, true); }
function _getLastAbsColInBlock_(){
  const sh=_getSheet_(); const lastCol=sh.getLastColumn(); let c=COL.FIRST_ABSEN_COL, last=COL.FIRST_ABSEN_COL-1;
  while(c<=lastCol){
    const h=String(sh.getRange(1,c).getValue()||"").trim();
    if(/absen/i.test(h)){ last=c; c++; } else break;
  }
  return last;
}
function _getTodayAttCol_(createIfMissing){
  const sh=_getSheet_(); const today=_todayKey_(); const st=_readAttState_();

  if (st.dateKey===today && st.col>=COL.FIRST_ABSEN_COL && st.col<=sh.getLastColumn()){
    const h=String(sh.getRange(1,st.col).getValue()||"").trim(); if(/absen/i.test(h)) return st.col;
  }
  if (!createIfMissing) return 0;

  const lastAbs=_getLastAbsColInBlock_();
  if (lastAbs>=COL.FIRST_ABSEN_COL){ _writeAttState_(lastAbs, today); return lastAbs; }

  let col=COL.FIRST_ABSEN_COL;
  try{ sh.getRange(1,col).setValue(ATT_HEADER); }catch(_){}
  _writeAttState_(col, today);
  return col;
}
function _hasAbsenTodayByRow_(row){
  if(!row||row<2) return false; const sh=_getSheet_(); const col=_getTodayAttCol_(false); if(!col) return false;
  const r=sh.getRange(row, col); if (r.isBlank()) return false;
  const disp=r.getDisplayValue(); if (typeof disp==="string" && disp.trim().length===0) return false;
  return true;
}

/***** ============ [ DEVICE BINDING ] ============ *****/
function _formatDeviceBinding_(nama, uuid){ return `${nama}_${uuid}`; }
function _extractUuidFromBinding_(binding){ const s=String(binding||""); const i=s.lastIndexOf("_"); return i>=0 ? s.slice(i+1) : s; }
function _getDeviceBindingByRow_(row){ return String(_getSheet_().getRange(row, COL.DEVICE).getValue()||""); }
function _registerDeviceByRow_(row, uuid){ const sh=_getSheet_(); const nama=_getNameByRow_(row); sh.getRange(row, COL.DEVICE).setValue(_formatDeviceBinding_(nama, uuid)); }

/***** ======== [ KONFIG OAUTH GOOGLE ] ======== *****/
// const OAUTH_CLIENT_ID = 'YOUR_GOOGLE_OAUTH_CLIENT_ID.apps.googleusercontent.com'; // <-- GANTI
const OAUTH_CLIENT_ID = 'YOUR_GOOGLE_OAUTH_CLIENT_ID.apps.googleusercontent.com'; // GANTI


/***** ======== [ RENDER BANTUAN ] ======== *****/
function _renderAbsenForEmail_(emailRaw){
  const baseUrl = ScriptApp.getService().getUrl();
  const emailKey = _normalizeEmail_(emailRaw);
  if (!emailKey) return { ok:false, message:"Email tidak valid." };

  const row=_findRowByEmailKey_(emailKey);
  if(!row) {
    requestAccess({ email: emailRaw, note: "Automatic notification: Unregistered user tried to sign in." });
    return { ok:false, code:"NOT_REGISTERED", message:`Email ${emailRaw} belum terdaftar di Sheet.` };
  }

  if (_hasAbsenTodayByRow_(row)){
    const tplOnce=HtmlService.createTemplateFromFile("oncepage");
    tplOnce.nama  = _getNameByRow_(row);
    tplOnce.email = emailRaw;
    tplOnce.info  = "Hanya sekali absensi saja. Silakan besok kembali.";
    const html = tplOnce.evaluate().getContent();
    return { ok:true, html, page:"once" };
  }

  _ensureHeaders_();
  const tplForm=HtmlService.createTemplateFromFile("absenpage");
  tplForm.nama   = _getNameByRow_(row);
  tplForm.email  = emailRaw;
  tplForm.baseUrl= baseUrl;
  const html = tplForm.evaluate().getContent();
  return { ok:true, html, page:"absen" };
}


/***** ======== [ VERIFIKASI ID TOKEN GOOGLE ] ======== *****/
/**
 * Menerima id_token dari Google Sign-In (client), verifikasi ke Google,
 * validasi aud/hd/email_verified, lalu render absen untuk email tsb.
 */
function verifyGoogleId(idToken){
  try{
    // Fallback manual: izinkan panggilan dengan idToken diawali '__manual__'
    if (idToken && idToken.startsWith('__manual__')){
      const manualEmail = idToken.slice('__manual__'.length).trim();
      return _renderAbsenForEmail_(manualEmail);
    }

    if(!idToken) return { ok:false, message:"id_token kosong." };
    const url = 'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken);
    const resp = UrlFetchApp.fetch(url, { muteHttpExceptions:true });
    if (resp.getResponseCode() !== 200) return { ok:false, message:"Verifikasi token gagal." };

    const payload = JSON.parse(resp.getContentText() || "{}");
    if (payload.aud !== OAUTH_CLIENT_ID)        return { ok:false, message:"Client ID tidak cocok." };
    if (String(payload.email_verified) !== "true") return { ok:false, message:"Email Google belum terverifikasi." };

    // (Opsional) batasi domain:
    // if (payload.hd && payload.hd !== 'sekolah.sch.id') return { ok:false, message:"Bukan domain yang diizinkan." };

    const email = String(payload.email || "").trim();
    if(!email) return { ok:false, message:"Email tidak ditemukan di token." };

    return _renderAbsenForEmail_(email);

  }catch(err){
    return { ok:false, message:"Kesalahan verifikasi: " + (err && err.message ? err.message : String(err)) };
  }
}



/***** ============ [ ROUTER WEB APP ] ============ *****/
function doGet(e){
  const action = (e && e.parameter && e.parameter.action) || "signin";

  if (action === "signin" || action === "register"){
    const tpl = HtmlService.createTemplateFromFile("registerpage");
    tpl.baseUrl  = ScriptApp.getService().getUrl();
    tpl.clientId = OAUTH_CLIENT_ID;
    return tpl.evaluate().setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (action === "admin"){
    return HtmlService.createTemplateFromFile("adminpage")
      .evaluate().setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (action === "success"){
    return HtmlService.createTemplateFromFile("successpage")
      .evaluate().setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (action === "diag"){
    return ContentService.createTextOutput(JSON.stringify(_diag_(e), null, 2))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // default: halaman QR
  return HtmlService.createTemplateFromFile("displaypage")
    .evaluate().setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


/***** ============ [ API PUBLIK – TANPA TOKEN ] ============ *****/

// Dipanggil dari registerpage: cek email & render absenpage sebagai HTML string bila valid
function renderAbsenFor(input){
  try{
    const baseUrl = ScriptApp.getService().getUrl();
    const emailKey = _normalizeEmail_(input && input.email);
    if(!emailKey) return { ok:false, message:"Email tidak valid." };

    const row=_findRowByEmailKey_(emailKey);
    if(!row) {
      requestAccess({ email: input.email, note: "Automatic notification: Unregistered user tried to log in via manual entry." });
      return { ok:false, code:"NOT_REGISTERED", message:`Email ${input.email} belum terdaftar di Sheet.` };
    }

    if (_hasAbsenTodayByRow_(row)){
      // Kembalikan halaman oncepage
      const tplOnce=HtmlService.createTemplateFromFile("oncepage");
      tplOnce.nama  = _getNameByRow_(row);
      tplOnce.email = input.email;
      tplOnce.info  = "Hanya sekali absensi saja. Silakan besok kembali.";
      const html = tplOnce.evaluate().getContent();
      return { ok:true, html, page:"once" };
    }

    _ensureHeaders_();
    const tplForm=HtmlService.createTemplateFromFile("absenpage");
    tplForm.nama=_getNameByRow_(row);
    tplForm.email=input.email;
    tplForm.baseUrl=baseUrl;
    const html = tplForm.evaluate().getContent();
    return { ok:true, html, page:"absen" };
  }catch(err){
    return { ok:false, message:"Gagal memproses: "+(err && err.message ? err.message : String(err)) };
  }
}

// Cek binding perangkat. TANPA TOKEN:
// 1) pakai Session email jika ada,
// 2) jika kosong, pakai payload.email (dikirim dari absenpage).
function checkDeviceBinding(payload){
  try{
    const deviceId = String(payload && payload.deviceId || "").trim();
    let emailRaw = _getActiveEmailRaw_();
    let emailKey = _normalizeEmail_(emailRaw);
    if (!emailKey){
      emailRaw = String(payload && payload.email || "").trim();
      emailKey = _normalizeEmail_(emailRaw);
    }
    if(!emailKey) return { ok:false, code:"ERROR", message:"Email tidak tersedia. Isi email Anda dari halaman awal." };

    const row=_findRowByEmailKey_(emailKey);
    if(!row)   return { ok:false, code:"NOT_REGISTERED", message:`Email ${emailRaw} belum terdaftar di sheet.` };

    const binding=_getDeviceBindingByRow_(row);
    if(!binding) return { ok:true,  code:"OK", firstBind:true,  nama:_getNameByRow_(row) };

    const storedUuid=_extractUuidFromBinding_(binding);
    if (storedUuid===deviceId) return { ok:true, code:"OK", firstBind:false };

    return { ok:false, code:"MISMATCH", message:"Perangkat berbeda dari yang terdaftar. Gunakan perangkat yang sama atau minta admin reset." };
  }catch(err){
    return { ok:false, code:"ERROR", message:"Gagal cek perangkat: "+err.message };
  }
}

// Submit absen. TANPA TOKEN: gunakan Session email jika ada; jika tidak, pakai data.email dari client.
function submitSelfScan(data){
  _ensureHeaders_();
  const lock=LockService.getScriptLock();
  try{
    lock.tryLock(5000);

    let emailRaw = _getActiveEmailRaw_();
    let emailKey = _normalizeEmail_(emailRaw);
    if (!emailKey){
      emailRaw = String(data && data.email || "").trim();
      emailKey = _normalizeEmail_(emailRaw);
    }
    if(!emailKey) throw new Error("Email tidak tersedia. Kembali ke halaman awal dan masukkan email Anda.");

    const row=_findRowByEmailKey_(emailKey);
    if(!row) throw new Error(`Email ${emailRaw} belum terdaftar di sheet.`);

    const deviceUuid=String(data && data.deviceId || "").trim();
    if(!deviceUuid) throw new Error("Device ID tidak ditemukan dari browser.");

    const binding=_getDeviceBindingByRow_(row);
    if(!binding){ _registerDeviceByRow_(row, deviceUuid); }
    else{
      const storedUuid=_extractUuidFromBinding_(binding);
      if(storedUuid!==deviceUuid) throw new Error("Perangkat berbeda dari yang terdaftar. Hubungi admin untuk reset perangkat.");
    }

    const sh=_getSheet_(); const col=_getTodayAttCol_(true); const cell=sh.getRange(row, col);
    if(!cell.isBlank()){
      const disp=cell.getDisplayValue();
      if(!(typeof disp==="string" && disp.trim().length===0)) throw new Error("Anda sudah absen hari ini. Silakan kembali besok.");
    }

    const lat = data && data.latitude  ? String(data.latitude)  : "";
    const lon = data && data.longitude ? String(data.longitude) : "";
    const gpsSkip = !!(data && data.gpsSkip);
    const gpsInfo = (lat && lon) ? `${lat}, ${lon}` : `NO_GPS${gpsSkip ? " (first-skip)" : ""}`;

    cell.setValue(`${_nowStr_()} | ${gpsInfo}`);

    // log arsip (opsional)
    const log=_getLogSheet_(); const next=log.getLastRow()+1;
    const flags = (lat && lon) ? "" : (gpsSkip ? "NO_GPS_FIRST_SKIP" : "NO_GPS");
    log.getRange(next,1,1,8).setValues([[new Date(), emailRaw, _getNameByRow_(row), lat, lon, _formatDeviceBinding_(_getNameByRow_(row), deviceUuid), _todayKey_(), flags]]);

    return { ok:true, message:`Absensi ${_getNameByRow_(row)} tersimpan di ${_colToA1_(col)}${row}.` };
  }catch(err){
    return { ok:false, message:"Gagal menyimpan: "+err.message };
  }finally{ try{ lock.releaseLock(); }catch(_){ } }
}

function getScanUrl(){
  try {
    var base = ScriptApp.getService().getUrl(); // URL Web App aktif
    // Arahkan ke halaman cek akses (tanpa token) + timestamp untuk cegah cache
    var url  = base + '?action=register&ts=' + Date.now();
    return { ok: true, scanUrl: url };
  } catch (err) {
    return { ok: false, message: 'Gagal membuat URL scan: ' + err.message };
  }
}

// Kirim permohonan akses ke admin (tidak berubah)
function requestAccess(req){
  try{
    const now = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm:ss");
    const sessEmail = _getActiveEmailRaw_();
    const inputEmail = String(req && req.email || "").trim();
    const inputNama  = String(req && req.nama  || "").trim();
    const note       = String(req && req.note  || "").trim();
    const ua         = String(req && req.ua    || "").trim();

    const subject = `Permohonan Pendaftaran Absen - ${inputEmail || sessEmail || "(tanpa email)"}`;
    const body = [
      `Waktu: ${now} (${TZ})`,
      `Email (input): ${inputEmail || "-"}`,
      `Email (Session): ${sessEmail || "-"}`,
      `Nama (input): ${inputNama || "-"}`,
      `Catatan: ${note || "-"}`,
      `User-Agent: ${ua || "-"}`
    ].join("<br>");

    // Kirim ke admin (dari AKUN yang menjalankan script)
    MailApp.sendEmail({
      to: ADMIN_EMAIL,
  subject,
  htmlBody: body,
  name: "Absensi Otomatis",
  replyTo: inputEmail || sessEmail || ""
    });

    // (opsional) balasan ke pemohon
    if (inputEmail) {
      try {
        MailApp.sendEmail({
          to: inputEmail,
          subject: "Permohonan pendaftaran absen diterima",
          htmlBody: `Terima kasih, permohonan Anda telah dikirim ke admin (${ADMIN_EMAIL}).`,
          name: "Absensi Otomatis",
          noReply: true
        });
      } catch (e){ console.warn("Gagal kirim balasan ke pemohon:", e); }
    }

    console.log("requestAccess OK untuk:", inputEmail || sessEmail || "(tanpa)");
    return { ok:true, message:"Permohonan terkirim ke admin." };

  }catch(err){
    console.error("requestAccess ERROR:", err);
    return { ok:false, message:"Gagal mengirim permohonan: " + (err && err.message ? err.message : String(err)) };
  }
}


/***** =====================[  DASHBOARD – Sheet_DB ]===================== *****/
function _detectColumnsFromHeader_(){
  const sh = _getSheet_();
  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(h => String(h||"").trim());
  let namaCol=0, emailCol=0, deviceCol=0; const absenCols=[];
  for (let c=1; c<=lastCol; c++){
    const h = (headers[c-1] || "").toLowerCase();
    if (!h) continue;
    if (!namaCol   && /nama|guru/.test(h)) namaCol = c;
    if (!emailCol  && /email/.test(h))     emailCol = c;
    if (!deviceCol && /device/.test(h))    deviceCol = c;
    if (/absen/.test(h))                   absenCols.push(c);
  }
  if (!deviceCol && headers.length >= 3 && /^device/i.test(String(headers[2]||""))) deviceCol = 3;
  return { sh, headers, namaCol, emailCol, deviceCol, absenCols };
}
function _parseDateKeyFromCell_(s){
  const str = String(s||"");
  const m = str.match(/(\d{2})\s+([A-Za-z]+)\s+(\d{4})\s+(\d{2}):(\d{2}):(\d{2})/);
  if(!m) return "";
  const dd=m[1], mon=(m[2]||"").toLowerCase(), yyyy=m[3];
  const map={januari:1,februari:2,maret:3,april:4,mei:5,juni:6,juli:7,agustus:8,september:9,oktober:10,november:11,desember:12};
  const mm = map[mon]; if(!mm) return "";
  return `${yyyy}-${String(mm).padStart(2,"0")}-${dd}`;
}
function _parseAbsenCell_(v){
  const text = String(v||"");
  const parts = text.split("|");
  const left  = (parts[0]||"").trim();
  const right = parts.slice(1).join("|").trim();
  const tm    = (left.match(/(\d{2}:\d{2}:\d{2})/)||[])[1] || "";
  let lat="", lon="", flags="";
  if (right){
    if (right.includes(",")){
      const sp = right.split(",");
      lat = String(sp[0]||"").trim(); lon = String(sp[1]||"").trim();
    } else if (right.startsWith("NO_GPS")) { flags = right; }
  }
  return { timeStr: tm, coord: right, lat, lon, flags };
}
function adminListDatesFromDB(){
  try{
    const { sh, absenCols } = _detectColumnsFromHeader_();
    if (!absenCols.length) return { ok:true, dates: [] };
    const lastRow = sh.getLastRow(); if (lastRow <= 1) return { ok:true, dates: [] };

    const set = new Set();
    for (const c of absenCols){
      const vals = sh.getRange(2, c, lastRow-1, 1).getDisplayValues().flat();
      for (const v of vals){ if (!v) continue; const dk=_parseDateKeyFromCell_(v); if (dk) set.add(dk); }
    }
    const arr = [...set]; arr.sort((a,b)=>a<b?1:a>b?-1:0);
    return { ok:true, dates: arr };
  }catch(err){ return { ok:false, message:"Gagal memuat tanggal dari Sheet_DB: "+err.message }; }
}
function adminGetRekapFromDB(dateKey){
  try{
    const target = dateKey ? String(dateKey) : _todayKey_();
    const { sh, namaCol, emailCol, deviceCol, absenCols } = _detectColumnsFromHeader_();
    if (!namaCol || !emailCol || !absenCols.length){
      return { ok:true, dateKey:target, total:0, uniqueEmails:0, rows:[] };
    }
    const lastRow=sh.getLastRow(); if(lastRow<=1) return { ok:true, dateKey:target, total:0, uniqueEmails:0, rows:[] };

    const names  = sh.getRange(2, namaCol,  lastRow-1, 1).getDisplayValues().flat();
    const emails = sh.getRange(2, emailCol, lastRow-1, 1).getDisplayValues().flat();
    const devs   = deviceCol? sh.getRange(2, deviceCol,lastRow-1, 1).getDisplayValues().flat() : Array(lastRow-1).fill("");

    const rows=[];
    for (const c of absenCols){
      const vals = sh.getRange(2, c, lastRow-1, 1).getDisplayValues().flat();
      for (let i=0;i<vals.length;i++){
        const v=vals[i]; if(!v) continue;
        const dk=_parseDateKeyFromCell_(v); if (!dk || dk!==target) continue;
        const parsed=_parseAbsenCell_(v);
        rows.push({
          nama: names[i]||"", email: emails[i]||"", deviceId: devs[i]||"",
          lat: parsed.lat, lon: parsed.lon, coord: parsed.coord||"", timeStr: parsed.timeStr, flags: parsed.flags
        });
      }
    }
    const seen=new Set(); const unique=[];
    for (const r of rows){ const key=[r.email,r.timeStr,r.coord].join("|").toLowerCase(); if(seen.has(key)) continue; seen.add(key); unique.push(r); }
    const uniqEmails = new Set(unique.map(r=>String(r.email||"").toLowerCase())).size;

    return { ok:true, dateKey:target, total: unique.length, uniqueEmails: uniqEmails, rows: unique };
  }catch(err){ return { ok:false, message:"Gagal memuat rekap dari Sheet_DB: "+err.message }; }
}

/***** =====================[ DIAGNOSTIK ]===================== *****/
function _diag_(e){
  const out = { ok:true, notes:[], emailRaw:"", emailKey:"", row:null, todayCol:0, hasAbsenToday:false };
  try {
    let emailRaw=_getActiveEmailRaw_();
    let emailKey=_normalizeEmail_(emailRaw);
    out.notes.push(emailKey ? "email dari Session" : "Session email kosong");

    out.emailRaw = emailRaw; out.emailKey = emailKey;

    const sh = _getSheet_();
    out.notes.push(`sheet ok: ${SHEET_NAME}`);

    const row = emailKey ? _findRowByEmailKey_(emailKey) : null;
    out.row = row;
    if (!row){ out.notes.push("row TIDAK ditemukan—pastikan email di Sheet_DB sudah ternormalisasi (huruf kecil, gmail tanpa titik & +alias)."); }

    const col = _getTodayAttCol_(false);
    out.todayCol = col;
    if (!col){ out.notes.push("kolom absen 'hari ini' belum terbaca—akan dibuat saat submit."); }

    if (row && col){ out.hasAbsenToday = _hasAbsenTodayByRow_(row); }

  } catch (err){
    return { ok:false, error: (err && err.message) ? err.message : String(err), ...out };
  }
  return out;
}
