/**
 * STOCK SPAREPART MANAGEMENT - APPS SCRIPT BACKEND
 * Jalankan setupStockApp() satu kali, lalu setupScannerPin().
 */

const CFG = {
  MASTER: 'MASTER STOK',
  FREE: 'STOK BEBAS',
  LOG: 'LOG SCAN',
  SPREADSHEET_ID: 'STOCK_APP_SPREADSHEET_ID',
  PIN_HASH: 'STOCK_APP_PIN_HASH',
  PIN_FAILS: 'STOCK_APP_PIN_FAILS',
  MASTER_HEADERS: ['BARCODE','PART NUMBER','NAMA PART','STOK SISTEM','HASIL SCAN','SELISIH','TERAKHIR SCAN'],
  FREE_HEADERS: ['BARCODE','JUMLAH SCAN','PERTAMA SCAN','TERAKHIR SCAN','CATATAN'],
  LOG_HEADERS: ['WAKTU','BARCODE','STATUS','PART NUMBER','NAMA PART','JUMLAH SCAN','USER'],
  SCANNER_URL: 'https://safaesi.github.io/stock-sparepart-scanner/'
};

/** Apps Script only shows one button. */
function doGet() {
  const apiUrl = ScriptApp.getService().getUrl();
  const t = HtmlService.createTemplateFromFile('Launcher');
  t.scannerUrl = CFG.SCANNER_URL + '?api=' + encodeURIComponent(apiUrl || '');
  return t.evaluate().setTitle('Stock Sparepart').addMetaTag('viewport','width=device-width, initial-scale=1');
}

/** POST API: GitHub Pages submits a form into a hidden iframe. */
function doPost(e) {
  let response;
  try {
    const raw = e && e.parameter && e.parameter.payload;
    if (!raw) throw new Error('Request kosong. Refresh aplikasi lalu coba lagi.');
    const req = JSON.parse(raw);
    verifyPin_(req.pin);
    let data;
    switch (String(req.action || '').toUpperCase()) {
      case 'PING':
        data = { spreadsheetName: getSS_().getName(), serverTime: new Date().toISOString() };
        break;
      case 'DASHBOARD': data = dashboard_(); break;
      case 'SCAN': data = scanBarcode_(req.barcode); break;
      case 'SEARCH': data = searchStock_(req.query || ''); break;
      case 'RECENT_LOGS': data = recentLogs_(); break;
      case 'FREE_STOCK': data = freeStock_(); break;
      default: throw new Error('Aksi API tidak dikenal.');
    }
    response = { type:'STOCK_API_RESPONSE', requestId:String(req.requestId || ''), ok:true, data:data };
  } catch (err) {
    response = { type:'STOCK_API_RESPONSE', requestId:'', ok:false, error:err && err.message ? err.message : 'Kesalahan server.' };
    try {
      const raw = e && e.parameter && e.parameter.payload;
      if (raw) response.requestId = String(JSON.parse(raw).requestId || '');
    } catch (ignore) {}
  }
  return responsePage_(response);
}

/** Run once from the bound Apps Script project. */
function setupStockApp() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Buka Spreadsheet tujuan, lalu Extensions > Apps Script, kemudian jalankan setupStockApp().');
  PropertiesService.getScriptProperties().setProperty(CFG.SPREADSHEET_ID, ss.getId());
  const master = ensureSheet_(ss, CFG.MASTER, CFG.MASTER_HEADERS);
  const free = ensureSheet_(ss, CFG.FREE, CFG.FREE_HEADERS);
  const log = ensureSheet_(ss, CFG.LOG, CFG.LOG_HEADERS);
  [master,free,log].forEach(s => {
    s.setFrozenRows(1);
    const cols = s.getLastColumn();
    if (cols) s.getRange(1,1,1,cols).setFontWeight('bold').setBackground('#24324A').setFontColor('#FFFFFF');
    const map = headers_(s);
    if (map.BARCODE) s.getRange(2,map.BARCODE,Math.max(1,s.getMaxRows()-1),1).setNumberFormat('@');
    ['WAKTU','PERTAMA SCAN','TERAKHIR SCAN'].forEach(h => {
      if (map[h]) s.getRange(2,map[h],Math.max(1,s.getMaxRows()-1),1).setNumberFormat('dd mmm yyyy hh:mm:ss');
    });
  });
  SpreadsheetApp.flush();
  return 'Setup selesai. MASTER STOK, STOK BEBAS, dan LOG SCAN siap.';
}

/** Set a private 8-12 digit PIN. The PIN itself is never saved to GitHub. */
function setupScannerPin() {
  const ui = SpreadsheetApp.getUi();
  const p = ui.prompt('PIN Stock Sparepart','Masukkan PIN angka 8 sampai 12 digit untuk petugas stock opname.',ui.ButtonSet.OK_CANCEL);
  if (p.getSelectedButton() !== ui.Button.OK) return;
  const pin = String(p.getResponseText() || '').trim();
  if (!/^\d{8,12}$/.test(pin)) {
    ui.alert('PIN tidak valid. Gunakan 8 sampai 12 digit angka.');
    return;
  }
  PropertiesService.getScriptProperties().setProperty(CFG.PIN_HASH,sha_(pin));
  CacheService.getScriptCache().remove(CFG.PIN_FAILS);
  ui.alert('PIN berhasil disimpan. Masukkan PIN yang sama pada aplikasi GitHub.');
}

function verifyPin_(pin) {
  const expected = PropertiesService.getScriptProperties().getProperty(CFG.PIN_HASH);
  if (!expected) throw new Error('PIN belum disiapkan. Jalankan setupScannerPin() dari Apps Script.');
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get(CFG.PIN_FAILS) || 0);
  if (fails >= 10) throw new Error('Terlalu banyak percobaan PIN salah. Tunggu sekitar 15 menit.');
  if (!/^\d{8,12}$/.test(String(pin || '').trim()) || sha_(String(pin).trim()) !== expected) {
    cache.put(CFG.PIN_FAILS,String(fails+1),900);
    throw new Error('PIN operator salah.');
  }
  cache.remove(CFG.PIN_FAILS);
}

function sha_(v) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(v),Utilities.Charset.UTF_8)
    .map(b => ('0'+(b&255).toString(16)).slice(-2)).join('');
}

function dashboard_() {
  const ss = getSS_(), m = ss.getSheetByName(CFG.MASTER), f = ss.getSheetByName(CFG.FREE), l = ss.getSheetByName(CFG.LOG);
  const mh = headers_(m), fh = headers_(f);
  require_(mh,['BARCODE','STOK SISTEM','HASIL SCAN']);
  require_(fh,['BARCODE','JUMLAH SCAN']);
  let masterItems=0,systemStock=0,scannedMaster=0,difference=0,freeItems=0,freeScans=0;
  if (m.getLastRow()>1) m.getRange(2,1,m.getLastRow()-1,m.getLastColumn()).getValues().forEach(r=>{
    if (!String(r[mh.BARCODE-1] == null ? '' : r[mh.BARCODE-1]).trim()) return;
    masterItems++; const s=num_(r[mh['STOK SISTEM']-1]),c=num_(r[mh['HASIL SCAN']-1]);
    systemStock+=s;scannedMaster+=c;difference+=c-s;
  });
  if (f.getLastRow()>1) f.getRange(2,1,f.getLastRow()-1,f.getLastColumn()).getValues().forEach(r=>{
    if (!String(r[fh.BARCODE-1] == null ? '' : r[fh.BARCODE-1]).trim()) return;
    freeItems++;freeScans+=num_(r[fh['JUMLAH SCAN']-1]);
  });
  return {spreadsheetName:ss.getName(),masterItems,systemStock,scannedMaster,difference,freeItems,freeScans,totalLogs:Math.max(0,l.getLastRow()-1)};
}

function scanBarcode_(raw) {
  const barcode = norm_(raw);
  if (!barcode) return {success:false,message:'Barcode kosong.'};
  const lock=LockService.getScriptLock();
  if (!lock.tryLock(10000)) return {success:false,message:'Sistem sedang memproses scan lain. Coba lagi.'};
  try {
    const ss=getSS_(),m=ss.getSheetByName(CFG.MASTER),f=ss.getSheetByName(CFG.FREE),l=ss.getSheetByName(CFG.LOG);
    const mh=headers_(m),fh=headers_(f),lh=headers_(l);
    require_(mh,['BARCODE','HASIL SCAN']);require_(fh,['BARCODE','JUMLAH SCAN']);require_(lh,['WAKTU','BARCODE','STATUS','JUMLAH SCAN']);
    const matches=find_(m,mh.BARCODE,barcode);
    if(matches.length>1)return {success:false,duplicateMaster:true,barcode,message:'Barcode muncul lebih dari satu kali di MASTER STOK.'};
    const now=new Date();let result;
    if(matches.length===1){
      const row=matches[0],count=num_(m.getRange(row,mh['HASIL SCAN']).getValue())+1;
      m.getRange(row,mh['HASIL SCAN']).setValue(count);
      const system=mh['STOK SISTEM']?num_(m.getRange(row,mh['STOK SISTEM']).getValue()):null;
      const diff=system===null?null:count-system;
      if(mh.SELISIH&&diff!==null)m.getRange(row,mh.SELISIH).setValue(diff);
      if(mh['TERAKHIR SCAN'])m.getRange(row,mh['TERAKHIR SCAN']).setValue(now);
      result={success:true,status:'MATCH',barcode,partNumber:cell_(m,row,mh['PART NUMBER']),partName:cell_(m,row,mh['NAMA PART']),counted:count,systemStock:system,difference:diff,row,message:'BARCODE COCOK. Jumlah scan bertambah.'};
    }else{
      const fm=find_(f,fh.BARCODE,barcode);
      if(fm.length>1)return {success:false,duplicateFree:true,barcode,message:'Barcode duplikat di STOK BEBAS.'};
      let row,count;
      if(fm.length){row=fm[0];count=num_(f.getRange(row,fh['JUMLAH SCAN']).getValue())+1;f.getRange(row,fh['JUMLAH SCAN']).setValue(count);if(fh['TERAKHIR SCAN'])f.getRange(row,fh['TERAKHIR SCAN']).setValue(now);}
      else{row=Math.max(2,f.getLastRow()+1);count=1;const values=new Array(f.getLastColumn()).fill('');put_(values,fh,'JUMLAH SCAN',count);put_(values,fh,'PERTAMA SCAN',now);put_(values,fh,'TERAKHIR SCAN',now);f.getRange(row,1,1,values.length).setValues([values]);f.getRange(row,fh.BARCODE).setNumberFormat('@').setValue(barcode);}
      result={success:true,status:'FREE',barcode,counted:count,row,message:'Barcode tidak ditemukan. Disimpan di STOK BEBAS.'};
    }
    append_(l,lh,{time:now,barcode,status:result.status,partNumber:result.partNumber||'',partName:result.partName||'',quantity:1,user:Session.getActiveUser().getEmail()||''});
    SpreadsheetApp.flush();return result;
  }catch(err){return {success:false,barcode,message:err.message||'Gagal memproses barcode.'};}
  finally{lock.releaseLock();}
}

function searchStock_(query) {
  const q=String(query||'').trim().toLowerCase();if(!q)return [];
  const ss=getSS_(),m=ss.getSheetByName(CFG.MASTER),f=ss.getSheetByName(CFG.FREE),mh=headers_(m),fh=headers_(f),out=[];
  require_(mh,['BARCODE','PART NUMBER','NAMA PART','STOK SISTEM','HASIL SCAN']);require_(fh,['BARCODE','JUMLAH SCAN']);
  if(m.getLastRow()>1)m.getRange(2,1,m.getLastRow()-1,m.getLastColumn()).getDisplayValues().forEach((r,i)=>{
    const barcode=r[mh.BARCODE-1]||'',pn=r[mh['PART NUMBER']-1]||'',name=r[mh['NAMA PART']-1]||'';
    if(barcode&&(barcode+' '+pn+' '+name).toLowerCase().includes(q)&&out.length<40){
      const stock=num_(r[mh['STOK SISTEM']-1]),count=num_(r[mh['HASIL SCAN']-1]);
      out.push({type:'MASTER',barcode,partNumber:pn,partName:name,systemStock:stock,counted:count,difference:count-stock,row:i+2});
    }
  });
  if(f.getLastRow()>1&&out.length<40)f.getRange(2,1,f.getLastRow()-1,f.getLastColumn()).getDisplayValues().forEach((r,i)=>{
    if(out.length>=40)return;const barcode=r[fh.BARCODE-1]||'';
    if(barcode&&barcode.toLowerCase().includes(q))out.push({type:'FREE',barcode,partNumber:'',partName:'Tidak ditemukan di MASTER STOK',counted:num_(r[fh['JUMLAH SCAN']-1]),row:i+2});
  });
  return out;
}

function recentLogs_() {
  const s=getSS_().getSheetByName(CFG.LOG),h=headers_(s);require_(h,['WAKTU','BARCODE','STATUS','PART NUMBER','NAMA PART','JUMLAH SCAN']);
  const last=s.getLastRow();if(last<2)return [];const start=Math.max(2,last-99);
  return s.getRange(start,1,last-start+1,s.getLastColumn()).getDisplayValues().reverse().map(r=>({time:r[h.WAKTU-1]||'',barcode:r[h.BARCODE-1]||'',status:r[h.STATUS-1]||'',partNumber:r[h['PART NUMBER']-1]||'',partName:r[h['NAMA PART']-1]||'',quantity:r[h['JUMLAH SCAN']-1]||'1'}));
}

function freeStock_() {
  const s=getSS_().getSheetByName(CFG.FREE),h=headers_(s);require_(h,['BARCODE','JUMLAH SCAN']);
  const last=s.getLastRow();if(last<2)return [];const start=Math.max(2,last-99);
  return s.getRange(start,1,last-start+1,s.getLastColumn()).getDisplayValues().reverse().map(r=>({barcode:r[h.BARCODE-1]||'',count:r[h['JUMLAH SCAN']-1]||'0',firstScan:h['PERTAMA SCAN']?r[h['PERTAMA SCAN']-1]:'',lastScan:h['TERAKHIR SCAN']?r[h['TERAKHIR SCAN']-1]:'',note:h.CATATAN?r[h.CATATAN-1]:''})).filter(x=>x.barcode);
}

function responsePage_(obj) {
  const json=JSON.stringify(obj).replace(/</g,'\\u003c').replace(/>/g,'\\u003e').replace(/&/g,'\\u0026');
  const html='<!doctype html><html><head><meta charset="utf-8"></head><body><script>(function(){var r='+json+';try{window.top.postMessage(r,"*");}catch(e){try{window.parent.postMessage(r,"*");}catch(ignore){}}})();</script></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('Stock API').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function getSS_(){const id=PropertiesService.getScriptProperties().getProperty(CFG.SPREADSHEET_ID);if(!id)throw new Error('Spreadsheet belum terhubung. Jalankan setupStockApp() terlebih dahulu.');return SpreadsheetApp.openById(id);}
function ensureSheet_(ss,name,required){let s=ss.getSheetByName(name);if(!s)s=ss.insertSheet(name);const n=Math.max(1,s.getLastColumn()),first=s.getRange(1,1,1,n).getDisplayValues()[0],has=first.some(x=>String(x).trim());if(!has)s.getRange(1,1,1,required.length).setValues([required]);else{const have=new Set(first.map(x=>String(x).trim().toUpperCase()));required.forEach(h=>{if(!have.has(h)){s.getRange(1,s.getLastColumn()+1).setValue(h);have.add(h)}})}return s;}
function headers_(s){if(!s)throw new Error('Sheet tidak ditemukan.');const a=s.getRange(1,1,1,Math.max(1,s.getLastColumn())).getDisplayValues()[0],o={};a.forEach((v,i)=>{const k=String(v||'').trim().toUpperCase();if(k)o[k]=i+1});return o;}
function require_(map,keys){const missing=keys.filter(k=>!map[k]);if(missing.length)throw new Error('Header tidak ditemukan: '+missing.join(', '));}
function find_(s,col,code){if(s.getLastRow()<2)return [];const values=s.getRange(2,col,s.getLastRow()-1,1).getDisplayValues(),out=[];values.forEach((r,i)=>{if(norm_(r[0])===code)out.push(i+2)});return out;}
function norm_(x){return String(x==null?'':x).trim().replace(/\s+/g,'');}
function num_(x){if(typeof x==='number')return Number.isFinite(x)?x:0;const n=Number(String(x==null?'':x).trim().replace(/,/g,'.'));return Number.isFinite(n)?n:0;}
function cell_(s,r,c){return c?s.getRange(r,c).getDisplayValue():'';}
function put_(row,map,key,value){if(map[key])row[map[key]-1]=value;}
function append_(s,map,d){const row=Math.max(2,s.getLastRow()+1),v=new Array(s.getLastColumn()).fill('');put_(v,map,'WAKTU',d.time);put_(v,map,'BARCODE',d.barcode);put_(v,map,'STATUS',d.status);put_(v,map,'PART NUMBER',d.partNumber);put_(v,map,'NAMA PART',d.partName);put_(v,map,'JUMLAH SCAN',d.quantity);put_(v,map,'USER',d.user);s.getRange(row,1,1,v.length).setValues([v]);s.getRange(row,map.BARCODE).setNumberFormat('@').setValue(d.barcode);}
