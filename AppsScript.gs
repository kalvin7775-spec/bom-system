/*************************************************************
 *  BOM 管理系統 — Google Apps Script 後端
 *  綁定於 Google 試算表（工具 → Apps Script）
 *
 *  資料表（沒有會自動建立）：
 *    料號主檔 / BOM主檔 / BOM明細 / 異動紀錄 / 系統 / 使用者 / 庫存異動 / 產品批序號 / 訂單追蹤 / 檢收單
 *    製造命令單 / 工單成套發 / 客戶清單 / 客戶報價訂單 / 客戶異動紀錄
 *    報價單 / 報價單設定 / 產品規格 / 訂單確認書 / 銷售確認單
 *
 *  部署：部署 → 新增部署作業 → 類型「網頁應用程式」
 *        執行身分：我　　存取權：擁有 Google 帳戶的任何人 或 所有人
 *        取得 /exec 網址後填入 index.html 的 API_URL
 *************************************************************/

/* ====== 設定 ====== */
const SHEET_ID = '1bHzcmIVyN8fvIsP9YTc0vRXyMoQEKiDOETTV8QemtEk';   // BOM資料庫 試算表 ID

/* --- 登入系統 --- */
const ADMIN_EMAIL   = 'kalvin7775@gmail.com';   // 用此 Email 註冊會自動成為管理員
const DEFAULT_ROLE  = 'editor';                 // 新註冊者「核准後」的權限：editor 可編輯／viewer 只能看
const DEFAULT_STATUS = 'pending';               // 新註冊者的狀態：pending 需管理員核准才能登入（2026-12-22）
const TOKEN_SECRET  = 'endosemio-bom-2026-change-me';  // 登入憑證簽章金鑰，建議改成別人猜不到的字串
const TOKEN_DAYS    = 30;                       // 登入後幾天內免重新輸入密碼

/* --- 舊共用密碼已於 2026-12-22 停用：所有內容一律要個人帳號登入 --- */
const LEGACY_PW_ENABLED = false;
/* ================== */

const SH = {items:'料號主檔', boms:'BOM主檔', lines:'BOM明細', hist:'異動紀錄', sys:'系統',
            users:'使用者', moves:'庫存異動', serial:'產品批序號', ecr:'文件變更審查',
            pr:'請購單', prReg:'請購單編號', gr:'檢收單', mo:'製造命令單', kit:'工單成套發',
            ship:'出貨單', po:'採購單'};

const HEAD = {
  items:['品號','品名','規格','單位','庫存數量','單位成本','安全庫存','供應商','交期','儲位','MSB','備註'],
  boms :['BOM品號','產品名稱','規格','來源','備註'],
  lines:['BOM品號','項次','階層','品號','品名','規格','用量','單位','備註'],
  /* 明細JSON：刪除單據時，把被刪掉的每一列原樣存起來，日後可查、可還原 */
  hist :['時間','來源','新增','消失','庫存變動','單價變動','其他','操作者','明細JSON'],
  users:['ID','Email','姓名','密碼','角色','狀態','建立時間','最後登入','備註'],
  /* 一張單多列；欄位參考「簡易領料紀錄」，另加單頭欄位方便還原成 Word */
  moves:['單號','日期','類別','倉別','申請部門','異動原因','項次','品號','品名','數量','單位',
         '異動前庫存','異動後庫存','領用人','填表人','備註','單據備註','建立時間'],
  /* 產品批序號記錄表：欄位對齊原本的 Excel「產品批序號記錄表」 */
  serial:['項次','日期','產品名稱','數量','批號/序號','執行者','確認者','用途','備註1','型號'],
  /* 文件/工程變更審查表 QA-2-01-01-A：前面是給人看的欄位，最後一欄存完整內容供還原 Word */
  ecr:['編號','日期','文件/工程名稱','文件/工程編號','版本','變更性質','製作單位','修訂單位',
       '製作人','變更理由','評估異常項目','變更內容','備註','簽核單位','填表人','建立時間','資料JSON'],
  /* 請購單 MR-2-06-02-A：一張單一列，最後一欄存完整品項供還原 Word */
  pr:['請購單號','請購日期','請購單別','請購部門','請購人員','請購幣別','營業稅率','備註',
      '項數','數量合計','單位','金額合計(未稅)','品項摘要','總經理','採購承辦人','主管','請購人',
      '填表人','建立時間','資料JSON'],
  /* 請購單編號總表：沿用原本 Excel「請購單編號」的欄位，存系統上線前已用掉的單號 */
  prReg:['請購單號','廠商','請購人','專案代碼','轉採購單號','備註'],
  /* 檢收單 PP-2-03-01-A：一張單一列，最後一欄存完整品項供還原 Word／PDF */
  gr:['檢收單號','進料日期','廠商','類別','採購單號','登帳日期','項數','進料量合計','入庫量合計',
      '判定','品項摘要','行政管理部','品管檢驗員','製造部','填表人','建立時間','資料JSON'],
  /* 製造命令單 BU-2-01-04-A：一張單一列 */
  mo:['製令單號','開單日','料號','品名','型號','數量','序號','訂單單號','交期','客戶訂單號','客戶編號',
      '備註','嘜頭','總經理','製造部','營運銷售部','填表人','建立時間','資料JSON'],
  /* 工單成套發 PP-2-01-02-A：一張單一列；確認扣帳時另開一張「領料」庫存異動單（領料單號） */
  kit:['發料單號','製令單號','製造部門','扣帳日期','作業序','扣帳否','生產料號','生產品名','生產數量',
       '項數','品項摘要','領料單號','製表','核准','領料','製造','備註','填表人','建立時間',
       '確認人','確認時間','資料JSON'],
  /* 出貨單 PP-2-03-03-A：一張單一列，最後一欄存完整內容供還原 Word／PDF；送出時開「領料」單扣庫存（領料單號） */
  ship:['出貨單號','出貨日期','項數','訂單號碼','品號','製令單號','箱數合計','總數量合計','品項摘要','領料單號',
        'S/O','航次','船名','貨櫃','報關行','船公司','貨運行',
        '行政管理部主管','製造部倉庫管理人員','營運銷售部主管','營運銷售部承辦人','填表人','建立時間','資料JSON'],
  /* 採購單 MR-2-06-04-B：一張單一列，最後一欄存完整內容供還原 Excel／PDF */
  po:['採購單號','採購日期','採購單別','請購單號','廠商代號','廠商全名','交易幣別','課稅別','營業稅率',
      '付款條件','項數','數量合計','採購金額','稅額','金額合計','品項摘要','請購人員','採購承辦人',
      '填表人','建立時間','資料JSON']
};

/* 角色權限：admin 全部；editor 可讀可寫；viewer 只能讀 */
const ROLES = {admin:'管理員', editor:'編輯', viewer:'唯讀'};
function canWrite(role){ return role === 'admin' || role === 'editor'; }
function isAdmin(role){ return role === 'admin'; }

var _SS = null, _SH = {}, _SYS = null;
function ss(){
  if(!_SS) _SS = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  return _SS;
}

/* 首次使用：在編輯器選這個函式按「執行」，建立所有工作表並完成授權 */
function setup(){
  ['items','boms','lines','hist','sys','users','moves','serial','ecr','pr','prReg','gr'].forEach(sheet);
  if(String(sysGet('rev',''))==='') { sysSet('rev', 0); sysFlush(); }
  const s = ss();
  const d = s.getSheetByName('工作表1');
  if(d && s.getSheets().length > 1 && d.getLastRow() === 0) s.deleteSheet(d);
  Logger.log('已建立工作表：' + s.getSheets().map(function(x){return x.getName();}).join(', '));
  return '完成';
}

function sheet(key){
  if(_SH[key]) return _SH[key];
  const s = ss();
  let sh = s.getSheetByName(SH[key]);
  if(!sh){
    sh = s.insertSheet(SH[key]);
    if(HEAD[key]){
      sh.getRange(1,1,1,HEAD[key].length).setValues([HEAD[key]])
        .setFontWeight('bold').setBackground('#eef2f7');
      sh.setFrozenRows(1);
    }
  }
  if(HEAD[key] && sh.getLastRow()===0){
    sh.getRange(1,1,1,HEAD[key].length).setValues([HEAD[key]])
      .setFontWeight('bold').setBackground('#eef2f7');
    sh.setFrozenRows(1);
  } else if(HEAD[key]){
    /* 舊表比新版少欄位（例如後來才加的「明細JSON」）→ 自動把缺的表頭補上 */
    const have = sh.getLastColumn(), need = HEAD[key].length;
    if(have > 0 && have < need){
      sh.getRange(1, have+1, 1, need-have).setValues([HEAD[key].slice(have)])
        .setFontWeight('bold').setBackground('#eef2f7');
    }
  }
  _SH[key] = sh;
  return sh;
}

function rows(key){
  const sh = sheet(key);
  const last = sh.getLastRow(), lastC = sh.getLastColumn();
  if(last < 2) return [];
  const vals = sh.getRange(2,1,last-1,lastC).getValues();
  const head = sh.getRange(1,1,1,lastC).getValues()[0].map(String);
  return vals.map(r=>{ const o={}; head.forEach((h,i)=>o[h]=r[i]); return o; })
             .filter(o=>String(o[head[0]]||'').trim()!=='');
}

function writeRows(key, arr){
  const sh = sheet(key), head = HEAD[key];
  const last = sh.getLastRow();
  if(last > 1) sh.getRange(2,1,last-1,sh.getLastColumn()).clearContent();
  if(!arr.length) return;
  const data = arr.map(o=>head.map(h=>{ const v=o[h]; return (v===null||v===undefined)?'':v; }));
  sh.getRange(2,1,data.length,head.length).setValues(data);
}

/* ---------- 系統設定（rev / settings）：整張表一次讀寫，避免逐格往返 ---------- */
function sysLoad(){
  if(_SYS) return _SYS;
  const sh = sheet('sys');
  const last = sh.getLastRow();
  _SYS = {keys:[], map:{}};
  if(last >= 1){
    const vals = sh.getRange(1,1,last,2).getValues();
    for(let i=0;i<vals.length;i++){
      const k = String(vals[i][0]||'');
      if(!k) continue;
      _SYS.keys.push(k);
      _SYS.map[k] = vals[i][1];
    }
  }
  return _SYS;
}
function sysGet(k, dflt){
  const c = sysLoad();
  return (k in c.map) ? c.map[k] : dflt;
}
function sysSet(k, v){
  const c = sysLoad();
  if(!(k in c.map)) c.keys.push(k);
  c.map[k] = v;
  c.dirty = true;
}
function sysFlush(){
  const c = _SYS;
  if(!c || !c.dirty) return;
  const sh = sheet('sys');
  const data = c.keys.map(function(k){ return [k, c.map[k]]; });
  if(data.length){
    /* updatedAt / serialAt 這類時間鍵值先設成純文字，避免被當成日期換算 */
    c.keys.forEach(function(k, i){
      if(/At$/.test(String(k))) sh.getRange(i+1, 2).setNumberFormat('@');
    });
    sh.getRange(1,1,data.length,2).setValues(data);
  }
  c.dirty = false;
}

/* ---------- 一次性維護：把既有的時間欄改成純文字，並校正被時區位移的紀錄 ----------
   在編輯器選這個函式按「執行」跑一次即可，之後不需要再跑。                     */
function fixTimestamps(){
  const out = [];

  /* 異動紀錄：以畫面上看到的值為準寫回成文字 */
  const sh = sheet('hist');
  const last = sh.getLastRow();
  if(last >= 2){
    const rng  = sh.getRange(2, 1, last-1, 1);
    const disp = rng.getDisplayValues();
    rng.setNumberFormat('@');
    rng.setValues(disp);
    out.push('異動紀錄 ' + (last-1) + ' 列已轉為文字');

    /* 2026/08/07 13:59:48 那筆資料庫上傳，先前被累積位移到 08/09，改回正確時間 */
    const src = sh.getRange(2, 2, last-1, 1).getDisplayValues();
    for(let i=0;i<src.length;i++){
      if(String(src[i][0]).indexOf('BOM資料庫_20260805') >= 0){
        sh.getRange(i+2, 1).setNumberFormat('@').setValue('2026/08/07 13:59:48');
        out.push('已校正第 ' + (i+2) + ' 列為 2026/08/07 13:59:48');
      }
    }
  }

  /* 系統表：updatedAt / serialAt */
  const sy = sheet('sys');
  const n  = sy.getLastRow();
  if(n >= 1){
    const keys = sy.getRange(1, 1, n, 1).getValues();
    const disp = sy.getRange(1, 2, n, 1).getDisplayValues();
    for(let i=0;i<n;i++){
      if(/At$/.test(String(keys[i][0]))){
        sy.getRange(i+1, 2).setNumberFormat('@').setValue(disp[i][0]);
        out.push('系統.' + keys[i][0] + ' → ' + disp[i][0]);
      }
    }
  }
  SpreadsheetApp.flush();
  _SYS = null;
  throw new Error('FIXED ' + out.join(' ｜ '));   /* 借用錯誤訊息把結果顯示在執行記錄 */
}

/* ---------- 讀取整份資料 ---------- */
function loadItemsData_(){
  return {ok:true, rev:Number(sysGet('rev',0))||0,
    items: rows('items').map(function(r){
      return {code:String(r['品號']||'').trim(), name:String(r['品名']||''),
              spec:String(r['規格']||''), unit:String(r['單位']||''),
              supplier:String(r['供應商']||''), cost:numOrNull(r['單位成本']),
              stock:numOrNull(r['庫存數量'])};
    }).filter(function(x){ return x.code; })};
}

function readState(){
  const items = rows('items').map(r=>({
    code:String(r['品號']).trim(), name:String(r['品名']||''), spec:String(r['規格']||''),
    unit:String(r['單位']||'pcs'), stock:num(r['庫存數量']), cost:numOrNull(r['單位成本']),
    safety:numOrNull(r['安全庫存']), supplier:String(r['供應商']||''), lead:String(r['交期']||''),
    loc:String(r['儲位']||''), msb:String(r['MSB']||''), note:String(r['備註']||'')
  }));
  const meta = {};
  rows('boms').forEach(r=>{
    const c = String(r['BOM品號']).trim();
    meta[c] = {name:String(r['產品名稱']||''), spec:String(r['規格']||''),
               source:String(r['來源']||''), note:String(r['備註']||'')};
  });
  const grp = {}, order = [];
  rows('lines').forEach((r,i)=>{
    const bc = String(r['BOM品號']).trim(), code = String(r['品號']).trim();
    if(!bc || !code) return;
    if(!grp[bc]){ grp[bc]=[]; order.push(bc); }
    grp[bc].push({_seq: r['項次']===''?i:num(r['項次']),
      level: Math.max(1, num(r['階層'])||1), code:code,
      name:String(r['品名']||''), spec:String(r['規格']||''),
      qty: r['用量']===''?1:num(r['用量']), unit:String(r['單位']||'pcs'),
      note:String(r['備註']||'')});
  });
  Object.keys(meta).forEach(c=>{ if(order.indexOf(c)<0){ order.push(c); grp[c]=grp[c]||[]; } });
  const boms = order.map(bc=>{
    const ls = grp[bc].sort((a,b)=>a._seq-b._seq).map(function(x){
      return {level:x.level, code:x.code, name:x.name, spec:x.spec, qty:x.qty, unit:x.unit, note:x.note};
    });
    const m = meta[bc] || {};
    return {id:bc, code:bc, name:m.name||'', spec:m.spec||'', source:m.source||'', note:m.note||'', lines:ls};
  });
  const history = rows('hist').map(r=>({
    ts:fmtTS(r['時間']), file:String(r['來源']||''),
    sum:{added:num(r['新增']), removed:num(r['消失']), stock:num(r['庫存變動']),
         cost:num(r['單價變動']), other:num(r['其他'])},
    by:String(r['操作者']||''),
    voided:(function(){ try{ const t=String(r['明細JSON']||'').trim();
      return t ? JSON.parse(t) : null; }catch(e){ return null; } })(),
    diff:{added:[],removed:[],stock:[],cost:[],other:[],
         sum:{added:num(r['新增']),removed:num(r['消失']),stock:num(r['庫存變動']),
              cost:num(r['單價變動']),other:num(r['其他'])}}
  }));
  let settings = {purchaseStop:true};
  try{ const s = sysGet('settings',''); if(s) settings = JSON.parse(s); }catch(e){}
  return {
    staff: readStaff(),
    moves: readMoves(),
    prPrices: prPriceLog(),
    prOther: prOtherLog(),
    rev: Number(sysGet('rev',0)) || 0,
    updatedAt: fmtTS(sysGet('updatedAt','')),
    updatedBy: String(sysGet('updatedBy','')),
    items: items, boms: boms, history: history, settings: settings
  };
}

function num(v){ const n = parseFloat(v); return isNaN(n) ? 0 : n; }

/* ---------- 時間欄一律以「純文字」存放 ----------
   若讓試算表把 "2026/08/31 16:50:38" 自動轉成日期值，讀回時會再做一次時區換算；
   只要試算表與指令碼的時區設定有落差，每存一次就會位移數小時，而且會累積。
   把儲存格格式設成 @（純文字）後，寫進去什麼、讀回來就是什麼。          */
function markTextCol(sh, row, col, nRows){
  if(nRows > 0) sh.getRange(row, col, nRows, 1).setNumberFormat('@');
}
/* 試算表可能把時間字串自動轉成日期物件，讀回時統一格式化 */
function fmtTS(v){
  if(v instanceof Date) return Utilities.formatDate(v,'Asia/Taipei','yyyy/MM/dd HH:mm:ss');
  return String(v===null||v===undefined?'':v);
}
/* 日期欄只要日期；試算表若把字串轉成日期值，讀回時去掉被補上的 00:00:00 */
function fmtDate(v){
  if(v instanceof Date) return Utilities.formatDate(v,'Asia/Taipei','yyyy/MM/dd');
  const s = String(v===null||v===undefined?'':v).trim();
  const m = s.match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/);
  return m ? (m[1]+'/'+('0'+m[2]).slice(-2)+'/'+('0'+m[3]).slice(-2)) : s;
}
function numOrNull(v){
  if(v===''||v===null||v===undefined) return null;
  const n = parseFloat(v); return isNaN(n) ? null : n;
}

/* ---------- 寫入整份資料 ---------- */
function writeState(st, who){
  /* 安全檢查：資料異常時直接拒絕，避免把整份資料清空 */
  if(!st || !Array.isArray(st.items) || !Array.isArray(st.boms))
    throw new Error('資料格式不正確，未寫入');
  const curItems = rows('items').length;
  if(st.items.length === 0 && curItems > 0)
    throw new Error('收到 0 筆料號但雲端現有 ' + curItems + ' 筆，已拒絕寫入（避免誤清空）');
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    writeRows('items', (st.items||[]).map(i=>({
      '品號':i.code, '品名':i.name||'', '規格':i.spec||'', '單位':i.unit||'pcs',
      '庫存數量':i.stock==null?0:i.stock, '單位成本':i.cost==null?'':i.cost,
      '安全庫存':i.safety==null?'':i.safety, '供應商':i.supplier||'', '交期':i.lead||'',
      '儲位':i.loc||'', 'MSB':i.msb||'', '備註':i.note||''
    })));
    writeRows('boms', (st.boms||[]).map(b=>({
      'BOM品號':b.code, '產品名稱':b.name||'', '規格':b.spec||'',
      '來源':b.source||'', '備註':b.note||''
    })));
    const lines = [];
    (st.boms||[]).forEach(b=>{
      (b.lines||[]).forEach((l,i)=>lines.push({
        'BOM品號':b.code, '項次':i+1, '階層':l.level, '品號':l.code,
        '品名':l.name||'', '規格':l.spec||'', '用量':l.qty, '單位':l.unit||'pcs', '備註':l.note||''
      }));
    });
    writeRows('lines', lines);
    const hist200 = (st.history||[]).slice(0,200);
    markTextCol(sheet('hist'), 2, 1, hist200.length);   /* 時間欄 */
    writeRows('hist', hist200.map(h=>({
      '時間':h.ts||'', '來源':h.file||'', '新增':(h.sum&&h.sum.added)||0,
      '消失':(h.sum&&h.sum.removed)||0, '庫存變動':(h.sum&&h.sum.stock)||0,
      '單價變動':(h.sum&&h.sum.cost)||0, '其他':(h.sum&&h.sum.other)||0, '操作者':h.by||'',
      '明細JSON':(function(){ try{ return h.voided ? JSON.stringify(h.voided) : ''; }
                              catch(e){ return ''; } })()
    })));
    if(st.settings) sysSet('settings', JSON.stringify(st.settings));
    const rev = (Number(sysGet('rev',0))||0) + 1;
    sysSet('rev', rev);
    sysSet('updatedAt', Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd HH:mm:ss'));
    sysSet('updatedBy', who||'');
    sysFlush();
    SpreadsheetApp.flush();
    return rev;
  } finally { lock.releaseLock(); }
}

/* ============================================================
   產品批序號記錄表（serial.html 使用）
   讀寫整張表；版本號存在「系統」表的 serialRev，與 BOM 的 rev 互不干擾
   ============================================================ */
/* 批序號有些列沒填「項次」，不能沿用 rows() 以第一欄判斷有無資料，
   改以「批號/序號」或「產品名稱」有值為準，避免整列被濾掉 */
/* 標題列可能是舊版（少「型號」欄），補齊後再讀寫 */
function ensureSerialHead(){
  const sh = sheet('serial'), head = HEAD.serial;
  const lastC = sh.getLastColumn();
  const cur = lastC ? sh.getRange(1,1,1,lastC).getValues()[0].map(String) : [];
  let same = cur.length >= head.length;
  if(same){ for(let i=0;i<head.length;i++){ if(cur[i] !== head[i]){ same = false; break; } } }
  if(!same){
    sh.getRange(1,1,1,head.length).setValues([head])
      .setFontWeight('bold').setBackground('#eef2f7');
    sh.setFrozenRows(1);
  }
  return sh;
}

function serialRows(){
  const sh = ensureSerialHead();
  const last = sh.getLastRow(), lastC = sh.getLastColumn();
  if(last < 2) return [];
  const head = sh.getRange(1,1,1,lastC).getValues()[0].map(String);
  const vals = sh.getRange(2,1,last-1,lastC).getValues();
  return vals.map(function(r){
      const o = {}; head.forEach(function(h,i){ o[h] = r[i]; }); return o;
    }).filter(function(o){
      return String(o['批號/序號']||'').trim() !== '' ||
             String(o['產品名稱']||'').trim() !== '';
    });
}

function readSerial(){
  const list = serialRows().map(function(r){
    return {no:  r['項次']===''||r['項次']===null ? '' : r['項次'],
            date:    fmtCell(r['日期']),
            product: String(r['產品名稱']||''),
            qty: r['數量']===''||r['數量']===null ? '' : r['數量'],
            sn:      String(r['批號/序號']||''),
            doer:    String(r['執行者']||''),
            checker: String(r['確認者']||''),
            use:     String(r['用途']||''),
            note:    String(r['備註1']||''),
            model:   String(r['型號']||'')};
  });
  return {ok:true, records:list,
          factories: readSerialFacs(),
          rev: Number(sysGet('serialRev',0))||0,
          updatedAt: fmtTS(sysGet('serialAt','')),
          updatedBy: String(sysGet('serialBy',''))};
}

/* 代工廠編碼（批序號第 1 碼）：存在「系統」表的 serialFactories，整包 JSON。
   A＝廠內自製為出廠預設，沒設定過就給這三筆。 */
function readSerialFacs(){
  var facs = [];
  try{
    var t = String(sysGet('serialFactories','')).trim();
    if(t) facs = JSON.parse(t);
  }catch(e){ facs = []; }
  if(!Array.isArray(facs) || !facs.length)
    facs = [{code:'A', name:'廠內自製', note:'安德斯廠內生產', on:true},
            {code:'P', name:'啟鑫',     note:'',             on:true},
            {code:'T', name:'大量',     note:'',             on:true}];
  return facs;
}
function writeSerialFacs(facs){
  if(!Array.isArray(facs) || !facs.length) return false;
  var clean = [];
  for(var i=0;i<facs.length && clean.length<200;i++){
    var f = facs[i] || {};
    var c = String(f.code||'').trim().toUpperCase();
    if(!/^[A-Z]$/.test(c)) continue;
    if(clean.some(function(x){ return x.code===c; })) continue;
    clean.push({code:c, name:String(f.name||''), note:String(f.note||''), on:f.on!==false});
  }
  if(!clean.length) return false;
  sysSet('serialFactories', JSON.stringify(clean));
  return true;
}

/* 日期欄可能被試算表轉成日期物件，也可能是 20240513 / 202406 這種數字，統一轉字串 */
function fmtCell(v){
  if(v instanceof Date) return Utilities.formatDate(v,'Asia/Taipei','yyyy/MM/dd');
  if(typeof v === 'number') return String(Math.round(v));
  return String(v===null||v===undefined?'':v);
}

function writeSerial(list, who, facs){
  if(!Array.isArray(list)) throw new Error('資料格式不正確，未寫入');
  const cur = serialRows().length;
  if(list.length === 0 && cur > 0)
    throw new Error('收到 0 筆批序號但雲端現有 ' + cur + ' 筆，已拒絕寫入（避免誤清空）');
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    ensureSerialHead();
    writeRows('serial', list.map(function(r){
      return {'項次': r.no===undefined||r.no===null?'':r.no,
              '日期': r.date||'',
              '產品名稱': r.product||'',
              '數量': r.qty===undefined||r.qty===null?'':r.qty,
              '批號/序號': r.sn||'',
              '執行者': r.doer||'',
              '確認者': r.checker||'',
              '用途': r.use||'',
              '備註1': r.note||'',
              '型號': r.model||''};
    }));
    /* 日期欄一律當文字，避免 202406 被試算表當成數字或日期 */
    const sh = sheet('serial');
    if(list.length) sh.getRange(2,2,list.length,1).setNumberFormat('@');
    if(facs) writeSerialFacs(facs);
    const rev = (Number(sysGet('serialRev',0))||0) + 1;
    sysSet('serialRev', rev);
    sysSet('serialAt', Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd HH:mm:ss'));
    sysSet('serialBy', who||'');
    sysFlush();
    SpreadsheetApp.flush();
    return rev;
  } finally { lock.releaseLock(); }
}

/* ============================================================
   庫存異動（入庫／領料／退料單）
   單號規則：PP + 西元年後2碼 + 月2碼 + 流水3碼，例 PP2608001
   ============================================================ */
const MOVE_TYPES = ['入庫','領料','退料'];
const MOVE_LIMIT = 3000;        /* 回傳給前端的最近筆數上限 */
const DEPTS      = ['製造部','業務部','研發部','品保部','管理部'];

/* ---------- 人員部門對照（依「領料單系統規範」第二節與工作流程指令的暱稱補充表） ---------- */
const STAFF_DEFAULT = [
  {name:'方信堯', alias:'金剛', dept:'製造部'},
  {name:'李芷羚', alias:'芷羚', dept:'製造部'},
  {name:'林力',   alias:'林力', dept:'製造部'},
  {name:'睿豪',   alias:'睿豪', dept:'製造部'},
  {name:'陳佳葳', alias:'佳葳', dept:'業務部'},
  {name:'羿伶',   alias:'羿伶', dept:'業務部'},
  {name:'陳匡佑', alias:'YOYO', dept:'研發部'},
  {name:'謝嘉元', alias:'嘉元', dept:'研發部'},
  {name:'承儀',   alias:'承儀', dept:'研發部'}
];
function readStaff(){
  try{ const s = sysGet('staff','');
       if(s){ const a = JSON.parse(s); if(Array.isArray(a)) return a; } }catch(e){}
  return STAFF_DEFAULT;
}
function acSetStaff(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以維護人員部門對照表'};
  const list = p && p.staff;
  if(!Array.isArray(list)) return {error:'資料格式不正確'};
  const clean = [];
  for(let i=0;i<list.length;i++){
    const n = String(list[i].name||'').trim();
    const d = String(list[i].dept||'').trim();
    if(!n) continue;
    if(DEPTS.indexOf(d) < 0) return {error:'「'+n+'」的部門不在允許清單中：'+DEPTS.join('／')};
    clean.push({name:n, alias:String(list[i].alias||'').trim(), dept:d});
  }
  sysSet('staff', JSON.stringify(clean));
  sysSet('updatedAt', nowTS());
  sysSet('updatedBy', (auth.name||'') + '（更新部門對照表）');
  sysFlush(); SpreadsheetApp.flush();
  return {ok:true, staff:clean};
}

/* 入庫與退料加庫存，領料扣庫存 */
function moveSign(type){ return type === '領料' ? -1 : 1; }

function readMoves(){
  const all = rows('moves');
  const use = all.length > MOVE_LIMIT ? all.slice(all.length - MOVE_LIMIT) : all;
  return use.map(function(r){
    return {no:String(r['單號']||''), date:fmtDate(r['日期']), type:String(r['類別']||''),
      house:String(r['倉別']||''), dept:String(r['申請部門']||''), reason:String(r['異動原因']||''),
      seq:num(r['項次']), code:String(r['品號']||''), name:String(r['品名']||''),
      qty:num(r['數量']), unit:String(r['單位']||'pcs'),
      before:num(r['異動前庫存']), after:num(r['異動後庫存']),
      taker:String(r['領用人']||''), by:String(r['填表人']||''),
      note:String(r['備註']||''), memo:String(r['單據備註']||''), at:fmtTS(r['建立時間'])};
  });
}

/* 送出一張單：配單號 → 加減庫存 → 逐列寫入庫存異動 */
function postOrder(auth, p, opt){
  opt = opt || {};
  if(!canWrite(auth.role))
    return {error: auth.legacy ? '共用密碼為唯讀模式，無法送出單據。'
                              : '你的權限為「唯讀」，無法送出單據。', denied:true};
  let o = (p && p.order) || {};
  if(MOVE_TYPES.indexOf(o.type) < 0) return {error:'類別必須是入庫／領料／退料'};
  const lines = (o.lines || []).filter(function(l){
    return String(l.code||'').trim() !== '' && Number(l.qty) > 0; });
  if(!lines.length) return {error:'單據沒有有效明細（品號與數量都要填）'};
  /* 規範：一張單最多 24 個品項（Word 模板固定 24 列，不可多頁） */
  const maxLines = opt.maxLines || 24;      /* 工單成套發一張可能超過 24 項，由 confirmKit 放寬 */
  if(lines.length > maxLines)
    return {error:'一張單最多 '+maxLines+' 個品項，目前 '+lines.length+' 項，請拆成多張單'};
  if(!String(o.reason||'').trim()) return {error:'「異動原因」必填，會印在 Word 單的表頭'};
  /* 申請部門沒填就依填表人查人員部門對照表 */
  let dept = String(o.dept||'').trim();
  if(!dept){
    const me = readStaff().find(function(s){
      return s.name === auth.name || s.alias === auth.name; });
    dept = me ? me.dept : '';
  }
  if(!dept) return {error:'找不到「'+(auth.name||'')+'」的申請部門，請先在「使用者管理 → 人員部門對照表」補上'};
  o = Object.assign({}, o, {dept:dept});

  /* opt.locked：呼叫端（工單成套發）已經拿到鎖，這裡就不再鎖一次 */
  const lock = opt.locked ? null : LockService.getScriptLock();
  if(lock) lock.waitLock(25000);
  try{
    /* --- 取單號 --- */
    /* 單據日期一律以送出當下的伺服器時間為準；
       草稿存在瀏覽器裡，隔幾天再送出時舊日期會跟著送過來，之前就是這樣跑掉的 */
    const valid = new Date();
    const pfx = 'PP' + Utilities.formatDate(valid,'Asia/Taipei','yyMM');
    let max = 0;
    rows('moves').forEach(function(r){
      const m = String(r['單號']||'').match(/^PP(\d{4})(\d{3})$/);
      if(m && ('PP'+m[1]) === pfx) max = Math.max(max, parseInt(m[2],10));
    });
    /* 已刪除的單號不再重複配發，免得同一個號碼出現兩份不同的 Word 單 */
    String(sysGet('voidNos','')).split(',').forEach(function(x){
      const m = String(x||'').trim().match(/^PP(\d{4})(\d{3})$/);
      if(m && ('PP'+m[1]) === pfx) max = Math.max(max, parseInt(m[2],10));
    });
    const no = pfx + String(max+1).padStart(3,'0');
    const dateStr = Utilities.formatDate(valid,'Asia/Taipei','yyyy/MM/dd');

    /* --- 讀料號主檔，準備改庫存 --- */
    const ish = sheet('items');
    const last = ish.getLastRow();
    if(last < 2) return {error:'料號主檔沒有資料，無法異動'};
    const head = ish.getRange(1,1,1,ish.getLastColumn()).getValues()[0].map(String);
    const cCode = head.indexOf('品號'), cStock = head.indexOf('庫存數量'),
          cName = head.indexOf('品名'), cUnit = head.indexOf('單位');
    if(cCode < 0 || cStock < 0) return {error:'料號主檔缺少「品號」或「庫存數量」欄'};
    const body = ish.getRange(2,1,last-1,head.length).getValues();
    const idx = {};
    for(let i=0;i<body.length;i++){
      const c = String(body[i][cCode]).trim();
      if(c && !(c in idx)) idx[c] = i;
    }
    const missing = [];
    lines.forEach(function(l){ if(!(String(l.code).trim() in idx)) missing.push(l.code); });
    if(missing.length) return {error:'下列品號不在料號主檔，請先建檔：' + missing.join('、')};

    /* --- 逐列算庫存並組出要寫的資料 --- */
    const sign = moveSign(o.type);
    const now  = nowTS();
    const out  = [], touched = {};
    lines.forEach(function(l,i){
      const code = String(l.code).trim(), r = idx[code];
      const before = touched[code] !== undefined ? touched[code] : num(body[r][cStock]);
      const after  = before + sign * Number(l.qty);
      touched[code] = after;
      out.push([no, dateStr, o.type, o.house||'', o.dept||'製造部', o.reason||'',
                i+1, code, (cName>=0?String(body[r][cName]):(l.name||'')),
                Number(l.qty), (l.unit || (cUnit>=0?String(body[r][cUnit]):'') || 'pcs'),
                before, after, o.taker||'', auth.name||o.by||'', l.note||'', o.memo||'', now]);
    });
    /* --- 寫回庫存 --- */
    Object.keys(touched).forEach(function(code){
      ish.getRange(idx[code]+2, cStock+1).setValue(touched[code]);
    });
    /* --- 附加到庫存異動 --- */
    const msh = sheet('moves');
    const at0 = msh.getLastRow()+1;
    markTextCol(msh, at0, HEAD.moves.indexOf('日期')+1,   out.length);
    markTextCol(msh, at0, HEAD.moves.indexOf('建立時間')+1, out.length);
    msh.getRange(at0, 1, out.length, HEAD.moves.length).setValues(out);

    const rev = (Number(sysGet('rev',0))||0) + 1;
    sysSet('rev', rev);
    sysSet('updatedAt', now);
    sysSet('updatedBy', (auth.name||'') + '（' + o.type + ' ' + no + '）');
    sysFlush();
    SpreadsheetApp.flush();
    /* 一併把寫進去的明細回傳（欄位順序同 HEAD.moves），
       前端可以直接接到畫面上，省掉送出後那次整份重讀 */
    const wrote = out.map(function(r){
      return {no:r[0], date:r[1], type:r[2], house:r[3], dept:r[4], reason:r[5], seq:r[6],
              code:r[7], name:r[8], qty:r[9], unit:r[10], before:r[11], after:r[12],
              taker:r[13], by:r[14], note:r[15], memo:r[16], at:r[17]};
    });
    return {ok:true, no:no, rev:rev, date:dateStr, moves:wrote,
            updatedAt:String(sysGet('updatedAt','')), updatedBy:String(sysGet('updatedBy','')),
            stock: Object.keys(touched).map(function(c){ return {code:c, stock:touched[c]}; })};
  } finally { if(lock) lock.releaseLock(); }
}

/* 刪除一張已送出的單（僅管理員）：回沖庫存 → 移除該單在「庫存異動」的所有列 */
function voidOrder(auth, p, opt){
  opt = opt || {};
  if(!isAdmin(auth.role))
    return {error:'只有管理員可以刪除已送出的單據。', denied:true};
  const no  = String((p && p.no)  || '').trim();
  const why = String((p && p.why) || '').trim();
  if(!no) return {error:'沒有指定要刪除的單號'};

  /* opt.locked：呼叫端（工單成套發）已經拿到鎖，這裡就不再鎖一次 */
  const lock = opt.locked ? null : LockService.getScriptLock();
  if(lock) lock.waitLock(25000);
  try{
    const msh  = sheet('moves');
    const last = msh.getLastRow(), lastC = msh.getLastColumn();
    if(last < 2) return {error:'「庫存異動」還沒有任何紀錄'};
    const head  = msh.getRange(1,1,1,lastC).getValues()[0].map(String);
    const cNo   = head.indexOf('單號'), cType = head.indexOf('類別'),
          cCode = head.indexOf('品號'), cQty  = head.indexOf('數量');
    if(cNo<0 || cType<0 || cCode<0 || cQty<0)
      return {error:'「庫存異動」缺少 單號／類別／品號／數量 欄位'};
    const body = msh.getRange(2,1,last-1,lastC).getValues();
    const hit  = [];                       /* body 的列索引（0 起算） */
    for(let i=0;i<body.length;i++)
      if(String(body[i][cNo]).trim() === no) hit.push(i);
    if(!hit.length)
      return {error:'找不到單號 '+no+'，可能已經被別人刪掉了，請按 ↻ 重新讀取雲端'};

    /* --- 回沖庫存：領料把數量加回來，入庫／退料則扣回去 --- */
    const ish   = sheet('items');
    const iLast = ish.getLastRow();
    if(iLast < 2) return {error:'料號主檔沒有資料，無法回沖庫存'};
    const iHead  = ish.getRange(1,1,1,ish.getLastColumn()).getValues()[0].map(String);
    const kCode  = iHead.indexOf('品號'), kStock = iHead.indexOf('庫存數量');
    if(kCode<0 || kStock<0) return {error:'料號主檔缺少「品號」或「庫存數量」欄'};
    const iBody = ish.getRange(2,1,iLast-1,iHead.length).getValues();
    const idx = {};
    for(let i=0;i<iBody.length;i++){
      const c = String(iBody[i][kCode]).trim();
      if(c && !(c in idx)) idx[c] = i;
    }
    const touched = {}, missing = [];
    hit.forEach(function(i){
      const code = String(body[i][cCode]).trim();
      const sign = moveSign(String(body[i][cType]));
      if(!(code in idx)){ if(missing.indexOf(code)<0) missing.push(code); return; }
      const r   = idx[code];
      const cur = (touched[code] !== undefined) ? touched[code] : num(iBody[r][kStock]);
      touched[code] = cur - sign * num(body[i][cQty]);
    });
    Object.keys(touched).forEach(function(code){
      ish.getRange(idx[code]+2, kStock+1).setValue(touched[code]);
    });

    /* --- 刪掉之前，先把整張單的明細原樣留一份，寫進「異動紀錄」的「明細JSON」 --- */
    const snapRows = hit.map(function(i){
      const o = {};
      head.forEach(function(h,k){
        const v = body[i][k];
        o[h] = (v instanceof Date)
          ? Utilities.formatDate(v,'Asia/Taipei','yyyy/MM/dd HH:mm:ss')
          : ((v===null||v===undefined) ? '' : v);
      });
      return o;
    });
    let snapJson = '';
    try{
      snapJson = JSON.stringify({no:no, why:why, at:nowTS(), by:(auth.name||''),
        restored: Object.keys(touched).map(function(c){return {code:c, stock:touched[c]};}),
        rows: snapRows});
      /* 試算表單一儲存格上限 5 萬字，太長就只留摘要，免得整筆寫不進去 */
      if(snapJson.length > 45000)
        snapJson = JSON.stringify({no:no, why:why, at:nowTS(), by:(auth.name||''),
          truncated:true, count:snapRows.length});
    }catch(e){ snapJson = ''; }

    /* --- 由下往上刪列，索引才不會位移 --- */
    for(let k=hit.length-1;k>=0;k--) msh.deleteRow(hit[k]+2);

    /* --- 記下作廢的單號並寫入異動紀錄 --- */
    const used = String(sysGet('voidNos','')).split(',')
                   .map(function(x){return String(x).trim();}).filter(function(x){return x;});
    if(used.indexOf(no) < 0) used.push(no);
    sysSet('voidNos', used.slice(-800).join(','));

    const now = nowTS();
    sheet('hist').appendRow([now, '刪除庫存異動單 '+no+(why?'（'+why+'）':''),
      0, hit.length, Object.keys(touched).length, 0, 0, auth.name||'', snapJson]);

    const rev = (Number(sysGet('rev',0))||0) + 1;
    sysSet('rev', rev);
    sysSet('updatedAt', now);
    sysSet('updatedBy', (auth.name||'') + '（刪除單據 ' + no + '）');
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, rev:rev, removed:hit.length, missing:missing,
            updatedAt:String(sysGet('updatedAt','')), updatedBy:String(sysGet('updatedBy','')),
            stock: Object.keys(touched).map(function(c){ return {code:c, stock:touched[c]}; })};
  } finally { if(lock) lock.releaseLock(); }
}

/* 修改已送出單據的「異動原因」（2026/12/14）：所有登入的帳號都可以改。
   只改整張單每一列的「異動原因」欄，庫存與其他欄位不動；Word 單由前端依新原因重新產生。
   改前／改後寫進「異動紀錄」，可查是誰改的。 */
function setOrderReason(auth, p){
  const no     = String((p && p.no) || '').trim();
  const reason = String((p && p.reason) || '').trim();
  if(!no)     return {error:'沒有指定要修改的單號'};
  if(!reason) return {error:'異動原因不能空白（會印在 Word 單的表頭）'};
  if(reason.length > 200) return {error:'異動原因太長（最多 200 字）'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const msh  = sheet('moves');
    const last = msh.getLastRow(), lastC = msh.getLastColumn();
    if(last < 2) return {error:'「庫存異動」還沒有任何紀錄'};
    const head = msh.getRange(1,1,1,lastC).getValues()[0].map(String);
    const cNo = head.indexOf('單號'), cWhy = head.indexOf('異動原因');
    if(cNo<0 || cWhy<0) return {error:'「庫存異動」缺少 單號／異動原因 欄位'};
    const nos  = msh.getRange(2, cNo+1,  last-1, 1).getValues();
    const whys = msh.getRange(2, cWhy+1, last-1, 1).getValues();
    let n = 0, old = '';
    for(let i=0;i<nos.length;i++){
      if(String(nos[i][0]).trim() !== no) continue;
      if(!n) old = String(whys[i][0]||'');
      whys[i][0] = reason; n++;
    }
    if(!n) return {error:'找不到單號 '+no+'，可能已經被刪除，請按 ↻ 重新讀取雲端'};
    if(old === reason) return {ok:true, no:no, reason:reason, unchanged:true};
    msh.getRange(2, cWhy+1, last-1, 1).setValues(whys);

    const now = nowTS();
    sheet('hist').appendRow([now, '修改異動原因 '+no, 0, n, 0, 0, 0, auth.name||'',
      JSON.stringify({no:no, at:now, by:(auth.name||''), before:old, after:reason, rows:n})]);
    const rev = (Number(sysGet('rev',0))||0) + 1;
    sysSet('rev', rev);
    sysSet('updatedAt', now);
    sysSet('updatedBy', (auth.name||'') + '（修改異動原因 ' + no + '）');
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, reason:reason, before:old, rows:n, rev:rev,
            updatedAt:String(sysGet('updatedAt','')), updatedBy:String(sysGet('updatedBy',''))};
  } finally { lock.releaseLock(); }
}

/* ============================================================
   文件/工程變更審查表 QA-2-01-01-A（form-ecr.html 使用）
   一張審查表一列；「資料JSON」存完整勾選內容，前端才能原樣還原成 Word。
   版本號存在「系統」表的 ecrRev，與 BOM 的 rev 各自獨立。
   ============================================================ */
function readEcr(){
  return rows('ecr').map(function(r){
    let data = {};
    try{ data = JSON.parse(String(r['資料JSON']||'{}')); }catch(e){ data = {}; }
    return {no:String(r['編號']||''), date:fmtDate(r['日期']),
      docName:String(r['文件/工程名稱']||''), docNo:String(r['文件/工程編號']||''),
      ver:String(r['版本']||''), kind:String(r['變更性質']||''),
      makerDept:String(r['製作單位']||''), revDept:String(r['修訂單位']||''),
      maker:String(r['製作人']||''), reason:String(r['變更理由']||''),
      evalYes:String(r['評估異常項目']||''), content:String(r['變更內容']||''),
      remark:String(r['備註']||''), sign:String(r['簽核單位']||''),
      by:String(r['填表人']||''), at:fmtTS(r['建立時間']), data:data};
  });
}

/* 送出一張審查表：編號由填表人自己填，這裡負責擋重號並寫入 */
function postEcr(auth, p){
  if(!canWrite(auth.role))
    return {error: auth.legacy ? '共用密碼為唯讀模式，無法送出審查表。'
                              : '你的權限為「唯讀」，無法送出審查表。', denied:true};
  const rec = (p && p.rec) || {};
  const sum = (p && p.summary) || {};
  const no  = String(rec.no||'').trim();
  if(!no) return {error:'「編號」必填'};
  if(no.length > 30) return {error:'「編號」太長'};
  if(!String(rec.docName||'').trim()) return {error:'「文件/工程名稱」必填'};

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    /* 手動編號一定要擋重複，否則兩個人可能撞號 */
    const dup = rows('ecr').some(function(r){ return String(r['編號']||'').trim() === no; });
    if(dup) return {error:'編號 '+no+' 已經存在，請換一個編號'};

    const now = nowTS();
    const dateStr = fmtDate(rec.date) || Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd');
    const row = [no, dateStr, String(rec.docName||''), String(rec.docNo||''), String(rec.ver||''),
      String(sum.kind||''), String(rec.makerDept||''), String(rec.revDept||''), String(rec.maker||''),
      String(sum.reason||''), String(sum.evalYes||''), String(rec.content||''), String(rec.remark||''),
      String(sum.sign||''), auth.name||'', now, JSON.stringify(rec)];

    const sh = sheet('ecr');
    const at0 = sh.getLastRow()+1;
    markTextCol(sh, at0, HEAD.ecr.indexOf('編號')+1,     1);
    markTextCol(sh, at0, HEAD.ecr.indexOf('日期')+1,     1);
    markTextCol(sh, at0, HEAD.ecr.indexOf('建立時間')+1, 1);
    sh.getRange(at0, 1, 1, HEAD.ecr.length).setValues([row]);

    const rev = (Number(sysGet('ecrRev',0))||0) + 1;
    sysSet('ecrRev', rev);
    sysSet('ecrAt', now);
    sysSet('ecrBy', (auth.name||'') + '（送出 ' + no + '）');
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, rev:rev, date:dateStr, at:now, by:auth.name||''};
  } finally { lock.releaseLock(); }
}

/* 刪除一張審查表（僅管理員）；送出後不能改，打錯只能刪掉重開 */
function voidEcr(auth, p){
  if(!isAdmin(auth.role))
    return {error:'只有管理員可以刪除已送出的審查表。', denied:true};
  const no  = String((p && p.no)  || '').trim();
  const why = String((p && p.why) || '').trim();
  if(!no) return {error:'沒有指定要刪除的編號'};

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const sh = sheet('ecr');
    const last = sh.getLastRow(), lastC = sh.getLastColumn();
    if(last < 2) return {error:'「文件變更審查」還沒有任何紀錄'};
    const head = sh.getRange(1,1,1,lastC).getValues()[0].map(String);
    const cNo = head.indexOf('編號');
    if(cNo < 0) return {error:'「文件變更審查」缺少「編號」欄'};
    const body = sh.getRange(2,1,last-1,lastC).getValues();
    const hit = [];
    for(let i=0;i<body.length;i++)
      if(String(body[i][cNo]).trim() === no) hit.push(i);
    if(!hit.length)
      return {error:'找不到編號 '+no+'，可能已經被別人刪掉了，請按 ↻ 重新讀取'};
    for(let k=hit.length-1;k>=0;k--) sh.deleteRow(hit[k]+2);

    const now = nowTS();
    sheet('hist').appendRow([now, '刪除文件變更審查表 '+no+(why?'（'+why+'）':''),
      0, hit.length, 0, 0, 0, auth.name||'']);

    const rev = (Number(sysGet('ecrRev',0))||0) + 1;
    sysSet('ecrRev', rev);
    sysSet('ecrAt', now);
    sysSet('ecrBy', (auth.name||'') + '（刪除 ' + no + '）');
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, rev:rev, removed:hit.length};
  } finally { lock.releaseLock(); }
}

/* ============================================================
   請購單 MR-2-06-02-A（form-pr.html 使用）
   一張請購單一列；「資料JSON」存完整品項，前端才能原樣還原成 Word。
   版本號存在「系統」表的 prRev，與 BOM、審查表各自獨立。
   ============================================================ */
function readPr(){
  return rows('pr').map(function(r){
    let data = {};
    try{ data = JSON.parse(String(r['資料JSON']||'{}')); }catch(e){ data = {}; }
    return {no:String(r['請購單號']||''), date:fmtDate(r['請購日期']),
      kind:String(r['請購單別']||''), dept:String(r['請購部門']||''),
      user:String(r['請購人員']||''), cur:String(r['請購幣別']||''),
      tax:String(r['營業稅率']||''), memo:String(r['備註']||''),
      count:String(r['項數']||''), tqty:String(r['數量合計']||''),
      tunit:String(r['單位']||''), tamt:String(r['金額合計(未稅)']||''),
      brief:String(r['品項摘要']||''),
      gm:String(r['總經理']||''), buyer:String(r['採購承辦人']||''),
      mgr:String(r['主管']||''), req:String(r['請購人']||''),
      by:String(r['填表人']||''), at:fmtTS(r['建立時間']), data:data};
  });
}


/* ============================================================
   請購價格紀錄 → 料號單位成本
   每張請購單的每個品項（有品號、有單價）都算一筆請購紀錄；
   料號的「單位成本」= 該品號所有請購紀錄單價的平均（每筆權重相同）。
   第一次請購時記下原本的單位成本，請購單全部被刪光後會還原回去。
   只有台幣（請購幣別空白／台幣／TWD／NTD）的紀錄納入平均，外幣只列紀錄不算進成本。
   ============================================================ */
function prIsTwd(cur){
  const c = String(cur||'').trim().toUpperCase();
  return !c || c === '台幣' || c === '新台幣' || c === 'TWD' || c === 'NTD' || c === 'NT$' || c === 'NTD$';
}
function prNum(v){
  const t = String(v==null?'':v).replace(/[，,\s　]/g,'')
    .replace(/[０-９]/g, function(ch){ return String('０１２３４５６７８９'.indexOf(ch)); })
    .replace(/．/g,'.');
  const n = parseFloat(t);
  return isNaN(n) ? 0 : n;
}
/* 從「請購單」工作表整理出逐筆請購紀錄 */
function prPriceLog(){
  const out = [];
  rows('pr').forEach(function(r){
    let d = {};
    try{ d = JSON.parse(String(r['資料JSON']||'{}')); }catch(e){ d = {}; }
    const no = String(r['請購單號']||'').trim(), date = fmtDate(r['請購日期']);
    const cur = String(d.cur || r['請購幣別'] || '');
    (d.items||[]).forEach(function(it, i){
      const code = String(it.code||'').trim(), price = prNum(it.price);
      if(!code || !(price > 0)) return;
      out.push({code:code, no:no, date:date, seq:i+1, qty:prNum(it.qty), unit:String(it.unit||''),
                price:price, vendor:String(it.vendor||''), cur:cur, twd:prIsTwd(cur),
                by:String(r['填表人']||''), at:fmtTS(r['建立時間'])});
    });
  });
  return out;
}
/* 重新計算指定品號的單位成本並寫回料號主檔（呼叫端需已持有 lock） */
function prApplyCost(codes){
  const want = {};
  (codes||[]).forEach(function(c){ c = String(c||'').trim(); if(c) want[c] = 1; });
  if(!Object.keys(want).length) return {changed:[], missing:[]};
  const log = prPriceLog(), sums = {};
  log.forEach(function(x){
    if(!want[x.code] || !x.twd) return;
    (sums[x.code] = sums[x.code] || {s:0, n:0});
    sums[x.code].s += x.price; sums[x.code].n++;
  });
  let base = {};
  try{ base = JSON.parse(String(sysGet('prBaseCost','')||'{}')) || {}; }catch(e){ base = {}; }
  const ish = sheet('items'), last = ish.getLastRow();
  if(last < 2) return {changed:[], missing:Object.keys(want)};
  const head = ish.getRange(1,1,1,ish.getLastColumn()).getValues()[0].map(String);
  const cCode = head.indexOf('品號'), cCost = head.indexOf('單位成本');
  if(cCode < 0 || cCost < 0) return {changed:[], missing:[], error:'料號主檔缺少「品號」或「單位成本」欄'};
  const codesCol = ish.getRange(2, cCode+1, last-1, 1).getValues();
  const costCol  = ish.getRange(2, cCost+1, last-1, 1).getValues();
  const idx = {};
  for(let i=0;i<codesCol.length;i++){ const c = String(codesCol[i][0]).trim(); if(c && !(c in idx)) idx[c] = i; }
  const changed = [], missing = [];
  let baseDirty = false;
  Object.keys(want).forEach(function(code){
    if(!(code in idx)){ missing.push(code); return; }
    const r = idx[code], old = costCol[r][0];
    let nv;
    if(sums[code] && sums[code].n){
      if(!(code in base)){ base[code] = (old === '' || old === null) ? '' : old; baseDirty = true; }
      nv = Math.round(sums[code].s / sums[code].n * 10000) / 10000;
    }else if(code in base){
      nv = base[code]; delete base[code]; baseDirty = true;   // 請購紀錄沒了 → 還原原本成本
    }else return;
    if(String(old) !== String(nv)){
      ish.getRange(r+2, cCost+1).setValue(nv);
      changed.push({code:code, before:old, after:nv, n:sums[code] ? sums[code].n : 0});
    }
  });
  if(baseDirty) sysSet('prBaseCost', JSON.stringify(base));
  return {changed:changed, missing:missing};
}
/* 請購紀錄有變動：BOM 版本號 +1（料號頁才會重讀成本與請購紀錄），並寫一筆異動紀錄 */
function prBumpBom(no, what, res, who){
  const now = nowTS();
  if(res.changed.length)
    sheet('hist').appendRow([now, what + ' ' + no + '：更新單位成本 ' +
      res.changed.map(function(c){ return c.code + ' ' + (c.before===''?'未設定':c.before) + '→' + (c.after===''?'未設定':c.after); }).join('、'),
      0, 0, 0, res.changed.length, 0, who||'']);
  const rev = (Number(sysGet('rev',0))||0) + 1;
  sysSet('rev', rev);
  sysSet('updatedAt', now);
  sysSet('updatedBy', (who||'') + '（' + what + ' ' + no + '）');
  return rev;
}

/* ============================================================
   請購單號自動編碼：PR-年(2碼)月(2碼)流水號(3碼)，例 PR-2610004；每月從 001 重新編
   取號範圍 = 舊編號總表（Excel 匯入）＋ 系統已送出的請購單 ＋ 已作廢的單號（作廢號不再使用）
   ============================================================ */
function readPrReg(){
  return rows('prReg').map(function(r){
    return {no:String(r['請購單號']||'').trim(), vendor:String(r['廠商']||'').trim(),
            user:String(r['請購人']||'').trim(), proj:String(r['專案代碼']||'').trim(),
            po:String(r['轉採購單號']||'').trim(), memo:String(r['備註']||'').trim()};
  }).filter(function(x){ return x.no; });
}
function prVoidNos(){
  return String(sysGet('prVoidNos','')||'').split(',').map(function(x){ return x.trim(); }).filter(Boolean);
}
function prYmOf(dateStr){
  const m = String(dateStr||'').match(/(\d{4})\D*(\d{1,2})/);
  if(m) return m[1].slice(2) + ('0' + m[2]).slice(-2);
  return Utilities.formatDate(new Date(),'Asia/Taipei','yyMM');
}
function prNextNo(ym){
  let max = 0;
  const re = new RegExp('^PR-' + ym + '(\\d{3})$');
  const take = function(no){ const m = String(no||'').trim().toUpperCase().match(re); if(m) max = Math.max(max, parseInt(m[1],10)); };
  readPrReg().forEach(function(x){ take(x.no); });
  rows('pr').forEach(function(r){ take(r['請購單號']); });
  prVoidNos().forEach(take);
  return 'PR-' + ym + String(max + 1).padStart(3,'0');
}
/* 匯入舊的請購單編號（管理員）：整張取代，以 Excel 為準 */
function importPrReg(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以匯入請購單編號。', denied:true};
  const list = ((p && p.rows) || []).map(function(x){
    return [String(x.no||'').trim(), String(x.vendor||'').trim(), String(x.user||'').trim(),
            String(x.proj||'').trim(), String(x.po||'').trim(), String(x.memo||'').trim()];
  }).filter(function(r){ return /^PR-\d{7}$/i.test(r[0]); });
  if(!list.length) return {error:'沒有可匯入的請購單號（格式需為 PR-YYMMNNN）'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const sh = sheet('prReg');
    const last = sh.getLastRow();
    if(last > 1) sh.getRange(2,1,last-1,sh.getLastColumn()).clearContent();
    markTextCol(sh, 2, 1, list.length);
    markTextCol(sh, 2, 4, list.length);
    markTextCol(sh, 2, 5, list.length);
    sh.getRange(2,1,list.length,HEAD.prReg.length).setValues(list);
    const now = nowTS();
    sheet('hist').appendRow([now, '匯入請購單編號 ' + list.length + ' 筆', list.length, 0, 0, 0, 0, auth.name||'']);
    const rev = (Number(sysGet('prRev',0))||0) + 1;
    sysSet('prRev', rev); sysSet('prAt', now); sysSet('prBy', (auth.name||'') + '（匯入請購單編號）');
    sysFlush(); SpreadsheetApp.flush();
    return {ok:true, count:list.length, rev:rev};
  } finally { lock.releaseLock(); }
}
/* 無品號的請購品項：歸到「其他採購紀錄」 */
function prOtherLog(){
  const out = [];
  rows('pr').forEach(function(r){
    let d = {};
    try{ d = JSON.parse(String(r['資料JSON']||'{}')); }catch(e){ d = {}; }
    const no = String(r['請購單號']||'').trim(), date = fmtDate(r['請購日期']);
    const cur = String(d.cur || r['請購幣別'] || '');
    (d.items||[]).forEach(function(it, i){
      if(String(it.code||'').trim()) return;
      if(!String(it.name||'').trim() && !prNum(it.price) && !prNum(it.qty)) return;
      const qty = prNum(it.qty), price = prNum(it.price);
      out.push({no:no, date:date, seq:i+1, name:String(it.name||''), qty:qty, unit:String(it.unit||''),
                price:price, amt:Math.round(qty*price*100)/100, vendor:String(it.vendor||''),
                proj:String(it.proj||''), cur:cur, user:String(d.user||r['請購人員']||''),
                by:String(r['填表人']||''), at:fmtTS(r['建立時間'])});
    });
  });
  return out;
}

/* 請購單別／幣別預設值 */
const PR_DEF_KIND = '一般採購', PR_DEF_CUR = '台幣';
/* 一次性修正：已送出但「請購單別」「請購幣別」空白的請購單，補上預設值（表欄位與資料JSON一起改）
   在 Apps Script 編輯器選這個函式按「執行」即可；可重複執行，已有值的不會動 */
function prFillDefaults(){
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const sh = sheet('pr'), last = sh.getLastRow();
    if(last < 2) return '沒有請購單';
    const lastC = sh.getLastColumn();
    const head = sh.getRange(1,1,1,lastC).getValues()[0].map(String);
    const cNo = head.indexOf('請購單號'), cK = head.indexOf('請購單別'),
          cC = head.indexOf('請購幣別'), cJ = head.indexOf('資料JSON');
    const body = sh.getRange(2,1,last-1,lastC).getValues();
    const fixed = [];
    body.forEach(function(r, i){
      let d = {}; try{ d = JSON.parse(String(r[cJ]||'{}')); }catch(e){ return; }
      let ch = false;
      if(!String(r[cK]||'').trim() || !String(d.kind||'').trim()){ d.kind = String(r[cK]||'').trim() || String(d.kind||'').trim() || PR_DEF_KIND; ch = true; }
      if(!String(r[cC]||'').trim() || !String(d.cur||'').trim()){ d.cur = String(r[cC]||'').trim() || String(d.cur||'').trim() || PR_DEF_CUR; ch = true; }
      if(!ch) return;
      sh.getRange(i+2, cK+1).setValue(d.kind);
      sh.getRange(i+2, cC+1).setValue(d.cur);
      sh.getRange(i+2, cJ+1).setValue(JSON.stringify(d));
      fixed.push(String(r[cNo]));
    });
    if(fixed.length){
      const now = nowTS();
      sheet('hist').appendRow([now, '補正請購單別／幣別：' + fixed.join('、'), 0, 0, 0, 0, fixed.length, 'prFillDefaults']);
      const rev = (Number(sysGet('prRev',0))||0) + 1;
      sysSet('prRev', rev); sysSet('prAt', now); sysSet('prBy', '補正請購單別／幣別');
      sysFlush(); SpreadsheetApp.flush();
    }
    const msg = fixed.length ? '已補正 ' + fixed.length + ' 張：' + fixed.join('、') : '沒有需要補正的請購單';
    Logger.log(msg);
    return msg;
  } finally { lock.releaseLock(); }
}

/* 送出一張請購單：單號由系統自動編（noAuto），舊版前端手填單號則照舊擋重號 */
function postPr(auth, p){
  if(!canWrite(auth.role))
    return {error: auth.legacy ? '共用密碼為唯讀模式，無法送出請購單。'
                              : '你的權限為「唯讀」，無法送出請購單。', denied:true};
  const rec = (p && p.rec) || {};
  const sum = (p && p.summary) || {};
  let no  = String(rec.no||'').trim();
  const auto = !!(p && p.noAuto);
  if(!no && !auto) return {error:'「請購單號」必填'};
  if(no.length > 30) return {error:'「請購單號」太長'};
  const items = rec.items || [];
  if(!items.length) return {error:'請至少填一項請購品項'};
  /* 請購單別、請購幣別沒填就用公司預設 */
  if(!String(rec.kind||'').trim()) rec.kind = PR_DEF_KIND;
  if(!String(rec.cur||'').trim())  rec.cur  = PR_DEF_CUR;

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    /* 自動編號：在鎖裡重新取號，兩個人同時送出也不會撞號 */
    const asked = no;
    if(auto){ no = prNextNo(prYmOf(rec.date)); rec.no = no; }
    /* 手動單號一定要擋重複（含舊編號總表與已作廢的號碼） */
    const dup = rows('pr').some(function(r){ return String(r['請購單號']||'').trim() === no; })
      || readPrReg().some(function(x){ return x.no === no; })
      || prVoidNos().indexOf(no) >= 0;
    if(dup) return {error:'請購單號 '+no+' 已經用過，請換一個單號'};

    const now = nowTS();
    const dateStr = String(rec.date||'').trim() ||
      Utilities.formatDate(new Date(),'Asia/Taipei','yyyy.MM.dd');
    const row = [no, dateStr, String(rec.kind||''), String(rec.dept||''), String(rec.user||''),
      String(rec.cur||''), String(rec.tax||''), String(rec.memo||''),
      Number(sum.count||items.length)||items.length, String(sum.tqty||''), String(sum.tunit||''),
      String(sum.tamt||''), String(sum.brief||''),
      String(rec.gm||''), String(rec.buyer||''), String(rec.mgr||''), String(rec.req||''),
      auth.name||'', now, JSON.stringify(rec)];

    const sh = sheet('pr');
    const at0 = sh.getLastRow()+1;
    markTextCol(sh, at0, HEAD.pr.indexOf('請購單號')+1, 1);
    markTextCol(sh, at0, HEAD.pr.indexOf('請購日期')+1, 1);
    markTextCol(sh, at0, HEAD.pr.indexOf('建立時間')+1, 1);
    sh.getRange(at0, 1, 1, HEAD.pr.length).setValues([row]);

    const rev = (Number(sysGet('prRev',0))||0) + 1;
    sysSet('prRev', rev);
    sysSet('prAt', now);
    sysSet('prBy', (auth.name||'') + '（送出 ' + no + '）');
    /* 有品號的品項 → 重算單位成本 */
    const codes = items.map(function(it){ return String(it.code||'').trim(); }).filter(Boolean);
    let cost = {changed:[], missing:[]};
    if(codes.length){
      SpreadsheetApp.flush();
      cost = prApplyCost(codes);
      prBumpBom(no, '請購單', cost, auth.name);
    }
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, asked:asked, rev:rev, date:dateStr, at:now, by:auth.name||'',
            costChanged:cost.changed, costMissing:cost.missing};
  } finally { lock.releaseLock(); }
}

/* ============================================================
   管理員修改已送出的請購單（2026-12-08）
   單號、填表人、建立時間不變；其餘欄位與品項整張以新內容取代。
   修改前後出現過的品號都重算單位成本；異動紀錄寫「管理員修改請購單」。
   ============================================================ */
function editPr(auth, p){
  if(!isAdmin(auth.role))
    return {error:'只有管理員可以修改已送出的請購單。', denied:true};
  const rec = (p && p.rec) || {};
  const sum = (p && p.summary) || {};
  const no  = String((p && p.no) || rec.no || '').trim();
  if(!no) return {error:'沒有指定要修改的單號'};
  rec.no = no;
  const items = rec.items || [];
  if(!items.length) return {error:'請至少填一項請購品項'};
  if(!String(rec.kind||'').trim()) rec.kind = PR_DEF_KIND;
  if(!String(rec.cur||'').trim())  rec.cur  = PR_DEF_CUR;

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const sh = sheet('pr');
    const last = sh.getLastRow(), lastC = sh.getLastColumn();
    if(last < 2) return {error:'「請購單」還沒有任何紀錄'};
    const head = sh.getRange(1,1,1,lastC).getValues()[0].map(String);
    const cNo = head.indexOf('請購單號'), cJ = head.indexOf('資料JSON'),
          cBy = head.indexOf('填表人'), cAt = head.indexOf('建立時間');
    if(cNo < 0 || cJ < 0) return {error:'「請購單」缺少請購單號或資料JSON欄'};
    const body = sh.getRange(2,1,last-1,lastC).getValues();
    const hit = [];
    body.forEach(function(r,i){ if(String(r[cNo]).trim() === no) hit.push(i); });
    if(!hit.length) return {error:'找不到單號 '+no+'，可能已經被刪掉了，請按 ↻ 重新讀取'};
    if(hit.length > 1) return {error:'找到 '+hit.length+' 張 '+no+'，請先在試算表確認'};
    const old = body[hit[0]], rowNo = hit[0] + 2;

    /* 舊品號：修改後也要重算（可能被拿掉了） */
    const codes = {};
    try{ (JSON.parse(String(old[cJ]||'{}')).items||[]).forEach(function(it){
      const c = String(it.code||'').trim(); if(c) codes[c] = 1; }); }catch(e){}
    items.forEach(function(it){ const c = String(it.code||'').trim(); if(c) codes[c] = 1; });

    const now = nowTS();
    rec.editedBy = auth.name || ''; rec.editedAt = now;
    const dateStr = String(rec.date||'').trim() || fmtDate(old[head.indexOf('請購日期')]);
    rec.date = dateStr;
    const val = {
      '請購單號':no, '請購日期':dateStr, '請購單別':String(rec.kind||''), '請購部門':String(rec.dept||''),
      '請購人員':String(rec.user||''), '請購幣別':String(rec.cur||''), '營業稅率':String(rec.tax||''),
      '備註':String(rec.memo||''), '項數':Number(sum.count||items.length)||items.length,
      '數量合計':String(sum.tqty||''), '單位':String(sum.tunit||''), '金額合計(未稅)':String(sum.tamt||''),
      '品項摘要':String(sum.brief||''), '總經理':String(rec.gm||''), '採購承辦人':String(rec.buyer||''),
      '主管':String(rec.mgr||''), '請購人':String(rec.req||''),
      '資料JSON':JSON.stringify(rec)};
    const row = old.slice();
    Object.keys(val).forEach(function(k){ const c = head.indexOf(k); if(c >= 0) row[c] = val[k]; });
    if(cBy >= 0) row[cBy] = old[cBy];
    if(cAt >= 0) row[cAt] = old[cAt];
    ['請購單號','請購日期'].forEach(function(k){
      const c = head.indexOf(k); if(c >= 0) markTextCol(sh, rowNo, c+1, 1); });
    sh.getRange(rowNo, 1, 1, lastC).setValues([row]);

    sheet('hist').appendRow([now, '管理員修改請購單 ' + no, 0, 0, 0, 1, 0, auth.name||'']);
    const rev = (Number(sysGet('prRev',0))||0) + 1;
    sysSet('prRev', rev); sysSet('prAt', now);
    sysSet('prBy', (auth.name||'') + '（修改 ' + no + '）');
    let cost = {changed:[], missing:[]};
    const list = Object.keys(codes);
    if(list.length){
      SpreadsheetApp.flush();
      cost = prApplyCost(list);
      prBumpBom(no, '修改請購單', cost, auth.name);
    }
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, rev:rev, at:now, by:auth.name||'',
            costChanged:cost.changed, costMissing:cost.missing};
  } finally { lock.releaseLock(); }
}

/* ============================================================
   管理用：更改已送出請購單的單號（在 Apps Script 編輯器執行，不需重新部署）
   用法：改下面 prRenameRun() 裡的舊號／新號 → 上方選 prRenameRun → 執行
   會同時改「請購單」表的請購單號欄與資料JSON 裡的單號；
   單位成本、無品號採購紀錄、編號總表都由這張表即時計算，會自動跟著變。
   新號若已被網頁單、舊編號總表或作廢號用過就拒絕。舊號不列為作廢。
   ============================================================ */
function prRenameRun(){
  const OLD_NO = 'PR-2610004';
  const NEW_NO = 'PR-2610005';
  const r = prRenameNo(OLD_NO, NEW_NO, '依使用者要求改號');
  Logger.log(JSON.stringify(r));
  return r;
}
function prRenameNo(oldNo, newNo, why){
  oldNo = String(oldNo||'').trim(); newNo = String(newNo||'').trim();
  if(!oldNo || !newNo) throw new Error('舊號、新號都要填');
  if(!/^PR-\d{7}$/.test(newNo)) throw new Error('新號格式需為 PR-YYMMNNN：' + newNo);
  if(oldNo === newNo) throw new Error('新舊單號相同');
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const sh = sheet('pr');
    const last = sh.getLastRow(), lastC = sh.getLastColumn();
    if(last < 2) throw new Error('「請購單」沒有紀錄');
    const head = sh.getRange(1,1,1,lastC).getValues()[0].map(String);
    const cNo = head.indexOf('請購單號'), cJ = head.indexOf('資料JSON');
    if(cNo < 0 || cJ < 0) throw new Error('「請購單」缺少請購單號或資料JSON欄');
    const body = sh.getRange(2,1,last-1,lastC).getValues();
    const hit = [];
    body.forEach(function(r,i){ if(String(r[cNo]).trim() === oldNo) hit.push(i); });
    if(hit.length !== 1) throw new Error('找到 ' + hit.length + ' 張 ' + oldNo + '（應為 1 張）');
    const dup = body.some(function(r){ return String(r[cNo]).trim() === newNo; })
      || readPrReg().some(function(x){ return x.no === newNo; })
      || prVoidNos().indexOf(newNo) >= 0;
    if(dup) throw new Error(newNo + ' 已經用過，不能改成這個號碼');

    const row = hit[0] + 2;
    let data = {};
    try{ data = JSON.parse(String(body[hit[0]][cJ]||'{}')); }catch(e){ throw new Error('資料JSON 解析失敗'); }
    data.no = newNo;
    markTextCol(sh, row, cNo+1, 1);
    sh.getRange(row, cNo+1).setValue(newNo);
    sh.getRange(row, cJ+1).setValue(JSON.stringify(data));

    const now = nowTS();
    const who = (Session.getActiveUser().getEmail() || '管理員');
    sheet('hist').appendRow([now, '請購單改號 ' + oldNo + ' → ' + newNo + (why ? '（' + why + '）' : ''),
      0, 0, 0, 1, 0, who]);
    const rev = (Number(sysGet('prRev',0))||0) + 1;
    sysSet('prRev', rev); sysSet('prAt', now); sysSet('prBy', '改號 ' + oldNo + ' → ' + newNo);
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, oldNo:oldNo, newNo:newNo, row:row, rev:rev};
  } finally { lock.releaseLock(); }
}

/* 刪除一張請購單（僅管理員）；送出後不能改，打錯只能刪掉重開 */
function voidPr(auth, p){
  if(!isAdmin(auth.role))
    return {error:'只有管理員可以刪除已送出的請購單。', denied:true};
  const no  = String((p && p.no)  || '').trim();
  const why = String((p && p.why) || '').trim();
  if(!no) return {error:'沒有指定要刪除的單號'};

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const sh = sheet('pr');
    const last = sh.getLastRow(), lastC = sh.getLastColumn();
    if(last < 2) return {error:'「請購單」還沒有任何紀錄'};
    const head = sh.getRange(1,1,1,lastC).getValues()[0].map(String);
    const cNo = head.indexOf('請購單號');
    if(cNo < 0) return {error:'「請購單」缺少「請購單號」欄'};
    const body = sh.getRange(2,1,last-1,lastC).getValues();
    const hit = [];
    for(let i=0;i<body.length;i++)
      if(String(body[i][cNo]).trim() === no) hit.push(i);
    if(!hit.length)
      return {error:'找不到單號 '+no+'，可能已經被別人刪掉了，請按 ↻ 重新讀取'};
    /* 先記下這張單有哪些品號，刪掉後要重算它們的單位成本 */
    const cJ = head.indexOf('資料JSON'), codes = [];
    hit.forEach(function(i){
      try{ (JSON.parse(String(body[i][cJ]||'{}')).items||[]).forEach(function(it){
        const c = String(it.code||'').trim(); if(c) codes.push(c); }); }catch(e){}
    });
    for(let k=hit.length-1;k>=0;k--) sh.deleteRow(hit[k]+2);

    const now = nowTS();
    sheet('hist').appendRow([now, '刪除請購單 '+no+(why?'（'+why+'）':''),
      0, hit.length, 0, 0, 0, auth.name||'']);

    const rev = (Number(sysGet('prRev',0))||0) + 1;
    sysSet('prRev', rev);
    sysSet('prAt', now);
    sysSet('prBy', (auth.name||'') + '（刪除 ' + no + '）');
    /* 作廢的單號記下來，自動編號不再發出同一個號碼 */
    const vn = prVoidNos(); if(vn.indexOf(no) < 0){ vn.push(no); sysSet('prVoidNos', vn.join(',')); }
    let cost = {changed:[], missing:[]};
    if(codes.length){
      SpreadsheetApp.flush();
      cost = prApplyCost(codes);
      prBumpBom(no, '刪除請購單', cost, auth.name);
    }
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, rev:rev, removed:hit.length, costChanged:cost.changed};
  } finally { lock.releaseLock(); }
}

/* ============================================================
   檢收單 PP-2-03-01-A（form-gr.html 使用）
   一張檢收單一列；「資料JSON」存完整品項，前端才能原樣還原成 Word／PDF。
   單號：GR-年(2碼)月(2碼)流水號(3碼)，例 GR-2611001，依「進料日期」年月、每月從 001 重新編。
   版本號存在「系統」表的 grRev；作廢號存 grVoidNos（不再發出）。
   檢收單只做紀錄，不異動庫存、不改單位成本。
   ============================================================ */
function readGr(){
  return rows('gr').map(function(r){
    let data = {};
    try{ data = JSON.parse(String(r['資料JSON']||'{}')); }catch(e){ data = {}; }
    return {no:String(r['檢收單號']||''), date:fmtDate(r['進料日期']),
      vendor:String(r['廠商']||''), kind:String(r['類別']||''),
      po:String(r['採購單號']||''), post:fmtDate(r['登帳日期']),
      count:String(r['項數']||''), tqty:String(r['進料量合計']||''), tin:String(r['入庫量合計']||''),
      judge:String(r['判定']||''), brief:String(r['品項摘要']||''),
      admin:String(r['行政管理部']||''), qc:String(r['品管檢驗員']||''), mfg:String(r['製造部']||''),
      by:String(r['填表人']||''), at:fmtTS(r['建立時間']), data:data};
  });
}
function grVoidNos(){
  return String(sysGet('grVoidNos','')||'').split(',').map(function(x){ return x.trim(); }).filter(Boolean);
}
function grNextNo(ym){
  let max = 0;
  const re = new RegExp('^GR-' + ym + '(\\d{3})$');
  const take = function(no){ const m = String(no||'').trim().toUpperCase().match(re); if(m) max = Math.max(max, parseInt(m[1],10)); };
  rows('gr').forEach(function(r){ take(r['檢收單號']); });
  grVoidNos().forEach(take);
  return 'GR-' + ym + String(max + 1).padStart(3,'0');
}
function postGr(auth, p){
  if(!canWrite(auth.role))
    return {error: auth.legacy ? '共用密碼為唯讀模式，無法送出檢收單。'
                              : '你的權限為「唯讀」，無法送出檢收單。', denied:true};
  const rec = (p && p.rec) || {};
  const sum = (p && p.summary) || {};
  const items = rec.items || [];
  if(!String(rec.vendor||'').trim()) return {error:'「廠商」必填'};
  if(!items.length) return {error:'請至少填一項檢收品項'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const asked = String(rec.no||'').trim();
    const no = grNextNo(prYmOf(rec.date));          /* 在鎖裡取號，兩人同時送出也不會撞號 */
    rec.no = no;
    const now = nowTS();
    const dateStr = String(rec.date||'').trim() || Utilities.formatDate(new Date(),'Asia/Taipei','yyyy.MM.dd');
    const row = [no, dateStr, String(rec.vendor||'').trim(), (rec.kinds||[]).join('、'), String(rec.po||''),
      String(rec.post||''), Number(sum.count||items.length)||items.length, String(sum.tqty||''),
      String(sum.tin||''), String(sum.judge||''), String(sum.brief||''),
      String(rec.admin||''), String(rec.qc||''), String(rec.mfg||''), auth.name||'', now, JSON.stringify(rec)];
    const sh = sheet('gr');
    const at0 = sh.getLastRow()+1;
    ['檢收單號','進料日期','採購單號','登帳日期','建立時間'].forEach(function(h){
      markTextCol(sh, at0, HEAD.gr.indexOf(h)+1, 1); });
    sh.getRange(at0, 1, 1, HEAD.gr.length).setValues([row]);
    const rev = (Number(sysGet('grRev',0))||0) + 1;
    sysSet('grRev', rev); sysSet('grAt', now); sysSet('grBy', (auth.name||'') + '（送出 ' + no + '）');
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, asked:asked, rev:rev, date:dateStr, at:now, by:auth.name||''};
  } finally { lock.releaseLock(); }
}
/* 刪除一張檢收單（僅管理員）；單號記為作廢，不再發出 */
function voidGr(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以刪除已送出的檢收單。', denied:true};
  const no  = String((p && p.no)  || '').trim();
  const why = String((p && p.why) || '').trim();
  if(!no) return {error:'沒有指定要刪除的單號'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const sh = sheet('gr');
    const last = sh.getLastRow(), lastC = sh.getLastColumn();
    if(last < 2) return {error:'「檢收單」還沒有任何紀錄'};
    const head = sh.getRange(1,1,1,lastC).getValues()[0].map(String);
    const cNo = head.indexOf('檢收單號'), cJ = head.indexOf('資料JSON');
    const body = sh.getRange(2,1,last-1,lastC).getValues();
    const hit = [];
    for(let i=0;i<body.length;i++) if(String(body[i][cNo]).trim() === no) hit.push(i);
    if(!hit.length) return {error:'找不到單號 '+no+'，可能已經被別人刪掉了，請按 ↻ 重新讀取'};
    const saved = hit.map(function(i){ return String(body[i][cJ]||''); });
    for(let k=hit.length-1;k>=0;k--) sh.deleteRow(hit[k]+2);
    const now = nowTS();
    sheet('hist').appendRow([now, '刪除檢收單 '+no+(why?'（'+why+'）':''), 0, hit.length, 0, 0, 0,
      auth.name||'', JSON.stringify({gr:saved})]);
    const vn = grVoidNos(); if(vn.indexOf(no) < 0){ vn.push(no); sysSet('grVoidNos', vn.join(',')); }
    const rev = (Number(sysGet('grRev',0))||0) + 1;
    sysSet('grRev', rev); sysSet('grAt', now); sysSet('grBy', (auth.name||'') + '（刪除 ' + no + '）');
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, rev:rev, removed:hit.length};
  } finally { lock.releaseLock(); }
}

/* ============================================================
   出貨單 PP-2-03-03-A（form-ship.html 使用）
   一張出貨單一列；「資料JSON」存完整內容，前端才能原樣還原成 Word／PDF。
   單號：SH + 年(2碼) + 月(2碼) + 流水號(3碼)，例 SH2611001。
         年月取「送出當天」（台北時間，即表單產出的月份），每月從 001 重新編。
   送出時在鎖內取號；刪掉的號碼記在系統表 shipVoidNos，不再發出。
   扣庫存：送出時依每列「品號 × 總數量」另開一張「領料」庫存異動單（PP 單號，
           異動原因「出貨單 SH…」），庫存扣掉、料帳卡（物料卡）也看得到；
           刪除出貨單時連同那張領料單一起回沖庫存。
   版本號存在「系統」表的 shipRev。
   ============================================================ */
function readShip(){
  return rows('ship').map(function(r){
    let data = {};
    try{ data = JSON.parse(String(r['資料JSON']||'{}')); }catch(e){ data = {}; }
    return {no:String(r['出貨單號']||''), date:fmtDate(r['出貨日期']),
      count:String(r['項數']||''), ord:String(r['訂單號碼']||''), code:String(r['品號']||''),
      mo:String(r['製令單號']||''), tbox:String(r['箱數合計']||''), tqty:String(r['總數量合計']||''),
      brief:String(r['品項摘要']||''), ppNo:String(r['領料單號']||''), fwd:String(r['貨運行']||''),
      by:String(r['填表人']||''), at:fmtTS(r['建立時間']), data:data};
  });
}
function shipVoidNos(){
  return String(sysGet('shipVoidNos','')||'').split(',').map(function(x){ return x.trim(); }).filter(Boolean);
}
function shipNextNo(ym){
  let max = 0;
  const re = new RegExp('^SH' + ym + '(\\d{3,})$');
  const take = function(no){ const m = String(no||'').trim().toUpperCase().match(re); if(m) max = Math.max(max, parseInt(m[1],10)); };
  rows('ship').forEach(function(r){ take(r['出貨單號']); });
  shipVoidNos().forEach(take);
  return 'SH' + ym + String(max + 1).padStart(3,'0');
}
/* 出貨單數量欄是手填文字：去掉千分位、全形數字轉半形；不是數字回傳 NaN */
function shipQty(v){
  const s = String(v==null?'':v).replace(/[，,\s　]/g,'')
    .replace(/[０-９]/g, function(c){ return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
    .replace(/．/g,'.');
  if(!s || s === '-' || s === '--') return 0;
  const n = Number(s);
  return isFinite(n) ? n : NaN;
}
/* 從出貨單明細整理出要扣庫存的列：有品號的列，總數量必須是大於 0 的數字 */
function shipLines(items){
  const lines = [], bad = [];
  items.forEach(function(it, i){
    const code = String(it.code||'').trim();
    if(!code || code === '-' || code === '--') return;
    const q = shipQty(it.qty);
    if(!(q > 0)){ bad.push('第 ' + (i+1) + ' 列 ' + code + '（總數量「' + String(it.qty||'') + '」）'); return; }
    const note = [it.ord && it.ord !== '-' ? '訂單 ' + it.ord : '', it.sn && it.sn !== '-' ? 'S/N ' + it.sn : '']
      .filter(Boolean).join('，');
    lines.push({code:code, qty:q, note:note});
  });
  return {lines:lines, bad:bad};
}
function postShip(auth, p){
  if(!canWrite(auth.role))
    return {error: auth.legacy ? '共用密碼為唯讀模式，無法送出出貨單。'
                              : '你的權限為「唯讀」，無法送出出貨單。', denied:true};
  const rec = (p && p.rec) || {};
  const sum = (p && p.summary) || {};
  const items = rec.items || [];
  if(!String(rec.date||'').trim()) return {error:'「出貨日期」必填'};
  if(!items.length) return {error:'請至少填一列出貨品項'};
  const sl = shipLines(items);
  if(sl.bad.length) return {error:'下列品號的「總數量」要填大於 0 的數字才能扣庫存：' + sl.bad.join('、')};
  if(!sl.lines.length) return {error:'請至少填一列「品號」與「總數量」，出貨單會依此扣庫存'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const asked = String(rec.no||'').trim();
    const no = shipNextNo(Utilities.formatDate(new Date(),'Asia/Taipei','yyMM'));  /* 在鎖裡取號 */
    rec.no = no;
    const uniq = function(k){ const o = []; items.forEach(function(it){ const v = String(it[k]||'').trim();
      if(v && v !== '-' && o.indexOf(v) < 0) o.push(v); }); return o.join('、'); };
    /* --- 先扣庫存（品號不在主檔會整張擋下，出貨單也不會存） --- */
    const ords = uniq('ord');
    const res = postOrder(auth, {order:{type:'領料', reason:'出貨單 ' + no + (ords ? '（訂單 ' + ords + '）' : ''),
      dept:'業務部', house:'', taker:String(rec.sg4||'').trim(),
      memo:'出貨日期 ' + String(rec.date||'').trim() + (rec.fwd ? '，貨運行 ' + String(rec.fwd).replace(/\s*\n\s*/g,' ') : ''),
      lines:sl.lines}}, {locked:true, maxLines:1000});
    if(res.error) return res;
    rec.ppNo = res.no;
    const now = nowTS();
    const row = [no, String(rec.date||'').trim(), Number(sum.count||items.length)||items.length,
      ords, uniq('code'), uniq('mo'),
      String((rec.tot||{}).box||''), String((rec.tot||{}).qty||''), String(sum.brief||''), res.no,
      String(rec.so||''), String(rec.voy||''), String(rec.vessel||''), String(rec.ctn||''),
      String(rec.broker||''), String(rec.shipco||''), String(rec.fwd||''),
      String(rec.sg1||''), String(rec.sg2||''), String(rec.sg3||''), String(rec.sg4||''),
      auth.name||'', now, JSON.stringify(rec)];
    const sh = sheet('ship');
    const at0 = sh.getLastRow()+1;
    ['出貨單號','出貨日期','訂單號碼','品號','製令單號','箱數合計','總數量合計','領料單號','建立時間'].forEach(function(h){
      markTextCol(sh, at0, HEAD.ship.indexOf(h)+1, 1); });
    sh.getRange(at0, 1, 1, HEAD.ship.length).setValues([row]);
    const rev = (Number(sysGet('shipRev',0))||0) + 1;
    sysSet('shipRev', rev); sysSet('shipAt', now); sysSet('shipBy', (auth.name||'') + '（送出 ' + no + '）');
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, asked:asked, rev:rev, at:now, by:auth.name||'', ppNo:res.no, stock:res.stock||[]};
  } finally { lock.releaseLock(); }
}
/* 刪除一張出貨單（僅管理員）；連同扣庫存的領料單一起回沖；單號記為作廢，不再發出 */
function voidShip(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以刪除已送出的出貨單。', denied:true};
  const no  = String((p && p.no)  || '').trim();
  const why = String((p && p.why) || '').trim();
  if(!no) return {error:'沒有指定要刪除的單號'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const sh = sheet('ship');
    const last = sh.getLastRow(), lastC = sh.getLastColumn();
    if(last < 2) return {error:'「出貨單」還沒有任何紀錄'};
    const head = sh.getRange(1,1,1,lastC).getValues()[0].map(String);
    const cNo = head.indexOf('出貨單號'), cJ = head.indexOf('資料JSON'), cPP = head.indexOf('領料單號');
    const body = sh.getRange(2,1,last-1,lastC).getValues();
    const hit = [];
    for(let i=0;i<body.length;i++) if(String(body[i][cNo]).trim() === no) hit.push(i);
    if(!hit.length) return {error:'找不到單號 '+no+'，可能已經被別人刪掉了，請按 ↻ 重新讀取'};
    /* --- 回沖扣庫存的領料單 --- */
    const pps = [];
    hit.forEach(function(i){ const pp = cPP >= 0 ? String(body[i][cPP]||'').trim() : ''; if(pp && pps.indexOf(pp) < 0) pps.push(pp); });
    let stock = [];
    for(let k=0;k<pps.length;k++){
      const v = voidOrder(auth, {no:pps[k], why:'刪除出貨單 ' + no + (why ? '：' + why : '')}, {locked:true});
      if(v.error && !/找不到單號/.test(v.error)) return v;
      if(v.stock) stock = stock.concat(v.stock);
    }
    const saved = hit.map(function(i){ return String(body[i][cJ]||''); });
    for(let k=hit.length-1;k>=0;k--) sh.deleteRow(hit[k]+2);
    const now = nowTS();
    sheet('hist').appendRow([now, '刪除出貨單 '+no+(pps.length?'（並回沖領料單 '+pps.join('、')+'）':'')+(why?'（'+why+'）':''),
      0, hit.length, 0, 0, 0, auth.name||'', JSON.stringify({ship:saved})]);
    const vn = shipVoidNos(); if(vn.indexOf(no) < 0){ vn.push(no); sysSet('shipVoidNos', vn.join(',')); }
    const rev = (Number(sysGet('shipRev',0))||0) + 1;
    sysSet('shipRev', rev); sysSet('shipAt', now); sysSet('shipBy', (auth.name||'') + '（刪除 ' + no + '）');
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, rev:rev, removed:hit.length, ppNos:pps, stock:stock};
  } finally { lock.releaseLock(); }
}

/* ============================================================
   採購單 MR-2-06-04-B（form-po.html，入口在「表格填寫 → 採購相關」）
   一張採購單一列；「資料JSON」存完整內容，前端才能原樣還原成 Excel／PDF。
   單號：PO-年(2碼)月(2碼)流水號(3碼)，例 PO-2611001；年月取「採購日期」，每月 001 起，
   送出時在鎖內取號；刪掉的號碼記在系統表 poVoidNos，不再發出。
   版本號存在「系統」表的 poRev，與 BOM、請購單各自獨立。
   ============================================================ */
function readPo(){
  return rows('po').map(function(r){
    let data = {};
    try{ data = JSON.parse(String(r['資料JSON']||'{}')); }catch(e){ data = {}; }
    return {no:String(r['採購單號']||''), date:fmtDate(r['採購日期']),
      kind:String(r['採購單別']||''), prno:String(r['請購單號']||''),
      vcode:String(r['廠商代號']||''), vname:String(r['廠商全名']||''),
      cur:String(r['交易幣別']||''), count:String(r['項數']||''), tqty:String(r['數量合計']||''),
      tamt:String(r['採購金額']||''), ttax:String(r['稅額']||''), ttot:String(r['金額合計']||''),
      brief:String(r['品項摘要']||''), user:String(r['請購人員']||''), buyer:String(r['採購承辦人']||''),
      by:String(r['填表人']||''), at:fmtTS(r['建立時間']), data:data};
  });
}
function poVoidNos(){
  return String(sysGet('poVoidNos','')||'').split(',').map(function(x){ return x.trim(); }).filter(Boolean);
}
function poNextNo(ym){
  let max = 0;
  const re = new RegExp('^PO-' + ym + '(\\d{3,})$');
  const take = function(no){ const m = String(no||'').trim().toUpperCase().match(re); if(m) max = Math.max(max, parseInt(m[1],10)); };
  rows('po').forEach(function(r){ take(r['採購單號']); });
  poVoidNos().forEach(take);
  return 'PO-' + ym + String(max + 1).padStart(3,'0');
}
function postPo(auth, p){
  if(!canWrite(auth.role))
    return {error: auth.legacy ? '共用密碼為唯讀模式，無法送出採購單。'
                              : '你的權限為「唯讀」，無法送出採購單。', denied:true};
  const rec = (p && p.rec) || {};
  const sum = (p && p.summary) || {};
  const items = rec.items || [];
  if(!items.length) return {error:'請至少填一項採購品項'};
  if(!String(rec.vname||'').trim()) return {error:'「廠商全名」必填'};
  if(!/^\d{4}\D*\d{1,2}/.test(String(rec.date||''))) return {error:'採購日期格式要像 2026.11.19'};

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const asked = String(rec.no||'').trim();
    const no = poNextNo(prYmOf(rec.date));          // 一律在鎖裡重新取號，兩個人同時送出也不會撞號
    rec.no = no;
    const now = nowTS();
    const row = [no, String(rec.date||'').trim(), String(rec.kind||''), String(rec.prno||''),
      String(rec.vcode||''), String(rec.vname||''), String(rec.cur||''), String(rec.taxt||''), String(rec.tax||''),
      String(rec.pay||''), Number(sum.count||items.length)||items.length, String(sum.tqty||''),
      String(sum.tamt||''), String(sum.ttax||''), String(sum.ttot||''), String(sum.brief||''),
      String(rec.user||''), String(rec.buyer||''), auth.name||'', now, JSON.stringify(rec)];
    const sh = sheet('po');
    const at0 = sh.getLastRow()+1;
    ['採購單號','採購日期','請購單號','廠商代號','建立時間'].forEach(function(h){
      markTextCol(sh, at0, HEAD.po.indexOf(h)+1, 1); });
    sh.getRange(at0, 1, 1, HEAD.po.length).setValues([row]);

    const rev = (Number(sysGet('poRev',0))||0) + 1;
    sysSet('poRev', rev); sysSet('poAt', now); sysSet('poBy', (auth.name||'') + '（送出 ' + no + '）');
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, asked:asked, rev:rev, at:now, by:auth.name||''};
  } finally { lock.releaseLock(); }
}
/* 刪除一張採購單（僅管理員）；單號列入作廢，不再發出 */
function voidPo(auth, p){
  if(!isAdmin(auth.role))
    return {error:'只有管理員可以刪除已送出的採購單。', denied:true};
  const no  = String((p && p.no)  || '').trim();
  const why = String((p && p.why) || '').trim();
  if(!no) return {error:'沒有指定要刪除的單號'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const sh = sheet('po');
    const last = sh.getLastRow(), lastC = sh.getLastColumn();
    if(last < 2) return {error:'「採購單」還沒有任何紀錄'};
    const head = sh.getRange(1,1,1,lastC).getValues()[0].map(String);
    const cNo = head.indexOf('採購單號');
    if(cNo < 0) return {error:'「採購單」缺少「採購單號」欄'};
    const body = sh.getRange(2,1,last-1,lastC).getValues();
    const hit = [];
    for(let i=0;i<body.length;i++) if(String(body[i][cNo]).trim() === no) hit.push(i);
    if(!hit.length) return {error:'找不到單號 '+no+'，可能已經被別人刪掉了，請按 ↻ 重新讀取'};
    const gone = hit.map(function(i){ const o = {}; head.forEach(function(h,k){ o[h] = body[i][k]; }); return o; });
    for(let k=hit.length-1;k>=0;k--) sh.deleteRow(hit[k]+2);
    const now = nowTS();
    sheet('hist').appendRow([now, '刪除採購單 '+no+(why?'（'+why+'）':''),
      0, hit.length, 0, 0, 0, auth.name||'', JSON.stringify(gone)]);
    const vn = poVoidNos(); if(vn.indexOf(no) < 0){ vn.push(no); sysSet('poVoidNos', vn.join(',')); }
    const rev = (Number(sysGet('poRev',0))||0) + 1;
    sysSet('poRev', rev); sysSet('poAt', now); sysSet('poBy', (auth.name||'') + '（刪除 ' + no + '）');
    sysFlush();
    SpreadsheetApp.flush();
    return {ok:true, no:no, rev:rev, removed:hit.length};
  } finally { lock.releaseLock(); }
}

/* ============================================================
   製造命令單 BU-2-01-04-A（form-mo.html）
   工單成套發 PP-2-01-02-A（form-kit.html）
   單號：製令 P + 西元年4碼 + 月2碼 + 流水2碼（例 P20261101）
         發料 F + 西元年4碼 + 月2碼 + 流水2碼（例 F20261101）
   年月取「開單日」／「扣帳日期」，送出時在鎖內取號；刪掉的號碼記在系統表，不再發出。
   工單成套發「確認扣帳」時，另開一張「領料」庫存異動單（PP 單號）扣掉每個料，
   物料卡、庫存異動都看得到；刪除或取消扣帳時，連同那張領料單一起回沖庫存。
   版本號 mfgRev（兩張表共用），與 BOM 的 rev 分開。
   ============================================================ */
function mfgJSON(s, d){ try{ const v = JSON.parse(String(s||'')); return (v===null||v===undefined) ? d : v; }catch(e){ return d; } }
function mfgVoidNos(key){
  return String(sysGet(key,'')||'').split(',').map(function(x){ return x.trim(); }).filter(Boolean);
}
function mfgYm(dateStr){
  const m = String(dateStr||'').match(/(\d{4})\D*(\d{1,2})/);
  if(m) return m[1] + ('0' + m[2]).slice(-2);
  return Utilities.formatDate(new Date(),'Asia/Taipei','yyyyMM');
}
function mfgToday(){ return Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd'); }
/* 取下一號：pfx + yyyyMM + 2 碼流水（超過 99 自動變 3 碼） */
function mfgNextNo(pfx, ym, used){
  let max = 0;
  const re = new RegExp('^' + pfx + ym + '(\\d{2,})$');
  used.forEach(function(no){ const m = String(no||'').trim().toUpperCase().match(re); if(m) max = Math.max(max, parseInt(m[1],10)); });
  return pfx + ym + String(max + 1).padStart(2,'0');
}
function mfgStr(v){ return (v === null || v === undefined) ? '' : (v instanceof Date ? fmtDate(v) : String(v)); }

function readMo(){
  return rows('mo').map(function(r){
    return {no:String(r['製令單號']||''), date:mfgStr(r['開單日']), code:String(r['料號']||''),
      name:String(r['品名']||''), model:String(r['型號']||''), qty:mfgStr(r['數量']),
      serial:String(r['序號']||''), order:String(r['訂單單號']||''), due:mfgStr(r['交期']),
      custPo:String(r['客戶訂單號']||''), custNo:String(r['客戶編號']||''),
      memo:String(r['備註']||''), mark:String(r['嘜頭']||''),
      gm:String(r['總經理']||''), mfg:String(r['製造部']||''), sales:String(r['營運銷售部']||''),
      by:String(r['填表人']||''), at:fmtTS(r['建立時間']), data:mfgJSON(r['資料JSON'], {})};
  });
}
function readKit(){
  return rows('kit').map(function(r){
    return {no:String(r['發料單號']||''), mo:String(r['製令單號']||''), dept:String(r['製造部門']||''),
      postDate:mfgStr(r['扣帳日期']), opSeq:String(r['作業序']||''), posted:String(r['扣帳否']||''),
      pcode:String(r['生產料號']||''), pname:String(r['生產品名']||''), pqty:mfgStr(r['生產數量']),
      count:mfgStr(r['項數']), brief:String(r['品項摘要']||''), ppNo:String(r['領料單號']||''),
      maker:String(r['製表']||''), approver:String(r['核准']||''), taker:String(r['領料']||''),
      worker:String(r['製造']||''), memo:String(r['備註']||''),
      by:String(r['填表人']||''), at:fmtTS(r['建立時間']),
      confirmBy:String(r['確認人']||''), confirmAt:fmtTS(r['確認時間']),
      data:mfgJSON(r['資料JSON'], {})};
  });
}
function loadMfg(){
  return {ok:true, mos:readMo(), kits:readKit(),
    moVoid:mfgVoidNos('moVoidNos'), kitVoid:mfgVoidNos('kitVoidNos'),
    rev:Number(sysGet('mfgRev',0))||0, bomRev:Number(sysGet('rev',0))||0,
    updatedAt:fmtTS(sysGet('mfgAt','')), updatedBy:String(sysGet('mfgBy',''))};
}
/* 料號（含庫存）＋BOM 結構：工單成套發帶入下一階材料用 */
function loadBomLite(){
  const items = rows('items').map(function(r){
    return {code:String(r['品號']||'').trim(), name:String(r['品名']||''), spec:String(r['規格']||''),
            unit:String(r['單位']||''), stock:num(r['庫存數量']), supplier:String(r['供應商']||'')};
  }).filter(function(x){ return x.code; });
  const meta = {};
  rows('boms').forEach(function(r){
    const c = String(r['BOM品號']).trim();
    meta[c] = {name:String(r['產品名稱']||''), spec:String(r['規格']||'')};
  });
  const grp = {}, order = [];
  rows('lines').forEach(function(r, i){
    const bc = String(r['BOM品號']).trim(), code = String(r['品號']).trim();
    if(!bc || !code) return;
    if(!grp[bc]){ grp[bc] = []; order.push(bc); }
    grp[bc].push({_seq: r['項次']==='' ? i : num(r['項次']), level: Math.max(1, num(r['階層'])||1),
      code:code, name:String(r['品名']||''), spec:String(r['規格']||''),
      qty: r['用量']==='' ? 1 : num(r['用量']), unit:String(r['單位']||'pcs'), note:String(r['備註']||'')});
  });
  const boms = order.map(function(bc){
    const m = meta[bc] || {};
    return {code:bc, name:m.name||'', spec:m.spec||'',
      lines: grp[bc].sort(function(a,b){ return a._seq - b._seq; }).map(function(x){
        return {level:x.level, code:x.code, name:x.name, spec:x.spec, qty:x.qty, unit:x.unit, note:x.note}; })};
  });
  return {ok:true, items:items, boms:boms, rev:Number(sysGet('rev',0))||0};
}

/* 找某單號所在列：回傳 {sh, head, row(試算表列號), vals} */
function mfgFind(key, col, no){
  const sh = sheet(key);
  const last = sh.getLastRow(), lastC = sh.getLastColumn();
  if(last < 2) return null;
  const head = sh.getRange(1,1,1,lastC).getValues()[0].map(String);
  const c = head.indexOf(col);
  const body = sh.getRange(2,1,last-1,lastC).getValues();
  for(let i=0;i<body.length;i++)
    if(String(body[i][c]).trim() === no) return {sh:sh, head:head, row:i+2, vals:body[i]};
  return null;
}
function mfgBump(auth, what){
  const now = nowTS();
  const rev = (Number(sysGet('mfgRev',0))||0) + 1;
  sysSet('mfgRev', rev); sysSet('mfgAt', now); sysSet('mfgBy', (auth.name||'') + '（' + what + '）');
  return rev;
}
function mfgDeny(auth, what){
  return {error: auth.legacy ? '共用密碼為唯讀模式，無法' + what + '。'
                            : '你的權限為「唯讀」，無法' + what + '。', denied:true};
}
function mfgWriteRow(sh, row, key, arr, textCols){
  textCols.forEach(function(h){ markTextCol(sh, row, HEAD[key].indexOf(h)+1, 1); });
  sh.getRange(row, 1, 1, arr.length).setValues([arr]);
}

/* ---------- 製造命令單 ---------- */
function postMo(auth, p){
  if(!canWrite(auth.role)) return mfgDeny(auth, '送出製造命令單');
  const rec = (p && p.rec) || {};
  if(!String(rec.code||'').trim()) return {error:'「料號」必填'};
  if(!(Number(String(rec.qty||'').replace(/,/g,'')) > 0)) return {error:'「數量」要大於 0'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const asked = String(rec.no||'').trim();
    const used = rows('mo').map(function(r){ return r['製令單號']; }).concat(mfgVoidNos('moVoidNos'));
    const no = mfgNextNo('P', mfgYm(rec.date), used);
    rec.no = no;
    const now = nowTS();
    const dateStr = String(rec.date||'').trim() || mfgToday();
    rec.date = dateStr;
    const row = [no, dateStr, String(rec.code||'').trim(), rec.name||'', rec.model||'', String(rec.qty||''),
      rec.serial||'', rec.order||'', rec.due||'', rec.custPo||'', rec.custNo||'', rec.memo||'', rec.mark||'',
      rec.gm||'', rec.mfg||'', rec.sales||'', auth.name||'', now, JSON.stringify(rec)];
    const sh = sheet('mo');
    mfgWriteRow(sh, sh.getLastRow()+1, 'mo', row, ['製令單號','開單日','料號','數量','交期','建立時間']);
    const rev = mfgBump(auth, '送出製令 ' + no);
    sysFlush(); SpreadsheetApp.flush();
    return {ok:true, no:no, asked:asked, rev:rev, at:now};
  } finally { lock.releaseLock(); }
}
function voidMo(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以刪除已送出的製造命令單。', denied:true};
  const no = String((p && p.no) || '').trim(), why = String((p && p.why) || '').trim();
  if(!no) return {error:'沒有指定要刪除的單號'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const f = mfgFind('mo', '製令單號', no);
    if(!f) return {error:'找不到製令單號 ' + no + '，可能已經被別人刪掉了，請按 ↻ 重新讀取'};
    const saved = String(f.vals[f.head.indexOf('資料JSON')]||'');
    f.sh.deleteRow(f.row);
    const now = nowTS();
    sheet('hist').appendRow([now, '刪除製造命令單 '+no+(why?'（'+why+'）':''), 0, 1, 0, 0, 0,
      auth.name||'', JSON.stringify({mo:saved})]);
    const vn = mfgVoidNos('moVoidNos'); if(vn.indexOf(no) < 0){ vn.push(no); sysSet('moVoidNos', vn.slice(-800).join(',')); }
    const rev = mfgBump(auth, '刪除製令 ' + no);
    sysFlush(); SpreadsheetApp.flush();
    return {ok:true, no:no, rev:rev};
  } finally { lock.releaseLock(); }
}

/* ---------- 工單成套發 ---------- */
function kitClean(rec){
  rec = rec || {};
  rec.items = (rec.items || []).map(function(it){
    return {code:String(it.code||'').trim(), name:String(it.name||''), qty:String(it.qty||'').trim(),
            unit:String(it.unit||''), memo:String(it.memo||''), per:it.per === undefined ? '' : it.per};
  }).filter(function(it){ return it.code || it.name || it.qty; });
  return rec;
}
function kitRow(no, rec, auth, now, keep){
  keep = keep || {};
  const its = rec.items || [];
  const brief = its.map(function(it){ return (it.code||it.name) + '×' + it.qty + (it.unit||''); }).join('；');
  return [no, rec.mo||'', rec.dept||'', rec.postDate||'', rec.opSeq||'', keep.posted || '否',
    String(rec.pcode||'').trim(), rec.pname||'', String(rec.pqty||''), its.length,
    brief.length > 45000 ? brief.slice(0,45000) + '…' : brief, keep.ppNo || '',
    rec.maker||'', rec.approver||'', rec.taker||'', rec.worker||'', rec.memo||'',
    keep.by || auth.name || '', keep.at || now, keep.confirmBy || '', keep.confirmAt || '', JSON.stringify(rec)];
}
const KIT_TEXT = ['發料單號','製令單號','扣帳日期','生產料號','生產數量','領料單號','建立時間','確認時間'];
/* 送出（新單）或修改（尚未扣帳的單，p.editNo） */
function postKit(auth, p){
  if(!canWrite(auth.role)) return mfgDeny(auth, '送出工單成套發');
  const rec = kitClean(p && p.rec);
  if(!String(rec.pcode||'').trim()) return {error:'「生產品名/料號」必填'};
  if(!(Number(String(rec.pqty||'').replace(/,/g,'')) > 0)) return {error:'「生產數量」要大於 0'};
  if(!rec.items.length) return {error:'請至少有一項發料品項'};
  const bad = rec.items.filter(function(it){ return !it.code || !(Number(it.qty) > 0); });
  if(bad.length) return {error:'每一項都要有料號與大於 0 的數量（第 ' + bad.map(function(it){ return rec.items.indexOf(it)+1; }).join('、') + ' 項）'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const now = nowTS();
    const editNo = String((p && p.editNo) || '').trim();
    const sh = sheet('kit');
    if(editNo){
      const f = mfgFind('kit', '發料單號', editNo);
      if(!f) return {error:'找不到發料單號 ' + editNo + '，可能已經被刪掉了'};
      if(String(f.vals[f.head.indexOf('扣帳否')]) === '是') return {error:editNo + ' 已經確認扣帳，不能再修改；要改請管理員先「取消扣帳」'};
      rec.no = editNo;
      const keep = {by:String(f.vals[f.head.indexOf('填表人')]||''), at:mfgStr(f.vals[f.head.indexOf('建立時間')])};
      mfgWriteRow(sh, f.row, 'kit', kitRow(editNo, rec, auth, now, keep), KIT_TEXT);
      const rev = mfgBump(auth, '修改發料 ' + editNo);
      sysFlush(); SpreadsheetApp.flush();
      return {ok:true, no:editNo, edited:true, rev:rev, at:now};
    }
    const asked = String(rec.no||'').trim();
    const used = rows('kit').map(function(r){ return r['發料單號']; }).concat(mfgVoidNos('kitVoidNos'));
    const no = mfgNextNo('F', mfgYm(rec.postDate), used);
    rec.no = no;
    mfgWriteRow(sh, sh.getLastRow()+1, 'kit', kitRow(no, rec, auth, now), KIT_TEXT);
    const rev = mfgBump(auth, '送出發料 ' + no);
    sysFlush(); SpreadsheetApp.flush();
    return {ok:true, no:no, asked:asked, rev:rev, at:now};
  } finally { lock.releaseLock(); }
}
/* 確認成套發：開一張「領料」單扣掉每個料的庫存，並把這張發料單標成已扣帳 */
function confirmKit(auth, p){
  if(!canWrite(auth.role)) return mfgDeny(auth, '確認扣帳');
  const no = String((p && p.no) || '').trim();
  if(!no) return {error:'沒有指定發料單號'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const f = mfgFind('kit', '發料單號', no);
    if(!f) return {error:'找不到發料單號 ' + no};
    const H = function(h){ return f.head.indexOf(h); };
    if(String(f.vals[H('扣帳否')]) === '是')
      return {error:no + ' 已經扣帳過了（領料單 ' + f.vals[H('領料單號')] + '），不會重複扣'};
    const rec = mfgJSON(f.vals[H('資料JSON')], {});
    const lines = (rec.items || []).filter(function(it){ return String(it.code||'').trim() && Number(it.qty) > 0; })
      .map(function(it){ return {code:String(it.code).trim(), qty:Number(it.qty), unit:it.unit||'', note:it.memo||''}; });
    if(!lines.length) return {error:no + ' 沒有可扣帳的品項'};
    const reason = '工單成套發 ' + no + (rec.mo ? '（製令 ' + rec.mo + '）' : '');
    const res = postOrder(auth, {order:{type:'領料', reason:reason, dept:'製造部', house:'',
      taker: rec.taker || rec.dept || '', memo:'生產 ' + (rec.pcode||'') + ' × ' + (rec.pqty||'') + (rec.dept ? '，' + rec.dept : ''),
      lines:lines}}, {locked:true, maxLines:1000});
    if(res.error) return res;
    const now = nowTS(), today = mfgToday();
    rec.posted = '是'; rec.postDate = today; rec.ppNo = res.no;
    const row = f.vals.slice(0, HEAD.kit.length);
    while(row.length < HEAD.kit.length) row.push('');
    row[H('扣帳否')] = '是'; row[H('扣帳日期')] = today; row[H('領料單號')] = res.no;
    row[H('確認人')] = auth.name || ''; row[H('確認時間')] = now; row[H('資料JSON')] = JSON.stringify(rec);
    for(let i=0;i<row.length;i++) if(row[i] instanceof Date) row[i] = mfgStr(row[i]);
    mfgWriteRow(f.sh, f.row, 'kit', row, KIT_TEXT);
    const mrev = mfgBump(auth, '確認扣帳 ' + no + ' → ' + res.no);
    sysFlush(); SpreadsheetApp.flush();
    return Object.assign({}, res, {ok:true, kitNo:no, ppNo:res.no, mfgRev:mrev, postDate:today});
  } finally { lock.releaseLock(); }
}
/* 刪除工單成套發（僅管理員）；p.keep=true 只「取消扣帳」：回沖領料單、單子留著改回未扣帳 */
function voidKit(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以刪除或取消扣帳。', denied:true};
  const no = String((p && p.no) || '').trim(), why = String((p && p.why) || '').trim();
  const keep = !!(p && p.keep);
  if(!no) return {error:'沒有指定發料單號'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const f = mfgFind('kit', '發料單號', no);
    if(!f) return {error:'找不到發料單號 ' + no + '，可能已經被別人刪掉了，請按 ↻ 重新讀取'};
    const H = function(h){ return f.head.indexOf(h); };
    const ppNo = String(f.vals[H('領料單號')]||'').trim();
    const posted = String(f.vals[H('扣帳否')]) === '是';
    if(keep && !posted) return {error:no + ' 還沒扣帳，不需要取消'};
    let vres = null;
    if(posted && ppNo){
      vres = voidOrder(auth, {no:ppNo, why:(keep ? '取消扣帳 ' : '刪除工單成套發 ') + no + (why ? '：' + why : '')}, {locked:true});
      if(vres.error && !/找不到單號/.test(vres.error)) return vres;
    }
    const now = nowTS();
    if(keep){
      const rec = mfgJSON(f.vals[H('資料JSON')], {});
      rec.posted = '否'; rec.ppNo = '';
      const row = f.vals.slice(0, HEAD.kit.length);
      while(row.length < HEAD.kit.length) row.push('');
      row[H('扣帳否')] = '否'; row[H('領料單號')] = ''; row[H('確認人')] = ''; row[H('確認時間')] = '';
      row[H('資料JSON')] = JSON.stringify(rec);
      for(let i=0;i<row.length;i++) if(row[i] instanceof Date) row[i] = mfgStr(row[i]);
      mfgWriteRow(f.sh, f.row, 'kit', row, KIT_TEXT);
      sheet('hist').appendRow([now, '取消扣帳 工單成套發 '+no+'（回沖領料單 '+ppNo+'）'+(why?'：'+why:''), 0, 0, 0, 0, 1, auth.name||'', '']);
    }else{
      const saved = String(f.vals[H('資料JSON')]||'');
      f.sh.deleteRow(f.row);
      sheet('hist').appendRow([now, '刪除工單成套發 '+no+(ppNo&&posted?'（並回沖領料單 '+ppNo+'）':'')+(why?'（'+why+'）':''),
        0, 1, 0, 0, 0, auth.name||'', JSON.stringify({kit:saved})]);
      const vn = mfgVoidNos('kitVoidNos'); if(vn.indexOf(no) < 0){ vn.push(no); sysSet('kitVoidNos', vn.slice(-800).join(',')); }
    }
    const rev = mfgBump(auth, (keep ? '取消扣帳 ' : '刪除發料 ') + no);
    sysFlush(); SpreadsheetApp.flush();
    return {ok:true, no:no, kept:keep, rev:rev, ppNo:ppNo, reversed: !!(vres && vres.ok),
      stock: vres && vres.stock ? vres.stock : []};
  } finally { lock.releaseLock(); }
}

/* ============================================================
   使用者與登入
   ============================================================ */

/* 讀出使用者，附帶試算表列號以便單列更新 */
function userRows(){
  const sh = sheet('users');
  const last = sh.getLastRow();
  if(last < 2) return [];
  const head = HEAD.users;
  const vals = sh.getRange(2,1,last-1,head.length).getValues();
  const out = [];
  for(let i=0;i<vals.length;i++){
    const o = {_row: i+2};
    head.forEach(function(h,j){ o[h] = vals[i][j]; });
    if(String(o['ID']||'').trim()==='' && String(o['Email']||'').trim()==='') continue;
    out.push(o);
  }
  return out;
}
function userByEmail(email){
  const e = String(email||'').trim().toLowerCase();
  return userRows().find(function(u){ return String(u['Email']).trim().toLowerCase() === e; }) || null;
}
function userById(id){
  const s = String(id||'');
  return userRows().find(function(u){ return String(u['ID']) === s; }) || null;
}
function setUserCell(row, field, value){
  sheet('users').getRange(row, HEAD.users.indexOf(field)+1).setValue(value);
}
function newId(){ return Utilities.getUuid().replace(/-/g,'').slice(0,10); }
function nowTS(){ return Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd HH:mm:ss'); }

/* 密碼以 SHA-256 加鹽雜湊存放，試算表裡看不到明碼 */
function hashPw(pw, salt){
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
                String(salt) + '|' + String(pw) + '|' + TOKEN_SECRET, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(raw);
}
function b64u(s){ return Utilities.base64EncodeWebSafe(s).replace(/=+$/,''); }
function sign(payload){
  const raw = Utilities.computeHmacSha256Signature(payload, TOKEN_SECRET);
  return Utilities.base64EncodeWebSafe(raw).replace(/=+$/,'');
}
function makeToken(id){
  const payload = id + '|' + (Date.now() + TOKEN_DAYS*86400000);
  return b64u(payload) + '.' + sign(payload);
}
/* 憑證剩不到一半效期就換一張新的：常用系統的人就不會用到一半突然被登出 */
function renewToken(tk, auth){
  if(!auth || !auth.id || auth.legacy) return '';
  try{
    var parts = String(tk||'').split('.');
    if(parts.length !== 2) return '';
    var payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString();
    var exp = Number(payload.split('|')[1]);
    if(!exp) return '';
    if((exp - Date.now()) < (TOKEN_DAYS * 86400000 / 2)) return makeToken(String(auth.id));
  }catch(e){}
  return '';
}
function readToken(token){
  const parts = String(token||'').split('.');
  if(parts.length !== 2) return null;
  let payload;
  try{ payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString(); }
  catch(e){ return null; }
  if(sign(payload) !== parts[1]) return null;
  const seg = payload.split('|');
  if(Number(seg[1]) < Date.now()) return null;
  return seg[0];
}

/* 驗證請求身分 → {role, name, id, legacy} 或 {error} */
function authOf(body){
  const tk = body && body.token;
  if(tk){
    const id = readToken(tk);
    if(!id) return {error:'登入已過期，請重新登入', needLogin:true};
    const u = userById(id);
    if(!u) return {error:'帳號不存在，請重新登入', needLogin:true};
    const st = String(u['狀態']||'');
    if(st === 'pending')  return {error:'你的帳號尚待管理員審核', needLogin:true};
    if(st !== 'active')   return {error:'此帳號已停用，請聯絡管理員', needLogin:true};
    return {id:String(u['ID']), name:String(u['姓名']||''), email:String(u['Email']||''),
            role:String(u['角色']||'viewer')};
  }
  return {error:'請先登入', needLogin:true};
}
function profileOf(u){
  return {id:String(u['ID']), email:String(u['Email']), name:String(u['姓名']||''),
          role:String(u['角色']||'viewer'), roleName: ROLES[String(u['角色']||'viewer')] || '唯讀',
          status:String(u['狀態']||'')};
}

/* ---------- 註冊（註冊後待審核，管理員核准才能登入；ADMIN_EMAIL 自動成為管理員） ---------- */
function acRegister(p){
  const email = String(p.email||'').trim().toLowerCase();
  const name  = String(p.name||'').trim();
  const pw    = String(p.password||'');
  if(!email || !name || !pw) return {error:'姓名、Email 與密碼皆為必填'};
  if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return {error:'Email 格式不正確'};
  if(pw.length < 6) return {error:'密碼至少 6 個字元'};
  if(userByEmail(email)) return {error:'此 Email 已註冊過，請直接登入或請管理員重設密碼'};

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try{
    if(userByEmail(email)) return {error:'此 Email 已註冊過'};
    const first  = userRows().length === 0;
    const isBoss = (email === String(ADMIN_EMAIL).toLowerCase()) || first;
    const id = newId();
    sheet('users').appendRow([id, email, name, hashPw(pw, id),
      isBoss ? 'admin' : DEFAULT_ROLE, isBoss ? 'active' : DEFAULT_STATUS,
      nowTS(), '', isBoss ? '系統自動設為管理員' : '']);
    SpreadsheetApp.flush();
    if(!isBoss && DEFAULT_STATUS !== 'active')
      return {ok:true, pending:true, message:'申請已送出，請通知管理員核准；核准後即可登入'};
    return {ok:true, token: makeToken(id), profile: profileOf(userById(id))};
  } finally { lock.releaseLock(); }
}

/* ---------- 登入 ---------- */
function acLogin(p){
  const email = String(p.email||'').trim().toLowerCase();
  const pw    = String(p.password||'');
  if(!email || !pw) return {error:'請輸入 Email 與密碼'};
  const u = userByEmail(email);
  if(!u) return {error:'查無此 Email，請先註冊'};
  if(String(u['密碼']) !== hashPw(pw, String(u['ID']))) return {error:'密碼錯誤'};
  const st = String(u['狀態']||'');
  if(st === 'pending') return {error:'你的帳號尚待管理員審核，核准後才能登入'};
  if(st !== 'active')  return {error:'此帳號已停用，請聯絡管理員'};
  setUserCell(u._row, '最後登入', nowTS());
  return {ok:true, token: makeToken(String(u['ID'])), profile: profileOf(u)};
}

/* ---------- 修改自己的密碼 ---------- */
function acChangePw(auth, p){
  if(auth.legacy || !auth.id) return {error:'共用密碼模式無法修改密碼，請先註冊個人帳號'};
  const u = userById(auth.id);
  if(!u) return {error:'帳號不存在'};
  if(String(u['密碼']) !== hashPw(String(p.oldPassword||''), String(u['ID'])))
    return {error:'原密碼錯誤'};
  const np = String(p.newPassword||'');
  if(np.length < 6) return {error:'新密碼至少 6 個字元'};
  setUserCell(u._row, '密碼', hashPw(np, String(u['ID'])));
  return {ok:true, message:'密碼已更新'};
}

/* ---------- 管理員：使用者清單／審核／角色／停用／重設密碼／刪除 ---------- */
function acListUsers(auth){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以檢視使用者清單'};
  return {ok:true, users: userRows().map(function(u){
    return {id:String(u['ID']), email:String(u['Email']), name:String(u['姓名']||''),
            role:String(u['角色']||'viewer'), status:String(u['狀態']||''),
            createdAt: fmtTS(u['建立時間']), lastLogin: fmtTS(u['最後登入']),
            note:String(u['備註']||'')};
  })};
}
function acSetUser(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以變更使用者設定'};
  const u = userById(p.id);
  if(!u) return {error:'查無此使用者'};
  if(p.role !== undefined && p.role !== null && p.role !== ''){
    if(!ROLES[p.role]) return {error:'角色不正確'};
    if(String(u['ID']) === String(auth.id) && p.role !== 'admin')
      return {error:'不能把自己降級，請由另一位管理員操作'};
    setUserCell(u._row, '角色', p.role);
  }
  if(p.status !== undefined && p.status !== null && p.status !== ''){
    if(['pending','active','disabled'].indexOf(p.status) < 0) return {error:'狀態不正確'};
    if(String(u['ID']) === String(auth.id) && p.status !== 'active')
      return {error:'不能停用自己的帳號'};
    setUserCell(u._row, '狀態', p.status);
  }
  if(p.note !== undefined) setUserCell(u._row, '備註', String(p.note||''));
  return {ok:true};
}
function acResetPw(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以重設密碼'};
  const u = userById(p.id);
  if(!u) return {error:'查無此使用者'};
  const np = String(p.newPassword||'');
  if(np.length < 6) return {error:'新密碼至少 6 個字元'};
  setUserCell(u._row, '密碼', hashPw(np, String(u['ID'])));
  return {ok:true, message:'已重設密碼，請把新密碼告知該同事'};
}
function acDelUser(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以刪除帳號'};
  const u = userById(p.id);
  if(!u) return {error:'查無此使用者'};
  if(String(u['ID']) === String(auth.id)) return {error:'不能刪除自己的帳號'};
  sheet('users').deleteRow(u._row);
  return {ok:true};
}

/* ---------- HTTP ---------- */
function out(obj){
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================================================
   讀取快取（2026-12-02）
   問題：每次 load／loadItems／otLoad 都把整張試算表讀一遍，一次要好幾秒；
         多人同時開頁面＋訂單頁每 90 秒輪詢，Apps Script 的請求就開始排隊，
         前端等超過 25 秒便顯示「雲端連線失敗」。
   做法：把讀出來的結果壓縮後放進 CacheService（20 分鐘），快取鍵帶「世代號」；
         任何會寫入的指令執行完都換新世代號（doPost 統一處理），舊快取自然失效。
         有人直接改試算表時，由 onSheetEdit 觸發器換世代號（需執行一次 installCacheTriggers）。
   ============================================================ */
const CACHE_TTL   = 1200;      // 秒；最長 21600
const CACHE_CHUNK = 90000;     // CacheService 單一值上限 100KB，切小一點
/* 純讀取的指令：執行後不必清快取。不在這張表裡的一律視為可能寫入 */
const CACHE_READ_ACTIONS = {ping:1, me:1, load:1, loadItems:1, loadEcr:1, loadPr:1, loadGr:1,
  loadShip:1, loadPo:1, loadMfg:1, loadBomLite:1, loadSerial:1, listUsers:1, otLoad:1, login:1, loadAsset:1, cxLoad:1, cxQuoteLoad:1};

function cacheGen_(){
  const c = CacheService.getScriptCache();
  let g = c.get('cacheGen');
  if(!g){ g = String(Date.now()); c.put('cacheGen', g, 21600); }
  return g;
}
/* 換世代號：之後的讀取都會重新從試算表讀 */
function cacheBust(){
  try{ CacheService.getScriptCache().put('cacheGen', String(Date.now())+'_'+Math.floor(Math.random()*1e6), 21600); }
  catch(e){}
}
function cacheGetJSON_(key){
  try{
    const c = CacheService.getScriptCache();
    const head = c.get(key);
    if(!head) return null;
    const n = Number(head);
    if(!(n > 0)) return null;
    const ks = []; for(let i=0;i<n;i++) ks.push(key+'#'+i);
    const parts = c.getAll(ks);
    let b64 = '';
    for(let i=0;i<n;i++){ const v = parts[ks[i]]; if(v == null) return null; b64 += v; }
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip');
    return JSON.parse(Utilities.ungzip(blob).getDataAsString('UTF-8'));
  }catch(e){ return null; }
}
function cachePutJSON_(key, obj){
  try{
    const gz  = Utilities.gzip(Utilities.newBlob(JSON.stringify(obj), 'application/json'));
    const b64 = Utilities.base64Encode(gz.getBytes());
    const n = Math.ceil(b64.length / CACHE_CHUNK);
    if(n > 80) return;                       /* 太大就不快取，照舊直接讀 */
    const m = {};
    for(let i=0;i<n;i++) m[key+'#'+i] = b64.substr(i*CACHE_CHUNK, CACHE_CHUNK);
    const c = CacheService.getScriptCache();
    c.putAll(m, CACHE_TTL);
    c.put(key, String(n), CACHE_TTL);        /* 最後才寫目錄，避免讀到半套 */
  }catch(e){}
}
/* 先找快取，沒有才執行 fn() 讀試算表並存起來 */
function cachedRead(name, fn){
  const key = 'c_' + name + '_' + cacheGen_();
  const hit = cacheGetJSON_(key);
  if(hit) return hit;
  const val = fn();
  cachePutJSON_(key, val);
  return val;
}
/* 有人直接在試算表上修改 → 清快取（installCacheTriggers 會裝成可安裝的 onEdit 觸發器） */
function onSheetEdit(e){ cacheBust(); }
function onSheetChange(e){ cacheBust(); }
/* 每 5 分鐘：快取空了就先讀好，第一位使用者不必等 */
function warmCacheJob(){
  cachedRead('state', readState);
  cachedRead('items', loadItemsData_);
  cachedRead('ot', otShared_);
}
/* 在 Apps Script 編輯器選這個函式按「執行」一次即可（會先刪掉舊的同名觸發器） */
function installCacheTriggers(){
  ScriptApp.getProjectTriggers().forEach(function(t){
    const h = t.getHandlerFunction();
    if(h === 'onSheetEdit' || h === 'onSheetChange' || h === 'warmCacheJob') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(SHEET_ID).onEdit().create();
  ScriptApp.newTrigger('onSheetChange').forSpreadsheet(SHEET_ID).onChange().create();
  ScriptApp.newTrigger('warmCacheJob').timeBased().everyMinutes(5).create();
  cacheBust(); warmCacheJob();
  return '已安裝：onSheetEdit、onSheetChange、warmCacheJob（每 5 分鐘）';
}

function doGet(e){
  const p = (e && e.parameter) || {};
  if(p.action === 'ping')
    return out({ok:true, needLogin:true, legacyPw: LEGACY_PW_ENABLED});
  const auth = authOf(p);
  if(auth.error) return out(auth);
  return out(Object.assign(cachedRead('state', readState), {auth:{role:auth.role, name:auth.name, legacy:!!auth.legacy}}));
}

/* 所有 POST 都先經過這裡：寫入類指令跑完就換快取世代號（不論成功或失敗，寧可多清） */
function doPost(e){
  let action = '';
  try{ action = String(JSON.parse(e.postData.contents).action || ''); }catch(err){}
  try{ return doPostMain_(e); }
  /* cx（客戶清單）的資料沒有放進共用快取，寫入時不必讓大家的快取失效 */
  finally{ if(!CACHE_READ_ACTIONS[action] && action.indexOf('cx') !== 0) cacheBust(); }
}

function doPostMain_(e){
  let body = {};
  try{ body = JSON.parse(e.postData.contents); }catch(err){ return out({error:'資料格式錯誤'}); }
  const action = body.action;

  /* --- 免登入即可呼叫 --- */
  if(action === 'ping')     return out({ok:true, legacyPw: LEGACY_PW_ENABLED});
  if(action === 'register') return out(acRegister(body));
  if(action === 'login')    return out(acLogin(body));

  /* --- 以下都需要身分 --- */
  const auth = authOf(body);
  if(auth.error) return out(auth);

  if(action === 'me')         return out({ok:true, role:auth.role, name:auth.name,
                                          email:auth.email, legacy:!!auth.legacy,
                                          id:auth.id||'', sales:cxAllowed(auth),
                                          token: renewToken(body.token, auth),
                                          roleName: ROLES[auth.role]||'唯讀'});
  /* 不能放在公開網頁裡的內容（工廠 3D、表單範例），存在編輯器的「內部資源」檔，不上 GitHub */
  if(action === 'loadAsset'){
    const nm = String(body.name||'');
    if(typeof PRIVATE_ASSETS === 'undefined' || !Object.prototype.hasOwnProperty.call(PRIVATE_ASSETS, nm))
      return out({error:'找不到內部資源：' + nm});
    return out({ok:true, data: PRIVATE_ASSETS[nm]});
  }
  if(action === 'changePw')   return out(acChangePw(auth, body));
  if(action === 'postOrder')  return out(postOrder(auth, body));
  if(action === 'voidOrder')  return out(voidOrder(auth, body));
  if(action === 'setOrderReason') return out(setOrderReason(auth, body));
  if(action === 'setStaff')   return out(acSetStaff(auth, body));
  if(action === 'listUsers')  return out(acListUsers(auth));
  if(action === 'setUser')    return out(acSetUser(auth, body));
  if(action === 'resetPw')    return out(acResetPw(auth, body));
  if(action === 'delUser')    return out(acDelUser(auth, body));

  if(action === 'loadEcr')
    return out({ok:true, records:readEcr(), rev:Number(sysGet('ecrRev',0))||0,
                updatedAt:fmtTS(sysGet('ecrAt','')), updatedBy:String(sysGet('ecrBy',''))});
  if(action === 'postEcr')    return out(postEcr(auth, body));
  if(action === 'voidEcr')    return out(voidEcr(auth, body));

  /* 請購單／其他表單用：只回料號主檔的幾個欄位，比整包 load 輕很多 */
  if(action === 'loadItems')
    return out(cachedRead('items', loadItemsData_));

  if(action === 'loadPr')
    return out({ok:true, records:readPr(), reg:readPrReg(), voidNos:prVoidNos(),
                rev:Number(sysGet('prRev',0))||0,
                updatedAt:fmtTS(sysGet('prAt','')), updatedBy:String(sysGet('prBy',''))});
  if(action === 'postPr')     return out(postPr(auth, body));
  if(action === 'voidPr')     return out(voidPr(auth, body));
  if(action === 'editPr')     return out(editPr(auth, body));
  if(action === 'importPrReg') return out(importPrReg(auth, body));

  if(action === 'loadGr')
    return out({ok:true, records:readGr(), voidNos:grVoidNos(),
                rev:Number(sysGet('grRev',0))||0,
                updatedAt:fmtTS(sysGet('grAt','')), updatedBy:String(sysGet('grBy',''))});
  if(action === 'postGr')     return out(postGr(auth, body));
  if(action === 'voidGr')     return out(voidGr(auth, body));

  if(action === 'loadShip')
    return out({ok:true, records:readShip(), voidNos:shipVoidNos(),
                rev:Number(sysGet('shipRev',0))||0,
                updatedAt:fmtTS(sysGet('shipAt','')), updatedBy:String(sysGet('shipBy',''))});
  if(action === 'postShip')   return out(postShip(auth, body));
  if(action === 'voidShip')   return out(voidShip(auth, body));

  /* 採購單（form-po.html） */
  if(action === 'loadPo')
    return out({ok:true, records:readPo(), voidNos:poVoidNos(),
                rev:Number(sysGet('poRev',0))||0,
                updatedAt:fmtTS(sysGet('poAt','')), updatedBy:String(sysGet('poBy',''))});
  if(action === 'postPo')     return out(postPo(auth, body));
  if(action === 'voidPo')     return out(voidPo(auth, body));

  /* 製造命令單／工單成套發（form-mo.html、form-kit.html） */
  if(action === 'loadMfg')     return out(loadMfg());
  if(action === 'loadBomLite') return out(loadBomLite());
  if(action === 'postMo')      return out(postMo(auth, body));
  if(action === 'voidMo')      return out(voidMo(auth, body));
  if(action === 'postKit')     return out(postKit(auth, body));
  if(action === 'confirmKit')  return out(confirmKit(auth, body));
  if(action === 'voidKit')     return out(voidKit(auth, body));

  if(action === 'loadSerial') return out(readSerial());

  if(action === 'saveSerial'){
    if(!canWrite(auth.role))
      return out({error: auth.legacy
        ? '共用密碼為唯讀模式，無法儲存。請註冊個人帳號並請管理員給予「編輯」權限。'
        : '你的權限為「唯讀」，無法儲存資料。請聯絡管理員調整權限。', denied:true});
    const curRev = Number(sysGet('serialRev',0))||0;
    if(body.baseRev !== undefined && body.baseRev !== null &&
       Number(body.baseRev) !== curRev && !body.force){
      return out({conflict:true, serverRev:curRev,
                  updatedAt:fmtTS(sysGet('serialAt','')),
                  updatedBy:String(sysGet('serialBy',''))});
    }
    try{
      const rev = writeSerial(body.payload||[], auth.name || body.who || '', body.factories);
      return out({ok:true, rev:rev, updatedAt:fmtTS(sysGet('serialAt','')),
                  factories:readSerialFacs()});
    }catch(err){
      return out({error:'寫入失敗：'+err.message});
    }
  }

  if(action === 'load'){
    const authInfo = {id:auth.id, role:auth.role, name:auth.name, email:auth.email,
                      legacy:!!auth.legacy, roleName: ROLES[auth.role]||'唯讀'};
    /* 前端把手上的版本號一起送來；跟雲端一樣就不必重讀那 6 張表，
       直接請它沿用本機快取。舊版前端不送 haveRev，照舊回完整資料。 */
    const curRev = Number(sysGet('rev',0))||0;
    if(body.haveRev !== undefined && body.haveRev !== null &&
       Number(body.haveRev) === curRev && curRev > 0){
      return out({notModified:true, rev:curRev,
                  updatedAt:fmtTS(sysGet('updatedAt','')),
                  updatedBy:String(sysGet('updatedBy','')),
                  auth:authInfo});
    }
    return out(Object.assign(cachedRead('state', readState), {auth:authInfo}));
  }

  if(action === 'save'){
    if(!canWrite(auth.role))
      return out({error: auth.legacy
        ? '共用密碼為唯讀模式，無法儲存。請註冊個人帳號並請管理員給予「編輯」權限。'
        : '你的權限為「唯讀」，無法儲存資料。請聯絡管理員調整權限。', denied:true});
    const st = body.payload || {};
    const cur = Number(sysGet('rev',0))||0;
    if(body.baseRev !== undefined && body.baseRev !== null &&
       Number(body.baseRev) !== cur && !body.force){
      return out({conflict:true, serverRev:cur,
                  updatedAt:fmtTS(sysGet('updatedAt','')), updatedBy:String(sysGet('updatedBy',''))});
    }
    try{
      const rev = writeState(st, auth.name || body.who || '');
      return out({ok:true, rev:rev, updatedAt:fmtTS(sysGet('updatedAt',''))});
    }catch(err){
      return out({error:'寫入失敗：'+err.message});
    }
  }
  /* 跨部門訂單系統（orders.html） */
  if(String(action).indexOf('ot') === 0){
    try{ const r = otRoute(action, auth, body); if(r) return out(r); }
    catch(err){ return out({error:'訂單系統錯誤：'+err.message}); }
  }
  /* 業務相關：客戶清單（customers.html），權限在 cxRoute 統一檢查 */
  if(String(action).indexOf('cx') === 0){
    try{ const r = cxRoute(action, auth, body); if(r) return out(r); }
    catch(err){ return out({error:'客戶清單錯誤：'+err.message}); }
  }
  return out({error:'未知的指令：'+action});
}

/* ============================================================
   每日自動備份：把整份試算表複製到 Drive「BOM資料庫_自動備份」資料夾，保留最近 30 份
   啟用方式：在 Apps Script 編輯器選 installBackupTrigger → 按「執行」一次（會要求 Drive 權限）
   之後每天凌晨 2～3 點自動執行；想先試一次可直接執行 dailyBackup
   ============================================================ */
const BACKUP_FOLDER = 'BOM資料庫_自動備份';
const BACKUP_KEEP   = 30;

function dailyBackup(){
  const file = DriveApp.getFileById(ss().getId());
  const it = DriveApp.getFoldersByName(BACKUP_FOLDER);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER);
  const stamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd_HHmm');
  const rev = Number(sysGet('rev', 0)) || 0;
  file.makeCopy(ss().getName() + '_自動備份_' + stamp + '_rev' + rev, folder);
  /* 只保留最近 BACKUP_KEEP 份，較舊的移到垃圾桶（30 天內仍可從垃圾桶救回） */
  const all = [];
  const fs = folder.getFiles();
  while(fs.hasNext()){ const f = fs.next(); all.push({f:f, t:f.getDateCreated().getTime()}); }
  all.sort(function(a,b){ return b.t - a.t; });
  all.slice(BACKUP_KEEP).forEach(function(x){ x.f.setTrashed(true); });
  return folder.getUrl();
}

function installBackupTrigger(){
  ScriptApp.getProjectTriggers().forEach(function(t){
    if(t.getHandlerFunction() === 'dailyBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(2)
    .inTimezone('Asia/Taipei').create();
  const url = dailyBackup();          /* 立刻先備份一次，確認權限與資料夾都正常 */
  Logger.log('每日備份已啟用，備份資料夾：' + url);
}

/* ============================================================
   跨部門訂單系統（OrderTracking 移植版）2026/10/16
   原系統：OrderTracking v1.19.3（Google 試算表選單＋對話框）
   移植後：orders.html ＋ 本段 API，帳號沿用全站共用帳號

   角色：依「人員部門對照表」的部門自動對應（OT_DEPT_ROLE）
         網站管理員＝訂單管理員；取貨者由建單時從人員清單指定
   狀態：新訂單 → 製造排程中 → 製造中 → 待收貨 → 已結案
   寄信：MailApp（第一次部署前要在編輯器執行 otAuthorize 一次）
   逾期：installOtTrigger 執行一次 → 每天 08:00 檢查，每 4 個工作天寄一次提醒
   ============================================================ */
SH.ot = '訂單追蹤';
HEAD.ot = ['訂單編號','種類','狀態','用途','需求日期','建立日期','建立者','取貨者','製造者',
           '預計完工日','狀態變更時間','品項摘要','備註','建立時間','最後修改','最後修改者',
           '品項JSON','紀錄JSON','溝通JSON'];

const OT_PAGE_URL   = 'https://kalvin7775-spec.github.io/bom-system/orders.html';
const OT_MAIL_ON    = true;          /* 暫時不想寄信就改成 false */
const OT_STALL_DAYS = 4;             /* 排程停滯／待收貨擱置超過幾個日曆天就提醒 */
const OT_CHECK_EVERY= 4;             /* 每幾個工作天寄一次逾期提醒 */
/* 部門 → 訂單角色。沒列到的部門：可看、可留言、被指定為取貨者時可結案 */
const OT_DEPT_ROLE  = {'業務部':'creator', '研發部':'creator', '管理部':'creator', '製造部':'maker'};
const OT_ST = ['新訂單','製造排程中','製造中','待收貨','已結案'];
const OT_TYPES = {
  SAMPLE:{name:'安德斯樣品', re:/^\d{2}-\d{3}-[A-Za-z0-9]+$/, ex:'26-016-A'},
  ORDER: {name:'安德斯訂單', re:/^O\d{9}$/,                ex:'O202610001'},
  RD:    {name:'其他樣品',   re:/^RD-\d{8}-\d{2}$/,         ex:'RD-20261016-01'}
};

/* ---------- 路由：doPost 收到 ot 開頭的指令都轉來這裡 ---------- */
function otRoute(action, auth, body){
  const p = body.payload || {};
  if(action === 'otLoad')     return otLoad(auth, body.haveRev);
  if(action === 'otCreate')   return otCreate(auth, p);
  if(action === 'otEdit')     return otEdit(auth, p);
  if(action === 'otAdvance')  return otAdvance(auth, p);
  if(action === 'otSetMake')  return otSetMake(auth, p);
  if(action === 'otDelete')   return otDelete(auth, p);
  if(action === 'otComment')  return otComment(auth, p);
  if(action === 'otImport')   return otImport(auth, p);
  if(action === 'otOverdue'){
    if(!isAdmin(auth.role)) return {error:'只有管理員可以手動執行逾期檢查'};
    return otCheckOverdue(true, !!p.dryRun);
  }
  return null;
}

/* ---------- 人員與角色 ---------- */
function otStaffMatch(staff, name){
  name = String(name||'').trim(); if(!name) return null;
  let hit = staff.find(function(s){ return s.name === name || s.alias === name; });
  if(hit) return hit;
  /* 帳號「陳睿豪」對到對照表的「睿豪」：姓名以對照表名字結尾、且至少兩個字 */
  return staff.find(function(s){ return s.name.length >= 2 && name.length > s.name.length &&
                                         name.slice(-s.name.length) === s.name; }) || null;
}
function otPeople(){
  const staff = readStaff();
  const users = userRows().filter(function(u){ return String(u['狀態']) === 'active'; });
  const list = [], seen = {};
  users.forEach(function(u){
    const name = String(u['姓名']||'').trim(); if(!name || seen[name]) return;
    const s = otStaffMatch(staff, name);
    const dept = s ? s.dept : '';
    seen[name] = 1; if(s) seen['#'+s.name] = 1;
    list.push({name:name, dept:dept, alias:s?s.alias:'', role:OT_DEPT_ROLE[dept]||'',
               admin:String(u['角色'])==='admin', account:true, email:String(u['Email']||'').trim()});
  });
  staff.forEach(function(s){
    if(seen['#'+s.name] || seen[s.name]) return;
    list.push({name:s.name, dept:s.dept, alias:s.alias, role:OT_DEPT_ROLE[s.dept]||'',
               admin:false, account:false, email:''});
  });
  return list;
}
function otMe(auth, people){
  const me = (people||otPeople()).find(function(x){ return x.name === auth.name; }) || {};
  const admin = isAdmin(auth.role);
  const w = canWrite(auth.role);
  return {name:auth.name, dept:me.dept||'', admin:admin, write:w,
          creator: w && (admin || me.role === 'creator'),
          maker:   w && (admin || me.role === 'maker')};
}

/* ---------- 讀寫 ---------- */
function otJSON(s, d){ try{ const v = JSON.parse(String(s||'')); return v===null||v===undefined?d:v; }catch(e){ return d; } }
function otFromRow(r){
  return {no:String(r['訂單編號']||'').trim(), type:String(r['種類']||''), status:String(r['狀態']||''),
    purpose:String(r['用途']||''), req:fmtDate(r['需求日期']), created:fmtDate(r['建立日期']),
    creator:String(r['建立者']||''), picker:String(r['取貨者']||''), maker:String(r['製造者']||''),
    est:fmtDate(r['預計完工日']), statusAt:fmtTS(r['狀態變更時間']), brief:String(r['品項摘要']||''),
    memo:String(r['備註']||''), createdAt:fmtTS(r['建立時間']), updatedAt:fmtTS(r['最後修改']),
    updatedBy:String(r['最後修改者']||''),
    items:otJSON(r['品項JSON'],[]), log:otJSON(r['紀錄JSON'],[]), comments:otJSON(r['溝通JSON'],[])};
}
function otToRow(o){
  return [o.no, o.type, o.status, o.purpose||'', o.req||'', o.created||'', o.creator||'', o.picker||'',
    o.maker||'', o.est||'', o.statusAt||'', otBrief(o.items), o.memo||'', o.createdAt||'',
    o.updatedAt||'', o.updatedBy||'', JSON.stringify(o.items||[]), JSON.stringify(o.log||[]),
    JSON.stringify(o.comments||[])];
}
function otBrief(items){
  return (items||[]).map(function(it){ return (it.name||it.code||'') + ' x' + (it.qty||0); }).join('；');
}
function otAll(){ return rows('ot').map(otFromRow); }
function otRowOf(no){
  const sh = sheet('ot'); const last = sh.getLastRow();
  if(last < 2) return -1;
  const ids = sh.getRange(2,1,last-1,1).getDisplayValues();
  for(let i=0;i<ids.length;i++) if(String(ids[i][0]).trim() === no) return i+2;
  return -1;
}
function otGet(no){
  const r = otRowOf(no); if(r < 0) return null;
  const sh = sheet('ot');
  const head = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
  const v = sh.getRange(r,1,1,head.length).getValues()[0];
  const o = {}; head.forEach(function(h,i){ o[h]=v[i]; });
  return {row:r, o:otFromRow(o)};
}
function otPut(o, row){
  const sh = sheet('ot');
  const at = row > 0 ? row : sh.getLastRow()+1;
  const rng = sh.getRange(at, 1, 1, HEAD.ot.length);
  rng.setNumberFormat('@');                 /* 日期、單號一律存純文字，避免時區位移 */
  rng.setValues([otToRow(o)]);
  return at;
}
function otBump(auth, what){
  const now = nowTS();
  sysSet('otRev', (Number(sysGet('otRev',0))||0) + 1);
  sysSet('otAt', now);
  sysSet('otBy', (auth.name||'') + (what?'（'+what+'）':''));
  sysFlush(); SpreadsheetApp.flush();
}
function otVoidNos(){ return otJSON(sysGet('otVoidNos',''), []); }

/* 所有人共用的部分（訂單、人員、作廢號…）放快取；「我是誰」每次另外算 */
function otShared_(){
  return {orders:otAll(), people:otPeople(), voidNos:otVoidNos(),
          rev:Number(sysGet('otRev',0))||0, updatedAt:fmtTS(sysGet('otAt','')),
          updatedBy:String(sysGet('otBy',''))};
}
function otLoad(auth, haveRev){
  const sh = cachedRead('ot', otShared_);
  const people = sh.people || [];
  const me = otMe(auth, people);
  /* 前端手上的版本跟雲端相同：只回「我是誰」，不必整包重傳 */
  if(haveRev !== undefined && haveRev !== null && Number(haveRev) === Number(sh.rev) && sh.rev > 0)
    return {ok:true, notModified:true, rev:sh.rev, updatedAt:sh.updatedAt, updatedBy:sh.updatedBy, me:me};
  return {ok:true, orders:sh.orders, people:people.map(function(x){
            return {name:x.name, dept:x.dept, alias:x.alias, role:x.role, admin:x.admin, account:x.account}; }),
          me:me, voidNos:sh.voidNos, deptRole:OT_DEPT_ROLE,
          rev:sh.rev, updatedAt:sh.updatedAt, updatedBy:sh.updatedBy};
}

/* ---------- 單號 ---------- */
function otTypeOf(no){
  for(const k in OT_TYPES) if(OT_TYPES[k].re.test(no)) return k;
  return '';
}
function otGroupSerial(type, no){
  if(type === 'SAMPLE') return {g:no.slice(0,2),  n:parseInt(no.split('-')[1],10)};
  if(type === 'ORDER')  return {g:no.slice(0,7),  n:parseInt(no.slice(7),10)};
  if(type === 'RD')     return {g:no.slice(0,11), n:parseInt(no.split('-')[2],10)};
  return null;
}
function otUsedNos(){ return otAll().map(function(o){ return o.no; }).concat(otVoidNos()); }
function otMaxSerial(type, group, used){
  let mx = 0;
  used.forEach(function(id){
    id = String(id||'').trim();
    if(otTypeOf(id) !== type) return;
    const gs = otGroupSerial(type, id);
    if(gs && gs.g === group && gs.n > mx) mx = gs.n;
  });
  return mx;
}
function otNextNo(type, used){
  const t = new Date();
  const yy = Utilities.formatDate(t,'Asia/Taipei','yy');
  const ym = Utilities.formatDate(t,'Asia/Taipei','yyyyMM');
  const ymd= Utilities.formatDate(t,'Asia/Taipei','yyyyMMdd');
  if(type === 'SAMPLE') return yy + '-' + ('00'+(otMaxSerial(type, yy, used)+1)).slice(-3) + '-A';
  if(type === 'ORDER'){ const g='O'+ym; return g + ('00'+(otMaxSerial(type, g, used)+1)).slice(-3); }
  if(type === 'RD'){ const g='RD-'+ymd; return g + '-' + ('0'+(otMaxSerial(type, g, used)+1)).slice(-2); }
  return '';
}
/* 手動輸入單號：格式、重複、跳號檢查（跳號回 warnSkip，前端確認後帶 allowSkip 再送一次） */
function otCheckNo(no, used, allowSkip){
  const type = otTypeOf(no);
  if(!type) return {error:'訂單編號格式不符。允許：樣品 26-016-A／訂單 O202610001／其他樣品 RD-20261016-01'};
  if(used.some(function(x){ return String(x).trim().toUpperCase() === no.toUpperCase(); }))
    return {error:'訂單編號 '+no+' 已經用過（含已刪除的單號），請換一個'};
  const gs = otGroupSerial(type, no);
  const mx = otMaxSerial(type, gs.g, used);
  if(gs.n > mx+1 && !allowSkip)
    return {warnSkip:true, message:'同一組（'+gs.g+'）目前最大流水號是 '+mx+'，下一號應為 '+(mx+1)+
            '，你輸入的是 '+gs.n+'。確定要跳號嗎？'};
  return {ok:true, type:type};
}

/* ---------- 建單 / 修改 ---------- */
function otCleanItems(items){
  const out = [];
  (items||[]).forEach(function(it){
    const name = String(it.name||'').trim(), code = String(it.code||'').trim();
    if(!name && !code) return;
    out.push({code:code, name:name, spec:String(it.spec||'').trim(), unit:String(it.unit||'pcs').trim()||'pcs',
              qty:Number(it.qty), remarks:String(it.remarks||'').trim()});
  });
  return out;
}
function otValidate(o){
  if(!o.purpose) return '請選擇或填寫「訂單用途」';
  if(!/^\d{4}\/\d{2}\/\d{2}$/.test(o.req||'')) return '請填寫「需求日期」';
  if(!o.picker) return '請選擇「取貨者」';
  if(!o.items.length) return '請至少填一項品項';
  for(let i=0;i<o.items.length;i++){
    const q = o.items[i].qty;
    if(!(q > 0) || Math.floor(q) !== q) return '第 '+(i+1)+' 項的數量必須是正整數';
  }
  return '';
}
function otCreate(auth, p){
  const me = otMe(auth);
  if(!me.creator) return {error:'只有建立者（業務部／研發部／管理部）或管理員可以建立訂單', denied:true};
  const type = String(p.type||'');
  if(!OT_TYPES[type]) return {error:'請選擇訂單種類'};
  const o = {type:type, status:'新訂單', purpose:String(p.purpose||'').trim(), req:fmtDate(p.req),
             picker:String(p.picker||'').trim(), items:otCleanItems(p.items), memo:String(p.memo||'').trim(),
             maker:'', est:'', log:[], comments:[]};
  const bad = otValidate(o); if(bad) return {error:bad};

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const used = otUsedNos();
    let no = String(p.no||'').trim();
    if(p.auto || !no){
      no = otNextNo(type, used);
    }else{
      const c = otCheckNo(no, used, !!p.allowSkip);
      if(!c.ok) return c;
      if(c.type !== type) return {error:'單號格式與訂單種類不一致（'+OT_TYPES[c.type].name+'）'};
    }
    const now = nowTS();
    o.no = no; o.creator = auth.name; o.created = now.slice(0,10);
    o.createdAt = now; o.updatedAt = now; o.updatedBy = auth.name; o.statusAt = now;
    o.log.push({at:now, by:auth.name, from:'', to:'新訂單', note:'建立訂單'});
    otPut(o, -1);
    let res = {ok:true, no:no, asked:String(p.no||''), order:o};
    otBump(auth, '建立 '+no);
    if(p.submit){
      const a = otAdvanceOne(auth, me, no, {});
      res.advance = a;
      if(a.ok){ res.order = a.order; otBump(auth, '送出 '+no); }
    }
    return res;
  } finally { lock.releaseLock(); }
}
function otEdit(auth, p){
  const no = String(p.no||'').trim();
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const g = otGet(no); if(!g) return {error:'找不到訂單 '+no};
    const o = g.o;
    if(!(isAdmin(auth.role) || (canWrite(auth.role) && o.creator === auth.name)))
      return {error:'只有這張單的建立者（'+o.creator+'）或管理員可以修改', denied:true};
    if(o.status === '已結案') return {error:'已結案的訂單不能修改'};
    if(p.baseAt && o.updatedAt && p.baseAt !== o.updatedAt)
      return {error:'這張單剛剛被 '+o.updatedBy+' 修改過（'+o.updatedAt+'），請重新整理後再改', conflict:true};
    const n = {purpose:String(p.purpose||'').trim(), req:fmtDate(p.req), picker:String(p.picker||'').trim(),
               items:otCleanItems(p.items), memo:String(p.memo||'').trim()};
    const bad = otValidate(n); if(bad) return {error:bad};
    const ch = [];
    if(n.purpose !== o.purpose) ch.push('用途');
    if(n.req !== o.req) ch.push('需求日期 '+o.req+'→'+n.req);
    if(n.picker !== o.picker) ch.push('取貨者 '+o.picker+'→'+n.picker);
    if(JSON.stringify(n.items) !== JSON.stringify(o.items)) ch.push('品項');
    if(n.memo !== o.memo) ch.push('備註');
    if(!ch.length) return {ok:true, order:o, unchanged:true};
    Object.assign(o, n);
    const now = nowTS();
    o.updatedAt = now; o.updatedBy = auth.name;
    o.log.push({at:now, by:auth.name, from:o.status, to:o.status, note:'修改：'+ch.join('、')});
    otPut(o, g.row);
    otBump(auth, '修改 '+no);
    return {ok:true, order:o};
  } finally { lock.releaseLock(); }
}

/* ---------- 狀態推進 ---------- */
function otAdvanceOne(auth, me, no, claim){
  const g = otGet(no); if(!g) return {no:no, error:'找不到訂單'};
  const o = g.o, from = o.status || '新訂單';
  let to = '', mail = null;
  if(from === '新訂單'){
    if(!me.admin && o.creator !== auth.name) return {no:no, error:'只有建立者（'+o.creator+'）可以送出排程'};
    if(!o.purpose || !o.req || !o.picker || !o.items.length) return {no:no, error:'用途／需求日期／取貨者／品項不完整'};
    to = '製造排程中'; mail = 'planning';
  }else if(from === '製造排程中'){
    if(!me.maker) return {no:no, error:'只有製造部（或管理員）可以認領開工'};
    const maker = String((claim&&claim.maker)||o.maker||auth.name).trim();
    const est = fmtDate((claim&&claim.est)||o.est);
    if(!maker || !/^\d{4}\/\d{2}\/\d{2}$/.test(est)) return {no:no, error:'必須填「製造者」與「預計完工日」'};
    if(!me.admin && maker === o.creator) return {no:no, error:'製造者不能與建立者為同一人'};
    o.maker = maker; o.est = est;
    to = '製造中'; mail = 'start';
  }else if(from === '製造中'){
    if(!me.maker) return {no:no, error:'只有製造部（或管理員）可以回報完工'};
    if(!o.maker || !o.est) return {no:no, error:'缺少製造者或預計完工日'};
    to = '待收貨'; mail = 'ready';
  }else if(from === '待收貨'){
    if(!me.admin && auth.name !== o.creator && auth.name !== o.picker)
      return {no:no, error:'只有建立者（'+o.creator+'）或取貨者（'+o.picker+'）可以結案'};
    if(!me.write) return {no:no, error:'唯讀帳號不能結案'};
    to = '已結案';
  }else{
    return {no:no, error:'訂單已結案，無法推進'};
  }
  const now = nowTS();
  o.status = to; o.statusAt = now; o.updatedAt = now; o.updatedBy = auth.name;
  o.log.push({at:now, by:auth.name, from:from, to:to,
              note: to==='製造中' ? '製造者 '+o.maker+'，預計完工 '+o.est : ''});
  otPut(o, g.row);
  const r = {no:no, ok:true, from:from, to:to, order:o};
  if(mail){ const m = otNotify(mail, o); if(m) r.mail = m; }
  return r;
}
function otAdvance(auth, p){
  const nos = (p.nos||[]).map(function(x){ return String(x).trim(); }).filter(Boolean);
  if(!nos.length) return {error:'沒有選擇訂單'};
  if(!canWrite(auth.role)) return {error:'唯讀帳號不能推進狀態', denied:true};
  const me = otMe(auth);
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const res = nos.map(function(no){
      try{ return otAdvanceOne(auth, me, no, p.claim||{}); }
      catch(e){ return {no:no, error:e.message}; }
    });
    const okN = res.filter(function(r){ return r.ok; }).length;
    if(okN) otBump(auth, '推進 '+okN+' 張');
    return {ok:true, results:res};
  } finally { lock.releaseLock(); }
}
/* 製造部先填製造者／預計完工日（不推進），或製造中途改預計完工日 */
function otSetMake(auth, p){
  const me = otMe(auth);
  if(!me.maker) return {error:'只有製造部（或管理員）可以填寫製造者與預計完工日', denied:true};
  const no = String(p.no||'').trim();
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const g = otGet(no); if(!g) return {error:'找不到訂單 '+no};
    const o = g.o;
    if(['製造排程中','製造中'].indexOf(o.status) < 0) return {error:'只有「製造排程中」或「製造中」可以修改製造資訊'};
    const maker = String(p.maker||'').trim(), est = fmtDate(p.est);
    if(!maker || !/^\d{4}\/\d{2}\/\d{2}$/.test(est)) return {error:'請填「製造者」與「預計完工日」'};
    if(!me.admin && maker === o.creator) return {error:'製造者不能與建立者為同一人'};
    const note = [];
    if(maker !== o.maker) note.push('製造者 '+(o.maker||'—')+'→'+maker);
    if(est !== o.est) note.push('預計完工 '+(o.est||'—')+'→'+est);
    if(!note.length) return {ok:true, order:o, unchanged:true};
    const now = nowTS();
    o.maker = maker; o.est = est; o.updatedAt = now; o.updatedBy = auth.name;
    o.log.push({at:now, by:auth.name, from:o.status, to:o.status, note:note.join('、')});
    otPut(o, g.row);
    otBump(auth, '製造資訊 '+no);
    return {ok:true, order:o};
  } finally { lock.releaseLock(); }
}

/* ---------- 刪除 / 留言 ---------- */
function otDelete(auth, p){
  const no = String(p.no||'').trim(), why = String(p.why||'').trim();
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const g = otGet(no); if(!g) return {error:'找不到訂單 '+no};
    const o = g.o;
    if(!(isAdmin(auth.role) || (canWrite(auth.role) && o.creator === auth.name)))
      return {error:'只有這張單的建立者（'+o.creator+'）或管理員可以刪除', denied:true};
    if(o.status === '已結案') return {error:'已結案的訂單不能刪除'};
    const shO = sheet('ot');
    if(shO.getMaxRows() - shO.getFrozenRows() <= 1) shO.getRange(g.row,1,1,shO.getLastColumn()).clearContent();
    else shO.deleteRow(g.row);
    const v = otVoidNos(); if(v.indexOf(no) < 0) v.push(no);
    sysSet('otVoidNos', JSON.stringify(v));
    const now = nowTS();
    sheet('hist').appendRow([now, '刪除訂單 '+no+(why?'（'+why+'）':''), 0, 1, 0, 0, 0, auth.name||'',
                             JSON.stringify(o)]);
    otBump(auth, '刪除 '+no);
    return {ok:true};
  } finally { lock.releaseLock(); }
}
function otComment(auth, p){
  if(!canWrite(auth.role)) return {error:'唯讀帳號不能留言', denied:true};
  const no = String(p.no||'').trim(), text = String(p.text||'').trim();
  if(!text) return {error:'請輸入內容'};
  if(text.length > 2000) return {error:'內容太長（上限 2000 字）'};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    const g = otGet(no); if(!g) return {error:'找不到訂單 '+no};
    const o = g.o, now = nowTS();
    o.comments.push({at:now, by:auth.name, text:text, topic:String(p.topic||'').trim()});
    o.updatedAt = now; o.updatedBy = auth.name;
    otPut(o, g.row);
    otBump(auth, '留言 '+no);
    return {ok:true, order:o};
  } finally { lock.releaseLock(); }
}

/* ---------- 匯入舊 OrderTracking 資料（管理員；前端先把舊表解析、人員對應好再送來） ---------- */
function otImport(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以匯入舊訂單', denied:true};
  const list = p.orders || [];
  if(!Array.isArray(list) || !list.length) return {error:'沒有可匯入的訂單'};
  const lock = LockService.getScriptLock();
  lock.waitLock(28000);
  try{
    const have = {}; otAll().forEach(function(o){ have[o.no] = 1; });
    const now = nowTS(), add = [], skip = [];
    list.forEach(function(x){
      const no = String(x.no||'').trim(); if(!no) return;
      if(have[no]){ skip.push(no); return; }
      have[no] = 1;
      const st = OT_ST.indexOf(x.status) >= 0 ? x.status : '新訂單';
      const o = {no:no, type:otTypeOf(no)||String(x.type||''), status:st, purpose:String(x.purpose||''),
        req:fmtDate(x.req), created:fmtDate(x.created), creator:String(x.creator||''),
        picker:String(x.picker||''), maker:String(x.maker||''), est:fmtDate(x.est),
        statusAt:String(x.statusAt||now), items:otCleanItems(x.items), memo:String(x.memo||''),
        createdAt:String(x.createdAt||x.created||now), updatedAt:now, updatedBy:auth.name,
        log:[{at:now, by:auth.name, from:'', to:st, note:'由舊 OrderTracking 試算表匯入'}],
        comments:(x.comments||[]).map(function(c){ return {at:String(c.at||''), by:String(c.by||''),
                  text:String(c.text||''), topic:String(c.topic||'')}; })};
      add.push(otToRow(o));
    });
    if(add.length){
      const sh = sheet('ot'), at = sh.getLastRow()+1;
      const rng = sh.getRange(at, 1, add.length, HEAD.ot.length);
      rng.setNumberFormat('@'); rng.setValues(add);
    }
    sheet('hist').appendRow([now, '匯入舊訂單 '+add.length+' 筆（略過已存在 '+skip.length+' 筆）',
                             add.length, 0, 0, 0, 0, auth.name||'']);
    otBump(auth, '匯入舊訂單 '+add.length+' 筆');
    return {ok:true, added:add.length, skipped:skip};
  } finally { lock.releaseLock(); }
}

/* ---------- 寄信 ---------- */
function otEmails(names){
  const want = {}; names.forEach(function(n){ if(n) want[String(n).trim()] = 1; });
  const out = [];
  otPeople().forEach(function(x){ if(want[x.name] && x.email && out.indexOf(x.email) < 0) out.push(x.email); });
  return out;
}
function otMakerEmails(){
  return otPeople().filter(function(x){ return x.role === 'maker' && x.email; })
                   .map(function(x){ return x.email; });
}
function otItemsText(o){
  return (o.items||[]).map(function(it,i){
    return '  '+(i+1)+'. '+(it.name||'')+(it.code?'（'+it.code+'）':'')+' x'+it.qty+' '+(it.unit||'pcs')+
           (it.remarks?'　備註：'+it.remarks:'');
  }).join('\n');
}
function otSend(to, subject, body){
  if(!OT_MAIL_ON) return '寄信功能已關閉';
  if(!to.length) return '找不到收件人的 Email（對方可能還沒有網站帳號）';
  try{
    MailApp.sendEmail({to:to.join(','), subject:subject, body:body, name:'安德斯訂單系統'});
    return '';
  }catch(e){ return '寄信失敗：'+e.message; }
}
/* 回傳空字串＝成功；其他字串＝狀態已推進但寄信有問題 */
function otNotify(kind, o){
  const link = OT_PAGE_URL + '#' + encodeURIComponent(o.no);
  const base = '【訂單編號】'+o.no+'\n【用途】'+o.purpose+'\n【需求日期】'+o.req+
               '\n【建立者】'+o.creator+'　【取貨者】'+o.picker+'\n【品項】\n'+otItemsText(o)+'\n\n查看訂單：'+link;
  if(kind === 'planning')
    return otSend(otMakerEmails(), '[新任務] 訂單 '+o.no+' 等待排程',
      '製造部您好，\n\n有一張新訂單等待排程，請到訂單系統填寫製造者與預計完工日並「認領開工」。\n\n'+base);
  if(kind === 'start')
    return otSend(otEmails([o.maker]), '[製造啟動] 訂單 '+o.no+' 已開始製造',
      o.maker+' 您好，\n\n這張訂單已由你認領開工，預計完工日 '+o.est+'。完成後請到系統按「回報完工」。\n\n'+base);
  if(kind === 'ready')
    return otSend(otEmails([o.creator, o.picker]), '[完工通知] 訂單 '+o.no+' 已準備待收貨',
      '您好，\n\n訂單已製造完成，請安排取貨；取貨後請到系統按「確認收貨結案」。\n\n'+base);
  return '';
}

/* ---------- 逾期提醒（時間觸發） ---------- */
function otWorkdaysSince(ymd){
  if(!ymd) return 999;
  const p = String(ymd).split('/'); const d = new Date(+p[0], +p[1]-1, +p[2]);
  const t = new Date(); t.setHours(0,0,0,0);
  let n = 0;
  for(const x = new Date(d); x < t; x.setDate(x.getDate()+1)){
    const w = x.getDay(); if(w !== 0 && w !== 6) n++;
  }
  return n;
}
function otDaysBetween(a, b){ return Math.floor((b - a) / 86400000); }
function otParse(s){ const m = String(s||'').match(/^(\d{4})\/(\d{2})\/(\d{2})/); return m ? new Date(+m[1], +m[2]-1, +m[3]) : null; }
function otCheckOverdue(force, dryRun){
  const today = new Date(); today.setHours(0,0,0,0);
  const w = today.getDay();
  if(!force && (w === 0 || w === 6)) return {ok:true, skipped:'週末'};
  const last = String(sysGet('otOverdueLast','') || '');
  if(!force && otWorkdaysSince(last) < OT_CHECK_EVERY) return {ok:true, skipped:'距上次檢查未滿 '+OT_CHECK_EVERY+' 個工作天'};
  const hits = [];
  otAll().forEach(function(o){
    if(o.status === '已結案') return;
    const req = otParse(o.req), sAt = otParse(o.statusAt), est = otParse(o.est);
    const stay = sAt ? otDaysBetween(sAt, today) : 0;
    if(req && today > req){
      const who = o.status==='新訂單' ? [o.creator] : o.status==='製造排程中' ? null
                : o.status==='製造中' ? [o.maker] : [o.picker];
      hits.push({o:o, why:'已超過需求日期 '+o.req+'（目前：'+o.status+'）', to:who, red:true});
    }else if(o.status === '製造排程中' && stay > OT_STALL_DAYS){
      hits.push({o:o, why:'停留在「製造排程中」已 '+stay+' 天，尚未有人認領', to:null});
    }else if(o.status === '製造中' && est && today > est){
      hits.push({o:o, why:'已超過預計完工日 '+o.est, to:[o.maker]});
    }else if(o.status === '待收貨' && stay > OT_STALL_DAYS){
      hits.push({o:o, why:'完工待收貨已 '+stay+' 天未結案', to:[o.picker]});
    }
  });
  const report = [];
  hits.forEach(function(h){
    const to = h.to ? otEmails(h.to) : otMakerEmails();
    const msg = dryRun ? '（試跑，未寄出）' : otSend(to,
      (h.red?'[緊急逾期] ':'[進度提醒] ')+'訂單 '+h.o.no,
      '您好，\n\n訂單 '+h.o.no+' '+h.why+'，請盡快處理。\n\n【用途】'+h.o.purpose+'\n【品項】\n'+otItemsText(h.o)+
      '\n\n查看訂單：'+OT_PAGE_URL+'#'+encodeURIComponent(h.o.no));
    report.push({no:h.o.no, why:h.why, to:to, result:msg||'已寄出'});
  });
  if(!dryRun){
    sysSet('otOverdueLast', Utilities.formatDate(today,'Asia/Taipei','yyyy/MM/dd'));
    sysFlush();
  }
  return {ok:true, count:hits.length, report:report};
}
function otOverdueJob(){ const r = otCheckOverdue(false, false); Logger.log(JSON.stringify(r)); }

/* 在編輯器各執行一次 */
function otAuthorize(){
  sheet('ot');                                   /* 建立「訂單追蹤」工作表 */
  Logger.log('今日剩餘寄信額度：' + MailApp.getRemainingDailyQuota());
  return '完成';
}
function installOtTrigger(){
  ScriptApp.getProjectTriggers().forEach(function(t){
    if(t.getHandlerFunction() === 'otOverdueJob') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('otOverdueJob').timeBased().everyDays(1).atHour(8)
    .inTimezone('Asia/Taipei').create();
  Logger.log('訂單逾期檢查已排程：每天 08:00（每 '+OT_CHECK_EVERY+' 個工作天寄一次）');
}

/* ============================================================
   業務相關 → 客戶清單（sales.html、customers.html）2026-12-24
   誰能進：管理員，以及系統表 salesUsers 列出的帳號（用帳號 ID 綁定，不看姓名）。
           所有 cx 開頭的指令都先在 cxRoute 檢查權限，沒權限的人一筆資料都拿不到。
   資料表：客戶清單（一家一列）、客戶報價訂單（一筆報價／訂單一列）、客戶異動紀錄（改前內容，可還原）。
           客戶資料不寫進全公司都看得到的「異動紀錄」，也不放進共用快取。
   ============================================================ */
SH.cust    = '客戶清單';
SH.custRec = '客戶報價訂單';
SH.custLog = '客戶異動紀錄';
HEAD.cust    = ['客戶ID','客戶編號','公司名稱','統一編號','地址','聯絡人','電話','郵件','備註','聯絡人JSON',
                '建立者','建立時間','修改者','修改時間'];
HEAD.custRec = ['紀錄ID','客戶ID','客戶編號','公司名稱','聯絡人','電話','郵件','報價單號','報價日期','報價有效',
                '訂單單號','訂單日期','訂單有效','產品名稱(中文)','產品名稱(英文)','產品敘述(中文)','數量','單位',
                '幣別','單價','未稅金額','含稅金額','預計交貨日','發票日','類別','備註',
                '建立者','建立時間','修改者','修改時間'];
HEAD.custLog = ['時間','動作','對象','操作者','改前內容JSON'];
/* 前端欄位名 → 試算表欄名 */
const CX_REC = {contact:'聯絡人', phone:'電話', email:'郵件', quoteNo:'報價單號', quoteDate:'報價日期',
  quoteUntil:'報價有效', orderNo:'訂單單號', orderDate:'訂單日期', orderUntil:'訂單有效',
  prodZh:'產品名稱(中文)', prodEn:'產品名稱(英文)', desc:'產品敘述(中文)', qty:'數量', unit:'單位',
  cur:'幣別', price:'單價', net:'未稅金額', gross:'含稅金額', due:'預計交貨日', invoice:'發票日',
  kind:'類別', note:'備註'};
const CX_NUM  = {qty:1, price:1, net:1, gross:1};
const CX_DATE = {quoteDate:1, quoteUntil:1, orderDate:1, orderUntil:1, due:1, invoice:1};
const CX_CODE_RE = /^[A-Z]{2,4}\d{3,5}$/;

function cxAllowed(auth){
  if(!auth || !auth.id) return false;
  if(isAdmin(auth.role)) return true;
  return cxUserIds().indexOf(String(auth.id)) >= 0;
}
/* 存成「u:帳號ID」：避免全是數字的 ID 被試算表當成數字 */
function cxUserIds(){
  return String(sysGet('salesUsers','')||'').split(',').map(function(x){ return x.trim().replace(/^u:/,''); }).filter(Boolean);
}
function cxRoute(action, auth, body){
  if(!cxAllowed(auth)) return {error:'「業務相關」僅限授權人員，你的帳號沒有權限。', denied:true, noSales:true};
  const p = body.payload || {};
  if(action === 'cxLoad')   return cxLoad(auth);
  if(action === 'cxQuoteLoad') return cxQuoteLoad(auth);
  if(action === 'cxAccess') return cxAccess(auth, p);
  if(!canWrite(auth.role)) return {error:'你的權限為「唯讀」，不能修改客戶資料。', denied:true};
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try{
    let r = null;
    if(action === 'cxSave')    r = cxSave(auth, p);
    if(action === 'cxDel')     r = cxDel(auth, p);
    if(action === 'cxRecSave') r = cxRecSave(auth, p);
    if(action === 'cxRecDel')  r = cxRecDel(auth, p);
    if(action === 'cxImport')  r = cxImport(auth, p);
    if(action === 'cxQuoteSave') r = cxQuoteSave(auth, p);
    if(action === 'cxQuoteDel')  r = cxQuoteDel(auth, p);
    if(action === 'cxSpecSave')  r = cxSpecSave(auth, p);
    if(action === 'cxSpecDel')   r = cxSpecDel(auth, p);
    if(action === 'cxCfgSet')    r = cxCfgSet(auth, p);
    if(action === 'cxOrderSave') r = cxOrderSave(auth, p);
    if(action === 'cxOrderDel')  r = cxOrderDel(auth, p);
    if(action === 'cxSaleSave')  r = cxSaleSave(auth, p);
    if(action === 'cxSaleDel')   r = cxSaleDel(auth, p);
    SpreadsheetApp.flush();
    return r;
  } finally { lock.releaseLock(); }
}
/* 管理員設定除了管理員以外還有誰能進（傳帳號 ID 陣列；不傳就只查詢） */
function cxAccess(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以設定「業務相關」的權限', denied:true};
  if(Array.isArray(p.ids)){
    const ids = p.ids.map(String);
    const bad = ids.filter(function(id){ return !userById(id); });
    if(bad.length) return {error:'查無此帳號，沒有變更'};
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try{
      _SYS = null;                       /* 進鎖後重讀，避免把別人剛寫的版本號蓋回去 */
      sysSet('salesUsers', ids.map(function(x){ return 'u:' + x; }).join(','));
      sysFlush(); SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }
  }
  return {ok:true, names: cxUserIds().map(function(id){ const u = userById(id); return u ? String(u['姓名']||'') : '（帳號已刪除）'; })};
}

/* ---------- 讀寫 ---------- */
function cxStr(v, max){ return String(v===null||v===undefined?'':v).replace(/[\u00a0\u3000]/g,' ').trim().slice(0, max||300); }
function cxCell(v){ const s = String(v===null||v===undefined?'':v); return /^=/.test(s) ? ' ' + s : s; }  /* 不讓內容變成公式 */
function cxNow(){ return nowTS(); }
function cxFindRow(key, id){
  const sh = sheet(key), last = sh.getLastRow();
  if(last < 2) return -1;
  const ids = sh.getRange(2,1,last-1,1).getDisplayValues();
  for(let i=0;i<ids.length;i++) if(String(ids[i][0]).trim() === String(id)) return i+2;
  return -1;
}
function cxFromCust(r){
  let cs = [];
  try{ cs = JSON.parse(String(r['聯絡人JSON']||'[]')) || []; }catch(e){ cs = []; }
  if(!cs.length && (r['聯絡人']||r['電話']||r['郵件']))
    cs = [{name:cxStr(r['聯絡人']), phone:cxStr(r['電話']), email:cxStr(r['郵件'])}];
  return {id:cxStr(r['客戶ID']), code:cxStr(r['客戶編號']), name:cxStr(r['公司名稱']), taxId:cxStr(r['統一編號']),
          address:cxStr(r['地址']), contacts:cs, note:cxStr(r['備註'],1000),
          at:fmtTS(r['修改時間']||r['建立時間']), by:cxStr(r['修改者']||r['建立者'])};
}
function cxFromRec(r){
  const o = {id:cxStr(r['紀錄ID']), custId:cxStr(r['客戶ID']), code:cxStr(r['客戶編號']), name:cxStr(r['公司名稱']),
             at:fmtTS(r['修改時間']||r['建立時間']), by:cxStr(r['修改者']||r['建立者'])};
  Object.keys(CX_REC).forEach(function(k){
    const v = r[CX_REC[k]];
    o[k] = CX_NUM[k] ? numOrNull(v) : (CX_DATE[k] ? fmtDate(v) : cxStr(v,1000));
  });
  return o;
}
/* 整列寫入：除了數字欄，其餘一律純文字（統編開頭的 0、+48 電話、日期才不會被改掉） */
function cxPut(key, obj, row){
  const sh = sheet(key), head = HEAD[key];
  const at = row > 0 ? row : sh.getLastRow()+1;
  cxFormat(sh, key, at, 1);
  sh.getRange(at,1,1,head.length).setValues([cxRowOf(key, obj)]);
  return at;
}
function cxRowOf(key, obj){
  return HEAD[key].map(function(h){ const v = obj[h]; return typeof v === 'number' ? v : cxCell(v); });
}
function cxFormat(sh, key, at, n){
  sh.getRange(at,1,n,HEAD[key].length).setNumberFormat('@');
  const NUMS = {cxQuote:['未稅金額','營業稅','總計'], cxOrder:['未稅金額','含稅金額'], cxSale:['未稅金額','營業稅','總計']}[key];
  if(NUMS) NUMS.forEach(function(h){ sh.getRange(at, HEAD[key].indexOf(h)+1, n, 1).setNumberFormat('General'); });
  if(key === 'custRec') ['qty','price','net','gross'].forEach(function(k){
    sh.getRange(at, HEAD.custRec.indexOf(CX_REC[k])+1, n, 1).setNumberFormat('General'); });
}
function cxLog(auth, what, target, before){
  const sh = sheet('custLog'), at = sh.getLastRow()+1;
  sh.getRange(at,1,1,HEAD.custLog.length).setNumberFormat('@')
    .setValues([[cxNow(), what, cxCell(target), auth.name||'', before ? JSON.stringify(before) : '']]);
}
function cxLoad(auth){
  return {ok:true, me:{name:auth.name, admin:isAdmin(auth.role), write:canWrite(auth.role)},
          customers: rows('cust').map(cxFromCust), records: rows('custRec').map(cxFromRec),
          reserved: cxReserved(), voidNos: cxVoidNos(),
          quoteIds: rows('cxQuote').map(function(r){ return cxStr(r['報價ID']); }),
          orderIds: rows('cxOrder').map(function(r){ return cxStr(r['確認書ID']); }),
          saleIds: rows('cxSale').map(function(r){ return cxStr(r['銷售確認ID']); })};
}

/* ---------- 客戶 ---------- */
function cxCleanCust(p){
  const contacts = (Array.isArray(p.contacts) ? p.contacts : []).slice(0,20).map(function(c){
    return {name:cxStr(c&&c.name,80), phone:cxStr(c&&c.phone,80), email:cxStr(c&&c.email,120)};
  }).filter(function(c){ return c.name || c.phone || c.email; });
  return {code:cxStr(p.code,20).toUpperCase(), name:cxStr(p.name,120), taxId:cxStr(p.taxId,30),
          address:cxStr(p.address,300), contacts:contacts, note:cxStr(p.note,1000)};
}
function cxCustRow(id, c, meta){
  const m = c.contacts[0] || {};
  return {'客戶ID':id, '客戶編號':c.code, '公司名稱':c.name, '統一編號':c.taxId, '地址':c.address,
    '聯絡人':m.name||'', '電話':m.phone||'', '郵件':m.email||'', '備註':c.note, '聯絡人JSON':JSON.stringify(c.contacts),
    '建立者':meta.cb||'', '建立時間':meta.ca||'', '修改者':meta.mb||'', '修改時間':meta.ma||''};
}
function cxSave(auth, p){
  const id = cxStr(p.id,40), c = cxCleanCust(p);
  if(!/^[A-Za-z0-9-]{4,40}$/.test(id)) return {error:'資料格式錯誤，請重新整理頁面再試'};
  if(!c.code) return {error:'「客戶編號」必填'};
  if(!CX_CODE_RE.test(c.code)) return {error:'客戶編號格式要像 TW001（2～4 個英文字母＋3～5 位數字）'};
  if(!c.name) return {error:'「公司名稱」必填'};
  const all = rows('cust'), row = cxFindRow('cust', id);
  const old = all.find(function(r){ return String(r['客戶ID']).trim() === id; }) || null;
  if(p.isNew && old) return {ok:true, customer:cxFromCust(old), repeated:true};    /* 同一次新增重送 */
  if(!p.isNew && !old) return {error:'這家客戶已經被刪除，請按 ↻ 重新讀取'};
  if(old && p.baseAt !== undefined && String(p.baseAt) !== fmtTS(old['修改時間']||old['建立時間']))
    return {error:'這筆資料剛被「'+(old['修改者']||old['建立者'])+'」改過，請按 ↻ 重新讀取後再改', conflict:true};
  /* 編號不可重複；舊資料原本就重複的，沒改編號時仍可存其他欄位 */
  if(!old || cxStr(old['客戶編號']).toUpperCase() !== c.code){
    const dup = all.find(function(r){ return String(r['客戶ID']).trim() !== id && cxStr(r['客戶編號']).toUpperCase() === c.code; });
    if(dup) return {error:'客戶編號 '+c.code+' 已經是「'+dup['公司名稱']+'」在用，請換一個編號', dup:true};
    const owner = cxReserved()[c.code];
    if(owner && !cxSameName(owner, c.name)) return {error:'客戶編號 '+c.code+' 在公司的客戶編號表上是「'+owner+'」，請換一個編號', dup:true};
  }
  const now = cxNow();
  const meta = old ? {cb:old['建立者'], ca:fmtTS(old['建立時間']), mb:auth.name, ma:now}
                   : {cb:auth.name, ca:now, mb:auth.name, ma:now};
  if(old) cxLog(auth, '修改客戶', c.code+' '+c.name, cxFromCust(old));
  else    cxLog(auth, '新增客戶', c.code+' '+c.name, null);
  const o = cxCustRow(id, c, meta);
  cxPut('cust', o, row);
  /* 編號或名稱改了：報價／訂單那張表的對應欄位跟著更新 */
  let moved = 0;
  if(old && (cxStr(old['客戶編號']) !== c.code || cxStr(old['公司名稱']) !== c.name)){
    const sh = sheet('custRec'), last = sh.getLastRow();
    if(last > 1){
      const ids = sh.getRange(2,2,last-1,1).getDisplayValues();
      for(let i=0;i<ids.length;i++) if(String(ids[i][0]).trim() === id){
        sh.getRange(i+2,3,1,2).setNumberFormat('@').setValues([[c.code, cxCell(c.name)]]); moved++; }
    }
  }
  return {ok:true, customer:cxFromCust(o), moved:moved};
}
function cxDel(auth, p){
  const id = cxStr(p.id,40), row = cxFindRow('cust', id);
  if(row < 0) return {error:'找不到這家客戶，可能已經被刪除'};
  const n = rows('custRec').filter(function(r){ return String(r['客戶ID']).trim() === id; }).length;
  if(n) return {error:'這家客戶還有 '+n+' 筆報價／訂單紀錄，不能刪除'};
  const old = cxFromCust(rows('cust').find(function(r){ return String(r['客戶ID']).trim() === id; }));
  cxLog(auth, '刪除客戶', old.code+' '+old.name, old);
  sheet('cust').deleteRow(row);
  return {ok:true, id:id};
}

/* ---------- 報價／訂單紀錄 ---------- */
function cxCleanRec(p){
  const o = {};
  Object.keys(CX_REC).forEach(function(k){
    if(CX_NUM[k]){ const n = numOrNull(p[k]); o[k] = n===null ? '' : Math.round(n*10000)/10000; }
    else if(CX_DATE[k]) o[k] = cxStr(p[k]) ? fmtDate(p[k]) : '';
    else o[k] = cxStr(p[k], (k==='desc'||k==='note') ? 1000 : 200);
  });
  return o;
}
function cxRecRow(id, custId, cust, o, meta){
  const r = {'紀錄ID':id, '客戶ID':custId, '客戶編號':cust.code, '公司名稱':cust.name,
             '建立者':meta.cb||'', '建立時間':meta.ca||'', '修改者':meta.mb||'', '修改時間':meta.ma||''};
  Object.keys(CX_REC).forEach(function(k){ r[CX_REC[k]] = o[k]; });
  return r;
}
/* 報價單號：Q＋西元年月＋3 碼流水號，取該月最大號＋1 */
function cxNextQuote(ymd, all, voids){
  const pre = 'Q' + String(ymd).replace(/\D/g,'').slice(0,6);
  let max = 0;
  all.forEach(function(r){ const s = cxStr(r['報價單號']).toUpperCase();
    if(s.indexOf(pre) === 0 && /^\d{3,}$/.test(s.slice(pre.length))) max = Math.max(max, parseInt(s.slice(pre.length),10)); });
  (voids||[]).forEach(function(s){ if(s.indexOf(pre) === 0) max = Math.max(max, parseInt(s.slice(pre.length),10)||0); });
  return pre + (max < 999 ? ('00'+(max+1)).slice(-3) : String(max+1));
}
function cxRecSave(auth, p){
  const id = cxStr(p.id,40), custId = cxStr(p.custId,40), o = cxCleanRec(p);
  if(!/^[A-Za-z0-9-]{4,40}$/.test(id)) return {error:'資料格式錯誤，請重新整理頁面再試'};
  const cr = rows('cust').find(function(r){ return String(r['客戶ID']).trim() === custId; });
  const bad = Object.keys(CX_DATE).filter(function(k){ return o[k] && !/^\d{4}\/\d{2}\/\d{2}$/.test(o[k]); });
  if(bad.length) return {error:'「'+CX_REC[bad[0]]+'」日期格式要像 2026/12/24'};
  if(!o.quoteDate) return {error:'「報價日期」必填'};
  if(!o.prodZh && !o.prodEn && !o.desc) return {error:'請填產品名稱或產品敘述'};
  const all = rows('custRec'), row = cxFindRow('custRec', id);
  const old = all.find(function(r){ return String(r['紀錄ID']).trim() === id; }) || null;
  /* 由報價單建立、當時沒有連結客戶的紀錄，之後仍可補訂單資料 */
  const free = !cr && old && !custId && !cxStr(old['客戶ID']);
  if(!cr && !free) return {error:'請先輸入正確的客戶編號'};
  if(p.isNew && old) return {ok:true, record:cxFromRec(old), repeated:true};
  /* 有報價單的紀錄：報價內容以報價單為準，這裡只改訂單、交貨、發票等欄位 */
  if(old && cxFindRow('cxQuote', id) > 0){
    const keep = cxCleanRec(cxFromRec(old));
    ['contact','phone','email','quoteNo','quoteDate','quoteUntil','prodZh','desc','qty','unit','cur','price','net','gross'].forEach(function(k){ o[k] = keep[k]; });
    if(custId !== cxStr(old['客戶ID'])) return {error:'這筆是由報價單建立的，要換客戶請到報價單修改'};
  }
  if(old && cxFindRow('cxOrder', id) > 0){
    const keep = cxCleanRec(cxFromRec(old));
    ['orderNo','orderDate','due'].forEach(function(k){ o[k] = keep[k]; });
    if(custId !== cxStr(old['客戶ID'])) return {error:'這筆已經有訂單確認書，不能換客戶'};
  }
  if(old && cxFindRow('cxSale', id) > 0){
    const keep = cxCleanRec(cxFromRec(old));
    ['orderNo','orderUntil','due'].forEach(function(k){ o[k] = keep[k]; });
    if(custId !== cxStr(old['客戶ID'])) return {error:'這筆已經有銷售確認單，不能換客戶'};
  }
  if(!p.isNew && !old) return {error:'這筆紀錄已經被刪除，請按 ↻ 重新讀取'};
  if(old && p.baseAt !== undefined && String(p.baseAt) !== fmtTS(old['修改時間']||old['建立時間']))
    return {error:'這筆資料剛被「'+(old['修改者']||old['建立者'])+'」改過，請按 ↻ 重新讀取後再改', conflict:true};
  const asked = o.quoteNo;
  if(!o.quoteNo || (p.isNew && p.autoNo)){               /* 自動取號一律在鎖裡重算，兩人同時新增也不會撞號 */
    o.quoteNo = cxNextQuote(o.quoteDate, all, cxVoidNos());
    if(o.orderNo && asked && o.orderNo === 'O'+asked.slice(1)) o.orderNo = 'O'+o.quoteNo.slice(1);
  }
  const now = cxNow(), cust = cr ? cxFromCust(cr) : {code:cxStr(old['客戶編號']), name:cxStr(old['公司名稱'])};
  const meta = old ? {cb:old['建立者'], ca:fmtTS(old['建立時間']), mb:auth.name, ma:now}
                   : {cb:auth.name, ca:now, mb:auth.name, ma:now};
  cxLog(auth, old ? '修改報價訂單' : '新增報價訂單', o.quoteNo+' '+cust.code+' '+cust.name, old ? cxFromRec(old) : null);
  const r = cxRecRow(id, custId, cust, o, meta);
  cxPut('custRec', r, row);
  return {ok:true, record:cxFromRec(r)};
}
function cxRecDel(auth, p){
  const id = cxStr(p.id,40), row = cxFindRow('custRec', id);
  if(row < 0) return {error:'找不到這筆紀錄，可能已經被刪除'};
  if(cxFindRow('cxOrder', id) > 0) return {error:'這筆有訂單確認書，請先請管理員刪除訂單確認書'};
  if(cxFindRow('cxSale', id) > 0) return {error:'這筆有銷售確認單，請先請管理員刪除銷售確認單'};
  if(cxFindRow('cxQuote', id) > 0) return {error:'這筆有報價單，請到「報價單 → 歷史紀錄」刪除'};
  const old = cxFromRec(rows('custRec').find(function(r){ return String(r['紀錄ID']).trim() === id; }));
  cxLog(auth, '刪除報價訂單', old.quoteNo+' '+old.code+' '+old.name, old);
  sheet('custRec').deleteRow(row);
  return {ok:true, id:id};
}

/* ---------- 整批匯入（管理員）：已存在的 ID 會略過，重送不會重複 ---------- */
function cxImport(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以整批匯入', denied:true};
  const now = cxNow(), meta = {cb:auth.name+'（匯入）', ca:now, mb:auth.name+'（匯入）', ma:now};
  const haveC = {}, haveR = {}, cust = {};
  rows('cust').forEach(function(r){ const c = cxFromCust(r); haveC[c.id] = 1; cust[c.id] = c; });
  rows('custRec').forEach(function(r){ haveR[String(r['紀錄ID']).trim()] = 1; });
  const cs = [], rs = [];
  (p.customers||[]).forEach(function(x){
    const id = cxStr(x.id,40); if(!id || haveC[id]) return;
    const c = cxCleanCust(x); if(!c.code || !c.name) throw new Error('第 '+(cs.length+1)+' 家客戶缺少編號或名稱');
    haveC[id] = 1; cust[id] = c; cs.push(cxRowOf('cust', cxCustRow(id, c, meta)));
  });
  (p.records||[]).forEach(function(x){
    const id = cxStr(x.id,40); if(!id || haveR[id]) return;
    if(!cust[x.custId]) throw new Error('紀錄 '+x.quoteNo+' 找不到對應的客戶');
    haveR[id] = 1; rs.push(cxRowOf('custRec', cxRecRow(id, x.custId, cust[x.custId], cxCleanRec(x), meta)));
  });
  [['cust',cs],['custRec',rs]].forEach(function(t){
    if(!t[1].length) return;
    const sh = sheet(t[0]), at = sh.getLastRow()+1;
    cxFormat(sh, t[0], at, t[1].length);
    sh.getRange(at,1,t[1].length,HEAD[t[0]].length).setValues(t[1]);
  });
  cxLog(auth, '整批匯入', cs.length+' 家客戶、'+rs.length+' 筆報價訂單', null);
  return {ok:true, customers:cs.length, records:rs.length};
}

/* ============================================================
   業務相關 → 報價單 BU-2-01-01-A、規格庫（quote.html）2026-12-24
   報價單：一張一列，「資料JSON」存完整內容（含當時的條款），才能原樣重新匯出 Word／PDF。
           存檔時同步寫進「客戶報價訂單」（同一個 ID），所以單號和原本的報價紀錄連號。
   報價單設定：公司資料、條款、銀行帳號、印章圖。這些不可寫進公開的網頁或這支程式。
   產品規格：可在網頁上維護，做報價單時挑選帶入。
   ============================================================ */
SH.cxQuote = '報價單';
SH.cxCfg   = '報價單設定';
SH.cxSpec  = '產品規格';
HEAD.cxQuote = ['報價ID','報價單號','報價日期','報價有效期','客戶ID','客戶編號','客戶名稱','產品摘要','幣別',
                '未稅金額','營業稅','總計','銷售人員','填表人','建立時間','修改者','修改時間','資料JSON'];
HEAD.cxCfg   = ['項目','內容'];
HEAD.cxSpec  = ['規格ID','分類','產品名稱(中文)','產品名稱(英文)','型號/料號','產品敘述(中文)','產品敘述(英文)',
                '建立者','建立時間','修改者','修改時間'];
/* 每張報價單都把當時的條款存一份，之後改設定不會動到舊單 */
const CX_TERMS = ['公司名稱','統一編號','地址','電話','網址','付款方式','手續費說明','銀行帳戶','保固期限','簽章說明','結尾'];

function cxText(v, max){       /* 多行文字：保留換行 */
  return String(v===null||v===undefined?'':v).replace(/\r\n?/g,'\n').replace(/[\u00a0\u3000]/g,' ')
    .replace(/[ \t]+$/gm,'').replace(/^\n+|\s+$/g,'').slice(0, max||4000);
}
function cxCfg(){ const o = {}; rows('cxCfg').forEach(function(r){ o[String(r['項目']).trim()] = String(r['內容']===null||r['內容']===undefined?'':r['內容']).replace(/^ (?==)/,''); }); return o; }
/* 公司的客戶編號表：表上已經給某家公司的編號，就算客戶清單還沒建也不能給別家 */
function cxReserved(cfg){ try{ return JSON.parse((cfg||cxCfg())['客戶編號表']||'{}') || {}; }catch(e){ return {}; } }
function cxSameName(a, b){ const f = function(s){ return String(s||'').replace(/\s/g,'').toUpperCase(); }; return f(a) === f(b); }
/* 刪掉的報價單號不再發出（從客戶異動紀錄裡找） */
function cxVoidNos(){
  return rows('custLog').filter(function(r){ return /^刪除報價/.test(String(r['動作'])); })
    .map(function(r){ return String(r['對象']).trim().split(' ')[0]; }).filter(function(s){ return /^Q\d{9,}$/.test(s); });
}
function cxFromQuote(r){
  let q = {}; try{ q = JSON.parse(String(r['資料JSON']||'{}')) || {}; }catch(e){ q = {}; }
  return {id:cxStr(r['報價ID']), no:cxStr(r['報價單號']), maker:cxStr(r['填表人']), createdAt:fmtTS(r['建立時間']),
          at:fmtTS(r['修改時間']||r['建立時間']), by:cxStr(r['修改者']||r['填表人']), q:q};
}
function cxFromSpec(r){
  return {id:cxStr(r['規格ID']), cat:cxStr(r['分類']), nameZh:cxStr(r['產品名稱(中文)']), nameEn:cxStr(r['產品名稱(英文)']),
          model:cxStr(r['型號/料號']), descZh:cxText(r['產品敘述(中文)']), descEn:cxText(r['產品敘述(英文)']),
          at:fmtTS(r['修改時間']||r['建立時間']), by:cxStr(r['修改者']||r['建立者'])};
}
function cxQuoteLoad(auth){
  const cfg = cxCfg(), recs = rows('custRec'), ord = {};
  recs.forEach(function(r){ if(cxStr(r['訂單單號'])) ord[cxStr(r['紀錄ID'])] = cxStr(r['訂單單號']); });
  const reserved = cxReserved(cfg); delete cfg['客戶編號表'];
  return {ok:true, me:{name:auth.name, admin:isAdmin(auth.role), write:canWrite(auth.role)}, cfg:cfg, reserved:reserved,
          customers:rows('cust').map(cxFromCust), specs:rows('cxSpec').map(cxFromSpec),
          quotes:rows('cxQuote').map(cxFromQuote), orders:ord,
          confirms:rows('cxOrder').map(cxFromOrder), sales:rows('cxSale').map(cxFromSale), records:recs.map(cxFromRec),
          usedNos:recs.map(function(r){ return cxStr(r['報價單號']); }).concat(cxVoidNos())};
}

/* 金額一律由後端重算：小計＝數量×單價；合計＝小計加總－專案優惠；台幣稅額取整數 */
function cxQuoteSum(q){
  const r2 = function(n){ return Math.round((n + Number.EPSILON) * 100) / 100; };
  const sum = r2((q.items||[]).reduce(function(s, it){ return s + (it.qty===''||it.price===''?0:r2(it.qty*it.price)); }, 0));
  const net = r2(sum - (Number(q.discount)||0)), tax = net * (Number(q.taxRate)||0) / 100;
  const t = q.cur === 'NTD' ? Math.round(tax + 1e-9) : r2(tax);
  return {sum:sum, net:net, tax:t, total:r2(net + t)};
}
function cxCleanQuote(x){
  x = x || {};
  const n = function(v){ const k = numOrNull(v); return k===null ? '' : Math.round(k*10000)/10000; };
  const q = {date:cxStr(x.date)?fmtDate(x.date):'', until:cxStr(x.until)?fmtDate(x.until):'', custId:cxStr(x.custId,40),
    code:cxStr(x.code,20).toUpperCase(), name:cxStr(x.name,120), taxId:cxStr(x.taxId,30), address:cxStr(x.address,300),
    shipTo:cxStr(x.shipTo,300), phone:cxStr(x.phone,80), contact:cxStr(x.contact,80), email:cxStr(x.email,120),
    seller:cxStr(x.seller,60), sellerMail:cxStr(x.sellerMail,120), cur:cxStr(x.cur,10).toUpperCase()||'NTD',
    taxRate:n(x.taxRate)||0, discount:n(x.discount)||0, ship:cxText(x.ship,600), other:cxText(x.other,600),
    unit:cxStr(x.unit,20), kind:cxStr(x.kind,20), memo:cxStr(x.memo,1000)};
  q.items = (Array.isArray(x.items)?x.items:[]).slice(0,20).map(function(it){
    const o = {title:cxStr(it&&it.title,200), desc:cxText(it&&it.desc,4000), qty:n(it&&it.qty), price:n(it&&it.price)};
    const m = (Array.isArray(it&&it.models)?it.models:[]).map(function(s){ return cxStr(s,120); }).filter(Boolean).slice(0,20);
    if(m.length) o.models = m;            /* 規格庫帶入的型號／料號，不印在報價單上，拋轉訂單確認書時帶入 */
    return o;
  }).filter(function(it){ return it.title || it.desc || it.price !== ''; });
  return q;
}
/* 敘述裡的小標題：下一行是「-」開頭、自己不是「-」開頭 */
function cxHeads(desc){
  const L = String(desc||'').split('\n').map(function(s){ return s.trim(); });
  return L.filter(function(s, i){ return s && !/^[-－]/.test(s) && /^[-－]/.test(L[i+1]||''); });
}
function cxQuoteSave(auth, p){
  const id = cxStr(p.id,40), q = cxCleanQuote(p.q);
  if(!/^[A-Za-z0-9-]{4,40}$/.test(id)) return {error:'資料格式錯誤，請重新整理頁面再試'};
  const oldRow = cxFindRow('cxQuote', id);
  const oldR = rows('cxQuote').find(function(r){ return String(r['報價ID']).trim() === id; }) || null;
  const old = oldR ? cxFromQuote(oldR) : null;
  if(p.isNew && old){
    const rr = rows('custRec').find(function(r){ return String(r['紀錄ID']).trim() === id; });
    return {ok:true, quote:old, record:rr ? cxFromRec(rr) : null, repeated:true};
  }
  if(!p.isNew && !old) return {error:'這張報價單已經被刪除，請按 ↻ 重新讀取'};
  if(old && p.baseAt !== undefined && String(p.baseAt) !== old.at)
    return {error:'這張報價單剛被「'+old.by+'」改過，請按 ↻ 重新讀取後再改', conflict:true};
  const isD = function(s){ return /^\d{4}\/\d{2}\/\d{2}$/.test(s); };
  if(!isD(q.date))  return {error:'「報價日期」必填，格式像 2026/12/24'};
  if(!isD(q.until)) return {error:'「報價有效期」必填，格式像 2027/01/07'};
  if(q.until < q.date) return {error:'「報價有效期」不能早於報價日期'};
  if(!q.name) return {error:'「客戶名稱」必填'};
  if(!q.items.length) return {error:'請至少填一項產品'};
  if(!q.items.some(function(it){ return it.qty !== '' && it.price !== ''; })) return {error:'請填數量與單價'};
  if(q.items.some(function(it){ return it.qty < 0 || it.price < 0; }) || q.discount < 0) return {error:'數量、單價、專案優惠不能是負數'};
  const S = cxQuoteSum(q);
  if(S.net < 0) return {error:'專案優惠不能大於產品合計'};

  /* 客戶：清單裡有就連結；沒有可以手填，也可以順便加進客戶清單 */
  let customer = null;
  if(p.addCust && !q.custId){
    const r = cxSave(auth, {id:p.addCust.id, isNew:true, code:p.addCust.code, name:q.name, taxId:q.taxId, address:q.address,
                            contacts:[{name:q.contact, phone:q.phone, email:q.email}]});
    if(r.error) return r;
    customer = r.customer; q.custId = customer.id; q.code = customer.code;
  } else if(q.custId){
    const c = rows('cust').find(function(r){ return String(r['客戶ID']).trim() === q.custId; });
    if(!c) return {error:'找不到這家客戶，請重新輸入客戶編號'};
    q.code = cxFromCust(c).code;
  }
  const cfg = cxCfg(); q.terms = {};
  CX_TERMS.forEach(function(k){ q.terms[k] = cfg[k] || ''; });
  q.sum = S;

  const all = rows('custRec'), now = cxNow();
  const no = old ? old.no : cxNextQuote(q.date, all, cxVoidNos());
  const meta = old ? {cb:old.maker, ca:old.createdAt, mb:auth.name, ma:now} : {cb:auth.name, ca:now, mb:auth.name, ma:now};
  const json = JSON.stringify(q);
  if(json.length > 45000) return {error:'內容太長，請精簡產品敘述或分成兩張報價單'};
  const titles = q.items.map(function(it){ return it.title; }).filter(Boolean);
  cxLog(auth, old ? '修改報價單' : '新增報價單', no+' '+q.code+' '+q.name, old ? old : null);
  const row = {'報價ID':id, '報價單號':no, '報價日期':q.date, '報價有效期':q.until, '客戶ID':q.custId, '客戶編號':q.code,
    '客戶名稱':q.name, '產品摘要':titles.join('、').slice(0,300), '幣別':q.cur, '未稅金額':S.net, '營業稅':S.tax, '總計':S.total,
    '銷售人員':q.seller, '填表人':meta.cb, '建立時間':meta.ca, '修改者':meta.mb, '修改時間':meta.ma, '資料JSON':json};
  cxPut('cxQuote', row, oldRow);

  /* 同步到「報價／訂單紀錄」：只更新報價的部分，訂單、交貨、發票等欄位保留 */
  const recRow = cxFindRow('custRec', id);
  const oldRec = all.find(function(r){ return String(r['紀錄ID']).trim() === id; });
  const o = cxCleanRec(oldRec ? cxFromRec(oldRec) : {});
  const priced = q.items.filter(function(it){ return it.qty !== '' && it.price !== ''; });
  const heads = [].concat.apply([], q.items.map(function(it){ return cxHeads(it.desc); }));
  o.contact = q.contact; o.phone = q.phone; o.email = q.email;
  o.quoteNo = no; o.quoteDate = q.date; o.quoteUntil = q.until;
  o.prodZh = titles.join('、').slice(0,200); if(!oldRec) o.prodEn = '';
  o.desc = (heads.length ? heads.join('+') : q.items.map(function(it){ return it.desc.replace(/\n/g,' '); }).filter(Boolean).join('；')).slice(0,1000);
  if(priced.length === 1){ o.qty = priced[0].qty; o.price = priced[0].price; o.unit = q.unit; }
  else { o.qty = 1; o.price = S.net; o.unit = '式'; }
  o.cur = q.cur; o.net = S.net; o.gross = S.total;
  /* 類別、備註：報價單這次沒改的話，保留在「報價／訂單紀錄」改過的內容 */
  if(!(oldRec && old && old.q.kind === q.kind)) o.kind = q.kind;
  if(!(oldRec && old && old.q.memo === q.memo)) o.note = q.memo;
  const recR = cxRecRow(id, q.custId, {code:q.code, name:q.name}, o, meta);
  cxPut('custRec', recR, recRow);
  return {ok:true, quote:cxFromQuote(row), customer:customer, record:cxFromRec(recR)};
}
/* 刪除報價單（僅管理員，比照領料單）：報價紀錄一起移除，單號不再發出 */
function cxQuoteDel(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以刪除已存檔的報價單', denied:true};
  const id = cxStr(p.id,40), row = cxFindRow('cxQuote', id);
  if(row < 0) return {error:'找不到這張報價單，可能已經被刪除'};
  const old = cxFromQuote(rows('cxQuote').find(function(r){ return String(r['報價ID']).trim() === id; }));
  const rec = rows('custRec').find(function(r){ return String(r['紀錄ID']).trim() === id; });
  if(rec && cxStr(rec['訂單單號'])) return {error:'這張報價單已經成單（'+cxStr(rec['訂單單號'])+'），不能刪除'};
  cxLog(auth, '刪除報價單', old.no+' '+old.q.code+' '+old.q.name+(cxStr(p.why)?'（'+cxStr(p.why)+'）':''), old);
  sheet('cxQuote').deleteRow(row);
  const rr = cxFindRow('custRec', id); if(rr > 0) sheet('custRec').deleteRow(rr);
  return {ok:true, id:id, no:old.no};
}

/* ---------- 規格庫 ---------- */
function cxSpecSave(auth, p){
  const list = Array.isArray(p.list) ? p.list : [p], out = [];
  for(let i=0;i<list.length;i++){
    const x = list[i] || {}, id = cxStr(x.id,40);
    if(!/^[A-Za-z0-9-]{4,40}$/.test(id)) return {error:'資料格式錯誤，請重新整理頁面再試'};
    const s = {cat:cxStr(x.cat,20), nameZh:cxStr(x.nameZh,200), nameEn:cxStr(x.nameEn,200), model:cxStr(x.model,120),
               descZh:cxText(x.descZh), descEn:cxText(x.descEn)};
    if(!s.nameZh && !s.nameEn) return {error:'「產品名稱」必填'};
    if(!s.descZh && !s.descEn) return {error:'「產品敘述」必填'};
    const row = cxFindRow('cxSpec', id);
    const oldR = row > 0 ? rows('cxSpec').find(function(r){ return String(r['規格ID']).trim() === id; }) : null;
    if(x.isNew && oldR){ out.push(cxFromSpec(oldR)); continue; }
    if(!x.isNew && !oldR) return {error:'這筆規格已經被刪除，請按 ↻ 重新讀取'};
    if(oldR && x.baseAt !== undefined && String(x.baseAt) !== cxFromSpec(oldR).at)
      return {error:'這筆規格剛被「'+cxFromSpec(oldR).by+'」改過，請按 ↻ 重新讀取後再改', conflict:true};
    const now = cxNow();
    const o = {'規格ID':id, '分類':s.cat, '產品名稱(中文)':s.nameZh, '產品名稱(英文)':s.nameEn, '型號/料號':s.model,
      '產品敘述(中文)':s.descZh, '產品敘述(英文)':s.descEn, '建立者':oldR?oldR['建立者']:auth.name,
      '建立時間':oldR?fmtTS(oldR['建立時間']):now, '修改者':auth.name, '修改時間':now};
    if(oldR) cxLog(auth, '修改規格', s.nameZh||s.nameEn, cxFromSpec(oldR));
    cxPut('cxSpec', o, row); out.push(cxFromSpec(o));
  }
  return {ok:true, specs:out};
}
function cxSpecDel(auth, p){
  const id = cxStr(p.id,40), row = cxFindRow('cxSpec', id);
  if(row < 0) return {error:'找不到這筆規格，可能已經被刪除'};
  const old = cxFromSpec(rows('cxSpec').find(function(r){ return String(r['規格ID']).trim() === id; }));
  cxLog(auth, '刪除規格', old.nameZh||old.nameEn, old);
  sheet('cxSpec').deleteRow(row);
  return {ok:true, id:id};
}
/* 管理員更新報價單設定：只改有傳來的項目 */
function cxCfgSet(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以修改報價單設定', denied:true};
  const set = p.set || {}, sh = sheet('cxCfg');
  Object.keys(set).forEach(function(k){
    let row = cxFindRow('cxCfg', k); if(row < 0) row = sh.getLastRow()+1;
    sh.getRange(row,1,1,2).setNumberFormat('@').setValues([[k, cxCell(String(set[k]))]]);
  });
  cxLog(auth, '修改報價單設定', Object.keys(set).join('、').slice(0,300), null);
  return {ok:true, keys:Object.keys(set).length};
}

/* ============================================================
   業務相關 → 訂單確認書 BU-2-01-03-A（quote.html 的「訂單確認書」分頁）2026-12-24
   由報價單（或匯入的報價紀錄）拋轉，一張報價對一張確認書，三張表共用同一個 ID。
   訂單單號預設「O＋報價單號的數字」。存檔時把訂單單號、訂單日期、交貨日寫回「客戶報價訂單」；
   刪除時還原成拋轉前的內容（存在資料JSON 的 prev）。
   ============================================================ */
SH.cxOrder = '訂單確認書';
HEAD.cxOrder = ['確認書ID','訂單單號','製表日期','訂單日期','報價單號','客戶訂單號','客戶ID','客戶編號','帳款客戶','銷售分類',
                '品名摘要','幣別','未稅金額','含稅金額','交貨日','人員','填表人','建立時間','修改者','修改時間','資料JSON'];

function cxFromOrder(r){
  let o = {}; try{ o = JSON.parse(String(r['資料JSON']||'{}')) || {}; }catch(e){ o = {}; }
  return {id:cxStr(r['確認書ID']), no:cxStr(r['訂單單號']), quoteNo:cxStr(r['報價單號']), maker:cxStr(r['填表人']),
          createdAt:fmtTS(r['建立時間']), at:fmtTS(r['修改時間']||r['建立時間']), by:cxStr(r['修改者']||r['填表人']), o:o};
}
/* 每列含稅＝累計含稅的差額，列加總一定等於合計（避免四捨五入差 1 元） */
function cxOrderSum(o){
  const r2 = function(n){ return Math.round((n + Number.EPSILON) * 100) / 100; };
  const G = function(n){ const t = n * (Number(o.taxRate)||0) / 100; return r2(n + (o.cur === 'NTD' ? Math.round(t + 1e-9) : r2(t))); };
  let cum = 0, qty = 0; const rowsOut = [];
  (o.items||[]).forEach(function(it){
    const net = it.qty === '' || it.price === '' ? null : r2(it.qty * it.price);
    if(net === null){ rowsOut.push({net:null, gross:null}); return; }
    const a = G(cum); cum = r2(cum + net); qty = r2(qty + it.qty); rowsOut.push({net:net, gross:r2(G(cum) - a)});
  });
  const d = Number(o.discount)||0, net = r2(cum - d);
  return {rows:rowsOut, qty:qty, disc:d, discGross:d ? r2(G(net) - G(cum)) : 0, net:net, total:G(net)};
}
function cxCleanOrder(x){
  x = x || {};
  const n = function(v){ const k = numOrNull(v); return k===null ? '' : Math.round(k*10000)/10000; };
  const d = function(v){ return cxStr(v) ? fmtDate(v) : ''; };
  const one = function(v, list){ v = cxStr(v,10); return list.indexOf(v) >= 0 ? v : ''; };
  const o = {made:d(x.made), no:cxStr(x.no,30).toUpperCase(), orderDate:d(x.orderDate), seller:cxStr(x.seller,60), dept:cxStr(x.dept,60),
    kind:cxStr(x.kind,20), custPo:cxStr(x.custPo,60), priceTerm:cxStr(x.priceTerm,120), payTerm:cxStr(x.payTerm,120), otherTerm:cxStr(x.otherTerm,200),
    name:cxStr(x.name,120), cur:cxStr(x.cur,10).toUpperCase()||'NTD', phone:cxStr(x.phone,80), shipCust:cxStr(x.shipCust,120), taxRate:n(x.taxRate)||0,
    fax:cxStr(x.fax,80), shipTo:cxStr(x.shipTo,300), stock:one(x.stock,['足夠','缺料']), train:one(x.train,['需提供','不需提供']),
    tClinic:!!x.tClinic, tHours:cxStr(x.tHours,10), tManual:!!x.tManual, tOral:!!x.tOral,
    qmsNo:cxStr(x.qmsNo,80), qmsDate:cxStr(x.qmsDate,40), licNo:cxStr(x.licNo,120), licDate:cxStr(x.licDate,40),
    memo:cxText(x.memo,1000), tail:cxStr(x.tail,60), discount:n(x.discount)||0, nonce:cxStr(x.nonce,40)};
  if(o.train !== '需提供'){ o.tClinic = o.tManual = o.tOral = false; o.tHours = ''; }
  o.items = (Array.isArray(x.items)?x.items:[]).slice(0,30).map(function(it){
    return {name:cxText(it&&it.name,1500), qty:n(it&&it.qty), unit:cxStr(it&&it.unit,20), price:n(it&&it.price), due:d(it&&it.due)};
  }).filter(function(it){ return it.name || it.price !== ''; });
  return o;
}
function cxOrderSave(auth, p){
  const id = cxStr(p.id,40), o = cxCleanOrder(p.o);
  const all = rows('custRec'), rec0 = all.find(function(r){ return String(r['紀錄ID']).trim() === id; });
  if(!rec0) return {error:'找不到對應的報價，請按 ↻ 重新讀取'};
  const rec = cxFromRec(rec0), row = cxFindRow('cxOrder', id), orders = rows('cxOrder').map(cxFromOrder);
  const old = orders.find(function(x){ return x.id === id; }) || null;
  if(p.isNew && old) return old.o.nonce && old.o.nonce === o.nonce ? {ok:true, order:old, record:rec, repeated:true}
                                                                 : {error:'報價單 '+rec.quoteNo+' 已經有訂單確認書 '+old.no+'，請按 ↻ 重新讀取', dup:true};
  if(!p.isNew && !old) return {error:'這張訂單確認書已經被刪除，請按 ↻ 重新讀取'};
  if(old && p.baseAt !== undefined && String(p.baseAt) !== old.at)
    return {error:'這張訂單確認書剛被「'+old.by+'」改過，請按 ↻ 重新讀取後再改', conflict:true};
  const isD = function(s){ return /^\d{4}\/\d{2}\/\d{2}$/.test(s); };
  if(!/^[A-Z0-9-]{4,30}$/.test(o.no)) return {error:'「訂單單號」格式要像 O202612001'};
  const used = orders.find(function(x){ return x.id !== id && x.no.toUpperCase() === o.no; }) ||
               all.map(cxFromRec).find(function(r){ return r.id !== id && r.orderNo.toUpperCase() === o.no; });
  if(used) return {error:'訂單單號 '+o.no+' 已經用在報價單 '+used.quoteNo+'，請換一個'};
  const sale = cxDocOf('cxSale', id);
  if(sale && sale.no !== o.no) return {error:'這筆已有銷售確認單 '+sale.no+'，兩張單的訂單單號要一樣'};
  if(!isD(o.made)) return {error:'「製表日期」必填'};
  if(!isD(o.orderDate)) return {error:'「訂單日期」必填'};
  if(!o.name) return {error:'「帳款客戶」必填'};
  if(!o.items.length || !o.items.some(function(it){ return it.qty !== '' && it.price !== ''; })) return {error:'請至少留一項有數量與單價的品項'};
  if(o.items.some(function(it){ return it.qty < 0 || it.price < 0 || (it.due && !isD(it.due)); }) || o.discount < 0) return {error:'數量、單價、優惠不能是負數，交貨日格式要像 2026/12/24'};
  o.sum = cxOrderSum(o);
  if(o.sum.net < 0) return {error:'專案優惠不能大於品項合計'};
  /* 表頭（公司地址、電話、存檔路徑）存一份當時的內容，之後改設定不影響舊單 */
  const cfg = cxCfg(); o.head = {};
  ['公司名稱','訂單公司地址','訂單公司電話','訂單存檔路徑'].forEach(function(k){ o.head[k] = cfg[k] || ''; });
  o.prev = old ? old.o.prev : cxPrev(id, rec);
  const json = JSON.stringify(o);
  if(json.length > 45000) return {error:'內容太長，請精簡品名或備註'};

  const now = cxNow(), dues = o.items.map(function(it){ return it.due; }).filter(Boolean).sort(), due = dues.length ? dues[dues.length-1] : '';
  const meta = old ? {cb:old.maker, ca:old.createdAt} : {cb:auth.name, ca:now};
  cxLog(auth, old ? '修改訂單確認書' : '新增訂單確認書', o.no+'（'+rec.quoteNo+'）'+o.name, old ? old : null);
  const r = {'確認書ID':id, '訂單單號':o.no, '製表日期':o.made, '訂單日期':o.orderDate, '報價單號':rec.quoteNo, '客戶訂單號':o.custPo,
    '客戶ID':rec.custId, '客戶編號':rec.code, '帳款客戶':o.name, '銷售分類':o.kind,
    '品名摘要':o.items.map(function(it){ return it.name.split('\n')[0]; }).filter(Boolean).join('、').slice(0,300),
    '幣別':o.cur, '未稅金額':o.sum.net, '含稅金額':o.sum.total, '交貨日':due, '人員':o.seller,
    '填表人':meta.cb, '建立時間':meta.ca, '修改者':auth.name, '修改時間':now, '資料JSON':json};
  cxPut('cxOrder', r, row);
  const back = cxDocSync(auth, id, o.prev, false);
  return {ok:true, order:cxFromOrder(r), record:back};
}
/* 把訂單欄位寫回「客戶報價訂單」，其他欄位不動 */
function cxOrderBack(auth, id, set){
  const row = cxFindRow('custRec', id); if(row < 0) return null;
  const r0 = rows('custRec').find(function(r){ return String(r['紀錄ID']).trim() === id; }), rec = cxFromRec(r0), o = cxCleanRec(rec);
  Object.keys(set).forEach(function(k){ o[k] = set[k]; });
  const r = cxRecRow(id, rec.custId, {code:rec.code, name:rec.name}, o, {cb:r0['建立者'], ca:fmtTS(r0['建立時間']), mb:auth.name, ma:cxNow()});
  cxPut('custRec', r, row);
  return cxFromRec(r);
}
function cxOrderDel(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以刪除已存檔的訂單確認書', denied:true};
  const id = cxStr(p.id,40), row = cxFindRow('cxOrder', id);
  if(row < 0) return {error:'找不到這張訂單確認書，可能已經被刪除'};
  const old = cxFromOrder(rows('cxOrder').find(function(r){ return String(r['確認書ID']).trim() === id; }));
  cxLog(auth, '刪除訂單確認書', old.no+'（'+old.quoteNo+'）'+old.o.name+(cxStr(p.why)?'（'+cxStr(p.why)+'）':''), old);
  sheet('cxOrder').deleteRow(row);
  return {ok:true, id:id, no:old.no, record:cxDocSync(auth, id, old.o.prev, true)};
}

/* ============================================================
   業務相關 → 銷售確認單 BU-2-01-08-A（quote.html 的「銷售確認單」分頁）2026-12-24
   由報價單（或匯入的報價紀錄）拋轉、給客戶簽回；一張報價對一張，與報價單、訂單確認書共用同一個 ID。
   存檔時把訂單單號、訂單有效期、預計交期（是日期才寫）寫回「客戶報價訂單」；
   有訂單確認書時，交貨日以訂單確認書為準。
   ============================================================ */
SH.cxSale = '銷售確認單';
HEAD.cxSale = ['銷售確認ID','訂單單號','訂單有效期','報價單號','客戶ID','客戶編號','客戶名稱','產品摘要','幣別','未稅金額','營業稅','總計',
               '預計交期','付款方式','運輸方式','銷售人員','填表人','建立時間','修改者','修改時間','資料JSON'];
const CX_ISD = function(s){ return /^\d{4}\/\d{2}\/\d{2}$/.test(String(s||'')); };

function cxFromSale(r){
  let o = {}; try{ o = JSON.parse(String(r['資料JSON']||'{}')) || {}; }catch(e){ o = {}; }
  return {id:cxStr(r['銷售確認ID']), no:cxStr(r['訂單單號']), quoteNo:cxStr(r['報價單號']), maker:cxStr(r['填表人']),
          createdAt:fmtTS(r['建立時間']), at:fmtTS(r['修改時間']||r['建立時間']), by:cxStr(r['修改者']||r['填表人']), o:o};
}
function cxDocOf(key, id){
  const r = rows(key).find(function(x){ return String(x[HEAD[key][0]]).trim() === id; });
  return r ? (key === 'cxOrder' ? cxFromOrder(r) : cxFromSale(r)) : null;
}
function cxCleanSale(x){
  x = x || {};
  const q = cxCleanQuote(x), d = function(v){ return cxStr(v) ? fmtDate(v) : ''; }, due = cxStr(x.due,120);
  const o = {no:cxStr(x.no,30).toUpperCase(), until:d(x.until), code:cxStr(x.code,20).toUpperCase(), quoteNo:'',
    name:q.name, taxId:q.taxId, address:q.address, shipTo:q.shipTo, phone:q.phone, contact:q.contact, email:q.email,
    seller:q.seller, sellerMail:q.sellerMail, cur:q.cur, taxRate:q.taxRate, discount:q.discount, unit:q.unit, items:q.items,
    pCash:!!x.pCash, pWire:!!x.pWire, pCheck:!!x.pCheck, pOther:!!x.pOther, pText:x.pOther ? cxStr(x.pText,80) : '',
    due:/^\d{4}[\/.-]\d{1,2}[\/.-]\d{1,2}$/.test(due) ? fmtDate(due.replace(/[.-]/g,'/')) : due,
    sLand:!!x.sLand, sSea:!!x.sSea, sAir:!!x.sAir, sOther:!!x.sOther, sText:x.sOther ? cxStr(x.sText,80) : '',
    req:cxText(x.req,1500), nonce:cxStr(x.nonce,40)};
  return o;
}
function cxSaleSave(auth, p){
  const id = cxStr(p.id,40), o = cxCleanSale(p.o);
  const all = rows('custRec'), rec0 = all.find(function(r){ return String(r['紀錄ID']).trim() === id; });
  if(!rec0) return {error:'找不到對應的報價，請按 ↻ 重新讀取'};
  const rec = cxFromRec(rec0), row = cxFindRow('cxSale', id), old = cxDocOf('cxSale', id), ord = cxDocOf('cxOrder', id);
  if(p.isNew && old) return old.o.nonce && old.o.nonce === o.nonce ? {ok:true, sale:old, record:rec, repeated:true}
                                                                 : {error:'報價單 '+rec.quoteNo+' 已經有銷售確認單 '+old.no+'，請按 ↻ 重新讀取', dup:true};
  if(!p.isNew && !old) return {error:'這張銷售確認單已經被刪除，請按 ↻ 重新讀取'};
  if(old && p.baseAt !== undefined && String(p.baseAt) !== old.at)
    return {error:'這張銷售確認單剛被「'+old.by+'」改過，請按 ↻ 重新讀取後再改', conflict:true};
  if(!/^[A-Z0-9-]{4,30}$/.test(o.no)) return {error:'「訂單單號」格式要像 O202612001'};
  if(ord && ord.no !== o.no) return {error:'這筆已有訂單確認書 '+ord.no+'，兩張單的訂單單號要一樣'};
  const used = all.map(cxFromRec).find(function(r){ return r.id !== id && r.orderNo.toUpperCase() === o.no; });
  if(used) return {error:'訂單單號 '+o.no+' 已經用在報價單 '+used.quoteNo+'，請換一個'};
  if(o.until && !CX_ISD(o.until)) return {error:'「訂單有效期」格式要像 2026/12/24'};
  if(!o.name) return {error:'「客戶名稱」必填'};
  if(!o.items.length || !o.items.some(function(it){ return it.qty !== '' && it.price !== ''; })) return {error:'請至少留一項有數量與單價的品項'};
  if(o.items.some(function(it){ return it.qty < 0 || it.price < 0; }) || o.discount < 0) return {error:'數量、單價、優惠不能是負數'};
  const S = o.sum = cxQuoteSum(o);
  if(S.net < 0) return {error:'專案優惠不能大於品項合計'};
  o.quoteNo = rec.quoteNo; if(!o.code) o.code = rec.code;
  /* 抬頭、銀行帳戶存一份當時的內容，之後改設定不影響舊單 */
  const cfg = cxCfg(); o.terms = {};
  ['公司名稱','統一編號','地址','電話','網址','手續費說明','銀行帳戶','訂單存檔路徑'].forEach(function(k){ o.terms[k] = cfg[k] || ''; });
  o.prev = old ? old.o.prev : cxPrev(id, rec);
  const json = JSON.stringify(o);
  if(json.length > 45000) return {error:'內容太長，請精簡產品敘述或特定要求'};

  const now = cxNow(), meta = old ? {cb:old.maker, ca:old.createdAt} : {cb:auth.name, ca:now};
  const pick = function(a){ return a.filter(function(k){ return k[0]; }).map(function(k){ return k[1]; }).join('、'); };
  cxLog(auth, old ? '修改銷售確認單' : '新增銷售確認單', o.no+'（'+rec.quoteNo+'）'+o.name, old ? old : null);
  const r = {'銷售確認ID':id, '訂單單號':o.no, '訂單有效期':o.until, '報價單號':rec.quoteNo, '客戶ID':rec.custId, '客戶編號':o.code, '客戶名稱':o.name,
    '產品摘要':o.items.map(function(it){ return it.title || it.desc.split('\n')[0]; }).filter(Boolean).join('、').slice(0,300),
    '幣別':o.cur, '未稅金額':S.net, '營業稅':S.tax, '總計':S.total, '預計交期':o.due,
    '付款方式':pick([[o.pCash,'現金'],[o.pWire,'電匯'],[o.pCheck,'支票'],[o.pOther,'其他 '+o.pText]]),
    '運輸方式':pick([[o.sLand,'陸運'],[o.sSea,'海運'],[o.sAir,'空運'],[o.sOther,'其他 '+o.sText]]),
    '銷售人員':o.seller, '填表人':meta.cb, '建立時間':meta.ca, '修改者':auth.name, '修改時間':now, '資料JSON':json};
  cxPut('cxSale', r, row);
  return {ok:true, sale:cxFromSale(r), record:cxDocSync(auth, id, o.prev, false)};
}
function cxSaleDel(auth, p){
  if(!isAdmin(auth.role)) return {error:'只有管理員可以刪除已存檔的銷售確認單', denied:true};
  const id = cxStr(p.id,40), row = cxFindRow('cxSale', id);
  if(row < 0) return {error:'找不到這張銷售確認單，可能已經被刪除'};
  const old = cxDocOf('cxSale', id);
  cxLog(auth, '刪除銷售確認單', old.no+'（'+old.quoteNo+'）'+old.o.name+(cxStr(p.why)?'（'+cxStr(p.why)+'）':''), old);
  sheet('cxSale').deleteRow(row);
  return {ok:true, id:id, no:old.no, record:cxDocSync(auth, id, old.o.prev, true)};
}
/* 拋轉前的訂單欄位：第一張單據存檔時記下，第二張沿用同一份，兩張都刪掉才還原 */
function cxPrev(id, rec){
  const d = cxDocOf('cxSale', id) || cxDocOf('cxOrder', id);
  return d && d.o.prev ? d.o.prev : {orderNo:rec.orderNo, orderDate:rec.orderDate, orderUntil:rec.orderUntil, due:rec.due, kind:rec.kind};
}
/* 依目前還在的單據，重算「客戶報價訂單」的訂單欄位；gone＝剛刪掉其中一張 */
function cxDocSync(auth, id, base, gone){
  const O = cxDocOf('cxOrder', id), S = cxDocOf('cxSale', id);
  base = base || {orderNo:'', orderDate:'', orderUntil:'', due:'', kind:''};
  if(!O && !S) return cxOrderBack(auth, id, base);
  const r0 = rows('custRec').find(function(r){ return String(r['紀錄ID']).trim() === id; }); if(!r0) return null;
  const rec = gone ? base : cxFromRec(r0), dues = O ? O.o.items.map(function(it){ return it.due; }).filter(Boolean).sort() : [];
  return cxOrderBack(auth, id, {
    orderNo: (O || S).no,
    orderDate: O ? O.o.orderDate : base.orderDate,
    /* 有銷售確認單時「訂單有效期」在客戶清單是鎖住的，以單據為準；沒有時保留人工填的 */
    orderUntil: (S ? S.o.until : rec.orderUntil) || base.orderUntil || (O ? O.o.orderDate : ''),
    due: (dues.length ? dues[dues.length-1] : '') || (S && CX_ISD(S.o.due) ? S.o.due : '') || base.due,
    kind: (O && O.o.kind) || rec.kind || base.kind});
}
