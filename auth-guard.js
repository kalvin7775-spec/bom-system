/* ============================================================
   登入守門（2026-12-22）：所有頁面共用
   - 每頁 <head> 先用 CSS 把內容藏起來，這支程式確認有有效登入憑證才放行；
     沒載到這支程式時，內容一樣維持隱藏。
   - 入口類頁面（data-mode="portal"）沒登入就導到 login.html；
     其他頁面用自己的登入畫面（openGate → lock、closeGate → unlock）。
   - 沒登入時清掉這台電腦上的資料快取。
   真正的資料權限由後端檢查，這裡只管畫面。
   ============================================================ */
(function(){
  var API = 'https://script.google.com/macros/s/AKfycbzjpoGstBAAPfVpHwQ2dfCMtDw3yfVgtYQuLKbUWFO8sGNRu7Pkk8wOaqZguGkQx7PQxg/exec';
  var TK = 'bom_token_v1', root = document.documentElement;
  var me = document.currentScript, portal = !!(me && me.getAttribute('data-mode') === 'portal');
  function get(k){ try{ return localStorage.getItem(k) || ''; }catch(e){ return ''; } }
  function del(k){ try{ localStorage.removeItem(k); }catch(e){} }

  /* 憑證格式：base64url(ID|到期毫秒).簽章。這裡只看有沒有過期，真偽由後端驗證 */
  function valid(){
    try{
      var p = get(TK).split('.');
      if(p.length !== 2) return false;
      return Number(atob(p[0].replace(/-/g,'+').replace(/_/g,'/')).split('|')[1]) > Date.now();
    }catch(e){ return false; }
  }
  function clearDb(name){
    return new Promise(function(res){
      var t = setTimeout(res, 1500), done = function(){ clearTimeout(t); res(); };
      try{
        var r = indexedDB.open(name, 1);
        r.onupgradeneeded = function(){ r.result.createObjectStore('kv'); };
        r.onerror = done;
        r.onsuccess = function(){
          try{
            var tx = r.result.transaction('kv', 'readwrite');
            tx.objectStore('kv').delete('cache');
            tx.oncomplete = tx.onerror = tx.onabort = function(){ r.result.close(); done(); };
          }catch(e){ done(); }
        };
      }catch(e){ done(); }
    });
  }
  function purge(){
    [TK, 'bom_pw_v2', 'bom_me_v1', 'ot_cache_v1', 'ot_items_v1', 'an_sales_v1'].forEach(del);
    return Promise.all([clearDb('bomdb'), clearDb('serialdb')]);
  }
  function toLogin(msg){
    var here = location.pathname.split('/').pop() || 'index.html';
    location.replace('login.html?next=' + encodeURIComponent(here + location.search) +
      (msg ? '&msg=' + encodeURIComponent(msg) : ''));
  }
  async function call(action, extra){
    var waits = [12000, 15000, 20000], err;
    for(var i = 0; i < waits.length; i++){
      var ac = new AbortController(), t = setTimeout(function(){ ac.abort(); }, waits[i]);
      try{
        var r = await fetch(API, {method:'POST', signal:ac.signal, headers:{'Content-Type':'text/plain;charset=utf-8'},
          body:JSON.stringify(Object.assign({action:action, token:get(TK)}, extra || {}))});
        return JSON.parse(await r.text());
      }catch(e){ err = e; }finally{ clearTimeout(t); }
    }
    throw new Error(err && err.name === 'AbortError' ? '雲端沒有回應' : '連不上雲端');
  }

  var ASSET = {};
  window.AnAuth = {
    valid: valid, purge: purge,
    unlock: function(){ root.classList.add('auth-ok'); },
    /* 憑證確定失效時才清快取；單純連線問題不清 */
    lock: function(msg){
      root.classList.remove('auth-ok');
      if(/過期|帳號不存在|已停用|待管理員/.test(String(msg || ''))) purge();
    },
    logout: function(){ purge().then(function(){ location.replace('login.html'); }); },
    /* 取登入後才提供的內容；失敗回 null 並用 say 顯示原因 */
    asset: async function(api, name, say){
      if(ASSET[name]) return ASSET[name];
      try{
        var d = api ? await api('loadAsset', null, {name:name}) : await call('loadAsset', {name:name});
        if(d.error){
          if(d.needLogin){
            if(typeof openGate === 'function') openGate('login', d.error);
            else purge().then(function(){ toLogin(d.error); });
          }else say(d.error);
          return null;
        }
        return (ASSET[name] = d.data);
      }catch(e){ say('讀取失敗：' + (e.message || '網路逾時')); return null; }
    }
  };

  del('bom_pw_v2');                       /* 舊共用密碼已停用 */
  if(valid()) AnAuth.unlock(); else purge();
  if(!portal) return;
  if(!valid()) return toLogin();

  function paint(name){
    var el = document.getElementById('authMe'); if(!el) return;
    el.textContent = '';
    var b = document.createElement('b'), a = document.createElement('a');
    b.textContent = name || ''; a.textContent = '登出'; a.href = '#';
    a.style.cssText = 'margin-left:10px;color:inherit';
    a.onclick = function(e){ e.preventDefault(); AnAuth.logout(); };
    el.appendChild(b); el.appendChild(a);
  }
  document.addEventListener('DOMContentLoaded', function(){ paint(get('bom_who_v1')); });
  /* 背景再跟後端確認一次：帳號被停用或憑證無效就登出；只是連不上則不動 */
  call('me').then(function(d){
    if(d.error && d.needLogin) return purge().then(function(){ toLogin(d.error); });
    if(d.token){ try{ localStorage.setItem(TK, d.token); }catch(e){} }
    if(d.ok){
      paint(d.name);
      /* 「業務相關」只有授權人員能進：把結果交給頁面決定要不要上鎖（真正的檢查在後端） */
      try{ localStorage.setItem('an_sales_v1', d.sales ? '1' : '0'); }catch(e){}
    }
    document.dispatchEvent(new CustomEvent('an-me', {detail:d}));
  }).catch(function(){ document.dispatchEvent(new CustomEvent('an-me', {detail:null})); });
})();
