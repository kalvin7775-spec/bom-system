/* ============================================================
   開頁自動檢查新版本（2026-12-24）：系統入口、業務相關各頁共用
   - 瀏覽器會把網頁暫存最多 10 分鐘，剛更新時可能還看到舊畫面。
   - 開頁時問伺服器這一頁的更新時間（不走暫存），比手上這份新就自動換成新版；
     網址其他參數與 # 分頁都保留，同一個版本只換一次，不會一直重新載入。
   - 已經開始填資料、或切回分頁時才發現新版：上方出現提示，按了才更新（data-auto 的頁面沒有表單，直接更新）。
   不需要維護版本號：用伺服器的 Last-Modified 比對。
   ============================================================ */
(function(){
  var me = document.currentScript, auto = !!(me && me.hasAttribute('data-auto')), touched = false, last = 0, stamp = '';
  function go(){ var u = new URL(location.href); u.searchParams.set('v', stamp); location.replace(u.href); }
  function bar(){
    if(document.getElementById('freshBar')) return;
    var b = document.createElement('button'); b.id = 'freshBar'; b.type = 'button'; b.textContent = '系統有新版本，點此更新（請先存檔）';
    b.style.cssText = 'position:fixed;top:10px;left:50%;transform:translateX(-50%);z-index:9999;border:0;border-radius:99px;padding:9px 18px;background:#1f6feb;color:#fff;font:600 13.5px/1.4 -apple-system,"PingFang TC","Microsoft JhengHei",sans-serif;box-shadow:0 6px 20px rgba(0,0,0,.2);cursor:pointer';
    b.onclick = go; (document.body || document.documentElement).appendChild(b);
  }
  async function check(opening){
    last = Date.now();
    try{
      var r = await fetch(location.pathname, {method:'HEAD', cache:'no-store'}), h = r.ok && r.headers.get('last-modified');
      if(!h) return;
      var on = Date.parse(h), mine = Date.parse(document.lastModified);
      if(!(on > mine + 2000)) return;
      stamp = new Date(on + 288e5).toISOString().replace(/\D/g,'').slice(0,14);      /* 台北時間 */
      if(new URL(location.href).searchParams.get('v') === stamp) return;
      if(auto || (opening && !touched)) go(); else bar();
    }catch(e){}
  }
  document.addEventListener('input', function(){ touched = true; }, true);
  document.addEventListener('visibilitychange', function(){ if(!document.hidden && Date.now() - last > 60000) check(false); });
  window.addEventListener('pageshow', function(e){ if(e.persisted) check(!touched); });
  check(true);
})();
