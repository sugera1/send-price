/* ============================================================
 * gh-data.js —— GitHub Pages 版数据桥接
 *
 * 数据来自同目录下的 data.json（管理端更新时写回仓库的同一个文件）。
 * - 公开静态托管：无需分享码、无需鉴权、永不过期
 * - 会话内缓存到 sessionStorage，避免重复请求；?refresh=1 强制拉新
 * - 所有筛选在浏览器本地完成，零后端、零费用
 * ============================================================ */
(function(){
  var DATA_URL = 'data.json';
  var CACHE_KEY = 'send_price_gh_v1';
  var callbacks = [];
  var loadedData = null;

  function emit(d){
    loadedData = d;
    window.DATA = d;
    callbacks.forEach(function(cb){ try{ cb(d) }catch(e){} });
  }
  function loadFromCache(){
    try{ var raw=sessionStorage.getItem(CACHE_KEY); if(raw) return JSON.parse(raw) }catch(e){}
    return null;
  }
  function saveCache(d){ try{ sessionStorage.setItem(CACHE_KEY,JSON.stringify(d)) }catch(e){} }
  function isComplete(d){ return d && d.PRICE_ROWS && d.SCHEDULE && d.META }

  function localFallback(){
    if(typeof PRICE_ROWS!=='undefined'){
      return { META:META, WAREHOUSES:WAREHOUSES, CHANNEL_GROUPS:CHANNEL_GROUPS,
        FIVE_WAREHOUSES:FIVE_WAREHOUSES, REGION_COLS:REGION_COLS,
        PRICE_ROWS:PRICE_ROWS, SCHEDULE:SCHEDULE };
    }
    return null;
  }
  function shouldRefresh(){
    try{ return new URLSearchParams(location.search).get('refresh')==='1' }catch(e){ return false }
  }

  function loadRemote(){
    return fetch(DATA_URL+'?t='+Date.now(),{cache:'no-store'})
      .then(function(r){ if(!r.ok) throw new Error('HTTP '+r.status); return r.json() })
      .then(function(d){
        if(isComplete(d)){ saveCache(d); emit(d); return d }
        var l=localFallback(); emit(l||null); return l;
      })
      .catch(function(){
        var c=loadFromCache();
        if(isComplete(c)){ emit(c); return c }
        var l=localFallback(); emit(l||null); return l;
      });
  }

  var cached = shouldRefresh() ? null : loadFromCache();
  if(cached && isComplete(cached)){
    emit(cached);
    loadRemote();               // 后台静默刷新一次，团队无需手动刷新即可见新数据
  } else {
    loadRemote();
  }

  window.GHData = {
    onData: function(cb){
      if(typeof cb!=='function') return;
      if(loadedData){ cb(loadedData) } else { callbacks.push(cb) }
    },
    reload: function(){ sessionStorage.removeItem(CACHE_KEY); return loadRemote() }
  };
})();
