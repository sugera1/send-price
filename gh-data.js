/* ============================================================
 * gh-data.js v3 —— 契约驱动的数据桥接（源头防旧缓存）
 *
 * 设计原则：
 *   1. 缓存不设固定键，也不作首屏渲染源：首屏一律以 data.json 为准，
 *      sessionStorage 仅在断网/请求失败时兜底。
 *   2. 缓存键由数据自身的 SCHEMA_VERSION 派生，并带指针记录当前版本；
 *      任何结构升级（v3/v4…）自动使旧缓存失效，无需再手动改 key。
 *   3. contract() 校验完整 schema（含列映射与船期渠道列），不满足即丢弃。
 *   4. 每次数据到达都发 onData(d, info)，info.changed 表示与上次渲染不同，
 *      页面据此自动重绘，杜绝「后台更新了但屏幕还是旧的」。
 * ============================================================ */
(function(){
  var DATA_URL = 'data.json';
  var PTR_KEY = 'send_price_gh_schema_ptr';
  var KEY_PREFIX = 'send_price_gh_s';
  var callbacks = [];
  var loadedData = null;
  var lastSig = '';

  function keyOf(ver){ return KEY_PREFIX + ver }

  // 数据契约：缺任一映射字段都视为不可用，防止旧结构数据进入查询端
  function contract(d){
    if(!d || !d.SCHEMA_VERSION || !d.META || !d.WAREHOUSES ||
       !d.CHANNEL_GROUPS || !d.FIVE_WAREHOUSES || !d.PRICE_ROWS || !d.SCHEDULE ||
       !d.REGION_COLS || !d.PRICE_COL_MAP || !d.SCHED_COLS) return false;
    var sc=d.SCHED_COLS;
    for(var k in sc){
      if(!sc[k] || sc[k].channel==null || sc[k].etd==null || sc[k].eta==null ||
         !sc[k].byWh || !Object.keys(sc[k].byWh).length) return false;
    }
    return Object.keys(sc).length>0;
  }
  function signature(d){
    try{ return d.SCHEMA_VERSION+'|'+JSON.stringify(d.META)+'|'+d.PRICE_ROWS.length+'|'+
      JSON.stringify(d.REGION_COLS)+'|'+JSON.stringify(d.SCHED_COLS) }catch(e){ return String(Date.now()) }
  }
  function emit(d, source){
    var sig = d ? signature(d) : '';
    var changed = sig !== lastSig;
    if(d) lastSig = sig;
    loadedData = d;
    window.DATA = d;
    callbacks.forEach(function(cb){ try{ cb(d, {source:source, changed:changed}) }catch(e){} });
  }
  function clearCache(){
    try{
      sessionStorage.removeItem(PTR_KEY);
      sessionStorage.removeItem('send_price_gh_v1'); // 清理历史固定键
      var del=[];
      for(var i=0;i<sessionStorage.length;i++){
        var k=sessionStorage.key(i);
        if(k && k.indexOf(KEY_PREFIX)===0) del.push(k);
      }
      del.forEach(function(k){ sessionStorage.removeItem(k) });
    }catch(e){}
  }
  function loadFromCache(){
    try{
      var ver=sessionStorage.getItem(PTR_KEY);
      if(!ver) return null;
      var raw=sessionStorage.getItem(keyOf(ver));
      if(!raw) return null;
      var d=JSON.parse(raw);
      if(!contract(d) || String(d.SCHEMA_VERSION)!==String(ver)){
        clearCache(); return null;
      }
      return d;
    }catch(e){ clearCache(); return null }
  }
  function saveCache(d){
    try{
      clearCache();
      sessionStorage.setItem(keyOf(d.SCHEMA_VERSION), JSON.stringify(d));
      sessionStorage.setItem(PTR_KEY, String(d.SCHEMA_VERSION));
    }catch(e){}
  }
  function localFallback(){
    if(typeof PRICE_ROWS!=='undefined'){
      return { SCHEMA_VERSION:SCHEMA_VERSION, META:META, WAREHOUSES:WAREHOUSES,
        CHANNEL_GROUPS:CHANNEL_GROUPS, FIVE_WAREHOUSES:FIVE_WAREHOUSES,
        REGION_COLS:REGION_COLS, PRICE_COL_MAP:PRICE_COL_MAP, SCHED_COLS:SCHED_COLS,
        SCHEMA_INFO:SCHEMA_INFO, PRICE_ROWS:PRICE_ROWS, SCHEDULE:SCHEDULE };
    }
    return null;
  }
  function shouldRefresh(){
    try{ return new URLSearchParams(location.search).get('refresh')==='1' }catch(e){ return false }
  }
  function useFallbackOrCache(){
    var c=shouldRefresh()?null:loadFromCache();
    if(contract(c)){ emit(c,'cache'); return c }
    var l=localFallback();
    if(contract(l)){ emit(l,'fallback'); return l }
    emit(null,'none');
    return null;
  }
  function loadRemote(){
    return fetch(DATA_URL+'?t='+Date.now(),{cache:'no-store'})
      .then(function(r){ if(!r.ok) throw new Error('HTTP '+r.status); return r.json() })
      .then(function(d){
        if(!contract(d)) throw new Error('数据结构不符合契约');
        saveCache(d);
        emit(d,'remote');
        return d;
      })
      .catch(useFallbackOrCache);
  }

  // 首屏直接拉远端；缓存仅在失败时兜底，从根上杜绝旧缓存先渲染
  window.GHData = {
    contract: contract,
    onData: function(cb){
      if(typeof cb!=='function') return;
      if(loadedData){ cb(loadedData, {source:'init', changed:false}) } else { callbacks.push(cb) }
    },
    reload: function(){ clearCache(); return loadRemote() }
  };
  loadRemote();
})();
