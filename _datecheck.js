/* ============================================================
 * _datecheck.js —— 周次核对工具（纯本地计算，零云端调用 / 零积分）
 * 用于：① 管理端上传文件核对是否本周；② 使用端判断报价是否过期。
 * ISO 周：周一为一周起点，与船期表 WKxx 口径一致。
 * ============================================================ */
(function(){
  function pad2(n){ n=String(n); return n.length<2?'0'+n:n }

  // 日期 -> ISO 周 {year, week, key:'2026-W51'}
  function isoWeek(dt){
    var d=new Date(Date.UTC(dt.getFullYear(),dt.getMonth(),dt.getDate()));
    var day=d.getUTCDay()||7;              // 周日=7
    d.setUTCDate(d.getUTCDate()+4-day);    // 移到本周四（ISO 周归属年）
    var ys=new Date(Date.UTC(d.getUTCFullYear(),0,1));
    var w=Math.ceil(((d-ys)/86400000+1)/7);
    return {year:d.getUTCFullYear(), week:w, key:d.getUTCFullYear()+'-W'+pad2(w)};
  }
  // '2026-W51' -> '2026年第51周(WK51)'
  function weekLabel(key){
    var m=/(\d{4})-W(\d{1,2})/.exec(String(key||''));
    return m? m[1]+'年第'+(+m[2])+'周(WK'+(+m[2])+')' : String(key||'');
  }
  // 版本 '12.14' + 年份 -> 周 key
  function priceVersionWeek(ver, year){
    var m=String(ver||'').match(/(\d{1,2})\.(\d{1,2})/);
    if(!m) return null;
    var y=year||new Date().getFullYear();
    return isoWeek(new Date(y,(+m[1])-1,+m[2])).key;
  }
  // 文件名 '…VIP-12.14(1).xlsx' -> {month,day,label:'12.14'}
  function priceDateFromFile(name){
    var m=String(name||'').match(/(\d{1,2})\.(\d{1,2})/);
    return m? {month:+m[1], day:+m[2], label:(+m[1])+'.'+pad2(+m[2])} : null;
  }
  // 文件名 '2026年 WK51 船期表(1).xlsx' -> {year,week,key:'2026-W51'}
  function schedWeekFromFile(name){
    var s=String(name||'');
    var ym=s.match(/(20\d{2})\s*年/);
    var wm=s.match(/WK\s*(\d{1,2})/i);
    if(!wm) return null;
    var year=ym?+ym[1]:new Date().getFullYear();
    var week=+wm[1];
    return {year:year, week:week, key:year+'-W'+pad2(week)};
  }
  // 从 META.updatedAt 取年份，取不到用当前年
  function metaYear(meta){
    if(meta && meta.updatedAt){
      var ym=String(meta.updatedAt).match(/(20\d{2})/);
      if(ym) return +ym[1];
    }
    return new Date().getFullYear();
  }
  // META.scheduleWeek 'WK51' -> {year,week,key}
  function schedWeekFromMeta(meta){
    var wm=String((meta&&meta.scheduleWeek)||'').match(/(\d{1,2})/);
    if(!wm) return null;
    var year=metaYear(meta), week=+wm[1];
    return {year:year, week:week, key:year+'-W'+pad2(week)};
  }
  // META.priceVersion '12.14' -> 周 key
  function priceWeekFromMeta(meta){
    return priceVersionWeek(meta&&meta.priceVersion, metaYear(meta));
  }
  function currentWeek(){ return isoWeek(new Date()).key }

  window.DateCheck={
    isoWeek:isoWeek, weekLabel:weekLabel, priceVersionWeek:priceVersionWeek,
    priceDateFromFile:priceDateFromFile, schedWeekFromFile:schedWeekFromFile,
    metaYear:metaYear, schedWeekFromMeta:schedWeekFromMeta,
    priceWeekFromMeta:priceWeekFromMeta, currentWeek:currentWeek
  };
})();
