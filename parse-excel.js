/* ============================================================
 * parse-excel.js —— 浏览器端解析价格表 + 船期表
 * 依据表格结构实测规则（合并单元格向下继承、ETD补零、版本号提取）
 * 依赖全局 XLSX (SheetJS)
 * ============================================================ */
(function(){
  var FIVE = ['SBD1','TEB9','SMF3','LAX9','CLT2','ONT8','LAS1'];
  var REGION_COLS = {
    '华南': { tax: 4,  duty: 5,  time: 6  },
    '华东': { tax: 8,  duty: 12, time: 16 },
    '宁波': { tax: 9,  duty: 13, time: 16 },
    '上海': { tax: 10, duty: 14, time: 16 },
    '苏州': { tax: 11, duty: 15, time: 16 },
    '青岛': { tax: 18, duty: 19, time: 20 },
    '福建': { tax: 22, duty: 24, time: 26 },
    '福州': { tax: 23, duty: 25, time: 26 },
    '天津': { tax: 28, duty: 29, time: 30 }
  };
  var WAREHOUSES_DEFAULT = [
    { label:'深圳总仓',source:'深圳总仓',region:'华南',priceArea:'华南',cargoIdx:1 },
    { label:'东莞仓',source:'东莞',region:'华南',priceArea:'华南',cargoIdx:4 },
    { label:'福永/广州仓',source:'福永/广州',region:'华南',priceArea:'华南',cargoIdx:2 },
    { label:'中山仓',source:'中山',region:'华南',priceArea:'华南',cargoIdx:3 },
    { label:'潮汕仓',source:'潮汕',region:'华南',priceArea:'华南',cargoIdx:5 },
    { label:'观澜监管仓',source:'观澜',region:'华南',priceArea:'华南',cargoIdx:0 },
    { label:'金华仓',source:'金华',region:'华东',priceArea:'华东',cargoIdx:1 },
    { label:'宁波仓',source:'宁波',region:'华东',priceArea:'宁波',cargoIdx:2 },
    { label:'杭州仓',source:'杭州',region:'华东',priceArea:'华东',cargoIdx:3 },
    { label:'苏州仓',source:'苏州',region:'华东',priceArea:'苏州',cargoIdx:4 },
    { label:'上海仓',source:'上海',region:'华东',priceArea:'上海',cargoIdx:5 },
    { label:'厦门/泉州仓',source:'厦门/泉州',region:'福建',priceArea:'福建',cargoIdx:1 },
    { label:'福州仓',source:'福州',region:'福建',priceArea:'福州',cargoIdx:4 },
    { label:'青岛仓',source:'青岛',region:'青岛',priceArea:'青岛',cargoIdx:1 },
    { label:'天津仓',source:'天津',region:'天津',priceArea:'天津',cargoIdx:1 }
  ];
  var CHANNEL_GROUPS = {
    '特快':['美森特快'], '快船':['全美20日达'],
    '普船':['全美25日达','萨瓦纳45日达','纽约45日达','全美特惠','萨瓦纳特惠','纽约特惠']
  };

  // 构造合并单元格继承映射
  function makeInherit(ws, grid){
    var map={};
    (ws['!merges']||[]).forEach(function(m){
      var anchor = (grid[m.s.r]&&grid[m.s.r][m.s.c]!=null)?grid[m.s.r][m.s.c]:'';
      for(var r=m.s.r;r<=m.e.r;r++) for(var c=m.s.c;c<=m.e.c;c++){
        if(r===m.s.r&&c===m.s.c) continue;
        map[r+','+c]=anchor;
      }
    });
    return function(r,c){
      if(map.hasOwnProperty(r+','+c)) return map[r+','+c];
      return (grid[r]&&grid[r][c]!=null)?grid[r][c]:'';
    };
  }
  function gridOf(ws){ return XLSX.utils.sheet_to_json(ws,{header:1,defval:'',raw:true}) }

  function normETD(v){
    var s=String(v==null?'':v).trim();
    if(/^\d+(\.\d)?$/.test(s)) return Number(s).toFixed(2); // 12.2 -> 12.20
    return s;
  }

  // 价格表：直送专线 sheet -> PRICE_ROWS
  function parsePrice(file){
    var wb=XLSX.read(new Uint8Array(file),{type:'array',cellDates:false});
    var sn=wb.SheetNames.filter(function(n){return n.replace(/\s/g,'')==='直送专线'})[0];
    if(!sn) throw new Error('价格表中找不到「直送专线」sheet（实际有：'+wb.SheetNames.join('、')+'）');
    var ws=wb.Sheets[sn], grid=gridOf(ws), cell=makeInherit(ws,grid);
    var rows=[];
    for(var r=0;r<grid.length;r++){
      var code=String(cell(r,2)==null?'':cell(r,2)).trim();
      if(FIVE.indexOf(code)<0) continue;
      var d=cell(r,3);
      if(typeof d!=='number' || isNaN(d)) continue; // 排除备注行
      var parts=[r+1];
      for(var c=0;c<33;c++){ // A~AG（AG=返回目录，数据行恒空，保留空字段以对齐手工格式）
        var v=cell(r,c); parts.push(v==null?'':String(v));
      }
      rows.push(parts.join('|'));
    }
    if(!rows.length) throw new Error('价格表未解析到五大仓数据，请确认表格格式');
    var base=file.__name.replace(/\.xlsx?$/i,'').replace(/\s*\(\d+\)\s*$/,'');
    var mv=(base.match(/\d{1,2}\.\d{1,2}/g)||[]).pop()||'';
    return {rows:rows, version:mv};
  }

  // 船期表：船期表 sheet -> SCHEDULE
  function parseSchedule(file){
    var wb=XLSX.read(new Uint8Array(file),{type:'array',cellDates:false});
    var sn=wb.SheetNames.filter(function(n){return n.replace(/\s/g,'')==='船期表'})[0];
    if(!sn) throw new Error('船期表中找不到「船期表」sheet（实际有：'+wb.SheetNames.join('、')+'）');
    var ws=wb.Sheets[sn], grid=gridOf(ws), cell=makeInherit(ws,grid);
    var SCHEDULE={华南:[],华东:[],福建:[],青岛:[],天津:[]};
    var lastRegion='';
    for(var r=0;r<grid.length;r++){
      var region=String(cell(r,0)==null?'':cell(r,0)).trim();
      if(region==='区域'||region.indexOf('船期表')>=0){ lastRegion=''; continue }
      if(!region) region=lastRegion;
      if(!region) continue;
      lastRegion=region;
      var voyage=String(cell(r,5)==null?'':cell(r,5)).trim();
      if(!voyage||voyage==='船名航次') continue;
      if(!SCHEDULE[region]) SCHEDULE[region]=[];
      var row=[r+1];
      for(var c=0;c<17;c++) row.push(String(cell(r,c)==null?'':cell(r,c)));
      row[15]=normETD(cell(r,14)); // O列ETD补零
      row[16]=String(cell(r,15)==null?'':cell(r,15)); // P列ETA原样
      SCHEDULE[region].push(row.join('|'));
    }
    var m=file.__name.match(/WK\s*(\d+)/i);
    var week=m?('WK'+m[1]):'';
    if(!week){ var t=String(grid[3]&&grid[3][0]||''); var q=t.match(/WK\s*(\d+)/i); week=q?('WK'+q[1]):'' }
    return {schedule:SCHEDULE, week:week};
  }

  window.ExcelParser={
    parse:function(priceFile, schedFile){
      var p=parsePrice(priceFile), s=parseSchedule(schedFile);
      return {
        payload:{
          META:{priceVersion:p.version, scheduleWeek:s.week, updatedAt:new Date().toISOString().slice(0,10)},
          WAREHOUSES:WAREHOUSES_DEFAULT,
          CHANNEL_GROUPS:CHANNEL_GROUPS,
          FIVE_WAREHOUSES:FIVE,
          REGION_COLS:REGION_COLS,
          PRICE_ROWS:p.rows,
          SCHEDULE:s.schedule
        },
        stat:{priceRows:p.rows.length, schedRows:Object.keys(s.schedule).reduce(function(a,k){return a+s.schedule[k].length},0)}
      };
    }
  };
})();
