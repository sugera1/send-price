/* ============================================================
 * parse-excel.js v2 —— 表头驱动的 Excel 解析器（源头防错版）
 *
 * 设计原则：
 *   1. 不写死任何列号。价格列、船期截货列一律由表头文字动态识别，
 *      表头怎么排就怎么读，以后换表结构也能自动适配。
 *   2. 完整性校验：必需区域 × 必需字段缺一即拦截，绝不静默取空列。
 *   3. 数值合理性校验：含税/自税/时效取到错位值时直接拦截，避免错价。
 *   4. 识别结果随数据一起写入 data.json，查询端按同一份映射取数。
 *
 * 依赖全局 XLSX (SheetJS)
 * ============================================================ */
(function(root){
  var FIVE = ['SBD1','TEB9','SMF3','LAX9','CLT2','ONT8','LAS1'];
  var REQUIRED_REGIONS = ['华南','华东','宁波','上海','苏州','青岛','福建','福州','天津'];
  var SCHED_REGIONS = ['华南','华东','福建','青岛','天津'];
  var FIELD_KEYS = ['tax','duty','time'];
  var FIELD_CN = { tax:'含税', duty:'自税', time:'全程时效' };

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

  /* ---------- 基础工具 ---------- */
  function txt(v){ return v==null?'':String(v).trim() }
  function key(v){ return txt(v).replace(/\s+/g,'').replace(/[()（）]/g,'') }
  // 有些 Excel 把格式拉到上百万行（!ref 极大但真实单元格很少），先裁剪到真实数据区
  function gridOf(ws){
    var ref=ws['!ref']?XLSX.utils.decode_range(ws['!ref']):null;
    if(ref && ref.e.r>5000){
      var last=0, maxC=0;
      for(var k in ws){
        if(k.charAt(0)==='!') continue;
        var a=XLSX.utils.decode_cell(k);
        if(ws[k] && ws[k].v!==undefined && ws[k].v!==''){
          if(a.r>last) last=a.r;
          if(a.c>maxC) maxC=a.c;
        }
      }
      var sub={};
      for(var k2 in ws){
        if(k2.charAt(0)==='!') continue;
        if(XLSX.utils.decode_cell(k2).r<=last) sub[k2]=ws[k2];
      }
      sub['!ref']=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:last,c:maxC}});
      sub['!merges']=(ws['!merges']||[]).filter(function(m){return m.s.r<=last});
      return {grid:XLSX.utils.sheet_to_json(sub,{header:1,defval:'',raw:true}), ws:sub};
    }
    return {grid:XLSX.utils.sheet_to_json(ws,{header:1,defval:'',raw:true}), ws:ws};
  }
  function colCount(grid){ var n=0; grid.forEach(function(r){ if(r.length>n)n=r.length }); return n }
  function normETD(v){
    var s=txt(v);
    if(/^\d+(\.\d)?$/.test(s)) return Number(s).toFixed(2);
    return s;
  }
  function makeInherit(ws, grid){
    var map={}, big=[];
    (ws['!merges']||[]).forEach(function(m){
      var anchor=(grid[m.s.r]&&grid[m.s.r][m.s.c]!=null)?grid[m.s.r][m.s.c]:'';
      var area=(m.e.r-m.s.r+1)*(m.e.c-m.s.c+1);
      if(area<=2000){
        for(var r=m.s.r;r<=m.e.r;r++) for(var c=m.s.c;c<=m.e.c;c++){
          if(r===m.s.r&&c===m.s.c) continue;
          map[r+','+c]=anchor;
        }
      }else{
        big.push({r0:m.s.r,r1:m.e.r,c0:m.s.c,c1:m.e.c,anchor:anchor});
      }
    });
    return function(r,c){
      if(map.hasOwnProperty(r+','+c)) return map[r+','+c];
      for(var i=0;i<big.length;i++){
        var b=big[i];
        if(r>=b.r0&&r<=b.r1&&c>=b.c0&&c<=b.c1) return b.anchor;
      }
      return (grid[r]&&grid[r][c]!=null)?grid[r][c]:'';
    };
  }
  function findCol(cell, r, kw, maxC){
    for(var c=0;c<maxC;c++) if(key(cell(r,c)).indexOf(kw)>=0) return c;
    return -1;
  }
  function findColRaw(grid, r, kw, maxC){
    var row=grid[r]||[];
    for(var c=0;c<maxC;c++) if(key(row[c]).indexOf(kw)>=0) return c;
    return -1;
  }
  function lastDataRow(grid){
    for(var r=grid.length-1;r>=0;r--){
      var row=grid[r];
      if(row) for(var c=0;c<row.length;c++) if(txt(row[c])!=='') return r;
    }
    return -1;
  }
  function classifyField(t){
    if(t.indexOf('含税')>=0) return 'tax';
    if(t.indexOf('自税')>=0) return 'duty';
    if(t.indexOf('理赔时效')>=0) return null;   // 理赔时效不是报价里的「全程时效」
    if(t.indexOf('时效')>=0) return 'time';
    return null;
  }
  function regionTokens(t){
    if(!t) return [];
    return t.split(/[\/、,，|]+/).map(function(x){return x.trim()})
      .filter(function(x){return REQUIRED_REGIONS.indexOf(x)>=0});
  }
  function colName(idx1){ return XLSX.utils.encode_col(idx1-1) } // parts 索引 -> Excel 列字母

  /* ---------- 价格表：按表头自动识别列 ---------- */
  function parsePrice(file){
    var wb=XLSX.read(new Uint8Array(file),{type:'array',cellDates:false});
    var sn=wb.SheetNames.filter(function(n){return n.replace(/\s/g,'')==='直送专线'})[0];
    if(!sn) throw new Error('价格表中找不到「直送专线」sheet（实际有：'+wb.SheetNames.join('、')+'）');
    var g=gridOf(wb.Sheets[sn]), ws=g.ws, grid=g.grid, cell=makeInherit(ws,grid);
    var maxC=colCount(grid), scan=Math.min(grid.length,20);
    var rowField=-1, rowRegion=-1, rowUnit=-1;
    for(var r=0;r<scan;r++){
      for(var c=0;c<maxC;c++){
        var t=key(cell(r,c));
        if(!t) continue;
        if(rowField<0 && t.indexOf('下单渠道')>=0) rowField=r;
        if(rowRegion<0 && t==='区域') rowRegion=r;
        if(rowUnit<0 && (t.indexOf('仓库代码')>=0 || t.indexOf('起收量')>=0)) rowUnit=r;
      }
    }
    if(rowField<0||rowRegion<0||rowUnit<0)
      throw new Error('「直送专线」表头无法识别（需含「下单渠道」「区域」「仓库代码」），已拦截更新。');

    var colSeries=findCol(cell,rowField,'渠道系列',maxC)+1;
    var colChannel=findCol(cell,rowField,'下单渠道',maxC)+1;
    var colCode=findCol(cell,rowUnit,'仓库代码',maxC)+1;
    if(colChannel<2||colCode<2)
      throw new Error('「直送专线」未能定位「下单渠道」或「仓库代码」列，已拦截更新。');

    // 逐列扫描表头：含税/自税列自带「区域」与「起收量(KG/CBM)」；
    // 时效列通常不带区域文字，归属它所在价格块（前一个时效列之后到本时效列之间）的所有区域。
    var colInfo=[];
    for(var c=0;c<maxC;c++){
      var f=classifyField(key(cell(rowField,c)));
      var regs=regionTokens(key(cell(rowRegion,c)));
      var unit=key(cell(rowUnit,c));
      var isPrice=(f==='tax'||f==='duty') && /KG|CBM/.test(unit) && regs.length>0;
      colInfo.push({c:c,idx:c+1,field:f,regions:regs,unit:unit,isPrice:isPrice,head:key(cell(rowField,c))});
    }
    var regionCols={}, headerCols=[], block=null;
    function put(rg,f,idx){
      regionCols[rg]=regionCols[rg]||{};
      if(regionCols[rg][f]!=null && regionCols[rg][f]!==idx)
        throw new Error('表头重复：'+rg+' 的「'+FIELD_CN[f]+'」出现多列（'+colName(regionCols[rg][f])+'、'+colName(idx)+'）');
      regionCols[rg][f]=idx;
      headerCols.push({col:colName(idx),field:f,regions:[rg]});
    }
    function flushBlock(){
      if(!block) return;
      var uniq={};
      block.regions.forEach(function(r){uniq[r]=true});
      var regs=Object.keys(uniq);
      block.cols.forEach(function(ci){
        if(ci.field==='time') regs.forEach(function(rg){put(rg,'time',ci.idx)});
        else if(ci.isPrice) ci.regions.forEach(function(rg){put(rg,ci.field,ci.idx)});
      });
      block=null;
    }
    colInfo.forEach(function(ci){
      if(ci.isPrice){
        if(!block) block={regions:[],cols:[]};
        ci.regions.forEach(function(r){block.regions.push(r)});
        block.cols.push(ci);
      }else if(ci.field==='time'){
        if(block){ block.cols.push(ci); flushBlock() }
      }else if(block && /DW送达时段|理赔时效|返回目录/.test(ci.head)){
        flushBlock();
      }
    });
    flushBlock();

    // 完整性校验：所有价格区域 × 三类字段都必须有列
    var missing=[];
    REQUIRED_REGIONS.forEach(function(rg){
      FIELD_KEYS.forEach(function(f){
        if(regionCols[rg]==null||regionCols[rg][f]==null) missing.push(rg+'·'+FIELD_CN[f]);
      });
    });
    if(missing.length)
      throw new Error('价格表表头与预期不符，缺少：'+missing.join('、')+'。已拦截更新，请核对「直送专线」表头是否调整。');

    // 逐行提取 + 数值合理性校验（防止表头没变但列内容错位导致静默错价）
    var rows=[];
    for(var r=0;r<grid.length;r++){
      var code=txt(cell(r,colCode-1));
      if(FIVE.indexOf(code)<0) continue;
      var ch=txt(cell(r,colChannel-1));
      if(!ch) continue;
      var parts=[r+1];
      for(var c=0;c<maxC;c++) parts.push(txt(cell(r,c)));
      for(var ri=0;ri<REQUIRED_REGIONS.length;ri++){
        var rg=REQUIRED_REGIONS[ri], rc=regionCols[rg];
        ['tax','duty'].forEach(function(f){
          var v=parts[rc[f]]||'';
          if(!v||v==='*') return;
          var num=parseFloat(v);
          if(isNaN(num))
            throw new Error('第'+(r+1)+'行 '+code+'：'+rg+'·'+FIELD_CN[f]+'（'+colName(rc[f])+'列）为非数值内容，疑似列错位，已拦截更新。');
          if(f==='tax' && (num<=0||num>=200))
            throw new Error('第'+(r+1)+'行 '+code+'：'+rg+'·含税（'+colName(rc[f])+'列）数值 '+num+' 超出合理区间，疑似列错位，已拦截更新。');
          if(f==='duty' && num<50)
            throw new Error('第'+(r+1)+'行 '+code+'：'+rg+'·自税（'+colName(rc[f])+'列）数值 '+num+' 超出合理区间，疑似列错位，已拦截更新。');
        });
        var tv=parts[rc.time]||'';
        if(tv && tv!=='*' && !/自然日|天|小时/.test(tv))
          throw new Error('第'+(r+1)+'行 '+code+'：'+rg+'·全程时效（'+colName(rc.time)+'列）取到「'+tv+'」不是时效文字，疑似列错位，已拦截更新。');
      }
      rows.push(parts.join('|'));
    }
    if(!rows.length) throw new Error('价格表未解析到五大仓数据，请确认表格格式');
    var base=file.__name.replace(/\.xlsx?$/i,'').replace(/\s*\(\d+\)\s*$/,'');
    var mv=(base.match(/\d{1,2}\.\d{1,2}/g)||[]).pop()||'';
    return {
      rows:rows, version:mv, regionCols:regionCols,
      colMap:{series:colSeries,channel:colChannel,code:colCode},
      headerCols:headerCols
    };
  }

  /* ---------- 船期表：按每块表头自动识别截货列 ---------- */
  function matchSource(source, cutNames){
    if(cutNames[source]!=null) return source;
    var ks=Object.keys(cutNames);
    for(var i=0;i<ks.length;i++){
      if(ks[i].indexOf(source)>=0 || source.indexOf(ks[i])>=0) return ks[i];
    }
    return null;
  }
  function parseSchedule(file){
    var wb=XLSX.read(new Uint8Array(file),{type:'array',cellDates:false});
    var sn=wb.SheetNames.filter(function(n){return n.replace(/\s/g,'')==='船期表'})[0];
    if(!sn) throw new Error('船期表中找不到「船期表」sheet（实际有：'+wb.SheetNames.join('、')+'）');
    var g=gridOf(wb.Sheets[sn]), ws=g.ws, grid=g.grid, cell=makeInherit(ws,grid);
    var maxC=colCount(grid), lastR=lastDataRow(grid);
    var schedCols={};
    var headerRows=[];
    for(var r=0;r<=lastR;r++){
      if(findColRaw(grid,r,'截货时间',maxC)>=0) headerRows.push(r);
    }
    if(!headerRows.length)
      throw new Error('船期表表头无法识别（找不到「截货时间」表头行），已拦截更新。');
    var colRegion=findColRaw(grid,headerRows[0],'区域',maxC);
    if(colRegion<0) colRegion=0;

    headerRows.forEach(function(hr){
      var region=key(cell(hr,colRegion));
      if(SCHED_REGIONS.indexOf(region)<0){
        // 表头行「区域」列常为区域二字或合并区，区域名可能在紧随其后的数据行
        for(var rr=hr+1; rr<=Math.min(lastR,hr+6); rr++){
          var cand=key(cell(rr,colRegion));
          if(SCHED_REGIONS.indexOf(cand)>=0){ region=cand; break }
        }
      }
      if(SCHED_REGIONS.indexOf(region)<0) return;
      var cutStart=findColRaw(grid,hr,'截货时间',maxC);
      var channel=findColRaw(grid,hr,'FBA渠道',maxC);
      var voyage=findColRaw(grid,hr,'船名航次',maxC);
      var etd=findColRaw(grid,hr,'ETD',maxC);
      var eta=findColRaw(grid,hr,'ETA',maxC);
      if(cutStart<0||channel<0||voyage<0||etd<0||eta<0)
        throw new Error('船期表 '+region+' 区块表头不完整（需含 FBA渠道/截货时间/船名航次/ETD/ETA），已拦截更新。');
      // 仓名行只读原始单元格锚点：横向合并的仓名不能重复覆盖到相邻列
      var names={}, nameRow=grid[hr+1]||[], stopCol=findColRaw(grid,hr+1,'起运港',maxC);
      if(stopCol<0) stopCol=cutStart+10;
      for(var c=cutStart;c<stopCol;c++){
        var nm=key(nameRow[c]);
        if(nm && nm!=='*') names[nm]=c+1; // parts 索引
      }
      if(!Object.keys(names).length)
        throw new Error('船期表 '+region+' 区块未识别到截货仓名列，已拦截更新。');
      schedCols[region]={cutStart:cutStart+1,channel:channel+1,voyage:voyage+1,etd:etd+1,eta:eta+1,cutNames:names,byWh:{}};
    });

    var sMissing=SCHED_REGIONS.filter(function(rg){return !schedCols[rg]});
    if(sMissing.length)
      throw new Error('船期表缺少区域块：'+sMissing.join('、')+'，已拦截更新。');

    // 把每个国内仓的「截货列」按仓名直接绑定到仓标签，彻底摆脱 cargoIdx 数字耦合
    var bindProblems=[];
    WAREHOUSES_DEFAULT.forEach(function(w){
      var sc=schedCols[w.region];
      if(!sc) return;
      var hit=matchSource(w.source, sc.cutNames);
      if(!hit){ bindProblems.push(w.label+'（'+w.region+'）'); return }
      sc.byWh[w.label]=sc.cutNames[hit];
    });
    if(bindProblems.length)
      throw new Error('船期表表头中找不到这些仓库的截货列：'+bindProblems.join('、')+'。已拦截更新。');

    var SCHEDULE={华南:[],华东:[],福建:[],青岛:[],天津:[]};
    for(var r=0;r<=lastR;r++){
      var region=key(cell(r,colRegion));
      var sc=schedCols[region];
      if(!sc) continue;
      var voyage=txt(cell(r,sc.voyage-1));
      if(!voyage||voyage==='船名航次') continue;
      var row=[r+1];
      for(var c=0;c<maxC;c++) row.push(txt(cell(r,c)));
      row[sc.etd]=normETD(cell(r,sc.etd-1));
      row[sc.eta]=txt(cell(r,sc.eta-1));
      SCHEDULE[region].push(row.join('|'));
    }
    var cnt=Object.keys(SCHEDULE).reduce(function(a,k){return a+SCHEDULE[k].length},0);
    if(!cnt) throw new Error('船期表未解析到有效船期行，请确认表格格式');

    var m=file.__name.match(/WK\s*(\d+)/i);
    var week=m?('WK'+m[1]):'';
    if(!week){ var t=txt(grid[3]&&grid[3][0]); var q=t.match(/WK\s*(\d+)/i); week=q?('WK'+q[1]):'' }
    return {schedule:SCHEDULE, week:week, schedCols:schedCols};
  }

  function summary(p,s){
    var lines=['价格列自动识别：'+p.headerCols.length+' 个表头列'];
    REQUIRED_REGIONS.forEach(function(rg){
      var c=p.regionCols[rg];
      lines.push('  '+rg+'：含税 '+colName(c.tax)+' / 自税 '+colName(c.duty)+' / 全程时效 '+colName(c.time));
    });
    lines.push('船期列自动识别（渠道 '+colName(s.schedCols['华南'].channel)+' / ETD '+colName(s.schedCols['华南'].etd)+' / ETA '+colName(s.schedCols['华南'].eta)+'）：');
    SCHED_REGIONS.forEach(function(rg){
      var sc=s.schedCols[rg];
      lines.push('  '+rg+'：'+Object.keys(sc.byWh).map(function(w){return w+'='+colName(sc.byWh[w])}).join('、'));
    });
    return lines.join('\n');
  }

  root.ExcelParser={
    parse:function(priceFile, schedFile){
      var p=parsePrice(priceFile), s=parseSchedule(schedFile);
      return {
        payload:{
          SCHEMA_VERSION:3,
          META:{priceVersion:p.version, scheduleWeek:s.week, updatedAt:new Date().toISOString().slice(0,10)},
          WAREHOUSES:WAREHOUSES_DEFAULT,
          CHANNEL_GROUPS:CHANNEL_GROUPS,
          FIVE_WAREHOUSES:FIVE,
          REGION_COLS:p.regionCols,
          PRICE_COL_MAP:p.colMap,
          SCHED_COLS:s.schedCols,
          SCHEMA_INFO:summary(p,s),
          PRICE_ROWS:p.rows,
          SCHEDULE:s.schedule
        },
        stat:{priceRows:p.rows.length, schedRows:Object.keys(s.schedule).reduce(function(a,k){return a+s.schedule[k].length},0)}
      };
    }
  };
})(typeof window!=='undefined'?window:globalThis);
