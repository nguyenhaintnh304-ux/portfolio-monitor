// Standalone project. Do not paste beside v19 (overlapping workflows).
// Script Properties: MASTER_SS_ID, optional ADMIN_EMAIL. Email/name/dashboard URL in CONFIG.
// Raw has no client_id: this project serves ONE customer's workbook only.
var PIMS_TZ = 'Asia/Ho_Chi_Minh';
// Universe follows Raw automatically. DIM_ASSET overrides symbol conventions.
function pimsAssetClass(code,dim) {
  if(dim[code]) return String(dim[code].asset_class||'').trim().toUpperCase();
  if(code==='E1VFVN30' || /^FU[A-Z0-9]{6}$/.test(code)) return 'ETF';
  if(/^[A-Z]{3}$/.test(code)) return 'STOCK';
  return 'UNKNOWN';
}
function pimsUniverse() {
  var ss=pimsBook(),dim={},assets={},today=pimsDay(new Date());
  pimsRows(ss,'DIM_ASSET').forEach(function(r){var c=String(r.asset_code||'').trim().toUpperCase();if(!c)return;if(dim[c])throw new Error('DIM_ASSET trùng '+c);dim[c]=r;});
  pimsRows(ss,'Raw').forEach(function(r){
    var code=String(r.asset_code||'').trim().toUpperCase(),type=String(r.order_type||'').trim().toLowerCase();
    if(['buy (bank)','buy (account)','buy','sell','dividend'].indexOf(type)<0 || !code)return;
    var cls=pimsAssetClass(code,dim);
    // Explicitly classified assets outside stocks/ETF remain outside this report.
    if(['STOCK','ETF','UNKNOWN'].indexOf(cls)<0)return;
    var a=assets[code]||(assets[code]={cls:cls,first:''});
    if(pimsDate(r.transaction_date)){var day=pimsDay(r.transaction_date);if(day<=today&&(!a.first||day<a.first))a.first=day;}
  });
  var codes=Object.keys(assets).filter(function(c){return assets[c].first && ['STOCK','ETF'].indexOf(assets[c].cls)>=0;}).sort();
  return {dim:dim,assets:assets,codes:codes,signature:JSON.stringify(codes.map(function(c){return [c,assets[c].first];}))};
}
function pimsProp(k) { return (PropertiesService.getScriptProperties().getProperty(k) || '').trim(); }
function pimsBook() {
  var id = pimsProp('MASTER_SS_ID').replace(/^.*\/d\/([^/]+).*$/, '$1');
  if (!id) throw new Error('Thiếu MASTER_SS_ID');
  return SpreadsheetApp.openById(id);
}
function pimsKey(s) { return String(s || '').trim().toLowerCase().replace(/\s+/g, '_'); }
function pimsRows(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error('Thiếu sheet ' + name);
  var data = sheet.getDataRange().getValues(), headers = data.shift().map(pimsKey);
  if (new Set(headers).size !== headers.length) throw new Error('Trùng tiêu đề ' + name);
  return data.map(function(r, i) {
    var o = {_row:i + 2}; headers.forEach(function(k, j) { o[k] = r[j]; }); return o;
  }).filter(function(r) { return headers.some(function(k) { return r[k] !== ''; }); });
}
function pimsNum(v) { return typeof v === 'number' && isFinite(v) ? v : NaN; }
function pimsDate(v) { return v instanceof Date && !isNaN(v.getTime()); }
function pimsDay(d) { return Utilities.formatDate(d, PIMS_TZ, 'yyyy-MM-dd'); }
function pimsWrite(ss, name, headers, rows) {
  var s = ss.getSheetByName(name) || ss.insertSheet(name); s.clearContents();
  s.getRange(1,1,1,headers.length).setValues([headers]).setBackground('#163453').setFontColor('#ffffff').setFontWeight('bold');
  if (rows.length) s.getRange(2,1,rows.length,headers.length).setValues(rows);
  s.setFrozenRows(1); s.autoResizeColumns(1,headers.length); return s;
}
function setupPims() {
  var ss=pimsBook();
  if(!ss.getSheetByName('PRICE_HISTORY')) pimsWrite(ss,'PRICE_HISTORY',['asset_code','price_date','close_vnd','source_url','fetched_at'],[]);
  if(!ss.getSheetByName('CONFIG')) pimsWrite(ss,'CONFIG',['client_id','name','email','active','dashboard_url','asset_loss_threshold','portfolio_loss_threshold','report_hour','alerts_enabled'],[['KH001','Khách hàng test','',false,'',0.10,0.05,18,true]]);
  var log=ss.getSheetByName('EMAIL_LOG') || pimsWrite(ss,'EMAIL_LOG',['sent_at','report_date','recipient','status'],[]);
  log.hideSheet();
}
function pimsClient(requireActive) {
  var rows=pimsRows(pimsBook(),'CONFIG').filter(function(r){return String(r.client_id || '').trim();});
  if(rows.length!==1) throw new Error('Bộ test dùng đúng một khách hàng trong CONFIG vì Raw chưa có client_id');
  var c=rows[0];
  if(requireActive && String(c.active).toLowerCase()!=='true') throw new Error('CONFIG.active chưa bật');
  return c;
}
function pimsDashboardUrl() {
  return String(pimsClient(false).dashboard_url || '').trim() || ScriptApp.getService().getUrl() || '';
}
function buildPimsReport() {
  var ss = pimsBook(), universe=pimsUniverse(), dim=universe.dim, prices = {}, accepted = [], rejected = [], positions = {};
  var today = pimsDay(new Date()), priceKeys={};
  var historyRows=pimsRows(ss,'PRICE_HISTORY');
  historyRows.forEach(function(r) {
    var c = String(r.asset_code || '').trim().toUpperCase();
    if (!(pimsNum(r.close_vnd)>0) || !pimsDate(r.price_date) || !/^https:\/\//.test(String(r.source_url))) return;
    if (pimsDay(r.price_date)>today) return;
    var priceKey=c+'|'+pimsDay(r.price_date);
    if(priceKeys[priceKey]) throw new Error('Giá close trùng mã/ngày '+priceKey);
    priceKeys[priceKey]=true;
    if (!prices[c] || r.price_date>prices[c].price_date) prices[c] = r;
  });
  pimsRows(ss,'Raw').forEach(function(r) {
    var code = String(r.asset_code || '').trim().toUpperCase(), cl=pimsAssetClass(code,dim);
    var type = String(r.order_type || '').trim().toLowerCase();
    if (!universe.assets[code] || ['buy (bank)','buy (account)','buy','sell','dividend'].indexOf(type)<0) return;
    var reason = '', q=pimsNum(r.quantity), p=pimsNum(r.price), fee=pimsNum(r.fee), total=pimsNum(r.total_spent);
    if (!pimsDate(r.transaction_date)) reason='Ngày giao dịch không hợp lệ';
    else if (pimsDay(r.transaction_date)>today) reason='Giao dịch tương lai';
    else if (type==='dividend' ? (!(total>=0) || !(fee>=0) || q!==0 || p!==0) : (!(q>0) || !(p>0) || !(fee>=0) || !(total>=0))) reason='Thiếu/sai dữ liệu số';
    else if (type!=='dividend' && Math.abs(total-(q*p+(type==='sell' ? -fee : fee)))>Math.max(1000,total*0.001)) reason='Total Spent không khớp quantity × price và fee';
    if (!reason && ['STOCK','ETF'].indexOf(cl)<0) reason='Không nhận diện được mã cổ phiếu/ETF; kiểm tra mã hoặc phân loại trong DIM_ASSET';
    if (reason) { rejected.push([r._row,code,reason]); return; }
    var canonical=code;
    accepted.push([r._row,r.transaction_date,type,code,canonical,cl,r.exchange,q,p,fee,total]);
  });
  accepted.sort(function(a,b) { return a[1]-b[1] || a[0]-b[0]; });
  accepted.forEach(function(r) {
    var c=r[4], a=positions[c] || {code:c,cls:r[5],qty:0,cost:0,buys:0,sales:0,realized:0,dividends:0,blocked:false}; positions[c]=a;
    if (r[2]==='dividend') { a.dividends+=r[10]; return; }
    if (r[2]==='sell') {
      if (r[7]>a.qty+0.000001) a.blocked=true;
      var removed=a.qty>0 ? a.cost/a.qty*r[7] : 0;
      a.cost-=removed; a.qty-=r[7]; a.sales+=r[10]; a.realized+=r[10]-removed;
      if (Math.abs(a.qty)<0.000001) { a.qty=0; a.cost=0; }
    } else { a.qty+=r[7]; a.cost+=r[10]; a.buys+=r[10]; }
  });
  rejected.forEach(function(r) {
    var c=r[1];
    if (positions[c]) positions[c].blocked=true;
  });
  var holdings=Object.keys(positions).sort().map(function(c) {
    var a=positions[c], p=prices[c], age=p ? (new Date(today+'T00:00:00+07:00')-new Date(pimsDay(p.price_date)+'T00:00:00+07:00'))/86400000 : null;
    var maxAge=a.cls==='STOCK' || a.cls==='ETF' ? 4 : 10;
    a.price=p ? p.close_vnd : null; a.date=p ? pimsDay(p.price_date) : ''; a.source=p ? String(p.source_url) : '';
    a.status=a.blocked ? 'Cần kiểm tra lịch sử giao dịch' : a.qty===0 ? 'Đã đóng vị thế' : !p ? 'Chưa có giá xác minh' : age>maxAge ? 'Giá cũ' : 'Đủ dữ liệu định giá';
    a.value=a.blocked ? null : a.qty===0 ? 0 : a.status==='Đủ dữ liệu định giá' ? a.qty*a.price : null;
    a.avgCost=a.blocked ? null : a.qty>0 ? a.cost/a.qty : 0;
    a.unrealized=a.value===null ? null : a.value-a.cost;
    a.pnl=a.unrealized===null ? null : a.realized+a.unrealized+a.dividends;
    a.pnlPct=a.pnl===null || a.buys===0 ? null : a.pnl/a.buys;
    return a;
  });
  var groups=[pimsAggregate(holdings,'Danh mục test'),pimsAggregate(holdings.filter(function(a){return a.cls==='STOCK';}),'Cổ phiếu'),pimsAggregate(holdings.filter(function(a){return a.cls==='ETF';}),'Chứng chỉ quỹ ETF')];
  if(rejected.some(function(r){return !positions[r[1]];})) {groups[0].complete=false;groups[0].value=null;groups[0].pnl=null;groups[0].unrealized=null;groups[0].pnlPct=null;}
  var report={holdings:holdings,summary:groups[0],groups:groups,accepted:accepted.length,rejected:rejected.length,issues:rejected,url:pimsDashboardUrl(),date:today};
  report.alerts=pimsEvaluateAlerts(report,pimsClient(false));
  report.mtd=pimsBuildMtd(accepted,rejected,historyRows,today); return report;
}
function pimsShiftDay(day,n) { return pimsDay(new Date(new Date(day+'T12:00:00+07:00').getTime()+n*86400000)); }
// Replay cumulative total PnL in the current month, or latest priced month
// while the new month has no close yet (e.g. a weekend at month rollover).
// Same metric as the total-PnL card; purchases/sales are not themselves profit.
function pimsBuildMtd(transactions,rejected,history,today) {
  var codes={};transactions.forEach(function(t){codes[t[4]]=true;});
  var start=today.slice(0,7)+'-01', baselineDay=pimsShiftDay(start,-1), lastDay='', histories={}, latest={}, indexes={}, positions={}, txIndex=0;
  history.forEach(function(r){
    var code=String(r.asset_code||'').trim().toUpperCase();
    if(!codes[code] || !pimsDate(r.price_date) || !(pimsNum(r.close_vnd)>0) || !/^https:\/\//.test(String(r.source_url))) return;
    var day=pimsDay(r.price_date); if(day>today) return;
    (histories[code]||(histories[code]=[])).push({day:day,close:r.close_vnd});
    if(day>lastDay) lastDay=day;
  });
  Object.keys(histories).forEach(function(c){histories[c].sort(function(a,b){return a.day.localeCompare(b.day);});indexes[c]=0;});
  var fallback=!!lastDay && lastDay<start;
  if(fallback) {start=lastDay.slice(0,7)+'-01';baselineDay=pimsShiftDay(start,-1);}
  var result={start:start,end:lastDay||null,baselineDate:baselineDay,baselinePnl:null,points:[],note:'PnL tổng tích lũy tại từng ngày, cùng cách tính với card PnL tổng, gồm cổ tức. Ngày nghỉ dùng close gần nhất (tối đa 4 ngày); điểm thiếu giá bị ngắt.'};
  if(!lastDay) {result.note='Chưa có lịch sử close hợp lệ. Chạy backfillPimsHistory hoặc chờ cập nhật close.';return result;}
  if(fallback) result.note='Chưa có close tháng '+today.slice(0,7)+'. Đang hiển thị tháng có giá gần nhất ('+lastDay.slice(0,7)+'), đến '+lastDay+'. Tự chuyển sang tháng mới khi có close. '+result.note;
  function valueOn(day) {
    while(txIndex<transactions.length && pimsDay(transactions[txIndex][1])<=day) {
      var t=transactions[txIndex++], c=t[4], a=positions[c]||(positions[c]={qty:0,cost:0,realized:0,dividends:0,blocked:false});
      if(t[2]==='dividend') a.dividends+=t[10];
      else if(t[2]==='sell') {
        if(t[7]>a.qty+0.000001) a.blocked=true;
        var removed=a.qty>0?a.cost/a.qty*t[7]:0;
        a.realized+=t[10]-removed;a.cost-=removed;a.qty-=t[7];
        if(Math.abs(a.qty)<0.000001){a.qty=0;a.cost=0;}
      } else {a.qty+=t[7];a.cost+=t[10];}
    }
    Object.keys(histories).forEach(function(c){var h=histories[c];while(indexes[c]<h.length && h[indexes[c]].day<=day)latest[c]=h[indexes[c]++];});
    var pnl=0,missing=[],carried=[];
    Object.keys(positions).forEach(function(c){
      var a=positions[c], p=latest[c];
      if(a.blocked){missing.push(c+': lỗi giao dịch');return;}
      if(a.qty>0 && (!p || new Date(day+'T12:00:00+07:00')-new Date(p.day+'T12:00:00+07:00')>4*86400000)){missing.push(c+': thiếu close');return;}
      if(a.qty>0 && p.day<day) carried.push(c+' ('+p.day+')');
      pnl+=a.realized+a.dividends+(a.qty>0?a.qty*p.close-a.cost:0);
    });
    // Rejected transactions lack a reliable economic value; do not publish a
    // complete historical series while any in-scope transaction is invalid.
    if(rejected.length) missing.push('Có giao dịch cần kiểm tra');
    return {pnl:missing.length?null:pnl,missing:missing,carried:carried};
  }
  var baseline=valueOn(baselineDay);result.baselinePnl=baseline.pnl;
  for(var day=start;day<=lastDay;day=pimsShiftDay(day,1)) {
    var v=valueOn(day);
    result.points.push({date:day,pnl:v.pnl,totalPnl:v.pnl,missing:v.missing,carried:v.carried});
  }
  return result;
}
function pimsSetting(c,key,def) {
  if(c[key]===undefined || c[key]==='') return def;
  var v=pimsNum(c[key]); if(!(v>0 && v<=1)) throw new Error('CONFIG.'+key+' phải là tỷ lệ > 0 và <= 100%'); return v;
}
function pimsEvaluateAlerts(report,c) {
  var asset=pimsSetting(c,'asset_loss_threshold',0.10), portfolio=pimsSetting(c,'portfolio_loss_threshold',0.05), result=[];
  report.holdings.forEach(function(a){
    if(a.qty>0 && a.cost>0 && a.unrealized!==null && !a.blocked) result.push({key:a.code,label:a.code,ratio:a.unrealized/a.cost,lossVnd:Math.max(0,-a.unrealized),threshold:asset,breached:a.unrealized/a.cost<=-asset});
  });
  var g=report.summary;
  if(g.complete && g.cost>0) result.push({key:'PORTFOLIO',label:'Toàn danh mục',ratio:g.unrealized/g.cost,lossVnd:Math.max(0,-g.unrealized),threshold:portfolio,breached:g.unrealized/g.cost<=-portfolio});
  return result;
}
function pimsAlertBlock(alerts) {
  var breaches=alerts.filter(function(a){return a.breached;}); if(!breaches.length) return '';
  return '<div style="background:#fff1f2;border:1px solid #fecdd3;padding:16px;margin:16px 0"><b style="color:#b91c1c">Cảnh báo mức lỗ</b>'+breaches.map(function(a){return '<p>'+pimsEscape(a.label)+': lỗ <b>'+pimsFmt(-a.ratio*100)+'%</b> ('+pimsFmt(a.lossVnd)+' VND), ngưỡng '+pimsFmt(a.threshold*100)+'%.</p>';}).join('')+'<small>Tính trên lỗ chưa thực hiện / vốn còn đầu tư, theo giá close.</small></div>';
}
function pimsAggregate(rows,name) {
  var g={name:name,complete:rows.every(function(a){return a.pnl!==null;}),cost:0,buys:0,sales:0,realized:0,dividends:0,value:0,unrealized:0,pnl:0};
  rows.forEach(function(a){['cost','buys','sales','realized','dividends','value','unrealized','pnl'].forEach(function(k){g[k]+=a[k]===null?0:a[k];});});
  g.net=g.buys-g.sales-g.dividends;
  if(rows.some(function(a){return a.blocked;})) ['cost','buys','sales','realized','dividends','net'].forEach(function(k){g[k]=null;});
  if(!g.complete) {g.value=null;g.unrealized=null;g.pnl=null;}
  g.pnlPct=g.pnl!==null && g.buys>0 ? g.pnl/g.buys : null; return g;
}
function pimsEscape(s) { return String(s).replace(/[&<>"']/g,function(c) { return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
function pimsFmt(v) { return v===null ? '—' : Number(v).toLocaleString('vi-VN',{maximumFractionDigits:2}); }
function pimsEmail(report) {
  var url=report.url;
  if (!/^https:\/\//.test(url)) throw new Error('Điền CONFIG.dashboard_url sau khi deploy Web App HTML');
  var g=report.summary;
  function metric(label,value) { return '<td style="padding:16px;background:#f1f5f9"><div style="font-size:12px;color:#64748b">'+label+'</div><b style="font-size:20px">'+pimsFmt(value)+'</b></td>'; }
  var html='<html><body style="background:#f1f5f9;font-family:Arial,sans-serif"><div style="max-width:760px;margin:24px auto;background:white"><div style="background:#163453;color:white;padding:24px"><h2>Danh mục đầu tư test</h2>'+pimsEscape(report.date)+'</div><div style="padding:24px"><p>Xin chào '+pimsEscape(pimsClient(false).name || 'Quý khách')+',</p><table width="100%" cellspacing="6"><tr>'+metric('Giá trị tài sản trong danh mục (VND)',g.value)+metric('Vốn còn đầu tư (VND)',g.cost)+'</tr><tr>'+metric('PnL tổng, gồm cổ tức (VND)',g.pnl)+metric('PnL / tổng tiền mua (%)',g.pnlPct===null?null:g.pnlPct*100)+'</tr></table>';
  if(!g.complete) html+='<p>Chưa đủ giá hoặc lịch sử giao dịch để tính tổng tài sản và PnL toàn danh mục.</p>';
  html+=pimsAlertBlock(report.alerts);
  html+='<p>Lãi/lỗ đã thực hiện: <b>'+pimsFmt(g.realized)+'</b> VND<br>Lãi/lỗ chưa thực hiện: <b>'+pimsFmt(g.unrealized)+'</b> VND<br>Cổ tức tiền mặt: <b>'+pimsFmt(g.dividends)+'</b> VND<br>Tổng tiền mua tích lũy: '+pimsFmt(g.buys)+' VND<br>Vốn ròng chưa thu hồi: '+pimsFmt(g.net)+' VND</p>';
  report.groups.slice(1).forEach(function(group) {
    var cls=group.name==='Cổ phiếu'?'STOCK':'ETF';
    html+='<h3>'+group.name+'</h3><p>Giá trị: '+pimsFmt(group.value)+' VND · PnL tổng: '+pimsFmt(group.pnl)+' VND</p><table width="100%" cellpadding="8" style="border-collapse:collapse;font-size:12px"><tr style="background:#edf2f7"><th align="left">Mã / SL</th><th>Giá vốn / Giá hiện tại</th><th>Giá trị (VND)</th><th>PnL tổng (VND)</th></tr>';
    report.holdings.filter(function(a){return a.cls===cls;}).forEach(function(a) {
      html+='<tr><td>'+pimsEscape(a.code)+'<br>'+pimsFmt(a.qty)+'</td><td align="right">'+pimsFmt(a.avgCost)+' / '+pimsFmt(a.price)+'</td><td align="right">'+pimsFmt(a.value)+'</td><td align="right" style="color:'+(a.pnl===null?'#64748b':a.pnl>=0?'#15803d':'#b91c1c')+'">'+pimsFmt(a.pnl)+'</td></tr><tr><td colspan="4" style="font-size:11px;color:#64748b;border-bottom:1px solid #ddd">'+pimsEscape(a.status)+' · '+pimsEscape(a.date || 'Chưa có ngày giá')+(a.source?' · <a href="'+pimsEscape(a.source)+'">Nguồn giá</a>':'')+'</td></tr>';
    });
    html+='</table>';
  });
  html+='<p style="margin:24px 0"><a href="'+pimsEscape(url)+'" style="display:inline-block;background:#2563eb;color:white;padding:14px 24px;text-decoration:none;border-radius:6px;font-weight:bold">Mở dashboard</a></p><p style="font-size:11px;color:#64748b">Phạm vi: cổ phiếu và ETF có giao dịch trong Raw. Giá vốn bình quân di động theo từng mã, gộp các tài khoản. PnL gồm cổ tức tiền mặt đã ghi nhận; chưa trừ chi phí bán tương lai. Tổng tài sản ở đây chỉ là giá trị chứng khoán trong danh mục test, không gồm tiền mặt và tài sản ngoài phạm vi. Tỷ lệ PnL dùng tổng tiền mua tích lũy, không phải lợi suất năm.</p></div></div></body></html>';
  var alertText=report.alerts.filter(function(a){return a.breached;}).map(function(a){return a.label+': lỗ '+pimsFmt(-a.ratio*100)+'%, ngưỡng '+pimsFmt(a.threshold*100)+'%';}).join('\n');
  return {html:html,text:'Danh mục test '+report.date+'\nGiá trị tài sản: '+pimsFmt(g.value)+' VND\nVốn còn đầu tư: '+pimsFmt(g.cost)+' VND\nPnL tổng: '+pimsFmt(g.pnl)+' VND\n'+alertText+'\nMở dashboard: '+url};
}
function previewPimsEmail() {
  setupPims(); var report=buildPimsReport(), email=pimsEmail(report);
  var file=DriveApp.createFile('PIMS-email-preview-'+report.date+'.html',email.html,MimeType.HTML);
  Logger.log(file.getUrl()); return file.getUrl();
}
function runPimsDailyEmail() { return pimsSendReport(false); }
function runPimsAlertEmail() { return pimsSendReport(true); }
function runPimsTestEmail() {
  var lock=LockService.getScriptLock();if(!lock.tryLock(1000))return;
  try {pimsClient(true);crawlPimsCloseHistory();pimsEnsureHistoryBackfill();}
  finally {lock.releaseLock();}
  return pimsSendReport(false,true);
}
function pimsSendReport(alertOnly,testMode) {
  testMode=testMode===true;
  var lock=LockService.getScriptLock(); if (!lock.tryLock(1000)) return;
  try {
    setupPims(); var report=buildPimsReport(), props=PropertiesService.getScriptProperties();
    var recipient=String(pimsClient(true).email || '').trim();
    if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(recipient) || /@example\./i.test(recipient)) throw new Error('Điền email thật trong CONFIG');
    var client=pimsClient(true), alertsEnabled=String(client.alerts_enabled===undefined?true:client.alerts_enabled).toLowerCase()==='true';
    var stateKey='PIMS_ALERT_STATE_'+client.client_id+'_'+recipient;
    var state=JSON.parse(props.getProperty(stateKey) || '{}');
    // Missing/stale prices do not imply recovery: only update evaluated assets.
    var next=JSON.parse(JSON.stringify(state)), fresh=[];
    report.alerts.forEach(function(a){if(a.breached && state[a.key]!==true) fresh.push(a);next[a.key]=a.breached;});
    if(alertOnly && (!alertsEnabled || !fresh.length)) { if(alertsEnabled) props.setProperty(stateKey,JSON.stringify(next)); return; }
    if(alertOnly) report.alerts=fresh;
    var signature=fresh.map(function(a){return a.key;}).sort().join('_');
    // Test sends never consume the scheduled report or alert state. New prefix
    // separates old manual sends made with the previous shared daily key.
    var key=testMode?null:(alertOnly?'PIMS_ALERT_SENT_':'PIMS_SCHEDULED_SENT_')+report.date+'_'+recipient+(alertOnly?'_'+signature:'');
    if (key && props.getProperty(key)) {
      console.log('SKIPPED_DUPLICATE: '+key);
      pimsBook().getSheetByName('EMAIL_LOG').appendRow([new Date(),report.date,recipient,'SKIPPED_DUPLICATE: '+(alertOnly?'ALERT':'SCHEDULED')]);
      return;
    }
    // No automatic retry after ambiguous send failure: inspect Sent before clearing key.
    var email=pimsEmail(report); if (MailApp.getRemainingDailyQuota()<1) throw new Error('Hết hạn mức gửi email');
    if(key) props.setProperty(key,'SENDING');
    try {
      MailApp.sendEmail({to:recipient,subject:(testMode?'[TEST] ':'')+(alertOnly?'[PIMS] Cảnh báo vượt ngưỡng lỗ | '+report.date:'[PIMS] Danh mục cổ phiếu và CCQ ngày '+report.date),body:email.text,htmlBody:email.html});
      if(key) props.setProperty(key,'SENT');
      if(alertsEnabled && !testMode) props.setProperty(stateKey,JSON.stringify(next));
      pimsBook().getSheetByName('EMAIL_LOG').appendRow([new Date(),report.date,recipient,testMode?'TEST_SENT':alertOnly?'ALERT_SENT':'SCHEDULED_SENT']);
    } catch(e) {
      pimsBook().getSheetByName('EMAIL_LOG').appendRow([new Date(),report.date,recipient,'Cần đối chiếu thư đã gửi: '+e.message]); throw e;
    }
  } finally { lock.releaseLock(); }
}
function installPimsTrigger() {
  pimsClient(true);
  if(!/^https:\/\//.test(pimsDashboardUrl())) throw new Error('Deploy dashboard và điền dashboard_url trước');
  ScriptApp.getProjectTriggers().forEach(function(t) { if (['runPimsDailyEmail','runPimsDailyPipeline'].indexOf(t.getHandlerFunction())>=0) ScriptApp.deleteTrigger(t); });
  [ScriptApp.WeekDay.MONDAY,ScriptApp.WeekDay.TUESDAY,ScriptApp.WeekDay.WEDNESDAY,ScriptApp.WeekDay.THURSDAY,ScriptApp.WeekDay.FRIDAY].forEach(function(day){
    ScriptApp.newTrigger('runPimsDailyPipeline').timeBased().everyWeeks(1).onWeekDay(day).atHour(15).nearMinute(45).inTimezone(PIMS_TZ).create();
  });
}
// Public VNDirect history endpoint. Integration must pass testPimsAutomation in Apps Script.
// Read unadjusted close, not adClose; endpoint returns prices in thousands of VND.
function pimsParseCloses(code,body,today,nowHour) {
  if(!body || !Array.isArray(body.data)) throw new Error('Sai schema dữ liệu giá '+code);
  var seen={};
  return body.data.map(function(r){
    if(String(r.code).toUpperCase()!==code || !/^\d{4}-\d{2}-\d{2}$/.test(String(r.date))) throw new Error('Sai mã hoặc ngày giá '+code);
    var dt=new Date(r.date+'T00:00:00+07:00');
    if(!pimsDate(dt) || pimsDay(dt)!==r.date || seen[r.date]) throw new Error('Ngày không hợp lệ hoặc trùng phiên '+code);
    seen[r.date]=true;
    var price=Number(r.close)*1000;
    if(!(price>0 && price<10000000) || r.close===null || r.close==='') throw new Error('Sai close '+code);
    return {code:code,day:r.date,close:price};
  }).filter(function(r){return r.day<=today && (r.day<today || nowHour>=15.5);});
}
function pimsFetchHistoryTasks(tasks) {
  setupPims(); var ss=pimsBook(), sheet=ss.getSheetByName('PRICE_HISTORY'), existing={}, pending={}, errors=[], added=0;
  pimsRows(ss,'PRICE_HISTORY').forEach(function(r){
    if(!pimsDate(r.price_date)) return;
    var key=String(r.asset_code).trim().toUpperCase()+'|'+pimsDay(r.price_date);
    if(existing[key]) throw new Error('PRICE_HISTORY trùng '+key); existing[key]=r._row;
  });
  var now=new Date(), today=pimsDay(now), clock=Utilities.formatDate(now,PIMS_TZ,'H:mm').split(':'), hour=Number(clock[0])+Number(clock[1])/60;
  tasks.forEach(function(task){
    var code=task.code;
    // Monthly windows contain at most 31 daily closes: size=1000 cannot truncate
    // a valid daily series. Also reject any response reporting omitted rows.
    var url='https://api-finfo.vndirect.com.vn/v4/stock_prices?sort=date:asc&size=1000&page=1&q='+encodeURIComponent('code:'+code+'~date:gte:'+task.from+'~date:lte:'+task.to);
    try{
      var res=UrlFetchApp.fetch(url,{muteHttpExceptions:true,headers:{Accept:'application/json'}});
      if(res.getResponseCode()!==200) throw new Error('HTTP '+res.getResponseCode());
      var body=JSON.parse(res.getContentText());
      if(body.totalElements!==undefined && Number(body.totalElements)>(body.data||[]).length) throw new Error('Nguồn trả thiếu dữ liệu/phân trang');
      var closes=pimsParseCloses(code,body,today,hour);
      closes.forEach(function(r){
        if(r.day<task.from || r.day>task.to) throw new Error('Ngày ngoài khoảng yêu cầu');
        pending[code+'|'+r.day]=[code,new Date(r.day+'T00:00:00+07:00'),r.close,url,now];
      });
      if(!body.data.length && task.from<task.to) console.log('Không có phiên: '+code+' '+task.from+' → '+task.to);
    }catch(e){errors.push(code+' '+task.from+' → '+task.to+': '+e.message);}
  });
  var append=[];
  Object.keys(pending).sort().forEach(function(key){
    if(existing[key]) sheet.getRange(existing[key],1,1,5).setValues([pending[key]]);
    else append.push(pending[key]);
  });
  if(append.length) {
    var needed=sheet.getLastRow()+append.length;
    if(needed>sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(),needed-sheet.getMaxRows());
    sheet.getRange(sheet.getLastRow()+1,1,append.length,5).setValues(append);added=append.length;
  }
  if(errors.length) ss.getSheetByName('EMAIL_LOG').appendRow([now,today,'','SOURCE_ERROR: '+errors.join('; ')]);
  return {added:added,errors:errors};
}
function crawlPimsCloseHistory() {
  var today=pimsDay(new Date());
  // Daily refresh overlaps the previous two weeks to catch corrections/missed runs.
  return pimsFetchHistoryTasks(pimsUniverse().codes.map(function(code){return {code:code,from:pimsShiftDay(today,-14),to:today};}));
}
function pimsHistoryPlan(endDay) {
  var first='',universe=pimsUniverse();
  pimsRows(pimsBook(),'Raw').forEach(function(r){
    if(universe.codes.indexOf(String(r.asset_code||'').trim().toUpperCase())<0 || !pimsDate(r.transaction_date)) return;
    var type=String(r.order_type||'').trim().toLowerCase();
    if(['buy (bank)','buy (account)','buy','sell','dividend'].indexOf(type)<0) return;
    var day=pimsDay(r.transaction_date);if(day<=endDay && (!first || day<first))first=day;
  });
  if(!first) throw new Error('Không có giao dịch hợp lệ để lấy mốc lịch sử');
  // Extra days before first transaction ensure a month-end baseline if needed.
  var from=pimsShiftDay(first,-10), tasks=[];
  while(from<=endDay) {
    var next=new Date(from.slice(0,7)+'-01T12:00:00+07:00');next.setUTCMonth(next.getUTCMonth()+1);
    var nextMonth=pimsDay(next), to=pimsShiftDay(nextMonth,-1);if(to>endDay)to=endDay;
    universe.codes.forEach(function(code){tasks.push({code:code,from:from,to:to});});
    from=nextMonth;
  }
  return {firstTransaction:first,end:endDay,tasks:tasks,signature:universe.signature};
}
function startPimsHistoryBackfill() {
  var props=PropertiesService.getScriptProperties(), plan=pimsHistoryPlan(pimsDay(new Date()));
  props.setProperty('PIMS_HISTORY_JOB',JSON.stringify({end:plan.end,first:plan.firstTransaction,cursor:0,signature:plan.signature}));
  ScriptApp.getProjectTriggers().forEach(function(t){if(t.getHandlerFunction()==='backfillPimsHistory')ScriptApp.deleteTrigger(t);});
  ScriptApp.newTrigger('backfillPimsHistory').timeBased().everyMinutes(1).create();
  return backfillPimsHistory();
}
function backfillPimsHistory() {
  var lock=LockService.getScriptLock();if(!lock.tryLock(1000))return;
  try {
    var props=PropertiesService.getScriptProperties(), job=JSON.parse(props.getProperty('PIMS_HISTORY_JOB')||'null');
    if(!job) {console.log('Chạy startPimsHistoryBackfill trước');return;}
    var plan=pimsHistoryPlan(job.end);
    if(plan.firstTransaction!==job.first || plan.signature!==job.signature) {job.first=plan.firstTransaction;job.signature=plan.signature;job.cursor=0;job.failures=0;}
    var batch=plan.tasks.slice(job.cursor,job.cursor+6), fetched=pimsFetchHistoryTasks(batch);
    // Retry the same batch after source failure; idempotent upsert prevents duplicates.
    if(!fetched.errors.length) {job.cursor+=batch.length;job.failures=0;}
    else job.failures=(job.failures||0)+1;
    var done=job.cursor>=plan.tasks.length;
    if(done) {
      props.setProperty('PIMS_HISTORY_COVERAGE',plan.signature);
      props.deleteProperty('PIMS_HISTORY_JOB');
      ScriptApp.getProjectTriggers().forEach(function(t){if(t.getHandlerFunction()==='backfillPimsHistory')ScriptApp.deleteTrigger(t);});
    } else {
      props.setProperty('PIMS_HISTORY_JOB',JSON.stringify(job));
      if(job.failures>=3) ScriptApp.getProjectTriggers().forEach(function(t){if(t.getHandlerFunction()==='backfillPimsHistory')ScriptApp.deleteTrigger(t);});
    }
    var status={firstTransaction:plan.firstTransaction,through:job.end,completedRequests:job.cursor,totalRequests:plan.tasks.length,done:done,stoppedAfterErrors:job.failures>=3,added:fetched.added,errors:fetched.errors};
    console.log(JSON.stringify(status));return status;
  } finally {lock.releaseLock();}
}
function testPimsAutomation() {
  // Fetch real data and validate prerequisites, without sending or installing triggers.
  var crawl=crawlPimsCloseHistory(), report=buildPimsReport();
  var result={added:crawl.added,sourceErrors:crawl.errors,complete:report.summary.complete,holdings:report.holdings.length,dashboardReady:/^https:\/\//.test(report.url)};
  console.log(JSON.stringify(result)); return result;
}
function runPimsDailyPipeline() {
  var lock=LockService.getScriptLock(); if(!lock.tryLock(1000)) return;
  try { pimsClient(true); crawlPimsCloseHistory(); pimsEnsureHistoryBackfill(); }
  finally { lock.releaseLock(); }
  // Sender acquires its own lock and deduplicates by date/recipient.
  runPimsDailyEmail();
}
function pimsEnsureHistoryBackfill() {
  var props=PropertiesService.getScriptProperties(),universe=pimsUniverse();if(!universe.codes.length)return;
  if(props.getProperty('PIMS_HISTORY_COVERAGE')===universe.signature)return;
  var job=JSON.parse(props.getProperty('PIMS_HISTORY_JOB')||'null');
  if(!job || job.signature!==universe.signature){var plan=pimsHistoryPlan(pimsDay(new Date()));props.setProperty('PIMS_HISTORY_JOB',JSON.stringify({end:plan.end,first:plan.firstTransaction,cursor:0,signature:plan.signature}));}
  if(!ScriptApp.getProjectTriggers().some(function(t){return t.getHandlerFunction()==='backfillPimsHistory';}))ScriptApp.newTrigger('backfillPimsHistory').timeBased().everyMinutes(1).create();
}
// Install once as the owner. Spreadsheet edits enqueue work; a minute worker
// performs authorized source requests after the row has been entered. No mail.
function installPimsRawAutoFetch() {
  setupPims();var ss=pimsBook();
  ScriptApp.getProjectTriggers().forEach(function(t){if(['pimsRawEdited','pimsProcessRawChanges'].indexOf(t.getHandlerFunction())>=0)ScriptApp.deleteTrigger(t);});
  ScriptApp.newTrigger('pimsRawEdited').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('pimsProcessRawChanges').timeBased().everyMinutes(1).create();
  PropertiesService.getScriptProperties().setProperty('PIMS_RAW_REFRESH_PENDING',String(Date.now()));
  console.log('Đã cài tự lấy giá khi sửa Raw; không gửi email.');
}
function pimsRawEdited(e) {
  if(!e || !e.range || e.range.getSheet().getName()!=='Raw' || e.range.getLastRow()<2 || e.range.getColumn()>8)return;
  PropertiesService.getScriptProperties().setProperty('PIMS_RAW_REFRESH_PENDING',String(Date.now()));
  PropertiesService.getScriptProperties().deleteProperty('PIMS_RAW_REFRESH_RETRY');
}
function pimsProcessRawChanges() {
  var props=PropertiesService.getScriptProperties(),pending=props.getProperty('PIMS_RAW_REFRESH_PENDING');
  if(!pending || Number(props.getProperty('PIMS_RAW_REFRESH_RETRY')||0)>=3)return;
  var lock=LockService.getScriptLock();if(!lock.tryLock(1000))return;
  try {
    var universe=pimsUniverse(),today=pimsDay(new Date()),latest={};
    pimsRows(pimsBook(),'PRICE_HISTORY').forEach(function(r){
      if(!pimsDate(r.price_date) || !(pimsNum(r.close_vnd)>0) || !/^https:\/\//.test(String(r.source_url)))return;
      var code=String(r.asset_code||'').trim().toUpperCase(),day=pimsDay(r.price_date);
      if(day<=today && (!latest[code] || day>latest[code]))latest[code]=day;
    });
    // Get recent prices first so a newly entered symbol need not wait for the
    // full multi-month backfill. Further missing symbols continue next minute.
    var missing=universe.codes.filter(function(c){return !latest[c] || latest[c]<pimsShiftDay(today,-4);});
    var result=pimsFetchHistoryTasks(missing.slice(0,6).map(function(c){return {code:c,from:pimsShiftDay(today,-14),to:today};}));
    pimsEnsureHistoryBackfill();
    if(result.errors.length) {
      props.setProperty('PIMS_RAW_REFRESH_RETRY',String(Number(props.getProperty('PIMS_RAW_REFRESH_RETRY')||0)+1));
      console.warn('Lấy giá sau sửa Raw lỗi; xem EMAIL_LOG. Sau 3 lượt lỗi sẽ chờ lần sửa Raw tiếp theo.');
    } else if(missing.length<=6 && props.getProperty('PIMS_RAW_REFRESH_PENDING')===pending) {
      props.deleteProperty('PIMS_RAW_REFRESH_PENDING');props.deleteProperty('PIMS_RAW_REFRESH_RETRY');
    }
    console.log(JSON.stringify({event:'RAW_PRICE_REFRESH',symbols:missing.slice(0,6),sourceErrors:result.errors,mailSent:false}));
  } finally {lock.releaseLock();}
}

// Deploy Web App with Google sign-in. Viewer must be the CONFIG customer or ADMIN_EMAIL.
// If Google does not expose the viewer identity, fail closed; never return private data.
function pimsAuthorizeDashboard() {
  var viewer=String(Session.getActiveUser().getEmail() || '').toLowerCase();
  var client=String(pimsClient(false).email || '').trim().toLowerCase();
  var admin=pimsProp('ADMIN_EMAIL').toLowerCase();
  if(!viewer || (viewer!==client && viewer!==admin)) throw new Error('Tài khoản Google này chưa được cấp quyền dashboard');
}
function doGet() {
  pimsAuthorizeDashboard();
  var template=HtmlService.createTemplateFromFile('Dashboard');
  template.reportJson=JSON.stringify(buildPimsReport()).replace(/</g,'\\u003c');
  return template.evaluate().setTitle('PIMS | Danh mục đầu tư').addMetaTag('viewport','width=device-width, initial-scale=1');
}
