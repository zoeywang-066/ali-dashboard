// Shared desktop controls. Keep the selection and sort for each independent view.
const byId = id => document.getElementById(id);
const safe = escHtml;
const chartRefs = new Map();
const view = {
  home:{ranking:'country',signal:'issues',window:'7',measure:'both'},
  project:{metric:'both'},country:{metric:'both'},dau:{},dac:{mode:'regular'},
  rebate:{mode:'roi'},special:{}
};
const tableState = new Map();
const tables = new Map();
const valid = x => x != null && Number.isFinite(x);
const change = (v,p) => valid(v) && p>0 ? (v/p-1)*100 : null;
const pct = x => valid(x) ? (x>0?'+':'')+x.toFixed(1)+'%' : '—';
const md = d => d ? d.slice(4,6)+'/'+d.slice(6) : '';
const timeSpan = d => d.dates?.length ? `${dsToInput(d.dates[0])} 至 ${dsToInput(d.dates.at(-1))} · ${d.dates.length} 天` : '';
const timeInfo = d => `<span>${timeSpan(d)}</span>`;
const textVal = v => safe(v??'—');
const titleRow = (title,info='',actions='')=>`<div class="dash-head"><div><h2>${safe(title)}</h2>${info}</div>${actions}</div>`;
const row = (title,info='',actions='')=>`<div class="row"><div><h3>${safe(title)}</h3><span class="muted">${safe(info)}</span></div>${actions}</div>`;
const tools = (...pieces)=>`<div class="tools">${pieces.join('')}</div>`;
const noRows = (msg='所选日期暂无数据')=>`<div class="empty">${safe(msg)}</div>`;
const metricBar = items=>`<dl class="metrics" id="${activeTab==='home'?'kpi-bar':activeTab+'-metrics'}">`+
  items.map(([name,val,hint='',tone=''])=>`<div class="stat"><dt>${safe(name)}</dt><dd>${safe(val)}</dd><small class="${tone}">${safe(hint)}</small></div>`).join('')+'</dl>';
const seg = (key,labels,selected)=>`<div class="seg" data-control="${key}">`+
  Object.entries(labels).map(([id,name])=>`<button type="button" data-option="${id}" class="${id===selected?'active':''}" aria-pressed="${id===selected}">${safe(name)}</button>`).join('')+'</div>';
const download = key=>`<button class="download" data-download="${key}" title="下载当前明细 CSV" aria-label="下载当前明细 CSV"></button>`;
const stateOf = id=>{
  if(!tableState.has(id)) tableState.set(id,{search:'',order:'',factor:-1});
  return tableState.get(id);
};
const find = (id,label='搜索名称或 ID')=>`<input class="find" type="search" data-search="${id}" placeholder="${label}" aria-label="${label}" value="${safe(stateOf(id).search)}">`;
const mount = (id,head='')=>`<div class="grid-box">${head?`<div class="grid-head">${head}</div>`:''}<div id="${id}" class="scroll"></div></div>`;
const fmtNumber=v=>v==null?'—':fmtCount(v);
const stamp=(v)=>`<span class="${v>0?'good':v<0?'bad':''}">${pct(v)}</span>`;
const headline=(v,r)=>`<button class="name" title="${safe(v)}">${safe(v)}</button>${r.id?`<div class="id">${safe(r.id)}</div>`:''}`;
const spark = max=>v=>`<div class="spark"><i style="--size:${Math.min(100,100*Math.max(0,v)/(max||1))}%"></i><b>${fmtUsd(v)}</b></div>`;
const groupLabel={project:'项目',country:'国家'};
const counts = (obj)=>Object.keys(obj||{}).length;
const priority = rows=>rows.sort((a,b)=>(b.spend??0)-(a.spend??0));
const choose = (state,rows,defaultKey=rows[0]?.key)=>{
  if(!rows.some(r=>r.key===state.key)) state.key=defaultKey;
  return rows.find(r=>r.key===state.key);
};

function csvFile(name,records){
  const field = value=>{
    let s=String(value??'');
    if(typeof value==='string' && /^\s*[=+\-@]/.test(s)) s="'"+s;
    return '"'+s.replaceAll('"','""')+'"';
  };
  const csv=records.map(r=>r.map(field).join(',')).join('\r\n');
  const a=document.createElement('a');
  a.href=URL.createObjectURL(new Blob(['\uFEFF',csv],{type:'text/csv;charset=utf-8'}));
  a.download=name+'.csv';
  a.click();
  setTimeout(()=>URL.revokeObjectURL(a.href),3000);
}

// Columns contain field, title, display formatter and optional CSS class.
// Sort and export use the original numeric values, never the formatted strings.
function matches(r,q){
  return [r.name,r.id,r.group,r.country,r.tag].some(s=>s?.toLowerCase().includes(q));
}
function grid(id,rows,cols,onPick,selected){
  const state=stateOf(id), el=byId(id);
  if(!cols.some(c=>c[0]===state.order)) state.order='';
  const paint=()=>{
    const q=state.search.trim().toLowerCase();
    const data=q ? rows.filter(r=>matches(r,q)) : rows.slice();
    const key=state.order;
    if(key)data.sort((a,b)=>{
      const x=a[key],y=b[key];
      if(x==null||y==null) return Number(x==null)-Number(y==null);
      return (typeof x==='number'?x-y:String(x).localeCompare(String(y),'zh'))*state.factor;
    });
    const th=cols.map(([k,label,,cls=''],i)=>{
      const active=key===k;
      return `<th class="${cls}" ${active?`aria-sort="${state.factor>0?'ascending':'descending'}"`:''}><button data-column="${i}" title="按${safe(label)}排序">${safe(label)}${active?state.factor>0?' ↑':' ↓':''}</button></th>`;
    }).join('');
    const body=data.map((r,i)=>`<tr data-row="${i}" class="${onPick?'pick':''} ${r.key===selected&&selected!=null?'chosen':''}">`+
      cols.map(([k,label,fmt=textVal,cls=''])=>`<td class="${cls}">${fmt(r[k],r)}</td>`).join('')+'</tr>').join('');
    el.innerHTML=`<table class="data"><thead><tr>${th}</tr></thead><tbody>${body||`<tr><td class="empty" colspan="${cols.length}">${q?'没有匹配结果':'当前范围暂无记录'}</td></tr>`}</tbody></table>`;
    el.onclick=e=>{
      const head=e.target.closest('[data-column]'), tr=e.target.closest('tr[data-row]');
      if(head){
        const k=cols[+head.dataset.column][0];
        state.factor=state.order===k?-state.factor:k==='name'?1:-1;
        state.order=k;
        el.scrollTop=0;
        paint();
      }else if(tr&&onPick)onPick(data[+tr.dataset.row]);
    };
    tables.set(id,{paint,save(){
      const fields=cols.map(c=>[c[0],c[0].startsWith('day:')?c[0].slice(4):c[1]]);
      if(data.some(r=>r.id)&&!fields.some(c=>c[0]==='id'))fields.splice(1,0,['id','Campaign ID']);
      csvFile(`AliExpress_${id}_${dateStart}_${dateEnd}`,[fields.map(c=>c[1]),...data.map(r=>fields.map(c=>r[c[0]]))]);
    }});
  };
  paint();
}

const colors=['#4f51ce','#008980','#cf7629','#b04277','#126a9d','#8553ad','#4a8654','#a36a4b'];
const barColor='#9daaf2',lineColor='#087f74';
const axisFormat=(unit,n)=>unit==='roi'?fmtRoi(n):unit==='cost'?fmtDacCost(n):unit==='count'?fmtNumber(n):fmtUsd(n);
function plot(id,title,subtitle='',compact=false){
  return `<div class="plot"><div class="plot-head"><h3>${safe(title)}</h3>${subtitle}</div>
    <div class="chart-space ${compact?'compact':''}"><canvas id="${id}" role="img" aria-label="${safe(title)}"></canvas></div>
    <div id="${id}-keys" class="chart-foot"></div></div>`;
}
function legend(bar,line){
  return `<div class="series">${bar?`<span style="--key:${barColor}">${safe(bar)}</span>`:''}${line?`<span style="--key:${lineColor}">${safe(line)}</span>`:''}</div>`;
}
function combo(spend,ratio,bar='消耗',line='24H ROI',unit='roi',metric='both'){
  const ds=[];
  if(metric!=='roi')ds.push({label:bar,data:spend,unit:'usd',type:'bar',color:barColor});
  if(metric!=='spend')ds.push({label:line,data:ratio,unit,type:'line',color:lineColor});
  return ds;
}
function draw(id,d,series,showKey=false){
  const canvas=byId(id);
  const dates=d.dates||[], n=dates.length;
  if(!series.length || !series.some(s=>s.data?.some(valid))){
    canvas.parentElement.innerHTML=noRows();
    return;
  }
  const bars=series.find(s=>s.type==='bar'), lines=series.find(s=>s.type==='line');
  const scales={x:{...weekendXAxis(),stacked:true,grid:{display:false},ticks:{...weekendXAxis().ticks,maxRotation:0,autoSkip:true,autoSkipPadding:12,maxTicksLimit:Math.max(4,Math.floor(canvas.parentElement.clientWidth/51))}}};
  for(const s of [bars,lines].filter(Boolean)){
    const right=s.type==='line'&&!!bars;
    scales[s.type]={position:right?'right':'left',stacked:s.type==='bar',beginAtZero:true,
      border:{display:false},grace:'12%',grid:{drawOnChartArea:!right,color:'#edf0f6'},
      ticks:{maxTicksLimit:6,font:{size:11},color:'#64748b',callback:v=>s.unit==='roi'?v+'x':s.unit==='count'?fmtCount(v):'$'+v.toLocaleString()}};
  }
  const datasets=series.map(s=>{
    const isBar=s.type==='bar',c=s.color;
    return {...s,yAxisID:s.type,borderColor:c,backgroundColor:isBar?c:'transparent',borderWidth:isBar?0:2.4,
      order:isBar?2:1,pointRadius:n>60?0:n>22?2:3,pointHoverRadius:5,pointBackgroundColor:c,
      pointBorderWidth:1.3,pointBorderColor:'#fff',borderRadius:3,maxBarThickness:44,barPercentage:.82,
      tension:.18,spanGaps:false};
  });
  const chart=new Chart(canvas,{type:'bar',data:{labels:d.labels,dates,datasets},
    options:{responsive:true,maintainAspectRatio:false,animation:false,interaction:{mode:'index',intersect:false},
      layout:{padding:{top:14,right:7}},scales,
      plugins:{legend:{display:false},
        datalabels:{display:ctx=>ctx.dataset.type==='line'&&n<=31?'auto':false,
          formatter:(v,ctx)=>{
            if(!valid(v))return null;
            const rr=ctx.dataset.rebateRoi?.[ctx.dataIndex];
            return axisFormat(ctx.dataset.unit,v)+(valid(rr)?'\n返后 '+fmtRoi(rr):'');
          },align:'top',anchor:'end',offset:2,padding:2,borderRadius:2,backgroundColor:'rgba(255,255,255,.87)',
          color:c=>c.dataset.borderColor,font:{size:11,weight:'600'}},
        tooltip:{usePointStyle:true,filter:c=>valid(c.raw),callbacks:{
          title:rows=>rows.length?dsToInput(dates[rows[0].dataIndex]):'',
          label:c=>{
            const s=c.dataset,rr=s.rebateRoi?.[c.dataIndex];
            return s.label+'  '+axisFormat(s.unit,c.raw)+(valid(rr)?' · 返后 '+fmtRoi(rr):'');
          }
        }}
      }
    }
  });
  chartRefs.set(id,chart);
  if(showKey){
    const keys=byId(id+'-keys');
    const names=[...new Set(series.map(s=>s.name))];
    keys.innerHTML=names.map((name,i)=>`<button data-series="${i}" aria-pressed="true"><i class="swatch" style="background:${series.find(s=>s.name===name).color.slice(0,7)}"></i>${safe(name)}</button>`).join('');
    keys.onclick=e=>{
      const btn=e.target.closest('[data-series]');
      if(!btn)return;
      const visible=!btn.classList.toggle('off');
      btn.setAttribute('aria-pressed',visible);
      series.forEach((s,i)=>{if(s.name===names[+btn.dataset.series])chart.setDatasetVisibility(i,visible)});
      chart.update();
    };
  }
}


const measures={both:'消耗 + ROI',spend:'消耗',roi:'ROI'};
function currentPanel(){return byId('panel-'+activeTab)}
function groupRows(d,kind){
  const raw=kind==='country'?d.country_raw:d.proj_raw;
  return priority(Object.entries(raw).map(([name,r])=>{
    const spend=sumVals(r.spend),gmv=sumVals(r.gmv);
    return {key:name,name,spend,gmv,roi:spend>0?gmv/spend:null,daily:spend/d.labels.length,raw:r};
  }).filter(r=>r.spend>0));
}
function openGroup(kind,name){
  const s=view[kind];
  s.key=name;
  s.overview='one';
  s.focus=null;
  stateOf(kind+'-grid').search='';
  stateOf(kind+'-daily').search='';
  switchTab(kind);
}
function renderHome(){
  const d=getFilteredData(),s=view.home, n=d.dates.length, p=d.platform;
  if(!n){currentPanel().innerHTML=noRows();return}
  const start=ALL_DATES.indexOf(d.dates[0]);
  const prior=BASE_DATA.platform;
  const prevSpend=start>=n?sumVals(prior.spend.slice(start-n,start)):null;
  const prevGmv=start>=n?sumVals(prior.gmv.slice(start-n,start)):null;
  const spend=sumVals(p.spend),gmv=sumVals(p.gmv);
  const compare=(label,value,old,fmt,direction=false)=>{
    const delta=change(value,old);
    return [label,fmt(value),valid(delta)?'较前 '+n+' 天 '+pct(delta):'前期不可比',
      !direction||!delta?'':delta>0?'good':'bad'];
  };
  const kpis=[
    compare('实际消耗',spend,prevSpend,fmtUsd),
    compare('日均消耗',spend/n,prevSpend/n,fmtUsd),
    compare('24H GMV',gmv,prevGmv,fmtUsd),
    compare('24H ROI',spend>0?gmv/spend:null,prevGmv/prevSpend,fmtRoi,true),
    ['有消耗的 Campaign',fmtCount(Object.values(d.camp_ds).reduce((a,b)=>a+b.filter(x=>x.type==='bar').length,0)),
      counts(d.country_summary)+' 个国家分组 · '+counts(d.proj_summary)+' 个项目']
  ];
  const rank=groupRows(d,s.ranking).map(r=>({...r,share:spend>0?r.spend/spend:null})), label=groupLabel[s.ranking];
  const sd=ALL_SIGNALS[s.window],m=sd.meta;
  const categories={issues:`需关注 ${m.n_issues}`,opportunity:`可放量 ${m.n_opps}`,anomaly:`异常波动 ${m.n_anomalies}`};
  const alerts=sd.signals.filter(r=>s.signal==='issues'?['warning','critical'].includes(r.level):r.level===s.signal)
    .map(r=>({...r,name:r.label,tag:r.tag.replace('日内','日间')}));
  const key='signals-'+s.signal;
  currentPanel().innerHTML=titleRow('投放概览',timeInfo(d),'<span>Moloco 本地日期实际消耗 · 返点前</span>')+
    metricBar(kpis)+
    `<div class="split home">${plot('platformRoiChart','平台趋势',tools(legend(s.measure!=='roi'?'消耗 USD':'',s.measure!=='spend'?'ROI':''),seg('measure',measures,s.measure)))}
    ${mount('home-ranking','<h3>消耗排行</h3>'+seg('ranking',{country:'国家',project:'项目'},s.ranking))}</div>`+
    row('最新投放信号',`${m.recent} 对比 ${m.prev}`,tools(seg('signal',categories,s.signal),
      seg('window',{1:'近 1 天',3:'近 3 天',7:'近 7 天'},s.window),find(key,'搜索国家、项目或名称'),download(key)))+
    mount(key);
  draw('platformRoiChart',d,combo(p.spend,p.roi,'消耗','24H ROI','roi',s.measure));
  grid('home-ranking',rank,[['name',label,headline],['spend','消耗',spark(rank[0]?.spend)],['roi','ROI',fmtRoi],['share','占比',v=>valid(v)?(v*100).toFixed(1)+'%':'—']],
    r=>openGroup(s.ranking,r.key));
  grid(key,alerts,[['name','监测对象',headline],['group','所属分组',textVal,'text'],['tag','信号',(v,r)=>`<span class="tag ${r.level}">${safe(v)}</span>`,'text'],
    ['r_spend','消耗',fmtUsd],['p_roi','前期 ROI',fmtRoi],['r_roi','本期 ROI',fmtRoi],
    ['chg','ROI 变化',stamp],...(s.signal==='anomaly'?[['cv','波动系数',v=>v==null?'—':v+'%']]:[]),
    ['action','建议',textVal,'note']],r=>{
      setRangeToLast(+s.window);
      period=+s.window;
      openGroup(Object.hasOwn(BASE_DATA.proj_raw,r.group)?'project':'country',r.group);
    });
}

function dailyColumns(d,format,field='dailyValues'){
  return d.dates.map((ds,i)=>['day:'+ds,md(ds),(value,r)=>{
    const rr=field==='roiSeries'?r.rebate?.[i]:null;
    return format(value)+(rr!=null?`<div class="good">返后 ${fmtRoi(rr)}</div>`:'');
  },'day'+(isWeekendDs(ds)?' wk':'')]);
}
function attachDays(rows,d,field='dailyValues'){
  rows.forEach(r=>d.dates.forEach((ds,i)=>r['day:'+ds]=r[field]?.[i]));
  return rows;
}
function selectRow(key,r){
  const s=view[key];
  s.key=r.key;
  s.focus=null;
  s.overview='one';
  stateOf(key+'-daily').search='';
  renderActive();
}
function seriesTools(s){
  return tools(seg('scope',{top:'前 5',all:'全部',...(s.focus?{single:'单条'}:{})},s.focus?'single':s.scope||'top'),
    find(activeTab+'-daily','搜索 Campaign 名称或 ID'),download(activeTab+'-daily'));
}
function seriesRows(s,rows){
  const q=stateOf(activeTab+'-daily').search.trim().toLowerCase();
  if(q)rows=rows.filter(r=>matches(r,q));
  if(s.focus&&!rows.some(r=>r.key===s.focus))s.focus=null;
  return s.focus?rows.filter(r=>r.key===s.focus):s.scope==='all'?rows:rows.slice(0,5);
}
function toggleFocus(s,r){
  s.focus=r.key===s.focus?null:r.key;
  renderActive();
}
function campaignSeries(rows,metric){
  return rows.flatMap((r,i)=>{
    const c=colors[i%colors.length];
    return combo(r.spendSeries,r.roiSeries,r.name+' · 消耗',r.name+' · ROI','roi',metric).map(ds=>({
      ...ds,name:r.name,color:ds.type==='bar'?c+'72':c,rebateRoi:ds.type==='line'?r.rebate:null
    }));
  });
}
function renderGroup(){
  const kind=activeTab,s=view[kind],d=getFilteredData(),label=groupLabel[kind];
  if(!d.dates.length){currentPanel().innerHTML=noRows();return}
  const rows=groupRows(d,kind);
  const selected=choose(s,rows);
  if(!selected){currentPanel().innerHTML=noRows();return}
  const ds=d.camp_ds[selected.key]||[],roi=new Map(ds.filter(x=>x.type==='line').map(x=>[x.label,x]));
  const camps=priority(ds.filter(x=>x.type==='bar').map(x=>{
    const spend=sumVals(x.data),gmv=sumVals(x.gmv),line=roi.get(x.label);
    return {name:x.label,key:x.label,id:x.campaignId,spend,gmv,roi:spend>0?gmv/spend:null,
      spendSeries:x.data,roiSeries:line?.data,rebate:line?.rebateRoi};
  }));
  const charts=seriesRows(s,camps), overview=s.overview==='all';
  const list=kind+'-grid',daily=kind+'-daily';
  const id=kind==='country'?'countryChart':'projChart';
  const meta=overview?'全部'+label:selected.name+' · '+fmtUsd(selected.spend)+' · ROI '+fmtRoi(selected.roi);
  currentPanel().innerHTML=titleRow(label+'表现',timeInfo(d),seg('overview',{one:'当前'+label,all:'全部对比'},s.overview||'one'))+
    `<div class="split">${mount(list,`<h3>${rows.length} 个${label}</h3>`+find(list,'搜索'+label)+download(list))}
     ${plot(id,meta,legend('消耗 USD','24H ROI'))}</div>`+
    row(selected.name+' · Campaign',camps.length+' 条，按消耗排序',tools(seg('metric',measures,s.metric),seriesTools(s)))+
    (camps.length?plot(kind+'CampChart',s.focus||'分 Campaign 日趋势',`<small>图中 ${charts.length} 条 · 明细 ${camps.length} 条</small>`,true)+
      row('分天明细',s.metric==='spend'?'每日消耗，USD':'每日 24H ROI')+mount(daily):noRows());
  grid(list,rows,[['name',label,headline],['spend','总消耗',fmtUsd],['daily','日均',fmtUsd],['roi','24H ROI',fmtRoi]],
    r=>selectRow(kind,r),selected.key);
  draw(id,d,overview?campaignSeries(rows.map(r=>({name:r.name,spendSeries:r.raw.spend,roiSeries:r.raw.roi})),'both'):
    combo(selected.raw.spend,selected.raw.roi),overview);
  if(!camps.length)return;
  draw(kind+'CampChart',d,campaignSeries(charts,s.metric),true);
  const field=s.metric==='spend'?'spendSeries':'roiSeries';
  grid(daily,attachDays(camps,d,field),[['name','Campaign / ID',headline],['spend','总消耗',fmtUsd],
    ['gmv','24H GMV',fmtUsd],['roi','区间 ROI',fmtRoi],...dailyColumns(d,s.metric==='spend'?fmtUsd:fmtRoi,field)],
    r=>toggleFocus(s,r),s.focus);
}


const costLine=(name,data,i=0)=>({type:'line',unit:'cost',color:colors[i%colors.length],name,label:name,data});
function renderCost(){
  const kind=activeTab,s=view[kind],dac=kind==='dac',label=kind.toUpperCase();
  const d=dac?getFilteredDacData():getFilteredDauCostData();
  const title=titleRow(label+' 成本',timeInfo(d),tools(
    `<span>${dac?'24H DAC':'Session DAU'} · USD</span>`,
    dac?seg('mode',{regular:'国家 / 项目',special:'DAC 专项'},s.mode):''));
  if(!d.dates?.length){currentPanel().innerHTML=title+noRows();return}
  if(dac&&s.mode==='special'){renderSpecial(d,title);return}
  const rows=priority(Object.entries(d.country_summary).map(([name,r])=>({
    key:name,name,spend:r.cost,unit:r[kind+'_cost'],volume:r[kind],daily:r.daily_spend,
    values:d.country_daily[name]
  })));
  const selected=choose(s,rows);
  if(!selected){currentPanel().innerHTML=title+noRows();return}
  const list=kind+'-grid',daily=kind+'-daily';
  const ids=new Map();
  for(const bar of BASE_DATA.camp_ds[selected.name]||[]){
    if(bar.type==='bar'&&bar.campaignId)ids.set(bar.label,bar.campaignId);
  }
  const campaigns=Object.entries(d.camp_daily[selected.name]||{}).filter(([,a])=>a.some(valid))
    .map(([name,values])=>({key:name,name,id:ids.get(name),days:values.filter(valid).length,
      last:values.at(-1),dailyValues:values})).sort((a,b)=>b.days-a.days||a.name.localeCompare(b.name));
  const visible=seriesRows(s,campaigns);
  const latest=selected.values.at(-1);
  const diff=change(latest,selected.values.at(-2));
  currentPanel().innerHTML=title+`<div class="split">
    ${mount(list,'<h3>国家 / 项目</h3>'+find(list,'搜索国家或项目')+download(list))}
    ${plot(kind+'TrendChart',selected.name+' · '+label+' 成本',
      `<small>区间 ${fmtDacCost(selected.unit)} · 日均消耗 ${fmtUsd(selected.daily)}</small>`)}
    </div>`+
    row(selected.name+' · Campaign 成本',`${md(d.dates.at(-1))} 整体 ${fmtDacCost(latest)} · 较前日 ${pct(diff)}`,seriesTools(s))+
    (campaigns.length?plot(kind+'CampChart',s.focus||'日趋势',`<small>按有数天数排列 · 图中 ${visible.length} / ${campaigns.length} 条</small>`,true)+
       row('分天成本',label+' · USD')+mount(daily):noRows());
  grid(list,rows,[['name','分组',headline],['spend','消耗',fmtUsd],['volume',label+' 数',fmtNumber],['unit','成本',fmtDacCost]],
    r=>selectRow(kind,r),selected.key);
  draw(kind+'TrendChart',d,[costLine(selected.name,selected.values)]);
  if(campaigns.length){
    draw(kind+'CampChart',d,visible.map((r,i)=>costLine(r.name,r.dailyValues,i)),true);
    grid(daily,attachDays(campaigns,d),[['name','Campaign',headline],['days','有数天数'],...dailyColumns(d,fmtDacCost)],
      r=>toggleFocus(s,r),s.focus);
  }
}

function renderSpecial(d,title){
  const s=view.special,sp=d.dac_special||{},ov=sp.overall;
  const campaignIds=new Map();
  for(const ds of Object.values(BASE_DATA.camp_ds)){
    for(const bar of ds){
      if(bar.type!=='bar'||!bar.campaignId)continue;
      if(!campaignIds.has(bar.label))campaignIds.set(bar.label,new Set());
      campaignIds.get(bar.label).add(bar.campaignId);
    }
  }
  const rows=priority(Object.entries(sp.campaigns||{}).filter(([,e])=>e.cost||e.dac||e.gmv)
    .map(([key,r])=>{
      const ids=campaignIds.get(key);
      return {...r,name:key,key,spend:r.cost,id:ids?.size===1?[...ids][0]:null};
    }));
  if(!ov||!rows.length){currentPanel().innerHTML=title+noRows('当前日期范围暂无 DAC 专项记录');return}
  const total={...ov,key:'overall',name:'专项整体',spend:ov.cost};
  const selected=choose(s,[total,...rows]);
  const kpis=[['专项消耗',fmtUsd(ov.cost),'日均 '+fmtUsd(ov.daily_spend)],['24H DAC',fmtNumber(ov.dac),rows.length+' 个 Campaign'],
    ['DAC 成本',fmtDacCost(ov.dac_cost),'总消耗 / 24H DAC'],['24H GMV',fmtUsd(ov.gmv),'客户后端'],['24H ROI',fmtRoi(ov.roi),'24H GMV / 总消耗']];
  currentPanel().innerHTML=title+metricBar(kpis)+
    `<div class="split wide">${mount('special-list','<h3>DAC 专项</h3>'+find('special-list','搜索 Campaign')+download('special-list'))}
    ${plot('dacSpecCostChart',selected.name+' · DAC 成本','<small>'+fmtDacCost(selected.dac_cost)+'</small>')}</div>
    <div class="duo">${plot('dacSpecSpendChart','消耗与 DAC 数',legend('消耗 USD','DAC 数'),true)}
    ${plot('dacSpecRoiChart','成交与回报',legend('24H GMV','24H ROI'),true)}</div>`+
    row('专项汇总','名称含「DAC专项」',tools(find('special-detail','搜索 Campaign'),download('special-detail')))+mount('special-detail');
  const fields=[['name','Campaign',headline],['spend','消耗',fmtUsd],['dac','DAC 数',fmtNumber],['dac_cost','成本',fmtDacCost]];
  const pick=r=>{s.key=r.key;renderActive()};
  grid('special-list',[total,...rows],fields,pick,s.key);
  grid('special-detail',[total,...rows],[...fields,['daily_spend','日均消耗',fmtUsd],['gmv','24H GMV',fmtUsd],['roi','24H ROI',fmtRoi]],pick,s.key);
  draw('dacSpecCostChart',d,[costLine('DAC 成本',selected.cost_series)]);
  draw('dacSpecSpendChart',d,combo(selected.spend_series,selected.dac_series,'消耗','DAC 数','count'));
  draw('dacSpecRoiChart',d,combo(selected.gmv_series,selected.roi_series,'24H GMV','ROI'));
}

function renderRebate(){
  const d=getFilteredRebateData(),s=view.rebate,p=d.platform;
  const head=titleRow('返点后监测',timeInfo(d),'<span>支出：客户 costdsp 返点后'+(d.paused?' · 暂停更新':'')+'</span>');
  if(!d.dates.length){currentPanel().innerHTML=head+noRows('所选日期无返点后数据，最早从 2026-08-14 开始');return}
  const entries=map=>priority(Object.entries(map).filter(([,r])=>r.spend||r.gmv||r.dac)
    .map(([key,r])=>({...r,key,name:r.campaign_name||key,id:r.campaign_id})));
  const countries=entries(d.countries),all=entries(d.campaigns),dac=entries(d.dac_campaigns);
  const total={...p,key:'overall',name:'平台整体'};
  const selected=choose(s,[total,...countries]);
  const count=sumVals(dac.map(r=>r.dac)),dacSpend=sumVals(dac.map(r=>r.spend));
  const isDac=s.mode==='dac',rows=(isDac?dac:all).filter(r=>selected===total||r.country===selected.key);
  const focus=rows.find(r=>r.key===s.focus)||rows[0];
  const key=isDac?'rebate-dac':'rebate-campaign';
  currentPanel().innerHTML=head+metricBar([
    ['返点后总支出',fmtUsd(p.spend),'平台整体'],['24H GMV',fmtUsd(p.gmv),'客户后端'],['返点后 ROI',fmtRoi(p.roi),'总 GMV / 返点后支出'],
    ['Campaign 数',fmtCount(all.length),'有数据的 Campaign'],['专项 DAC 数',fmtCount(count),'DAC Campaign'],['专项 DAC 成本',fmtDacCost(count>0?dacSpend/count:null),'返点后支出 / DAC 数']
  ])+
    `<div class="split">${mount('rebate-list','<h3>返点后表现</h3>'+find('rebate-list','搜索国家')+download('rebate-list'))}
      ${plot('rebatePlatformChart',selected.name+' · 返点后趋势',legend('支出 USD','24H ROI'))}</div>`+
    row(selected.name+' · Campaign',`${rows.length} 条`,tools(seg('mode',{roi:'全部 Campaign',dac:'DAC Campaign'},s.mode),find(key,'搜索国家、名称或 ID'),download(key)))+
    mount(key)+(focus?`<div style="margin-top:16px">${plot('rebateCampaignChart',focus.name,legend('返点后支出',isDac?'DAC 成本':'24H ROI'),true)}</div>`:'');
  grid('rebate-list',[total,...countries],[['name','国家',headline],['spend','返后支出',fmtUsd],['gmv','GMV',fmtUsd],['roi','ROI',fmtRoi]],
    r=>{s.key=r.key;s.focus=null;renderActive()},selected.key);
  grid(key,rows,[['name','Campaign',headline],['country','国家',textVal,'text'],['spend','返后支出',fmtUsd],
    ['gmv','24H GMV',fmtUsd],['roi','返后 ROI',fmtRoi],...(isDac?[['dac','DAC 数',fmtNumber],['dac_cost','返后 DAC 成本',fmtDacCost]]:[])],
    r=>{s.focus=r.key;renderActive()},focus?.key);
  draw('rebatePlatformChart',d,combo(selected.spend_series,selected.roi_series,'返点后支出'));
  if(focus)draw('rebateCampaignChart',d,combo(focus.spend_series,isDac?focus.dac_cost_series:focus.roi_series,'返后支出',isDac?'DAC 成本':'24H ROI',isDac?'cost':'roi'));
}


// The forecast is an independently generated document with its own date filters.
function setupForecast(){
  const frame=byId('forecast-frame'),doc=frame.contentDocument;
  if(!doc?.body||!doc.querySelector('.page')||doc.body.dataset.ready)return;
  doc.body.dataset.ready='true';
  byId('forecast-date').textContent='客户实绩至 '+dsToInput(ALL_DATES.at(-1))+' · 预测至 '+doc.getElementById('endDate').max;
  const resize=()=>{
    const height=doc.querySelector('.page').getBoundingClientRect().height;
    if(height>0)frame.style.height=Math.ceil(height+2)+'px';
  };
  const observer=new ResizeObserver(resize);
  observer.observe(doc.querySelector('.page'));
  for(const key of ['country','campaign','dac']){
    const table=doc.getElementById(key+'Table');
    if(!table)continue;
    const wrap=table.closest('.table-panel'),count=doc.getElementById(key+'Count');
    const input=doc.createElement('input');
    input.type='search';
    input.placeholder=key==='country'?'搜索国家':'搜索国家、名称或 ID';
    input.setAttribute('aria-label',input.placeholder);
    const save=doc.createElement('button');
    save.className='download';
    save.title='下载当前明细 CSV';
    save.setAttribute('aria-label',save.title);
    wrap.querySelector('.table-head').append(input,save);
    const filter=()=>{
      const q=input.value.trim().toLowerCase();
      const rows=[...table.querySelectorAll('tbody tr')].filter(r=>r.cells.length>1);
      let shown=0;
      for(const tr of rows){
        tr.hidden=!!q&&![...tr.cells].slice(1,key==='country'?2:4).some(td=>td.textContent.toLowerCase().includes(q));
        if(!tr.hidden)shown++;
      }
      count.textContent=shown+' / '+rows.length+' 行';
      let empty=wrap.querySelector('.no-matches');
      if(!empty){
        empty=doc.createElement('div');empty.className='no-matches';empty.textContent='没有匹配结果';wrap.append(empty);
      }
      empty.hidden=shown>0||!rows.length;
      save.disabled=!shown;
    };
    save.onclick=()=>csvFile('AliExpress_'+key+'_'+doc.getElementById(key+'Date').value,
      [...table.rows].filter(tr=>!tr.hidden).map(tr=>[...tr.cells].map(td=>td.textContent)));
    input.oninput=filter;
    new MutationObserver(filter).observe(table,{childList:true});
    filter();
  }
  resize();
}

const panels=['home','market','project','country','dau','dac','rebate','forecast'];
function renderActive(){
  const positions=new Map([...currentPanel().querySelectorAll('.scroll')].map(el=>[el.id,[el.scrollLeft,el.scrollTop]]));
  chartRefs.forEach(chart=>chart.destroy());
  chartRefs.clear();
  tables.clear();
  const render={home:renderHome,market:()=>marketView.render(),project:renderGroup,country:renderGroup,
    dau:renderCost,dac:renderCost,rebate:renderRebate,forecast:setupForecast};
  render[activeTab]();
  for(const [id,pos] of positions)byId(id)?.scrollTo(...pos);
}
function switchTab(name){
  if(!panels.includes(name))name='home';
  activeTab=name;
  if(period==='all')setFullRange();
  else if(period!=='custom')setRangeToLast(+period);
  setDateInputs();
  updatePeriodButtons();
  document.querySelectorAll('.topbar .tab').forEach((t,i)=>{
    t.classList.toggle('active',panels[i]===name);
    t.setAttribute('aria-pressed',panels[i]===name);
  });
  document.querySelectorAll('.panel').forEach(p=>p.classList.toggle('active',p.id==='panel-'+name));
  document.querySelector('.period-bar').style.display=name==='forecast'?'none':'flex';
  history.replaceState(null,'',location.pathname+location.search+'#'+name);
  renderActive();
  window.scrollTo(0,0);
}
document.addEventListener('input',e=>{
  const id=e.target.dataset.search;
  if(!id)return;
  stateOf(id).search=e.target.value;
  if(id.endsWith('-daily')){
    const caret=e.target.selectionStart;
    view[activeTab].focus=null;
    renderActive();
    const input=document.querySelector('[data-search="'+id+'"]');
    input?.focus({preventScroll:true});
    input?.setSelectionRange(caret,caret);
  }else tables.get(id)?.paint();
  byId(id).scrollTo(0,0);
});
document.addEventListener('click',e=>{
  const btn=e.target.closest('[data-option],[data-download]');
  if(!btn||!btn.closest('main.panel'))return;
  if(btn.dataset.download)return tables.get(btn.dataset.download)?.save();
  const s=view[activeTab],key=btn.closest('[data-control]').dataset.control;
  const val=btn.dataset.option;
  if(key==='scope'){
    if(val==='single')return;
    s.focus=null;
  }
  s[key]=val;
  renderActive();
});
byId('forecast-frame').addEventListener('load',setupForecast);
window.addEventListener('hashchange',()=>switchTab(location.hash.slice(1)));
switchTab(location.hash.slice(1));
