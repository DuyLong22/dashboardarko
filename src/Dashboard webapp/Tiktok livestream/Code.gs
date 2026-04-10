// ============================================================
// LIVEPULSE — TikTok Livestream Dashboard Backend v2.0
// ============================================================

const LIVE_SS_ID = "1idMxznJRzqSyXWinkCcgvTuwkCfhiWHWGWt8zBxAVQg";
const LIVE_SHEET = "Live type-Livestream lv (Room ID + Day)";
const LS_CACHE   = "livepulse_v5";
const LS_TTL     = 300;

function doGet(e) {
  return HtmlService.createTemplateFromFile("Index").evaluate()
    .setTitle("Arkopharma - TikTok Livestream")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}
function include(f) { return HtmlService.createHtmlOutputFromFile(f).getContent(); }

function pDate_(v) {
  if (!v) return null;
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  const d = new Date(v); if (isNaN(d.getTime())) return null;
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}
function fDate_(d) {
  if (!d) return null;
  return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');
}
function pNum_(v) {
  if (v===null||v===undefined||v==='') return 0;
  if (typeof v==='number') return isNaN(v)?0:v;
  const n=parseFloat(String(v).replace(/[^0-9.\-]/g,'')); return isNaN(n)?0:n;
}
function parseDurMin_(s) {
  if (!s) return 0; s=String(s).trim();
  let h=0,m=0;
  const hm=s.match(/(\d+)\s*h/); if(hm) h=parseInt(hm[1]);
  const mm=s.match(/(\d+)\s*m/); if(mm) m=parseInt(mm[1]);
  return h*60+m;
}

function getRaw_(force) {
  const cache=CacheService.getScriptCache();
  if (!force) {
    try {
      const meta=cache.get(LS_CACHE+'_meta');
      if (meta) {
        const {n}=JSON.parse(meta);
        const keys=Array.from({length:n},(_,i)=>LS_CACHE+'_'+i);
        const all=cache.getAll(keys);
        if (Object.keys(all).length===n) return JSON.parse(keys.map(k=>all[k]).join(''));
      }
    } catch(e){}
  }
  const ss=SpreadsheetApp.openById(LIVE_SS_ID);
  const sh=ss.getSheetByName(LIVE_SHEET);
  if (!sh) throw new Error('Sheet not found: '+LIVE_SHEET);
  const vals=sh.getDataRange().getValues();
  const headers=vals[0].map(h=>String(h).trim().replace(/\n/g,''));
  const rows=[];
  for (let i=1;i<vals.length;i++){const r={};headers.forEach((h,j)=>{r[h]=vals[i][j];});rows.push(r);}
  try {
    const json=JSON.stringify(rows),CHUNK=80000;
    const chunks=Math.ceil(json.length/CHUNK),parts={};
    for(let i=0;i<chunks;i++) parts[LS_CACHE+'_'+i]=json.substring(i*CHUNK,(i+1)*CHUNK);
    cache.putAll(parts,LS_TTL);
    cache.put(LS_CACHE+'_meta',JSON.stringify({n:chunks}),LS_TTL);
  } catch(e){}
  return rows;
}

function getLivestreamDashboard(params) {
  try {
    params=params||{};

    // ── Datetime helpers ──────────────────────────────────────
    function getLaunchDate_(v) {
      if (!v) return null;
      if (v instanceof Date) return v;
      const d = new Date(v); return isNaN(d.getTime()) ? null : d;
    }
    function getLaunchHour_(v) {
      const d = getLaunchDate_(v); return d ? d.getHours() : null;
    }
    function fmtLaunchDateTime_(v) {
      const d = getLaunchDate_(v);
      if (!d) return String(v||'').substring(0,19);
      const p = n => String(n).padStart(2,'0');
      return d.getFullYear()+'-'+p(d.getMonth()+1)+'-'+p(d.getDate())
        +'T'+p(d.getHours())+':'+p(d.getMinutes())+':'+p(d.getSeconds());
    }

    let rows=getRaw_(params.forceRefresh||false);

    // ── Pre-filter: loại bỏ các dòng "phantom" ───────────────
    rows = rows.filter(r => {
      const cost = pNum_(r['cost']);
      if (cost !== 0) return true;
      const statDay  = pDate_(r['Stat Time Day']);
      const launched = pDate_(r['live_launched_time']);
      if (!statDay || !launched) return false;
      return statDay.getTime() === launched.getTime();
    });

    let sd=params.startDate?pDate_(params.startDate):null;
    let ed=params.endDate?pDate_(params.endDate):null;
    if (ed) ed.setHours(23,59,59,999);
    let filtered=rows.filter(r=>{
      const d=pDate_(r['Stat Time Day']); if(!d) return false;
      if(sd&&d<sd) return false; if(ed&&d>ed) return false; return true;
    });
    if (params.liveNames&&params.liveNames.length>0) {
      const s=new Set(params.liveNames); filtered=filtered.filter(r=>s.has(r['live_name']));
    }

    const allNames=[...new Set(rows.map(r=>r['live_name']).filter(Boolean))].sort();
    const allDates=rows.map(r=>pDate_(r['live_launched_time'])).filter(Boolean);
    const minDate=allDates.length?fDate_(new Date(Math.min(...allDates.map(d=>d.getTime())))):null;
    const maxDate=allDates.length?fDate_(new Date(Math.max(...allDates.map(d=>d.getTime())))):null;

    // ── Chi phí thuê host theo phiên (Room Id) ────────────────
    // Tính 1 lần duy nhất mỗi phiên, không nhân theo số stat day
    const hostCostByRoom = {};
{
  const seenHC = new Set();
  filtered.forEach(r => {
    const rid = String(r['Room Id']||'');
    if (!rid || seenHC.has(rid)) return;
    seenHC.add(rid);
    const rate = pNum_(r['Chi phí thuê host (giờ)']);
    if (!rate) { hostCostByRoom[rid] = 0; return; }
    // ✅ Dùng effMin (thời lượng trong khoảng filter) thay vì live_duration gốc
    const effMin = getEffectiveDurMin_(r['live_launched_time'], parseDurMin_(r['live_duration']));
    hostCostByRoom[rid] = rate * (effMin / 60);
  });
}
    const totHostCost = Object.values(hostCostByRoom).reduce((s,v)=>s+v, 0);

    // ── KPIs ─────────────────────────────────────────────────
    // totAdsCost = tổng chi phí ads (từ cột cost)
    // totCost    = totAdsCost + totHostCost (TỔNG CHI PHÍ THỰC TẾ)
    let totRev=0,totOrders=0,totViews=0,totViews10s=0,totFollows=0,totAdsCost=0,totNetCost=0;
    filtered.forEach(r=>{
      totRev      +=pNum_(r['gross_revenue']); totOrders+=pNum_(r['orders']);
      totViews    +=pNum_(r['live_views']);     totViews10s+=pNum_(r['10_second_live_views']);
      totFollows  +=pNum_(r['live_follows']);   totAdsCost+=pNum_(r['cost']); totNetCost+=pNum_(r['net_cost']);
    });
    const totCost = totAdsCost + totHostCost;   // TỔNG CHI PHÍ = ads + host

    const avgROI=totCost>0?totRev/totCost:0;

    const sessionLaunchSet=new Set();
    filtered.forEach(r=>{ if(r['Room Id']) sessionLaunchSet.add(String(r['Room Id'])); });
    const totSessions = sessionLaunchSet.size;

    // ── Helper: tính thời lượng hiệu quả trong khoảng filter ─
    function getEffectiveDurMin_(launchRaw, totalMin) {
      if (!launchRaw || !totalMin) return totalMin || 0;
      const launchDt = (launchRaw instanceof Date) ? launchRaw : new Date(launchRaw);
      if (isNaN(launchDt.getTime())) return totalMin;
      const sessionEndMs = launchDt.getTime() + totalMin * 60000;
      const windowStart = sd ? sd.getTime() : -Infinity;
      const windowEnd   = ed ? ed.getTime() + 1 : Infinity;
      const effStart = Math.max(launchDt.getTime(), windowStart);
      const effEnd   = Math.min(sessionEndMs,       windowEnd);
      if (effEnd <= effStart) return 0;
      return Math.round((effEnd - effStart) / 60000);
    }

    const seenDur=new Set();
    let totDurMin=0;
    filtered.forEach(r=>{
      const rid=String(r['Room Id']||''); if(!rid||seenDur.has(rid)) return;
      seenDur.add(rid);
      totDurMin += getEffectiveDurMin_(r['live_launched_time'], parseDurMin_(r['live_duration']));
    });

    const totDiscount=totAdsCost-totNetCost; // discount chỉ tính trên ads
    const avgCVR=totViews>0?totOrders/totViews*100:0;
    const avgRetention=totViews>0?totViews10s/totViews*100:0;
    const avgFollowRate=totViews>0?totFollows/totViews*100:0;
    const avgRevPerView=totViews>0?totRev/totViews:0;
    const avgCPO=totOrders>0?totCost/totOrders:0;
    const avgCostPerView    = totViews>0    ? totCost/totViews    : 0;
    const avgCostPer10sView = totViews10s>0 ? totCost/totViews10s : 0;
    const totProfit=totRev-totCost;
    const profitMargin=totRev>0?totProfit/totRev*100:0;
    const avgCPF=totFollows>0?totCost/totFollows:0;
    const avgROIAds=totAdsCost>0?totRev/totAdsCost:0;

    // ── Previous period KPIs ──────────────────────────────────
    let prevKpis = null;
    if (sd || ed) {
      const curStart = sd ? sd.getTime() : (ed ? ed.getTime() : null);
      const curEnd   = ed ? ed.getTime() : (sd ? sd.getTime()+86399999 : null);
      if (curStart !== null && curEnd !== null) {
        const spanMs   = curEnd - curStart + 1;
        const prevEnd  = new Date(curStart - 1);
        const prevStart= new Date(curStart - spanMs);
        prevEnd.setHours(23,59,59,999);

        let prevRev=0,prevOrders=0,prevViews=0,prevViews10s=0,prevFollows=0,prevAdsCost=0,prevNetCost=0;
        const prevSessionSet=new Set();
        const prevHostCostByRoom = {};
        const seenHCPrev = new Set();

        rows.forEach(r=>{
          const d=pDate_(r['Stat Time Day']); if(!d) return;
          const dm=d.getTime();
          if(dm<prevStart.getTime()||dm>prevEnd.getTime()) return;
          if(params.liveNames&&params.liveNames.length>0){
            if(!params.liveNames.includes(r['live_name'])) return;
          }
          prevRev    +=pNum_(r['gross_revenue']); prevOrders+=pNum_(r['orders']);
          prevViews  +=pNum_(r['live_views']);     prevViews10s+=pNum_(r['10_second_live_views']);
          prevFollows+=pNum_(r['live_follows']);   prevAdsCost+=pNum_(r['cost']); prevNetCost+=pNum_(r['net_cost']);
          if(r['Room Id']) prevSessionSet.add(String(r['Room Id']));

          // Tính host cost cho prev period
          const rid = String(r['Room Id']||'');
          if (rid && !seenHCPrev.has(rid)) {
            seenHCPrev.add(rid);
            const rate = pNum_(r['Chi phí thuê host (giờ)']);
            if (rate) {
              // Clip duration vào đúng cửa sổ prev period
              const launchDt = r['live_launched_time'] instanceof Date
                ? r['live_launched_time'] : new Date(r['live_launched_time']);
              const totalMin = parseDurMin_(r['live_duration']);
              const sessionEndMs = launchDt.getTime() + totalMin * 60000;
              const effStart = Math.max(launchDt.getTime(), prevStart.getTime());
              const effEnd   = Math.min(sessionEndMs, prevEnd.getTime() + 1);
              const effMin   = effEnd > effStart ? Math.round((effEnd - effStart) / 60000) : 0;
              prevHostCostByRoom[rid] = rate * (effMin / 60);
            }
          }
        });

        const prevHostCost = Object.values(prevHostCostByRoom).reduce((s,v)=>s+v, 0);
        const prevCost     = prevAdsCost + prevHostCost; // tổng chi phí kỳ trước

        const prevAOV      = prevOrders>0 ? prevRev/prevOrders    : 0;
        const prevROI      = prevCost>0   ? prevRev/prevCost       : 0;
        const prevROIAds   = prevAdsCost>0? prevRev/prevAdsCost    : 0;
        const prevCPO      = prevOrders>0 ? prevCost/prevOrders    : 0;
        const prevCPV      = prevViews>0  ? prevCost/prevViews     : 0;
        const prevProfit   = prevRev - prevCost;
        const prevDiscount = prevAdsCost - prevNetCost;
        const prevSessions = prevSessionSet.size;
        prevKpis = {
          rev:prevRev, orders:prevOrders, views:prevViews, follows:prevFollows,
          cost:prevCost, adsCost:prevAdsCost, hostCost:prevHostCost,
          roi:prevROI, roiAds:prevROIAds, aov:prevAOV, cpo:prevCPO, cpv:prevCPV,
          profit:prevProfit, discount:prevDiscount, sessions:prevSessions,
          startDate: fDate_(prevStart), endDate: fDate_(prevEnd)
        };
      }
    }

    // ── Daily trend ───────────────────────────────────────────
    const dayMap={};
    filtered.forEach(r=>{
      const d=pDate_(r['Stat Time Day']); if(!d) return;
      const k=fDate_(d);
      if(!dayMap[k]) dayMap[k]={date:k,rev:0,orders:0,views:0,views10s:0,adsCost:0,cost:0,netCost:0,follows:0};
      dayMap[k].rev     +=pNum_(r['gross_revenue']); dayMap[k].orders+=pNum_(r['orders']);
      dayMap[k].views   +=pNum_(r['live_views']);    dayMap[k].views10s+=pNum_(r['10_second_live_views']);
      dayMap[k].adsCost +=pNum_(r['cost']);          dayMap[k].netCost+=pNum_(r['net_cost']);
      dayMap[k].follows +=pNum_(r['live_follows']);
    });
    // Gán host cost vào ngày đầu tiên của phiên trong khoảng filter
    {
      const earliestDayByRoom = {};
      filtered.forEach(r => {
        const rid = String(r['Room Id']||''); if(!rid) return;
        const d = pDate_(r['Stat Time Day']); if(!d) return;
        const dk = fDate_(d);
        if (!earliestDayByRoom[rid] || dk < earliestDayByRoom[rid]) earliestDayByRoom[rid] = dk;
      });
      Object.entries(hostCostByRoom).forEach(([rid, hc]) => {
        const dk = earliestDayByRoom[rid];
        if (dk && dayMap[dk]) dayMap[dk].cost += hc;
      });
    }
    // cost = adsCost + hostCost (đã được cộng dồn ở trên)
    Object.values(dayMap).forEach(d => { d.cost += d.adsCost; });

    const dailyTrend=Object.values(dayMap).map(d=>({
      ...d,
      roi:d.cost>0?d.rev/d.cost:0,
      cpo:d.orders>0?d.cost/d.orders:0,
      cvr:d.views>0?d.orders/d.views*100:0,
      retention:d.views>0?d.views10s/d.views*100:0,
      followRate:d.views>0?d.follows/d.views*100:0,
      profit:d.rev-d.cost,
      profitMargin:d.rev>0?(d.rev-d.cost)/d.rev*100:0
    })).sort((a,b)=>a.date.localeCompare(b.date));

    // ── Khung giờ ─────────────────────────────────────────────
    const KG_ORDER=['Buổi sáng (9h-12h)','Buổi trưa (12h-14h)','Buổi chiều (14h-18h)','Buổi tối (18h-22h)','Khuya (22h-5h)'];
    const kgMap={};
    const kgHostSeen = new Set();
    filtered.forEach(r=>{
      const k=r['Khung giờ']||'Khác';
      if(!kgMap[k]) kgMap[k]={name:k,rev:0,orders:0,views:0,views10s:0,cost:0,follows:0,sessions:0};
      kgMap[k].rev+=pNum_(r['gross_revenue']); kgMap[k].orders+=pNum_(r['orders']);
      kgMap[k].views+=pNum_(r['live_views']);  kgMap[k].views10s+=pNum_(r['10_second_live_views']);
      kgMap[k].cost+=pNum_(r['cost']);         kgMap[k].follows+=pNum_(r['live_follows']);
      kgMap[k].sessions++;
      // Cộng host cost 1 lần mỗi phiên
      const rid = String(r['Room Id']||'');
      if (rid && !kgHostSeen.has(rid) && hostCostByRoom[rid]) {
        kgMap[k].cost += hostCostByRoom[rid];
        kgHostSeen.add(rid);
      }
    });
    const khungGio=KG_ORDER.filter(k=>kgMap[k]).map(k=>({
      ...kgMap[k],
      roi:       kgMap[k].cost>0?kgMap[k].rev/kgMap[k].cost:0,
      cvr:       kgMap[k].views>0?kgMap[k].orders/kgMap[k].views*100:0,
      retention: kgMap[k].views>0?kgMap[k].views10s/kgMap[k].views*100:0,
      followRate:kgMap[k].views>0?kgMap[k].follows/kgMap[k].views*100:0,
      revPerView:kgMap[k].views>0?kgMap[k].rev/kgMap[k].views:0,
      cpo:       kgMap[k].orders>0?kgMap[k].cost/kgMap[k].orders:0
    }));

    // ── DOW ───────────────────────────────────────────────────
    const DOW_EN=['Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday'];
    const DOW_VN=['Thứ 2','Thứ 3','Thứ 4','Thứ 5','Thứ 6','Thứ 7','CN'];
    const dowMap={};
    const dowHostSeen = new Set();
    filtered.forEach(r=>{
      const k=r['Thứ trong tuần']||''; if(!k) return;
      if(!dowMap[k]) dowMap[k]={name:k,rev:0,orders:0,views:0,views10s:0,cost:0,sessions:0};
      dowMap[k].rev+=pNum_(r['gross_revenue']); dowMap[k].orders+=pNum_(r['orders']);
      dowMap[k].views+=pNum_(r['live_views']);  dowMap[k].views10s+=pNum_(r['10_second_live_views']);
      dowMap[k].cost+=pNum_(r['cost']);         dowMap[k].sessions++;
      const rid = String(r['Room Id']||'');
      if (rid && !dowHostSeen.has(rid) && hostCostByRoom[rid]) {
        dowMap[k].cost += hostCostByRoom[rid];
        dowHostSeen.add(rid);
      }
    });
    const dowStats=DOW_EN.filter(d=>dowMap[d]).map(d=>({
      ...dowMap[d], label:DOW_VN[DOW_EN.indexOf(d)],
      roi:      dowMap[d].cost>0?dowMap[d].rev/dowMap[d].cost:0,
      cvr:      dowMap[d].views>0?dowMap[d].orders/dowMap[d].views*100:0,
      retention:dowMap[d].views>0?dowMap[d].views10s/dowMap[d].views*100:0,
      cpo:      dowMap[d].orders>0?dowMap[d].cost/dowMap[d].orders:0
    }));

    // ── Monthly ───────────────────────────────────────────────
    const mMap={};
    filtered.forEach(r=>{
      const d=pDate_(r['Stat Time Day']); if(!d) return;
      const mk=d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0');
      if(!mMap[mk]) mMap[mk]={month:mk,rev:0,orders:0,views:0,views10s:0,adsCost:0,cost:0,netCost:0,follows:0,sessions:new Set()};
      mMap[mk].rev+=pNum_(r['gross_revenue']); mMap[mk].orders+=pNum_(r['orders']);
      mMap[mk].views+=pNum_(r['live_views']);  mMap[mk].views10s+=pNum_(r['10_second_live_views']);
      mMap[mk].adsCost+=pNum_(r['cost']);      mMap[mk].netCost+=pNum_(r['net_cost']);
      mMap[mk].follows+=pNum_(r['live_follows']);
      if(r['Room Id']) mMap[mk].sessions.add(String(r['Room Id']));
    });
    // Gán host cost vào tháng đầu tiên của phiên trong khoảng filter
    {
      const earliestMonthByRoom = {};
      filtered.forEach(r => {
        const rid = String(r['Room Id']||''); if(!rid) return;
        const d = pDate_(r['Stat Time Day']); if(!d) return;
        const mk = d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0');
        if (!earliestMonthByRoom[rid] || mk < earliestMonthByRoom[rid]) earliestMonthByRoom[rid] = mk;
      });
      Object.entries(hostCostByRoom).forEach(([rid, hc]) => {
        const mk = earliestMonthByRoom[rid];
        if (mk && mMap[mk]) mMap[mk].cost += hc;
      });
    }
    Object.values(mMap).forEach(m => { m.cost += m.adsCost; });

    const monthly=Object.values(mMap).map(m=>({
      ...m, sessions:m.sessions.size,
      roi:       m.cost>0?m.rev/m.cost:0,
      cpo:       m.orders>0?m.cost/m.orders:0,
      discount:  m.adsCost-m.netCost,
      retention: m.views>0?m.views10s/m.views*100:0,
      cvr:       m.views>0?m.orders/m.views*100:0,
      revPerSess:m.sessions.size>0?m.rev/m.sessions.size:0,
      profit:    m.rev-m.cost,
      profitMargin: m.rev>0?(m.rev-m.cost)/m.rev*100:0
    })).sort((a,b)=>a.month.localeCompare(b.month));

    const sortedM=[...monthly].sort((a,b)=>b.month.localeCompare(a.month));
    const cur=sortedM[0]||null, prev=sortedM[1]||null, mom={};
    if(cur&&prev) ['rev','orders','views','follows','sessions','cost'].forEach(k=>{
      const c=cur[k]||0,p=prev[k]||0;
      mom[k]=p>0?+((c-p)/p*100).toFixed(1):(c>0?100:0);
    });

    // ── Duration analysis ─────────────────────────────────────
    const DUR_BINS=[
      {label:'< 1h',min:0,max:60},{label:'1–2h',min:60,max:120},
      {label:'2–3h',min:120,max:180},{label:'3–4h',min:180,max:240},
      {label:'4–5h',min:240,max:300},{label:'> 5h',min:300,max:9999}
    ];
    const durMap={};
    DUR_BINS.forEach(b=>{durMap[b.label]={label:b.label,sessions:0,rev:0,orders:0,views:0,cost:0};});
    const seenRooms={};
    filtered.forEach(r=>{
      const rid=String(r['Room Id']||''); if(!rid||seenRooms[rid]) return;
      seenRooms[rid]=true;
      const totalMin=parseDurMin_(r['live_duration']);
      const dur=getEffectiveDurMin_(r['live_launched_time'], totalMin);
      const bin=DUR_BINS.find(b=>dur>b.min&&dur<=b.max); if(!bin) return;
      const b=durMap[bin.label];
      b.sessions++; b.rev+=pNum_(r['gross_revenue']); b.orders+=pNum_(r['orders']);
      b.views+=pNum_(r['live_views']);
      // Chi phí = ads (từ dòng đầu tiên của phiên này) + host cost
      b.cost+=pNum_(r['cost']) + (hostCostByRoom[rid]||0);
    });
    const durAnalysis=DUR_BINS.map(b=>({
      ...durMap[b.label],
      roi:       durMap[b.label].cost>0?durMap[b.label].rev/durMap[b.label].cost:0,
      cvr:       durMap[b.label].views>0?durMap[b.label].orders/durMap[b.label].views*100:0,
      cpo:       durMap[b.label].orders>0?durMap[b.label].cost/durMap[b.label].orders:0,
      revPerSess:durMap[b.label].sessions>0?durMap[b.label].rev/durMap[b.label].sessions:0
    })).filter(b=>b.sessions>0);

    // ── Heatmap Khung × DOW ───────────────────────────────────
    const hmMap={};
    filtered.forEach(r=>{
      const kg=r['Khung giờ']||'', dow=r['Thứ trong tuần']||''; if(!kg||!dow) return;
      const k=kg+'|||'+dow;
      if(!hmMap[k]) hmMap[k]={khung:kg,dow,rev:0,orders:0,sessions:0};
      hmMap[k].rev+=pNum_(r['gross_revenue']); hmMap[k].orders+=pNum_(r['orders']); hmMap[k].sessions++;
    });
    const heatmap=Object.values(hmMap);

    // ── Live Name comparison ──────────────────────────────────
    const lnMap={};
    const lnHostSeen = new Set();
    filtered.forEach(r=>{
      const n=r['live_name']||'Unknown';
      if(!lnMap[n]) lnMap[n]={name:n,sessions:new Set(),rev:0,orders:0,views:0,views10s:0,cost:0,follows:0};
      lnMap[n].rev+=pNum_(r['gross_revenue']); lnMap[n].orders+=pNum_(r['orders']);
      lnMap[n].views+=pNum_(r['live_views']);  lnMap[n].views10s+=pNum_(r['10_second_live_views']);
      lnMap[n].cost+=pNum_(r['cost']);         lnMap[n].follows+=pNum_(r['live_follows']);
      if(r['Room Id']) lnMap[n].sessions.add(String(r['Room Id']));
      // Host cost 1 lần mỗi phiên
      const rid = String(r['Room Id']||'');
      if (rid && !lnHostSeen.has(rid) && hostCostByRoom[rid]) {
        lnMap[n].cost += hostCostByRoom[rid];
        lnHostSeen.add(rid);
      }
    });
    const liveNameStats=Object.values(lnMap).map(ln=>({
      name:ln.name, sessions:ln.sessions.size, rev:ln.rev, orders:ln.orders,
      views:ln.views, cost:ln.cost, follows:ln.follows,
      roi:       ln.cost>0?ln.rev/ln.cost:0,
      cvr:       ln.views>0?ln.orders/ln.views*100:0,
      retention: ln.views>0?ln.views10s/ln.views*100:0,
      revPerSess:ln.sessions.size>0?ln.rev/ln.sessions.size:0,
      avgViews:  ln.sessions.size>0?ln.views/ln.sessions.size:0,
      cpo:       ln.orders>0?ln.cost/ln.orders:0
    })).sort((a,b)=>b.rev-a.rev);

    // ── Top Lives (per session) ───────────────────────────────
    const rmMap={};
    filtered.forEach(r=>{
      const rid=r['Room Id']; if(!rid) return;
      const k=String(rid);
      if(!rmMap[k]) rmMap[k]={
        roomId:k, liveName:r['live_name']||'',
        launchTime: fmtLaunchDateTime_(r['live_launched_time']),
        duration:r['live_duration']||'',
        durMin:parseDurMin_(r['live_duration']),
        durMinEff:getEffectiveDurMin_(r['live_launched_time'], parseDurMin_(r['live_duration'])),
        thu:r['Thứ trong tuần']||'', khung:r['Khung giờ']||'',
        rev:0,orders:0,views:0,views10s:0,follows:0,adsCost:0,cost:0,netCost:0
      };
      rmMap[k].rev+=pNum_(r['gross_revenue']);    rmMap[k].orders+=pNum_(r['orders']);
      rmMap[k].views+=pNum_(r['live_views']);      rmMap[k].views10s+=pNum_(r['10_second_live_views']);
      rmMap[k].follows+=pNum_(r['live_follows']); rmMap[k].adsCost+=pNum_(r['cost']); rmMap[k].netCost+=pNum_(r['net_cost']);
    });
    const topLives=Object.values(rmMap).map(r=>{
      const hc = hostCostByRoom[r.roomId] || 0;
      const totalCost = r.adsCost + hc;
      return {
        ...r,
        hostCost:  hc,
        cost:      totalCost,     // cost trong topLives = TỔNG (ads + host)
        adsCost:   r.adsCost,
        roi:       totalCost>0?r.rev/totalCost:0,
        roiAds:    r.adsCost>0?r.rev/r.adsCost:0,
        cvr:       r.views>0?r.orders/r.views*100:0,
        retention: r.views>0?r.views10s/r.views*100:0,
        cpo:       r.orders>0?totalCost/r.orders:0,
        revPerMin: r.durMinEff>0?r.rev/r.durMinEff:0
      };
    }).sort((a,b)=>b.rev-a.rev).slice(0,50);

    // ── Hour breakdown (launch hour 0-23) ─────────────────────
    const hourMap={};
    const hourHostSeen = new Set();
    filtered.forEach(r=>{
      const h=getLaunchHour_(r['live_launched_time']); if(h===null) return;
      if(!hourMap[h]) hourMap[h]={hour:h,rev:0,orders:0,sessions:0,views:0,cost:0};
      hourMap[h].rev+=pNum_(r['gross_revenue']); hourMap[h].orders+=pNum_(r['orders']);
      hourMap[h].views+=pNum_(r['live_views']);   hourMap[h].cost+=pNum_(r['cost']);
      const rid = String(r['Room Id']||'');
      if (rid && !hourHostSeen.has(rid) && hostCostByRoom[rid]) {
        hourMap[h].cost += hostCostByRoom[rid];
        hourHostSeen.add(rid);
      }
    });
    const seenHour={};
    filtered.forEach(r=>{
      const h=getLaunchHour_(r['live_launched_time']); if(h===null) return;
      const rid=String(r['Room Id']||''); if(!rid) return;
      const hk=h+'_'+rid;
      if(seenHour[hk]) return; seenHour[hk]=true;
      if(hourMap[h]) hourMap[h].sessions++;
    });
    const hourStats=Array.from({length:24},(_,h)=>hourMap[h]?{
      ...hourMap[h],
      roi:hourMap[h].cost>0?hourMap[h].rev/hourMap[h].cost:0,
      cvr:hourMap[h].views>0?hourMap[h].orders/hourMap[h].views*100:0,
      revPerSess:hourMap[h].sessions>0?hourMap[h].rev/hourMap[h].sessions:0
    }:{hour:h,rev:0,orders:0,sessions:0,views:0,cost:0,roi:0,cvr:0,revPerSess:0});

    // ── Weekly cadence (ISO week) ─────────────────────────────
    const wkMap={};
    filtered.forEach(r=>{
      const lt=getLaunchDate_(r['live_launched_time']); if(!lt) return;
      const rid=String(r['Room Id']||''); if(!rid) return;
      const d=new Date(lt); d.setHours(0,0,0,0);
      const jan4=new Date(d.getFullYear(),0,4);
      const w=Math.ceil(((d-jan4)/86400000+jan4.getDay()+1)/7);
      const wk=d.getFullYear()+'-W'+String(w).padStart(2,'0');
      if(!wkMap[wk]) wkMap[wk]={week:wk,sessions:new Set(),rev:0,orders:0,views:0};
      wkMap[wk].sessions.add(rid);
      wkMap[wk].rev+=pNum_(r['gross_revenue']); wkMap[wk].orders+=pNum_(r['orders']);
      wkMap[wk].views+=pNum_(r['live_views']);
    });
    const weeklyTrend=Object.values(wkMap).map(w=>({
      week:w.week, sessions:w.sessions.size, rev:w.rev, orders:w.orders, views:w.views,
      revPerSess:w.sessions.size>0?w.rev/w.sessions.size:0
    })).sort((a,b)=>a.week.localeCompare(b.week));

    return {
      ok:true,
      meta:{minDate,maxDate,liveNames:allNames},
      kpis:{totRev,totOrders,avgROI,avgROIAds,totViews,totSessions,totFollows,
            totCost,totAdsCost,totHostCost,totNetCost,
            totDiscount,avgCPO,avgCVR,avgRetention,avgFollowRate,avgRevPerView,
            totProfit,profitMargin,avgCPF,totViews10s,
            avgCostPerView,avgCostPer10sView,totDurMin},
      prevKpis,
      mom, curMonth:cur?cur.month:null, prevMonth:prev?prev.month:null,
      dailyTrend, khungGio, dowStats, monthly, topLives,
      durAnalysis, heatmap, liveNameStats,
      hourStats, weeklyTrend
    };
  } catch(err) {
    Logger.log('ERROR: '+err.message+'\n'+err.stack);
    return {ok:false,error:err.message};
  }
}
