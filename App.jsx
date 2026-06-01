import { useState, useEffect, useRef } from "react";

// ─── Load SheetJS from CDN when needed ───────────────────────────────────────
async function getXLSX() {
  if (window.XLSX) return window.XLSX;
  return new Promise((res, rej) => {
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    s.onload = () => res(window.XLSX);
    s.onerror = () => rej(new Error("Failed to load Excel library"));
    document.head.appendChild(s);
  });
}

// ═══════════════════════════════════════════════════════════════════════════════
// CONSTANTS
// ═══════════════════════════════════════════════════════════════════════════════
const COURTS = [
  { id: 1, name: "Court 1", shortName: "1", accent: "#f97316" },
  { id: 2, name: "Court 2", shortName: "2", accent: "#06b6d4" },
];
const PRICE_OFF_PEAK = 30000;
const PRICE_PEAK = 65000;
const PRICE_2H = 125000;
const PRICE_1H5 = 100000;
const DUR_1H = 2, DUR_1H5 = 3, DUR_2H = 4;
const ADMIN_PASS = "ace2024";
const SK = "ace_v6";
const CANCEL_HOURS = 2;

// Resolve live prices from settings (falls back to constants if not set)
function getPrices(settings) {
  const p = settings?.prices || {};
  return {
    offPeak:  p.offPeak  || PRICE_OFF_PEAK,
    peak:     p.peak     || PRICE_PEAK,
    twoHour:  p.twoHour  || PRICE_2H,
    special:  p.special  || PRICE_1H5,
  };
}

// ═══════════════════════════════════════════════════════════════════════════════
// HELPERS
// ═══════════════════════════════════════════════════════════════════════════════
const isPeak = t => Number(t.split(":")[0]) >= 16;
const fmt    = n => Number(n).toLocaleString();
const genRef = () => "ACE-" + Math.random().toString(36).slice(2,7).toUpperCase();
const durLabel = d => d===DUR_1H?"1 Hour":d===DUR_1H5?"1.5 Hours (Evening Special)":"2 Hours";

function canCustomerCancel(booking) {
  try {
    const [y,mo,day]=booking.dateKey.split("-").map(Number);
    const [h,m]=booking.startTime.split(":").map(Number);
    return Date.now() < new Date(y,mo-1,day,h,m).getTime() - CANCEL_HOURS*3600000;
  } catch { return false; }
}

function nextFreeSlot(bookings,blockouts,day,dur) {
  const hs=getSlots(day),hrs=getHours(day);
  const starts=dur===DUR_1H5?["20:00"]:hrs;
  for(const t of starts){for(const cv of COURTS){const i=hs.indexOf(t);if(i>-1&&canBook(bookings,blockouts,cv.id,day,i,dur,hs))return{court:cv,time:t};}}
  return null;
}

function addHH(t, n) {
  let [h,m]=t.split(":").map(Number), mins=h*60+m+n*30;
  return `${String(Math.floor(mins/60)%24).padStart(2,"0")}:${String(mins%60).padStart(2,"0")}`;
}

function buildSlots(toMid, late) {
  const s=[];
  for(let h=5;h<24;h++){s.push(`${String(h).padStart(2,"0")}:00`);s.push(`${String(h).padStart(2,"0")}:30`);}
  if(toMid||late) s.push("00:00");
  if(late) s.push("00:30","01:00","01:30");
  return s;
}
const getSlots  = dk => { const d=new Date(dk).getDay(); return buildSlots(d>=1&&d<=4, d===5||d===6); };
const getHours  = dk => getSlots(dk).filter(t=>t.endsWith(":00"));
const isWedThu  = dk => [3,4].includes(new Date(dk).getDay());
const d2key     = n  => { const d=new Date(); d.setDate(d.getDate()+n); return d.toISOString().slice(0,10); };

function dMeta(n) {
  const d=new Date(); d.setDate(d.getDate()+n); const dow=d.getDay();
  return {
    key:d2key(n),
    top:n===0?"Today":n===1?"Tomorrow":d.toLocaleDateString("en-GB",{weekday:"long"}),
    bot:d.toLocaleDateString("en-GB",{day:"numeric",month:"short"}),
    full:d.toLocaleDateString("en-GB",{weekday:"long",day:"numeric",month:"long",year:"numeric"}),
    iso:d.toISOString().slice(0,7),
    isFriSat:dow===5||dow===6,
    isMonThu:dow>=1&&dow<=4,
    isSpecial:dow===3||dow===4,
    dow,
  };
}
const DAYS = Array.from({length:30},(_,i)=>dMeta(i));

function getDurs(dk, specialsEnabled=true) {
  const base=[{label:"1 Hour",v:DUR_1H},{label:"2 Hours",v:DUR_2H}];
  if(specialsEnabled && isWedThu(dk)) return [{label:"1 Hour",v:DUR_1H},{label:"1.5 Hours ✦",v:DUR_1H5,sp:true},{label:"2 Hours",v:DUR_2H}];
  return base;
}

function calcPrice(t, dur, disc=0, fixedDisc=0, prices=null) {
  const P = prices || {offPeak:PRICE_OFF_PEAK,peak:PRICE_PEAK,twoHour:PRICE_2H,special:PRICE_1H5};
  let base;
  if(dur===DUR_1H5) base=P.special;
  else if(dur===DUR_2H) base=P.twoHour;
  else {
    let tot=0,cur=t;
    for(let i=0;i<dur;i++){const[h]=cur.split(":").map(Number);tot+=(h>=16?P.peak:P.offPeak)/2;cur=addHH(cur,1);}
    base=tot;
  }
  let p = disc>0 ? Math.round(base*(1-disc/100)) : base;
  return Math.max(0, p - fixedDisc);
}

function canBook(bookings, blockouts, courtId, dk, si, dur, slots) {
  const sls=Array.from({length:dur},(_,i)=>si+i);
  if(!sls.every(i=>i<slots.length)) return false;
  if(bookings.some(b=>b.courtId===courtId&&b.dateKey===dk&&b.status!=="cancelled"&&sls.some(s=>b.slots.includes(s)))) return false;
  if(blockouts.some(bl=>{
    if(bl.dateKey!==dk) return false;
    if(bl.courtId&&bl.courtId!==courtId) return false;
    if(bl.allDay) return true;
    const bs=slots.indexOf(bl.startTime), be=slots.indexOf(bl.endTime);
    return bs>=0 && sls.some(s=>s>=bs&&s<be);
  })) return false;
  return true;
}

// ═══════════════════════════════════════════════════════════════════════════════
// STORAGE
// ═══════════════════════════════════════════════════════════════════════════════
const empty = () => ({bookings:[],notifications:[],blockouts:[],waitlist:[],codes:[],settings:{specialsEnabled:true,adminNote:"",prices:{offPeak:30000,peak:65000,twoHour:125000,special:100000}}});
function load() { try{return JSON.parse(localStorage.getItem(SK)||"null")||empty();}catch{return empty();} }
function save(d) { try{localStorage.setItem(SK,JSON.stringify(d));}catch{} }

// ═══════════════════════════════════════════════════════════════════════════════
// ROOT
// ═══════════════════════════════════════════════════════════════════════════════
export default function Root() {
  // Hash-based routing: / = customer, /admin = admin portal
  const getView = () => window.location.hash === "#/admin" ? "admin" : "customer";
  const [view,  setView]  = useState(getView);
  const [data,  setData]  = useState(load);
  const prev = useRef(data.bookings.length);

  // Listen for hash changes (back/forward browser nav)
  useEffect(()=>{
    const onHash = () => setView(getView());
    window.addEventListener("hashchange", onHash);
    return () => window.removeEventListener("hashchange", onHash);
  },[]);

  useEffect(()=>save(data),[data]);

  // Poll when admin is open
  useEffect(()=>{
    if(view!=="admin") return;
    const iv=setInterval(()=>{
      const s=load();
      if(s.bookings.length>prev.current){prev.current=s.bookings.length;setData(s);}
    },2000);
    return()=>clearInterval(iv);
  },[view]);

  const patch = p => setData(d=>({...d,...p}));

  const addBooking = bk => {
    const notif={id:`n${Date.now()}`,bookingId:bk.id,type:"new",
      msg:`📩 New: ${bk.name} — ${COURTS.find(c=>c.id===bk.courtId)?.name} · ${bk.dateKey} · ${bk.startTime}–${bk.endTime} · ${bk.ref}`,
      time:new Date().toISOString(),read:false};
    patch({bookings:[...data.bookings,bk],notifications:[notif,...data.notifications]});
    prev.current++;
  };
  const updateBk  = (id,p) => patch({bookings:data.bookings.map(b=>b.id===id?{...b,...p}:b)});
  const deleteBk  = id => {
    const bk=data.bookings.find(b=>b.id===id);
    if(bk){
      const matches=data.waitlist.filter(w=>w.courtId===bk.courtId&&w.dateKey===bk.dateKey&&w.startTime===bk.startTime);
      const notifs=matches.map(w=>({id:`wn${Date.now()}${w.id}`,bookingId:null,type:"waitlist",
        msg:`⏳ Slot freed: ${w.name} is waiting for ${COURTS.find(c=>c.id===bk.courtId)?.name} · ${bk.dateKey} · ${bk.startTime} — call ${w.phone}`,
        time:new Date().toISOString(),read:false}));
      patch({bookings:data.bookings.filter(b=>b.id!==id),notifications:[...notifs,...data.notifications]});
    } else patch({bookings:data.bookings.filter(b=>b.id!==id)});
  };
  const addBlockout    = bl  => patch({blockouts:[...data.blockouts,{...bl,id:`bl${Date.now()}`}]});
  const removeBlockout = id  => patch({blockouts:data.blockouts.filter(b=>b.id!==id)});
  const cancelBkCustomer = id => {
    const bk = data.bookings.find(b=>b.id===id);
    if (!bk) return;
    const n1 = {
      id:"cn"+Date.now(), bookingId:id, type:"cancel",
      msg:`❌ Customer cancelled: ${bk.name} · ${bk.ref} · ${bk.dateKey} · ${bk.startTime}–${bk.endTime}`,
      time:new Date().toISOString(), read:false
    };
    const wlNotifs = data.waitlist
      .filter(w=>w.courtId===bk.courtId&&w.dateKey===bk.dateKey&&w.startTime===bk.startTime)
      .map(w=>({
        id:"wn"+Date.now()+w.id, bookingId:null, type:"waitlist",
        msg:`⏳ Slot freed: ${w.name} is waiting for ${COURTS.find(c=>c.id===bk.courtId)?.name} · ${bk.dateKey} · ${bk.startTime} — call ${w.phone}`,
        time:new Date().toISOString(), read:false
      }));
    patch({
      bookings: data.bookings.map(b=>b.id===id?{...b,status:"cancelled"}:b),
      notifications: [n1,...wlNotifs,...data.notifications],
    });
  };
  const addWaitlist    = w   => patch({waitlist:[...data.waitlist,{...w,id:`w${Date.now()}`,at:new Date().toISOString()}]});
  const removeWaitlist = id  => patch({waitlist:data.waitlist.filter(w=>w.id!==id)});
  const saveCodes      = cv  => patch({codes:cv});
  const saveSettings   = s   => patch({settings:{...data.settings,...s}});
  const markRead       = id  => patch({notifications:data.notifications.map(n=>n.id===id?{...n,read:true}:n)});
  const clearNotifs    = ()  => patch({notifications:data.notifications.map(n=>({...n,read:true}))});

  return (
    <div style={{minHeight:"100vh",background:"#05080f",fontFamily:"'Outfit',sans-serif",color:"#dce8f5"}}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;500;600;700;800;900&family=Bebas+Neue&display=swap');
        *{box-sizing:border-box;margin:0;padding:0}
        ::-webkit-scrollbar{width:3px;height:3px}
        ::-webkit-scrollbar-thumb{background:#1a2e48;border-radius:2px}
        ::-webkit-scrollbar-track{background:transparent}
        @keyframes fadeUp{from{opacity:0;transform:translateY(16px)}to{opacity:1;transform:translateY(0)}}
        @keyframes slideUp{from{opacity:0;transform:translateY(50px)}to{opacity:1;transform:translateY(0)}}
        @keyframes pop{0%{transform:scale(0) rotate(-15deg)}65%{transform:scale(1.1) rotate(3deg)}100%{transform:scale(1) rotate(0)}}
        @keyframes pulse{0%,100%{opacity:1}50%{opacity:.35}}
        @keyframes shimmer{0%{background-position:200% 0}100%{background-position:-200% 0}}
        @keyframes bell{0%,100%{transform:rotate(0)}20%{transform:rotate(15deg)}40%{transform:rotate(-12deg)}60%{transform:rotate(8deg)}80%{transform:rotate(-5deg)}}
        .fu{animation:fadeUp .35s ease both}
        .slot{transition:all .12s cubic-bezier(.34,1.4,.64,1)}
        .slot:not(:disabled):hover{transform:scale(1.06);z-index:3}
        .chip:hover{opacity:.82}
        .dur:hover{opacity:.9}
        .tb{transition:color .2s,border-color .2s}
        input,select{transition:border-color .2s}
        input:focus,select:focus{outline:none!important}
        .rh:hover{background:#0a1525!important}
        .ringing{animation:bell .5s ease}
      `}</style>
      {view==="customer"
        ?<CustomerApp bookings={data.bookings} blockouts={data.blockouts} waitlist={data.waitlist}
            codes={data.codes} settings={data.settings||{specialsEnabled:true}} onBook={addBooking} onWaitlist={addWaitlist}
            onCancelBooking={cancelBkCustomer}/>
        :<AdminApp bookings={data.bookings} notifications={data.notifications} blockouts={data.blockouts}
            waitlist={data.waitlist} codes={data.codes} settings={data.settings||{specialsEnabled:true}}
            onUpdate={updateBk} onDelete={deleteBk}
            onAddBlock={addBlockout} onRemoveBlock={removeBlockout}
            onRemoveWait={removeWaitlist} onSaveCodes={saveCodes} onSaveSettings={saveSettings}
            onMarkRead={markRead} onClearNotifs={clearNotifs} onBack={()=>{window.location.hash="/";}}/>
      }
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
// CUSTOMER APP
// ═══════════════════════════════════════════════════════════════════════════════
function CustomerApp({bookings,blockouts,waitlist,codes,settings,onBook,onWaitlist,onCancelBooking}) {
  const specialsEnabled = settings?.specialsEnabled !== false;
  const prices = getPrices(settings);
  const [screen,setScreen]=useState("book");
  const [lastBooking,setLastBooking]=useState(null);
  const [day,  setDay]   = useState(DAYS[0].key);
  const [dur,  setDur]   = useState(DUR_1H);
  const [phase,setPhase] = useState("idle");
  const [modal,setModal] = useState(null);
  const [form, setForm]  = useState({name:"",phone:"",email:"",code:""});
  const [disc, setDisc]        = useState(0);
  const [fixedDisc, setFixedDisc] = useState(0);
  const [cMsg, setCMsg]  = useState(null);
  const [hov,  setHov]   = useState(null);
  const [wl,   setWl]    = useState(null);

  const cur   = DAYS.find(d=>d.key===day);
  const hs    = getSlots(day);
  const hrs   = getHours(day);
  const durs  = getDurs(day, specialsEnabled);
  const court = modal ? COURTS.find(c=>c.id===modal.cid) : null;
  const price = modal ? calcPrice(hs[modal.si], dur, disc, fixedDisc, prices) : 0;

  useEffect(()=>{
    if(!getDurs(day, specialsEnabled).find(d=>d.v===dur)) setDur(DUR_1H);
  },[day, specialsEnabled]);

  function applyCode() {
    const c=form.code.trim().toUpperCase();
    const found=codes.find(x=>x.code===c&&x.active);
    if(!found){setCMsg({ok:false,t:"Invalid or expired code"});setDisc(0);setFixedDisc(0);return;}
    // Check max uses
    if(found.maxUses&&(found.uses||0)>=found.maxUses){setCMsg({ok:false,t:"This code has reached its usage limit"});setDisc(0);setFixedDisc(0);return;}
    // Check day restriction
    if(found.limitDay){
      const bookingDow=new Date(day).toLocaleDateString("en-GB",{weekday:"long"});
      if(bookingDow!==found.limitDay){setCMsg({ok:false,t:`This code is only valid on ${found.limitDay}s`});setDisc(0);setFixedDisc(0);return;}
    }
    // Check time restriction
    if(found.limitTimeFrom&&found.limitTimeTo&&modal){
      const startT=hs[modal.si];
      if(startT<found.limitTimeFrom||startT>=found.limitTimeTo){setCMsg({ok:false,t:`This code is only valid for bookings from ${found.limitTimeFrom} to ${found.limitTimeTo}`});setDisc(0);setFixedDisc(0);return;}
    }
    if(found.discType==="fixed"){
      setCMsg({ok:true,t:`✓ ${found.label} — MWK ${fmt(found.fixedMWK)} off`});
      setDisc(0);setFixedDisc(found.fixedMWK);
    } else {
      setCMsg({ok:true,t:`✓ ${found.label} — ${found.pct}% off`});
      setDisc(found.pct);setFixedDisc(0);
    }
  }

  function openSlot(cid, t) {
    const si=hs.indexOf(t); if(si===-1) return;
    const free=canBook(bookings,blockouts,cid,day,si,dur,hs);
    if(!free){ setWl({cid,dateKey:day,startTime:t,dur}); return; }
    if(dur===DUR_1H5&&t!=="20:00") return;
    setModal({cid,si,t}); setPhase("confirm");
  }

  function confirm() {
    if(!form.name.trim()) return;
    const startT=hs[modal.si], endT=addHH(startT,dur);
    const bk={
      id:`b${Date.now()}`, ref:genRef(),
      courtId:modal.cid, dateKey:day,
      slots:Array.from({length:dur},(_,i)=>modal.si+i),
      startTime:startT, endTime:endT, dur,
      price:calcPrice(startT,dur,disc,fixedDisc,prices),
      origPrice:calcPrice(startT,dur,0,0,prices),
      discPct:disc, fixedDisc:fixedDisc, discCode:(disc>0||fixedDisc>0)?form.code.trim().toUpperCase():"",
      isPeak:isPeak(startT), isSp:dur===DUR_1H5,
      name:form.name.trim(), phone:form.phone.trim(), email:form.email.trim(),
      status:"pending", paid:false, createdAt:new Date().toISOString(),
    };
    setLastBooking(bk);
    onBook(bk);
    setPhase("success");
  }

  function submitWl() {
    if(!wl?.name?.trim()||!wl?.phone?.trim()) return;
    onWaitlist({courtId:wl.cid,dateKey:wl.dateKey,startTime:wl.startTime,dur:wl.dur,name:wl.name,phone:wl.phone});
    setWl(null);
  }

  function reset() {
    setModal(null);
    setForm({name:"",phone:"",email:"",code:""});
    setDisc(0);
    setFixedDisc(0);
    setCMsg(null);
    setLastBooking(null);
    setPhase("idle");
  }

  const I = {background:"#050810",border:"1.5px solid #0c1828",borderRadius:13,padding:"13px 15px",color:"#dce8f5",fontSize:14,fontWeight:500,width:"100%"};

  return (
    <div>
      {/* HEADER */}
      <header style={{background:"rgba(5,8,15,.97)",borderBottom:"1px solid #0c1828",padding:"0 20px",position:"sticky",top:0,zIndex:100,backdropFilter:"blur(24px)"}}>
        <div style={{maxWidth:920,margin:"0 auto"}}>
          <div style={{display:"flex",alignItems:"center",gap:14,paddingTop:18}}>
            <Logo/>
            <div style={{marginLeft:"auto"}}>
              <Pill color="#22c55e">{bookings.filter(b=>b.dateKey===DAYS[0].key&&b.status!=="cancelled").length} today</Pill>
            </div>
          </div>
          <div style={{display:"flex",gap:0,marginTop:8}}>
            {[["book","Book a Court"],["lookup","My Booking"]].map(([id,lbl])=>(
              <button key={id} className="tb" onClick={()=>setScreen(id)} style={{padding:"10px 16px",border:"none",background:"transparent",cursor:"pointer",fontSize:12,fontWeight:700,color:screen===id?"#fff":"#3a5878",borderBottom:screen===id?"2px solid #f97316":"2px solid transparent"}}>{lbl}</button>
            ))}
          </div>
        </div>
      </header>

      {screen==="lookup" ? <LookupScreen bookings={bookings} onCancel={onCancelBooking}/> : (
      <main style={{maxWidth:920,margin:"0 auto",padding:"22px 16px 80px"}} className="fu">
        <PricingBanner prices={prices}/>
        {specialsEnabled && cur?.isSpecial&&<SpecialBanner prices={prices}/>}

        {/* DATE */}
        <Sec icon="📅" label="Select Date">
          <div style={{display:"flex",gap:9,overflowX:"auto",paddingBottom:6,scrollbarWidth:"none"}}>
            {DAYS.slice(0,14).map(d=>{
              const a=d.key===day;
              const closed=blockouts.some(b=>b.dateKey===d.key&&b.allDay&&!b.courtId);
              return(
                <button key={d.key} className="chip" onClick={()=>setDay(d.key)} style={{flexShrink:0,minWidth:84,padding:"12px 10px",borderRadius:16,border:"1.5px solid",cursor:"pointer",textAlign:"center",transition:"all .2s",
                  borderColor:a?"#f97316":(specialsEnabled&&d.isSpecial)?"#7c3aed44":closed?"#ef444433":"#0c1828",
                  background:a?"rgba(249,115,22,.12)":(specialsEnabled&&d.isSpecial)?"rgba(124,58,237,.07)":closed?"rgba(239,68,68,.06)":"#080e1a",
                  boxShadow:a?"0 0 18px #f9731625":"none"}}>
                  <div style={{fontSize:9,fontWeight:800,letterSpacing:1,textTransform:"uppercase",color:a?"#f97316":(specialsEnabled&&d.isSpecial)?"#a78bfa":closed?"#ef4444":"#3a5878"}}>{d.top}</div>
                  <div style={{fontSize:12,fontWeight:600,marginTop:2,color:a?"#fff":"#4a6888"}}>{d.bot}</div>
                  {d.isFriSat&&<Tag c="#f97316">TILL 2AM</Tag>}
                  {d.isMonThu&&!d.isSpecial&&<Tag c="#7dd3fc">TILL 12AM</Tag>}
                  {specialsEnabled&&d.isSpecial&&<Tag c="#a78bfa">✦ SPECIAL</Tag>}
                  {closed&&<Tag c="#ef4444">CLOSED</Tag>}
                </button>
              );
            })}
          </div>
        </Sec>

        {/* DURATION */}
        <Sec icon="⏱" label="Session Duration">
          <div style={{display:"flex",gap:10,flexWrap:"wrap"}}>
            {durs.map(opt=>{
              const a=dur===opt.v, sp=opt.sp;
              return(
                <button key={opt.v} className="dur" onClick={()=>setDur(opt.v)} style={{padding:"10px 22px",borderRadius:50,border:"1.5px solid",cursor:"pointer",transition:"all .18s",
                  borderColor:a?(sp?"#7c3aed":"#06b6d4"):sp?"#7c3aed44":"#0c1828",
                  background:a?(sp?"rgba(124,58,237,.2)":"rgba(6,182,212,.14)"):sp?"rgba(124,58,237,.06)":"#080e1a",
                  color:a?(sp?"#c4b5fd":"#06b6d4"):sp?"#a78bfa":"#3a5878",
                  fontSize:13,fontWeight:800,boxShadow:a?(sp?"0 0 16px #7c3aed50":"0 0 16px #06b6d430"):"none"}}>
                  {opt.label}
                </button>
              );
            })}
          </div>
          {dur===DUR_1H5&&<div style={{marginTop:9,fontSize:12,color:"#8b7aaa"}}>✦ 20:00–21:30 only · MWK {fmt(prices.special)} flat</div>}
        </Sec>

        {/* COURTS */}
        <Sec icon="🏟" label={`${cur?.top} · ${cur?.bot}${cur?.isFriSat?" · Till 02:00":cur?.isMonThu?" · Till 12AM":""}`}>
          <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(300px,1fr))",gap:18}}>
            {COURTS.map(c=>(
              <CourtCard key={c.id} court={c} bookings={bookings} blockouts={blockouts}
                day={day} dur={dur} hs={hs} hrs={hrs} hov={hov} setHov={setHov} onSlot={openSlot} prices={prices}/>
            ))}
          </div>
        </Sec>

        {/* LEGEND */}
        <div style={{display:"flex",gap:16,marginTop:12,justifyContent:"center",flexWrap:"wrap"}}>
          {[{bg:"rgba(34,197,94,.1)",b:"#22c55e44",c:"#22c55e",l:"Off-Peak",show:true},
            {bg:"rgba(249,115,22,.1)",b:"#f9731644",c:"#f97316",l:"Peak",show:true},
            {bg:"rgba(124,58,237,.1)",b:"#7c3aed44",c:"#a78bfa",l:"Special",show:specialsEnabled},
            {bg:"#070d18",b:"#0c1828",c:"#1e3050",l:"Booked/Blocked",show:true}]
            .filter(x=>x.show)
            .map(x=>(<div key={x.l} style={{display:"flex",alignItems:"center",gap:6,fontSize:11,color:"#3a5878"}}>
              <div style={{width:22,height:12,borderRadius:3,background:x.bg,border:`1px solid ${x.b}`}}/>
              <span style={{color:x.c}}>{x.l}</span>
            </div>))}
        </div>

        {/* Court rules */}
        <div style={{margin:"18px 0 0",padding:"14px 16px",background:"#080e1a",border:"1px solid #0c1e30",borderRadius:14}}>
          <div style={{fontSize:10,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:8}}>Court Rules & Policy</div>
          <div style={{fontSize:12,color:"#3a5878",lineHeight:1.8}}>
            Bookings are pending confirmation by reception<br/>
            Cash payment only at reception before your session<br/>
            Free cancellation up to {CANCEL_HOURS} hours before your session<br/>
            No-shows may be charged the full session fee
          </div>
        </div>
      </main>
      )}

      {wl&&(
        <Overlay onClose={()=>setWl(null)}>
          <div style={{fontSize:19,fontWeight:900,color:"#fff",marginBottom:6}}>Join Waitlist</div>
          <div style={{fontSize:13,color:"#3a5878",marginBottom:18}}>This slot is taken. Join the waitlist and we'll contact you if it opens up.</div>
          <div style={{background:"#080f1c",border:"1px solid #0c1828",borderRadius:12,padding:"11px 15px",marginBottom:16,fontSize:13,color:"#c0d4e8"}}>
            {COURTS.find(c=>c.id===wl.cid)?.name} · {wl.dateKey} · {wl.startTime}
          </div>
          <input placeholder="Your name *" value={wl.name||""} onChange={e=>setWl(p=>({...p,name:e.target.value}))} style={{...I,marginBottom:10}}/>
          <input placeholder="Phone number *" value={wl.phone||""} onChange={e=>setWl(p=>({...p,phone:e.target.value}))} style={{...I,marginBottom:16}}/>
          <Btn bg="linear-gradient(135deg,#7c3aed,#4c1d95)" glow="#7c3aed40" disabled={!wl?.name?.trim()||!wl?.phone?.trim()} onClick={submitWl}>Add Me to Waitlist</Btn>
          <GhostBtn onClick={()=>setWl(null)}>Cancel</GhostBtn>
        </Overlay>
      )}

      {/* CONFIRM MODAL */}
      {phase==="confirm"&&court&&modal&&(
        <Overlay onClose={reset}>
          <ConfirmPanel court={court} day={cur} si={modal.si} dur={dur} hs={hs}
            price={price} disc={disc} fixedDisc={fixedDisc} cMsg={cMsg} form={form} setForm={setForm}
            prices={prices} onCode={applyCode} onConfirm={confirm} onCancel={reset}/>
        </Overlay>
      )}

      {/* SUCCESS MODAL - separate so reset() works cleanly */}
      {phase==="success"&&lastBooking&&(
        <div style={{position:"fixed",inset:0,zIndex:300,background:"rgba(2,5,12,.92)",backdropFilter:"blur(16px)",display:"flex",alignItems:"flex-end",justifyContent:"center"}}>
          <div style={{width:"100%",maxWidth:520,background:"#060c16",border:"1px solid #0c1828",borderRadius:"26px 26px 0 0",padding:"28px 24px 48px",maxHeight:"92vh",overflowY:"auto",position:"relative",animation:"slideUp .3s cubic-bezier(.34,1.1,.64,1)"}}>
            <SuccessPanel booking={lastBooking} onDone={reset}/>
          </div>
        </div>
      )}

    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
// COURT CARD
// ═══════════════════════════════════════════════════════════════════════════════
function CourtCard({court,bookings,blockouts,day,dur,hs,hrs,hov,setHov,onSlot,prices}) {
  const P = prices || {offPeak:PRICE_OFF_PEAK,peak:PRICE_PEAK,twoHour:PRICE_2H,special:PRICE_1H5};
  const starts   = dur===DUR_1H5 ? ["20:00"] : hrs;
  const free     = starts.filter(t=>{const i=hs.indexOf(t);return i>-1&&canBook(bookings,blockouts,court.id,day,i,dur,hs);}).length;
  const booked   = [...new Set(bookings.filter(b=>b.courtId===court.id&&b.dateKey===day&&b.status!=="cancelled").map(b=>b.id))].length;
  const offS     = starts.filter(t=>!isPeak(t));
  const pkS      = starts.filter(t=>isPeak(t));

  function Block(t) {
    const i=hs.indexOf(t); if(i===-1) return null;
    const isFree=canBook(bookings,blockouts,court.id,day,i,dur,hs);
    const isBlk=blockouts.some(bl=>{
      if(bl.dateKey!==day||(bl.courtId&&bl.courtId!==court.id)) return false;
      if(bl.allDay) return true;
      const bs=hs.indexOf(bl.startTime),be=hs.indexOf(bl.endTime);
      return bs>=0&&i>=bs&&i<be;
    });
    const endT=addHH(t,dur);
    const lbl=dur===DUR_1H?t:`${t}–${endT}`;
    const h=hov?.cid===court.id&&hov.t===t;
    const pk=isPeak(t), sp=dur===DUR_1H5;
    const ac=sp?"#a78bfa":pk?"#f97316":"#22c55e";
    const bg=sp?"rgba(124,58,237,.08)":pk?"rgba(249,115,22,.07)":"rgba(34,197,94,.07)";
    return(
      <button key={t} className="slot"
        onMouseEnter={()=>setHov({cid:court.id,t})}
        onMouseLeave={()=>setHov(null)}
        onClick={()=>onSlot(court.id,t)}
        style={{padding:dur===DUR_1H?"11px 4px":"12px 6px",borderRadius:10,border:"1.5px solid",
          fontSize:dur===DUR_1H?12:11,fontWeight:700,textAlign:"center",cursor:"pointer",whiteSpace:"nowrap",
          borderColor:isBlk?"#ef444430":!isFree?"#0a1220":h?court.accent:`${ac}44`,
          background:isBlk?"rgba(239,68,68,.05)":!isFree?"#070d18":h?`${court.accent}20`:bg,
          color:isBlk?"#ef444455":!isFree?"#1a2e44":h?court.accent:ac,
          boxShadow:h?`0 0 14px ${court.accent}50`:"none"}}>
        {isBlk?<span style={{fontSize:9,opacity:.5}}>BLOCKED</span>:!isFree?<span style={{fontSize:9,opacity:.4}}>FULL</span>:lbl}
      </button>
    );
  }

  return(
    <div style={{background:"#060c16",border:"1px solid #0c1828",borderRadius:22,overflow:"hidden",boxShadow:"0 8px 40px rgba(0,0,0,.45)"}}>
      <div style={{padding:"18px 20px 14px",borderBottom:"1px solid #0c1828",position:"relative",overflow:"hidden",background:"linear-gradient(135deg,#080f1c,#05090f)"}}>
        <div style={{position:"absolute",right:0,top:0,width:110,height:72,opacity:.4}}><CourtSVG color={court.accent}/></div>
        <div style={{position:"absolute",top:-40,right:-20,width:130,height:130,background:`radial-gradient(circle,${court.accent}18 0%,transparent 70%)`,pointerEvents:"none"}}/>
        <div style={{display:"inline-flex",alignItems:"center",gap:8,background:`${court.accent}18`,border:`1px solid ${court.accent}35`,borderRadius:50,padding:"4px 12px",marginBottom:10}}>
          <div style={{width:7,height:7,borderRadius:"50%",background:court.accent,boxShadow:`0 0 8px ${court.accent}`}}/>
          <span style={{fontSize:11,fontWeight:800,letterSpacing:1.5,color:court.accent,textTransform:"uppercase"}}>{court.name}</span>
        </div>
        <div style={{display:"flex",gap:18}}>
          <MStat v={free}   l="Free"   c="#22c55e"/>
          <MStat v={booked} l="Booked" c="#3a5878"/>
        </div>
      </div>
      <div style={{padding:"14px 12px"}}>
        {dur===DUR_1H5?(
          <><SLbl t={`✨ Evening Special · MWK ${fmt(PRICE_1H5)}`} c="#6b5a8a"/>
          <div style={{gridTemplateColumns:"1fr",display:"grid",gap:8}}>{Block("20:00")}</div></>
        ):(
          <>
            {offS.length>0&&<>
              <SLbl t={`🌅 Off-Peak · MWK ${fmt(dur===DUR_2H?P.twoHour:P.offPeak)}${dur===DUR_1H?"/hr":" flat"}`} c="#3a5878"/>
              <div style={{display:"grid",gridTemplateColumns:dur===DUR_2H?"repeat(3,1fr)":"repeat(3,1fr)",gap:7,marginBottom:pkS.length>0?14:0}}>
                {offS.map(t=>Block(t))}
              </div>
            </>}
            {pkS.length>0&&<>
              <SLbl t={`🌙 Peak · MWK ${fmt(dur===DUR_2H?P.twoHour:P.peak)}${dur===DUR_1H?"/hr":" flat"}`} c="#7a4020"/>
              <div style={{display:"grid",gridTemplateColumns:dur===DUR_2H?"repeat(3,1fr)":"repeat(3,1fr)",gap:7}}>
                {pkS.map(t=>Block(t))}
              </div>
            </>}
          </>
        )}
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
// CONFIRM / SUCCESS
// ═══════════════════════════════════════════════════════════════════════════════
function ConfirmPanel({court,day,si,dur,hs,price,disc,fixedDisc,cMsg,form,setForm,prices,onCode,onConfirm,onCancel}) {
  const startT=hs[si], endT=addHH(startT,dur);
  const pk=isPeak(startT), sp=dur===DUR_1H5, is2h=dur===DUR_2H;
  const ac=sp?"#a78bfa":is2h?"#06b6d4":pk?"#f97316":"#22c55e";
  const btnBg=sp?"linear-gradient(135deg,#7c3aed,#4c1d95)":is2h?"linear-gradient(135deg,#06b6d4,#0369a1)":pk?"linear-gradient(135deg,#f97316,#b45309)":"linear-gradient(135deg,#22c55e,#15803d)";
  const durLbl=dur===DUR_1H?"1 Hour":dur===DUR_1H5?"1.5 Hours (Evening Special)":"2 Hours";
  const I={background:"#050810",border:"1.5px solid",borderColor:"#0c1828",borderRadius:13,padding:"13px 15px",color:"#dce8f5",fontSize:14,fontWeight:500,width:"100%"};
  const origPrice=calcPrice(startT,dur,0,0,prices);

  return(
    <>
      <div style={{display:"flex",alignItems:"center",gap:14,marginBottom:20}}>
        <div style={{width:48,height:48,borderRadius:14,flexShrink:0,background:`${court.accent}18`,border:`1.5px solid ${court.accent}40`,display:"flex",alignItems:"center",justifyContent:"center",fontFamily:"'Bebas Neue',sans-serif",fontSize:22,color:court.accent}}>{court.shortName}</div>
        <div>
          <div style={{fontSize:20,fontWeight:900,color:"#fff",letterSpacing:-.5}}>Reserve Your Court</div>
          <div style={{fontSize:12,color:"#3a5878",marginTop:1}}>{court.name} · Cash at reception</div>
        </div>
      </div>
      <div style={{background:"#080f1c",border:"1px solid #0c1828",borderRadius:16,padding:"16px 18px",marginBottom:14}}>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"10px 16px",marginBottom:12}}>
          {[["Court",court.name],["Date",`${day?.top}, ${day?.bot}`],["Starts",startT],["Ends",endT],["Duration",durLbl],["Session",sp?"Evening Special":is2h?"2h Flat Rate":pk?"Peak":"Off-Peak"]].map(([k,v])=>(
            <div key={k}><div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:3}}>{k}</div>
            <div style={{fontSize:13,fontWeight:700,color:k==="Session"?ac:"#c0d4e8"}}>{v}</div></div>
          ))}
        </div>
        <div style={{paddingTop:12,borderTop:"1px solid #0c1828",display:"flex",justifyContent:"space-between",alignItems:"flex-end"}}>
          <div style={{fontSize:11,color:"#3a5878"}}>Cash at reception</div>
          <div style={{textAlign:"right"}}>
            {(disc>0||fixedDisc>0)&&<div style={{fontSize:11,color:"#4a6080",textDecoration:"line-through"}}>MWK {fmt(origPrice)}</div>}
            <div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:34,color:ac,textShadow:`0 0 22px ${ac}55`,lineHeight:1}}>MWK {fmt(Math.round(price))}</div>
            {disc>0&&<div style={{fontSize:10,color:"#22c55e",fontWeight:700,marginTop:2}}>{disc}% off applied</div>}
            {fixedDisc>0&&<div style={{fontSize:10,color:"#22c55e",fontWeight:700,marginTop:2}}>MWK {fmt(fixedDisc)} off applied</div>}
          </div>
        </div>
      </div>
      {/* Discount code */}
      <div style={{marginBottom:12}}>
        <div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:7}}>Discount Code</div>
        <div style={{display:"flex",gap:8}}>
          <input placeholder="Enter code (optional)" value={form.code} onChange={e=>setForm(p=>({...p,code:e.target.value.toUpperCase()}))} onKeyDown={e=>e.key==="Enter"&&onCode()}
            style={{flex:1,background:"#050810",border:"1.5px solid #0c1828",borderRadius:11,padding:"10px 13px",color:"#dce8f5",fontSize:13,fontWeight:600,letterSpacing:1}}/>
          <button onClick={onCode} style={{padding:"10px 16px",borderRadius:11,border:"1.5px solid #1a3050",background:"rgba(6,182,212,.1)",color:"#06b6d4",fontSize:12,fontWeight:800,cursor:"pointer"}}>Apply</button>
        </div>
        {cMsg&&<div style={{fontSize:12,marginTop:5,color:cMsg.ok?"#22c55e":"#ef4444",fontWeight:600}}>{cMsg.t}</div>}
      </div>
      {/* Form fields */}
      <div style={{display:"flex",flexDirection:"column",gap:9,marginBottom:14}}>
        {[{k:"name",p:"Full name *",t:"text"},{k:"phone",p:"Phone number",t:"tel"},{k:"email",p:"Email (optional)",t:"email"}].map(f=>(
          <input key={f.k} type={f.t} placeholder={f.p} value={form[f.k]} onChange={e=>setForm(p=>({...p,[f.k]:e.target.value}))}
            style={{...I,borderColor:form[f.k]?"#1a3050":"#0c1828"}}/>
        ))}
      </div>
      <Btn bg={btnBg} glow={`${ac}45`} disabled={!form.name.trim()} onClick={onConfirm}>Confirm · MWK {fmt(Math.round(price))} →</Btn>
      <GhostBtn onClick={onCancel}>Cancel</GhostBtn>
    </>
  );
}

function SuccessPanel({booking, onDone}) {
  if(!booking) return null;
  const cv=COURTS.find(c=>c.id===booking.courtId);
  const d=DAYS.find(d=>d.key===booking.dateKey);
  const sp=booking.isSp, pk=booking.isPeak;
  const ac=sp?"#a78bfa":pk?"#f97316":"#22c55e";
  return(
    <div style={{textAlign:"center"}}>
      {/* Close button top right */}
      <button onClick={onDone} style={{position:"absolute",top:16,right:16,width:36,height:36,borderRadius:"50%",border:"1.5px solid #1a2e44",background:"#0a1525",color:"#4a6080",fontSize:18,cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",zIndex:10}}>✕</button>
      <div style={{width:66,height:66,borderRadius:"50%",margin:"0 auto 14px",
        background:sp?"linear-gradient(135deg,#7c3aed,#4c1d95)":"linear-gradient(135deg,#22c55e,#15803d)",
        display:"flex",alignItems:"center",justifyContent:"center",fontSize:28,
        boxShadow:`0 0 36px ${sp?"#7c3aed":"#22c55e"}55`,animation:"pop .5s cubic-bezier(.34,1.56,.64,1)"}}>
        {sp?"✨":"✓"}
      </div>
      <div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:28,letterSpacing:3,color:"#fff",marginBottom:4}}>Booking Received!</div>
      <div style={{fontSize:12,color:"#3a5878",marginBottom:14}}>Pending confirmation from our team.</div>
      <div style={{background:"#080f1c",border:`1px solid ${cv?.accent}44`,borderRadius:20,padding:"18px",marginBottom:12,textAlign:"left"}}>
        <div style={{textAlign:"center",marginBottom:14,paddingBottom:12,borderBottom:"1px solid #0c1828"}}>
          <div style={{fontSize:9,fontWeight:800,letterSpacing:2,color:"#2a4060",textTransform:"uppercase",marginBottom:3}}>Booking Reference</div>
          <div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:30,letterSpacing:5,color:"#06b6d4"}}>{booking.ref}</div>
          <div style={{fontSize:11,color:"#3a5878",marginTop:1}}>Screenshot & quote at reception</div>
        </div>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"10px 14px",marginBottom:12}}>
          {[["Court",cv?.name],["Date",d?.full||booking.dateKey],["Time",booking.startTime+" - "+booking.endTime],["Duration",durLabel(booking.dur)],["Session",sp?"Evening Special":pk?"Peak":"Off-Peak"],["Name",booking.name]].map(([k,v])=>(
            <div key={k} style={{gridColumn:k==="Date"||k==="Name"?"span 2":undefined}}>
              <div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:2}}>{k}</div>
              <div style={{fontSize:12,fontWeight:700,color:"#dce8f5"}}>{v}</div>
            </div>
          ))}
        </div>
        <div style={{paddingTop:12,borderTop:"1px solid #0c1828",display:"flex",justifyContent:"space-between",alignItems:"center"}}>
          <div>
            <div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:2}}>Amount Due</div>
            <div style={{fontSize:11,color:"#3a5878"}}>Cash at reception</div>
            {booking.discCode&&<div style={{fontSize:10,color:"#22c55e",fontWeight:700,marginTop:1}}>Code {booking.discCode} applied</div>}
          </div>
          <div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:26,color:ac,lineHeight:1}}>MWK {fmt(Math.round(booking.price))}</div>
        </div>
      </div>
      <div style={{padding:"10px 14px",background:"rgba(249,115,22,.07)",border:"1px solid rgba(249,115,22,.2)",borderRadius:12,marginBottom:20,textAlign:"left"}}>
        <div style={{fontSize:11,color:"#f97316",fontWeight:700,marginBottom:3}}>Remember</div>
        <div style={{fontSize:11,color:"#7a4020",lineHeight:1.6}}>Screenshot for your records &bull; Cancel {CANCEL_HOURS}h+ before session &bull; Pay cash at reception</div>
      </div>
      {/* Plain native button — no Btn wrapper to avoid any disabled/glow logic interfering */}
      <button
        onClick={()=>{ onDone(); }}
        style={{display:"block",width:"100%",padding:"18px",borderRadius:14,border:"none",
          background:"linear-gradient(135deg,#06b6d4,#0369a1)",color:"#fff",
          fontSize:16,fontWeight:900,cursor:"pointer",
          boxShadow:"0 8px 28px rgba(6,182,212,.4)",
          WebkitTapHighlightColor:"transparent",
          touchAction:"manipulation",
        }}>
        Book Another Session
      </button>
    </div>
  );
}
// ═══════════════════════════════════════════════════════════════════════════════
// LOOKUP SCREEN
// ═══════════════════════════════════════════════════════════════════════════════
function LookupScreen({bookings,onCancel}) {
  const [phone,setPhone]=useState("");
  const [searched,setSearched]=useState(false);
  const [cancelId,setCancelId]=useState(null);
  const [done,setDone]=useState(null);
  const results=searched&&phone.trim()
    ?bookings.filter(b=>b.phone===phone.trim()&&b.status!=="cancelled")
        .sort((a,b)=>a.dateKey.localeCompare(b.dateKey))
    :[];
  function doCancel(id){
    const bk=bookings.find(b=>b.id===id);
    if(!canCustomerCancel(bk)){setDone({ok:false,msg:"Sorry, bookings can only be cancelled at least "+CANCEL_HOURS+" hours before the session."});setCancelId(null);return;}
    onCancel(id);setDone({ok:true,msg:"Your booking has been cancelled successfully."});setCancelId(null);
  }
  return(
    <main style={{maxWidth:520,margin:"0 auto",padding:"30px 18px 80px"}} className="fu">
      <div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:24,letterSpacing:3,color:"#fff",marginBottom:6}}>My Bookings</div>
      <div style={{fontSize:13,color:"#3a5878",marginBottom:20}}>Enter your phone number to find your bookings and manage cancellations.</div>
      <div style={{display:"flex",gap:10,marginBottom:18}}>
        <input type="tel" placeholder="Your phone number" value={phone} onChange={e=>{setPhone(e.target.value);setSearched(false);setDone(null);}}
          onKeyDown={e=>e.key==="Enter"&&setSearched(true)}
          style={{flex:1,background:"#060c16",border:"1.5px solid #0c1828",borderRadius:13,padding:"13px 15px",color:"#dce8f5",fontSize:14,outline:"none"}}/>
        <button onClick={()=>setSearched(true)} style={{padding:"13px 18px",borderRadius:13,border:"none",background:"linear-gradient(135deg,#f97316,#b45309)",color:"#fff",fontSize:13,fontWeight:800,cursor:"pointer",flexShrink:0}}>Search</button>
      </div>
      {done&&<div style={{padding:"13px 15px",borderRadius:13,marginBottom:14,background:done.ok?"rgba(34,197,94,.1)":"rgba(239,68,68,.1)",border:"1px solid "+(done.ok?"rgba(34,197,94,.3)":"rgba(239,68,68,.3)"),fontSize:13,color:done.ok?"#22c55e":"#f87171",fontWeight:600}}>{done.msg}</div>}
      {searched&&results.length===0&&!done&&<div style={{textAlign:"center",padding:"40px 0",color:"#2a4060"}}><div style={{fontSize:36,marginBottom:10}}>🔍</div><div style={{fontSize:14,fontWeight:700}}>No active bookings found</div><div style={{fontSize:12,marginTop:4}}>Check your number and try again</div></div>}
      <div style={{display:"flex",flexDirection:"column",gap:10}}>
        {results.map(b=>{
          const cv=COURTS.find(c=>c.id===b.courtId);
          const d=DAYS.find(d=>d.key===b.dateKey);
          const cancellable=canCustomerCancel(b);
          const sC=b.status==="confirmed"?"#22c55e":"#f59e0b";
          return(
            <div key={b.id} style={{background:"#060c16",border:"1px solid #0c1828",borderRadius:18,padding:"16px 18px"}}>
              <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:12,flexWrap:"wrap"}}>
                <span style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:16,letterSpacing:3,color:"#06b6d4"}}>{b.ref}</span>
                <span style={{fontSize:9,fontWeight:800,color:sC,background:sC+"18",border:"1px solid "+sC+"40",borderRadius:50,padding:"2px 7px"}}>{b.status==="confirmed"?"Confirmed":"Pending"}</span>
                <span style={{fontSize:9,fontWeight:800,color:b.paid?"#22c55e":"#f59e0b",background:b.paid?"rgba(34,197,94,.12)":"rgba(245,158,11,.12)",border:"1px solid "+(b.paid?"rgba(34,197,94,.3)":"rgba(245,158,11,.3)"),borderRadius:50,padding:"2px 7px"}}>{b.paid?"Paid":"Pay at reception"}</span>
              </div>
              <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"10px 14px",marginBottom:14}}>
                {[["Court",cv?.name],["Date",d?.full||b.dateKey],["Time",b.startTime+" - "+b.endTime],["Duration",durLabel(b.dur)],["Amount","MWK "+fmt(Math.round(b.price))]].map(([k,v])=>(
                  <div key={k}><div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:2}}>{k}</div><div style={{fontSize:13,fontWeight:700,color:"#dce8f5"}}>{v}</div></div>
                ))}
              </div>
              {cancelId===b.id?(
                <div style={{display:"flex",gap:8,alignItems:"center"}}>
                  <span style={{fontSize:12,color:"#f87171",flex:1}}>Cancel this booking?</span>
                  <button onClick={()=>doCancel(b.id)} style={{padding:"7px 14px",borderRadius:10,border:"none",background:"#ef4444",color:"#fff",fontSize:11,fontWeight:800,cursor:"pointer"}}>Yes, Cancel</button>
                  <button onClick={()=>setCancelId(null)} style={{padding:"7px 12px",borderRadius:10,border:"1.5px solid #0c1828",background:"transparent",color:"#3a5878",fontSize:11,cursor:"pointer"}}>Keep It</button>
                </div>
              ):cancellable?(
                <button onClick={()=>setCancelId(b.id)} style={{padding:"8px 18px",borderRadius:10,border:"1.5px solid rgba(239,68,68,.3)",background:"rgba(239,68,68,.08)",color:"#ef4444",fontSize:11,fontWeight:700,cursor:"pointer"}}>Cancel Booking</button>
              ):(
                <div style={{fontSize:11,color:"#2a4060",fontStyle:"italic"}}>Cannot cancel - session is within {CANCEL_HOURS} hours</div>
              )}
            </div>
          );
        })}
      </div>
    </main>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
// ADMIN APP
// ═══════════════════════════════════════════════════════════════════════════════
function AdminApp({bookings,notifications,blockouts,waitlist,codes,settings,onUpdate,onDelete,onAddBlock,onRemoveBlock,onRemoveWait,onSaveCodes,onSaveSettings,onMarkRead,onClearNotifs,onBack}) {
  const [auth,  setAuth]  = useState(false);
  const [pw,    setPw]    = useState("");
  const [pErr,  setPErr]  = useState("");
  const [tab,   setTab]   = useState("today");
  const [dayF,  setDayF]  = useState(DAYS[0].key);
  const [delId, setDelId] = useState(null);
  const [ringing,setRing] = useState(false);
  const prevU = useRef(0);
  const unread = notifications.filter(n=>!n.read).length;

  useEffect(()=>{if(unread>prevU.current){setRing(true);setTimeout(()=>setRing(false),600);}prevU.current=unread;},[unread]);

  if(!auth) return(
    <div style={{minHeight:"100vh",display:"flex",alignItems:"center",justifyContent:"center",padding:20}}>
      <div style={{width:"100%",maxWidth:380,background:"#060c16",border:"1px solid #0c1828",borderRadius:28,padding:"44px 32px",textAlign:"center"}} className="fu">
        <div style={{width:66,height:66,borderRadius:20,margin:"0 auto 20px",background:"linear-gradient(135deg,#0c1e30,#080e1a)",border:"1px solid #0c1828",display:"flex",alignItems:"center",justifyContent:"center",fontSize:28}}>🔐</div>
        <div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:26,letterSpacing:3,color:"#fff",marginBottom:6}}>ACE Admin Portal</div>
        <div style={{fontSize:13,color:"#3a5878",marginBottom:22,lineHeight:1.6}}>Staff access only</div>
        <input type="password" placeholder="Password" value={pw} onChange={e=>{setPw(e.target.value);setPErr("");}}
          onKeyDown={e=>e.key==="Enter"&&(pw===ADMIN_PASS?setAuth(true):setPErr("Incorrect password"))}
          style={{width:"100%",background:"#050810",border:"1.5px solid #0c1828",borderRadius:13,padding:"13px 15px",color:"#dce8f5",fontSize:14,marginBottom:10,outline:"none"}}/>
        {pErr&&<div style={{color:"#f87171",fontSize:13,marginBottom:10}}>{pErr}</div>}
        <Btn bg="linear-gradient(135deg,#f97316,#b91c1c)" glow="#f9731440" onClick={()=>pw===ADMIN_PASS?setAuth(true):setPErr("Incorrect password")}>Sign In →</Btn>
        <GhostBtn onClick={onBack}>← Back to Booking Site</GhostBtn>
        <div style={{fontSize:11,color:"#1a2e44",marginTop:16}}>Password: ace2024</div>
        <div style={{fontSize:10,color:"#0c1828",marginTop:6}}>Staff access only · bookmark this page</div>
      </div>
    </div>
  );

  const todayBks  = bookings.filter(b=>b.dateKey===DAYS[0].key);
  const todayRev  = todayBks.reduce((s,b)=>s+(b.price||0),0);
  const todayPaid = todayBks.filter(b=>b.paid).reduce((s,b)=>s+(b.price||0),0);

  const tabs=[["today","📊 Today"],["search","🔍 Search"],["bookings","📋 Bookings"],["blockouts","🚫 Block-outs"],["waitlist","⏳ Waitlist"],["discounts","🏷 Discounts"],["reports","📈 Reports"],["settings","⚙ Settings"],["notifs",`🔔${unread>0?` (${unread})`:""}`]];

  return(
    <div>
      <header style={{background:"rgba(5,8,15,.97)",borderBottom:"1px solid #0c1828",padding:"0 20px",position:"sticky",top:0,zIndex:100,backdropFilter:"blur(24px)"}}>
        <div style={{maxWidth:1100,margin:"0 auto"}}>
          <div style={{display:"flex",alignItems:"center",gap:14,paddingTop:16}}>
            <Logo admin/>
            <div style={{marginLeft:"auto",display:"flex",gap:10,alignItems:"center"}}>
              <button onClick={()=>setTab("notifs")} className={ringing?"ringing":""} style={{position:"relative",width:40,height:40,borderRadius:11,border:`1.5px solid ${unread>0?"#f97316":"#0c1828"}`,background:unread>0?"rgba(249,115,22,.1)":"#060c16",cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",fontSize:17}}>
                🔔{unread>0&&<span style={{position:"absolute",top:-5,right:-5,width:17,height:17,borderRadius:"50%",background:"#ef4444",color:"#fff",fontSize:9,fontWeight:800,display:"flex",alignItems:"center",justifyContent:"center",border:"2px solid #05080f"}}>{unread}</span>}
              </button>
              <button onClick={()=>{setAuth(false);setPw("");}} style={{padding:"7px 14px",borderRadius:10,border:"1.5px solid #0c1828",background:"transparent",color:"#3a5878",fontSize:12,fontWeight:700,cursor:"pointer"}}>Sign Out</button>
            </div>
          </div>
          <div style={{display:"flex",gap:2,marginTop:12,overflowX:"auto",scrollbarWidth:"none"}}>
            {tabs.map(([id,lbl])=>(
              <button key={id} className="tb" onClick={()=>setTab(id)} style={{flexShrink:0,padding:"10px 15px",border:"none",background:"transparent",cursor:"pointer",fontSize:12,fontWeight:700,color:tab===id?"#fff":"#3a5878",borderBottom:tab===id?"2px solid #f97316":"2px solid transparent"}}>{lbl}</button>
            ))}
          </div>
        </div>
      </header>

      <main style={{maxWidth:1100,margin:"0 auto",padding:"24px 18px 100px"}}>
        {tab==="today"&&<TodayTab bookings={bookings} todayBks={todayBks} todayRev={todayRev} todayPaid={todayPaid} onUpdate={onUpdate} onDelete={onDelete} delId={delId} setDelId={setDelId}/>}
        {tab==="bookings"&&<BookingsTab bookings={bookings} dayF={dayF} setDayF={setDayF} onUpdate={onUpdate} onDelete={onDelete} delId={delId} setDelId={setDelId}/>}
        {tab==="search"&&<SearchTab bookings={bookings} onUpdate={onUpdate} onDelete={onDelete} delId={delId} setDelId={setDelId}/>}
        {tab==="blockouts"&&<BlockoutsTab blockouts={blockouts} onAdd={onAddBlock} onRemove={onRemoveBlock}/>}
        {tab==="waitlist"&&<WaitlistTab waitlist={waitlist} onRemove={onRemoveWait}/>}
        {tab==="discounts"&&<DiscountsTab codes={codes} onSave={onSaveCodes}/>}
        {tab==="reports"&&<ReportsTab bookings={bookings}/>}
        {tab==="settings"&&<SettingsTab settings={settings} onSave={onSaveSettings}/>}
        {tab==="notifs"&&<NotifsTab notifications={notifications} bookings={bookings} onMarkRead={onMarkRead} onClear={onClearNotifs}/>}
      </main>
    </div>
  );
}

// ─── TODAY TAB ────────────────────────────────────────────────────────────────
function TodayTab({bookings,todayBks,todayRev,todayPaid,onUpdate,onDelete,delId,setDelId}) {
  const stats=[
    {l:"Today's Bookings",v:todayBks.filter(b=>b.status!=="cancelled").length,c:"#f97316"},
    {l:"Confirmed",v:bookings.filter(b=>b.dateKey===DAYS[0].key&&b.status==="confirmed").length,c:"#22c55e"},
    {l:"Pending",v:bookings.filter(b=>b.dateKey===DAYS[0].key&&b.status==="pending").length,c:"#f59e0b"},
    {l:"Today Revenue",v:`MWK ${fmt(Math.round(todayRev))}`,c:"#06b6d4"},
    {l:"Cash Collected",v:`MWK ${fmt(Math.round(todayPaid))}`,c:"#22c55e"},
    {l:"Outstanding",v:`MWK ${fmt(Math.round(todayRev-todayPaid))}`,c:todayRev-todayPaid>0?"#ef4444":"#3a5878"},
  ];
  const sorted=[...todayBks].sort((a,b)=>a.startTime.localeCompare(b.startTime));
  return(
    <div className="fu">
      <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:11,marginBottom:24}}>
        {stats.map(s=><StatCard key={s.l} l={s.l} v={s.v} c={s.c}/>)}
      </div>
      <H2>{DAYS[0].full}</H2>
      {sorted.length===0?<Empty t="No bookings today"/>:<BkList bks={sorted} onUpdate={onUpdate} onDelete={onDelete} delId={delId} setDelId={setDelId}/>}
    </div>
  );
}

// ─── BOOKINGS TAB ─────────────────────────────────────────────────────────────
function BookingsTab({bookings,dayF,setDayF,onUpdate,onDelete,delId,setDelId}) {
  const filtered=[...bookings.filter(b=>b.dateKey===dayF)].sort((a,b)=>a.startTime.localeCompare(b.startTime));
  return(
    <div className="fu">
      <H2>All Bookings</H2>
      <div style={{display:"flex",gap:8,overflowX:"auto",paddingBottom:8,marginBottom:16,scrollbarWidth:"none"}}>
        {DAYS.slice(0,14).map(d=>{const a=dayF===d.key;return(
          <button key={d.key} className="chip" onClick={()=>setDayF(d.key)} style={{flexShrink:0,padding:"7px 13px",borderRadius:50,border:"1.5px solid",borderColor:a?"#f97316":"#0c1828",background:a?"rgba(249,115,22,.14)":"#060c16",color:a?"#f97316":"#3a5878",fontSize:11,fontWeight:700,cursor:"pointer",transition:"all .2s"}}>
            {d.top} · {d.bot}
          </button>
        );})}
      </div>
      {filtered.length===0?<Empty t="No bookings for this day"/>:<BkList bks={filtered} onUpdate={onUpdate} onDelete={onDelete} delId={delId} setDelId={setDelId}/>}
    </div>
  );
}

// SEARCH TAB
function SearchTab({bookings,onUpdate,onDelete,delId,setDelId}) {
  const [q,setQ]=useState("");
  const sq=q.trim().toLowerCase();
  const results=sq.length>1
    ?bookings.filter(b=>b.name?.toLowerCase().includes(sq)||b.phone?.includes(sq)||b.ref?.toLowerCase().includes(sq)||b.email?.toLowerCase().includes(sq))
        .sort((a,b)=>a.dateKey.localeCompare(b.dateKey))
    :[];
  return(
    <div className="fu">
      <H2>Search Bookings</H2>
      <input placeholder="Search by name, phone, email or ref..." value={q} onChange={e=>setQ(e.target.value)}
        style={{width:"100%",background:"#060c16",border:"1.5px solid #0c1828",borderRadius:13,padding:"13px 16px",color:"#dce8f5",fontSize:14,marginBottom:14,outline:"none"}}/>
      {sq.length>1&&results.length===0&&<Empty t="No bookings found"/>}
      {results.length>0&&(<><div style={{fontSize:12,color:"#3a5878",marginBottom:12}}>{results.length} result{results.length!==1?"s":""}</div><BkList bks={results} onUpdate={onUpdate} onDelete={onDelete} delId={delId} setDelId={setDelId}/></>)}
      {sq.length<2&&<Empty t="Type 2+ characters to search"/>}
    </div>
  );
}

// ─── BOOKING LIST ─────────────────────────────────────────────────────────────
function BkList({bks,onUpdate,onDelete,delId,setDelId}) {
  return(
    <div style={{display:"flex",flexDirection:"column",gap:8}}>
      {bks.map((b,i)=>{
        const c=COURTS.find(c=>c.id===b.courtId);
        const dl=DAYS.find(d=>d.key===b.dateKey);
        const dLbl=b.dur===DUR_1H?"1h":b.dur===DUR_1H5?"1.5h":"2h";
        const sC=b.status==="confirmed"?"#22c55e":b.status==="cancelled"?"#ef4444":"#f59e0b";
        const sL=b.status==="confirmed"?"Confirmed":b.status==="cancelled"?"Cancelled":"Pending";
        return(
          <div key={b.id} className="rh" style={{background:"#060c16",border:`1px solid ${b.isSp?"#7c3aed33":"#0c1828"}`,borderRadius:17,padding:"13px 15px",animation:`fadeUp .3s ease ${i*.02}s both`,transition:"background .15s"}}>
            <div style={{display:"flex",alignItems:"center",gap:11}}>
              <div style={{width:40,height:40,borderRadius:12,flexShrink:0,background:`${c.accent}14`,border:`1.5px solid ${c.accent}35`,display:"flex",alignItems:"center",justifyContent:"center",fontFamily:"'Bebas Neue',sans-serif",fontSize:17,color:c.accent}}>{c.shortName}</div>
              <div style={{flex:1,minWidth:0}}>
                <div style={{display:"flex",alignItems:"center",gap:6,marginBottom:3,flexWrap:"wrap"}}>
                  <span style={{fontSize:14,fontWeight:800,color:"#dce8f5"}}>{b.name}</span>
                  {b.ref&&<span style={{fontSize:9,fontWeight:800,color:"#06b6d4",background:"rgba(6,182,212,.12)",border:"1px solid rgba(6,182,212,.3)",borderRadius:50,padding:"2px 7px"}}>{b.ref}</span>}
                  {b.isSp&&<span style={{fontSize:8,fontWeight:800,color:"#a78bfa",background:"rgba(124,58,237,.15)",border:"1px solid rgba(167,139,250,.3)",borderRadius:50,padding:"2px 7px"}}>✨ SPECIAL</span>}
                  <span style={{fontSize:9,fontWeight:800,color:sC,background:`${sC}18`,border:`1px solid ${sC}40`,borderRadius:50,padding:"2px 7px"}}>{sL}</span>
                  <span style={{fontSize:9,fontWeight:800,color:b.paid?"#22c55e":"#f59e0b",background:b.paid?"rgba(34,197,94,.12)":"rgba(245,158,11,.12)",border:`1px solid ${b.paid?"rgba(34,197,94,.3)":"rgba(245,158,11,.3)"}`,borderRadius:50,padding:"2px 7px"}}>{b.paid?"💰 Paid":"⏳ Unpaid"}</span>
                </div>
                <div style={{fontSize:11,color:"#3a5878",display:"flex",gap:7,flexWrap:"wrap"}}>
                  <span style={{color:c.accent,fontWeight:700}}>{b.startTime}–{b.endTime} ({dLbl})</span>
                  <span style={{color:"#1a2e44"}}>·</span><span>{c.name}</span>
                  <span style={{color:"#1a2e44"}}>·</span><span>{dl?.top}, {dl?.bot}</span>
                  {b.phone&&<><span style={{color:"#1a2e44"}}>·</span><span>{b.phone}</span></>}
                  {b.discCode&&<><span style={{color:"#1a2e44"}}>·</span><span style={{color:"#22c55e"}}>🏷 {b.discCode} ({b.discPct}% off)</span></>}
                </div>
              </div>
              <div style={{textAlign:"right",flexShrink:0,marginRight:4}}>
                <div style={{fontSize:13,fontWeight:800,color:b.isSp?"#a78bfa":b.isPeak?"#f97316":"#22c55e"}}>MWK {fmt(Math.round(b.price))}</div>
                {b.discPct>0&&<div style={{fontSize:9,color:"#3a5878",textDecoration:"line-through"}}>MWK {fmt(b.origPrice)}</div>}
              </div>
            </div>
            {delId!==b.id&&(
              <div style={{display:"flex",gap:7,marginTop:10,flexWrap:"wrap"}}>
                {b.status==="pending"&&<AB c="#22c55e" onClick={()=>onUpdate(b.id,{status:"confirmed"})}>✓ Confirm</AB>}
                {b.status==="confirmed"&&<AB c="#4a6080" onClick={()=>onUpdate(b.id,{status:"pending"})}>↩ Unconfirm</AB>}
                {!b.paid&&b.status==="confirmed"&&<AB c="#f97316" onClick={()=>onUpdate(b.id,{paid:true,paidAt:new Date().toISOString()})}>💰 Mark Paid</AB>}
                {b.paid&&<AB c="#4a6080" onClick={()=>onUpdate(b.id,{paid:false,paidAt:null})}>↩ Unmark</AB>}
                {b.status!=="cancelled"&&<AB c="#ef4444" onClick={()=>onUpdate(b.id,{status:"cancelled"})}>✕ Cancel</AB>}
                <button onClick={()=>setDelId(b.id)} style={{...ghostSt,marginLeft:"auto",fontSize:13}}>🗑</button>
              </div>
            )}
            {delId===b.id&&(
              <div style={{display:"flex",gap:8,marginTop:10,alignItems:"center"}}>
                <span style={{fontSize:12,color:"#ef4444",flex:1}}>Delete permanently?</span>
                <AB c="#ef4444" onClick={()=>onDelete(b.id)}>Delete</AB>
                <button onClick={()=>setDelId(null)} style={ghostSt}>Cancel</button>
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}

// ─── BLOCKOUTS TAB ────────────────────────────────────────────────────────────
function BlockoutsTab({blockouts,onAdd,onRemove}) {
  const [f,setF]=useState({courtId:"",dateKey:DAYS[0].key,allDay:true,startTime:"",endTime:"",reason:""});
  const [err,setErr]=useState("");
  const SI={background:"#050810",border:"1.5px solid #0c1828",borderRadius:11,padding:"10px 13px",color:"#dce8f5",fontSize:13,width:"100%",cursor:"pointer",outline:"none"};
  function add(){
    if(!f.dateKey){setErr("Select a date");return;}
    if(!f.allDay&&(!f.startTime||!f.endTime)){setErr("Select start and end times");return;}
    onAdd({...f,courtId:f.courtId?Number(f.courtId):null});
    setF({courtId:"",dateKey:DAYS[0].key,allDay:true,startTime:"",endTime:"",reason:""});setErr("");
  }
  return(
    <div className="fu">
      <H2>Block-out Dates</H2>
      <div style={{background:"#060c16",border:"1px solid #0c1828",borderRadius:18,padding:"18px",marginBottom:18}}>
        <div style={{fontSize:11,fontWeight:800,letterSpacing:1,color:"#3a5878",textTransform:"uppercase",marginBottom:12}}>Add New Block-out</div>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:10}}>
          <div><SLbl t="Date" c="#2a4060"/>
            <select value={f.dateKey} onChange={e=>setF(p=>({...p,dateKey:e.target.value}))} style={SI}>
              {DAYS.slice(0,30).map(d=><option key={d.key} value={d.key}>{d.top} · {d.bot}</option>)}
            </select>
          </div>
          <div><SLbl t="Court" c="#2a4060"/>
            <select value={f.courtId} onChange={e=>setF(p=>({...p,courtId:e.target.value}))} style={SI}>
              <option value="">Both Courts</option>
              {COURTS.map(c=><option key={c.id} value={c.id}>{c.name}</option>)}
            </select>
          </div>
        </div>
        <label style={{display:"flex",alignItems:"center",gap:8,cursor:"pointer",fontSize:13,color:"#3a5878",fontWeight:600,marginBottom:10}}>
          <input type="checkbox" checked={f.allDay} onChange={e=>setF(p=>({...p,allDay:e.target.checked}))} style={{width:15,height:15,accentColor:"#f97316"}}/>All day
        </label>
        {!f.allDay&&(
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:10}}>
            <select value={f.startTime} onChange={e=>setF(p=>({...p,startTime:e.target.value}))} style={SI}>
              <option value="">From time</option>
              {getHours(f.dateKey).map(t=><option key={t} value={t}>{t}</option>)}
            </select>
            <select value={f.endTime} onChange={e=>setF(p=>({...p,endTime:e.target.value}))} style={SI}>
              <option value="">Until time</option>
              {getHours(f.dateKey).map(t=><option key={t} value={t}>{t}</option>)}
            </select>
          </div>
        )}
        <input placeholder="Reason (e.g. Maintenance)" value={f.reason} onChange={e=>setF(p=>({...p,reason:e.target.value}))}
          style={{...SI,cursor:"text",marginBottom:10}}/>
        {err&&<div style={{color:"#f87171",fontSize:12,marginBottom:8}}>{err}</div>}
        <button onClick={add} style={{padding:"10px 22px",borderRadius:11,border:"none",background:"linear-gradient(135deg,#f97316,#b45309)",color:"#fff",fontSize:13,fontWeight:800,cursor:"pointer"}}>Add Block-out</button>
      </div>
      {blockouts.length===0?<Empty t="No block-outs set"/>:(
        <div style={{display:"flex",flexDirection:"column",gap:8}}>
          {[...blockouts].sort((a,b)=>a.dateKey.localeCompare(b.dateKey)).map((bl,i)=>{
            const d=DAYS.find(d=>d.key===bl.dateKey);
            const c=bl.courtId?COURTS.find(c=>c.id===bl.courtId):null;
            return(
              <div key={bl.id} style={{background:"#060c16",border:"1px solid rgba(239,68,68,.2)",borderRadius:14,padding:"13px 15px",display:"flex",alignItems:"center",gap:11,animation:`fadeUp .3s ease ${i*.03}s both`}}>
                <div style={{width:38,height:38,borderRadius:11,background:"rgba(239,68,68,.12)",border:"1.5px solid rgba(239,68,68,.3)",display:"flex",alignItems:"center",justifyContent:"center",fontSize:15,flexShrink:0}}>🚫</div>
                <div style={{flex:1}}>
                  <div style={{fontSize:13,fontWeight:700,color:"#dce8f5",marginBottom:2}}>{d?.full||bl.dateKey}</div>
                  <div style={{fontSize:11,color:"#3a5878"}}>{c?c.name:"Both Courts"} · {bl.allDay?"All day":`${bl.startTime}–${bl.endTime}`}{bl.reason&&` · ${bl.reason}`}</div>
                </div>
                <button onClick={()=>onRemove(bl.id)} style={{padding:"5px 12px",borderRadius:9,border:"1.5px solid rgba(239,68,68,.3)",background:"rgba(239,68,68,.08)",color:"#ef4444",fontSize:11,fontWeight:700,cursor:"pointer"}}>Remove</button>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

// ─── WAITLIST TAB ─────────────────────────────────────────────────────────────
function WaitlistTab({waitlist,onRemove}) {
  return(
    <div className="fu">
      <H2>Waitlist</H2>
      <div style={{fontSize:13,color:"#3a5878",marginBottom:16}}>When a booking is cancelled, you'll get a notification to contact these people.</div>
      {waitlist.length===0?<Empty t="Nobody on the waitlist"/>:(
        <div style={{display:"flex",flexDirection:"column",gap:8}}>
          {waitlist.map((w,i)=>{
            const c=COURTS.find(c=>c.id===w.courtId);
            const d=DAYS.find(d=>d.key===w.dateKey);
            return(
              <div key={w.id} style={{background:"#060c16",border:"1px solid rgba(124,58,237,.25)",borderRadius:14,padding:"13px 15px",display:"flex",alignItems:"center",gap:11,animation:`fadeUp .3s ease ${i*.03}s both`}}>
                <div style={{width:38,height:38,borderRadius:11,background:"rgba(124,58,237,.12)",border:"1.5px solid rgba(167,139,250,.3)",display:"flex",alignItems:"center",justifyContent:"center",fontSize:15,flexShrink:0}}>⏳</div>
                <div style={{flex:1}}>
                  <div style={{fontSize:13,fontWeight:800,color:"#dce8f5",marginBottom:2}}>{w.name}</div>
                  <div style={{fontSize:11,color:"#3a5878"}}>{c?.name} · {d?.top}, {d?.bot} · {w.startTime} · {w.phone}</div>
                </div>
                <button onClick={()=>onRemove(w.id)} style={{...ghostSt}}>Remove</button>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

// ─── DISCOUNTS TAB ────────────────────────────────────────────────────────────
function DiscountsTab({codes,onSave}) {
  const DAYS_OF_WEEK=["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];
  const blank={code:"",label:"",discType:"pct",pct:"",fixedMWK:"",limitDay:"",limitTimeFrom:"",limitTimeTo:"",maxUses:"",usesType:"unlimited"};
  const [list,setList]=useState(codes);
  const [f,setF]=useState(blank);
  const [err,setErr]=useState("");
  const [exp,setExp]=useState(false); // expanded form
  useEffect(()=>setList(codes),[codes]);
  const SI={background:"#050810",border:"1.5px solid #0c1828",borderRadius:11,padding:"10px 13px",color:"#dce8f5",fontSize:13,width:"100%",outline:"none"};

  function add(){
    if(!f.code.trim()){setErr("Code name required");return;}
    if(f.discType==="pct"&&(!f.pct||Number(f.pct)<1||Number(f.pct)>100)){setErr("Enter a discount % between 1 and 100");return;}
    if(f.discType==="fixed"&&(!f.fixedMWK||Number(f.fixedMWK)<1)){setErr("Enter a fixed MWK amount");return;}
    if(list.find(c=>c.code===f.code.trim().toUpperCase())){setErr("That code already exists");return;}
    if(f.limitTimeFrom&&f.limitTimeTo&&f.limitTimeFrom>=f.limitTimeTo){setErr("Start time must be before end time");return;}
    const newCode={
      id:`c${Date.now()}`,
      code:f.code.trim().toUpperCase(),
      label:f.label||`${f.discType==="pct"?f.pct+"%":"MWK "+fmt(f.fixedMWK)} off`,
      discType:f.discType,
      pct:f.discType==="pct"?Number(f.pct):0,
      fixedMWK:f.discType==="fixed"?Number(f.fixedMWK):0,
      limitDay:f.limitDay||null,
      limitTimeFrom:f.limitTimeFrom||null,
      limitTimeTo:f.limitTimeTo||null,
      maxUses:f.usesType==="limited"?Number(f.maxUses)||1:null,
      uses:0,
      active:true,
      createdAt:new Date().toISOString(),
    };
    const u=[...list,newCode];
    setList(u);onSave(u);setF(blank);setErr("");setExp(false);
  }
  function toggle(id){const u=list.map(c=>c.id===id?{...c,active:!c.active}:c);setList(u);onSave(u);}
  function remove(id){const u=list.filter(c=>c.id!==id);setList(u);onSave(u);}

  function codeRestrictions(c){
    const parts=[];
    if(c.limitDay) parts.push(c.limitDay+"s only");
    if(c.limitTimeFrom&&c.limitTimeTo) parts.push(c.limitTimeFrom+"–"+c.limitTimeTo);
    if(c.maxUses) parts.push(`max ${c.maxUses} use${c.maxUses!==1?"s":""} · used ${c.uses||0}`);
    return parts.join(" · ");
  }

  const timeOpts=[];
  for(let h=5;h<24;h++){timeOpts.push(`${String(h).padStart(2,"0")}:00`);timeOpts.push(`${String(h).padStart(2,"0")}:30`);}
  timeOpts.push("00:00","00:30","01:00");

  return(
    <div className="fu">
      <H2>Discount Codes</H2>
      <div style={{background:"#060c16",border:"1px solid #0c1828",borderRadius:18,padding:"18px",marginBottom:18}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:14}}>
          <div style={{fontSize:11,fontWeight:800,letterSpacing:1,color:"#3a5878",textTransform:"uppercase"}}>Create New Code</div>
          <button onClick={()=>setExp(p=>!p)} style={{fontSize:11,fontWeight:700,color:"#06b6d4",background:"rgba(6,182,212,.1)",border:"1px solid rgba(6,182,212,.25)",borderRadius:50,padding:"4px 12px",cursor:"pointer"}}>{exp?"Simple ▲":"+ Restrictions ▼"}</button>
        </div>

        {/* Row 1: Code + Label */}
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:10}}>
          <div>
            <div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:5}}>Code Name *</div>
            <input placeholder="e.g. ACE20, FRIDAY" value={f.code} onChange={e=>setF(p=>({...p,code:e.target.value.toUpperCase()}))} style={SI}/>
          </div>
          <div>
            <div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:5}}>Label (shown to customer)</div>
            <input placeholder="e.g. Weekend Special" value={f.label} onChange={e=>setF(p=>({...p,label:e.target.value}))} style={SI}/>
          </div>
        </div>

        {/* Row 2: Discount type + value */}
        <div style={{marginBottom:10}}>
          <div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:8}}>Discount Type *</div>
          <div style={{display:"flex",gap:8,marginBottom:10}}>
            {[["pct","% Percentage off"],["fixed","MWK Fixed amount off"]].map(([v,l])=>(
              <button key={v} onClick={()=>setF(p=>({...p,discType:v}))} style={{flex:1,padding:"10px 14px",borderRadius:11,border:"1.5px solid",cursor:"pointer",
                borderColor:f.discType===v?"#06b6d4":"#0c1828",background:f.discType===v?"rgba(6,182,212,.14)":"#050810",
                color:f.discType===v?"#06b6d4":"#3a5878",fontSize:12,fontWeight:800,transition:"all .15s"}}>
                {l}
              </button>
            ))}
          </div>
          {f.discType==="pct"&&(
            <div style={{display:"flex",alignItems:"center",gap:10}}>
              <input type="number" min="1" max="100" placeholder="e.g. 20" value={f.pct} onChange={e=>setF(p=>({...p,pct:e.target.value}))} style={{...SI,width:120}}/>
              <span style={{color:"#3a5878",fontSize:14,fontWeight:700}}>% off the booking price</span>
            </div>
          )}
          {f.discType==="fixed"&&(
            <div style={{display:"flex",alignItems:"center",gap:10}}>
              <span style={{color:"#3a5878",fontSize:13,fontWeight:700,flexShrink:0}}>MWK</span>
              <input type="number" min="1000" placeholder="e.g. 10000" value={f.fixedMWK} onChange={e=>setF(p=>({...p,fixedMWK:e.target.value}))} style={{...SI,flex:1}}/>
              <span style={{color:"#3a5878",fontSize:13,fontWeight:700,flexShrink:0}}>off the booking price</span>
            </div>
          )}
        </div>

        {/* Expanded: Restrictions */}
        {exp&&(
          <div style={{background:"#080f1c",border:"1px solid #0c1828",borderRadius:14,padding:"14px",marginBottom:10}}>
            <div style={{fontSize:10,fontWeight:800,letterSpacing:1.5,color:"#4a6080",textTransform:"uppercase",marginBottom:12}}>🔒 Restrictions (optional)</div>

            {/* Day restriction */}
            <div style={{marginBottom:12}}>
              <div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:6}}>Valid on specific day only</div>
              <div style={{display:"flex",gap:6,flexWrap:"wrap"}}>
                <button onClick={()=>setF(p=>({...p,limitDay:""}))} style={{padding:"6px 12px",borderRadius:50,border:"1.5px solid",cursor:"pointer",fontSize:11,fontWeight:700,
                  borderColor:!f.limitDay?"#06b6d4":"#0c1828",background:!f.limitDay?"rgba(6,182,212,.14)":"#050810",color:!f.limitDay?"#06b6d4":"#3a5878"}}>Any day</button>
                {DAYS_OF_WEEK.map(d=>(
                  <button key={d} onClick={()=>setF(p=>({...p,limitDay:p.limitDay===d?"":d}))} style={{padding:"6px 12px",borderRadius:50,border:"1.5px solid",cursor:"pointer",fontSize:11,fontWeight:700,
                    borderColor:f.limitDay===d?"#f97316":"#0c1828",background:f.limitDay===d?"rgba(249,115,22,.14)":"#050810",color:f.limitDay===d?"#f97316":"#3a5878"}}>
                    {d.slice(0,3)}
                  </button>
                ))}
              </div>
            </div>

            {/* Time restriction */}
            <div style={{marginBottom:12}}>
              <div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:6}}>Valid for bookings starting between</div>
              <div style={{display:"flex",gap:10,alignItems:"center"}}>
                <select value={f.limitTimeFrom} onChange={e=>setF(p=>({...p,limitTimeFrom:e.target.value}))} style={{...SI,flex:1,cursor:"pointer"}}>
                  <option value="">Any time</option>
                  {timeOpts.map(t=><option key={t} value={t}>{t}</option>)}
                </select>
                <span style={{color:"#3a5878",fontWeight:700,flexShrink:0}}>and</span>
                <select value={f.limitTimeTo} onChange={e=>setF(p=>({...p,limitTimeTo:e.target.value}))} style={{...SI,flex:1,cursor:"pointer"}}>
                  <option value="">Any time</option>
                  {timeOpts.map(t=><option key={t} value={t}>{t}</option>)}
                </select>
              </div>
            </div>

            {/* Max uses */}
            <div>
              <div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:6}}>Usage limit</div>
              <div style={{display:"flex",gap:8,marginBottom:8}}>
                {[["unlimited","Unlimited"],["limited","Limit uses"]].map(([v,l])=>(
                  <button key={v} onClick={()=>setF(p=>({...p,usesType:v}))} style={{padding:"7px 16px",borderRadius:50,border:"1.5px solid",cursor:"pointer",fontSize:11,fontWeight:700,
                    borderColor:f.usesType===v?"#a78bfa":"#0c1828",background:f.usesType===v?"rgba(167,139,250,.14)":"#050810",color:f.usesType===v?"#a78bfa":"#3a5878"}}>{l}</button>
                ))}
              </div>
              {f.usesType==="limited"&&(
                <div style={{display:"flex",alignItems:"center",gap:10}}>
                  <input type="number" min="1" placeholder="e.g. 50" value={f.maxUses} onChange={e=>setF(p=>({...p,maxUses:e.target.value}))} style={{...SI,width:100}}/>
                  <span style={{color:"#3a5878",fontSize:13}}>total uses allowed</span>
                </div>
              )}
            </div>
          </div>
        )}

        {err&&<div style={{color:"#f87171",fontSize:12,marginBottom:10}}>{err}</div>}
        <button onClick={add} style={{padding:"11px 26px",borderRadius:11,border:"none",background:"linear-gradient(135deg,#22c55e,#15803d)",color:"#fff",fontSize:13,fontWeight:800,cursor:"pointer",boxShadow:"0 4px 16px #22c55e40"}}>Create Code</button>
      </div>

      {list.length===0?<Empty t="No codes yet"/>:(
        <div style={{display:"flex",flexDirection:"column",gap:8}}>
          {list.map((c,i)=>{
            const exhausted=c.maxUses&&(c.uses||0)>=c.maxUses;
            const statusColor=c.active&&!exhausted?"#22c55e":"#ef4444";
            const statusLabel=exhausted?"USED UP":c.active?"ACTIVE":"DISABLED";
            const restrictions=codeRestrictions(c);
            const discLabel=c.discType==="fixed"?`MWK ${fmt(c.fixedMWK)} off`:`${c.pct}% off`;
            return(
              <div key={c.id} style={{background:"#060c16",border:`1px solid ${c.active&&!exhausted?"rgba(34,197,94,.2)":"#0c1828"}`,borderRadius:14,padding:"14px 16px",opacity:c.active&&!exhausted?1:.55,animation:`fadeUp .3s ease ${i*.03}s both`}}>
                <div style={{display:"flex",alignItems:"flex-start",gap:11}}>
                  <div style={{width:38,height:38,borderRadius:11,background:c.active&&!exhausted?"rgba(34,197,94,.12)":"#0a1220",border:`1.5px solid ${c.active&&!exhausted?"rgba(34,197,94,.3)":"#0c1828"}`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:15,flexShrink:0}}>🏷</div>
                  <div style={{flex:1,minWidth:0}}>
                    <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:3,flexWrap:"wrap"}}>
                      <span style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:18,letterSpacing:2,color:statusColor}}>{c.code}</span>
                      <span style={{fontSize:9,fontWeight:800,color:statusColor,background:`${statusColor}18`,border:`1px solid ${statusColor}40`,borderRadius:50,padding:"2px 7px"}}>{statusLabel}</span>
                      <span style={{fontSize:11,fontWeight:800,color:"#dce8f5"}}>{discLabel}</span>
                    </div>
                    <div style={{fontSize:11,color:"#4a6080",marginBottom:restrictions?4:0}}>{c.label}</div>
                    {restrictions&&(
                      <div style={{display:"flex",gap:6,flexWrap:"wrap"}}>
                        {c.limitDay&&<span style={{fontSize:9,fontWeight:700,color:"#f97316",background:"rgba(249,115,22,.12)",border:"1px solid rgba(249,115,22,.3)",borderRadius:50,padding:"2px 8px"}}>📅 {c.limitDay}s only</span>}
                        {c.limitTimeFrom&&c.limitTimeTo&&<span style={{fontSize:9,fontWeight:700,color:"#06b6d4",background:"rgba(6,182,212,.12)",border:"1px solid rgba(6,182,212,.3)",borderRadius:50,padding:"2px 8px"}}>⏰ {c.limitTimeFrom}–{c.limitTimeTo}</span>}
                        {c.maxUses&&<span style={{fontSize:9,fontWeight:700,color:"#a78bfa",background:"rgba(167,139,250,.12)",border:"1px solid rgba(167,139,250,.3)",borderRadius:50,padding:"2px 8px"}}>🔢 {c.uses||0}/{c.maxUses} uses</span>}
                      </div>
                    )}
                  </div>
                  <div style={{display:"flex",gap:7,flexShrink:0}}>
                    <button onClick={()=>toggle(c.id)} style={ghostSt}>{c.active?"Disable":"Enable"}</button>
                    <button onClick={()=>remove(c.id)} style={{...ghostSt,color:"#ef4444",borderColor:"rgba(239,68,68,.3)"}}>Delete</button>
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

// ─── REPORTS TAB ─────────────────────────────────────────────────────────────
function ReportsTab({bookings}) {
  const allIso=[...new Set([...DAYS.map(d=>d.iso),...bookings.map(b=>b.dateKey.slice(0,7))])].sort().reverse();
  const [month,setMonth]=useState(allIso[0]||DAYS[0].iso);
  const [busy,setBusy]=useState(false);

  const mBks=bookings.filter(b=>b.dateKey.startsWith(month));
  const mRev=mBks.reduce((s,b)=>s+(b.price||0),0);
  const mPaid=mBks.filter(b=>b.paid).reduce((s,b)=>s+(b.price||0),0);
  const mDisc=mBks.reduce((s,b)=>s+((b.origPrice||b.price||0)-(b.price||0)),0);
  const pkBks=mBks.filter(b=>b.isPeak&&!b.isSp);
  const offBks=mBks.filter(b=>!b.isPeak&&!b.isSp);
  const spBks=mBks.filter(b=>b.isSp);
  const days=[...new Set(mBks.map(b=>b.dateKey))].sort();
  const mLabel=new Date(month+"-01").toLocaleDateString("en-GB",{month:"long",year:"numeric"});

  async function doExport(){
    setBusy(true);
    try {
      const XLSX=await getXLSX();
      const rows=mBks.map(b=>({
        Ref:b.ref||"",Name:b.name,Phone:b.phone||"",Email:b.email||"",
        Court:COURTS.find(c=>c.id===b.courtId)?.name||"",Date:b.dateKey,
        Start:b.startTime,End:b.endTime,
        Duration:b.dur===DUR_1H?"1h":b.dur===DUR_1H5?"1.5h":"2h",
        Type:b.isSp?"Evening Special":b.isPeak?"Peak":"Off-Peak",
        "Original Price":b.origPrice||b.price,"Discount Code":b.discCode||"",
        "Discount %":b.discPct||0,"Final Price":b.price,
        Status:b.status,Paid:b.paid?"Yes":"No","Paid At":b.paidAt||"","Booked At":b.createdAt,
      }));
      const summary=[
        {Metric:"Month",Value:mLabel},{Metric:"Total Bookings",Value:mBks.length},
        {Metric:"Confirmed",Value:mBks.filter(b=>b.status==="confirmed").length},
        {Metric:"Cancelled",Value:mBks.filter(b=>b.status==="cancelled").length},
        {Metric:"Revenue Due",Value:mRev},{Metric:"Cash Collected",Value:mPaid},
        {Metric:"Outstanding",Value:mRev-mPaid},{Metric:"Discounts Given",Value:mDisc},
        {Metric:"Peak Sessions",Value:pkBks.length},{Metric:"Off-Peak Sessions",Value:offBks.length},
        {Metric:"Evening Specials",Value:spBks.length},
        {Metric:"Court 1 Bookings",Value:mBks.filter(b=>b.courtId===1).length},
        {Metric:"Court 2 Bookings",Value:mBks.filter(b=>b.courtId===2).length},
      ];
      const wb=XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows),"Bookings");
      XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(summary),"Summary");
      XLSX.writeFile(wb,`ACE-Padel-${month}.xlsx`);
    } catch(e){ alert("Export failed: "+e.message); }
    finally{ setBusy(false); }
  }

  return(
    <div className="fu">
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:18,flexWrap:"wrap",gap:10}}>
        <H2>Monthly Reports</H2>
        <div style={{display:"flex",gap:10,alignItems:"center"}}>
          <select value={month} onChange={e=>setMonth(e.target.value)} style={{background:"#060c16",border:"1.5px solid #0c1828",borderRadius:11,padding:"9px 14px",color:"#dce8f5",fontSize:13,cursor:"pointer",outline:"none"}}>
            {allIso.map(m=><option key={m} value={m}>{new Date(m+"-01").toLocaleDateString("en-GB",{month:"long",year:"numeric"})}</option>)}
          </select>
          <button onClick={doExport} disabled={busy} style={{padding:"9px 18px",borderRadius:11,border:"none",background:busy?"#0a1525":"linear-gradient(135deg,#22c55e,#15803d)",color:"#fff",fontSize:12,fontWeight:800,cursor:busy?"not-allowed":"pointer",boxShadow:busy?"none":"0 4px 16px #22c55e40"}}>
            {busy?"⏳ Exporting...":"📥 Export Excel"}
          </button>
        </div>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:11,marginBottom:20}}>
        {[{l:"Total Bookings",v:mBks.length,c:"#f97316"},{l:"Confirmed",v:mBks.filter(b=>b.status==="confirmed").length,c:"#22c55e"},{l:"Cancelled",v:mBks.filter(b=>b.status==="cancelled").length,c:"#ef4444"},
          {l:"Revenue Due",v:`MWK ${fmt(Math.round(mRev))}`,c:"#06b6d4"},{l:"Cash Collected",v:`MWK ${fmt(Math.round(mPaid))}`,c:"#22c55e"},{l:"Discounts Given",v:`MWK ${fmt(Math.round(mDisc))}`,c:"#a78bfa"}]
          .map(s=><StatCard key={s.l} l={s.l} v={s.v} c={s.c}/>)}
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:11,marginBottom:20}}>
        {[{l:"Peak Sessions",v:pkBks.length,r:pkBks.reduce((s,b)=>s+b.price,0),c:"#f97316"},
          {l:"Off-Peak Sessions",v:offBks.length,r:offBks.reduce((s,b)=>s+b.price,0),c:"#7dd3fc"},
          {l:"Evening Specials",v:spBks.length,r:spBks.reduce((s,b)=>s+b.price,0),c:"#a78bfa"},
          {l:"Unpaid Confirmed",v:mBks.filter(b=>!b.paid&&b.status!=="cancelled").length,r:mRev-mPaid,c:"#f59e0b"}]
          .map(s=>(
            <div key={s.l} style={{background:"#060c16",border:"1px solid #0c1828",borderRadius:16,padding:"16px 18px",display:"flex",justifyContent:"space-between",alignItems:"center"}}>
              <div>
                <div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:28,color:s.c,lineHeight:1}}>{s.v}</div>
                <div style={{fontSize:10,color:"#3a5878",marginTop:4,fontWeight:700,letterSpacing:.5,textTransform:"uppercase"}}>{s.l}</div>
              </div>
              <div style={{textAlign:"right"}}>
                <div style={{fontSize:12,fontWeight:800,color:"#dce8f5"}}>MWK {fmt(Math.round(s.r))}</div>
                <div style={{fontSize:9,color:"#2a4060",marginTop:2}}>revenue</div>
              </div>
            </div>
          ))}
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:11,marginBottom:20}}>
        {COURTS.map(c=>{
          const cb=mBks.filter(b=>b.courtId===c.id);
          return(
            <div key={c.id} style={{background:"#060c16",border:`1px solid ${c.accent}25`,borderRadius:16,padding:"16px 18px"}}>
              <div style={{display:"inline-flex",alignItems:"center",gap:7,background:`${c.accent}18`,border:`1px solid ${c.accent}35`,borderRadius:50,padding:"3px 10px",marginBottom:10}}>
                <div style={{width:6,height:6,borderRadius:"50%",background:c.accent}}/>
                <span style={{fontSize:10,fontWeight:800,letterSpacing:1,color:c.accent,textTransform:"uppercase"}}>{c.name}</span>
              </div>
              <div style={{display:"flex",gap:18}}>
                <div><div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:24,color:c.accent,lineHeight:1}}>{cb.length}</div><div style={{fontSize:9,color:"#2a4060",fontWeight:700,letterSpacing:.5,textTransform:"uppercase",marginTop:1}}>Bookings</div></div>
                <div><div style={{fontSize:13,fontWeight:800,color:"#dce8f5"}}>MWK {fmt(Math.round(cb.reduce((s,b)=>s+b.price,0)))}</div><div style={{fontSize:9,color:"#2a4060",fontWeight:700,letterSpacing:.5,textTransform:"uppercase",marginTop:1}}>Revenue</div></div>
              </div>
            </div>
          );
        })}
      </div>
      {days.length>0&&(
        <div style={{background:"#060c16",border:"1px solid #0c1828",borderRadius:16,padding:"18px 20px"}}>
          <div style={{fontSize:11,fontWeight:800,letterSpacing:1,color:"#3a5878",textTransform:"uppercase",marginBottom:14}}>Daily Breakdown · {mLabel}</div>
          <div style={{display:"flex",flexDirection:"column",gap:6}}>
            {days.map(dk=>{
              const db=mBks.filter(b=>b.dateKey===dk);
              const dr=db.reduce((s,b)=>s+b.price,0);
              const dp=db.filter(b=>b.paid).reduce((s,b)=>s+b.price,0);
              const lbl=new Date(dk).toLocaleDateString("en-GB",{weekday:"short",day:"numeric",month:"short"});
              return(
                <div key={dk} style={{display:"flex",alignItems:"center",gap:12,padding:"9px 12px",background:"#080f1c",borderRadius:11}}>
                  <div style={{width:88,fontSize:12,fontWeight:700,color:"#dce8f5",flexShrink:0}}>{lbl}</div>
                  <div style={{fontSize:11,color:"#3a5878",width:58,flexShrink:0}}>{db.length} bk{db.length!==1?"s":""}</div>
                  <div style={{flex:1,height:5,background:"#0c1828",borderRadius:3,overflow:"hidden"}}>
                    <div style={{height:"100%",background:"linear-gradient(90deg,#f97316,#06b6d4)",borderRadius:3,width:`${Math.min(100,dr>0?(dp/dr)*100:0)}%`}}/>
                  </div>
                  <div style={{textAlign:"right",flexShrink:0,minWidth:110}}>
                    <div style={{fontSize:12,fontWeight:800,color:"#dce8f5"}}>MWK {fmt(Math.round(dr))}</div>
                    <div style={{fontSize:9,color:dp<dr?"#f59e0b":"#22c55e",fontWeight:700}}>{dp<dr?`MWK ${fmt(Math.round(dr-dp))} unpaid`:"All paid"}</div>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
}

// ─── SETTINGS TAB ────────────────────────────────────────────────────────────
function SettingsTab({settings, onSave}) {
  const s = settings || {};
  const currentPrices = getPrices(settings);

  const [specialsOn, setSpecialsOn] = useState(s.specialsEnabled !== false);
  const [note,       setNote]       = useState(s.adminNote || "");
  const [saved,      setSaved]      = useState(false);
  const [priceErr,   setPriceErr]   = useState("");

  // Editable price fields — stored as strings for input binding
  const [offPeak,  setOffPeak]  = useState(String(currentPrices.offPeak));
  const [peak,     setPeak]     = useState(String(currentPrices.peak));
  const [twoHour,  setTwoHour]  = useState(String(currentPrices.twoHour));
  const [special,  setSpecial]  = useState(String(currentPrices.special));

  // Reset to current settings if parent settings change
  useEffect(()=>{
    const P = getPrices(settings);
    setOffPeak(String(P.offPeak)); setPeak(String(P.peak));
    setTwoHour(String(P.twoHour)); setSpecial(String(P.special));
    setSpecialsOn(settings?.specialsEnabled !== false);
    setNote(settings?.adminNote || "");
  },[]);

  function validatePrices() {
    const vals = {offPeak:Number(offPeak),peak:Number(peak),twoHour:Number(twoHour),special:Number(special)};
    for(const [k,v] of Object.entries(vals)){
      if(isNaN(v)||v<1000){setPriceErr(`${k} must be at least MWK 1,000`);return null;}
    }
    setPriceErr("");
    return vals;
  }

  function save() {
    const newPrices = validatePrices();
    if(!newPrices) return;
    onSave({specialsEnabled:specialsOn, adminNote:note, prices:newPrices});
    setSaved(true);
    setTimeout(()=>setSaved(false), 2500);
  }

  const Toggle = ({on, onToggle, label, desc, color="#22c55e"}) => (
    <div style={{background:"#060c16",border:"1px solid #0c1828",borderRadius:16,padding:"16px 18px",display:"flex",alignItems:"center",gap:16}}>
      <div style={{flex:1}}>
        <div style={{fontSize:14,fontWeight:700,color:"#dce8f5",marginBottom:3}}>{label}</div>
        <div style={{fontSize:12,color:"#3a5878"}}>{desc}</div>
      </div>
      <button onClick={onToggle} style={{width:50,height:26,borderRadius:50,border:"none",cursor:"pointer",background:on?`linear-gradient(135deg,${color},${color}cc)`:"#0a1525",position:"relative",transition:"background .2s",flexShrink:0,boxShadow:on?`0 0 14px ${color}50`:"none"}}>
        <div style={{width:18,height:18,borderRadius:"50%",background:"#fff",position:"absolute",top:4,transition:"left .2s",left:on?28:4}}/>
      </button>
    </div>
  );

  const PriceInput = ({label, desc, value, onChange, color="#06b6d4"}) => (
    <div style={{background:"#060c16",border:`1px solid ${color}22`,borderRadius:16,padding:"16px 18px"}}>
      <div style={{fontSize:10,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:4}}>{label}</div>
      <div style={{fontSize:11,color:"#3a5878",marginBottom:10}}>{desc}</div>
      <div style={{display:"flex",alignItems:"center",gap:10}}>
        <span style={{fontSize:13,fontWeight:700,color:"#4a6080",flexShrink:0}}>MWK</span>
        <input
          type="number" min="1000" step="1000"
          value={value}
          onChange={e=>onChange(e.target.value)}
          style={{flex:1,background:"#080f1c",border:`1.5px solid ${color}44`,borderRadius:11,padding:"11px 14px",color:"#dce8f5",fontSize:16,fontWeight:800,outline:"none",textAlign:"right"}}
        />
      </div>
      <div style={{marginTop:6,fontSize:11,color:color,fontWeight:700}}>
        Current: MWK {fmt(Number(value)||0)}
      </div>
    </div>
  );

  return(
    <div className="fu">
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:20}}>
        <H2>Settings</H2>
        <button onClick={save} style={{
          padding:"11px 26px",borderRadius:12,border:"none",cursor:"pointer",
          background:saved?"linear-gradient(135deg,#22c55e,#15803d)":"linear-gradient(135deg,#f97316,#b45309)",
          color:"#fff",fontSize:13,fontWeight:900,
          boxShadow:saved?"0 6px 20px #22c55e40":"0 6px 20px #f9731440",
          transition:"all .3s",
        }}>{saved?"✓ Saved!":"Save All Settings"}</button>
      </div>

      {/* ── PRICING ── */}
      <div style={{marginBottom:28}}>
        <div style={{fontSize:11,fontWeight:800,letterSpacing:1,color:"#3a5878",textTransform:"uppercase",marginBottom:14}}>💰 Pricing Rates</div>

        <div style={{background:"rgba(249,115,22,.06)",border:"1px solid rgba(249,115,22,.2)",borderRadius:12,padding:"10px 14px",marginBottom:14,fontSize:12,color:"#f97316"}}>
          Changes take effect immediately for all new bookings. Existing bookings keep their original price.
        </div>

        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(240px,1fr))",gap:12}}>
          <PriceInput
            label="Off-Peak · 1 Hour"
            desc="05:00 – 16:00 on any day"
            value={offPeak} onChange={setOffPeak}
            color="#7dd3fc"
          />
          <PriceInput
            label="Peak · 1 Hour"
            desc="16:00 – Close on any day"
            value={peak} onChange={setPeak}
            color="#f97316"
          />
          <PriceInput
            label="2 Hour Session (flat)"
            desc="Fixed rate regardless of peak/off-peak"
            value={twoHour} onChange={setTwoHour}
            color="#06b6d4"
          />
          <PriceInput
            label="1.5h Evening Special"
            desc="Wed & Thu 20:00–21:30 flat rate"
            value={special} onChange={setSpecial}
            color="#a78bfa"
          />
        </div>

        {priceErr&&(
          <div style={{marginTop:10,padding:"10px 14px",background:"rgba(239,68,68,.1)",border:"1px solid rgba(239,68,68,.3)",borderRadius:11,fontSize:12,color:"#f87171",fontWeight:700}}>
            ⚠ {priceErr}
          </div>
        )}

        {/* Preview what customers will see */}
        <div style={{marginTop:14,background:"#080f1c",border:"1px solid #0c1828",borderRadius:14,padding:"14px 16px"}}>
          <div style={{fontSize:10,fontWeight:800,letterSpacing:1.5,color:"#2a4060",textTransform:"uppercase",marginBottom:10}}>Preview — what customers see</div>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"8px 20px"}}>
            {[
              ["Off-Peak 1h",`MWK ${fmt(Number(offPeak)||0)}`,"#7dd3fc"],
              ["Peak 1h",`MWK ${fmt(Number(peak)||0)}`,"#f97316"],
              ["2 Hours",`MWK ${fmt(Number(twoHour)||0)} flat`,"#06b6d4"],
              ["1.5h Special",`MWK ${fmt(Number(special)||0)} flat`,"#a78bfa"],
            ].map(([k,v,color])=>(
              <div key={k} style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"8px 0",borderBottom:"1px solid #0c1828"}}>
                <span style={{fontSize:12,color:"#4a6080"}}>{k}</span>
                <span style={{fontSize:13,fontWeight:800,color}}>{v}</span>
              </div>
            ))}
          </div>
        </div>
      </div>

      {/* ── EVENING SPECIAL TOGGLE ── */}
      <div style={{marginBottom:28}}>
        <div style={{fontSize:11,fontWeight:800,letterSpacing:1,color:"#3a5878",textTransform:"uppercase",marginBottom:10}}>✨ Evening Special</div>
        <Toggle
          on={specialsOn} onToggle={()=>setSpecialsOn(p=>!p)}
          label="Wednesday & Thursday 1.5h Special"
          desc={specialsOn?"ACTIVE — visible to customers on Wed & Thu at 20:00":"OFF — hidden from customers entirely"}
          color="#a78bfa"
        />
        {!specialsOn&&<div style={{marginTop:8,padding:"10px 14px",background:"rgba(239,68,68,.07)",border:"1px solid rgba(239,68,68,.2)",borderRadius:11,fontSize:12,color:"#f87171"}}>Evening Special is disabled. Customers see 1h and 2h only on all days.</div>}
        {specialsOn&&<div style={{marginTop:8,padding:"10px 14px",background:"rgba(167,139,250,.07)",border:"1px solid rgba(167,139,250,.2)",borderRadius:11,fontSize:12,color:"#a78bfa"}}>Evening Special is live — Wed & Thu 20:00 slot only.</div>}
      </div>

      {/* ── INTERNAL NOTE ── */}
      <div style={{marginBottom:20}}>
        <div style={{fontSize:11,fontWeight:800,letterSpacing:1,color:"#3a5878",textTransform:"uppercase",marginBottom:10}}>📝 Internal Staff Note</div>
        <textarea value={note} onChange={e=>setNote(e.target.value)} placeholder="Staff note (e.g. Court 1 closed Monday for maintenance)"
          style={{width:"100%",background:"#060c16",border:"1.5px solid #0c1828",borderRadius:14,padding:"13px 16px",color:"#dce8f5",fontSize:13,resize:"vertical",minHeight:80,outline:"none",lineHeight:1.6,boxSizing:"border-box"}}/>
      </div>

      <button onClick={save} style={{
        width:"100%",padding:"15px",borderRadius:14,border:"none",cursor:"pointer",
        background:saved?"linear-gradient(135deg,#22c55e,#15803d)":"linear-gradient(135deg,#f97316,#b45309)",
        color:"#fff",fontSize:15,fontWeight:900,
        boxShadow:saved?"0 8px 28px #22c55e40":"0 8px 28px #f9731440",
        transition:"all .3s",
      }}>{saved?"✓ All Settings Saved!":"Save Settings"}</button>
    </div>
  );
}

// ─── NOTIFS TAB ───────────────────────────────────────────────────────────────
function NotifsTab({notifications,bookings,onMarkRead,onClear}) {
  return(
    <div className="fu">
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:16}}>
        <H2>Notifications</H2>
        {notifications.some(n=>!n.read)&&<button onClick={onClear} style={ghostSt}>Mark all read</button>}
      </div>
      {notifications.length===0?<Empty t="No notifications"/>:(
        <div style={{display:"flex",flexDirection:"column",gap:8}}>
          {notifications.map((n,i)=>{
            const bk=bookings.find(b=>b.id===n.bookingId);
            const c=bk?COURTS.find(c=>c.id===bk.courtId):null;
            return(
              <div key={n.id} onClick={()=>onMarkRead(n.id)} style={{background:n.read?"#060c16":"#080e1c",border:`1px solid ${n.read?"#0c1828":"#1a3050"}`,borderRadius:14,padding:"12px 15px",display:"flex",alignItems:"flex-start",gap:11,cursor:"pointer",animation:`fadeUp .3s ease ${i*.03}s both`}}>
                <div style={{width:36,height:36,borderRadius:10,flexShrink:0,background:n.read?"#0a1220":c?`${c.accent}18`:"rgba(249,115,22,.14)",border:`1.5px solid ${n.read?"#0c1828":c?`${c.accent}40`:"rgba(249,115,22,.3)"}`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:15}}>
                  {n.type==="new"?"📩":"📋"}
                </div>
                <div style={{flex:1}}>
                  <div style={{fontSize:12,fontWeight:700,color:n.read?"#4a6080":"#dce8f5",marginBottom:2}}>{n.msg}</div>
                  <div style={{fontSize:10,color:"#2a4060"}}>{new Date(n.time).toLocaleString("en-GB",{day:"numeric",month:"short",hour:"2-digit",minute:"2-digit"})}</div>
                </div>
                {!n.read&&<div style={{width:7,height:7,borderRadius:"50%",background:"#f97316",flexShrink:0,marginTop:4,boxShadow:"0 0 8px #f9731680"}}/>}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
// SHARED UI PRIMITIVES
// ═══════════════════════════════════════════════════════════════════════════════
function Overlay({onClose,children}) {
  return(
    <div onClick={e=>e.target===e.currentTarget&&onClose()} style={{position:"fixed",inset:0,zIndex:300,background:"rgba(2,5,12,.88)",backdropFilter:"blur(16px)",display:"flex",alignItems:"flex-end",justifyContent:"center"}}>
      <div style={{width:"100%",maxWidth:520,background:"#060c16",border:"1px solid #0c1828",borderRadius:"26px 26px 0 0",padding:"30px 26px 50px",animation:"slideUp .3s cubic-bezier(.34,1.1,.64,1)",maxHeight:"90vh",overflowY:"auto"}}>
        {children}
      </div>
    </div>
  );
}
function Btn({bg,glow,onClick,disabled,children}) {
  return(<button onClick={onClick} disabled={disabled} style={{width:"100%",padding:"15px",borderRadius:14,border:"none",cursor:disabled?"not-allowed":"pointer",background:disabled?"#0a1525":bg,color:"#fff",fontSize:15,fontWeight:900,boxShadow:disabled?"none":`0 8px 28px ${glow}`,transition:"all .2s",marginBottom:0}}>{children}</button>);
}
function GhostBtn({onClick,children}) {
  return(<button onClick={onClick} style={{width:"100%",padding:"11px",borderRadius:13,border:"1.5px solid #0c1828",background:"transparent",color:"#3a5878",fontSize:13,fontWeight:700,cursor:"pointer",marginTop:10}}>{children}</button>);
}
function AB({c,onClick,children}) {
  return(<button onClick={onClick} style={{padding:"7px 14px",borderRadius:10,border:`1.5px solid ${c}55`,background:`${c}18`,color:c,fontSize:11,fontWeight:800,cursor:"pointer"}}>{children}</button>);
}
const ghostSt={padding:"7px 12px",borderRadius:10,border:"1.5px solid #1a2e44",background:"transparent",color:"#4a6080",fontSize:11,fontWeight:700,cursor:"pointer"};

function Logo({admin}) {
  return(
    <div style={{display:"flex",alignItems:"center",gap:12}}>
      <div style={{width:44,height:44,borderRadius:14,flexShrink:0,background:"linear-gradient(135deg,#f97316,#b91c1c)",display:"flex",alignItems:"center",justifyContent:"center",boxShadow:"0 0 26px #f9731644"}}>
        <svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="#fff" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round">
          <ellipse cx="12" cy="12" rx="10" ry="10"/>
          <path d="M5 12 Q12 4 19 12 Q12 20 5 12"/>
        </svg>
      </div>
      <div>
        <div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:26,letterSpacing:4,color:"#fff",lineHeight:1}}>ACE</div>
        <div style={{fontSize:9,color:"#3a5878",letterSpacing:2,fontWeight:700,textTransform:"uppercase"}}>{admin?"Admin Portal":"Padel Club"}</div>
      </div>
    </div>
  );
}
function PricingBanner({prices}) {
  const P = prices || {offPeak:PRICE_OFF_PEAK, peak:PRICE_PEAK};
  return(
    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12,marginBottom:20,background:"linear-gradient(135deg,#080e1a,#06101e)",border:"1px solid #0c1e30",borderRadius:18,padding:"16px 20px",position:"relative",overflow:"hidden"}}>
      <div style={{position:"absolute",top:-30,right:-30,width:160,height:160,background:"radial-gradient(circle,#f9731610 0%,transparent 70%)",pointerEvents:"none"}}/>
      {[{icon:"🌅",top:"Off-Peak",val:`MWK ${fmt(P.offPeak)}`,sub:"/hr",time:"05:00 – 16:00",c:"#7dd3fc",tc:"#4a7090"},{icon:"🌙",top:"Peak Hours",val:`MWK ${fmt(P.peak)}`,sub:"/hr",time:"16:00 – Close",c:"#f97316",tc:"#7a4020"}].map(x=>(
        <div key={x.top} style={{display:"flex",alignItems:"center",gap:12}}>
          <div style={{width:42,height:42,borderRadius:12,flexShrink:0,background:`${x.c}10`,border:`1px solid ${x.c}22`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:18}}>{x.icon}</div>
          <div>
            <div style={{fontSize:9,fontWeight:800,letterSpacing:1.5,color:x.tc,textTransform:"uppercase",marginBottom:3}}>{x.top}</div>
            <div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:24,color:x.c,lineHeight:1}}>{x.val}<span style={{fontSize:11,color:x.tc}}>{x.sub}</span></div>
            <div style={{fontSize:10,color:x.tc,marginTop:2}}>{x.time}</div>
          </div>
        </div>
      ))}
    </div>
  );
}
function SpecialBanner({prices}) {
  const P = prices || {special:PRICE_1H5};
  return(
    <div style={{marginBottom:20,borderRadius:16,padding:"13px 16px",background:"linear-gradient(135deg,#2d1060,#1a0840,#0a1030)",border:"1px solid #7c3aed55",position:"relative",overflow:"hidden"}}>
      <div style={{position:"absolute",inset:0,background:"linear-gradient(90deg,transparent,rgba(124,58,237,.07),transparent)",backgroundSize:"200% auto",animation:"shimmer 3s linear infinite",pointerEvents:"none"}}/>
      <div style={{display:"flex",alignItems:"center",gap:12,flexWrap:"wrap"}}>
        <div style={{width:40,height:40,borderRadius:12,flexShrink:0,background:"rgba(124,58,237,.28)",border:"1px solid rgba(167,139,250,.38)",display:"flex",alignItems:"center",justifyContent:"center",fontSize:18}}>✨</div>
        <div style={{flex:1}}>
          <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:2,flexWrap:"wrap"}}>
            <span style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:16,letterSpacing:2,color:"#c4b5fd"}}>EVENING SPECIAL</span>
            <span style={{fontSize:9,fontWeight:800,color:"#a78bfa",background:"rgba(167,139,250,.15)",border:"1px solid rgba(167,139,250,.3)",borderRadius:50,padding:"2px 8px"}}>WED &amp; THU ONLY</span>
          </div>
          <div style={{fontSize:12,color:"#8b7aaa"}}>1.5h · <span style={{color:"#c4b5fd",fontWeight:700}}>20:00–21:30</span></div>
        </div>
        <div style={{textAlign:"right",flexShrink:0}}>
          <div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:26,color:"#a78bfa",lineHeight:1}}>MWK {fmt(P.special)}</div>
          <div style={{fontSize:9,color:"#6b5a8a",fontWeight:700}}>FLAT RATE</div>
        </div>
      </div>
    </div>
  );
}
function Sec({icon,label,children}){return(<div style={{marginBottom:24}}><div style={{display:"flex",alignItems:"center",gap:8,marginBottom:13}}><span style={{fontSize:14}}>{icon}</span><span style={{fontSize:10,fontWeight:800,letterSpacing:2,color:"#2a4060",textTransform:"uppercase"}}>{label}</span></div>{children}</div>);}
function SLbl({t,c}){return(<div style={{fontSize:9,fontWeight:800,letterSpacing:1.8,color:c,textTransform:"uppercase",marginBottom:7,paddingLeft:2}}>{t}</div>);}
function Tag({c,children}){return(<div style={{fontSize:8,color:c,fontWeight:800,marginTop:2,letterSpacing:.5}}>{children}</div>);}
function Pill({color,children}){return(<div style={{display:"flex",alignItems:"center",gap:7,fontSize:12,fontWeight:700,color,background:`${color}18`,border:`1px solid ${color}40`,borderRadius:20,padding:"5px 12px"}}><span style={{width:6,height:6,borderRadius:"50%",background:color,display:"inline-block",animation:"pulse 2s infinite"}}/>{children}</div>);}
function MStat({v,l,c}){return(<div><div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:24,color:c,lineHeight:1}}>{v}</div><div style={{fontSize:9,color:"#2a4060",fontWeight:700,letterSpacing:.5,textTransform:"uppercase",marginTop:1}}>{l}</div></div>);}
function StatCard({l,v,c}){return(<div style={{background:"#060c16",border:"1px solid #0c1828",borderRadius:16,padding:"16px 18px"}}><div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:typeof v==="number"?30:17,letterSpacing:typeof v==="number"?1:.3,color:c,lineHeight:1}}>{v}</div><div style={{fontSize:10,color:"#3a5878",marginTop:4,fontWeight:700,letterSpacing:.5,textTransform:"uppercase"}}>{l}</div></div>);}
function H2({children}){return(<div style={{fontFamily:"'Bebas Neue',sans-serif",fontSize:20,letterSpacing:2,color:"#fff",marginBottom:14}}>{children}</div>);}
function Empty({t}){return(<div style={{textAlign:"center",padding:"50px 0",color:"#1a2e44"}}><div style={{fontSize:38,marginBottom:10}}>📋</div><div style={{fontSize:14,fontWeight:700,color:"#2a4060"}}>{t}</div></div>);}
function CourtSVG({color}){return(<svg viewBox="0 0 140 90" width="100%" height="100%" fill="none"><rect x="4" y="4" width="132" height="82" rx="4" stroke={color} strokeWidth="2.5" opacity=".15"/><line x1="70" y1="4" x2="70" y2="86" stroke={color} strokeWidth="1.5" opacity=".12"/><line x1="4" y1="45" x2="136" y2="45" stroke={color} strokeWidth="1.5" opacity=".12"/><rect x="28" y="22" width="84" height="46" stroke={color} strokeWidth="1.5" opacity=".1"/><line x1="70" y1="22" x2="70" y2="68" stroke={color} strokeWidth="1" opacity=".1"/><circle cx="70" cy="45" r="10" stroke={color} strokeWidth="1" opacity=".08"/></svg>);}
