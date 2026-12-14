
window.__DSB_S1=1;
const isGAS = typeof GAS_BRIDGE !== "undefined" && GAS_BRIDGE.isConfigured();
function toast(t, err){
  const el = document.getElementById("gas-toast"); if(!el) return;
  el.className = "gas-toast show" + (err ? " err" : "");
  el.innerHTML = t;
  clearTimeout(el._tm);
  el._tm = setTimeout(() => { el.className = "gas-toast"; }, 4500);
}
function setSync(on, txt){
  const el = document.getElementById("gas-sync"); if(!el) return;
  el.style.display = on ? "inline-flex" : "none";
  if(txt) el.innerHTML = '<span class="gas-spin"></span> ' + esc(txt);
}

const $=s=>document.querySelector(s),onEl=(s,ev,fn)=>{const e=$(s);if(e)e[ev]=fn},setH=(s,h)=>{const e=$(s);if(e)e.innerHTML=h},setT=(s,t)=>{const e=$(s);if(e)e.textContent=t},errTxt=e=>(e&&e.message)||e||"Kesalahan tidak diketahui",nf=new Intl.NumberFormat("id-ID"),nf2=new Intl.NumberFormat("id-ID",{minimumFractionDigits:2,maximumFractionDigits:2}),LS="dsb_sulsel_v3",LST="dsb_op_tok_v1",LS_SHAT3_FISIK="dsb_shat3_fisik_v1";
const esc=s=>String(s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const rp=n=>(n<0?"-":"")+nf.format(Math.abs(Math.round(n)));
const rp2=n=>(n<0?"-":"")+nf2.format(Math.abs(Number(n||0)));
const cp=n=>{const a=Math.abs(n),s=n<0?"-":"",d=x=>x.toFixed(2).replace(".",",");return a>=1e12?s+"Rp "+d(a/1e12)+" T":a>=1e9?s+"Rp "+d(a/1e9)+" M":a>=1e6?s+"Rp "+d(a/1e6)+" Jt":"Rp "+rp(n)};
const fmtBig=n=>{const a=Math.abs(n),s=n<0?"-":"";if(a>=1e12)return s+(a/1e12).toFixed(2).replace(".",",")+" T";if(a>=1e9){const m=a/1e9;return s+m.toFixed(m>=10?1:2).replace(".",",")+" M"}if(a>=1e6)return s+(a/1e6).toFixed(1).replace(".",",")+" Jt";return s+nf.format(Math.round(a))};
const pc=(r,p)=>p>0?r/p*100:0,pf=v=>v.toFixed(2).replace(".",",")+"%",cl=v=>v>=90?"g":v>=80?"t":v>=70?"a":"r";
const UO=l=>l==="Tata Usaha"?0:/^Seksi \d/.test(l)?+l.slice(6):/^Bidang \d/.test(l)?10+ +l.slice(7):99;
const NT="Tidak terpetakan",MAPSRC="database_sulsel_1.xlsx";

const SKALA=[
  {b:30, isi:"#c8553d",teks:"#a8402b",gelap:"#ff9e86",t:"<30%",darkTxt:true},
  {b:45, isi:"#ec9a5b",teks:"#94501a",gelap:"#ffb57a",t:"30-45%",darkTxt:false},
  {b:60, isi:"#f6d3ac",teks:"#86560f",gelap:"#f5cf9f",t:"45-60%",darkTxt:false},
  {b:80, isi:"#b9d3f0",teks:"#3d6fa6",gelap:"#b4d2f5",t:"60-80%",darkTxt:false},
  {b:90, isi:"#6c9fdf",teks:"#2a5ea6",gelap:"#8fbaf0",t:"80-90%",darkTxt:false},
  {b:100,isi:"#2d63b3",teks:"#1f4f96",gelap:"#6ea6ec",t:"90-100%",darkTxt:true},
  {b:Infinity,isi:"#13294f",teks:"#13294f",gelap:"#c9dcf7",t:">100%",darkTxt:true}
];
const KOSONG={isi:"#e3e8ee",teks:"#6b7a8c",gelap:"#9fb1c6",t:"tanpa data",darkTxt:false};
const isDark=()=>document.documentElement.getAttribute("data-theme")==="dark";
function skalaOf(v,hasP){
  if(!hasP||v==null||!isFinite(v))return KOSONG;
  if(v>100)return SKALA[6];
  for(let i=0;i<5;i++)if(v<SKALA[i].b)return SKALA[i];
  return SKALA[5];
}
const skalaColor=(v,hasP)=>{const k=skalaOf(v,hasP);return isDark()?k.gelap:k.teks};
const pillCss=(v,hasP)=>{const k=skalaOf(v,hasP),bg=k===KOSONG?(isDark()?"#2a4058":k.isi):k.isi;const fg=k.darkTxt?"#fff":"#14304f";return `background:${bg};color:${fg}`};

let SAT=SAT0,RW=ROWS0,X=[],meta=BASE,hist=[],AUD=AUD0;
let SHAT3_FISIK=null;
let usingDefault=true,serverInfo=null;
let secState={authEnabled:false,authConfigured:false,authorized:false,authMethod:"",hasAllowedEmails:false,activeEmailMasked:""};
let opToken="";
try{opToken=localStorage.getItem(LST)||""}catch(e){opToken=""}

const FDIMS=["sat","ro","ak","sd","jb","pg","kg","unit","kat","kro"];
const emptyF=()=>({sat:new Set(),ro:new Set(),ak:new Set(),sd:new Set(),jb:new Set(),pg:new Set(),kg:new Set(),unit:new Set(),kat:new Set(),kro:new Set()});
const st={f:emptyF(),tab:"ro",so:"v1",ts:"p",td:-1,pg:0,ps:25,detMode:"compact",s3View:"all",q:"",open:new Set(),open2:new Set(),sdOpen:new Set(),rmode:"sat",rsort:1,hs:{ac:{k:"",d:1},ov:{k:"d",d:-1},hs:{k:"",d:1}}};
let lastTbl={cols:[],rows:[],all:[],expCols:[]},_visRows=[],_curDetRow=null;
const FK={sat:x=>x.code,ro:x=>x.so,ak:x=>x.ak,sd:x=>x.sd,jb:x=>x.jb,pg:x=>x.pg,kg:x=>x.kg,unit:x=>x.u,kat:x=>x.kat,kro:x=>x.kro};
const FL={sat:"Satker",ro:"RO / Sub output",ak:"Akun",sd:"Sumber dana",jb:"Jenis belanja",pg:"Program",kg:"Kegiatan",unit:"Unit Pengampu",kat:"Prioritas Nasional",kro:"Output Utama (KRO)"};
const satName=k=>{const s=SAT.find(s=>String(s[0])===String(k));return s?s[1]:k};
const LB={
  sat:satName,
  ro:k=>k+" · "+((M.SO[k]||[])[0]||""),
  ak:k=>k+" · "+(M.AK[k]||""),
  sd:k=>M.SD[k]?M.SD[k][0]+" · "+M.SD[k][1]:k,
  jb:k=>k+" · "+(M.JB[k]||""),
  pg:k=>k+" · "+(M.PRG[k]||""),
  kg:k=>k+" · "+(M.KEG[k]||""),
  unit:k=>k,
  kat:k=>k==="PN"?"PN · Prioritas Nasional":k,
  kro:k=>k+" · "+(M.KRO[k]||"")
};
const ok=(x,skip)=>{for(const k of FDIMS){const s=st.f[k];if(k!==skip&&s&&s.size&&!s.has(FK[k](x)))return false}return true};
const hasAnyFilter=()=>FDIMS.some(k=>st.f[k]&&st.f[k].size>0);
function activeFilterLabels(){
  const out=[];
  for(const k of FDIMS){
    const s=st.f[k];if(!s||!s.size)continue;
    const arr=[...s];
    if(arr.length===1)out.push(FL[k]+": "+LB[k](arr[0]));
    else out.push(FL[k]+": "+arr.length+" dipilih ("+LB[k](arr[0])+", …)");
  }
  return out;
}
const soi=k=>M.SO[k]||[];
const px=(code,ak,so,sd)=>{const i=M.SO[so],kw=String(satName(code)).startsWith("Kanwil");return{code,ak,so,sd,jb:ak.slice(0,2),kg:so.slice(0,4),kro:so.slice(0,8),u:i?((kw?i[3]:i[2])||NT):NT,kat:i&&i[5]?i[5]:NT}};
function rowStatus(p,r,v){
  if(p===0&&r>0)return["Realisasi Tanpa Pagu","err"];
  if(r>p&&p>0)return["Melebihi Pagu","err"];
  if(p===0&&r===0)return["Nihil","mut"];
  if(r===0)return["Belum Terserap","warn"];
  if(r===p)return["Terserap 100%","ok"];
  if(v>=90)return["Sangat Baik","ok"];
  if(v>=80)return["Baik","pri"];
  if(v>=70)return["Cukup","warn"];
  return["Perlu Percepatan","err"];
}
let _fKey="",_cross={rows:[],avail:{}};
function build(){
  _fKey="";
  X=RW.map(r=>{
    const[si,ak,so,sd,pg,p,rl,det]=r,code=String(SAT[si][0]),i=M.SO[so];
    const base=px(code,ak,so,sd),kg=so.slice(0,4),kro=so.slice(0,8),s=p-rl,v=pc(rl,p);
    const[stLbl,stCls]=rowStatus(p,rl,v);
    const peng=i&&i[1]?i[1]:NT,klp=i&&i[4]?i[4]:NT,sif=i&&i[6]?i[6]:NT,strat=i&&i[7]?i[7]:NT;
    const pgNm=M.PRG[pg]||"",kgNm=M.KEG[kg]||"",kroNm=M.KRO[kro]||"",jbNm=M.JB[base.jb]||"",akNm=M.AK[ak]||"",sdNm=LB.sd(sd),sdCode=M.SD[sd]?M.SD[sd][0]:sd;
    const un=i?i[0]:"(sub output tidak ada di pemetaan)";
    const coaList=Array.isArray(det)&&det.length?det:null;
    const kppn=coaList?[...new Set(coaList.map(d=>String(d[0]||"").split(".")[1]||"").filter(Boolean))].join(", "):"";
    const komp=coaList?[...new Set(coaList.map(d=>String(d[0]||"").split(".")[13]||"").filter(Boolean))].join(", "):"";
    return{...base,sn:SAT[si][1],si,pg,p,r:rl,s,v,un,peng,klp,sif,strat,pgNm,kgNm,kroNm,jbNm,akNm,sdNm,sdCode,
      pgLbl:pg+(pgNm?" · "+pgNm:""),kgLbl:kg+(kgNm?" · "+kgNm:""),kroLbl:kro+(kroNm?" · "+kroNm:""),
      jbLbl:base.jb+(jbNm?" · "+jbNm:""),stLbl,stCls,det:coaList,coaN:coaList?coaList.length:null,kppn,komp};
  });
}
function curCross(){
  const key=FDIMS.map(k=>k+":"+[...(st.f[k]||[])].sort().join(",")).join("|")+"|"+X.length;
  if(key===_fKey)return _cross;
  const rows=[],avail={};FDIMS.forEach(k=>{avail[k]=new Set()});
  for(const x of X){
    let fail=0,failK="";
    for(const k of FDIMS){
      const s=st.f[k];
      if(s&&s.size&&!s.has(FK[k](x))){fail++;failK=k;if(fail>1)break}
    }
    if(fail===0){rows.push(x);for(const k of FDIMS)avail[k].add(FK[k](x))}
    else if(fail===1){avail[failK].add(FK[failK](x))}
  }
  _fKey=key;_cross={rows,avail};return _cross;
}
function curF(){return curCross().rows}
function grp(rows,kf){const m=new Map();for(const x of rows){const k=kf(x);let o=m.get(k);if(!o){o={k,p:0,r:0,s:new Set(),u:new Set()};m.set(k,o)}o.p+=x.p;o.r+=x.r;o.s.add(x.si);o.u.add(x.u)}return[...m.values()]}
const overF=()=>(AUD&&Array.isArray(AUD.over)?AUD.over:[]).filter(l=>ok(px(String(l[0]),l[1],l[2],l[3])));

let _msgTm1=0,_msgTm2=0,_msgAuto=false,_msgBound=false;
function hideMsg(){
  const m=$("#msg");if(!m)return;
  clearTimeout(_msgTm1);clearTimeout(_msgTm2);_msgAuto=false;
  m.classList.add("fading");
  _msgTm2=setTimeout(()=>{m.style.display="none";m.classList.remove("fading")},520);
}
function startMsgTimer(){
  clearTimeout(_msgTm1);clearTimeout(_msgTm2);
  _msgTm1=setTimeout(hideMsg,5500);
}
function msg(t,e,sticky){
  const m=$("#msg");if(!m)return;
  if(!_msgBound){
    _msgBound=true;
    m.addEventListener("mouseenter",()=>{if(_msgAuto)clearTimeout(_msgTm1)});
    m.addEventListener("mouseleave",()=>{if(_msgAuto)startMsgTimer()});
  }
  clearTimeout(_msgTm1);clearTimeout(_msgTm2);
  m.className="card"+(e?" err":"");
  m.innerHTML=`<div class="msg-body">${t}</div><button type="button" class="msg-x" aria-label="Tutup">&times;</button>`;
  m.style.display="flex";
  void m.offsetWidth;
  m.classList.remove("fading");
  const bx=m.querySelector(".msg-x");if(bx)bx.onclick=hideMsg;
  _msgAuto=!e&&!sticky;
  if(_msgAuto)startMsgTimer();
}
function pn(v){if(typeof v==="number")return v;let s=String(v==null?"":v).trim();if(!s)return 0;const n=s.startsWith("-")||/^\(.*\)$/.test(s);s=s.replace(/[-()\s]/g,"").replace(/\./g,"").replace(",",".");const x=parseFloat(s);if(isNaN(x))throw Error("Nilai angka tidak terbaca: “"+v+"”");return n?-x:x}

/* ===== Keamanan & Sesi Operator GAS ===== */
function setOpToken(t){
  opToken=t||"";
  try{if(opToken)localStorage.setItem(LST,opToken);else localStorage.removeItem(LST)}catch(e){}
  updateAuthUI();
}
function updateAuthUI(){
  const btn=$("#auth-btn");if(!btn)return;
  if(!isGAS){btn.hidden=true;return}
  btn.hidden=false;
  btn.classList.remove("auth-ok","auth-warn");
  if(secState.authorized){
    btn.classList.add("auth-ok");
    btn.textContent="🔓 Operator Aktif";
    btn.title=secState.authMethod==="email"?"Otomatis terverifikasi lewat email Workspace":"Terverifikasi via token sesi operator";
  }else if(!secState.authConfigured){
    btn.classList.add("auth-warn");
    btn.textContent="⚠ Setup Keamanan";
    btn.title="Jalankan setupAppEnvironment() di Apps Script Editor untuk mengaktifkan Kode Operator";
  }else{
    btn.textContent="🔒 Operator";
    btn.title="Masuk sebagai operator untuk mengunggah atau mengubah data server";
  }
}

let _pendingAuthCb=null,_pendingAuthDesc="";
function closeAuthModal(){
  const md=$("#auth-md");if(md)md.hidden=true;
  document.body.style.overflow="";
  _pendingAuthCb=null;_pendingAuthDesc="";
}
function openAuthModal(desc,onReady){
  if(!isGAS){if(onReady)onReady("");return}
  _pendingAuthDesc=desc||"";
  _pendingAuthCb=onReady||null;
  const md=$("#auth-md"),bd=$("#auth-body"),tt=$("#auth-title");
  if(!md||!bd)return;
  if(tt)tt.textContent=secState.authorized?"Keamanan & Sesi Operator":"Verifikasi Operator Server";
  let html="";
  if(_pendingAuthDesc&&!secState.authorized){
    html+=`<div class="auth-box"><b>Aksi memerlukan verifikasi:</b><br>${esc(_pendingAuthDesc)}</div>`;
  }
  if(!secState.authConfigured){
    html+=`<div class="auth-box" style="border-left:4px solid var(--a)">
      <b>Keamanan server belum diaktifkan.</b><br>
      Jalankan fungsi <code>setupAppEnvironment()</code> satu kali di <b>Apps Script Editor</b>, lalu buka <b>Execution Log</b> untuk melihat Kode Operator awal.
    </div>`;
  }else if(secState.authorized){
    html+=`<div class="auth-box" style="border-left:4px solid var(--g)">
      <b>Status:</b> Terverifikasi (${secState.authMethod==="email"?"Email Workspace "+esc(secState.activeEmailMasked):"Token Sesi Operator"}).
    </div>
    <div style="font-weight:700;font-size:13px;margin-bottom:8px">Ganti Kode Operator</div>
    <div class="auth-fld"><label for="auth-old">Kode Operator saat ini</label><input id="auth-old" type="password" autocomplete="current-password" placeholder="Masukkan kode saat ini"></div>
    <div class="auth-fld"><label for="auth-new">Kode Operator baru (min. 8 karakter, huruf + angka)</label><input id="auth-new" type="password" autocomplete="new-password" placeholder="Contoh: Sulsel2026!"></div>
    <div id="auth-msg" class="sub" style="min-height:18px;margin-bottom:10px"></div>
    <div style="display:flex;gap:8px;flex-wrap:wrap">
      <button class="btn sm pri" id="auth-chg-btn" type="button">Simpan Kode Baru</button>
      ${secState.authMethod==="token"?'<button class="btn sm" id="auth-local-out" type="button">Keluar di Browser Ini</button>':""}
      <button class="btn sm" id="auth-logout-btn" type="button" style="color:var(--r)">Cabut Semua Sesi</button>
    </div>`;
  }else{
    html+=`<div class="auth-fld"><label for="auth-code">Kode Operator</label><input id="auth-code" type="password" autocomplete="current-password" placeholder="Masukkan Kode Operator…"></div>
    <div id="auth-msg" class="sub" style="min-height:18px;margin-bottom:10px"></div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;justify-content:flex-end">
      <button class="btn sm" id="auth-cancel-btn" type="button">Batal</button>
      <button class="btn sm pri" id="auth-login-btn" type="button">Verifikasi &amp; Lanjutkan</button>
    </div>`;
  }
  bd.innerHTML=html;
  md.hidden=false;
  document.body.style.overflow="hidden";

  const setAM=(txt,err)=>{const el=$("#auth-msg");if(!el)return;el.style.color=err?"var(--r)":"var(--g)";el.textContent=txt};
  if($("#auth-cancel-btn"))$("#auth-cancel-btn").onclick=closeAuthModal;
  if($("#auth-code")){
    setTimeout(()=>{const el=$("#auth-code");if(el)el.focus()},40);
    $("#auth-code").onkeydown=e=>{if(e.key==="Enter"&&$("#auth-login-btn"))$("#auth-login-btn").click()};
  }
  if($("#auth-login-btn")){
    $("#auth-login-btn").onclick=()=>{
      const b=$("#auth-login-btn"),ac=$("#auth-code"),kode=((ac&&ac.value)||"").trim();
      if(!kode){setAM("Masukkan Kode Operator terlebih dahulu.",true);return}
      b.disabled=true;b.textContent="Memverifikasi…";setAM("");
      GAS_BRIDGE.run()
        .withSuccessHandler(res=>{
          b.disabled=false;b.textContent="Verifikasi & Lanjutkan";
          if(res&&res.success&&res.data&&res.data.token){
            secState=res.data.security||{...secState,authorized:true,authMethod:"token"};
            setOpToken(res.data.token);
            const cb=_pendingAuthCb;
            closeAuthModal();
            toast("🔓 Verifikasi operator berhasil.");
            if(cb)cb(opToken);
          }else{
            setAM((res&&res.message)||"Verifikasi gagal.",true);
          }
        })
        .withFailureHandler(err=>{b.disabled=false;b.textContent="Verifikasi & Lanjutkan";setAM("Error server: "+errTxt(err),true)})
        .loginOperator(kode);
    };
  }
  if($("#auth-chg-btn")){
    $("#auth-chg-btn").onclick=()=>{
      const b=$("#auth-chg-btn"),ao=$("#auth-old"),an=$("#auth-new"),oldC=ao?ao.value:"",newC=an?an.value:"";
      b.disabled=true;setAM("");
      GAS_BRIDGE.run()
        .withSuccessHandler(res=>{
          b.disabled=false;
          if(res&&res.success&&res.data){
            secState=res.data.security||secState;
            if(res.data.token)setOpToken(res.data.token);
            if($("#auth-old"))$("#auth-old").value="";if($("#auth-new"))$("#auth-new").value="";
            setAM(res.message||"Kode Operator diperbarui.",false);
          }else{
            setAM((res&&res.message)||"Gagal mengubah Kode Operator.",true);
          }
        })
        .withFailureHandler(err=>{b.disabled=false;setAM("Error server: "+errTxt(err),true)})
        .changeOperatorCode(oldC,newC,opToken);
    };
  }
  if($("#auth-local-out")){
    $("#auth-local-out").onclick=()=>{
      setOpToken("");
      secState={...secState,authorized:false,authMethod:""};
      updateAuthUI();closeAuthModal();toast("Sesi operator di browser ini diakhiri.");
    };
  }
  if($("#auth-logout-btn")){
    $("#auth-logout-btn").onclick=()=>{
      GAS_BRIDGE.run()
        .withSuccessHandler(res=>{
          setOpToken("");
          secState=(res&&res.data&&res.data.security)||{...secState,authorized:false,authMethod:""};
          updateAuthUI();closeAuthModal();toast((res&&res.message)||"Semua sesi dicabut.");
        })
        .withFailureHandler(err=>setAM("Error server: "+errTxt(err),true))
        .logoutAllOperators(opToken);
    };
  }
}
window.getOperatorToken=()=>opToken;
window.requireOperatorAuth=(desc,onReady)=>{
  if(!isGAS){onReady("");return}
  if(secState.authorized){onReady(opToken);return}
  openAuthModal(desc,onReady);
};
window.handleAuthRejection=(res,desc,retryFn)=>{
  const code=res&&res.data&&res.data.code;
  if(code==="AUTH_REQUIRED"||code==="AUTH_NOT_SETUP"){
    if(code==="AUTH_NOT_SETUP")secState={...secState,authConfigured:false,authorized:false};
    else secState={...secState,authorized:false,authMethod:""};
    setOpToken("");
    openAuthModal(desc,retryFn);
    return true;
  }
  return false;
};

;

/* ===== Findings & Insights ===== */
function findings(F){if(!F.length)return[];const L=[],b=t=>"[["+t+"]]",sk=grp(F,x=>x.code).map(o=>({...o,s2:o.p-o.r,v:pc(o.r,o.p)}));
const by=sk.filter(o=>o.p>0).sort((a,b)=>a.v-b.v);
if(by.length>1)L.push(`Serapan satuan kerja tertinggi: ${b(satName(by[by.length-1].k))} (${pf(by[by.length-1].v)}); terendah: ${b(satName(by[0].k))} (${pf(by[0].v)}).`);
const bs=[...sk].sort((a,b)=>b.s2-a.s2)[0];if(bs&&bs.s2>0&&sk.length>1)L.push(`Sisa pagu terbesar ada pada ${b(satName(bs.k))}: ${cp(bs.s2)}.`);
const un=grp(F,x=>x.u).filter(o=>o.p>0&&o.k!==NT).sort((a,b)=>pc(a.r,a.p)-pc(b.r,b.p))[0];if(un)L.push(`Seksi/Bidang dengan serapan terendah: ${b(un.k)} (${pf(pc(un.r,un.p))}, sisa ${cp(un.p-un.r)}).`);
const so=grp(F,x=>x.so).filter(o=>o.p-o.r>0).sort((a,b)=>(b.p-b.r)-(a.p-a.r))[0];if(so)L.push(`Sub output dengan sisa pagu terbesar: ${b(so.k)} ${soi(so.k)[0]||""} (${cp(so.p-so.r)}, serapan ${pf(pc(so.r,so.p))}).`);
const ak=grp(F,x=>x.ak).filter(o=>o.p-o.r>0).sort((a,b)=>(b.p-b.r)-(a.p-a.r))[0];if(ak)L.push(`Akun dengan sisa pagu terbesar: ${b(ak.k)} ${M.AK[ak.k]||""} (${cp(ak.p-ak.r)}).`);
if(AUD){const ov=overF();L.push(ov.length?`${ov.length} baris SP2D memiliki realisasi di atas pagu (total selisih ${cp(ov.reduce((a,l)=>a+l[5]-l[4],0))}); lihat Audit kualitas data.`:"Tidak ada baris SP2D dengan realisasi di atas pagu pada filter ini.")}
return L}
function insights(F){setH("#ins",F.length?findings(F).map(x=>"<li>"+esc(x).replace(/\[\[(.*?)\]\]/g,"<b>$1</b>")+"</li>").join(""):"<li>Tidak ada data untuk kombinasi filter ini.</li>")}

/* ===== Rincian Detail Table ===== */
const NUM_COLS=new Set(["n","p","r","s","v","pp","nso","nkro","nkeg","nak","coaN","fv","gap","potTot","potPct"]);
const isNumCol=k=>NUM_COLS.has(k)||/^c(05[1-4]|oth)(ft|fd|fk|fs|p|r|v|pot)$/.test(k);
function grpDet(rows,kf){
  const m=new Map();
  for(const x of rows){
    const k=kf(x);let o=m.get(k);
    if(!o){o={k,p:0,r:0,s:new Set(),u:new Set(),so:new Set(),ak:new Set(),kro:new Set(),kg:new Set()};m.set(k,o)}
    o.p+=x.p;o.r+=x.r;o.s.add(x.si);o.u.add(x.u);o.so.add(x.so);o.ak.add(x.ak);o.kro.add(x.kro);o.kg.add(x.kg);
  }
  return[...m.values()];
}
function closeDetModal(){
  const md=$("#det-md");if(md)md.hidden=true;
  document.body.style.overflow="";
  _curDetRow=null;
}
function openRowDet(row){
  if(!row||!row._src)return;
  const x=row._src;
  _curDetRow=row;
  setT("#det-eyebrow",`KODE SATKER ${x.code} · ${x.so} · AKUN ${x.ak}`);
  setT("#det-title",x.sn);
  const pp=row.pp!==undefined?row.pp:0;
  const overDiff=x.r-x.p;
  let alertHtml="";
  if(x.p===0&&x.r>0)alertHtml=`<div class="det-alert">Perhatian: Terdapat realisasi sebesar Rp ${rp(x.r)} sementara pagu bernilai 0.</div>`;
  else if(overDiff>0)alertHtml=`<div class="det-alert">Perhatian: Realisasi melebihi pagu sebesar +Rp ${rp(overDiff)} (${pf(pc(overDiff,x.p))} di atas pagu).</div>`;
  const kpiHtml=`<div class="det-kpis">
    <div class="det-kpi"><small>Pagu</small><b>Rp ${rp(x.p)}</b><span>${pf(pp)} dari total pagu aktif</span></div>
    <div class="det-kpi"><small>Realisasi (SP2D)</small><b style="color:var(--g)">Rp ${rp(x.r)}</b><span>${x.coaN!==null?nf.format(x.coaN)+" baris COA":"Data ringkasan bawaan"}</span></div>
    <div class="det-kpi"><small>Sisa Pagu</small><b class="${x.s<0?"neg":""}">Rp ${rp(x.s)}</b><span>${x.s<0?"Minus / melebihi pagu":"Belum terserap"}</span></div>
    <div class="det-kpi"><small>Serapan &amp; Status</small><b><span class="pct ${cl(x.v)}">${x.p?pf(x.v):"–"}</span></b><span><span class="st-pill ${x.stCls}">${esc(x.stLbl)}</span></span></div>
  </div>`;
  const kv=(arr)=>arr.map(([l,v])=>`<dt>${esc(l)}</dt><dd>${esc(v||"–")}</dd>`).join("");
  const gridHtml=`<div class="det-grid">
    <div class="det-box"><h3>Identitas &amp; Unit Pelaksana</h3><dl class="det-kv">${kv([["Kode Satker",x.code],["Satuan Kerja",x.sn],["Seksi / Bidang",x.u],["Pengampu",x.peng],["Kode Sumber Dana",x.sdCode],["Uraian Sumber Dana",x.sdNm]])}</dl></div>
    <div class="det-box"><h3>Hierarki Anggaran (DIPA)</h3><dl class="det-kv">${kv([["Program",x.pgLbl],["Kegiatan",x.kgLbl],["KRO",x.kroLbl],["Sub Output",x.so],["Uraian Sub Output",x.un]])}</dl></div>
    <div class="det-box"><h3>Klasifikasi Output</h3><dl class="det-kv">${kv([["Kategori Prioritas",x.kat],["Kelompok Output",x.klp],["Sifat Belanja",x.sif],["Output Strategis",x.strat]])}</dl></div>
    <div class="det-box"><h3>Akun &amp; Jenis Belanja</h3><dl class="det-kv">${kv([["Jenis Belanja",x.jbLbl],["Kode Akun",x.ak],["Uraian Akun",x.akNm],["KPPN (dari COA)",x.kppn||"Tidak tersedia"],["Komponen (dari COA)",x.komp||"Tidak tersedia"]])}</dl></div>
  </div>`;
  let coaHtml="";
  if(x.det&&x.det.length){
    const xcols=Array.isArray(meta.xcols)?meta.xcols:[];
    const segNames=["Seg 1: Satker","Seg 2: KPPN","Seg 3: Akun","Seg 4: Program","Seg 5: Output","Seg 6: Dana","Seg 7","Seg 8","Seg 9","Seg 10","Seg 11","Seg 12","Seg 13: Sub Output","Seg 14: Komponen","Seg 15: Subkomp.","Seg 16: Item"];
    const firstSegs=String(x.det[0][0]||"").split(".");
    const segCards=firstSegs.map((v,idx)=>`<div class="det-seg"><small>${esc(segNames[idx]||("Seg "+(idx+1)))}</small><code>${esc(v)}</code></div>`).join("");
    const xTh=xcols.map(c=>`<th>${esc(c)}</th>`).join("");
    const coaRows=x.det.map((d,idx)=>{
      const sg=String(d[0]||"").split(".");
      const ext=Array.isArray(d[5])?d[5]:[];
      const xTd=xcols.map((_,ci)=>`<td class="col-sm">${esc(ext[ci]??"")}</td>`).join("");
      const sis=Number(d[4]!=null?d[4]:(Number(d[2]||0)-Number(d[3]||0)));
      return `<tr><td class="n">${idx+1}</td><td class="col-code">${esc(d[0]||"")}</td><td class="col-code">${esc(sg[1]||"–")}</td><td class="col-code">${esc(d[1]||sg[5]||"–")}</td><td class="col-code">${esc(sg[13]||"–")}</td><td class="col-code">${esc(sg[14]||"–")}</td><td class="col-code">${esc(sg[15]||"–")}</td>${xTd}<td class="n">${rp(Number(d[2]||0))}</td><td class="n">${rp(Number(d[3]||0))}</td><td class="n${sis<0?" neg":""}">${rp(sis)}</td></tr>`;
    }).join("");
    coaHtml=`<div class="det-sec"><div class="det-sec-h"><h3>Rincian KODE COA dari Excel SP2D</h3><span class="st-pill pri">${nf.format(x.det.length)} baris COA</span></div>
      <div class="sub" style="margin-bottom:6px">Struktur 16 segmen COA (contoh baris #1):</div>
      <div class="det-seg-wrap">${segCards}</div>
      <div class="tw" style="max-height:260px;margin-top:10px"><table><thead><tr><th class="n">#</th><th>KODE COA (16 Segmen)</th><th>KPPN</th><th>Kode Dana</th><th>Komp.</th><th>Subkomp.</th><th>Item</th>${xTh}<th class="n">Pagu</th><th class="n">Realisasi</th><th class="n">Sisa Pagu</th></tr></thead><tbody>${coaRows}</tbody></table></div>
    </div>`;
  }else{
    coaHtml=`<div class="det-sec"><div class="det-sec-h"><h3>Rincian Segmen KODE COA (Excel SP2D)</h3><span class="st-pill mut">Ringkasan Agregat</span></div>
      <div class="sub">Baris ini berasal dari dataset ringkasan bawaan (${nf.format(RW.length)} baris agregat dari ${nf.format(meta.raw||0)} baris COA asli) sehingga segmen COA per item tidak tersimpan. Jika Anda mengunggah ulang berkas <b>Realisasi FA berdasarkan SP2D.xlsx</b> lewat tombol <b>Perbarui</b>, seluruh baris COA 16 segmen dan kolom tambahan Excel untuk baris ini akan tampil otomatis di sini.</div>
    </div>`;
  }
  let adkHtml="";
  if(typeof ADKS!=="undefined"&&ADKS[x.code]&&Array.isArray(ADKS[x.code].items)){
    const byKey=ADKS[x.code].items.filter(it=>(it[0]+"."+it[1]+"."+it[2])===x.so&&it[5]===x.ak);
    const hasSdFn=typeof window.adkItemSd==="function";
    const matched=hasSdFn?byKey.filter(it=>{const r=window.adkItemSd(x.code,it);return r.sd?r.sd===x.sd:true}):byKey;
    if(matched.length){
      const adkTot=matched.reduce((a,it)=>a+Number(it[9]||0),0),adkBlk=matched.reduce((a,it)=>a+Number(it[10]||0),0);
      const itRows=matched.slice(0,120).map(it=>`<tr><td class="col-code">${esc(it[3]||"")}</td><td class="col-code">${esc(it[4]||"")}</td><td class="col-wrap">${esc(it[6]||"")}</td><td class="col-sm">${esc(it[7]||"")}</td><td class="n">${rp(Number(it[8]||0))}</td><td class="n">${rp(Number(it[9]||0))}</td><td class="n${it[10]?" neg":""}">${it[10]?rp(Number(it[10])):"–"}</td></tr>`).join("");
      adkHtml=`<div class="det-sec"><div class="det-sec-h"><h3>Rincian Item RKA-KL dari ADK DIPA (${esc(x.code)})</h3><span class="st-pill ok">${nf.format(matched.length)} item · Pagu ADK Rp ${rp(adkTot)}${adkBlk?" · Blokir Rp "+rp(adkBlk):""}</span></div>
        <div class="tw" style="max-height:240px"><table><thead><tr><th>Komp.</th><th>Subkomp.</th><th>Uraian Item</th><th>Volume</th><th class="n">Harga Sat.</th><th class="n">Jumlah</th><th class="n">Blokir</th></tr></thead><tbody>${itRows}</tbody></table></div>
      </div>`;
    }
  }
  setH("#det-body",alertHtml+kpiHtml+gridHtml+coaHtml+adkHtml);
  const md=$("#det-md");
  if(md){md.hidden=false;md.scrollTop=0}
  document.body.style.overflow="hidden";
}

window.__DSB_S1_OK=1;

;

const SULSEL_MAP={
  viewBox:[1051,339,120,246],
  regions:[
    {id:"all",l:"Semua SulSel",vb:[1051,339,120,246]},
    {id:"mks",l:"Makassar & Selatan",vb:[1053,459,56,50]},
    {id:"bsw",l:"Bosowa",vb:[1069,412,40,72]},
    {id:"aja",l:"Ajatappareng",vb:[1057,395,46,80]},
    {id:"trj",l:"Toraja & Luwu Raya",vb:[1055,339,112,81]},
    {id:"sly",l:"Selayar",vb:[1099,504,71,81]}
  ],
  paths:[
    {id:"w7301",code:"431855",name:"Kepulauan Selayar",lx:1134.8,ly:544.9,d:"M1163.0,581.1L1164.8,579.9L1165.4,577.7L1164.5,577.0L1161.8,578.0L1161.4,580.6L1163.0,581.1ZM1134.8,577.4L1132.5,575.9L1132.5,578.4L1133.3,580.0L1135.8,578.9L1134.8,577.4ZM1125.5,575.0L1120.9,573.9L1120.5,575.1L1124.5,576.2L1126.0,576.0L1129.0,577.1L1131.2,576.9L1131.7,575.7L1129.1,574.9L1125.5,575.0ZM1117.6,568.4L1118.9,568.4L1119.5,566.7L1114.7,564.4L1114.0,563.4L1111.7,565.8L1112.7,567.7L1117.6,568.4ZM1107.1,538.8L1106.9,536.3L1108.9,533.1L1108.3,528.4L1110.2,521.2L1108.7,515.2L1108.5,512.0L1106.4,508.6L1105.6,509.6L1104.8,517.0L1105.1,521.6L1105.7,522.8L1104.2,526.2L1104.9,528.2L1104.8,530.4L1106.4,531.2L1105.5,536.8L1107.1,538.8Z"},
    {id:"w7302",code:"431830",name:"Bulukumba",lx:1094.3,ly:494.7,d:"M1089.9,500.6L1091.1,500.7L1095.0,498.7L1097.5,498.5L1099.0,497.2L1100.3,497.4L1102.0,499.9L1104.3,501.8L1104.9,499.8L1105.0,495.8L1103.4,492.8L1103.1,490.1L1101.2,489.1L1100.0,487.6L1096.7,487.6L1093.2,488.7L1092.1,488.2L1087.4,490.1L1085.1,489.2L1083.5,490.5L1084.2,492.2L1086.7,492.2L1089.4,496.5L1089.9,500.6Z"},
    {id:"w7303",code:"431824",name:"Bantaeng",lx:1084.6,ly:495.6,d:"M1089.9,500.6L1089.4,496.5L1086.7,492.2L1084.2,492.2L1083.5,490.5L1082.7,490.6L1082.4,493.5L1080.2,496.5L1079.2,499.2L1081.4,500.2L1082.4,498.9L1089.1,500.8L1089.9,500.6Z"},
    {id:"w7304",code:"431767",name:"Jeneponto",lx:1073,ly:498.7,d:"M1064.1,498.5L1064.1,499.8L1067.8,502.0L1070.2,502.5L1070.1,504.8L1072.6,505.7L1076.3,505.7L1079.1,503.8L1079.2,502.6L1081.4,500.2L1079.2,499.2L1080.2,496.5L1082.4,493.5L1082.8,491.7L1081.4,493.4L1079.3,494.6L1076.9,499.3L1073.8,499.6L1072.6,498.7L1072.4,496.8L1070.9,496.0L1069.6,493.9L1066.9,494.5L1065.0,493.9L1064.9,496.1L1063.2,496.5L1064.1,498.5Z"},
    {id:"w7305",code:"431773",name:"Takalar",lx:1063.7,ly:492.6,d:"M1057.8,493.5L1060.7,497.3L1060.1,499.5L1061.1,501.1L1064.1,498.5L1063.2,496.5L1064.9,496.1L1065.0,493.9L1066.9,494.5L1069.6,493.9L1070.0,492.5L1066.7,487.8L1062.9,488.6L1061.8,491.3L1060.3,493.0L1057.8,493.5ZM1057.8,493.5L1059.4,491.7L1059.1,488.6L1058.3,487.8L1059.6,485.2L1058.6,484.2L1058.0,488.2L1057.3,489.3L1057.8,493.5Z"},
    {id:"w7306",code:"431742",name:"Gowa",lx:1071.5,ly:489.3,d:"M1069.6,493.9L1070.9,496.0L1072.4,496.8L1072.6,498.7L1073.8,499.6L1076.9,499.3L1079.3,494.6L1081.4,493.4L1082.8,491.7L1082.3,490.0L1085.3,485.0L1084.2,481.1L1082.1,480.8L1079.5,479.0L1079.8,480.2L1078.7,483.0L1076.7,484.3L1074.5,483.0L1068.9,482.0L1064.5,482.3L1064.4,483.3L1060.0,483.6L1058.3,487.8L1059.1,488.6L1059.4,491.7L1057.8,493.5L1060.3,493.0L1061.8,491.3L1062.9,488.6L1066.7,487.8L1070.0,492.5L1069.6,493.9Z"},
    {id:"w7307",code:"431849",name:"Sinjai",lx:1091.2,ly:483.9,d:"M1083.5,490.5L1085.1,489.2L1087.4,490.1L1092.1,488.2L1093.2,488.7L1096.7,487.6L1100.0,487.6L1097.2,481.2L1098.0,480.0L1095.7,478.9L1094.5,479.4L1093.3,478.1L1090.9,477.1L1089.1,478.3L1087.9,480.6L1084.2,481.1L1085.3,485.0L1082.3,490.0L1082.7,490.6L1083.5,490.5Z"},
    {id:"w7308",code:"431798",name:"Bone",lx:1088.7,ly:461.1,d:"M1084.2,481.1L1087.9,480.6L1089.1,478.3L1090.9,477.1L1093.3,478.1L1094.5,479.4L1095.7,478.9L1098.0,480.0L1098.0,476.8L1098.8,475.1L1098.2,471.7L1098.8,469.3L1100.1,468.1L1102.1,467.9L1102.2,464.9L1103.3,461.6L1105.1,460.1L1102.8,457.8L1101.8,453.7L1102.7,451.9L1100.6,449.9L1102.4,446.6L1101.4,444.5L1101.4,441.1L1098.2,442.0L1096.9,443.3L1095.5,441.9L1090.9,441.2L1089.6,442.0L1088.6,443.8L1089.6,448.6L1088.1,449.2L1088.0,453.1L1086.9,454.3L1084.5,454.9L1081.3,453.9L1079.1,455.0L1077.1,454.8L1076.8,457.2L1075.3,458.2L1075.0,461.3L1077.9,462.7L1076.9,464.7L1075.6,464.3L1074.5,466.2L1072.2,465.8L1077.0,466.7L1077.6,464.8L1080.4,462.7L1083.7,464.9L1082.9,467.9L1083.3,468.6L1080.9,471.6L1080.5,475.0L1078.7,477.4L1079.5,479.0L1082.1,480.8L1084.2,481.1Z"},
    {id:"w7309",code:"431751",name:"Maros",lx:1073.3,ly:473.5,d:"M1064.5,482.3L1068.9,482.0L1074.5,483.0L1076.7,484.3L1078.7,483.0L1079.8,480.2L1078.7,477.4L1080.5,475.0L1080.9,471.6L1083.3,468.6L1082.9,467.9L1083.7,464.9L1080.4,462.7L1077.6,464.8L1076.6,469.1L1076.8,471.4L1075.6,472.6L1074.1,472.0L1071.9,472.9L1070.0,471.6L1064.5,469.9L1064.8,471.7L1062.8,474.5L1062.8,477.7L1065.0,477.9L1065.4,480.4L1064.5,482.3Z"},
    {id:"w7310",code:"431720",name:"Pangkajene Kepulauan",lx:1070.2,ly:464.3,d:"M1067.8,455.7L1064.8,460.9L1063.3,464.8L1063.6,467.7L1064.5,469.9L1070.0,471.6L1071.9,472.9L1074.1,472.0L1075.6,472.6L1076.8,471.4L1077.0,466.7L1072.2,465.8L1072.0,462.8L1070.4,462.6L1070.9,459.9L1069.6,458.3L1068.9,456.1L1067.8,455.7Z"},
    {id:"w7311",code:"431782",name:"Barru",lx:1072.6,ly:450.3,d:"M1072.2,465.8L1074.5,466.2L1075.6,464.3L1076.9,464.7L1077.9,462.7L1075.0,461.3L1075.3,458.2L1076.8,457.2L1077.1,454.8L1076.4,453.0L1074.9,452.3L1074.7,443.8L1073.1,442.3L1074.6,436.9L1073.3,434.8L1068.9,434.3L1068.3,435.9L1069.7,439.0L1067.9,442.2L1069.6,445.2L1067.2,454.5L1067.8,455.7L1068.9,456.1L1069.6,458.3L1070.9,459.9L1070.4,462.6L1072.0,462.8L1072.2,465.8Z"},
    {id:"w7312",code:"431818",name:"Soppeng",lx:1081.3,ly:445.4,d:"M1077.1,454.8L1079.1,455.0L1081.3,453.9L1084.5,454.9L1086.9,454.3L1088.0,453.1L1088.1,449.2L1089.6,448.6L1088.6,443.8L1087.2,443.1L1083.6,443.1L1082.7,441.4L1083.3,439.5L1083.2,437.5L1080.9,436.1L1078.9,435.7L1076.8,437.0L1074.6,436.9L1073.1,442.3L1074.7,443.8L1074.9,452.3L1076.4,453.0L1077.1,454.8Z"},
    {id:"w7313",code:"431802",name:"Wajo",lx:1092.5,ly:429.8,d:"M1083.6,443.1L1087.2,443.1L1088.6,443.8L1089.6,442.0L1090.9,441.2L1095.5,441.9L1096.9,443.3L1098.2,442.0L1101.4,441.1L1102.0,439.0L1100.5,437.2L1100.1,435.4L1101.2,432.3L1100.1,428.7L1100.4,426.7L1102.9,422.0L1104.6,420.3L1104.5,417.9L1103.4,416.7L1099.4,416.0L1100.2,417.3L1098.5,418.5L1093.8,415.9L1092.3,415.8L1091.7,417.6L1094.6,419.3L1093.8,421.5L1092.1,421.2L1090.9,423.2L1089.2,422.3L1088.9,424.7L1087.4,425.8L1086.9,427.7L1085.4,428.5L1081.6,428.5L1080.4,431.9L1080.9,436.1L1083.2,437.5L1083.3,439.5L1082.7,441.4L1083.6,443.1Z"},
    {id:"w7314",code:"431886",name:"Sidrap",lx:1085.5,ly:423.1,d:"M1074.6,436.9L1076.8,437.0L1078.9,435.7L1080.9,436.1L1080.4,431.9L1081.6,428.5L1085.4,428.5L1086.9,427.7L1087.4,425.8L1088.9,424.7L1089.2,422.3L1090.9,423.2L1092.1,421.2L1093.8,421.5L1094.6,419.3L1091.7,417.6L1092.3,415.8L1093.8,415.9L1098.5,418.5L1100.2,417.3L1099.4,416.0L1095.6,413.3L1094.2,413.2L1093.2,409.9L1091.5,410.6L1089.7,409.1L1087.1,412.2L1085.1,416.4L1082.3,417.4L1082.9,421.0L1084.1,422.2L1081.4,423.7L1079.4,423.2L1076.9,419.8L1075.8,420.0L1073.1,427.4L1070.8,429.7L1071.3,431.7L1073.2,433.4L1073.3,434.8L1074.6,436.9Z"},
    {id:"w7315",code:"431861",name:"Pinrang",lx:1068.8,ly:415.1,d:"M1062.6,409.7L1064.3,412.2L1064.2,413.7L1061.9,415.9L1061.6,418.9L1062.9,420.5L1065.4,427.1L1068.4,430.6L1069.6,430.6L1073.1,427.4L1075.8,420.0L1076.9,419.8L1075.2,419.1L1075.2,417.7L1072.1,409.6L1072.3,404.7L1071.0,403.8L1068.7,400.3L1066.2,399.5L1062.9,400.5L1061.0,400.2L1060.7,402.6L1062.2,404.2L1062.3,406.7L1063.3,408.5L1062.6,409.7Z"},
    {id:"w7316",code:"431870",name:"Enrekang",lx:1080.9,ly:411.1,d:"M1076.9,419.8L1079.4,423.2L1081.4,423.7L1084.1,422.2L1082.9,421.0L1082.3,417.4L1085.1,416.4L1087.1,412.2L1089.7,409.1L1085.3,401.0L1082.6,400.4L1082.1,399.4L1078.0,399.4L1077.4,398.5L1073.7,400.6L1073.5,403.6L1072.3,404.7L1072.1,409.6L1075.2,417.7L1075.2,419.1L1076.9,419.8Z"},
    {id:"w7317",code:"431892",name:"Luwu",lx:1092,ly:394.9,d:"M1103.4,416.7L1103.6,412.8L1102.0,409.5L1103.0,406.6L1102.1,396.6L1096.6,394.8L1096.9,391.3L1095.4,389.7L1090.8,390.8L1089.2,389.1L1086.5,390.2L1085.8,395.2L1084.9,395.8L1084.7,398.7L1086.4,400.0L1087.2,403.9L1089.7,409.1L1091.5,410.6L1093.2,409.9L1094.2,413.2L1095.6,413.3L1099.4,416.0L1103.4,416.7ZM1087.6,385.7L1089.5,384.3L1093.3,382.7L1094.9,383.8L1094.7,385.9L1096.6,385.5L1097.9,383.9L1096.3,380.1L1090.0,373.2L1089.0,374.5L1084.5,374.6L1081.4,375.7L1080.5,377.5L1082.9,378.2L1087.6,385.7Z"},
    {id:"w7318",code:"431906",name:"Tana Toraja",lx:1073,ly:390.8,d:"M1087.2,403.9L1086.4,400.0L1084.7,398.7L1084.9,395.8L1082.7,390.7L1080.9,389.8L1079.1,390.1L1077.1,386.0L1075.6,385.2L1073.2,385.8L1071.3,384.3L1072.0,380.1L1071.6,377.2L1067.3,376.8L1066.6,379.0L1067.1,380.1L1065.9,383.3L1067.0,385.6L1066.5,387.6L1067.8,390.6L1069.5,392.6L1065.3,393.9L1064.3,395.3L1062.4,396.1L1059.8,395.8L1058.8,397.3L1061.0,400.2L1062.9,400.5L1066.2,399.5L1068.7,400.3L1071.0,403.8L1072.3,404.7L1073.5,403.6L1073.7,400.6L1077.4,398.5L1078.0,399.4L1082.1,399.4L1082.6,400.4L1085.3,401.0L1087.2,403.9Z"},
    {id:"w7322",code:"648584",name:"Luwu Utara",lx:1092.7,ly:363.1,d:"M1097.9,383.9L1100.5,382.1L1104.9,380.3L1106.8,378.3L1108.5,377.6L1110.4,374.9L1114.0,373.3L1110.4,364.4L1109.0,362.9L1108.1,360.7L1108.6,359.7L1107.6,357.3L1105.9,355.1L1108.1,350.6L1107.8,349.0L1106.3,347.9L1103.7,343.3L1102.3,343.2L1099.8,344.1L1099.6,346.0L1098.1,345.9L1095.6,343.7L1093.3,342.8L1091.1,344.0L1089.6,342.8L1087.4,343.0L1085.3,342.4L1084.2,344.1L1081.1,346.7L1079.8,345.1L1077.5,346.8L1076.9,349.1L1072.9,350.5L1074.4,353.9L1071.4,356.4L1071.9,360.4L1073.5,364.6L1072.9,366.9L1074.4,367.6L1075.0,369.8L1078.9,371.9L1078.4,373.3L1080.5,377.5L1081.4,375.7L1084.5,374.6L1089.0,374.5L1090.0,373.2L1096.3,380.1L1097.9,383.9Z"},
    {id:"w7324",code:"669119",name:"Luwu Timur",lx:1134.5,ly:366.9,d:"M1158.1,383.5L1158.3,380.8L1159.7,379.4L1160.1,377.1L1162.6,374.0L1163.1,372.2L1160.3,370.5L1158.3,367.8L1156.4,366.3L1154.4,367.2L1153.8,365.6L1148.2,361.9L1146.0,362.1L1141.3,360.9L1140.0,361.8L1138.9,360.3L1136.8,360.6L1134.8,362.0L1132.7,360.5L1133.6,356.5L1131.1,355.8L1128.7,356.2L1127.1,355.3L1124.0,355.9L1121.9,353.8L1119.4,353.6L1117.8,354.8L1116.9,353.4L1115.1,352.6L1113.0,349.0L1111.7,348.5L1109.5,345.3L1108.2,345.6L1108.1,350.6L1105.9,355.1L1107.6,357.3L1108.6,359.7L1108.1,360.7L1109.0,362.9L1110.4,364.4L1114.0,373.3L1114.4,372.6L1118.1,371.4L1120.9,371.2L1122.0,372.5L1124.5,372.3L1130.6,374.5L1133.1,375.7L1128.4,380.9L1129.4,382.0L1128.5,380.8L1130.4,378.7L1132.5,377.9L1135.6,379.7L1145.9,388.4L1149.0,388.3L1150.7,385.3L1156.6,383.2L1158.1,383.5Z"},
    {id:"w7326",code:"192520",name:"Toraja Utara",lx:1080.3,ly:382.8,d:"M1084.9,395.8L1085.8,395.2L1086.5,390.2L1089.2,389.1L1082.9,378.2L1080.5,377.5L1078.4,373.3L1078.9,371.9L1075.0,369.8L1074.3,370.8L1074.8,373.7L1074.5,375.4L1071.6,377.2L1072.0,380.1L1071.3,384.3L1073.2,385.8L1075.6,385.2L1077.1,386.0L1079.1,390.1L1080.9,389.8L1082.7,390.7L1084.9,395.8Z"},
    {id:"w7371",code:"431711",name:"Kota Makassar",lx:1062,ly:481.4,d:"M1059.6,485.2L1060.0,483.6L1064.4,483.3L1065.4,480.4L1065.0,477.9L1062.8,477.7L1061.4,479.4L1059.8,480.0L1058.7,481.9L1058.6,484.2L1059.6,485.2Z"},
    {id:"w7372",code:"450752",name:"Kota Pare Pare",lx:1071.1,ly:432.3,d:"M1068.9,434.3L1073.3,434.8L1073.2,433.4L1071.3,431.7L1070.8,429.7L1069.6,430.6L1068.9,434.3Z"},
    {id:"w7373",code:"662710",name:"Kota Palopo",lx:1091.5,ly:386.8,d:"M1089.2,389.1L1090.8,390.8L1095.4,389.7L1094.7,385.9L1094.9,383.8L1093.3,382.7L1089.5,384.3L1087.6,385.7L1087.7,387.1L1089.2,389.1Z"}
  ]
};

;

/* ===== V2 Multi-Select 10 Filter, Unified 5-Col KPI + Komposisi, Peta SulSel, & Peringkat ===== */
let _msBuilt=false,_msOpen="",_mapInited=false,_mapReg="all",_mapVb=[...SULSEL_MAP.viewBox],_mapSatStats=new Map();

function sortedDimVals(k){
  const vals=[...new Set(X.map(FK[k]))];
  if(k==="sat")return vals.sort((a,b)=>{const A=satName(a),B=satName(b),ka=A.startsWith("Kanwil"),kb=B.startsWith("Kanwil");return ka?-1:kb?1:A.localeCompare(B)});
  if(k==="unit")return vals.sort((a,b)=>UO(a)-UO(b));
  return vals.sort((a,b)=>String(a).localeCompare(String(b)));
}
function initFilters(){
  const mkSlot=(k)=>`<div class="ms" data-fk="${k}"><label for="msb-${k}">${esc(FL[k])}</label><button type="button" class="box" id="msb-${k}" aria-expanded="false">Semua</button><div class="pop"><input type="search" placeholder="Cari ${esc(FL[k].toLowerCase())}…"><div class="list"></div><div class="bar"><button type="button" data-ms-all="${k}">Pilih tampil</button>${k==="kat"?'<button type="button" data-ms-pn="1">Semua PN</button>':""}<button type="button" data-ms-clr="${k}">Kosongkan</button></div></div></div>`;
  setH("#filters-r1",FDIMS.slice(0,5).map(mkSlot).join(""));
  setH("#filters-r2",FDIMS.slice(5,10).map(mkSlot).join(""));
  _msBuilt=true;
}
function popMsList(k){
  const el=$(`.ms[data-fk="${k}"]`);if(!el)return;
  const allVals=sortedDimVals(k),av=curCross().avail[k]||new Set(),sel=st.f[k]||new Set();
  const qIn=el.querySelector('.pop input[type="search"]');
  const q=(qIn?qIn.value:"").trim().toLowerCase();
  const visVals=allVals.filter(v=>{
    if(!av.has(v)&&!sel.has(v))return false;
    if(!q)return true;
    return(v+" "+LB[k](v)).toLowerCase().includes(q);
  });
  const listEl=el.querySelector(".list");
  if(listEl){
    const sc=listEl.scrollTop;
    const cap=visVals.slice(0,400);
    let h=cap.map(v=>{
      const chk=sel.has(v)?" checked":"";
      const lbl=LB[k](v);
      return `<label class="it"><input type="checkbox" data-fval="${esc(v)}"${chk}><span>${esc(lbl)}</span></label>`;
    }).join("")||'<div class="sub" style="padding:10px 12px">Tidak ada pilihan cocok.</div>';
    if(visVals.length>400)h+=`<div class="sub" style="padding:6px 12px">Menampilkan 400 dari ${visVals.length}; ketik untuk mempersempit.</div>`;
    listEl.innerHTML=h;
    listEl.scrollTop=sc;
  }
  const lb=el.querySelector("label"),avCnt=allVals.filter(v=>av.has(v)).length;
  if(lb)lb.textContent=avCnt<allVals.length?`${FL[k]} (${avCnt}/${allVals.length})`:FL[k];
  const box=el.querySelector(".box");
  if(box){
    const arr=[...sel];
    box.textContent=!arr.length?"Semua":(arr.length===1?LB[k](arr[0]):`${arr.length} dipilih`);
    box.classList.toggle("sel",arr.length>0);
    box.title=arr.map(v=>LB[k](v)).join(", ");
  }
}
function pop(){
  if(!_msBuilt)initFilters();
  FDIMS.forEach(popMsList);
}

function showTip(ev,html){
  const tp=$("#tip-box");if(!tp)return;
  tp.innerHTML=html;tp.style.display="block";tp.setAttribute("aria-hidden","false");
  const w=tp.offsetWidth||220,h=tp.offsetHeight||70;
  let x=(ev.clientX||0)+14,y=(ev.clientY||0)+14;
  if(x+w>window.innerWidth-10)x=Math.max(8,window.innerWidth-w-10);
  if(y+h>window.innerHeight-10)y=Math.max(8,(ev.clientY||0)-h-12);
  tp.style.left=x+"px";tp.style.top=y+"px";
}
function hideTip(){const tp=$("#tip-box");if(tp){tp.style.display="none";tp.setAttribute("aria-hidden","true")}}

function renderV2Summary(){
  const F=curF(),sp2dP=tsum(F,"p"),rl=tsum(F,"r"),ns=new Set(F.map(x=>x.si)).size;
  const adkS=typeof window.getAdkFilterSummary==="function"?window.getAdkFilterSummary():null;
  let pt=sp2dP,bl=0,pe=sp2dP,ptTag="SP2D",peTag="SP2D",ptNote="dari pagu SP2D (ADK belum penuh)",blNote="belum tercover semua ADK",peNote="pagu efektif SP2D";
  if(adkS&&adkS.allCovered){
    pt=adkS.adkPagu;bl=adkS.adkBlk;pe=adkS.adkEf;
    ptTag="ADK";peTag="ADK";
    ptNote="sebelum blokir · "+adkS.covLbl;
    blNote=`${pf(pc(bl,pt))} dari pagu total`+(adkS.f&&fSize(adkS.f.sd)&&adkS.unmappedBlk>0?" (+blm ber-SD)":"");
    peNote=adkS.efMatch?"pagu total − blokir · cocok SP2D ✓":`pagu total − blokir (SP2D ${fmtBig(sp2dP)})`;
  }else if(adkS&&adkS.loaded.length){
    bl=adkS.adkBlk;
    ptNote=`SP2D aktif · ADK ${adkS.loaded.length}/${adkS.targetCodes.length} satker`;
    blNote=`${pf(pc(bl,adkS.adkPagu))} dari ${adkS.loaded.length}/${adkS.targetCodes.length} ADK satker`;
    peNote=`parsial ADK: ${fmtBig(adkS.adkEf)} (${adkS.loaded.length}/${adkS.targetCodes.length})`;
  }
  const sisa=sp2dP-rl,v=pc(rl,sp2dP>0?sp2dP:pe),sk=skalaOf(v,(sp2dP>0||pe>0));
  const setKpi=(id,val,cpVal)=>{const el=$(id);if(!el)return;el.textContent=val;el.dataset.copy=cpVal;el.title="Klik untuk menyalin: "+cpVal};
  setKpi("#kpi-pt-val",fmtBig(pt),"Rp "+rp(pt));
  setKpi("#kpi-bl-val",fmtBig(bl),"Rp "+rp(bl));
  setKpi("#kpi-pe-val",fmtBig(pe),"Rp "+rp(pe));
  setKpi("#kpi-rl-val",fmtBig(rl),"Rp "+rp(rl));
  setKpi("#kpi-pc-val",(sp2dP>0||pe>0)?pf(v):"–",(sp2dP>0||pe>0)?pf(v):"0,00%");
  setT("#kpi-pt-tag",ptTag);setT("#kpi-pt-note",ptNote);
  setT("#kpi-bl-note",blNote);
  setT("#kpi-pe-tag",peTag);setT("#kpi-pe-note",peNote);
  const fd=fdate(),daily=fd&&fd.days>0&&sisa>0?` · ${cp(sisa/fd.days)}/hr`:"";
  setT("#kpi-rl-note",`sisa ${fmtBig(sisa)}${daily}`);
  setT("#kpi-pc-note",`terhadap pagu efektif (${ns} satker)`);
  setT("#kpi-kelas-txt","Kelas "+sk.t);
  const kpiDot=$("#kpi-kelas-pill i");if(kpiDot)kpiDot.style.background=sk.isi;
  const fill=$("#kpi-meter-fill");if(fill)fill.style.width=Math.min(100,Math.max(0,v)).toFixed(2)+"%";
  const mk=$("#kpi-meter-mark");
  if(mk&&fd){
    const pctTime=Math.min(100,Math.max(0,(365-Math.max(0,fd.days))/365*100));
    mk.hidden=false;mk.style.left=pctTime.toFixed(1)+"%";mk.title=`Acuan waktu berjalan: ${pf(pctTime)}`;
  }

  // Proportional composition stacked bar
  const bTot=pt>0?pt:(sp2dP+bl);
  const rSeg=Math.max(0,Math.min(rl,sp2dP>0?sp2dP:pe));
  const sSeg=Math.max(0,(sp2dP>0?sp2dP:pe)-rl);
  const bSeg=Math.max(0,bl);
  const efSpan=Math.max(0,bTot-bSeg);
  setT("#kmpJudul",`Isi pagu total Rp ${rp(bTot)}`);
  const kur=$("#kmpKurung");
  if(kur)kur.style.width=bTot>0?`calc(${(efSpan/bTot*100).toFixed(3)}% - 2px)`:"0%";
  setT("#kmpKurungTxt",`Pagu efektif ${fmtBig(efSpan)}`);
  const sR=$("#kmpR"),sS=$("#kmpS"),sB=$("#kmpB");
  if(sR){sR.style.flex=`${Math.max(0,rSeg)} 1 0`;sR.style.display=rSeg>0?"":"none";sR.dataset.tip=`<b>Realisasi (SP2D)</b>Rp ${rp(rl)} (${pf(pc(rl,bTot))} dari pagu total)`}
  if(sS){sS.style.flex=`${Math.max(0,sSeg)} 1 0`;sS.style.display=sSeg>0?"":"none";sS.dataset.tip=`<b>Sisa pagu efektif</b>Rp ${rp(sisa)} (${pf(pc(sisa,bTot))} dari pagu total)`}
  if(sB){sB.style.flex=`${Math.max(0,bSeg)} 1 0`;sB.style.display=bSeg>0?"":"none";sB.dataset.tip=`<b>Blokir (ADK)</b>Rp ${rp(bl)} (${pf(pc(bl,bTot))} dari pagu total)`}
  setH("#kmpLegenda",`<span class="kmp-leg-it"><i class="kmp-dot" style="background:var(--c-real)"></i>Realisasi <b>${fmtBig(rl)}</b></span><span class="kmp-leg-it"><i class="kmp-dot seg-sisa"></i>Sisa pagu efektif <b>${fmtBig(sisa)}</b></span><span class="kmp-leg-it"><i class="kmp-dot" style="background:var(--c-blokir)"></i>Blokir <b>${fmtBig(bl)}</b></span>`);
  const km=$("#kpi-mini");if(km)km.innerHTML=`<div class="kpi-mini-items"><span>Pagu Efektif: ${cp(sp2dP)}</span><span class="g">Realisasi: ${cp(rl)}</span><span class="a">Blokir: ${cp(bl)}</span><span class="${cl(v)}">Serapan: ${pf(v)}</span></div><span class="sub">${ns} satker</span>`;
}
const fSize=v=>v instanceof Set?v.size:(v?1:0);
window.renderV2Summary=renderV2Summary;

function setSvgViewBox(vb){
  _mapVb=[...vb];
  const svg=$("#petaID");if(svg)svg.setAttribute("viewBox",vb.map(n=>n.toFixed(1)).join(" "));
  const rst=$("#map-zrst");
  if(rst){const df=SULSEL_MAP.viewBox;rst.disabled=Math.abs(vb[0]-df[0])<0.5&&Math.abs(vb[1]-df[1])<0.5&&Math.abs(vb[2]-df[2])<0.5}
}
function initPeta(){
  if(_mapInited)return;_mapInited=true;
  const svg=$("#petaID");
  if(svg){
    svg.innerHTML=`<g id="wilayah">`+SULSEL_MAP.paths.map(p=>`<path id="${p.id}" class="kab" data-code="${p.code}" data-name="${esc(p.name)}" d="${p.d}"/>`).join("")+`</g>`;
    setSvgViewBox(SULSEL_MAP.viewBox);
  }
  setH("#map-regions",SULSEL_MAP.regions.map(r=>`<button type="button" class="map-reg-pill${r.id===_mapReg?" on":""}" data-mreg="${r.id}">${esc(r.l)}</button>`).join(""));
  setH("#peta-legenda",SKALA.map(s=>`<span class="map-leg-it"><i class="map-leg-sw" style="background:${s.isi}"></i>${s.t}</span>`).join("")+`<span class="map-leg-it"><i class="map-leg-sw" style="background:var(--map-empty)"></i>tanpa data</span>`);
}
function renderPeta(F){
  initPeta();
  const adkSat=typeof window.getAdkGroupBy==="function"?window.getAdkGroupBy(d=>d.code,st.f):new Map();
  const bySat=new Map();
  for(const x of F){
    let o=bySat.get(x.code);if(!o){o={p:0,r:0};bySat.set(x.code,o)}
    o.p+=x.p;o.r+=x.r;
  }
  _mapSatStats.clear();
  for(const[code,name]of SAT){
    const c=String(code),sp=bySat.get(c)||{p:0,r:0},ad=adkSat.get(c),hasAdk=typeof ADKS!=="undefined"&&!!ADKS[c];
    const pe=sp.p>0?sp.p:(ad?ad.pe:0),rl=sp.r,bl=ad?ad.bl:0,pt=hasAdk&&ad?ad.pt:(sp.p+bl);
    const v=pe>0?pc(rl,pe):null;
    _mapSatStats.set(c,{code:c,name,pt,bl,pe,rl,sisa:pe-rl,v,hasAdk});
  }
  const hasSel=st.f.sat.size>0;
  document.querySelectorAll("#petaID path.kab").forEach(p=>{
    const c=p.dataset.code,s=_mapSatStats.get(c);
    const sk=s?skalaOf(s.v,s.pe>0):KOSONG;
    p.style.fill=sk===KOSONG?"":sk.isi;
    p.classList.toggle("sel",hasSel&&st.f.sat.has(c));
    p.classList.toggle("dim",hasSel&&!st.f.sat.has(c));
  });
  const kw=_mapSatStats.get("431705"),kwEl=$("#peta-kanwil-chip");
  if(kwEl&&kw){
    const hasP=kw.pe>0,vStr=hasP?pf(kw.v):"–";
    kwEl.classList.toggle("sel",hasSel&&st.f.sat.has("431705"));
    kwEl.classList.toggle("dim",hasSel&&!st.f.sat.has("431705"));
    kwEl.innerHTML=`<div class="kanwil-card-top"><span>Kanwil BPN Sulsel</span><span class="kanwil-card-pct" style="${pillCss(kw.v,hasP)}">${vStr}</span></div><div class="kanwil-card-sub">Real: ${fmtBig(kw.rl)} / Efektif: ${fmtBig(kw.pe)}</div>`;
  }
}

function renderRank(F){
  const list=$("#rank-list"),tt=$("#rank-title");if(!list)return;
  const m=st.rmode||"sat";
  const lbls={sat:"% Realisasi per Satker",unit:"% Realisasi per Seksi / Bidang",sd:"% Realisasi per Sumber Dana"};
  if(tt)tt.textContent=lbls[m]||"% Realisasi";
  const kf=FK[m],rows=grp(F,kf).filter(o=>o.p>0||o.r>0).map(o=>{
    const v=pc(o.r,o.p);
    return{k:o.k,lbl:LB[m](o.k),p:o.p,r:o.r,v};
  });
  rows.sort((a,b)=>(b.v-a.v)*st.rsort);
  const sel=st.f[m]||new Set();
  if(!rows.length){list.innerHTML='<div class="sub">Tidak ada data pada filter ini.</div>';return}
  list.innerHTML=rows.map((o,i)=>{
    const sk=skalaOf(o.v,o.p>0),clr=skalaColor(o.v,o.p>0),w=Math.min(100,Math.max(1,o.v));
    const isSel=sel.has(o.k);
    return `<div class="rank-row${isSel?" sel":""}" data-rdim="${m}" data-rk="${esc(o.k)}" title="${esc(o.lbl)}: ${pf(o.v)} (${cp(o.r)} / ${cp(o.p)})"><span class="rank-no">${i+1}</span><span class="rank-name">${esc(o.lbl)}</span><span class="rank-val" style="color:${clr}">${pf(o.v)}</span><div class="rank-bar-wrap"><div class="rank-track"><div class="rank-fill" style="width:${w}%;background:${sk.isi}"></div></div><span class="rank-meta">${fmtBig(o.r)} / ${fmtBig(o.p)}</span></div></div>`;
  }).join("");
}
function bukaTab(t){
  const tabs=["ringkas","peta","peringkat","rincian","filter"];
  if(!tabs.includes(t))t="ringkas";
  document.body.dataset.tampil=t;
  document.querySelectorAll("#tabbar [data-tab-mob]").forEach(a=>{
    const on=a.dataset.tabMob===t;
    a.classList.toggle("current",on);
    if(on)a.setAttribute("aria-current","page");else a.removeAttribute("aria-current");
  });
  if(window.innerWidth<=760)window.scrollTo({top:0,behavior:"auto"});
}

;

window.__DSB_S2=1;
function sdOrder(){
  const s=new Set();for(const x of X)s.add(x.sd);
  return["A","B","D"].filter(k=>s.has(k)).concat([...s].filter(k=>k!=="A"&&k!=="B"&&k!=="D").sort());
}
function table(F){
  const q=st.q.trim().toLowerCase(),t=st.tab,k=st.ts,dr=st.td,full=st.detMode==="full";
  if(t==="shat3"&&typeof renderShat3==="function"){renderShat3(F);return}
  const s3=$("#shat3-summary");if(s3){s3.hidden=true;s3.innerHTML=""}
  const spdf=$("#shat3-pdf");if(spdf)spdf.style.display="none";
  const sfis=$("#shat3-fisik-up");if(sfis)sfis.style.display="none";
  const tm0=$("#tab-mode");if(tm0)tm0.style.display=(t==="ro"||t==="sat")?"none":"";
  const exAll=$("#tr-expand-all"),coAll=$("#tr-collapse-all");
  if(exAll)exAll.style.display=(t==="tree"||t==="ro"||t==="sat")?"":"none";
  if(coAll)coAll.style.display=(t==="tree"||t==="ro"||t==="sat")?"":"none";
  const thEl=$("#th");if(thEl)thEl.className="";
  const totP=F.reduce((a,x)=>a+x.p,0),hasCoa=F.some(x=>x.coaN!==null);
  const sds=sdOrder(),sdName=sd=>(M.SD[sd]?M.SD[sd][0]:sd);
  const srt=(a,b)=>{const av=k==="c"&&t==="tree"?a.uk||a.c:a[k],bv=k==="c"&&t==="tree"?b.uk||b.c:b[k];if(av==null&&bv==null)return 0;if(av==null)return 1;if(bv==null)return -1;return typeof av==="string"?av.localeCompare(bv)*dr:(av-bv)*dr};

  const buildSdBy=(items,kf)=>{
    const m=new Map();
    for(const x of items){
      const key=kf(x);let mp=m.get(key);if(!mp){mp=new Map();m.set(key,mp)}
      let o=mp.get(x.sd);if(!o){o={p:0,r:0};mp.set(x.sd,o)}
      o.p+=x.p;o.r+=x.r;
    }
    return m;
  };

  if(t==="ro"||t==="sat"){
    const isRo=t==="ro";
    const adkMap=typeof window.getAdkGroupBy==="function"?window.getAdkGroupBy(isRo?(d=>d.ro):(d=>d.code),st.f):new Map();
    const spSdMap=buildSdBy(F,isRo?(x=>x.so):(x=>x.code));
    const hasAllAdk=SAT.every(s=>typeof ADKS!=="undefined"&&ADKS[String(s[0])]);
    const matchX=x=>!q||(x.code+" "+x.sn+" "+x.so+" "+x.un+" "+x.ak+" "+x.akNm+" "+x.sdNm+" "+x.u).toLowerCase().includes(q)||(x.det&&x.det.some(d=>String(d[0]||"").toLowerCase().includes(q)));
    const parents=grpDet(F,isRo?(x=>x.so):(x=>x.code)).map(g=>{
      const ad=adkMap.get(g.k),spSd=spSdMap.get(g.k)||new Map();
      const hasAdk=!!ad&&(hasAllAdk||(!isRo&&typeof ADKS!=="undefined"&&!!ADKS[g.k]));
      const pt=hasAdk?ad.pt:(g.p+(ad?ad.bl:0)),bl=hasAdk?ad.bl:0,pe=g.p,r=g.r,s=pe-r,v=pc(r,pe);
      const sdData={};
      sds.forEach(sd=>{
        const a=ad&&ad.bySd?ad.bySd.get(sd):null,sp=spSd.get(sd)||{p:0,r:0};
        sdData[sd]={pt:hasAdk&&a?a.pt:(sp.p+(a?a.bl:0)),bl:hasAdk&&a?a.bl:0,pe:sp.p,r:sp.r,s:sp.p-sp.r};
      });
      const inf=isRo?soi(g.k):null;
      const lbl=isRo?`${g.k} · ${inf[0]||""}`:satName(g.k);
      const katTxt=isRo?(inf[5]||NT):"",ouTxt=isRo?(inf[7]||""):"";
      const subRows=F.filter(x=>(isRo?x.so===g.k:x.code===g.k));
      const pSelfMatch=!q||(g.k+" "+lbl+" "+katTxt+" "+ouTxt).toLowerCase().includes(q);
      const chMatch=q?subRows.filter(matchX):subRows;
      if(q&&!pSelfMatch&&!chMatch.length)return null;
      return{lvl:0,k:g.k,lbl,kat:katTxt,ou:ouTxt,n:isRo?g.s.size:g.so.size,pt,bl,pe,p:pe,r,s,v,hasAdk,sdData,subRows:pSelfMatch?subRows:chMatch,autoOpen:Boolean(q&&!pSelfMatch&&chMatch.length)};
    }).filter(Boolean);
    parents.sort((a,b)=>{const av=a[k],bv=b[k];return typeof av==="string"?av.localeCompare(bv)*dr:((av||0)-(bv||0))*dr});

    const outRows=[];
    const openKey=gk=>(isRo?"ro|":"sat|")+gk;
    for(const pa of parents){
      const isOp=pa.autoOpen||st.open.has(openKey(pa.k));
      outRows.push({...pa,isOpen:isOp});
      if(!isOp)continue;
      if(isRo){
        const chMap=grp(pa.subRows,x=>x.code);
        const adCh=typeof window.getAdkGroupBy==="function"?window.getAdkGroupBy(d=>d.ro+"|"+d.code,st.f):new Map();
        const chSdMap=buildSdBy(pa.subRows,x=>x.code);
        const kids=chMap.map(cg=>{
          const a=adCh.get(pa.k+"|"+cg.k),spSd=chSdMap.get(cg.k)||new Map();
          const hasA=typeof ADKS!=="undefined"&&!!ADKS[cg.k];
          const cpt=hasA&&a?a.pt:cg.p,cbl=hasA&&a?a.bl:0,cpe=cg.p,cr=cg.r,cs=cpe-cr,cv=pc(cr,cpe);
          const sdData={};sds.forEach(sd=>{const as=a&&a.bySd?a.bySd.get(sd):null,sp=spSd.get(sd)||{p:0,r:0};sdData[sd]={pt:hasA&&as?as.pt:sp.p,bl:hasA&&as?as.bl:0,pe:sp.p,r:sp.r,s:sp.p-sp.r}});
          const detRow=pa.subRows.filter(x=>x.code===cg.k);
          return{lvl:1,k:cg.k,lbl:`${cg.k} · ${satName(cg.k)}`,kat:"",ou:"",pt:cpt,bl:cbl,pe:cpe,p:cpe,r:cr,s:cs,v:cv,hasAdk:hasA,sdData,_detOne:detRow.length===1?detRow[0]:null};
        }).sort((a,b)=>b.p-a.p);
        outRows.push(...kids);
      }else{
        const chMap=grp(pa.subRows,x=>x.so);
        const adCh=typeof window.getAdkGroupBy==="function"?window.getAdkGroupBy(d=>d.code+"|"+d.ro,st.f):new Map();
        const hasA=typeof ADKS!=="undefined"&&!!ADKS[pa.k];
        const chSdMap=buildSdBy(pa.subRows,x=>x.so);
        const ros=chMap.map(cg=>{
          const a=adCh.get(pa.k+"|"+cg.k),spSd=chSdMap.get(cg.k)||new Map();
          const cpt=hasA&&a?a.pt:cg.p,cbl=hasA&&a?a.bl:0,cpe=cg.p,cr=cg.r,cs=cpe-cr,cv=pc(cr,cpe);
          const sdData={};sds.forEach(sd=>{const as=a&&a.bySd?a.bySd.get(sd):null,sp=spSd.get(sd)||{p:0,r:0};sdData[sd]={pt:hasA&&as?as.pt:sp.p,bl:hasA&&as?as.bl:0,pe:sp.p,r:sp.r,s:sp.p-sp.r}});
          const roSub=pa.subRows.filter(x=>x.so===cg.k);
          const op2Key=`sat|${pa.k}|${cg.k}`,isOp2=(q&&pa.autoOpen)||st.open2.has(op2Key);
          return{lvl:1,op2Key,isOp2,k:cg.k,lbl:`${cg.k} · ${soi(cg.k)[0]||""}`,kat:soi(cg.k)[5]||"",ou:"",pt:cpt,bl:cbl,pe:cpe,p:cpe,r:cr,s:cs,v:cv,hasAdk:hasA,sdData,roSub};
        }).sort((a,b)=>b.p-a.p);
        for(const rc of ros){
          outRows.push(rc);
          if(!rc.isOp2)continue;
          const adAk=typeof window.getAdkGroupBy==="function"?window.getAdkGroupBy(d=>d.code+"|"+d.ro+"|"+d.ak,st.f):new Map();
          const akRows=[...rc.roSub].sort((a,b)=>b.p-a.p);
          for(const ax of akRows){
            const a=adAk.get(ax.code+"|"+ax.so+"|"+ax.ak),as=a&&a.bySd?a.bySd.get(ax.sd):null;
            const apt=hasA&&as?as.pt:ax.p,abl=hasA&&as?as.bl:0;
            const sdData={};sds.forEach(sd=>{sdData[sd]=sd===ax.sd?{pt:apt,bl:abl,pe:ax.p,r:ax.r,s:ax.s}:{pt:0,bl:0,pe:0,r:0,s:0}});
            outRows.push({lvl:2,k:ax.ak,lbl:`${ax.ak} · ${ax.akNm||ax.un}`,kat:ax.sdCode,ou:"",pt:apt,bl:abl,pe:ax.p,p:ax.p,r:ax.r,s:ax.s,v:ax.v,hasAdk:hasA,sdData,_src:ax});
          }
        }
      }
    }

    const metHdr=(mk,lbl)=>{
      const op=st.sdOpen.has(mk),ar=st.ts===mk?(st.td<0?" ▼":" ▲"):"";
      return `<th class="n" data-s="${mk}" rowspan="${op?1:(st.sdOpen.size>0?2:1)}" colspan="${op?1+sds.length:1}"><button type="button" class="sd-exp-btn" data-sdcol="${mk}" title="${op?"Tutup rincian Sumber Dana":"Rinci per Sumber Dana"}">${op?"▾":"▸"}</button>${lbl}${ar}</th>`;
    };
    const mets=[["pt","Pagu total"],["bl","Blokir"],["pe","Pagu efektif"],["r","Realisasi"],["s","Sisa"]];
    const hasSubRow=st.sdOpen.size>0;
    const rsAttr=hasSubRow?' rowspan="2"':"";
    const row1Cols=`<th class="sticky-col"${rsAttr} data-s="lbl">${isRo?"Uraian RO (klik buka Satker)":"Satuan Kerja (klik buka RO → Akun)"}${st.ts==="lbl"?(st.td<0?" ▼":" ▲"):""}</th>${isRo?`<th${rsAttr}>Kat.</th>`:""}${mets.map(([mk,l])=>metHdr(mk,l)).join("")}<th class="n"${rsAttr} data-s="v">%${st.ts==="v"?(st.td<0?" ▼":" ▲"):""}</th>`;
    let row2Cols="";
    if(hasSubRow){
      row2Cols=`<tr class="th-sub">${mets.map(([mk])=>st.sdOpen.has(mk)?`<th class="n sd-sub">Total</th>`+sds.map(sd=>`<th class="n sd-sub">${esc(sdName(sd))}</th>`).join(""):"").join("")}</tr>`;
    }
    setH("#th",`<tr>${row1Cols}</tr>${row2Cols}`);

    const renderMetCells=(x,mk)=>{
      const val=x[mk];
      let c=`<td class="n${mk==="s"&&val<0?" neg":""}">${mk==="bl"&&!x.hasAdk&&!val?"–":rp(val)}</td>`;
      if(st.sdOpen.has(mk))c+=sds.map(sd=>`<td class="n sd-sub">${rp(x.sdData[sd][mk])}</td>`).join("");
      return c;
    };
    _visRows=outRows;
    setH("#tb",outRows.map((x,ri)=>{
      const cls=x.lvl===0?"p":(x.lvl===1?"a":"a2");
      const attr=x.lvl===0?` data-exp="${esc(openKey(x.k))}"`:(x.lvl===1&&x.op2Key?` data-exp2="${esc(x.op2Key)}"`:"");
      const ico=x.lvl===0?(x.isOpen?"▾ ":"▸ "):(x.lvl===1&&!isRo?(x.isOp2?"▾ ":"▸ "):"");
      const badge=x.lvl===0?` <span class="sub">(${x.n} ${isRo?"satker":"RO"})</span>`:"";
      const detBtn=x._src||x._detOne?` <button type="button" class="btn-det-mini" data-det="${ri}">Detail</button>`:"";
      const katCell=isRo?`<td>${x.kat?`<span class="tag ${x.kat==="PN"?"tPN":"tOU"}">${esc(x.kat)}</span>`:""}</td>`:"";
      return `<tr class="${cls}"${attr}><td class="sticky-col col-wrap">${ico}${esc(x.lbl)}${badge}${detBtn}</td>${katCell}${mets.map(([mk])=>renderMetCells(x,mk)).join("")}<td class="n"><span class="pct-badge" style="${pillCss(x.v,x.pe>0)}">${x.pe>0?pf(x.v):"–"}</span></td></tr>`;
    }).join("")||`<tr><td colspan="10">Tidak ada data.</td></tr>`);

    const tp=parents.reduce((a,x)=>a+x.pt,0),tblk=parents.reduce((a,x)=>a+x.bl,0),tpe=parents.reduce((a,x)=>a+x.pe,0),tr=parents.reduce((a,x)=>a+x.r,0),ts=tpe-tr,tv=pc(tr,tpe);
    const ftSds={};sds.forEach(sd=>{ftSds[sd]={pt:0,bl:0,pe:0,r:0,s:0};parents.forEach(pa=>{const d=pa.sdData[sd];ftSds[sd].pt+=d.pt;ftSds[sd].bl+=d.bl;ftSds[sd].pe+=d.pe;ftSds[sd].r+=d.r;ftSds[sd].s+=d.s})});
    const ftCell=(mk,tv0)=>{
      let s=`<td class="n${mk==="s"&&tv0<0?" neg":""}">${rp(tv0)}</td>`;
      if(st.sdOpen.has(mk))s+=sds.map(sd=>`<td class="n sd-sub">${rp(ftSds[sd][mk])}</td>`).join("");
      return s;
    };
    setH("#tf",`<tr><td class="sticky-col" colspan="${isRo?2:1}">Total (${nf.format(parents.length)} ${isRo?"RO":"Satker"})</td>${ftCell("pt",tp)}${ftCell("bl",tblk)}${ftCell("pe",tpe)}${ftCell("r",tr)}${ftCell("s",ts)}<td class="n"><span class="pct-badge" style="${pillCss(tv,tpe>0)}">${tpe>0?pf(tv):"–"}</span></td></tr>`);

    const expC=[["lbl",isRo?"RO / Uraian":"Satuan Kerja"],...(isRo?[["kat","Prioritas"]]:[]),["pt","Pagu Total"],["bl","Blokir"],["pe","Pagu Efektif"],["r","Realisasi"],["s","Sisa Pagu"],["v","Serapan (%)"]];
    lastTbl={cols:expC,rows:parents.map(x=>({...x,v:x.v})),all:expC,expCols:expC};
    setH("#pg","");
    const infoEl=$("#tbl-info");
    if(infoEl){
      const nSat=new Set(F.map(x=>x.code)).size,nSo=new Set(F.map(x=>x.so)).size,nAk=new Set(F.map(x=>x.ak)).size;
      const coaBadge=hasCoa?`COA Excel SP2D aktif (${nf.format(meta.raw||0)} baris)`:`Ringkasan agregat (${nf.format(RW.length)} baris)`;
      infoEl.innerHTML=`<span>Menampilkan <b>${nf.format(parents.length)}</b> ${isRo?"RO":"Satker"} (${nf.format(nSat)} satker · ${nf.format(nSo)} RO · ${nf.format(nAk)} akun) · Pagu Efektif <b>${cp(tpe)}</b> · Realisasi <b>${cp(tr)}</b> (<b>${pf(tv)}</b>)</span><span class="tbl-info-hint">${esc(coaBadge)}</span>`;
    }
    document.querySelectorAll("[data-tab]").forEach(b=>b.classList.toggle("on",b.dataset.tab===st.tab));
    return;
  }

  // Standard V1 tabs preserved cleanly (tree, kro, keg, prg, akun, rinci)
  let rows,cols,expCols;
  if(t==="rinci"){
    expCols=[["code","Kode Satker"],["a","Satuan Kerja"],["e","Seksi/Bidang"],["peng","Pengampu"],["pg","Kode Program"],["pgNm","Uraian Program"],["kg","Kode Kegiatan"],["kgNm","Uraian Kegiatan"],["kro","Kode KRO"],["kroNm","Uraian KRO"],["c","Kode Sub Output"],["d","Uraian Sub Output"],["kat","Kategori"],["klp","Kelompok Output"],["sif","Sifat"],["strat","Output Strategis"],["jb","Kode Jenis Belanja"],["jbNm","Jenis Belanja"],["ak","Kode Akun"],["akNm","Uraian Akun"],["sdCode","Kode Sumber Dana"],["sd","Sumber Dana"]];
    if(hasCoa)expCols.push(["coaN","Jml Baris COA"],["kppn","KPPN"],["komp","Komponen COA"]);
    cols=full?[["code","Kode Satker"],["a","Satuan Kerja"],["e","Seksi/Bidang"],["peng","Pengampu"],["pgLbl","Program"],["kgLbl","Kegiatan"],["kroLbl","KRO"],["c","Kode Sub Output"],["d","Uraian Sub Output"],["kat","Kategori"],["klp","Kelompok Output"],["sif","Sifat"],["strat","Output Strategis"],["jbLbl","Jenis Belanja"],["ak","Kode Akun"],["akNm","Uraian Akun"],["sd","Sumber Dana"],...(hasCoa?[["coaN","Baris COA"],["kppn","KPPN"],["komp","Komponen"]]:[])]:[["code","Kode"],["a","Satuan Kerja"],["e","Seksi/Bidang"],["c","Sub Output"],["d","Uraian Sub Output"],["ak","Kode Akun"],["akNm","Uraian Akun"],["sd","Sumber Dana"]];
    rows=F.map(x=>({_src:x,code:x.code,a:x.sn,e:x.u,peng:x.peng,pg:x.pg,pgNm:x.pgNm,pgLbl:x.pgLbl,kg:x.kg,kgNm:x.kgNm,kgLbl:x.kgLbl,kro:x.kro,kroNm:x.kroNm,kroLbl:x.kroLbl,c:x.so,d:x.un,kat:x.kat,klp:x.klp,sif:x.sif,strat:x.strat,jb:x.jb,jbNm:x.jbNm,jbLbl:x.jbLbl,ak:x.ak,akNm:x.akNm,k:x.ak+" "+x.akNm,sdCode:x.sdCode,sd:x.sdNm,coaN:x.coaN,kppn:x.kppn||"–",komp:x.komp||"–",p:x.p,pp:pc(x.p,totP),r:x.r,s:x.s,v:x.v,stLbl:x.stLbl,stCls:x.stCls}));
  }else if(t==="tree"){
    cols=full?[["c","Seksi/Bidang · Sub output"],["d","Uraian"],["kat","Kategori"],["sif","Sifat"],["n","Satker"]]:[["c","Seksi/Bidang · Sub output"],["d","Uraian"],["n","Satker"]];
    rows=[];
    const parents=grpDet(F,x=>x.u).map(g=>{
      const ch=grpDet(F.filter(x=>x.u===g.k),x=>x.so).map(o=>{
        const inf=soi(o.k),cs=o.p-o.r,cv=pc(o.r,o.p),[sl,sc]=rowStatus(o.p,o.r,cv);
        return{c:o.k,d:inf[0]||"",kat:inf[5]||NT,sif:inf[6]||NT,n:o.s.size,p:o.p,pp:pc(o.p,totP),r:o.r,s:cs,v:cv,stLbl:sl,stCls:sc,ch:1};
      });
      const ps=g.p-g.r,pv=pc(g.r,g.p),[psl,psc]=rowStatus(g.p,g.r,pv);
      return{c:(st.open.has(g.k)?"▾ ":"▸ ")+g.k,uk:g.k,d:ch.length+" sub output",kat:"",sif:"",n:g.s.size,p:g.p,pp:pc(g.p,totP),r:g.r,s:ps,v:pv,stLbl:psl,stCls:psc,pa:g.k,children:ch};
    });
    if(k==="c")parents.sort((a,b)=>(UO(a.uk)-UO(b.uk))*dr);else parents.sort(srt);
    for(const g of parents){const op=st.open.has(g.pa);rows.push(g);if(op){const ch=[...g.children];ch.sort(srt);for(const o of ch)rows.push(o)}}
  }else if(t==="kro"){
    cols=full?[["c","Kode KRO"],["d","Uraian KRO"],["pgLbl","Program"],["kgLbl","Kegiatan"],["n","Satker"],["nso","Sub Output"],["nak","Akun"]]:[["c","Kode KRO"],["d","Uraian KRO"],["n","Satker"]];
    rows=grpDet(F,x=>x.kro).map(g=>{const kg=g.k.slice(0,4),pg=[...new Set(F.filter(r=>r.kro===g.k).map(r=>r.pg))][0]||"";return{c:g.k,d:M.KRO[g.k]||"",pgLbl:pg+(M.PRG[pg]?" · "+M.PRG[pg]:""),kgLbl:kg+(M.KEG[kg]?" · "+M.KEG[kg]:""),n:g.s.size,nso:g.so.size,nak:g.ak.size,p:g.p,r:g.r}});
  }else if(t==="keg"){
    cols=full?[["c","Kode Kegiatan"],["d","Uraian Kegiatan"],["pgLbl","Program"],["n","Satker"],["nkro","KRO"],["nso","Sub Output"],["nak","Akun"]]:[["c","Kode kegiatan"],["d","Uraian kegiatan"],["n","Satker"]];
    rows=grpDet(F,x=>x.kg).map(g=>{const pg=[...new Set(F.filter(r=>r.kg===g.k).map(r=>r.pg))][0]||"";return{c:g.k,d:M.KEG[g.k]||"",pgLbl:pg+(M.PRG[pg]?" · "+M.PRG[pg]:""),n:g.s.size,nkro:g.kro.size,nso:g.so.size,nak:g.ak.size,p:g.p,r:g.r}});
  }else if(t==="prg"){
    cols=full?[["c","Kode Program"],["d","Uraian Program"],["n","Satker"],["nkeg","Kegiatan"],["nkro","KRO"],["nso","Sub Output"],["nak","Akun"]]:[["c","Kode program"],["d","Uraian program"],["n","Satker"]];
    rows=grpDet(F,x=>x.pg).map(g=>({c:g.k,d:M.PRG[g.k]||"",n:g.s.size,nkeg:g.kg.size,nkro:g.kro.size,nso:g.so.size,nak:g.ak.size,p:g.p,r:g.r}));
  }else{
    cols=full?[["c","Kode Akun"],["d","Uraian Akun"],["j","Jenis Belanja"],["n","Satker"],["nso","Sub Output"]]:[["c","Kode akun"],["d","Uraian akun"],["j","Jenis belanja"],["n","Satker"]];
    rows=grpDet(F,x=>x.ak).map(g=>({c:g.k,d:M.AK[g.k]||"",j:g.k.slice(0,2)+" · "+(M.JB[g.k.slice(0,2)]||""),n:g.s.size,nso:g.so.size,p:g.p,r:g.r}));
  }
  rows.forEach(x=>{if(x.s===undefined)x.s=x.p-x.r;if(x.v===undefined)x.v=pc(x.r,x.p);if(x.pp===undefined)x.pp=pc(x.p,totP);if(!x.stLbl){const[sl,sc]=rowStatus(x.p,x.r,x.v);x.stLbl=sl;x.stCls=sc}});
  if(q)rows=rows.filter(x=>Object.values(x).filter(v=>typeof v==="string").join(" ").toLowerCase().includes(q)||(x._src&&x._src.det&&x._src.det.some(d=>String(d[0]||"").toLowerCase().includes(q))));
  if(t!=="tree")rows.sort(srt);
  const metrics=(full||t==="rinci")?[["p","Pagu"],["pp","Porsi"],["r","Realisasi"],["s","Sisa pagu"],["v","Serapan"],["stLbl","Status"]]:[["p","Pagu"],["r","Realisasi"],["s","Sisa pagu"],["v","Serapan"]];
  const expMetrics=[["p","Pagu"],["pp","Porsi Pagu (%)"],["r","Realisasi"],["s","Sisa Pagu"],["v","Serapan (%)"],["stLbl","Status"]];
  const all=cols.concat(metrics),ar=x=>st.ts===x?(st.td<0?" ▼":" ▲"):"";
  lastTbl={cols,rows,all,expCols:(expCols||cols).concat(expMetrics)};
  const tm=$("#tab-mode");if(tm){tm.textContent=full?"Kolom: Semua":"Kolom: Ringkas";tm.classList.toggle("on-tog",full)}
  setH("#th","<tr>"+all.map(([x,l],ci)=>`<th data-s="${x}" class="${(NUM_COLS.has(x)?"n":"")+(ci===0?" sticky-col":"")}">${l}${ar(x)}</th>`).join("")+"</tr>");
  const ps=st.ps||25,pages=Math.max(1,Math.ceil(rows.length/ps));if(st.pg>=pages)st.pg=0;
  const vis=t==="rinci"?rows.slice(st.pg*ps,st.pg*ps+ps):rows;_visRows=vis;
  const cellCls=(y,x)=>NUM_COLS.has(y)?"n":(y==="d"||y==="k"||y==="akNm"||y==="strat")?"col-wrap":(y==="kgLbl"||y==="kroLbl"||y==="klp"||y==="pgLbl")?"col-mid":(y==="a"||y==="e"||y==="j"||y==="sd"||y==="peng"||y==="jbLbl")?"col-sm":(y==="c"||y==="code"||y==="ak"||y==="kppn"||y==="komp")&&((t!=="tree"||x.ch))?"col-code":"";
  const renderCell=(y,x,ci)=>`<td class="${cellCls(y,x)+(ci===0?" sticky-col":"")}">${y==="coaN"?(x.coaN===null?"–":nf.format(x.coaN)):(y==="kat"&&x.kat?`<span class="st-pill ${x.kat==="PN"?"pri":"mut"}">${esc(x.kat)}</span>`:esc(x[y]??""))}</td>`;
  const renderMet=(y,x,ri)=>{
    if(y==="p")return `<td class="n">${rp(x.p)}</td>`;if(y==="pp")return `<td class="n">${pf(x.pp)}</td>`;if(y==="r")return `<td class="n">${rp(x.r)}</td>`;
    if(y==="s")return `<td class="n${x.s<0?" neg":""}">${rp(x.s)}</td>`;
    if(y==="v")return `<td class="n"><span class="pct-badge" style="${pillCss(x.v,x.p>0)}">${x.p?pf(x.v):"–"}</span></td>`;
    if(y==="stLbl")return `<td><div class="st-det-cell"><span class="st-pill ${x.stCls}">${esc(x.stLbl)}</span>${t==="rinci"?`<button type="button" class="btn-det-mini" data-det="${ri}">Detail</button>`:""}</div></td>`;
    return "<td></td>";
  };
  setH("#tb",vis.map((x,ri)=>`<tr class="${x.pa?"pa":""}${x.ch?" ch":""}${t==="rinci"?" rinci-row":""}"${x.pa?` data-u="${esc(x.pa)}"`:""}${t==="rinci"?` data-ridx="${ri}"`:""}>`+cols.map(([y],ci)=>renderCell(y,x,ci)).join("")+metrics.map(([y])=>renderMet(y,x,ri)).join("")+`</tr>`).join("")||`<tr><td colspan="${all.length}">Tidak ada data.</td></tr>`);
  const top=t==="tree"?rows.filter(x=>x.pa):rows,tp=top.reduce((a,x)=>a+x.p,0),tr=top.reduce((a,x)=>a+x.r,0),ts=tp-tr,tv=pc(tr,tp),tpp=pc(tp,totP);
  const footMet=metrics.map(([y])=>y==="p"?`<td class="n">${rp(tp)}</td>`:y==="pp"?`<td class="n">${pf(tpp)}</td>`:y==="r"?`<td class="n">${rp(tr)}</td>`:y==="s"?`<td class="n${ts<0?" neg":""}">${rp(ts)}</td>`:y==="v"?`<td class="n"><span class="pct-badge" style="${pillCss(tv,tp>0)}">${pf(tv)}</span></td>`:`<td><span class="st-pill ${rowStatus(tp,tr,tv)[1]}">${esc(rowStatus(tp,tr,tv)[0])}</span></td>`).join("");
  setH("#tf",`<tr><td class="sticky-col" colspan="${cols.length}">Total (${nf.format(top.length)} baris)</td>${footMet}</tr>`);
  const infoEl=$("#tbl-info");
  if(infoEl){
    const nSat=new Set(F.map(x=>x.code)).size,nSo=new Set(F.map(x=>x.so)).size,nAk=new Set(F.map(x=>x.ak)).size;
    infoEl.innerHTML=`<span>Menampilkan <b>${nf.format(top.length)}</b> baris (${nf.format(nSat)} satker · ${nf.format(nSo)} sub output · ${nf.format(nAk)} akun) · Pagu <b>${cp(tp)}</b> · Realisasi <b>${cp(tr)}</b> (<b>${pf(tv)}</b>)</span><span class="tbl-info-hint">${t==="rinci"?"Klik baris untuk detail &amp; COA":""}</span>`;
  }
  setH("#pg",t==="rinci"?`<span>Halaman ${st.pg+1} dari ${pages} · ${nf.format(rows.length)} baris</span><label style="display:inline-flex;align-items:center;gap:4px">Per hal:<select id="pg-size" aria-label="Baris per halaman">${[25,50,100].map(n=>`<option value="${n}"${ps===n?" selected":""}>${n}</option>`).join("")}</select></label><button class="btn sm" data-pg="-9999" type="button">«</button><button class="btn sm" data-pg="-1" type="button">‹</button><button class="btn sm" data-pg="1" type="button">›</button><button class="btn sm" data-pg="9999" type="button">»</button>`:"");
  document.querySelectorAll("[data-tab]").forEach(b=>b.classList.toggle("on",b.dataset.tab===st.tab));
}

;

function expCsv(cols,rows,fname){
  const csvEsc=v=>{const s=String(v==null?"":v);return /[",\n\r;]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s};
  const hdr=cols.map(([,l])=>csvEsc(l)).join(",");
  const lines=rows.map(r=>cols.map(([k])=>csvEsc(k==="v"||k==="pp"?Number(r[k]||0).toFixed(2):(r[k]??""))).join(","));
  const blob=new Blob(["\uFEFF"+hdr+"\n"+lines.join("\n")],{type:"text/csv;charset=utf-8"});
  const u=URL.createObjectURL(blob),a=document.createElement("a");a.href=u;a.download=fname;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),1000);
}
const fdate=()=>{const m=/(\d{2})-(\d{2})-(\d{4})/.exec(meta.ts);if(!m)return null;const d=new Date(+m[3],+m[2]-1,+m[1]);return{txt:d.toLocaleDateString("id-ID",{day:"numeric",month:"long",year:"numeric"}),days:Math.round((new Date(+m[3],11,31)-d)/864e5),iso:m[3]+"-"+m[2]+"-"+m[1]}};
function sortHs(arr,cfg){if(!cfg.k)return arr;const k=cfg.k,d=cfg.d;return[...arr].sort((a,b)=>{const av=a[k],bv=b[k];if(av==null)return 1;if(bv==null)return -1;return typeof av==="string"?av.localeCompare(bv)*d:(av-bv)*d})}
function updateHsArrows(){document.querySelectorAll("[data-hs]").forEach(th=>{const[tbl,k]=th.dataset.hs.split(":"),cfg=st.hs[tbl];let t=th.textContent.replace(/ [▲▼]$/,"");if(cfg&&cfg.k===k)t+=(cfg.d<0?" ▼":" ▲");th.textContent=t})}

/* ===== Header, History Status & Footer ===== */
function head(){
  const srcEl=$("#src");
  if(srcEl){
    srcEl.textContent=`Peta Anggaran Terintegrasi · ${nf.format(meta.raw)} baris COA · ${nf.format(SAT.length)} satker`;
    srcEl.title=`${meta.src} · Data diunduh ${meta.ts} · ${nf.format(meta.raw)} baris sumber · pemetaan ${MAPSRC}`;
  }
  const fd=fdate(),dp=$("#data-pill");
  if(dp)dp.textContent="Data per "+(fd?fd.txt:String(meta.ts||"–"));
  const hsub=$("#hist-sub");if(hsub)hsub.textContent=isGAS?"Tersimpan di browser & arsip Riwayat_SP2D Google Drive":"Tersimpan di browser ini";
  const db=$("#days-badge");
  if(fd&&db){db.style.display="";const dy=fd.days;db.className="days-badge"+(dy<=30?" urgent":dy<=60?" warn":"");db.textContent=dy>=0?`⏳ ${dy} hari menuju akhir TA`:`✓ TA telah berakhir`}
  if(typeof renderHistoryTable==="function")renderHistoryTable();
  updateHsArrows();
}

function auditStat(){if(!AUD||!Array.isArray(AUD.c))return null;const CH=["Struktur Kode COA lengkap (16 segmen)","Kode COA konsisten dengan satker, akun, output, dan sumber dana","Tidak ada Kode COA ganda","Tidak ada pagu atau realisasi negatif","Sisa pagu = pagu dikurangi realisasi","Tidak ada realisasi tanpa pagu","Realisasi tidak melebihi pagu","Satuan kerja terdaftar pada pemetaan","Kode akun terdaftar pada pemetaan","Sub output terdaftar pada pemetaan","Sumber dana dan jenis belanja terdaftar","Setiap sub output memiliki Seksi/Bidang","Satu program per kegiatan","Rekonsiliasi total dengan berkas sumber"];
const rows=AUD.c.map((c,i)=>({l:CH[i],c,s:c===null?"Tidak diperiksa":c===0?"Sesuai":"Perlu ditelaah"}));
return{rows,ok:rows.filter(r=>r.c===0).length,w:rows.filter(r=>r.c>0).length,n:rows.filter(r=>r.c!==null).length}}

function auditView(){const a=auditStat();
if(!a){setT("#aus","Audit tidak tersedia untuk data ini.");setH("#ac","");setH("#ov","");setH("#ov_tf","");setT("#ov_s","");setT("#aus2","");return}
const ov=overF(),all=Array.isArray(AUD.over)?AUD.over:[],ex=all.reduce((s,l)=>s+l[5]-l[4],0),tp=RW.reduce((s,r)=>s+r[5],0);
setH("#aus",`Audit data: <b>${a.n}</b> pemeriksaan · <span class="oks">${a.ok} sesuai</span> · <b class="wn">${a.w} perlu ditelaah</b>`);
setT("#aus2",`Pemeriksaan dihitung atas seluruh ${nf.format(AUD.n||0)} baris sumber dan tidak terpengaruh filter. Pemeriksaan tidak mengubah angka apa pun. Pemetaan: ${MAPSRC}.`);
setH("#ac",sortHs(a.rows,st.hs.ac).map(r=>`<tr><td class="col-wrap">${esc(r.l)}</td><td class="n">${r.c===null?"–":nf.format(r.c)}</td><td><span class="st-pill ${r.c===0?"ok":r.c>0?"warn":"mut"}">${r.c===0?"✓ ":r.c>0?"⚠ ":""}${esc(r.s)}</span></td></tr>`).join(""));
const exF=ov.reduce((s,l)=>s+l[5]-l[4],0);
setT("#ov_s",all.length?`${all.length} baris di seluruh data (total selisih Rp ${rp(ex)}, ${pf(pc(ex,tp))} dari total pagu). Pada filter aktif: ${ov.length} baris (selisih Rp ${rp(exF)}). Nilai ditampilkan apa adanya dari berkas sumber dan tidak diubah. Menampilkan hingga 100 selisih terbesar.`:"Tidak ada baris dengan realisasi di atas pagu.");
const ovRows=ov.slice(0,100).map(l=>({sat:satName(l[0]),ak:l[1]+" "+(M.AK[l[1]]||""),so:l[2]+" "+(soi(l[2])[0]||""),p:l[4],r:l[5],d:l[5]-l[4]}));
setH("#ov",sortHs(ovRows,st.hs.ov).map(l=>`<tr><td>${esc(l.sat)}</td><td>${esc(l.ak)}</td><td>${esc(l.so)}</td><td class="n">${rp(l.p)}</td><td class="n">${rp(l.r)}</td><td class="n neg">+${rp(l.d)}</td></tr>`).join("")||'<tr><td colspan="6">Tidak ada data pada filter ini.</td></tr>');
const ovTf=$("#ov_tf");
if(ovTf){
  if(ov.length){
    const sp=ov.reduce((s,l)=>s+l[4],0),sr=ov.reduce((s,l)=>s+l[5],0);
    ovTf.innerHTML=`<tr><td colspan="3">Total (${nf.format(ov.length)} baris pada filter aktif)</td><td class="n">${rp(sp)}</td><td class="n">${rp(sr)}</td><td class="n neg">+${rp(exF)}</td></tr>`;
  }else ovTf.innerHTML="";
}
updateHsArrows()}

/* ===== Ingest Excel SP2D ===== */
function ingest(A,fname){const hi=A.findIndex(r=>r.includes("KODE SATKER")&&r.includes("KODE COA"));
if(hi<0)throw Error("Header kolom tidak ditemukan. Gunakan berkas berformat “Realisasi FA berdasarkan SP2D”.");
const H=A[hi].map(v=>String(v).trim()),ix=n=>{const i=H.indexOf(n);if(i<0)throw Error("Kolom “"+n+"” tidak ditemukan pada berkas.");return i};
const c={s:ix("KODE SATKER"),n:ix("DESKRIPSI SATKER"),a:ix("KODE AKUN"),o:ix("KODE OUTPUT"),d:ix("KODE SUMBER DANA"),c:ix("KODE COA"),p:ix("PAGU"),r:ix("REALISASI")},sI=H.indexOf("SISA PAGU");
const stdSet=new Set(["KODE SATKER","DESKRIPSI SATKER","KODE AKUN","KODE OUTPUT","KODE SUMBER DANA","KODE COA","PAGU","REALISASI","SISA PAGU"]);
const xIdx=[],xCols=[];H.forEach((h,idx)=>{if(h&&!stdSet.has(h)){xIdx.push(idx);xCols.push(h)}});
const m=A.slice(0,hi).flat().join(" ").match(/(\d{2}-\d{2}-\d{4})\s+(\d{2}:\d{2})/),sat=SAT.map(s=>[...s]),sx=new Map(sat.map((s,i)=>[String(s[0]),i])),ag=new Map(),detMap=new Map();
const S0=new Set(SAT0.map(s=>String(s[0]))),AKs=new Set(Object.keys(M.AK)),B={seg:0,mis:0,dup:0,neg:0,sis:0,p0:0,sat:new Set(),ak:new Set(),so:new Set(),sj:new Set(),sek:new Set()},cs=new Set(),kp=new Map(),ov=[];let raw=0,tp=0,tr=0;
for(let i=hi+1;i<A.length;i++){const r=A[i],code=String(r[c.s]).trim();if(!/^\d+$/.test(code))continue;raw++;
if(!sx.has(code)){sx.set(code,sat.length);sat.push([code,String(r[c.n]).trim()])}
const coa=String(r[c.c]).trim(),sg=coa.split("."),o=String(r[c.o]).trim(),so=o.slice(0,4)+"."+o.slice(4)+"."+(sg[12]||"000"),pg=(sg[3]||"").slice(-2),sdf=String(r[c.d]).trim(),sd=sdf.charAt(0),ak=String(r[c.a]).trim(),key=[code,ak,so,sd,pg].join("|"),P=pn(r[c.p]),Rv=pn(r[c.r]);
let e=ag.get(key);if(!e){e=[sx.get(code),ak,so,sd,pg,0,0];ag.set(key,e)}e[5]+=P;e[6]+=Rv;tp+=P;tr+=Rv;
let dl=detMap.get(key);if(!dl){dl=[];detMap.set(key,dl)}
const sisVal=sI>=0?pn(r[sI]):(P-Rv),dRow=[coa,sdf,P,Rv,sisVal];
if(xIdx.length){const exVals=xIdx.map(xi=>r[xi]==null?"":String(r[xi]).trim());if(exVals.some(Boolean))dRow.push(exVals)}
dl.push(dRow);
if(sg.length<16)B.seg++;if(sg[0]!==code||sg[2]!==ak||sg[4]!==o||sg[5]!==sdf)B.mis++;
if(cs.has(coa))B.dup++;else cs.add(coa);
if(P<0||Rv<0)B.neg++;if(sI>=0&&pn(r[sI])!==P-Rv)B.sis++;if(P===0&&Rv>0)B.p0++;if(Rv>P)ov.push([code,ak,so,sd,P,Rv]);
if(!S0.has(code))B.sat.add(code);if(!AKs.has(ak))B.ak.add(ak);
const inf=M.SO[so],kw=String(sat[sx.get(code)][1]).startsWith("Kanwil");if(!inf)B.so.add(so);else if(!(kw?inf[3]:inf[2]))B.sek.add(so);
if(!M.SD[sd])B.sj.add("sd"+sd);if(!M.JB[ak.slice(0,2)])B.sj.add("jb"+ak.slice(0,2));
const kg=o.slice(0,4);if(!kp.has(kg))kp.set(kg,new Set());kp.get(kg).add(pg)}
if(!raw)throw Error("Tidak ada baris data yang terbaca pada berkas.");
let sP=0,sR=0;for(const e of ag.values()){sP+=e[5];sR+=e[6]}
ov.sort((a,b)=>(b[5]-b[4])-(a[5]-a[4]));
const c14=[B.seg,B.mis,B.dup,B.neg,sI>=0?B.sis:null,B.p0,ov.length,B.sat.size,B.ak.size,B.so.size,B.sj.size,B.sek.size,[...kp.values()].filter(s=>s.size>1).length,(sP!==tp?1:0)+(sR!==tr?1:0)];
const outRows=[...ag].filter(([,e])=>e[5]||e[6]).map(([k,e])=>[e[0],e[1],e[2],e[3],e[4],e[5],e[6],detMap.get(k)||[]]);
return{SAT:sat,rows:outRows,meta:{src:fname,ts:m?m[1]+" "+m[2]+" WITA":"tidak tercantum",raw,hasCoa:true,xcols:xCols},aud:{n:raw,c:c14,over:ov.map(l=>[String(l[0]),l[1],l[2],l[3],l[4],l[5]])}}}

function save(){
  try{localStorage.setItem(LS,JSON.stringify({SAT,rows:RW,meta,hist,aud:AUD,isDefault:usingDefault}));return true}
  catch(e){
    try{localStorage.setItem(LS,JSON.stringify({SAT,rows:RW.map(r=>r.slice(0,7)),meta:{...meta,hasCoa:false,xcols:[],coaStripped:!!(meta&&meta.hasCoa)},hist,aud:AUD,isDefault:usingDefault}));return false}
    catch(e2){return false}
  }
}

function syncDatasetToServer(d,summary,rekapSatker,baseSummary,rawFile,localId){
  if(!isGAS)return;
  const doSync=tok=>{
    setSync(true,"Menyimpan ke Google Drive & Sheets…");
    GAS_BRIDGE.run()
      .withSuccessHandler(res=>{
        setSync(false);
        if(res&&res.success){
          const rd=res.data||{};
          if(rd.uploadId&&typeof migrateLocalSnap==="function")migrateLocalSnap(localId,rd.uploadId);
          if(Array.isArray(rd.history)){
            hist=typeof normHistList==="function"?normHistList(rd.history):rd.history;
            head();save();
          }
          toast("☁ Data & arsip riwayat tersimpan ke Google Drive.");
          if(rawFile&&rd.uploadId&&typeof archiveRawSp2dToDrive==="function"){
            archiveRawSp2dToDrive(rd.uploadId,rawFile,tok);
          }
        }else if(!window.handleAuthRejection(res,"Menyimpan data SP2D ke Google Drive & Sheets",t=>doSync(t))){
          toast("Gagal simpan ke server: "+esc(res&&res.message||""),true);
        }
      })
      .withFailureHandler(err=>{setSync(false);toast("Error server: "+esc(errTxt(err)),true)})
      .saveUploadedDataset({SAT:d.SAT,rows:d.rows,meta:d.meta,aud:d.aud,summary,rekapSatker,baseSummary},tok);
  };
  window.requireOperatorAuth("Menyimpan pembaruan data SP2D ke Google Drive & Sheets",doSync);
}

function upload(f){if(typeof _shat3NoteKey!=="undefined")_shat3NoteKey="";msg("Memproses “"+esc(f.name)+"”…",false,true);setTimeout(async()=>{try{await siapXlsx();
const wb=XLSX.read(new Uint8Array(await f.arrayBuffer()),{type:"array"}),A=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:true,defval:""}),d=ingest(A,f.name);
const o=RW.reduce((a,r)=>[a[0]+r[5],a[1]+r[6]],[0,0]),n=d.rows.reduce((a,r)=>[a[0]+r[5],a[1]+r[6]],[0,0]),dl=(x,y)=>(x-y>=0?"+":"-")+cp(Math.abs(x-y));
const pa=pc(n[1],n[0]),pb=pc(o[1],o[0]);
const baseP=ROWS0.reduce((a,r)=>a+r[5],0),baseR=ROWS0.reduce((a,r)=>a+r[6],0);
const baseSummary={src:BASE.src,ts:BASE.ts,pagu:baseP,realisasi:baseR,serapan:+pc(baseR,baseP).toFixed(2)};
const prevChr=hist.length?hist[hist.length-1]:{src:BASE.src,ts:BASE.ts,p:baseP,r:baseR};
const prevRef=prevChr.src+(prevChr.ts?" ("+prevChr.ts+")":"");
const dpChr=n[0]-Number(prevChr.p||0),drChr=n[1]-Number(prevChr.r||0),dvChr=+(pa-pc(Number(prevChr.r||0),Number(prevChr.p||0))).toFixed(2);
const localId="loc_"+Date.now()+"_"+Math.random().toString(36).slice(2,6);
if(typeof putLocalSnap==="function")putLocalSnap(localId,{SAT:d.SAT,rows:d.rows,meta:d.meta,aud:d.aud});
usingDefault=false;
hist=hist.map(h=>({...h,status:h.status==="Aktif"?"Sebelumnya":h.status}));
hist.push({id:localId,src:d.meta.src,ts:d.meta.ts,p:n[0],r:n[1],serapan:+pa.toFixed(2),user:secState.activeEmailMasked||"Operator",uploadedAt:new Date().toLocaleString("id-ID"),status:"Aktif",dp:dpChr,dr:drChr,dv:dvChr,prevRef,hasSnap:true,hasRaw:false,rawUrl:""});
apply(d);const sv=save();
if(isGAS){
  const rekapSatker=grp(X,x=>x.code).map(o=>({code:o.k,name:satName(o.k),p:o.p,r:o.r,v:pc(o.r,o.p)}));
  syncDatasetToServer(d,{pagu:n[0],realisasi:n[1],serapan:+pa.toFixed(2)},rekapSatker,baseSummary,f,localId);
}
const extraChr=(o[0]!==prevChr.p||o[1]!==prevChr.r)?`<br>Selisih terhadap pembaruan sebelumnya (<i>${esc(prevChr.src)}</i>): Pagu ${dl(n[0],prevChr.p)} · Realisasi ${dl(n[1],prevChr.r)} · Serapan ${dvChr>=0?"+":"-"}${Math.abs(dvChr).toFixed(2).replace(".",",")} poin.`:"";
msg(`<b>Data berhasil diperbarui</b> dari “${esc(f.name)}”: ${nf.format(d.meta.raw)} baris sumber, ${nf.format(d.SAT.length)} satuan kerja, diunduh ${esc(d.meta.ts)}.<br>Pagu ${cp(n[0])} (${dl(n[0],o[0])}) · Realisasi ${cp(n[1])} (${dl(n[1],o[1])}) · Serapan ${pf(pa)} (${pa-pb>=0?"+":"-"}${Math.abs(pa-pb).toFixed(2).replace(".",",")} poin) dibanding data aktif sebelumnya.${extraChr}${sv?"":"<br>Peringatan: kuota penyimpanan browser penuh sehingga salinan cache lokal tidak dapat disimpan."}`)}
catch(e){msg("<b>Pembaruan gagal.</b> "+esc(errTxt(e)),1)}},30)}
window.__DSB_S2_OK=1;

;

window.__DSB_S3=1;
const tsum=(a,k)=>a.reduce((s,x)=>s+x[k],0);
const PAL=["#6366f1","#a855f7","#f43f5e","#14b8a6","#f59e0b","#0ea5e9","#84cc16","#ec4899"];
function setTheme(t){
  try{document.documentElement.setAttribute("data-theme",t)}catch(e){}
  try{localStorage.setItem("dsb_theme",t)}catch(e){}
  const mc=$('meta[name="theme-color"]');if(mc)mc.setAttribute("content",t==="dark"?"#102238":"#f5f9ff");
  setT("#tg",t==="dark"?"☀":"🌙");
  if(X.length){const F=curF();renderPeta(F);renderRank(F)}
}

function render(){
 const F=curF(),P=tsum(F,"p"),Rl=tsum(F,"r"),V=pc(Rl,P),ns=new Set(F.map(x=>x.si)).size,nso=new Set(F.map(x=>x.so)).size;
 window.dashActiveSummary={P,Rl,V,ns,nso};
 if(typeof renderV2Summary==="function")renderV2Summary();
 pop();

 const actL=activeFilterLabels(),nAct=actL.length;
 const fc=$("#fchips");
 if(fc){
  if(nAct){
   fc.style.display="flex";
   fc.innerHTML=`<span class="sub">Filter aktif:</span>`+FDIMS.filter(k=>st.f[k].size>0).map(k=>{
    const arr=[...st.f[k]],lbl=arr.length===1?LB[k](arr[0]):`${arr.length} dipilih`;
    return `<span class="fchip" data-fclr="${k}">${esc(FL[k]+": "+lbl)} ✕</span>`;
   }).join("");
  }else{fc.style.display="none";fc.innerHTML=""}
 }
 const fbc=$("#fbar-cnt");
 if(fbc)fbc.textContent=nAct?nAct+" dimensi aktif":"Semua data (tanpa filter)";
 const tfb=$("#tab-filter-badge");
 if(tfb){tfb.hidden=!nAct;tfb.textContent=String(nAct)}
 ["#rs","#rs-top","#mob-rs-btn"].forEach(s=>{const b=$(s);if(b)b.disabled=!nAct});
 setT("#ringkas-scope",nAct?("Filter aktif: "+actL.slice(0,3).join(" · ")+(actL.length>3?" …":"")):`Cakupan: Seluruh ${SAT.length} Satker Provinsi Sulawesi Selatan`);

 renderPeta(F);
 renderRank(F);
 document.querySelectorAll("[data-rmode]").forEach(b=>b.classList.toggle("on",b.dataset.rmode===st.rmode));
 const rsBtn=$("#rank-sort");if(rsBtn)rsBtn.textContent=st.rsort>0?"↓":"↑";
 insights(F);table(F);auditView();
}
function resetAllFilters(){
  st.f=emptyF();st.q="";const q=$("#q");if(q)q.value="";st.pg=0;st.open.clear();st.open2.clear();
  FDIMS.forEach(k=>{const inEl=$(`.ms[data-fk="${k}"] .pop input[type="search"]`);if(inEl)inEl.value=""});
  render();
}
window.resetAllFilters=resetAllFilters;
function apply(d){SAT=d.SAT;RW=d.rows;meta=d.meta;AUD=d.aud||null;st.f=emptyF();st.pg=0;st.open.clear();st.open2.clear();build();initFilters();pop();head();render()}
/* ===== Ringkasan Eksekutif A4 (.lap), PDF, PPTX, XLSX ===== */
const JSPDF="https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js",PPTX="https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js",LP={};
const hasPdf=()=>!!(window.jspdf&&window.jspdf.jsPDF),hasPpt=()=>typeof PptxGenJS!=="undefined";
/* Pustaka Excel (±900 KB) dimuat saat dibutuhkan, bukan di setiap pembukaan dashboard. */
const XLSXCDN="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js",hasXlsx=()=>typeof XLSX!=="undefined";
window.siapXlsx=async function(){
 if(hasXlsx())return;
 try{await lib(XLSXCDN,hasXlsx)}
 catch(e){throw Error("Pustaka pembaca Excel tidak dapat dimuat. Periksa koneksi internet lalu coba lagi.")}
};
const lib=(u,chk)=>chk()?Promise.resolve():(LP[u]||(LP[u]=new Promise((res,rej)=>{const s=document.createElement("script");s.src=u;s.onload=()=>chk()?res():rej(Error("Pustaka gagal diinisialisasi"));s.onerror=()=>{delete LP[u];rej(Error("Pustaka pembuat file tidak dapat dimuat. Periksa koneksi internet."))};document.head.appendChild(s)})));
const plain=s=>s.replace(/\[\[|\]\]/g,""),G=(rows,kf)=>grp(rows,kf).map(o=>({...o,v:pc(o.r,o.p),s2:o.p-o.r})),TR=(l,o)=>[l,rp(o.p),rp(o.r),rp(o.s2),o.p?pf(o.v):"–"];
const units=o=>[...o.u].sort((a,b)=>UO(a)-UO(b)).join(" / "),soLab=o=>o.k+" "+((M.SO[o.k]||[])[0]||"")+" ["+units(o)+"]";
function report(){const F=X.filter(x=>ok(x));if(!F.length)return null;
const P=F.reduce((a,x)=>a+x.p,0),Rl=F.reduce((a,x)=>a+x.r,0),V=pc(Rl,P),fd=fdate(),S=[],nm=o=>satName(o.k),fl=activeFilterLabels();
const adkS=typeof window.getAdkFilterSummary==="function"?window.getAdkFilterSummary():null;
const pt=adkS&&adkS.allCovered?adkS.adkPagu:(adkS&&adkS.loaded.length?P+adkS.adkBlk:P),bl=adkS?adkS.adkBlk:0,pe=adkS&&adkS.allCovered?adkS.adkEf:P;
const pctTime=fd?Math.min(100,Math.max(0,(365-Math.max(0,fd.days))/365*100)):null;
const band=v=>v>=90?"90% ke atas":v>=80?"80% hingga di bawah 90%":v>=70?"70% hingga di bawah 80%":"di bawah 70%";
const tbl=(h,rows)=>({c:[h,"Pagu","Realisasi","Sisa pagu","Serapan"],a:["l","r","r","r","r"],w:[3.6,2.2,2.2,2.1,1.2],r:rows});
const al=typeof window.getAdkReportLine==="function"?window.getAdkReportLine():"";
const exB=findings(F).map(plain);if(al)exB.push(al);
S.push({id:"exec",h:"Ringkasan eksekutif",p:[`Per ${fd?fd.txt:meta.ts}, realisasi pada cakupan yang ditampilkan mencapai ${cp(Rl)} dari pagu efektif ${cp(P)}, atau serapan ${pf(V)} (rentang ${band(V)}). Sisa pagu yang belum terserap ${cp(P-Rl)}.`],b:exB});
const sk=G(F,x=>x.code).sort((a,b)=>a.v-b.v);
S.push({id:"satker",h:"Serapan per satuan kerja",p:sk.length>1?[`Dari ${sk.length} satuan kerja, serapan berkisar ${pf(sk[0].v)} sampai ${pf(sk[sk.length-1].v)}. Diurutkan dari serapan terendah.`]:[],g:sk.length>1?sk.map(o=>[nm(o),o.v]):null,t:tbl("Satuan kerja",sk.map(o=>TR(nm(o),o)))});
const jb=G(F,x=>x.jb).sort((a,b)=>a.k<b.k?-1:1),jl=jb.filter(o=>o.p>0).sort((a,b)=>a.v-b.v);
S.push({id:"jb",h:"Jenis belanja",p:jl.length>1?[`Serapan terendah pada ${M.JB[jl[0].k]||jl[0].k} (${pf(jl[0].v)}), yang menyumbang ${pf(pc(jl[0].s2,P-Rl))} dari sisa pagu.`]:[],t:tbl("Jenis belanja",jb.map(o=>TR(o.k+" "+(M.JB[o.k]||""),o)))});
const sd=G(F,x=>x.sd).sort((a,b)=>b.p-a.p),sl=sd.filter(o=>o.p>0).sort((a,b)=>a.v-b.v);
S.push({id:"sd",h:"Sumber dana",p:sl.length>1?[`Serapan terendah pada ${LB.sd(sl[0].k)} (${pf(sl[0].v)}) dengan porsi ${pf(pc(sl[0].p,P))} dari pagu.`]:[],t:tbl("Sumber dana",sd.map(o=>TR(LB.sd(o.k),o)))});
S.push({id:"kat",h:"Kategori output",t:tbl("Kategori",G(F,x=>x.kat).sort((a,b)=>b.p-a.p).map(o=>TR(LB.kat(o.k),o)))});
const un=G(F,x=>x.u).sort((a,b)=>UO(a.k)-UO(b.k)),ul=un.filter(o=>o.p>0&&o.k!==NT).sort((a,b)=>a.v-b.v);
S.push({id:"unit",h:"Seksi / Bidang",p:ul.length>1?[`Serapan tertinggi: ${ul[ul.length-1].k} (${pf(ul[ul.length-1].v)}); terendah: ${ul[0].k} (${pf(ul[0].v)}, sisa pagu ${cp(ul[0].s2)}).`]:[],g:un.length>1?un.map(o=>[o.k,o.v]):null,t:tbl("Seksi/Bidang",un.map(o=>TR(o.k,o)))});
const so=G(F,x=>x.so);
S.push({id:"top-pagu",h:"Sub output dengan pagu terbesar (10 teratas)",t:tbl("Sub output [Seksi/Bidang]",[...so].sort((a,b)=>b.p-a.p).slice(0,10).map(o=>TR(soLab(o),o)))});
const ss=[...so].filter(o=>o.s2>0).sort((a,b)=>b.s2-a.s2);
S.push({id:"top-sisa",h:"Sub output dengan sisa pagu terbesar (10 teratas)",t:tbl("Sub output [Seksi/Bidang]",ss.slice(0,10).map(o=>TR(soLab(o),o)))});
S.push({id:"top-akun",h:"Akun dengan sisa pagu terbesar (10 teratas)",t:tbl("Akun",G(F,x=>x.ak).filter(o=>o.s2>0).sort((a,b)=>b.s2-a.s2).slice(0,10).map(o=>TR(o.k+" "+(M.AK[o.k]||""),o)))});
const pri=so.filter(o=>o.v<80&&o.s2>0).sort((a,b)=>b.s2-a.s2).slice(0,5),ov=overF(),ex=ov.reduce((s,l)=>s+l[5]-l[4],0),A=[];
if(fd&&fd.days>=0&&P>Rl)A.push(`Waktu: sisa pagu ${cp(P-Rl)} belum terserap (${fd.days} hari menuju akhir TA, rata-rata kebutuhan ${cp((P-Rl)/Math.max(1,fd.days))}/hari).`);
if(sk.length>1){const h=sk.filter(o=>o.v>=90).length,l=sk.filter(o=>o.v<80).length,vs=sk.map(o=>o.v);A.push(`Sebaran satker: ${h} satker >=90%, ${sk.length-h-l} satker 80–90%, dan ${l} satker <80% (rentang ${(Math.max(...vs)-Math.min(...vs)).toFixed(2).replace(".",",")} poin).`)}
if(jl.length>1)A.push(`Jenis belanja: ${jb.filter(o=>o.p>0).map(o=>(M.JB[o.k]||o.k)+" "+pf(o.v)).join("; ")}.`);
if(sl.length>1)A.push(`Sumber dana: ${sd.filter(o=>o.p>0).map(o=>LB.sd(o.k)+" "+pf(o.v)).join("; ")}.`);
A.push(pri.length?`Sub output perlu perhatian (<80%): ${pri.map(o=>`${o.k} ${(M.SO[o.k]||[])[0]||""} (${pf(o.v)}, sisa ${cp(o.s2)})`).join("; ")}.`:"Tidak ada sub output dengan serapan di bawah 80% pada cakupan ini.");
if(ov.length)A.push(`Realisasi di atas pagu: ${ov.length} baris SP2D dengan total selisih ${cp(ex)}.`);
S.push({id:"detail",h:"Analisis detail",b:A});
const a=auditStat(),ovA=(AUD&&Array.isArray(AUD.over))?AUD.over:[];
if(a){S.push({id:"audit",h:"Audit kualitas data",p:[`Audit atas ${nf.format(AUD.n||0)} baris sumber: ${a.ok} dari ${a.n} pemeriksaan sesuai dan ${a.w} perlu ditelaah.`],t:{c:["Pemeriksaan","Temuan","Status"],a:["l","r","l"],w:[6,1,1.8],r:a.rows.map(r=>[r.l,r.c===null?"-":nf.format(r.c),r.s])}})}
const low=sk.filter(o=>o.v<80),RC=[];
if(low.length)RC.push(`Percepatan realisasi pada ${low.length} satuan kerja berserapan <80%: ${low.slice(0,5).map(o=>nm(o)+" "+pf(o.v)).join(", ")}${low.length>5?", dll.":""}.`);
if(pri.length)RC.push(`Evaluasi hambatan sub output prioritas (${pri.slice(0,3).map(o=>o.k).join(", ")}) serta kebutuhan revisi POK/DIPA.`);
RC.push("Perbarui data berkala via tombol Perbarui SP2D & ADK SatuDJA agar pemantauan tetap sinkron.");
S.push({id:"rec",h:"Rekomendasi tindak lanjut",p:["Saran disusun otomatis dari data aktif."],b:RC});
return{title:"Ringkasan Eksekutif Realisasi Anggaran",sub:"Kementerian ATR/BPN · Kanwil BPN Provinsi Sulawesi Selatan · Data per "+(fd?fd.txt:meta.ts),ts:fd?fd.txt:meta.ts,iso:fd?fd.iso:new Date().toISOString().slice(0,10),f:fl,pctTime,V,P,Rl,pt,bl,pe,
k:[["Pagu total",fmtBig(pt),"Rp "+rp(pt)],["Blokir",fmtBig(bl),"Rp "+rp(bl)],["Pagu efektif",fmtBig(pe),"Rp "+rp(pe)],["Realisasi",fmtBig(Rl),"Rp "+rp(Rl)],["% Realisasi",pf(V),"Sisa "+fmtBig(P-Rl)]],
k4:[["Pagu efektif",cp(P),"Rp "+rp(P)],["Total realisasi",cp(Rl),"Rp "+rp(Rl)],["Sisa pagu",cp(P-Rl),pf(P?100-V:0)+" belum terserap"],["Serapan",pf(V),"Status: "+(V>=90?"Sangat Baik":V>=80?"Baik":V>=70?"Cukup":"Perlu Percepatan")]],s:S}}

const modalH=R=>{
  const tblLap=t=>`<table><thead><tr>${t.c.map((c,i)=>`<th class="${t.a[i]==="r"?"n":""}">${esc(c)}</th>`).join("")}</tr></thead><tbody>${t.r.map(r=>`<tr>${r.map((c,i)=>`<td class="${t.a[i]==="r"?"n":""}">${esc(c)}</td>`).join("")}</tr>`).join("")}</tbody></table>`;
  const progRows=g=>g.map(x=>`<div class="prow"><span>${esc(x[0])}</span><b>${pf(x[1])}</b><div class="ptr"><i style="width:${Math.min(100,Math.max(0,x[1]))}%;background:${skalaOf(x[1],true).isi}"></i></div></div>`).join("");
  const byId=id=>R.s.find(x=>x.id===id);
  const ex=byId("exec"),det=byId("detail"),rec=byId("rec"),sk=byId("satker"),un=byId("unit"),jb=byId("jb"),sd=byId("sd"),kat=byId("kat"),tp=byId("top-pagu"),ts=byId("top-sisa"),au=byId("audit");
  const acPct=R.pctTime!=null?R.pctTime:90;
  const chips=R.f.length?R.f.join(" · "):`Seluruh data Provinsi (${SAT.length} Satker), tanpa filter`;
  let h=`<div class="kepala"><div class="kepala-badge">BPN</div><div><div class="instansi">Kementerian Agraria dan Tata Ruang / BPN · Provinsi Sulawesi Selatan</div><h1>${esc(R.title)}</h1><div class="meta">${esc(R.sub)} · Cakupan: ${esc(chips)}</div></div></div>`;
  h+=`<div class="kp">${R.k.map(k=>`<div><span>${esc(k[0])}</span><b>${esc(k[1])}</b><small>${esc(k[2])}</small></div>`).join("")}</div>`;
  h+=`<h2>1. Gambaran Umum &amp; Posisi Capaian</h2>`;
  h+=`<div class="prog"><div class="prog-bar" style="width:${Math.min(100,Math.max(0,R.V)).toFixed(2)}%"></div><div class="mk" style="left:${acPct.toFixed(1)}%" title="Acuan waktu ${pf(acPct)}"></div></div>`;
  h+=`<p class="catat">Realisasi <b>${pf(R.V)}</b> dibanding acuan posisi waktu <b>${pf(acPct)}</b> (garis merah).</p>`;
  if(ex)h+=(ex.p||[]).map(p=>`<p>${esc(p)}</p>`).join("")+(ex.b&&ex.b.length?`<ul>${ex.b.map(b=>`<li>${esc(b)}</li>`).join("")}</ul>`:"");
  if(det&&det.b&&det.b.length)h+=`<h2>2. Catatan Analisis &amp; Perlu Perhatian</h2><ul>${det.b.map(b=>`<li>${esc(b)}</li>`).join("")}</ul>`;
  h+=`<h2>3. Komposisi Sumber Dana, Jenis Belanja &amp; Prioritas</h2><div class="dua">`;
  if(sd&&sd.t)h+=`<div class="blok"><h3>Berdasarkan Sumber Dana</h3>${tblLap(sd.t)}</div>`;
  if(jb&&jb.t)h+=`<div class="blok"><h3>Berdasarkan Jenis Belanja</h3>${tblLap(jb.t)}</div>`;
  h+=`</div>`;
  if(kat&&kat.t)h+=`<div class="blok"><h3>Berdasarkan Kategori Output</h3>${tblLap(kat.t)}</div>`;
  h+=`<h2>4. Kinerja per Satuan Kerja &amp; Seksi / Bidang</h2><div class="dua">`;
  if(sk&&sk.t)h+=`<div class="blok"><h3>Daftar Satuan Kerja</h3>${tblLap(sk.t)}</div>`;
  if(un&&un.g)h+=`<div class="blok"><h3>Grafik Seksi / Bidang</h3>${progRows(un.g)}</div>`;
  h+=`</div>`;
  if(tp&&tp.t)h+=`<div class="blok"><h3>10 Sub Output Pagu Terbesar</h3>${tblLap(tp.t)}</div>`;
  if(ts&&ts.t)h+=`<div class="blok"><h3>10 Sub Output Sisa Pagu Terbesar</h3>${tblLap(ts.t)}</div>`;
  if(au&&au.t)h+=`<h2>5. Audit Kualitas Data</h2>${(au.p||[]).map(p=>`<p class="catat">${esc(p)}</p>`).join("")}${tblLap(au.t)}`;
  if(rec)h+=`<h2>6. Rekomendasi Tindak Lanjut</h2><ul>${(rec.b||[]).map(b=>`<li>${esc(b)}</li>`).join("")}</ul>`;
  return h;
};
const san=s=>String(s).replace(/≥/g,">=").replace(/≤/g,"<=").replace(/→/g,"->").replace(/[–—]/g,"-").replace(/[‘’]/g,"'").replace(/[“”]/g,'"').replace(/[^\x20-\xFF]/g,"");
async function mkPDF(R){await lib(JSPDF,hasPdf);const d=new window.jspdf.jsPDF({unit:"mm",format:"a4"}),W=210,H=297,M0=14,CW=W-2*M0,GR=[21,92,181],GD=[20,48,79],GO=[196,127,15];let y=0;
const T=(sz,b,c)=>{d.setFont("helvetica",b?"bold":"normal");d.setFontSize(sz);d.setTextColor(...(c||[20,48,79]))},room=h=>{if(y+h>H-16){d.addPage();y=M0+2}};
const para=(t,sz,ind)=>{T(sz||9.5);const L=d.splitTextToSize(san(t),CW-(ind||0));for(const l of L){room(5);d.text(l,M0+(ind||0),y+3.4);y+=4.6}y+=1.2};
const bul=t=>{T(9.5);const L=d.splitTextToSize(san(t),CW-6);room(L.length*4.6+1);d.text("-",M0+1.5,y+3.4);for(const l of L){d.text(l,M0+5,y+3.4);y+=4.6}y+=1};
const h3=t=>{room(16);y+=4;T(12,1,GR);d.text(san(t),M0,y+4);y+=6;d.setFillColor(...GO);d.rect(M0,y,22,.7,"F");y+=3.5};
const bars_=(g,pp)=>{const P=pp||5,th=Math.min(5,3+(P-5)*.8),fs=Math.min(9,7.5+(P-5)*.5);g.forEach(([l,v])=>{room(P+.5);T(fs);d.text(d.splitTextToSize(san(l),62)[0],M0,y+P/2+1.1);const bw=CW-64-18,by=y+(P-th)/2;d.setFillColor(225,231,238);d.rect(M0+64,by,bw,th,"F");d.setFillColor(...(v>=90?[45,99,179]:v>=80?[108,159,223]:v>=60?[185,211,240]:[200,85,61]));d.rect(M0+64,by,bw*Math.min(100,v)/100,th,"F");T(fs,1);d.text(pf(v),M0+CW,y+P/2+1.1,{align:"right"});y+=P});y+=3};
const tab=t=>{const tw=t.w.reduce((a,b)=>a+b,0),cw=t.w.map(w=>w/tw*CW);
const hdr=()=>{room(8);d.setFillColor(...GR);d.rect(M0,y,CW,6.5,"F");T(7.5,1,[255,255,255]);let x=M0;t.c.forEach((c,i)=>{t.a[i]==="r"?d.text(san(c),x+cw[i]-1.5,y+4.5,{align:"right"}):d.text(san(c),x+1.5,y+4.5);x+=cw[i]});y+=6.5};
hdr();t.r.forEach((r,ri)=>{T(7.5);const cells=r.map((c,i)=>d.splitTextToSize(san(c),cw[i]-3)),h=Math.max(...cells.map(c=>c.length))*3.5+2.2;
if(y+h>H-16){d.addPage();y=M0+2;hdr()}
if(ri%2){d.setFillColor(245,249,255);d.rect(M0,y,CW,h,"F")}
T(7.5);let x=M0;cells.forEach((c,i)=>{c.forEach((l,li)=>{t.a[i]==="r"?d.text(l,x+cw[i]-1.5,y+3.6+li*3.5,{align:"right"}):d.text(l,x+1.5,y+3.6+li*3.5)});x+=cw[i]});
d.setDrawColor(218,228,242);d.line(M0,y+h,M0+CW,y+h);y+=h});y+=3};
d.setFillColor(...GD);d.rect(0,0,W,50,"F");d.setFillColor(...GO);d.rect(0,50,W,1.2,"F");
T(9,1,[255,214,122]);d.text("KEMENTERIAN ATR/BPN · PANTAU SULSEL",M0,15);T(19,1,[255,255,255]);d.text(san(R.title),M0,26);T(10,0,[216,230,245]);d.text(san(R.sub),M0,34);
const fl=d.splitTextToSize(san(R.f.length?"Filter: "+R.f.join(" | "):"Cakupan: seluruh data (tanpa filter)"),CW);T(8.5,0,[216,230,245]);d.text(fl.slice(0,2),M0,41);
y=58;const kArr=R.k4||R.k,bw=(CW-9)/4;kArr.slice(0,4).forEach((k,i)=>{const x=M0+i*(bw+3);d.setFillColor(238,245,255);d.roundedRect(x,y,bw,22,2,2,"F");T(7,1,[74,102,134]);d.text(san(k[0]).toUpperCase(),x+3,y+5.5);T(12.5,1,[20,48,79]);d.text(san(k[1]),x+3,y+13);T(7.5,0,[74,102,134]);d.text(d.splitTextToSize(san(k[2]),bw-5)[0],x+3,y+19)});y+=26;
R.s.filter(s=>s.id!=="exec").forEach(s=>{h3(s.h);(s.p||[]).forEach(p=>para(p));(s.b||[]).forEach(bul);if(s.g){if(s.id==="satker"){/* Grafik satker mengisi penuh halaman 1; tabelnya mulai di halaman 2. */const av=H-16-y-3,pp=Math.max(5,Math.min(9,av/s.g.length));bars_(s.g,pp);if(pp*s.g.length>=av*.85){d.addPage();y=M0+2}}else bars_(s.g)}if(s.t)tab(s.t)});
const n=d.getNumberOfPages();for(let i=1;i<=n;i++){d.setPage(i);T(7,0,[100,120,145]);d.text(san("PANTAU ATR/BPN Sulawesi Selatan - data per "+R.ts),M0,H-8);d.text("Halaman "+i+" dari "+n,W-M0,H-8,{align:"right"})}
return d.output("blob")}
async function mkPPT(R){await lib(PPTX,hasPpt);const p=new PptxGenJS(),GR="155CB5",GD="14304F",GO="C47F0F",INK="14304F",MU="4A6686";p.layout="LAYOUT_WIDE";p.title=R.title;
p.defineSlideMaster({title:"M",background:{color:"FFFFFF"},objects:[{rect:{x:0,y:0,w:13.33,h:.12,fill:{color:GR}}},{text:{text:"PANTAU ATR/BPN Sulawesi Selatan · data per "+R.ts,options:{x:.5,y:7.05,w:10,h:.3,fontSize:9,color:MU}}}],slideNumber:{x:12.3,y:7.05,fontSize:9,color:MU}});
const hd=(s,t)=>{s.addText(t,{x:.5,y:.3,w:12.3,h:.6,fontSize:22,bold:true,color:GR});s.addShape(p.ShapeType.rect,{x:.5,y:.92,w:1.6,h:.05,fill:{color:GO},line:{color:GO}})};
const txt=(s,it,y,h)=>s.addText(it.map(i=>({text:i.t,options:{bullet:i.b?{indent:15}:false,breakLine:true,fontSize:i.b?13:14,color:INK,paraSpaceAfter:6}})),{x:.5,y,w:12.3,h,valign:"top"});
const chunk=(it,mx)=>{const o=[];let c=[],n=0;for(const i of it){const l=i.t.length+70;if(c.length&&n+l>mx){o.push(c);c=[];n=0}c.push(i);n+=l}if(c.length)o.push(c);return o};
const tb=(s,t,rows,y)=>{const tw=t.w.reduce((a,b)=>a+b,0);s.addTable([t.c.map((c,i)=>({text:c,options:{bold:true,color:"FFFFFF",fill:{color:GR},align:t.a[i]==="r"?"right":"left",fontSize:10}}))].concat(rows.map((r,ri)=>r.map((c,i)=>({text:String(c),options:{align:t.a[i]==="r"?"right":"left",fontSize:9.5,color:INK,fill:{color:ri%2?"EEF5FF":"FFFFFF"}}})))),{x:.5,y,w:12.3,colW:t.w.map(w=>w/tw*12.3),border:{type:"solid",color:"CCDAEC",pt:.5},valign:"middle"})};
let s=p.addSlide();s.background={color:GD};
s.addText("PANTAU ATR/BPN · SULSEL",{x:.7,y:1.5,w:12,h:.5,fontSize:16,bold:true,color:"FFD67A"});
s.addText("Realisasi Anggaran ATR/BPN\nProvinsi Sulawesi Selatan",{x:.7,y:2.1,w:12,h:1.7,fontSize:38,bold:true,color:"FFFFFF"});
s.addShape(p.ShapeType.rect,{x:.7,y:4,w:2,h:.07,fill:{color:"FFD67A"},line:{color:"FFD67A"}});
s.addText(R.sub+"\n"+(R.f.length?"Filter: "+R.f.join(" · "):"Cakupan: seluruh data (tanpa filter)"),{x:.7,y:4.25,w:12,h:1.2,fontSize:14,color:"D8E6F5",valign:"top"});
const kArr=R.k4||R.k;s=p.addSlide({masterName:"M"});hd(s,"Ikhtisar anggaran");
kArr.slice(0,4).forEach((k,i)=>{const x=.5+i*3.12;s.addShape(p.ShapeType.roundRect,{x,y:1.2,w:2.95,h:1.4,fill:{color:"EEF5FF"},line:{color:"CCDAEC"},rectRadius:.1});s.addText([{text:k[0].toUpperCase(),options:{fontSize:10,color:MU,bold:true,breakLine:true}},{text:k[1],options:{fontSize:22,bold:true,color:INK,breakLine:true}},{text:k[2],options:{fontSize:10,color:MU}}],{x:x+.15,y:1.25,w:2.65,h:1.3,valign:"middle"})});
/* Bagian "Ringkasan eksekutif" sengaja tidak dimasukkan ke file unduhan. */
for(const sec of R.s.filter(x=>x.id!=="exec")){const it=[...(sec.p||[]).map(t=>({t})),...(sec.b||[]).map(t=>({t,b:1}))],len=it.reduce((a,i)=>a+i.t.length,0),t=sec.t,per=t&&t.w.length>3&&t.r.some(r=>r[0].length>60)?9:11;
let rows=t?t.r:[];
if(it.length&&t&&rows.length<=7&&len<450&&!sec.g){const z=p.addSlide({masterName:"M"});hd(z,sec.h);txt(z,it,1.15,1.5);tb(z,t,rows,2.8);continue}
if(it.length)chunk(it,1500).forEach((c,i)=>{const z=p.addSlide({masterName:"M"});hd(z,sec.h+(i?" (lanjutan)":""));txt(z,c,1.15,5.7)});
if(sec.g){const z=p.addSlide({masterName:"M"});hd(z,sec.h+" - grafik serapan (%)");const vals=sec.g.map(g=>Math.round(g[1]*100)/100);
z.addChart(p.charts.BAR,[{name:"Serapan (%)",labels:sec.g.map(g=>g[0].length>40?g[0].slice(0,38)+"…":g[0]),values:vals}],{x:.5,y:1.1,w:12.3,h:5.8,barDir:"bar",catAxisOrientation:"maxMin",catAxisLabelFontSize:sec.g.length>12?8:10,valAxisLabelFontSize:9,valAxisMinVal:0,valAxisMaxVal:Math.max(100,Math.ceil(Math.max(...vals)/10)*10),showValue:true,dataLabelFormatCode:"0.0",dataLabelFontSize:8,chartColors:[GR],showLegend:false})}
if(t)for(let i=0;i<rows.length;i+=per){const z=p.addSlide({masterName:"M"});hd(z,sec.h+(i?" (lanjutan)":""));tb(z,t,rows.slice(i,i+per),1.2)}}
let blob;try{blob=await p.write({outputType:"blob"})}catch(e){blob=await p.write("blob")}return blob}

let curR=null;
function closeM(){const md=$("#md");if(md)md.hidden=true;document.body.style.overflow=""}
function openM(){const R=report();if(!R){msg("Tidak ada data untuk diringkas pada filter ini.",1);return}curR=R;setH("#mb",modalH(R));setT("#ms","");const md=$("#md");if(md){md.hidden=false;md.scrollTop=0}document.body.style.overflow="hidden";lib(JSPDF,hasPdf).catch(()=>{});lib(PPTX,hasPpt).catch(()=>{})}
async function dlFile(kind){if(!curR)return;const b=$(kind==="pdf"?"#dp":"#dx"),t0=b?b.textContent:"",ms=$("#ms");if(b){b.disabled=true;b.textContent="Menyiapkan…"}if(ms)ms.textContent="";
try{const fn="Ringkasan-Anggaran-ATRBPN-Sulsel-"+curR.iso+"."+(kind==="pdf"?"pdf":"pptx");
const blob=kind==="pdf"?await mkPDF(curR):await mkPPT(curR);
const u=URL.createObjectURL(blob),a=document.createElement("a");a.href=u;a.download=fn;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),1000);
if(ms)ms.textContent="File "+kind.toUpperCase().replace("PPT","PPTX")+" disimpan."}
catch(e){if(ms)ms.textContent="Gagal membuat file: "+errTxt(e)}finally{if(b){b.disabled=false;b.textContent=t0}}}
async function expXlsx(cols,rows,fname,withCoa){
  try{await siapXlsx()}catch(e){msg(errTxt(e),1);return}
  const isPct=k=>k==="v"||k==="pp"||k==="fv"||k==="gap"||k==="potPct"||/^c(05[1-4]|oth)v$/.test(k);
  const aoa=[cols.map(([,l])=>l),...rows.map(x=>cols.map(([k])=>{
    const val=x[k];
    if(isPct(k))return val==null?"":+Number(val).toFixed(2);
    return val??"";
  }))];
  const wb=XLSX.utils.book_new(),ws=XLSX.utils.aoa_to_sheet(aoa);XLSX.utils.book_append_sheet(wb,ws,"Data");
  if(withCoa){
    if(rows.some(r=>r._shat3)){
      const akAoa=[["Kode Satker","Satuan Kerja","Kode Akun","Uraian Akun","Pagu","Realisasi","Sisa Pagu","Serapan (%)"]];
      for(const r of rows){for(const a of (r.akList||[]))akAoa.push([r.code,r.a,a.ak,a.akNm,a.p,a.r,a.p-a.r,+pc(a.r,a.p).toFixed(2)])}
      if(akAoa.length>1)XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(akAoa),"Rincian_Akun_SHAT3");
    }
    const coaAoa=[],xcols=Array.isArray(meta.xcols)?meta.xcols:[];
    const srcList=rows.flatMap(r=>r._shat3?(r.srcRows||[]):(r._src?[r._src]:[]));
    for(const x of srcList){
      if(!x||!Array.isArray(x.det)||!x.det.length)continue;
      if(!coaAoa.length)coaAoa.push(["Kode Satker","Satuan Kerja","Seksi/Bidang","Kode Sub Output","Kode Akun","Uraian Akun","KODE COA","Seg1_Satker","Seg2_KPPN","Seg3_Akun","Seg4_Program","Seg5_Output","Seg6_Dana","Seg13_SubOutput","Seg14_Komponen","Seg15_Subkomp","Seg16_Item","Sumber Dana",...xcols,"Pagu","Realisasi","Sisa Pagu"]);
      for(const d of x.det){
        const sg=String(d[0]||"").split("."),ext=Array.isArray(d[5])?d[5]:[],sis=Number(d[4]!=null?d[4]:(Number(d[2]||0)-Number(d[3]||0)));
        coaAoa.push([x.code,x.sn,x.u,x.so,x.ak,x.akNm,d[0]||"",sg[0]||"",sg[1]||"",sg[2]||"",sg[3]||"",sg[4]||"",sg[5]||"",sg[12]||"",sg[13]||"",sg[14]||"",sg[15]||"",d[1]||"",...xcols.map((_,ci)=>ext[ci]??""),Number(d[2]||0),Number(d[3]||0),sis]);
      }
    }
    if(coaAoa.length>1)XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(coaAoa),"Rincian_COA");
  }
  XLSX.writeFile(wb,fname);
}
const VIEWS=["dash","adk","audit","over","hist"],MTABS_MOB=["ringkas","peta","peringkat","rincian","filter"];
function showView(v){
  if(MTABS_MOB.includes(v)){bukaTab(v);v="dash"}
  if(!VIEWS.includes(v))v="dash";
  document.querySelectorAll(".view").forEach(e=>{e.hidden=e.dataset.view!==v});
  document.querySelectorAll("#nav [data-view]").forEach(b=>b.classList.toggle("on",b.dataset.view===v));
  const tb=$("#tabbar");if(tb)tb.hidden=(v!=="dash");
  try{history.replaceState(null,"","#"+(v==="dash"?(document.body.dataset.tampil||"dash"):v))}catch(e){}
  window.scrollTo(0,0);
  if(v==="adk"&&window.adkRender)adkRender();
}
function navBadges(){
  const a=auditStat(),o=(AUD&&Array.isArray(AUD.over))?AUD.over.length:0,ba=$("#nb-audit"),bo=$("#nb-over");
  if(ba){ba.hidden=!(a&&a.w>0);ba.textContent=a?a.w:""}
  if(bo){bo.hidden=!(o>0);bo.textContent=o}
}
window.__DSB_S3_OK=1;

;

window.__DSB_S5=1;
let _shat3NoteKey="",_shat3NoteTm=0;
const SHAT3_SO="7971.QAA.U03";
/* Tarif per bidang (sesuai berkas Data Fisik): Realisasi Sesuai Keuangan = Realisasi Keuangan komponen (Rp) / tarif */
const SHAT3_TARIF={"051":59000,"052":119000,"053":3000,"054":13000};
const SHAT3_COMPS=[
  ["051","Pengumpulan Data (alat bukti hak/alas hak)","051 Pengumpulan Data (alat bukti hak/alas hak)",""],
  ["052","Pemeriksaan Tanah","052 Pemeriksaan Tanah","(Pengumuman)"],
  ["053","Penerbitan SK Hak Pengesahan Data Fisik dan Yuridis","053 Penerbitan SK Hak Pengesahan Data Fisik & Yuridis",""],
  ["054","Penerbitan Sertipikat","054 Penerbitan Sertipikat",""]
];
function pickShat3Comp(sg){
  if(/^05[1-9]$/.test(sg[13]||""))return sg[13];
  if(sg[13]&&!/^0+$/.test(sg[13]))return sg[13];
  if(/^05[1-9]$/.test(sg[14]||""))return sg[14];
  if(/^05[1-9]$/.test(sg[15]||""))return sg[15];
  return "";
}
function saveShat3FisikLocal(){
  try{if(SHAT3_FISIK)localStorage.setItem(LS_SHAT3_FISIK,JSON.stringify(SHAT3_FISIK));return true}catch(e){return false}
}
function numFisik(v){
  if(typeof v==="number")return isFinite(v)?v:null;
  const s=String(v==null?"":v).trim();
  if(!s||s==="-"||s==="–"||/rumus/i.test(s))return null;
  try{return pn(s)}catch(e){return null}
}
function parseShat3Fisik(A,fname){
  if(!Array.isArray(A)||!A.length)throw Error("Berkas Data Fisik kosong.");
  let dataStart=-1,hi=-1;
  for(let i=0;i<A.length;i++){
    const r=A[i]||[],c0=String(r[0]||"").trim();
    if(hi<0&&r.some(x=>/kode\s*satker/i.test(String(x||""))))hi=i;
    if(/^\d{5,8}$/.test(c0)){dataStart=i;break}
  }
  if(dataStart<0)throw Error("Tidak ditemukan baris Kode Satker pada berkas Data Fisik.");
  let tglTxt="";
  const topTxt=A.slice(0,Math.max(0,hi>=0?hi:dataStart)).flat().join(" ")+" "+String(fname||"");
  const dm=topTxt.match(/(\d{1,2}[-\/]\d{1,2}[-\/]\d{2,4})|(\d{1,2}\s+(?:Jan|Feb|Mar|Apr|Mei|Jun|Jul|Agu|Ags|Sep|Okt|Nov|Des)[a-z]*\s+\d{4})/i);
  if(dm)tglTxt=dm[0];
  else tglTxt=new Date().toLocaleDateString("id-ID",{day:"numeric",month:"short",year:"numeric"});

  let idxCode=0,idxTf=2,idxD={51:3,52:5,53:7,54:9},idxPct=-1;
  if(hi>=0){
    const h0=(A[hi]||[]).map(x=>String(x||"").trim());
    const h1=(A[hi+1]||[]).map(x=>String(x||"").trim());
    const cI=h0.findIndex(x=>/kode\s*satker/i.test(x));if(cI>=0)idxCode=cI;
    const tfI=h0.findIndex(x=>/target\s*fisik/i.test(x));
    if(tfI>=0)idxTf=tfI;
    else{const tfSub=h1.findIndex(x=>/^target$/i.test(x));if(tfSub>=0)idxTf=tfSub}
    const compStarts={};
    h0.forEach((txt,ci)=>{
      const m=/^(?:0?(5[1-4]))\b/.exec(txt);
      if(m)compStarts[m[1]]=ci;
    });
    const compKeys=Object.keys(compStarts).sort((a,b)=>compStarts[a]-compStarts[b]);
    if(compKeys.length){
      compKeys.forEach((ck,i)=>{
        const stC=compStarts[ck],edC=i+1<compKeys.length?compStarts[compKeys[i+1]]:h1.length;
        for(let ci=stC;ci<edC;ci++){
          if(/realisasi.*dashboard/i.test(h1[ci]||"")){idxD[ck]=ci;break}
        }
      });
    }
    const pI=h1.findIndex((x,ci)=>ci>idxD[54]&&/realisasi\s*fisik|%\s*fisik/i.test(x+" "+(h0[ci]||"")));
    if(pI>=0)idxPct=pI;
  }

  const rows={};let cnt=0;
  for(let i=dataStart;i<A.length;i++){
    const r=A[i]||[],code=String(r[idxCode]||"").trim();
    if(!/^\d{5,8}$/.test(code))continue;
    const tf=numFisik(r[idxTf]);
    const d51=numFisik(r[idxD[51]]),d52=numFisik(r[idxD[52]]),d53=numFisik(r[idxD[53]]),d54=numFisik(r[idxD[54]]);
    const pctF=idxPct>=0?numFisik(r[idxPct]):null;
    rows[code]={tf:tf??0,d51:d51??0,d52:d52??0,d53:d53??0,d54:d54??0,pctF};
    cnt++;
  }
  if(!cnt)throw Error("Data satker fisik tidak terbaca.");
  return{rows,meta:{src:fname,ts:tglTxt,count:cnt}};
}
function uploadShat3Fisik(f){
  msg("Memproses Data Fisik “"+esc(f.name)+"”…",false,true);
  setTimeout(async()=>{
    try{
      await siapXlsx();
      const wb=XLSX.read(new Uint8Array(await f.arrayBuffer()),{type:"array"});
      const A=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:true,defval:""});
      const data=parseShat3Fisik(A,f.name);
      SHAT3_FISIK=data;
      const sv=saveShat3FisikLocal();
      if(st.tab==="shat3")table(curF());
      if(isGAS){
        const doSave=tok=>{
          setSync(true,"Menyimpan Data Fisik SHAT3…");
          GAS_BRIDGE.run()
            .withSuccessHandler(res=>{
              setSync(false);
              if(res&&res.success){
                if(res.data&&res.data.fisik){SHAT3_FISIK=res.data.fisik;saveShat3FisikLocal();if(st.tab==="shat3")table(curF())}
                toast("☁ Data Fisik SHAT ASN Kategori 3 tersimpan ke Google Drive.");
              }else if(!window.handleAuthRejection(res,"Menyimpan Data Fisik SHAT ASN Kategori 3 ke Google Drive",t=>doSave(t))){
                toast("Gagal simpan Data Fisik: "+esc(res&&res.message||""),true);
              }
            })
            .withFailureHandler(err=>{setSync(false);toast("Error server: "+esc(errTxt(err)),true)})
            .saveShat3Fisik(data,tok);
        };
        window.requireOperatorAuth("Menyimpan Data Fisik SHAT ASN Kategori 3 ke Google Drive",doSave);
      }
      msg(`<b>Data Fisik SHAT ASN Kategori 3 diperbarui</b> dari “${esc(f.name)}” (${nf.format(data.meta.count)} satker · tanggal ${esc(data.meta.ts)}).${sv?"":" (Cache lokal penuh, data tetap aktif di sesi ini)"}`);
    }catch(e){msg("<b>Gagal membaca Data Fisik.</b> "+esc(errTxt(e)),1)}
  },30);
}
function buildShat3Data(F){
  const F3=F.filter(x=>x.so===SHAT3_SO);
  const bySat=new Map();
  for(const x of F3){
    let o=bySat.get(x.code);
    if(!o){o={code:x.code,a:x.sn,srcRows:[],akMap:new Map(),coaComps:new Map(),hasCoaComp:false,p:0,r:0};bySat.set(x.code,o)}
    o.srcRows.push(x);o.p+=x.p;o.r+=x.r;
    const ao=o.akMap.get(x.ak)||{ak:x.ak,akNm:x.akNm||M.AK[x.ak]||"",p:0,r:0};
    ao.p+=x.p;ao.r+=x.r;o.akMap.set(x.ak,ao);
    if(Array.isArray(x.det)&&x.det.length){
      for(const d of x.det){
        const cmp=pickShat3Comp(String(d[0]||"").split("."));
        if(!cmp)continue;
        o.hasCoaComp=true;
        const k=["051","052","053","054"].includes(cmp)?cmp:"oth";
        const co=o.coaComps.get(k)||{p:0,r:0};
        co.p+=Number(d[2]||0);co.r+=Number(d[3]||0);
        o.coaComps.set(k,co);
      }
    }
  }
  const hasAnyOth=[...bySat.values()].some(o=>o.coaComps.has("oth"));
  const fisRows=SHAT3_FISIK&&SHAT3_FISIK.rows?SHAT3_FISIK.rows:null;
  let coaSatCnt=0,adkSatCnt=0,fisSatCnt=0;
  const rows=[];
  for(const o of bySat.values()){
    const adkObj=typeof ADKS!=="undefined"&&ADKS[o.code]?ADKS[o.code]:null;
    const adkComps=new Map();
    if(!o.hasCoaComp&&adkObj&&Array.isArray(adkObj.items)){
      for(const it of adkObj.items){
        if((it[0]+"."+it[1]+"."+it[2])!==SHAT3_SO)continue;
        const cmp=String(it[3]||"").trim();
        const k=["051","052","053","054"].includes(cmp)?cmp:"oth";
        adkComps.set(k,(adkComps.get(k)||0)+Number(it[9]||0));
      }
    }
    const compSrc=o.hasCoaComp?"coa":(adkComps.size?"adk":"none");
    if(compSrc==="coa")coaSatCnt++;else if(compSrc==="adk")adkSatCnt++;
    const fis=fisRows&&fisRows[o.code]?fisRows[o.code]:null;
    if(fis)fisSatCnt++;
    const s=o.p-o.r,v=pc(o.r,o.p),[stLbl,stCls]=rowStatus(o.p,o.r,v);
    const row={
      _shat3:true,code:o.code,a:o.a,srcRows:o.srcRows,
      akList:[...o.akMap.values()].sort((a,b)=>a.ak.localeCompare(b.ak)),
      compSrc,hasFis:!!fis,p:o.p,r:o.r,s,v,stLbl,stCls
    };
    const keys=hasAnyOth?["051","052","053","054","oth"]:["051","052","053","054"];
    let potTot=0,hasAnyPot=false;
    for(const ck of keys){
      const px2="c"+ck;
      let kp=null,kr=null,kv=null;
      if(compSrc==="coa"){
        const c=o.coaComps.get(ck)||{p:0,r:0};
        kp=c.p;kr=c.r;kv=c.p>0?pc(c.r,c.p):(c.r>0?100:0);
      }else if(compSrc==="adk"){
        kp=adkComps.get(ck)||0;
      }
      row[px2+"p"]=kp;row[px2+"r"]=kr;row[px2+"v"]=kv;

      const ft=fis?Number(fis.tf||0):null;
      const fd=fis&&ck!=="oth"?Number(fis["d"+ck.slice(1)]||0):null;
      const _cUp=v=>Math.ceil(v-1e-9)||0;
      const fk=(kr!==null&&SHAT3_TARIF[ck])?_cUp(kr/SHAT3_TARIF[ck]):null;
      const fs=(fd!==null&&fk!==null)?_cUp(fd-fk):null;
      const pot=(fs!==null&&SHAT3_TARIF[ck])?Math.max(0,Math.round(fs*SHAT3_TARIF[ck])):null;
      row[px2+"ft"]=ft;row[px2+"fd"]=fd;row[px2+"fk"]=fk;row[px2+"fs"]=fs;row[px2+"pot"]=pot;
      if(pot!==null){potTot+=pot;hasAnyPot=true}
    }
    row.ft=fis?Number(fis.tf||0):0;
    row.fd54=fis?Number(fis.d54||0):0;
    row.fv=fis?(fis.pctF!=null?Number(fis.pctF):(fis.tf>0?pc(fis.d54,fis.tf):0)):null;
    row.gap=row.fv!==null?+(row.v-row.fv).toFixed(2):null;
    row.potTot=hasAnyPot?potTot:null;
    row.potPct=(row.potTot!==null&&row.p>0)?(row.potTot/row.p*100):null;
    rows.push(row);
  }
  return{rows,hasAnyOth,coaSatCnt,adkSatCnt,fisSatCnt};
}
function summarizeShat3(rows,comps){
  const tp=rows.reduce((a,x)=>a+x.p,0),tr=rows.reduce((a,x)=>a+x.r,0),ts=tp-tr,tv=pc(tr,tp);
  const compSum=new Map();
  for(const[ck]of comps){
    const px2="c"+ck;let sp=0,sr=0,hasP=false,hasR=false,sft=0,sfd=0,sfk=0,sfs=0,spot=0,hasF=false,hasFk=false,hasPot=false;
    for(const r of rows){
      if(r[px2+"p"]!==null){sp+=r[px2+"p"];hasP=true}
      if(r[px2+"r"]!==null){sr+=r[px2+"r"];hasR=true}
      if(r[px2+"ft"]!==null){sft+=r[px2+"ft"];hasF=true}
      if(r[px2+"fd"]!==null){sfd+=r[px2+"fd"]}
      if(r[px2+"fk"]!==null){sfk+=r[px2+"fk"];hasFk=true}
      if(r[px2+"fs"]!==null){sfs+=r[px2+"fs"]}
      if(r[px2+"pot"]!==null){spot+=r[px2+"pot"];hasPot=true}
    }
    compSum.set(ck,{
      p:hasP?sp:null,r:hasR?sr:null,v:(hasP&&hasR)?(sp>0?pc(sr,sp):0):null,
      ft:hasF?sft:null,fd:hasF?sfd:null,fk:hasFk?(Math.ceil(sfk-1e-9)||0):null,fs:hasFk?(Math.ceil(sfs-1e-9)||0):null,pot:hasPot?Math.max(0,spot):null
    });
  }
  let ftTot=0,fd54Tot=0,potTot=0,hasPot=false,hasFis=false;
  for(const r of rows){
    if(r.hasFis){ftTot+=r.ft;fd54Tot+=r.fd54;hasFis=true}
    if(r.potTot!==null){potTot+=r.potTot;hasPot=true}
  }
  const tfv=hasFis&&ftTot>0?pc(fd54Tot,ftTot):null;
  const tgap=tfv!==null?+(tv-tfv).toFixed(2):null;
  const tpot=hasPot?potTot:null;
  const tpotPct=(tpot!==null&&tp>0)?(tpot/tp*100):null;
  return{tp,tr,ts,tv,compSum,tfv,tgap,tpot,tpotPct,ftTot,fd54Tot};
}
window.__DSB_S5A_OK=1;

;

window.__DSB_S5B=1;
function openShat3Det(row){
  if(!row||!row._shat3)return;
  _curDetRow=row;
  setT("#det-eyebrow",`SHAT PTSL ASN KATEGORI 3 (${SHAT3_SO}) · KODE SATKER ${row.code}`);
  setT("#det-title",row.a);
  const overDiff=row.r-row.p;
  let alertHtml="";
  if(overDiff>0)alertHtml=`<div class="det-alert">Perhatian: Total realisasi melebihi pagu SHAT ASN Kategori 3 sebesar +Rp ${rp(overDiff)}.</div>`;
  const srcDesc=row.compSrc==="coa"?"Segmen KODE COA (Excel SP2D)":row.compSrc==="adk"?"Pagu RKA-KL ADK DIPA":"Belum ada rincian komponen";
  const kpiHtml=`<div class="det-kpis">
    <div class="det-kpi"><small>Total Pagu (SP2D)</small><b>Rp ${rp(row.p)}</b><span>${row.akList.length} akun aktif · ${row.hasFis?"Target Fisik "+nf.format(row.ft):"Fisik belum diunggah"}</span></div>
    <div class="det-kpi"><small>Total Realisasi (SP2D)</small><b style="color:var(--g)">Rp ${rp(row.r)}</b><span>Keuangan ${row.p?pf(row.v):"–"}${row.fv!==null?" · Fisik "+pf(row.fv):""}</span></div>
    <div class="det-kpi"><small>Sisa Pagu &amp; Potensi</small><b class="${row.s<0?"neg":""}">Rp ${rp(row.s)}</b><span>${row.potTot!==null?"Potensi Realisasi: Rp "+rp(row.potTot)+" ("+pf(row.potPct||0)+")":"GAP: "+(row.gap!==null?pf(row.gap):"–")}</span></div>
    <div class="det-kpi"><small>Status &amp; Sumber</small><b><span class="st-pill ${row.stCls}">${esc(row.stLbl)}</span></b><span>${esc(srcDesc)}</span></div>
  </div>`;
  const compRows=SHAT3_COMPS.map(([ck,nm])=>{
    const px2="c"+ck,ft=row[px2+"ft"],fd=row[px2+"fd"],fk=row[px2+"fk"],fs=row[px2+"fs"],p=row[px2+"p"],r=row[px2+"r"],v=row[px2+"v"],pot=row[px2+"pot"];
    return `<tr><td class="col-code">${ck}</td><td class="col-wrap">${esc(nm)}</td><td class="n">${ft!=null?nf.format(ft):"–"}</td><td class="n">${fd!=null?nf.format(fd):"–"}</td><td class="n${fk!=null&&fk<0?" neg":""}">${fk!=null?nf.format(fk):"–"}</td><td class="n${fs!=null&&fs<0?" neg":""}">${fs!=null?nf.format(fs):"–"}</td><td class="n">${p!=null?"Rp "+rp(p):"–"}</td><td class="n">${r!=null?"Rp "+rp(r):"–"}</td><td class="n">${v!=null?`<span class="pct ${cl(v)}">${pf(v)}</span>`:"–"}</td><td class="n">${pot!=null?"Rp "+rp(pot):"–"}</td></tr>`;
  }).join("");
  const compSec=`<div class="det-sec"><div class="det-sec-h"><h3>Progres Fisik &amp; Keuangan per Komponen (051–054)</h3><span class="st-pill ${row.compSrc==="coa"?"ok":"warn"}">${esc(srcDesc)}</span></div>
    <div class="tw" style="max-height:260px"><table><thead><tr><th>Kode</th><th>Uraian Komponen</th><th class="n">Target Fisik</th><th class="n">Real. Dash</th><th class="n">Real. Keu</th><th class="n">Selisih</th><th class="n">Target Keu</th><th class="n">Real. Keu</th><th class="n">%</th><th class="n">Potensi Realisasi</th></tr></thead><tbody>${compRows}</tbody></table></div>
  </div>`;
  const akRows=row.akList.map(a=>{const s=a.p-a.r,v=pc(a.r,a.p);return `<tr><td class="col-code">${esc(a.ak)}</td><td class="col-wrap">${esc(a.akNm)}</td><td class="n">Rp ${rp(a.p)}</td><td class="n">Rp ${rp(a.r)}</td><td class="n${s<0?" neg":""}">Rp ${rp(s)}</td><td class="n"><span class="pct ${cl(v)}">${a.p?pf(v):"–"}</span></td></tr>`}).join("");
  const akSec=`<div class="det-sec"><div class="det-sec-h"><h3>Rincian per Akun (${SHAT3_SO})</h3><span class="st-pill pri">${row.akList.length} akun</span></div>
    <div class="tw" style="max-height:220px"><table><thead><tr><th>Kode Akun</th><th>Uraian Akun</th><th class="n">Pagu</th><th class="n">Realisasi</th><th class="n">Sisa Pagu</th><th class="n">%</th></tr></thead><tbody>${akRows}</tbody></table></div>
  </div>`;
  let adkSec="";
  if(typeof ADKS!=="undefined"&&ADKS[row.code]&&Array.isArray(ADKS[row.code].items)){
    const matched=ADKS[row.code].items.filter(it=>(it[0]+"."+it[1]+"."+it[2])===SHAT3_SO);
    if(matched.length){
      const itRows=matched.slice(0,120).map(it=>`<tr><td class="col-code">${esc(it[3]||"")}</td><td class="col-code">${esc(it[4]||"")}</td><td class="col-code">${esc(it[5]||"")}</td><td class="col-wrap">${esc(it[6]||"")}</td><td class="col-sm">${esc(it[7]||"")}</td><td class="n">${rp(Number(it[9]||0))}</td><td class="n${it[10]?" neg":""}">${it[10]?rp(Number(it[10])):"–"}</td></tr>`).join("");
      adkSec=`<div class="det-sec"><div class="det-sec-h"><h3>Rincian Item RKA-KL ADK (${SHAT3_SO})</h3><span class="st-pill ok">${nf.format(matched.length)} item</span></div>
        <div class="tw" style="max-height:240px"><table><thead><tr><th>Komp.</th><th>Subkomp.</th><th>Akun</th><th>Uraian Item</th><th>Volume</th><th class="n">Jumlah</th><th class="n">Blokir</th></tr></thead><tbody>${itRows}</tbody></table></div>
      </div>`;
    }
  }
  setH("#det-body",alertHtml+kpiHtml+compSec+akSec+adkSec);
  const md=$("#det-md");if(md){md.hidden=false;md.scrollTop=0}
  document.body.style.overflow="hidden";
}
function renderShat3(F){
  const q=st.q.trim().toLowerCase(),k=st.ts,dr=st.td,vw=st.s3View||"all";
  const exAll=$("#tr-expand-all"),coAll=$("#tr-collapse-all"),tm=$("#tab-mode"),spdf=$("#shat3-pdf"),sfis=$("#shat3-fisik-up");
  if(exAll)exAll.style.display="none";if(coAll)coAll.style.display="none";
  if(tm)tm.style.display="none";
  if(spdf)spdf.style.display="";
  if(sfis)sfis.style.display="";
  const{rows:rawRows,hasAnyOth,coaSatCnt,adkSatCnt,fisSatCnt}=buildShat3Data(F);
  let rows=rawRows;
  if(q)rows=rows.filter(r=>(r.code+" "+r.a+" "+r.stLbl).toLowerCase().includes(q));
  rows.sort((a,b)=>{const av=a[k],bv=b[k];if(av==null&&bv==null)return 0;if(av==null)return 1;if(bv==null)return -1;return typeof av==="string"?av.localeCompare(bv)*dr:(av-bv)*dr});
  const allComps=hasAnyOth?[...SHAT3_COMPS,["oth","Komponen Lainnya","Komponen Lainnya",""]]:SHAT3_COMPS;
  const visComps=vw==="tot"?[]:(["051","052","053","054"].includes(vw)?allComps.filter(c=>c[0]===vw):allComps);
  const showTot=vw==="all"||vw==="tot"||["051","052","053","054"].includes(vw);

  const fd=fdate(),tglSp2d=fd?fd.txt:String(meta.ts||"").slice(0,10);
  const tglFisik=SHAT3_FISIK&&SHAT3_FISIK.meta&&SHAT3_FISIK.meta.ts?SHAT3_FISIK.meta.ts:"Belum diunggah";

  const expCols=[["code","Kode Satker"],["a","Satuan Kerja"]];
  for(const[ck,nm]of allComps){
    const px2="c"+ck;
    expCols.push([px2+"ft",ck+" "+nm+" - Fisik Target"],[px2+"fd",ck+" "+nm+" - Fisik Realisasi Dashboard"],[px2+"fk",ck+" "+nm+" - Fisik Realisasi Keuangan"],[px2+"fs",ck+" "+nm+" - Fisik Selisih"],[px2+"p",ck+" "+nm+" - Keuangan Target"],[px2+"r",ck+" "+nm+" - Keuangan Realisasi"],[px2+"v",ck+" "+nm+" - Keuangan (%)"],[px2+"pot",ck+" "+nm+" - Potensi Realisasi"]);
  }
  expCols.push(["p","Total Target ("+tglSp2d+")"],["r","Total Realisasi ("+tglSp2d+")"],["v","Total Keuangan (%)"],["fv","Realisasi Fisik (%) ("+tglFisik+")"],["gap","GAP (%)"],["potTot","Potensi Realisasi Total (Rp)"],["potPct","Potensi Realisasi Total (%)"]);
  lastTbl={cols:[],rows,all:expCols,expCols};
  _visRows=rows;

  const sumAll=summarizeShat3(rows,allComps);
  const{tp,tr,ts,tv,compSum,tfv,tgap,tpot,tpotPct}=sumAll;

  const s3=$("#shat3-summary");
  if(s3){
    s3.hidden=false;
    const dsKey=String(meta.src||"")+"|"+String(meta.ts||"")+"|"+String(meta.raw||"")+"|"+String(fisSatCnt);
    let noteHtml="",isFadeOk=false;
    if(coaSatCnt>0&&coaSatCnt===rawRows.length&&fisSatCnt>0){
      if(_shat3NoteKey!==dsKey){
        isFadeOk=true;
        noteHtml=`<div class="shat3-note ok" id="shat3-note-ok"><span><b>✓ Data Lengkap Aktif:</b> Keuangan dari <code>KODE COA</code> (${coaSatCnt} satker) &amp; Data Fisik (${fisSatCnt} satker · ${esc(tglFisik)}) siap.</span><span class="tbl-info-hint">Klik baris satker untuk detail lengkap</span></div>`;
      }
    }else if(coaSatCnt===0||fisSatCnt===0){
      const miss=[];
      if(coaSatCnt===0)miss.push(meta&&meta.hasCoa===false?"<b>Realisasi FA berdasarkan SP2D.xlsx</b> via tombol <b>Perbarui</b> (rincian KODE COA terpotong di salinan peramban karena memori penuh; muat ulang halaman dulu, bila tetap kosong unggah ulang berkas ini)":"<b>Realisasi FA berdasarkan SP2D.xlsx</b> via tombol <b>Perbarui</b> untuk keuangan 051–054");
      if(fisSatCnt===0)miss.push("<b>Data Fisik (.xlsx/.csv)</b> via tombol <b>⬆ Unggah Data Fisik</b> untuk kolom Fisik &amp; Potensi Realisasi");
      noteHtml=`<div class="shat3-note info"><span><b>ℹ Kelengkapan Data:</b> Unggah ${miss.join(" serta ")}.</span></div>`;
    }
    const cards=SHAT3_COMPS.map(([ck,nm])=>{
      const cs=compSum.get(ck)||{p:null,r:null,v:null,ft:null,fd:null,pot:null};
      const v=cs.v,w=v!==null?Math.min(100,Math.max(0,v)):0,c=v!==null?cl(v):"t";
      const fTxt=cs.ft!=null?`${nf.format(cs.fd||0)} / ${nf.format(cs.ft)} bid.`:"Fisik: –";
      return `<div class="shat3-card"><div class="shat3-card-h"><span>${esc(nm)}</span><span class="shat3-card-code">${ck}</span></div><div class="shat3-card-vals"><span>Keu: <b>${cs.r!==null?cp(cs.r):"–"}</b> / ${cs.p!==null?cp(cs.p):"–"}</span><b class="${v!==null?c:""}">${v!==null?pf(v):"–"}</b></div><div class="shat3-card-vals"><span>${fTxt}</span><span>${cs.pot!=null?"Pot: <b>"+cp(cs.pot)+"</b>":""}</span></div><div class="mb"><i class="${c}" style="width:${w}%"></i></div></div>`;
    }).join("");
    const pills=[["all","Semua 40 Kolom"],["051","051 · Pengumpulan Data"],["052","052 · Pemeriksaan Tanah"],["053","053 · SK Hak & Pengesahan"],["054","054 · Sertipikat"],["tot","Ringkasan Total"]];
    const ctrlHtml=`<div class="shat3-ctrl"><div class="shat3-pills">${pills.map(([id,lb])=>`<button type="button" class="shat3-pill${vw===id?" on":""}" data-s3view="${id}">${lb}</button>`).join("")}</div><span class="sub">SP2D: <b>${esc(tglSp2d)}</b> · Fisik: <b>${esc(tglFisik)}</b></span></div>`;
    s3.innerHTML=noteHtml+`<div class="shat3-cards">${cards}</div>`+ctrlHtml;
    clearTimeout(_shat3NoteTm);
    if(isFadeOk){
      _shat3NoteTm=setTimeout(()=>{
        _shat3NoteKey=dsKey;
        const el=$("#shat3-note-ok");
        if(el){el.classList.add("fading");setTimeout(()=>{const el2=$("#shat3-note-ok");if(el2)el2.remove()},480)}
      },4200);
    }
  }

  const infoEl=$("#tbl-info");
  if(infoEl){
    infoEl.innerHTML=`<span>Progres <b>SHAT PTSL ASN Kategori 3 (${SHAT3_SO})</b> · <b>${nf.format(rows.length)}</b> satker · Keuangan <b>${cp(tr)}</b> / ${cp(tp)} (<b>${pf(tv)}</b>)${tfv!==null?` · Fisik 054: <b>${pf(tfv)}</b>`:""}${tpot!==null?` · Potensi: <b>${cp(tpot)}</b> (${pf(tpotPct||0)})`:""}</span><span class="tbl-info-hint">Klik baris satker untuk detail</span>`;
  }

  const ar=x=>st.ts===x?(st.td<0?" ▼":" ▲"):"";
  const thEl=$("#th");
  if(thEl){
    thEl.className="shat3-head";
    const r1=`<tr class="th-grp1-row"><th rowspan="3" data-s="code" class="col-code">Kode${ar("code")}</th><th rowspan="3" data-s="a" class="sticky-sat">SATKER${ar("a")}</th>`
      +visComps.map(([ck,nm,fullNm])=>`<th colspan="8" class="th-grp-c">${esc(fullNm)}</th>`).join("")
      +(showTot?`<th colspan="3" rowspan="2" class="th-grp-tot">Total Realisasi<br>${esc(tglSp2d)}</th><th rowspan="2" class="th-grp-c">Realisasi Fisik<br>${esc(tglFisik)}</th><th rowspan="2" class="th-grp-c">GAP</th><th colspan="2" rowspan="2" class="th-grp-tot">POTENSI REALISASI</th>`:"")
      +`</tr>`;
    const r2=`<tr class="th-grp2-row">`
      +visComps.map(()=>`<th colspan="4" class="th-fisik grp-start">Fisik</th><th colspan="4" class="th-keu subgrp-start">Keuangan</th>`).join("")
      +`</tr>`;
    const r3=`<tr class="th-sub-row">`
      +visComps.map(([ck,, ,subNote])=>{
        const px2="c"+ck;
        return `<th data-s="${px2}ft" class="n grp-start">Target${ar(px2+"ft")}</th>`
          +`<th data-s="${px2}fd" class="n">Realisasi sesuai dashboard${subNote?"<br>"+esc(subNote):""}${ar(px2+"fd")}</th>`
          +`<th data-s="${px2}fk" class="n">Realisasi sesuai Keuangan${ar(px2+"fk")}</th>`
          +`<th data-s="${px2}fs" class="n">Selisih${ar(px2+"fs")}</th>`
          +`<th data-s="${px2}p" class="n subgrp-start">Target${ar(px2+"p")}</th>`
          +`<th data-s="${px2}r" class="n">Realisasi${ar(px2+"r")}</th>`
          +`<th data-s="${px2}v" class="n">%${ar(px2+"v")}</th>`
          +`<th data-s="${px2}pot" class="n">Potensi Realisasi${ar(px2+"pot")}</th>`;
      }).join("")
      +(showTot?`<th data-s="p" class="n tot-start">Total Target${ar("p")}</th><th data-s="r" class="n">Total Realisasi${ar("r")}</th><th data-s="v" class="n">%${ar("v")}</th><th data-s="fv" class="n grp-start">%${ar("fv")}</th><th data-s="gap" class="n grp-start">%${ar("gap")}</th><th data-s="potTot" class="n tot-start">Rp.${ar("potTot")}</th><th data-s="potPct" class="n">%${ar("potPct")}</th>`:"")
      +`</tr>`;
    thEl.innerHTML=r1+r2+r3;
  }

  const totalCols=2+visComps.length*8+(showTot?7:0);
  const fInt=v=>v==null?'<span class="sub">–</span>':nf.format(v);
  const fDec=(v,dashZero)=>v==null?'<span class="sub">–</span>':(dashZero&&Math.abs(v)<0.005?'<span class="sub">–</span>':rp2(v));
  const fRp=(v,dashZero)=>v==null?'<span class="sub">–</span>':(dashZero&&Math.abs(v)<1?'<span class="sub">–</span>':rp(v));
  const fPct=v=>v==null?'<span class="sub">–</span>':`<span class="pct ${cl(v)}">${pf(v)}</span>`;
  setH("#tb",rows.map((r,ri)=>{
    const cCells=visComps.map(([ck])=>{
      const px2="c"+ck,fk=r[px2+"fk"],fs=r[px2+"fs"],pot=r[px2+"pot"];
      return `<td class="n grp-start">${fInt(r[px2+"ft"])}</td>`
        +`<td class="n">${fInt(r[px2+"fd"])}</td>`
        +`<td class="n${fk!=null&&fk<0?" neg":""}">${fInt(fk)}</td>`
        +`<td class="n${fs!=null&&fs<0?" neg":""}">${fInt(fs)}</td>`
        +`<td class="n subgrp-start">${fRp(r[px2+"p"],false)}</td>`
        +`<td class="n">${fRp(r[px2+"r"],false)}</td>`
        +`<td class="n">${fPct(r[px2+"v"])}</td>`
        +`<td class="n">${fRp(pot,false)}</td>`;
    }).join("");
    const totCells=showTot?`<td class="n tot-start">${rp(r.p)}</td><td class="n">${rp(r.r)}</td><td class="n">${fPct(r.v)}</td><td class="n grp-start">${r.fv!=null?pf(r.fv):'<span class="sub">–</span>'}</td><td class="n grp-start${r.gap!=null&&r.gap<0?" neg":""}">${r.gap!=null?pf(r.gap):'<span class="sub">–</span>'}</td><td class="n tot-start">${fRp(r.potTot,false)}</td><td class="n">${r.potPct!=null?pf(r.potPct):'<span class="sub">–</span>'}</td>`:"";
    return `<tr class="rinci-row shat3-row" data-shat3="${ri}"><td class="col-code">${esc(r.code)}</td><td class="col-sm sticky-sat">${esc(r.a)}</td>${cCells}${totCells}</tr>`;
  }).join("")||`<tr><td colspan="${totalCols}">Tidak ada data SHAT ASN Kategori 3 pada filter ini.</td></tr>`);

  const fCells=visComps.map(([ck])=>{
    const cs=compSum.get(ck)||{};
    return `<td class="n grp-start">${fInt(cs.ft)}</td><td class="n">${fInt(cs.fd)}</td><td class="n${cs.fk!=null&&cs.fk<0?" neg":""}">${fInt(cs.fk)}</td><td class="n${cs.fs!=null&&cs.fs<0?" neg":""}">${fInt(cs.fs)}</td><td class="n subgrp-start">${fRp(cs.p,false)}</td><td class="n">${fRp(cs.r,false)}</td><td class="n">${fPct(cs.v)}</td><td class="n">${fRp(cs.pot,false)}</td>`;
  }).join("");
  const fTotCells=showTot?`<td class="n tot-start">${rp(tp)}</td><td class="n">${rp(tr)}</td><td class="n">${fPct(tv)}</td><td class="n grp-start">${tfv!=null?pf(tfv):"—"}</td><td class="n grp-start">${tgap!=null?pf(tgap):"—"}</td><td class="n tot-start">${fRp(tpot,false)}</td><td class="n">${tpotPct!=null?pf(tpotPct):"—"}</td>`:"";
  setH("#tf",`<tr><td colspan="2" class="sticky-sat">Total (${nf.format(rows.length)} satker)</td>${fCells}${fTotCells}</tr>`);
  setH("#pg","");
  document.querySelectorAll("[data-tab]").forEach(b=>b.classList.toggle("on",b.dataset.tab===st.tab));
}
window.__DSB_S5_OK=1;

;

window.__DSB_S6=1;
async function mkShat3PDF(){
  await lib(JSPDF,hasPdf);
  const F=curF(),q=st.q.trim().toLowerCase(),k=st.ts,dr=st.td;
  const{rows:rawRows,hasAnyOth,coaSatCnt,fisSatCnt}=buildShat3Data(F);
  let rows=rawRows;
  if(q)rows=rows.filter(r=>(r.code+" "+r.a+" "+r.stLbl).toLowerCase().includes(q));
  if(!rows.length)throw Error("Tidak ada data SHAT ASN Kategori 3 pada filter saat ini.");
  rows.sort((a,b)=>{const av=a[k],bv=b[k];if(av==null&&bv==null)return 0;if(av==null)return 1;if(bv==null)return -1;return typeof av==="string"?av.localeCompare(bv)*dr:(av-bv)*dr});
  const comps=hasAnyOth?[...SHAT3_COMPS,["oth","Komponen Lainnya","Komponen Lainnya",""]]:SHAT3_COMPS;
  const{tp,tr,ts,tv,compSum,tfv,tgap,tpot,tpotPct,ftTot,fd54Tot}=summarizeShat3(rows,comps);

  const fd=fdate(),tglSp2d=fd?fd.txt:String(meta.ts||"").slice(0,10),iso=fd?fd.iso:new Date().toISOString().slice(0,10);
  const tglFisik=SHAT3_FISIK&&SHAT3_FISIK.meta&&SHAT3_FISIK.meta.ts?SHAT3_FISIK.meta.ts:"Belum diunggah";
  const fl=activeFilterLabels();
  if(q)fl.push("Cari: "+st.q.trim());

  /* F4 Landscape: 330 mm x 215 mm */
  const d=new window.jspdf.jsPDF({orientation:"landscape",unit:"mm",format:[215,330]});
  const W=d.internal.pageSize.getWidth(),H=d.internal.pageSize.getHeight(),M0=10,CW=W-2*M0;
  const GR=[11,107,87],GD=[7,61,51],GO=[227,183,60],INK=[20,35,31],MU=[93,109,104];
  const T=(sz,b,c)=>{d.setFont("helvetica",b?"bold":"normal");d.setFontSize(sz);d.setTextColor(...(c||INK))};
  const pctClr=v=>v>=90?[5,150,105]:v>=80?[37,99,235]:v>=70?[217,119,6]:[225,29,72];
  let y=0;
  const room=h=>{if(y+h>H-13){d.addPage();y=11;return true}return false};

  /* Cover Banner F4 Landscape */
  d.setFillColor(...GD);d.rect(0,0,W,27,"F");
  d.setFillColor(...GO);d.rect(0,27,W,1,"F");
  T(8,1,GO);d.text("KEMENTERIAN ATR/BPN · PROVINSI SULAWESI SELATAN",M0,8.5);
  T(15,1,[255,255,255]);d.text(san("Laporan Progres Fisik & Keuangan SHAT PTSL ASN Kategori 3 (7971.QAA.U03)"),M0,16);
  const subTxt=san(`Data SP2D: ${tglSp2d} | Data Fisik: ${tglFisik} | ${fl.length?"Filter: "+fl.join(" | "):rows.length+" Satuan Kerja"}`);
  T(8,0,[216,230,225]);d.text(d.splitTextToSize(subTxt,CW)[0],M0,22.5);

  /* 5 Kartu KPI Ringkas */
  y=31.5;
  const kList=[
    ["TOTAL TARGET (PAGU)",cp(tp),"Rp "+rp(tp)],
    ["TOTAL REALISASI (SP2D)",cp(tr),"Serapan: "+pf(tv)],
    ["REALISASI FISIK (054)",tfv!==null?pf(tfv):"-",fisSatCnt?nf.format(fd54Tot)+" / "+nf.format(ftTot)+" bid.":"Data fisik belum diunggah"],
    ["GAP (KEUANGAN - FISIK)",tgap!==null?pf(tgap):"-",ts<0?"Sisa minus Rp "+rp(ts):"Sisa pagu "+cp(ts)],
    ["POTENSI REALISASI",tpot!==null?cp(tpot):"-",tpotPct!==null?pf(tpotPct)+" dari Total Target":"Perlu COA & Data Fisik"]
  ];
  const kw=(CW-12)/5;
  kList.forEach((k0,i)=>{
    const x=M0+i*(kw+3);
    d.setFillColor(235,244,240);d.roundedRect(x,y,kw,15,1.8,1.8,"F");
    T(6.5,1,MU);d.text(san(k0[0]),x+2.5,y+4.4);
    T(10.5,1,i===1?pctClr(tv):INK);d.text(san(k0[1]),x+2.5,y+9.8);
    T(6.8,0,MU);d.text(d.splitTextToSize(san(k0[2]),kw-4)[0],x+2.5,y+13.4);
  });

  /* 4 Kartu Komponen 051-054 */
  y=49.5;
  const cw4=(CW-9)/4;
  SHAT3_COMPS.forEach(([ck,nm],i)=>{
    const x=M0+i*(cw4+3),cs=compSum.get(ck)||{},v=cs.v;
    d.setFillColor(246,248,252);d.setDrawColor(220,228,235);d.roundedRect(x,y,cw4,19,1.8,1.8,"FD");
    T(6.4,1,GR);d.text(san(ck+" - "+nm),x+2.5,y+4.4,{maxWidth:cw4-16});
    if(v!==null){T(8.4,1,pctClr(v));d.text(pf(v),x+cw4-2.5,y+4.6,{align:"right"})}
    else{T(8,1,MU);d.text("-",x+cw4-2.5,y+4.6,{align:"right"})}
    T(6.6,0,MU);
    d.text(san("Keu: "+(cs.r!==null?cp(cs.r):"-")+" / "+(cs.p!==null?cp(cs.p):"-")),x+2.5,y+10.4);
    d.text(san("Fisik: "+(cs.fd!==null?nf.format(cs.fd):"-")+" / "+(cs.ft!==null?nf.format(cs.ft):"-")+(cs.pot!==null?" | Pot: "+cp(cs.pot):"")),x+2.5,y+13.8);
    d.setFillColor(226,232,240);d.roundedRect(x+2.5,y+15.6,cw4-5,2.2,1,1,"F");
    if(v!==null&&v>0){d.setFillColor(...pctClr(v));d.roundedRect(x+2.5,y+15.6,(cw4-5)*Math.min(100,v)/100,2.2,1,1,"F")}
  });

  /* Helper cetak sub-bagian Tabel 1 (dua komponen berdampingan = 18 kolom di F4 Landscape 310 mm) */
  const fI=v=>v==null?"-":nf.format(v);
  const fD=(v,dz)=>v==null?"-":(dz&&Math.abs(v)<0.005?"-":rp2(v));
  const fR=(v,dz)=>v==null?"-":(dz&&Math.abs(v)<1?"-":rp(v));
  const fP=v=>v==null?"-":pf(v);

  const drawCompPair=(title,pairComps)=>{
    if(room(36)){}
    T(9.5,1,GD);d.text(san(title),M0,y+3.6);y+=5.4;
    const rawW=[11.5,36];
    pairComps.forEach(()=>rawW.push(12,17,15,12,18.5,18.5,11.5,18.5));
    const sumW=rawW.reduce((a,b)=>a+b,0),colW=rawW.map(w=>w/sumW*CW);
    const xP=[M0];for(let i=0;i<colW.length-1;i++)xP.push(xP[i]+colW[i]);
    const HH=17.4,L1=5.4,L2=4.4,L3=7.6;

    const hdr=()=>{
      room(HH+6);
      d.setLineWidth(0.25);
      /* Blok kiri Kode & SATKER menyatu penuh 3 tingkat */
      const leftW=xP[2]-M0;
      d.setFillColor(...GD);d.rect(M0,y,leftW,HH,"F");
      d.setDrawColor(200,220,214);d.rect(M0,y,leftW,HH,"S");
      d.line(xP[1],y,xP[1],y+HH);
      T(6.5,1,[255,255,255]);
      d.text("Kode",xP[0]+colW[0]/2,y+HH/2+1,{align:"center"});
      d.text("SATKER",xP[1]+colW[1]/2,y+HH/2+1,{align:"center"});

      let ci=2;
      pairComps.forEach(([ck,nm,fullNm,subNote])=>{
        const gx=xP[ci],gwF=colW[ci]+colW[ci+1]+colW[ci+2]+colW[ci+3],gwK=colW[ci+4]+colW[ci+5]+colW[ci+6]+colW[ci+7],gw=gwF+gwK;
        /* Tingkat 1: Nama Komponen */
        d.setFillColor(...GD);d.rect(gx,y,gw,L1,"F");
        T(6.6,1,[255,255,255]);
        d.text(san(fullNm),gx+gw/2,y+3.7,{align:"center",maxWidth:gw-2});
        /* Tingkat 2: Fisik vs Keuangan */
        d.setFillColor(29,78,128);d.rect(gx,y+L1,gwF,L2,"F");
        d.setFillColor(...GR);d.rect(xP[ci+4],y+L1,gwK,L2,"F");
        T(6.2,1,[255,255,255]);
        d.text("Fisik",gx+gwF/2,y+L1+3.0,{align:"center"});
        d.text("Keuangan",xP[ci+4]+gwK/2,y+L1+3.0,{align:"center"});
        /* Tingkat 3: Sub-kolom terang kontras tinggi */
        d.setFillColor(226,236,248);d.rect(gx,y+L1+L2,gwF,L3,"F");
        d.setFillColor(223,242,234);d.rect(xP[ci+4],y+L1+L2,gwK,L3,"F");
        const lbls=["Target",subNote?"Real. Dash\n"+subNote:"Real. Dash","Real. Keu","Selisih","Target","Realisasi","%","Potensi"];
        lbls.forEach((lb,li)=>{
          const isF=li<4,cx=xP[ci+li]+colW[ci+li]/2;
          T(5.7,1,isF?[21,52,92]:[10,74,58]);
          const lns=lb.includes("\n")?lb.split("\n"):d.splitTextToSize(san(lb),colW[ci+li]-1.2);
          if(lns.length>1)lns.slice(0,2).forEach((ln,j)=>d.text(san(ln),cx,y+L1+L2+3.1+j*2.9,{align:"center",maxWidth:colW[ci+li]-1}));
          else d.text(san(lns[0]),cx,y+L1+L2+4.5,{align:"center"});
          if(li>0){
            d.setDrawColor(isF?185:180,isF?205:214,isF?228:202);
            d.line(xP[ci+li],y+L1+L2,xP[ci+li],y+HH);
          }
        });
        /* Garis pembatas header */
        d.setDrawColor(235,245,242);
        d.line(gx,y,gx,y+HH);
        d.line(xP[ci+4],y+L1,xP[ci+4],y+HH);
        d.line(gx,y+L1,gx+gw,y+L1);
        d.line(gx,y+L1+L2,gx+gw,y+L1+L2);
        ci+=8;
      });
      d.setDrawColor(...GO);d.setLineWidth(0.5);d.line(M0,y+HH,M0+CW,y+HH);
      d.setLineWidth(0.2);
      y+=HH;
    };
    hdr();

    rows.forEach((r,ri)=>{
      T(6.1,0);const sLines=d.splitTextToSize(san(r.a),colW[1]-2.2);
      const rh=Math.max(4.8,sLines.length*2.9+1.9);
      if(room(rh))hdr();
      if(ri%2){d.setFillColor(246,249,252);d.rect(M0,y,CW,rh,"F")}
      T(6.1,0,INK);d.text(san(r.code),xP[0]+colW[0]/2,y+3.3,{align:"center"});
      sLines.forEach((ln,li)=>d.text(ln,xP[1]+1.2,y+3.3+li*2.9));
      let ci=2;
      pairComps.forEach(([ck])=>{
        const px2="c"+ck,fk=r[px2+"fk"],fs=r[px2+"fs"],v=r[px2+"v"],pot=r[px2+"pot"];
        const vals=[
          [fI(r[px2+"ft"]),INK,0],[fI(r[px2+"fd"]),INK,0],[fI(fk),fk!=null&&fk<0?[225,29,72]:INK,0],[fI(fs),fs!=null&&fs<0?[225,29,72]:INK,0],
          [fR(r[px2+"p"],false),INK,0],[fR(r[px2+"r"],false),INK,0],[fP(v),v!=null?pctClr(v):MU,1],[fR(pot,false),INK,0]
        ];
        vals.forEach(([txt,clr,bld],vi)=>{
          T(5.9,bld,clr);d.text(san(txt),xP[ci+vi]+colW[ci+vi]-1,y+3.3,{align:"right"});
          if(vi>0){d.setDrawColor(228,234,240);d.line(xP[ci+vi],y,xP[ci+vi],y+rh)}
        });
        d.setDrawColor(186,202,212);d.line(xP[ci],y,xP[ci],y+rh);d.line(xP[ci+4],y,xP[ci+4],y+rh);
        ci+=8;
      });
      d.setDrawColor(218,226,232);d.line(xP[1],y,xP[1],y+rh);d.line(M0,y,M0,y+rh);d.line(M0+CW,y,M0+CW,y+rh);
      d.line(M0,y+rh,M0+CW,y+rh);
      y+=rh;
    });

    if(room(6))hdr();
    d.setFillColor(225,240,234);d.rect(M0,y,CW,6,"F");
    T(6.2,1,GD);d.text(san(`Total (${rows.length} Satker)`),xP[0]+1.5,y+4.1);
    let fci=2;
    pairComps.forEach(([ck])=>{
      const cs=compSum.get(ck)||{};
      const vals=[
        [fI(cs.ft),GD],[fI(cs.fd),GD],[fI(cs.fk),cs.fk!=null&&cs.fk<0?[225,29,72]:GD],[fI(cs.fs),cs.fs!=null&&cs.fs<0?[225,29,72]:GD],
        [fR(cs.p,false),GD],[fR(cs.r,false),GD],[fP(cs.v),cs.v!=null?pctClr(cs.v):MU],[fR(cs.pot,false),GD]
      ];
      vals.forEach(([txt,clr],vi)=>{T(5.9,1,clr);d.text(san(txt),xP[fci+vi]+colW[fci+vi]-1,y+4.1,{align:"right"})});
      d.setDrawColor(175,205,195);d.line(xP[fci],y,xP[fci],y+6);d.line(xP[fci+4],y,xP[fci+4],y+6);
      fci+=8;
    });
    d.setDrawColor(175,205,195);d.rect(M0,y,CW,6,"S");
    y+=9.5;
  };

  y=72;
  drawCompPair("Tabel 1A. Progres Realisasi Komponen 051 & 052 (Fisik & Keuangan)",[SHAT3_COMPS[0],SHAT3_COMPS[1]]);
  drawCompPair("Tabel 1B. Progres Realisasi Komponen 053 & 054 (Fisik & Keuangan)",[SHAT3_COMPS[2],SHAT3_COMPS[3]]);

  /* Tabel 2. Total Keseluruhan Progres (Struktur Lampiran 2) */
  if(room(34)){}
  T(9.5,1,GD);d.text(san("Tabel 2. Total Keseluruhan Progres SHAT ASN Kategori 3"),M0,y+3.6);y+=5.4;
  const wT2=[15,63,38,38,24,34,26,42,30];
  const sT2=wT2.reduce((a,b)=>a+b,0),cW2=wT2.map(w=>w/sT2*CW),xP2=[M0];
  for(let i=0;i<cW2.length-1;i++)xP2.push(xP2[i]+cW2[i]);

  const hdrT2=()=>{
    const H2=13.2,T1=6.8,T2=6.4;
    room(H2+6);
    d.setLineWidth(0.25);
    /* Kode & Satuan Kerja menyatu vertikal */
    d.setFillColor(...GD);d.rect(M0,y,xP2[2]-M0,H2,"F");
    T(7,1,[255,255,255]);
    d.text("Kode",xP2[0]+cW2[0]/2,y+H2/2+1,{align:"center"});
    d.text("Satuan Kerja",xP2[1]+cW2[1]/2,y+H2/2+1,{align:"center"});
    /* Kelompok kolom Level 1 */
    d.setFillColor(...GR);d.rect(xP2[2],y,cW2[2]+cW2[3]+cW2[4],T1,"F");
    d.setFillColor(29,78,128);d.rect(xP2[5],y,cW2[5],T1,"F");
    d.setFillColor(82,66,44);d.rect(xP2[6],y,cW2[6],T1,"F");
    d.setFillColor(15,118,110);d.rect(xP2[7],y,cW2[7]+cW2[8],T1,"F");
    T(6.8,1,[255,255,255]);
    d.text(san("Total Realisasi "+tglSp2d),xP2[2]+(cW2[2]+cW2[3]+cW2[4])/2,y+4.5,{align:"center"});
    const fisHdrLns=d.splitTextToSize(san("Realisasi Fisik "+tglFisik),cW2[5]-2);
    if(fisHdrLns.length>1)fisHdrLns.slice(0,2).forEach((ln,j)=>d.text(ln,xP2[5]+cW2[5]/2,y+2.8+j*2.7,{align:"center"}));
    else d.text(fisHdrLns[0],xP2[5]+cW2[5]/2,y+4.5,{align:"center"});
    d.text("GAP",xP2[6]+cW2[6]/2,y+4.5,{align:"center"});
    d.text("POTENSI REALISASI",xP2[7]+(cW2[7]+cW2[8])/2,y+4.5,{align:"center"});
    /* Sub-header Level 2 terang kontras tinggi */
    d.setFillColor(223,242,234);d.rect(xP2[2],y+T1,cW2[2]+cW2[3]+cW2[4],T2,"F");
    d.setFillColor(226,236,248);d.rect(xP2[5],y+T1,cW2[5],T2,"F");
    d.setFillColor(244,238,228);d.rect(xP2[6],y+T1,cW2[6],T2,"F");
    d.setFillColor(220,242,238);d.rect(xP2[7],y+T1,cW2[7]+cW2[8],T2,"F");
    const sub2=[["Total Target",[10,74,58]],["Total Realisasi",[10,74,58]],["%",[10,74,58]],["%",[21,52,92]],["%",[72,54,32]],["Rp.",[13,82,76]],["%",[13,82,76]]];
    sub2.forEach(([lb,clr],i)=>{
      T(6.6,1,clr);d.text(lb,xP2[2+i]+cW2[2+i]/2,y+T1+4.3,{align:"center"});
      if(i>0){d.setDrawColor(190,210,205);d.line(xP2[2+i],y+T1,xP2[2+i],y+H2)}
    });
    d.setDrawColor(235,245,242);
    [1,2,5,6,7].forEach(idx=>d.line(xP2[idx],y,xP2[idx],y+H2));
    d.line(xP2[2],y+T1,M0+CW,y+T1);
    d.setDrawColor(...GO);d.setLineWidth(0.5);d.line(M0,y+H2,M0+CW,y+H2);
    d.setLineWidth(0.2);
    y+=H2;
  };
  hdrT2();

  rows.forEach((r,ri)=>{
    T(7,0);const sLines=d.splitTextToSize(san(r.a),cW2[1]-3);
    const rh=Math.max(5.2,sLines.length*3.2+2);
    if(room(rh))hdrT2();
    if(ri%2){d.setFillColor(246,249,252);d.rect(M0,y,CW,rh,"F")}
    T(7,0,INK);d.text(san(r.code),xP2[0]+cW2[0]/2,y+3.6,{align:"center"});
    sLines.forEach((ln,li)=>d.text(ln,xP2[1]+1.5,y+3.6+li*3.2));
    T(7,0,INK);
    d.text(rp(r.p),xP2[2]+cW2[2]-1.5,y+3.6,{align:"right"});
    d.text(rp(r.r),xP2[3]+cW2[3]-1.5,y+3.6,{align:"right"});
    T(7,1,pctClr(r.v));d.text(r.p?pf(r.v):"-",xP2[4]+cW2[4]-1.5,y+3.6,{align:"right"});
    T(7,0,r.fv!=null?INK:MU);d.text(r.fv!=null?pf(r.fv):"-",xP2[5]+cW2[5]-1.5,y+3.6,{align:"right"});
    T(7,0,r.gap!=null&&r.gap<0?[225,29,72]:(r.gap!=null?INK:MU));d.text(r.gap!=null?pf(r.gap):"-",xP2[6]+cW2[6]-1.5,y+3.6,{align:"right"});
    T(7,0,r.potTot!=null?INK:MU);d.text(fR(r.potTot,false),xP2[7]+cW2[7]-1.5,y+3.6,{align:"right"});
    T(7,0,r.potPct!=null?INK:MU);d.text(r.potPct!=null?pf(r.potPct):"-",xP2[8]+cW2[8]-1.5,y+3.6,{align:"right"});
    d.setDrawColor(218,226,232);
    for(let idx=1;idx<xP2.length;idx++)d.line(xP2[idx],y,xP2[idx],y+rh);
    d.rect(M0,y,CW,rh,"S");
    y+=rh;
  });

  if(room(6.2))hdrT2();
  d.setFillColor(225,240,234);d.rect(M0,y,CW,6.2,"F");
  T(7.2,1,GD);d.text(san(`Total (${rows.length} Satker)`),xP2[0]+1.5,y+4.2);
  d.text(rp(tp),xP2[2]+cW2[2]-1.5,y+4.2,{align:"right"});
  d.text(rp(tr),xP2[3]+cW2[3]-1.5,y+4.2,{align:"right"});
  T(7.2,1,pctClr(tv));d.text(pf(tv),xP2[4]+cW2[4]-1.5,y+4.2,{align:"right"});
  T(7.2,1,GD);d.text(tfv!==null?pf(tfv):"-",xP2[5]+cW2[5]-1.5,y+4.2,{align:"right"});
  d.text(tgap!==null?pf(tgap):"-",xP2[6]+cW2[6]-1.5,y+4.2,{align:"right"});
  d.text(fR(tpot,false),xP2[7]+cW2[7]-1.5,y+4.2,{align:"right"});
  d.text(tpotPct!==null?pf(tpotPct):"-",xP2[8]+cW2[8]-1.5,y+4.2,{align:"right"});
  d.setDrawColor(175,205,195);for(let idx=2;idx<xP2.length;idx++)d.line(xP2[idx],y,xP2[idx],y+6.2);
  d.rect(M0,y,CW,6.2,"S");
  y+=10;

  /* Rekapitulasi per Akun (7971.QAA.U03) */
  const akAgg=new Map();
  rows.forEach(r=>r.akList.forEach(a=>{const o=akAgg.get(a.ak)||{ak:a.ak,akNm:a.akNm,p:0,r:0};o.p+=a.p;o.r+=a.r;akAgg.set(a.ak,o)}));
  const akSumRows=[...akAgg.values()].sort((a,b)=>a.ak.localeCompare(b.ak)).map(a=>[a.ak,a.akNm,rp(a.p),pf(pc(a.p,tp)),rp(a.r),rp(a.p-a.r),a.p?pf(pc(a.r,a.p)):"-"]);
  if(akSumRows.length){
    if(room(22)){}
    T(9.5,1,GR);d.text(san("Rekapitulasi per Akun (7971.QAA.U03)"),M0,y+3.5);y+=5.2;
    const cols=[{l:"Kode Akun",w:24,a:"l"},{l:"Uraian Akun",w:105,a:"l"},{l:"Pagu (Rp)",w:38,a:"r"},{l:"Porsi",w:22,a:"r"},{l:"Realisasi (Rp)",w:38,a:"r"},{l:"Sisa Pagu (Rp)",w:38,a:"r"},{l:"Serapan",w:25,a:"r"}];
    const sumCW=cols.reduce((a,c)=>a+c.w,0),wArr=cols.map(c=>c.w/sumCW*CW);
    const aHdr=()=>{room(6.5);d.setFillColor(...GR);d.rect(M0,y,CW,5.8,"F");T(7,1,[255,255,255]);let cx=M0;cols.forEach((c,i)=>{c.a==="r"?d.text(san(c.l),cx+wArr[i]-1.5,y+4,{align:"right"}):d.text(san(c.l),cx+1.5,y+4);cx+=wArr[i]});y+=5.8};
    aHdr();
    akSumRows.forEach((r,ri)=>{
      T(7,0);const h=5.2;if(room(h))aHdr();
      if(ri%2){d.setFillColor(244,247,250);d.rect(M0,y,CW,h,"F")}
      T(7,0,INK);let cx=M0;r.forEach((v,i)=>{cols[i].a==="r"?d.text(san(v),cx+wArr[i]-1.5,y+3.6,{align:"right"}):d.text(san(v),cx+1.5,y+3.6);cx+=wArr[i]});
      d.setDrawColor(230,235,240);d.line(M0,y+h,M0+CW,y+h);y+=h;
    });
    if(room(5.8))aHdr();
    d.setFillColor(225,240,234);d.rect(M0,y,CW,5.8,"F");T(7,1,GD);
    let cx=M0;["Total","",rp(tp),"100,00%",rp(tr),rp(ts),pf(tv)].forEach((v,i)=>{cols[i].a==="r"?d.text(san(v),cx+wArr[i]-1.5,y+4,{align:"right"}):d.text(san(v),cx+1.5,y+4);cx+=wArr[i]});
  }

  const nPages=d.getNumberOfPages();
  for(let i=1;i<=nPages;i++){
    d.setPage(i);T(7,0,MU);
    d.text(san(`Dashboard Realisasi Anggaran ATR/BPN Sulawesi Selatan - F4 Landscape (SHAT ASN Kategori 3 · SP2D ${tglSp2d} · Fisik ${tglFisik})`),M0,H-6);
    d.text(`Halaman ${i} dari ${nPages}`,W-M0,H-6,{align:"right"});
  }
  return{blob:d.output("blob"),fn:`Progres-SHAT-ASN-Kategori-3-F4-${iso}.pdf`,w:W,h:H,pages:nPages};
}
async function dlShat3PDF(){
  const b=$("#shat3-pdf"),h0=b?b.innerHTML:"";
  if(b){b.disabled=true;b.textContent="Menyiapkan PDF…"}
  try{
    const{blob,fn}=await mkShat3PDF();
    const u=URL.createObjectURL(blob),a=document.createElement("a");
    a.href=u;a.download=fn;document.body.appendChild(a);a.click();a.remove();
    setTimeout(()=>URL.revokeObjectURL(u),1000);
    msg("File PDF F4 Landscape SHAT ASN Kategori 3 disimpan.");
  }catch(e){msg("Gagal membuat PDF SHAT ASN Kategori 3: "+errTxt(e),1)}
  finally{if(b){b.disabled=false;if(h0)b.innerHTML=h0}}
}
window.__DSB_S6_OK=1;

;

window.__DSB_S7=1;
const LS_HIST_SNAPS="dsb_hist_snaps_v1";
const _localSnaps=new Map();
let _baseTotCache=null;

function baseTotalsSummary(){
  if(!_baseTotCache){
    const p=ROWS0.reduce((a,r)=>a+r[5],0),r=ROWS0.reduce((a,r)=>a+r[6],0);
    _baseTotCache={id:"__DEFAULT__",src:BASE.src,ts:BASE.ts,p,r,serapan:+pc(r,p).toFixed(2),user:"Sistem",uploadedAt:BASE.ts,isDefault:true};
  }
  return _baseTotCache;
}
function normHistItem(h){
  if(!h||typeof h!=="object")return null;
  const p=Number(h.p||0),r=Number(h.r||0),sr=h.serapan!=null?Number(h.serapan):+pc(r,p).toFixed(2);
  const toN=v=>(v===""||v==null||isNaN(Number(v)))?null:Number(v);
  return {
    id:String(h.id||""),src:String(h.src||""),ts:String(h.ts||""),p,r,serapan:sr,
    user:String(h.user||""),uploadedAt:String(h.uploadedAt||""),status:String(h.status||""),
    dp:toN(h.dp),dr:toN(h.dr),dv:toN(h.dv),prevRef:String(h.prevRef||""),
    hasSnap:!!h.hasSnap,hasRaw:!!h.hasRaw,rawUrl:String(h.rawUrl||"")
  };
}
function normHistList(arr){return Array.isArray(arr)?arr.map(normHistItem).filter(Boolean):[]}
function loadLocalSnaps(){
  try{
    const obj=JSON.parse(localStorage.getItem(LS_HIST_SNAPS)||"null");
    if(obj&&typeof obj==="object"){
      Object.keys(obj).forEach(k=>{if(obj[k]&&Array.isArray(obj[k].rows))_localSnaps.set(k,obj[k])});
    }
  }catch(e){}
}
function persistLocalSnaps(){
  if(isGAS)return;
  const entries=[..._localSnaps.entries()].slice(-5);
  while(entries.length){
    try{
      const o={};entries.forEach(([k,v])=>{o[k]=v});
      localStorage.setItem(LS_HIST_SNAPS,JSON.stringify(o));
      return;
    }catch(e){entries.shift()}
  }
}
function putLocalSnap(id,ds){
  if(!id||!ds||!Array.isArray(ds.rows))return;
  _localSnaps.set(String(id),ds);
  persistLocalSnaps();
}
function migrateLocalSnap(oldId,newId){
  if(!oldId||!newId||oldId===newId)return;
  const s=_localSnaps.get(String(oldId));
  if(s){_localSnaps.delete(String(oldId));_localSnaps.set(String(newId),s);persistLocalSnaps()}
}
function getLocalSnap(id){return _localSnaps.get(String(id))||null}
function hasLocalSnap(id){return !!id&&_localSnaps.has(String(id))}

function buildHistTimeline(){
  const b={...baseTotalsSummary(),v:pc(baseTotalsSummary().r,baseTotalsSummary().p),ord:0,dp:null,dr:null,dv:null,prevSrc:"",prevId:"",st:usingDefault?"Aktif":"Bawaan"};
  const chain=[b];
  const hasExplicitAct=!usingDefault&&hist.some(h=>h.status==="Aktif");
  hist.forEach((rawH,idx)=>{
    const h=normHistItem(rawH)||{src:"",ts:"",p:0,r:0,serapan:0,user:"",uploadedAt:"",status:"",id:""};
    const prev=chain[chain.length-1];
    const dp=h.dp!==null?h.dp:(h.p-prev.p);
    const dr=h.dr!==null?h.dr:(h.r-prev.r);
    const dv=h.dv!==null?h.dv:+((pc(h.r,h.p)-pc(prev.r,prev.p)).toFixed(2));
    const prevSrc=h.prevRef||(prev.src+(prev.ts?" ("+prev.ts+")":""));
    let stLbl="Sebelumnya";
    if(!usingDefault){
      stLbl=hasExplicitAct?(h.status||"Sebelumnya"):(idx===hist.length-1?"Aktif":"Sebelumnya");
    }
    chain.push({
      ...h,v:pc(h.r,h.p),user:h.user||"–",up:h.uploadedAt||"–",st:stLbl,
      ord:idx+1,dp,dr,dv,prevSrc,prevId:prev.isDefault?"__DEFAULT__":prev.id
    });
  });
  return{base:b,uploads:chain.slice(1),all:[...chain.slice(1).reverse(),b]};
}
function fmtDeltaRp(n){return n>0?"+Rp "+rp(n):(n<0?"-Rp "+rp(Math.abs(n)):"Rp 0")}
function fmtDeltaPoin(v){return v>0?"+"+v.toFixed(2).replace(".",",")+" poin":(v<0?"-"+Math.abs(v).toFixed(2).replace(".",",")+" poin":"0,00 poin")}

function renderHistoryTable(){
  const tl=buildHistTimeline();
  const sumEl=$("#hist-summary");
  if(sumEl){
    const act=tl.all.find(x=>x.st==="Aktif")||tl.base;
    const ref=act.ord>0?act:(tl.uploads.length?tl.uploads[tl.uploads.length-1]:null);
    const snapCnt=tl.uploads.filter(x=>x.hasSnap||hasLocalSnap(x.id)).length;
    const rawCnt=tl.uploads.filter(x=>x.hasRaw||x.rawUrl).length;
    let dCls="";
    if(ref)dCls=ref.dr>0?"pos":(ref.dr<0?"neg":"");
    const dMain=ref?(ref.dr===0&&ref.dp===0?"Tidak berubah (Rp 0)":fmtDeltaRp(ref.dr)):"Baseline awal";
    const dSub=ref?("vs "+ref.prevSrc):"Belum ada unggahan SP2D";
    const pTxt=ref?(fmtDeltaPoin(ref.dv)+(ref.dp?" · Pagu "+fmtDeltaRp(ref.dp):" · Pagu tetap")):"–";
    const fUrl=serverInfo&&serverInfo.folderUrl?`<a href="${esc(serverInfo.folderUrl)}" target="_blank" rel="noopener">Buka Folder Google Drive ↗</a>`:"";
    sumEl.innerHTML=`<div class="hist-kpis">
      <div class="hist-kpi"><small>Data Aktif Saat Ini</small><b title="${esc(act.src)}">${esc(act.src)}</b><span>Diunduh ${esc(act.ts)} · Serapan ${pf(act.v)}</span></div>
      <div class="hist-kpi ${dCls}"><small>Selisih Realisasi (vs Update Sebelumnya)</small><b>${esc(dMain)}</b><span title="${esc(dSub)}">${esc(dSub)}</span></div>
      <div class="hist-kpi ${ref&&ref.dv>0?"pos":(ref&&ref.dv<0?"neg":"")}"><small>Perubahan Serapan &amp; Pagu</small><b>${ref?esc(fmtDeltaPoin(ref.dv)):"–"}</b><span>${esc(pTxt)}</span></div>
      <div class="hist-kpi"><small>Arsip Riwayat Siap Dipanggil</small><b>${nf.format(snapCnt)} arsip + Bawaan</b><span>${isGAS?(rawCnt?nf.format(rawCnt)+" file Excel asli di Drive":"Folder Drive Riwayat_SP2D"):"Tersimpan di memori browser"}</span></div>
    </div>
    <div class="hist-drive-note"><span>Setiap unggahan <b>Realisasi FA berdasarkan SP2D</b> otomatis diarsipkan${isGAS?" di subfolder <b>Riwayat_SP2D</b> Google Drive":""} sehingga versi sebelumnya dapat dipanggil kembali kapan saja.</span>${fUrl}</div>`;
    sumEl.hidden=false;
  }

  const pillCls=s=>s==="Aktif"?"ok":s==="Bawaan"?"pri":"mut";
  const deltaCell=h=>{
    if(h.isDefault)return `<td class="hist-delta"><span class="sub">Baseline (Data awal)</span></td>`;
    if(h.dr===0&&h.dp===0){
      return `<td class="hist-delta"><div class="hist-delta-main zero">Tidak berubah (Rp 0)</div><div class="hist-delta-sub">0,00 poin · vs ${esc(h.prevSrc)}</div></td>`;
    }
    const cls=h.dr>0?"pos":(h.dr<0?"neg":"zero");
    const paguTxt=h.dp?` · Pagu ${fmtDeltaRp(h.dp)}`:"";
    return `<td class="hist-delta"><div class="hist-delta-main ${cls}">${fmtDeltaRp(h.dr)}</div><div class="hist-delta-sub">${fmtDeltaPoin(h.dv)}${esc(paguTxt)} · vs ${esc(h.prevSrc)}</div></td>`;
  };
  const actCell=h=>{
    const btns=[];
    if(h.st==="Aktif"){
      btns.push(`<span class="hist-cur-tag">✓ Aktif</span>`);
    }else if(h.isDefault){
      btns.push(`<button class="btn sm btn-hist-load" type="button" data-hload="__DEFAULT__" title="Kembalikan ke Data bawaan">↺ Pulihkan</button>`);
    }else if(h.hasSnap||hasLocalSnap(h.id)){
      btns.push(`<button class="btn sm btn-hist-load" type="button" data-hload="${esc(h.id)}" title="Panggil kembali &amp; aktifkan data versi ini">↺ Aktifkan</button>`);
    }else{
      btns.push(`<span class="sub" title="Diunggah sebelum fitur arsip otomatis Drive aktif">Arsip lama</span>`);
    }
    if(h.ord>0&&(h.hasSnap||h.st==="Aktif"||hasLocalSnap(h.id))){
      btns.push(`<button class="btn sm btn-hist-cmp" type="button" data-hcmp="${esc(h.id)}" title="Lihat selisih per satuan kerja dibanding update sebelumnya">Δ Satker</button>`);
    }
    if(h.rawUrl){
      btns.push(`<a class="btn sm btn-hist-raw" href="${esc(h.rawUrl)}" target="_blank" rel="noopener" title="Buka berkas Excel asli di Google Drive">⬇ Excel</a>`);
    }
    return `<td><div class="hist-acts">${btns.join("")}</div></td>`;
  };
  const row=h=>`<tr><td class="col-wrap">${esc(h.src)}</td><td>${esc(h.ts)}</td><td class="n">${rp(h.p)}</td><td class="n">${rp(h.r)}</td><td class="n"><span class="pct ${cl(h.v)}">${pf(h.v)}</span></td>${deltaCell(h)}<td class="col-sm">${esc(h.user||"–")}</td><td>${esc(h.up||"–")}</td><td><span class="st-pill ${pillCls(h.st)}">${h.st==="Aktif"?"✓ ":""}${esc(h.st)}</span></td>${actCell(h)}</tr>`;
  setH("#hs",sortHs(tl.all,st.hs.hs).map(row).join(""));
}

function archiveRawSp2dToDrive(uploadId,file,tok){
  if(!isGAS||!uploadId||!file||file.size>3500000)return;
  const rd=new FileReader();
  rd.onload=()=>{
    const resStr=String(rd.result||""),idx=resStr.indexOf(",");
    if(idx<0)return;
    const b64=resStr.slice(idx+1);
    setSync(true,"Mengarsipkan file Excel ke Drive…");
    GAS_BRIDGE.run()
      .withSuccessHandler(res=>{
        setSync(false);
        if(res&&res.success&&res.data&&Array.isArray(res.data.history)){
          hist=normHistList(res.data.history);
          head();save();
          toast("☁ Berkas Excel SP2D asli ikut tersimpan di Google Drive.");
        }
      })
      .withFailureHandler(()=>{setSync(false)})
      .saveSp2dRawFile(uploadId,file.name,b64,file.type||"",tok);
  };
  try{rd.readAsDataURL(file)}catch(e){}
}

function satkerTotalsFromDs(ds){
  if(!ds||!Array.isArray(ds.SAT)||!Array.isArray(ds.rows))return[];
  const m=new Map();
  ds.SAT.forEach((s,i)=>{m.set(i,{code:String(s[0]),name:String(s[1]),p:0,r:0})});
  ds.rows.forEach(r=>{const o=m.get(r[0]);if(o){o.p+=Number(r[5]||0);o.r+=Number(r[6]||0)}});
  return[...m.values()];
}

function activateHistoryItem(id){
  const prevP=RW.reduce((a,r)=>a+r[5],0),prevR=RW.reduce((a,r)=>a+r[6],0),prevV=pc(prevR,prevP);
  const dl=(x,y)=>(x-y>=0?"+":"-")+cp(Math.abs(x-y));
  const finish=(ds,newHist,isDef)=>{
    usingDefault=!!isDef;
    hist=normHistList(newHist);
    const nP=ds.rows.reduce((a,r)=>a+r[5],0),nR=ds.rows.reduce((a,r)=>a+r[6],0),nV=pc(nR,nP),dv=nV-prevV;
    apply(ds);save();
    if(window.adkRender&&document.querySelector('[data-view="adk"]')&&!document.querySelector('[data-view="adk"]').hidden)adkRender();
    msg(`<b>Data dipulihkan</b> ke versi “${esc(ds.meta.src)}” (diunduh ${esc(ds.meta.ts)}).<br>Pagu ${cp(nP)} (${dl(nP,prevP)}) · Realisasi ${cp(nR)} (${dl(nR,prevR)}) · Serapan ${pf(nV)} (${dv>=0?"+":"-"}${Math.abs(dv).toFixed(2).replace(".",",")} poin) dibanding versi aktif sebelumnya.`);
  };
  if(id==="__DEFAULT__"){
    const baseDs={SAT:SAT0,rows:ROWS0,meta:BASE,aud:AUD0};
    if(isGAS){
      const doRes=tok=>{
        setSync(true,"Memulihkan Data Bawaan…");
        GAS_BRIDGE.run()
          .withSuccessHandler(res=>{
            setSync(false);
            if(res&&res.success){
              finish(baseDs,(res.data&&res.data.history)||hist,true);
              toast("☁ Data Bawaan dipulihkan di server.");
            }else if(!window.handleAuthRejection(res,"Memulihkan Data Bawaan di server",t=>doRes(t))){
              msg("<b>Gagal memulihkan Data Bawaan.</b> "+esc(res&&res.message||""),1);
            }
          })
          .withFailureHandler(err=>{setSync(false);msg("<b>Error server:</b> "+esc(errTxt(err)),1)})
          .restoreDefaultDataset(tok,satkerTotalsFromDs(baseDs).map(s=>({...s,v:pc(s.r,s.p)})));
      };
      window.requireOperatorAuth("Memulihkan Data Bawaan di server Google Drive",doRes);
    }else{
      finish(baseDs,hist.map(h=>({...h,status:"Sebelumnya"})),true);
    }
    return;
  }
  if(isGAS){
    const doAct=tok=>{
      setSync(true,"Memuat arsip riwayat dari Drive…");
      GAS_BRIDGE.run()
        .withSuccessHandler(res=>{
          setSync(false);
          if(res&&res.success&&res.data&&res.data.dataset){
            putLocalSnap(id,res.data.dataset);
            finish(res.data.dataset,res.data.history||hist,false);
            toast("☁ Versi riwayat berhasil dipanggil dari Google Drive.");
          }else if(!window.handleAuthRejection(res,"Memanggil kembali data SP2D sebelumnya dari Google Drive",t=>doAct(t))){
            msg("<b>Gagal memanggil riwayat.</b> "+esc(res&&res.message||""),1);
          }
        })
        .withFailureHandler(err=>{setSync(false);msg("<b>Error server:</b> "+esc(errTxt(err)),1)})
        .activateHistoryDataset(id,tok);
    };
    window.requireOperatorAuth("Memanggil kembali dan mengaktifkan data SP2D sebelumnya dari Google Drive",doAct);
  }else{
    const snap=getLocalSnap(id);
    if(!snap){msg("<b>Arsip data lokal untuk versi ini tidak tersedia di memori browser.</b>",1);return}
    finish(snap,hist.map(h=>({...h,status:h.id===id?"Aktif":"Sebelumnya"})),false);
  }
}

function openHistCmpModal(cur,prev,curSats,prevSats,note){
  const pMap=new Map((prevSats||[]).map(s=>[String(s.code),s]));
  const cMap=new Map((curSats||[]).map(s=>[String(s.code),s]));
  const codes=[...new Set([...pMap.keys(),...cMap.keys()])];
  const rows=codes.map(code=>{
    const s0=pMap.get(code)||{code,name:(cMap.get(code)||{}).name||code,p:0,r:0};
    const s1=cMap.get(code)||{code,name:s0.name,p:0,r:0};
    const v0=pc(s0.r,s0.p),v1=pc(s1.r,s1.p);
    return{code,name:s1.name||s0.name,p0:s0.p,r0:s0.r,p1:s1.p,r1:s1.r,dp:s1.p-s0.p,dr:s1.r-s0.r,v0,v1,dv:+(v1-v0).toFixed(2)};
  }).sort((a,b)=>(Math.abs(b.dr)-Math.abs(a.dr))||(Math.abs(b.dp)-Math.abs(a.dp))||a.code.localeCompare(b.code));
  const tp0=rows.reduce((a,x)=>a+x.p0,0),tr0=rows.reduce((a,x)=>a+x.r0,0),tp1=rows.reduce((a,x)=>a+x.p1,0),tr1=rows.reduce((a,x)=>a+x.r1,0);
  const tdp=tp1-tp0,tdr=tr1-tr0,ts0=tp0-tr0,ts1=tp1-tr1,tds=ts1-ts0,tv0=pc(tr0,tp0),tv1=pc(tr1,tp1),tdv=+(tv1-tv0).toFixed(2);
  _curDetRow={_histCmp:true,cur,prev,rows,tp0,tr0,tp1,tr1,tdp,tdr,tv0,tv1,tdv};
  setT("#det-eyebrow",`PERBANDINGAN UPDATE DATA SP2D · ${cur.ts}`);
  setT("#det-title",`${cur.src}  vs  ${prev.src}`);
  const alertHtml=note?`<div class="det-alert" style="background:rgba(217,119,6,.1);border-color:rgba(217,119,6,.3);color:var(--a)">${esc(note)}</div>`:"";
  const kpiHtml=`<div class="det-kpis">
    <div class="det-kpi ${tdp>0?"pos":(tdp<0?"neg":"")}"><small>Selisih Pagu</small><b>${fmtDeltaRp(tdp)}</b><span>${cp(tp0)} -> ${cp(tp1)}</span></div>
    <div class="det-kpi ${tdr>0?"pos":(tdr<0?"neg":"")}"><small>Selisih Realisasi</small><b>${fmtDeltaRp(tdr)}</b><span>${cp(tr0)} -> ${cp(tr1)}</span></div>
    <div class="det-kpi"><small>Selisih Sisa Pagu</small><b>${fmtDeltaRp(tds)}</b><span>${cp(ts0)} -> ${cp(ts1)}</span></div>
    <div class="det-kpi ${tdv>0?"pos":(tdv<0?"neg":"")}"><small>Selisih Serapan</small><b>${fmtDeltaPoin(tdv)}</b><span>${pf(tv0)} -> ${pf(tv1)}</span></div>
  </div>`;
  const renderRows=onlyChg=>{
    const list=onlyChg?rows.filter(x=>x.dp!==0||x.dr!==0):rows;
    const trs=list.map(x=>{
      const dc=x.dr>0?"color:var(--g)":(x.dr<0?"color:var(--r)":"color:var(--mut)");
      const pcC=x.dp>0?"color:var(--g)":(x.dp<0?"color:var(--r)":"color:var(--mut)");
      return `<tr><td class="col-code">${esc(x.code)}</td><td class="col-mid">${esc(x.name)}</td><td class="n">${rp(x.p0)}</td><td class="n">${rp(x.p1)}</td><td class="n" style="${pcC};font-weight:700">${x.dp?fmtDeltaRp(x.dp):"–"}</td><td class="n">${rp(x.r0)}</td><td class="n">${rp(x.r1)}</td><td class="n" style="${dc};font-weight:700">${x.dr?fmtDeltaRp(x.dr):"Rp 0"}</td><td class="n">${pf(x.v0)}</td><td class="n">${pf(x.v1)}</td><td class="n" style="${dc};font-weight:700">${fmtDeltaPoin(x.dv)}</td></tr>`;
    }).join("")||`<tr><td colspan="11">Tidak ada satuan kerja yang berubah antara kedua versi ini.</td></tr>`;
    const tb=$("#hist-cmp-tb");if(tb)tb.innerHTML=trs;
  };
  const chgCnt=rows.filter(x=>x.dp!==0||x.dr!==0).length;
  const tblHtml=`<div class="hist-cmp-bar">
    <span>Menampilkan <b>${rows.length}</b> satker (${chgCnt} satker mengalami perubahan nilai) · Pembanding: <b>${esc(prev.src)}</b> (${esc(prev.ts)})</span>
    <label><input type="checkbox" id="hist-cmp-only"> Hanya satker yang berubah (${chgCnt})</label>
  </div>
  <div class="tw" style="max-height:52vh"><table><thead><tr><th>Kode</th><th>Satuan Kerja</th><th class="n">Pagu Sebelum</th><th class="n">Pagu Sesudah</th><th class="n">Δ Pagu</th><th class="n">Real. Sebelum</th><th class="n">Real. Sesudah</th><th class="n">Δ Realisasi</th><th class="n">% Seb.</th><th class="n">% Ses.</th><th class="n">Δ Poin</th></tr></thead><tbody id="hist-cmp-tb"></tbody><tfoot><tr><td colspan="2">Total (${rows.length} Satker)</td><td class="n">${rp(tp0)}</td><td class="n">${rp(tp1)}</td><td class="n">${fmtDeltaRp(tdp)}</td><td class="n">${rp(tr0)}</td><td class="n">${rp(tr1)}</td><td class="n">${fmtDeltaRp(tdr)}</td><td class="n">${pf(tv0)}</td><td class="n">${pf(tv1)}</td><td class="n">${fmtDeltaPoin(tdv)}</td></tr></tfoot></table></div>`;
  setH("#det-body",alertHtml+kpiHtml+tblHtml);
  renderRows(false);
  const chk=$("#hist-cmp-only");if(chk)chk.onchange=()=>renderRows(chk.checked);
  const md=$("#det-md");if(md){md.hidden=false;md.scrollTop=0}
  document.body.style.overflow="hidden";
}

function compareHistoryItem(id){
  const tl=buildHistTimeline();
  const cur=tl.uploads.find(x=>x.id===id);
  if(!cur){msg("Data riwayat tidak ditemukan.",1);return}
  const prev=cur.prevId==="__DEFAULT__"?tl.base:(tl.uploads.find(x=>x.id===cur.prevId)||tl.base);
  const dsOf=item=>{
    if(!item||item.isDefault)return{SAT:SAT0,rows:ROWS0};
    if(hasLocalSnap(item.id))return getLocalSnap(item.id);
    if(item.st==="Aktif")return{SAT,rows:RW};
    return null;
  };
  const dCur=dsOf(cur),dPrev=dsOf(prev);
  if(dCur&&dPrev){openHistCmpModal(cur,prev,satkerTotalsFromDs(dCur),satkerTotalsFromDs(dPrev),"");return}
  if(isGAS){
    setSync(true,"Membandingkan arsip Drive…");
    GAS_BRIDGE.run()
      .withSuccessHandler(res=>{
        setSync(false);
        if(res&&res.success&&res.data){
          const d=res.data;
          if(d.prevMissing){
            msg("Arsip per-satker versi pembanding lama belum tersedia (diunggah sebelum fitur arsip Drive aktif). Selisih total tetap tampil pada tabel riwayat.",1);
            return;
          }
          const pSats=d.prevIsDefault?satkerTotalsFromDs({SAT:SAT0,rows:ROWS0}):(d.prevSatkers||[]);
          openHistCmpModal(cur,prev,d.targetSatkers||[],pSats,"");
        }else{
          msg("Gagal membandingkan riwayat: "+esc((res&&res.message)||""),1);
        }
      })
      .withFailureHandler(err=>{setSync(false);msg("Error server: "+esc(errTxt(err)),1)})
      .compareUploadHistory(cur.st==="Aktif"&&!cur.hasSnap?"__ACTIVE__":cur.id,prev.isDefault?"__DEFAULT__":(prev.st==="Aktif"&&!prev.hasSnap?"__ACTIVE__":prev.id));
  }else{
    msg("Arsip per-satker tidak lengkap di memori lokal.",1);
  }
}

async function copyHistCmp(d){
  if(!d||!d.rows)return;
  const lines=[
    `Perbandingan Update Data SP2D: ${d.cur.src} (${d.cur.ts}) vs ${d.prev.src} (${d.prev.ts})`,
    `Selisih Pagu: ${fmtDeltaRp(d.tdp)} | Selisih Realisasi: ${fmtDeltaRp(d.tdr)} | Selisih Serapan: ${fmtDeltaPoin(d.tdv)}`,
    ["Kode","Satuan Kerja","Pagu Sebelum","Pagu Sesudah","Delta Pagu","Realisasi Sebelum","Realisasi Sesudah","Delta Realisasi","Serapan Sebelum","Serapan Sesudah","Delta Poin"].join("\t"),
    ...d.rows.map(x=>[x.code,x.name,x.p0,x.p1,x.dp,x.r0,x.r1,x.dr,pf(x.v0),pf(x.v1),fmtDeltaPoin(x.dv)].join("\t"))
  ];
  try{await navigator.clipboard.writeText(lines.join("\n"));msg("Perbandingan selisih satker disalin ke clipboard.")}catch(e){msg("Gagal menyalin perbandingan.",1)}
}
window.__DSB_S7_OK=1;

;

window.__DSB_S4=1;
if($("#auth-btn"))$("#auth-btn").onclick=()=>openAuthModal("");
if($("#auth-close"))$("#auth-close").onclick=closeAuthModal;
if($("#auth-md"))$("#auth-md").addEventListener("click",e=>{if(e.target.id==="auth-md")closeAuthModal()});
onEl("#ub","onclick",()=>{const fi=$("#fi");if(fi)fi.click()});
onEl("#mob-up-btn","onclick",()=>{const fi=$("#fi");if(fi)fi.click()});
onEl("#fi","onchange",e=>{const f=e.target.files[0];if(f)upload(f);e.target.value=""});

const closeMs=()=>{
  document.querySelectorAll(".ms.open").forEach(m=>{
    m.classList.remove("open");
    const b=m.querySelector(".box");if(b)b.setAttribute("aria-expanded","false");
  });
  _msOpen="";
};
let _qTm=0;onEl("#q","oninput",e=>{st.q=e.target.value;st.pg=0;clearTimeout(_qTm);_qTm=setTimeout(()=>table(curF()),110)});
onEl("#rs","onclick",resetAllFilters);onEl("#rs-top","onclick",resetAllFilters);onEl("#mob-rs-btn","onclick",resetAllFilters);
onEl("#mob-ringkas-btn","onclick",openM);
onEl("#tg","onclick",()=>setTheme(isDark()?"light":"dark"));

/* Multi-select filter search & checkbox delegation */
document.addEventListener("input",e=>{
  const inp=e.target.closest('.ms .pop input[type="search"]');
  if(!inp)return;
  const ms=inp.closest(".ms");
  if(ms&&ms.dataset.fk)popMsList(ms.dataset.fk);
});
document.addEventListener("change",e=>{
  if(e.target&&e.target.id==="pg-size"){st.ps=Math.max(10,+e.target.value||25);st.pg=0;table(curF());return}
  const cb=e.target.closest('.ms .it input[type="checkbox"]');
  if(!cb)return;
  const ms=cb.closest(".ms"),k=ms&&ms.dataset.fk,v=cb.dataset.fval;
  if(!k||v==null)return;
  cb.checked?st.f[k].add(v):st.f[k].delete(v);
  st.pg=0;render();
});

/* Map pan / zoom / tooltip + Komposisi bar tooltip */
let _mapDrag=null,_mapDragged=false;
const _svg=$("#petaID");
if(_svg){
  _svg.addEventListener("pointerdown",e=>{
    if(e.button!==0)return;
    _mapDrag={x:e.clientX,y:e.clientY,vb:[..._mapVb]};
    _mapDragged=false;
  });
  _svg.addEventListener("pointermove",e=>{
    if(_mapDrag){
      const r=_svg.getBoundingClientRect();
      if(!r.width||!r.height)return;
      const dx=e.clientX-_mapDrag.x,dy=e.clientY-_mapDrag.y;
      if(Math.hypot(dx,dy)>4)_mapDragged=true;
      if(_mapDragged){
        const[, ,vw,vh]=_mapDrag.vb;
        const nx=_mapDrag.vb[0]-dx*vw/r.width,ny=_mapDrag.vb[1]-dy*vh/r.height;
        setSvgViewBox([Math.max(1010,Math.min(1190-vw,nx)),Math.max(305,Math.min(610-vh,ny)),vw,vh]);
        hideTip();
      }
      return;
    }
    const p=e.target.closest("path.kab[data-code]");
    if(!p){hideTip();return}
    const s=_mapSatStats.get(p.dataset.code);
    if(!s){hideTip();return}
    const vTxt=s.pe>0?pf(s.v):"tanpa pagu";
    const sk=skalaOf(s.v,s.pe>0);
    showTip(e,`<b>${esc(s.name)}</b>Serapan: <b>${vTxt}</b> (${sk.t})<br>Realisasi: Rp ${rp(s.rl)}<br>Efektif: Rp ${rp(s.pe)}${s.bl?"<br>Blokir ADK: Rp "+rp(s.bl):""}`);
  });
  window.addEventListener("pointerup",()=>{if(_mapDrag){_mapDrag=null;setTimeout(()=>{_mapDragged=false},0)}});
  _svg.addEventListener("pointerleave",()=>{if(!_mapDrag)hideTip()});
  _svg.addEventListener("wheel",e=>{
    e.preventDefault();
    const r=_svg.getBoundingClientRect();if(!r.width||!r.height)return;
    const f=e.deltaY<0?0.82:1.22,[x,y,w,h]=_mapVb;
    const nw=Math.max(22,Math.min(180,w*f)),nh=nw*SULSEL_MAP.viewBox[3]/SULSEL_MAP.viewBox[2];
    const rx=(e.clientX-r.left)/r.width,ry=(e.clientY-r.top)/r.height;
    setSvgViewBox([x+(w-nw)*rx,y+(h-nh)*ry,nw,nh]);
  },{passive:false});
}
function zoomPeta(factor){
  const[x,y,w,h]=_mapVb,nw=Math.max(22,Math.min(180,w*factor)),nh=nw*SULSEL_MAP.viewBox[3]/SULSEL_MAP.viewBox[2];
  setSvgViewBox([x+(w-nw)/2,y+(h-nh)/2,nw,nh]);
}
onEl("#map-zin","onclick",()=>zoomPeta(0.76));
onEl("#map-zout","onclick",()=>zoomPeta(1.3));
onEl("#map-zrst","onclick",()=>{
  _mapReg="all";
  document.querySelectorAll(".map-reg-pill").forEach(b=>b.classList.toggle("on",b.dataset.mreg==="all"));
  setSvgViewBox(SULSEL_MAP.viewBox);
});
onEl("#map-fs","onclick",()=>{const k=$("#kartuPeta");if(!k)return;if(document.fullscreenElement)document.exitFullscreen().catch(()=>{});else if(k.requestFullscreen)k.requestFullscreen().catch(()=>{})});
onEl("#map-dl","onclick",()=>{
  const W=1200,H=980,cv=document.createElement("canvas");cv.width=W;cv.height=H;
  const ctx=cv.getContext("2d"),dk=isDark();
  ctx.fillStyle=dk?"#091727":"#f5f9ff";ctx.fillRect(0,0,W,H);
  ctx.fillStyle=dk?"#eaf2fc":"#102238";ctx.font="700 26px sans-serif";
  ctx.fillText("PANTAU ATR/BPN · Peta Realisasi Anggaran Sulawesi Selatan",42,52);
  const fl=activeFilterLabels(),fd=fdate();
  ctx.fillStyle=dk?"#8aa4c4":"#4a6686";ctx.font="500 15px sans-serif";
  ctx.fillText(`${fd?fd.txt:meta.ts} · ${fl.length?"Filter: "+fl.join(" | "):"Seluruh 25 Satker"}`,42,78);
  const[vx,vy,vw,vh]=_mapVb,sc=Math.min((W-160)/vw,(H-220)/vh);
  const ox=(W-vw*sc)/2,oy=102+(H-220-vh*sc)/2;
  ctx.save();ctx.translate(ox,oy);ctx.scale(sc,sc);ctx.translate(-vx,-vy);
  const hasSel=st.f.sat.size>0;
  for(const p of SULSEL_MAP.paths){
    const s=_mapSatStats.get(p.code),sk=s?skalaOf(s.v,s.pe>0):KOSONG;
    ctx.save();ctx.globalAlpha=hasSel&&!st.f.sat.has(p.code)?0.25:1;
    ctx.fillStyle=sk===KOSONG?(dk?"#1e3450":"#c9dcf2"):sk.isi;
    const p2=new Path2D(p.d);ctx.fill(p2);
    ctx.lineWidth=(hasSel&&st.f.sat.has(p.code)?1.2:.4)/Math.max(1,sc/3);
    ctx.strokeStyle=hasSel&&st.f.sat.has(p.code)?(dk?"#ffd67a":"#102238"):(dk?"#0f2238":"#ffffff");
    ctx.stroke(p2);ctx.restore();
  }
  ctx.restore();
  const kw=_mapSatStats.get("431705");
  if(kw){
    ctx.fillStyle=dk?"#102238":"#ffffff";ctx.strokeStyle=dk?"#203a59":"#c6d9f1";ctx.lineWidth=1.5;
    ctx.beginPath();ctx.roundRect(42,H-168,265,68,12);ctx.fill();ctx.stroke();
    ctx.fillStyle=dk?"#eaf2fc":"#102238";ctx.font="700 14px sans-serif";ctx.fillText("Kanwil BPN Sulsel (431705)",58,H-140);
    ctx.fillStyle=dk?"#8aa4c4":"#4a6686";ctx.font="600 13px sans-serif";
    ctx.fillText(`Serapan: ${kw.pe>0?pf(kw.v):"–"} · Real: ${fmtBig(kw.rl)}`,58,H-118);
  }
  let lx=42;const ly=H-52;
  SKALA.forEach(s=>{
    ctx.fillStyle=s.isi;ctx.fillRect(lx,ly,16,14);
    ctx.fillStyle=dk?"#b3cae4":"#4a6686";ctx.font="600 12px sans-serif";ctx.fillText(s.t,lx+21,ly+11);
    lx+=104;
  });
  cv.toBlob(b=>{
    if(!b){msg("Gagal membuat PNG peta.",1);return}
    const u=URL.createObjectURL(b),a=document.createElement("a");a.href=u;
    a.download=`Peta-Realisasi-ATRBPN-Sulsel-${fd?fd.iso:new Date().toISOString().slice(0,10)}.png`;
    document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),1000);
    toast("🖼 PNG peta berhasil diunduh.");
  },"image/png");
});
const kwChip=$("#peta-kanwil-chip");
if(kwChip){
  kwChip.addEventListener("mousemove",e=>{const kw=_mapSatStats.get("431705");if(kw)showTip(e,`<b>Kanwil BPN Sulsel (Non-Wilayah Kab)</b>Serapan: <b>${kw.pe>0?pf(kw.v):"–"}</b><br>Realisasi: Rp ${rp(kw.rl)}<br>Efektif: Rp ${rp(kw.pe)}`)});
  kwChip.addEventListener("mouseleave",hideTip);
}
["#kmpR","#kmpS","#kmpB"].forEach(sel=>{
  const el=$(sel);if(!el)return;
  el.addEventListener("mousemove",e=>{if(el.dataset.tip)showTip(e,el.dataset.tip)});
  el.addEventListener("mouseleave",hideTip);
});

/* Global click delegation */
document.addEventListener("click",e=>{let t;
  if(t=e.target.closest(".ms .box")){
    const ms=t.closest(".ms"),was=ms.classList.contains("open");
    closeMs();
    if(!was){
      ms.classList.add("open");t.setAttribute("aria-expanded","true");_msOpen=ms.dataset.fk||"";
      const inp=ms.querySelector('.pop input[type="search"]');if(inp){inp.focus();inp.select()}
    }
    return;
  }
  if(t=e.target.closest("[data-ms-all]")){
    const k=t.dataset.msAll,ms=t.closest(".ms");
    if(ms&&st.f[k]){ms.querySelectorAll('.list input[type="checkbox"][data-fval]').forEach(c=>st.f[k].add(c.dataset.fval));st.pg=0;render()}
    return;
  }
  if(t=e.target.closest("[data-ms-pn]")){st.f.kat.clear();st.f.kat.add("PN");st.pg=0;render();return}
  if(t=e.target.closest("[data-ms-clr]")){const k=t.dataset.msClr;if(st.f[k]){st.f[k].clear();st.pg=0;render()}return}
  if(!e.target.closest(".ms"))closeMs();

  if(t=e.target.closest(".kpi .val[data-copy]")){
    const cpV=t.dataset.copy;if(!cpV)return;
    navigator.clipboard&&navigator.clipboard.writeText(cpV).then(()=>{
      t.classList.add("copied");setTimeout(()=>t.classList.remove("copied"),900);
      toast("📋 Disalin: "+cpV);
    }).catch(()=>msg("Gagal menyalin nilai.",1));
    return;
  }
  if(t=e.target.closest("#peta-kanwil-chip")){
    st.f.sat.has("431705")?st.f.sat.delete("431705"):st.f.sat.add("431705");
    st.pg=0;render();return;
  }
  if(t=e.target.closest("#petaID path.kab[data-code]")){
    if(_mapDragged)return;
    const c=t.dataset.code;st.f.sat.has(c)?st.f.sat.delete(c):st.f.sat.add(c);
    st.pg=0;render();return;
  }
  if(t=e.target.closest("[data-mreg]")){
    const regId=t.dataset.mreg,_r=SULSEL_MAP.regions.find(r=>r.id===regId);
    if(_r){_mapReg=regId;document.querySelectorAll(".map-reg-pill").forEach(b=>b.classList.toggle("on",b.dataset.mreg===regId));setSvgViewBox(_r.vb)}
    return;
  }
  if(t=e.target.closest("[data-rmode]")){
    st.rmode=t.dataset.rmode;
    document.querySelectorAll("[data-rmode]").forEach(b=>b.classList.toggle("on",b.dataset.rmode===st.rmode));
    renderRank(curF());return;
  }
  if(t=e.target.closest("#rank-sort")){
    st.rsort=-st.rsort;t.textContent=st.rsort>0?"↓":"↑";
    t.title=st.rsort>0?"Urutan: Tertinggi ke terendah (klik ubah)":"Urutan: Terendah ke tertinggi (klik ubah)";
    renderRank(curF());return;
  }
  if(t=e.target.closest("[data-rdim][data-rk]")){
    const dm=t.dataset.rdim,rk=t.dataset.rk;
    if(st.f[dm]){st.f[dm].has(rk)?st.f[dm].delete(rk):st.f[dm].add(rk);st.pg=0;render()}
    return;
  }
  if(t=e.target.closest("[data-fclr]")){const k=t.dataset.fclr;if(st.f[k])st.f[k].clear();st.pg=0;render();return}
  if(t=e.target.closest("[data-hs]")){const[tbl,k]=t.dataset.hs.split(":"),cfg=st.hs[tbl];cfg.d=cfg.k===k?-cfg.d:(k==="l"||k==="sat"||k==="ak"||k==="so"||k==="src"||k==="ts"||k==="st"||k==="s"||k==="user"||k==="up"?1:-1);cfg.k=k;tbl==="hs"?head():auditView();return}
  if(t=e.target.closest("[data-tab-mob]")){e.preventDefault();showView("dash");bukaTab(t.dataset.tabMob);return}
  if(t=e.target.closest("[data-tab]")){st.tab=t.dataset.tab;st.pg=0;st.ts="p";st.td=-1;table(curF());return}
  if(t=e.target.closest("[data-sdcol]")){e.stopPropagation();const mk=t.dataset.sdcol;st.sdOpen.has(mk)?st.sdOpen.delete(mk):st.sdOpen.add(mk);table(curF());return}
  if(t=e.target.closest("[data-s]")){const k=t.dataset.s;st.td=st.ts===k?-st.td:((isNumCol(k)||k==="pt"||k==="bl"||k==="pe")?-1:1);st.ts=k;st.pg=0;table(curF());return}
  if(t=e.target.closest("[data-s3view]")){st.s3View=t.dataset.s3view;table(curF());return}
  if(t=e.target.closest("[data-det]")){e.stopPropagation();const idx=+t.dataset.det;if(_visRows[idx])openRowDet(_visRows[idx]);return}
  if(t=e.target.closest("tr[data-exp]")){if(window.getSelection&&String(window.getSelection()))return;const ek=t.dataset.exp;st.open.has(ek)?st.open.delete(ek):st.open.add(ek);table(curF());return}
  if(t=e.target.closest("tr[data-exp2]")){if(window.getSelection&&String(window.getSelection()))return;const ek=t.dataset.exp2;st.open2.has(ek)?st.open2.delete(ek):st.open2.add(ek);table(curF());return}
  if(t=e.target.closest("[data-u]")){const u=t.dataset.u;st.open.has(u)?st.open.delete(u):st.open.add(u);table(curF());return}
  if(t=e.target.closest("[data-pg]")){const ps=st.ps||25,pages=Math.max(1,Math.ceil(lastTbl.rows.length/ps));st.pg=Math.max(0,Math.min(pages-1,st.pg+ +t.dataset.pg));table(curF());return}
  if(t=e.target.closest("[data-hload]")){if(typeof activateHistoryItem==="function")activateHistoryItem(t.dataset.hload);return}
  if(t=e.target.closest("[data-hcmp]")){if(typeof compareHistoryItem==="function")compareHistoryItem(t.dataset.hcmp);return}
  if(t=e.target.closest("[data-shat3-btn]")){const idx=+t.dataset.shat3Btn;if(_visRows[idx]&&typeof openShat3Det==="function")openShat3Det(_visRows[idx]);return}
  if(t=e.target.closest("#shat3-up-btn")){const fi=$("#fi");if(fi)fi.click();return}
  if(t=e.target.closest("tr.shat3-row")){if(window.getSelection&&String(window.getSelection()))return;const idx=+t.dataset.shat3;if(_visRows[idx]&&typeof openShat3Det==="function")openShat3Det(_visRows[idx]);return}
  if(t=e.target.closest("tr.rinci-row")){if(window.getSelection&&String(window.getSelection()))return;const idx=+t.dataset.ridx;if(_visRows[idx])openRowDet(_visRows[idx]);return}
});

onEl("#tab-mode","onclick",()=>{st.detMode=st.detMode==="full"?"compact":"full";table(curF())});
onEl("#shat3-pdf","onclick",()=>{if(typeof dlShat3PDF==="function")dlShat3PDF()});
onEl("#shat3-fisik-up","onclick",()=>{const fi=$("#shat3-fisik-fi");if(fi)fi.click()});
onEl("#shat3-fisik-fi","onchange",e=>{const f=e.target.files[0];if(f&&typeof uploadShat3Fisik==="function")uploadShat3Fisik(f);e.target.value=""});
onEl("#tr-expand-all","onclick",()=>{const F=curF();if(st.tab==="ro")for(const x of F)st.open.add("ro|"+x.so);else if(st.tab==="sat")for(const x of F){st.open.add("sat|"+x.code);st.open2.add("sat|"+x.code+"|"+x.so)}else for(const x of F)st.open.add(x.u);table(F)});
onEl("#tr-collapse-all","onclick",()=>{st.open.clear();st.open2.clear();table(curF())});
onEl("#tab-xls","onclick",()=>expXlsx(lastTbl.expCols||lastTbl.all,lastTbl.rows,`Realisasi-${st.tab}-${new Date().toISOString().slice(0,10)}.xlsx`,st.tab==="rinci"||st.tab==="shat3"));
onEl("#tab-csv","onclick",()=>expCsv(lastTbl.expCols||lastTbl.all,lastTbl.rows,`Realisasi-${st.tab}-${new Date().toISOString().slice(0,10)}.csv`));
onEl("#xlsb","onclick",()=>{const F=curF(),rows=grp(F,x=>x.code).map(o=>({c:o.k,sn:satName(o.k),p:o.p,r:o.r,s:o.p-o.r,v:pc(o.r,o.p)}));
expXlsx([["c","Kode Satker"],["sn","Satuan Kerja"],["p","Pagu"],["r","Realisasi"],["s","Sisa Pagu"],["v","Serapan (%)"]],rows,`Rekap-Anggaran-ATRBPN-Sulsel-${new Date().toISOString().slice(0,10)}.xlsx`)});
onEl("#tab-copy","onclick",async()=>{const c=lastTbl.expCols||lastTbl.all;const isP=k=>k==="v"||k==="pp"||k==="fv"||k==="gap"||k==="potPct"||/^c(05[1-4]|oth)v$/.test(k);const txt=[c.map(([,l])=>l).join("\t"),...lastTbl.rows.map(x=>c.map(([k])=>isP(k)?(x[k]==null?"–":pf(x[k]||0)):(x[k]??"")).join("\t"))].join("\n");
try{await navigator.clipboard.writeText(txt);msg("Tabel disalin ke clipboard (siap paste ke Excel).")}catch(e){msg("Gagal menyalin ke clipboard.",1)}});
onEl("#det-close","onclick",closeDetModal);
const _dmd=$("#det-md");if(_dmd)_dmd.addEventListener("click",e=>{if(e.target.id==="det-md")closeDetModal()});
onEl("#det-copy","onclick",async()=>{
  if(!_curDetRow)return;
  if(_curDetRow._histCmp){if(typeof copyHistCmp==="function")copyHistCmp(_curDetRow);return}
  if(_curDetRow._shat3){
    const r=_curDetRow,lines=[
      `Progres SHAT PTSL ASN Kategori 3 (${SHAT3_SO})`,`Kode Satker: ${r.code}`,`Satuan Kerja: ${r.a}`,
      `Total Pagu: Rp ${rp(r.p)}`,`Total Realisasi: Rp ${rp(r.r)}`,`Sisa Pagu: Rp ${rp(r.s)}`,`Serapan Keuangan: ${r.p?pf(r.v):"–"} (${r.stLbl})`,
      `Target Fisik: ${r.hasFis?nf.format(r.ft):"–"}`,`Realisasi Fisik (054): ${r.hasFis?nf.format(r.fd54):"–"} (${r.fv!=null?pf(r.fv):"–"})`,
      `GAP (Keu - Fis): ${r.gap!=null?pf(r.gap):"–"}`,`Total Potensi Realisasi: ${r.potTot!=null?"Rp "+rp(r.potTot):"–"} (${r.potPct!=null?pf(r.potPct):"–"})`
    ];
    SHAT3_COMPS.forEach(([ck,nm])=>{
      const px2="c"+ck;
      lines.push(`${ck} ${nm}: [Fisik] Target ${r[px2+"ft"]!=null?nf.format(r[px2+"ft"]):"–"} | Real. Dash ${r[px2+"fd"]!=null?nf.format(r[px2+"fd"]):"–"} | Real. Keu ${r[px2+"fk"]!=null?nf.format(r[px2+"fk"]):"–"} | Selisih ${r[px2+"fs"]!=null?nf.format(r[px2+"fs"]):"–"} || [Keuangan] Pagu ${r[px2+"p"]!=null?"Rp "+rp(r[px2+"p"]):"–"} | Realisasi ${r[px2+"r"]!=null?"Rp "+rp(r[px2+"r"]):"–"} | ${r[px2+"v"]!=null?pf(r[px2+"v"]):"–"} | Potensi ${r[px2+"pot"]!=null?"Rp "+rp(r[px2+"pot"]):"–"}`);
    });
    try{await navigator.clipboard.writeText(lines.join("\n"));msg("Detail SHAT ASN Kategori 3 disalin ke clipboard.")}catch(e){msg("Gagal menyalin detail baris.",1)}
    return;
  }
  if(!_curDetRow._src)return;
  const x=_curDetRow._src,lines=[
    `Kode Satker: ${x.code}`,`Satuan Kerja: ${x.sn}`,`Seksi/Bidang: ${x.u}`,`Pengampu: ${x.peng}`,
    `Program: ${x.pgLbl}`,`Kegiatan: ${x.kgLbl}`,`KRO: ${x.kroLbl}`,`Sub Output: ${x.so} - ${x.un}`,
    `Kategori / Kelompok / Sifat: ${x.kat} | ${x.klp} | ${x.sif}`,`Output Strategis: ${x.strat}`,
    `Jenis Belanja: ${x.jbLbl}`,`Akun: ${x.ak} - ${x.akNm}`,`Sumber Dana: ${x.sdNm}`,
    `Pagu: Rp ${rp(x.p)} (${pf(_curDetRow.pp||0)})`,`Realisasi: Rp ${rp(x.r)}`,`Sisa Pagu: Rp ${rp(x.s)}`,`Serapan: ${x.p?pf(x.v):"–"} (${x.stLbl})`
  ];
  if(x.det&&x.det.length){lines.push("Rincian COA:");x.det.forEach((d,i)=>lines.push(`  ${i+1}. ${d[0]} | Dana:${d[1]} | Pagu:${rp(d[2])} | Real:${rp(d[3])}`))}
  try{await navigator.clipboard.writeText(lines.join("\n"));msg("Detail baris disalin ke clipboard.")}catch(e){msg("Gagal menyalin detail baris.",1)}
});
window.addEventListener("scroll",()=>{const kp=$("#kpi-strip"),ks=$("#kpi-sticky"),bt=$("#btt");if(kp&&ks)ks.classList.toggle("vis",kp.getBoundingClientRect().bottom<0);if(bt)bt.classList.toggle("vis",window.scrollY>450)},{passive:true});
onEl("#btt","onclick",()=>window.scrollTo({top:0,behavior:"smooth"}));
onEl("#sm","onclick",openM);onEl("#mx","onclick",closeM);onEl("#dp","onclick",()=>dlFile("pdf"));onEl("#dx","onclick",()=>dlFile("ppt"));onEl("#dprint","onclick",()=>window.print());
const _md=$("#md");if(_md)_md.addEventListener("click",e=>{if(e.target.id==="md")closeM()});
document.addEventListener("keydown",e=>{if(e.key==="Escape"){if($("#det-md")&&!$("#det-md").hidden)closeDetModal();else if($("#auth-md")&&!$("#auth-md").hidden)closeAuthModal();else if($("#md")&&!$("#md").hidden)closeM();else if(_msOpen)closeMs()}});
{const _av=auditView;auditView=function(){_av();navBadges()}}
document.querySelectorAll("#nav [data-view]").forEach(b=>b.onclick=()=>showView(b.dataset.view));
(function(){let th="";try{th=localStorage.getItem("dsb_theme")||""}catch(e){}
 if(!th)th=(typeof window!=="undefined"&&window.matchMedia&&window.matchMedia("(prefers-color-scheme: dark)").matches)?"dark":"light";
 setTheme(th);
 if(typeof loadLocalSnaps==="function")loadLocalSnaps();
 try{const sf=JSON.parse(localStorage.getItem(LS_SHAT3_FISIK)||"null");if(sf&&sf.rows&&typeof sf.rows==="object")SHAT3_FISIK=sf}catch(e){}
 try{const j=JSON.parse(localStorage.getItem(LS)||"null");if(j&&Array.isArray(j.rows)&&j.rows.length&&Array.isArray(j.SAT)){hist=typeof normHistList==="function"?normHistList(j.hist):(Array.isArray(j.hist)?j.hist:[]);usingDefault=j.isDefault!==undefined?!!j.isDefault:(j.meta&&j.meta.src===BASE.src&&j.meta.ts===BASE.ts);apply({SAT:j.SAT,rows:j.rows,meta:j.meta,aud:j.aud||null});return}}catch(e){}
 usingDefault=true;
 apply({SAT:SAT0,rows:ROWS0,meta:BASE,aud:AUD0});
})();
/* ===== Sinkronisasi Awal GAS ===== */
/* Tanda tangan dataset yang sedang dipakai peramban. Bila sama dengan server,
   server cukup menjawab "tidak berubah" tanpa mengirim ulang ±850 KB data. */
function sigLokal(){
  try{
    if(usingDefault)return"";
    if(!meta||!Array.isArray(RW)||!RW.length)return"";
    /* Salinan lokal kehilangan rincian KODE COA (kuota penyimpanan penuh): minta dataset lengkap dari server. */
    if(meta.coaStripped||meta.hasCoa===false)return"";
    return[String(meta.src||""),String(meta.ts||""),RW.length,(Array.isArray(SAT)?SAT.length:0)].join("|");
  }catch(e){return""}
}
if(isGAS){
  updateAuthUI();
  setSync(true,"Sinkronisasi server…");
  GAS_BRIDGE.run()
    .withSuccessHandler(res=>{
      setSync(false);
      if(res&&res.success&&res.data){
        const d=res.data;
        if(d.security){
          secState=d.security;
          if(!secState.authorized&&secState.authMethod!=="email"&&opToken)setOpToken("");
          else updateAuthUI();
        }
        if(d.info)serverInfo=d.info;
        if(Array.isArray(d.history)){
          hist=typeof normHistList==="function"?normHistList(d.history):d.history;
        }
        if(d.unchanged&&d.hasServerData){
          /* Dataset server sama dengan yang sudah ada di peramban: tidak ada yang perlu dimuat ulang. */
          usingDefault=false;head();
        }else if(d.hasServerData&&d.dataset&&Array.isArray(d.dataset.rows)&&d.dataset.rows.length){
          const dm=d.dataset.meta||{};
          const wasDef=usingDefault;
          usingDefault=false;
          if(wasDef||meta.coaStripped||meta.hasCoa===false||dm.src!==meta.src||dm.ts!==meta.ts||d.dataset.rows.length!==RW.length){
            apply({SAT:d.dataset.SAT,rows:d.dataset.rows,meta:d.dataset.meta,aud:d.dataset.aud||null});
            save();
            toast("☁ Data terbaru dimuat dari Google Drive.");
          }else{
            head();
          }
        }else{
          const wasCustom=!usingDefault;
          usingDefault=true;
          if(wasCustom){
            apply({SAT:SAT0,rows:ROWS0,meta:BASE,aud:AUD0});
            save();
            toast("ℹ Server menggunakan Data Bawaan.");
          }else{
            head();
          }
        }
      }
    })
    .withFailureHandler(err=>{setSync(false);toast("Gagal sinkronisasi server: "+esc(errTxt(err)),true)})
    .getInitialServerData(opToken,sigLokal());
  GAS_BRIDGE.run().withSuccessHandler(r=>{
    if(r&&r.success&&r.data&&r.data.fisik){
      SHAT3_FISIK=r.data.fisik;saveShat3FisikLocal();
      if(st.tab==="shat3")table(curF());
    }
  }).withFailureHandler(()=>{}).getShat3Fisik();
}
showView((location.hash||"").slice(1));navBadges();
window.__DSB_BOOT=true;
window.__DSB_S4_OK=1;

;

window.PP_LOGO="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAKAAAACgCAMAAAC8EZcfAAAAwFBMVEUGPGm8YijirC+OxkRdbFMAAAAekc8sVGOWj0UAAAAAAADGcSjd5un8wiv9zCf8wiu2nD1tmaj5wyxrp1iyxND6uSmdtMRNd5MyZIQAAACcxT0ekM00m7OHorUcj88dkM7W5qqAf0vbsDMqUGCbjUMXdueyoz2JxUaOxkT/fwCOw0T/AAD/qlX//1UKPWkVf7QWj7xhbVKZtE6lxjb5vyryxk9/fwB/skx7gUqCf0qPvz+33ITgukoAAAAMQGj9xCt/jXW+AAAAQHRSTlP+//7+/lr8/v6gL///nhxf/v7U/f8R////x/5g//8hnP//qaejBqNfowIuAQMDuAULlg8dRP8CCoasIP//AP7+XMwTZAAAEbtJREFUeNrFnYd64zYSgGGIXDaxiLJkyRvbW5Jses91ku//VsEMeiMpWXtB7vOt1fhrGgYDcEyG246yZD/SdBiKtEjZD/7LKwa5IVtaAhYjLAoATDkg/IK/ln8zICOTgOmZsXFKJkABiC9I/yZAdm2uSYYF/2RQUsVpei75K+CX4mKVk1vYHKiRXbssOBvotWQcQCf0zJ4azlya6fkiQb4aMMUfBYisRKwy/DJmg8xIzwyQvRDf9H8ABFvjgAPT46IXMGkXJRsFf886r7keEK6Sos1doDL8Gtyvh/Mqa7weEC7DFCqudtFXS9XPsvw8gGjsDK1MX+X5Q3lOPwdgyeMKE15AAIemadu2VoP90hwOke+Yqvh0Q0B0WQgmpeuIDK2u+ykwegbaHHxVl2ecd9KbArJvjXNE6QiuDbOZlB5kiaYy3BAQ51s27BhxaJbgTEgnFKD84nq+DBDmigHicWkqdi2dZPzj4NgiBO9bAJYp/yTz0w5tPV08eluMpUgoXguInyLmKYXXT9eN+mDq+SaAacln/XIGj9Iup3TyHs07/9G6cb77KwHTwdbt0LQuR55kWU5D8oKnEg+9bnwhvAIQA7/6gB8c6TGEkZCMxlRKE0LGLOnsF7QHx4h8QrI2uqDnqrc3tU2XMToykjxudBRewb5CQm13sZMj35vXAabnojCyAku7tEuQjg2SxAFzfAV75ZhYZqD1XHK+9HJACC8x8THhCTq8epQwH/WLiGWpWogl+IqbHZF1s4cZ6lsHbxzVpbMOfNZX7zR1zgvzkBDLFPnKCwGZ4FOdWJnis/CYiHJwBuYKOXNY4ISfHXPgkRkee8J8rWWuOijC5GzncIuALKNiyxzlXU1vO6YpFU6Bgz2QMP6MqxQMj4IQjZfbDt9qGTo5Jln2j3JIVXTW6qXvR5uPISiJor8yvyBEPcC0b34jMlKue4/QmQ2WVVyIlZHDp1i0em2JJtJxx9AruAST3FczLADPqyUIq9uy8Pm0U0IExKvbGvcAuYvL9wkbzIgOi9JV2LLPXAiQJfHpfFe7h8mSJczuuP7GcQ4QHqKckKA4mWtbk4+SIV/xrAGE8FLKAPOP2lCvqbokf0/txwRg5zyEhN3IXWaauNcIVlOGqblYJEvzr/Lf2levdo+pSzLtEhJwdISKL+3ETELF55iEBxV5oZKyCIgVNM9/c/eyzB8xn8JsRoQZAkZGuTrVGDM9ExshnmhDVDLUeSeZn4GVABWf7QrA1+GDPFNhlHmSMNBsREB8LfuNPWbkhDz1sVXvTCqFjDRktm6lXvZHlA/cMQdHBsZcplM4k1A9jOSV4uuJZ5x2PIRyHV6czNethIM0MT5MYOiowzN4Nerby6q5cLMR3DYJuY9NCHygPhKPgKnKzg79LF9izSjcVTKc+NQAnUtzTCbf541M7aBnZZBPHJCFQGGAh1rldC5fUBycBEOPNeSzuRb6aE99mH4pRynDgD/qeOk4SO5/auha+oJZ6Bn+lP9ddbCRly/CTsJWumLZ6higT+Ip2KEIP8XVmZCYjqUZRsNMw1Tafqt/7QPzh1ZwHoGYAwwp2cy/DkvpFpt1Wy+B9j0Pr5NFILI4YPCbmYDmejTsJEyrzWAr2JdUUFOrAMfAV7My2HYxm2l7YarSgwMGCEoMe8gyIDxr5xLWeqtvlgAb6UttzADnBcgQpqh9Sp9NiAcoA3y9BMhCc2t6SCDWzQqQX28GMMN3mwPRcinHZknFwhDamIIXBLgE6IlQaDiR4VBlryQmQCRspnkBZtcDohW6EwnVvtLOAgrBtW1kilsBsPC8LUK5TH5PlLNIEZK4AKdQiq/+1c0KkF+nmwNMzIJNoixJTcrtDGAbrPugYhKjTNSRJcBx5gXaRlRJBwWqRNjEAeuYAFl2wFN1P0yENEjHNSJUi5KcWHlNHLCZzJBkWRL7MFxNZHTp8suA4jOUW6g1c2LGQhLTML2raCBG4xI9z5ZcYAWg0IIqxalkzhYhiWmY3glCd1KH7Bylm7wWMLH0pF8rRdjG0i3BJwj9JTkv7lFVWI0Dzrm5VdG26ibyifqHMGCrAO+qcKLPoxalCV8GB6/fzQDyYrVRZs2dzCbXeWEEkFYIeEfDmWBu7i8EIWOAopJulfupt5Y1dEzCJsgFKAiDyS+VEqAKkrjlP2NRYhQXcnsvwi69Wm7S/xBck8A0UknAKuAOMkobWwpAaRU+iAA0yx5YGvYK2EnARqSKmhBgY2hYijBgIgkUE8Yst6sGtMPSBxvcOHDksmbtLua7WDAwdBwBvLuzCO3UclQPkdD20boBhhGdsKWO6xBg6wBWrhVyE8yI5ZGXQKI98DfGJiShY5b6k+HbBUBPhP73FkWZ0J6mz2b4vaGLiI4ZYNMEnLhyAc2vid/OK++KkgxYXOdZnNgwSaS7x5cmTqxuB1K3PiC1AB1HxoJgeJ7TsUY4eK5qR9azbkYT+ixphKRvlgBRhDlZm+yPyrowhHi1I386njVCMi0D2m6CC8r5NECpKJl/leNvQSMkU7sMaOmYf+s1V14BuOwlpK8XAW0/DvpIcN2Oi6CF13VLXkLq6bAKUNWVF7N9AzBfBIx9WxmqW9K6Zxu8MCMDTZLNx66rAONrK+HG5Md66vHslzxX1cYAxxywxC4gWXHhtYBzblwTvQPc1y2UVr2ZRLhxxtAgQ8himahVj74IMJsFtFfBTJQGYFWZgCSnYg0b+khyFWBUHzIQEm+ZrhP+O0otCTLhJSSmFLK7N8bD6wETBdjEAKkClYA0J2K55n/gcbvb7Z7wf7vt01rAxUBIZA3Qnt8pX3U6gLAFjICdmcpLwCPLaNh/sMV9vxZwJDQWZwxAsQ6uKjMLoVU1OYAj7s10xicyoWayHnA8jtvtabt92B5vDGiuM+8qxYjnSqyEiy91jU8k436z2XOHAcDjMTseT/c7cr9bDdhFAqEJeJisZUhliFGvjjvpmBqQ6XzDxp4nnwxQDQnYLQPGKhAmIDfCykoPqOUsWJqgTkGOmdweAVHLEUByC0BLx2YGIx7kicl7t2LI5cdlGAecSwdXAzY+oESUNSRqHavjZb29AoTKaBBwfJAjkkBGazhGHByG7+vJT2EUIddwbtYMc5jy9vlGEbIAHgbcypFdCpgbgCEd85lEQaFv0IrqqrrGg5HFAB/wgdOlgKrCRXS5wxOhskRYZouvQBXg3uTLxyjg0/Z0vF8ADGxzyP0SMsyJUBFyAWqXZhHaBoxL8AjR+1JAVTuUgBhpAoDSEHMViCoRBy2+zWP+xCaQIGB2Gk/ZPKC/u41LW55RD/MiFCsmOjnznm2Cj5vt9n57IldIsAsCqgKkAmzqsBXynCExIrkQoSXB/26P2fi03ZHLbTC0+jO2ZhviV6Y9X+YHEZ2a5php8b3b7jAj3D7Ne3GoEkh9GzTO7BmAqrZvTHeUi9Sc9oxl8l6rlyuXnLb3XFAmIOHPZBA6H0jwNIp9nM7k6we2JmmGUKgR3kFVsb9yq0nCj99tj2qHIxOG6AKiBBklM4LQSQVrM9Dkg9pMo3Zm22BSAw9QR7aiustkCOJ7MK/JDTEIeNoemREQMgtoHNYT1a22/t46YWk6ihAd/l/lV5OgcMm8Aw/J66UJM0QSAjyBpB+0uEOA3t0ADQPsD/YJGeqi0CpU0sSzd09MaadxtzvtuC+Mp/t7FnCyACD3IG2m1kkFcdSRjO9tPqiwNkb1SOwieoQuoFjljTvIAo5kC1fnl3iAldPu5AFmW+Hhykw9QHVy1FwEDwywNyqE8ohCZRN6gHIpRrLHd0eiJcgAcX3sefFOx8jxuH2wDpqJOyXGpLMO16sqf2OeUhF3iVDPm8MlTQ7IFpzi+gAYCDMW35gdtTNzwM6RHpWsfJ+EiQ1uIexhqBu8KLV2w6hfrIGVzkpAZgrH7EkmE8xKWWAnxkSSW3eZ0FxVjsRGThuryNOqigPiAYMEAA2bDwJmbDUPE3LGX7N9wuOO5mEPK1vPiLdX185sG9AoIJyp3K8BhOixPSkoUDCxStnG6GBnjBg72sS5xSEyqiBgkqwDhDCjXBcA5S0S7i1aHW4siuLiVH+rdjtb84xuSJBBQIj6/bunEKCsLBiAowEI2z7v3c0pfu+RkWwZO+4yAPLhnCyOA/LjAbB1JG1+EZD9tn1KQjffqXuPpAB788xC7ce6iroVhsDmE5wCkZuxYFUQB0c91eU6mznx/Z195Ma7RN/cQ74MnPpoQpamCzU61XJ3x/QdVLjZlb/DXSVTgnAQPUve5fGdPPtgunKcg3UspY6umoxcq6LUjoOjhagN+c//Seg/KV3cYbQPpisBfm8BNlM85afiiUqXwOzNsYA/rtyY9c/Wkay3ThCSYWnVhPKq7syCZuUdSOKMF0GCRdDAyaGvjRhjAjZ9TIR3opJJlZEGFzp8y3gVJXcqog8NGh/z0TmCSYZlEQrRzQOqPWNxesLKSiZ5ZwQeaRCHL/Rmign4wTmpTIboqsnUsQVYTTMbhaLYJnaaMnOMzqaxCMjWbv6/3bPeBmBcyegllQKkYhpbs9vpjsB2nHmS9WM/dwo47Mk8GPLDcFQLcGFPe8V2rJCyddpAKFgvQ+xTH61PWOmMmprlo6XzjWsAvUK7DIHxk+ieGeq5pELASvPNH6FdBvQ1TH6dXAW7gAd35clzB11ppbpkOH/4bgVg5kRBZYDWMQrnYI9HqPRM+VquouapqyXxJGRRw9oEsw++gv2TR4KQ+oTVHXWy85lNhmVAqWFlKNJBpnr+9l1x+4N/roJq6+P1zNmD6MuAia0GOcW5BwBI6G4XZ+UpYktVKd2Kb/9+CTBbOMxv3PL25RQwwMgZVnkLCa0qO1gLEXbup18BKLO+3OHzTskEz1G3zspTKpmqjgnJkpvMnmE1NCx2IqN8sVuGenvlyRcpVJ0KlhbeXQsoP0Ck5V9H+aI3vATboKAIP3wkeuE1e9fSHKCpgp8+xLt/xO9MbEKNZJCw/khcE7r4oDcv7nNtfPwQ6vGy5hbyg9/GCLH6X4l5hSsApQChCvqxnuNbusf9YDaC0rQfftKXCO+1zgDC6zsZr7J/9TP6Xdnro2HjAP/TNZyv9/tHHJv9fp8FznqHT6/InBvfDDto+xz+1QNk/eMNmjIxwr5/3HgDIAkhgbPW/knX/T73P2Dz2N6mrdXvm9jI95l584F3TxOHy2Nv/3SrxmC/fRNFBDmqCoENiEeZ9/F3br67Xeeyf84Q8gMWhNiAqNm47Nj45rubNqf7tJlF5Izi1klud/v97Fs+/X6L1mpGl5X/fMNJ9vvdDq796DGypS9KEBw2QAdv/IIP9gnf3aZ7ntnQ6bdP7PPfyLELySfP5Q/HWzf7nX4rGy9fzTW1Wg9YYM88NZ5fzIt8sdtvHjerhk335uXZ6Ql5LSDw2Z103lqIb74IqNpX7e6NPd7+7Hat9KRI1lqg1WMFxldvnavtZhgfN65qAe/Z6QykO2Nc1bmsTB0dPLuIb7jPPHpwATobD7rwnoM9NS9oTpdCJ53U+o6/OIpGe9xZkxn4ugfn4CFYmr7GBkVrMb8r8s8+IucUI/jky9tfnLY2ZRrrM3kRIDbnHNzv+RxhjA1beKJvUVFGWqZeNpOk2MvXN5X1jG+fv/Lajg3pTI/Ji5t0pvBdA8aygvHFkx12bzyXc/1sL56LS96IdSgCH/rMKF8ibJ7oBtnxKU3n+pxe0ygWOjmWRexjnxkmGy844F/sgUhPyIL3f05vMhfb8/KQLvR3Xdez8gxtbG/daneQTZuxJ2GRXktX8JbkS/2Ur2z3XIqu0tD679K+9qXo+wUdL5d7Rb+iYTb2Yk/hv7Qs1/a0T3kTSegFXn7mhtmyS9twRn2vgCyxIz4aHUyb5WduOa7kUWCvc2g1VkR7tmMqxRtlpdgZf23P9hv05ef9bWVvex6C0ADABnjA5BNQITt5pevxbvOHA1B2hW5EjoknT5DPHBC9FfKpy/9UxI3+9ELJm2ijBuEXIEp58sP/ugFv8H7FJ9/wj1cItZ5FDEI08RcXhiK9NqzfElBN/yV2EBzwL0RcZnH++AuIYMNRF8jYrwAAAABJRU5ErkJggg==";

;

/* ===== Upload Penerimaan PNBP (kolom SATKER, ESTIMASI, REALISASI) ===== */
(function(){
const LS="dsb_pnbp_v2";let D=null;
try{D=JSON.parse(localStorage.getItem(LS))}catch(e){}
const simpan=d=>{D=d;try{localStorage.setItem(LS,JSON.stringify(d))}catch(e){}};
const angka=v=>typeof v==="number"?v:Number(String(v||"").replace(/\./g,"").replace(",",".").replace(/[^\d.-]/g,""))||0;
function baca(rows,src){
 const H=rows.map(r=>Array.from(r,c=>String(c==null?"":c).trim().toUpperCase()));
 const h=H.findIndex(r=>r.includes("SATKER")&&r.includes("ESTIMASI")&&r.includes("REALISASI"));
 if(h<0)throw Error("Kolom SATKER, ESTIMASI, dan REALISASI tidak ditemukan.");
 const s=H[h].indexOf("SATKER"),e=H[h].indexOf("ESTIMASI"),r=H[h].indexOf(H[h].includes("NETTO")?"NETTO":"REALISASI"),out={};
 for(const row of rows.slice(h+1)){const m=String(row[s]||"").match(/^\s*(\d{6})/);if(!m)continue;
  const o=out[m[1]]||(out[m[1]]=[0,0]);o[0]+=angka(row[e]);o[1]+=angka(row[r])}
 if(!Object.keys(out).length)throw Error("Tidak ada baris satker yang terbaca.");
 const w=rows.slice(0,h).map(x=>x.join(" ")).join(" ").match(/\d{2}-\d{2}-\d{4} \d{2}:\d{2}/);
 return{rows:out,meta:{src,waktu:w?w[0]:""}};
}
window.pnbpData=()=>D;
window.pnbpTotal=()=>{let t=0,r=0,n=0;
 if(D&&D.rows)for(const[k,v]of Object.entries(D.rows)){if(st.f.sat.size&&!st.f.sat.has(k))continue;t+=v[0];r+=v[1];n++}
 return{t,r,src:D?n+" satker"+(D.meta.waktu?", unduhan "+D.meta.waktu:""):""}};
function kirim(d){
 const L="Menyimpan data PNBP ke Google Drive";
 const go=tok=>GAS_BRIDGE.run()
  .withSuccessHandler(res=>{if(res&&res.success)toast("Data PNBP tersimpan ke Google Drive.");
   else if(!window.handleAuthRejection(res,L,go))toast("Gagal simpan PNBP: "+esc(res&&res.message||""),true)})
  .withFailureHandler(err=>toast("Error server: "+esc(err.message||String(err)),true))
  .savePnbp(d,tok);
 window.requireOperatorAuth(L,go);
}
const btn=document.getElementById("up-pnbp"),inp=document.getElementById("file-pnbp");
const btnM=document.getElementById("mob-pnbp-btn");
if(btnM&&inp)btnM.onclick=()=>inp.click();
if(btn&&inp){btn.onclick=()=>inp.click();
 inp.onchange=async()=>{const f=inp.files[0];if(!f)return;
  try{await siapXlsx();const wb=XLSX.read(await f.arrayBuffer(),{type:"array"});
   const d=baca(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:true,defval:""}),f.name);
   simpan(d);toast("Data PNBP dimuat: "+Object.keys(d.rows).length+" satker.");if(isGAS)kirim(d);
  }catch(e){toast("Gagal membaca PNBP: "+esc(e.message),true)}
  inp.value=""}}
if(isGAS)GAS_BRIDGE.run().withSuccessHandler(res=>{if(res&&res.success&&res.data&&res.data.pnbp)simpan(res.data.pnbp)}).getPnbp();
})();

;

/* ===== Lembar "Lainnya" untuk layar kecil =====
   Tombol Paparan, Perbarui SP2D, Upload PNBP, dan Reset filter disembunyikan dari
   header di layar ≤760px (Ringkasan eksekutif sengaja tidak dimasukkan). Lembar ini membuatnya terjangkau dari tab mana pun
   dengan meneruskan ketukan ke tombol aslinya (tanpa menduplikasi logika). */
(function(){
 const DAFTAR=[
  ["#paparan","Paparan Monev (PDF/PowerPoint)","pri"],
  ["#paparan2","Paparan V2 (dashboard Kinerja Anggaran)","pri"],
  ["#ub","Perbarui data SP2D (.xlsx)",""],
  ["#up-pnbp","Upload Penerimaan PNBP",""],
  ["#rs-top","↺ Reset semua filter","btn-reset"]
 ];
 const pemicu=document.getElementById("more-btn");
 if(!pemicu)return;
 let dlg=null;
 function bangun(){
  dlg=document.createElement("dialog");
  dlg.id="more-md";
  dlg.style.margin="auto auto 0";
  const isi=DAFTAR.map(([sel,label,kelas],i)=>
   '<button type="button" class="btn sm '+kelas+'" data-ke="'+sel+'" data-i="'+i+'">'+label+'</button>').join("");
  dlg.innerHTML='<div class="more-sheet"><h3>Aksi lainnya</h3><div class="more-grid">'+isi+
   '<button type="button" class="btn sm" id="more-x">Tutup</button></div></div>';
  document.body.appendChild(dlg);
  dlg.addEventListener("click",ev=>{
   const b=ev.target.closest("button[data-ke]");
   if(b){const asli=document.querySelector(b.dataset.ke);dlg.close();if(asli&&!asli.disabled)asli.click();return}
   if(ev.target.id==="more-x")dlg.close();
   if(ev.target===dlg)dlg.close();
  });
 }
 pemicu.onclick=()=>{
  if(!dlg)bangun();
  DAFTAR.forEach(([sel],i)=>{
   const asli=document.querySelector(sel),tbl=dlg.querySelector('[data-i="'+i+'"]');
   if(tbl)tbl.disabled=!asli||asli.disabled;
  });
  dlg.showModal();
 };
})();
