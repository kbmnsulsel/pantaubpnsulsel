
/* Paparan V2: tampilan dan PDF dibangun dari data aktif aplikasi (X = baris SP2D, ADKS = blokir ADK DIPA, pnbpData = PNBP). */
(function(){
"use strict";
const $=s=>document.querySelector(s);
const NF=new Intl.NumberFormat("en-US"),n0=v=>NF.format(Math.round(+v||0));
const trim2=v=>Number((+v||0).toFixed(2))+"%",fx2=v=>(+v||0).toFixed(2)+"%",fx1=v=>(+v||0).toFixed(1)+"%";
const esc=s=>String(s==null?"":s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const C_RED="#D32F2F",C_DRED="#B71C1C",C_ORG="#FF8F00",C_BRN="#776762",C_TGT="#F44336",PAL=[C_RED,C_ORG,C_BRN];
const S={code:"",sel:new Set(),tab:0,open:false,D:null,busy:false};
let FD=null,LG=null,fontOn=false;

/* ---------- font & logo ---------- */
function fonts(){
 if(FD)return FD;
 try{FD=JSON.parse(document.getElementById("v2-font-data").textContent)}catch(e){FD={}}
 if(!fontOn){fontOn=true;
  const W=[["r400",400],["r500",500],["r700",700]].filter(a=>FD[a[0]]);let ok=false;
  try{
   if(window.FontFace&&document.fonts){
    W.forEach(a=>{const bin=atob(FD[a[0]]),u=new Uint8Array(bin.length);for(let i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i);
     const ff=new FontFace("V2Roboto",u.buffer,{weight:String(a[1])});document.fonts.add(ff);ff.load().catch(()=>{})});
    ok=true;
   }
  }catch(e){ok=false}
  if(!ok){
   const css=W.map(a=>"@font-face{font-family:V2Roboto;font-weight:"+a[1]+";src:url(data:font/ttf;base64,"+FD[a[0]]+') format("truetype")}').join("");
   if(css){const st=document.createElement("style");st.textContent=css;document.head.appendChild(st)}
  }
 }
 return FD;
}
function logos(){
 if(LG)return LG;
 try{LG=JSON.parse(document.getElementById("v2-logo-data").textContent)}catch(e){LG={}}
 return LG;
}

/* ---------- data ---------- */
const NT0=typeof NT!=="undefined"?NT:"Tidak terpetakan";
function ord(u){const m=/^(Seksi|Bidang)\s+(\d+)/.exec(u);if(m)return+m[2];if(u==="Tata Usaha")return 500;return 900}
function kind(units){
 const a=units.filter(u=>u!=="Tata Usaha"&&u!==NT0);
 if(a.length&&a.every(u=>/^Bidang/.test(u)))return"Bidang";
 if(a.length&&a.every(u=>/^Seksi/.test(u)))return"Seksi";
 return"Unit Kerja";
}
function satNama(code){const s=(typeof SAT!=="undefined"?SAT:[]).find(x=>String(x[0])===String(code));return s?String(s[1]):String(code)}
function judulSatker(code){
 const n=satNama(code);
 if(/^Kanwil/i.test(n))return"Kantor Wilayah Badan Pertanahan Nasional Prov. Sulawesi Selatan";
 const m=/^Kantah\s*(Kab|Kota)\.?\s*(.*)$/i.exec(n);
 if(m)return"Kantor Pertanahan "+(/^kab/i.test(m[1])?"Kab. ":"Kota ")+m[2].trim();
 return n;
}
function compute(code,sel){
 const all=X.filter(x=>String(x.code)===String(code));
 const units=[...new Set(all.map(x=>x.u))].sort((a,b)=>ord(a)-ord(b)||a.localeCompare(b));
 const Fr=sel.size?all.filter(x=>sel.has(x.u)):all;
 const f=emptyF();f.sat=new Set([String(code)]);if(sel.size)f.unit=new Set(sel);
 const has=typeof window.getAdkGroupBy==="function"&&typeof ADKS!=="undefined"&&!!ADKS&&!!ADKS[code];
 const ad=has?window.getAdkGroupBy(d=>d.u+"|"+d.kg,f):new Map();
 const m=new Map();
 const row=(u,kg)=>{const k=u+"|"+kg;let o=m.get(k);if(!o){o={u,kg,pt:0,bl:0,p:0,r:0,a:false};m.set(k,o)}return o};
 for(const x of Fr){const o=row(x.u,x.kg);o.p+=x.p;o.r+=x.r}
 if(has)ad.forEach((a,k)=>{const i=k.lastIndexOf("|"),o=row(k.slice(0,i),k.slice(i+1));o.pt=a.pt;o.bl=a.bl;o.a=true});
 const rows=[...m.values()];
 rows.forEach(o=>{if(!o.a){o.pt=o.p;o.bl=0}o.v=o.p>0?o.r/o.p*100:0;o.nm=(M.KEG&&M.KEG[o.kg])||o.kg});
 rows.sort((a,b)=>ord(a.u)-ord(b.u)||a.u.localeCompare(b.u)||b.pt-a.pt||b.p-a.p);
 const tot=rows.reduce((t,o)=>(t.pt+=o.pt,t.bl+=o.bl,t.p+=o.p,t.r+=o.r,t),{pt:0,bl:0,p:0,r:0});
 tot.v=tot.p>0?tot.r/tot.p*100:0;
 const um=new Map();for(const x of Fr){let o=um.get(x.u);if(!o){o={u:x.u,p:0,r:0};um.set(x.u,o)}o.p+=x.p;o.r+=x.r}
 const unitBars=[...um.values()].filter(o=>o.p>0).map(o=>({u:o.u,v:o.r/o.p*100})).sort((a,b)=>b.v-a.v);
 const grp=(kf,names,order)=>{const g=new Map();for(const x of Fr){const n=names(x);let o=g.get(n);if(!o){o={n,p:0,r:0};g.set(n,o)}o.p+=x.p;o.r+=x.r}
  const out=order.map(n=>g.get(n)||{n,p:0,r:0});g.forEach((o,n)=>{if(order.indexOf(n)<0&&(o.p||o.r))out.push(o)});
  out.forEach(o=>{o.v=o.p>0?o.r/o.p*100:0});return out};
 const SDC={A:"Rupiah Murni",D:"PNBP",B:"PHLN",K:"PHLN",I:"PHLN",J:"Hibah Dalam Negeri",H:"Hibah Dalam Negeri"};
 const sd=grp(0,x=>SDC[x.sd]||"Lainnya",["Rupiah Murni","PNBP","PHLN"]);
 const JBN={"51":"Belanja Pegawai","52":"Belanja Barang","53":"Belanja Modal"};
 const jb=grp(0,x=>JBN[x.jb]||"Belanja Lainnya",["Belanja Pegawai","Belanja Modal","Belanja Barang"]);
 let pn=null;try{pn=typeof window.pnbpData==="function"?window.pnbpData():null}catch(e){}
 const pr=pn&&pn.rows&&pn.rows[code]?pn.rows[code]:null;
 const est=pr?pr[0]:0,rea=pr?pr[1]:0;
 return{code,units,kind:kind(units),rows,tot,unitBars,sd,jb,pnbp:{est,rea,v:est>0?rea/est*100:0,has:!!pr},hasAdk:has,empty:!all.length};
}
const STOPS=[[0,"F4C7C3"],[25.54,"FADABB"],[36.94,"FCE2B7"],[42.91,"FDE7B5"],[59.61,"F4EBB7"],[70.77,"E8EABC"],[76.24,"E2E9BF"],[81.71,"DCE8C1"],[88.94,"D4E7C4"],[93.8,"CFE7C6"],[100,"C8E6C9"]];
function heat(v){
 v=Math.max(0,Math.min(100,v));
 for(let i=1;i<STOPS.length;i++){
  if(v<=STOPS[i][0]){
   const a=STOPS[i-1],b=STOPS[i],t=(v-a[0])/((b[0]-a[0])||1),pa=parseInt(a[1],16),pb=parseInt(b[1],16);
   const ch=s=>Math.round(((pa>>s)&255)*(1-t)+((pb>>s)&255)*t);
   return[ch(16),ch(8),ch(0)];
  }
 }
 return[200,230,201];
}
const rgbCss=c=>"rgb("+c.join(",")+")";

/* ---------- tampilan ---------- */
function donutSvg(items){
 const R=125,r=68,cx=125,cy=125,pos=items.filter(i=>i.v>0),sum=pos.reduce((a,i)=>a+i.v,0);
 let s='<svg viewBox="0 0 250 250" role="img" aria-label="Diagram donat">';
 if(sum<=0){s+='<circle cx="125" cy="125" r="'+((R+r)/2)+'" fill="none" stroke="#E0E0E0" stroke-width="'+(R-r)+'"/>'}
 else if(pos.length===1){s+='<circle cx="125" cy="125" r="'+((R+r)/2)+'" fill="none" stroke="'+pos[0].c+'" stroke-width="'+(R-r)+'"/><text x="'+(cx+(R+r)/2)+'" y="'+(cy+4)+'" fill="#fff" font-size="12" text-anchor="middle">'+trim2(pos[0].v)+'</text>'}
 else{
  let a0=-Math.PI/2,lab="";
  pos.forEach(i=>{
   const ang=i.v/sum*2*Math.PI,a1=a0+ang,L=ang>Math.PI?1:0,P=(rad,a)=>[(cx+rad*Math.cos(a)).toFixed(2),(cy+rad*Math.sin(a)).toFixed(2)];
   const o0=P(R,a0),o1=P(R,a1),i1=P(r,a1),i0=P(r,a0);
   s+='<path d="M'+o0+' A'+R+' '+R+' 0 '+L+' 1 '+o1+' L'+i1+' A'+r+' '+r+' 0 '+L+' 0 '+i0+' Z" fill="'+i.c+'" stroke="#fff" stroke-width="2"/>';
   if(ang>0.3){const am=(a0+a1)/2,q=P((R+r)/2,am);lab+='<text x="'+q[0]+'" y="'+(+q[1]+4)+'" fill="#fff" font-size="12" text-anchor="middle">'+trim2(i.v)+'</text>'}
   a0=a1;
  });
  s+=lab;
 }
 return s+'</svg>';
}
function listHtml(arr){
 return'<div class="lst">'+arr.map((o,i)=>{
  const c=PAL[i]||C_BRN,w=Math.max(0,Math.min(100,o.v));
  return'<div class="li"><div class="a">'+esc(o.n)+'</div><div class="b">'+n0(o.r)+'</div><div class="c" style="color:'+c+'">'+fx1(o.v)+'</div><div class="tk"><i style="width:'+w+'%;background:'+c+'"></i></div><div class="d">'+n0(o.p)+'</div></div>';
 }).join("")+'</div>';
}
function donutPanel(title,arr){
 const ord2=arr.map((o,i)=>({n:o.n,v:o.v,i})).sort((a,b)=>b.v-a.v||a.i-b.i);
 const items=ord2.map((o,k)=>({n:o.n,v:o.v,c:PAL[k]||C_BRN}));
 return'<div class="pn dp"><h3>'+esc(title)+'</h3><div class="dn">'+donutSvg(items)+'<div class="lgd">'+items.map(i=>'<span><i style="background:'+i.c+'"></i>'+esc(i.n)+'</span>').join("")+'</div></div>'+listHtml(arr)+'</div>';
}
function pnbpSvg(p){
 const base=200,top=0,H=base-top,mx=Math.max(p.est,p.rea)||1,mxA=mx/0.88;
 const ht=p.est/mxA*H,hr=p.rea/mxA*H;
 let g="";for(let i=0;i<=7;i++){const y=(base-i*H/7).toFixed(1);g+='<line x1="8" x2="160" y1="'+y+'" y2="'+y+'" stroke="#DCDCDC" stroke-width="1"/>'}
 return'<svg viewBox="0 0 170 222" role="img" aria-label="Penerimaan PNBP">'+g+'<line x1="8" x2="8" y1="0" y2="'+base+'" stroke="#BDBDBD"/>'+
  '<rect x="40" y="'+(base-ht)+'" width="36" height="'+ht+'" fill="'+C_TGT+'"/><rect x="76" y="'+(base-hr)+'" width="36" height="'+hr+'" fill="'+C_DRED+'"/>'+
  '<text x="76" y="'+(base+15)+'" font-size="12" fill="#212121" text-anchor="middle">'+fx2(p.v)+'</text></svg>';
}
function tableHtml(D){
 const K=D.kind.toUpperCase();
 if(S.tab===1)return'<div class="nt">Isi tab “HKM Kegiatan Per '+esc(D.kind)+'” belum disiapkan. Kirim tangkapan layar tab ini agar bisa disamakan.</div>';
 if(!D.rows.length)return'<div class="nt">Belum ada data kegiatan untuk satker ini.</div>';
 const num=(v,cls)=>'<div class="n'+(v===0?" z":"")+(cls||"")+'">'+n0(v)+'</div>';
 let h='<div class="tw"><div class="tg"><div class="tr th"><div class="u">'+esc(K)+'</div><div class="k">KEGIATAN</div><div class="n h">TARGET</div><div class="n h">BLOKIR</div><div class="n h">SETELAH BLOKIR</div><div class="n h">REALISASI</div><div class="n h">%</div></div>';
 let prev=null;
 D.rows.forEach((o,i)=>{
  const first=o.u!==prev,last=!D.rows[i+1]||D.rows[i+1].u!==o.u;prev=o.u;
  let pc,pcs="";
  if(o.p===0&&o.r===0)pc='<div class="n h">0</div>';
  else{const hc=heat(o.v);pc='<div class="n h'+(o.v===0?" z":"")+'" style="background:'+rgbCss(hc)+';border-bottom-color:'+rgbCss(hc)+'">'+(o.v===0?"0%":trim2(o.v))+'</div>'}
  h+='<div class="tr'+(first?" f":"")+(last?" e":"")+'"><div class="u">'+(first?esc(o.u.toUpperCase()):"")+'</div><div class="k">'+esc(o.nm)+'</div>'+num(o.pt)+num(o.bl)+num(o.p)+num(o.r)+pc+'</div>';
 });
 return h+'</div></div>';
}
function pageHtml(D){
 const lg=logos(),T=D.tot,kd=D.kind;
 const bars=D.unitBars.map(b=>'<div class="ur"><span class="ul">'+esc(b.u.toUpperCase())+'</span><div class="ua"><i class="'+(b.v<24?"sm":"")+'" style="width:'+Math.max(0,Math.min(100,b.v))+'%"><b>'+fx2(b.v)+'</b></i></div></div>').join("");
 const dd=S.open?'<div class="v2ddm" role="listbox" aria-multiselectable="true">'+D.units.map(u=>'<label><input type="checkbox" data-u="'+esc(u)+'"'+(S.sel.has(u)?" checked":"")+'>'+esc(u.toUpperCase())+'</label>').join("")+'<div class="ft"><button type="button" data-a="clr">Hapus pilihan</button></div></div>':"";
 return'<div class="v2hd">'+(lg.bpn?'<img class="lg" alt="BPN" src="'+lg.bpn+'">':"")+'<div class="tt"><div class="t1">'+esc(judulSatker(D.code))+'</div><div class="t2">Dashboard Kinerja Anggaran</div></div><div class="rl">'+(lg.ber?'<img alt="BerAKHLAK" src="'+lg.ber+'">':"")+(lg.salam?'<img alt="Salam Kuntabel" src="'+lg.salam+'">':"")+'</div></div>'+
 '<div class="v2kp"><div class="v2dd"><button type="button" class="v2ddb" data-a="dd" aria-haspopup="listbox" aria-expanded="'+S.open+'">Unit Kerja'+(S.sel.size?" · "+S.sel.size:"")+'<i></i></button>'+dd+'</div>'+
 '<div class="cd r"><div class="l">% Realisasi</div><div class="v">'+fx2(T.v)+'</div><div class="s">% = Total Realisasi / Setelah Blokir</div></div>'+
 '<div class="cd"><div class="l">Target sebelum blokir</div><div class="v">'+n0(T.pt)+'</div><div class="s">Target Awal</div></div>'+
 '<div class="cd"><div class="l">Target setelah blokir</div><div class="v">'+n0(T.p)+'</div><div class="s">Target Efektif</div></div>'+
 '<div class="cd"><div class="l">REALISASI</div><div class="v">'+n0(T.r)+'</div><div class="s m">Capaian saat ini</div></div></div>'+
 '<div class="v2pn"><div class="pn"><h3>% Realisasi Per Unit Kerja</h3><div class="uc">'+bars+'<div class="ax"></div></div><div class="lgd"><span><i class="sq" style="background:'+C_RED+'"></i>% Realisasi</span></div></div>'+
 '<div class="pn pp"><h3>Penerimaan PNBP</h3><div class="pnb">'+pnbpSvg(D.pnbp)+'</div><div class="lgd"><span><i class="sq" style="background:'+C_TGT+'"></i>Target</span><span><i class="sq" style="background:'+C_DRED+'"></i>Realisasi</span></div></div>'+
 donutPanel("Realisasi Sumber Dana",D.sd)+donutPanel("Realisasi Jenis Belanja",D.jb)+'</div>'+
 '<div class="v2tb"><div class="tbs"><button type="button" data-t="0" class="'+(S.tab===0?"on":"")+'">Detail Realisasi Kegiatan Per '+esc(kd)+'</button><button type="button" data-t="1" class="'+(S.tab===1?"on":"")+'">HKM Kegiatan Per '+esc(kd)+'</button></div>'+tableHtml(D)+'</div>';
}
function barHtml(){
 const sats=(typeof SAT!=="undefined"?SAT:[]).map(s=>[String(s[0]),String(s[1])]).sort((a,b)=>(/^Kanwil/i.test(a[1])?0:1)-(/^Kanwil/i.test(b[1])?0:1)||a[1].localeCompare(b[1],"id"));
 const D=S.D,ts=(typeof meta!=="undefined"&&meta&&meta.ts)?meta.ts:"";
 return'<div class="v2bar"><b>Paparan V2</b><label>Satker <select id="v2sat">'+sats.map(s=>'<option value="'+esc(s[0])+'"'+(s[0]===S.code?" selected":"")+'>'+esc(s[1])+'</option>').join("")+'</select></label>'+
  '<span class="v2st">'+(ts?"Data SP2D: "+esc(ts)+" · ":"")+(D&&D.hasAdk?"Blokir dari ADK DIPA":"ADK DIPA satker ini belum diunggah (blokir dianggap 0)")+(D&&!D.pnbp.has?" · PNBP belum diunggah":"")+'</span>'+
  '<button type="button" class="pri" id="v2pdf"'+(S.busy?" disabled":"")+'>'+(S.busy?"Menyiapkan…":"Unduh PDF")+'</button><button type="button" id="v2x">Tutup</button></div>';
}
function render(){
 const box=$("#v2");if(!box)return;
 fonts();
 S.D=compute(S.code,S.sel);
 const keep=box.scrollTop;
 box.innerHTML=barHtml()+(S.D.empty?'<div class="kosong">Belum ada data realisasi untuk satker ini. Unggah data SP2D terlebih dahulu.</div>':'<div class="v2pg">'+pageHtml(S.D)+'</div>');
 box.scrollTop=keep;
}
function buka(){
 if(typeof X==="undefined"||!X||!X.length){if(typeof window.toast==="function")window.toast("Data realisasi belum dimuat.",true);else alert("Data realisasi belum dimuat.");return}
 if(!S.code||!SAT.some(s=>String(s[0])===S.code)){const kw=SAT.find(s=>/^Kanwil/i.test(String(s[1])));S.code=String((kw||SAT[0])[0])}
 S.sel=new Set();S.tab=0;S.open=false;
 const box=$("#v2");box.classList.add("on");document.documentElement.style.overflow="hidden";
 render();box.scrollTop=0;
}
function tutup(){const box=$("#v2");if(box)box.classList.remove("on");document.documentElement.style.overflow=""}

/* ---------- PDF (A4 lanskap, vektor, koordinat desain 1863 px) ---------- */
const W=1863,HP=W*210/297,K=297/W;
const hex=c=>[parseInt(c.slice(1,3),16),parseInt(c.slice(3,5),16),parseInt(c.slice(5,7),16)];
async function pdf(){
 if(S.busy||!S.D)return;S.busy=true;const bar=$("#v2pdf");if(bar){bar.disabled=true;bar.textContent="Menyiapkan…"}
 try{
  await lib(JSPDF,hasPdf);
  const F=fonts(),D=S.D,lg=logos(),d=new window.jspdf.jsPDF({orientation:"l",unit:"mm",format:"a4"});
  d.addFileToVFS("R400.ttf",F.r400);d.addFont("R400.ttf","Roboto","normal");
  d.addFileToVFS("R700.ttf",F.r700);d.addFont("R700.ttf","Roboto","bold");
  d.addFileToVFS("R500.ttf",F.r500);d.addFont("R500.ttf","RobotoM","normal");
  const px=v=>v*K,PT=v=>v*K*72/25.4;
  const fc=c=>{const a=Array.isArray(c)?c:hex(c);d.setFillColor(a[0],a[1],a[2])};
  const RR=(x,y,w,h,r,c)=>{fc(c);r?d.roundedRect(px(x),px(y),px(w),px(h),px(r),px(r),"F"):d.rect(px(x),px(y),px(w),px(h),"F")};
  const TX=(s,x,y,o)=>{o=o||{};d.setFont(o.m?"RobotoM":"Roboto",o.b?"bold":"normal");d.setFontSize(PT(o.z||14.5));const a=hex(o.c||"#212121");d.setTextColor(a[0],a[1],a[2]);d.text(String(s),px(x),px(y),{align:o.a||"left"})};
  const LN=(x1,y1,x2,y2,c,w)=>{const a=hex(c);d.setDrawColor(a[0],a[1],a[2]);d.setLineWidth(px(w||1));d.line(px(x1),px(y1),px(x2),px(y2))};
  const fit=(s,w,z,b)=>{d.setFont("Roboto",b?"bold":"normal");d.setFontSize(PT(z));let t=String(s);if(d.getTextWidth(t)<=px(w))return t;while(t.length>1&&d.getTextWidth(t+"…")>px(w))t=t.slice(0,-1);return t+"…"};
  const img=(u,x,y,w,h)=>{if(!u)return;try{d.addImage(u,"PNG",px(x),px(y),px(w),px(h))}catch(e){}};
  const sector=(cx,cy,R,a0,a1,c)=>{
   const n=Math.max(8,Math.ceil((a1-a0)/(Math.PI/90))),pts=[[cx,cy]];
   for(let i=0;i<=n;i++){const a=a0+(a1-a0)*i/n;pts.push([cx+R*Math.cos(a),cy+R*Math.sin(a)])}
   const seg=[];for(let i=1;i<pts.length;i++)seg.push([px(pts[i][0]-pts[i-1][0]),px(pts[i][1]-pts[i-1][1])]);
   fc(c);d.lines(seg,px(pts[0][0]),px(pts[0][1]),[1,1],"F",true);
  };
  const donut=(cx,cy,items)=>{
   const R=125,r=68,pos=items.filter(i=>i.v>0),sum=pos.reduce((a,i)=>a+i.v,0);
   if(sum<=0){fc("#E0E0E0");d.circle(px(cx),px(cy),px(R),"F")}
   else if(pos.length===1){fc(pos[0].c);d.circle(px(cx),px(cy),px(R),"F")}
   else{let a0=-Math.PI/2;pos.forEach(i=>{const a1=a0+i.v/sum*2*Math.PI;sector(cx,cy,R,a0,a1,i.c);a0=a1});
    a0=-Math.PI/2;pos.forEach(i=>{LN(cx,cy,cx+R*Math.cos(a0),cy+R*Math.sin(a0),"#F3F3F3",2.2);a0+=i.v/sum*2*Math.PI})}
   fc("#F3F3F3");d.circle(px(cx),px(cy),px(r),"F");
   if(sum>0){let a0=-Math.PI/2;pos.forEach(i=>{const ang=i.v/sum*2*Math.PI;if(ang>0.3||pos.length===1){const am=pos.length===1?0:a0+ang/2,rr=(R+r)/2;TX(trim2(i.v),cx+rr*Math.cos(am),cy+rr*Math.sin(am)+4,{z:12,c:"#FFFFFF",a:"center"})}a0+=ang})}
  };
  const legend=(items,cx,y)=>{ // titik + teks, dipusatkan
   d.setFont("Roboto","normal");d.setFontSize(PT(11));
   const ws=items.map(i=>px(0)+d.getTextWidth(i.n)/K+16+14),tot=ws.reduce((a,b)=>a+b,0);let x=cx-tot/2;
   items.forEach((i,k)=>{fc(i.c);d.circle(px(x+5.5),px(y-4),px(5.5),"F");TX(i.n,x+16,y,{z:11,c:"#242424"});x+=ws[k]});
  };
  const list=(x,arr)=>{arr.forEach((o,i)=>{const t=289+i*110.5,c=PAL[i]||C_BRN;
   TX(o.n,x,t+5,{z:12.5,c:"#646464"});TX(n0(o.r),x,t+30,{z:24,c:"#212121"});TX(fx1(o.v),x,t+47,{z:12.5,c:c});
   RR(x,t+60,202,16,8,"#E7E7E7");const w=Math.max(0,Math.min(100,o.v))/100*202;if(w>0)RR(x,t+60,Math.max(w,16),16,8,c);
   TX(n0(o.p),x+202,t+90,{z:10.5,c:"#4D4D4D",a:"right"})})};
  const dpanel=(px0,pw,title,arr,cx)=>{
   RR(px0,255,pw,367,28,"#F3F3F3");TX(title,px0+28,299,{z:20,b:1,c:"#434343"});
   const o2=arr.map((o,i)=>({n:o.n,v:o.v,i})).sort((a,b)=>b.v-a.v||a.i-b.i).map((o,k)=>({n:o.n,v:o.v,c:PAL[k]||C_BRN}));
   donut(cx,450,o2);legend(o2,cx,590);list(cx+175,arr);
  };

  /* --- halaman 1: kepala, kartu, panel --- */
  img(lg.bpn,29,16,76,76);
  TX(judulSatker(D.code),149,43,{z:18});TX("Dashboard Kinerja Anggaran",149,72,{z:26,b:1});
  img(lg.ber,1502,30,174,47);img(lg.salam,1685,30,177,49);
  LN(15,114,1853,114,"#EFEFEF",2);
  RR(19,167,306,46,23,C_DRED);TX("Unit Kerja"+(S.sel.size?" · "+S.sel.size:""),44,196,{z:18,c:"#FFFFFF"});
  fc("#FFFFFF");d.triangle(px(292),px(188),px(302),px(188),px(297),px(194),"F");
  const T=D.tot,card=(x,w,l,v,s,red,mc)=>{RR(x,140,w,99,24,red?C_RED:"#F3F3F3");const cx=x+w/2;
   TX(l,cx,163,{z:14.5,c:red?"#FFFFFF":"#646464",a:"center"});TX(v,cx,194,{z:30,c:red?"#FFFFFF":"#212121",a:"center"});TX(s,cx,221,{z:red?14:14.5,b:1,c:red?"#FFFFFF":(mc||"#434343"),a:"center"})};
  card(463,494,"% Realisasi",fx2(T.v),"% = Total Realisasi / Setelah Blokir",true);
  card(970,294,"Target sebelum blokir",n0(T.pt),"Target Awal");
  card(1277,292,"Target setelah blokir",n0(T.p),"Target Efektif");
  card(1582,280,"REALISASI",n0(T.r),"Capaian saat ini",false,"#D32F2F");
  // panel 1
  RR(17,255,432,367,28,"#F3F3F3");TX("% Realisasi Per Unit Kerja",45,299,{z:20,b:1,c:"#434343"});
  const ub=D.unitBars.slice(0,8);
  ub.forEach((b,i)=>{const y=341+i*31;TX(b.u.toUpperCase(),116,y+16,{z:12.5,a:"right"});const w=Math.max(2,Math.min(100,b.v)/100*302);RR(126,y,w,22,0,C_RED);if(w<80)TX(fx2(b.v),126+w+6,y+17,{z:15,b:1,c:"#212121"});else TX(fx2(b.v),126+w-4,y+17,{z:17,b:1,c:"#FFFFFF",a:"right"})});
  LN(125,330,125,Math.min(560,341+ub.length*31+4),"#BDBDBD",1);
  RR(126,572,24,10,0,C_RED);TX("% Realisasi",154,581,{z:11,c:"#242424"});
  // panel 2 (PNBP)
  RR(463,255,208,367,28,"#F3F3F3");TX("Penerimaan PNBP",480,299,{z:20,b:1,c:"#434343"});
  {const base=538,H=208,mx=(Math.max(D.pnbp.est,D.pnbp.rea)||1)/0.88;
   for(let i=0;i<=7;i++){const y=base-i*H/7;LN(497,y,633,y,"#DCDCDC",1)}
   LN(497,330,497,base,"#BDBDBD",1);
   const ht=D.pnbp.est/mx*H,hr=D.pnbp.rea/mx*H;
   if(ht>0)RR(529,base-ht,36,ht,0,C_TGT);if(hr>0)RR(565,base-hr,36,hr,0,C_DRED);
   TX(fx2(D.pnbp.v),565,553,{z:12,a:"center"});
   RR(497,580,22,10,0,C_TGT);TX("Target",523,589,{z:11,c:"#242424"});RR(560,580,22,10,0,C_DRED);TX("Realisasi",586,589,{z:11,c:"#242424"});}
  dpanel(687,574,"Realisasi Sumber Dana",D.sd,846);
  dpanel(1277,584,"Realisasi Jenis Belanja",D.jb,1443);
  // posisi daftar kanan: x=1021 / 1617
  /* --- tabel --- */
  const colR=[987,1194,1401,1608,1815],hdr=["TARGET","BLOKIR","SETELAH BLOKIR","REALISASI","%"];
  const drawHead=(top)=>{
   LN(40,top,1834,top,"#DADADA",1);LN(40,top,40,top+31,"#DADADA",1);LN(1834,top,1834,top+31,"#DADADA",1);
   TX(D.kind.toUpperCase(),48,top+21,{z:14.5});TX("KEGIATAN",173,top+21,{z:14.5});hdr.forEach((h,i)=>TX(h,colR[i],top+21,{z:14.5,a:"right"}));
   LN(40,top+31,1834,top+31,"#E3E3E3",1);
  };
  const panelHead=(top,h)=>{RR(17,top,1844,h,28,"#F3F3F3");TX("Detail Realisasi Kegiatan Per "+D.kind,45,top+37,{z:20,b:1,c:"#434343"});TX("HKM Kegiatan Per "+D.kind,420,top+37,{z:20,b:1,c:"#B7B7B7"})};
  const rows=D.rows,bottom=HP-24;
  let start=721,avail=bottom-start,rh=31;
  const fitAll=rows.length*22<=avail;
  let idx=0;
  const drawRows=(from,to,top0,rh)=>{
   let prev=from>0?rows[from-1].u:null;
   for(let i=from;i<to;i++){const o=rows[i],y=top0+(i-from)*rh,first=o.u!==prev;prev=o.u;
    const last=!rows[i+1]||rows[i+1].u!==o.u;
    LN(40,y,40,y+rh,"#DADADA",1);LN(1834,y,1834,y+rh,"#DADADA",1);LN(797,y,797,y+rh,"#E0E0E0",1);
    if(first)TX(o.u.toUpperCase(),48,y+rh/2+5,{z:14.5});
    TX(fit(o.nm,610,14.5),173,y+rh/2+5,{z:14.5});
    [o.pt,o.bl,o.p,o.r].forEach((v,k)=>TX(n0(v),colR[k],y+rh/2+5,{z:14.5,c:v===0?C_TGT:"#212121",a:"right"}));
    if(o.p===0&&o.r===0)TX("0",colR[4],y+rh/2+5,{z:14.5,a:"right"});
    else{const hc=heat(o.v);RR(1627,y,205,rh,0,hc);TX(o.v===0?"0%":trim2(o.v),colR[4],y+rh/2+5,{z:14.5,c:o.v===0?C_TGT:"#212121",a:"right"})}
    // garis pemisah baris (terputus di batas kolom)
    if(first&&i>from)LN(40,y,165,y,"#E3E3E3",1);
    [[165,793],[801,1000],[1008,1207],[1215,1414],[1422,1621],[1629,1834]].forEach(s=>LN(s[0],y+rh,s[1],y+rh,"#E3E3E3",1));
   }
  };
  if(!rows.length){panelHead(638,200);TX("Belum ada data kegiatan untuk satker ini.",930,740,{z:15,c:"#646464",a:"center"})}
  else if(fitAll){
   rh=Math.min(31,avail/rows.length);
   panelHead(638,bottom-638+12);drawHead(690);drawRows(0,rows.length,721,rh);
  }else{
   const cap=Math.floor(avail/31);
   panelHead(638,bottom-638+12);drawHead(690);drawRows(0,cap,721,31);idx=cap;
   const cap2=Math.floor((HP-24-100)/31);
   while(idx<rows.length){
    d.addPage();
    const n=Math.min(cap2,rows.length-idx);
    RR(17,20,1844,Math.min(HP-40,100+n*31+20),28,"#F3F3F3");drawHead(48);drawRows(idx,idx+n,79,31);idx+=n;
   }
  }
  const nPg=d.getNumberOfPages();
  for(let p=1;p<=nPg;p++){d.setPage(p);TX("Data per "+(S.D&&typeof meta!=="undefined"&&meta&&meta.ts?String(meta.ts).replace(/\s*WITA$/,""):"")+(nPg>1?" · hal. "+p+"/"+nPg:""),W-18,HP-6,{z:10,c:"#9E9E9E",a:"right"})}
  const blob=d.output("blob"),u=URL.createObjectURL(blob),a=document.createElement("a");
  const dt=(typeof meta!=="undefined"&&meta&&meta.ts?String(meta.ts).slice(0,10).split("-").reverse().join("-"):new Date().toISOString().slice(0,10));
  a.href=u;a.download="Paparan-V2-"+satNama(D.code).replace(/[^A-Za-z0-9]+/g,"-").replace(/^-|-$/g,"")+"-"+dt+".pdf";
  document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),1500);
 }catch(e){
  const m=(typeof errTxt==="function")?errTxt(e):String(e&&e.message||e);
  if(typeof window.toast==="function")window.toast("Gagal membuat PDF: "+m,true);else alert("Gagal membuat PDF: "+m);
 }finally{S.busy=false;const b=$("#v2pdf");if(b){b.disabled=false;b.textContent="Unduh PDF"}}
}

/* ---------- kejadian ---------- */
document.addEventListener("click",e=>{
 const t=e.target;
 if(t.closest&&t.closest("#paparan2,#mob-paparan2-btn")){e.preventDefault();buka();return}
 const box=$("#v2");if(!box||!box.classList.contains("on")||!box.contains(t))return;
 if(t.closest("#v2x")){tutup();return}
 if(t.closest("#v2pdf")){pdf();return}
 const dd=t.closest("[data-a='dd']");
 if(dd){S.open=!S.open;render();return}
 const clr=t.closest("[data-a='clr']");
 if(clr){S.sel=new Set();render();return}
 const tb=t.closest("[data-t]");
 if(tb){S.tab=+tb.dataset.t;render();return}
 if(S.open&&!t.closest(".v2ddm")){S.open=false;render()}
});
document.addEventListener("change",e=>{
 const t=e.target,box=$("#v2");if(!box||!box.contains(t))return;
 if(t.id==="v2sat"){S.code=t.value;S.sel=new Set();S.open=false;S.tab=0;render();return}
 if(t.dataset&&t.dataset.u!=null){if(t.checked)S.sel.add(t.dataset.u);else S.sel.delete(t.dataset.u);render()}
});
document.addEventListener("keydown",e=>{const box=$("#v2");if(e.key==="Escape"&&box&&box.classList.contains("on")){if(S.open){S.open=false;render()}else tutup()}});
window.paparanV2=buka;
})();
