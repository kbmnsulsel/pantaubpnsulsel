
/* ===== Parser & Penyimpanan Realisasi per Bulan (Format Lampiran CSV/Excel) ===== */
const ADK_MON=(function(){
const LSM="dsb_adk_monthly_v1";
const MON_RES=[/^jan/i,/^(feb|peb)/i,/^mar/i,/^apr/i,/^(mei|may)/i,/^jun/i,/^jul/i,/^(agu|ags|aug)/i,/^sep/i,/^(okt|oct)/i,/^(nov|nop)/i,/^(des|dec)/i];
let DATA=null;
try{const s=JSON.parse(localStorage.getItem(LSM)||"null");if(s&&s.rows&&typeof s.rows==="object")DATA=s}catch(e){}

function numMon(v){
  if(typeof v==="number")return isFinite(v)?v:null;
  let s=String(v==null?"":v).trim().replace(/^rp\.?\s*/i,"");
  if(!s||/^[-–—]+$/.test(s))return null;
  const neg=s.startsWith("-")||/^\(.*\)$/.test(s);
  s=s.replace(/[-()\s]/g,"");
  if(!s)return null;
  const hasC=s.includes(","),hasD=s.includes(".");
  if(hasC&&hasD){
    if(s.lastIndexOf(",")>s.lastIndexOf("."))s=s.replace(/\./g,"").replace(",",".");
    else s=s.replace(/,/g,"");
  }else if(hasC){
    s=(/,\d{1,2}$/.test(s)&&s.indexOf(",")===s.lastIndexOf(","))?s.replace(",","."):s.replace(/,/g,"");
  }else if(hasD){
    if(/\.\d{3}(?:$|[^\d])/.test(s)||s.indexOf(".")!==s.lastIndexOf("."))s=s.replace(/\./g,"");
  }
  const n=parseFloat(s);
  if(isNaN(n))throw Error("Nilai angka tidak terbaca: “"+v+"”");
  return neg?-n:n;
}

function saveLocal(){
  try{if(DATA)localStorage.setItem(LSM,JSON.stringify(DATA));return true}catch(e){return false}
}

function parse(A,fname){
  if(!Array.isArray(A)||!A.length)throw Error("Berkas Realisasi per Bulan kosong.");
  let hi=-1,mi=-1,idxCode=-1;
  const lim=Math.min(A.length,15);
  for(let i=0;i<lim;i++){
    const r=A[i]||[];
    if(hi<0){
      const ci=r.findIndex(x=>/kode\s*satker/i.test(String(x||"")));
      if(ci>=0){hi=i;idxCode=ci}
    }
    let mHits=0;
    for(const cell of r){
      const s=String(cell||"").trim();
      if(s&&MON_RES.some(re=>re.test(s)))mHits++;
    }
    if(mi<0&&mHits>=3){mi=i;break}
  }
  if(mi<0)throw Error("Kolom bulan (Januari–Desember) tidak ditemukan. Gunakan format lampiran Realisasi per Bulan.");
  const mCols=Array(12).fill(-1);
  (A[mi]||[]).forEach((cell,ci)=>{
    const s=String(cell||"").trim();if(!s)return;
    for(let k=0;k<12;k++){if(mCols[k]<0&&MON_RES[k].test(s)){mCols[k]=ci;break}}
  });
  if(mCols.filter(x=>x>=0).length<3)throw Error("Header bulan Januari–Desember tidak lengkap pada berkas.");

  let start=Math.max(hi,mi)+1;
  if(idxCode<0){
    for(let i=start;i<A.length;i++){
      const cIdx=(A[i]||[]).findIndex(x=>/^\d{5,8}$/.test(String(x||"").trim()));
      if(cIdx>=0){idxCode=cIdx;start=i;break}
    }
  }
  if(idxCode<0)idxCode=1;

  const rows={};let cnt=0,maxIdx=-1;
  for(let i=start;i<A.length;i++){
    const r=A[i]||[],code=String(r[idxCode]==null?"":r[idxCode]).trim();
    if(!/^\d{5,8}$/.test(code))continue;
    const arr=mCols.map((ci,k)=>{
      const val=ci>=0?numMon(r[ci]):null;
      if(val!==null&&k>maxIdx)maxIdx=k;
      return val;
    });
    rows[code]=arr;cnt++;
  }
  if(!cnt)throw Error("Tidak ada baris Kode Satker (5–8 digit) yang terbaca pada berkas Realisasi per Bulan.");

  const topTxt=A.slice(0,Math.max(0,start)).flat().join(" ")+" "+String(fname||"");
  const dm=topTxt.match(/(\d{1,2}[-\/]\d{1,2}[-\/]\d{2,4})|(\d{1,2}\s+(?:Jan|Feb|Mar|Apr|Mei|Jun|Jul|Agu|Ags|Sep|Okt|Nov|Des)[a-z]*\s+\d{4})/i);
  const ts=dm?dm[0]:new Date().toLocaleDateString("id-ID",{day:"numeric",month:"short",year:"numeric"});
  return{rows,meta:{src:fname,ts,count:cnt,maxMonth:maxIdx>=0?(maxIdx+1):0}};
}

function setData(d){DATA=(d&&d.rows&&typeof d.rows==="object")?d:null;saveLocal()}
function get(code){return DATA&&DATA.rows&&DATA.rows[String(code)]?DATA.rows[String(code)]:null}
function meta(){return DATA&&DATA.meta?DATA.meta:null}
function maxMonth(){return DATA&&DATA.meta&&DATA.meta.maxMonth?Number(DATA.meta.maxMonth):0}
function summary(code){
  const arr=get(code);if(!arr)return null;
  let lastIdx=-1;for(let i=11;i>=0;i--)if(arr[i]!=null){lastIdx=i;break}
  if(lastIdx<0)return null;
  const cum=Array(12).fill(null);let run=0;
  for(let i=0;i<=lastIdx;i++){run+=Number(arr[i]||0);cum[i]=run}
  return{arr,cum,lastIdx,total:run};
}

function upload(f){
  if(!f)return;
  msg("Memproses Realisasi per Bulan “"+esc(f.name)+"”…",false,true);
  setTimeout(async()=>{
    try{
      await siapXlsx();
      const wb=XLSX.read(new Uint8Array(await f.arrayBuffer()),{type:"array"});
      const A=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:true,defval:""});
      const parsed=parse(A,f.name);
      DATA=parsed;const sv=saveLocal();
      if(typeof adkRender==="function")adkRender();
      if(isGAS){
        const doSave=tok=>{
          setSync(true,"Menyimpan Realisasi per Bulan…");
          GAS_BRIDGE.run()
            .withSuccessHandler(res=>{
              setSync(false);
              if(res&&res.success){
                if(res.data&&res.data.monthly){setData(res.data.monthly);if(typeof adkRender==="function")adkRender()}
                toast("☁ Realisasi per Bulan tersimpan ke Google Drive.");
              }else if(!window.handleAuthRejection(res,"Menyimpan Realisasi per Bulan ke Google Drive",t=>doSave(t))){
                toast("Gagal simpan Realisasi per Bulan: "+esc(res&&res.message||""),true);
              }
            })
            .withFailureHandler(err=>{setSync(false);toast("Error server: "+esc(errTxt(err)),true)})
            .saveMonthlyRealisasi(parsed,tok);
        };
        window.requireOperatorAuth("Menyimpan Realisasi per Bulan ke Google Drive",doSave);
      }
      const mNames=["Jan","Feb","Mar","Apr","Mei","Jun","Jul","Agu","Sep","Okt","Nov","Des"];
      const mTxt=parsed.meta.maxMonth?` · data s.d. ${mNames[parsed.meta.maxMonth-1]}`:" · belum ada nominal terisi";
      msg(`<b>Realisasi per Bulan diperbarui</b> dari “${esc(f.name)}” (${nf.format(parsed.meta.count)} satker${mTxt}).${sv?"":" (Cache lokal penuh, data tetap aktif di sesi ini)"}`);
    }catch(e){msg("<b>Gagal membaca Realisasi per Bulan.</b> "+esc(errTxt(e)),1)}
  },30);
}

return{parse,setData,saveLocal,get,meta,maxMonth,summary,upload};
})();
window.ADK_MON=ADK_MON;

;

/* ===== Pembaca arsip RAR (format 1.5–4.x / unpack v20) & ZIP (Store / Deflate) ===== */
const RAR=(function(){
const LD=[0,1,2,3,4,5,6,7,8,10,12,14,16,20,24,28,32,40,48,56,64,80,96,112,128,160,192,224],
LB=[0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5],
DD=[0,1,2,3,4,6,8,12,16,24,32,48,64,96,128,192,256,384,512,768,1024,1536,2048,3072,4096,6144,8192,12288,16384,24576,32768,49152,65536,98304,131072,196608,262144,327680,393216,458752,524288,589824,655360,720896,786432,851968,917504,983040],
DB=[0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13,14,14,15,15,16,16,16,16,16,16,16,16,16,16,16,16,16,16],
SD=[0,4,8,16,32,64,128,192],SB=[2,2,3,4,5,6,6,6];
const NC=298,DC=48,RC=28,BC=19,MC=257;
function mk(len,off,size){const cnt=new Int32Array(16),pos=new Int32Array(16),dl=new Uint32Array(16),dp=new Int32Array(16),dn=new Int32Array(size);
 for(let i=0;i<size;i++)cnt[len[off+i]&15]++;cnt[0]=0;let n=0;
 for(let i=1;i<16;i++){n=2*(n+cnt[i]);let m=n*Math.pow(2,15-i);if(m>0xFFFF)m=0xFFFF;dl[i]=m;pos[i]=dp[i]=dp[i-1]+cnt[i-1]}
 for(let i=0;i<size;i++){const l=len[off+i]&15;if(l)dn[pos[l]++]=i}
 return{dl,dp,dn,max:size}}
function unpack20(src,start,pack,unp){
 const out=new Uint8Array(unp+400),end=start+pack;let bp=start*8,o=0;
 const gb=()=>{const i=bp>>3;return(((src[i]||0)<<16|(src[i+1]||0)<<8|(src[i+2]||0))>>(8-(bp&7)))&0xFFFF};
 const ab=n=>{bp+=n};
 const dec=d=>{const bf=gb()&0xFFFE;let b=15;for(let k=1;k<15;k++)if(bf<d.dl[k]){b=k;break}
  ab(b);let n=d.dp[b]+((bf-d.dl[b-1])>>(16-b));if(n>=d.max)n=0;return d.dn[n]};
 let audio=0,chans=1,cur=0,chDelta=0,ld=0,ll=0,od=[0,0,0,0],op=0,old=new Uint8Array(MC*4),ldT,ddT,rdT,md=[];
 const AV=[0,1,2,3].map(()=>({k1:0,k2:0,k3:0,k4:0,k5:0,d1:0,d2:0,d3:0,d4:0,ld:0,dif:new Array(11).fill(0),bc:0,lc:0}));
 function tables(){const bf=gb();audio=bf&0x8000;if(!(bf&0x4000))old.fill(0);ab(2);let ts;
  if(audio){chans=((bf>>12)&3)+1;if(cur>=chans)cur=0;ab(2);ts=MC*chans}else ts=NC+DC+RC;
  const bl=new Uint8Array(BC);for(let i=0;i<BC;i++){bl[i]=gb()>>12;ab(4)}
  const BD=mk(bl,0,BC),T=new Uint8Array(MC*4);let i=0;
  while(i<ts){if(bp>end*8+64)return false;const n=dec(BD);
   if(n<16){T[i]=(n+old[i])&15;i++}
   else if(n===16){let c=(gb()>>14)+3;ab(2);while(c-->0&&i<ts){T[i]=T[i-1];i++}}
   else{let c;if(n===17){c=(gb()>>13)+3;ab(3)}else{c=(gb()>>9)+11;ab(7)}while(c-->0&&i<ts)T[i++]=0}}
  if(audio){md=[];for(let k=0;k<chans;k++)md.push(mk(T,k*MC,MC))}
  else{ldT=mk(T,0,NC);ddT=mk(T,NC,DC);rdT=mk(T,NC+DC,RC)}
  old.set(T);return true}
 function copy(len,dist){ld=dist;od[op++&3]=dist;ll=len;
  for(let i=0;i<len;i++){out[o]=out[o-dist];o++}}
 function audioDec(delta){const V=AV[cur];V.bc++;V.d4=V.d3;V.d3=V.d2;V.d2=V.ld-V.d1;V.d1=V.ld;
  let p=8*V.lc+V.k1*V.d1+V.k2*V.d2+V.k3*V.d3+V.k4*V.d4+V.k5*chDelta;p=(p>>3)&255;
  const ch=(p-delta)&255,D=((delta<<24)>>24)<<3,A=Math.abs,f=V.dif;
  f[0]+=A(D);f[1]+=A(D-V.d1);f[2]+=A(D+V.d1);f[3]+=A(D-V.d2);f[4]+=A(D+V.d2);f[5]+=A(D-V.d3);f[6]+=A(D+V.d3);f[7]+=A(D-V.d4);f[8]+=A(D+V.d4);f[9]+=A(D-chDelta);f[10]+=A(D+chDelta);
  chDelta=V.ld=(((ch-V.lc)&255)<<24)>>24;V.lc=ch;
  if((V.bc&31)===0){let mn=f[0],nm=0;f[0]=0;for(let i=1;i<11;i++){if(f[i]<mn){mn=f[i];nm=i}f[i]=0}
   const kk=['','k1','k2','k3','k4','k5'];if(nm>0){const key=kk[(nm+1)>>1];if(nm&1){if(V[key]>=-16)V[key]--}else{if(V[key]<16)V[key]++}}}
  return ch}
 if(!tables())throw Error("Data RAR rusak (tabel)");
 while(o<unp){
  if(bp>end*8+64)throw Error("Data RAR terpotong");
  if(audio){const n=dec(md[cur]);if(n===256){if(!tables())break;continue}out[o++]=audioDec(n);if(++cur===chans)cur=0;continue}
  const n=dec(ldT);
  if(n<256){out[o++]=n;continue}
  if(n>269){const s=n-270;let L=LD[s]+3,b=LB[s];if(b>0){L+=gb()>>(16-b);ab(b)}
   const dn=dec(ddT);let D=DD[dn]+1;b=DB[dn];if(b>0){D+=gb()>>(16-b);ab(b)}
   if(D>=0x2000){L++;if(D>=0x40000)L++}copy(L,D);continue}
  if(n===269){if(!tables())break;continue}
  if(n===256){copy(ll,ld);continue}
  if(n<261){const D=od[(op-(n-256))&3],ln=dec(rdT);let L=LD[ln]+2,b=LB[ln];if(b>0){L+=gb()>>(16-b);ab(b)}
   if(D>=0x101){L++;if(D>=0x2000){L++;if(D>=0x40000)L++}}copy(L,D);continue}
  if(n<270){let D=SD[n-261]+1;const b=SB[n-261];if(b>0){D+=gb()>>(16-b);ab(b)}copy(2,D);continue}
 }
 return out.subarray(0,unp)}
const CT=(()=>{const t=new Uint32Array(256);for(let i=0;i<256;i++){let c=i;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[i]=c>>>0}return t})();
function crc32(b){let c=0xFFFFFFFF;for(let i=0;i<b.length;i++)c=CT[(c^b[i])&255]^(c>>>8);return(c^0xFFFFFFFF)>>>0}
/* Mengembalikan {nama: Uint8Array}; hanya berkas yang lolos filter yang didekompresi. */
function extract(u8,want){
 const r5=[0x52,0x61,0x72,0x21,0x1a,0x07,0x01,0x00];
 if(u8.length>=8&&r5.every((v,i)=>u8[i]===v))throw Error("Format RAR5 belum didukung; gunakan berkas ADK asli SAKTI / RAR v4 (Legacy) / ZIP / JSON");
 const sig=[0x52,0x61,0x72,0x21,0x1a,0x07,0x00];for(let i=0;i<7;i++)if(u8[i]!==sig[i])throw Error("Bukan arsip RAR (format 1.5–4.x)");
 const dv=new DataView(u8.buffer,u8.byteOffset,u8.byteLength);let p=7;const R={};
 while(p+7<=u8.length){const t=u8[p+2],fl=dv.getUint16(p+3,true),hs=dv.getUint16(p+5,true);
  if(t===0x74){
   if(fl&4)throw Error("Arsip RAR terenkripsi tidak didukung");
   if(fl&1||fl&2)throw Error("Arsip RAR multi-volume tidak didukung");
   if(fl&0x100)throw Error("Arsip RAR > 4 GB belum didukung");
   const ps=dv.getUint32(p+7,true),us=dv.getUint32(p+11,true),fc=dv.getUint32(p+16,true),uv=u8[p+24],mt=u8[p+25],ns=dv.getUint16(p+26,true);
   let name="";for(let i=0;i<ns;i++){const ch=u8[p+32+i];if(!ch)break;name+=String.fromCharCode(ch)}
   if(!want||want(name)){
    if((fl&0x10)&&mt!==0x30)throw Error("Arsip RAR solid terkompresi belum didukung ("+name+")");
    let d;
    if(mt===0x30)d=u8.subarray(p+hs,p+hs+ps);
    else if(uv===20)d=unpack20(u8,p+hs,ps,us);
    else throw Error("Versi kompresi RAR v"+(uv/10).toFixed(1)+" belum didukung ("+name+"). Gunakan berkas ADK asli SAKTI / RAR v4 Legacy / ZIP / JSON");
    if(crc32(d)!==fc)throw Error("CRC "+name+" tidak cocok — berkas rusak");R[name]=d}
   p+=hs+ps}
  else if(t===0x7b)break;else p+=hs+((fl&0x8000)?dv.getUint32(p+7,true):0)}
 return R}
return{extract,crc32}})();

/* ===== Ekstraktor ZIP (Store & Deflate via DecompressionStream) ===== */
const ZIP=(function(){
async function inflateRaw(bytes){
 if(typeof DecompressionStream==="undefined")throw Error("Browser tidak mendukung dekompresi ZIP (DecompressionStream)");
 const ds=new DecompressionStream("deflate-raw");
 const outPromise=new Response(ds.readable).arrayBuffer();
 const w=ds.writable.getWriter();await w.write(bytes);await w.close();
 return new Uint8Array(await outPromise);
}
async function extract(u8,want){
 const dv=new DataView(u8.buffer,u8.byteOffset,u8.byteLength);
 let eocd=-1;
 for(let i=Math.max(0,u8.length-65557);i<=u8.length-22;i++){
  if(dv.getUint32(i,true)===0x06054b50){eocd=i;break}
 }
 if(eocd<0)throw Error("Header akhir ZIP (EOCD) tidak ditemukan");
 const cdSize=dv.getUint32(eocd+12,true),cdOff=dv.getUint32(eocd+16,true),td=new TextDecoder("utf-8"),R={};
 let p=cdOff,end=cdOff+cdSize;
 while(p+46<=u8.length&&p<end){
  if(dv.getUint32(p,true)!==0x02014b50)break;
  const fl=dv.getUint16(p+8,true),mt=dv.getUint16(p+10,true),crc=dv.getUint32(p+16,true),cs=dv.getUint32(p+20,true);
  const nl=dv.getUint16(p+28,true),el=dv.getUint16(p+30,true),cl=dv.getUint16(p+32,true),lho=dv.getUint32(p+42,true);
  const name=td.decode(u8.subarray(p+46,p+46+nl));
  p+=46+nl+el+cl;
  if(name.endsWith("/")||(want&&!want(name)))continue;
  if(fl&1)throw Error("Arsip ZIP terenkripsi tidak didukung ("+name+")");
  if(dv.getUint32(lho,true)!==0x04034b50)throw Error("Header berkas ZIP rusak ("+name+")");
  const lnl=dv.getUint16(lho+26,true),lel=dv.getUint16(lho+28,true),start=lho+30+lnl+lel;
  const raw=u8.subarray(start,start+cs);
  let data;
  if(mt===0)data=raw;
  else if(mt===8)data=await inflateRaw(raw);
  else throw Error("Metode kompresi ZIP ("+mt+") belum didukung ("+name+")");
  if(RAR.crc32(data)!==crc)throw Error("CRC "+name+" tidak cocok — berkas ZIP rusak");
  R[name]=data;
 }
 return R;
}
return{extract}})();

/* ===== Parser ADK DIPA (RAR / ZIP → tabel XML VFP → objek ADK dashboard) ===== */
const ADKP=(function(){
const ux=s=>s.indexOf("&")<0?s:s.replace(/&(#x?[0-9a-f]+|amp|lt|gt|quot|apos);/gi,(m,e)=>{e=e.toLowerCase();return e==="amp"?"&":e==="lt"?"<":e==="gt"?">":e==="quot"?'"':e==="apos"?"'":String.fromCharCode(e[1]==="x"?parseInt(e.slice(2),16):+e.slice(1))});
const nn=x=>{const v=parseFloat(x);return isNaN(v)?0:v},cs=s=>String(s==null?"":s).replace(/\s+/g," ").trim();
function xrows(s){const i=s.indexOf("</xsd:schema>");if(i>=0)s=s.slice(i+13);const R=[],re=/<(c_\w+)>([\s\S]*?)<\/\1>/g,fr=/<(\w+)>([\s\S]*?)<\/\1>/g;let m;
 while((m=re.exec(s))){const o={};let f;fr.lastIndex=0;while((f=fr.exec(m[2])))o[f[1]]=ux(f[2]);R.push(o)}return R}
const vs=r=>{const p=[];for(let i=1;i<=4;i++){const v=nn(r["vol"+i]),s=r["sat"+i];if(v!==0)p.push(v+(s&&s.trim()?" "+s:""))}return cs(p.join(" x "))};
async function parse(u8,kind){
 const want=n=>/(?:^|[\\/])d_(item|akun|soutput|kmpnen|skmpnen|kpa|trktrm|pgj|pdpt|valas|ln)\d/i.test(n);
 const F=kind==="zip"?await ZIP.extract(u8,want):RAR.extract(u8,want),T={},td=new TextDecoder("utf-8");
 for(const n in F){const base=n.split(/[\\/]/).pop().toLowerCase(),m=base.match(/^d_([a-z]+)/);if(m)T[m[1]]=xrows(td.decode(F[n]))}
 if(!T.item||!T.item.length)throw Error("tabel d_item kosong atau tidak ditemukan di arsip");
 const kp=(T.kpa||[])[0]||{},kode=String(kp.kdsatker||T.item[0].kdsatker||"").trim();
 if(!kode)throw Error("kode satker tidak ditemukan di ADK");
 const k3=r=>r.kdgiat+"."+r.kdoutput+"."+r.kdsoutput;
 const akSd=new Map();(T.akun||[]).forEach(r=>{const b=cs(r.kdbeban);if(b)akSd.set(k3(r)+"."+r.kdkmpnen+"."+String(r.kdskmpnen).trim()+"."+r.kdakun,b)});
 const items=T.item.map(r=>[r.kdgiat,r.kdoutput,r.kdsoutput,r.kdkmpnen,String(r.kdskmpnen).trim(),r.kdakun,cs(r.nmitem),vs(r),nn(r.hargasat),nn(r.jumlah),nn(r.rphblokir)+nn(r.blokirphln)+nn(r.blokirrmp)+nn(r.blokirrkp),cs(r.kdbeban)||akSd.get(k3(r)+"."+r.kdkmpnen+"."+String(r.kdskmpnen).trim()+"."+r.kdakun)||""]);
 const rpd={"51":Array(12).fill(0),"52":Array(12).fill(0),"53":Array(12).fill(0),PNBP:Array(12).fill(0)};
 (T.trktrm||[]).forEach(r=>{const j=String(r.jnsbelanja).trim(),k=String(r.kdtrktrm).trim()==="1"?j:"PNBP";if(!rpd[k])return;for(let m=0;m<12;m++)rpd[k][m]+=nn(r["jml"+String(m+1).padStart(2,"0")])});
 const modeOf=new Map(),by=new Map();T.item.forEach(r=>{const k=k3(r);let o=by.get(k);if(!o){o={c:{},o:[]};by.set(k,o)}const s=cs(r.satkeg);if(s){if(!(s in o.c)){o.c[s]=0;o.o.push(s)}o.c[s]++}});
 by.forEach((o,k)=>{let b="",bc=0;o.o.forEach(s=>{if(o.c[s]>bc){bc=o.c[s];b=s}});modeOf.set(k,b)});
 const so={};(T.soutput||[]).forEach(r=>{so[k3(r)]=[cs(r.ursoutput),nn(r.volsout),modeOf.get(k3(r))||""]});
 const K={};(T.kmpnen||[]).forEach(r=>{K[k3(r)+"."+r.kdkmpnen]=cs(r.urkmpnen)});
 const SK={};(T.skmpnen||[]).forEach(r=>{SK[k3(r)+"."+r.kdkmpnen+"."+String(r.kdskmpnen).trim()]=cs(r.urskmpnen)});
 const bl=new Map();(T.akun||[]).forEach(r=>{const c=String(r.kdblokir||"").trim();if(!c)return;const k=c+"\u0001"+cs(r.uraiblokir);const o=bl.get(k);if(o)o[2]++;else bl.set(k,[c,cs(r.uraiblokir),1])});
 const pd=(T.pdpt||[]),pnbp={akun:pd[0]?String(pd[0].kdakun):"",tahun:0,p1:0,p2:0,p3:0};pd.forEach(r=>{pnbp.tahun+=nn(r.rphpdpt);pnbp.p1+=nn(r.rphpls1);pnbp.p2+=nn(r.rphpls2);pnbp.p3+=nn(r.rphpls3)});
 const gol={};let gp=0;(T.pgj||[]).forEach(r=>{const g=String(r.gol||"").trim().charAt(0)||"?",v=nn(r.gapok);(gol[g]=gol[g]||[0,0]);gol[g][0]++;gol[g][1]+=v;gp+=v});
 return{kode,thang:parseInt(kp.thang||T.item[0].thang)||0,kppn:String(T.item[0].kdkppn||""),
  kpa:{kpa:cs(kp.kpa),bendahara:cs(kp.bendahara),ppspm:cs(kp.ppspm),npwp:cs(kp.npwp),email:cs(kp.email)},
  rpd,so,K,SK,items,blokir:[...bl.values()],pnbp,pgj:{n:(T.pgj||[]).length,gol,gapok:gp},
  phln:{valas:(T.valas||[]).length,ln:(T.ln||[]).length,paguphln:T.item.reduce((a,r)=>a+nn(r.paguphln),0)}}}
return{parse}})();

;

/* ===== Pemetaan & Evaluasi Filter Lintas Dashboard <-> ADK (10 Dimensi Multi-Select) ===== */
const ADK_F=(function(){
let _k="",_maps=null;
const fHas=v=>v instanceof Set?v.size>0:!!v;
const fMatch=(v,val)=>v instanceof Set?(!v.size||v.has(val)):(!v||v===val);
const fFirst=v=>v instanceof Set?[...v][0]:v;
function spMaps(){
 const cur=(typeof RW!=="undefined"?RW.length:0)+"|"+(typeof X!=="undefined"?X.length:0)+"|"+(typeof meta!=="undefined"&&meta&&meta.ts||"");
 if(_maps&&_k===cur)return _maps;
 const m3=new Map(),m2=new Map(),m1=new Map(),pgRo=new Map(),pgKg=new Map();
 const add=(m,key,sd,p)=>{let s=m.get(key);if(!s){s=new Map();m.set(key,s)}s.set(sd,(s.get(sd)||0)+Number(p||0))};
 if(typeof X!=="undefined"&&Array.isArray(X)){
  for(const x of X){
   add(m3,x.code+"|"+x.so+"|"+x.ak,x.sd,x.p);
   add(m2,x.code+"|"+x.so,x.sd,x.p);
   add(m1,x.so,x.sd,x.p);
   if(x.pg){pgRo.set(x.so,x.pg);pgKg.set(x.kg,x.pg)}
  }
 }
 _k=cur;_maps={m3,m2,m1,pgRo,pgKg};
 return _maps;
}
function itemSd(code,it){
 const raw=String((it&&it[11])||"").trim();
 if(raw)return{sd:raw,weights:null,src:"adk"};
 const{m3,m2,m1}=spMaps(),ro=it[0]+"."+it[1]+"."+it[2],ak=String(it[5]||"");
 const sm=m3.get(code+"|"+ro+"|"+ak)||m2.get(code+"|"+ro)||m1.get(ro);
 if(!sm||!sm.size)return{sd:"",weights:null,src:"none"};
 if(sm.size===1)return{sd:sm.keys().next().value,weights:null,src:"sp2d"};
 let tot=0;sm.forEach(v=>{tot+=v});
 const w={};
 sm.forEach((v,sd)=>{w[sd]=tot>0?v/tot:(1/sm.size)});
 return{sd:"",weights:w,src:"multi"};
}
function sdCodeName(k){return(typeof M!=="undefined"&&M.SD&&M.SD[k])?M.SD[k][0]:k}
function sdLabel(code,it){
 const r=itemSd(code,it);
 if(r.sd)return sdCodeName(r.sd);
 if(r.weights)return Object.keys(r.weights).sort().map(sdCodeName).join("/");
 return "";
}
function itemDims(code,it,kw){
 const kg=String(it[0]||""),kro=kg+"."+it[1],ro=kro+"."+it[2],ak=String(it[5]||""),jb=ak.slice(0,2);
 const info=typeof M!=="undefined"&&M.SO?M.SO[ro]:null;
 const u=info?((kw?info[3]:info[2])||NT):NT;
 const kat=info&&info[5]?info[5]:NT;
 const{pgRo,pgKg}=spMaps();
 const pg=pgRo.get(ro)||pgKg.get(kg)||"";
 return{code,ro,ak,jb,pg,kg,kro,u,kat};
}
function passBase(it,f,kw,code){
 if(fHas(f.jb)&&!fMatch(f.jb,String(it[5]||"").slice(0,2)))return false;
 if(fHas(f.ak)&&!fMatch(f.ak,String(it[5]||"")))return false;
 if(fHas(f.kg)&&!fMatch(f.kg,String(it[0]||"")))return false;
 if(fHas(f.kro)&&!fMatch(f.kro,it[0]+"."+it[1]))return false;
 if(fHas(f.ro)&&!fMatch(f.ro,it[0]+"."+it[1]+"."+it[2]))return false;
 if(fHas(f.pg)){
  const{pgRo,pgKg}=spMaps(),ro=it[0]+"."+it[1]+"."+it[2];
  const pg=pgRo.get(ro)||pgKg.get(String(it[0]||""))||"";
  if(!fMatch(f.pg,pg))return false;
 }
 if(fHas(f.unit)||fHas(f.kat)){
  const ro=it[0]+"."+it[1]+"."+it[2],info=typeof M!=="undefined"&&M.SO?M.SO[ro]:null;
  const u=info?((kw?info[3]:info[2])||NT):NT;
  const kat=info&&info[5]?info[5]:NT;
  if(fHas(f.unit)&&!fMatch(f.unit,u))return false;
  if(fHas(f.kat)&&!fMatch(f.kat,kat))return false;
 }
 return true;
}
function sdMatchWeight(code,it,sdF){
 if(!fHas(sdF))return{w:1,multi:false,unmapped:false};
 const r=itemSd(code,it);
 if(r.sd)return{w:fMatch(sdF,r.sd)?1:0,multi:false,unmapped:false};
 if(r.weights){
  let w=0;
  if(sdF instanceof Set){sdF.forEach(s=>{w+=(r.weights[s]||0)})}
  else w=r.weights[sdF]||0;
  return{w,multi:w>0,unmapped:false};
 }
 return{w:0,multi:false,unmapped:true};
}
function filterItems(a,f){
 if(!a||!Array.isArray(a.items))return[];
 if(!f)f=(typeof st!=="undefined"&&st&&st.f)?st.f:{};
 const code=String(a.kode);
 if(fHas(f.sat)&&!fMatch(f.sat,code))return[];
 const any=fHas(f.unit)||fHas(f.jb)||fHas(f.sd)||fHas(f.kat)||fHas(f.ro)||fHas(f.ak)||fHas(f.pg)||fHas(f.kg)||fHas(f.kro);
 if(!any)return a.items;
 const kw=typeof satName==="function"&&String(satName(code)).startsWith("Kanwil");
 return a.items.filter(it=>passBase(it,f,kw,code)&&sdMatchWeight(code,it,f.sd).w>0);
}
function evalSat(a,f){
 if(!a||!Array.isArray(a.items))return{pagu:0,blk:0,ef:0,count:0,unmappedPagu:0,unmappedBlk:0,unmappedCnt:0,hasMulti:false};
 if(!f)f=(typeof st!=="undefined"&&st&&st.f)?st.f:{};
 const code=String(a.kode);
 if(fHas(f.sat)&&!fMatch(f.sat,code))return{pagu:0,blk:0,ef:0,count:0,unmappedPagu:0,unmappedBlk:0,unmappedCnt:0,hasMulti:false};
 const kw=typeof satName==="function"&&String(satName(code)).startsWith("Kanwil");
 let pagu=0,blk=0,count=0,unmappedPagu=0,unmappedBlk=0,unmappedCnt=0,hasMulti=false;
 for(const it of a.items){
  if(!passBase(it,f,kw,code))continue;
  const p=Number(it[9]||0),b=Number(it[10]||0);
  const sw=sdMatchWeight(code,it,f.sd);
  if(sw.unmapped){unmappedPagu+=p;unmappedBlk+=b;unmappedCnt++;continue}
  if(sw.w>0){pagu+=p*sw.w;blk+=b*sw.w;count++;if(sw.multi)hasMulti=true}
 }
 pagu=Math.round(pagu);blk=Math.round(blk);
 return{pagu,blk,ef:pagu-blk,count,unmappedPagu,unmappedBlk,unmappedCnt,hasMulti};
}
function summary(){
 const f=(typeof st!=="undefined"&&st&&st.f)?st.f:{};
 const F=typeof curF==="function"?curF():[];
 const sp2dPagu=(typeof window!=="undefined"&&window.dashActiveSummary)?window.dashActiveSummary.P:F.reduce((s,x)=>s+x.p,0);
 const sp2dSats=new Set(F.map(x=>String(x.code)));
 const hasSub=!!(fHas(f.unit)||fHas(f.jb)||fHas(f.sd)||fHas(f.kat)||fHas(f.ro)||fHas(f.ak)||fHas(f.pg)||fHas(f.kg)||fHas(f.kro));
 const evalMap={};
 if(typeof ADKS!=="undefined"&&ADKS){
  for(const k of Object.keys(ADKS))evalMap[k]=evalSat(ADKS[k],f);
 }
 let targetCodes;
 if(fHas(f.sat))targetCodes=(typeof SAT!=="undefined"?SAT:[]).map(s=>String(s[0])).filter(k=>fMatch(f.sat,k));
 else if(!hasSub)targetCodes=(typeof SAT!=="undefined"?SAT:[]).map(s=>String(s[0]));
 else targetCodes=(typeof SAT!=="undefined"?SAT:[]).map(s=>String(s[0])).filter(k=>sp2dSats.has(k)||(evalMap[k]&&evalMap[k].count>0));
 const loaded=targetCodes.filter(k=>typeof ADKS!=="undefined"&&ADKS[k]);
 const allCovered=targetCodes.length>0&&loaded.length===targetCodes.length;
 let adkPagu=0,adkBlk=0,unmappedPagu=0,unmappedBlk=0,unmappedCnt=0,hasMulti=false;
 for(const k of loaded){
  const ev=evalMap[k];if(!ev)continue;
  adkPagu+=ev.pagu;adkBlk+=ev.blk;
  unmappedPagu+=ev.unmappedPagu;unmappedBlk+=ev.unmappedBlk;unmappedCnt+=ev.unmappedCnt;
  if(ev.hasMulti)hasMulti=true;
 }
 const adkEf=adkPagu-adkBlk;
 const efMatch=allCovered&&Math.abs(adkEf-sp2dPagu)<1;
 const satF=fHas(f.sat);
 const covLbl=satF?(f.sat instanceof Set&&f.sat.size===1?(loaded.length?esc(satName(fFirst(f.sat))):"ADK satker belum diunggah"):`${loaded.length}/${targetCodes.length} satker ter-ADK`):(targetCodes.length?`${loaded.length}/${targetCodes.length} satker ter-ADK`:"tidak ada satker cocok filter");
 return{f,targetCodes,loaded,allCovered,adkPagu,adkBlk,adkEf,sp2dPagu,efMatch,covLbl,hasSub,unmappedPagu,unmappedBlk,unmappedCnt,hasMulti};
}
function groupBy(keyFn,f){
 if(!f)f=(typeof st!=="undefined"&&st&&st.f)?st.f:{};
 const out=new Map();
 const ensure=k=>{let o=out.get(k);if(!o){o={pt:0,bl:0,pe:0,sats:new Set(),bySd:new Map()};out.set(k,o)}return o};
 const addSd=(o,sd,p,b)=>{let s=o.bySd.get(sd);if(!s){s={pt:0,bl:0,pe:0};o.bySd.set(sd,s)}s.pt+=p;s.bl+=b;s.pe+=(p-b)};
 if(typeof ADKS==="undefined"||!ADKS)return out;
 for(const code of Object.keys(ADKS)){
  if(fHas(f.sat)&&!fMatch(f.sat,code))continue;
  const a=ADKS[code];if(!a||!Array.isArray(a.items))continue;
  const kw=typeof satName==="function"&&String(satName(code)).startsWith("Kanwil");
  for(const it of a.items){
   if(!passBase(it,f,kw,code))continue;
   const sw=sdMatchWeight(code,it,f.sd);
   if(sw.w<=0)continue;
   const d=itemDims(code,it,kw);
   const key=keyFn(d);
   const o=ensure(key);
   const p=Number(it[9]||0)*sw.w,b=Number(it[10]||0)*sw.w;
   o.pt+=p;o.bl+=b;o.pe+=(p-b);o.sats.add(code);
   const r=itemSd(code,it);
   if(r.sd){if(fMatch(f.sd,r.sd))addSd(o,r.sd,Number(it[9]||0),Number(it[10]||0))}
   else if(r.weights){
    for(const[sd,w]of Object.entries(r.weights)){
     if(w>0&&fMatch(f.sd,sd))addSd(o,sd,Number(it[9]||0)*w,Number(it[10]||0)*w);
    }
   }
  }
 }
 out.forEach(o=>{
  o.pt=Math.round(o.pt);o.bl=Math.round(o.bl);o.pe=o.pt-o.bl;
  o.bySd.forEach(s=>{s.pt=Math.round(s.pt);s.bl=Math.round(s.bl);s.pe=s.pt-s.bl});
 });
 return out;
}
function reportLine(){
 const s=summary();
 if(!s.loaded.length)return"";
 const cov=(s.f.sat instanceof Set&&s.f.sat.size===1)?satName(fFirst(s.f.sat)):(s.loaded.length+"/"+s.targetCodes.length+" satker");
 return`ADK DIPA (${cov}): Pagu DIPA ${cp(s.adkPagu)}, blokir ${cp(s.adkBlk)} (${pf(pc(s.adkBlk,s.adkPagu))}), pagu efektif ${cp(s.adkEf)}${s.allCovered?"":", cakupan parsial"}.`;
}
return{itemSd,sdCodeName,sdLabel,filterItems,evalSat,summary,groupBy,reportLine};
})();
window.adkItemSd=ADK_F.itemSd;
window.getAdkFilterSummary=ADK_F.summary;
window.getAdkGroupBy=ADK_F.groupBy;
window.getAdkReportLine=ADK_F.reportLine;

;

(function(){
const BL=["Jan","Feb","Mar","Apr","Mei","Jun","Jul","Agu","Sep","Okt","Nov","Des"];let A=null,ak="",tab="all",sk="",sd=-1,iq="",iro="",isd="";
const sum=a=>a.reduce((s,x)=>s+x,0),RP=n=>"Rp "+rp(n);
const roOf=i=>i[0]+"."+i[1]+"."+i[2];
const cur=()=>{const m=/(\d{2})-(\d{2})-(\d{4})/.exec(String(meta.ts||""));const mo=m?parseInt(m[2],10):NaN;return mo>=1&&mo<=12?mo:12};
const dash=()=>X.filter(x=>x.code===A.kode);
const tbl=(id,cols,rows,foot)=>{
  if(sk&&sk.t===id){const k=sk.k;rows=[...rows].sort((a,b)=>(typeof a[k]==="string"?a[k].localeCompare(b[k]):(a[k]-b[k]))*sd)}
  const ths=cols.map((c,i)=>`<th data-sk="${id}:${i}" class="${c[2]?"n":""}">${c[0]}${sk&&sk.t===id&&sk.k===i?(sd<0?" ▼":" ▲"):""}</th>`).join("");
  const body=rows.map(r=>"<tr>"+cols.map((c,i)=>`<td class="${(c[2]?"n":"")+(c[3]?" "+c[3]:"")}">${c[1](r[i],r)}</td>`).join("")+"</tr>").join("")||'<tr><td colspan="'+cols.length+'">Tidak ada data.</td></tr>';
  const tf=foot?`<tfoot><tr>${foot.map((f,i)=>`<td class="${cols[i]&&cols[i][2]?"n":""}">${f}</td>`).join("")}</tr></tfoot>`:"";
  return `<div class="tw adk-tw"><table class="at"><thead><tr>${ths}</tr></thead><tbody>${body}</tbody>${tf}</table></div>`;
};
const kp=(l,v,s)=>`<div><span class="sub">${l}</span><b>${v}</b>${s?`<span class="sub">${s}</span>`:""}</div>`;

function vRpd(){const m=cur(),D=dash(),tot=Array(12).fill(0);["51","52","53"].forEach(j=>(A.rpd[j]||[]).forEach((v,i)=>tot[i]+=v));
 const cum=[];tot.reduce((s,v,i)=>(cum[i]=s+v),0);const totAll=sum(tot),sp2dR=sum(D.map(x=>x.r));
 const monSum=ADK_MON.summary(A.kode),monMeta=ADK_MON.meta();
 const hasMon=!!monSum,effM=hasMon?(monSum.lastIdx+1):m;
 const rk=cum[effM-1],R=hasMon?monSum.total:sp2dR,dv=pc(R,rk)-100;
 const jr=["51","52","53"].map(j=>{const rj=sum(D.filter(x=>x.ak.slice(0,2)===j).map(x=>x.r)),rj0=sum((A.rpd[j]||[]).slice(0,m));return[{"51":"Belanja Pegawai","52":"Belanja Barang","53":"Belanja Modal"}[j],rj0,rj,rj-rj0,pc(rj,rj0)]});
 const jTotRpd=sum(jr.map(r=>r[1])),jTotReal=sum(jr.map(r=>r[2]));
 const mx=Math.max(1,...tot),mxIdx=tot.indexOf(Math.max(...tot));
 const capRpd=pc(R,rk),realP=Math.min(100,pc(R,totAll)),planP=Math.min(100,pc(rk,totAll));
 const vsCls=capRpd>=95?"ok":capRpd>=80?"mid":"low",gap=R-rk;
 const monSrcLbl=hasMon?((monMeta&&monMeta.src)||"Realisasi per Bulan"):("SP2D "+esc(String(meta.ts).slice(0,10)));
 const vsBox=`<div class="adk-vs-card">
  <div class="adk-vs-head">
    <span><b>Pencapaian Realisasi vs Target RPD s.d. ${BL[effM-1]}</b> (${pf(capRpd)} dari target RPD${hasMon?" · Realisasi per Bulan":""})</span>
    <span class="st-pill ${capRpd>=95?"ok":capRpd>=80?"pri":"warn"}">${gap>=0?"Surplus +":"Deviasi −"}${RP(Math.abs(gap))}</span>
  </div>
  <div class="adk-vs-track" title="Realisasi: ${RP(R)} (${pf(pc(R,totAll))} dari total DIPA) | Target RPD s.d. ${BL[effM-1]}: ${RP(rk)} (${pf(pc(rk,totAll))} dari total DIPA)">
    <div class="adk-vs-plan" style="width:${planP}%"></div>
    <div class="adk-vs-real ${vsCls}" style="width:${realP}%"></div>
  </div>
  <div class="adk-vs-leg">
    <span><span class="adk-vs-leg-it"><i class="adk-dot" style="background:${capRpd>=95?"#059669":capRpd>=80?"#0284c7":"#e11d48"}"></i> Realisasi aktual${hasMon?" (Jan–"+BL[effM-1]+")":""}: <b>${RP(R)}</b> (${pf(pc(R,totAll))} DIPA)</span> · <span class="adk-vs-leg-it"><i class="adk-dot" style="background:rgba(99,102,241,.35);border:1px dashed #4f46e5"></i> Target RPD s.d. ${BL[effM-1]}: <b>${RP(rk)}</b> (${pf(pc(rk,totAll))} DIPA)</span></span>
    <span>Skala penuh batang = Total RPD 1 tahun (${RP(totAll)})</span>
  </div>
 </div>`;

 const barCell=(pct,r)=>{
  const idx=r[r.length-1],isCur=idx===effM-1,isPk=r[1]===mx&&tot[mxIdx]>0,isFut=idx>=effM;
  const w=Math.max(tot[idx]>0?3:0,Math.round(r[1]/mx*100));
  const tip=`${r[0]}: ${RP(r[1])} (${pf(pct)} dari total RPD setahun · Kumulatif ${pf(r[3])})`;
  const tag=isCur?'<span class="adk-mtag cur">Posisi data</span>':isPk?'<span class="adk-mtag pk">Puncak</span>':isFut?'<span class="adk-mtag fut">Sisa TA</span>':"";
  return `<div class="adk-gcell" title="${tip}"><span class="adk-track"><span class="bb${isCur?" o":isFut?" fut":""}" style="width:${w}%"></span></span><b class="adk-gpct">${pf(pct)}</b>${tag}</div>`;
 };

 let mainTbl="",noteMsg="";
 if(hasMon){
  const mRows=tot.map((v,i)=>{
   const rb=monSum.arr[i],rcum=monSum.cum[i];
   const vsPct=rcum!=null?pc(rcum,cum[i]):null,vsGap=rcum!=null?(rcum-cum[i]):null;
   return[BL[i],v,cum[i],pc(cum[i],totAll),rb,rcum,[vsPct,vsGap,rcum,cum[i]],pc(v,totAll),i];
  });
  const rbCell=(v,r)=>v==null?`<span class="adk-na" title="Belum ada realisasi pada bulan ${r[0]}">–</span>`:`<span title="Realisasi bulan ${r[0]}: ${RP(v)}${r[1]>0?" ("+pf(pc(v,r[1]))+" thd RPD bulanan)":""}">${RP(v)}</span>`;
  const rcCell=(v,r)=>v==null?`<span class="adk-na">–</span>`:`<b title="Kumulatif Jan s.d. ${r[0]}">${RP(v)}</b>`;
  const vsMonCell=([pct,gp,rc,rk0])=>{
   if(pct==null)return `<span class="adk-na">–</span>`;
   const cls=gp<0?"wa":"ok";
   return `<span title="Realisasi kumulatif ${RP(rc)} vs RPD kumulatif ${RP(rk0)}"><b class="${gp<0?"wa":""}">${pf(pct)}</b> <span class="adk-vs-d ${cls}">(${gp>=0?"+":"−"}${RP(Math.abs(gp))})</span></span>`;
  };
  const vsFoot=`<span class="${gap<0?"wa":""}">${pf(capRpd)}</span> <span class="adk-vs-d ${gap<0?"wa":"ok"}">(${gap>=0?"+":"−"}${RP(Math.abs(gap))})</span>`;
  mainTbl=tbl("rpd",[["Bulan",(v,r)=>r[8]===effM-1?`<b>${v}</b>`:v],["RPD bulanan",v=>RP(v),1],["RPD kumulatif",v=>RP(v),1],["Kumulatif (%)",v=>pf(v),1],["Real. bulanan",rbCell,1],["Real. kumulatif",rcCell,1],["Realisasi vs RPD",vsMonCell,1],["Porsi RPD Bulanan",barCell]],mRows,["Total (12 bulan)",RP(totAll),RP(cum[11]||0),totAll?"100,00%":"–",RP(R),RP(R),vsFoot,tot[mxIdx]>0?`100,00% · Puncak ${BL[mxIdx]} (${pf(pc(mx,totAll))})`:""]);
  noteMsg=`<div class="nt"><b>Sumber aktif:</b> Data <b>Realisasi per Bulan</b> (“${esc(monSrcLbl)}”) menampilkan realisasi bulan berjalan &amp; akumulasi s.d. <b>${BL[effM-1]}</b> untuk dibandingkan dengan target RPD kumulatif.</div>`;
 }else{
  const naTip=`Unggah berkas lewat tombol Upload Realisasi per Bulan untuk rincian Jan–Des (saat ini SP2D hanya memuat kumulatif s.d. ${BL[m-1]})`;
  const mRows=tot.map((v,i)=>[BL[i],v,cum[i],pc(cum[i],totAll),i===m-1?R:null,i===m-1?capRpd:null,pc(v,totAll),i]);
  const realCell=(v)=>v===null?`<span class="adk-na" title="${naTip}">–</span>`:`<b title="Realisasi kumulatif s.d. ${BL[m-1]}">${RP(v)}</b>`;
  const vsCell=(v)=>{
   if(v===null)return `<span class="adk-na" title="${naTip}">–</span>`;
   const cls=gap<0?"wa":"ok";
   return `<span title="Realisasi ${RP(R)} vs RPD kumulatif s.d. ${BL[m-1]} (${RP(rk)})"><b class="${gap<0?"wa":""}">${pf(v)}</b> <span class="adk-vs-d ${cls}">(${gap>=0?"+":"−"}${RP(Math.abs(gap))})</span></span>`;
  };
  const vsFoot=`<span class="${gap<0?"wa":""}">${pf(capRpd)}</span> <span class="adk-vs-d ${gap<0?"wa":"ok"}">(${gap>=0?"+":"−"}${RP(Math.abs(gap))})</span>`;
  mainTbl=tbl("rpd",[["Bulan",(v,r)=>r[7]===m-1?`<b>${v}</b>`:v],["RPD bulanan",v=>RP(v),1],["RPD kumulatif",v=>RP(v),1],["Kumulatif (%)",v=>pf(v),1],["Realisasi",realCell,1],["Realisasi vs RPD",vsCell,1],["Porsi RPD Bulanan",barCell]],mRows,["Total (12 bulan)",RP(totAll),RP(cum[11]||0),totAll?"100,00%":"–",RP(R),vsFoot,tot[mxIdx]>0?`100,00% · Puncak ${BL[mxIdx]} (${pf(pc(mx,totAll))})`:""]);
  noteMsg=`<div class="nt"><b>Cara membaca grafik:</b> panjang batang membandingkan RPD antarbulan (skala penuh = <b>${BL[mxIdx]}</b>: ${RP(mx)}). Unggah berkas melalui tombol <b>Upload Realisasi per Bulan</b> di atas untuk mengisi realisasi Jan–Des per bulan.</div>`;
 }
 return `<div class="ak">${kp("Total RPD (Hal. III DIPA)",RP(totAll),"belanja, ADK "+A.kode)}${kp("RPD kumulatif s.d. "+BL[effM-1],RP(rk),pf(pc(rk,totAll))+" dari total")}${kp("Realisasi kumulatif s.d. "+BL[effM-1],RP(R),hasMon?"Realisasi per Bulan":("SP2D "+esc(String(meta.ts).slice(0,10))))}${kp("Deviasi vs RPD",`<span class="${dv<-10?"wa":""}">${dv>=0?"+":""}${pf(dv)}</span>`,dv<0?"di bawah rencana":"di atas rencana")}</div>`
 +vsBox
 +mainTbl
 +noteMsg
 +`<div class="ch" style="margin-top:14px"><h2 style="font-size:14px">Per jenis belanja (s.d. ${BL[m-1]} · sumber SP2D)</h2></div>`
 +tbl("rpdj",[["Jenis",v=>v],["RPD kumulatif",v=>RP(v),1],["Realisasi",v=>RP(v),1],["Selisih",v=>`<span class="${v<0?"wa":""}">${RP(v)}</span>`,1],["% thd RPD",v=>pf(v),1]],jr,["Total",RP(jTotRpd),RP(jTotReal),`<span class="${jTotReal-jTotRpd<0?"wa":""}">${RP(jTotReal-jTotRpd)}</span>`,pf(pc(jTotReal,jTotRpd))])}

function vOut(){const g=new Map();dash().forEach(x=>{const o=g.get(x.so)||{p:0,r:0};o.p+=x.p;o.r+=x.r;g.set(x.so,o)});
 const rows=[...g].map(([k,o])=>{const s=A.so[k]||["(tidak ada di ADK)",0,""];return[k,s[0],s[1],s[2],o.p,o.r,pc(o.r,o.p)]});
 const tp=sum(rows.map(r=>r[4])),tr=sum(rows.map(r=>r[5]));
 return `<div class="nt">Target fisik dari ADK (d_soutput) disandingkan dengan serapan keuangan dashboard. Serapan &lt; 50% atau &gt; 100% ditandai.</div>`
 +tbl("out",[["RO",v=>v,0,"col-code"],["Uraian",v=>esc(v),0,"col-wrap"],["Target",v=>v?rp(v):"–",1],["Sat.",v=>esc(v||""),0,"col-sm"],["Pagu",v=>rp(v),1],["Realisasi",v=>rp(v),1],["% Keu.",v=>`<span class="${v<50||v>100?"wa":""}">${pf(v)}</span>`,1]],rows,[`Total (${rows.length} RO)`,"","","",rp(tp),rp(tr),pf(pc(tr,tp))])}

function vBlk(){const aw=sum(A.items.map(i=>i[9])),bl=sum(A.items.map(i=>i[10])),D=dash(),dp=sum(D.map(x=>x.p)),bm=new Map();
 A.items.forEach(i=>{const k=roOf(i),o=bm.get(k)||{a:0,b:0};o.a+=i[9];o.b+=i[10];bm.set(k,o)});const dm=new Map();D.forEach(x=>dm.set(x.so,(dm.get(x.so)||0)+x.p));
 const rows=[...bm].map(([k,o])=>{const d=dm.get(k)||0;return[k,o.a,d,o.a-d,o.b,Math.round(o.a-d-o.b)]}).filter(r=>r[3]||r[4]);
 const s1=sum(rows.map(r=>r[1])),s2=sum(rows.map(r=>r[2])),s3=sum(rows.map(r=>r[3])),s4=sum(rows.map(r=>r[4])),s5=sum(rows.map(r=>r[5]));
 return `<div class="ak">${kp("Pagu awal (ADK)",RP(aw))}${kp("Pagu terblokir (*)",`<span class="wa">${RP(bl)}</span>`,pf(pc(bl,aw))+" dari pagu")}${kp("Pagu efektif",RP(aw-bl))}${kp("Pagu di dashboard",RP(dp),Math.abs(aw-dp-bl)<1?"= pagu awal − blokir ✓":"selisih tidak sama dengan blokir")}</div>`
 +`<div class="nt">Alasan blokir (d_akun): ${A.blokir.map(b=>esc(b[1])+" ("+b[2]+" akun)").join("; ")||"tidak ada"}. Selisih pagu per RO yang tidak sama dengan blokir (kolom “Tak terjelaskan”) perlu ditelaah.</div>`
 +tbl("blk",[["RO",v=>v,0,"col-code"],["Pagu ADK",v=>rp(v),1],["Pagu dashboard",v=>rp(v),1],["Selisih",v=>rp(v),1],["Terblokir",v=>rp(v),1],["Tak terjelaskan",v=>`<span class="${v?"wa":""}">${rp(v)}</span>`,1]],rows,[`Total (${rows.length} RO)`,rp(s1),rp(s2),rp(s3),rp(s4),`<span class="${s5?"wa":""}">${rp(s5)}</span>`])
 +(()=>{const plnIt=A.items.filter(i=>ADK_F.itemSd(A.kode,i).sd==="B"),plnTot=sum(plnIt.map(i=>Number(i[9]||0))),phTot=A.phln.paguphln||plnTot;return phTot>0?`<div class="nt">PHLN/PLN: ADK ini memuat pagu PLN/PHLN sebesar <b>${RP(phTot)}</b> (${plnIt.length?plnIt.length+" item berkode B · ":""}${A.phln.valas} baris d_valas, ${A.phln.ln} baris d_ln).</div>`:`<div class="nt">PHLN/valas: ADK ini memuat ${A.phln.valas} baris d_valas, ${A.phln.ln} baris d_ln, dan pagu PHLN Rp ${rp(A.phln.paguphln)}, sehingga tidak ada pinjaman luar negeri yang dapat dipantau.</div>`})()}

function vPn(){const p=A.pnbp,r=A.rpd.PNBP||Array(12).fill(0);
 return `<div class="ak">${kp("Target PNBP "+p.akun,RP(p.tahun),"≈ "+RP(p.tahun/12)+"/bulan")}${kp("Proyeksi tahun+1",RP(p.p1))}${kp("Proyeksi tahun+2",RP(p.p2))}${kp("Proyeksi tahun+3",RP(p.p3))}</div>`
 +tbl("pn",[["Bulan",v=>v],["Target",v=>RP(v),1]],r.map((v,i)=>[BL[i],v]),["Total (12 bulan)",RP(sum(r))])
 +`<div class="nt">Realisasi penerimaan PNBP tidak ada di dashboard maupun ADK; panel ini baru menampilkan target.</div>`}

function vPg(){const k=A.kpa,pg=A.pgj,b51=sum(A.items.filter(i=>i[5].slice(0,2)==="51").map(i=>i[9])),tot=sum(A.items.map(i=>i[9]));
 const rows=Object.entries(pg.gol).map(([g,v])=>[g,v[0],v[1]]);
 return `<div class="ak">${kp("KPA",esc(k.kpa))}${kp("Bendahara",esc(k.bendahara))}${kp("PPSPM",esc(k.ppspm))}${kp("KPPN / NPWP",esc(A.kppn)+" / "+esc(k.npwp))}</div><div class="ak">${kp("Jumlah pegawai",pg.n)}${kp("Gaji pokok/bulan",RP(pg.gapok))}${kp("Belanja pegawai (51)",RP(b51),pf(pc(b51,tot))+" dari pagu")}</div>`
 +tbl("pg",[["Golongan",v=>"Gol. "+v],["Pegawai",v=>v,1],["Gaji pokok/bulan",v=>RP(v),1]],rows,["Total",pg.n,RP(pg.gapok)])
 +`<div class="nt">Hanya agregat yang disimpan; NIP dan nama pegawai tidak dimuat. Tunjangan tidak termasuk estimasi.</div>`}

function vIt(){const ros=[...new Set(A.items.map(roOf))].sort(),q=iq.toLowerCase();
 const sdSet=new Set();A.items.forEach(i=>{const r=ADK_F.itemSd(A.kode,i);if(r.sd)sdSet.add(r.sd);else if(r.weights)Object.keys(r.weights).forEach(k=>sdSet.add(k))});
 const sds=[...sdSet].sort();
 let L=A.items.filter(i=>{
  if(iro&&roOf(i)!==iro)return false;
  if(isd){const r=ADK_F.itemSd(A.kode,i);if(!(r.sd===isd||(r.weights&&r.weights[isd])))return false}
  if(q){const sdl=ADK_F.sdLabel(A.kode,i);if(!(i[6]+i[5]+i[7]+sdl).toLowerCase().includes(q))return false}
  return true;
 });const n=L.length;
 const totJ=sum(L.map(i=>i[9])),totB=sum(L.map(i=>i[10]));
 const rows=L.slice(0,150).map(i=>[roOf(i),(A.K[i[0]+"."+i[1]+"."+i[2]+"."+i[3]]||i[3]),(A.SK[i[0]+"."+i[1]+"."+i[2]+"."+i[3]+"."+i[4]]||i[4]),i[5],ADK_F.sdLabel(A.kode,i)||"–",i[6],i[7],i[8],i[9],i[10]]);
 const sdOpts=`<option value="">Semua Sumber Dana</option>`+sds.map(k=>`<option value="${esc(k)}"${k===isd?" selected":""}>${esc(ADK_F.sdCodeName(k))}${typeof M!=="undefined"&&M.SD&&M.SD[k]?" · "+esc(M.SD[k][1]):""}</option>`).join("");
 return `<div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:8px"><input id="adk-q" type="search" placeholder="Cari item / akun…" value="${esc(iq)}" style="max-width:280px"><select id="adk-ro" style="max-width:200px"><option value="">Semua RO</option>${ros.map(r=>`<option${r===iro?" selected":""}>${r}</option>`).join("")}</select><select id="adk-sd" style="max-width:200px">${sdOpts}</select></div><div class="nt">${nf.format(n)} item${n>150?" (menampilkan 150 pertama, persempit pencarian)":""} · Jumlah: <b>${RP(totJ)}</b> · Blokir: <b class="${totB?"wa":""}">${RP(totB)}</b></div>`
 +tbl("it",[["RO",v=>v,0,"col-code"],["Komponen",v=>esc(v),0,"col-sm"],["Subkomp.",v=>esc(v),0,"col-sm"],["Akun",v=>v,0,"col-code"],["SD",v=>`<span class="st-pill ${v==="PLN"?"pri":v==="PNBP"?"warn":v==="RM"?"ok":"mut"}">${esc(v)}</span>`,0,"col-sm"],["Item",v=>esc(v),0,"col-wrap"],["Volume",v=>esc(v),0,"col-sm"],["Harga sat.",v=>rp(v),1],["Jumlah",v=>rp(v),1],["Blokir",v=>v?`<span class="wa">${rp(v)}</span>`:"–",1]],rows)}

function vAll(){const m=cur(),monM=ADK_MON.maxMonth(),effM=monM||m,rows=SATL().map(([k,n])=>{const a=ADKS[k],d=X.filter(x=>x.code===k),dp=sum(d.map(x=>x.p)),spR=sum(d.map(x=>x.r)),ms=ADK_MON.summary(k),R=ms?ms.total:spR;
 if(!a)return[k,n,0,0,0,dp,0,R,0,"",!!ms];
 const mRef=ms?(ms.lastIdx+1):effM;
 const t=sum(a.items.map(i=>i[9])),b=sum(a.items.map(i=>i[10])),rc=sum(["51","52","53"].map(j=>sum((a.rpd[j]||[]).slice(0,mRef))));
 return[k,n,1,t,b,dp,rc,R,pc(R,rc),(a._up&&a._up.at)||"",!!ms]});
 const n1=rows.filter(r=>r[2]).length,nMon=rows.filter(r=>r[10]).length,totAdk=sum(rows.map(r=>r[3])),totBlk=sum(rows.map(r=>r[4])),totDp=sum(rows.map(r=>r[5])),totRc=sum(rows.map(r=>r[6])),totR=sum(rows.map(r=>r[7]));
 const rLbl=monM?`Realisasi s.d. ${BL[effM-1]}`:"Realisasi";
 return `<div class="ak">${kp("ADK terunggah",n1+" / "+rows.length+" satker",rows.length-n1?(rows.length-n1)+" satker belum ada ADK":"lengkap ✓")}${kp("Total pagu ADK",RP(totAdk))}${kp("Total pagu terblokir",`<span class="wa">${RP(totBlk)}</span>`)}${kp("Total pagu dashboard",RP(totDp))}</div>`
 +tbl("all",[["Kode",v=>v,0,"col-code"],["Satuan kerja",(v,r)=>`<a class="pk" data-pick="${r[0]}">${esc(v)}</a>`,0,"col-sm"],["ADK",v=>v?'<span class="st-pill ok">✓ ada</span>':'<span class="st-pill mut">belum</span>'],["Pagu ADK",(v,r)=>r[2]?rp(v):"–",1],["Blokir",(v,r)=>r[2]&&v?`<span class="wa">${rp(v)}</span>`:"–",1],["Pagu dashboard",v=>rp(v),1],["RPD s.d. "+BL[effM-1],(v,r)=>r[2]?rp(v):"–",1],[rLbl,(v,r)=>`<span title="${r[10]?"Sumber: Realisasi per Bulan":"Sumber: SP2D dashboard"}">${rp(v)}</span>`,1],["% thd RPD",(v,r)=>r[2]?`<span class="${v<90?"wa":""}">${pf(v)}</span>`:"–",1],["Diunggah",v=>esc(v||"–"),0,"col-sm"]],rows,[`Total (${rows.length})`,"",`${n1}/${rows.length}`,rp(totAdk),rp(totBlk),rp(totDp),totRc?rp(totRc):"–",rp(totR),totRc?pf(pc(totR,totRc)):"–",""])
 +`<div class="nt">Klik nama satker untuk membuka analisis rinci. RPD s.d. bulan = RPD kumulatif belanja 51+52+53 hingga ${BL[effM-1]}${nMon?` (${nMon} satker memakai data <b>Realisasi per Bulan</b>)`:""}.</div>`}

const V={all:vAll,rpd:vRpd,out:vOut,blk:vBlk,pn:vPn,pg:vPg,it:vIt};
const SATL=()=>SAT.map(s=>[String(s[0]),s[1]]);let amsg="";

function filterAdkItems(a){return ADK_F.filterItems(a)}

function updateAdkNavBadge(){
  const nb=$("#nb-adk");if(!nb)return;
  const tot=SAT.length,n=SAT.filter(s=>ADKS[String(s[0])]).length;
  nb.hidden=!tot;
  nb.textContent=n>=tot?`${n}/${tot} ✓`:`${n}/${tot}`;
  nb.className="nb "+(n>=tot?"nb-info":"nb-warn");
}

function adkKpis(){
 updateAdkNavBadge();
 if(typeof window.renderV2Summary==="function"){window.renderV2Summary();return}
 const e=$("#kp-adk");if(!e)return;
}

function resetAdkFilter(){
  ak="";tab="all";sk="";sd=-1;iq="";iro="";isd="";amsg="";
  if(typeof window.resetAllFilters==="function"){window.resetAllFilters();return}
  adkRender();adkKpis();if(typeof render==="function")render();
}

function adkTop(){const e=$("#adk-top");if(!e)return;
 const covPill=$("#adk-cov-pill");
 if(covPill){const nAdk=SAT.filter(s=>ADKS[String(s[0])]).length;covPill.textContent=`${nAdk}/${SAT.length} ADK`}
 const mm=ADK_MON.meta();
 const mmBadge=mm?`<span class="adk-mon-pill" title="Berkas aktif: ${esc(mm.src)} (${nf.format(mm.count)} satker · ${esc(mm.ts)})">${mm.maxMonth?`Realisasi s.d. ${BL[mm.maxMonth-1]}`:"Realisasi per Bulan siap"}</span>`:"";
 const satOpts=`<option value=""${!ak?" selected":""}>Semua Satker (${SAT.length} satuan kerja)</option>`+SATL().map(([k,n])=>`<option value="${k}"${k===ak?" selected":""}>${ADKS[k]?"✓":"○"} ${k} · ${esc(n)}</option>`).join("");
 const icUp='<svg class="ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>';
 const icMon='<svg class="ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>';
 const icRst='<svg class="ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="1 4 1 10 7 10"/><path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"/></svg>';
 e.innerHTML=`<div class="adk-top-left"><select id="adk-sat" aria-label="Pilih Satuan Kerja ADK">${satOpts}</select>${mmBadge}${amsg?`<span class="adk-st">${esc(amsg)}</span>`:""}</div><div class="adk-actions"><button class="btn sm btn-fisik-soft" id="adk-up" type="button" title="Unggah ADK SatuDJA (.s26xx / .zip / .json, bisa 25 berkas sekaligus)">${icUp}<span>ADK SatuDJA</span></button><button class="btn sm btn-mon-soft" id="adk-mon-up" type="button" title="Unggah Realisasi per Bulan Jan–Des (.xlsx / .xls / .csv sesuai format lampiran)">${icMon}<span>Upload Realisasi per Bulan</span></button><button class="btn sm btn-reset-soft" id="adk-reset" type="button" title="Reset pilihan satker &amp; filter ADK">${icRst}<span>Reset Filter</span></button></div>`;
 const up=$("#adk-up");if(up)up.onclick=()=>{const fi=$("#adk-fi");if(fi)fi.click()};
 const mup=$("#adk-mon-up");if(mup)mup.onclick=()=>{const mfi=$("#adk-mon-fi");if(mfi)mfi.click()};
 const rst=$("#adk-reset");if(rst)rst.onclick=resetAdkFilter;
}

window.adkRender=function(){const e=$("#adk-b"),vw=e&&e.closest(".view");if(!e||!vw||vw.hidden)return;
 if(tab!=="all"&&!ak){const f=SATL().find(s=>ADKS[s[0]]);ak=f?f[0]:(SATL()[0]||[""])[0]}
 A=ak?(ADKS[ak]||null):null;adkTop();
 document.querySelectorAll("#adk [data-at]").forEach(b=>b.classList.toggle("on",b.dataset.at===tab));
 try{e.innerHTML=(tab!=="all"&&!A)?'<div class="nt wa">Belum ada ADK untuk satker ini. Unggah melalui tombol di atas.</div>':V[tab]()}catch(x){e.innerHTML='<div class="nt wa">Gagal menampilkan panel: '+esc(x&&x.message||x||"")+"</div>"}};

const adkEl=$("#adk");
if(adkEl){
 adkEl.addEventListener("change",e=>{if(e.target.id==="adk-sat"){ak=e.target.value;sk="";iq="";iro="";isd="";if(!ak)tab="all";else if(tab==="all")tab="rpd";adkRender()}else if(e.target.id==="adk-ro"){iro=e.target.value;adkRender()}else if(e.target.id==="adk-sd"){isd=e.target.value;adkRender()}});
 adkEl.addEventListener("click",e=>{
  const p=e.target.closest("[data-pick]");if(p){ak=p.dataset.pick;tab="rpd";sk="";adkRender();return}
  const h=e.target.closest("[data-sk]");if(h){const[t,k]=h.dataset.sk.split(":");sd=sk&&sk.t===t&&sk.k==+k?-sd:-1;sk={t,k:+k};adkRender()}
 });
 adkEl.addEventListener("input",e=>{
  if(e.target.id==="adk-q"){
   iq=e.target.value;clearTimeout(window._aq);
   window._aq=setTimeout(()=>{
    adkRender();
    if(tab!=="it")return;
    const i=$("#adk-q");
    if(i&&document.body.contains(i)){i.focus();if(typeof i.setSelectionRange==="function")i.setSelectionRange(iq.length,iq.length)}
   },150);
  }
 });
}

/* ===== Unggah ADK banyak satker (RAR / ZIP / JSON) + Batch Chunking ===== */
const REQ=["kode","rpd","so","items","kpa","pnbp","pgj","blokir","phln","K","SK"],LSA="dsb_adk_v1";
function chk(o){if(!o||typeof o!=="object")throw Error("isi berkas bukan objek ADK");const m=REQ.filter(k=>o[k]==null);if(m.length)throw Error("field tidak lengkap ("+m.join(", ")+")");o.kode=String(o.kode);
 if(!SAT.some(s=>String(s[0])===o.kode))throw Error("kode satker "+o.kode+" tidak termasuk 25 satker dashboard");if(!Array.isArray(o.items)||!o.items.length)throw Error("tidak ada item belanja");return o}

async function parseAdkBytes(u8,fname,depth){
 if(u8.length>=4&&u8[0]===0x52&&u8[1]===0x61&&u8[2]===0x72&&u8[3]===0x21)return[chk(await ADKP.parse(u8,"rar"))];
 if(u8.length>=4&&u8[0]===0x50&&u8[1]===0x4b&&u8[2]===0x03&&u8[3]===0x04){
  const ent=await ZIP.extract(u8),names=Object.keys(ent);
  if(names.some(n=>/(?:^|[\\/])d_item\d/i.test(n)))return[chk(await ADKP.parse(u8,"zip"))];
  if(depth<1){
   const inner=names.filter(n=>/\.(?:s\d{2,}|rar|zip|json)$/i.test(n));
   if(inner.length){
    const res=[];
    for(let idx=0;idx<inner.length;idx++){
     if(inner.length>3){setSync(true,`Membaca berkas ADK ${idx+1}/${inner.length}: ${inner[idx].split(/[\\/]/).pop()}…`);await new Promise(r=>setTimeout(r,0))}
     res.push(...await parseAdkBytes(ent[inner[idx]],inner[idx],depth+1));
    }
    return res;
   }
  }
  throw Error("arsip ZIP tidak berisi XML ADK atau berkas .s26xx");
 }
 if(String(fname||"").toLowerCase().endsWith(".json")){const j=JSON.parse(new TextDecoder().decode(u8));return(j.kode?[j]:Object.values(j)).map(chk)}
 throw Error("format berkas tidak dikenali (harus ADK RAR .s26xx, ZIP, atau JSON)");
}
async function readAdk(f){return parseAdkBytes(new Uint8Array(await f.arrayBuffer()),f.name,0)}

function saveAdkLocal(){
 try{localStorage.setItem(LSA,JSON.stringify(ADKS));return true}catch(e){return false}
}

function syncAdk(list){
 if(!isGAS||!list.length)return;
 const runChunks=tok=>{
  const CHUNK=4,batches=[];
  for(let i=0;i<list.length;i+=CHUNK)batches.push(list.slice(i,i+CHUNK));
  let idx=0,savedTotal=0,lastTotal=Object.keys(ADKS).length;
  const next=()=>{
   if(idx>=batches.length){
    setSync(false);
    toast(`☁ ${savedTotal} ADK tersimpan ke Google Drive (${lastTotal} satker).`);
    return;
   }
   const b=batches[idx];
   setSync(true,`Menyimpan ADK batch ${idx+1}/${batches.length} ke Google Drive…`);
   GAS_BRIDGE.run()
    .withSuccessHandler(r=>{
     if(r&&r.success){
      savedTotal+=(r.data&&r.data.saved)||b.length;
      if(r.data&&r.data.total)lastTotal=r.data.total;
      idx++;
      next();
     }else if(!window.handleAuthRejection(r,"Menyimpan "+list.length+" ADK satker ke Google Drive",t=>runChunks(t))){
      setSync(false);
      toast("Gagal simpan ADK: "+esc((r&&r.message)||""),true);
     }
    })
    .withFailureHandler(x=>{setSync(false);toast("Error server: "+esc((x&&x.message)||x||""),true)})
    .saveAdkBatch(b.map(o=>({kode:o.kode,file:o._up.file,data:o})),tok);
  };
  next();
 };
 window.requireOperatorAuth("Menyimpan "+list.length+" ADK satker ke Google Drive",runChunks);
}

const adkFi=$("#adk-fi");
if(adkFi)adkFi.onchange=async e=>{
 const fs=[...e.target.files];e.target.value="";if(!fs.length)return;
 const ok=[],er=[];
 for(let idx=0;idx<fs.length;idx++){
  const f=fs[idx];
  if(fs.length>1){setSync(true,`Membaca berkas ADK ${idx+1}/${fs.length}: ${f.name}…`);await new Promise(r=>setTimeout(r,0))}
  try{(await readAdk(f)).forEach(o=>{o._up={file:f.name,at:new Date().toLocaleString("id-ID")};ok.push(o)})}
  catch(x){er.push(f.name+": "+((x&&x.message)||x))}
 }
 setSync(false);
 ok.forEach(o=>{ADKS[o.kode]=o});
 let localOk=true;
 if(ok.length){ak=ok[0].kode;localOk=saveAdkLocal();syncAdk(ok)}
 amsg=ok.length?(ok.length+" ADK satker dimuat ("+(ok.length>5?ok.slice(0,4).map(o=>o.kode).join(", ")+", …":ok.map(o=>o.kode).join(", "))+")"+(er.length?", "+er.length+" gagal":"")):"";
 adkRender();adkKpis();if(typeof render==="function")render();
 if(!localOk){
  toast(isGAS?"⚠ Cache browser penuh — data ADK tetap disimpan ke Google Drive.":"⚠ Kuota penyimpanan browser penuh; data ADK aktif hanya pada sesi ini.",true);
 }
 if(er.length)toast("Gagal ("+er.length+" berkas): "+esc(er.slice(0,3).join(" | "))+(er.length>3?"…":""),true);
};

const monFi=$("#adk-mon-fi");
if(monFi)monFi.onchange=e=>{const f=e.target.files[0];e.target.value="";if(f)ADK_MON.upload(f)};

try{const l=JSON.parse(localStorage.getItem(LSA)||"null");if(l&&typeof l==="object")Object.keys(l).forEach(k=>{if(l[k]&&l[k].items)ADKS[k]=l[k]})}catch(e){}
if(isGAS){
 GAS_BRIDGE.run().withSuccessHandler(r=>{
  if(r&&r.success&&r.data&&r.data.adk){
   Object.keys(r.data.adk).forEach(k=>{ADKS[k]=r.data.adk[k]});
   saveAdkLocal();adkRender();adkKpis();
   if(typeof render==="function")render();
   if(typeof st!=="undefined"&&st.tab==="shat3"&&typeof table==="function"&&typeof curF==="function")table(curF());
  }
 }).withFailureHandler(()=>{}).getAdkDatasets();
 GAS_BRIDGE.run().withSuccessHandler(r=>{
  if(r&&r.success&&r.data&&r.data.monthly){
   ADK_MON.setData(r.data.monthly);
   adkRender();
  }
 }).withFailureHandler(()=>{}).getMonthlyRealisasi();
}

document.querySelectorAll("#adk [data-at]").forEach(b=>b.onclick=()=>{tab=b.dataset.at;if(tab==="all")ak="";sk="";adkRender()});
if(typeof render==="function"){const _r=render;render=function(){_r.apply(this,arguments);adkRender();adkKpis()}}
adkRender();if(typeof render==="function"&&Object.keys(ADKS).length>1)render();else adkKpis();
})();
