
/* Paparan Monev - penulis PowerPoint. Merekam gambar dari lukis() lalu menulis objek PPTX asli (kotak teks + bentuk).
   Satuan rekaman = pt pada halaman 1152x648 (= 16 x 9 inci). */
(function(root){
const GRADPNG="image/png;base64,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";
const FACE={I300:["Inter Light",0],I400:["Inter",0],I600:["Inter SemiBold",0],I700:["Inter",1],I800:["Inter ExtraBold",0],I900:["Inter Black",0],SerifI:["Times New Roman",0,1],SerifD:["Times New Roman",0,1]};
const hex=c=>c.map(v=>("0"+Math.max(0,Math.min(255,Math.round(v))).toString(16)).slice(-2)).join("").toUpperCase();
const IN=v=>Math.round(v/72*10000)/10000;
function rekam(real){
 const ops=[],st={font:"I400",size:12,tc:[0,0,0],fc:[0,0,0],dc:[0,0,0],lw:1,dash:null},stack=[];let pend=null;
 const w=(s)=>real.getTextWidth(String(s));
 const d={
  setFont(f,s){st.font=f;real.setFont(f,s);return d},
  setFontSize(z){st.size=z;real.setFontSize(z);return d},
  setTextColor(r,g,b){st.tc=[r,g,b];return d},
  setFillColor(r,g,b){st.fc=[r,g,b];return d},
  setDrawColor(r,g,b){st.dc=[r,g,b];return d},
  setLineWidth(v){st.lw=v;return d},
  setLineDashPattern(a){st.dash=a&&a.length?a:null;return d},
  getTextWidth:w,
  splitTextToSize:(t,mw)=>real.splitTextToSize(t,mw),
  text(t,x,y,o){const cs=(o&&o.charSpace)||0;ops.push({k:"t",s:String(t),x,y,f:st.font,z:st.size,c:st.tc.slice(),cs,w:w(t)+cs*Math.max(0,String(t).length-1)});return d},
  roundedRect(x,y,wd,h,rx,ry,style){if(!style)return d;ops.push({k:"r",x,y,w:wd,h,r:rx,fill:/F/.test(style)?st.fc.slice():null,line:/S|D/.test(style)?{c:st.dc.slice(),w:st.lw,dash:st.dash}:null,sh:pend&&Math.abs(pend.x-x)<.5&&Math.abs(pend.y-y)<.5&&Math.abs(pend.w-wd)<.5?pend:null});pend=null;return d},
  rect(x,y,wd,h,style){return d.roundedRect(x,y,wd,h,0,0,style)},
  circle(x,y,r,style){ops.push({k:"o",x:x-r,y:y-r,w:2*r,h:2*r,fill:/F/.test(style)?st.fc.slice():null});return d},
  line(x1,y1,x2,y2){ops.push({k:"l",x1,y1,x2,y2,c:st.dc.slice(),w:st.lw,dash:st.dash});return d},
  lines(arr,x0,y0,sc,style){let x=x0,y=y0;const P=[[x,y]];arr.forEach(a=>{x+=a[0];y+=a[1];P.push([x,y])});const xs=P.map(p=>p[0]),ys=P.map(p=>p[1]);ops.push({k:"star",x:Math.min(...xs),y:Math.min(...ys),w:Math.max(...xs)-Math.min(...xs),h:Math.max(...ys)-Math.min(...ys),fill:st.fc.slice()});return d},
  addPage(){ops.push({k:"page"});return d},
  addImage(data,fmt,x,y,wd,h){ops.push({k:"i",data,x,y,w:wd,h});return d},
  saveGraphicsState(){stack.push(1);return d},restoreGraphicsState(){stack.pop();return d},clip(){return d},discardPath(){return d},
  GState:function(o){this.o=o},setGState(){return d},
  __shadow(x,y,wd,h,r){pend={x,y,w:wd,h,r}},
  __grad(x,y,wd,h,r,c0,c1){const m=c0.map((v,i)=>(v+c1[i])/2);ops.push({k:"r",x,y,w:wd,h,r,fill:m,line:null,grad:{c0,c1},bg:wd>1100&&h>600});}
 };
 return{d,ops};
}
function tulis(pres,ops){
 pres.defineLayout({name:"PAPARAN",width:16,height:9});pres.layout="PAPARAN";
 pres.title="Paparan Monev";pres.author="Kanwil BPN Provinsi Sulawesi Selatan";
 let slide=null,first=true,idx=0,tx=[];
 const newSlide=()=>{flush();slide=pres.addSlide();idx++;};
 const flush=()=>{if(!slide||!tx.length){tx=[];return}
  /* gabungkan potongan teks di baris dasar yang sama (run berwarna) menjadi satu kotak teks */
  const rows=[];tx.forEach(t=>{const r=rows.length?rows[rows.length-1]:null;
   if(r&&Math.abs(r.y-t.y)<0.3&&Math.abs(r.z-t.z)<0.01&&Math.abs(r.end-t.x)<1.6&&r.cs===0&&t.cs===0&&r.fs===!!(FACE[t.f]||[])[2]){r.parts.push(t);r.end=t.x+t.w}
   else rows.push({y:t.y,z:t.z,cs:0,fs:!!(FACE[t.f]||[])[2],x:t.x,end:t.x+t.w,parts:[t]})});
  rows.forEach(r=>{const f0=FACE[r.parts[0].f]||FACE.I400,ital=!!f0[2];
   const runs=r.parts.map(p=>{const f=FACE[p.f]||FACE.I400;return{text:p.s,options:{fontFace:f[0],bold:!!f[1],italic:!!f[2],color:hex(p.c),fontSize:Math.round(p.z*(p.f==="SerifD"?1.2527:1)*100)/100,charSpacing:p.cs?Math.round(p.cs*100)/100:undefined}}});
   const wd=r.end-r.x,top=r.y-0.969*r.z;
   slide.addText(runs,{x:IN(r.x),y:IN(top),w:IN(wd*1.08+3),h:IN(r.z*1.25),margin:0,valign:"top",wrap:false,fit:"none",isTextBox:true,autoFit:false,paraSpaceAfter:0,paraSpaceBefore:0,objectName:"Teks "+r.parts[0].s.slice(0,24)})});
  tx=[]};
 newSlide();
 ops.forEach(o=>{
  if(o.k==="page"){newSlide();return}
  if(o.k==="t"){tx.push(o);return}
  flush();
  if(o.k==="r"){
   if(o.bg&&o.grad){slide.background={data:GRADPNG};return}
   if(!o.fill&&!o.line)return;
   if(!o.line&&o.fill&&o.x<=0.5&&o.y<=0.5&&o.w>=1150&&o.h>=646){slide.background={color:hex(o.fill)};return}
   const rr=Math.min(o.r,Math.min(o.w,o.h)/2),opt={x:IN(o.x),y:IN(o.y),w:IN(o.w),h:IN(o.h),fill:o.fill?{color:hex(o.fill)}:{type:"none"},line:o.line?{color:hex(o.line.c),width:Math.round(o.line.w*100)/100,dashType:o.line.dash?"dash":"solid"}:{type:"none"}};
   if(o.sh)opt.shadow={type:"outer",color:"14306C",opacity:0.1,blur:14,offset:4,angle:90};
   if(rr>0.2){opt.rectRadius=IN(rr);slide.addShape(pres.ShapeType.roundRect,opt)}else slide.addShape(pres.ShapeType.rect,opt);
   return}
  if(o.k==="o"){slide.addShape(pres.ShapeType.ellipse,{x:IN(o.x),y:IN(o.y),w:IN(o.w),h:IN(o.h),fill:{color:hex(o.fill)},line:{type:"none"}});return}
  if(o.k==="star"){slide.addShape(pres.ShapeType.star5,{x:IN(o.x),y:IN(o.y),w:IN(o.w),h:IN(o.h),fill:{color:hex(o.fill)},line:{type:"none"}});return}
  if(o.k==="l"){const x=Math.min(o.x1,o.x2),y=Math.min(o.y1,o.y2);slide.addShape(pres.ShapeType.line,{x:IN(x),y:IN(y),w:IN(Math.abs(o.x2-o.x1)),h:IN(Math.abs(o.y2-o.y1)),line:{color:hex(o.c),width:Math.round(o.w*100)/100,dashType:o.dash?"dash":"solid"}});return}
  if(o.k==="i"){const dt=String(o.data).replace(/^data:/,"");slide.addImage({data:dt,x:IN(o.x),y:IN(o.y),w:IN(o.w),h:IN(o.h)});return}
 });
 flush();
}
root.PaparanPptx={rekam,tulis};
})(typeof window!=="undefined"?window:globalThis);

;

/* Paparan Monev — inti penggambar (jsPDF). Koordinat logis 1456x819, diskalakan ke halaman 1152x648 pt. */
(function(root){
const W=1456,H=819,PW=1152,PH=648,K=PW/W;
const NV=[19,47,108],NT=[20,46,100],INK=[20,32,60],GD=[255,198,46],GDD=[199,153,14],BR=[131,87,0],BG=[242,245,252],WH=[255,255,255];
const G1=[93,104,124],G2=[125,132,148],SR=[64,71,90],TR=[229,236,246],CRL=[170,190,225];
const GRN=[22,146,74],LGR=[140,198,62],ORG=[242,166,23],RED=[214,59,93];
const C={NV,NT,GD,GDD,GRN,LGR,ORG,RED,WH,BR};
function lukis(d,M,A){
 const k=v=>v*K;
 const fam=f=>"I"+f;
 let first=true;
 const dtext=(s,x,y,o)=>{ // o: f,z,c,a,s(em),w,lh
  o=o||{};const f=o.f||400,z=o.z||16;
  d.setFont(fam(f),"normal");d.setFontSize(k(z));d.setTextColor(...(o.c||NT));
  const cs=(o.s||0)*z*K;
  const lines=o.w?d.splitTextToSize(String(s),k(o.w)):(Array.isArray(s)?s:[String(s)]);
  lines.forEach((ln,i)=>{
   const wd=d.getTextWidth(ln)+cs*Math.max(0,ln.length-1);
   let px=k(x);if(o.a==="right")px-=wd-k(1.3);else if(o.a==="center")px-=wd/2;else px-=k(1.3);
   d.text(ln,px,k(y+i*(o.lh||z*1.35)),{charSpace:cs});
  });
  return lines.length;
 };
 const tw=(s,f,z,sp)=>{d.setFont(fam(f),"normal");d.setFontSize(k(z));return (d.getTextWidth(String(s))+(sp||0)*z*K*Math.max(0,String(s).length-1))/K};
 const run=(x,y,parts,o)=>{o=o||{};let cx=x;parts.forEach(p=>{const f=p[2]||o.f||400;dtext(p[0],cx,y,{...o,f,c:p[1]||o.c});cx+=tw(p[0],f,o.z,o.s)+(o.s||0)*o.z});return cx};
 const wrapRuns=(parts,maxw,z,wd0)=>{const toks=[];parts.forEach(p=>{String(p[0]).split(/(\s+)/).forEach(t=>{if(t!=="")toks.push([t,p[1],p[2]||wd0])})});
  const lines=[];let cur=[],w=0;const trim=()=>{while(cur.length&&/^\s+$/.test(cur[cur.length-1][0]))cur.pop()};
  toks.forEach(t=>{const wd=tw(t[0],t[2],z,0);if(/^\s+$/.test(t[0])){if(cur.length){cur.push(t);w+=wd}return}
   if(w+wd>maxw&&cur.length){trim();lines.push(cur);cur=[t];w=wd}else{cur.push(t);w+=wd}});
  if(cur.length){trim();lines.push(cur)}return lines};
 const fill=c=>d.setFillColor(...c),stroke=c=>d.setDrawColor(...c);
 const R=(x,y,w,h,c,r)=>{fill(c);d.roundedRect(k(x),k(y),k(w),k(h),k(r||0),k(r||0),"F")};
 const RS=(x,y,w,h,c,r,sc,lw)=>{fill(c);stroke(sc);d.setLineWidth(k(lw));d.roundedRect(k(x),k(y),k(w),k(h),k(r),k(r),"FD")};
 const RO=(x,y,w,h,r,sc,lw)=>{stroke(sc);d.setLineWidth(k(lw));d.roundedRect(k(x),k(y),k(w),k(h),k(r),k(r),"S")};
 const LN=(x1,y1,x2,y2,c,lw,dash)=>{stroke(c);d.setLineWidth(k(lw));if(dash)d.setLineDashPattern(dash.map(k),0);d.line(k(x1),k(y1),k(x2),k(y2));if(dash)d.setLineDashPattern([],0)};
 const CI=(x,y,r,c)=>{fill(c);d.circle(k(x),k(y),k(r),"F")};
 const GS=a=>new d.GState({opacity:a});
 const shadow=(x,y,w,h,r)=>{ // bayangan lembut: 0 4px 14px
  if(d.__shadow){d.__shadow(k(x),k(y),k(w),k(h),k(r));return}
  const N=14;for(let j=N;j>=1;j--){d.setGState(GS(0.0032));fill(NV);d.roundedRect(k(x-j),k(y+4-j),k(w+2*j),k(h+2*j),k(r+j),k(r+j),"F")}
  d.setGState(GS(1));
 };
 const grad=(x,y,w,h,r,c0,c1,deg)=>{ // gradasi linear CSS(deg) dengan klip rounded rect
  if(d.__grad){d.__grad(k(x),k(y),k(w),k(h),k(r),c0,c1,deg);return}
  d.saveGraphicsState();d.roundedRect(k(x),k(y),k(w),k(h),k(r),k(r),null);d.clip();d.discardPath();
  const a=deg*Math.PI/180,ux=Math.sin(a),uy=-Math.cos(a),L=Math.abs(w*ux)+Math.abs(h*uy),cx=x+w/2,cy=y+h/2,N=70;
  for(let i=0;i<N;i++){
   const t0=i/N,t1=(i+1)/N+0.012,tm=(i+.5)/N;
   const col=c0.map((v,j)=>Math.round(v+(c1[j]-v)*tm));fill(col);
   const s0=(t0-.5)*L,s1=(t1-.5)*L,px=-uy,py=ux,E=(w+h);
   const P=[[cx+ux*s0-px*E,cy+uy*s0-py*E],[cx+ux*s0+px*E,cy+uy*s0+py*E],[cx+ux*s1+px*E,cy+uy*s1+py*E],[cx+ux*s1-px*E,cy+uy*s1-py*E]].map(p=>[k(p[0]),k(p[1])]);
   d.lines([[P[1][0]-P[0][0],P[1][1]-P[0][1]],[P[2][0]-P[1][0],P[2][1]-P[1][1]],[P[3][0]-P[2][0],P[3][1]-P[2][1]]],P[0][0],P[0][1],[1,1],"F",true);
  }
  d.restoreGraphicsState();
 };
 const star=(cx,cy,r,c)=>{const pts=[];for(let i=0;i<10;i++){const a=-Math.PI/2+i*Math.PI/5,rr=i%2?r*.382:r;pts.push([k(cx+rr*Math.cos(a)),k(cy+rr*Math.sin(a))])}
  fill(c);d.lines(pts.slice(1).map((p,i)=>[p[0]-pts[i][0],p[1]-pts[i][1]]),pts[0][0],pts[0][1],[1,1],"F",true)};
 const newPage=()=>{if(first){first=false}else d.addPage([PW,PH],"landscape")};
 const pageBG=c=>{fill(c);d.rect(0,0,PW,PH,"F")};

 /* ---------- elemen bersama ---------- */
 const head=(p)=>{
  newPage();pageBG(BG);
  R(30.3,29.7,50,46,NV,10);dtext(p.no,55.6,62.2,{f:800,z:22.5,c:GD,a:"center"});
  const ts=p.ts||{};
  const x1=run(98.5,56.2,[[p.a,NT,900]],{z:34,s:ts.s1!=null?ts.s1:-0.0215});
  if(p.b)run(x1+(ts.gap!=null?ts.gap:9),56.2,[[p.b,GDD,900]],{z:34,s:ts.s2!=null?ts.s2:-0.0215});
  dtext(p.sub,98.2,79.3,{f:400,z:16.65,c:G1});
  R(30.3,100.5,1394.7,2.6,NV,0);
  const lw=Math.max(tw(p.bl,700,15,0.002),tw(p.bv,800,22.5,-0.02))+34.8;
  R(1425.7-lw,23.4,lw,62.5,GD,12);
  dtext(p.bl,1408.3,46.3,{f:700,z:15,c:NT,a:"right",s:0.002});dtext(p.bv,1408.3,71.0,{f:800,z:22.5,c:NT,a:"right",s:-0.02});
 };
 const foot=(p)=>{
  d.setFont("SerifI","normal");d.setFontSize(k(14.2));d.setTextColor(...SR);d.text("Melayani, Profesional, Terpercaya",k(30.6),k(794.4));
  R(603,777.2,250,28,NV,8);CI(623.6,791.2,5.6,GD);dtext("Data per "+p.per,640,796.6,{f:700,z:15.5,c:WH,s:-0.008});
  dtext(p.src+" · diolah",1426,p.src2?788.1:794,{f:400,z:12.12,c:G2,a:"right",w:552,lh:14});
 };
 const runsLine=(x,y,parts,o)=>run(x,y,parts,o);
 const SUBC=[71,84,110];
 const CARD={ "5,1":{s0:296.4,p:47.95,b:558.0},"4,1":{s0:296.4,p:52.4,b:528.3},"3,1":{s0:296.4,p:55.6,b:485.3},"4,2":{s0:320.4,p:50.65,b:546.0},"3,2":{s0:320.4,p:53.5,b:503.0}};
 const kartu=(c)=>{
  const subL=[];c.sub.forEach(ln=>wrapRuns(ln,492,19.6,600).forEach(x=>subL.push(x)));const sl=subL.length,g=CARD[c.rows.length+","+sl]||CARD["4,1"];
  grad(30.3,123.2,550.5,g.b-123.2,20,[254,245,215],[255,234,176],160);
  RO(31.5,124.4,548.1,g.b-124.4-1.2,19,[244,178,38],2.6);
  star(65.5,155.2,6.4,BR);dtext(c.title,76,160.6,{f:800,z:16.4,c:BR,s:0.09});
  dtext(c.big,57.5,243.8,{f:900,z:83,c:c.col,s:-0.059});
  subL.forEach((ln,i)=>run(58.8,281.5+i*24,ln.map(p=>[p[0],p[1]||SUBC,p[2]||600]),{z:19.6}));
  c.rows.forEach((r,i)=>{const t=g.s0+i*g.p,y=t+g.p/2+9.9;LN(58,t,553,t,[226,196,112],1,[4.4,3.2]);
   dtext(r[0],58.8,y,{f:700,z:c.rows.length===3?19.7:18.2,c:G1});dtext(r[1],553,y+1,{f:800,z:24,c:r[2]||NT,a:"right",s:-0.02})});
  const nt=g.b+18.9,nb=(c.noteBottom||765.9);
  R(30.3,nt,550.5,nb-nt,NV,20);
  const NL=c.notep?wrapRuns(c.notep,500,20,400):c.note;const lh=29.6,ny=nt+(nb-nt)/2-(NL.length-1)*lh/2+7;
  NL.forEach((ln,i)=>{run(55,ny+i*lh,ln.map(p=>[p[0],p[1]||WH,p[2]||400]),{z:20})});
 };
 const legend=(items,cx,y)=>{const ws=items.map(l=>19+tw(l[1],700,13,0)),tot=ws.reduce((a,b)=>a+b,0)+18.4*(items.length-1);let lx=cx-tot/2;
  items.forEach((l,i)=>{R(lx,y-11,12.6,12.6,l[0],3);dtext(l[1],lx+19,y+0.2,{f:700,z:13,c:INK});lx+=ws[i]+18.4})};
 const rank=(r,two)=>{
  shadow(601,123.2,824.7,(two?762.8:765.9)-123.2,20);R(601,123.2,824.7,(two?762.8:765.9)-123.2,WH,20);
  R(622,142,6,22,GD,3);dtext(r.title,638.5,159.6,{f:800,z:19,c:NT,s:-0.0075});
  const n=r.list.length,last=two?710.31:713.46,pitch=(last-183.26)/24*(24/(n-1)),x0=r.x0||891,x1=1285.4,lo=r.lo,hi=r.hi;
  r.list.forEach((o,i)=>{const c=183.26+i*pitch;
   if(o.me){RS(622.6,c-10.1,781.4,20.4,[255,243,195],7,[232,180,60],1.5)}
   dtext(String(i+1),647,c+3.1,{f:700,z:13,c:G2,a:"center"});
   dtext(o.n+(o.me?" ★":""),675.8,c+5.14,{f:o.me?800:700,z:15,c:o.me?BR:INK});
   R(x0,c-4.43,x1-x0,8.85,TR,4.4);const bw=Math.max(8.85,(x1-x0)*Math.min(1,Math.max(0,(o.v-lo)/(hi-lo))));R(x0,c-4.43,bw,8.85,o.col,4.4);
   dtext(o.t,1394.6,c+3.9,{f:800,z:15.5,c:o.col,a:"right",s:-0.016})});
  if(r.avg!=null){const x=x0+(x1-x0)*(r.avg-lo)/(hi-lo);R(x-1.6,171.9,3.2,two?546.8:549.8,NV,0)}
  legend(r.legend,1013.35,741.8);
 };

 /* ---------- halaman ---------- */
 /* sampul */
 newPage();
 grad(0,0,1456,819,0,[24,59,129],[7,25,69],160);
 d.addImage(A.foto,"JPEG",k(650),0,k(806),PH);
 CI(113,93,38.5,WH);d.addImage(A.logo,"PNG",k(82),k(62),k(62),k(62));
 dtext("KEMENTERIAN AGRARIA DAN TATA RUANG / BPN",168,70,{f:700,z:12.5,c:CRL,s:0.152});
 dtext(["Kantor Wilayah Badan Pertanahan Nasional","Provinsi Sulawesi Selatan"],168,96,{f:800,z:21.7,c:WH,lh:27});
 RO(73,228.5,235,32.5,16.2,GD,1.6);CI(95,244.6,3.2,GD);dtext("PAPARAN MONEV",105,249.4,{f:800,z:14,c:GD,s:0.322});
 dtext(M.kota,73,321.3,{f:300,z:48.7,c:WH,s:0.056});
 {const zb=Math.min(96.5,96.5*560/Math.max(1,tw(M.bsr,900,96.5,-0.032)));dtext(M.bsr,73,413.4,{f:900,z:zb,c:GD,s:-0.032})}
 R(73,450,90,6,GD,3);R(170,450,30,6,[160,175,210],3);R(207,450,14,6,[90,110,160],3);
 R(73,563,4,122,GD,0);dtext("DISAMPAIKAN OLEH",97,577.4,{f:700,z:12.5,c:CRL,s:0.2055});
 dtext(M.nama,97,617.4,{f:800,z:32,c:WH,s:0.003});dtext(M.jab,97,651,{f:700,z:16.9,c:WH});dtext("Kantor Wilayah BPN Provinsi Sulawesi Selatan",97,674,{f:400,z:16.9,c:WH});
 d.setFont("SerifD","normal");d.setFontSize(k(10.57));d.setTextColor(...GD);d.text("Melayani, Profesional, Terpercaya",k(73),k(778.6));

 const panel=(x,y,w,h)=>{shadow(x,y,w,h,20);R(x,y,w,h,WH,20)};
 const noteBox=(x,y,w,h,lines,z,lh,wrapw)=>{R(x,y,w,h,NV,20);if(wrapw)lines=wrapRuns(lines,wrapw,z,400);const ny=y+h/2-(lines.length-1)*lh/2+z*0.34;lines.forEach((ln,i)=>run(x+25,ny+i*lh,ln.map(p=>[p[0],p[1]||WH,p[2]||400]),{z}))};
 M.pages.forEach((p,pi)=>{p.no=String(pi+1);
  p.src2=tw(p.src+" · diolah",400,12.12,0)>552;
  if(p.type==="rank"){head(p);p.card.noteBottom=p.src2?762.8:765.9;kartu(p.card);rank(p.rank,!!p.src2);foot(p)}
  else if(p.type==="seksi"){head(p);p.card.noteBottom=765.9;kartu(p.card);
   panel(601,123.2,824.7,642.7);R(622,142,6,22,GD,3);dtext(p.title,638.5,159.6,{f:800,z:19,c:NT,s:-0.0075});
   p.items.forEach((o,i)=>{const cy=p.cy[i];dtext(o.u,622,cy-9.6,{f:800,z:19.5,c:NT,s:-0.005});
    if(typeof o.s==="string")dtext(o.s,622,cy+8.1,{f:600,z:13.8,c:G1,w:270,lh:15.4});else o.s.forEach((ln,j)=>dtext(ln,622,cy+8.1+j*15.4,{f:600,z:13.8,c:G1}));
    R(899.9,cy-12,305.9,24.1,TR,12);R(899.9,cy-12,Math.max(24.1,305.9*Math.min(100,o.v)/100),24.1,o.col,12);
    dtext(o.t,1330.5,cy+9.4,{f:900,z:25.5,c:o.col,a:"right",s:-0.02});
    if(o.d)dtext(o.d,1404,cy+4.6,{f:800,z:13.5,c:GRN,a:"right"})});
   legend(p.legend,1013.35,744.6);foot(p)}
  else if(p.type==="dana"){head(p);
   const cols=[[30.3,p.l],[737.7,p.r]];
   cols.forEach(([px,q])=>{panel(px,123.2,688,518.2);R(px+21,143,6,21,GD,3);dtext(q.title,px+37,159.6,{f:800,z:19,c:NT,s:-0.0075});
    q.items.forEach((o,i)=>{const y0=225+i*151.3;if(i>0)LN(px+21,y0-54.3,px+667,y0-54.3,[205,215,232],1,[4.4,3.2]);
     dtext(o.n,px+21,y0+6,{f:800,z:20.7,c:NT,s:-0.005});dtext(o.t,px+666,y0+7,{f:900,z:34,c:o.vc||o.col,a:"right",s:-0.025});
     R(px+21,y0+23.5,645,22,TR,11);if(o.v>0)R(px+21,y0+23.5,Math.max(22,645*Math.min(100,o.v)/100),22,o.col,11);
     if(o.mk!=null)R(px+21+645*o.mk/100-1.5,y0+19,3,31,NV,1.5);
     run(px+21,y0+66,o.s.map(r=>[r[0],r[1]||G1,r[2]||400]),{z:14.6})})});
   noteBox(30.3,661.2,1395.4,101.6,p.notep||p.note,20,31,p.notep?1345:0);foot(p)}
  else if(p.type==="kegiatan"){head(p);panel(30.3,123.2,1395.4,562.5);R(51,143,6,21,GD,3);dtext(p.title,67,159.6,{f:800,z:19,c:NT,s:-0.0075});
   dtext("UNIT",51,190.4,{f:700,z:13,c:G2,s:0.1});dtext("KEGIATAN",179,190.4,{f:700,z:13,c:G2,s:0.1});dtext("PAGU EFEKTIF",1020,191.5,{f:800,z:19,c:NT,a:"right",s:0.02});dtext("REALISASI",1404,190.4,{f:700,z:13,c:G2,a:"right",s:0.1});
   R(51,202.5,1353,2,NV,0);
   const n=p.items.length,pitch=p.pitch;
   p.items.forEach((o,i)=>{const cy=p.cy0+i*pitch;
    R(51,cy-11.5,114,23,[236,242,252],6);dtext(o.u,108,cy+5,{f:800,z:15.2,c:NT,a:"center"});
    dtext(o.k,179,cy+6.8,{f:700,z:19.0,c:NT,s:-0.008});dtext(o.p,1020,cy+6.5,{f:800,z:19.1,c:NT,a:"right",s:-0.01});
    R(1034,cy-8.5,250,17,TR,8.5);R(1034,cy-8.5,Math.max(17,250*Math.min(100,o.v)/100),17,o.col,8.5);
    dtext(o.t,1404,cy+7.2,{f:800,z:21.7,c:o.col,a:"right",s:-0.02});
    if(i<n-1)LN(51,cy+pitch/2,1404,cy+pitch/2,[214,226,244],1,[4.4,3.2])});
   noteBox(30.3,709,1395.4,56.6,[p.note],20.6,0);foot(p)}
 });
 /* penutup */
 newPage();grad(0,0,1456,819,0,[24,59,129],[7,25,69],160);
 d.addImage(A.foto2,"JPEG",k(650),0,k(806),PH);
 R(73,64,280,114,WH,16);d.addImage(A.logo2,"JPEG",k(73),k(64),k(280),k(114));
 RO(73,271,150,32,16,GD,1.6);CI(94,287,3.2,GD);dtext("PENUTUP",105,291.8,{f:800,z:14,c:GD,s:0.322});
 dtext("TERIMA",73,379.4,{f:300,z:72.2,c:WH,s:0.077});dtext("KASIH",73,492.4,{f:900,z:122.6,c:GD,s:-0.041});
 R(73,528,90,6,GD,3);R(170,528,30,6,[160,175,210],3);R(207,528,14,6,[90,110,160],3);
 R(73,607,4,78,GD,0);dtext("KEMENTERIAN ATR / BPN",96,621.4,{f:700,z:12.5,c:CRL,s:0.2});
 dtext(["Kantor Wilayah Badan Pertanahan Nasional","Provinsi Sulawesi Selatan"],96,647,{f:800,z:21.6,c:WH,lh:27});
 RO(74,719.5,302,30,15,GD,1.6);CI(94,735,5,GD);dtext("Data per "+M.perAkhir,108,741,{f:800,z:17.5,c:GD});
 d.setFont("SerifD","normal");d.setFontSize(k(13.47));d.setTextColor(...GD);d.text("Melayani, Profesional, Terpercaya",k(73),k(779.5));
}
root.PaparanCore={lukis,C};
})(typeof window!=="undefined"?window:globalThis);


;

(function(){
const C=window.PaparanCore.C,NV=C.NV,NT=C.NT,GD=C.GD,GRN=C.GRN,LGR=C.LGR,ORG=C.ORG,RED=C.RED,WH=C.WH;
const BLU=[45,95,200],VIO=[118,80,200],TEAL=[42,181,160],CRIM=[194,24,91];
const TS={"1": {"gap": 5.3681, "s1": -0.0226, "s2": -0.0277}, "2": {"gap": 4.7361, "s1": -0.0226, "s2": -0.0076}, "3": {"gap": 4.1042, "s1": -0.0169, "s2": -0.0175}, "4": {"gap": 5.3681, "s1": -0.0188, "s2": -0.0215}, "5": {"gap": 5.3681, "s1": -0.0232, "s2": -0.0215}, "6": {"gap": 5.3681, "s1": -0.0313, "s2": -0.0076}, "7": {"gap": 6.0, "s1": -0.0308, "s2": -0.0215}};
const f2=v=>v.toFixed(2).replace(".",",")+"%",f1=v=>v.toFixed(1).replace(".",",")+"%",pc=(r,p)=>p>0?r/p*100:0,sum=(a,k)=>a.reduce((t,x)=>t+x[k],0);
const rj=v=>{const a=Math.abs(v);return"Rp"+(a>=1e9?(v/1e9).toFixed(2)+" M":(v/1e6).toFixed(1)+" jt").replace(".",",")};
const short=c=>satName(c).replace(/^Kantah\s*/,"").replace(/Kab\.\s*/,"Kab. ");
const warna=(v,t)=>v>=t[0]?GRN:v>=t[1]?LGR:v>=t[2]?ORG:RED;
const BLN=["Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"],BLS=["Jan","Feb","Mar","Apr","Mei","Jun","Jul","Agu","Sep","Okt","Nov","Des"];
const parseTs=x=>{const s=String(x||"");let m=/(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})/.exec(s);if(m)return new Date(+m[3],+m[2]-1,+m[1]);m=/(\d{4})-(\d{2})-(\d{2})/.exec(s);return m?new Date(+m[1],+m[2]-1,+m[3]):null};
const tgl=d=>d?d.getDate()+" "+BLN[d.getMonth()]+" "+d.getFullYear():"–",tglS=d=>d?d.getDate()+" "+BLS[d.getMonth()]+" "+d.getFullYear():"–",tgm=d=>d.getDate()+" "+BLN[d.getMonth()];
const dp=(v,n)=>(v>=0?"+":"-")+Math.abs(v).toFixed(n==null?2:n).replace(".",",");
const axis=v=>{const mx=Math.max(...v),mn=Math.min(...v);if(mx>100)return[0,Math.ceil(mx/50)*50];return[mn<50?0:Math.max(0,Math.floor((mn-5)/10)*10),100]};
const G6=t=>[t,GD,600];
const UDESC={"Seksi 1":"Survei & Pemetaan","Seksi 2":"Penetapan Hak & Pendaftaran","Seksi 3":"Penataan & Pemberdayaan","Seksi 4":"Pengadaan Tanah & Pengembangan","Seksi 5":"Pengendalian & Sengketa","Tata Usaha":"Dukungan manajemen"};
const urut=a=>a.sort((x,y)=>y.v-x.v),per=(rows,key)=>grp(rows,key).filter(o=>o.p>0).map(o=>({c:o.k,p:o.p,r:o.r,v:pc(o.r,o.p)}));
/* riwayat: ambil data unggahan sebelumnya (baca-saja) bila tersedia di server */
async function baselines(S){
 try{
  if(typeof isGAS==="undefined"||!isGAS||false)return[];
  const cur=parseTs(meta.ts);if(!cur)return[];
  const seen=new Set(),cand=(hist||[]).filter(h=>h&&h.hasSnap&&!h.isDefault&&h.id!=="__DEFAULT__").map(h=>({h,d:parseTs(h.ts)})).filter(o=>o.d&&o.d<cur).sort((a,b)=>b.d-a.d).filter(o=>{const k=+o.d;if(seen.has(k))return false;seen.add(k);return true});
  if(!cand.length)return[];
  const A=cand[0],lim=new Date(cur.getTime()-35*864e5);let B=null;for(const o of cand.slice(1)){if(o.d<=lim){B=o;break}}if(!B&&cand.length>1)B=cand[cand.length-1];
  const pick=[A].concat(B&&B!==A?[B]:[]),out=[];
  for(const o of pick){
   const r=await Promise.race([new Promise(res=>GAS_BRIDGE.run().withSuccessHandler(x=>res(x)).withFailureHandler(()=>res(null)).getPaparanBaseline(o.h.id,S)),new Promise(res=>setTimeout(()=>res(null),25000))]);
   if(r&&r.success&&r.data)out.push({d:o.d,...r.data})
  }
  return out;
 }catch(e){console.warn("riwayat paparan",e);return[]}
}
function susun(S,nama,jab,bs){
 const tg=(()=>{const f=fdate();return f?f.txt:String(meta.ts||"")})(),dT=parseTs(meta.ts),tgS=dT?tglS(dT):tg;
 const ALL=String(S)==="ALL",KW=String(S)==="431705";
 const nm=ALL?"se-Sulsel":short(S),NM=ALL?"SE-SULSEL":nm.toUpperCase();
 const kota=ALL?"KANTAH":(KW?"KANTOR WILAYAH":"KANTAH "+(nm.startsWith("Kota")?"KOTA":"KAB."));
 const bsr=ALL?"SE-SULSEL":(KW?"SULAWESI SELATAN":NM.replace(/^(KOTA|KAB\.)\s*/,""));
 const CT=ALL?"KANTAH SE-SULSEL":(KW?"KANWIL SULSEL":"KANTAH "+NM);
 const lbl=ALL?"Seluruh satker Sulsel":(KW?"Kanwil BPN Sulsel":"Kantah "+nm);
 const lblk=ALL?"seluruh satker Sulsel":(KW?"Kanwil":nm);
 const me=ALL?X.slice():X.filter(x=>x.code===S),P=sum(me,"p"),R=sum(me,"r"),V=pc(R,P);
 const A=bs[0]||null,B=bs.length>1?bs[1]:(bs[0]||null),hasB=bs.length>1;
 const srcSP="Sumber: MyIntress, Ketersediaan Dana Detil Basis SP2D seluruh satker BA 056 Sulsel ("+tgS+")",srcSP2="Sumber: MyIntress, Ketersediaan Dana Detil Basis SP2D ("+tgS+")";
 const pages=[],T=i=>TS[String(i)];
 const rankSub=(txt,pos,tot,extra)=>ALL?[[["gabungan "+tot+" satker · "+txt,null,600]]]:[[[txt+" · peringkat ",null,600],[String(pos),NT,800],[" dari "+tot,null,600]]].concat(extra?[[[extra,null,600]]]:[]);
 /* 3 */
 const L=urut(per(X,x=>x.code)),avg=pc(sum(X,"r"),sum(X,"p")),pos=L.findIndex(o=>o.c===S)+1,ax3=axis(L.map(o=>o.v));
 const nk=[];[A,B].filter((b,i,a)=>b&&a.indexOf(b)===i).forEach(b=>{const s0=ALL?(b.sat?Object.keys(b.sat).reduce((t,k)=>[t[0]+b.sat[k][0],t[1]+b.sat[k][1]],[0,0]):null):(b.sat&&b.sat[S]);if(s0&&s0[0]>0){const d=V-pc(s0[1],s0[0]);nk.push(["Naik sejak "+tgm(b.d),dp(d)+" poin",d>=0?GRN:RED])}});
 const sel=Math.abs(V-avg).toFixed(2).replace(".",",")+" poin di "+(V>=avg?"atas":"bawah");
 pages.push({type:"rank",no:"3",a:"REALISASI ANGGARAN",b:String(meta.thang||2026),ts:T(1),sub:"Capaian realisasi belanja (basis SP2D) seluruh satker lingkup Kanwil BPN Prov. Sulsel",bl:"Rata-rata Kanwil",bv:f2(avg),per:tg,src:srcSP,
  card:{title:CT,big:f2(V),col:warna(V,[90,85,80]),sub:rankSub("realisasi anggaran",pos,L.length),rows:[["Realisasi SP2D",rj(R)],["Pagu efektif (setelah blokir)",rj(P)],["Sisa anggaran",rj(P-R),RED]].concat(nk),
   notep:ALL?[["Capaian gabungan "],G6(f2(V)),[" dari pagu efektif "],G6(rj(P)),[". Sisa "],G6(rj(P-R)),[" perlu dituntaskan hingga akhir Desember."]]:[["Rata-rata Kanwil "],G6(f2(avg)),[". "+lblk+" "],G6(sel),[" rata-rata. Sisa "],G6(rj(P-R)),[" perlu dituntaskan hingga akhir Desember."]]},
  rank:{title:"Peringkat Realisasi Anggaran "+L.length+" Satker · per "+tg,list:L.map(o=>({n:short(o.c),v:o.v,t:f2(o.v),col:warna(o.v,[90,85,80]),me:!ALL&&o.c===S})),avg,lo:ax3[0],hi:ax3[1],legend:[[GRN,"≥ 90%"],[LGR,"85–90%"],[ORG,"80–85%"],[RED,"< 80%"],[NV,"rata-rata "+f2(avg)]]}});
 /* 4 */
 const U=urut(per(me,x=>x.u)),low=U.filter(o=>o.v<80).map(o=>[o.c,o.v]);
 const u0={};if(B&&B.mine){Object.keys(B.mine).forEach(so=>{const i=M.SO[so],u=i?i[0]:"(sub output tidak ada di pemetaan)";u0[u]=u0[u]||[0,0];u0[u][0]+=B.mine[so][0];u0[u][1]+=B.mine[so][1]})}
 const note4=[["Sisa "],G6(rj(P-R)),["."]];if(low.length){note4.push([" Perlu percepatan pada "]);low.forEach((o,i)=>{if(i)note4.push([i===low.length-1?" dan ":", "]);note4.push(G6(o[0]));note4.push([" ("+f2(o[1])+")"])})}
 pages.push({type:"seksi",no:"4",a:"REALISASI ANGGARAN",b:"PER SEKSI",ts:T(2),sub:lbl+" · basis SP2D per "+tg,bl:"Realisasi",bv:f2(V),per:tg,src:srcSP2,
  card:{title:CT,big:f2(V),col:warna(V,[90,80,60]),sub:[[["realisasi terhadap pagu efektif (basis SP2D)",null,700]]],rows:[["Pagu efektif",rj(P)],["Realisasi SP2D",rj(R),GRN],["Sisa anggaran",rj(P-R),RED]],notep:note4},
  title:"% Realisasi per Seksi"+(B&&Object.keys(u0).length?" · angka kecil = kenaikan sejak "+tgm(B.d)+" (poin)":""),
  cy:(()=>{const n=U.length,R6=[220.5,310.3,399.7,489.1,577.6,675.6];if(n===6)return R6;const pt=n<6?89.6:(675.6-220.5)/(n-1);return U.map((_,i)=>220.5+i*pt)})(),
  items:U.map(o=>{const v0=u0[o.c],ds=v0&&v0[0]>0?dp(o.v-pc(v0[1],v0[0]),1):null;return{u:o.c,s:(UDESC[o.c]?UDESC[o.c]+" · ":"")+"pagu "+rj(o.p),v:o.v,t:f2(o.v),col:warna(o.v,[90,80,60]),d:ds}}),
  legend:[[GRN,"≥ 90%"],[LGR,"80–90%"],[ORG,"60–80%"],[RED,"< 60%"]]});
 /* 5 */
 const share=(k,fn)=>{const a=sum(me.filter(x=>x.sd===k),"r"),g=pc(sum(X.filter(x=>x.sd===k),"r"),sum(X,"r"));return{a,g,v:pc(a,R)}};
 const SD=[["A","Rupiah Murni",BLU,BLU],["D","PNBP",GRN,GRN],["B","PHLN",VIO,VIO]].map(([k,l,c,vc])=>{const o=share(k);return{n:l,t:f1(o.v),v:o.v,col:c,vc,mk:o.g,s:[[o.a>0?rj(o.a)+" · porsi Kanwil ":"tidak ada realisasi · porsi Kanwil "],[f1(o.g),NT,800]]}});
 const JB=[["51","Belanja Pegawai",TEAL],["52","Belanja Barang",ORG],["53","Belanja Modal",CRIM]].map(([k,l,c])=>{const a=me.filter(x=>x.jb===k),p=sum(a,"p"),r=sum(a,"r"),v=pc(r,p);return{l,c,p,r,v}});
 const mn=JB.filter(o=>o.p>0).sort((a,b)=>a.v-b.v)[0];
 pages.push({type:"dana",no:"5",a:"REALISASI PER SUMBER DANA",b:"& JENIS BELANJA",ts:T(3),sub:lbl+" · basis SP2D per "+tg,bl:"Total realisasi",bv:f2(V),per:tg,src:srcSP,
  l:{title:"Porsi Realisasi per Sumber Dana",items:SD},
  r:{title:"Realisasi per Jenis Belanja",items:JB.map(o=>({n:o.l,t:f2(o.v),v:o.v,col:o.c,vc:warna(o.v,[90,80,60]),mk:null,s:[["realisasi "],[rj(o.r),NT,800],[" dari "+rj(o.p)+" · sisa "],[rj(o.p-o.r),RED,800]]}))},
  notep:mn?[["Serapan terendah pada "],G6(mn.l+" ("+f2(mn.v)+")"),[" dengan sisa "],G6(rj(mn.p-mn.r)),[". "+SD[0].n+" membentuk "],G6(f1(SD[0].v)),[" realisasi; garis hitam = porsi rata-rata Kanwil."]]:[["Data jenis belanja belum tersedia."]]});
 /* 6 */
 const PN=window.pnbpData(),pr=PN&&PN.rows||{},L6=urut(Object.entries(pr).filter(([,v])=>v[0]>0).map(([c,v])=>({c,v:pc(v[1],v[0])})));
 const all=Object.values(pr),k6=pc(all.reduce((t,v)=>t+v[1],0),all.reduce((t,v)=>t+v[0],0)),m6=ALL?(all.length?all.reduce((t,v)=>[t[0]+Number(v[0]||0),t[1]+Number(v[1]||0)],[0,0]):null):pr[S];
 const dPN=PN&&PN.meta&&PN.meta.waktu?parseTs(PN.meta.waktu):null,tgPN=dPN?tgl(dPN):"–",tgPNS=dPN?tglS(dPN):"–";
 const p6={type:"rank",no:"6",a:"PENERIMAAN PNBP",b:String(meta.thang||2026),ts:T(4),sub:"Target dan realisasi penerimaan negara bukan pajak (realisasi netto)",bl:"Capaian Kanwil",bv:all.length?f2(k6):"-",per:tgPN,src:"Sumber: Progres Kinerja "+tgPN+" (MyIntress, Realisasi Pendapatan per Satker)"};
 if(m6){const v=pc(m6[1],m6[0]),sisa=Math.max(0,m6[0]-m6[1]),i=L6.findIndex(o=>o.c===S)+1,ax=axis(L6.map(o=>o.v));
  p6.card={title:CT,big:m6[0]>0?f2(v):"N/A",col:warna(v,[100,90,75]),sub:rankSub("realisasi penerimaan",i||"-",L6.length),rows:[["Realisasi",rj(m6[1])],["Target "+(meta.thang||2026),rj(m6[0])],["Kekurangan",rj(sisa),RED]],
   notep:sisa?[[lbl+" memerlukan "],G6(rj(sisa)),[" lagi untuk mencapai target "+(meta.thang||2026)+"."]]:[[m6[0]>0?"Target penerimaan telah tercapai.":"Target belum tersedia di data."]]};
  p6.rank={title:"Realisasi Penerimaan PNBP terhadap Target · "+L6.length+" Satker",list:L6.map(o=>({n:short(o.c),v:o.v,t:f2(o.v),col:warna(o.v,[100,90,75]),me:!ALL&&o.c===S})),avg:100,lo:ax[0],hi:ax[1],legend:[[GRN,"≥ 100%"],[LGR,"90–100%"],[ORG,"75–90%"],[RED,"< 75%"],[NV,"garis = 100%"]]}}
 else{p6.card={title:CT,big:"N/A",col:ORG,sub:[[["data belum tersedia",null,600]]],rows:[["Realisasi","-"],["Target","-"],["Kekurangan","-"]],notep:[["Data belum tersedia. Gunakan tombol Upload PNBP."]]};p6.rank={title:"Realisasi Penerimaan PNBP terhadap Target",list:[],avg:null,lo:0,hi:100,legend:[[GRN,"≥ 100%"],[LGR,"90–100%"],[ORG,"75–90%"],[RED,"< 75%"]]}}
 pages.push(p6);
 /* 7 */
 const D=X.filter(x=>x.sd==="D"),L7=urut(per(D,x=>x.code)),a7=pc(sum(D,"r"),sum(D,"p")),m7=ALL?(D.length?{c:"ALL",p:sum(D,"p"),r:sum(D,"r"),v:a7}:null):L7.find(o=>o.c===S),ax7=axis(L7.length?L7.map(o=>o.v):[0,100]);
 const dipa=(()=>{const AD=typeof ADKS!=="undefined"&&ADKS;if(!AD)return 0;const ls=ALL?Object.keys(AD).map(k=>AD[k]):[AD[S]];return ls.filter(Boolean).reduce((t,a)=>t+a.items.filter(i=>i[11]==="D").reduce((u,i)=>u+Number(i[9]||0),0),0)})();
 const p7={type:"rank",no:"7",a:"BELANJA PNBP",b:String(meta.thang||2026),ts:T(5),sub:"Realisasi belanja bersumber PNBP terhadap alokasi Maksimum Pencairan (MP)",bl:"Rata-rata Kanwil",bv:f2(a7),per:tg,src:"Sumber: Progres Kinerja "+tg+" (MyIntress, Monitoring MP PNBP)"};
 if(m7){let nn="";const bD=ALL?(B&&B.satD?Object.keys(B.satD).reduce((t,k)=>[t[0]+B.satD[k][0],t[1]+B.satD[k][1]],[0,0]):null):(B&&B.satD&&B.satD[S]);const note=ALL?[["Realisasi belanja PNBP gabungan "],G6(f2(m7.v)),[" dari alokasi MP "],G6(rj(m7.p))]:[["Realisasi "+lblk+" "],G6(Math.abs(m7.v-a7).toFixed(2).replace(".",",")+" poin di "+(m7.v>=a7?"atas":"bawah")),[" rata-rata Kanwil ("+f2(a7)+")"]];
  if(bD&&bD[0]>0){const d=m7.v-pc(bD[1],bD[0]);note.push([", "+(d>=0?"naik ":"turun ")]);note.push(G6(Math.abs(d).toFixed(2).replace(".",",")+" poin"));note.push([" sejak "+tgm(B.d)])}
  note.push([". Sisa MP "]);note.push(G6(rj(m7.p-m7.r)));note.push([" perlu dioptimalkan."]);
  p7.card={title:CT,big:f2(m7.v),col:warna(m7.v,[95,90,80]),sub:rankSub("realisasi belanja PNBP terhadap MP",L7.indexOf(m7)+1,L7.length||0),rows:[["Realisasi PNBP",rj(m7.r)],["Alokasi MP",rj(m7.p)],["Pagu PNBP (DIPA)",dipa?rj(dipa):"-"],["Sisa MP",rj(m7.p-m7.r),RED]],notep:note};
  p7.rank={title:"Realisasi Belanja PNBP terhadap Alokasi MP · "+L7.length+" Satker",list:L7.map(o=>({n:short(o.c),v:o.v,t:f2(o.v),col:warna(o.v,[95,90,80]),me:!ALL&&o.c===S})),avg:a7,lo:ax7[0],hi:ax7[1],legend:[[GRN,"≥ 95%"],[LGR,"90–95%"],[ORG,"80–90%"],[RED,"< 80%"],[NV,"rata-rata "+f2(a7)]]}}
 else{p7.card={title:CT,big:"N/A",col:ORG,sub:[[["tidak ada belanja PNBP",null,600]]],rows:[["Realisasi PNBP","-"],["Alokasi MP","-"],["Sisa MP","-"]],notep:[["Tidak ada alokasi belanja PNBP pada data."]]};p7.rank={title:"Realisasi Belanja PNBP terhadap Alokasi MP",list:[],avg:null,lo:0,hi:100,legend:[[GRN,"≥ 95%"],[LGR,"90–95%"],[ORG,"80–90%"],[RED,"< 80%"]]}}
 pages.push(p7);
 /* 8 */
 const K=per(me,x=>x.u+"|"+x.kg).sort((a,b)=>{const u=a.c.split("|")[0],w=b.c.split("|")[0];return UO(u||"")%100-UO(w||"")%100||a.c.localeCompare(b.c)});K.sort((a,b)=>(a.c.startsWith("Tata")?1:0)-(b.c.startsWith("Tata")?1:0));
 const K6=K.filter(o=>o.v<60),n8=K6.length;
 const note8=n8?[G6(n8+" kegiatan"),[" masih di bawah 60% dengan sisa "],G6(rj(sum(K6,"p")-sum(K6,"r")))].concat(n8===1?[[": "],G6(String(M.KEG[K6[0].c.split("|")[1]]||K6[0].c.split("|")[1])),[" ("+f2(K6[0].v)+")."]]:[["."]]):[["Tidak ada kegiatan dengan realisasi di bawah 60%."]];
 pages.push({type:"kegiatan",no:"8",a:"REALISASI KEGIATAN",b:"PER SEKSI",ts:T(6),sub:lbl+" · realisasi basis SP2D per "+tg,bl:"Kegiatan aktif",bv:K.length+" kegiatan",per:tg,src:srcSP2,
  title:"Realisasi per Kegiatan · terhadap pagu efektif (basis SP2D)",cy0:221,pitch:Math.min(48.2,482/Math.max(1,K.length)),
  items:K.map(o=>{const[u,kg]=o.c.split("|");return{u,k:String(M.KEG[kg]||kg).slice(0,70),p:rj(o.p),v:o.v,t:f2(o.v),col:warna(o.v,[90,80,60])}}),note:note8});
 /* 9 */
 const SF=SHAT3_FISIK&&SHAT3_FISIK.rows||{},E9=Object.entries(SF).filter(([c,v])=>v.tf>0&&c!=="431705"),L9=urut(E9.map(([c,v])=>({c,v:pc(v.d54,v.tf)}))),a9=pc(E9.reduce((t,[,v])=>t+v.d54,0),E9.reduce((t,[,v])=>t+v.tf,0)),m9=ALL?(E9.length?E9.reduce((t,[,v])=>({tf:t.tf+Number(v.tf||0),d54:t.d54+Number(v.d54||0)}),{tf:0,d54:0}):null):SF[S],ax9=axis(L9.length?L9.map(o=>o.v):[0,100]);
 const dS=SHAT3_FISIK&&SHAT3_FISIK.meta?parseTs(SHAT3_FISIK.meta.ts):null,tgSh=dS?tgl(dS):"–";
 const p9={type:"rank",no:"9",a:"SHAT PTSL",b:String(meta.thang||2026),ts:T(7),sub:"Perkembangan kuantitas SHAT PTSL: target dan K1",bl:"Capaian Sulsel",bv:L9.length?f2(a9):"-",per:tgSh,src:"Sumber: Data Fisik SHAT ASN Kategori 3 ("+(dS?tglS(dS):"–")+")"};
 const nb=x=>Math.round(x).toLocaleString("id-ID")+" bidang";
 if(m9&&m9.tf>0){const v=pc(m9.d54,m9.tf),pot=Math.max(0,m9.tf-m9.d54);const mn=ALL?null:L9.find(q=>q.c===S);const idx=mn?L9.findIndex(o=>o.v===mn.v)+1:0,sama=mn?L9.filter(o=>o.v===v).length-1:0;
  p9.card={title:CT,big:f2(v),col:warna(v,[99.5,90,60]),sub:rankSub("capaian K1 SHAT PTSL",idx,L9.length,sama>0?"(bersama "+sama+" Kantah)":null),rows:[["Target SHAT",nb(m9.tf)],["K1 (sertipikat terbit)",nb(m9.d54),GRN],["Potensi K1 (belum)",nb(pot)]],
   notep:pot?[["Masih "],G6(nb(pot)),[" yang perlu diselesaikan menjadi K1."]]:[["Seluruh "],G6(nb(m9.tf)),[" target SHAT "+lblk+" telah mencapai K1."]]};
  p9.rank={title:"Capaian K1 SHAT PTSL terhadap Target · "+L9.length+" Kantah",x0:905,list:L9.map(o=>({n:short(o.c),v:o.v,t:f2(o.v),col:warna(o.v,[99.5,90,60]),me:!ALL&&o.c===S})),avg:a9,lo:ax9[0],hi:ax9[1],legend:[[GRN,"100%"],[LGR,"90–99%"],[ORG,"60–90%"],[RED,"< 60%"],[NV,"rata-rata "+f2(a9)]]}}
 else{p9.card={title:CT,big:"N/A",col:ORG,sub:[[[KW?"tidak ada target SHAT PTSL":"data fisik belum tersedia",null,600]]],rows:[["Target SHAT","-"],["K1 (sertipikat terbit)","-"],["Potensi K1 (belum)","-"]],notep:[[KW?"Target SHAT PTSL hanya dimiliki Kantah, tidak ada pada Kanwil.":"Data fisik belum tersedia di menu SHAT ASN Kategori 3."]]};p9.rank={title:"Capaian K1 SHAT PTSL terhadap Target",x0:905,list:[],avg:null,lo:0,hi:100,legend:[[GRN,"100%"],[LGR,"90–99%"],[ORG,"60–90%"],[RED,"< 60%"]]}}
 pages.push(p9);
 return{kota,bsr,nama,jab,perAkhir:tg,pages,nm:ALL?"Kantah se-SULSEL":(KW?"Kanwil Sulsel":nm)};
}
/* Aset berat (font Inter + foto sampul/penutup, ±290 KB) tinggal di berkas
   PaparanFont dan baru diunduh saat Paparan dipakai. Bila berkas itu masih
   di-include langsung dari Index (pemasangan lama), aset sudah ada dan
   pemuatan ini dilewati. */
   let _asetP=null;
   function asetSiap(){return !!(window.PPFN&&window.PPFN.I900&&window.PPI&&window.PPI.a)}
   function muatAset(){return asetSiap()?Promise.resolve():Promise.resolve();}
   window.paparanMuatAset=muatAset;
   function aset(){const I=window.PPI;return{foto:"data:image/jpeg;base64,"+I.a,foto2:"data:image/jpeg;base64,"+I.b,logo2:"data:image/jpeg;base64,"+I.c,logo:window.PP_LOGO}}
function pdfBaru(){
 if(!window.PPFN||!window.PPFN.I900)throw new Error("Font Paparan belum termuat. Pastikan file Paparan terbaru terpasang.");
 const d=new window.jspdf.jsPDF({orientation:"landscape",unit:"pt",format:[1152,648]});
 Object.entries(window.PPFN||{}).forEach(([k,b])=>{d.addFileToVFS(k+".ttf",b);d.addFont(k+".ttf",k,"normal")});return d}
async function buat(S,nama,jab,bs){
 await muatAset();
 const d=pdfBaru(),M2=susun(S,nama,jab,bs||[]);
 window.PaparanCore.lukis(d,M2,aset());
 d.save("Monev_"+M2.nm.replace(/\W+/g,"_")+".pdf");
}
async function buatPptx(S,nama,jab,bs){
 await muatAset();
 const M2=susun(S,nama,jab,bs||[]),r=window.PaparanPptx.rekam(pdfBaru());
 window.PaparanCore.lukis(r.d,M2,aset());
 const pres=new PptxGenJS();window.PaparanPptx.tulis(pres,r.ops);
 await pres.writeFile({fileName:"Monev_"+M2.nm.replace(/\W+/g,"_")+".pptx"});
}
function buka(){
 let s={};try{s=JSON.parse(localStorage.getItem("dsb_monev"))||{}}catch(e){}
 const g=document.createElement("dialog"),inp="display:block;width:100%;box-sizing:border-box;margin:4px 0 12px;padding:8px";
 g.style.cssText="border:0;border-radius:12px;padding:20px;width:min(360px,92vw);background:var(--surface);color:var(--text)";
 g.innerHTML=`<h3 style="margin:0 0 12px">Unduh Paparan Monev <small style="font-weight:400;opacity:.6">v2</small></h3><label>Satker<select id="m-s" style="${inp}"><option value="ALL">Seluruh Satker (Kantah se-SULSEL)</option>${SAT.filter(x=>String(x[0])==="431705").map(x=>`<option value="${x[0]}">${esc(x[1])}</option>`).join("")}${SAT.filter(x=>String(x[0])!=="431705").map(x=>`<option value="${x[0]}">${esc(x[1])}</option>`).join("")}</select></label><label>Format<select id="m-f" style="${inp}"><option value="pdf">PDF</option><option value="pptx">PowerPoint (.pptx, bisa diedit)</option></select></label><label>Disampaikan oleh<input id="m-n" style="${inp}"></label><label>Jabatan<input id="m-j" style="${inp}"></label><button type="button" class="btn sm pri" id="m-ok">Unduh</button> <button type="button" class="btn sm" id="m-x">Batal</button>`;
 document.body.appendChild(g);const q=i=>g.querySelector(i);
 const pilih=st.f.sat.size===1?[...st.f.sat][0]:s.s;if(pilih&&pilih!=="431705")q("#m-s").value=pilih;
 q("#m-f").value=s.f==="pptx"?"pptx":"pdf";q("#m-n").value=s.n||"Ridwan, S.SiT., C.Med.";q("#m-j").value=s.j||"Kepala Bagian Tata Usaha";
 g.addEventListener("close",()=>g.remove());q("#m-x").onclick=()=>g.close();
 q("#m-ok").onclick=async()=>{const o={s:q("#m-s").value,n:q("#m-n").value,j:q("#m-j").value,f:q("#m-f").value};try{localStorage.setItem("dsb_monev",JSON.stringify(o))}catch(e){}
  const btn=q("#m-ok");btn.disabled=true;btn.textContent="Menyiapkan…";
  try{await Promise.all([lib(JSPDF,hasPdf),muatAset(),o.f==="pptx"?lib(PPTX,hasPpt):Promise.resolve()]);const bs=await baselines(o.s);g.close();if(o.f==="pptx")await buatPptx(o.s,o.n,o.j,bs);else await buat(o.s,o.n,o.j,bs)}catch(e){console.error(e);g.close();toast("Gagal membuat paparan: "+esc(e.message),true)}};
 g.showModal();
}
["paparan","mob-paparan-btn"].forEach(function(id){var b=document.getElementById(id);if(b)b.onclick=buka});
window.buatMonev=function(S,n,j,bs,fmt){return fmt==="pptx"?buatPptx(S,n,j,bs):buat(S,n,j,bs)};window.paparanSusun=susun;
})();

