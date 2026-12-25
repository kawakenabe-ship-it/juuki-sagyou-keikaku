[Uploading index.html…]()
<!DOCTYPE html>
<html lang="ja"><head><meta charset="utf-8"><title>重機の作業計画</title>
<meta name="claude:search" content="車両系建設機械の作業計画・指示書をつくるページ。図面のPDFや現場写真を取り込み、その上でバックホウ、ホイールローダー、ダンプ、誘導員などを動かし、運行経路と作業範囲、立入禁止区域を描く。計画の項目を入力し、同じ配置を立体図でも見られ、図と合わせてA3横1枚に印刷できる。">
<meta name="viewport" content="width=device-width,initial-scale=1">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=BIZ+UDPGothic:wght@400;700&display=swap">
<style>
:root{color-scheme:light dark;--bg:light-dark(#e9eef4,#0f1c2b);--card:light-dark(#fff,#1a2a3c);--ink:light-dark(#14263a,#eef3f8);--soft:light-dark(#4d6075,#aebdcd);--line:light-dark(#c4d0dd,#36495e);--navy:light-dark(#1b3b5f,#1b3b5f);--act:light-dark(#1f5c99,#8fc3f5);--on:light-dark(#fff,#0f1c2b);--red:light-dark(#c3272b,#ff9189)}
:root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}
*{box-sizing:border-box;min-width:0}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.55 "BIZ UDPGothic","Hiragino Sans","Yu Gothic",Meiryo,sans-serif;overflow-x:clip}
button,input,select,textarea{font:inherit;color:inherit}
button,.btn{min-height:44px;padding:0 14px;border:1px solid var(--line);border-radius:8px;background:var(--card);cursor:pointer;display:inline-flex;align-items:center;justify-content:center;text-decoration:none;color:inherit}
button:hover,.btn:hover{border-color:var(--act)}button:disabled{opacity:.4;cursor:default}
button[aria-pressed=true],button.main{background:var(--act);border-color:var(--act);color:var(--on);font-weight:700}
button.del{background:var(--red);border-color:var(--red);color:var(--on)}
input,select,textarea{width:100%;min-height:44px;padding:8px 10px;border:1px solid var(--line);border-radius:8px;background:var(--card)}
:focus-visible{outline:3px solid light-dark(#f0932b,#ffc078);outline-offset:2px}
[hidden]{display:none!important}
.wrap{max-width:1500px;margin:auto;padding:0 16px}.row{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
.soft{color:var(--soft);font-size:14px}h2{font-size:20px;line-height:1.3;margin:0 0 10px}p{margin:0 0 8px}
@media (prefers-reduced-motion:reduce){*,*::before,*::after{animation:none!important;transition:none!important}}
</style></head><body>
<style>
header{background:var(--navy);color:#fff;padding-block:14px}
header h1{font-size:30px;line-height:1.1;margin:0;margin-right:auto}
header button,header .btn{background:#ffffff1c;border-color:#ffffff55;color:#fff}header .main{background:#fff;color:#1b3b5f;border-color:#fff}
.tabs{display:flex;gap:8px;padding-block:14px}.tabs button{flex:1;max-width:260px}
</style>
<header><div class="wrap row"><h1>重機の作業計画</h1>
<button id="undo">元に戻す</button><button id="redo">やり直す</button><button id="fsave">計画を保存</button><button id="fload">計画を開く</button><button id="prt" class="main">A3で印刷</button></div></header>
<input type="file" id="fimg" accept="image/*,application/pdf,.pdf" hidden><input type="file" id="fxls" accept=".xlsx,.xlsm,.xls" hidden><input type="file" id="fjson" accept=".json,application/json" hidden>
<div class="wrap">
<div class="tabs"><button data-tab="fig" aria-pressed="true">図をつくる</button><button data-tab="form" aria-pressed="false">計画・指示書</button></div>
<p id="st" role="status" class="soft"></p>
<style>
#fig{display:grid;grid-template-columns:minmax(0,1fr) 330px;gap:14px;align-items:start;padding-bottom:28px}
.card{background:var(--card);border-radius:12px;padding:14px}
.stage{position:relative;border-radius:12px;overflow:hidden;background:#fff;border:1px solid var(--line)}
#cv{display:block;width:100%;height:min(70vh,760px);min-height:400px;touch-action:none;user-select:none;-webkit-user-select:none;background:#dfe4ea}
.zoom{position:absolute;right:8px;top:8px;display:flex;gap:4px}.vw{position:absolute;left:8px;top:8px;display:flex;flex-wrap:wrap;gap:4px;max-width:calc(100% - 190px)}#yw{display:flex;gap:4px}.vw button{padding:0 12px}.vw button:not([aria-pressed=true]){background:#fff;color:#14263a;border-color:#c4d0dd}
.zoom button{background:#fff;color:#14263a;border-color:#c4d0dd;min-width:44px;padding:0 10px}
#guide{position:absolute;left:8px;right:8px;bottom:8px;background:#14263af2;color:#fff;border-radius:10px;padding:10px 12px;display:flex;flex-wrap:wrap;gap:8px;align-items:center}
#guide span{flex:1 1 220px}#guide button{background:#fff;color:#14263a}#guide input{width:110px;background:#fff;color:#14263a}
.tools{display:grid;gap:10px;margin-bottom:12px}.tools .row>b{flex:0 0 74px;font-size:14px}
.tools span.row{flex:1 1 0}
.side{display:grid;gap:14px}.g2{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px;margin-bottom:10px}label{font-size:14px;display:block}
#warn{margin:0;padding-left:1.2em}#warn li{margin-bottom:5px}#warn .r{color:var(--red);font-weight:700}
[data-it],[data-v],[data-s]{cursor:grab}[data-x]{cursor:pointer}.draw,.draw *{cursor:crosshair!important}
@media(max-width:1000px){#fig{grid-template-columns:minmax(0,1fr)}header h1{flex:1 0 100%;font-size:26px}.tools .row>b{flex-basis:100%}#cv{height:62vh}}
@media(max-width:700px){.tools{gap:4px}.tools .row{flex-wrap:nowrap;overflow-x:auto;padding:3px}.tools .row>b{flex:0 0 58px;font-size:13px}.tools span.row{overflow:visible;flex:none;padding:0}.tools button{flex:none}.tools .soft{display:none}#cv{height:56vh}}
.over{outline:4px dashed #f0932b;outline-offset:-6px}
</style>
<div id="fig">
<div>
<div class="tools">
<div class="row"><b>図面</b><button id="imp" class="main">図面・写真を取り込む</button><button id="cal">縮尺を合わせる</button><button id="rot">図面を90°回す</button><button id="blank">白紙にする</button></div>
<div class="row"><b>作業番号</b><span id="works" class="row"></span></div>
<div class="row"><b>重機</b><span id="mach" class="row"></span></div>
<div class="row"><b>人・設備</b><span id="gear" class="row"></span></div>
<div class="row"><b>描く</b><button data-m="route">運行経路</button><button data-m="area">作業範囲</button><button data-m="ban">立入禁止区域</button><button data-m="text">文字</button></div>
</div>
<div class="stage" id="stage"><svg id="cv" role="group" aria-label="作業計画の図"><g id="root"><image id="bg" preserveAspectRatio="none"/><g id="ov"></g></g><g id="ov3"></g><g id="bar"></g></svg>
<div class="vw"><button data-3="" aria-pressed="true">平面図</button><button data-3="1" aria-pressed="false">立体図</button><span id="yw" hidden><button data-y="-30">↺ 向き</button><button data-y="30">向き ↻</button></span></div>
<div class="zoom"><button data-z="1.3" aria-label="拡大">＋</button><button data-z="0.77" aria-label="縮小">−</button><button data-z="0">全体</button></div>
<div id="guide" hidden></div></div>
</div>
<div class="side">
<section class="card"><h2 id="nm">部品を選んでください</h2><p id="none" class="soft">掴むと移動、赤い丸で向き、青い丸で旋回と腕の伸びを変えます。黒い×で消えます。</p><div id="ed"></div></section>
<section class="card"><h2>確認すること</h2><ul id="warn"></ul><p class="soft" id="sc"></p></section>
</div></div>
<style>
#form{display:grid;gap:14px;padding-bottom:32px}.g{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:10px}
.w3{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}.w3>div{border:1px solid var(--line);border-top:6px solid var(--c);border-radius:10px;padding:12px;display:grid;gap:10px;align-content:start}
.seg{display:flex;flex-wrap:wrap;gap:4px}.seg button{padding:0 10px;font-size:14px}.pp{display:grid;grid-template-columns:120px minmax(0,1fr) minmax(0,1fr);gap:6px;align-items:center;margin-bottom:6px;font-size:14px}
.ck{display:flex;gap:10px;align-items:center;padding:6px 0;border-top:1px solid var(--line);font-size:15px;min-height:44px}.ck input{width:24px;min-height:24px;flex:none}
@media(max-width:900px){.w3{grid-template-columns:minmax(0,1fr)}}@media(max-width:520px){.pp{grid-template-columns:minmax(0,1fr) minmax(0,1fr)}.pp>span{grid-column:1/-1}}
</style>
<div id="form" hidden></div>
</div>
<style>#paper{display:none}@media print{@page{size:A3 landscape;margin:0}body{background:#fff}body>*:not(#paper){display:none!important}#paper{display:block;-webkit-print-color-adjust:exact;print-color-adjust:exact}#paper>svg{display:block;width:420mm;height:296.5mm}}</style><div id="paper"></div>
<script>
{
const $=i=>document.getElementById(i),R=Math.PI/180,f=n=>+(+n).toFixed(2),esc=s=>String(s??'').replace(/[&<>"']/g,c=>'&#'+c.charCodeAt()+';'),all=(q,r=document)=>[...r.querySelectorAll(q)];
const NO=['共通','①','②','③'],COL=['#4d6075','#1668b8','#c25a00','#2d7d46'],lib=u=>new Promise((ok,no)=>{const s=document.createElement('script');s.src=u;s.onload=ok;s.onerror=()=>no(Error('lib'));document.head.append(s)});
// 寸法はすべて仮の値（m）。w幅 l長さ R最大作業半径
const TY={bh25:{n:'0.25BH',g:'m',kind:'バックホウ',cap:'0.25㎥級',w:2.35,l:2.9,R:6.4},bh45:{n:'0.45BH',g:'m',kind:'バックホウ',cap:'0.45㎥級',w:2.5,l:3.6,R:8.3},wl:{n:'ホイールローダー',g:'m',kind:'ホイールローダー',cap:'',w:2.3,l:6.2},
carrier:{n:'キャリアダンプ',g:'m',kind:'不整地運搬車',cap:'',w:2.2,l:4.6},dump4:{n:'4tダンプ',g:'m',w:2.2,l:6},dump10:{n:'10tダンプ',g:'m',w:2.5,l:7.8},
guide:{n:'誘導員',g:'g',p:'#2d9d55',w:.6,l:.6},watch:{n:'監視員',g:'g',p:'#e0a800',w:.6,l:.6},man:{n:'作業員',g:'g',p:'#5d7285',w:.6,l:.6},bari:{n:'バリケード',g:'g',w:1.2,l:.45},cone:{n:'カラーコーン',g:'g',w:.4,l:.4},sign:{n:'看板',g:'g',w:1.4,l:.3},plate:{n:'敷鉄板',g:'g',w:1.52,l:6.1}};
const GC=[['bar','バー'],['cone','カラーコーン'],['sign','看板'],['bari','バリケード'],['rope','ロープ'],['watch','監視員']];
const CK=['車両系建設機械の運行経路・作業の方法を周知したか','共同作業者は確認したか','作業開始前の点検をし、点検表を提出したか','誘導員・監視員の指名時、合図方法を確認したか','床面状態を確認し、適切に養生したか','立入禁止措置はしたか（特に、他の作業との境界）','傾斜地駐車は歯止めをしたか','離席時はキーを抜き、駐車ブレーキをかけたか','作業装置（バケット等）に乗車しなかったか（させなかったか）','用途外使用はなかったか。やむを得ない場合の作業計画・指示は'],IR='イロハニホヘトチリヌ',PP=['作業責任者','誘導者','監視員','立入禁止措置者','運転者'];
const today=()=>{const d=new Date;return[d.getFullYear(),d.getMonth()+1,d.getDate()].map(n=>String(n).padStart(2,'0')).join('-')},jp=s=>{const m=/^(\d+)-(\d+)-(\d+)$/.exec(s||'');return m?`令和${m[1]-2018}年${+m[2]}月${+m[3]}日`:'令和　　年　　月　　日'};
const wk=(name,kind,cap)=>({name,kind,cap,from:'08:00',to:'17:00',mat:'',soil:'普通',lev:'有',levN:'不陸整正',dirt:'無',dirtK:'',g:{bar:false,cone:false,sign:false,bari:false,rope:false,watch:false}});
const first=()=>({f:{koji:'',place:'',type:'',moto:'',kyo:'',made:today(),day:today(),tanto:'',resp:'',order:'・作業開始前の機械点検、点検表の提出\n・作業半径内立入禁止、上下作業の禁止\n・合図方法の確認・徹底（運転者・誘導員・監視員）\n・有資格者の配置確認、用途外使用の禁止\n・始業前・降雨後の地山点検、降雨時は作業中止\n・傾斜地駐車は歯止め、離席時はキー抜き・ブレーキ\n・作業前ミーティング・KY活動の実施',driver:'',lic:'',free:''},
 w:[wk('0.25BH 掘削・整地','バックホウ','0.25㎥級'),wk('0.45BH 掘削・積込','バックホウ','0.45㎥級'),wk('ホイールローダー 運搬・積込','ホイールローダー','')],p:PP.map(()=>({n:'',c:''})),ck:CK.map(()=>false),
 img:{id:'',w:1600,h:1200,mpp:.025,set:true},lab:false,yaw:-20,p3:true,items:[{id:'a',t:'bh25',k:1,x:430,y:380,r:90,s:60,b:4.6,w:2.35,l:2.9,R:6.4},{id:'b',t:'bh45',k:2,x:1130,y:470,r:0,s:-40,b:6,w:2.5,l:3.6,R:8.3},{id:'c',t:'wl',k:3,x:760,y:960,r:80,w:2.3,l:6.2}],
 shapes:[{id:'d',m:'route',k:3,both:true,pts:[[900,950],[1180,930],[1420,1010]]}]});
// 読み込んだ値の形をそろえる
const num=(v,a,b,d)=>typeof v!=='boolean'&&v!==''&&v!=null&&Number.isFinite(+v)?Math.min(b,Math.max(a,+v)):d,str=(v,n=200)=>typeof v==='string'||typeof v==='number'?String(v).slice(0,n):'',one=(v,a,d)=>a.includes(v)?v:d;
const clean=o=>{const d=first();o=o&&typeof o==='object'?o:{};const F=o.f||{};for(const k in d.f)if(k in F)d.f[k]=str(F[k],k==='order'||k==='free'?2000:120);
 d.w=d.w.map((w,i)=>{const q=o.w?.[i]||{},r={...w};for(const k of['name','kind','cap','mat','levN','dirtK'])if(k in q)r[k]=str(q[k],80);for(const k of['from','to'])if(/^\d\d:\d\d$/.test(q[k]))r[k]=q[k];r.soil=one(q.soil,['堅固','普通','軟弱',''],w.soil);r.lev=one(q.lev,['有','無',''],w.lev);r.dirt=one(q.dirt,['有','無',''],w.dirt);r.g={};for(const[k]of GC)r.g[k]=q.g?.[k]===true;return r});
 d.p=PP.map((_,i)=>({n:str(o.p?.[i]?.n,60),c:str(o.p?.[i]?.c,60)}));d.ck=CK.map((_,i)=>o.ck?.[i]===true);d.lab=o.lab===true;d.yaw=num(o.yaw,-1e5,1e5,-20);d.p3=o.p3!==false;
 const g=o.img||{};d.img={id:str(g.id,40).replace(/\W/g,''),w:num(g.w,50,20000,1600),h:num(g.h,50,20000,1200),mpp:num(g.mpp,1e-5,100,.025),set:g.set===true};
 const id=(q,n)=>'n'+n+'_'+str(q.id,40).replace(/\W/g,'').slice(-8),xy=v=>num(v,-1e5,1e5,0);
 if(Array.isArray(o.items))d.items=o.items.filter(i=>i&&Object.hasOwn(TY,i.t)).slice(0,300).map((i,n)=>{const T=TY[i.t],r={id:id(i,n),t:i.t,k:num(i.k,0,3,0)|0,x:xy(i.x),y:xy(i.y),r:xy(i.r),w:num(i.w,.1,30,T.w),l:num(i.l,.1,30,T.l)};if(T.R)Object.assign(r,{s:xy(i.s),R:num(i.R,1,40,T.R),b:num(i.b,.5,40,T.R*.7)});return r});
 if(Array.isArray(o.shapes))d.shapes=o.shapes.filter(q=>q&&['route','ban','area','text'].includes(q.m)&&Array.isArray(q.pts)&&q.pts.length).slice(0,200).map((q,n)=>({id:'s'+id(q,n),m:q.m,k:num(q.k,0,3,0)|0,both:q.both===true,s:str(q.s,60),pts:q.pts.slice(0,200).map(p=>[xy(p?.[0]),xy(p?.[1])])}));
 return d};
let S=first(),IM={},sel=null,cur=1,mode='',dr=[],undo=[],redo=[],three=false,V={z:1,x:0,y:0},VO={z:1,x:0,y:0};
const it=()=>S.items.find(i=>i.id===sel),sh=()=>S.shapes.find(i=>i.id===sel),nid=()=>'q'+Date.now().toString(36)+Math.random().toString(36).slice(2,6);
// ---- 形を描く（原点中心・上が前・単位m）
const sk='stroke="#1d2730" stroke-width=".06" stroke-linejoin="round"',rc=(x,y,w,h,c,r=0,a=sk)=>`<rect x="${f(x)}" y="${f(y)}" width="${f(w)}" height="${f(h)}" rx="${r}" fill="${c}" ${a}/>`;
const draw1={bh:i=>{const a=i.w/2,b=i.l/2,t=i.w*.2,B=i.b,y0=-b*.35,m=-(B*.52);let tr='';for(const x of[-a,a-t]){tr+=rc(x,-b,t,b*2,'#3c444b',.12);for(let y=-b+.3;y<b;y+=.35)tr+=`<path d="M${f(x)} ${f(y)}h${f(t)}" stroke="#77818a" stroke-width=".05"/>`}
  return`<g transform="rotate(${f(i.r)})">${tr}${rc(-a+t,-b*.45,i.w-2*t,b*.9,'#59636b')}</g><g transform="rotate(${f(i.s)})"><path d="M${-a*.92} ${f(-b*.5)}H${f(a*.92)}V${f(b*.5)}Q0 ${f(b*1.12)} ${f(-a*.92)} ${f(b*.5)}Z" fill="#f2b01e" ${sk}/>${rc(-a*.84,-b*.5,a*.72,b*.72,'#bfe0f2',.08)}${rc(-a*.05,b*.1,a*.85,b*.35,'#d99a12',.05)}
  <path d="M${f(a*.02)} ${f(y0)}L${f(a*.08)} ${f(m)}H${f(a*.3)}L${f(a*.36)} ${f(y0)}Z" fill="#f2b01e" ${sk}/><path d="M${f(a*.1)} ${f(m+.25)}V${f(-B+.45)}H${f(a*.28)}V${f(m+.25)}Z" fill="#dd9d14" ${sk}/><path d="M${f(a*.19-.42)} ${f(-B+.5)}H${f(a*.19+.42)}V${f(-B+.06)}l-.14 -.12l-.14 .12l-.14 -.12l-.14 .12l-.14 -.12l-.14 .12Z" fill="#4c565e" ${sk}/></g>`},
 wl:i=>{const a=i.w/2,b=i.l/2;let s='';for(const x of[-a,a-.5])for(const y of[-b*.5,b*.3])s+=rc(x,y,.5,b*.42,'#2c3338',.12);return s+rc(-a*.62,-b*.1,a*1.24,b*1.05,'#f2b01e',.15)+rc(-a*.5,-b*.62,a,b*.55,'#d99a12',.1)+rc(-a*.5,-b*.05,a,b*.42,'#bfe0f2',.1)+`<path d="M${f(-a*.3)} ${f(-b*.5)}V${f(-b*.8)}M${f(a*.3)} ${f(-b*.5)}V${f(-b*.8)}" stroke="#d99a12" stroke-width=".22"/>`+rc(-a,-b,a*2,b*.24,'#4c565e',.05)},
 carrier:i=>{const a=i.w/2,b=i.l/2;return rc(-a,-b,i.w*.2,i.l,'#3c444b',.12)+rc(a-i.w*.2,-b,i.w*.2,i.l,'#3c444b',.12)+rc(-a*.85,-b*.3,a*1.7,b*1.25,'#8b7355',.05)+rc(-a*.85,-b*.96,a*1.7,b*.6,'#f2b01e',.1)+rc(-a*.7,-b*.88,a*.75,b*.44,'#bfe0f2',.06)},
 dump:i=>{const a=i.w/2,b=i.l/2;return rc(-a,-b*.42,i.w,b*1.42,'#4f7ea8',.05)+rc(-a*.86,-b*.34,a*1.72,b*1.26,'#8b7355',.05)+rc(-a*.95,-b,a*1.9,b*.52,'#f4f6f8',.15)+rc(-a*.82,-b*.93,a*1.64,b*.2,'#bfe0f2',.06)},
 man:i=>{const c=TY[i.t].p,a=i.w/2;return`<ellipse rx="${f(a*1.25)}" ry="${f(a*.62)}" fill="${c}" ${sk.replace('.06','.05')}/><circle cy="${f(-a*.05)}" r="${f(a*.55)}" fill="#fff" ${sk.replace('.06','.05')}/>`+(i.t==='guide'?`<path d="M${f(a*1.05)} 0V${f(-a*2)}h${f(a*1.2)}v${f(a*.85)}h${f(-a*1.2)}" fill="#d0353b" ${sk.replace('.06','.05')}/>`:i.t==='watch'?`<path d="M${f(-a*.9)} ${f(-a*.6)}L0 ${f(-a*2.3)}L${f(a*.9)} ${f(-a*.6)}Z" fill="#e0a80066" stroke="#8a6700" stroke-width=".04"/>`:'')},
 bari:i=>rc(-i.w/2,-i.l/2,i.w,i.l,'#fff',.04)+[0,1,2,3].map(n=>rc(-i.w/2+i.w*(n/4+.02),-i.l/2,i.w/8,i.l,'#e8891c',0,'')).join('')+rc(-i.w/2,-i.l/2,i.w,i.l,'none',.04),
 cone:i=>rc(-i.w/2,-i.w/2,i.w,i.w,'#d9402b',.04)+`<circle r="${f(i.w*.36)}" fill="#fff"/><circle r="${f(i.w*.2)}" fill="#d9402b"/>`,
 sign:i=>rc(-i.w/2,-i.l/2,i.w,i.l,'#5a4636',.03)+`<path d="M-.3 ${f(-i.l/2-.1)}h.6l-.3 -.45Z" fill="#c3272b"/>`,
 plate:i=>rc(-i.w/2,-i.l/2,i.w,i.l,'#97a3ad',.03)+`<path d="M${f(-i.w/2)} ${f(-i.l/2)}L${f(i.w/2)} ${f(i.l/2)}M${f(i.w/2)} ${f(-i.l/2)}L${f(-i.w/2)} ${f(i.l/2)}" stroke="#6d7982" stroke-width=".04"/>`};
const kindOf=t=>t.startsWith('bh')?'bh':t.startsWith('dump')?'dump':TY[t].p?'man':t;
// 小さい部品は、見える大きさまで拡大して描く
const mag=(i,u)=>TY[i.t].g==='m'||i.t==='plate'?1:Math.max(1,13*u*S.img.mpp/Math.max(i.w,i.l));
// ---- 図（u=画面1pxあたりの図面px）
const arrow=(p,q,u,c)=>{const a=Math.atan2(q[1]-p[1],q[0]-p[0])/R;return`<path d="M0 0L${-16*u} ${-8*u}L${-11*u} 0L${-16*u} ${8*u}Z" transform="translate(${f(q[0])} ${f(q[1])}) rotate(${f(a)})" fill="${c}" stroke="#fff" stroke-width="${u}"/>`};
const txt=(x,y,s,z,u,c='#14263a',a='')=>`<text x="${f(x)}" y="${f(y)}" font-size="${f(z*u)}" text-anchor="middle" font-weight="700" fill="${c}" stroke="#fff" stroke-width="${f(3.5*u)}" paint-order="stroke" stroke-linejoin="round" ${a}>${esc(s)}</text>`;
const badge=(x,y,k,u)=>`<circle cx="${f(x)}" cy="${f(y)}" r="${f(9*u)}" fill="${COL[k]}" stroke="#fff" stroke-width="${f(1.5*u)}"/><text x="${f(x)}" y="${f(y+4.3*u)}" font-size="${f(12*u)}" font-weight="700" text-anchor="middle" fill="#fff">${k}</text>`;
const scene=(u,o={})=>{const M=S.img.mpp,P=a=>a.map(p=>f(p[0])+','+f(p[1])).join(' '),id=o.id||'m';let h=`<defs><pattern id="ban${id}" width="${f(12*u)}" height="${f(12*u)}" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="${f(4*u)}" height="${f(12*u)}" fill="#d0202a" opacity=".5"/></pattern></defs>`,top='';
 if(!S.img.id){const st=1/M;let g='';for(let x=0,n=0;x<=S.img.w;x+=st,n++)g+=`<path d="M${f(x)} 0V${S.img.h}" stroke="#9db2c6" stroke-width="${f(u*(n%5?.4:1))}"/>`;for(let y=0,n=0;y<=S.img.h;y+=st,n++)g+=`<path d="M0 ${f(y)}H${S.img.w}" stroke="#9db2c6" stroke-width="${f(u*(n%5?.4:1))}"/>`;h+=`<rect width="${S.img.w}" height="${S.img.h}" fill="#fff"/>`+(S.img.w*M<=400?g:'')}
 const show=k=>!o.only||!k||k===o.only;
 for(const s of S.shapes){if(!show(s.k)||s.m==='text')continue;const c=s.m==='ban'?'#d0202a':COL[s.k],on=sel===s.id&&!o.print,n=s.pts.length,q=s.pts;
  if(s.m==='route'){h+=`<g data-s="${s.id}"><polyline points="${P(q)}" fill="none" stroke="transparent" stroke-width="${f(22*u)}"/><polyline points="${P(q)}" fill="none" stroke="#fff" stroke-width="${f(7*u)}" stroke-linejoin="round" opacity=".85"/><polyline points="${P(q)}" fill="none" stroke="${c}" stroke-width="${f((on?5:3.5)*u)}" stroke-dasharray="${f(12*u)} ${f(5*u)}" stroke-linejoin="round"/>${n>1?arrow(q[n-2],q[n-1],u,c)+(s.both?arrow(q[1],q[0],u,c):''):''}</g>`;if(n>1&&s.k)top+=badge((q[0][0]+q[1][0])/2,(q[0][1]+q[1][1])/2,s.k,u)}
  else h+=`<g data-s="${s.id}"><polygon points="${P(q)}" fill="${s.m==='ban'?`url(#ban${id})`:c+'2b'}" stroke="${c}" stroke-width="${f((on?4:2.5)*u)}" ${s.m==='area'?`stroke-dasharray="${f(9*u)} ${f(5*u)}"`:''}/></g>`;
  if(s.m!=='route'){const cx=q.reduce((t,p)=>t+p[0],0)/n,cy=q.reduce((t,p)=>t+p[1],0)/n;top+=s.m==='ban'?txt(cx,cy,'立入禁止',14,u,'#b3141d'):s.k?badge(cx,cy,s.k,u):''}}
 const L=S.items.filter(i=>show(i.k)).sort((a,b)=>(a.t==='plate'?0:TY[a.t].g==='m'?1:2)-(b.t==='plate'?0:TY[b.t].g==='m'?1:2));
 for(const i of L)if(i.R)h+=`<circle cx="${f(i.x)}" cy="${f(i.y)}" r="${f(i.R/M)}" fill="#d0202a14" stroke="#d0202a" stroke-width="${f(1.8*u)}" stroke-dasharray="${f(7*u)} ${f(4*u)}" pointer-events="none"/>`;
 const dw=()=>dr.length?`<g pointer-events="none"><polyline points="${P(mode==='ban'||mode==='area'?[...dr,dr[0]]:dr)}" fill="none" stroke="#c3272b" stroke-width="${f(3*u)}"/>${dr.map(p=>`<circle cx="${f(p[0])}" cy="${f(p[1])}" r="${f(6*u)}" fill="#c3272b" stroke="#fff" stroke-width="${f(2*u)}"/>`).join('')}</g>`:'',vx=s=>s.m==='text'?'':s.pts.map((p,n)=>`<g data-v="${n}"><circle cx="${f(p[0])}" cy="${f(p[1])}" r="${f(20*u)}" fill="transparent"/><circle cx="${f(p[0])}" cy="${f(p[1])}" r="${f(7*u)}" fill="#fff" stroke="#c3272b" stroke-width="${f(3*u)}"/></g>`).join('');
 if(o.flat){const i=it(),s=sh();if(!o.print){if(i)h+=`<circle cx="${f(i.x)}" cy="${f(i.y)}" r="${f(Math.max(i.w,i.l)*mag(i,u)/M/2+6*u)}" fill="none" stroke="#c3272b" stroke-width="${f(2.5*u)}" stroke-dasharray="${f(5*u)} ${f(4*u)}" pointer-events="none"/>`;if(s)h+=vx(s);h+=dw()}return h}
 for(const i of L){const g=mag(i,u),bh=kindOf(i.t)==='bh',hit=Math.max(16*u,Math.min(i.w,i.l)/2/M);h+=`<g data-it="${i.id}"><circle cx="${f(i.x)}" cy="${f(i.y)}" r="${f(hit)}" fill="transparent"/><g transform="translate(${f(i.x)} ${f(i.y)}) scale(${+(g/M).toFixed(4)})${bh?'':` rotate(${f(i.r)})`}">${(draw1[kindOf(i.t)])(i)}</g></g>`;
  if(TY[i.t].g==='m'&&i.k)top+=badge(i.x,i.y,i.k,u);if(S.lab)top+=txt(i.x,i.y+Math.max(TY[i.t].g==='m'?i.w/M*.8:0,12*u)+13*u,TY[i.t].n,12,u)}
 for(const s of S.shapes)if(s.m==='text'&&show(s.k))top+=`<g data-s="${s.id}">${txt(...s.pts[0],s.s||'文字',16,u,sel===s.id&&!o.print?'#c3272b':'#14263a')}</g>`;
 h+=`<g ${o.print?'':'style="pointer-events:none"'}>${top}</g>`.replaceAll('<g data-s','<g style="pointer-events:auto" data-s');
 if(!o.print){const i=it(),s=sh(),kn=knf(u);
  if(i){const e=knob(i,u),z=Math.max(i.w,i.l)*mag(i,u)/M/2+6*u;h+=`<circle cx="${f(i.x)}" cy="${f(i.y)}" r="${f(z)}" fill="none" stroke="#c3272b" stroke-width="${f(2*u)}" stroke-dasharray="${f(5*u)} ${f(4*u)}" pointer-events="none"/><path d="M${f(i.x)} ${f(i.y)}L${f(e[0])} ${f(e[1])}" stroke="#c3272b" stroke-width="${f(1.5*u)}" pointer-events="none"/>`+kn(e,'data-h="r"','#c3272b','↻')+kn([i.x+(e[0]<i.x?1:-1)*(z+16*u),i.y+z],'data-x="1"','#14263a','×');if(i.R){const b=boom(i);h+=kn(b,'data-h="s"','#1668b8','⇄')}}
  if(s){h+=vx(s);h+=kn([s.pts[0][0]-34*u,s.pts[0][1]-(s.m==='text'?5*u:0)],'data-x="1"','#14263a','×')}
  h+=dw()}
 return h};
const knf=u=>(p,a,c,t,r=12)=>`<g ${a}><circle cx="${f(p[0])}" cy="${f(p[1])}" r="${f(22*u)}" fill="transparent"/><circle cx="${f(p[0])}" cy="${f(p[1])}" r="${f(r*u)}" fill="${c}" stroke="#fff" stroke-width="${f(2*u)}"/><text x="${f(p[0])}" y="${f(p[1]+5*u)}" font-size="${f(14*u)}" text-anchor="middle" fill="#fff" pointer-events="none">${t}</text></g>`;
const knob=(i,u)=>{const d=Math.max(i.l/2*mag(i,u)/S.img.mpp+30*u,40*u),a=(i.r+(i.R?180:0))*R;return[i.x+Math.sin(a)*d,i.y-Math.cos(a)*d]};
const boom=i=>[i.x+Math.sin(i.s*R)*i.b/S.img.mpp,i.y-Math.cos(i.s*R)*i.b/S.img.mpp];
// ---- 立体図：図面を地面として斜めから見る（T=見下ろす角度）
const TT=40*R,sT=Math.sin(TT),cT=Math.cos(TT);
const pj=v=>{const c=Math.cos(S.yaw*R),n=Math.sin(S.yaw*R),M=S.img.mpp,P=(x,y,z=0)=>[v.x+v.s*(c*x-n*y),v.y+v.s*((n*x+c*y)*sT-z/M*cT)];P.r=(x,y)=>[c*x-n*y,n*x+c*y];P.inv=(X,Y)=>{const p=(X-v.x)/v.s,q=(Y-v.y)/v.s/sT;return[c*p+n*q,-n*p+c*q]};P.m=[v.s*c,v.s*n*sT,-v.s*n,v.s*c*sT,v.x,v.y];return P};
const fit3=(W,H,p=[16,16,30,16])=>{const P=pj({s:1,x:0,y:0}),z=3.5,a=[[0,0],[S.img.w,0],[S.img.w,S.img.h],[0,S.img.h]],q=[...a.map(k=>P(...k,0)),...a.map(k=>P(...k,z))],X=q.map(k=>k[0]),Y=q.map(k=>k[1]),x=Math.min(...X),y=Math.min(...Y),w=Math.max(...X)-x,h=Math.max(...Y)-y,s=Math.min((W-p[1]-p[3])/w,(H-p[0]-p[2])/h);return{s,x:p[3]+(W-p[1]-p[3]-w*s)/2-x*s,y:p[0]+(H-p[0]-p[2]-h*s)/2-y*s}};
const shade=(h,k)=>'#'+[1,3,5].map(i=>Math.round(Math.min(255,parseInt(h.slice(i,i+2),16)*k)).toString(16).padStart(2,'0')).join('');
// 手前と奥の順を決める
const front=(a,b)=>{if(a.z0>=b.z1-1e-6)return 1;if(b.z0>=a.z1-1e-6)return-1;let best=0,res=0;for(const o of[a,b])for(const k of[0,1]){const x=o.g[k+1][0]-o.g[k][0],y=o.g[k+1][1]-o.g[k][1],l=Math.hypot(x,y)||1;let n=[-y/l,x/l];if(n[1]<0)n=[-n[0],-n[1]];if(n[1]<=best)continue;const pr=g=>g.map(p=>p[0]*n[0]+p[1]*n[1]),A=pr(a.g),B=pr(b.g);if(Math.min(...A)>=Math.max(...B)-1e-6){best=n[1];res=1}else if(Math.min(...B)>=Math.max(...A)-1e-6){best=n[1];res=-1}}return res};
const topo=q=>{const cy=o=>o.g.reduce((t,p)=>t+p[1],0);q=[...q].sort((a,b)=>cy(a)-cy(b));const out=[];while(q.length){const k=q.findIndex(a=>!q.some(b=>b!==a&&front(a,b)>0));out.push(q.splice(Math.max(0,k),1)[0])}return out};
const pg=(a,at)=>`<polygon points="${a.map(p=>f(p[0])+','+f(p[1])).join(' ')}" ${at}/>`,INK='stroke="#1d2730" stroke-width=".8" stroke-linejoin="round"',GL='#a9d3e8',YE='#f2b01e';
const solid=(i,P,v)=>{const M=S.img.mpp,k=mag(i,1/v.s),px=v.s/M*k,wpt=(a,x,y,z=0)=>{const c=Math.cos(a*R),n=Math.sin(a*R);return P(i.x+(c*x-n*y)*k/M,i.y+(n*x+c*y)*k/M,z*k)},ft=(a,x0,y0,x1,y1)=>[[x0,y0],[x1,y0],[x1,y1],[x0,y1]].map(([x,y])=>{const c=Math.cos(a*R),n=Math.sin(a*R);return P.r(c*x-n*y,n*x+c*y)});
 // 直方体。decoは面ごとの飾り（u=0..1、z=m）
 const box=(a,x0,y0,x1,y1,z0,z1,col,deco={},top)=>{const t=(a+S.yaw)*R;let o='';for(const[n,nx,ny,g]of[['f',0,-1,u=>[x1+(x0-x1)*u,y0]],['r',1,0,u=>[x1,y1+(y0-y1)*u]],['b',0,1,u=>[x0+(x1-x0)*u,y1]],['l',-1,0,u=>[x0,y0+(y1-y0)*u]]]){const vx=Math.cos(t)*nx-Math.sin(t)*ny,vy=Math.sin(t)*nx+Math.cos(t)*ny;if(vy<=.002)continue;const q=(u,z)=>wpt(a,...g(u),z),rc=(u0,a0,u1,a1,c)=>pg([q(u0,a0),q(u1,a0),q(u1,a1),q(u0,a1)],`fill="${c}" ${INK}`);o+=rc(0,z0,1,z1,shade(col,.8+.2*vy-.1*vx));if(deco[n])o+=deco[n](rc)}
  o+=pg([wpt(a,x0,y0,z1),wpt(a,x1,y0,z1),wpt(a,x1,y1,z1),wpt(a,x0,y1,z1)],`fill="${top||shade(col,1.08)}" ${INK}`);return{g:ft(a,x0,y0,x1,y1),z0,z1,s:o}};
 const wheel=(a,x0,x1,yc,ra)=>{const N=16,p=(x,n,q=1)=>wpt(a,x,yc+Math.cos(n/N*2*Math.PI)*ra*q,ra+Math.sin(n/N*2*Math.PI)*ra*q),vx=Math.sin((a+S.yaw)*R),xs=vx>0?x1:x0,ring=(x,q)=>[...Array(N).keys()].map(n=>p(x,n,q));let o=pg(ring(vx>0?x0:x1),'fill="#262c31"');for(let n=0;n<N;n++)o+=pg([p(x0,n),p(x1,n),p(x1,n+1),p(x0,n+1)],'fill="#2f363c" stroke="#2f363c" stroke-width=".6"');o+=pg(ring(xs),`fill="#3a4249" ${INK}`)+pg(ring(xs,.5),'fill="#d8dde1" stroke="#1d2730" stroke-width=".6"');return{g:ft(a,x0,yc-ra,x1,yc+ra),z0:0,z1:ra*2,s:o}};
 const crawl=(a,x0,x1,l,h)=>box(a,x0,-l/2,x1,l/2,0,h,'#454d54',Object.fromEntries(['l','r'].map(n=>[n,rc=>{let o='';for(let q=.08;q<.95;q+=.17)o+=rc(q,h*.25,q+.1,h*.7,'#7b858d');return o}])));
 const all=q=>topo(q).map(o=>o.s).join(''),win=(a,b)=>rc=>rc(.1,a,.9,b,GL),cab=(z0,z1)=>({f:win(z0+(z1-z0)*.35,z1-.12),b:win(z0+(z1-z0)*.5,z1-.12),l:win(z0+(z1-z0)*.4,z1-.12),r:win(z0+(z1-z0)*.4,z1-.12)});
 const a=i.w/2,b=i.l/2,t=kindOf(i.t);
 const sd=(ang,x,y)=>pg([wpt(ang,-x+.2,-y+.25),wpt(ang,x+.3,-y+.25),wpt(ang,x+.3,y+.25),wpt(ang,-x+.2,y+.25)],'fill="#0f1c2b" opacity=".2"');
 if(t==='bh'){const q=i.w/2.35,h=.75*q,tw=i.w*.22,z=h+.12,near=-Math.cos((i.s+S.yaw)*R)>0,B=i.b,V=(d,z)=>wpt(i.s,a*.2,-d,z),li=(p,w,c)=>{const d='M'+p.map(e=>f(e[0])+' '+f(e[1])).join('L');return`<path d="${d}" fill="none" stroke="#1d2730" stroke-width="${f(w*px+1.8)}" stroke-linejoin="round" stroke-linecap="round"/><path d="${d}" fill="none" stroke="${c}" stroke-width="${f(w*px)}" stroke-linejoin="round" stroke-linecap="round"/>`};
  const e=[B*.5,z+.6*q+.5*i.R-.25*B],bk=[[B-.1,1.1*q],[B+.15*q,.55*q],[B-.1*q,.06],[B-.7*q,.2*q],[B-.5*q,.95*q]].map(p=>V(...p)),bm=pg(bk,`fill="#4c565e" stroke="#1d2730" stroke-width="${f(.4*q*px)}" stroke-linejoin="round"`)+pg(bk,'fill="#6b767f"')+li([V(e[0]-.35*q,e[1]+.15*q),V(...e),V(B-.1,1.1*q)],.27*q,'#dd9d14')+li([V(.45*q,z+.5*q),V(B*.28,z+.5*q+(e[1]-z)*.72),V(...e)],.36*q,YE)+li([V(.8*q,z+.25*q),V(B*.3,z+.35*q+(e[1]-z)*.55)],.1*q,'#d8dde1');
  const up=all([box(i.s,-a*.92,-b*.5,a*.92,b*.62,z,z+.95*q,YE,{r:rc=>rc(.1,z+.2*q,.45,z+.7*q,'#4c565e')}),box(i.s,-a*.88,b*.62,a*.88,b*.98,z+.05,z+1.05*q,'#4c565e'),box(i.s,-a*.9,-b*.5,-a*.12,b*.22,z+.95*q,z+1.95*q,YE,cab(z+.6*q,z+1.95*q))]);
  return sd(i.r,a,b)+all([crawl(i.r,-a,-a+tw,i.l,h),crawl(i.r,a-tw,a,i.l,h),box(i.r,-a+tw,-b*.45,a-tw,b*.45,h*.35,h+.1,'#59636b')])+(near?up+bm:bm+up)}
 if(t==='wl'){const q=i.w/2.3,ra=.68*q,w=.5*q;return sd(i.r,a,b)+all([wheel(i.r,-a,-a+w,-b*.3,ra),wheel(i.r,a-w,a,-b*.3,ra),wheel(i.r,-a,-a+w,b*.5,ra),wheel(i.r,a-w,a,b*.5,ra),box(i.r,-a+w,b*.12,a-w,b,.55*q,1.9*q,YE,{b:rc=>rc(.15,.8*q,.85,1.6*q,'#4c565e')}),box(i.r,-a+w,-b*.52,a-w,-b*.2,.5*q,1.4*q,'#d99a12'),box(i.r,-a+w*.9,-b*.2,a-w*.9,b*.12,.7*q,3*q,YE,cab(1.1*q,3*q)),box(i.r,-a*.38,-b*.82,-a*.2,-b*.52,.75*q,1*q,'#d99a12'),box(i.r,a*.2,-b*.82,a*.38,-b*.52,.75*q,1*q,'#d99a12'),box(i.r,-a,-b,a,-b*.82,.08,1.05*q,'#66717a',{},'#8b7355')])}
 const load=(y0,y1,z,x=a)=>pg([wpt(i.r,-x*.86,y0+.15,z),wpt(i.r,x*.86,y0+.15,z),wpt(i.r,x*.86,y1-.15,z),wpt(i.r,-x*.86,y1-.15,z)],`fill="#8b7355" stroke="#5e4c36" stroke-width=".8"`);
 if(t==='dump'){const q=i.w/2.2,ra=.45*q,w=.34*q,ys=i.t==='dump10'?[-b*.68,b*.38,b*.7]:[-b*.62,b*.55],bed=box(i.r,-a,-b*.42,a,b,1*q,1.95*q,'#4f7ea8',{l:rc=>[.25,.5,.75].map(u=>rc(u,1.05*q,u+.015,1.9*q,'#3b6286')).join(''),r:rc=>[.25,.5,.75].map(u=>rc(u,1.05*q,u+.015,1.9*q,'#3b6286')).join('')});bed.s+=load(-b*.42,b,1.95*q);const L=ys.map(y=>wheel(i.r,-a,-a+w,y,ra)),Q=ys.map(y=>wheel(i.r,a-w,a,y,ra)),nr=Math.sin((i.r+S.yaw)*R)>0;return sd(i.r,a,b)+all(nr?L:Q)+box(i.r,-a+w,-b*.9,a-w,b*.95,.5*q,.99*q,'#59636b').s+all(nr?Q:L)+all([bed,box(i.r,-a*.96,-b,a*.96,-b*.5,.99*q,2.6*q,'#f4f6f8',{...cab(1.1*q,2.6*q),f:rc=>rc(.08,1.75*q,.92,2.45*q,GL)+rc(.06,1.1*q,.24,1.3*q,'#ffe08a')+rc(.76,1.1*q,.94,1.3*q,'#ffe08a')})])}
 if(t==='carrier'){const q=i.w/2.2,h=.75*q,tw=i.w*.24,bed=box(i.r,-a*.9,-b*.3,a*.9,b,h+.15,h+.85*q,'#d99a12');bed.s+=load(-b*.3,b,h+.85*q,a*.9);return sd(i.r,a,b)+all([crawl(i.r,-a,-a+tw,i.l*.94,h),crawl(i.r,a-tw,a,i.l*.94,h),box(i.r,-a+tw,-b*.8,a-tw,b*.8,h*.4,h+.14,'#59636b'),bed,box(i.r,-a*.9,-b*.94,a*.05,-b*.38,h+.15,h+1.75*q,YE,cab(h+.3,h+1.75*q)),box(i.r,a*.05,-b*.94,a*.9,-b*.38,h+.15,h+.8*q,YE)])}
 if(t==='plate')return pg([wpt(i.r,-a,-b,.03),wpt(i.r,a,-b,.03),wpt(i.r,a,b,.03),wpt(i.r,-a,b,.03)],`fill="#97a3ad" ${INK}`)+pg([wpt(i.r,-a*.9,-b*.96,.03),wpt(i.r,a*.9,-b*.96,.03),wpt(i.r,a*.9,b*.96,.03),wpt(i.r,-a*.9,b*.96,.03)],'fill="none" stroke="#6d7982" stroke-width=".8" stroke-dasharray="3 3"');
 const c=P(i.x,i.y);if(t==='man'){const h=Math.max(1.7*v.s/M*cT,30)/30,o=TY[i.t].p;return`<ellipse cx="${f(c[0]+3*h)}" cy="${f(c[1])}" rx="${f(9*h)}" ry="${f(4*h)}" fill="#0f1c2b" opacity=".22"/><g transform="translate(${f(c[0])} ${f(c[1])}) scale(${f(h)})" stroke="#1d2730" stroke-width=".8" stroke-linejoin="round"><path d="M-3.6 0V-12H3.6V0H.7V-9H-.7V0Z" fill="#3b4d63"/><path d="M-5 -11V-20Q-5 -22.5 -2.5 -22.5H2.5Q5 -22.5 5 -20V-11Z" fill="${o}"/><path d="M-3 -22V-11.4M3 -22V-11.4" stroke="#fff27a" stroke-width="1.5"/><circle cy="-25" r="3" fill="#f3cfa9"/><path d="M-4.2 -25.6Q-4 -30 0 -30T4.2 -25.6Z" fill="#fff"/>${i.t==='guide'?'<path d="M5 -19L10 -24V-34" fill="none" stroke-width="1.4"/><path d="M10 -34H19V-27H10Z" fill="#d0353b"/>':i.t==='watch'?'<path d="M5 -20L9 -26" stroke-width="2.4"/><circle cx="10" cy="-27.5" r="2.4" fill="#e0a800"/>':''}</g>`}
 if(t==='cone'){const h=.7*px*cT,w=a*px*1.1;return`<ellipse cx="${f(c[0])}" cy="${f(c[1])}" rx="${f(w*1.25)}" ry="${f(w*.8)}" fill="#b93220" ${INK}/>`+pg([[c[0]-w*.75,c[1]],[c[0]+w*.75,c[1]],[c[0]+w*.12,c[1]-h],[c[0]-w*.12,c[1]-h]],`fill="#ee5a3c" ${INK}`)+pg([[c[0]-w*.54,c[1]-h*.33],[c[0]+w*.54,c[1]-h*.33],[c[0]+w*.33,c[1]-h*.66],[c[0]-w*.33,c[1]-h*.66]],'fill="#fff"')}
 if(t==='bari'){const st=rc=>[0,1,2,3].map(n=>rc(n/4+.02,.4,n/4+.14,.95,'#e8891c')).join('');return all([box(i.r,-a,-b,-a+.07,b,0,.08,'#6d7982'),box(i.r,a-.07,-b,a,b,0,.08,'#6d7982'),box(i.r,-a+.02,-.04,a-.02,.04,.08,1,'#ffffff',{f:st,b:st})])}
 return all([box(i.r,-a*.6,-.05,-a*.5,.05,0,.6,'#5a4636'),box(i.r,a*.5,-.05,a*.6,.05,0,.6,'#5a4636'),box(i.r,-a,-.07,a,.07,.6,1.7,'#5a4636',{f:rc=>rc(.05,.67,.95,1.63,'#f6f8fa')+rc(.05,1.4,.95,1.63,'#2c53a0')+rc(.12,1.1,.88,1.18,'#8a9096')+rc(.12,.88,.7,.96,'#8a9096')})])};
const scene3=(v,o={})=>{const P=pj(v),M=S.img.mpp,u=1/v.s,W=S.img.w,H=S.img.h,z=-Math.max(W,H)*M*.012;let h='',top='';
 // 地面の厚み
 const cs=[[0,0],[W,0],[W,H],[0,H]];cs.forEach((p,n)=>{const q=cs[(n+1)%4],m=P.r(q[1]-p[1],-(q[0]-p[0]));if(m[1]>0)h+=pg([P(...p),P(...q),P(...q,z),P(...p,z)],'fill="#8fa0b1" stroke="#5f7183" stroke-width=".8"')});
 const im=IM[S.img.id],gm='matrix('+P.m.map(n=>+n.toFixed(6)).join(' ')+')',ground=o.print?`<g transform="${gm}">${o.bg&&im?`<image href="${im.data}" width="${W}" height="${H}" preserveAspectRatio="none"/>`:''}${scene(u,{id:o.id,print:true,flat:true})}</g>`:'';h+=ground;
 // 立入禁止区域の柵と文字
 for(const s of S.shapes){const q=s.pts,n=q.length,cx=q.reduce((t,p)=>t+p[0],0)/n,cy=q.reduce((t,p)=>t+p[1],0)/n;if(s.m==='ban'){const zt=Math.max(1,12*u*M/cT);q.forEach((p,j)=>{const e=q[(j+1)%n];for(const k of[.55,1])h+=`<path d="M${P(...p,zt*k).map(f).join(' ')}L${P(...e,zt*k).map(f).join(' ')}" stroke="#d0202a" stroke-width="2" pointer-events="none"/>`});q.forEach(p=>{h+=`<path d="M${P(...p).map(f).join(' ')}L${P(...p,zt*1.12).map(f).join(' ')}" stroke="#7d1218" stroke-width="3" stroke-linecap="round" pointer-events="none"/>`});const c=P(cx,cy);top+=txt(c[0],c[1],'立入禁止',14,1,'#b3141d')}
  else if(s.m==='text'){const c=P(...q[0]);top+=`<g style="pointer-events:auto" data-s="${s.id}">${txt(...c,s.s||'文字',16,1,sel===s.id&&!o.print?'#c3272b':'#14263a')}</g>`}else if(s.k){const c=s.m==='route'&&n>1?P((q[0][0]+q[1][0])/2,(q[0][1]+q[1][1])/2):P(cx,cy);top+=badge(...c,s.k,1)}}
 const its=S.items.map(i=>{const k=mag(i,u)/M,a=i.w/2*k,b=i.l/2*k,c=Math.cos(i.r*R),n=Math.sin(i.r*R);return{i,z0:i.t==='plate'?-1:0,z1:i.t==='plate'?0:3,g:[[-a,-b],[a,-b],[a,b],[-a,b]].map(([x,y])=>P.r(i.x+c*x-n*y,i.y+n*x+c*y))}});
 for(const{i}of topo(its)){const c=P(i.x,i.y),g=TY[i.t].g==='m',zt=g?(kindOf(i.t)==='bh'?3.1:3.2)*i.w/2.3:0;h+=`<g data-it="${i.id}">${o.print?'':`<circle cx="${f(c[0])}" cy="${f(c[1]-(g?0:12))}" r="18" fill="transparent"/>`}${solid(i,P,v)}</g>`;const t=P(i.x,i.y,zt);if(g&&i.k)top+=badge(t[0],t[1]-11,i.k,1);if(S.lab)top+=txt(c[0],c[1]+(g?i.w/M*v.s*.5:0)+16,TY[i.t].n,12,1)}
 h+=`<g style="pointer-events:none">${top}</g>`;
 if(!o.print){const i=it(),s=sh(),kn=knf(1);if(i){const c=P(i.x,i.y),e=P(...knob(i,u)),d=Math.max(i.w,i.l)*mag(i,u)/M/2*v.s+8;h+=`<path d="M${c.map(f).join(' ')}L${e.map(f).join(' ')}" stroke="#c3272b" stroke-width="1.5" pointer-events="none"/>`+kn(e,'data-h="r"','#c3272b','↻')+kn([c[0]+(e[0]<c[0]?1:-1)*(d+16),c[1]+d*sT+4],'data-x="1"','#14263a','×');if(i.R)h+=kn(P(...boom(i)),'data-h="s"','#1668b8','⇄')}if(s){const p=P(...s.pts[0]);h+=kn([p[0]-34,p[1]-5],'data-x="1"','#14263a','×')}}
 return h};
// ---- 確認
const pd=(p,a,b)=>{const x=b[0]-a[0],y=b[1]-a[1],t=Math.max(0,Math.min(1,((p[0]-a[0])*x+(p[1]-a[1])*y)/(x*x+y*y||1)));return Math.hypot(p[0]-a[0]-t*x,p[1]-a[1]-t*y)};
const inp=(p,g)=>{let k=false;for(let i=0,j=g.length-1;i<g.length;j=i++){const a=g[i],b=g[j];if(a[1]>p[1]!==b[1]>p[1]&&p[0]<(b[0]-a[0])*(p[1]-a[1])/(b[1]-a[1])+a[0])k=!k}return k};
const time=(a,b)=>!a||!b||a===b||(S.w[a-1].from<S.w[b-1].to&&S.w[b-1].from<S.w[a-1].to);
const checks=()=>{const o=[],r=s=>o.push([1,s]),n=s=>o.push([0,s]),M=S.img.mpp,nm=i=>(i.k?NO[i.k]:'')+TY[i.t].n;
 if(S.img.set){S.items.filter(i=>i.R).forEach(a=>{S.items.forEach(b=>{if(a===b||!time(a.k,b.k))return;const d=Math.hypot(a.x-b.x,a.y-b.y)*M,p=TY[b.t].p;
   if(b.R){if(a.id<b.id&&d<a.R+b.R)r(`${nm(a)}と${nm(b)}の作業半径が重なっています`)}else if(p){if(d<a.R)r(`${TY[b.t].n}が${nm(a)}の作業半径に入っています`)}else if(TY[b.t].g==='m'&&(a.k!==b.k||!a.k)&&d<a.R+b.w/2)r(`${nm(b)}が${nm(a)}の作業半径に入っています`)});
   S.shapes.forEach(s=>{if(s.m==='route'&&s.k!==a.k&&time(a.k,s.k)&&s.pts.some((p,q)=>q&&pd([a.x,a.y],s.pts[q-1],p)*M<a.R))r(`${s.k?NO[s.k]+'の':''}運行経路が${nm(a)}の作業半径を通っています`)})})}
 else n('縮尺が未設定のため、作業半径の重なりは確認していません');
 S.items.forEach(i=>{if(TY[i.t].p&&S.shapes.some(s=>s.m==='ban'&&inp([i.x,i.y],s.pts)))r(`${TY[i.t].n}が立入禁止区域の中にいます`)});
 S.w.forEach((w,q)=>{const k=q+1;if(!w.name&&!w.kind)return;if(!w.kind)r(NO[k]+'の機械の種類が未記入です');if(!w.cap)r(NO[k]+'の機械の能力が未記入です');if(!S.shapes.some(s=>s.m==='route'&&s.k===k))r(NO[k]+'の運行経路が描かれていません');if(w.from>=w.to)r(NO[k]+'の作業時間を確認してください')});
 if(!S.shapes.some(s=>s.m==='ban'))n('立入禁止区域が描かれていません');if(!S.items.some(i=>i.t==='guide'||i.t==='watch'))n('誘導員・監視員が置かれていません');
 return o.filter((a,i)=>o.findIndex(b=>b[1]===a[1])===i)};
// ---- 画面
const fit=()=>{const W=$('cv').clientWidth||700,H=$('cv').clientHeight||500;return Math.min(W/S.img.w,H/S.img.h)};
const view=()=>{const W=$('cv').clientWidth||700,H=$('cv').clientHeight||500;if(three){const q=fit3(W,H,[60,14,30,14]);return{s:q.s*V.z,x:W/2+(q.x-W/2)*V.z+V.x,y:H/2+(q.y-H/2)*V.z+V.y}}const s=fit()*V.z;return{s,x:W/2-S.img.w*s/2+V.x,y:H/2-S.img.h*s/2+V.y}};
const toImg=(X,Y)=>{const v=view();if(three)return pj(v).inv(X,Y);return[(X-v.x)/v.s,(Y-v.y)/v.s]};
const barLen=(pxm,max)=>[.5,1,2,5,10,20,50,100,200,500,1000].filter(n=>n*pxm<=max).pop()||.5;
let bgId=null;
const draw=()=>{const v=view();$('root').setAttribute('transform',three?'matrix('+pj(v).m.join(' ')+')':`translate(${f(v.x)} ${f(v.y)}) scale(${v.s})`);$('ov3').innerHTML=three?scene3(v):'';
 if(bgId!==S.img.id){bgId=S.img.id;const b=IM[bgId];if(b){$('bg').setAttribute('href',b.url)}else $('bg').removeAttribute('href')}
 $('bg').setAttribute('width',S.img.w);$('bg').setAttribute('height',S.img.h);$('ov').innerHTML=scene(1/v.s,{flat:three});
 const pm=v.s/S.img.mpp,n=barLen(pm,160);$('bar').innerHTML=S.img.set&&!mode&&!three?`<g transform="translate(14 ${$('cv').clientHeight-18})" pointer-events="none"><rect x="-6" y="-24" width="${f(n*pm+44)}" height="34" fill="#fff" opacity=".85" rx="4"/><path d="M0 0H${f(n*pm)}M0 -6V6M${f(n*pm)} -6V6" stroke="#14263a" stroke-width="2"/><text x="${f(n*pm/2)}" y="-8" font-size="13" text-anchor="middle" fill="#14263a">${n}m</text></g>`:'';
 $('cv').classList.toggle('draw',!!mode);const c=checks();$('warn').innerHTML=c.map(([r,s])=>`<li class="${r?'r':''}">${esc(s)}</li>`).join('')||'<li>図から分かる問題は見つかりませんでした</li>';
 $('sc').textContent=(S.img.set?`図面の横幅 約${(S.img.w*S.img.mpp).toFixed(1)}m。`:'縮尺は未設定です。')+'自動の確認は補助です。地形や地山の状態は現場で確認してください。';
 $('undo').disabled=!undo.length;$('redo').disabled=!redo.length;all('[data-m]').forEach(b=>b.setAttribute('aria-pressed',b.dataset.m===mode));$('cal').setAttribute('aria-pressed',mode==='cal')};
const seg=(name,opts,v)=>`<div class="seg">${opts.map(([k,t])=>`<button data-seg="${name}" data-val="${k}" aria-pressed="${String(v)===String(k)}">${t}</button>`).join('')}</div>`;
let edKey='';
const panel=force=>{const i=it(),s=sh(),k=JSON.stringify([sel,i,s,S.img.set,S.lab,S.p3]);if(!force&&k===edKey)return;if($('ed').contains(document.activeElement)&&document.activeElement.matches('input')&&!force)return;edKey=k;$('none').hidden=!!(i||s);const n=(id,t,v,st='0.05')=>`<label for="${id}">${t}<input id="${id}" data-n="${id}" type="number" step="${st}" value="${f(v)}"></label>`;
 $('nm').textContent=i?TY[i.t].n:s?{route:'運行経路',ban:'立入禁止区域',area:'作業範囲',text:'文字'}[s.m]:'部品を選んでください';
 const wk=`<label>作業番号</label>${seg('k',[[1,'①'],[2,'②'],[3,'③'],[0,'共通']],(i||s||{}).k)}`,del='<button data-do="dup">複製</button><button data-do="del" class="del">消す</button>';
 $('ed').innerHTML=i?(TY[i.t].g==='m'?wk:'')+`<div class="g2" style="margin-top:10px">${n('w','幅（m）',i.w)}${n('l',i.R?'履帯の長さ（m）':'長さ（m）',i.l)}${i.R?n('R','最大作業半径（m）',i.R):''}${n('r','向き（°）',((Math.round(i.r)%360)+360)%360,1)}</div><div class="row"><button data-do="-15">↺ 15°</button><button data-do="15">15° ↻</button>${del}</div>${TY[i.t].g==='m'?'<p class="soft" style="margin-top:8px">寸法は仮の値です。使う機械のカタログの数値に直してください。</p>':''}`
 :s?(s.m==='text'?`<label for="tx">表示する文字<input id="tx" data-n="s" maxlength="60" value="${esc(s.s)}"></label>`:s.m==='ban'?'':wk)+`<div class="row" style="margin-top:10px">${s.m==='route'?`<button data-do="both" aria-pressed="${s.both}">往復</button><button data-do="rev">向きを逆に</button>`:''}${del}</div>${s.m==='text'?'':'<p class="soft" style="margin-top:8px">白い丸を掴むと形を直せます。</p>'}`:`<div class="row"><button data-do="lab" aria-pressed="${S.lab}">部品の名前を出す</button><button data-do="p3" aria-pressed="${S.p3}">印刷に立体図を入れる</button></div>`+(S.img.set?'':`<label for="sz" style="margin-top:12px">部品の大きさ<input id="sz" type="range" min="-3" max="3" step=".05" value="0"></label><p class="soft">写真や縮尺の分からない図では、部品の大きさを見た目で合わせます。</p>`)};
const works=()=>{$('works').innerHTML=S.w.map((w,i)=>`<button data-w="${i+1}" aria-pressed="${cur===i+1}">${NO[i+1]} ${esc(w.name||'未入力')}</button>`).join('')+'<span class="soft">選んだ番号で、重機や経路が追加されます</span>'};
const redraw=force=>{works();draw();panel(force)};
// ---- 保存（この端末のブラウザの中）
const say=s=>$('st').textContent=s;
const dbp=new Promise((ok,no)=>{try{const r=indexedDB.open('juki-plan',1);r.onupgradeneeded=()=>r.result.createObjectStore('kv');r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)}catch(e){no(e)}});dbp.catch(()=>{});
const kv=async(m,...a)=>{const d=await dbp;return new Promise((ok,no)=>{const t=d.transaction('kv',m==='get'?'readonly':'readwrite'),q=t.objectStore('kv')[m](...a);t.oncomplete=()=>ok(q.result);t.onerror=t.onabort=()=>no(t.error)})};
let tm,booted=false;const store=()=>{if(!booted)return;clearTimeout(tm);tm=setTimeout(()=>kv('put',JSON.stringify(S),'state').catch(()=>say('この画面には自動保存できません。「計画を保存」でファイルに残してください。')),400)};
const snap=()=>JSON.stringify(S),mark=s=>{undo.push(s);if(undo.length>100)undo.shift();redo=[]};
const edit=(fn,form)=>{const s=snap();fn();if(snap()!==s){mark(s);store()}redraw(true);if(form)fill()};
const go=(a,b)=>{if(!a.length)return;b.push(snap());S=JSON.parse(a.pop());if(!it()&&!sh())sel=null;store();redraw(true);fill()};
$('undo').onclick=()=>go(undo,redo);$('redo').onclick=()=>go(redo,undo);
// ---- 図面の取り込み
const urlBlob=u=>{const[a,b]=u.split(','),s=atob(b),n=new Uint8Array(s.length);for(let i=0;i<s.length;i++)n[i]=s.charCodeAt(i);return new Blob([n],{type:/:(.*?);/.exec(a)[1]})};
const okImg=u=>typeof u==='string'&&/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/.test(u);
const reg=(id,data)=>IM[id]={data,url:URL.createObjectURL(urlBlob(data))};
const setImg=async(cv,keep)=>{const data=cv.toDataURL('image/jpeg',.9),id=nid();reg(id,data);const old=S.img;edit(()=>{if(keep){S.img={...old,id,w:cv.width,h:cv.height}}else{S.img={id,w:cv.width,h:cv.height,mpp:60/cv.width,set:false};S.shapes=[];S.items.forEach((i,n)=>{i.x=cv.width*(.25+.25*(n%3));i.y=cv.height*(.35+.2*Math.floor(n/3))})}V={z:1,x:0,y:0};VO={z:1,x:0,y:0};sel=null});
 try{await kv('put',data,'img:'+id)}catch{say('図面をこの端末に保存できませんでした。「計画を保存」でファイルに残してください。')}};
let PDF=null;const page=async n=>{const p=await PDF.getPage(n),v=p.getViewport({scale:1}),c=document.createElement('canvas'),q=p.getViewport({scale:Math.min(6,3000/Math.max(v.width,v.height))});c.width=Math.round(q.width);c.height=Math.round(q.height);const x=c.getContext('2d');x.fillStyle='#fff';x.fillRect(0,0,c.width,c.height);await p.render({canvasContext:x,viewport:q}).promise;return c};
const PJ='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/';
const imp=async file=>{if(!file)return;mode='';dr=[];say('取り込んでいます…');try{
 if(file.type==='application/pdf'||/\.pdf$/i.test(file.name)){if(!window.pdfjsLib){await lib(PJ+'pdf.min.js');await lib(PJ+'pdf.worker.min.js')}
  PDF=await pdfjsLib.getDocument({data:new Uint8Array(await file.arrayBuffer()),isEvalSupported:false,cMapUrl:'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/cmaps/',cMapPacked:true}).promise;
  if(PDF.numPages>1){say('');guide(`<span>このPDFは${PDF.numPages}ページあります。使うページを選んでください。</span><input id="pgn" type="number" min="1" max="${PDF.numPages}" value="1" aria-label="ページ"><button data-g="page">取り込む</button><button data-g="stop">やめる</button>`);return}
  await setImg(await page(1))}
 else{const u=URL.createObjectURL(file),im=new Image;await new Promise((ok,no)=>{im.onload=ok;im.onerror=no;im.src=u});const k=Math.min(1,3000/Math.max(im.naturalWidth,im.naturalHeight)),c=document.createElement('canvas');c.width=Math.round(im.naturalWidth*k);c.height=Math.round(im.naturalHeight*k);const x=c.getContext('2d');x.fillStyle='#fff';x.fillRect(0,0,c.width,c.height);x.drawImage(im,0,0,c.width,c.height);URL.revokeObjectURL(u);await setImg(c)}
 imported()}catch(e){say(e?.name==='PasswordException'?'パスワード付きのPDFは取り込めません。':'取り込めませんでした。PDF、JPEG、PNGのファイルを使ってください。CADやExcelの図面は、PDFにしてから取り込めます。')}};
const imported=()=>{say('');guide('<span>取り込みました。寸法の分かる図面なら、次に縮尺を合わせます。</span><button data-g="cal">縮尺を合わせる</button><button data-g="stop">写真なので合わせない</button>')};
const guide=h=>{$('guide').hidden=!h;$('guide').innerHTML=h||''};
$('imp').onclick=()=>$('fimg').click();$('fimg').onchange=e=>{imp(e.target.files[0]);e.target.value=''};
const stg=$('stage');stg.ondragover=e=>{e.preventDefault();stg.classList.add('over')};stg.ondragleave=()=>stg.classList.remove('over');stg.ondrop=e=>{e.preventDefault();stg.classList.remove('over');imp(e.dataTransfer.files[0])};
addEventListener('paste',e=>{const q=[...(e.clipboardData?.files||[])][0];if(q&&/^image\//.test(q.type))imp(q)});
$('blank').onclick=()=>{setMode('');edit(()=>{const d=first();S.img=d.img;S.shapes=[];S.items.forEach((i,n)=>{i.x=400+400*(n%3);i.y=380+300*Math.floor(n/3)});V={z:1,x:0,y:0};VO={z:1,x:0,y:0};sel=null})};
$('rot').onclick=async()=>{const b=IM[S.img.id];if(!b)return say('先に図面を取り込んでください。');const im=new Image;im.src=b.url;await im.decode();const c=document.createElement('canvas'),x=c.getContext('2d'),H=S.img.h;c.width=im.naturalHeight;c.height=im.naturalWidth;x.translate(c.width,0);x.rotate(90*R);x.drawImage(im,0,0);const t=p=>[H-p[1],p[0]];
 const its=S.items.map(i=>({...i,...(([x,y])=>({x,y}))(t([i.x,i.y])),r:i.r+90,...(i.R?{s:i.s+90}:{})})),shs=S.shapes.map(s=>({...s,pts:s.pts.map(t)}));const before=snap(),u0=undo.length;await setImg(c,true);S.items=its;S.shapes=shs;undo.length=u0;mark(before);store();redraw(true)};
// ---- 描くモード
const setMode=m=>{mode=mode===m?'':m;dr=[];sel=null;const g={route:'経路を順に押してください。',area:'作業範囲の角を順に押してください。',ban:'立入禁止区域の角を順に押してください。',text:'文字を置く場所を押してください。',cal:'長さの分かる2点を順に押してください。'}[mode];guide(g?`<span>${g}</span>${/route|area|ban/.test(mode)?'<button data-g="done">完了</button><button data-g="back">1点戻す</button>':''}<button data-g="stop">やめる</button>`:'');redraw(true)};
all('[data-m]').forEach(b=>b.onclick=()=>setMode(b.dataset.m));$('cal').onclick=()=>setMode('cal');
const done=()=>{const n=dr.length,m=mode;if(n<(m==='route'?2:3))return;const pts=dr.map(p=>p.map(f));mode='';dr=[];guide('');edit(()=>{const s={id:nid(),m,k:m==='ban'?0:cur,both:false,s:'',pts};S.shapes.push(s);sel=s.id})};
const tap=p=>{if(mode==='text'){mode='';guide('');edit(()=>{const s={id:nid(),m:'text',k:0,both:false,s:'文字',pts:[p.map(f)]};S.shapes.push(s);sel=s.id});$('tx')?.select();$('tx')?.focus();return}
 if(mode==='cal'&&dr.length>1)dr=[];dr.push(p);if(mode==='cal'&&dr.length===2){guide('<span>この2点の間は、実際には何mですか？</span><input id="calm" type="number" step="0.01" min="0.1" inputmode="decimal" aria-label="長さ（m）" placeholder="例 20"><button data-g="calok">決定</button><button data-g="stop">やめる</button>');$('calm').focus()}draw()};
const calok=()=>{const m=+$('calm').value,d=dr.length>1?Math.hypot(dr[0][0]-dr[1][0],dr[0][1]-dr[1][1]):0;if(!(m>0)||d<2)return;mode='';dr=[];guide('');edit(()=>{S.img.mpp=m/d;S.img.set=true});say('縮尺を合わせました。重機が図面に合う大きさになりました。')};
$('guide').onclick=async e=>{const g=e.target.dataset.g;if(g==='done')done();else if(g==='back'){dr.pop();draw()}else if(g==='stop'){mode='';dr=[];guide('');redraw(true)}else if(g==='cal'){mode='';setMode('cal')}else if(g==='calok')calok();else if(g==='page'){const n=Math.min(PDF.numPages,Math.max(1,$('pgn').value|0));say('取り込んでいます…');try{await setImg(await page(n));imported()}catch{say('このページは取り込めませんでした。')}}};
$('guide').onkeydown=e=>{if(e.key==='Enter'&&e.target.id==='calm')calok()};
// ---- 掴んで動かす
let D=null;const T=new Map,cv=$('cv'),pos=e=>{const r=cv.getBoundingClientRect();return[e.clientX-r.left,e.clientY-r.top]};
const zoom=(k,c)=>{const v=view(),z=Math.min(12,Math.max(.5,V.z*k)),q=z/V.z,W=cv.clientWidth/2,H=cv.clientHeight/2;c??=[W,H];V.x=(c[0]-W)*(1-q)+V.x*q;V.y=(c[1]-H)*(1-q)+V.y*q;V.z=z;draw()};
all('[data-3]').forEach(b=>b.onclick=()=>{const n=!!b.dataset['3'];if(n===three)return;three=n;[V,VO]=[VO,V];$('yw').hidden=!n;all('[data-3]').forEach(c=>c.setAttribute('aria-pressed',c===b));draw()});all('[data-y]').forEach(b=>b.onclick=()=>{S.yaw+=+b.dataset.y;store();draw()});
all('[data-z]').forEach(b=>b.onclick=()=>{if(+b.dataset.z)zoom(+b.dataset.z);else{V={z:1,x:0,y:0};draw()}});cv.addEventListener('wheel',e=>{e.preventDefault();zoom(Math.exp(-e.deltaY*.0015),pos(e))},{passive:false});
const del=()=>edit(()=>{S.items=S.items.filter(i=>i.id!==sel);S.shapes=S.shapes.filter(i=>i.id!==sel);sel=null});
cv.addEventListener('pointerdown',e=>{if(e.button)return;const p=pos(e);T.set(e.pointerId,p);if(document.activeElement!==document.body)document.activeElement.blur();cv.setPointerCapture(e.pointerId);
 if(T.size===2){if(D&&D.s&&D.s!==snap())S=JSON.parse(D.s);const[a,b]=[...T.values()];D={m:'z',d:Math.hypot(a[0]-b[0],a[1]-b[1]),c:[(a[0]+b[0])/2,(a[1]+b[1])/2]};return}if(T.size>2)return;
 const w=toImg(...p),q=s=>e.target.closest(s),pan={m:'p',p,x:V.x,y:V.y,n:0};if(mode){D=pan;return}
 if(q('[data-x]')){T.delete(e.pointerId);D=null;del();return}const h=q('[data-h]'),vv=q('[data-v]'),i=q('[data-it]'),s=q('[data-s]');
 if(h){const c=it();D=h.dataset.h==='r'?{m:'r',k:c.r-Math.atan2(w[1]-c.y,w[0]-c.x)/R,o:(c.s||0)-c.r}:{m:'s'}}else if(vv)D={m:'v',n:+vv.dataset.v};else if(i){sel=i.dataset.it;const c=it();D={m:'m',dx:c.x-w[0],dy:c.y-w[1]}}else if(s){sel=s.dataset.s;D={m:'g',w,o:sh().pts}}else D=pan;
 if(D.m!=='p'){D.s=snap();redraw()}});
cv.addEventListener('pointermove',e=>{if(!T.has(e.pointerId)||!D)return;const p=pos(e);T.set(e.pointerId,p);const w=toImg(...p),c=it(),M=S.img.mpp;
 if(D.m==='z'){if(T.size<2)return;const[a,b]=[...T.values()],d=Math.hypot(a[0]-b[0],a[1]-b[1]),n=[(a[0]+b[0])/2,(a[1]+b[1])/2];V.x+=n[0]-D.c[0];V.y+=n[1]-D.c[1];zoom(d/(D.d||1),n);D.d=d;D.c=n;return}
 if(D.m==='p'){D.n=Math.max(D.n,Math.hypot(p[0]-D.p[0],p[1]-D.p[1]));if(D.n>5){V.x=D.x+p[0]-D.p[0];V.y=D.y+p[1]-D.p[1]}}
 else if(D.m==='m'&&c){c.x=f(w[0]+D.dx);c.y=f(w[1]+D.dy)}else if(D.m==='r'&&c){const a=D.k+Math.atan2(w[1]-c.y,w[0]-c.x)/R;c.r=e.shiftKey?Math.round(a):Math.round(a/3)*3;if(c.R)c.s=c.r+D.o}
 else if(D.m==='s'&&c){c.s=Math.round(Math.atan2(w[0]-c.x,c.y-w[1])/R);c.b=f(Math.min(c.R,Math.max(c.R*.45,Math.hypot(w[0]-c.x,w[1]-c.y)*M)))}else if(D.m==='v'&&sh())sh().pts[D.n]=w.map(f);else if(D.m==='g'&&sh())sh().pts=D.o.map(q=>[f(q[0]+w[0]-D.w[0]),f(q[1]+w[1]-D.w[1])]);
 cancelAnimationFrame(D.f);D.f=requestAnimationFrame(draw)});
const end=e=>{if(!T.delete(e.pointerId)||!D)return;const d=D;if(d.m==='z'){if(!T.size)D=null;return}D=null;cancelAnimationFrame(d.f);if(d.m==='p'){if(d.n<=5&&e.type==='pointerup'){if(mode){tap(toImg(...pos(e)));return}sel=null}}else if(d.s&&snap()!==d.s){mark(d.s);store()}redraw(true)};
cv.addEventListener('pointerup',end);cv.addEventListener('pointercancel',end);cv.addEventListener('dblclick',()=>{if(/route|area|ban/.test(mode)){dr.pop();done()}});
const dup=()=>edit(()=>{const o=40/view().s,i=it(),s=sh();if(i){const n={...i,id:nid(),x:i.x+o,y:i.y+o};S.items.push(n);sel=n.id}else if(s){const n={...s,id:nid(),pts:s.pts.map(p=>[p[0]+o,p[1]+o])};S.shapes.push(n);sel=n.id}});
addEventListener('keydown',e=>{if(e.target.matches?.('input,textarea,select')||$('fig').hidden)return;if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='z'){e.preventDefault();e.shiftKey?go(redo,undo):go(undo,redo);return}if(e.key==='Escape'&&mode)setMode(mode);else if(e.key==='Enter'&&/route|area|ban/.test(mode)&&e.target===document.body)done();if(e.ctrlKey||e.metaKey||!sel)return;const a={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]}[e.key];
 if(a&&it()){e.preventDefault();edit(()=>{it().x+=a[0]*3/view().s;it().y+=a[1]*3/view().s})}else if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();del()}});
// ---- 部品の追加と編集
for(const[id,g]of[['mach','m'],['gear','g']])$(id).innerHTML=Object.entries(TY).filter(([,t])=>t.g===g).map(([k,t])=>`<button data-add="${k}">${t.n}</button>`).join('');
all('[data-add]').forEach(b=>b.onclick=()=>{if(mode)setMode(mode);const t=b.dataset.add,T0=TY[t];edit(()=>{const c=toImg(cv.clientWidth/2,cv.clientHeight/2),o=36/view().s,n={id:nid(),t,k:T0.g==='m'?cur:0,x:f(c[0]),y:f(c[1]),r:0,w:T0.w,l:T0.l,...(T0.R?{R:T0.R,b:f(T0.R*.7),s:0}:{})};for(let q=0;q<40&&S.items.some(i=>Math.hypot(i.x-n.x,i.y-n.y)<o*.8);q++){n.x+=o;if(q%6===5){n.x-=o*6;n.y+=o}}S.items.push(n);sel=n.id;
 const w=S.w[cur-1];if(T0.kind&&!w.kind){w.kind=T0.kind;w.cap=T0.cap}const gk={cone:'cone',sign:'sign',bari:'bari',watch:'watch'}[t];if(gk)S.w.forEach(w=>{if(w.name||w.kind)w.g[gk]=true})},true)});
$('works').onclick=e=>{const w=e.target.closest('[data-w]');if(w){cur=+w.dataset.w;works()}};
$('ed').onclick=e=>{const b=e.target.closest('button');if(!b)return;const o=b.dataset.do;if(b.dataset.seg==='k')edit(()=>{(it()||sh()).k=+b.dataset.val});else if(o==='del')del();else if(o==='dup')dup();else if(o==='both')edit(()=>{sh().both=!sh().both});else if(o==='rev')edit(()=>{sh().pts=[...sh().pts].reverse()});else if(o==='lab')edit(()=>{S.lab=!S.lab});else if(o==='p3')edit(()=>{S.p3=!S.p3});else if(o)edit(()=>{const i=it();i.r+=+o;if(i.R)i.s+=+o})};
let sz=null;$('ed').oninput=e=>{if(e.target.id==='sz'){sz??={s:snap(),m:S.img.mpp};S.img.mpp=sz.m/2**+e.target.value;draw()}else if(e.target.dataset.n==='s'&&sh()){sh().s=e.target.value;draw();store()}};
$('ed').onchange=e=>{const t=e.target,n=t.dataset.n;if(t.id==='sz'){if(sz){mark(sz.s);sz=null;store();redraw(true)}return}if(!n||n==='s')return;const v=t.value,i=it();if(i&&v!=='')edit(()=>{if(n==='r'){const d=+v-i.r;i.r=+v;if(i.R)i.s+=d}else{i[n]=num(v,n==='R'?1:.1,n==='R'?40:30,i[n]);if(i.R)i.b=Math.min(i.R,i.b)}})};
// ---- 計画・指示書
const F=(p,t,a='')=>`<label>${t}<input data-p="${p}" ${a}></label>`,G=(p,t,o)=>`<div><label>${t}</label><div class="seg">${o.map(v=>`<button data-q="${p}" data-val="${v}">${v}</button>`).join('')}</div></div>`;
$('form').innerHTML=`<section class="card"><h2>基本の内容</h2><div class="row" style="margin-bottom:12px"><button id="xls" class="main">今のExcelから読み込む</button><span class="soft">「車両系建設機械 作業計画・指示書」の様式の内容が入ります</span></div><div class="g">${F('f.koji','工事名')}${F('f.place','作業場所')}${F('f.type','工種・施工箇所')}${F('f.moto','元請')}${F('f.kyo','協力会社')}${F('f.tanto','元請担当者名')}${F('f.made','作成日','type="date"')}${F('f.day','作業日','type="date"')}</div></section>
<section class="card"><h2>1．作業計画（元請担当者が記入）</h2><div class="w3">${[0,1,2].map(i=>`<div style="--c:${COL[i+1]}"><b>作業番号 ${NO[i+1]}</b>${F(`w.${i}.name`,'作業名')}${F(`w.${i}.kind`,'機械の種類')}${F(`w.${i}.cap`,'機械の能力')}<div class="g2" style="margin:0">${F(`w.${i}.from`,'開始','type="time"')}${F(`w.${i}.to`,'終了','type="time"')}</div>${F(`w.${i}.mat`,'運搬材料')}${G(`w.${i}.soil`,'地盤強度',['堅固','普通','軟弱'])}${G(`w.${i}.lev`,'走路面の養生（補強・不陸補正）',['有','無'])}${F(`w.${i}.levN`,'補強・補正の方法')}${G(`w.${i}.dirt`,'走路面の養生（汚れ防止）',['有','無'])}${G(`w.${i}.dirtK`,'汚れ防止の方法',['敷鉄板','コンパネ','シート'])}<div><label>立入禁止措置</label><div class="seg">${GC.map(([k,t])=>`<button data-t="w.${i}.g.${k}">${t}</button>`).join('')}</div></div></div>`).join('')}</div></section>
<section class="card"><h2>2．作業指示（協力会社責任者が記入）</h2>${F('f.resp','協力会社責任者')}<label style="margin:10px 0">安全指示事項<textarea data-p="f.order" rows="9"></textarea></label>${PP.map((t,i)=>`<div class="pp"><span>${t}</span><input data-p="p.${i}.n" placeholder="氏名" aria-label="${t}の氏名"><input data-p="p.${i}.c" placeholder="所属会社" aria-label="${t}の所属会社"></div>`).join('')}</section>
<section class="card"><h2>3．作業上の留意点と確認（オペレーターが記入）</h2>${CK.map((t,i)=>`<label class="ck"><input type="checkbox" data-c="${i}"><span>（${IR[i]}）${t}</span></label>`).join('')}<div class="g" style="margin-top:12px">${F('f.driver','運転者')}${F('f.lic','資格種別')}</div><label style="margin-top:10px">自由意見（提案）<textarea data-p="f.free" rows="3"></textarea></label></section>`;
const get=p=>p.split('.').reduce((o,k)=>o[k],S),set=(p,v)=>{const a=p.split('.'),k=a.pop();a.reduce((o,k)=>o[k],S)[k]=v};
const fill=()=>{all('[data-p]').forEach(e=>{const v=get(e.dataset.p);if(e.value!==v)e.value=v});all('[data-q]').forEach(b=>b.setAttribute('aria-pressed',get(b.dataset.q)===b.dataset.val));all('[data-t]').forEach(b=>b.setAttribute('aria-pressed',get(b.dataset.t)));all('[data-c]').forEach(c=>c.checked=S.ck[+c.dataset.c])};
let fs=null;$('form').addEventListener('focusin',()=>{fs=snap()});$('form').addEventListener('input',e=>{const p=e.target.dataset.p;if(p){set(p,e.target.value);store()}});
$('form').addEventListener('change',e=>{if(e.target.dataset.c){edit(()=>{S.ck[+e.target.dataset.c]=e.target.checked})}else if(e.target.dataset.p&&fs&&fs!==snap()){mark(fs);fs=snap();redraw()}});
$('form').addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;if(b.dataset.q)edit(()=>set(b.dataset.q,get(b.dataset.q)===b.dataset.val?'':b.dataset.val),true);else if(b.dataset.t)edit(()=>set(b.dataset.t,!get(b.dataset.t)),true)});
all('[data-tab]').forEach(b=>b.onclick=()=>{for(const i of['fig','form'])$(i).hidden=i!==b.dataset.tab;all('[data-tab]').forEach(c=>c.setAttribute('aria-pressed',c===b));redraw(true);fill()});
// Excelの様式のセル位置から読む
$('xls').onclick=()=>$('fxls').click();$('fxls').onchange=async e=>{const file=e.target.files[0];e.target.value='';if(!file)return;say('Excelを読み込んでいます…');try{if(!window.XLSX)await lib('https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js');const b=XLSX.read(await file.arrayBuffer()),s=b.Sheets[b.SheetNames[0]],c=a=>String(s[a]?.v??'').replace(/\r/g,'').trim(),sq=t=>t.replace(/[\s\u3000]+/g,' ').trim();
 if(!/作業計画/.test(c('A2')+c('A1')))throw Error('form');const on=(t,k)=>new RegExp('☑\\s*'+k).test(t),pick=(t,a)=>a.find(k=>on(t,k))||'';
 edit(()=>{const F=S.f,put=(k,v)=>{if(v)F[k]=v};put('koji',sq(c('A3').replace(/^工事名[\s\u3000:：]*/,'')));put('place',sq(c('Z3').replace(/^作業場所[\s\u3000:：]*/,'')));put('type',sq(c('Z4')));put('moto',sq((/（(.*)）/.exec(c('A4'))||[])[1]||''));put('kyo',sq((/[（(](.*)[)）]/.exec(c('F4'))||[])[1]||''));put('tanto',c('O6'));put('resp',c('P28'));if(c('L30'))F.order=c('L30');
  const nm=c('C7').split(/[①②③]/).slice(1).map(t=>sq(t.replace(/[［］\[\]]/g,'')));['C','I','O'].forEach((q,i)=>{const w=S.w[i],q2=['F','L','R'][i],g=c(q+21)+c(q+22)+c(q+23),t=/(\d{1,2}):(\d\d)\s*[～~\-ー]\s*(\d{1,2}):(\d\d)/.exec(c('D'+(9+i)));if(nm[i]!=null)w.name=nm[i];w.kind=c(q+25);w.cap=/[\d０-９]/.test(c(q2+25))?c(q2+25):'';w.mat=c(q+14);w.soil=pick(c(q+15),['堅固','普通','軟弱']);w.lev=pick(c(q+17),['有','無']);w.levN=c(q+18).replace(/[（）()]/g,'').trim();w.dirt=pick(c(q+19),['有','無']);w.dirtK='';if(t){w.from=t[1].padStart(2,'0')+':'+t[2];w.to=t[3].padStart(2,'0')+':'+t[4]}for(const[k,n]of GC)w.g[k]=on(g,n)});
  S.p.forEach((p,i)=>{p.n=c('C'+(30+i));p.c=c('G'+(30+i))})},true);S=clean(S);store();redraw(true);fill();say('Excelの内容を読み込みました。')}catch(x){say(x.message==='form'?'「車両系建設機械 作業計画・指示書」の様式ではないようです。':'Excelを読み込めませんでした。')}};
// ---- 印刷用のA3シート（1654×1169）
const wid=c=>/[ -~｡-ﾟ]/.test(c)?.56:1,wrap=(s,w,z)=>{const o=[];for(const l of String(s||'').split('\n')){let a='',n=0;for(const c of l){const q=wid(c)*z;if(n+q>w&&a){o.push(a);a='';n=0}a+=c;n+=q}o.push(a)}return o};
const sheet=(bg=true)=>{let h='';const ln='stroke="#111" stroke-width="1"',box=(x,y,w,H,s='',o={})=>{let z=o.z||13,L=wrap(s,w-8,z);while((L.length*z*1.28>H-2)&&z>7){z-=.5;L=wrap(s,w-8,z)}const y0=o.top?y+z+3:y+H/2-(L.length-1)*z*.64+z*.36;h+=`<rect x="${f(x)}" y="${f(y)}" width="${f(w)}" height="${f(H)}" fill="${o.bg||'none'}" ${ln}/>`+L.map((t,i)=>`<text x="${f(o.c?x+w/2:x+5)}" y="${f(y0+i*z*1.28)}" font-size="${z}" ${o.c?'text-anchor="middle"':''} ${o.b?'font-weight="700"':''} fill="${o.col||'#111'}">${esc(t)}</text>`).join('')};
 const X=36,W=784,g='#e6edf4';let y=36;const ch=(v,a)=>a.map(k=>(v===k?'☑':'□')+k).join('　'),lb=96,cw=(W-lb)/3;
 box(X,y,W-440,62,'車両系建設機械　作業計画・指示書',{z:20,b:1,c:1});['統括安衛責任者','元方安衛管理者','作成責任者','作成責任者'].forEach((t,i)=>{box(X+W-440+i*110,y,110,17,t,{z:11,c:1,bg:g});box(X+W-440+i*110,y+17,110,45)});y+=62;
 box(X,y,W,24,'工事名　'+S.f.koji,{z:14});y+=24;box(X,y,280,24,'元請（'+S.f.moto+'）');box(X+280,y,280,24,'協力会社（'+S.f.kyo+'）');box(X+560,y,W-560,24,'作成日　'+jp(S.f.made));y+=24;
 box(X,y,W,22,'１．作業計画（この欄は元請担当者が記入）',{b:1,bg:g});y+=22;box(X,y,440,24,'（1）'+jp(S.f.day)+' の作業');box(X+440,y,W-440,24,'元請担当者名　'+S.f.tanto);y+=24;
 box(X,y,lb,28,'作業番号\n［作業名］',{z:11});box(X+lb,y,W-lb,28,S.w.map((w,i)=>w.name?NO[i+1]+'［'+w.name+'］':'').filter(Boolean).join('　'));y+=28;
 box(X,y,lb,82,'タイム\nスケジュール',{c:1});box(X+lb,y,W-lb,82);{const a=X+lb+18,b=X+W-18,t=q=>a+(b-a)*(q-6)/16,mn=s=>Math.min(22,Math.max(6,+s.slice(0,2)+s.slice(3)/60));for(let q=6;q<=22;q+=2)h+=`<text x="${f(t(q))}" y="${y+14}" font-size="11" text-anchor="middle">${q}</text><path d="M${f(t(q))} ${y+18}V${y+82}" stroke="#9aa7b3" stroke-width=".6"/>`;S.w.forEach((w,i)=>{if(!w.name&&!w.kind||w.from>=w.to)return;const p=t(mn(w.from)),q=t(mn(w.to));h+=`<rect x="${f(p)}" y="${y+21+i*20}" width="${f(Math.max(2,q-p))}" height="16" fill="${COL[i+1]}"/><text x="${f(p+6)}" y="${y+33+i*20}" font-size="11.5" fill="#fff" font-weight="700">${NO[i+1]} ${w.from}～${w.to}</text>`})}y+=82;
 box(X,y,lb,22,'（2）作業内容',{z:12,bg:g});S.w.forEach((w,i)=>box(X+lb+cw*i,y,cw,22,NO[i+1],{c:1,b:1,bg:g,col:COL[i+1],z:15}));y+=22;
 for(const[t,H,q]of[['運搬材料',24,w=>w.mat],['地盤強度',24,w=>ch(w.soil,['堅固','普通','軟弱'])],['走路面の養生（補強・不陸補正）',34,w=>ch(w.lev,['有','無'])+(w.levN?`（${w.levN}）`:'')],['走路面の養生（汚れ防止）',34,w=>ch(w.dirt,['有','無'])+(w.dirtK?`（${w.dirtK}）`:'')],['立入禁止措置',54,w=>[0,2,4].map(i=>GC.slice(i,i+2).map(([k,t])=>(w.g[k]?'☑':'□')+t).join('　')).join('\n')],['機械の種類',24,w=>w.kind],['機械の能力',24,w=>w.cap]]){box(X,y,lb,H,t,{z:11.5});S.w.forEach((w,i)=>box(X+lb+cw*i,y,cw,H,q(w)));y+=H}
 box(X,y,W,22,'２．作業指示（この欄は協力会社責任者が記入。直営の場合は現場代理人）',{b:1,bg:g});y+=22;const pw=400,rh=26;box(X,y,110,rh,'共同作業者',{c:1,z:12});box(X+110,y,130,rh,'氏名',{c:1,z:12});box(X+240,y,pw-240,rh,'所属会社',{c:1,z:12});PP.forEach((t,i)=>{const q=y+rh*(i+1);box(X,q,110,rh,t,{z:12});box(X+110,q,130,rh,S.p[i].n);box(X+240,q,pw-240,rh,S.p[i].c)});
 box(X+pw,y,W-pw,rh,'協力会社責任者　'+S.f.resp);box(X+pw,y+rh,W-pw,rh*5,'安全指示事項\n'+S.f.order,{z:12.5,top:1});y+=rh*6;
 box(X,y,W,22,'３．作業上の留意点と確認（この欄はオペレーターが記入）',{b:1,bg:g});y+=22;const kw=520,rr=24,y3=y;box(X,y,kw-50,20,'項目',{c:1,z:12});box(X+kw-50,y,50,20,'確認',{c:1,z:12});y+=20;[...CK,''].forEach((t,i)=>{box(X,y,kw-50,rr,`（${IR[i]||'ル'}）${t}`,{z:12});box(X+kw-50,y,50,rr,S.ck[i]?'✓':'',{c:1,z:16,b:1});y+=rr});
 const rw=W-kw,rx=X+kw,th=y-y3;box(rx,y3,rw,40,'運転者　'+S.f.driver);box(rx,y3+40,rw,40,'サイン');box(rx,y3+80,rw,40,'資格種別　'+S.f.lic);box(rx,y3+120,rw,th-120,'自由意見（提案）\n'+S.f.free,{top:1});
 h+=`<text x="${X}" y="${y+18}" font-size="12">［書類の流れ］元請担当者 → ①②③ 協力会社責任者 → オペレーター → 元請担当者　　※２．の作業指示は各作業毎に記入、発行すること</text>`;
 const RX=836,RW=782;box(RX,36,RW,24,'1－(3)　作業場所（作業番号で記入）',{b:1,bg:g});box(RX,60,RW,28,'作業場所：'+S.f.place,{z:14});box(RX,88,RW,28,S.f.type,{z:14});
 const ay=116,ah=900,a1=S.p3?500:ah,s=Math.min((RW-8)/S.img.w,(a1-8)/S.img.h),dx=RX+(RW-S.img.w*s)/2,dy=ay+(a1-S.img.h*s)/2,b=IM[S.img.id];sheet.r=[[s,0,0,s,dx,dy]];
 h+=`<svg x="${f(dx)}" y="${f(dy)}" width="${f(S.img.w*s)}" height="${f(S.img.h*s)}" viewBox="0 0 ${S.img.w} ${S.img.h}">${bg&&b?`<image href="${b.data}" width="${S.img.w}" height="${S.img.h}" preserveAspectRatio="none"/>`:''}${scene(1/s,{id:'p',print:true})}</svg>`;h+=`<rect x="${RX}" y="${ay}" width="${RW}" height="${a1}" fill="none" ${ln}/>`;
 if(S.p3){const y3=ay+a1,h3=ah-a1,v=fit3(RW,h3,[26,10,14,10]);v.x+=RX;v.y+=y3;sheet.r.push(pj(v).m);h+=scene3(v,{id:'q',print:true,bg})+`<rect x="${RX}" y="${y3}" width="${RW}" height="${h3}" fill="none" ${ln}/><text x="${RX+8}" y="${y3+20}" font-size="14" font-weight="700">立体図</text>`}
 const ly=ay+ah;h+=`<rect x="${RX}" y="${ly}" width="${RW}" height="${1133-ly}" fill="none" ${ln}/>`;let lx=RX+14;S.w.forEach((w,i)=>{if(!w.name)return;const y=ly+22+i*24;h+=`<circle cx="${lx+8}" cy="${y-4}" r="9" fill="${COL[i+1]}"/><text x="${lx+8}" y="${y}" font-size="12" font-weight="700" text-anchor="middle" fill="#fff">${i+1}</text><text x="${lx+24}" y="${y}" font-size="13">${esc(w.name.slice(0,22))}</text>`});
 lx=RX+350;const lg=(n,m,t)=>{const y=ly+18+n*24;h+=m(y-1)+`<text x="${lx+50}" y="${y+4}" font-size="13">${t}</text>`};lg(0,y=>`<path d="M${lx} ${y}h34" stroke="#333" stroke-width="3" stroke-dasharray="9 4"/><path d="M${lx+42} ${y}l-11 -5v10Z" fill="#333"/>`,'運行経路');lg(1,y=>`<rect x="${lx}" y="${y-7}" width="40" height="14" fill="#1668b82b" stroke="#1668b8" stroke-width="1.5" stroke-dasharray="6 3"/>`,'作業範囲');lg(2,y=>`<rect x="${lx}" y="${y-7}" width="40" height="14" fill="#d0202a55" stroke="#d0202a" stroke-width="1.5"/>`,'立入禁止区域');lg(3,y=>`<path d="M${lx+4} ${y+7}a16 16 0 0 1 32 0" fill="#d0202a14" stroke="#d0202a" stroke-width="1.6" stroke-dasharray="6 3"/>`,'最大作業半径');
 if(S.img.set){const pm=s/S.img.mpp,n=barLen(pm,190);h+=`<g transform="translate(${RX+550} ${ly+62})"><path d="M0 0H${f(n*pm)}M0 -7V7M${f(n*pm)} -7V7" stroke="#111" stroke-width="2"/><text x="0" y="-12" font-size="13">0</text><text x="${f(n*pm)}" y="-12" font-size="13" text-anchor="middle">${n}m</text></g>`}else h+=`<text x="${RX+550}" y="${ly+58}" font-size="13">縮尺なし（大きさは目安）</text>`;
 return`<svg xmlns="http://www.w3.org/2000/svg" width="3308" height="2338" viewBox="0 0 1654 1169" font-family="'BIZ UDPGothic','Hiragino Sans','Yu Gothic',Meiryo,'Noto Sans CJK JP',sans-serif">${h}</svg>`};
const load=u=>new Promise((ok,no)=>{const i=new Image;i.onload=()=>ok(i);i.onerror=no;i.src=u});
const jpg=async()=>{const s=sheet(false),im=await load('data:image/svg+xml;charset=utf-8,'+encodeURIComponent(s)),c=document.createElement('canvas');c.width=3308;c.height=2338;const x=c.getContext('2d');x.fillStyle='#fff';x.fillRect(0,0,3308,2338);const b=IM[S.img.id];if(b){const g=await load(b.url);for(const m of sheet.r){x.setTransform(...m.map(n=>n*2));x.drawImage(g,0,0,S.img.w,S.img.h)}x.setTransform(1,0,0,1,0,0)}x.drawImage(im,0,0);return new Promise((ok,no)=>c.toBlob(b=>b?ok(b):no(Error('image')),'image/jpeg',.94))};
const pdf=async()=>{const j=new Uint8Array(await(await jpg()).arrayBuffer()),W=1190.55,H=841.89,en=new TextEncoder,parts=[],off=[];let n=0;const add=x=>{const b=typeof x==='string'?en.encode(x):x;parts.push(b);n+=b.length},obj=(i,...x)=>{off[i]=n;add(i+' 0 obj\n');x.forEach(add);add('\nendobj\n')},d=`q ${W} 0 0 ${H} 0 0 cm /I Do Q`;add('%PDF-1.4\n');obj(1,'<</Type/Catalog/Pages 2 0 R/ViewerPreferences<</PrintScaling/None>>>>');obj(2,'<</Type/Pages/Kids[3 0 R]/Count 1>>');obj(3,`<</Type/Page/Parent 2 0 R/MediaBox[0 0 ${W} ${H}]/Resources<</XObject<</I 4 0 R>>>>/Contents 5 0 R>>`);obj(4,`<</Type/XObject/Subtype/Image/Width 3308/Height 2338/ColorSpace/DeviceRGB/BitsPerComponent 8/Filter/DCTDecode/Length ${j.length}>>\nstream\n`,j,'\nendstream');obj(5,`<</Length ${d.length}>>\nstream\n${d}\nendstream`);const x=n;add('xref\n0 6\n0000000000 65535 f \n'+off.slice(1).map(o=>String(o).padStart(10,'0')+' 00000 n \n').join('')+`trailer\n<</Size 6/Root 1 0 R>>\nstartxref\n${x}\n%%EOF`);return new Blob(parts,{type:'application/pdf'})};
// Claudeの中では保存機能を使い、ふつうのブラウザでは直接印刷・保存する
const inC=!!window.claude?.use;let dl=null;if(inC){$('prt').textContent='A3のPDFにする';claude.use('downloads').then(d=>dl=d).catch(()=>{})}
const out=async(name,blob)=>{if(inC){if(!dl)throw Error('dl');await dl.save({filename:name,data:blob});return}const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),9e3)};
const clr=()=>{$('paper').innerHTML=''};addEventListener('beforeprint',()=>{if(!$('paper').innerHTML)$('paper').innerHTML=sheet()});addEventListener('afterprint',clr);
$('prt').onclick=async()=>{const n=checks().filter(c=>c[0]).length,t=n?`確認が必要な項目が${n}件あります。`:'';if(!inC){$('paper').innerHTML=sheet();say(t);if(S.img.id)await Promise.all(all('#paper image').map(i=>load(i.getAttribute('href')).catch(()=>{})));print();return}say('PDFを作成しています…');try{await out(`作業計画_${S.f.day||today()}.pdf`,await pdf());say('PDFができました。開いて「実際のサイズ（100%）」・A3横で印刷してください。'+t)}catch{say('PDFを保存できませんでした。もう一度押してください。')}};
$('fsave').onclick=async()=>{try{await out(`作業計画_${S.f.day||today()}.json`,new Blob([JSON.stringify({app:'juki-plan',S,img:IM[S.img.id]?.data||null})],{type:'application/json'}));say('計画をファイルに保存しました。別の端末では「計画を開く」で読み込めます。')}catch{say('保存できませんでした。もう一度押してください。')}};
$('fload').onclick=()=>$('fjson').click();$('fjson').onchange=async e=>{const q=e.target.files[0];e.target.value='';if(!q)return;try{const o=JSON.parse(await q.text());if(o.app!=='juki-plan')throw 0;const n=clean(o.S);if(n.img.id){if(!okImg(o.img))throw 0;n.img.id=nid();reg(n.img.id,o.img);await kv('put',o.img,'img:'+n.img.id).catch(()=>{})}mode='';dr=[];guide('');V={z:1,x:0,y:0};VO={z:1,x:0,y:0};edit(()=>{S=n;sel=null},true);say('計画を開きました。')}catch{say('このファイルは開けませんでした。このページで保存した計画ファイルを選んでください。')}};
redraw(true);fill();
(async()=>{try{const t=await kv('get','state');if(t&&!undo.length){const n=clean(JSON.parse(t));if(n.img.id){const d=await kv('get','img:'+n.img.id);if(okImg(d))reg(n.img.id,d);else{n.img=first().img;say('前回の図面を読み込めませんでした。もう一度取り込んでください。')}}S=n;redraw(true);fill()}
 const ks=await kv('getAllKeys');for(const k of ks)if(String(k).startsWith('img:')&&k!=='img:'+S.img.id&&!IM[String(k).slice(4)])kv('delete',k).catch(()=>{})}catch{}booted=true})();
const ro=new ResizeObserver(()=>draw());ro.observe(cv);
}
</script></body></html>
