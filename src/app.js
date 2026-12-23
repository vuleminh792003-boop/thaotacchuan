import ExcelJS from 'exceljs';
import { db } from './store.js';
import { sb } from './supabase.js';
import { ME, logout, factoryOf, UNIT_RE, cleanUser } from './auth.js';

const $=s=>document.querySelector(s);
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
// UNITS không còn cố định: lấy từ các xưởng người dùng được phép thấy (cập nhật ở applyScope)
const UNITS=[];
let assets=null,workers={},records={},fac="",unit="",grp="",optf="",view="t",q="",openId=null;
const UA=()=>[...new Set(Object.values(workers).filter(w=>!w.moved||(w.movedDate&&date<=w.movedDate)).map(w=>w.unit))].sort();
const facs=()=>[...new Set(UA().map(factoryOf))].sort();
const unitsOfFac=f=>UA().filter(u=>!f||factoryOf(u)===f);
const OPH=[0,25,45,70,100,140,165,185,205,225,250,275,300,330];
const opH=o=>{let h=0;for(const c of String(o||"").trim().toLowerCase())h=(h*31+c.charCodeAt(0))>>>0;return OPH[h%OPH.length]};
const opb=o=>o?`<span class="op" style="--h:${opH(o)}">${esc(o)}</span>`:"";
const todayStr=()=>{const d=new Date();return new Date(d-d.getTimezoneOffset()*6e4).toISOString().slice(0,10)};
let date=todayStr();
const rid=(d,w)=>d+"_"+w;
const has=v=>v!=null&&v!=="";
function toast(t,ms){const m=$("#msg");m.textContent=t;m.style.display="block";clearTimeout(toast.t);toast.t=setTimeout(()=>m.style.display="none",ms||2500)}
const pct=v=>typeof v==="number"?(v*100).toFixed(1).replace(/\.0$/,"")+"%":(v||"");

// ---- tải file (thay claude.use("downloads"))
const downloads={async save({filename,data}){
  const blob=data instanceof Blob?data:new Blob([data]);
  const file=new File([blob],filename,{type:blob.type});
  // iOS/Android: dùng Share sheet nếu trình duyệt hỗ trợ chia sẻ file
  if(/iPhone|iPad|iPod/.test(navigator.userAgent)&&navigator.canShare&&navigator.canShare({files:[file]})){try{await navigator.share({files:[file]});return}catch(e){if(e.name==="AbortError")return}}
  const u=URL.createObjectURL(blob),a=document.createElement("a");a.href=u;a.download=filename;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),4000)}};

// ---- storage (db) with tolerant snapshot parsing
function docsOf(snap){const arr=snap.docs||snap;return Array.from(arr).map(d=>({id:d.id,...(typeof d.data==="function"?d.data():(d.data||{}))}))}
let isAdm=false,isSuper=false,assign={},people={},assignOK=false;
const can=(u,g)=>ME.can(u,g);
const canW=w=>!!w&&ME.can(w.unit,w.group);
const dis=w=>canW(w)?"":"disabled";
// Tên tài khoản = Tên - Vị trí - Bộ phận (ví dụ: Thúy - Trainer - 2IE2)
const composeName=(n,v,b)=>[n,v,b].map(x=>String(x||"").trim()).filter(Boolean).join(" - ");
const splitName=s=>{const q=String(s||"").split(" - ").map(x=>x.trim());return q.length>=3?{n:q[0],v:q[1],b:q.slice(2).join(" - ")}:{n:String(s||""),v:"",b:""}};
let NAMES=[]; // tên hiển thị của các tài khoản — dùng làm danh sách xổ xuống cho Sup / Trainer
async function loadNames(P){try{if(!P){if(!isAdm)return;const r=await sb.from("profiles").select("username,display_name");if(r.error)return;P=r.data}
  NAMES=[...new Set(P.filter(p=>p.display_name&&p.display_name.trim()&&p.display_name!==p.username).map(p=>p.display_name.trim()))].sort((a,b)=>a.localeCompare(b,"vi"))}catch(_){}}
const RLALL={admin:"Quản trị",subadmin:"Admin nhỏ",editor:"Nhập liệu",viewer:"Chỉ xem"};
const roleOpts=()=>ME.isAdmin()?RLALL:{editor:RLALL.editor,viewer:RLALL.viewer}; // admin nhỏ chỉ được giao 2 vai trò này
// Dữ liệu thô từ store -> chỉ giữ những CN (và bản ghi của họ) nằm trong phạm vi của user.
// Mọi màn hình / báo cáo đều đọc từ workers/records đã lọc nên tự động chỉ hiện đúng chuyền, xưởng, nhà máy của user.
let allW={},allR={};
function applyScope(){
  workers={};Object.values(allW).forEach(w=>{if(ME.sees(w.unit,w.group))workers[w.id]=w});
  records={};Object.values(allR).forEach(r=>{if(workers[r.w])records[r.id]=r});
  // danh sách mặc định như bản cũ (admin luôn thấy), cộng thêm xưởng mới phát sinh từ dữ liệu; user khác chỉ thấy xưởng trong phạm vi
  const base=[];
  const us=[...new Set([...base,...Object.values(workers).map(w=>w.unit)])].sort();UNITS.length=0;UNITS.push(...us);
}
async function init(){
  isAdm=ME.isManager();isSuper=ME.isAdmin();loadNames(); // isAdm = admin lớn hoặc admin nhỏ; isSuper = chỉ admin lớn
  $("#admb").hidden=false;
  render();
  db.collection("workers").onSnapshot(s=>{allW={};docsOf(s).forEach(w=>allW[w.id]=w);applyScope();soft();wkL=true;tryDaily()});
  db.collection("records").onSnapshot(s=>{allR={};docsOf(s).forEach(r=>allR[r.id]=r);applyScope();soft();rcL=true;tryDaily()});
}
const saveT={},rawEff={};let pend=false;
const typing=()=>{const a=document.activeElement;return !!(a&&a.matches&&a.matches("#main input,#panel input,#panel textarea"))};
// dữ liệu từ máy khác về: không vẽ lại khi đang gõ / vừa chạm (tránh giật, nhảy màn hình) — đợi người dùng dừng tay rồi mới cập nhật
let softT=null;
const soft=()=>{if(typing()||Date.now()-lastAct<1500){pend=true;clearTimeout(softT);softT=setTimeout(soft,1600);return}pend=false;render()};
["pointerdown","keydown","touchstart","input"].forEach(ev=>document.addEventListener(ev,()=>{lastAct=Date.now()},{passive:true,capture:true}));
// chỉ vẽ lại đúng dòng công nhân vừa sửa, không vẽ lại cả bảng
function patchRow(wid){
  const w=workers[wid],cell=document.querySelector('#main .who[data-open="'+(window.CSS&&CSS.escape?CSS.escape(wid):wid)+'"]'),tr=cell&&cell.closest("tr");
  if(!w||!tr||!rowTrFn||view!=="t"){render(true);return}
  refreshPw();
  const ae=document.activeElement,k=ae&&tr.contains(ae)&&ae.dataset?ae.dataset.k:null,pos=ae&&ae.selectionStart,sy=window.scrollY;
  const tp=document.createElement("template");tp.innerHTML="<table><tbody>"+rowTrFn(w)+"</tbody></table>";const nr=tp.content.querySelector("tr");if(!nr){render(true);return}
  tr.replaceWith(nr);
  if(k){const e=nr.querySelector('[data-k="'+k+'"]');if(e){try{e.focus({preventScroll:true})}catch(_){}try{e.setSelectionRange(pos,pos)}catch(_){}}}
  if(Math.abs(window.scrollY-sy)>1)window.scrollTo(0,sy);
  kpi()}
function saveRec(w,patch,quiet){
  const wk=workers[w];if(wk&&!canW(wk)){toast("Bạn không được nhập chuyền "+(wk.group||"")+" ("+wk.unit+")");return}
  working.add(wkey(w)); // đang điền: chưa khóa cho tới khi bấm Xong
  const id=rid(date,w),r={...(records[id]||{date,w}),...patch,date,w};
  records[id]=r;quiet?kpi():patchRow(w);
  clearTimeout(saveT[id]);saveT[id]=setTimeout(async()=>{try{const{id:_,...d}=r;await db.collection("records").doc(id).set(d)}catch(e){toast("Lưu lỗi: "+e.message)}},400);
}
const nrm=x=>String(x||"").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/đ/g,"d").replace(/\s+/g," ").trim();
function otherOp(w,note){const n=nrm(note);if(!n||!w)return null;const own=nrm(w.opt);if(own&&n.includes(own))return null;
  const ops=new Set([...Object.values(workers).map(x=>nrm(x.opt)),...Object.keys(TTL).map(nrm)]);ops.delete("");ops.delete(own);
  let best=null;for(const o of ops)if(o.length>=4&&n.includes(o)&&(!best||o.length>best.length))best=o;return best}
function checkMoved(id,note){const w=workers[id];if(!w||w.moved)return false;const o=otherOp(w,note);if(!o||!canW(w))return false;
  const nw={...w,moved:true,movedNote:String(note).slice(0,200),movedDate:date};saveWorker(nw).then(()=>{toast("Đã chuyển "+w.name+" sang công đoạn khác — ngừng theo dõi",3500);render()}).catch(e=>{workers[id]=w;toast("Lưu lỗi: "+e.message)});return true}
async function saveWorker(w){if(!canW(w))throw new Error("Bạn không được sửa chuyền "+(w.group||"")+" ("+w.unit+")");const{id,...d}=w;workers[id]=w;await db.collection("workers").doc(id).set(d)}

// ---- filtering
const actW=()=>Object.values(workers).filter(w=>!w.moved);
const viewW=()=>Object.values(workers).filter(w=>!w.moved||(w.movedDate&&date<=w.movedDate));
const isAbs=r=>!!(r&&(r.note||typeof r.eff==="string")&&/(^|\s)(vang|nghi|absent)/.test((String(r.note||"")+" "+(typeof r.eff==="string"?r.eff:"")).normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/đ/gi,"d").toLowerCase().replace(/\s+/g," ").trim()));
const uOk=w=>unit==="ALL"||(unit?w.unit===unit:(!fac||factoryOf(w.unit)===fac)); // không chọn xưởng = tất cả xưởng của nhà máy
function list(){
  return viewW().filter(w=>uOk(w)&&(!grp||w.group===grp)&&(!optf||w.opt===optf)&&(!onlyNeed||needSet.has(w.id))&&
   (!q||(w.name+" "+w.empNo).toLowerCase().includes(q.toLowerCase())))
   .sort((a,b)=>a.unit.localeCompare(b.unit)||(a.group||"").localeCompare(b.group||"")||(a.opt||"").localeCompare(b.opt||"")||(a.order||0)-(b.order||0));
}
const recOf=w=>records[rid(date,w.id)]||{};

function kpi(){
  const L=list(),R=L.map(recOf);
  const entered=R.filter(r=>ttAny(r)||r.cl!=null||r.eff!=null||r.kq).length,ok=R.filter(r=>r.kq==="V").length,bad=R.filter(r=>r.kq==="X").length;
  const effs=R.map(r=>r.eff).filter(v=>typeof v==="number");
  $("#kpi").innerHTML=[[L.length,"Công nhân"],[entered,"Đã nhập ngày này"],[ok,"Đạt (V)"],[bad,"Không đạt (X)"],[effs.length?pct(effs.reduce((a,b)=>a+b,0)/effs.length):"–","%Eff TB"]].map(([a,b])=>`<div><b>${a}</b><span>${b}</span></div>`).join("");
  nudge();
}
// ---- nhắc điền thiếu: CN đã bắt đầu nhập (TT/CL/KQ) thì phải điền hết các ô còn lại (trừ Eff)
const hasData=r=>!!r&&(ttAny(r)||r.cl!=null||r.eff!=null||r.kq);
const FN={tt:"Số điểm dừng",tt2:"Số điểm dừng 2",cl:"Chất lượng",kq:"Đánh giá"};
// CN cũ (đã có dữ liệu ở ngày trước) hoặc đã bắt đầu nhập hôm nay: phải điền đủ TT/CL/KQ (trừ Eff)
function pendingW(){
  if(view!=="t"||date>todayStr())return[];
  const old=new Set();Object.values(records).forEach(x=>{if(x.date<date&&(ttAny(x)||x.cl!=null||x.kq))old.add(x.w)});
  return actW().filter(canW).map(w=>{const r=recOf(w);if(isAbs(r)||(r.note&&String(r.note).trim()))return null;
    if(!(old.has(w.id)||ttAny(r)||r.cl!=null||r.kq))return null;
    const m=[];if(!has(r.tt))m.push("tt");if(ttLabels(w)&&!has(r.tt2))m.push("tt2");if(r.cl==null)m.push("cl");if(!r.kq)m.push("kq");
    return m.length?{w,miss:m}:null}).filter(Boolean)
   .sort((x,y)=>x.w.unit.localeCompare(y.w.unit)||(x.w.group||"").localeCompare(y.w.group||"")||(x.w.opt||"").localeCompare(y.w.opt||"")||(x.w.order||0)-(y.w.order||0))}
function needs(){const out=[];pendingW().forEach(p=>p.miss.forEach(f=>out.push({w:p.w.id,f})));return out}
function goWorker(id){hideNext();const w=workers[id];if(!w)return;actWk="";view="t";unit=w.unit;grp=w.group||"";optf=w.opt||"";q="";const qi=$("#q");if(qi)qi.value="";$("#imd").classList.remove("show");render();setTimeout(()=>goNeed(id),80)} // người dùng chủ động chọn CN -> mới kéo tới ô cần điền
function hideNext(){const b=document.getElementById("nbar");if(b)b.remove()}
function showNext(me,nw){hideNext();const b=document.createElement("div");b.id="nbar";
  b.innerHTML=`<span>✓ Đã điền đủ ${esc(me?me.name:"")}</span><button type="button">Đánh dấu đã xong</button>`;
  b.querySelector("button").onclick=()=>{hideNext();if(me){working.delete(wkey(me.id));refreshPw();patchRow(me.id);toast("✓ Đã chốt "+me.name,1500)}};document.body.appendChild(b)}
function advance(wid){
  if(needs().some(n=>n.w===wid)){actWk=wid;nudge();return}
  if(!pendingW().length)toast("✓ Đã điền đủ cho tất cả CN",3500)}
document.addEventListener("change",e=>{const i=e.target;if(!i||!i.matches||!i.matches("input.num")||!i.dataset.w)return;const wid=i.dataset.w;
  setTimeout(()=>{if(wasP[wid]&&view==="t"&&!needs().some(n=>n.w===wid)&&hasData(records[rid(date,wid)]))advance(wid)},250)});
let dfU="",onlyNeed=false,needSet=new Set(),needKey=""; // onlyNeed: chỉ hiện CN còn cần điền (trong bộ lọc đang chọn)
function showDaily(){
  const P=pendingW();if(!P.length)return;
  const T={};P.forEach(p=>{const u=p.w.unit,g=p.w.group||"";(T[u]=T[u]||{});T[u][g]=(T[u][g]||0)+1});
  const dm=date.split("-").reverse().join("/");
  $("#imb").innerHTML=`<div class="row" style="align-items:flex-start"><h3 style="flex:1">📋 Ngày ${dm} · cần điền: ${P.length} công nhân</h3><button id="dno" style="background:#dc2626;color:#fff;border-color:#dc2626;font-weight:600">✕ Đóng</button></div>`+
   Object.keys(T).sort().map(u=>{const gs=Object.keys(T[u]).sort(),n=gs.reduce((a,g)=>a+T[u][g],0);
     return `<div class="sh"><div style="display:flex;justify-content:space-between;gap:8px"><b>${esc(u)}</b><b>${n} CN</b></div><div style="display:flex;flex-wrap:wrap;gap:6px;margin-top:6px">${gs.map(g=>`<button type="button" data-gu="${esc(u)}" data-gg="${esc(g)}">${esc(g||"–")} · <b>${T[u][g]}</b></button>`).join("")}</div></div>`}).join("")+
   `<div class="row" style="margin-top:10px"><button class="pri" id="dgo">Điền ngay →</button></div>`;
  $("#imd").classList.add("show");
  $("#imb").onclick=e=>{const g=e.target.closest("[data-gu]");if(g){const u=g.dataset.gu;view="t";fac=factoryOf(u);unit=u;grp=g.dataset.gg||"";optf="";q="";const qi=$("#q");if(qi)qi.value="";$("#imd").classList.remove("show");render();return}if(e.target.id==="dgo"){goWorker(P[0].w.id);return}if(e.target.id==="dno")$("#imd").classList.remove("show")}}
// Nút đỏ "Cần điền": liệt kê CN còn phải điền theo bộ lọc đang chọn; bấm một CN thì chạy tới ô của CN đó
function showNeedList(){
  const P=pendingW().filter(p=>uOk(p.w)&&(!grp||p.w.group===grp)&&(!optf||p.w.opt===optf));
  if(!P.length){toast("✓ Đã điền đủ");return}
  const dm=date.split("-").reverse().join("/");
  $("#imb").innerHTML=`<div class="row" style="align-items:flex-start"><h3 style="flex:1">📋 Ngày ${dm} · còn ${P.length} công nhân cần điền</h3><button id="dno" style="background:#dc2626;color:#fff;border-color:#dc2626;font-weight:600">✕ Đóng</button></div>`+
   P.map(p=>`<div class="sh" data-gw="${esc(p.w.id)}" style="cursor:pointer;display:flex;justify-content:space-between;gap:8px;align-items:center"><div><b>${esc(p.w.name)}</b> <small>${esc(p.w.empNo)} · ${esc(p.w.unit)}</small></div><div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap;justify-content:flex-end"><span style="background:var(--pri);color:#fff;border-radius:8px;padding:3px 9px;font-weight:700;font-size:13px">${esc(p.w.group||"–")}</span>${p.w.opt?`<span class="op on" style="--h:${opH(p.w.opt)};font-weight:700">${esc(p.w.opt)}</span>`:""}</div></div>`).join("")+
   `<div class="row" style="margin-top:10px"><button class="pri" id="dgo">Điền lần lượt →</button></div>`;
  $("#imd").classList.add("show");
  $("#imb").onclick=e=>{const g=e.target.closest("[data-gw]");if(g){goWorker(g.dataset.gw);return}if(e.target.id==="dgo"){goWorker(P[0].w.id);return}if(e.target.id==="dno")$("#imd").classList.remove("show")}}
let dailyDone=false,wkL=false,rcL=false;
function tryDaily(){if(dailyDone||!wkL||!rcL)return;dailyDone=true;dfU="";setTimeout(()=>{if(!showDup())showDaily()},400)}
function needEl(n){const id=CSS.escape?n.w:n.w;const sel=n.f==="tt"||n.f==="tt2"?`input[data-k="${n.f}-${n.w.replace(/"/g,'\\"')}"]`:`button[data-w="${n.w.replace(/"/g,'\\"')}"][data-f="${n.f}"]`;const e=document.querySelector(sel);return e?{e,td:e.closest("td")}:null}
let actWk="";const wasP={};
function nudge(){
  document.querySelectorAll("input.nfp").forEach(i=>{i.classList.remove("nfp");i.placeholder="Số"});
  document.querySelectorAll("span.nf").forEach(x=>x.remove());
  const p=actWk&&pendingW().find(x=>x.w.id===actWk);if(!p)return;
  const x=needEl({w:p.w.id,f:p.miss[0]});if(!x)return;
  if(x.e.tagName==="INPUT"){x.e.classList.add("nfp");x.e.placeholder="Chưa điền"}
  else if(x.td){const sp=document.createElement("span");sp.className="nf";sp.textContent="Chưa điền";x.td.appendChild(sp)}}
function goNeed(wid){if(wid)actWk=wid;
  const N=needs(),n=wid?N.find(x=>x.w===wid):N[0];if(!n)return;
  let tries=0;
  const go=()=>{const x=needEl(n);
    if(!x){if(tries++<5)setTimeout(go,150);return}
    const r=x.td.getBoundingClientRect();
    window.scrollTo({top:Math.max(0,window.scrollY+r.top-Math.round(window.innerHeight/3))});
    const row=x.td.closest("tr");if(row&&row.scrollIntoView&&tries===0){try{x.td.scrollIntoView({block:"center"})}catch(_){}}
    if(x.e.tagName==="INPUT"){const a=document.activeElement;if(!a||a===document.body||a.tagName!=="INPUT"||a!==x.e){try{x.e.focus({preventScroll:true})}catch(_){}}}
    nudge()};
  go();setTimeout(go,200);setTimeout(()=>{const x=needEl(n);if(x){const r=x.td.getBoundingClientRect();if(r.top<0||r.bottom>window.innerHeight)go()}},700)}

// ---- chốt từng công nhân: điền xong bấm "Xong" để khóa; dữ liệu đã chốt phải bấm "Sửa" mới sửa được (tránh bấm nhầm)
const working=new Set();let pwc=new Map(),lastWk="";
const wkey=w=>date+"|"+w;
const refreshPw=()=>{pwc=new Map(pendingW().map(p=>[p.w.id,p.miss]))};
const missOf=w=>pwc.get(w)||[];
const isDone=w=>{const r=recOf(w);return (hasData(r)||isAbs(r)||!!(r.note&&String(r.note).trim()))&&!missOf(w.id).length};
const isLocked=w=>canW(w)&&view==="t"&&!working.has(wkey(w.id))&&isDone(w);
const lkA=w=>isLocked(w)?" readonly":"";
const gk=c=>c?" gok":"";
// dòng ngay dưới chú thích của công nhân: đã điền đủ -> "Đánh dấu đã xong"; đã chốt -> "Muốn sửa?"
const inlineBar=w=>{if(!canW(w)||view!=="t")return"";
  if(isLocked(w))return `<div class="dnbar lkd"><span>🔒 Đã chốt</span><button type="button" data-unlock="${esc(w.id)}">✎ Sửa</button></div>`;
  return (working.has(wkey(w.id))&&isDone(w))?`<div class="dnbar"><span>✓ Đã điền đủ</span><button type="button" data-done="${esc(w.id)}">Đánh dấu đã xong</button></div>`:""};
const hidePrompt=()=>{const b=document.getElementById("pbar");if(b)b.remove()};
function showPrompt(msg,btns){hidePrompt();const b=document.createElement("div");b.id="pbar";b.innerHTML=`<span>${msg}</span><div>`+btns.map((x,i)=>`<button type="button" data-pb="${i}" class="${x.cls||""}">${x.t}</button>`).join("")+`</div>`;b.onclick=e=>{const k=e.target.closest("[data-pb]");if(!k)return;const f=btns[+k.dataset.pb].fn;hidePrompt();if(f)f()};document.body.appendChild(b)}
const labelsOf=m=>m.map(f=>FN[f]||f).join(", ");
function checkLeave(prev){const w=workers[prev];if(!w||!working.has(wkey(prev)))return;refreshPw();const m=missOf(prev);if(!hasData(recOf(w))||!m.length)return;
  showPrompt(`<b>${esc(w.name)}</b>: còn <b>${esc(labelsOf(m))}</b> chưa điền`,[{t:"Điền tiếp",cls:"pri",fn:()=>goNeed(prev)},{t:"Đóng"}])}
function askLocked(id){const w=workers[id];if(!w)return;showPrompt(`<b>${esc(w.name)}</b>: muốn sửa?`,[{t:"✎ Sửa",cls:"pri",fn:()=>{working.add(wkey(id));refreshPw();patchRow(id)}},{t:"Đóng"}])}
document.addEventListener("click",e=>{const t=e.target;if(!t.closest)return;
  const ul=t.closest("[data-unlock]");
  if(ul){e.stopPropagation();const id=ul.dataset.unlock;working.add(wkey(id));hidePrompt();refreshPw();patchRow(id);return}
  const dn=t.closest("[data-done]");
  if(dn){e.stopPropagation();const id=dn.dataset.done,w=workers[id];refreshPw();const m=missOf(id);
    if(m.length){showPrompt(`<b>${esc(w.name)}</b>: còn <b>${esc(labelsOf(m))}</b> chưa điền`,[{t:"Điền tiếp",cls:"pri",fn:()=>goNeed(id)},{t:"Đóng"}]);return}
    working.delete(wkey(id));hidePrompt();patchRow(id);toast("✓ Đã chốt "+w.name,1500);return}
  const tr=t.closest("tr.lk");
  if(tr&&!t.closest(".who,[data-edit],[data-ne],.lkb,[data-unlock]")){e.preventDefault();e.stopPropagation();const wh=tr.querySelector(".who");if(wh)askLocked(wh.dataset.open)}},true);
// bàn phím hiện ra: bỏ "dính" thanh bộ lọc để có thêm chỗ nhìn
document.addEventListener("focusin",e=>{if(e.target.matches&&e.target.matches("#main input"))document.body.classList.add("kb")});
document.addEventListener("focusout",()=>setTimeout(()=>{const a=document.activeElement;if(!(a&&a.matches&&a.matches("#main input")))document.body.classList.remove("kb")},250));
let rowTrFn=null,lastAct=0;
function render(keepFocus){
  const sy=window.scrollY;refreshPw();
  const ae=document.activeElement,aid=ae&&ae.dataset&&ae.dataset.k,pos=ae&&ae.selectionStart;
  // bộ lọc: luôn chọn sẵn một xưởng / chuyền / công đoạn
  // nhà máy > xưởng: chỉ liệt kê những gì user được phép thấy
  const FS=facs();if(FS.length===1)fac=FS[0];else if(!FS.includes(fac))fac=(unit&&unit!=="ALL"&&FS.includes(factoryOf(unit)))?factoryOf(unit):""; // nhiều nhà máy: chưa chọn thì chưa sổ xưởng
  const UF=unitsOfFac(fac);
  if(view!=="o"&&unit!=="ALL"&&!UF.includes(unit))unit="";
  $("#facs").innerHTML=FS.length>1?FS.map(f=>`<button data-fac="${f}" class="${f===fac?"on":""}">${f}</button>`).join(""):"";
  $("#facs").parentElement.style.display=FS.length>1?"":"none";
  const PW=pendingW(),pcu=PW.filter(p=>uOk(p.w)&&(!grp||p.w.group===grp)&&(!optf||p.w.opt===optf)).length;
  if(onlyNeed){const k=[fac,unit,grp,optf,date].join("|");if(k!==needKey){needKey=k;needSet=new Set(PW.map(p=>p.w.id))}} // chốt danh sách khi đổi bộ lọc, để dòng không biến mất giữa lúc đang điền
  if(onlyNeed&&view!=="t"){onlyNeed=false}
  $("#units").innerHTML=UF.map(u=>`<button data-u="${u}" class="${u===unit?"on":""}">${u}</button>`).join("")+((pcu||onlyNeed)?`<button id="dneed" class="dneed">${onlyNeed?"✓ ":""}Cần điền: ${pcu}</button>`:"");
  const gs=[...new Set(actW().filter(uOk).map(w=>w.group).filter(Boolean))].sort();
  if(!gs.includes(grp))grp="";
  const showU=view==="o"||view==="e"||!!fac,showG=!!unit&&unit!=="ALL";
  $("#units").parentElement.style.display=showU?"":"none";
  $("#gchips").parentElement.style.display=showG?"":"none";
  $("#gchips").innerHTML=gs.map(g=>`<button data-g="${esc(g)}" class="${g===grp?"on":""}">${esc(g)}</button>`).join("");
  $("#grp").innerHTML='<option value="">Tất cả chuyền</option>'+gs.map(g=>`<option ${g===grp?"selected":""}>${esc(g)}</option>`).join("");
  const os=[...new Set(actW().filter(w=>uOk(w)&&(!grp||w.group===grp)).map(w=>w.opt).filter(Boolean))].sort();
  if(!os.includes(optf))optf="";
  $("#optf").innerHTML='<option value="">Tất cả công đoạn</option>'+os.map(o=>`<option ${o===optf?"selected":""}>${esc(o)}</option>`).join("");
  $("#opl").parentElement.style.display=grp?"":"none";
  $("#opl").innerHTML=os.map(o=>`<span class="op${o===optf?" on":""}" style="--h:${opH(o)}" data-op="${esc(o)}">${esc(o)}</span>`).join("");
  $("#date").value=date;$("#date").className=date===todayStr()?"today":"other";
  $("#back").hidden=view==="t";
  if(q)$("#q").hidden=false;
  const L=list();kpi();
  $("#vt").classList.toggle("on",view==="t");$("#vg").classList.toggle("on",view==="g");$("#vo").classList.toggle("on",view==="o");
  document.body.classList.toggle("ovw",view==="o"||view==="e");
  if(view==="e")$("#main").innerHTML=effView();
  else if(view==="o"){$("#main").innerHTML=overview();const t=document.querySelector("table.xl thead tr");if(t)document.querySelector(".mxw").style.setProperty("--h1",t.getBoundingClientRect().height+"px")}
  else if(!L.length){$("#main").innerHTML='<div class="empty">'+(Object.keys(workers).length?"Không có CN phù hợp bộ lọc.":"Chưa có công nhân. Vào Admin → Cập nhật danh sách công nhân.")+"</div>"}
    else if(view==="g")$("#main").innerHTML='<div class="grid">'+L.map(w=>{const r=recOf(w);return`<div class="gc ${r.kq==="V"?"ok":r.kq==="X"?"bad":""}" style="--h:${w.opt?opH(w.opt):0}" data-open="${esc(w.id)}"><div class="ph">${photo(w)}</div><b>${esc(w.name)}</b><small>${esc(w.empNo)}</small><div style="margin-top:4px">${opb(w.opt)}</div><button class="ed" data-edit="${esc(w.id)}">✎ Sửa</button></div>`}).join("")+"</div>";
  else{
    const hasT11=false;
    let h='<div class="tbl"><table class="ent"><thead><tr><th>Công nhân</th>'+(hasT11?'<th>%Eff-T11</th>':'')+'<th>Số điểm dừng</th><th>Chất lượng</th><th>Eff</th><th>Đánh giá</th><th>Chú thích</th></tr></thead><tbody>',last="";
    rowTrFn=w=>{const r=recOf(w);return (
      `<tr class="${isLocked(w)?"lk":""}"><td class="full wh"><div class="wr"><div class="who" data-open="${esc(w.id)}"><div class="av">${photo(w,true)}</div><div><b>${esc(w.name)}</b><small>${esc(w.empNo)}</small></div></div></div></td>
      ${hasT11?`<td data-l="%Eff-T11" class="c2">${w.effT11!=null&&w.effT11!==""?pct(+w.effT11):"–"}</td>`:""}
      <td data-l="Số điểm dừng">${(()=>{const L=ttLabels(w),i1=`<input class="num${gk(has(r.tt))}" ${dis(w)}${lkA(w)} data-k="tt-${esc(w.id)}" data-w="${esc(w.id)}" inputmode="decimal" placeholder="Số" value="${rawEff["tt-"+w.id]!==undefined?esc(rawEff["tt-"+w.id]):(r.tt!=null?esc(r.tt):"")}">`;
        if(!L)return i1;
        const i2=`<input class="num num2${gk(has(r.tt2))}" ${dis(w)}${lkA(w)} data-k="tt2-${esc(w.id)}" data-w="${esc(w.id)}" inputmode="decimal" placeholder="Số" value="${rawEff["tt2-"+w.id]!==undefined?esc(rawEff["tt2-"+w.id]):(r.tt2!=null?esc(r.tt2):"")}">`;
        return `<div class="tt2"><label><span>${L[0]}</span>${i1}</label><label><span>${L[1]}</span>${i2}</label></div>`})()}</td>
      <td data-l="Chất lượng" class="full">${seg(w.id,"cl",r.cl,[0,1,2,3,4,5].map(String),true)}</td>
      <td data-l="Eff"><input class="eff${gk(r.eff!=null&&r.eff!=="")}" ${dis(w)}${lkA(w)} data-k="eff-${esc(w.id)}" data-w="${esc(w.id)}" inputmode="decimal" placeholder="%" value="${rawEff["eff-"+w.id]!==undefined?esc(rawEff["eff-"+w.id]):(r.eff!=null?(typeof r.eff==="number"?+(r.eff*100).toFixed(2):esc(r.eff)):"")}"></td>
      <td data-l="Đánh giá" class="full">${seg(w.id,"kq",r.kq,["V","X"])}</td>
      <td data-l="Chú thích" class="full"><div class="ntw"><input class="note${gk(!!(r.note&&String(r.note).trim()))}" ${dis(w)}${lkA(w)} data-k="note-${esc(w.id)}" data-w="${esc(w.id)}" placeholder="Chú thích ngày này…" value="${rawEff["note-"+w.id]!==undefined?esc(rawEff["note-"+w.id]):esc(r.note||"")}"><button class="nbtn" data-ne="${esc(w.id)}" title="Sửa chú thích">✎ Sửa</button></div>${inlineBar(w)}</td></tr>`)};L.forEach(w=>{h+=rowTrFn(w)});
    $("#main").innerHTML=h+"</tbody></table></div>";
  }
  if(aid){const e=document.querySelector(`[data-k="${aid}"]`);if(e){try{e.focus({preventScroll:true})}catch(_){e.focus()}try{e.setSelectionRange(pos,pos)}catch(_){}}}
  if(Math.abs(window.scrollY-sy)>1)window.scrollTo(0,sy); // giữ nguyên vị trí cuộn, không giật
  nudge();
  if(openId&&workers[openId])drawer();
}
function photo(w,small){const u=photoUrl(w);return u?`<img src="${esc(u)}" alt="" onerror="this.replaceWith(document.createTextNode('${esc((w.name||"?").trim().split(/\s+/).pop().slice(0,1))}'))">`:esc((w.name||"?").trim().split(/\s+/).pop().slice(0,1))}
function photoUrl(w){return w.photoData||w.photoUrl||""}
function seg(w,f,val,opts,isCl){
  const lk=workers[w]&&!canW(workers[w])?"disabled":"";
  const clv=(records[rid(date,w)]||{}).cl;
  return `<div class="seg">`+opts.map(o=>`<button ${lk} data-w="${esc(w)}" data-f="${f}" data-v="${o}" class="${o==="V"?"v":o==="X"?"x":"n"} ${f==="kq"&&o==="V"&&Number(clv)!==5?"blk ":""}${String(val)===o||(isCl&&val!=null&&String(val)===o)?"on":""}">${isCl?o+"/5":o}</button>`).join("")+`</div>`;
}

// ---- events
document.addEventListener("focusout",e=>{if(e.target.closest&&e.target.closest("input[data-w]"))setTimeout(()=>{const a=document.activeElement;if(!(a&&a.matches&&a.matches("input[data-w]"))&&!window.__segTouch){actWk="";nudge()}},200)});
document.addEventListener("click",e=>{if(e.target.closest("#dneed"))showNeedList()});
document.addEventListener("focusin",e=>{const i=e.target.closest&&e.target.closest("input[data-w]");if(i)hideNext();if(i&&i.dataset.w)wasP[i.dataset.w]=needs().some(n=>n.w===i.dataset.w);if(i&&i.dataset.w){if(lastWk&&lastWk!==i.dataset.w)checkLeave(lastWk);lastWk=i.dataset.w}if(i&&i.dataset.w&&i.dataset.w!==actWk){actWk=i.dataset.w;nudge()}});
document.addEventListener("click",e=>{
  const b=e.target.closest("button[data-f]");
  if(b){if(lastWk&&lastWk!==b.dataset.w)checkLeave(lastWk);lastWk=b.dataset.w;actWk=b.dataset.w;window.__segTouch=true;setTimeout(()=>{window.__segTouch=false},400);if(b.dataset.f==="kq"&&b.dataset.v==="V"&&Number((records[rid(date,b.dataset.w)]||{}).cl)!==5){toast("Chỉ tích V (đạt) khi Chất lượng 5/5",2500);return}const cur=(records[rid(date,b.dataset.w)]||{})[b.dataset.f];let v=b.dataset.v;if(String(cur)===v)v=null;const pt={[b.dataset.f]:v};if(b.dataset.f==="cl"&&Number(v)!==5&&(records[rid(date,b.dataset.w)]||{}).kq==="V"){pt.kq=null;toast("Chất lượng dưới 5/5 → đã bỏ tick V, hãy tick X",3000)}saveRec(b.dataset.w,pt);if(v)setTimeout(()=>advance(b.dataset.w),150);return}
  if(e.target.closest("#cp")){const t=pushText();navigator.clipboard.writeText(t).then(()=>toast("Đã sao chép danh sách nhắc"),()=>showPt(t));return}
  const go=e.target.closest("[data-go]");if(go){e.stopPropagation();date=go.dataset.go.split("|")[0];view="t";openId=null;$("#dr").classList.remove("show");render();window.scrollTo(0,0);return}
  const dd=e.target.closest("tr[data-d]");if(dd){date=dd.dataset.d;render();return}
  const ed=e.target.closest("[data-edit]");if(ed){e.stopPropagation();openId=ed.dataset.edit;scrollForm=true;drawer();return}
  const ob=e.target.closest("[data-op]");if(ob){optf=optf===ob.dataset.op?"":ob.dataset.op;render();return}
  const gb=e.target.closest("[data-g]");if(gb){grp=grp===gb.dataset.g?"":gb.dataset.g;optf="";render();return}
  const fb=e.target.closest("[data-fac]");if(fb){fac=fac===fb.dataset.fac?"":fb.dataset.fac;unit="";grp="";optf="";render();return}
  const u=e.target.closest("[data-u]");if(u){unit=unit===u.dataset.u?"":u.dataset.u;grp="";optf="";render();return}
  const o=e.target.closest("[data-open]");if(o){openId=o.dataset.open;drawer();return}
});
document.addEventListener("input",e=>{
  const t=e.target;
  if(t.matches&&t.matches("input.num,input.eff,input.note"))t.classList.toggle("gok",t.value.trim()!=="");
  if(t.classList.contains("note")){rawEff[t.dataset.k]=t.value;saveRec(t.dataset.w,{note:t.value.trim()||null},true);return}
  if(t.classList.contains("gnote")){const w=workers[openId];if(!w)return;w.note=t.value;clearTimeout(saveT["n"+w.id]);saveT["n"+w.id]=setTimeout(()=>saveWorker({...workers[w.id]}).catch(e=>toast("Lưu lỗi: "+e.message)),600);return}
  if(t.classList.contains("num")){rawEff[t.dataset.k]=t.value;const s=t.value.trim().replace(",",".");const n=parseFloat(s);saveRec(t.dataset.w,{[t.classList.contains("num2")?"tt2":"tt"]:s===""?null:(isNaN(n)?s:n)},true);return}
  if(t.classList.contains("eff")){rawEff[t.dataset.k]=t.value;const s=t.value.trim().replace(",",".");let v=null;if(s!==""){const n=parseFloat(s);v=/^\d*\.?\d+%?$|^\d+\.$/.test(s)&&!isNaN(n)?(n>2?n/100:n):s}saveRec(t.dataset.w,{eff:v},true)}
});
document.addEventListener("focusout",()=>setTimeout(()=>{if(!typing()){for(const k in rawEff)delete rawEff[k];if(pend)soft()}},60)); // không vẽ lại cả bảng mỗi lần rời ô nhập
document.addEventListener("change",e=>{const t=e.target;if(t.classList&&t.classList.contains("note")&&t.value.trim())checkMoved(t.dataset.w,t.value.trim())});
document.addEventListener("keydown",e=>{const t=e.target;if(e.key!=="Enter"||!t.matches||!t.matches("#main input.eff,#main input.num,#main input.note"))return;e.preventDefault();const all=[...document.querySelectorAll("#main input."+[...t.classList].find(c=>["eff","num","note"].includes(c)))],n=all[all.indexOf(t)+1];if(n)n.focus();else t.blur()});
document.addEventListener("change",e=>{const k=e.target.dataset&&e.target.dataset.ov;if(!k)return;ov[k]=e.target.value;if(k==="unit")ov.grp="";render()});
$("#grp").onchange=e=>{grp=e.target.value;render()};
$("#optf").onchange=e=>{optf=e.target.value;render()};
$("#q").oninput=e=>{q=e.target.value;render()};
$("#date").onchange=e=>{if(e.target.value){date=e.target.value;render()}};
const shift=n=>{const d=new Date(date+"T00:00:00");d.setDate(d.getDate()+n);date=new Date(d-d.getTimezoneOffset()*6e4).toISOString().slice(0,10);render()};
$("#prev").onclick=()=>shift(-1);$("#next").onclick=()=>shift(1);$("#today").onclick=()=>{date=todayStr();render()};
$("#ve").onclick=()=>{view="e";unit="ALL";grp="";optf="";render()};
$("#vo").onclick=()=>{view="o";unit="ALL";grp="";optf="";render()};
$("#vt").onclick=()=>{view="t";render()};$("#vg").onclick=()=>{view="g";render()};
$("#add").onclick=()=>{openId="__new";drawer()};
$("#sbtn").onclick=()=>{const q2=$("#q");q2.hidden=!q2.hidden;if(!q2.hidden)q2.focus();else{q="";q2.value="";render()}};
$("#back").onclick=()=>{view="t";if(unit==="ALL")unit=UNITS[0];grp="";optf="";render()};
// ---- Template: file mẫu đúng định dạng app đọc được
function tplUI(){
  $("#imb").innerHTML=`<h3>📄 Template — tải file mẫu</h3>
  <div class="admg"><button class="pri" data-tpl="wl">⬇ Template cập nhật danh sách công nhân</button><button class="pri" data-tpl="usr">⬇ Template danh sách user (trainer)</button><button class="pri" data-tpl="data">⬇ Template cập nhật eff</button></div>
  <div class="row"><button id="impNo">Đóng</button></div>`;
  $("#imd").classList.add("show");
  $("#imb").onclick=e=>{const b=e.target.closest("[data-tpl]");if(!b)return;if(b.dataset.tpl==="data"){effPick();return}makeTpl(b.dataset.tpl).catch(er=>toast("Lỗi: "+(er.message||er)))}}
// chọn xưởng cho Template cập nhật eff: tải kèm danh sách công nhân của các xưởng đã chọn
function effPick(){
  const UF={};Object.values(workers).filter(w=>!w.moved).forEach(w=>{const f=factoryOf(w.unit);((UF[f]=UF[f]||{})[w.unit]=(UF[f][w.unit]||0)+1)});
  const F=Object.keys(UF).sort();
  $("#imb").innerHTML=`<h3>⬇ Template cập nhật eff</h3><div class="ls">Chọn xưởng — file có sẵn danh sách công nhân của các xưởng đó</div>
  <div class="row" style="margin:6px 0;align-items:center"><span class="ls" style="margin:0">Từ ngày</span><input type="date" id="efrom" value="${todayStr()}"><span class="ls" style="margin:0">đến</span><input type="date" id="eto" value="${todayStr()}"></div>
  <div class="ulist2" style="padding:8px 12px">${F.map(f=>`<div style="margin:4px 0"><b>${esc(f.toUpperCase())}</b></div>`+Object.keys(UF[f]).sort().map(u=>`<label class="ck" style="margin-left:10px"><input type="checkbox" data-eu="${esc(u)}" checked><span>${esc(u)} <small style="color:var(--mute)">· ${UF[f][u]} CN</small></span></label>`).join("")).join("")||`<div class="ls">Chưa có công nhân.</div>`}</div>
  <div class="row" style="margin-top:10px"><button class="pri" id="egoo" ${F.length?"":"disabled"}>⬇ Tải xuống</button><button id="eblank">Mẫu trống</button><button id="eback">Quay lại</button></div>`;
  $("#imb").onchange=null;$("#imb").oninput=null;
  $("#imb").onclick=e=>{const T=e.target;
    if(T.id==="eback"){tplUI();return}
    const rg=()=>{let f=$("#efrom").value||todayStr(),t=$("#eto").value||f;if(t<f)[f,t]=[t,f];if((new Date(t)-new Date(f))/864e5+1>62){toast("Tối đa 62 ngày");return null}return{from:f,to:t}};
    if(T.id==="eblank"){const r=rg();if(r)makeTpl("data",null,r).catch(er=>toast("Lỗi: "+(er.message||er)));return}
    if(T.id!=="egoo")return;const s=new Set([...$("#imb").querySelectorAll("[data-eu]:checked")].map(i=>i.dataset.eu));
    if(!s.size){toast("Chọn ít nhất một xưởng");return}
    const r=rg();if(!r)return;T.disabled=true;makeTpl("data",s,r).then(()=>{T.disabled=false}).catch(er=>{T.disabled=false;toast("Lỗi: "+(er.message||er))})}}
async function makeTpl(kind,units,range){
  const wb=new ExcelJS.Workbook(),F={name:"Arial"},FILL={type:"pattern",pattern:"solid",fgColor:{argb:"FFDCE6F1"}};
  const hdr=c=>{c.font={bold:true,name:"Arial"};c.fill=FILL;c.border=BD;c.alignment={horizontal:"center",vertical:"middle",wrapText:true}};
  const cell=c=>{c.font=F;c.border=BD};
  const guide=(lines)=>{const g=wb.addWorksheet("Hướng dẫn");lines.forEach((l,i)=>{const c=g.getCell(i+1,1);c.value=l;c.font={name:"Arial",bold:i===0,size:i===0?13:11};c.alignment={wrapText:true,vertical:"top"}});g.getColumn(1).width=110};
  let fname;
  if(kind==="usr"){
    fname="Template danh sách user.xlsx";
    const ws=wb.addWorksheet("Danh sách trainer");
    ws.addRow(["STT","Tên","Vị trí","Bộ phận","MSNV","Xưởng phụ trách","Chuyền phụ trách (bỏ trống nếu phụ trách nguyên xưởng)"]).eachCell(hdr);
    [[1,"Thúy","Trainer","2IE2","100001","2U01",""],[2,"Thư","Trainer","2IE2","100002","2U02",""],[3,"Thu","Trainer","2IE3","100003","2U03","203S01 -> 203S05"],[4,"Lan","Sup","2IE2","100004","2U01","201S05, 201S17+18"]].forEach(r=>ws.addRow(r).eachCell(cell));
    [6,18,14,14,14,18,52].forEach((w,i)=>ws.getColumn(i+1).width=w);ws.getRow(1).height=34;ws.views=[{state:"frozen",ySplit:1}];
    guide(["Hướng dẫn: Template danh sách user (trainer)","Bước 1. Xóa các dòng ví dụ (giữ nguyên hàng tiêu đề).","Bước 2. Mỗi người một dòng. Điền Tên, Vị trí (Trainer, Sup…), Bộ phận (ví dụ 2IE2). App ghép thành tên tài khoản dạng: Tên - Vị trí - Bộ phận (ví dụ Thúy - Trainer - 2IE2).","Bước 3. Điền MSNV (chỉ chữ và số, không dấu, không cách, chính là tên đăng nhập) và Xưởng phụ trách, ví dụ 2U01.","Bước 4. Điền Chuyền phụ trách. Để TRỐNG nếu phụ trách cả xưởng. Nhiều chuyền: ngăn cách bằng dấu phẩy, ví dụ 201S05, 201S17+18. Dải chuyền: 203S01 -> 203S05.","Bước 5. Lưu file, vào Admin → Người dùng & phân quyền → ⬆ Tải danh sách trainer.","Lưu ý: mật khẩu mặc định là 123456. Chỉ điền Tên, Vị trí, Bộ phận và MSNV cũng được, phạm vi tick sau trong app."]);
  }else if(kind==="data"){
    fname="Template eff.xlsx";
    if(isAdm&&!NAMES.length)await loadNames();
    const us=units&&units.size?[...units].sort():null;
    fname=us?"Template eff "+(us.length>8?us.slice(0,6).join(", ")+"… ("+us.length+" xưởng)":us.join(", "))+".xlsx":"Template eff trống.xlsx";
    const D=[];{const f0=range&&range.from||todayStr(),t0=range&&range.to||f0;for(let d=f0;d<=t0&&D.length<62;d=addDays(d,1))D.push(d)}
    const col=(a,b)=>String(a||"").localeCompare(String(b||""),"vi",{numeric:true});
    const mk=(name,rows)=>{
      const ws=wb.addWorksheet(name);
      ws.getCell("A1").value="TEMPLATE CẬP NHẬT EFF — nhập %Eff vào cột %Eff của từng ngày";ws.getCell("A1").font={bold:true,name:"Arial",size:12};
      ws.getCell("A2").value=us?"Danh sách công nhân đang theo dõi của xưởng "+name+". Xem sheet \"Hướng dẫn\".":"Mỗi xưởng một sheet, tên sheet là mã xưởng (2U01, 2U02…). Xem sheet \"Hướng dẫn\".";ws.getCell("A2").font={italic:true,name:"Arial"};
      ["Unit","Emp. No.","Emp.Name","Emp. Group","Opt","Style","SCP"].forEach((h,i)=>{hdr(ws.getCell(4,i+1));ws.getCell(4,i+1).value=h;hdr(ws.getCell(5,i+1))});
      ws.mergeCells(4,8,4,9);hdr(ws.getCell(4,8));ws.getCell(4,8).value="Người training";hdr(ws.getCell(4,9));
      ws.getCell(5,8).value="Sup";ws.getCell(5,9).value="Trainer";hdr(ws.getCell(5,8));hdr(ws.getCell(5,9));
      D.forEach((d,j)=>{hdr(ws.getCell(4,10+j));ws.getCell(4,10+j).value=d.split("-").reverse().join("/");ws.getCell(5,10+j).value="%Eff";hdr(ws.getCell(5,10+j))});
      rows.forEach((r,i)=>{const row=ws.getRow(6+i);r.forEach((v,k)=>{if(v!=null&&v!=="")row.getCell(k+1).value=v});D.forEach((d,j)=>{row.getCell(10+j).numFmt="0%"});for(let c=1;c<=9+D.length;c++)cell(row.getCell(c))});
      if(NAMES.length){for(let r=6;r<=5+rows.length+300;r++)for(const c of [8,9])ws.getCell(r,c).dataValidation={type:"list",allowBlank:true,formulae:["DS!$A$1:$A$"+NAMES.length],showErrorMessage:true,errorStyle:"stop",errorTitle:"Chọn trong danh sách",error:"Chọn tên có sẵn trong danh sách (tên tài khoản)."}}
      {const HD=["Unit","Emp. No.","Emp.Name","Emp. Group","Opt","Style","SCP","Sup","Trainer"];
        HD.forEach((h,i)=>{let m=h.length;rows.forEach(r=>{m=Math.max(m,String(r[i]??"").length)});ws.getColumn(i+1).width=Math.min(48,Math.max(8,Math.ceil(m*1.2)+2))});
        D.forEach((d,j)=>ws.getColumn(10+j).width=12)}
      ws.views=[{state:"frozen",xSplit:3,ySplit:5}]};
    if(us){
      const act=Object.values(workers).filter(w=>!w.moved);
      us.forEach(u=>mk(u,act.filter(w=>w.unit===u).sort((a,b)=>col(a.group,b.group)||(a.order||0)-(b.order||0)||col(a.opt,b.opt)||col(a.empNo,b.empNo)).map(w=>[w.unit,w.empNo,w.name,w.group,w.opt,w.style,w.scp,w.sup,w.trainer])))
    }else mk("2U01",[["2U01","100001","NGUYỄN VĂN A","201S05","Chắp sườn","ST-001","S","",""],["2U01","100002","TRẦN THỊ B","201S05","Tra tay","ST-001","M","",""],["2U01","100003","LÊ THỊ C","201S17+18","Tra tay","ST-002","N","",""]]);
    if(NAMES.length){const ds=wb.addWorksheet("DS");NAMES.forEach((n,i)=>{ds.getCell(i+1,1).value=n});ds.state="hidden"}
    guide(us?["Hướng dẫn: Template cập nhật eff (Tải file lên)","Bước 1. Mỗi xưởng một sheet, đã có sẵn danh sách công nhân đang theo dõi (kèm chuyền, công đoạn, Style, SCP, Sup, Trainer).","Bước 2. Nhập %Eff của từng công nhân vào cột %Eff (ví dụ 85% hoặc 0.85). Ngày ghi ở ô ngay phía trên chữ %Eff, dạng dd/mm/yyyy.","Bước 3. Thêm ngày: sao chép cột %Eff sang bên phải rồi đổi ngày.","Bước 4. Công nhân mới: thêm dòng cuối. Công nhân nghỉ hoặc chuyển đi: tô xám ô tên.","Bước 5. Lưu file, vào Admin → ⬆ Tải file lên (cập nhật eff).","Lưu ý: ô nào để trống thì không đổi. Các thông tin khác trong file có sửa thì app cũng tự cập nhật."]:["Hướng dẫn: Template cập nhật eff (Tải file lên)","Bước 1. Xóa 3 dòng ví dụ ở bên dưới.","Bước 2. Mỗi công nhân một dòng: Unit (ví dụ 2U01), Emp. No. (mã NV, chỉ chữ và số), Emp.Name, Emp. Group (chuyền).","Bước 3. Nhập %Eff của từng ngày vào cột %Eff (ví dụ 85% hoặc 0.85). Ngày ghi ở ô ngay phía trên chữ %Eff, dạng dd/mm/yyyy.","Bước 4. Thêm ngày: sao chép cột %Eff sang bên phải rồi đổi ngày.","Bước 5. Công nhân nghỉ hoặc chuyển đi: tô xám ô tên.","Bước 6. Lưu file, vào Admin → ⬆ Tải file lên (cập nhật eff)."]);
  }else{
    fname="Template cập nhật danh sách công nhân.xlsx";
    const ws=wb.addWorksheet("2U01");
    ws.getCell("A1").value="TEMPLATE CẬP NHẬT DANH SÁCH CÔNG NHÂN — xóa các dòng ví dụ rồi nhập danh sách thật";ws.getCell("A1").font={bold:true,name:"Arial",size:12};
    ws.getCell("A2").value="Mỗi xưởng một sheet, tên sheet là mã xưởng (2U01, 2U02…). Xem sheet \"Hướng dẫn\".";ws.getCell("A2").font={italic:true,name:"Arial"};
    const H=["Unit","Emp. No.","Emp.Name","Emp. Group","Opt","Style","SCP"];
    H.forEach((h,i)=>{hdr(ws.getCell(4,i+1));ws.getCell(4,i+1).value=h;hdr(ws.getCell(5,i+1))});
    ws.mergeCells(4,8,4,9);hdr(ws.getCell(4,8));ws.getCell(4,8).value="Người training";hdr(ws.getCell(4,9));
    ws.getCell(5,8).value="Sup";ws.getCell(5,9).value="Trainer";hdr(ws.getCell(5,8));hdr(ws.getCell(5,9));
    if(isAdm&&!NAMES.length)await loadNames();
    const S=[["2U01","100001","NGUYỄN VĂN A","201S05","Chắp sườn","ST-001","S","Nga","Thúy"],["2U01","100002","TRẦN THỊ B","201S05","Tra tay","ST-001","M","Nga","Thúy"],["2U01","100003","LÊ THỊ C","201S17+18","Tra tay","ST-002","N","Hằng","Thúy"]];
    if(NAMES.length){S.forEach(r=>{r[7]=NAMES[0];r[8]=NAMES[NAMES.length>1?1:0]});const ds=wb.addWorksheet("DS");NAMES.forEach((n,i)=>{ds.getCell(i+1,1).value=n});ds.state="hidden";
      for(let r=6;r<=1500;r++)for(const c of [8,9])ws.getCell(r,c).dataValidation={type:"list",allowBlank:true,formulae:["DS!$A$1:$A$"+NAMES.length],showErrorMessage:true,errorStyle:"stop",errorTitle:"Chọn trong danh sách",error:"Chọn tên có sẵn trong danh sách (tên tài khoản)."}}
    S.forEach((r,i)=>{const row=ws.getRow(6+i);r.forEach((v,k)=>{row.getCell(k+1).value=v});for(let c=1;c<=9;c++)cell(row.getCell(c))});
    [8,12,26,14,14,10,8,12,12].forEach((w,i)=>ws.getColumn(i+1).width=w);ws.views=[{state:"frozen",xSplit:3,ySplit:5}];
    guide(["Hướng dẫn: Template cập nhật danh sách công nhân","Bước 1. Xóa 3 dòng ví dụ ở bên dưới.","Bước 2. Mỗi công nhân một dòng: Unit (ví dụ 2U01), Emp. No. (mã NV, chỉ chữ và số, không trùng), Emp.Name, Emp. Group (chuyền, ghi đúng như đang dùng, ví dụ 201S17+18).","Bước 3. Cột Sup và Trainer: bấm vào ô, chọn tên trong danh sách xổ xuống (tên tài khoản).","Bước 4. Lưu file, vào Admin → ⬆ Cập nhật danh sách công nhân.","Lưu ý: file chỉ thêm công nhân mới và sửa thông tin, không xóa hay ngừng theo dõi ai. Muốn ngừng theo dõi: Admin → Sửa đổi danh sách theo dõi."]);
  }  const buf=await wb.xlsx.writeBuffer();
  await downloads.save({filename:fname,data:new Blob([buf],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"})});
  toast("Đã tải "+fname,2500);
}
function adminUI(){
  const A=isAdm;
  $("#imb").innerHTML=`<h3>${A?"Admin":"Menu"} <small style="font-weight:400;color:var(--mute)">· ${ME.role==="admin"?"Quản trị":ME.role==="subadmin"?"Admin nhỏ":ME.role==="editor"?"Nhập liệu":"Chỉ xem"}</small></h3><div class="admg"><button data-adm="vo">📊 Tổng quan</button><button data-adm="vg">🖼 Ảnh công nhân</button><button data-adm="ve">📈 Hiệu quả dự án</button>${A?`<button class="up" data-adm-wl="1">⬆ Cập nhật danh sách công nhân</button><button class="up" data-adm="imp">⬆ Tải file lên (cập nhật eff)</button><button class="pri" data-adm-tpl="1">⬇ Template — tải file mẫu</button><button class="pri" data-adm="report">⬇ Báo cáo tổng hợp (.xlsx)</button><button class="pri" data-adm="effrep">⬇ Hiệu quả dự án (.xlsx)</button><button data-adm-asg="1">📌 Phân công trainer theo xưởng</button><button data-adm-users="1">👥 Người dùng &amp; phân quyền</button><button data-adm-stop="1">⏯ Sửa đổi danh sách theo dõi</button>${isSuper?`<button data-adm-mvu="1">🔀 Chuyển xưởng</button>`:""}<button data-adm-plan="1">🎯 PLAN theo ngày (sheet SUM)</button>`:""}<button data-adm-mypw="1">🔑 Đổi mật khẩu của tôi</button><button data-adm-out="1" style="color:var(--bad)">🚪 Đăng xuất</button></div><div class="row"><button id="impNo">Đóng</button></div>`;
  $("#imd").classList.add("show")}
$("#admb").onclick=adminUI;
document.addEventListener("click",e=>{const b=e.target.closest("[data-ne]");if(!b)return;const id=b.dataset.ne,w=workers[id];if(!w)return;const r=records[rid(date,id)]||{};
  $("#imb").innerHTML=`<h3>Chú thích · ${esc(w.name)}</h3><div class="ls">${esc(w.empNo)} · ngày ${date.split("-").reverse().join("/")}</div><textarea id="nte" rows="5" style="width:100%;font:inherit;border:1px solid var(--line);background:var(--card);color:inherit;border-radius:8px;padding:8px" placeholder="Chú thích ngày này…">${esc(r.note||"")}</textarea><div class="row" style="margin-top:10px"><button class="pri" id="nsv">Lưu</button><button id="nx">Đóng</button><button id="nclr" style="color:var(--bad);margin-left:auto">Xóa chú thích</button></div>`;
  $("#imd").classList.add("show");setTimeout(()=>{const t=$("#nte");t.focus();t.setSelectionRange(t.value.length,t.value.length)},50);
  const done=()=>{$("#imd").classList.remove("show");for(const k in rawEff)delete rawEff[k];render()};
  $("#nx").onclick=()=>$("#imd").classList.remove("show");
  $("#nsv").onclick=()=>{const nv=$("#nte").value.trim()||null;saveRec(id,{note:nv});done();if(nv)checkMoved(id,nv)};
  $("#nclr").onclick=()=>{saveRec(id,{note:null});done()};
});
$("#imd").addEventListener("click",e=>{
  if(e.target.closest("[data-adm-out]")){logout();return}
  if(e.target.closest("[data-adm-mypw]")){myPwUI();return}
  if(e.target.closest("[data-adm-users]")){usersUI();return}
  if(e.target.closest("[data-adm-asg]")){aS=null;asgUI();return}
  if(e.target.closest("[data-adm-plan]")){planUI();return}
  if(e.target.closest("[data-adm-stop]")){stS=null;stUI();return}
  if(e.target.closest("[data-adm-mvu]")){mvUnitUI();return}
  const rp=e.target.closest('[data-adm="report"],[data-adm="effrep"]');if(rp){repPick(rp.dataset.adm);return}
  if(e.target.closest("[data-adm-tpl]")){tplUI();return}
  if(e.target.closest("[data-adm-wl]")){$("#imd").classList.remove("show");$("#fwl").click();return}
  const a=e.target.closest("[data-adm]");if(!a)return;const k=a.dataset.adm;$("#imd").classList.remove("show");$("#"+k).click()});
$("#dr").onclick=e=>{if(e.target.id==="dr"){openId=null;$("#dr").classList.remove("show")}};


// công đoạn có 2 ô "số điểm dừng"
const TTL={"chắp sườn":["Có mác","Không mác"],"tra tay":["Bên xuôi","Bên ngược"],"tra vai":["Bên xuôi","Bên ngược"],"diễu nách":["Bên xuôi","Bên ngược"]};
const ttLabels=w=>TTL[String(w&&w.opt||"").normalize("NFC").toLowerCase().replace(/\s+/g," ").trim()]||null;
const ttAny=r=>has(r.tt)||has(r.tt2);
const ttDone=(w,r)=>ttLabels(w)?has(r.tt)&&has(r.tt2):has(r.tt);
const ttText=(r,w)=>{const L=w&&ttLabels(w);if(L)return L[0]+": "+(has(r.tt)?r.tt:"–")+" · "+L[1]+": "+(has(r.tt2)?r.tt2:"–");return has(r.tt2)?(has(r.tt)?r.tt:"–")+" / "+r.tt2:(has(r.tt)?String(r.tt):"")};
const ttExp=(w,r)=>{const L=ttLabels(w);if(L)return ttAny(r)?L[0]+": "+(has(r.tt)?r.tt:"–")+" | "+L[1]+": "+(has(r.tt2)?r.tt2:"–"):null;return has(r.tt)?r.tt:null};
const ttSum=r=>(+r.tt||0)+(+r.tt2||0);
const FL=[["TT",(r,w)=>ttDone(w,r)],["CL",r=>r.cl!=null],["%Eff",r=>r.eff!=null],["KQ",r=>!!r.kq]];
let scrollForm=false;
let ov={mode:"day",from:"",to:"",unit:"",grp:"",picked:[]},pkSel=null;
const addDays=(d,n)=>{const x=new Date(d+"T00:00:00");x.setDate(x.getDate()+n);return new Date(x-x.getTimezoneOffset()*6e4).toISOString().slice(0,10)};
function rangeDays(a,b){const o=[];for(let d=a;d<=b&&o.length<400;d=addDays(d,1))o.push(d);return o.slice(-62)}
function ovDays(){const td=todayStr();
  if(ov.mode==="7")return rangeDays(addDays(date,-6),date);
  if(ov.mode==="all"){let st="2026-12-01";Object.values(records).forEach(r=>{if(r.date<st)st=r.date});return rangeDays(st,date>td?date:td)}
  if(ov.mode==="pick")return ov.picked.length?[...ov.picked].sort():[date];
  if(ov.mode==="custom"){const a=ov.from||date,b=ov.to||date;return a<=b?rangeDays(a,b):rangeDays(b,a)}
  return [date]}
let calM="";

function drawPick(){const [y,m]=calM.split("-").map(Number),td=todayStr(),has=new Set(Object.values(records).map(r=>r.date));
  const first=new Date(y,m-1,1),off=(first.getDay()+6)%7,nd=new Date(y,m,0).getDate(),p2=n=>String(n).padStart(2,"0");
  let cells="";for(let k=0;k<off;k++)cells+="<i></i>";
  for(let d=1;d<=nd;d++){const ds=y+"-"+p2(m)+"-"+p2(d),on=pkSel.has(ds);
    cells+=`<button type="button" data-pk="${ds}" style="padding:9px 0;border-radius:8px;border:1px solid ${ds===td?"var(--pri)":"var(--line)"};background:${on?"var(--pri)":"var(--card)"};color:${on?"#fff":"inherit"};font-weight:${on?700:500};position:relative">${d}${has.has(ds)?`<b style="position:absolute;bottom:2px;left:50%;width:4px;height:4px;margin-left:-2px;border-radius:50%;background:${on?"#fff":"var(--pri)"}"></b>`:""}</button>`}
  $("#imb").innerHTML=`<h3>Chọn ngày xem</h3>
  <div class="row" style="justify-content:space-between;align-items:center;margin:4px 0"><button type="button" id="pkPrev">‹</button><b>Tháng ${m}/${y}</b><button type="button" id="pkNext">›</button></div>
  <div style="display:grid;grid-template-columns:repeat(7,1fr);gap:4px;text-align:center;font-size:12px;color:var(--mute)">${["T2","T3","T4","T5","T6","T7","CN"].map(x=>`<span>${x}</span>`).join("")}</div>
  <div style="display:grid;grid-template-columns:repeat(7,1fr);gap:4px;margin-top:4px;text-align:center">${cells}</div>
  <div class="row" style="margin-top:8px;flex-wrap:wrap"><button type="button" id="pkToday">Hôm nay</button><button type="button" id="pk7">7 ngày</button><button type="button" id="pkMonth">Cả tháng</button><button type="button" id="pkNone">Bỏ hết</button></div>
  <div class="row" style="margin-top:10px"><button class="pri" id="pkOk" ${pkSel.size?"":"disabled"}>OK (${pkSel.size} ngày)</button><button id="pkNo">Hủy</button></div>`}
function openPick(){pkSel=new Set(ov.picked.length?ov.picked:[date]);const b=[...pkSel].sort()[0]||date;calM=b.slice(0,7);drawPick();$("#imd").classList.add("show")}
document.addEventListener("click",e=>{const t=e.target.closest("button"),id=t&&t.id;
  if(e.target.id==="pkBtn"||id==="pkBtn"){openPick();return}
  if(!pkSel)return;
  const [y,m]=calM.split("-").map(Number),p2=n=>String(n).padStart(2,"0");
  if(t&&t.dataset.pk){const d=t.dataset.pk;pkSel.has(d)?pkSel.delete(d):pkSel.add(d);drawPick();return}
  if(id==="pkPrev"||id==="pkNext"){const x=new Date(y,m-1+(id==="pkNext"?1:-1),1);calM=x.getFullYear()+"-"+p2(x.getMonth()+1);drawPick()}
  else if(id==="pkToday"){pkSel=new Set([todayStr()]);calM=todayStr().slice(0,7);drawPick()}
  else if(id==="pk7"){pkSel=new Set(rangeDays(addDays(todayStr(),-6),todayStr()));drawPick()}
  else if(id==="pkMonth"){const nd=new Date(y,m,0).getDate();for(let d=1;d<=nd;d++)pkSel.add(y+"-"+p2(m)+"-"+p2(d));drawPick()}
  else if(id==="pkNone"){pkSel=new Set();drawPick()}
  else if(id==="pkOk"){ov.picked=[...pkSel].sort();ov.mode="pick";pkSel=null;$("#imd").classList.remove("show");render()}
  else if(id==="pkNo"||e.target.id==="imd"){pkSel=null;$("#imd").classList.remove("show")}});
function statR(w,days){const sts=days.map(d=>dayStat(w,d)),any=sts.some(x=>x.k!=="none"),bad=sts.filter(x=>x.k!=="full").length;return{w,days,bad,k:!any?"none":bad===0?"full":"part"}}

function dayRange(){
  const end=date>todayStr()?date:todayStr();let st="2026-12-01";
  Object.values(records).forEach(r=>{if(r.date<st)st=r.date});
  const e=new Date(end+"T00:00:00"),lim=new Date(e);lim.setDate(lim.getDate()-30);
  let d=new Date(st+"T00:00:00");if(d<lim)d=lim;
  const out=[];for(;d<=e;d.setDate(d.getDate()+1))out.push(new Date(d-d.getTimezoneOffset()*6e4).toISOString().slice(0,10));
  return out;
}
function dayStat(w,d){const r=records[rid(d,w.id)]||{},f=FL.map(([n,fn])=>[n,fn(r,w)]),miss=f.filter(x=>!x[1]).map(x=>x[0]);return{f,miss,k:miss.length===0?"full":miss.length===4?"none":"part"}}
function missDays(w,days){return days.map(d=>({d,...dayStat(w,d)})).filter(x=>x.k!=="full")}
function matrix(L,days){
  if(!L.length)return"";
  const td=todayStr(),E=days.map(d=>L.filter(w=>dayStat(w,d).k==="none").length);
  let h='<h3 class="oh">Bảng theo dõi theo ngày (như Excel)</h3>';
  h+='<div class="mxw"><table class="xl"><thead><tr><th class="sc" rowspan="2">Công nhân</th>'+days.map((d,i)=>`<th colspan="4" class="${d===date?"cur":""}">${fd(d)}${d===td?" (nay)":""}</th>`).join("")+'</tr><tr>'+days.map(()=>"<th>TT</th><th>CL</th><th>%Eff</th><th>KQ</th>").join("")+'</tr></thead><tbody>';
  let last="";
  L.forEach(w=>{const k=w.unit+" · "+w.group;if(k!==last){h+=`<tr><td class="sc og" colspan="${days.length*4+1}" style="text-align:left">${esc(k)}</td></tr>`;last=k}
    let bad=0;
    const cells=days.map(d=>{const r=records[rid(d,w.id)]||{},st=dayStat(w,d);if(st.k!=="full")bad++;
      const fut=d>td||!(ttAny(r)||r.cl!=null||r.kq)||isAbs(r);
      const c=(ok,txt,cls)=>`<td class="xc ${ok?(cls||""):(fut?"":"blank")}" data-go="${d}|${esc(w.id)}">${ok?txt:""}</td>`;
      return c(ttDone(w,r),esc(ttText(r)))+c(r.cl!=null,r.cl+"/5")+c(r.eff!=null,typeof r.eff==="number"?+(r.eff*100).toFixed(1)+"%":esc(r.eff))+c(!!r.kq,r.kq,r.kq==="V"?"v":"x")}).join("");
    h+=`<tr><td class="sc nm" data-open="${esc(w.id)}">${esc(w.name)}<small>${esc(w.empNo)} · ${opb(w.opt)}</small></td>${cells}</tr>`});
  return h+'</tbody></table></div>';
}
let lastList=[];
function lineOf(x){const w=x.w,md=missDays(w,x.days),chips=md.slice(-8).map(m=>`<span class="chip ${m.k}" data-go="${m.d}|${esc(w.id)}">${fd(m.d)}${m.k==="part"?" · thiếu "+m.miss.join(","):""}</span>`).join("");
return `<div class="oi" data-open="${esc(w.id)}"><div class="av">${photo(w,true)}</div><div style="flex:1;min-width:0"><b>${esc(w.name)}</b><small style="display:block;color:var(--mute)">${esc(w.empNo)} · ${opb(w.opt)}${w.trainer?" · TN: "+esc(w.trainer):""}${w.sup?" · Sup: "+esc(w.sup):""}</small>${md.length?`<div class="chips"><small style="color:var(--mute)">Còn thiếu ${md.length} ngày:</small>${chips}${md.length>8?`<small>+${md.length-8} ngày trước</small>`:""}</div>`:""}</div>${x.k==="part"?`<span class="badge" style="background:var(--badbg);color:var(--bad)">thiếu ${x.bad} ngày</span>`:""}</div>`}
function groupedList(arr){let h="",last="";arr.forEach(x=>{const k=x.w.unit+" · "+x.w.group;if(k!==last){h+=`<div class="og">${esc(k)}</div>`;last=k}h+=lineOf(x)});return h}
function cntR(arr,days){let train=0,pass=0;arr.forEach(w=>{const rs=days.map(d=>records[rid(d,w.id)]||{});if(rs.some(r=>ttAny(r)||r.cl!=null||r.eff!=null||r.kq))train++;const k=rs.filter(r=>r.kq).pop();if(k&&k.kq==="V")pass++});return{plan:arr.length,train,pass}}
const rp=(a,b)=>b?Math.round(a/b*100)+"%":"–";
const rngText=days=>days.length===1?"Ngày "+days[0].split("-").reverse().join("/"):"Từ "+days[0].split("-").reverse().join("/")+" đến "+days[days.length-1].split("-").reverse().join("/")+" ("+days.length+" ngày)";
function sortW(a,b){return a.unit.localeCompare(b.unit)||(a.group||"").localeCompare(b.group||"")||(a.opt||"").localeCompare(b.opt||"")||(a.order||0)-(b.order||0)}
// ---- tab "Hiệu quả dự án": trend %Eff theo ngày, lọc xưởng / chuyền / mã CN (tự chọn số lớp)
let ef={u:[],g:[],e:[],d:[],open:"",type:"bar"};
const EPAL=["#1f5fd1","#e8590c","#2f9e44","#9c36b5","#f08c00","#0c8599","#c2255c","#5c7cfa","#66a80f","#868e96","#d6336c","#099268"];
document.addEventListener("change",e=>{const t=e.target,k=t.dataset&&t.dataset.efc;if(!k)return;const v=t.value,A=ef[k],i=A.indexOf(v);if(t.checked&&i<0)A.push(v);else if(!t.checked&&i>=0)A.splice(i,1);
  if(k==="u")ef.g=[];render()});
document.addEventListener("click",e=>{if(e.target.closest("#efdl")){reportEff().catch(er=>toast("Lỗi: "+er.message));return}const o=e.target.closest("[data-efo]");if(o){ef.open=ef.open===o.dataset.efo?"":o.dataset.efo;render();return}
  const x=e.target.closest("[data-efx]");if(x){const k=x.dataset.efx;ef[k]=[];if(k==="u")ef.g=[];render()}});
document.addEventListener("click",e=>{const b=e.target.closest("[data-eft]");if(b){ef.type=b.dataset.eft;render()}});
function trendSvg(days,rows,type){
  const n=days.length,ns=rows.length,slot=type==="bar"?Math.max(28,ns*11+8):42,L=34,R=10,T=16,B=22,H=220,Wd=Math.max(320,L+R+n*slot),ph=H-T-B;
  let mx=0;rows.forEach(r=>r.v.forEach(v=>{if(v!=null&&v>mx)mx=v}));mx=Math.max(.1,Math.ceil(mx*10)/10);
  const Y=v=>T+ph*(1-v/mx),lab=ns<=2;let g="";
  for(let i=0;i<=4;i++){const y=T+ph*(1-i/4);g+=`<line x1="${L}" y1="${y}" x2="${Wd-R}" y2="${y}" stroke="var(--line)"/><text x="${L-4}" y="${y+3}" font-size="9" text-anchor="end" fill="var(--mute)">${Math.round(mx*i/4*100)}%</text>`}
  days.forEach((d,i)=>{g+=`<text x="${L+i*slot+slot/2}" y="${H-6}" font-size="9" text-anchor="middle" fill="var(--mute)">${fd(d)}</text>`});
  if(type==="bar"){const bw=slot*.8/ns;
    days.forEach((d,i)=>rows.forEach((r,j)=>{const v=r.v[i];if(v==null)return;const x=L+i*slot+slot*.1+j*bw,h=ph*v/mx;
      g+=`<rect x="${x.toFixed(1)}" y="${(T+ph-h).toFixed(1)}" width="${Math.max(1,bw-1).toFixed(1)}" height="${h.toFixed(1)}" fill="${EPAL[j%EPAL.length]}"><title>${esc(r.name)} · ${fd(d)}: ${(v*100).toFixed(1)}%</title></rect>`+(lab?`<text x="${(x+bw/2).toFixed(1)}" y="${(T+ph-h-3).toFixed(1)}" font-size="9" text-anchor="middle" fill="var(--ink)">${Math.round(v*100)}</text>`:"")}))}
  else rows.forEach((r,j)=>{const c=EPAL[j%EPAL.length],pts=r.v.map((v,i)=>v==null?null:[L+i*slot+slot/2,Y(v),v,i]).filter(Boolean);
    g+=`<polyline points="${pts.map(p=>p[0].toFixed(1)+","+p[1].toFixed(1)).join(" ")}" fill="none" stroke="${c}" stroke-width="2"/>`+pts.map(p=>`<circle cx="${p[0].toFixed(1)}" cy="${p[1].toFixed(1)}" r="3.5" fill="${c}"><title>${esc(r.name)} · ${fd(days[p[3]])}: ${(p[2]*100).toFixed(1)}%</title></circle>`+(lab?`<text x="${p[0].toFixed(1)}" y="${(p[1]-7).toFixed(1)}" font-size="9" text-anchor="middle" fill="var(--ink)">${Math.round(p[2]*100)}</text>`:"")).join("")});
  return `<div style="overflow-x:auto"><svg viewBox="0 0 ${Wd} ${H}" width="${Wd}" height="${H}" style="max-width:none" role="img" aria-label="Trend %Eff">${g}</svg></div>`}
function miniLine(days,v,mx){
  const n=days.length,W=Math.max(240,n*34),H=100,L=10,R=10,T=16,B=18,pw=W-L-R,ph=H-T-B,X=i=>n===1?L+pw/2:L+i*pw/(n-1),Y=x=>T+ph*(1-x/mx),st=Math.max(1,Math.ceil(n/7));
  const pts=v.map((x,i)=>x==null?null:[X(i),Y(x),x,i]).filter(Boolean);
  let g=`<line x1="${L}" y1="${T+ph}" x2="${W-R}" y2="${T+ph}" stroke="var(--line)"/>`;
  days.forEach((d,i)=>{if(i%st===0||i===n-1)g+=`<text x="${X(i).toFixed(1)}" y="${H-4}" font-size="9" text-anchor="${n>1&&i===0?"start":n>1&&i===n-1?"end":"middle"}" fill="var(--mute)">${fd(d)}</text>`});
  g+=`<polyline points="${pts.map(p=>p[0].toFixed(1)+","+p[1].toFixed(1)).join(" ")}" fill="none" stroke="var(--pri)" stroke-width="2"/>`;
  g+=pts.map(p=>`<circle cx="${p[0].toFixed(1)}" cy="${p[1].toFixed(1)}" r="3.5" fill="var(--pri)"><title>${fd(days[p[3]])}: ${(p[2]*100).toFixed(1)}%</title></circle>`+(n<=14||p[3]===n-1?`<text x="${p[0].toFixed(1)}" y="${(p[1]-7).toFixed(1)}" font-size="9" text-anchor="middle" fill="var(--ink)">${Math.round(p[2]*100)}</text>`:"")).join("");
  return `<svg viewBox="0 0 ${W} ${H}" width="100%" style="height:auto" role="img" aria-label="%Eff theo ngày">${g}</svg>`}
function effModel(){
  const AW=Object.values(workers).filter(w=>w.group!=="2SU101"&&(!repFac||repFac.has(factoryOf(w.unit)))).sort(sortW),inU=w=>!ef.u.length||ef.u.includes(w.unit);
  const gs=[...new Set(AW.filter(inU).map(w=>w.group).filter(Boolean))].sort();
  ef.g=ef.g.filter(g=>gs.includes(g));
  const pg=w=>inU(w)&&(!ef.g.length||ef.g.includes(w.group));
  // lớp 4: công nhân đi xuống = %Eff mới nhất thấp hơn đầu kỳ
  const dir={};effCalc("cn",1e9,pg).rows.forEach(r=>{const p=r.v.filter(v=>v!=null);if(p.length>1)dir[r.w.id]=p[p.length-1]-p[0]});
  const okD=w=>!ef.d.length||dir[w.id]<0;
  const WS=AW.filter(w=>pg(w)&&okD(w));
  ef.e=ef.e.filter(id=>WS.some(w=>w.id===id));
  const pred=w=>pg(w)&&okD(w)&&(!ef.e.length||ef.e.includes(w.id));
  const lvl=(ef.e.length||ef.d.length)?"cn":ef.g.length?"grp":"unit";
  const{days,rows}=effCalc(lvl,1e9,pred);
  rows.forEach(r=>{r.name=lvl==="cn"?r.label+" · "+r.w.empNo:r.label;const p=r.v.filter(v=>v!=null);r.dl=p.length>1?(p[p.length-1]-p[0])*100:null});
  if(lvl==="cn")rows.sort((x,y)=>(x.dl==null)-(y.dl==null)||x.dl-y.dl);
  return{gs,WS,lvl,days,rows,pg}
}
function effView(){
  const{gs,WS,lvl,days,rows}=effModel();
  const CH=rows.slice(0,12),LN={unit:"xưởng",grp:"chuyền",cn:"công nhân"}[lvl];
  const tx={u:"1 · Xưởng",g:"2 · Chuyền",e:"3 · Theo CN",d:"4 · CN đi xuống"};
  const cnt=k=>ef[k].length?(k==="d"?"Bật":ef[k].length+" đã chọn"):(k==="d"?"Tắt":"Tất cả");
  const items={u:UA().map(u=>[u,u]),g:gs.map(g=>[g,g]),e:WS.map(w=>[w.id,w.empNo+" · "+w.name]),d:[["down","Chỉ hiện công nhân đi xuống"]]};
  let h=`<div class="rp" style="font-family:inherit"><div style="display:flex;justify-content:space-between;align-items:center;gap:8px"><div class="rt2" style="margin:0">📈 Hiệu quả dự án — trend %Eff theo ngày</div><button type="button" id="efdl" class="pri" style="padding:5px 10px;font-size:12px;min-height:0;white-space:nowrap">⬇ Excel</button></div>
  <div style="display:flex;gap:5px;margin:8px 0">${["u","g","e","d"].map(k=>`<button type="button" data-efo="${k}" style="flex:1 1 0;min-width:0;padding:6px 4px;text-align:left;line-height:1.25;${ef.open===k?"border-color:var(--pri);":""}"><span style="display:block;font-size:10.5px;color:var(--mute);white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${tx[k]}</span><span style="display:block;font-size:12px;font-weight:${ef[k].length?700:500};white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${cnt(k)} ▾</span></button>`).join("")}</div>`;
  if(ef.open){const k=ef.open;h+=`<div style="border:1px solid var(--line);border-radius:8px;padding:6px 8px;margin-bottom:8px;max-height:230px;overflow:auto"><div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px"><b style="font-size:12px">${tx[k]}${k==="d"?"":" — chọn nhiều"}</b><button type="button" data-efx="${k}" style="padding:2px 8px;font-size:12px;min-height:0">${k==="d"?"Tắt":"Bỏ chọn hết"}</button></div>`+
    (items[k].length?items[k].map(([v,t])=>`<label style="display:flex;gap:8px;align-items:center;padding:4px 0;font-size:13px"><input type="checkbox" data-efc="${k}" value="${esc(v)}" ${ef[k].includes(v)?"checked":""}>${esc(t)}</label>`).join(""):'<div class="ls">Không có lựa chọn.</div>')+"</div>"}
  if(!rows.length||!days.length)return h+'<div class="empty">Không có dữ liệu %Eff phù hợp bộ lọc này.</div></div>';
  if(lvl==="cn"){let mx=0;rows.forEach(r=>r.v.forEach(v=>{if(v!=null&&v>mx)mx=v}));mx=Math.max(.1,Math.ceil(mx*10)/10);
    h+=`<div style="font-size:12px;color:var(--mute);margin-bottom:2px">${rows.length} công nhân${ef.d.length?" đi xuống (giảm nhiều nhất lên đầu)":""}</div>`+rows.map(r=>{const w=r.w,dl=r.dl;
      return `<div style="display:grid;grid-template-columns:36% 1fr;gap:8px;align-items:center;border-top:1px solid var(--line);padding:8px 0"><div style="min-width:0"><b>${esc(w.name)}</b><small style="display:block;color:var(--mute)">${esc(w.empNo)}</small><small style="display:block;color:var(--mute)">${esc(w.opt||"")} · ${esc(w.unit)} · ${esc(w.group||"")}</small>${dl==null?"":`<span class="badge" style="background:${dl>=0?"var(--okbg)":"var(--badbg)"};color:${dl>=0?"var(--ok)":"var(--bad)"}">${dl>=0?"▲ +":"▼ "}${dl.toFixed(1)}đ</span>`}</div><div>${miniLine(days,r.v,mx)}</div></div>`}).join("")+"</div>";
    return h}
  h+=`<div class="row" style="gap:6px;margin-bottom:6px"><button data-eft="bar" class="${ef.type==="bar"?"on":""}">Cột</button><button data-eft="line" class="${ef.type==="line"?"on":""}">Đường</button></div>`;
  h+=`<div style="display:flex;flex-wrap:wrap;gap:4px 12px;margin:6px 0">${CH.map((r,j)=>`<span style="font-size:12px"><i style="display:inline-block;width:10px;height:10px;border-radius:2px;background:${EPAL[j%EPAL.length]};margin-right:4px"></i>${esc(r.name)}</span>`).join("")}</div>`+trendSvg(days,CH,ef.type);
  h+=`<div class="tw"><table class="rtb" style="margin-top:8px"><thead><tr><th>${lvl==="unit"?"Xưởng":"Chuyền"}</th><th>Số CN</th><th>Đầu kỳ</th><th>Mới nhất</th><th>Chênh lệch</th></tr></thead><tbody>`+rows.map((r,j)=>{const pts=r.v.filter(v=>v!=null),f=pts[0],l=pts[pts.length-1],dl=r.dl;
    return `<tr><td class="l"><i style="display:inline-block;width:9px;height:9px;border-radius:2px;background:${EPAL[j%EPAL.length]};margin-right:5px"></i>${esc(r.name)}</td><td>${r.n}</td><td>${(f*100).toFixed(1)}%</td><td>${(l*100).toFixed(1)}%</td><td style="font-weight:700;color:${dl==null?"inherit":dl>=0?"var(--ok)":"var(--bad)"}">${dl==null?"–":(dl>=0?"▲ +":"▼ ")+dl.toFixed(1)+"đ"}</td></tr>`}).join("")+"</tbody></table></div></div>";
  return h}
function overview(){
  const days=ovDays(),all=actW();
  const gs=[...new Set(all.filter(w=>!ov.unit||w.unit===ov.unit).map(w=>w.group))].sort();
  if(ov.grp&&!gs.includes(ov.grp))ov.grp="";
  const W=all.filter(w=>(!ov.unit||w.unit===ov.unit)&&(!ov.grp||w.group===ov.grp)).sort(sortW);
  const opt=(v,t,cur)=>`<option value="${esc(v)}" ${v===cur?"selected":""}>${esc(t)}</option>`;
  let h=`<div class="ovf"><label>Thời gian<button type="button" id="pkBtn" style="width:100%;text-align:left">📅 ${ov.mode==="pick"&&ov.picked.length?ov.picked.length+" ngày đã chọn":"Ngày "+date.slice(8)+"/"+date.slice(5,7)}</button></label>
  ${false?`<label>Từ ngày<input type="date" data-ov="from" value="${ov.from||date}"></label><label>Đến ngày<input type="date" data-ov="to" value="${ov.to||date}"></label>`:""}
  <label>Xưởng<select data-ov="unit">${opt("","Tất cả xưởng",ov.unit)}${UA().map(u=>opt(u,u,ov.unit)).join("")}</select></label>
  <label>Chuyền<select data-ov="grp">${opt("","Tất cả chuyền",ov.grp)}${gs.map(g=>opt(g,g,ov.grp)).join("")}</select></label></div>`;
  if(!W.length)return h+'<div class="empty">Không có CN phù hợp bộ lọc.</div>';
  const S=W.map(w=>statR(w,days));lastList=S;
  const none=S.filter(x=>x.k==="none"),part=S.filter(x=>x.k==="part");
  const us=[...new Set(W.map(w=>w.unit))].sort();
  const tot=us.reduce((t,u)=>{const c=cntR(W.filter(w=>w.unit===u),days);t.plan+=c.plan;t.train+=c.train;t.pass+=c.pass;return t},{plan:0,train:0,pass:0});
  h+=`<div class="rp"><div class="rt">TỔNG HỢP KẾT QUẢ TRAINING THAO TÁC CHUẨN UT</div><div class="rs">${rngText(days)}</div>
  <div class="tw"><table class="rtb"><thead><tr><th>UNIT</th><th>PLAN</th><th>TRAINING</th><th>PASS</th><th>% TRAINING</th><th>% PASS</th></tr></thead><tbody>`;
  us.forEach(u=>{const c=cntR(W.filter(w=>w.unit===u),days);h+=`<tr><td class="l">${u}</td><td>${c.plan}</td><td>${c.train}</td><td>${c.pass}</td><td>${rp(c.train,c.plan)}</td><td>${rp(c.pass,c.plan)}</td></tr>`});
  h+=`<tr class="tot"><td class="l">SUM</td><td>${tot.plan}</td><td>${tot.train}</td><td>${tot.pass}</td><td>${rp(tot.train,tot.plan)}</td><td>${rp(tot.pass,tot.plan)}</td></tr></tbody></table></div>`;
  const gk={};W.forEach(w=>{const k=w.unit+"|"+(w.group||"");(gk[k]=gk[k]||[]).push(w)});
  h+=`<div class="rt2">Chi tiết theo chuyền <span class="swipe">← vuốt ngang →</span></div><div class="tw"><table class="rtb"><thead><tr><th>UNIT</th><th>CHUYỀN</th><th>PLAN</th><th>TRAINING</th><th>PASS</th><th>% TRAINING</th></tr></thead><tbody>`+Object.keys(gk).sort().map(k=>{const a=gk[k],c=cntR(a,days),[u,g]=k.split("|"),miss=c.plan-c.train;return`<tr><td class="l">${u}</td><td class="l">${esc(g)}</td><td>${c.plan}</td><td>${c.train}</td><td>${c.pass}</td><td>${rp(c.train,c.plan)}</td></tr>`}).join("")+'</tbody></table></div></div>';
  h+=matrix(W,days.slice(-31));
  return h;
}
function pushText(){
  const days=lastList.length?lastList[0].days:[date],need=lastList.filter(x=>x.k!=="full");
  if(!need.length)return "Tất cả CN đã nhập đủ dữ liệu. "+rngText(days);
  let t="Nhắc nhập dữ liệu — "+rngText(days)+":",last="";
  need.forEach(x=>{const w=x.w,k=w.unit+" · "+w.group+(w.trainer?" (Trainer "+w.trainer+(w.sup?", Sup "+w.sup:"")+")":"");if(k!==last){t+="\n\n"+k;last=k}
    const md=missDays(w,x.days);t+="\n- "+w.name+" ("+w.empNo+", "+(w.opt||"")+")"+(x.k==="none"?" – chưa nhập ngày nào":" – thiếu: "+md.map(m=>fd(m.d)+(m.k==="part"?" ("+m.miss.join(",")+")":"")).join(", "))});
  return t;
}
function showPt(t){const w=$("#ptw");if(!w)return;w.innerHTML='<textarea id="pt" readonly rows="8" style="width:100%;font:inherit;border:1px solid var(--line);background:var(--card);color:inherit;border-radius:8px;padding:8px"></textarea>';const a=$("#pt");a.value=t;a.focus();a.select();toast("Chọn tất cả rồi sao chép thủ công")}


// ---- progress charts
const fd=d=>d.slice(8)+"/"+d.slice(5,7);
function chart(recs,key,title,fmt,base,fixedMax){
  const pts=recs.map(r=>({d:r.date,v:key==="cl"?(r.cl!=null?+r.cl:NaN):parseFloat(r[key])})).filter(p=>!isNaN(p.v));
  if(!pts.length)return `<div class="ch"><b>${title}</b><div style="color:var(--mute)">Chưa có dữ liệu</div></div>`;
  const W=300,H=100,L=30,R=8,T=10,B=18,mx=fixedMax||Math.max(.0001,...pts.map(p=>p.v),base||0)*1.15;
  const X=i=>pts.length===1?(L+W-R)/2:L+i*(W-L-R)/(pts.length-1),Y=v=>T+(H-T-B)*(1-v/mx);
  const line=pts.map((p,i)=>X(i).toFixed(1)+","+Y(p.v).toFixed(1)).join(" ");
  return `<div class="ch"><b>${title}</b><svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="${title}">
  <line x1="${L}" y1="${Y(0)}" x2="${W-R}" y2="${Y(0)}" stroke="var(--line)"/>
  ${base?`<line x1="${L}" y1="${Y(base)}" x2="${W-R}" y2="${Y(base)}" stroke="var(--warn)" stroke-dasharray="4 3"/><text x="${W-R}" y="${Y(base)-2}" font-size="8" text-anchor="end" fill="var(--warn)">T11 ${fmt(base)}</text>`:""}
  <polyline points="${line}" fill="none" stroke="var(--pri)" stroke-width="2"/>
  ${pts.map((p,i)=>`<circle cx="${X(i).toFixed(1)}" cy="${Y(p.v).toFixed(1)}" r="${p.d===date?5:3}" fill="${p.d===date?"var(--bad)":"var(--pri)"}"><title>${fd(p.d)}: ${fmt(p.v)}</title></circle><text x="${X(i).toFixed(1)}" y="${(Y(p.v)-6).toFixed(1)}" font-size="8" text-anchor="middle" fill="var(--ink)">${fmt(p.v)}</text>`).join("")}
  <text x="${L-3}" y="${Y(0)}" font-size="8" text-anchor="end" fill="var(--mute)">0</text>
  <text x="${X(0)}" y="${H-4}" font-size="8" text-anchor="${pts.length>1?"start":"middle"}" fill="var(--mute)">${fd(pts[0].d)}</text>${pts.length>1?`<text x="${X(pts.length-1)}" y="${H-4}" font-size="8" text-anchor="end" fill="var(--mute)">${fd(pts[pts.length-1].d)}</text>`:""}
  </svg></div>`;
}
function progress(w,recs){
  if(!recs.length)return '<div style="margin-top:12px;color:var(--mute)">Chưa có dữ liệu theo ngày cho CN này.</div>';
  const base=0; // đã bỏ đường chuẩn T11
  const effStart=(recs.filter(r=>ttAny(r)||r.cl!=null||r.kq).map(r=>r.date).sort()[0])||"";
  const notes=recs.filter(r=>r.note);
  return `<h3 style="margin:14px 0 6px;font-size:14px">Tiến độ theo ngày</h3>
  ${!effStart?"":chart(recs.filter(r=>r.date>=effStart),"eff","%Eff theo ngày",v=>(v*100).toFixed(1).replace(/\.0$/,"")+"%",base)}
  ${ttLabels(w)?chart(recs,"tt","Số điểm dừng – "+ttLabels(w)[0],v=>String(+v.toFixed(1)))+chart(recs,"tt2","Số điểm dừng – "+ttLabels(w)[1],v=>String(+v.toFixed(1))):chart(recs,"tt","Số điểm dừng",v=>String(+v.toFixed(1)))}
  ${chart(recs,"cl","Chất lượng (/5)",v=>String(+v.toFixed(1)),0,5)}
  <div style="overflow-x:auto;margin-top:8px"><table style="min-width:0"><thead><tr><th>Ngày</th><th>TT</th><th>CL</th><th>%Eff</th><th>KQ</th></tr></thead><tbody>
  ${recs.map(r=>`<tr data-d="${r.date}" style="cursor:pointer;${r.date===date?"background:var(--bg)":""}"><td>${fd(r.date)}</td><td>${ttAny(r)?esc(ttText(r,w)):"–"}</td><td>${r.cl!=null?r.cl+"/5":"–"}</td><td>${r.eff!=null?pct(r.eff):"–"}</td><td>${r.kq?`<span class="badge" style="background:var(--${r.kq==="V"?"okbg":"badbg"})">${r.kq}</span>`:"–"}</td></tr>`).join("")}
  </tbody></table></div>
  <h3 style="margin:14px 0 6px;font-size:14px">Tổng hợp chú thích</h3>
  ${w.note?`<div style="margin-bottom:6px"><b>Chung:</b> ${esc(w.note)}</div>`:""}
  ${notes.length?notes.map(r=>`<div style="margin-bottom:4px"><b>${fd(r.date)}</b>: ${esc(r.note)}</div>`).join(""):(w.note?"":'<div style="color:var(--mute)">Chưa có chú thích.</div>')}`;
}

// ---- drawer (photo + info + history)
function drawer(){
  const nw=openId==="__new",w=nw?{id:"",unit:(unit&&unit!=="ALL")?unit:(unitsOfFac(fac)[0]||UNITS[0]||""),group:grp,name:"",empNo:""}:workers[openId];
  if(!w){openId=null;$("#dr").classList.remove("show");return}
  if(document.activeElement&&$("#panel").contains(document.activeElement)&&!nw&&(document.activeElement.tagName==="INPUT"||document.activeElement.tagName==="TEXTAREA"))return; // don't clobber typing
  const r=nw?{}:(records[rid(date,w.id)]||{});
  const recs=nw?[]:Object.values(records).filter(x=>x.w===w.id&&(ttAny(x)||x.cl!=null||x.eff!=null||x.kq||x.note)).sort((a,b)=>a.date.localeCompare(b.date));
  const fld=(k,l,t)=>`<div><label>${l}</label><input data-f2="${k}" value="${esc(w[k]??"")}" ${t||""}></div>`;
  const nameSel=(k,l)=>{const cur=String(w[k]??""),base=isAdm&&NAMES.length?NAMES:[...new Set(Object.values(allW).map(x=>x[k]).filter(Boolean))].sort((a,b)=>a.localeCompare(b,"vi")),L=cur&&!base.includes(cur)?[cur,...base]:base;
    return `<div><label>${l}</label><select data-f2="${k}"><option value="">—</option>${L.map(n=>`<option value="${esc(n)}" ${n===cur?"selected":""}>${esc(n)}${base.includes(n)?"":" (chưa có tài khoản)"}</option>`).join("")}</select></div>`};
  $("#panel").innerHTML=`<div class="row"><b style="font-size:16px">${nw?"Thêm công nhân":esc(w.name)}</b><span class="sp"></span><button id="x">Đóng</button></div>
  ${nw?"":`<div class="big" style="margin-top:10px">${photoUrl(w)?`<img src="${esc(photoUrl(w))}" alt="" onerror="this.replaceWith(document.createTextNode('👤'))">`:"👤"}</div>
  <div class="row" style="margin:8px 0"><button class="pri" id="cam">📷 Chụp ảnh</button><button id="gal">Chọn ảnh</button></div>
  <div style="color:var(--mute)">Ngày ${date.split("-").reverse().join("/")}: Số điểm dừng <b>${ttAny(r)?ttText(r,w):"–"}</b> · CL <b>${r.cl!=null?r.cl+"/5":"–"}</b> · Eff <b>${r.eff!=null?pct(r.eff):"–"}</b> · KQ <b>${r.kq||"–"}</b></div>
  ${progress(w,recs)}`}
  <h3 style="margin:14px 0 4px;font-size:14px" id="frm">✎ Sửa thông tin công nhân</h3>
  <div class="f">${fld("empNo","Mã NV")}${fld("name","Họ tên")}
  <div><label>Unit</label><input data-f2="unit" list="unitdl" value="${esc(w.unit||"")}" placeholder="2U01" style="width:100%"><datalist id="unitdl">${UNITS.map(u=>`<option value="${u}">`).join("")}</datalist></div>
  ${fld("group","Chuyền")}${fld("opt","Công đoạn")}${fld("style","Style")}${fld("scp","SCP")}${nameSel("sup","Sup")}<div><label>Trainer <small style="color:var(--mute)">(theo phân công)</small></label><input data-f2="trainer" value="${esc(w.trainer??"")}" readonly placeholder="chưa phân công" style="background:var(--bg);color:var(--mute)"></div></div>
  <div style="margin:0 0 12px"><label style="font-size:12px;color:var(--mute);display:block">Ghi chú chung về CN (không theo ngày)</label><textarea class="gnote" data-f2="note" rows="3" style="width:100%;font:inherit;border:1px solid var(--line);background:var(--card);color:inherit;border-radius:8px;padding:8px">${esc(w.note||"")}</textarea></div>
  <div class="row"><button class="pri" id="sv">Lưu thông tin</button>${nw||!isSuper?"":'<button id="del" style="color:var(--bad)">Xóa CN</button>'}</div>`;
  $("#dr").classList.add("show");
  if(scrollForm){scrollForm=false;const f=$("#frm");if(f)f.scrollIntoView({block:"start"})}
  $("#x").onclick=()=>{openId=null;$("#dr").classList.remove("show")};
  if(!nw){$("#cam").onclick=()=>$("#fcam").click();$("#gal").onclick=()=>$("#fgal").click();
    const dl=$("#del");if(dl)dl.onclick=()=>{dl.textContent="Bấm lần nữa để xóa";dl.onclick=async()=>{if(!isSuper){toast("Chỉ quản trị mới được xóa CN");return}await db.collection("workers").doc(w.id).delete();delete workers[w.id];openId=null;$("#dr").classList.remove("show");render()}}}
  $("#sv").onclick=async()=>{
    const o={...w};document.querySelectorAll("[data-f2]").forEach(i=>o[i.dataset.f2]=i.value.trim());o.unit=String(o.unit||"").toUpperCase().replace(/\s+/g,"");
    if(!o.name||!o.empNo){toast("Cần mã NV và họ tên");return}
    if(!UNIT_RE.test(o.unit)){toast("Mã Unit phải dạng 2U01 (số + U + 2 số)");return}
    if(!can(o.unit,o.group)||(!nw&&!can(w.unit,w.group))){toast("Bạn không được sửa chuyền/xưởng này");return}
    if(nw||String(o.empNo).trim()!==String(w.empNo).trim()){const dp=Object.values(allW).find(x=>String(x.empNo).trim()===String(o.empNo).trim()&&x.id!==w.id);if(dp){toast("Trùng mã công nhân: "+(dp.name||"")+" ("+dp.unit+")",4000);return}}
    if(nw){o.id=o.unit+"_"+o.empNo;o.order=Date.now()}
    try{await saveWorker(o);toast("Đã lưu");openId=o.id;render()}catch(e){toast("Lỗi: "+e.message)}
  };
}
// ---- photo upload: nén ảnh -> data URL -> store.js tải lên Supabase Storage
async function shrink(file,max){
  let src,wd,ht,rel=()=>{};
  try{const bm=await createImageBitmap(file,{imageOrientation:"from-image"});src=bm;wd=bm.width;ht=bm.height;rel=()=>bm.close&&bm.close()}
  catch(e0){
    await new Promise((res,rej)=>{const im=new Image(),u=URL.createObjectURL(file);im.onload=()=>{src=im;wd=im.width;ht=im.height;rel=()=>URL.revokeObjectURL(u);res()};im.onerror=()=>{URL.revokeObjectURL(u);rej(new Error("[đọc ảnh] máy không đọc được định dạng ảnh này ("+(file.type||"?")+")"))};im.src=u});
  }
  const s=Math.min(1,max/Math.max(wd,ht)),c=document.createElement("canvas");c.width=Math.max(1,Math.round(wd*s));c.height=Math.max(1,Math.round(ht*s));
  c.getContext("2d").drawImage(src,0,0,c.width,c.height);rel();
  return await new Promise((res,rej)=>c.toBlob(b=>b?res(b):rej(new Error("[nén ảnh] không tạo được ảnh")),"image/jpeg",.82));
}
async function onPhoto(e){
  const f=e.target.files[0];e.target.value="";if(!f||!openId||!workers[openId])return;
  const w={...workers[openId]};
  if(!canW(w)){toast("Bạn không được sửa chuyền "+(w.group||"")+" ("+w.unit+")");return}
  if(!navigator.onLine){toast("Cần có mạng để tải ảnh lên",3500);return}
  toast("Đang tải ảnh…");
  try{
    const b=await shrink(f,420);
    w.photoData=await new Promise(r=>{const fr=new FileReader();fr.onload=()=>r(fr.result);fr.readAsDataURL(b)});
    delete w.photoId;delete w.photoUrl;
    await saveWorker(w);
    render();toast("Đã lưu ảnh");
  }catch(err){toast("Lỗi ảnh",3000);$("#imb").innerHTML=`<h3 style="color:var(--bad)">Không lưu được ảnh</h3><div style="margin:8px 0;word-break:break-word"><b>Chi tiết lỗi:</b><br>${esc(err.message||String(err))}<br><small>Quyền: ${esc(ME.role)} · Ảnh: ${esc((f&&f.type)||"?")} ${f?Math.round(f.size/1024)+"KB":""}</small></div><div class="row"><button class="pri" id="errx">Đóng</button></div>`;$("#imd").classList.add("show");$("#errx").onclick=()=>$("#imd").classList.remove("show")}
}
$("#fcam").onchange=onPhoto;$("#fgal").onchange=onPhoto;


// ---- report: export xlsx in the template layout
const TNR="Times New Roman";
const thin={style:"thin"},BD={top:thin,left:thin,bottom:thin,right:thin};
function colL(n){let s="";while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s}
function dm(d){return new Date(d+"T00:00:00Z")}
let repFac=null; // khi xuất báo cáo: tập nhà máy được chọn (null = tất cả)
async function report(){
  const RU=UNITS.filter(u=>!repFac||repFac.has(factoryOf(u)));
  const dl=downloads;
  // chỉ xuất dữ liệu của ngày nào mục Đánh giá (V/X) đã được tick; còn lại để trống
  const done=new Set(Object.values(records).filter(r=>r.kq).map(r=>r.w));
  const GREY={type:"pattern",pattern:"solid",fgColor:{argb:"FFBFBFBF"}};
  const RC=(d,id)=>{const r=records[rid(d,id)],w=workers[id];if(w&&w.moved){if(!r||(w.movedDate&&d>w.movedDate))return {};return r.kq||isAbs(r)?r:(r.note?{note:r.note}:{})}return !r?{}:r.kq||isAbs(r)?r:(r.note?{note:r.note}:{})};
  // CN có chú thích (không phải vắng/nghỉ) nhưng chưa có dữ liệu nào => tự bôi xám
  const hasD={},hasN={};Object.values(records).forEach(r=>{if(ttAny(r)||r.cl!=null||typeof r.eff==="number"||r.kq)hasD[r.w]=1;if(r.note&&String(r.note).trim()&&!isAbs(r))hasN[r.w]=1});
  const noteGrey=w=>!!hasN[w.id]&&!hasD[w.id];
  const dates=[...new Set(Object.values(records).filter(r=>ttAny(r)||r.cl!=null||r.eff!=null||r.kq||r.note||isAbs(r)).map(r=>r.date))].sort();
  const wb=new ExcelJS.Workbook();
  const ids={};
  for(const U of RU){
    const ws=wb.addWorksheet(U,{views:[{state:"frozen",xSplit:9,ySplit:5}]});
    const W=Object.values(workers).filter(w=>w.unit===U).sort((a,b)=>(a.group||"").localeCompare(b.group||"")||(a.order||0)-(b.order||0)||(a.opt||"").localeCompare(b.opt||""));
    ids[U]=W;
    const gen=U!=="2U02"&&W.some(w=>w.note&&done.has(w.id)),nd=9+dates.length*5,nc=nd+(gen?1:0);
    ws.mergeCells(1,1,1,Math.max(nc,9));
    const t=ws.getCell("A1");t.value="BẢNG THEO DÕI VÀ ĐÁNH GIÁ THAO TÁC CÔNG NHÂN HÀNG NGÀY";t.font={name:TNR,size:28,bold:true,color:{argb:"FF0000FF"}};t.alignment={horizontal:"left"};
    ws.getRow(1).height=40;
    [["A2","X",Object.assign({},{argb:"FFFF0000"}),"B2","ko đạt"],["A3","V",{argb:"FF00FF00"},"B3","đạt"]].forEach(([a,v,c,b,l])=>{
      const ca=ws.getCell(a);ca.value=v;ca.fill={type:"pattern",pattern:"solid",fgColor:c};ca.font={name:TNR,size:12,bold:true};ca.alignment={horizontal:"center"};ca.border=BD;
      const cb=ws.getCell(b);cb.value=l;cb.font={name:TNR,size:12,bold:true};cb.alignment={horizontal:"center"};cb.border=BD});
    const H=["Unit","Emp. No.","Emp.Name","Emp. Group","Opt","SCP","%Eff-T11"];
    H.forEach((h,i)=>{ws.mergeCells(4,i+1,5,i+1);const c=ws.getCell(4,i+1);c.value=h});
    ws.mergeCells(4,8,4,9);ws.getCell(4,8).value="Người training";ws.getCell(5,8).value="Sup";ws.getCell(5,9).value="Trainer";
    dates.forEach((d,i)=>{const c0=10+i*5;ws.mergeCells(4,c0,4,c0+4);const c=ws.getCell(4,c0);c.value=dm(d);c.numFmt="d-mmm";
      ["Số điểm dừng","Chất lượng","%Eff","kết quả","Chú thích"].forEach((h,j)=>ws.getCell(5,c0+j).value=h)});
    if(gen){ws.mergeCells(4,nc,5,nc);ws.getCell(4,nc).value="Ghi chú chung"}
    for(let r=4;r<=5;r++)for(let c=1;c<=nc;c++){const x=ws.getCell(r,c);x.font={name:TNR,size:c>9?8:12,bold:true};x.alignment={horizontal:"center",vertical:"middle",wrapText:true};x.border=BD}
    ws.getRow(4).height=23.25;ws.getRow(5).height=23.25;
    W.forEach((w,i)=>{
      if(gen){const c=ws.getCell(6+i,nc);c.value=done.has(w.id)?(w.note||null):null;c.font={name:TNR,size:11};c.border=BD;c.alignment={wrapText:true,vertical:"top"}}
      const r=6+i,vals=[U,/^\d+$/.test(w.empNo)?+w.empNo:w.empNo,w.name,w.group,w.opt,w.scp||null,null,w.sup||null,w.trainer||null];
      vals.forEach((v,j)=>{const c=ws.getCell(r,j+1);c.value=v;c.font={name:TNR,size:12};c.border=BD;if(j===6)c.numFmt="0%"});
      dates.forEach((d,k)=>{const rc=RC(d,w.id),c0=10+k*5;
        [ttExp(w,rc),rc.cl!=null?rc.cl+"/5":null,rc.eff??null,rc.kq||null,rc.note||null].forEach((v,j)=>{const c=ws.getCell(r,c0+j);c.value=v;c.font={name:"Arial Unicode MS",size:10};c.alignment=j===4?{horizontal:"left",vertical:"top",wrapText:true}:{horizontal:"center"};c.border=BD;
          if(j===2&&typeof v==="number"){c.numFmt="0%";const pc=Math.round(v*1000)/10,st=pc<50?["FFFFC7CE","FF9C0006"]:pc<=60?["FFFFEB9C","FF9C5700"]:["FFC6EFCE","FF006100"];c.fill={type:"pattern",pattern:"solid",fgColor:{argb:st[0]}};c.font={name:"Arial Unicode MS",size:10,bold:true,color:{argb:st[1]}}}
          if(j===3&&(v==="V"||v==="X"))c.fill={type:"pattern",pattern:"solid",fgColor:{argb:v==="V"?"FF00FF00":"FFFF0000"}};
          if(j===2&&isAbs(rc))c.fill=GREY})});
      if(w.moved||noteGrey(w))for(let c=1;c<=nc;c++)ws.getCell(r,c).fill=GREY;
    });
    [[1,8],[2,10],[3,22],[4,11],[5,11],[6,8],[7,9],[8,11],[9,10]].forEach(([c,w])=>ws.getColumn(c).width=w);
    for(let c=10;c<=nd;c++){const m=(c-10)%5;ws.getColumn(c).width=m===4?24:m===0?(W.some(x=>ttLabels(x))?30:12):m===1?9:6.5}
    if(gen)ws.getColumn(nc).width=28;
    ws.getColumn(7).hidden=true;
  }
  // SUM sheet: theo mẫu file Theo dõi eff (PLAN nhập tay, TRAINING = CN mới có đánh giá V/X lần đầu trong ngày, PASS = CN mới đạt V lần đầu trong ngày)
  const s=wb.addWorksheet("SUM",{views:[{state:"frozen",xSplit:1,ySplit:3,zoomScale:90}]});
  const SD=["2026-11-19","2026-11-20","2026-12-02","2026-12-03","2026-12-04","2026-12-05"];
  for(let d=7;d<=31;d++)SD.push("2026-12-"+String(d).padStart(2,"0"));SD.push("2027-01-01","2027-01-02");
  // PLAN theo ngày/xưởng: lấy từ bảng plan_targets (admin sửa trong Admin → PLAN); ngày chưa khai báo thì dùng giá trị mặc định cũ
  const P3={"2U01":{"2026-12-02":3,"2026-12-03":3,"2026-12-04":3,"2026-12-05":2}};
  P3["2U02"]={};["02","03","04","05","07","08","09"].forEach(x=>P3["2U02"]["2026-12-"+x]=3);P3["2U02"]["2026-12-10"]=2;P3["2U03"]=Object.assign({},P3["2U02"]);
  Object.entries(planT).forEach(([k,v])=>{const[d,u]=k.split("|");(P3[u]=P3[u]||{})[d]=v;if(!SD.includes(d))SD.push(d)});SD.sort();
  const NAVY={argb:"FF002060"},BLUE={argb:"FF0000FF"},FP={type:"pattern",pattern:"solid",fgColor:{argb:"FFE2EFDA"}},FT={type:"pattern",pattern:"solid",fgColor:{argb:"FFFFFBF7"}},FS={type:"pattern",pattern:"solid",fgColor:{argb:"FFF0F8FA"}};
  const med={style:"medium"},LAST=4+SD.length*3,tr=4+RU.length;
  s.mergeCells(1,1,1,12);const t=s.getCell("A1");t.value="TỔNG HỢP KẾT QUẢ TRAINING THAO TÁC CHUẨN UT";t.font={name:"Calibri",size:24,bold:true,color:NAVY};t.alignment={vertical:"middle"};
  s.mergeCells(2,1,3,1);s.getCell(2,1).value="UNIT";s.mergeCells(2,2,2,4);s.getCell(2,2).value="SUM";
  ["PLAN","TRAINING","PASS"].forEach((h,j)=>s.getCell(3,2+j).value=h);
  SD.forEach((d,i)=>{const c0=5+i*3;s.mergeCells(2,c0,2,c0+2);const c=s.getCell(2,c0);c.value=dm(d);c.numFmt="mmm-dd";["PLAN","TRAINING","PASS"].forEach((h,j)=>s.getCell(3,c0+j).value=h)});
  const sumAll=(r,j)=>{const h=["PLAN","TRAINING","PASS"][j];let n=0;SD.forEach((d,i)=>{const v=s.getCell(r,5+i*3+j).value;n+=typeof v==="object"&&v?+v.result||0:(+v||0)});return n};
  RU.forEach((U,ui)=>{const r=4+ui,W=ids[U],a=6,b=5+W.length;s.getCell(r,1).value=U;
    SD.forEach((d,i)=>{const c0=5+i*3,k=dates.indexOf(d),pl=P3[U]&&P3[U][d];
      if(pl!=null)s.getCell(r,c0).value=pl;
      if(k>=0&&W.length){const rngOf=kk=>{const L=colL(10+kk*5+3);return "'"+U+"'!"+L+a+":"+L+b};
        const cur=rngOf(k);let fT="(" +cur+'<>"")',fP="("+cur+'="V")',nT=0,nP=0;
        for(let q=0;q<k;q++){const e=rngOf(q);fT+="*("+e+'="")';fP+="*("+e+'<>"V")'}
        W.forEach(w=>{const rc=RC(d,w.id);let seenT=false,seenP=false;
          for(let q=0;q<k;q++){const x=RC(dates[q],w.id);if(x.kq)seenT=true;if(x.kq==="V")seenP=true}
          if(rc.kq&&!seenT)nT++;if(rc.kq==="V"&&!seenP)nP++});
        s.getCell(r,c0+1).value={formula:"SUMPRODUCT("+fT+")",result:nT};
        s.getCell(r,c0+2).value={formula:"SUMPRODUCT("+fP+")",result:nP}}});
    for(let j=0;j<3;j++){const h=["PLAN","TRAINING","PASS"][j];s.getCell(r,2+j).value={formula:"SUMIFS($E"+r+":$"+colL(LAST)+r+",$E$3:$"+colL(LAST)+"$3,"+colL(2+j)+"$3)",result:sumAll(r,j)}}});
  s.getCell(tr,1).value="SUM";
  for(let c=2;c<=LAST;c++){const L=colL(c);let n=0;for(let r=4;r<tr;r++){const v=s.getCell(r,c).value;n+=typeof v==="object"&&v?+v.result||0:(+v||0)}s.getCell(tr,c).value={formula:"SUM("+L+"4:"+L+(tr-1)+")",result:n}}
  for(let r=2;r<=tr;r++)for(let c=1;c<=LAST;c++){const x=s.getCell(r,c),j=(c-2)%3,isD=c>=2,isH=r<=3;
    x.border={top:r===2?med:{style:"thin"},bottom:r===tr?med:{style:"thin"},left:c===1?med:{style:"thin"},right:{style:"thin"}};
    x.alignment={horizontal:"center",vertical:"middle",shrinkToFit:true};
    if(c===1){x.font={name:"Calibri",size:16,bold:true,color:NAVY};continue}
    if(r===2){x.font={name:"Calibri",size:14,bold:true,color:c<=4?BLUE:NAVY};continue}
    x.fill=j===0?FP:j===1?FT:FS;
    x.font={name:"Calibri",size:r===3?11:(c<=4?16:14),bold:true,color:(j===2&&r>3)?BLUE:NAVY}}
  s.getColumn(1).width=12.75;for(let c=2;c<=LAST;c++)s.getColumn(c).width=13;
  for(let c=5;c<=10;c++)s.getColumn(c).hidden=true;
  s.getRow(1).height=32;s.getRow(2).height=30;s.getRow(3).height=40;for(let r=4;r<=tr;r++)s.getRow(r).height=42.75;
  const buf=await wb.xlsx.writeBuffer();
  const name=todayStr().split("-").reverse().join("-")+" Kết quả dự án chuẩn hóa thao tác công nhân.xlsx";
  try{await dl.save({filename:name,data:new Blob([buf],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"})});toast("Đã xuất báo cáo")}
  catch(e){try{await dl.save({filename:name,data:new Uint8Array(buf)});toast("Đã xuất báo cáo")}catch(e2){toast("Không lưu được: "+(e2.message||e2))}}
}
// ---- báo cáo riêng "Hiệu quả dự án": %Eff theo xưởng / chuyền / công nhân (excel + biểu đồ cột)
function effCalc(by,nd,pred,keyf){
  const W=Object.values(workers).filter(w=>w.group!=="2SU101"&&(!pred||pred(w))).sort(sortW),td=todayStr(),byW={};
  Object.values(records).forEach(r=>{(byW[r.w]=byW[r.w]||[]).push(r)});
  const m={},dset=new Set();
  W.forEach(w=>{(byW[w.id]||[]).forEach(r=>{if(r.date<=td&&typeof r.eff==="number"){(m[w.id]=m[w.id]||{})[r.date]=r.eff;dset.add(r.date)}})});
  const days=[...dset].sort().slice(-nd),E={};
  W.forEach(w=>{if(!m[w.id])return;const kl=keyf?keyf(w):null,k=kl?kl[0]:by==="unit"?w.unit:by==="grp"?w.unit+" · "+(w.group||"?"):w.id;
    const e=E[k]||(E[k]={w,label:kl?kl[1]:by==="cn"?w.name:k,n:0,s:{}});e.n++;
    days.forEach(d=>{const v=m[w.id][d];if(v!=null){const a=e.s[d]||(e.s[d]=[0,0]);a[0]+=v;a[1]++}})});
  const rows=Object.values(E).map(e=>({...e,v:days.map(d=>e.s[d]?e.s[d][0]/e.s[d][1]:null)}));
  return{days,rows}}
function chartPng(type,title,days,rows){
  const n=days.length,ns=rows.length,slot=type==="bar"?Math.max(30,ns*12+10):44,L=56,R=20,T=44,lg=Math.ceil(ns/4),Bm=44+lg*20,Wd=Math.min(2400,Math.max(1000,L+R+n*slot)),Hd=440,pw=Wd-L-R,ph=Hd-T-Bm;
  const c=document.createElement("canvas");c.width=Wd;c.height=Hd;const x=c.getContext("2d");
  x.fillStyle="#fff";x.fillRect(0,0,Wd,Hd);x.fillStyle="#1d2433";x.font="bold 18px Arial";x.fillText(title,L,26);
  let mx=0;rows.forEach(r=>r.v.forEach(v=>{if(v!=null&&v>mx)mx=v}));mx=Math.max(.1,Math.ceil(mx*10)/10);
  x.font="12px Arial";x.textAlign="right";x.strokeStyle="#e3e6ec";
  for(let i=0;i<=5;i++){const y=T+ph*(1-i/5);x.beginPath();x.moveTo(L,y);x.lineTo(Wd-R,y);x.stroke();x.fillStyle="#6b7385";x.fillText(Math.round(mx*i/5*100)+"%",L-6,y+4)}
  const gw=pw/n,bw=gw*.8/ns,Y=v=>T+ph*(1-v/mx);x.textAlign="center";
  days.forEach((d,i)=>{x.fillStyle="#6b7385";x.font="12px Arial";x.fillText(fd(d),L+i*gw+gw/2,T+ph+16)});
  if(type==="bar")days.forEach((d,i)=>{const gx=L+i*gw+gw*.1;rows.forEach((r,j)=>{const v=r.v[i];if(v==null)return;const h=ph*v/mx;x.fillStyle=EPAL[j%EPAL.length];x.fillRect(gx+j*bw,T+ph-h,bw-1,h);
    if(ns<=4){x.fillStyle="#1d2433";x.font="11px Arial";x.fillText(Math.round(v*100),gx+j*bw+bw/2,T+ph-h-4)}})});
  else rows.forEach((r,j)=>{const col=EPAL[j%EPAL.length],pts=r.v.map((v,i)=>v==null?null:[L+i*gw+gw/2,Y(v),v]).filter(Boolean);x.strokeStyle=col;x.lineWidth=2.5;x.beginPath();pts.forEach((p,k)=>k?x.lineTo(p[0],p[1]):x.moveTo(p[0],p[1]));x.stroke();
    pts.forEach(p=>{x.fillStyle=col;x.beginPath();x.arc(p[0],p[1],4,0,7);x.fill();if(ns<=2){x.fillStyle="#1d2433";x.font="11px Arial";x.fillText(Math.round(p[2]*100),p[0],p[1]-8)}})});
  x.textAlign="left";x.font="12px Arial";
  rows.forEach((r,j)=>{const cx=L+(j%4)*(pw/4),cy=T+ph+34+Math.floor(j/4)*20;x.fillStyle=EPAL[j%EPAL.length];x.fillRect(cx,cy-9,12,12);x.fillStyle="#1d2433";x.fillText(String(r.name||r.label).slice(0,28),cx+18,cy+2)});
  return{b64:c.toDataURL("image/png").split(",")[1],w:Wd,h:Hd}}
function miniPng(days,v,mx){
  const n=days.length,Wd=Math.max(480,n*40),Hd=150,L=14,R=14,T=24,B=24,pw=Wd-L-R,ph=Hd-T-B,c=document.createElement("canvas");c.width=Wd;c.height=Hd;const x=c.getContext("2d");
  x.fillStyle="#fff";x.fillRect(0,0,Wd,Hd);const X=i=>n===1?L+pw/2:L+i*pw/(n-1),Y=q=>T+ph*(1-q/mx);
  x.strokeStyle="#e3e6ec";x.beginPath();x.moveTo(L,T+ph);x.lineTo(Wd-R,T+ph);x.stroke();
  x.textAlign="center";x.fillStyle="#6b7385";x.font="11px Arial";const st=Math.max(1,Math.ceil(n/9));days.forEach((d,i)=>{if(i%st===0||i===n-1)x.fillText(fd(d),X(i),Hd-7)});
  const pts=v.map((q,i)=>q==null?null:[X(i),Y(q),q]).filter(Boolean);x.strokeStyle="#1f5fd1";x.lineWidth=2.5;x.beginPath();pts.forEach((p,k)=>k?x.lineTo(p[0],p[1]):x.moveTo(p[0],p[1]));x.stroke();
  pts.forEach(p=>{x.fillStyle="#1f5fd1";x.beginPath();x.arc(p[0],p[1],4,0,7);x.fill();x.fillStyle="#1d2433";x.font="11px Arial";x.fillText(Math.round(p[2]*100),p[0],p[1]-8)});
  return{b64:c.toDataURL("image/png").split(",")[1],w:Wd,h:Hd}}
async function reportEff(){
  const dl=downloads;
  const{lvl,days,rows,WS}=effModel();
  if(!rows.length||!days.length){toast("Chưa có dữ liệu %Eff cho bộ lọc này");return}
  const TN="Arial",NAVY={argb:"FF002060"},FH={type:"pattern",pattern:"solid",fgColor:{argb:"FFDCE6F1"}};
  const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet("Hiệu quả dự án");
  const LN={unit:"xưởng",grp:"chuyền",cn:"công nhân"}[lvl];
  ws.getCell("A1").value="HIỆU QUẢ DỰ ÁN — %Eff theo "+LN;ws.getCell("A1").font={name:TN,size:16,bold:true,color:NAVY};
  const nm=k=>ef[k].length?(k==="e"?ef.e.map(id=>workers[id]?workers[id].empNo:id):ef[k]).join(", "):"Tất cả";
  ws.getCell("A2").value="Bộ lọc — Xưởng: "+nm("u")+" | Chuyền: "+nm("g")+" | Mã CN: "+nm("e")+" | CN đi xuống: "+(ef.d.length?"Bật":"Tắt")+" | Kiểu biểu đồ: "+(lvl==="cn"?"đường theo từng công nhân":ef.type==="bar"?"cột":"đường");ws.getCell("A2").font={name:TN,size:10,italic:true};
  ws.getCell("A3").value="Chênh lệch = %Eff mới nhất − đầu kỳ (điểm %). Công nhân không có %Eff không tính vào trung bình.";ws.getCell("A3").font={name:TN,size:10,italic:true};
  const heads=lvl==="cn"?["Công nhân","Mã NV","Công đoạn","Xưởng","Chuyền"]:[lvl==="unit"?"Xưởng":"Chuyền","Số CN"],hc=heads.length,nc=hc+days.length+3;
  const H=[...heads,...days.map(d=>dm(d)),"Đầu kỳ","Mới nhất","Chênh lệch (điểm %)"],HR=5;
  H.forEach((h,i)=>{const c=ws.getCell(HR,i+1);c.value=h;if(h instanceof Date)c.numFmt="d-mmm";c.font={name:TN,size:11,bold:true};c.fill=FH;c.alignment={horizontal:"center",vertical:"middle",wrapText:true};c.border=BD});
  ws.getRow(HR).height=32;
  rows.forEach((r,i)=>{const rr=HR+1+i,w=r.w;
    const lead=lvl==="cn"?[r.label,/^\d+$/.test(w.empNo)?+w.empNo:w.empNo,w.opt||"",w.unit,w.group||""]:[r.label,r.n];
    lead.forEach((v,j)=>{const c=ws.getCell(rr,j+1);c.value=v;c.font={name:TN,size:11};c.border=BD;c.alignment={horizontal:j===0?"left":"center"}});
    r.v.forEach((v,j)=>{const c=ws.getCell(rr,hc+1+j);c.border=BD;c.alignment={horizontal:"center"};c.font={name:TN,size:11};
      if(v!=null){c.value=v;c.numFmt="0.0%";const pc=Math.round(v*1000)/10,st=pc<50?["FFFFC7CE","FF9C0006"]:pc<=60?["FFFFEB9C","FF9C5700"]:["FFC6EFCE","FF006100"];c.fill={type:"pattern",pattern:"solid",fgColor:{argb:st[0]}};c.font={name:TN,size:11,bold:true,color:{argb:st[1]}}}});
    const pts=r.v.filter(v=>v!=null),f=pts[0],l=pts[pts.length-1];
    [f,l].forEach((v,j)=>{const c=ws.getCell(rr,hc+days.length+1+j);c.value=v??null;c.numFmt="0.0%";c.font={name:TN,size:11};c.border=BD;c.alignment={horizontal:"center"}});
    const dc=ws.getCell(rr,nc);dc.border=BD;dc.alignment={horizontal:"center"};dc.font={name:TN,size:11,bold:true};
    if(r.dl!=null){dc.value=Math.round(r.dl*10)/10;dc.numFmt='+0.0;-0.0;0.0';dc.font={name:TN,size:11,bold:true,color:{argb:r.dl>=0?"FF006100":"FF9C0006"}}}});
  ws.getColumn(1).width=lvl==="cn"?28:22;for(let c=2;c<=hc;c++)ws.getColumn(c).width=lvl==="cn"?(c===2?11:c===3?18:10):9;
  for(let c=hc+1;c<=nc;c++)ws.getColumn(c).width=c===nc?18:10;
  let r0=HR+rows.length+3;
  if(lvl!=="cn"){const im=chartPng(ef.type,"%Eff trung bình theo "+LN,days,rows.slice(0,12)),id=wb.addImage({base64:im.b64,extension:"png"});
    ws.addImage(id,{tl:{col:0,row:r0-1},ext:{width:im.w,height:im.h}})}
  else{let mx=0;rows.forEach(r=>r.v.forEach(v=>{if(v!=null&&v>mx)mx=v}));mx=Math.max(.1,Math.ceil(mx*10)/10);
    ws.getCell(r0-1,1).value="Biểu đồ từng công nhân"+(ef.d.length?" (đi xuống, giảm nhiều nhất lên đầu)":"");ws.getCell(r0-1,1).font={name:TN,size:12,bold:true,color:NAVY};
    rows.forEach((r,i)=>{const rs=r0+i*8,w=r.w;
      [[r.label,{bold:true,size:12}],[String(w.empNo),{}],[(w.opt||"")+" · "+w.unit+" · "+(w.group||""),{size:9}],[r.dl==null?"":(r.dl>=0?"▲ +":"▼ ")+r.dl.toFixed(1)+" điểm %",{bold:true,color:{argb:r.dl>=0?"FF006100":"FF9C0006"}}]].forEach(([t,f],k)=>{const c=ws.getCell(rs+k,1);c.value=t;c.font={name:TN,size:11,...f};c.alignment={vertical:"top",wrapText:true}});
      const im=miniPng(days,r.v,mx),id=wb.addImage({base64:im.b64,extension:"png"});ws.addImage(id,{tl:{col:1,row:rs-1},ext:{width:im.w,height:im.h}})})}
  ws.views=[{state:"frozen",xSplit:1,ySplit:HR}];
  const buf=await wb.xlsx.writeBuffer(),name=todayStr().split("-").reverse().join("-")+" Hiệu quả dự án.xlsx";
  try{await dl.save({filename:name,data:new Blob([buf],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"})});toast("Đã xuất báo cáo Hiệu quả dự án")}
  catch(e){try{await dl.save({filename:name,data:new Uint8Array(buf)});toast("Đã xuất báo cáo Hiệu quả dự án")}catch(e2){toast("Không lưu được: "+(e2.message||e2))}}
}


// ---- PLAN theo ngày/xưởng (bảng plan_targets) cho sheet SUM
let planT={};
async function loadPlan(){try{const{data,error}=await sb.from("plan_targets").select("*");if(error)throw error;planT={};(data||[]).forEach(r=>planT[r.date+"|"+r.unit]=r.plan)}catch(e){}}
function planUI(){
  const d0=planUI.d||todayStr();planUI.d=d0;
  $("#imb").innerHTML=`<h3>🎯 PLAN theo ngày</h3>
  <div class="row" style="margin:8px 0"><input type="date" id="pld" value="${d0}"></div>
  ${UA().map(u=>`<div class="row" style="margin:6px 0"><b style="width:60px">${u}</b><input type="number" min="0" inputmode="numeric" data-plu="${u}" value="${planT[d0+"|"+u]??""}" placeholder="PLAN" style="width:100px"></div>`).join("")}
  <div class="row" style="margin-top:10px"><button class="pri" id="plsv">Lưu</button><button id="impNo">Đóng</button></div>`;
  $("#imd").classList.add("show");
  $("#pld").onchange=e=>{planUI.d=e.target.value||todayStr();planUI()};
  $("#plsv").onclick=async()=>{const d=$("#pld").value;if(!d)return;const rows=[],del=[];
    document.querySelectorAll("[data-plu]").forEach(i=>{const u=i.dataset.plu,v=i.value.trim();if(v==="")del.push(u);else rows.push({date:d,unit:u,plan:Math.max(0,parseInt(v,10)||0)})});
    try{if(rows.length){const{error}=await sb.from("plan_targets").upsert(rows);if(error)throw error}
      for(const u of del){const{error}=await sb.from("plan_targets").delete().eq("date",d).eq("unit",u);if(error)throw error}
      await loadPlan();toast("Đã lưu PLAN")}catch(e){toast("Lỗi: "+(e.message||e),3500)}}
}

// ---- quản lý người dùng (chỉ admin). Tạo user/đặt lại mật khẩu qua Edge Function "admin-users"
async function callAdmin(body){
  const{data,error}=await sb.functions.invoke("quick-processor",{body});
  if(error){let m=error.message;try{const j=await error.context.json();if(j&&j.error)m=j.error}catch(_){}throw new Error(m)}
  if(data&&data.error)throw new Error(data.error);return data}
function scopeLabel(s){return s.factory?"🏭 "+s.factory+" (cả nhà máy)":s.group?s.unit+" › "+s.group:s.unit+" (cả xưởng)"}
// bộ chọn phạm vi: Nhà máy > Xưởng > Chuyền (rỗng = cả cấp đó). Dùng cho cả tạo mới và sửa
function scopePicker(id){
  const F=[...new Set(Object.values(workers).map(w=>factoryOf(w.unit)))].sort();
  return `<div class="row" style="margin-top:6px" data-sp="${id}"><select data-spf><option value="">Nhà máy…</option>${F.map(f=>`<option>${f}</option>`).join("")}</select><select data-spu hidden></select><select data-spg hidden></select><button type="button" data-spadd="${id}">＋ Thêm phạm vi</button></div>`;
}
function scopeCascade(sp){
  const f=sp.querySelector("[data-spf]").value,su=sp.querySelector("[data-spu]"),sg=sp.querySelector("[data-spg]"),keepU=su.value;
  const U=[...new Set(Object.values(workers).filter(w=>factoryOf(w.unit)===f).map(w=>w.unit))].sort();
  su.hidden=!f;su.innerHTML=f?'<option value="">Cả nhà máy</option>'+U.map(u=>`<option ${u===keepU?"selected":""}>${u}</option>`).join(""):"";
  const u=su.value,G=[...new Set(Object.values(workers).filter(w=>w.unit===u&&w.group).map(w=>w.group))].sort();
  sg.hidden=!u;sg.innerHTML=u?'<option value="">Cả xưởng</option>'+G.map(g=>`<option>${esc(g)}</option>`).join(""):"";
}
const scopeVal=sp=>{const f=sp.querySelector("[data-spf]").value,u=sp.querySelector("[data-spu]").value,g=sp.querySelector("[data-spg]").value;
  if(!f)return null;return g?{unit:u,group_name:g}:u?{unit:u}:{factory:f}};
// Mật khẩu của tài khoản vừa tạo / vừa đặt lại trong phiên này (chỉ trong bộ nhớ, không lưu ở đâu cả; DB chỉ giữ bản mã hóa nên không thể đọc lại mật khẩu cũ)
const credsLog={};
const DEFPW="123456";
async function exportUsers(P,S,sel){
  const RL=RLALL;
  let chg=new Set();try{const r=await callAdmin({action:"pw_status"});chg=new Set((r&&r.changed)||[])}catch(_){}
  const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet("Người dùng");
  const H=["Tên","Nhà máy","Xưởng","Chuyền","Vai trò","MSNV (đăng nhập)","Mật khẩu"];
  ws.addRow(H).eachCell(c=>{c.font={bold:true,name:"Arial"};c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFDCE6F1"}};c.border=BD;c.alignment={horizontal:"center",vertical:"middle"}});
  const jn=a=>[...a].sort((x,y)=>x.localeCompare(y,"vi",{numeric:true})).join(", ");
  const info=p=>{const L=S.filter(x=>x.user_id===p.user_id);
    if(p.role==="admin"||!L.length)return{f:"",u:"",g:"",o:p.role==="admin"?0:2,fs:[]};
    const F=new Set(),Un=new Set(),G=new Set();
    L.forEach(s=>{if(s.factory)F.add(s.factory.toUpperCase());else{F.add(factoryOf(s.unit).toUpperCase());Un.add(s.unit);if(s.group_name)G.add(s.group_name)}});
    return{f:jn(F),u:jn(Un),g:jn(G),o:1,fs:[...F].map(x=>x.toLowerCase())}};
  const rk={admin:0,subadmin:1,editor:2,viewer:3},cmp=(x,y)=>String(x).localeCompare(String(y),"vi",{numeric:true});
  const rows=P.map(p=>({p,i:info(p)})).filter(({i})=>!sel||(i.o===1?i.fs.some(f=>sel.has(f)):sel.has("*")))
    .sort((A,B)=>(A.i.o-B.i.o)||cmp(A.i.f,B.i.f)||cmp(A.i.u,B.i.u)||cmp(A.i.g,B.i.g)||((rk[A.p.role]??9)-(rk[B.p.role]??9))||cmp(A.p.display_name||"",B.p.display_name||"")||cmp(A.p.username,B.p.username));
  rows.forEach(({p,i})=>{
    const nm=p.display_name&&p.display_name!==p.username?p.display_name:"Không có tên";
    const r=ws.addRow([nm,i.f,i.u,i.g,RL[p.role]||p.role,p.username,credsLog[p.username]||(chg.has(p.user_id)?"Đã đổi":DEFPW)]);
    r.eachCell(c=>{c.font={name:"Arial"};c.border=BD});
  });
  [26,14,16,24,12,20,16].forEach((w,i)=>ws.getColumn(i+1).width=w);
  ws.getRow(1).height=24;ws.views=[{state:"frozen",ySplit:1}];
  ws.addRow([]);
  const n=ws.addRow(["Ghi chú: "+DEFPW+" là mật khẩu mặc định; \"Đã đổi\" là người dùng tự đổi (hệ thống không lưu mật khẩu đó). Xưởng/Chuyền để trống = phụ trách cả cấp trên. Tệp này chứa mật khẩu — hãy bảo quản cẩn thận."]);n.getCell(1).font={italic:true,name:"Arial",size:10};
  const buf=await wb.xlsx.writeBuffer();
  await downloads.save({filename:todayStr().split("-").reverse().join("-")+" Danh sách người dùng.xlsx",data:new Blob([buf],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"})});
  toast("Đã xuất "+rows.length+" tài khoản",3000);
}
function expPick(P,S){
  const cntF={};S.forEach(s=>{const f=s.factory||factoryOf(s.unit);(cntF[f]=cntF[f]||new Set()).add(s.user_id)});
  const nO=P.filter(p=>p.role==="admin"||!S.some(s=>s.user_id===p.user_id)).length;
  $("#imb").innerHTML=`<h3>⬇ Xuất danh sách tài khoản</h3><div class="ulist2" style="padding:8px 12px">${Object.keys(cntF).sort().map(f=>`<label class="ck"><input type="checkbox" data-xf="${esc(f)}" checked><span><b>${esc(f.toUpperCase())}</b> <small style="color:var(--mute)">· ${cntF[f].size} tài khoản</small></span></label>`).join("")}${nO?`<label class="ck"><input type="checkbox" data-xf="*" checked><span><b>Admin &amp; chưa giao phạm vi</b> <small style="color:var(--mute)">· ${nO}</small></span></label>`:""}</div>
  <div class="row" style="margin-top:10px"><button class="pri" id="xgo">⬇ Tải xuống</button><button id="xback">Quay lại</button></div>`;
  $("#imb").onchange=null;$("#imb").oninput=null;
  $("#imb").onclick=async e=>{const T=e.target;
    if(T.id==="xback"){usersUI(true,true);return}
    if(T.id!=="xgo")return;
    const sel=new Set([...$("#imb").querySelectorAll("[data-xf]:checked")].map(i=>i.dataset.xf));
    if(!sel.size){toast("Chọn ít nhất một mục");return}
    T.disabled=true;try{await exportUsers(P,S,sel);usersUI(true,true)}catch(er){toast("Lỗi: "+(er.message||er),3500);T.disabled=false}}}const parseCodes=t=>[...new Set(String(t||"").split(/[\s,;]+/).map(x=>x.trim().toLowerCase().replace(/[^a-z0-9._-]/g,"")).filter(Boolean))];
// Chọn phạm vi bằng ô tích: nhà máy > xưởng > chuyền, lấy từ dữ liệu hiện có. Khóa tích tạo thành: F|reg2, U|2U01, G|2U01|tên chuyền
const selToScopes=sel=>{const F=new Set(),Un=new Set(),out=[];
  [...sel].forEach(k=>{if(k[0]==="F")F.add(k.slice(2))});
  [...sel].forEach(k=>{if(k[0]==="U"){const u=k.slice(2);if(!F.has(factoryOf(u)))Un.add(u)}});
  F.forEach(f=>out.push({factory:f}));Un.forEach(u=>out.push({unit:u}));
  [...sel].forEach(k=>{if(k[0]==="G"){const p=k.split("|"),u=p[1],gn=p.slice(2).join("|");if(!F.has(factoryOf(u))&&!Un.has(u))out.push({unit:u,group_name:gn})}});
  return out};
const selText=sel=>{const S=selToScopes(sel);
  return S.length?S.slice(0,3).map(s=>scopeLabel({factory:s.factory,unit:s.unit,group:s.group_name}).replace(/^🏭 /,"").replace(/ \(cả (xưởng|nhà máy)\)/,"")).join(", ")+(S.length>3?" +"+(S.length-3):"")+"  ("+S.length+")":"—"};
const scStruct=()=>{const m={};Object.values(workers).filter(w=>!w.moved).forEach(w=>{const f=factoryOf(w.unit);m[f]=m[f]||{};m[f][w.unit]=m[f][w.unit]||new Set();if(w.group)m[f][w.unit].add(w.group)});return m};
const scAnc=k=>{const q=k.split("|");return q[0]==="G"?["U|"+q[1],"F|"+factoryOf(q[1])]:q[0]==="U"?["F|"+factoryOf(q[1])]:[]};
const scEff=(sel,k)=>sel.has(k)||scAnc(k).some(a=>sel.has(a)); // ô được coi là chọn nếu chính nó hoặc cấp trên được chọn
function scToggle(sel,k,on){ // bỏ tick một ô con của cấp đang chọn => cấp trên tách ra thành các ô anh em
  if(on){sel.add(k);return}if(sel.has(k)){sel.delete(k);return}
  const a=scAnc(k).find(x=>sel.has(x));if(!a)return;sel.delete(a);
  const m=scStruct(),q=k.split("|"),u=q[1],f=factoryOf(u),g=q.slice(2).join("|");
  if(a[0]==="F")Object.keys(m[f]||{}).forEach(x=>{if(x!==u)sel.add("U|"+x)});
  if(q[0]==="G")(m[f]&&m[f][u]||[]).forEach(x=>{if(x!==g)sel.add("G|"+u+"|"+x)});
}
function scopeChecklist(U,uid,selIn){
  const inp=(a,ok)=>ok?`<input type="checkbox" ${a}>`:'<span title="Ngoài phạm vi của bạn" style="opacity:.5">🔒</span>';
  const sel=selIn||U.newSel,pre=uid?uid+"#":"",fa=uid?`data-for="${uid}"`:"";
  const m={};Object.values(workers).filter(w=>!w.moved).forEach(w=>{const f=factoryOf(w.unit);m[f]=m[f]||{};m[f][w.unit]=m[f][w.unit]||new Set();if(w.group)m[f][w.unit].add(w.group)});
  [...sel].forEach(k=>{const q=k.split("|"),u=q[1];if(q[0]==="F"){m[u]=m[u]||{}}else if(q[0]==="U"||q[0]==="G"){const f=factoryOf(u);m[f]=m[f]||{};m[f][u]=m[f][u]||new Set();if(q[0]==="G")m[f][u].add(q.slice(2).join("|"))}}); // hiện cả xưởng/chuyền đã chọn nhưng chưa có công nhân (vd xưởng mới từ file trainer)
  const sF=new Set([...sel].filter(x=>x[0]==="F").map(x=>x.slice(2))),sU=new Set([...sel].filter(x=>x[0]==="U").map(x=>x.slice(2)));
  const ck=k=>scEff(sel,k)?"checked":"",ex=k=>U.exp.has(pre+k)?"open":"";
  const body=Object.keys(m).sort().map(f=>`<details class="scn scf" data-ex="${pre}F|${f}" ${ex("F|"+f)}><summary><label>${inp(`data-nsel="F|${f}" ${fa} ${ck("F|"+f)}`,ME.covers({factory:f}))} <b>🏭 ${f}</b></label></summary>`+
    Object.keys(m[f]).sort().map(u=>{const dU=sF.has(f);return `<details class="scn scu" data-ex="${pre}U|${u}" ${ex("U|"+u)}><summary><label>${inp(`data-nsel="U|${u}" ${fa} ${ck("U|"+u)}`,ME.covers({unit:u}))} <b>${u}</b></label></summary><div class="scg">`+
      [...m[f][u]].sort().map(g=>{const dG=dU||sU.has(u);return `<label>${inp(`data-nsel="G|${u}|${esc(g)}" ${fa} ${ck("G|"+u+"|"+g)}`,ME.covers({unit:u,group:g}))} ${esc(g)}</label>`}).join("")+`</div></details>`}).join("")+`</details>`).join("")||'<div class="ls">Chưa có xưởng/chuyền nào — hãy tải file công nhân trước.</div>';
  const title=uid?"📍 Phạm vi được xem/nhập:":"📍 Phân quyền:";
  return `<details class="scl" ${uid||U.scOpen?"open":""}><summary>${title} <span ${uid?"":'id="nsum"'} class="nsum">${esc(selText(sel))}</span></summary><div class="scbox">${body}</div></details>`;
}const freshU=()=>({draft:{},data:null,codes:"",name:"",pos:"",dept:"",pw:DEFPW,sel:new Set(),open:new Set(),newSel:new Set(),role:"editor",exp:new Set(),scOpen:true,q:"",nos:false,err:""});
let uState=freshU();
async function usersUI(keep,cached){
  if(!isAdm)return;
  if(!keep)uState=freshU();
  const U=uState,box=$("#imb").parentElement,st=keep?box.scrollTop:0;
  if(!keep)$("#imb").innerHTML='<h3>👥 Người dùng &amp; phân quyền</h3><div class="ls">Đang tải…</div>';
  $("#imd").classList.add("show");
  let P,S;if(cached&&U.data){P=U.data[0];S=U.data[1]}else try{const[a,b]=await Promise.all([sb.from("profiles").select("*").order("username"),sb.from("user_scopes").select("*")]);if(a.error)throw a.error;if(b.error)throw b.error;P=a.data;S=b.data||[];U.data=[P,S]}catch(e){$("#imb").innerHTML='<h3>Lỗi</h3><div class="ls">'+esc(e.message||e)+'</div><button id="impNo">Đóng</button>';return}
  loadNames(P);const RL=RLALL,scp=id=>S.filter(x=>x.user_id===id);
  const sc2=s=>({factory:s.factory,unit:s.unit,group:s.group_name});
  const chip=(s,rm)=>`<span class="badge" style="background:var(--bg);border:1px solid var(--line)">${esc(scopeLabel(s))} <b data-rm="${rm}" style="cursor:pointer;color:var(--bad)"> ✕</b></span>`;
  const short=p=>{if(p.role==="admin")return "Toàn bộ";const L=scp(p.user_id);if(!L.length)return null;
    const F=L.filter(s=>s.factory).map(s=>s.factory.toUpperCase()),UW=L.filter(s=>!s.factory&&s.unit&&!s.group_name).map(s=>s.unit),G={};
    L.filter(s=>s.unit&&s.group_name).forEach(s=>{(G[s.unit]=G[s.unit]||new Set()).add(s.group_name)});
    return [...F,...UW,...Object.keys(G).sort().map(u=>u+": "+G[u].size+" chuyền")].join(", ")};
  const scSel=id=>new Set(scp(id).map(s=>s.factory?"F|"+s.factory:s.group_name?"G|"+s.unit+"|"+s.group_name:"U|"+s.unit));
  const noScope=p=>p.role!=="admin"&&!scp(p.user_id).length;
  const nNo=P.filter(noScope).length,ids=[...U.sel].filter(id=>P.some(p=>p.user_id===id));
  const row=p=>{const id=p.user_id,sh=short(p),open=U.open.has(id),me=id===ME.id,nm=p.display_name&&p.display_name!==p.username?p.display_name:"",d=open?(U.draft[id]=U.draft[id]||(()=>{const sp=splitName(nm);return{name:sp.n,pos:sp.v,dept:sp.b,username:p.username,role:p.role,sel:scSel(id)}})()):null;
    return `<div class="ur ${p.active?"":"off"}" data-uid="${id}" data-s="${esc((p.username+" "+nm).toLowerCase())}" data-nos="${noScope(p)?1:0}">
    <div class="urh"><input type="checkbox" data-usel="${id}" ${U.sel.has(id)?"checked":""} ${me?"disabled":""}>
     <div class="urn" data-uopen="${id}"><b>${nm?esc(nm):`<span style="color:var(--mute)">chưa có tên</span>`}</b> <small>${esc(p.username)}</small></div>
     <span class="rl rl-${p.role}">${RL[p.role]||p.role}</span>
     <span class="urs" data-uopen="${id}">${sh?esc(sh):'<b style="color:var(--bad)">chưa giao</b>'}</span>
     ${p.active?"":'<span class="badge" style="background:var(--badbg);color:var(--bad)">Khóa</span>'}
     ${open?`<button type="button" data-uopen="${id}" data-usave="1" class="ed" style="background:var(--pri);color:#fff;border-color:var(--pri)">💾 Lưu</button><button type="button" data-uopen="${id}" class="ed">Đóng</button>`:`<button type="button" data-uopen="${id}" class="ed">✎ Sửa</button>`}</div>
    ${open?`<div class="urb"><div class="row" style="margin-bottom:6px"><input data-un="${id}" value="${esc(d.name)}" placeholder="Tên" style="flex:1 1 110px" autocomplete="off"><input data-up="${id}" value="${esc(d.pos)}" placeholder="Vị trí" style="flex:1 1 100px" autocomplete="off"><input data-ud="${id}" value="${esc(d.dept)}" placeholder="Bộ phận" style="flex:1 1 100px" autocomplete="off"><input data-uu="${id}" value="${esc(d.username)}" placeholder="Mã nhân viên" style="flex:1 1 120px" autocapitalize="off" autocomplete="off"></div><div class="row"><select data-ur="${id}">${Object.entries(roleOpts()).map(([k,v])=>`<option value="${k}" ${k===d.role?"selected":""}>${v}</option>`).join("")}</select>
      <button type="button" data-upw="${id}">🔑 Đặt mật khẩu</button>${me?"":`<button type="button" data-uact="${id}" style="${p.active?"color:var(--bad)":""}">${p.active?"Khóa":"Mở khóa"}</button>`}</div>
      ${d.role==="admin"?"":`${scopeChecklist(U,id,d.sel)}`}</div>`:""}</div>`};
  $("#imb").innerHTML=`<h3>👥 Người dùng &amp; phân quyền</h3>
  <div class="sh"><b>Tạo tài khoản</b>
   <div class="row" style="margin-top:6px"><input id="nname" placeholder="Tên" value="${esc(U.name)}" style="flex:1 1 110px" autocomplete="off"><input id="npos" placeholder="Vị trí (Trainer…)" value="${esc(U.pos)}" style="flex:1 1 110px" autocomplete="off"><input id="ndept" placeholder="Bộ phận (2IE2…)" value="${esc(U.dept)}" style="flex:1 1 110px" autocomplete="off"><input id="ncodes" placeholder="Mã nhân viên (nhiều mã: cách nhau bằng dấu phẩy)" value="${esc(U.codes)}" style="flex:1 1 200px" autocapitalize="off" autocomplete="off"><select id="nrole" title="Chức năng">${Object.entries(roleOpts()).map(([k,v])=>`<option value="${k}" ${k===U.role?"selected":""}>${v}</option>`).join("")}</select><button class="pri" id="nadd">＋ Tạo tài khoản</button></div>
   ${scopeChecklist(U)}
   <div class="ls" style="margin:4px 0 0"><span id="ncount"></span></div>
   ${U.err?`<div class="ls" style="color:var(--bad);white-space:pre-line">${esc(U.err)}</div>`:""}</div>
  <div class="row" style="margin:8px 0"><input id="usq" type="search" placeholder="Tìm mã / tên (${P.length} tài khoản)…" value="${esc(U.q)}" style="flex:1 1 160px">
   <button type="button" id="unos" class="${U.nos?"on":""}" ${nNo?"":"disabled"}>Chưa giao phạm vi (${nNo})</button>
   <label class="ck" style="margin:0;display:flex;gap:6px;align-items:center"><input type="checkbox" id="usall"> Chọn tất cả</label>${ids.length?`<button type="button" id="udelsel" style="color:#fff;background:#dc2626;border-color:#dc2626;font-weight:600">🗑 Xóa (${ids.length})</button>`:""}</div>
  <div class="ulist2" id="ulist">${P.map(row).join("")||'<div class="ls">Chưa có người dùng.</div>'}</div>
  <div class="row" style="margin-top:10px"><button id="utr" class="up">⬆ Tải danh sách trainer (.xlsx)</button><button id="uexp" class="pri">⬇ Xuất danh sách (.xlsx)</button><button id="impNo">Đóng</button></div>`;
  box.scrollTop=st;
  const msg=e=>toast("Lỗi: "+(e.message||e),3500),again=(k,c)=>usersUI(k,c);
  $("#imb").querySelectorAll("[data-sp]").forEach(sp=>scopeCascade(sp));
  const filt=()=>{const q=U.q.trim().toLowerCase();document.querySelectorAll("#ulist .ur").forEach(r=>{r.hidden=!((!q||r.dataset.s.includes(q))&&(!U.nos||r.dataset.nos==="1"))})};filt();
  const upCount=()=>{const c=parseCodes($("#ncodes").value),ex=new Set(P.map(p=>p.username)),n=c.filter(x=>!ex.has(x)).length;$("#ncount").textContent=c.length?(n+" mã mới"+(c.length-n?" · "+(c.length-n)+" đã tồn tại":"")):"";$("#nadd").textContent=n?"＋ Tạo "+n+" tài khoản":"＋ Tạo tài khoản";["#nname","#npos","#ndept"].forEach(s=>{$(s).disabled=c.length>1});$("#nname").placeholder=c.length>1?"Tên tự lấy theo công nhân":"Tên"};upCount();
  const addScope=async(uid,v)=>{const{error}=await sb.from("user_scopes").insert({user_id:uid,...v});if(error&&!/duplicate|unique/i.test(error.message))throw error};
  const others=()=>ids.filter(id=>id!==ME.id);
  const dt=$("#imb").querySelector("details.scl");if(dt)dt.ontoggle=()=>{U.scOpen=dt.open};
  $("#imb").querySelectorAll("details.scn").forEach(d=>d.ontoggle=()=>{d.open?U.exp.add(d.dataset.ex):U.exp.delete(d.dataset.ex)});
  $("#ncodes").onkeydown=e=>{if(e.key==="Enter"){e.preventDefault();$("#nadd").click()}};
  $("#imb").oninput=e=>{const t=e.target;
    if(t.dataset.un&&U.draft[t.dataset.un]){U.draft[t.dataset.un].name=t.value}else if(t.dataset.up&&U.draft[t.dataset.up]){U.draft[t.dataset.up].pos=t.value}else if(t.dataset.ud&&U.draft[t.dataset.ud]){U.draft[t.dataset.ud].dept=t.value}else if(t.dataset.uu&&U.draft[t.dataset.uu]){U.draft[t.dataset.uu].username=t.value}else if(t.id==="nname"){U.name=t.value}else if(t.id==="npos"){U.pos=t.value}else if(t.id==="ndept"){U.dept=t.value}else if(t.id==="ncodes"){U.codes=t.value;upCount()}else if(t.id==="usq"){U.q=t.value;filt()}};
  $("#imb").onchange=async e=>{const t=e.target;
    if(t.matches("[data-spf],[data-spu]")){const sp=t.closest("[data-sp]");if(t.matches("[data-spf]"))sp.querySelector("[data-spu]").value="";scopeCascade(sp);return}
    if(t.dataset.nsel){const k=t.dataset.nsel,uid=t.dataset.for;
      if(uid){const dd=U.draft[uid];if(dd)scToggle(dd.sel,k,t.checked);again(true,true);return} // chỉ sửa bản nháp, bấm Lưu mới ghi
      scToggle(U.newSel,k,t.checked);
      document.querySelectorAll("details.scl input[data-nsel]:not([data-for])").forEach(c=>{c.checked=scEff(U.newSel,c.dataset.nsel)});
      $("#nsum").textContent=selText(U.newSel);return}    if(t.id==="nrole"){U.role=t.value;return}
    if(t.dataset.un||t.dataset.uu||t.dataset.up||t.dataset.ud)return;
    if(t.dataset.ur){const dd=U.draft[t.dataset.ur];if(dd){dd.role=t.value;again(true,true)}return}
    if(t.dataset.usel){t.checked?U.sel.add(t.dataset.usel):U.sel.delete(t.dataset.usel);again(true,true);return}
    if(t.id==="usall"){document.querySelectorAll("#ulist .ur:not([hidden]) [data-usel]:not(:disabled)").forEach(c=>{t.checked?U.sel.add(c.dataset.usel):U.sel.delete(c.dataset.usel)});again(true);return}
    try{if(t.dataset.ur){if(t.dataset.ur===ME.id&&t.value!=="admin"){toast("Không tự hạ quyền của chính mình");again(true);return}
        const{error}=await sb.from("profiles").update({role:t.value}).eq("user_id",t.dataset.ur);if(error)throw error;again(true)}
      else if(t.id==="ubrole"&&t.value){const L=others();if(!L.length)return;const{error}=await sb.from("profiles").update({role:t.value}).in("user_id",L);if(error)throw error;toast("Đã đổi vai trò cho "+L.length+" người");again(true)}}catch(er){msg(er);again(true)}};
  $("#imb").onclick=async e=>{
    const T=e.target;
    if(T.id==="impNo"){$("#imd").classList.remove("show");return}
    if(T.id==="uexp"){expPick(P,S);return}
    if(T.id==="utr"){$("#ftr").click();return}
    if(T.id==="unos"){U.nos=!U.nos;T.classList.toggle("on",U.nos);filt();return}
    if(T.id==="nadd"){const codes=parseCodes($("#ncodes").value),pw=DEFPW,nscopes=selToScopes(U.newSel);
      if(!codes.length){toast("Dán ít nhất một mã nhân viên");return}if(pw.length<6){toast("Mật khẩu tối thiểu 6 ký tự");return}
      if($("#nrole").value!=="admin"&&!nscopes.length&&!confirm("Chưa chọn xưởng/chuyền nào — tài khoản sẽ chưa thấy dữ liệu. Vẫn tạo?"))return;
      const ex=new Set(P.map(p=>p.username)),todo=codes.filter(c=>!ex.has(c)),fails=[];let ok=0;
      if(!todo.length){toast("Tất cả mã này đã có tài khoản");return}
      T.disabled=true;
      for(let i=0;i<todo.length;i++){const c=todo[i];T.textContent="Đang tạo "+(i+1)+"/"+todo.length+"…";
        const wk=Object.values(allW).find(w=>String(w.empNo).trim().toLowerCase()===c); // tên hiển thị lấy từ công nhân cùng mã NV
        try{await callAdmin({action:"create",username:c,password:pw,display_name:(codes.length===1&&U.name.trim()&&composeName(U.name,U.pos,U.dept))||(wk&&wk.name)||c,role:$("#nrole").value,scopes:nscopes});credsLog[c]=pw;ok++}catch(er){fails.push(c+": "+(er.message||er))}}
      U.codes=fails.length?todo.filter(c=>fails.some(f=>f.startsWith(c+":"))).join(", "):"";if(!fails.length){U.name="";U.pos="";U.dept=""}if(!fails.length)U.newSel=new Set();U.err=fails.length?"Không tạo được "+fails.length+" tài khoản:\n"+fails.slice(0,8).join("\n"):"";
      toast("Đã tạo "+ok+" tài khoản"+(fails.length?" · lỗi "+fails.length:"")+(ok?" — nhớ bấm Xuất danh sách để lưu mật khẩu":""),5000);again(true);return}
    const sv=T.closest("[data-usave]");if(sv){const id=sv.dataset.uopen,p=P.find(x=>x.user_id===id),d=U.draft[id];if(!p||!d)return;
      const nmOld=p.display_name&&p.display_name!==p.username?p.display_name:"",nu=cleanUser(d.username),body={action:"update",user_id:id};let ch=false;
      if(!nu){toast("Mã nhân viên không hợp lệ");return}
      if(id===ME.id&&d.role!=="admin"&&p.role==="admin"){toast("Không tự hạ quyền của chính mình");return}
      if(nu!==p.username){if(!confirm("Đổi mã nhân viên "+p.username+" → "+nu+"?\nNgười này sẽ đăng nhập bằng mã mới (mật khẩu giữ nguyên)."))return;body.username=nu;ch=true}
      const nmNew=composeName(d.name,d.pos,d.dept);if(nmNew!==nmOld){body.display_name=nmNew;ch=true}
      sv.disabled=true;
      try{if(ch)await callAdmin(body);
        if(body.display_name&&nmOld&&body.display_name!==nmOld){let nn=0;for(const w of Object.values(allW)){if(w.trainer!==nmOld&&w.sup!==nmOld)continue;const o={...w};delete o.id;if(w.trainer===nmOld)o.trainer=body.display_name;if(w.sup===nmOld)o.sup=body.display_name;
            try{await db.collection("workers").doc(w.id).set(o);allW[w.id]={id:w.id,...o};nn++}catch(_){}}
          if(nn){applyScope();render();toast("Đã đổi tên "+nn+" công nhân (Sup/Trainer) theo tên mới",3500)}}
        if(d.role!==p.role){const{error}=await sb.from("profiles").update({role:d.role}).eq("user_id",id);if(error)throw error}
        if(d.role!=="admin"){const want=selToScopes(d.sel),key=s=>(s.factory||"")+"|"+(s.unit||"")+"|"+(s.group_name||""),have=scp(id),wk=new Set(want.map(key)),hk=new Set(have.map(key));
          const del=have.filter(s=>!wk.has(key(s))).map(s=>s.id);
          if(del.length){const{error}=await sb.from("user_scopes").delete().in("id",del);if(error)throw error}
          for(const s of want)if(!hk.has(key(s)))await addScope(id,s.factory?{factory:s.factory}:{unit:s.unit,group_name:s.group_name||null})}
        U.open.delete(id);delete U.draft[id];toast("Đã lưu");again(true)}catch(er){sv.disabled=false;msg(er)}return}
    const hd=T.closest(".urh"),op=T.closest("[data-uopen]")||(hd&&!T.closest("input,select")?{dataset:{uopen:hd.parentElement.dataset.uid}}:null);
    if(op){const id=op.dataset.uopen;if(U.open.has(id)){U.open.delete(id);delete U.draft[id]}else U.open.add(id);again(true,true);return}
    const rm=T.closest("[data-rm]");if(rm){const k=rm.dataset.rm;
      try{const{error}=await sb.from("user_scopes").delete().eq("id",+k.slice(1));if(error)throw error;again(true)}catch(er){msg(er)}return}
    const ad=T.closest("[data-spadd]");if(ad){const sp=ad.closest("[data-sp]"),v=scopeVal(sp);if(!v){toast("Chọn nhà máy trước");return}
      try{if(ad.dataset.spadd==="bulk"){const L=ids.filter(id=>(P.find(p=>p.user_id===id)||{}).role!=="admin");for(const id of L)await addScope(id,v);toast("Đã giao phạm vi cho "+L.length+" người")}
        else await addScope(ad.dataset.spadd,v);again(true)}catch(er){msg(er)}return}
    const b=T.closest("[data-ub]");if(b){const k=b.dataset.ub,L=others();
      try{if(k==="clear"){U.sel.clear();again(true);return}
        if(!L.length)return;
        if(k==="pw"){const np=prompt("Mật khẩu mới cho "+L.length+" người:",DEFPW);if(!np)return;if(np.length<6){toast("Mật khẩu quá ngắn");return}
          for(let i=0;i<L.length;i++){b.textContent="Đang đặt "+(i+1)+"/"+L.length+"…";await callAdmin({action:"reset_password",user_id:L[i],password:np});credsLog[(P.find(x=>x.user_id===L[i])||{}).username]=np}
          toast("Đã đặt lại mật khẩu cho "+L.length+" người");again(true)}
        else{const{error}=await sb.from("profiles").update({active:k==="unlock"}).in("user_id",L);if(error)throw error;toast((k==="unlock"?"Đã mở khóa ":"Đã khóa ")+L.length+" người");again(true)}}catch(er){msg(er);again(true)}return}
    if(T.id==="udelsel"){const L=others(),names=L.map(id=>(P.find(p=>p.user_id===id)||{}).username).filter(Boolean);
      if(!L.length){toast("Chưa chọn tài khoản nào (không thể xóa chính mình)");return}
      if(!confirm("Xóa "+L.length+" tài khoản?\n"+names.slice(0,15).join(", ")+(names.length>15?"…":"")+"\n\nKhông thể hoàn tác."))return;
      T.disabled=true;let ok=0;const bad=[];
      L.forEach(id=>{const r=document.querySelector('#ulist .ur[data-uid="'+id+'"]');if(r)r.style.opacity=".35"});
      for(let i=0;i<L.length;i++){T.textContent="Đang xóa "+(i+1)+"/"+L.length+"…";
        try{await callAdmin({action:"delete",user_id:L[i]});ok++;U.sel.delete(L[i]);U.open.delete(L[i])}catch(er){bad.push((P.find(p=>p.user_id===L[i])||{}).username+": "+(er.message||er))}}
      toast("Đã xóa "+ok+" tài khoản"+(bad.length?" · lỗi "+bad.length+": "+bad.slice(0,3).join("; "):""),5000);again(true);return}
    const pw=T.closest("[data-upw]");if(pw){const np=prompt("Mật khẩu mới (≥ 6 ký tự):",DEFPW);if(!np)return;if(np.length<6){toast("Mật khẩu quá ngắn");return}try{await callAdmin({action:"reset_password",user_id:pw.dataset.upw,password:np});credsLog[(P.find(x=>x.user_id===pw.dataset.upw)||{}).username]=np;toast("Đã đặt lại mật khẩu")}catch(er){msg(er)}return}
    const ac=T.closest("[data-uact]");if(ac){const id=ac.dataset.uact,p=P.find(x=>x.user_id===id);if(id===ME.id){toast("Không tự khóa chính mình");return}
      try{const{error}=await sb.from("profiles").update({active:!p.active}).eq("user_id",id);if(error)throw error;again(true)}catch(er){msg(er)}}};
}
// ---- Tải danh sách trainer (STT | Tên trainer | MSNV | Xưởng phụ trách | Chuyền phụ trách) -> tạo tài khoản + phân quyền hàng loạt
// Chuyền để trống = cả xưởng; nhà máy suy ra từ xưởng (2U01 -> reg2). Cột "Nhà máy" (nếu có) cũng được đọc.
const splitL=v=>String(v??"").split(/[\n,;]+/).map(x=>x.trim()).filter(Boolean);
const splitU=v=>String(v??"").split(/[\s,;]+/).map(x=>x.trim().toUpperCase()).filter(Boolean);
const nzh=x=>norm(x).normalize("NFC");
// "203S01 -> 203S05" (hoặc →, ~, đến) => 203S01, 203S02, ... 203S05
const expandG=s=>{const m=s.match(/^(.*?)(\d+)\s*(?:->|→|~|đến)\s*(.*?)(\d+)$/i);
  if(!m||m[1].trim().toUpperCase()!==m[3].trim().toUpperCase())return [s];
  const a=+m[2],b=+m[4],w=m[2].length;if(a>b||b-a>99)return [s];
  const out=[];for(let i=a;i<=b;i++)out.push(m[1].trim()+String(i).padStart(w,"0"));return out};
async function readTrainers(file){
  const wb=new ExcelJS.Workbook();await wb.xlsx.load(await file.arrayBuffer());
  const byKey=new Map(),probs=[];let found=0;
  wb.eachSheet(ws=>{
    let hr=0,col={};
    for(let r=1;r<=15&&!hr;r++){const c={};ws.getRow(r).eachCell({includeEmpty:false},(cell,n)=>{const h=nzh(cv(cell));
      if(/msnv|mã nv|mã nhân viên|mã số/.test(h))c.code=n;else if(/nhà máy/.test(h))c.fac=n;else if(/chuyền/.test(h))c.grp=n;else if(/xưởng/.test(h))c.unit=n;else if(/vị trí|chức vụ|chức danh/.test(h))c.pos=n;else if(/bộ phận|phòng ban/.test(h))c.dept=n;else if(/tên|trainer|họ/.test(h))c.name=n});
      if(c.code&&c.name){hr=r;col=c}}
    if(!hr)return;found++;
    if(!col.pos||!col.dept)probs.push(PRB("warn",ws.name,hr,"Thiếu cột "+[!col.pos&&"Vị trí",!col.dept&&"Bộ phận"].filter(Boolean).join(" và ")+" — tên tài khoản sẽ chỉ có phần Tên","Dùng file mẫu mới: các cột Tên, Vị trí, Bộ phận (tên tài khoản = Tên - Vị trí - Bộ phận)."));
    const wU=u=>new Set(Object.values(allW).filter(w=>w.unit===u).map(w=>w.group));
    for(let r=hr+1;r<=ws.rowCount;r++){
      const row=ws.getRow(r),g=k=>col[k]?cv(row.getCell(col[k])):null;
      const nm0=g("name")!=null?String(g("name")).trim():"",ps=g("pos")!=null?String(g("pos")).trim():"",dp=g("dept")!=null?String(g("dept")).trim():"",name=nm0?composeName(nm0,ps,dp):"",rawCode=g("code")!=null?String(g("code")).trim():"";
      if(!name&&!rawCode)continue;
      const code=cleanUser(rawCode),key=code||"n:"+name.toLowerCase();
      const e=byKey.get(key)||{code,name,rawCode,scopes:[],warn:[],sheet:ws.name};byKey.set(key,e);
      if(!e.name&&name)e.name=name;
      const add=s=>{if(!e.scopes.some(x=>JSON.stringify(x)===JSON.stringify(s)))e.scopes.push(s)};
      const units=splitU(g("unit")),groups=splitL(g("grp")).flatMap(expandG),fac=splitU(g("fac"));
      if(!units.length&&!fac.length)e.warn.push("Dòng "+r+": không có xưởng/nhà máy phụ trách");
      if(nm0&&((col.pos&&!ps)||(col.dept&&!dp))&&!e.warnPD){e.warnPD=1;e.warn.push("Dòng "+r+": thiếu "+[col.pos&&!ps&&"Vị trí",col.dept&&!dp&&"Bộ phận"].filter(Boolean).join(" và "))}
      fac.forEach(f=>{const m=f.match(/^(?:REG)?(\d)$/);if(m)add({factory:"reg"+m[1]});else e.warn.push("Nhà máy \""+f+"\" không hợp lệ")});
      units.forEach(u=>{
        const mf=u.match(/^REG(\d)$/);if(mf){add({factory:"reg"+mf[1]});return}
        if(!UNIT_RE.test(u)){e.warn.push("Xưởng \""+u+"\" không hợp lệ (cần dạng 2U01)");return}
        if(!groups.length){add({unit:u});return}
        const known=wU(u),gs=units.length>1?groups.filter(x=>known.has(x)):groups;
        (gs.length?gs:groups).forEach(x=>{add({unit:u,group_name:x});if(known.size&&!known.has(x))e.warn.push("Chuyền "+x+" chưa có trong dữ liệu "+u)})});
    }
  });
  if(!found){const r0=[];r0.probs=[PRB("error","","","Không thấy bảng có cột \"Tên\" và \"MSNV\"","Dùng đúng file mẫu: hàng tiêu đề (trong 15 hàng đầu) có các cột Tên, Vị trí, Bộ phận, MSNV, Xưởng phụ trách, Chuyền phụ trách.")];return r0}
  const rows=[...byKey.values()].map((e,i)=>({id:"t"+i,sel:true,open:!e.code,pw:null,role:"editor",done:false,...e}));
  rows.forEach(e=>{if(!e.code)probs.push(PRB("warn",e.sheet,"","Trainer \""+e.name+"\" thiếu MSNV","Điền MSNV trong file, hoặc nhập ở màn hình ✎ Sửa (không có MSNV thì không tạo được tài khoản)"));else if(e.rawCode&&e.rawCode!==e.code)probs.push(PRB("warn",e.sheet,"","MSNV có ký tự không hợp lệ, app đổi thành \""+e.code+"\"","Dùng MSNV chỉ gồm chữ và số",e.rawCode));e.warn.forEach(w=>probs.push(PRB("warn",e.sheet,"",e.name+" ("+(e.code||"?")+"): "+w,fixFor(w))))});
  rows.probs=probs;return rows;
}
let tState=null;
async function trainerUI(keep){
  const T=tState;if(!T||!isAdm)return;
  const box=$("#imb").parentElement,st=keep?box.scrollTop:0;
  if(!T.P){try{const{data,error}=await sb.from("profiles").select("user_id,username");if(error)throw error;T.P=data||[]}catch(e){toast("Lỗi: "+(e.message||e),3500);return}}
  const ex=new Set(T.P.map(p=>p.username)),RL=RLALL;
  const sh=r=>r.scopes.length?scopeLabel({factory:r.scopes[0].factory,unit:r.scopes[0].unit,group:r.scopes[0].group_name}).replace(/^🏭 /,"").replace(/ \(cả (xưởng|nhà máy)\)/,"")+(r.scopes.length>1?" +"+(r.scopes.length-1):""):null;
  const status=r=>r.done?'<span class="badge" style="background:var(--okbg);color:var(--ok)">✓ Xong</span>':!r.code?'<span class="badge" style="background:var(--badbg);color:var(--bad)">Thiếu MSNV</span>':ex.has(r.code)?'<span class="badge" style="background:#fef3c7;color:#78350f">Đã có TK</span>':'<span class="badge" style="background:var(--okbg);color:var(--ok)">Mới</span>';
  const TU=T.U=T.U||{exp:new Set(),scOpen:true,newSel:new Set()};
  const rsel=r=>new Set(r.scopes.map(s=>s.factory?"F|"+s.factory:s.group_name?"G|"+s.unit+"|"+s.group_name:"U|"+s.unit));
  const row=r=>`<div class="ur ${r.done?"off":""}" data-tid="${r.id}"><div class="urh"><input type="checkbox" data-tsel="${r.id}" ${r.sel&&!r.done?"checked":""} ${r.done?"disabled":""}>
    <div class="urn" data-topen="${r.id}"><b>${r.code?esc(r.code):"—"}</b> ${r.name?`<small>${esc(r.name)}</small>`:`<small style="color:var(--mute)">chưa có tên</small>`}</div>
    <span class="urs" data-topen="${r.id}">${sh(r)?esc(sh(r)):'<b style="color:var(--bad)">chưa có phạm vi</b>'}</span>${status(r)}
    ${r.open&&!r.done?`<button type="button" data-tsave="${r.id}" class="ed" style="background:var(--pri);color:#fff;border-color:var(--pri)">💾 Lưu</button><button type="button" data-tcancel="${r.id}" class="ed">Đóng</button>`:`<button type="button" class="ed" data-topen="${r.id}">✎ Sửa</button>`}</div>
    ${r.open&&!r.done?`<div class="urb"><div class="row" style="margin-bottom:6px"><input data-tf="name:${r.id}" value="${esc(r.name)}" placeholder="Tên" style="flex:1 1 140px" autocomplete="off"><input data-tf="code:${r.id}" value="${esc(r.code)}" placeholder="Mã nhân viên" style="flex:1 1 120px" autocapitalize="off" autocomplete="off"></div>
      <div class="row" style="margin-bottom:6px"><select data-tf="role:${r.id}">${Object.entries(roleOpts()).map(([k,v])=>`<option value="${k}" ${k===r.role?"selected":""}>${v}</option>`).join("")}</select><input data-tf="pw:${r.id}" value="${esc(r.pw??T.pw)}" placeholder="Mật khẩu" style="width:130px" autocomplete="off"></div>
      ${scopeChecklist(TU,r.id,rsel(r))}
      ${r.warn.map(w=>`<div class="ls" style="color:#b45309;margin:2px 0">⚠ ${esc(w)}</div>`).join("")}</div>`:""}</div>`;
  const todo=T.rows.filter(r=>r.sel&&!r.done),nNew=todo.filter(r=>r.code&&!ex.has(r.code)).length,nEx=todo.filter(r=>r.code&&ex.has(r.code)).length,nMiss=T.rows.filter(r=>!r.done&&!r.code).length;
  $("#imb").innerHTML=`<h3>⬆ Danh sách trainer <small style="font-weight:400;color:var(--mute)">· ${T.rows.length} người nhận diện từ file</small></h3>
  
  <div class="row" style="margin:6px 0"><span class="ls" style="margin:0">Mật khẩu mặc định:</span><input id="tpw" value="${esc(T.pw)}" style="width:130px"><span class="ls" style="margin:0">${nNew} tài khoản mới · ${nEx} đã có (chỉ bổ sung phạm vi)${nMiss?` · <b style="color:var(--bad)">${nMiss} thiếu MSNV</b>`:""}</span></div>
  ${T.msg?`<div class="sh" style="white-space:pre-line">${esc(T.msg)}</div>`:""}
  ${probHtml(T.probs||[])}<div class="ulist2">${T.rows.map(row).join("")}</div>
  <div class="row" style="margin-top:10px"><button class="pri" id="tgo" ${todo.length?"":"disabled"}>＋ Tạo tài khoản (${todo.filter(r=>r.code).length})</button><button id="tback">← Danh sách người dùng</button><button id="impNo">Đóng</button></div>`;
  box.scrollTop=st;
  $("#imb").querySelectorAll("[data-sp]").forEach(sp=>scopeCascade(sp));
  const find=id=>T.rows.find(r=>r.id===id),again=k=>trainerUI(k);
  const dt=$("#imb").querySelector("details.scl");if(dt)dt.ontoggle=()=>{TU.scOpen=dt.open};
  $("#imb").querySelectorAll("details.scn").forEach(d=>d.ontoggle=()=>{d.open?TU.exp.add(d.dataset.ex):TU.exp.delete(d.dataset.ex)});
  $("#imb").oninput=e=>{const t=e.target;
    if(t.id==="tpw"){T.pw=t.value;return}
    if(t.dataset.tf){const[k,id]=t.dataset.tf.split(":"),r=find(id);if(!r)return;
      if(k==="code"){r.code=cleanUser(t.value)}else if(k==="name")r.name=t.value;else if(k==="pw")r.pw=t.value}};
  $("#imb").onchange=e=>{const t=e.target;
    if(t.dataset.nsel&&t.dataset.for){const r=find(t.dataset.for);if(r){const sel=rsel(r);scToggle(sel,t.dataset.nsel,t.checked);r.scopes=selToScopes(sel);again(true)}return}
    if(t.matches("[data-spf],[data-spu]")){const sp=t.closest("[data-sp]");if(t.matches("[data-spf]"))sp.querySelector("[data-spu]").value="";scopeCascade(sp);return}
    if(t.dataset.tsel){const r=find(t.dataset.tsel);if(r){r.sel=t.checked;again(true)}return}
    if(t.dataset.tf){const[k,id]=t.dataset.tf.split(":"),r=find(id);if(!r)return;if(k==="role")r.role=t.value;if(k==="code")again(true)}};
  $("#imb").onclick=async e=>{const Tg=e.target;
    if(Tg.id==="impNo"){$("#imd").classList.remove("show");return}
    if(Tg.id==="tback"){tState=null;usersUI();return}
    const sv=Tg.closest("[data-tsave]");if(sv){const r=find(sv.dataset.tsave);if(r){r.open=false;delete r.snap;again(true)}return}
    const cn=Tg.closest("[data-tcancel]");if(cn){const r=find(cn.dataset.tcancel);if(r){if(r.snap)Object.assign(r,JSON.parse(r.snap));r.open=false;delete r.snap;again(true)}return}
    const op=Tg.closest("[data-topen]");if(op){const r=find(op.dataset.topen);if(r){if(r.open){r.open=false;delete r.snap}else{r.open=true;r.snap=JSON.stringify({code:r.code,name:r.name,pw:r.pw??null,role:r.role,scopes:r.scopes})}again(true)}return}
    const rm=Tg.closest("[data-trm]");if(rm){const[id,i]=rm.dataset.trm.split("|"),r=find(id);if(r){r.scopes.splice(+i,1);again(true)}return}
    const ad=Tg.closest("[data-spadd]");if(ad&&ad.dataset.spadd.startsWith("t:")){const r=find(ad.dataset.spadd.slice(2)),v=scopeVal(ad.closest("[data-sp]"));if(!v){toast("Chọn nhà máy trước");return}
      if(r&&!r.scopes.some(s=>JSON.stringify(s)===JSON.stringify(v)))r.scopes.push(v);again(true);return}
    if(Tg.id==="tgo"){const L=todo.filter(r=>r.code),bad=[];let made=0,upd=0;
      if(T.pw.length<6&&L.some(r=>!ex.has(r.code)&&(r.pw??T.pw).length<6)){toast("Mật khẩu tối thiểu 6 ký tự");return}
      Tg.disabled=true;
      for(let i=0;i<L.length;i++){const r=L[i],pw=r.pw??T.pw;Tg.textContent="Đang xử lý "+(i+1)+"/"+L.length+"…";
        try{
          if(ex.has(r.code)){ // đã có tài khoản: chỉ bổ sung phạm vi còn thiếu
            const uid=(T.P.find(p=>p.username===r.code)||{}).user_id;
            for(const s of r.scopes){const{error}=await sb.from("user_scopes").insert({user_id:uid,factory:s.factory||null,unit:s.unit||null,group_name:s.group_name||null});if(error&&!/duplicate|unique/i.test(error.message))throw error}
            upd++}
          else{await callAdmin({action:"create",username:r.code,password:pw,display_name:r.name||r.code,role:r.role,scopes:r.scopes.map(s=>({factory:s.factory,unit:s.unit,group_name:s.group_name}))});credsLog[r.code]=pw;ex.add(r.code);T.P.push({username:r.code,user_id:null});made++}
          r.done=true}catch(er){bad.push(r.code+": "+(er.message||er))}}
      T.msg="Đã tạo "+made+" tài khoản mới"+(upd?", bổ sung phạm vi cho "+upd+" tài khoản có sẵn":"")+(bad.length?"\nLỗi "+bad.length+":\n"+bad.slice(0,6).join("\n"):"")+(made?"\nNhớ vào Danh sách người dùng → Xuất danh sách (.xlsx) để lưu mật khẩu.":"");
      toast(T.msg.split("\n")[0],4000);T.P=null;again(true)}};
}
$("#ftr").onchange=async e=>{const f=e.target.files[0];e.target.value="";if(!f)return;
  toast("Đang đọc file…");
  const pre=basicFileCheck(f);if(pre.length){showProblems("Không đọc được file",pre);return}
  try{const rows=await readTrainers(f);if(!rows.length){showProblems("Không tải được file",rows.probs&&rows.probs.length?rows.probs:[PRB("error","","","File không có trainer nào","Kiểm tra file có dòng dữ liệu dưới hàng tiêu đề")]);return}tState={rows,pw:DEFPW,P:null,msg:"",probs:rows.probs||[]};$("#imd").classList.add("show");await trainerUI()}catch(er){showProblems("Không đọc được file",[friendlyErr(er)])}};
/*IMPORT*/
// ---- import from Excel (same layout as the template)
const norm=t=>String(t??"").toLowerCase().replace(/\s+/g," ").trim();
function cv(c){let v=c&&c.value;if(v&&typeof v==="object"&&!(v instanceof Date)){if("result" in v)v=v.result;else if(v.richText)v=v.richText.map(x=>x.text).join("");else if("text" in v)v=v.text;else v=null}if(typeof v==="string")v=v.trim();return v===""||v===undefined?null:v}
const MON={jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,oct:10,nov:11,dec:12};
const isoD=v=>{
  if(v instanceof Date&&!isNaN(v))return v.toISOString().slice(0,10);
  if(typeof v==="number"&&v>40000&&v<80000)return new Date(Math.round((v-25569)*864e5)).toISOString().slice(0,10);
  if(typeof v==="string"){const y=+date.slice(0,4),p=n=>String(n).padStart(2,"0");
    let m=v.match(/^(\d{1,2})[-\/ ]([A-Za-z]{3})[a-z]*(?:[-\/ ,]+(\d{2,4}))?$/);if(m&&MON[m[2].toLowerCase()]){const yy=m[3]?(+m[3]<100?2000+ +m[3]:+m[3]):y;return yy+"-"+p(MON[m[2].toLowerCase()])+"-"+p(m[1])}
    m=v.match(/^(\d{1,2})[\/.-](\d{1,2})(?:[\/.-](\d{2,4}))?$/);if(m){const yy=m[3]?(+m[3]<100?2000+ +m[3]:+m[3]):y;return yy+"-"+p(m[2])+"-"+p(m[1])}}
  return null};
function isGrey(c){const f=c&&c.fill;if(!f||f.type!=="pattern"||f.pattern!=="solid")return false;const g=f.fgColor||{};
  if(g.argb){const h=String(g.argb).slice(-6),r=parseInt(h.slice(0,2),16),gg=parseInt(h.slice(2,4),16),b=parseInt(h.slice(4,6),16);return Math.max(r,gg,b)-Math.min(r,gg,b)<=14&&r>=0x70&&r<=0xE8}
  if(g.theme!=null){const t=g.tint||0;return (g.theme===0&&t<=-0.04)||(g.theme===1&&t>=0.2)}
  if(g.indexed!=null)return [22,23,55].includes(g.indexed);return false}
// ---- Kiểm tra lỗi file Excel khi tải lên: mỗi vấn đề có vị trí (sheet/dòng) + cách sửa. "error" = phần đó không tải được; "warn" = vẫn tải được nhưng nên kiểm tra
const PRB=(level,sheet,row,msg,fix,val)=>({level,sheet:sheet||"",row:row||"",val:val==null?"":String(val),msg,fix});
let lastProb=[];
function basicFileCheck(file){const p=[],n=String(file.name||"");
  if(!/\.xlsx$/i.test(n))p.push(PRB("error","","","File \""+n+"\" không phải định dạng .xlsx","Mở file bằng Excel → File → Lưu thành (Save As) → chọn \"Excel Workbook (*.xlsx)\" rồi tải lại. File .xls, .csv, .numbers không dùng được."));
  else if(!file.size)p.push(PRB("error","","","File rỗng (0 KB)","Chọn lại file; có thể file chưa tải xong hoặc chưa được lưu."));
  return p}
function friendlyErr(e){const m=String(e&&e.message||e);
  if(/central directory|zip|corrupt|end of data|can.t find end|invalid signature/i.test(m))return PRB("error","","","File không đọc được: có thể bị hỏng hoặc không phải file .xlsx thật (đổi đuôi .xls/.csv thành .xlsx không có tác dụng)","Mở file bằng Excel rồi Lưu thành .xlsx mới và tải lại.");
  if(/password|encrypt/i.test(m))return PRB("error","","","File đang đặt mật khẩu","Mở file bằng Excel, bỏ mật khẩu (File → Info → Protect Workbook), lưu lại rồi tải lại.");
  return PRB("error","","","Không đọc được file ("+m+")","Mở file bằng Excel, Lưu thành bản mới (.xlsx) rồi tải lại. Nếu vẫn lỗi, gửi file cho người quản trị.")}
function fixFor(w){w=String(w);
  if(/không có xưởng/i.test(w))return "Điền xưởng phụ trách (dạng 2U01) trong file, hoặc tick phạm vi ở màn hình ✎ Sửa.";
  if(/Xưởng .* không hợp lệ/i.test(w))return "Ghi xưởng dạng 2U01 (chữ số, chữ U, hai chữ số).";
  if(/Chuyền .* chưa có/i.test(w))return "Ghi đúng tên chuyền như trong file công nhân (vd 201S17+18) hoặc tick ở màn hình ✎ Sửa.";
  if(/Nhà máy/i.test(w))return "Ghi nhà máy dạng reg2 hoặc chỉ số 2.";
  return "Kiểm tra lại dòng này trong file."}
// các cảnh báo của bước so khớp (mã trùng, tên khác…) cũng đưa vào danh sách lỗi tải về
const warnToProb=m=>{m=String(m);const code=(m.match(/Mã (\w+)/)||[])[1]||"";
  const fix=/xuất hiện \d+ lần/.test(m)?"Mỗi mã nhân viên chỉ nên có một dòng. Xóa dòng trùng, hoặc sửa mã/xưởng cho đúng người rồi tải lại (hoặc tick \"đã kiểm tra\" nếu đúng là một người).":/đang có \d+ công nhân trùng mã/.test(m)?"Trong app đang có nhiều công nhân cùng mã. Xóa hoặc sửa mã công nhân trùng trước, rồi tải lại.":/tên trong app là/.test(m)?"Nếu là cùng một người (chỉ sửa tên) thì tick \"đã kiểm tra\" để áp dụng. Nếu là người khác thì sửa mã nhân viên trong file.":"Kiểm tra lại mã nhân viên này trong file.";
  return PRB("warn","","",m,fix,code)};
function probHtml(list,extra){list=list||[];lastProb=[...list,...(extra||[])];if(!lastProb.length)return"";
  const E=list.filter(x=>x.level==="error"),W=list.filter(x=>x.level!=="error");
  const li=x=>`<div class="ls" style="color:inherit;margin:4px 0">• ${x.sheet?`<b>${esc(x.sheet)}</b>`:""}${x.row?` · dòng ${x.row}`:""}${x.sheet||x.row?": ":""}${esc(x.msg)}${x.val?` <code>${esc(x.val)}</code>`:""}<br><span style="color:var(--ok)">→ Cách sửa: ${esc(x.fix)}</span></div>`;
  const cap=a=>a.slice(0,30).map(li).join("")+(a.length>30?`<div class="ls" style="color:inherit">… và ${a.length-30} mục khác (bấm "Tải danh sách lỗi" để xem đủ)</div>`:"");
  return (E.length?`<div class="sh" style="border-color:#dc2626;background:var(--badbg);color:var(--bad)"><b>⛔ ${E.length} lỗi — phần này KHÔNG được tải lên, cần sửa file</b>${cap(E)}</div>`:"")+
    (W.length?`<div class="sh" style="border-color:#f59e0b;background:#fef3c7;color:#78350f"><b>⚠ ${W.length} cảnh báo — vẫn tải được, nên kiểm tra</b>${cap(W)}</div>`:"")+
    `<div class="row"><button type="button" data-probdl="1">⬇ Tải danh sách lỗi (.xlsx)</button></div>`}
function showProblems(title,list){$("#imb").innerHTML=`<h3>${title}</h3>`+probHtml(list)+`<div class="row" style="margin-top:10px"><button class="pri" id="impNo">Đóng</button></div>`;$("#imd").classList.add("show")}
async function exportProblems(){
  const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet("Lỗi file");
  ws.addRow(["Mức","Sheet","Dòng","Giá trị","Vấn đề","Cách sửa"]).eachCell(c=>{c.font={bold:true,name:"Arial"};c.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFDCE6F1"}};c.border=BD});
  lastProb.forEach(x=>{const r=ws.addRow([x.level==="error"?"Lỗi":"Cảnh báo",x.sheet,x.row,x.val,x.msg,x.fix]);r.eachCell(c=>{c.font={name:"Arial"};c.border=BD;c.alignment={wrapText:true,vertical:"top"}})});
  [10,16,8,18,60,70].forEach((w,i)=>ws.getColumn(i+1).width=w);ws.views=[{state:"frozen",ySplit:1}];
  const buf=await wb.xlsx.writeBuffer();
  await downloads.save({filename:todayStr().split("-").reverse().join("-")+" Danh sách lỗi file.xlsx",data:new Blob([buf],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"})});
}
document.addEventListener("click",e=>{if(e.target.closest("[data-probdl]"))exportProblems().catch(er=>toast("Lỗi: "+(er.message||er)))});
function parseSheet(ws,nameMap){
  let hr=0,cols={};
  for(let r=1;r<=12&&!hr;r++){ws.getRow(r).eachCell({includeEmpty:false},(c,n)=>{if(norm(cv(c))==="emp. no.")hr=r})}
  if(!hr)return null;
  const hdr=ws.getRow(hr),sub=ws.getRow(hr+1),maxC=Math.max(ws.columnCount,60);
  for(let c=1;c<=maxC;c++){const h=norm(cv(hdr.getCell(c)));
    if(h==="unit")cols.unit=c;else if(h==="emp. no.")cols.empNo=c;else if(h==="emp.name")cols.name=c;else if(h==="emp. group")cols.group=c;else if(h==="opt")cols.opt=c;else if(h==="style")cols.style=c;else if(h==="scp")cols.scp=c;
    const sh=norm(cv(sub.getCell(c)));if(sh==="sup")cols.sup=c;if(sh==="trainer")cols.trainer=c}
  // day blocks
  const blocks=[];
  for(let c=1;c<=maxC;c++){if(!["tt","số điểm dừng"].includes(norm(cv(sub.getCell(c)))))continue;
    let d=isoD(cv(hdr.getCell(c)));if(!d)for(let k=c-1;k>=1&&!d;k--)d=isoD(cv(hdr.getCell(k)));
    if(!d)continue;const b={d,tt:c};
    for(let k=c;k<c+5;k++){const sh=norm(cv(sub.getCell(k)));if(k>c&&(sh==="tt"||sh==="số điểm dừng"))break;if(sh==="chất lượng")b.cl=k;else if(sh==="%eff")b.eff=k;else if(sh==="kết quả")b.kq=k;else if(sh==="chú thích"||sh==="ghi chú")b.note=k}
    blocks.push(b)}
  // cột %Eff đứng riêng (không có TT/Chất lượng…): mỗi cột là một ngày, ngày ghi ở hàng tiêu đề phía trên
  for(let c=1;c<=maxC;c++){if(norm(cv(sub.getCell(c)))!=="%eff"||blocks.some(b=>b.eff===c))continue;
    let d=isoD(cv(hdr.getCell(c)));if(!d)for(let k=c-1;k>=1&&!d;k--)d=isoD(cv(hdr.getCell(k)));
    if(d)blocks.push({d,eff:c})}
  const sn=String(ws.name).replace(/\s+/g,"").toUpperCase(),fromName=UNIT_RE.test(sn)?sn:null,workers=[],records=[],probs=[],sheet=String(ws.name),seenN=new Set();let invalid=0;
  if(!cols.unit&&!fromName)probs.push(PRB("error",sheet,hr,"Không có cột \"Unit\" và tên sheet cũng không phải mã xưởng (như 2U01)","Thêm cột Unit (ghi 2U01, 2U02…) ở hàng tiêu đề, hoặc đổi tên sheet thành mã xưởng."));
  if(!cols.name)probs.push(PRB("warn",sheet,hr,"Không có cột \"Emp.Name\" — tên công nhân sẽ dùng mã nhân viên","Thêm cột Emp.Name."));if(!cols.group)probs.push(PRB("warn",sheet,hr,"Không có cột \"Emp. Group\" — công nhân sẽ không có chuyền","Thêm cột Emp. Group (tên chuyền)."));
  for(let r=hr+2;r<=ws.rowCount;r++){
    const row=ws.getRow(r),emp=cv(row.getCell(cols.empNo));if(emp==null)continue;
    const empNo=String(typeof emp==="number"?emp:emp).trim();if(/^(total|sum)$/i.test(empNo))continue;if(!/^\w+$/.test(empNo)){probs.push(PRB("warn",sheet,r,"Mã nhân viên có ký tự không hợp lệ — dòng này bị bỏ qua","Mã chỉ gồm chữ và số, không có khoảng trắng hoặc dấu. Sửa ô Emp. No.",empNo));continue}
    const g=k=>cols[k]?cv(row.getCell(cols[k])):null;
    let nm=g("name");if(!nm&&nameMap)nm=nameMap[empNo]||null;
    const w={unit:fromName||String(g("unit")||"").replace(/\s+/g,"").toUpperCase(),empNo,name:nm?String(nm):null,group:g("group")?String(g("group")):null,opt:g("opt")?String(g("opt")):null,style:g("style")?String(g("style")):null,scp:g("scp")!=null?String(g("scp")):null,sup:g("sup")?String(g("sup")):null,trainer:g("trainer")?String(g("trainer")):null};
    if(/^total$/i.test(w.unit)||/^sum$/i.test(w.unit))continue;if(!w.unit){probs.push(PRB("warn",sheet,r,"Thiếu Unit — dòng này bị bỏ qua","Điền Unit (dạng 2U01) cho công nhân "+(w.name||empNo),empNo));continue}
    if(!UNIT_RE.test(w.unit)){invalid++;probs.push(PRB("warn",sheet,r,"Unit không đúng dạng — dòng này bị bỏ qua","Sửa thành dạng 2U01 (chữ số, chữ U, hai chữ số).",w.unit));continue}
    w.moved=!!((cols.name&&isGrey(row.getCell(cols.name)))||isGrey(row.getCell(cols.empNo)));if(cols.name&&!w.name)probs.push(PRB("warn",sheet,r,"Thiếu tên công nhân (dùng mã NV làm tên)","Điền ô Emp.Name",empNo));if(cols.group&&!w.group)probs.push(PRB("warn",sheet,r,"Thiếu chuyền","Điền ô Emp. Group",empNo));workers.push(w);if(NAMES.length)["sup","trainer"].forEach(k=>{const v=w[k];if(v&&!NAMES.includes(v)&&!seenN.has(k+v)){seenN.add(k+v);probs.push(PRB("warn",sheet,r,(k==="sup"?"Sup":"Trainer")+" \""+v+"\" không khớp tên tài khoản nào","Chọn đúng tên tài khoản (hoặc đổi tên tài khoản trong Người dùng). Vẫn tải được nhưng tên sẽ không đồng bộ.",v))}});
    blocks.forEach(b=>{
      const rec={date:b.d,unit:w.unit,empNo};let any=false;
      let tt=b.tt?cv(row.getCell(b.tt)):null;if(typeof tt==="string"){const m=tt.match(/^\s*(?:[^:\d|\/]*:\s*)?(\d+(?:[.,]\d+)?|–|-)\s*[|\/]\s*(?:[^:\d|\/]*:\s*)?(\d+(?:[.,]\d+)?|–|-)\s*$/);if(m){const f=x=>/^\d/.test(x)?parseFloat(x.replace(",",".")):null;rec.tt=f(m[1]);rec.tt2=f(m[2]);if(rec.tt!=null||rec.tt2!=null)any=true;tt=null}}
      if(tt!=null){rec.tt=typeof tt==="string"&&!isNaN(parseFloat(tt.replace(",",".")))?parseFloat(tt.replace(",",".")):tt;if(rec.tt==="V"||rec.tt==="v")rec.tt=null;if(rec.tt!=null)any=true}
      if(b.cl){const cl=cv(row.getCell(b.cl));if(cl!=null){const m=String(cl).match(/^(\d+(?:[.,]\d+)?)\s*\/\s*\d+/),n=m?parseFloat(m[1].replace(",",".")):(typeof cl==="number"?cl:NaN);if(!isNaN(n)){rec.cl=Math.min(5,Math.max(0,Math.round(n)));any=true}}}
      if(b.eff&&!w.moved&&isGrey(row.getCell(b.eff))&&cv(row.getCell(b.eff))==null&&!rec.note){rec.note="Vắng";any=true}
      if(b.eff){let e=cv(row.getCell(b.eff));if(e!=null){if(typeof e==="string"){const n=parseFloat(e.replace(",",".").replace("%",""));if(isNaN(n)){const t=String(e).trim();if(/(^|\s)(vang|nghi|absent)/.test(stripN(t))){rec.eff=t;any=true}else{rec.note=t;rec.clearEff=true;any=true}e=null}else e=(e.includes("%")||n>2?n/100:n)}else if(typeof e==="number"&&e>2)e=e/100;if(e!=null){rec.eff=e;any=true}}}
      if(b.kq){const k=cv(row.getCell(b.kq));if(k!=null){const u=String(k).trim().toUpperCase();if(u==="V"||u==="X"){rec.kq=u;any=true}}}
      if(b.note){const n=cv(row.getCell(b.note));if(n!=null){const t=String(n);rec.note=rec.note&&rec.note!==t?rec.note+" · "+t:t;any=true}}
      if(any)records.push(rec)});
  }
  return{name:ws.name,workers,records,blocks:blocks.length,invalid,probs};
}
let impData=null;
// ===== Trùng mã công nhân =====
// Kiểm tra file trước khi tải lên: trùng mã trong file, hoặc mã đã có trong app mà là người khác / app đang có nhiều người cùng mã
function dupCheck(sheets,sel){
  const F={};sheets.forEach((sh,i)=>{if(sel&&!sel[i])return;sh.workers.forEach(w=>{const k=String(w.empNo).trim();(F[k]=F[k]||[]).push({name:w.name||"",unit:w.unit,group:w.group||""})})});
  const A={};Object.values(allW).forEach(x=>{const k=String(x.empNo).trim();(A[k]=A[k]||[]).push({name:x.name||"",unit:x.unit,group:x.group||""})});
  const out=[];
  Object.keys(F).forEach(k=>{const f=F[k],a=A[k]||[];
    if(f.length>1)out.push({k,L:f});
    else if(a.length>1)out.push({k,L:a});
    else if(a.length===1&&f[0].name&&a[0].name&&stripN(f[0].name)!==stripN(a[0].name))out.push({k,L:[a[0],f[0]]})});
  return out}
function showDupBlock(D){
  const who=w=>esc(w.name||"(chưa có tên)")+" ("+esc(w.unit)+(w.group?" › "+esc(w.group):"")+")";
  $("#imb").innerHTML=`<h3 style="color:var(--bad)">⛔ Trùng mã công nhân</h3>
  <div class="ls" style="max-height:60vh;overflow:auto">${D.slice(0,100).map(d=>`<div style="margin:6px 0">Mã <b>${esc(d.k)}</b>: ${d.L.map(who).join(" — ")}</div>`).join("")}${D.length>100?`<div>… và ${D.length-100} mã khác</div>`:""}</div>
  <div class="ls" style="margin-top:8px">Sửa file rồi tải lại.</div>
  <div class="row" style="margin-top:10px"><button class="pri" id="dupx">Đóng</button></div>`;
  $("#imb").onchange=null;$("#imb").oninput=null;
  $("#imb").onclick=e=>{if(e.target.id==="dupx")$("#imd").classList.remove("show")};
  $("#imd").classList.add("show")}
// Cảnh báo mỗi lần mở app: chỉ cho IE / Technician, các mã công nhân đang trùng trong khu vực mình quản lý
const isIeTech=()=>{const v=stripN(splitName(ME.name).v);return v==="ie"||v==="technician"};
function showDup(){
  if(!isIeTech())return false;
  const m={};Object.values(allW).filter(w=>!w.moved).forEach(w=>{const k=String(w.empNo).trim();(m[k]=m[k]||[]).push(w)});
  const G=Object.entries(m).filter(([k,L])=>L.length>1&&L.some(w=>workers[w.id]));
  if(!G.length)return false;
  const who=w=>esc(w.name||"(chưa có tên)")+" ("+esc(w.unit)+(w.group?" › "+esc(w.group):"")+")";
  $("#imb").innerHTML=`<h3 style="color:var(--bad)">⚠ Trùng mã công nhân</h3>
  <div class="ls" style="max-height:60vh;overflow:auto">${G.slice(0,100).map(([k,L])=>`<div style="margin:6px 0">Mã <b>${esc(k)}</b>: ${L.map(who).join(" — ")}</div>`).join("")}${G.length>100?`<div>… và ${G.length-100} mã khác</div>`:""}</div>
  <div class="row" style="margin-top:10px"><button class="pri" id="dupx">Đóng</button></div>`;
  $("#imb").onchange=null;$("#imb").oninput=null;
  $("#imb").onclick=e=>{if(e.target.id==="dupx"){$("#imd").classList.remove("show");showDaily()}};
  $("#imd").classList.add("show");return true}async function readImport(file){
  const wb=new ExcelJS.Workbook();await wb.xlsx.load(await file.arrayBuffer());
  let nameMap=null;const s4=wb.getWorksheet("Sheet4");
  if(s4){nameMap={};s4.eachRow((row,n)=>{if(n>1){const a=cv(row.getCell(1)),b=cv(row.getCell(2));if(a!=null&&b)nameMap[String(a)]=String(b)}})}
  const out=[],probs=[];wb.eachSheet(ws=>{try{const p=parseSheet(ws,nameMap);if(!p)return;probs.push(...p.probs);if(p.workers.length)out.push(p);else if(!p.probs.some(x=>x.level==="error"))probs.push(PRB("warn",ws.name,"","Sheet có bảng nhưng không có dòng công nhân hợp lệ nào","Kiểm tra lại các cột Unit và Emp. No. của sheet này"))}catch(e){probs.push(PRB("warn",ws.name,"","Không đọc được sheet này ("+(e.message||e)+")","Kiểm tra sheet có bị hỏng hoặc có ô gộp lạ không; thử lưu lại bằng Excel"))}});
  if(!out.length&&!probs.some(x=>x.level==="error"))probs.push(PRB("error","","","Không tìm thấy bảng công nhân nào (cần hàng tiêu đề có ô \"Emp. No.\")","Dùng đúng file mẫu: hàng tiêu đề gồm Unit, Emp. No., Emp.Name, Emp. Group, Opt… nằm trong 12 hàng đầu của sheet."));out.probs=probs;
  return out;
}
const WF=["unit","name","group","opt","style","scp","sup","trainer"],WL={unit:"xưởng",name:"tên",group:"chuyền",opt:"công đoạn",style:"style",scp:"SCP",sup:"Sup",trainer:"Trainer"};
const stripN=t=>String(t??"").normalize("NFD").replace(/[̀-ͯ]/g,"").replace(/đ/gi,"d").toLowerCase().replace(/\s+/g," ").trim();
function plan(sheets,sel,over,force){
  const okW=new Set(),P={newW:[],updW:[],same:0,newR:0,updR:0,skipR:0,wops:[],rops:[],warn:[],blocked:0};let i=0;const seen={};
  // mã nhân viên là khóa gốc: cùng mã thì cập nhật CN cũ (kể cả khi đổi xưởng/chuyền), giữ nguyên id và lịch sử
  const byEmp={},cnt={};Object.values(allW).forEach(x=>{const k=String(x.empNo).trim();cnt[k]=(cnt[k]||0)+1;if(!byEmp[k])byEmp[k]=x});
  const newId={};const wid=(emp,unit)=>{const k=String(emp).trim();return byEmp[k]?byEmp[k].id:(newId[k]||(newId[k]=unit+"_"+emp))};
  // quét trước để tìm các trường hợp không thể phân định
  const inFile={},block={};
  sheets.forEach((sh,si)=>{if(!sel[si])return;sh.workers.forEach(w=>{const k=String(w.empNo).trim();(inFile[k]=inFile[k]||[]).push({unit:w.unit,name:w.name,sheet:sh.name})})});
  Object.keys(inFile).forEach(k=>{const L=inFile[k],ex=byEmp[k];
    if(L.length>1&&(new Set(L.map(x=>x.unit)).size>1||new Set(L.map(x=>stripN(x.name))).size>1)){block[k]="Mã "+k+" xuất hiện "+L.length+" lần trong file với xưởng/tên khác nhau ("+L.map(x=>(x.name||"?")+" – "+x.unit).join(" | ")+")"}
    else if(cnt[k]>1){block[k]="Mã "+k+" đang có "+cnt[k]+" công nhân trùng mã trong app, không biết cập nhật người nào"}
    else if(ex&&L[0].name&&stripN(ex.name)&&stripN(ex.name)!==stripN(L[0].name)){block[k]="Mã "+k+": tên trong app là “"+ex.name+"”, trong file là “"+L[0].name+"” — có thể là người khác hoặc chỉ sửa tên"}});
  const bl=k=>!force&&block[String(k).trim()];
  Object.keys(block).forEach(k=>{if(!force)P.blocked++;P.warn.push(block[k])});
  sheets.forEach((sh,si)=>{if(!sel[si])return;
    sh.workers.forEach(w=>{if(bl(w.empNo))return;const id=wid(w.empNo,w.unit);if(seen[id])return;seen[id]=1;const ex=byEmp[String(w.empNo).trim()];
      if(!isSuper&&(!ME.can(w.unit,w.group)||(ex&&!canW(ex)))){P.outScope=(P.outScope||0)+1;return} // admin nhỏ: bỏ qua CN ngoài phạm vi
      okW.add(id);
      if(!ex){const o={empNo:w.empNo,order:Date.now()+(i++)};WF.forEach(f=>{o[f]=w[f]??""});if(w.moved)o.moved=true;if(!o.name)o.name=w.empNo;P.newW.push(w);P.wops.push([id,o]);return}
      const o={...ex};delete o.id;const ch=[];WF.forEach(f=>{const v=w[f];if(v!=null&&String(v)!==String(ex[f]??"")){o[f]=v;ch.push(WL[f]+": "+(ex[f]||"—")+" → "+v)}});
      if(!!ex.moved!==!!w.moved){o.moved=!!w.moved;ch.push(w.moved?"nghỉ / chuyển đi (tô xám trong file)":"quay lại làm việc")}
      if(ch.length){P.updW.push({w:ex,ch});P.wops.push([id,o])}else P.same++});
    sh.records.forEach(r=>{if(bl(r.empNo))return;const wd=wid(r.empNo,r.unit);if(!isSuper&&!okW.has(wd))return;const id=rid(r.date,wd),ex=records[id]||{},o={...ex,date:r.date,w:wd};let ch=false,skip=false;
      ["tt","tt2","cl","eff","kq","note"].forEach(f=>{if(r[f]==null)return;if(ex[f]==null||ex[f]===""){o[f]=r[f];ch=true}else if(String(ex[f])!==String(r[f])){if(over){o[f]=r[f];ch=true}else skip=true}});
      if(r.clearEff&&typeof ex.eff==="string"&&!/(^|\s)(vang|nghi|absent)/.test(stripN(ex.eff))){delete o.eff;ch=true}
      if(ch){records[id]?P.updR++:P.newR++;P.rops.push([id,o])}else if(skip)P.skipR++})});
  return P;
}
function showImport(sheets){const D0=dupCheck(sheets,sheets.map(s=>UNIT_RE.test(String(s.name).replace(/\s+/g,"").toUpperCase())));if(D0.length){showDupBlock(D0);return}
  impData={sheets,sel:sheets.map(s=>UNIT_RE.test(String(s.name).replace(/\s+/g,"").toUpperCase())),over:true,force:false,probs:sheets.probs||[]};drawImport();$("#imd").classList.add("show");
}
// Cấu trúc nhà máy > xưởng > chuyền suy ra từ file (nhà máy = "reg" + chữ số đầu của Unit), đánh dấu phần chưa có trong app
function structHtml(sheets,sel){
  const T={};let invalid=0,n=0;
  sheets.forEach((sh,i)=>{if(!sel[i])return;invalid+=sh.invalid||0;sh.workers.forEach(w=>{n++;const f=factoryOf(w.unit),g=w.group||"(chưa có chuyền)";T[f]=T[f]||{};T[f][w.unit]=T[f][w.unit]||{};T[f][w.unit][g]=(T[f][w.unit][g]||0)+1})});
  const all=Object.values(workers),exU=new Set(all.map(w=>w.unit)),exF=new Set(all.map(w=>factoryOf(w.unit))),exG=new Set(all.map(w=>w.unit+"|"+(w.group||"")));
  const tag=t=>`<span class="badge" style="background:var(--okbg);color:var(--ok);margin-left:4px">${t}</span>`;
  const body=Object.keys(T).sort().map(f=>`<div style="margin-top:6px"><b>🏭 ${esc(f)}</b>${exF.has(f)?"":tag("nhà máy mới")}`+Object.keys(T[f]).sort().map(u=>{
    const gs=Object.keys(T[f][u]).sort();
    return `<div style="margin:3px 0 0 14px"><b>${esc(u)}</b>${exU.has(u)?"":tag("xưởng mới")} <small style="color:var(--mute)">${gs.length} chuyền · ${gs.reduce((a,g)=>a+T[f][u][g],0)} CN</small><div style="margin-left:14px;font-size:12px;color:var(--mute)">${gs.map(g=>esc(g)+" ("+T[f][u][g]+")"+(exU.has(u)&&!exG.has(u+"|"+(g==="(chưa có chuyền)"?"":g))?tag("mới"):"")).join(" · ")}</div></div>`}).join("")+"</div>").join("");
  return `<div class="sh"><b>Cấu trúc nhận diện từ file</b> <small style="color:var(--mute)">(${n} CN)</small>${body||'<div class="ls">Chưa chọn sheet nào.</div>'}${invalid?`<div class="ls" style="color:var(--bad)">${invalid} dòng bị bỏ qua vì mã Unit không hợp lệ (cần dạng 2U01).</div>`:""}</div>`;
}
function drawImport(){
  const D1=dupCheck(impData.sheets,impData.sel);if(D1.length){showDupBlock(D1);return}
  const{sheets,sel,over,force}=impData,P=plan(sheets,sel,over,force);impData.P=P;
  $("#imb").innerHTML=`<h3>Cập nhật từ file Excel</h3>
  ${sheets.map((s,i)=>`<label class="ck"><input type="checkbox" data-sel="${i}" ${sel[i]?"checked":""}><span><b>${esc(s.name)}</b> — ${s.workers.length} CN, ${s.records.length} ô dữ liệu theo ngày</span></label>`).join("")}
  ${structHtml(sheets,sel)}${probHtml(impData.probs,P.warn.map(warnToProb))}
  ${P.warn.length?`<div class="sh" style="border-color:#f59e0b;background:#fef3c7;color:#78350f"><b>⚠ Cảnh báo — ${P.warn.length} trường hợp không thể tự phân định</b>${P.warn.slice(0,12).map(m=>`<div class="ls" style="color:inherit">• ${esc(m)}</div>`).join("")}${P.warn.length>12?`<div class="ls" style="color:inherit">… và ${P.warn.length-12} trường hợp khác</div>`:""}<div class="ls" style="color:inherit">${force?"Đang áp dụng cả các trường hợp này.":"Các trường hợp này CHƯA được cập nhật."}</div><label class="ck"><input type="checkbox" data-force="1" ${force?"checked":""}><span>Tôi đã kiểm tra, vẫn áp dụng các trường hợp cảnh báo</span></label></div>`:""}
  ${P.outScope?`<div class="ls" style="color:var(--bad)">${P.outScope} CN nằm ngoài phạm vi của bạn nên bị bỏ qua.</div>`:""}
  <div class="sh"><b>Công nhân</b><div>Mới: <b>${P.newW.length}</b> · Có thay đổi (theo mã NV): <b>${P.updW.length}</b> · Không đổi: ${P.same}</div>
  ${P.newW.length?`<div class="ls">Mới: ${P.newW.slice(0,8).map(w=>esc((w.name||w.empNo)+" ("+w.unit+")")).join(", ")}${P.newW.length>8?"…":""}</div>`:""}
  ${P.updW.length?`<div class="ls" style="max-height:200px;overflow:auto">${P.updW.slice(0,60).map(x=>"• <b>"+esc(x.w.name)+"</b> ("+esc(x.w.empNo)+"): "+esc(x.ch.join("; "))).join("<br>")}${P.updW.length>60?"<br>… và "+(P.updW.length-60)+" người khác":""}</div>`:""}</div>
  <div class="sh"><b>Dữ liệu theo ngày (TT, CL, %Eff, KQ)</b><div>Thêm mới: <b>${P.newR}</b> · Bổ sung ô trống: <b>${P.updR}</b>${P.skipR?` · Bỏ qua do khác dữ liệu đã nhập: <b>${P.skipR}</b>`:""}</div>
  ${P.rops.length?`<div class="ls">Ngày cập nhật: ${[...new Set(P.rops.map(x=>x[1].date))].sort().map(d=>d.slice(8)+"/"+d.slice(5,7)).join(", ")}</div>`:""}<label class="ck"><input type="checkbox" data-over="1" ${over?"checked":""}><span>Ghi đè dữ liệu đã có trong app bằng dữ liệu trong file</span></label></div>
  <div class="row" style="margin-top:10px"><button class="pri" id="impOk" ${P.wops.length+P.rops.length?"":"disabled"}>Áp dụng (${P.wops.length} CN, ${P.rops.length} ô ngày)</button><button id="impNo">Hủy</button></div>`;
}
async function applyImport(){
  if(!isAdm){toast("Chỉ quản trị mới tải file lên");return}
  const P=impData.P,btn=$("#impOk");if(!P.wops.length&&!P.rops.length){$("#imd").classList.remove("show");toast("Không có gì để cập nhật trong phạm vi của bạn");return}btn.disabled=true;let n=0;const tot=P.wops.length+P.rops.length;
  try{
    for(const[id,o]of P.wops){await db.collection("workers").doc(id).set(o);workers[id]={id,...o};allW[id]={id,...o};btn.textContent="Đang lưu "+(++n)+"/"+tot}
    for(const[id,o]of P.rops){await db.collection("records").doc(id).set(o);records[id]={id,...o};btn.textContent="Đang lưu "+(++n)+"/"+tot}
    if(P.wops.length)await syncTrainers(null,null,new Set(P.wops.map(x=>x[1].unit)));
    impData=null;render();
    const li=(arr,f)=>arr.slice(0,80).map(f).join("<br>")+(arr.length>80?"<br>… và "+(arr.length-80)+" mục khác":"");
    $("#imb").innerHTML=`<h3>✅ Đã cập nhật xong</h3>
    <div class="sh"><b>Tổng kết</b><div>Công nhân mới: <b>${P.newW.length}</b> · Có thay đổi: <b>${P.updW.length}</b> · Không đổi: ${P.same}</div>
    <div>Dữ liệu ngày: thêm mới <b>${P.newR}</b> · cập nhật <b>${P.updR}</b>${P.skipR?" · bỏ qua "+P.skipR:""}</div></div>
    ${P.newW.length?`<div class="sh"><b>Công nhân mới (${P.newW.length})</b><div class="ls" style="max-height:140px;overflow:auto">${li(P.newW,w=>"• "+esc(w.name||w.empNo)+" ("+esc(w.empNo)+") — "+esc(w.unit)+(w.group?" › "+esc(w.group):""))}</div></div>`:""}
    ${P.updW.length?`<div class="sh"><b>Thay đổi thông tin (${P.updW.length})</b><div class="ls" style="max-height:220px;overflow:auto">${li(P.updW,x=>"• <b>"+esc(x.w.name)+"</b> ("+esc(x.w.empNo)+"): "+esc(x.ch.join("; ")))}</div></div>`:""}
    <div class="row" style="margin-top:10px"><button class="pri" id="impNo">Đóng</button></div>`;
    $("#imd").classList.add("show");
  }catch(e){btn.disabled=false;btn.textContent="Lỗi: "+e.message+" — thử lại";}
}
$("#imp").onclick=()=>{$("#fimp").click()};
$("#fimp").onchange=async e=>{const f=e.target.files[0];e.target.value="";if(!f)return;
  toast("Đang đọc file…");
  const pre=basicFileCheck(f);if(pre.length){showProblems("Không đọc được file",pre);return}
  try{const sh=await readImport(f);if(!sh.length){showProblems("Không tải được file",sh.probs);return}showImport(sh);
    // không có cảnh báo -> tự áp dụng luôn, không cần bấm thêm
    if(!impData.P.warn.length&&!impData.probs.length&&impData.P.wops.length+impData.P.rops.length){await applyImport()}}catch(err){showProblems("Không đọc được file",[friendlyErr(err)])}};
$("#imd").addEventListener("click",e=>{
  if(e.target.id==="imd"||e.target.id==="impNo"){$("#imd").classList.remove("show");impData=null;return}
  if(e.target.id==="impOk"){applyImport();return}});
$("#imd").addEventListener("change",e=>{const t=e.target;if(!impData)return;if(t.dataset.sel!=null)impData.sel[+t.dataset.sel]=t.checked;if(t.dataset.over)impData.over=t.checked;if(t.dataset.force)impData.force=t.checked;drawImport()});

// ---- Cập nhật danh sách công nhân: file (theo mẫu "Tải file lên") là danh sách chuẩn của các xưởng có trong file, từ ngày hiệu lực
let wlData=null;
function planWL(sheets,eff,only,stopU,keepG){
  const P={newW:[],updW:[],gone:[],same:0,ops:[],units:[],skip:0,skipU:{}};
  const byEmp={};Object.values(allW).forEach(x=>{const k=String(x.empNo).trim();if(!byEmp[k])byEmp[k]=x});
  const inFile=new Map(),units=new Set();
  sheets.forEach(sh=>sh.workers.forEach(w=>{const k=String(w.empNo).trim();units.add(w.unit);if(!inFile.has(k))inFile.set(k,w)}));
  P.units=[...units].sort();let i=0;
  inFile.forEach((w,k)=>{const ex=byEmp[k];
    if(!isSuper&&(!ME.can(w.unit,w.group)||(ex&&!canW(ex)))){P.skip++;P.skipU[w.unit]=(P.skipU[w.unit]||0)+1;return}
    if(!ex){const o={empNo:w.empNo,order:Date.now()+(i++)};WF.forEach(f=>{o[f]=w[f]??""});if(w.moved)o.moved=true;if(!o.name)o.name=w.empNo;P.newW.push(w);P.ops.push([w.unit+"_"+w.empNo,o]);return}
    const o={...ex};delete o.id;const ch=[];
    WF.forEach(f=>{const v=w[f];if(v!=null&&String(v)!==String(ex[f]??"")){o[f]=v;ch.push(WL[f]+": "+(ex[f]||"—")+" → "+v)}});
    if(!!ex.moved!==!!w.moved){o.moved=!!w.moved;if(!w.moved){delete o.movedDate;delete o.movedNote}ch.push(w.moved?"nghỉ / chuyển đi (tô xám)":"quay lại làm việc")}
    if(ch.length){P.updW.push({w:ex,ch});P.ops.push([ex.id,o])}else P.same++});
  if(!only)Object.values(allW).forEach(ex=>{if(ex.moved||!((stopU&&stopU.has(ex.unit)&&!(keepG&&keepG.has(ex.unit+"|"+(ex.group||""))))||units.has(ex.unit))||inFile.has(String(ex.empNo).trim()))return;if(!isSuper&&!canW(ex))return;
    const o={...ex};delete o.id;o.moved=true;o.movedDate=addDays(eff,-1);o.movedNote="Không có trong danh sách mới từ "+eff.split("-").reverse().join("/");P.gone.push(ex);P.ops.push([ex.id,o])});
  return P}
function drawWL(){
  const P=planWL(wlData.sheets,date,true,null,null);wlData.P=P;
  const li=(a,f)=>a.slice(0,50).map(f).join("<br>")+(a.length>50?"<br>… và "+(a.length-50)+" mục khác":"");
  $("#imb").innerHTML=`<h3>🔄 Cập nhật danh sách công nhân</h3>
  ${probHtml(wlData.probs||[],Object.keys(P.skipU).map(u=>PRB("warn","","",P.skipU[u]+" công nhân xưởng "+u+" nằm ngoài phạm vi của tài khoản — bị bỏ qua","Dùng tài khoản Admin lớn, hoặc nhờ Admin lớn giao xưởng "+u+" cho bạn rồi tải lại",u)))}
  <div class="sh">Mới: <b>${P.newW.length}</b> · Thay đổi: <b>${P.updW.length}</b> · Không đổi: ${P.same}
  ${P.newW.length?`<div class="ls" style="max-height:120px;overflow:auto"><b>Mới:</b><br>${li(P.newW,w=>"• "+esc(w.name||w.empNo)+" ("+esc(w.empNo)+") — "+esc(w.unit)+(w.group?" › "+esc(w.group):""))}</div>`:""}
  ${P.updW.length?`<div class="ls" style="max-height:160px;overflow:auto"><b>Thay đổi:</b><br>${li(P.updW,x=>"• <b>"+esc(x.w.name)+"</b> ("+esc(x.w.empNo)+"): "+esc(x.ch.join("; ")))}</div>`:""}</div>
  <div class="row" style="margin-top:10px"><button class="pri" id="wlok" ${P.ops.length?"":"disabled"}>Cập nhật (${P.ops.length})</button><button id="impNo">Hủy</button></div>`}
$("#fwl").onchange=async e=>{const f=e.target.files[0];e.target.value="";if(!f)return;
  if(!isAdm){toast("Chỉ quản trị mới cập nhật danh sách");return}
  toast("Đang đọc file…");
  const pre=basicFileCheck(f);if(pre.length){showProblems("Không đọc được file",pre);return}
  try{const all=await readImport(f),sh=all.filter(s=>s.workers.length);if(!sh.length){showProblems("Không tải được file",all.probs);return}
    const Dw=dupCheck(sh,null);if(Dw.length){showDupBlock(Dw);return}
    wlData={sheets:sh,probs:all.probs};drawWL();$("#imd").classList.add("show")}catch(err){showProblems("Không đọc được file",[friendlyErr(err)])}};
$("#imd").addEventListener("change",e=>{const t=e.target;if(t.id==="wleff"&&wlData&&t.value){wlData.eff=t.value;drawWL()}if(t.id==="wlonly"&&wlData){wlData.only=t.checked;drawWL()}if(t.dataset.wlm&&wlData){t.value==="stop"?wlData.stopU.add(t.dataset.wlm):wlData.stopU.delete(t.dataset.wlm);drawWL()}if(t.dataset.wlg&&wlData){t.checked?wlData.keepG.delete(t.dataset.wlg):wlData.keepG.add(t.dataset.wlg);drawWL()}});
$("#imd").addEventListener("click",async e=>{if(e.target.id!=="wlok"||!wlData)return;
  const P=wlData.P,btn=e.target;btn.disabled=true;let n=0;
  try{for(const[id,o]of P.ops){await db.collection("workers").doc(id).set(o);allW[id]={id,...o};btn.textContent="Đang lưu "+(++n)+"/"+P.ops.length}
    await syncTrainers(null,null,new Set(P.ops.map(x=>x[1].unit)));
    applyScope();render();wlData=null;
    $("#imb").innerHTML=`<h3>✅ Đã cập nhật danh sách công nhân</h3><div class="sh">Mới: <b>${P.newW.length}</b> · Thay đổi: <b>${P.updW.length}</b> · Không đổi: ${P.same}</div><div class="row" style="margin-top:10px"><button class="pri" id="impNo">Đóng</button></div>`}
  catch(er){btn.disabled=false;btn.textContent="Lỗi: "+er.message+" — thử lại"}});
// ===== Ngừng / bật lại theo dõi: tick theo Nhà máy > Xưởng > Chuyền > Công nhân =====
let stS=null;
function stUI(){
  if(!stS)stS={tab:"on",eff:date,sel:new Set(),open:new Set(),q:""};
  const S=stS,off=S.tab==="off",box=$("#imb").parentElement,st0=box.scrollTop;
  const all=Object.values(allW).filter(w=>isSuper||canW(w)),nOn=all.filter(w=>!w.moved).length,nOff=all.length-nOn;
  const q=stripN(S.q||""),ws=all.filter(w=>!!w.moved===off&&(!q||stripN((w.name||"")+" "+w.empNo).includes(q)));
  const T={};ws.forEach(w=>{const f=factoryOf(w.unit),g=w.group||"";(((T[f]=T[f]||{})[w.unit]=T[f][w.unit]||{})[g]=T[f][w.unit][g]||[]).push(w)});
  const map={},ids=a=>a.map(w=>w.id);
  const chk=(key,list,label,extra)=>{map[key]=list;const n=list.filter(id=>S.sel.has(id)).length;
    return `<label class="ck" style="margin:0"><input type="checkbox" data-sn="${esc(key)}" ${n&&n===list.length?"checked":""} ${n&&n<list.length?'data-ind="1"':""}><span><b>${label}</b> <small style="color:var(--mute)">· ${list.length} CN${n?" · đã chọn "+n:""}</small></span></label>`};
  const det=(key,head,body,pad)=>`<details data-sk="${esc(key)}" ${(S.open.has(key)||q)?"open":""} style="margin:4px 0 0 ${pad}px"><summary style="cursor:pointer;padding:4px 0">${head}</summary>${(S.open.has(key)||q)?body:""}</details>`;
  let tree="";
  Object.keys(T).sort().forEach(f=>{const fw=[].concat(...Object.values(T[f]).map(o=>[].concat(...Object.values(o))));
    tree+=det("f|"+f,chk("f|"+f,ids(fw),"Nhà máy "+f.replace(/^reg/i,"")),
      Object.keys(T[f]).sort().map(un=>{const uw=[].concat(...Object.values(T[f][un]));
        return det("u|"+un,chk("u|"+un,ids(uw),esc(un)),
          Object.keys(T[f][un]).sort().map(g=>{const gw=T[f][un][g];
            return det("g|"+un+"|"+g,chk("g|"+un+"|"+g,ids(gw),esc(g||"(chưa có chuyền)")),
              gw.map(w=>`<label class="ck" style="margin:2px 0 2px 4px"><input type="checkbox" data-sw="${esc(w.id)}" ${S.sel.has(w.id)?"checked":""}><span>${esc(w.name||w.empNo)} <small style="color:var(--mute)">· ${esc(w.empNo)}${off&&w.movedDate?" · ngừng từ "+esc(addDays(w.movedDate,1).split("-").reverse().join("/")):""}</small></span></label>`).join(""),16)}).join(""),16)}).join(""),0)});
  const n=S.sel.size;
  $("#imb").innerHTML=`<div data-stroot="1"><h3>⏯ Sửa đổi danh sách theo dõi</h3>
  <div class="row" style="margin:6px 0"><button class="${off?"":"pri"}" data-sttab="on">Đang theo dõi (${nOn})</button><button class="${off?"pri":""}" data-sttab="off">Đã ngừng (${nOff})</button></div>
  
  <input id="stq" type="search" placeholder="Tìm tên hoặc mã NV…" value="${esc(S.q||"")}" style="width:100%;margin:6px 0;font:inherit;border:1px solid var(--line);background:var(--card);color:inherit;border-radius:8px;padding:8px">
  <div>${tree||`<div class="ls">Không có công nhân nào.</div>`}</div>
  <div class="row" style="margin-top:10px;position:sticky;bottom:0"><button class="${off?"up":"pri"}" id="stgo" style="${off?"":"background:var(--bad)"}" ${n?"":"disabled"}>${off?"✅ Theo dõi lại":"⛔ Ngừng theo dõi"} (${n})</button>${n?`<button id="stclr">Bỏ chọn</button>`:""}<button id="impNo">Đóng</button></div></div>`;
  stS.map=map;$("#imb").querySelectorAll("[data-ind]").forEach(i=>i.indeterminate=true);box.scrollTop=st0;$("#imd").classList.add("show")}
document.addEventListener("toggle",e=>{const d=e.target;if(!stS||!d.dataset||!d.dataset.sk||!$("#imb").querySelector("[data-stroot]"))return;const k=d.dataset.sk,had=stS.open.has(k);if(d.open===had)return;d.open?stS.open.add(k):stS.open.delete(k);stUI()},true);
$("#imd").addEventListener("change",e=>{const t=e.target;if(!stS||!$("#imb").querySelector("[data-stroot]"))return;
  if(t.id==="stdate"&&t.value){stS.eff=t.value;return}
  if(t.dataset.sw){t.checked?stS.sel.add(t.dataset.sw):stS.sel.delete(t.dataset.sw);stUI();return}
  if(t.dataset.sn){const l=stS.map[t.dataset.sn]||[],allOn=l.length&&l.every(id=>stS.sel.has(id));l.forEach(id=>allOn?stS.sel.delete(id):stS.sel.add(id));stUI()}});
$("#imd").addEventListener("input",e=>{if(e.target.id!=="stq"||!stS)return;stS.q=e.target.value;stUI();const i=$("#stq");i.focus();i.setSelectionRange(i.value.length,i.value.length)});
$("#imd").addEventListener("click",async e=>{if(!stS||!$("#imb").querySelector("[data-stroot]"))return;const t=e.target;
  const tb=t.closest("[data-sttab]");if(tb){stS.tab=tb.dataset.sttab;stS.sel=new Set();stS.open=new Set();stUI();return}
  if(t.id==="stclr"){stS.sel=new Set();stUI();return}
  if(t.id!=="stgo")return;
  const off=stS.tab==="off",list=[...stS.sel].map(id=>allW[id]).filter(w=>w&&(isSuper||canW(w))),eff=stS.eff||date,dm=eff.split("-").reverse().join("/");
  if(!list.length)return;
  if(!confirm((off?"Theo dõi lại ":"Ngừng theo dõi ")+list.length+" công nhân?"))return;
  t.disabled=true;let n=0;
  try{for(const w of list){const o={...w};delete o.id;
      if(off){delete o.moved;delete o.movedDate;delete o.movedNote}else{o.moved=true;o.movedDate=addDays(eff,-1);o.movedNote="Ngừng theo dõi thủ công từ "+dm}
      await db.collection("workers").doc(w.id).set(o);allW[w.id]={id:w.id,...o};t.textContent="Đang lưu "+(++n)+"/"+list.length}
    applyScope();render();stS.sel=new Set();stUI();toast((off?"Đã bật lại theo dõi ":"Đã ngừng theo dõi ")+n+" công nhân",3000)}
  catch(er){t.disabled=false;t.textContent="Lỗi: "+er.message+" — thử lại"}});
$("#imp").addEventListener("click",e=>{if(!isAdm){e.stopImmediatePropagation();e.preventDefault();toast("Chỉ quản trị mới tải file lên")}},true);
// chọn nhà máy trước khi tải báo cáo
function repPick(kind){
  const UF={};Object.values(workers).filter(w=>!w.moved).forEach(w=>{(UF[factoryOf(w.unit)]=UF[factoryOf(w.unit)]||new Set()).add(w.unit)});
  const F=Object.keys(UF).sort();
  const go=async sel=>{repFac=sel;$("#imd").classList.remove("show");try{await(kind==="report"?report():reportEff())}catch(er){toast("Lỗi: "+er.message)}finally{repFac=null}};
  if(F.length<=1){go(null);return}
  $("#imb").innerHTML=`<h3>⬇ ${kind==="report"?"Báo cáo tổng hợp":"Hiệu quả dự án"}</h3><div class="ls">Chọn nhà máy cần tải</div><div class="ulist2" style="padding:8px 12px">${F.map(f=>`<label class="ck"><input type="checkbox" data-rf="${esc(f)}" checked><span><b>${esc(f.toUpperCase())}</b> <small style="color:var(--mute)">· ${[...UF[f]].sort().join(", ")}</small></span></label>`).join("")}</div><div class="row" style="margin-top:10px"><button class="pri" id="rgo">⬇ Tải xuống</button><button id="rno">Đóng</button></div>`;
  $("#imb").onchange=null;$("#imb").oninput=null;
  $("#imb").onclick=e=>{if(e.target.id==="rno"){$("#imd").classList.remove("show");return}
    if(e.target.id!=="rgo")return;const s=new Set([...$("#imb").querySelectorAll("[data-rf]:checked")].map(i=>i.dataset.rf));if(!s.size){toast("Chọn ít nhất một nhà máy");return}go(s)};
  $("#imd").classList.add("show")}// Chuyển toàn bộ công nhân của một xưởng sang xưởng khác (giữ nguyên chuyền và mọi thông tin khác, kể cả dữ liệu các ngày)
function mvUnitUI(){
  if(!isSuper)return;
  const cnt={};Object.values(allW).forEach(w=>{cnt[w.unit]=(cnt[w.unit]||0)+1});const U=Object.keys(cnt).sort();
  if(!U.length){toast("Chưa có công nhân");return}
  $("#imb").innerHTML=`<h3>🔀 Chuyển xưởng</h3>
  <div class="row" style="margin:6px 0"><span class="ls" style="margin:0;width:90px">Từ xưởng:</span><select id="mvf">${U.map(u=>`<option value="${esc(u)}">${esc(u)} (${cnt[u]} CN)</option>`).join("")}</select></div>
  <div class="row" style="margin:6px 0"><span class="ls" style="margin:0;width:90px">Sang xưởng:</span><input id="mvt" list="mvdl" placeholder="2U03" autocomplete="off" autocapitalize="characters"><datalist id="mvdl">${U.map(u=>`<option value="${esc(u)}">`).join("")}</datalist></div>
  <div class="ls" id="mvi" style="min-height:20px"></div>
  <div class="row" style="margin-top:10px"><button class="pri" id="mvgo" disabled>Chuyển</button><button id="mvno">Đóng</button></div>`;
  const calc=()=>{const from=$("#mvf").value,to=$("#mvt").value.replace(/\s+/g,"").toUpperCase(),src=Object.values(allW).filter(w=>w.unit===from),have=new Set(Object.values(allW).filter(w=>w.unit===to).map(w=>String(w.empNo).trim())),dup=src.filter(w=>have.has(String(w.empNo).trim())),ok=UNIT_RE.test(to)&&to!==from&&!dup.length;
    $("#mvi").innerHTML=!to?"":!UNIT_RE.test(to)?'<span style="color:var(--bad)">Mã xưởng phải dạng 2U03</span>':to===from?'<span style="color:var(--bad)">Chọn hai xưởng khác nhau</span>':dup.length?`<span style="color:var(--bad)">${dup.length} CN đã có mã trùng ở ${esc(to)}: ${dup.slice(0,5).map(w=>esc(w.empNo)).join(", ")}${dup.length>5?"…":""} — không chuyển được</span>`:`Sẽ chuyển <b>${src.length}</b> CN từ ${esc(from)} sang ${esc(to)}, giữ nguyên chuyền và các thông tin khác.`;
    $("#mvgo").disabled=!ok;return{from,to,src}};
  $("#imb").onchange=$("#imb").oninput=calc;
  $("#imb").onclick=async e=>{if(e.target.id==="mvno"){$("#imd").classList.remove("show");return}
    if(e.target.id!=="mvgo")return;const{from,to,src}=calc();if(!src.length||$("#mvgo").disabled)return;
    if(!confirm("Chuyển "+src.length+" công nhân từ "+from+" sang "+to+"?"))return;
    const btn=e.target;btn.disabled=true;let n=0;
    try{for(const w of src){const o={...w};delete o.id;o.unit=to;await db.collection("workers").doc(w.id).set(o);allW[w.id]={id:w.id,...o};btn.textContent="Đang chuyển "+(++n)+"/"+src.length}
      let sc="";try{const r=await sb.from("user_scopes").update({unit:to}).eq("unit",from);if(r.error)sc=" (phạm vi tài khoản của "+from+" chưa đổi được: "+r.error.message+")"}catch(_){}
      applyScope();render();
      $("#imb").innerHTML=`<h3>✅ Đã chuyển ${n} công nhân từ ${esc(from)} sang ${esc(to)}</h3>${sc?`<div class="ls" style="color:var(--bad)">${esc(sc)}</div>`:""}<div class="row" style="margin-top:10px"><button class="pri" id="mvno">Đóng</button></div>`;$("#imb").onclick=ev=>{if(ev.target.id==="mvno")$("#imd").classList.remove("show")}}
    catch(er){btn.disabled=false;btn.textContent="Lỗi: "+er.message+" — thử lại"}};
  $("#imd").classList.add("show");calc()}// ===== Phân công trainer (tài khoản) theo xưởng / chuyền: bảng Nhà máy > Xưởng | Trainer =====
let aS=null;
async function asgUI(){
  if(!isAdm)return;
  const box=$("#imb").parentElement,st0=box.scrollTop;
  if(!aS)aS={fac:"",base:null,sel:null,data:null,open:new Set()};
  if(!aS.data){
    $("#imb").innerHTML='<h3>📌 Phân công trainer theo xưởng</h3><div class="ls">Đang tải…</div>';$("#imd").classList.add("show");
    try{const[a,b]=await Promise.all([sb.from("profiles").select("*").order("username"),sb.from("user_scopes").select("*")]);if(a.error)throw a.error;if(b.error)throw b.error;aS.data=[a.data,b.data||[]]}
    catch(e){$("#imb").innerHTML='<h3>Lỗi</h3><div class="ls">'+esc(e.message||e)+'</div><div class="row"><button id="impNo">Đóng</button></div>';return}
    aS.base=null}
  const[P,S]=aS.data,A=P.filter(p=>p.role!=="admin"&&p.active),byId={};A.forEach(p=>byId[p.user_id]=p);
  const nm=p=>p.display_name&&p.display_name!==p.username?p.display_name:"",lab=p=>(nm(p)||"chưa có tên")+" · "+p.username;
  if(!aS.base){aS.base=new Set(S.filter(s=>s.unit&&byId[s.user_id]).map(s=>s.user_id+"|"+s.unit+"|"+(s.group_name||"")));aS.sel=new Set(aS.base)}
  const sel=aS.sel,fscope=new Set(S.filter(s=>s.factory).map(s=>s.user_id+"|"+s.factory));
  const act=Object.values(workers).filter(w=>!w.moved),allU=[...new Set(act.map(w=>w.unit))].filter(x=>ME.covers({unit:x})||act.some(w=>w.unit===x&&ME.covers({unit:x,group:w.group})));
  const facs=[...new Set(allU.map(factoryOf))].sort();
  if(!facs.includes(aS.fac))aS.fac=facs[0]||"";
  const f=aS.fac,digit=f.replace(/\D/g,""),units=allU.filter(x=>factoryOf(x)===f).sort();
  const k=(id,u,g)=>id+"|"+u+"|"+g;
  const inh=(id,u,g)=>g&&sel.has(k(id,u,""))?"cả xưởng":"";
  const dirty=sel.size!==aS.base.size||[...sel].some(x=>!aS.base.has(x));
  // tài khoản của nhà máy này: bộ phận bắt đầu bằng số nhà máy (2IE2 -> nhà máy 2); giữ cả người đã được giao ở đây
  const usedHere=new Set([...sel].filter(x=>factoryOf(x.split("|")[1])===f).map(x=>x.split("|")[0]));
  const cand=A.filter(p=>!fscope.has(p.user_id+"|"+f)&&(usedHere.has(p.user_id)||splitName(nm(p)).b.charAt(0)===digit)).sort((x,y)=>(nm(x)||x.username).localeCompare(nm(y)||y.username,"vi"));
  const wide=A.filter(p=>fscope.has(p.user_id+"|"+f));
  const cell=(u,g)=>{
    const asg=A.filter(p=>sel.has(k(p.user_id,u,g))),ih=A.filter(p=>!sel.has(k(p.user_id,u,g))&&inh(p.user_id,u,g)),free=cand.filter(p=>!sel.has(k(p.user_id,u,g))&&!inh(p.user_id,u,g));
    const chip=p=>`<span class="badge" style="background:var(--bg);border:1px solid var(--line);margin:2px 4px 2px 0">${esc(nm(p)||p.username)} <b data-asgrm="${esc(k(p.user_id,u,g))}" style="cursor:pointer;color:var(--bad)"> ✕</b></span>`;
    const chipI=p=>`<span class="badge" style="background:var(--bg);border:1px dashed var(--line);color:var(--mute);margin:2px 4px 2px 0">${esc(nm(p)||p.username)} · theo ${inh(p.user_id,u,g)}</span>`;
    return `${asg.map(chip).join("")}${ih.map(chipI).join("")}<select data-asgadd="${esc(u+"|"+g)}" style="width:100%;max-width:100%;box-sizing:border-box;margin-top:2px"><option value="">${asg.length||ih.length?"＋ Thêm…":"Chọn trainer…"}</option>${free.map(p=>`<option value="${esc(p.user_id)}">${esc(lab(p))}</option>`).join("")}</select>`};
  const td="border-top:1px solid var(--line);padding:8px 6px;vertical-align:top";
  const body=units.map(u=>{
    const gs=[...new Set(act.filter(w=>w.unit===u).map(w=>w.group).filter(Boolean))].sort((x,y)=>x.localeCompare(y,"vi",{numeric:true})).filter(g=>ME.covers({unit:u,group:g})),op=aS.open.has(u),canU=ME.covers({unit:u});
    const empty=!A.some(p=>sel.has(k(p.user_id,u,"")));
    return (canU?`<tr><td style="${td};width:34%"><b>${esc(u)}</b>${empty?'<div style="color:#b45309;font-size:12px">chưa có ai</div>':""}${gs.length?`<div><button type="button" data-asgx="${esc(u)}" style="margin-top:4px;font-size:12px;padding:3px 8px">${op?"▾":"▸"} ${gs.length} chuyền</button></div>`:""}</td><td style="${td}">${cell(u,"")}</td></tr>`:"")+
      (op?gs.map(g=>`<tr style="background:var(--bg)"><td style="${td};padding-left:22px">${esc(g)}</td><td style="${td}">${cell(u,g)}</td></tr>`).join(""):"")}).join("");
  $("#imb").innerHTML=`<h3>📌 Phân công trainer theo xưởng</h3>
  ${facs.length?`<div class="row" style="margin:6px 0"><span class="ls" style="margin:0">Nhà máy:</span><select id="asgf" style="flex:1">${facs.map(x=>`<option value="${esc(x)}" ${x===f?"selected":""}>${esc(x.toUpperCase())}</option>`).join("")}</select></div>
  ${wide.length?`<div class="ls">Phụ trách cả nhà máy: ${wide.map(p=>esc(nm(p)||p.username)).join(", ")}</div>`:""}
  <table style="width:100%;table-layout:fixed;border-collapse:collapse;margin-top:6px"><thead><tr><th style="text-align:left;padding:6px;width:34%">Xưởng</th><th style="text-align:left;padding:6px">Trainer</th></tr></thead><tbody>${body}</tbody></table>`:'<div class="ls">Chưa có xưởng nào có công nhân.</div>'}
  <div class="ls" id="asgmsg" style="min-height:18px;margin-top:8px"></div>
  <div class="row" style="margin-top:4px;position:sticky;bottom:0"><button class="pri" id="asgsv" ${dirty?"":"disabled"}>💾 Lưu</button><button id="asgsync" title="Ghi tên trainer vào thông tin công nhân theo phân công hiện tại">🔄 Đồng bộ Trainer</button><button id="asgno">Đóng</button></div>`;
  box.scrollTop=st0;$("#imd").classList.add("show");
  $("#imb").oninput=null;
  $("#imb").onchange=e=>{const t=e.target;
    if(t.id==="asgf"){aS.fac=t.value;asgUI();return}
    if(t.dataset.asgadd!==undefined&&t.value){const[u,g]=t.dataset.asgadd.split("|");sel.add(k(t.value,u,g));asgUI()}};
  $("#imb").onclick=async e=>{const T=e.target;
    if(T.id==="asgno"||T.id==="impNo"){aS=null;$("#imd").classList.remove("show");return}
    const rm=T.closest("[data-asgrm]");if(rm){sel.delete(rm.dataset.asgrm);asgUI();return}
    const xx=T.closest("[data-asgx]");if(xx){const u=xx.dataset.asgx;aS.open.has(u)?aS.open.delete(u):aS.open.add(u);asgUI();return}
    if(T.id==="asgsync"){const m=$("#asgmsg");T.disabled=true;if(m){m.style.color="";m.textContent="Đang cập nhật…"}
      try{const n=await syncTrainers(null,null,null,x=>{if(m)m.textContent="Đang cập nhật Trainer cho công nhân "+x});if(m){m.style.color="var(--ok)";m.textContent="✓ Đã cập nhật Trainer cho "+n+" công nhân"}}
      catch(er){if(m){m.style.color="var(--bad)";m.textContent="Lỗi: "+(er.message||er)}}T.disabled=false;return}
    if(T.id!=="asgsv")return;
    const msg=(x,c)=>{const m=$("#asgmsg");if(m){m.textContent=x;m.style.color=c||""}};
    T.disabled=true;T.textContent="Đang lưu…";msg("Đang lưu…");
    try{const del=[...aS.base].filter(x=>!sel.has(x)),add=[...sel].filter(x=>!aS.base.has(x)),ids=[];
      del.forEach(x=>{const[id,un,g]=x.split("|");S.filter(s=>s.user_id===id&&s.unit===un&&(s.group_name||"")===g).forEach(s=>ids.push(s.id))});
      if(ids.length){const{error}=await sb.from("user_scopes").delete().in("id",ids);if(error)throw error}
      for(const x of add){const[id,un,g]=x.split("|");const{error}=await sb.from("user_scopes").insert({user_id:id,unit:un,group_name:g||null});if(error&&!/duplicate|unique/i.test(error.message))throw error}
      msg("Đang cập nhật Trainer cho công nhân…");const nT=await syncTrainers(null,null,new Set([...del,...add].map(x=>x.split("|")[1])),x=>msg("Đang cập nhật Trainer cho công nhân "+x));
      toast("Đã lưu phân công",2500);aS.data=null;aS.base=null;await asgUI();msg("✓ Đã lưu phân công"+(nT?" · cập nhật Trainer cho "+nT+" công nhân":""),"var(--ok)")}
    catch(er){T.disabled=false;T.textContent="💾 Lưu";console.error(er);msg("Lỗi: "+(/row-level|policy|permission/i.test(er.message||"")?"tài khoản của bạn không có quyền ghi phân công ("+er.message+")":(er.message||er)),"var(--bad)")}};
}// Đồng bộ cột Trainer của công nhân theo phân công (tài khoản được giao xưởng / chuyền nào thì là Trainer của công nhân ở đó)
async function syncTrainers(P,S,units,prog){
  if(!isAdm)return 0;
  if(!P||!S){const[a,b]=await Promise.all([sb.from("profiles").select("user_id,username,display_name,role,active"),sb.from("user_scopes").select("user_id,unit,group_name")]);if(a.error||b.error)return 0;P=a.data;S=b.data||[]}
  const nmOf={};P.filter(p=>p.role!=="admin"&&p.active).forEach(p=>{nmOf[p.user_id]=p.display_name&&p.display_name!==p.username?p.display_name:p.username});
  const byU={};S.forEach(s=>{if(s.unit&&nmOf[s.user_id])(byU[s.unit]=byU[s.unit]||[]).push(s)});
  const todo=[];
  Object.values(allW).forEach(w=>{if(units&&!units.has(w.unit))return;if(!isSuper&&!canW(w))return;
    const L=(byU[w.unit]||[]).filter(s=>!s.group_name||s.group_name===w.group);if(!L.length)return; // chưa có phân công: giữ nguyên
    const v=[...new Set(L.map(s=>nmOf[s.user_id]))].sort((x,y)=>x.localeCompare(y,"vi")).join(", ");
    if((w.trainer||"")!==v)todo.push([w,v])});
  for(let i=0;i<todo.length;i+=15){
    await Promise.all(todo.slice(i,i+15).map(async([w,v])=>{const o={...w};delete o.id;o.trainer=v;await db.collection("workers").doc(w.id).set(o);allW[w.id]={id:w.id,...o}}));
    if(prog)prog(Math.min(i+15,todo.length)+"/"+todo.length)}
  if(todo.length){applyScope();render()}
  return todo.length}$("#report").onclick=()=>report().catch(e=>toast("Lỗi: "+e.message));
$("#effrep").onclick=()=>reportEff().catch(e=>toast("Lỗi: "+e.message));
render();init();loadPlan();
// Nút Đóng đỏ luôn nằm trên đầu mọi bảng (thay cho nút Đóng ở cuối)
new MutationObserver(()=>{const b=$("#imb");if(!b||b.firstElementChild&&b.firstElementChild.classList.contains("xtop"))return;
  const old=b.querySelector("#impNo");if(!old)return;old.style.display="none";
  const x=document.createElement("div");x.className="xtop";const isU=!!b.querySelector("#ulist");x.innerHTML=`<button type="button" id="impNo" class="xclose">${isU?"💾 Lưu":"✕ Đóng"}</button>`;if(isU)x.firstChild.onclick=()=>toast("Đã lưu thay đổi phân quyền");b.prepend(x)}).observe($("#imb"),{childList:true});
// Mỗi người (kể cả admin) tự đổi mật khẩu của mình
function myPwUI(err){
  $("#imb").innerHTML=`<h3>🔑 Đổi mật khẩu của tôi</h3>
  <div class="row" style="flex-direction:column;align-items:stretch;gap:8px;margin-top:8px">
   <input id="mp1" type="password" autocomplete="new-password" placeholder="Mật khẩu mới (≥ 6 ký tự)">
   <input id="mp2" type="password" autocomplete="new-password" placeholder="Nhập lại mật khẩu mới">
   ${err?`<div class="ls" style="color:var(--bad)">${esc(err)}</div>`:""}
   <button class="pri" id="mpok">Lưu mật khẩu</button></div>`;
  $("#imd").classList.add("show");
  $("#mpok").onclick=async()=>{const a=$("#mp1").value,b=$("#mp2").value;
    if(a.length<6){myPwUI("Mật khẩu tối thiểu 6 ký tự");return}
    if(a!==b){myPwUI("Hai mật khẩu không giống nhau");return}
    const btn=$("#mpok");btn.disabled=true;btn.textContent="Đang lưu…";
    let{data:ss}=await sb.auth.getSession();
    if(!ss.session){const rf=await sb.auth.refreshSession();ss=rf.data||{}} // thử gia hạn phiên trước
    if(!ss.session){$("#imb").innerHTML=`<h3>🔑 Đổi mật khẩu của tôi</h3><div class="ls" style="color:var(--bad);margin:8px 0">Phiên đăng nhập đã hết hạn nên chưa đổi được. Hãy đăng xuất, đăng nhập lại rồi đổi mật khẩu.</div><div class="row"><button class="pri" id="mplo">Đăng xuất & đăng nhập lại</button></div>`;$("#mplo").onclick=()=>logout();return}
    const{error}=await sb.auth.updateUser({password:a,data:{pw_changed:a!==DEFPW}});
    if(error){myPwUI(error.message);return}
    $("#imd").classList.remove("show");toast("Đã đổi mật khẩu",2500)}}
