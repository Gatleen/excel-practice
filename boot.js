/* Excel practice — lesson engine, coach panel, startup */
"use strict";
function SH(n){return S.wb.sheets[n]||newSheet();}
function V(sheet,k){const p=parseRef(k);const c=XL.makeCtx(S.wb,sheet);c.hidden=(s,r)=>!!(S.hidden[s]&&S.hidden[s].has(r));return XL.cellValue(c,sheet,p.r,p.c);}
function N(sheet,k){const v=V(sheet,k);return typeof v==='number'?v:0;}
function RAW(sheet,k){const c=SH(sheet).cells[k];return c?String(c.raw).toUpperCase():'';}
function CELL(sheet,k){return SH(sheet).cells[k]||{};}
function isF(sheet,k){return RAW(sheet,k).startsWith('=');}

function initWorkbook(){
  const wb={sheets:{},order:[],names:{},pivots:[]};
  const names=[...new Set(MODULES.map(m=>m.sheet).concat(Object.keys(SHEET_BUILDERS)))];
  for(const n of names){wb.sheets[n]=newSheet(SHEET_BUILDERS[n]());wb.order.push(n);}
  wb.sheets.Sandbox=newSheet();wb.order.push('Sandbox');
  return wb;
}
function isLessonSheet(n){return !!SHEET_BUILDERS[n];}
function sheetEmoji(n){const m=MODULES.find(x=>x.sheet===n);return m?m.emoji+' ':(n==='Sandbox'?'🧪 ':'');}
function curModule(){return MODULES[S.mod];}
function curLesson(){return curModule().lessons[S.step];}
function lessonSheet(){return curModule().sheet;}
const dkey=(m,s)=>MODULES[m].id+'-'+s;
function modDone(m){return MODULES[m].lessons.filter((_,i)=>S.done[dkey(m,i)]).length;}
function totalLessons(){return MODULES.reduce((a,m)=>a+m.lessons.length,0);}
function totalDone(){let n=0;MODULES.forEach((m,mi)=>m.lessons.forEach((_,i)=>{if(S.done[dkey(mi,i)])n++;}));return n;}
function nextLesson(){for(let m=0;m<MODULES.length;m++)for(let s=0;s<MODULES[m].lessons.length;s++)if(!S.done[dkey(m,s)])return {m,s};return null;}

function afterChange(){
  const l=curLesson();
  if(l&&!S.done[dkey(S.mod,S.step)]){let ok=false;try{ok=l.check();}catch(e){}
    if(ok){S.done[dkey(S.mod,S.step)]=true;S.showTargets=false;renderSel();renderCoach(true);checkAch();save();return;}}
  checkAch();save();
}
let coachTab='lesson',showMods=false;
function renderCoach(justDone){
  const body=$('coachbody');
  $('badgeTab').textContent=`🏆 ${Object.keys(S.ach).length}`;
  if(coachTab==='cheat'){body.innerHTML=CHEAT;return;}
  if(coachTab==='map'){renderMapTab(body);return;}
  if(coachTab==='badges'){renderBadges(body);return;}
  const m=curModule();const n=m.lessons.length;const l=curLesson();const isDone=!!S.done[dkey(S.mod,S.step)];
  let h=`<div class="modhead"><span style="font-size:12px;color:#777">Overall: <b>${totalDone()}</b> / ${totalLessons()} lessons</span><button id="modToggle">${showMods?'Hide modules ▴':'All modules ▾'}</button></div>`;
  if(showMods)h+='<div class="modsel">'+MODULES.map((mm,i)=>{const d=modDone(i);return `<button data-m="${i}" class="${i===S.mod?'on':''}"><span style="font-size:20px">${mm.emoji}</span><span class="mt"><b>${i+1}. ${esc(mm.title)}</b><small>${esc(mm.sub)}</small></span><span class="cnt ${d===mm.lessons.length?'full':''}">${d===mm.lessons.length?'✓ ':''}${d}/${mm.lessons.length}</span></button>`;}).join('')+'</div>';
  h+=`<div class="worldbar" style="--wc:${m.color}"><span>${m.emoji}</span><b>Module ${S.mod+1}: ${esc(m.title)}</b><span class="wc">${modDone(S.mod)}/${n}</span></div>${m.intro?`<button class="btn sm aboutbtn" id="aboutCase" style="--wc:${m.color}">ℹ️ About this case &amp; the cast</button>`:''}<div class="bar"><i style="width:${modDone(S.mod)/n*100}%;background:${m.color}"></i></div>`;
  const modComplete=modDone(S.mod)===n;
  if(modComplete&&justDone&&S.step===n-1){
    const nx=nextLesson();
    h+=`<div class="card"><div class="stepno">Module complete</div><h2>${m.emoji} ${esc(m.title)} — done!</h2><p>${nx?`Next up on your path: <b>${MODULES[nx.m].emoji} ${esc(MODULES[nx.m].title)}</b>.`:'You have completed every module! Try building something of your own on the <b>Sandbox</b> sheet.'}</p><div class="actions">${nx?'<button class="btn pri" id="nextMod">Continue ▶</button>':'<button class="btn pri" id="goSand">Open Sandbox</button>'}<button class="btn" id="seeMap">🗺️ See my path</button></div></div>`;
  }else{
    h+=`<div class="card" style="border-top:4px solid ${m.color}"><div class="stepno">Lesson ${S.step+1} of ${n} · sheet “${esc(m.sheet)}”</div><h2>${l.title}</h2>${l.body}
    <div class="actions">${S.cur!==m.sheet?`<button class="btn" id="goSheet">📄 Go to the “${esc(m.sheet)}” sheet</button>`:''}${l.targets&&l.targets.length?`<button class="btn" id="showMe">${S.showTargets?'Hide':'👀 Show me where'}</button>`:''}</div>
    <div class="done ${isDone?'show':''} ${justDone?'anim':''}">✅ ${l.ok}</div></div>
    <div class="nav2"><button class="btn" id="prevB" ${S.step===0?'disabled':''}>◀ Back</button><button class="btn ${isDone?'pri':''}" id="nextB">${S.step===n-1?(isDone?'Next module ▶':'Skip'):(isDone?'Next step ▶':'Skip ▷')}</button></div>`;
  }
  h+=`<div class="steps"><h4>Lessons in this module</h4>${m.lessons.map((x,i)=>`<button data-i="${i}" class="${i===S.step?'cur':''}"><span class="dot ${S.done[dkey(S.mod,i)]?'ok':''}" style="${S.done[dkey(S.mod,i)]?`background:${m.color};border-color:${m.color}`:''}">${S.done[dkey(S.mod,i)]?'✓':''}</span>${i+1}. ${x.title}</button>`).join('')}</div>`;
  body.innerHTML=h;
  const g=id=>document.getElementById(id);
  g('modToggle').onclick=()=>{showMods=!showMods;renderCoach();};
  body.querySelectorAll('.modsel button').forEach(b=>b.onclick=()=>{showMods=false;goMod(+b.dataset.m);});
  if(g('showMe'))g('showMe').onclick=()=>{if(S.cur!==m.sheet)switchSheet(m.sheet);S.showTargets=!S.showTargets;const t=(l.targets||[])[0];if(t){const p=parseRange(t);scrollTo(p.r1,p.c1);}renderSel();renderCoach();};
  if(g('goSheet'))g('goSheet').onclick=()=>{switchSheet(m.sheet);renderCoach();};
  if(g('prevB'))g('prevB').onclick=()=>goStep(S.step-1);
  if(g('nextB'))g('nextB').onclick=()=>{if(S.step===n-1){if(S.mod+1<MODULES.length)goMod(S.mod+1);else if(isDone)renderCoach(true);else toast('Do the task above first — or pick another lesson');}else goStep(S.step+1);};
  if(g('nextMod'))g('nextMod').onclick=()=>{const nx=nextLesson();if(nx)goTo(nx.m,nx.s);};
  if(g('seeMap'))g('seeMap').onclick=()=>setCoachTab('map');
  if(g('aboutCase'))g('aboutCase').onclick=()=>showIntro(S.mod,true);
  body.querySelectorAll('[data-act="labels"]').forEach(b=>{b.textContent=document.body.classList.contains('labels')?'🏷️ Hide labels':'🏷️ Show labels';b.onclick=()=>{$('labelBtn').click();b.textContent=document.body.classList.contains('labels')?'🏷️ Hide labels':'🏷️ Show labels';};});
  if(g('goSand'))g('goSand').onclick=()=>switchSheet('Sandbox');
  body.querySelectorAll('.steps button').forEach(b=>b.onclick=()=>goStep(+b.dataset.i));
}
function goStep(i){S.step=Math.max(0,Math.min(curModule().lessons.length-1,i));S.showTargets=false;if(S.cur!==lessonSheet()&&isLessonSheet(S.cur))switchSheet(lessonSheet());renderSel();renderCoach();$('coachbody').scrollTop=0;afterChange();}
function goMod(m){maybeIntro(m);S.mod=m;S.step=0;const first=MODULES[m].lessons.findIndex((_,i)=>!S.done[dkey(m,i)]);if(first>0)S.step=first;if(S.cur!==MODULES[m].sheet)switchSheet(MODULES[m].sheet);renderCoach();$('coachbody').scrollTop=0;afterChange();}
function goTo(m,s){maybeIntro(m);S.mod=m;S.step=s;if(S.cur!==MODULES[m].sheet)switchSheet(MODULES[m].sheet);setCoachTab('lesson');$('coachbody').scrollTop=0;afterChange();}
function setCoachTab(t){coachTab=t;document.querySelectorAll('.coachtabs button[data-ct]').forEach(x=>x.classList.toggle('on',x.dataset.ct===t));renderCoach();}
function showCoach(){$('coach').classList.remove('hidden');setTimeout(()=>{renderSel();},0);}
function startOver(confirmed){
  S.wb=initWorkbook();S.undo=[];S.redo=[];S.clip=null;S.done={};S.labelsSeen=false;S.tabsVisited={};S.flags={};S.ach={};S.mod=0;S.step=0;S.showFormulas=false;S.arrows=[];
  S.cur='Basics';fullRender();renderCoach();toast('Fresh start!');
}
function resetModuleSheet(){
  const n=lessonSheet();if(!mut('wb-free'))return;S.wb.sheets[n]=newSheet(SHEET_BUILDERS[n]());
  if(n==='Income Statement')delete S.wb.names.TAXRATE;
  S.wb.pivots=(S.wb.pivots||[]).filter(p=>p.src!==n);
  if(S.cur!==n)S.cur=n;S.ar=S.ac=S.fr=S.fc=0;fullRender();toast(`“${n}” is back to how it started (Ctrl+Z to undo)`);
}

/* ================= case intro card ================= */
function maybeIntro(m){const mm=MODULES[m];if(!mm.intro)return;S.flags.intro=S.flags.intro||{};if(S.flags.intro[mm.id])return;setTimeout(()=>showIntro(m),250);}
function initials(n){return n.replace(/[^A-Za-z& ]/g,'').split(/\s+/).filter(w=>w&&w!=='&').map(w=>w[0]).slice(0,2).join('').toUpperCase();}
function showIntro(m,manual){
  const mm=MODULES[m];if(!mm.intro)return;S.flags.intro=S.flags.intro||{};S.flags.intro[mm.id]=true;save();
  const old=document.querySelector('.introwrap');if(old)old.remove();
  const it=mm.intro;const n=mm.lessons.length;const done=modDone(m);
  const w=document.createElement('div');w.className='introwrap';
  w.innerHTML=`<div class="introcard" style="--wc:${mm.color}">
    <button class="introx" title="Close">✕</button>
    <div class="introtop"><div class="introemoji${mm.cover?' hasimg':''}">${mm.cover?`<img src="${mm.cover}" alt="" onerror="if(this.src.includes('/img/')){this.src=this.src.replace('/img/','/');return;}this.parentNode.classList.remove('hasimg');this.replaceWith('${mm.emoji}')">`:mm.emoji}</div><div class="introkick">CASE STUDY · MODULE ${m+1}</div><h2>${esc(mm.title)}</h2><p class="introstory">${esc(it.story)}</p></div>
    <div class="introbody">
      <h4>Meet the cast</h4><div class="cast">${it.cast.map((c,i)=>`<div class="castm">${PORTRAITS[c[0]]?`<span class="av img"><img src="${PORTRAITS[c[0]]}" alt="" onerror="if(this.src.includes('/img/')){this.src=this.src.replace('/img/','/');return;}const p=this.parentNode;p.classList.remove('img');p.style.background='hsl(${(i*57+parseInt(mm.color.slice(1),16)%360)%360},55%,45%)';p.textContent='${esc(initials(c[0]))}'"></span>`:`<span class="av" style="background:hsl(${(i*57+parseInt(mm.color.slice(1),16)%360)%360},55%,45%)">${esc(initials(c[0]))}</span>`}<span><b>${esc(c[0])}</b><small>${esc(c[1])}</small></span></div>`).join('')}</div>
      <h4>What you will learn</h4><ul class="learn">${it.learn.map(x=>`<li>${esc(x)}</li>`).join('')}</ul>
      <div class="introinfo"><span>📄 Sheet: <b>${esc(mm.sheet)}</b></span><span>🎯 ${n} lessons</span><span>⏱️ about ${Math.round(n*3)} min</span>${done?`<span>✅ ${done}/${n} done</span>`:''}</div>
    </div>
    <div class="introfoot"><button class="btn" data-x>${manual?'Close':'Not now'}</button><button class="btn pri" data-go>${done===n?'Replay ▶':done?'Continue ▶':'Let’s go! ▶'}</button></div></div>`;
  document.body.appendChild(w);
  const close=()=>{w.classList.add('out');setTimeout(()=>w.remove(),200);};
  w.querySelector('.introx').onclick=close;w.querySelector('[data-x]').onclick=close;
  w.onclick=e=>{if(e.target===w)close();};
  w.querySelector('[data-go]').onclick=()=>{close();if(S.mod!==m||S.cur!==mm.sheet){S.mod=m;const f=mm.lessons.findIndex((_,i)=>!S.done[dkey(m,i)]);S.step=f<0?0:f;if(S.cur!==mm.sheet)switchSheet(mm.sheet);setCoachTab('lesson');}};
  w.tabIndex=-1;w.focus();w.onkeydown=e=>{e.stopPropagation();if(e.key==='Escape')close();if(e.key==='Enter')w.querySelector('[data-go]').click();};
}

/* ================= path map ================= */
function mapHTML(W,cols){
  const nx=nextLesson();let h='';
  MODULES.forEach((m,mi)=>{
    const n=m.lessons.length,d=modDone(mi);const complete=d===n;
    h+=`<div class="world ${complete?'complete':''}" data-mi="${mi}" style="--wc:${m.color}"><div class="wh"><span class="we">${m.emoji}</span><span class="wt"><b>${mi+1}. ${esc(m.title)}</b><small>${esc(m.sub)}</small></span><span class="wc">${complete?'🏁 ':''}${d}/${n}</span></div>`;
    const rh=74;const pad=Math.max(46,Math.min(62,W/cols/2));const rowsN=Math.ceil(n/cols);const H=rowsN*rh+8;const step=(W-2*pad)/(cols-1);
    const pts=[];for(let i=0;i<n;i++){const r=Math.floor(i/cols);let c=i%cols;if(r%2)c=cols-1-c;pts.push({x:pad+c*step,y:28+r*rh});}
    let svg=`<svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">`;
    for(let i=0;i<n-1;i++){const a=pts[i],b=pts[i+1];const ds=S.done[dkey(mi,i)]&&S.done[dkey(mi,i+1)];
      const st=`stroke="${ds?m.color:'#cfcfcf'}" stroke-width="6" fill="none" stroke-linecap="round"${ds?'':' stroke-dasharray="1 10"'}`;
      if(a.y===b.y)svg+=`<line x1="${a.x}" y1="${a.y}" x2="${b.x}" y2="${b.y}" ${st}/>`;
      else{const side=a.x>W/2?1:-1;const cx=a.x+side*(pad-6);svg+=`<path d="M${a.x},${a.y} C${cx},${a.y} ${cx},${b.y} ${b.x},${b.y}" ${st}/>`;}}
    pts.forEach((p,i)=>{const done=S.done[dkey(mi,i)];const isNext=nx&&nx.m===mi&&nx.s===i;const cur=S.mod===mi&&S.step===i;const r=isNext?17:14;
      const t=m.lessons[i].title;const mx=Math.max(10,Math.floor(step/5.6));const short=t.length>mx?t.slice(0,mx-1)+'…':t;
      svg+=`<g class="node${isNext?' next':''}" data-m="${mi}" data-s="${i}"><title>${esc(t)}${done?' ✓':''}</title>${isNext?`<circle class="halo" cx="${p.x}" cy="${p.y}" r="${r+7}" fill="#f4b400"/>`:''}${cur?`<circle cx="${p.x}" cy="${p.y}" r="${r+5}" fill="none" stroke="${m.color}" stroke-width="2" stroke-dasharray="3 3"/>`:''}<circle cx="${p.x}" cy="${p.y}" r="${r}" fill="${done?m.color:isNext?'#fff8e1':'#fff'}" stroke="${done?m.color:isNext?'#f4b400':'#c8c8c8'}" stroke-width="3"/><text x="${p.x}" y="${p.y+4.5}" text-anchor="middle" font-size="${isNext?15:12}" font-weight="700" fill="${done?'#fff':isNext?'#b8860b':'#777'}">${done?'✓':isNext?'★':i+1}</text><text x="${p.x}" y="${p.y+r+14}" text-anchor="middle" font-size="9.5" fill="${isNext?'#8a6d00':'#666'}" font-weight="${isNext?700:400}">${esc(short)}</text></g>`;});
    if(complete){const L=pts[n-1];const fx=L.x>W/2?L.x-30:L.x+30;svg+=`<text x="${fx}" y="${L.y+6}" text-anchor="middle" font-size="18">🏁</text>`;}
    h+=svg+'</svg></div>';
  });
  return h;
}
function bindMap(el,after){el.querySelectorAll('.node').forEach(g=>g.onclick=()=>{after&&after();goTo(+g.dataset.m,+g.dataset.s);});el.querySelectorAll('.world[data-mi]').forEach(w=>{const mi=+w.dataset.mi;if(MODULES[mi].intro){const h=w.querySelector('.wh');h.style.cursor='pointer';h.title='About this case';h.onclick=()=>{after&&after();showIntro(mi,true);};}});}
function renderMapTab(body){
  const nx=nextLesson();const t=totalLessons(),d=totalDone();
  body.innerHTML=`<div class="maphead"><div class="prog"><span><b>Your learning path</b></span><span>${d}/${t} lessons · ${Math.round(d/t*100)}%</span></div><div class="bar"><i style="width:${d/t*100}%"></i></div>
   ${nx?`<div class="nextcard"><span class="ns">★</span><span class="nt"><small>NEXT UP</small><b>${MODULES[nx.m].emoji} ${esc(MODULES[nx.m].lessons[nx.s].title)}</b><small>${esc(MODULES[nx.m].title)} · lesson ${nx.s+1}</small></span><button class="btn pri sm" id="mapGo">Go ▶</button></div>`:'<div class="nextcard"><span class="ns">🏆</span><span class="nt"><b>Path complete!</b><small>Every lesson done. Legendary.</small></span></div>'}
   <div class="legend"><span><i class="lg d"></i>Done</span><span><i class="lg n"></i>Next</span><span><i class="lg t"></i>To do</span><button class="btn sm" id="bigMap">⤢ Big map</button></div></div>${mapHTML(320,4)}`;
  bindMap(body);
  if($('mapGo'))$('mapGo').onclick=()=>goTo(nx.m,nx.s);
  $('bigMap').onclick=()=>{const dd=dlg({title:'🗺️ Learning path',width:Math.min(980,window.innerWidth-40),body:`<div class="bigmap">${mapHTML(Math.min(900,window.innerWidth-90),8)}</div>`,buttons:[{label:'Close',pri:true}]});bindMap(dd,()=>dd.close());};
  setTimeout(()=>{const nn=body.querySelector('.node.next');if(nn){const r=nn.getBoundingClientRect(),br=body.getBoundingClientRect();if(r.top>br.bottom-40||r.top<br.top+190)body.scrollTop+=r.top-br.top-260;}},30);
}

/* ================= achievements ================= */
const anyCell=fn=>S.wb.order.some(n=>Object.values(S.wb.sheets[n].cells).some(fn));
const modComplete=id=>{const i=MODULES.findIndex(m=>m.id===id);return i>=0&&modDone(i)===MODULES[i].lessons.length;};
const ACH=[
 {id:'first',e:'👣',t:'First Steps',d:'Complete your first lesson.',test:()=>totalDone()>=1},
 {id:'formula',e:'🧮',t:'Formula Rookie',d:'Write your first formula (anything starting with =).',test:()=>anyCell(c=>c.raw&&c.raw[0]==='=')},
 {id:'five',e:'🖐️',t:'High Five',d:'Complete 5 lessons.',test:()=>totalDone()>=5},
 {id:'twenty',e:'🚀',t:'Lift Off',d:'Complete 20 lessons.',test:()=>totalDone()>=20},
 {id:'half',e:'⛰️',t:'Halfway Hero',d:'Complete half of all lessons.',test:()=>totalDone()>=totalLessons()/2},
 {id:'legend',e:'👑',t:'Excel Legend',d:'Complete every single lesson.',test:()=>totalDone()===totalLessons()},
 {id:'m_basics',e:'🌱',t:'Cell Starter',d:'Finish “Excel basics”.',test:()=>modComplete('basics')},
 {id:'m_tour',e:'🧭',t:'Ribbon Explorer',d:'Finish the ribbon tour.',test:()=>modComplete('tour')},
 {id:'m_bobs',e:'🍔',t:'Burger of the Day',d:"Finish the Bob's Burgers case.",test:()=>modComplete('bobs')},
 {id:'m_bakery',e:'🐞',t:'Lucky Charm',d:'Finish the Miraculous bakery case.',test:()=>modComplete('bakery')},
 {id:'m_bugle',e:'🕷️',t:'Friendly Neighbourhood Bookkeeper',d:'Finish the Daily Bugle invoices case.',test:()=>modComplete('bugle')},
 {id:'m_income',e:'📈',t:'Bottom Line Boss',d:'Build the full income statement.',test:()=>modComplete('income')},
 {id:'m_camp',e:'🔱',t:'Demigod of Data',d:'Finish the Camp Half-Blood store case.',test:()=>modComplete('camp')},
 {id:'m_sales',e:'🔍',t:'Data Detective',d:'Finish the sales data analysis.',test:()=>modComplete('sales')},
 {id:'m_arconia',e:'🎙️',t:'Case Closed',d:'Solve the Arconia ledger mystery.',test:()=>modComplete('arconia')},
 {id:'m_hollywood',e:'🎭',t:'Showstopper',d:'Finish the Hollywood Arts showcase case.',test:()=>modComplete('hollywood')},
 {id:'m_loans',e:'💰',t:'Money Master',d:'Finish loans & investments.',test:()=>modComplete('loans')},
 {id:'dollar',e:'💲',t:'Dollar Sign Defender',d:'Use an absolute reference ($) in a formula.',test:()=>anyCell(c=>c.raw&&c.raw[0]==='='&&c.raw.includes('$'))},
 {id:'undo',e:'⏪',t:'Time Traveller',d:'Use Undo (Ctrl+Z).',test:()=>!!S.flags.undo},
 {id:'ninja',e:'🥷',t:'Shortcut Ninja',d:'Use 5 different Ctrl keyboard shortcuts.',test:()=>(S.flags.sc||[]).length>=5},
 {id:'chart',e:'📊',t:'Chart Topper',d:'Create a chart.',test:()=>S.wb.order.some(n=>S.wb.sheets[n].charts.length)},
 {id:'pivot',e:'🌀',t:'Pivot Pro',d:'Create a PivotTable.',test:()=>(S.wb.pivots||[]).length>0},
 {id:'goal',e:'🎯',t:'Goal Getter',d:'Solve something with Goal Seek.',test:()=>!!S.flags.goalseek},
 {id:'name',e:'🏷️',t:'Name Dropper',d:'Give a cell a name (Define Name).',test:()=>Object.keys(S.wb.names||{}).length>0},
 {id:'oops',e:'💥',t:'Oops!',d:'Make your first error like #DIV/0! — everyone does.',test:()=>!!S.flags.err},
 {id:'audit',e:'🩺',t:'Formula Doctor',d:'Use Error Checking, Evaluate Formula or Trace arrows.',test:()=>!!(S.flags.audit||S.flags.traced)},
 {id:'style',e:'🎨',t:'Style Icon',d:'Use Format Painter, Cell Styles or Format as Table.',test:()=>!!S.flags.style},
 {id:'filter',e:'⏷',t:'Filter Fan',d:'Filter a list to show only some rows.',test:()=>!!S.flags.filtered},
 {id:'note',e:'🗒️',t:'Note Taker',d:'Add a note to a cell.',test:()=>anyCell(c=>!!c.note)},
 {id:'lock',e:'🔒',t:'Lock It Down',d:'Protect a sheet.',test:()=>!!S.flags.protected},
 {id:'freeze',e:'❄️',t:'Let It Go',d:'Freeze panes so headings stay put.',test:()=>S.wb.order.some(n=>S.wb.sheets[n].freeze)},
 {id:'search',e:'🔎',t:'Search Party',d:'Find a command with the Search box.',test:()=>!!S.flags.searched},
 {id:'sandbox',e:'🏗️',t:'Free Builder',d:'Fill 15+ cells (with at least one formula) on the Sandbox sheet.',test:()=>{const c=Object.values((S.wb.sheets.Sandbox||{cells:{}}).cells).filter(x=>x.raw);return c.length>=15&&c.some(x=>x.raw[0]==='=');}},
];
/* ================= v9: flat badge art (black · green · white) ================= */
const BI={
 first:'<path d="M7 3c2 0 3 2 3 5s-1 5-3 5-3-2-3-5 1-5 3-5z"/><path d="M5 16h4"/><path d="M17 8c2 0 3 2 3 5s-1 5-3 5-3-2-3-5 1-5 3-5z"/><path d="M15 21h4"/>',
 formula:'<text x="12" y="16.5" text-anchor="middle" font-family="Georgia,serif" font-style="italic" font-weight="700" font-size="13" fill="#fff" stroke="none">fx</text>',
 five:'<path d="M12 2l2.9 6.2 6.6.8-4.9 4.6 1.3 6.6L12 17l-5.9 3.2 1.3-6.6L2.5 9l6.6-.8z"/><text x="12" y="14.6" text-anchor="middle" font-family="Segoe UI,Arial" font-weight="800" font-size="7.5" fill="#fff" stroke="none">5</text>',
 twenty:'<path d="M12 2c3 2 5 6 4 12H8C7 8 9 4 12 2z"/><circle cx="12" cy="9" r="1.6" fill="#111"/><path d="M8 14l-3 3 3 1M16 14l3 3-3 1M10 18l2 4 2-4"/>',
 half:'<circle cx="12" cy="12" r="9"/><path d="M12 3a9 9 0 0 1 0 18z" fill="#fff"/>',
 legend:'<path d="M3 8l4 4 5-7 5 7 4-4-2 11H5z"/><path d="M5 19h14"/><circle cx="12" cy="14" r="1.5" fill="#111" stroke="none"/>',
 m_basics:'<path d="M12 21v-9"/><path d="M12 12c0-4 3-6 7-6 0 4-3 6-7 6z" fill="#fff"/><path d="M12 14c0-3-2-5-6-5 0 3 2 5 6 5z"/><path d="M7 21h10"/>',
 m_tour:'<circle cx="12" cy="12" r="9"/><path d="M15.5 8.5l-2 5-5 2 2-5z" fill="#fff"/><circle cx="12" cy="12" r="1" fill="#111" stroke="none"/>',
 m_bobs:'<path d="M4 11a8 6 0 0 1 16 0z" fill="#fff"/><path d="M3 14h18" stroke="#111" stroke-width="3"/><path d="M3.5 14.2h17"/><path d="M4 17h16a0 0 0 0 1 0 0 3 3 0 0 1-3 3H7a3 3 0 0 1-3-3z"/><path d="M9 8h.01M13 7h.01M15 9h.01" stroke="#217346" stroke-width="2"/>',
 m_bakery:'<path d="M12 6a7 8 0 0 1 7 8 7 7 0 0 1-14 0 7 8 0 0 1 7-8z" fill="#fff"/><path d="M12 6v15" stroke="#111"/><circle cx="9" cy="12" r="1.4" fill="#111" stroke="none"/><circle cx="15" cy="12" r="1.4" fill="#111" stroke="none"/><circle cx="8.5" cy="16" r="1.2" fill="#111" stroke="none"/><circle cx="15.5" cy="16" r="1.2" fill="#111" stroke="none"/><path d="M9 6L7 3M15 6l2-3"/>',
 m_bugle:'<path d="M12 3v18M3 12h18M5.6 5.6l12.8 12.8M18.4 5.6L5.6 18.4"/><path d="M12 7l3.5 1.5L17 12l-1.5 3.5L12 17l-3.5-1.5L7 12l1.5-3.5z"/><path d="M12 10.5l1 .5.5 1-.5 1-1 .5-1-.5-.5-1 .5-1z"/>',
 m_income:'<path d="M3 20h18"/><path d="M4 16l5-5 4 3 7-8"/><path d="M15 6h5v5"/>',
 m_camp:'<path d="M12 22V6"/><path d="M6 4v5a6 6 0 0 0 12 0V4"/><path d="M12 3l-1.5 3h3z" fill="#fff"/><path d="M6 4l-1.2 2.5M6 4l1.2 2.5M18 4l-1.2 2.5M18 4l1.2 2.5"/><path d="M9 18h6"/>',
 m_sales:'<circle cx="10" cy="10" r="6"/><path d="M14.5 14.5L21 21" stroke-width="3"/><path d="M7.5 12V10M10 12V8M12.5 12V9.5"/>',
 m_arconia:'<rect x="9" y="2.5" width="6" height="11" rx="3" fill="#fff"/><path d="M6 11a6 6 0 0 0 12 0"/><path d="M12 17v4M8.5 21h7"/><path d="M9 6h6M9 9h6" stroke="#111" stroke-width="1"/>',
 m_hollywood:'<path d="M4 4h10v7a5 5 0 0 1-10 0z" fill="#fff"/><path d="M6.5 8h1.5M10 8h1.5" stroke="#111"/><path d="M7 12a2.5 2 0 0 0 4 0" stroke="#111"/><path d="M14 9h6v6a5 5 0 0 1-8.6 3.5"/><path d="M15.5 12.5h1M18 12.5h1M16 16.5a2.2 1.6 0 0 1 3 0"/>',
 m_loans:'<ellipse cx="12" cy="6" rx="7" ry="2.5" fill="#fff"/><path d="M5 6v4c0 1.4 3.1 2.5 7 2.5s7-1.1 7-2.5V6"/><path d="M5 10v4c0 1.4 3.1 2.5 7 2.5s7-1.1 7-2.5v-4"/><path d="M5 14v4c0 1.4 3.1 2.5 7 2.5s7-1.1 7-2.5v-4"/>',
 dollar:'<path d="M12 2v20"/><path d="M17 6.5C16 5 14.2 4.5 12 4.5c-2.8 0-5 1.3-5 3.5 0 5 10 3 10 8 0 2.2-2.2 3.5-5 3.5-2.4 0-4.3-.7-5.2-2.3"/>',
 undo:'<path d="M9 14L4 9l5-5"/><path d="M4 9h10a6 6 0 0 1 0 12h-3"/>',
 ninja:'<rect x="2" y="6" width="20" height="12" rx="2"/><path d="M6 10h.01M9 10h.01M12 10h.01M15 10h.01M18 10h.01M7 14h10" stroke-width="2.4"/>',
 chart:'<path d="M3 21h18"/><rect x="5" y="12" width="3.5" height="9" fill="#fff"/><rect x="10.25" y="7" width="3.5" height="14" fill="#fff"/><rect x="15.5" y="3" width="3.5" height="18" fill="#fff"/>',
 pivot:'<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M9 3v18"/><path d="M13 13h4v4" /><path d="M17 13l-4 4"/>',
 goal:'<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1.6" fill="#fff"/><path d="M12 12l7-7M16 5h3v3"/>',
 name:'<path d="M3 12V4h8l10 10-8 8z"/><circle cx="7.5" cy="8.5" r="1.6" fill="#fff"/>',
 oops:'<path d="M12 3l10 18H2z"/><path d="M12 10v5" stroke-width="2.6"/><path d="M12 18h.01" stroke-width="3"/>',
 audit:'<rect x="4" y="4" width="16" height="16" rx="3"/><path d="M12 8v8M8 12h8" stroke-width="3"/>',
 style:'<path d="M14 3l7 7-6 6-7-7z" fill="#fff"/><path d="M8 9l-4 4a3 3 0 0 0 4 4l4-4"/><path d="M4 20l2-2"/>',
 filter:'<path d="M3 4h18l-7 9v6l-4 2v-8z" fill="#fff"/>',
 note:'<path d="M4 4h16v11l-5 5H4z" fill="#fff"/><path d="M15 20v-5h5"/><path d="M7.5 9h9M7.5 12.5h5" stroke="#111"/>',
 lock:'<rect x="5" y="10" width="14" height="11" rx="2" fill="#fff"/><path d="M8 10V7a4 4 0 0 1 8 0v3"/><circle cx="12" cy="15.5" r="1.6" fill="#111" stroke="none"/>',
 freeze:'<path d="M12 2v20M3.3 7l17.4 10M3.3 17L20.7 7"/><path d="M9.5 3.5L12 6l2.5-2.5M9.5 20.5L12 18l2.5 2.5M3.5 10.5l3.5-.5-1-3.4M20.5 13.5l-3.5.5 1 3.4M3.5 13.5l3.5.5-1 3.4M20.5 10.5l-3.5-.5 1-3.4"/>',
 search:'<rect x="2" y="7" width="20" height="10" rx="5"/><circle cx="8" cy="12" r="2.3"/><path d="M9.7 13.7l1.6 1.6"/><path d="M13.5 12h5" stroke="#111" stroke-width="2"/>',
 sandbox:'<rect x="3" y="13" width="8" height="8" fill="#fff"/><rect x="13" y="13" width="8" height="8"/><rect x="8" y="3" width="8" height="8"/>'
};
function badgeSVG(id,state){
  // state: 'got' | 'locked' | 'mono'
  const ic=BI[id]||BI.first;
  const ring=state==='locked'?'#c9c9c9':'#111',fill=state==='locked'?'#f2f2f2':state==='mono'?'#111':'#217346';
  const ink=state==='locked'?'#b9b9b9':'#fff';
  let inner=ic;if(state==='locked')inner=ic.replace(/fill="#fff"/g,'fill="#e3e3e3"').replace(/#111/g,'#c9c9c9').replace(/fill="#fff" stroke="none"/g,'fill="#c9c9c9" stroke="none"');
  if(state==='mono')inner=ic.replace(/#217346/g,'#111');
  return `<svg viewBox="0 0 64 64" class="bsvg" aria-hidden="true"><circle cx="32" cy="32" r="29" fill="${fill}" stroke="${ring}" stroke-width="3"${state==='locked'?' stroke-dasharray="4 4"':''}/>${state!=='locked'?'<circle cx="32" cy="32" r="24" fill="none" stroke="#fff" stroke-opacity=".28" stroke-width="1.5"/>':''}<g transform="translate(16 16) scale(1.333)" fill="none" stroke="${ink}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" style="color:${ink}">${inner.replace(/fill="#fff"/g,state==='locked'?'fill="#e3e3e3"':'fill="#fff"')}</g></svg>`;
}

const achQueue=[];let achShowing=false;
function checkAch(silent){
  let changed=false;
  for(const a of ACH){if(S.ach[a.id])continue;let ok=false;try{ok=a.test();}catch(e){}if(ok){S.ach[a.id]=Date.now();changed=true;if(!silent)achQueue.push(a);}}
  if(changed){$('badgeTab').textContent=`🏆 ${Object.keys(S.ach).length}`;if(coachTab==='badges')renderCoach();save();}
  if(!achShowing)nextAch();
}
function nextAch(){
  if(document.querySelector('.introwrap')&&achQueue.length){achShowing=true;setTimeout(nextAch,600);return;}
  const a=achQueue.shift();if(!a){achShowing=false;return;}achShowing=true;
  const L=$('achLayer');const conf=Array.from({length:26},(_,i)=>`<i style="left:${Math.random()*100}%;background:${['#111','#444','#777','#aaa','#111','#ccc'][i%6]};animation-delay:${Math.random()*0.3}s;transform:rotate(${Math.random()*360}deg)"></i>`).join('');
  L.innerHTML=`<div class="achpop"><div class="confetti">${conf}</div><div class="medal">${badgeSVG(a.id,'mono')}</div><div><small>ACHIEVEMENT UNLOCKED</small><b>${esc(a.t)}</b><span>${esc(a.d)}</span></div></div>`;
  setTimeout(()=>{const p=L.querySelector('.achpop');if(p)p.classList.add('out');},3200);
  setTimeout(()=>{L.innerHTML='';nextAch();},3700);
}
function renderBadges(body){
  const n=Object.keys(S.ach).length;
  body.innerHTML=`<div class="prog"><span><b>Achievements</b></span><span>${n} / ${ACH.length} unlocked</span></div><div class="bar"><i style="width:${n/ACH.length*100}%;background:#217346"></i></div>
  <div class="badges">${ACH.map(a=>{const got=S.ach[a.id];return `<div class="badge ${got?'got':''}" title="${esc(a.d)}"><div class="bm">${badgeSVG(a.id,got?'got':'locked')}</div><b>${esc(a.t)}</b><small>${esc(a.d)}</small>${got?`<small class="when">${new Date(got).toLocaleDateString('en-GB',{day:'numeric',month:'short'})}</small>`:''}</div>`;}).join('')}</div>`;
}

const CHEAT=`<div class="cheat">
<h3>Words to know</h3><table>
<tr><td><b>Workbook</b></td><td>The whole Excel file.</td></tr>
<tr><td><b>Worksheet</b></td><td>One tab/page in the workbook.</td></tr>
<tr><td><b>Cell / Range</b></td><td><code>B4</code> is a cell; <code>B4:D7</code> is a range (block).</td></tr>
<tr><td><b>Formula / Function</b></td><td>A calculation starting with <code>=</code>; a function is a ready-made one like <code>SUM</code>.</td></tr>
<tr><td><b>Relative ref</b></td><td><code>B4</code> — changes when copied.</td></tr>
<tr><td><b>Absolute ref</b></td><td><code>$B$4</code> — stays locked when copied. Press <kbd>F4</kbd>.</td></tr>
<tr><td><b>Fill handle</b></td><td>Small square at a selection’s corner — drag to copy.</td></tr></table>
<h3>Everyday formulas</h3><table>
<tr><td><code>=SUM(B4:B7)</code></td><td>Total</td></tr>
<tr><td><code>=AVERAGE / MIN / MAX</code></td><td>Average / smallest / largest</td></tr>
<tr><td><code>=ROUND(B5,2)</code></td><td>Round to 2 decimals</td></tr>
<tr><td><code>=IF(B14>0,"Profit","Loss")</code></td><td>Decision</td></tr>
<tr><td><code>=SUMIF(B:B,"North",F:F)</code></td><td>Add up matching rows</td></tr>
<tr><td><code>=COUNTIF(C:C,"Latte")</code></td><td>Count matching rows</td></tr>
<tr><td><code>=VLOOKUP(C2,$H$2:$I$4,2,FALSE)</code></td><td>Look up a value in a table</td></tr>
<tr><td><code>=XLOOKUP(C2,H:H,I:I)</code></td><td>Modern lookup</td></tr>
<tr><td><code>=SUBTOTAL(9,F2:F13)</code></td><td>Sum of visible (filtered) rows</td></tr>
<tr><td><code>=IFERROR(x,0)</code></td><td>Hide an error</td></tr></table>
<h3>Finance functions</h3><table>
<tr><td><code>=PMT(rate,nper,pv)</code></td><td>Loan payment per period</td></tr>
<tr><td><code>=FV(rate,nper,pmt,pv)</code></td><td>Future value of savings</td></tr>
<tr><td><code>=PV(rate,nper,pmt)</code></td><td>Present value</td></tr>
<tr><td><code>=NPV(rate,CF1:CFn)+CF0</code></td><td>Net present value</td></tr>
<tr><td><code>=IRR(CF0:CFn)</code></td><td>Internal rate of return</td></tr>
<tr><td><code>=RATE(nper,pmt,pv)</code></td><td>Interest rate per period</td></tr>
<tr><td><code>=SLN(cost,salvage,life)</code></td><td>Straight-line depreciation</td></tr>
<tr><td><code>=DDB(cost,salvage,life,period)</code></td><td>Reducing-balance depreciation</td></tr></table>
<p style="font-size:12px;color:#555">Monthly loan? Divide the annual rate by 12 and multiply years by 12.</p>
<h3>Keyboard shortcuts</h3><table>
<tr><td><kbd>Enter</kbd> / <kbd>Tab</kbd></td><td>Confirm &amp; move down / right</td></tr>
<tr><td><kbd>Esc</kbd></td><td>Cancel typing</td></tr>
<tr><td><kbd>F2</kbd></td><td>Edit the cell</td></tr>
<tr><td><kbd>F4</kbd> (while typing)</td><td>Add/cycle $ signs</td></tr>
<tr><td><kbd>Alt</kbd>+<kbd>=</kbd></td><td>AutoSum</td></tr>
<tr><td><kbd>Ctrl</kbd>+<kbd>C</kbd> / <kbd>X</kbd> / <kbd>V</kbd></td><td>Copy / Cut / Paste</td></tr>
<tr><td><kbd>Ctrl</kbd>+<kbd>Z</kbd> / <kbd>Y</kbd></td><td>Undo / Redo</td></tr>
<tr><td><kbd>Ctrl</kbd>+<kbd>D</kbd> / <kbd>R</kbd></td><td>Fill down / right</td></tr>
<tr><td><kbd>Ctrl</kbd>+<kbd>1</kbd></td><td>Format Cells</td></tr>
<tr><td><kbd>Ctrl</kbd>+<kbd>B</kbd> / <kbd>I</kbd> / <kbd>U</kbd></td><td>Bold / Italic / Underline</td></tr>
<tr><td><kbd>Ctrl</kbd>+<kbd>Shift</kbd>+<kbd>L</kbd></td><td>Filter on/off</td></tr>
<tr><td><kbd>Ctrl</kbd>+<kbd>&#96;</kbd></td><td>Show formulas</td></tr>
<tr><td><kbd>Ctrl</kbd>+<kbd>;</kbd></td><td>Today’s date</td></tr>
<tr><td><kbd>Ctrl</kbd>+arrow</td><td>Jump to the edge of the data</td></tr>
<tr><td><kbd>Ctrl</kbd>+<kbd>A</kbd></td><td>Select the whole table</td></tr>
<tr><td><kbd>Ctrl</kbd>+<kbd>F</kbd> / <kbd>H</kbd></td><td>Find / Replace</td></tr>
<tr><td><kbd>F5</kbd></td><td>Go To</td></tr>
<tr><td><kbd>Shift</kbd>+<kbd>F3</kbd></td><td>Insert Function</td></tr></table>
<h3>Error messages</h3><table>
<tr><td><code>#DIV/0!</code></td><td>Dividing by zero / an empty cell</td></tr>
<tr><td><code>#NAME?</code></td><td>Misspelled function or name</td></tr>
<tr><td><code>#VALUE!</code></td><td>Maths on text</td></tr>
<tr><td><code>#REF!</code></td><td>Points to a deleted cell</td></tr>
<tr><td><code>#N/A</code></td><td>Lookup didn’t find a match</td></tr>
<tr><td><code>#####</code></td><td>Column too narrow — widen it (double-click the column edge)</td></tr></table>
<h3>Good habits for finance work</h3><table>
<tr><td>Inputs vs formulas</td><td>Keep assumptions (rates, prices) in their own cells, coloured as inputs. Never type numbers inside formulas.</td></tr>
<tr><td>Check totals</td><td>Use the status bar or a quick SUM to cross-check.</td></tr>
<tr><td>Document</td><td>Notes on cells, clear sheet names, a title on every sheet.</td></tr></table>
<p style="color:#888;font-size:11.5px;margin-top:12px">On a Mac use <kbd>⌘ Cmd</kbd> instead of <kbd>Ctrl</kbd>.</p></div>`;

/* ---------- startup ---------- */
document.querySelectorAll('.coachtabs button[data-ct]').forEach(b=>b.onclick=()=>setCoachTab(b.dataset.ct));
$('hideCoach').onclick=()=>{$('coach').classList.add('hidden');setTimeout(renderSel,0);};
$('coachOpen').onclick=showCoach;
$('labelBtn').onclick=()=>{const on=document.body.classList.toggle('labels');$('labelBtn').classList.toggle('on',on);$('labelBtn').textContent=on?'🏷️ Hide labels':'🏷️ Show labels';if(on){S.labelsSeen=true;afterChange();}};
let resetArm=false;
$('resetBtn').onclick=()=>{if(!resetArm){resetArm=true;$('resetBtn').textContent='Click again to confirm';setTimeout(()=>{resetArm=false;$('resetBtn').textContent='⟲ Start over';},3000);return;}resetArm=false;$('resetBtn').textContent='⟲ Start over';startOver(true);};
$('resetMod').onclick=resetModuleSheet;
$('qaUndo').onclick=undo;$('qaRedo').onclick=redo;$('qaSave').onclick=()=>{save();toast('Saved ✓');};
$('sbNormal').onclick=()=>toast('Normal view');$('sbPrint').onclick=printPreview;
window.addEventListener('resize',()=>{renderSel();if(S.editing)placeEditor();});
document.querySelectorAll('.qa button').forEach(b=>b.onmousedown=e=>e.preventDefault());

if(!load()){S.wb=initWorkbook();S.cur='Basics';}
for(const n in SHEET_BUILDERS)if(!S.wb.sheets[n]){S.wb.sheets[n]=newSheet(SHEET_BUILDERS[n]());const i=S.wb.order.indexOf('Sandbox');S.wb.order.splice(i<0?S.wb.order.length:i,0,n);}
S.ach=S.ach||{};
S.wb.names=S.wb.names||{};
if(S.mod>=MODULES.length)S.mod=0;if(S.step>=MODULES[S.mod].lessons.length)S.step=0;
buildTabs();buildRibbon();fullRender();checkAch(true);renderCoach();

/* ================= v7: resizable lesson panel ================= */
(function(){
  const sp=$('vsplit'),coach=$('coach');let drag=null;
  const MIN=270,maxW=()=>Math.max(MIN,Math.min(760,window.innerWidth-420));
  const setW=w=>{w=Math.round(Math.max(MIN,Math.min(maxW(),w)));coach.style.width=w+'px';return w;};
  try{const w=+localStorage.getItem('xl-coachW');if(w)setW(w);}catch(e){}
  try{if(localStorage.getItem('xl-ribhidden')==='1'){document.body.classList.add('ribhidden');buildTabs();}}catch(e){}
  sp.addEventListener('pointerdown',e=>{e.preventDefault();sp.setPointerCapture(e.pointerId);drag={x:e.clientX,w:coach.offsetWidth};sp.classList.add('drag');document.body.classList.add('resizing');});
  sp.addEventListener('pointermove',e=>{if(!drag)return;setW(drag.w+(drag.x-e.clientX));});
  const end=()=>{if(!drag)return;drag=null;sp.classList.remove('drag');document.body.classList.remove('resizing');try{localStorage.setItem('xl-coachW',coach.offsetWidth);}catch(e){}renderSel();fitRibbon();};
  sp.addEventListener('pointerup',end);sp.addEventListener('pointercancel',end);
  sp.addEventListener('dblclick',()=>{coach.style.width='';try{localStorage.removeItem('xl-coachW');}catch(e){}renderSel();toast('Lesson panel back to normal width');});
  window.addEventListener('resize',()=>{if(coach.style.width)setW(coach.offsetWidth);});
  const obs=new MutationObserver(()=>sp.classList.toggle('off',coach.classList.contains('hidden')));obs.observe(coach,{attributes:true,attributeFilter:['class']});
})();

/* ================= v7: pastel labels ================= */
var PASTEL={'★':['#efe8ff','#b9a6f0'],'1':['#dff5ea','#8fd4b1'],'2':['#ffe9dc','#f5b48f'],'3':['#dceeff','#93c3ef'],'4':['#fff5cc','#ecd36a'],'5':['#ffe1ee','#f0a2c4'],'6':['#efe3ff','#c4a6ee'],'7':['#d8f5f2','#86d3c9'],'8':['#ffecd6','#f0bd82']};
function paintCallouts(){if(!PASTEL)return;document.querySelectorAll('.callout').forEach(c=>{const n=(c.querySelector('.n')||{}).textContent;const p=PASTEL[n]||PASTEL['1'];c.style.background=p[0];c.style.borderColor=p[1];const b=c.querySelector('.n');if(b){b.style.background=p[1];b.style.color='#fff';}});}
paintCallouts();

/* ================= v7: certificate ================= */
function certReady(){return totalDone()===totalLessons();}
function drawCertificate(cv,o){
  const W=1600,H=1130;cv.width=W;cv.height=H;const g=cv.getContext('2d');
  const GR='#217346',GD='#185c37',GL='#e9f3ee',GM='#c6e0cf',INK='#1f2a24',GRID='#e3e3e3',HDR='#f3f3f3';
  const SANS='"Segoe UI", Calibri, Arial, sans-serif',SERIF='"Playfair Display", Georgia, serif',SCRIPT='"Great Vibes", "Brush Script MT", cursive';
  g.textBaseline='middle';
  const T=(t,x,y,font,col,al)=>{g.font=font;g.fillStyle=col;g.textAlign=al||'left';g.fillText(t,x,y);};
  // ---- window chrome ----
  g.fillStyle=GR;g.fillRect(0,0,W,74);
  g.fillStyle='#fff';g.fillRect(18,11,22,22);g.fillStyle=GR;for(let i=0;i<3;i++)for(let j=0;j<3;j++)g.fillRect(21+i*6.5,14+j*6.5,4.5,4.5);
  T('Certificate of Completion.xlsx',W/2,22,`600 17px ${SANS}`,'#fff','center');
  ['File','Home','Insert','Page Layout','Formulas','Data','Review','View'].reduce((x,t)=>{g.font=`15px ${SANS}`;const w=g.measureText(t).width+28;
    if(t==='Home'){g.fillStyle='#f8f8f8';g.fillRect(x,46,w,28);T(t,x+w/2,60,`600 15px ${SANS}`,GR,'center');}else T(t,x+w/2,60,`15px ${SANS}`,'#fff','center');return x+w+2;},14);
  g.fillStyle='#f8f8f8';g.fillRect(0,74,W,44);g.fillStyle='#dadada';g.fillRect(0,117,W,1);
  // tidy toolbar chips
  const chip=(x,w,t,bold)=>{g.fillStyle='#fff';g.strokeStyle='#d0d0d0';g.lineWidth=1;g.fillRect(x,84,w,24);g.strokeRect(x+.5,84.5,w,24);T(t,x+8,96.5,`${bold?'700 ':''}14px ${SANS}`,'#333');return x+w+8;};
  let cx=18;cx=chip(cx,120,'Calibri ▾');cx=chip(cx,46,'14 ▾');cx+=10;['B','I','U'].forEach(t=>{T(t,cx+8,96.5,`${t==='B'?'700 ':''}${t==='I'?'italic ':''}16px ${SANS}`,'#333');cx+=28;});
  cx+=16;g.fillStyle='#ccc';g.fillRect(cx,84,1,24);cx+=18;T('RM   %   ,   .0→',cx,96.5,`600 14px ${SANS}`,'#333');cx+=150;g.fillStyle='#ccc';g.fillRect(cx,84,1,24);cx+=18;T('Σ AutoSum',cx,96.5,`14px ${SANS}`,'#333');
  T('✓ All lessons complete',W-24,96.5,`600 14px ${SANS}`,GR,'right');
  // formula bar
  g.fillStyle='#fff';g.fillRect(0,118,W,38);g.fillStyle='#dadada';g.fillRect(0,155,W,1);
  g.strokeStyle='#c8c8c8';g.strokeRect(10.5,124.5,96,26);T('D5',20,138,`15px ${SANS}`,'#222');
  T('fx',126,138,`italic 700 16px Georgia`,'#888');g.fillStyle='#ddd';g.fillRect(150,124,1,26);
  T(`=CONGRATULATIONS("${o.name||'Your Name'}")`,164,138,`15px Consolas, Menlo, monospace`,'#222');
  // ---- grid ----
  const RH=46,CH=28,TOP=156+CH,BOT=H-62;const colW=[54,138,138,138,138,138,138,138,138,138,138,60];
  const xs=[RH];colW.forEach(w=>xs.push(xs[xs.length-1]+w));const rh=38;const rows=Math.floor((BOT-TOP)/rh);
  const X=c=>xs[c],Y=r=>TOP+(r-1)*rh;
  const sel={c1:3,c2:8,r1:5,r2:7};
  g.fillStyle='#fff';g.fillRect(RH,TOP,W-RH,BOT-TOP);
  // headers
  g.fillStyle=HDR;g.fillRect(0,156,W,CH);g.fillRect(0,TOP,RH,BOT-TOP);
  for(let c=0;c<colW.length;c++){const on=c>=sel.c1&&c<=sel.c2;if(on){g.fillStyle='#d3e7da';g.fillRect(X(c),156,colW[c],CH);g.fillStyle=GR;g.fillRect(X(c),156+CH-3,colW[c],3);}
    T(String.fromCharCode(65+c),X(c)+colW[c]/2,156+CH/2,`${on?'700 ':''}14px ${SANS}`,on?GD:'#666','center');}
  for(let r=1;r<=rows;r++){const on=r>=sel.r1&&r<=sel.r2;if(on){g.fillStyle='#d3e7da';g.fillRect(0,Y(r),RH,rh);g.fillStyle=GR;g.fillRect(RH-3,Y(r),3,rh);}
    T(String(r),RH/2,Y(r)+rh/2,`${on?'700 ':''}14px ${SANS}`,on?GD:'#666','center');}
  g.strokeStyle=GRID;g.lineWidth=1;
  for(const x of xs){g.beginPath();g.moveTo(x+.5,156);g.lineTo(x+.5,BOT);g.stroke();}
  for(let r=0;r<=rows;r++){g.beginPath();g.moveTo(0,Y(r+1)+.5);g.lineTo(W,Y(r+1)+.5);g.stroke();}
  g.strokeStyle='#cfcfcf';g.beginPath();g.moveTo(0,156+CH+.5);g.lineTo(W,156+CH+.5);g.stroke();
  // merged cell helper
  const cell=(c1,c2,r1,r2,o2)=>{const x=X(c1),y=Y(r1),w=X(c2+1)-x,h=Y(r2+1)-y;o2=o2||{};
    g.fillStyle=o2.fill||'#fff';g.fillRect(x+1,y+1,w-1,h-1);
    if(o2.border){g.strokeStyle=o2.border;g.lineWidth=1;g.strokeRect(x+.5,y+.5,w,h);}
    if(o2.bottom){g.fillStyle=o2.bottom;g.fillRect(x,y+h-(o2.bw||2),w,o2.bw||2);}
    if(o2.text!=null){const al=o2.align||'center';const tx=al==='center'?x+w/2:al==='left'?x+14:x+w-14;T(o2.text,tx,y+h/2+(o2.dy||0),o2.font||`16px ${SANS}`,o2.color||INK,al);}
    return {x,y,w,h};};
  // title rows
  cell(1,10,2,2,{text:'C E R T I F I C A T E   O F   C O M P L E T I O N',font:`700 30px ${SANS}`,color:GR});
  cell(1,10,3,3,{text:'Excel Hands-On Practice  ·  Finance & Accounting Track',font:`18px ${SANS}`,color:'#666'});
  cell(1,10,4,4,{text:'This certifies that',font:`italic 22px ${SERIF}`,color:'#555'});
  // name (selected merged cell)
  const nm=o.name||'Your Name';const nb=cell(sel.c1,sel.c2,sel.r1,sel.r2,{fill:GL});
  let fs=78;g.font=`700 ${fs}px ${SERIF}`;while(g.measureText(nm).width>nb.w-60&&fs>36){fs-=2;g.font=`700 ${fs}px ${SERIF}`;}
  T(nm,nb.x+nb.w/2,nb.y+nb.h/2+4,`700 ${fs}px ${SERIF}`,INK,'center');
  g.strokeStyle=GR;g.lineWidth=4;g.strokeRect(nb.x,nb.y,nb.w,nb.h);g.fillStyle='#fff';g.fillRect(nb.x+nb.w-6,nb.y+nb.h-6,12,12);g.fillStyle=GR;g.fillRect(nb.x+nb.w-4,nb.y+nb.h-4,8,8);
  cell(1,10,8,8,{text:`has completed all ${o.total} lessons and mastered the spreadsheet skills every finance student needs.`,font:`19px ${SANS}`,color:'#444'});
  // stats table
  const st=[['Lessons',`${o.done} / ${o.total}`],['Modules',o.mods],['Badges',`${o.badges} / ${o.allBadges}`],['Completed',o.date]];
  st.forEach((s2,i)=>{const c1=2+i*2;cell(c1,c1+1,10,10,{fill:GR,text:s2[0].toUpperCase(),font:`700 15px ${SANS}`,color:'#fff',border:GD});
    cell(c1,c1+1,11,11,{fill:i%2?'#fff':GL,text:s2[1],font:`700 ${String(s2[1]).length>12?18:22}px ${SANS}`,color:INK,border:'#b8d8c5'});});
  g.fillStyle=GD;g.fillRect(X(2),Y(12)-2,X(10)-X(2),2);
  // skills table
  cell(2,9,13,13,{fill:GR,text:'SKILLS MASTERED',font:`700 15px ${SANS}`,color:'#fff',border:GD,align:'left'});
  const sk=['SUM & AutoSum','IF / AND logic','SUMIF & COUNTIF','PivotTables','Absolute $ refs','VLOOKUP / XLOOKUP','Sorting & filters','Charts','Accounting format','PMT, NPV & IRR','Goal Seek','Data validation'];
  sk.forEach((t,i)=>{const r=14+Math.floor(i/4),c1=2+(i%4)*2;const b=cell(c1,c1+1,r,r,{fill:r%2?GL:'#fff',border:'#d6e8dc'});
    T('✔',b.x+16,b.y+b.h/2,`700 16px ${SANS}`,GR);T(t,b.x+40,b.y+b.h/2+1,`16px ${SANS}`,'#333');});
  // signature + date
  const sig=cell(2,4,18,19,{bottom:'#555',bw:1.5});T(o.signer||'',sig.x+sig.w/2,sig.y+sig.h/2,`52px ${SCRIPT}`,INK,'center');
  cell(2,4,20,20,{text:'COACH',font:`600 13px ${SANS}`,color:'#888'});
  const dt=cell(7,9,18,19,{bottom:'#555',bw:1.5});T(o.date,dt.x+dt.w/2,dt.y+dt.h/2+4,`600 26px ${SERIF}`,INK,'center');
  cell(7,9,20,20,{text:'DATE',font:`600 13px ${SANS}`,color:'#888'});
  // seal as a floating object (between signature and date)
  const sx=(X(5)+X(7))/2,sy=Y(18)+38;
  g.save();g.translate(sx,sy);g.fillStyle=GD;for(let i=0;i<28;i++){g.rotate(Math.PI/14);g.beginPath();g.moveTo(0,-70);g.lineTo(10,-56);g.lineTo(-10,-56);g.fill();}
  g.beginPath();g.arc(0,0,60,0,Math.PI*2);g.fillStyle=GR;g.fill();g.strokeStyle='#fff';g.lineWidth=3;g.beginPath();g.arc(0,0,50,0,Math.PI*2);g.stroke();
  T('100%',0,-6,`800 30px ${SANS}`,'#fff','center');T('COMPLETE',0,20,`700 11px ${SANS}`,'#d7f0e0','center');g.restore();
  // ---- sheet tabs + status bar ----
  g.fillStyle=HDR;g.fillRect(0,BOT,W,34);g.fillStyle='#dadada';g.fillRect(0,BOT,W,1);
  T('◀  ▶',16,BOT+17,`12px ${SANS}`,'#999');
  [['Certificate',true],['Lessons',false],['Badges',false]].reduce((x,[t,on])=>{g.font=`${on?'700 ':''}15px ${SANS}`;const w=g.measureText(t).width+34;
    if(on){g.fillStyle='#fff';g.fillRect(x,BOT,w,32);g.fillStyle=GR;g.fillRect(x,BOT+29,w,3);}T(t,x+w/2,BOT+16,`${on?'700 ':''}15px ${SANS}`,on?GR:'#555','center');return x+w+4;},70);
  g.fillStyle='#f3f3f3';g.fillRect(0,H-28,W,28);g.fillStyle='#e3e3e3';g.fillRect(0,H-28,W,1);
  T('Ready',14,H-14,`13px ${SANS}`,'#444');
  T(`Average: 100%      Count: ${o.done}      Sum: ${o.done}`,W-170,H-14,`13px ${SANS}`,'#444','right');T('100%',W-20,H-14,`13px ${SANS}`,'#444','right');
  if(o.preview){g.save();g.translate(W/2,H/2+40);g.rotate(-0.3);g.textAlign='center';g.fillStyle='rgba(190,30,30,.12)';g.font=`900 150px ${SANS}`;g.fillText('PREVIEW',0,0);g.font=`700 30px ${SANS}`;g.fillText(`Finish all ${o.total} lessons to unlock`,0,90);g.restore();}
}
function roundRect(g,x,y,w,h,r){g.beginPath();g.moveTo(x+r,y);g.arcTo(x+w,y,x+w,y+h,r);g.arcTo(x+w,y+h,x,y+h,r);g.arcTo(x,y+h,x,y,r);g.arcTo(x,y,x+w,y,r);g.closePath();}
function showCertificate(){
  const ready=certReady();S.flags.cert=S.flags.cert||{name:'',signer:'Gatleen'};
  const w=document.createElement('div');w.className='certwrap';
  w.innerHTML=`<div class="certbox"><div class="certhead"><span style="font-size:22px">🎓</span><b>${ready?'Your certificate':'Certificate preview'}</b><button data-x>✕</button></div>
   <div class="certform"><label>Student name<input id="certName" maxlength="40" value="${esc(S.flags.cert.name)}" placeholder="Type her name"></label><label>Signed by (coach)<input id="certSigner" maxlength="40" value="${esc(S.flags.cert.signer)}"></label>${ready?'':`<span style="font-size:12px;color:#8a6d00;padding-bottom:6px">🔒 ${totalLessons()-totalDone()} lessons to go before it’s official.</span>`}</div>
   <div class="certimg"><img id="certImg" alt="Certificate"></div>
   <div class="certfoot"><small>Tip: right-click the certificate → “Save image as…” works everywhere.</small><button class="btn" data-print>🖨 Print</button><button class="btn pri" data-dl ${ready?'':'disabled'}>⬇ Download PNG</button></div></div>`;
  document.body.appendChild(w);
  const cv=document.createElement('canvas');
  const draw=()=>{S.flags.cert.name=$('certName').value.trim();S.flags.cert.signer=$('certSigner').value.trim();save();
    const d=new Date();drawCertificate(cv,{name:S.flags.cert.name,signer:S.flags.cert.signer,done:totalDone(),total:totalLessons(),mods:MODULES.filter((_,i)=>modDone(i)===MODULES[i].lessons.length).length+' / '+MODULES.length,badges:Object.keys(S.ach).length,allBadges:ACH.length,date:d.toLocaleDateString('en-GB',{day:'numeric',month:'long',year:'numeric'}),preview:!ready});
    $('certImg').src=cv.toDataURL('image/png');};
  draw();$('certName').oninput=draw;$('certSigner').oninput=draw;
  if(document.fonts&&document.fonts.load)Promise.all([document.fonts.load('80px "Great Vibes"'),document.fonts.load('700 80px "Playfair Display"'),document.fonts.load('italic 26px "Playfair Display"'),document.fonts.load('600 26px "Playfair Display"')]).then(draw,()=>{});
  w.querySelector('[data-x]').onclick=()=>w.remove();w.onclick=e=>{if(e.target===w)w.remove();};
  w.addEventListener('keydown',e=>{e.stopPropagation();if(e.key==='Escape')w.remove();});
  w.querySelector('[data-dl]').onclick=()=>{try{const a=document.createElement('a');a.href=cv.toDataURL('image/png');a.download=`Excel-Certificate-${(S.flags.cert.name||'student').replace(/\W+/g,'-')}.png`;document.body.appendChild(a);a.click();a.remove();toast('Downloading… if nothing happens, right-click the certificate → Save image as…');}catch(e){toast('Right-click the certificate → Save image as…');}};
  w.querySelector('[data-print]').onclick=()=>{try{const win=window.open('');if(!win)throw 0;win.document.write(`<img src="${cv.toDataURL('image/png')}" style="width:100%">`);win.document.close();win.focus();win.print();}catch(e){toast('Printing is blocked in this preview — right-click → Save image, then print it, or use the GitHub Pages version.');}};
  if(!S.flags.cert.name)setTimeout(()=>$('certName').focus(),50);
}
/* certificate card in Badges tab + auto-open when finished */
const _renderBadges=renderBadges;
renderBadges=function(body){_renderBadges(body);const ready=certReady();
  body.insertAdjacentHTML('afterbegin',`<div class="certcard"><span class="ci">🎓</span><div><b>${ready?'Your certificate is ready!':'Course certificate'}</b><br><small>${ready?'You finished every lesson. Open it, add your name and download it.':`Finish all ${totalLessons()} lessons to unlock it (${totalDone()} done). You can preview it now.`}</small></div><button class="btn ${ready?'pri':''} sm" id="openCert">${ready?'Open':'Preview'}</button></div>`);
  $('openCert').onclick=showCertificate;};
const _afterChange=afterChange;
afterChange=function(){_afterChange();if(certReady()&&!S.flags.certShown){S.flags.certShown=true;save();setTimeout(showCertificate,4200);}};
