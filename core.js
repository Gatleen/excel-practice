/* Excel practice — core: state, grid rendering, selection, editing, keyboard */
"use strict";
const {ROWS,COLS,colName,ref,parseRef,parseRange}=XL;
const $=id=>document.getElementById(id);
const esc=s=>String(s).replace(/[&<>"]/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[ch]));
const clone=o=>o==null?o:JSON.parse(JSON.stringify(o));

const S={
  wb:null,cur:'Basics',ar:0,ac:0,fr:0,fc:0,
  editing:false,editMode:'enter',lastInput:null,
  clip:null,undo:[],redo:[],
  showFormulas:false,arrows:[],highlight:[],zoom:100,
  mod:0,step:0,done:{},labelsSeen:false,tabsVisited:{},tab:'Home',showTargets:false,
  painter:null,showAllNotes:false,fbVisible:true,pick:null,flags:{},
  ctx:null,hidden:{},ach:{}
};
function sh(){return S.wb.sheets[S.cur];}
function newSheet(o){return Object.assign({cells:{},colW:Array(COLS).fill(88),merges:[],cf:[],charts:[],filter:null,freeze:null,protect:false,grid:true,headings:true,printGrid:false,printHead:false,printArea:null,orient:'portrait',margins:'normal',fit:false},o||{});}

/* ---------- context / hidden rows ---------- */
function plainCtx(sheet){return XL.makeCtx(S.wb,sheet||S.cur);}
function rowHiddenCalc(name,s,pctx){
  const out=new Set();const f=s.filter;if(!f||!f.crit)return out;
  const cols=Object.keys(f.crit).filter(k=>f.crit[k]);if(!cols.length)return out;
  for(let r=f.r1+1;r<=f.r2;r++){
    for(const k of cols){const c=+k;const v=XL.cellValue(pctx,name,r,c);const t=XL.display(v,s.cells[ref(r,c)]).text;if(!f.crit[k].includes(t)){out.add(r);break;}}
  }
  return out;
}
function computeHidden(){
  S.hidden={};const p=XL.makeCtx(S.wb,S.cur);
  for(const name of S.wb.order){const s=S.wb.sheets[name];if(s.filter&&s.filter.crit)S.hidden[name]=rowHiddenCalc(name,s,p);}
}
function mkctx(){const c=XL.makeCtx(S.wb,S.cur);c.hidden=(s,r)=>!!(S.hidden[s]&&S.hidden[s].has(r));return c;}
function val(r,c,sheet){return XL.cellValue(S.ctx||mkctx(),sheet||S.cur,r,c);}

/* ---------- undo / mutation guard ---------- */
function mut(scope){
  if(sh().protect&&scope!=='wb-free'){protectMsg();return false;}
  if(scope==='wb'||scope==='wb-free')S.undo.push({wb:JSON.stringify(S.wb),cur:S.cur});
  else S.undo.push({sheet:S.cur,data:JSON.stringify(sh()),names:JSON.stringify(S.wb.names)});
  if(S.undo.length>60)S.undo.shift();S.redo=[];
  return true;
}
function snapshotFor(u){return u.wb?{wb:JSON.stringify(S.wb),cur:S.cur}:{sheet:u.sheet,data:JSON.stringify(S.wb.sheets[u.sheet]||newSheet()),names:JSON.stringify(S.wb.names)};}
function restore(u){
  if(u.wb){S.wb=JSON.parse(u.wb);if(!S.wb.sheets[S.cur])S.cur=u.cur;}
  else{S.wb.sheets[u.sheet]=JSON.parse(u.data);S.wb.names=JSON.parse(u.names);if(S.cur!==u.sheet&&S.wb.sheets[u.sheet]){S.cur=u.sheet;}}
}
function undo(){if(S.editing){cancelEdit();return;}const u=S.undo.pop();if(u)S.flags.undo=true;if(!u){toast('Nothing to undo');return;}S.redo.push(snapshotFor(u));restore(u);fullRender();toast('Undone ↶');afterChange();}
function redo(){const u=S.redo.pop();if(!u){toast('Nothing to redo');return;}S.undo.push(snapshotFor(u));restore(u);fullRender();afterChange();}
function protectMsg(){S.flags.blocked=true;if(typeof afterChange==='function')setTimeout(afterChange,0);alertDlg('Protected sheet','🔒 The cell or chart you\'re trying to change is on a <b>protected sheet</b>.<br><br>To make a change, unprotect the sheet: <b>Review → Unprotect Sheet</b>.');}

/* ---------- grid build ---------- */
const grid=$('grid');let tds=[],trs=[],colTh=[],rowTh=[],colEls=[];
function buildGrid(){
  const s=sh();
  let h='<colgroup><col style="width:42px">'+s.colW.map(w=>`<col style="width:${w}px">`).join('')+'</colgroup><thead><tr><th class="corner" data-tip="Select All|Ctrl+A|Selects every cell on the sheet.">◢</th>';
  for(let c=0;c<COLS;c++)h+=`<th data-col="${c}">${colName(c)}<span class="rsz" data-rc="${c}"></span></th>`;
  h+='</tr></thead><tbody>';
  for(let r=0;r<ROWS;r++){h+=`<tr><th data-row="${r}">${r+1}</th>`;for(let c=0;c<COLS;c++)h+=`<td data-r="${r}" data-c="${c}"></td>`;h+='</tr>';}
  grid.innerHTML=h+'</tbody>';
  tds=[];trs=[...grid.tBodies[0].rows];
  trs.forEach(tr=>tds.push([...tr.querySelectorAll('td')]));
  colTh=[...grid.querySelectorAll('thead th[data-col]')];rowTh=[...grid.querySelectorAll('tbody th')];
  colEls=[...grid.querySelectorAll('col')].slice(1);
}
function applyFreeze(){
  const s=sh();
  grid.querySelectorAll('.frz').forEach(el=>{el.classList.remove('frz','frz-b','frz-r');el.style.position='';el.style.top='';el.style.left='';el.style.zIndex='';});
  colTh.forEach(th=>{th.style.left='';});rowTh.forEach(th=>{th.style.top='';});
  if(!s.freeze)return;
  const fr=s.freeze.r,fc=s.freeze.c;const theadH=grid.tHead.offsetHeight;
  let top=theadH;
  for(let r=0;r<fr;r++){
    const rowTop=top;
    for(let c=0;c<COLS;c++){const td=tds[r][c];td.classList.add('frz');td.style.position='sticky';td.style.top=rowTop+'px';td.style.zIndex=c<fc?4:3;if(r===fr-1)td.classList.add('frz-b');}
    const th=rowTh[r];th.classList.add('frz');th.style.position='sticky';th.style.top=rowTop+'px';th.style.zIndex=6;
    top+=trs[r].offsetHeight;
  }
  for(let c=0;c<fc;c++){
    const left=tds[0][c].offsetLeft;
    for(let r=0;r<ROWS;r++){const td=tds[r][c];td.classList.add('frz');td.style.position='sticky';td.style.left=left+'px';if(r>=fr)td.style.zIndex=3;if(c===fc-1)td.classList.add('frz-r');}
    colTh[c].style.left=left+'px';colTh[c].style.zIndex=7;
  }
}

/* ---------- text measuring ---------- */
const mctx=document.createElement('canvas').getContext('2d');
function textW(t,font){mctx.font=font;return mctx.measureText(t).width;}

/* ---------- merges ---------- */
function mergeAt(r,c,s){s=s||sh();return s.merges.find(m=>r>=m.r1&&r<=m.r2&&c>=m.c1&&c<=m.c2);}
function expandMerges(R){
  const s=sh();let changed=true;
  while(changed){changed=false;for(const m of s.merges){if(m.r1<=R.r2&&m.r2>=R.r1&&m.c1<=R.c2&&m.c2>=R.c1){if(m.r1<R.r1){R.r1=m.r1;changed=true;}if(m.r2>R.r2){R.r2=m.r2;changed=true;}if(m.c1<R.c1){R.c1=m.c1;changed=true;}if(m.c2>R.c2){R.c2=m.c2;changed=true;}}}}
  return R;
}

/* ---------- conditional formatting ---------- */
const CFSTYLE={red:{fill:'#ffc7ce',color:'#9c0006'},yellow:{fill:'#ffeb9c',color:'#9c5700'},green:{fill:'#c6efce',color:'#006100'}};
function cfFor(s){
  const out={};
  for(const rule of s.cf){
    const g=parseRange(rule.range);if(!g)continue;
    const vals=[];for(let r=g.r1;r<=g.r2;r++)for(let c=g.c1;c<=g.c2;c++){const v=val(r,c);vals.push({r,c,v});}
    const nums=vals.filter(x=>typeof x.v==='number').map(x=>x.v);
    const mx=Math.max(...nums),mn=Math.min(...nums),avg=nums.reduce((a,b)=>a+b,0)/(nums.length||1);
    const top=[...nums].sort((a,b)=>b-a).slice(0,rule.v1||10);const bottom=[...nums].sort((a,b)=>a-b).slice(0,rule.v1||10);
    const counts={};vals.forEach(x=>{if(x.v!=='')counts[String(x.v).toLowerCase()]=(counts[String(x.v).toLowerCase()]||0)+1;});
    for(const x of vals){
      const k=ref(x.r,x.c);const v=x.v;let st=null;const isN=typeof v==='number';
      switch(rule.type){
        case 'gt':if(isN&&v>rule.v1)st=CFSTYLE[rule.style];break;
        case 'lt':if(isN&&v<rule.v1)st=CFSTYLE[rule.style];break;
        case 'between':if(isN&&v>=rule.v1&&v<=rule.v2)st=CFSTYLE[rule.style];break;
        case 'eq':if(String(v).toLowerCase()===String(rule.v1).toLowerCase()||(isN&&v===Number(rule.v1)))st=CFSTYLE[rule.style];break;
        case 'neg':if(isN&&v<0)st={color:'#c00000'};break;
        case 'dup':if(v!==''&&counts[String(v).toLowerCase()]>1)st=CFSTYLE[rule.style];break;
        case 'top':if(isN&&top.includes(v))st=CFSTYLE[rule.style];break;
        case 'bottom':if(isN&&bottom.includes(v))st=CFSTYLE[rule.style];break;
        case 'above':if(isN&&v>avg)st=CFSTYLE[rule.style];break;
        case 'bars':if(isN&&mx>0){const p=Math.max(0,v)/mx*100;st={bar:`linear-gradient(90deg,${rule.color||'#63a6e0'} ${p}%,transparent ${p}%)`};}break;
        case 'scale':if(isN&&mx>mn){const t=(v-mn)/(mx-mn);st={fill:scaleColor(t)};}break;
      }
      if(st)out[k]=Object.assign(out[k]||{},st);
    }
  }
  return out;
}
function scaleColor(t){const a=[248,105,107],m=[255,235,132],b=[99,190,123];const lerp=(x,y,u)=>x.map((v,i)=>Math.round(v+(y[i]-v)*u));const c=t<.5?lerp(a,m,t*2):lerp(m,b,(t-.5)*2);return `rgb(${c.join(',')})`;}

/* ---------- render cells ---------- */
const BD={thin:'1px solid #000',thick:'2px solid #000',double:'3px double #000',medium:'2px solid #000'};
function fontOf(cell){return `${cell&&cell.i?'italic ':''}${cell&&cell.b?'bold ':''}${(cell&&cell.fs)||13}px ${(cell&&cell.ff)||'Segoe UI'}`;}
function renderCells(){
  computeHidden();S.ctx=mkctx();
  const s=sh();const cs=s.cells;const hid=S.hidden[S.cur]||new Set();
  grid.classList.toggle('nogrid',!s.grid);grid.classList.toggle('nohead',!s.headings);grid.classList.toggle('showf',S.showFormulas);
  trs.forEach((tr,r)=>tr.style.display=hid.has(r)?'none':'');
  const cf=s.cf.length?cfFor(s):{};
  const mtl={},minner={};
  s.merges.forEach(m=>{mtl[ref(m.r1,m.c1)]=m;for(let r=m.r1;r<=m.r2;r++)for(let c=m.c1;c<=m.c2;c++)if(r!==m.r1||c!==m.c1)minner[ref(r,c)]=m;});
  for(let r=0;r<ROWS;r++)for(let c=0;c<COLS;c++){
    const td=tds[r][c];const key=ref(r,c);const cell=cs[key];
    td.className='';td.style.cssText='';
    if(minner[key]){const tl=cs[ref(minner[key].r1,minner[key].c1)];td.innerHTML='';if(tl&&tl.fill)td.style.background=tl.fill;continue;}
    const v=XL.cellValue(S.ctx,S.cur,r,c);if(XL.isErr(v)&&cell&&cell.raw)S.flags.err=true;
    let d=(S.showFormulas&&cell&&cell.raw&&cell.raw[0]==='=')?{text:cell.raw,align:'left'}:XL.display(v,cell);
    const st=[];const cfs=cf[key];
    let fill=cell&&cell.fill;let color=(cell&&cell.color)||d.color;
    if(cfs){if(cfs.fill)fill=cfs.fill;if(cfs.color)color=cfs.color;}
    if(fill)td.style.background=fill;
    if(cfs&&cfs.bar)td.style.backgroundImage=cfs.bar;
    if(cell){if(cell.b)st.push('font-weight:700');if(cell.i)st.push('font-style:italic');if(cell.u)st.push('text-decoration:underline');if(cell.fs)st.push('font-size:'+cell.fs+'px');if(cell.ff)st.push('font-family:'+cell.ff);}
    if(color)st.push('color:'+color);
    // borders (own bottom/right + neighbour top/left)
    const bd=(cell&&cell.bd)||{};const below=cs[ref(r+1,c)],right=cs[ref(r,c+1)];
    const bb=bd.b||(below&&below.bd&&below.bd.t),br=bd.r||(right&&right.bd&&right.bd.l);
    if(bb)td.style.borderBottom=BD[bb];if(br)td.style.borderRight=BD[br];
    if(r===0&&bd.t)td.style.borderTop=BD[bd.t];if(c===0&&bd.l)td.style.borderLeft=BD[bd.l];
    let align=(cell&&cell.align)||d.align||'left';
    let text=d.text;
    const cls=[];
    if(typeof v==='number'&&!S.showFormulas&&!mtl[key]&&text){
      const w=textW(text,fontOf(cell));if(w>s.colW[c]-6){text='#'.repeat(Math.max(1,Math.floor((s.colW[c]-6)/8)));d={text,align:'right'};}
    }
    if(cell&&cell.wrap)cls.push('wrap');
    if(cell&&cell.note)cls.push('hasnote');
    if(text&&!mtl[key]&&!(cell&&cell.wrap)&&(typeof v==='string'||S.showFormulas&&cell&&cell.raw[0]==='=')&&align==='left'){
      const nc=cs[ref(r,c+1)];if(c+1<COLS&&(!nc||nc.raw===''))cls.push('spill');
    }
    let inner;
    if(d.acct&&text===d.text&&!S.showFormulas)inner=`<div class="ct acct" style="${st.join(';')}"><span>${esc(d.acct.sym)}</span><span>${esc(d.acct.num)}</span></div>`;
    else if(text==='')inner='';
    else inner=`<div class="ct ${d.err?'err':'a'+align[0]}" style="${st.join(';')}">${esc(text)}</div>`;
    if(mtl[key]){
      const m=mtl[key];cls.push('mtl');
      let w=0;for(let cc=m.c1;cc<=m.c2;cc++)w+=s.colW[cc]+1;let h=0;for(let rr=m.r1;rr<=m.r2;rr++)h+=(trs[rr].offsetHeight||23);
      const jc=align==='right'?'flex-end':align==='left'?'flex-start':'center';
      inner=`<div class="ct" style="${st.join(';')};width:${w-1}px;height:${h-1}px;justify-content:${jc};background:${fill||'#fff'}">${esc(text)}</div>`;
    }
    if(s.filter&&r===s.filter.r1&&c>=s.filter.c1&&c<=s.filter.c2){
      const act=s.filter.crit&&s.filter.crit[c];
      inner+=`<span class="fbtn ${act?'act':''}" data-fc="${c}" title="Filter / sort this column">${act?'⧩':'▾'}</span>`;
    }
    td.className=cls.join(' ');
    td.innerHTML=inner;
  }
  applyFreeze();
}

/* ---------- selection & overlays ---------- */
function rect(){return {r1:Math.min(S.ar,S.fr),r2:Math.max(S.ar,S.fr),c1:Math.min(S.ac,S.fc),c2:Math.max(S.ac,S.fc)};}
function rectStr(R){R=R||rect();return R.r1===R.r2&&R.c1===R.c2?ref(R.r1,R.c1):ref(R.r1,R.c1)+':'+ref(R.r2,R.c2);}
function visRow(r,dir){let x=r;const hid=S.hidden[S.cur];while(hid&&hid.has(x)&&x>0&&x<ROWS-1)x+=dir;return x;}
function box(r1,c1,r2,c2){
  r1=Math.max(0,Math.min(r1,ROWS-1));r2=Math.max(0,Math.min(r2,ROWS-1));c1=Math.max(0,Math.min(c1,COLS-1));c2=Math.max(0,Math.min(c2,COLS-1));
  r1=visRow(r1,1);r2=visRow(r2,-1);if(r2<r1)r2=r1;
  const a=tds[r1][c1],b=tds[r2][c2];const t=grid.offsetTop,l=grid.offsetLeft;
  return {left:a.offsetLeft+l-1,top:a.offsetTop+t-1,width:b.offsetLeft+b.offsetWidth-a.offsetLeft+1,height:b.offsetTop+b.offsetHeight-a.offsetTop+1};
}
function place(el,bx){el.style.left=bx.left+'px';el.style.top=bx.top+'px';el.style.width=bx.width+'px';el.style.height=bx.height+'px';}
function addBox(cls,R,extra){const d=document.createElement('div');d.className=cls;place(d,box(R.r1,R.c1,R.r2,R.c2));if(extra)Object.assign(d.style,extra);$('ov').appendChild(d);return d;}
let fillDrag=null;
function renderSel(){
  const ov=$('ov');ov.innerHTML='';
  const R=rect();const s=sh();
  for(let r=0;r<ROWS;r++)for(let c=0;c<COLS;c++){const inR=r>=R.r1&&r<=R.r2&&c>=R.c1&&c<=R.c2&&!(r===S.ar&&c===S.ac);tds[r][c].classList.toggle('insel',inR);}
  colTh.forEach((th,c)=>th.classList.toggle('hl',c>=R.c1&&c<=R.c2));
  rowTh.forEach((th,r)=>th.classList.toggle('hl',r>=R.r1&&r<=R.r2));
  addBox('selbox',R);
  if(S.clip&&S.clip.sheet===S.cur)addBox('clipbox',S.clip);
  if(!S.editing){
    const bx=box(R.r1,R.c1,R.r2,R.c2);const fh=document.createElement('div');fh.className='fillh';fh.title='Fill handle — drag to copy';
    fh.style.left=(bx.left+bx.width-5)+'px';fh.style.top=(bx.top+bx.height-5)+'px';
    fh.addEventListener('mousedown',e=>{e.preventDefault();e.stopPropagation();fillDrag={src:R,tgt:R};});ov.appendChild(fh);
    const ac=s.cells[ref(S.ar,S.ac)];
    if(ac&&ac.dv&&ac.dv.type==='list'){const b=box(S.ar,S.ac,S.ar,S.ac);const dv=document.createElement('div');dv.className='dvbtn';dv.textContent='▼';dv.style.left=(b.left+b.width+1)+'px';dv.style.top=(b.top+1)+'px';dv.onmousedown=e=>{e.preventDefault();e.stopPropagation();dvMenu(dv);};ov.appendChild(dv);}
  }
  if(fillDrag)addBox('fillbox',fillDrag.tgt);
  if(S.editing)drawRefBoxes();
  S.highlight.forEach(h=>addBox('hilite',h));
  if(S.showTargets&&S.cur===lessonSheet()){
    (curLesson().targets||[]).forEach(tg=>{const g=parseRange(tg);if(g)addBox('target',g);});
  }
  if(S.showAllNotes)Object.keys(s.cells).forEach(k=>{if(s.cells[k].note){const p=parseRef(k);showNoteBox(p.r,p.c,true);}});
  drawArrows();
  if(document.activeElement!==$('nameBox'))$('nameBox').value=nameBoxText();
  if(!S.editing){const c=s.cells[ref(S.ar,S.ac)];$('fbInput').value=c?(c.fmt==='date'&&c.raw&&c.raw[0]!=='='?XL.display(XL.toNum(c.raw),c).text:c.raw):'';}
  $('fbar').classList.toggle('editing',S.editing);
  renderStatus();if(typeof renderRibbonState==='function')renderRibbonState();
}
function nameBoxText(){
  const R=rect();const names=S.wb.names||{};
  for(const n in names){const m=/^(?:'([^']+)'|([^!]+))!(.+)$/.exec(names[n]);if(!m)continue;if((m[1]||m[2])!==S.cur)continue;const g=parseRange(m[3].replace(/\$/g,''));if(g&&g.r1===R.r1&&g.r2===R.r2&&g.c1===R.c1&&g.c2===R.c2)return n;}
  if(dragging)return `${R.r2-R.r1+1}R x ${R.c2-R.c1+1}C`;
  return ref(S.ar,S.ac);
}
const REFCOL=['#4472C4','#C00000','#7030A0','#00A050','#ED7D31','#2E75B6'];
function drawRefBoxes(){
  const v=S.lastInput?S.lastInput.value:'';if(v[0]!=='=')return;let i=0;
  XL.mapRefs(v,info=>{
    if(info.sheet&&info.sheet!==S.cur)return;
    const b=info.b||info.a;const R={r1:Math.min(info.a.r,b.r),c1:Math.min(info.a.c,b.c),r2:Math.max(info.a.r,b.r),c2:Math.max(info.a.c,b.c)};
    if(R.r2>=ROWS||R.c2>=COLS)return;const col=REFCOL[i++%REFCOL.length];
    addBox('refbox',R,{borderColor:col,background:col+'14'});
  });
}
function drawArrows(){
  const svg=$('arrows');const inner=$('gridinner');svg.setAttribute('width',inner.scrollWidth);svg.setAttribute('height',inner.scrollHeight);
  if(!S.arrows.length||S.arrows.sheet!==S.cur){svg.innerHTML='';return;}
  let h='<defs><marker id="ah" markerWidth="10" markerHeight="8" refX="9" refY="4" orient="auto"><path d="M0,0 L10,4 L0,8 z" fill="#2b57d6"/></marker></defs>';
  const ctr=R=>{const b=box(R.r1,R.c1,R.r2,R.c2);return {x:b.left+Math.min(b.width/2,30),y:b.top+b.height/2,b};};
  for(const a of S.arrows){
    const t=ctr(a.to);
    if(a.ext){h+=`<line x1="${t.x-60}" y1="${t.y-40}" x2="${t.x}" y2="${t.y}" stroke="#2b57d6" stroke-dasharray="4 3" stroke-width="1.6" marker-end="url(#ah)"/><text x="${t.x-92}" y="${t.y-44}" font-size="13">📄 ${esc(a.ext)}</text>`;continue;}
    const f=ctr(a.from);
    if(a.from.r1!==a.from.r2||a.from.c1!==a.from.c2)h+=`<rect x="${f.b.left+1}" y="${f.b.top+1}" width="${f.b.width-2}" height="${f.b.height-2}" fill="none" stroke="#2b57d6" stroke-width="1.5"/>`;
    h+=`<circle cx="${f.x}" cy="${f.y}" r="3.5" fill="#2b57d6"/><line x1="${f.x}" y1="${f.y}" x2="${t.x}" y2="${t.y}" stroke="#2b57d6" stroke-width="1.6" marker-end="url(#ah)"/>`;
  }
  svg.innerHTML=h;
}
function renderStatus(){
  const ip=S.lastInput;
  $('mode').textContent=S.editing?(pointState&&ip&&pointState.value===ip.value?'Point':(S.editMode==='enter'?'Enter':'Edit')):'Ready';
  const ex=[];const s=sh();if(s.filter&&s.filter.crit&&Object.values(s.filter.crit).some(Boolean))ex.push('Filter Mode');if(s.protect)ex.push('🔒 Protected');if(S.showFormulas)ex.push('Showing formulas');if(S.painter)ex.push('🖌 Format Painter: select cells to paint');if(S.pick)ex.push('Click or drag cells to fill the box');
  $('sbExtra').textContent=ex.join(' · ');
  const R=rect();const st=$('stats');
  if(R.r1===R.r2&&R.c1===R.c2){st.innerHTML='';return;}
  const nums=[];let cnt=0;const hid=S.hidden[S.cur];
  for(let r=R.r1;r<=R.r2;r++){if(hid&&hid.has(r))continue;for(let c=R.c1;c<=R.c2;c++){const v=val(r,c);if(v!=='')cnt++;if(typeof v==='number')nums.push(v);}}
  if(!cnt){st.innerHTML='';return;}
  const sum=nums.reduce((a,b)=>a+b,0);const f=x=>(Math.round(x*100)/100).toLocaleString('en-US');
  st.innerHTML=nums.length?`Average: <b>${f(sum/nums.length)}</b> &nbsp;&nbsp; Count: <b>${cnt}</b> &nbsp;&nbsp; Sum: <b>${f(sum)}</b>`:`Count: <b>${cnt}</b>`;
}
function render(){renderCells();renderSel();if(typeof renderCharts==='function')renderCharts();}
function fullRender(){buildGrid();applyZoom();render();renderTabs();save();}

/* ---------- selection ops ---------- */
function select(r,c,extend){
  r=Math.max(0,Math.min(ROWS-1,r));c=Math.max(0,Math.min(COLS-1,c));
  if(extend){S.fr=r;S.fc=c;}else{
    const m=mergeAt(r,c);if(m){S.ar=m.r1;S.ac=m.c1;S.fr=m.r2;S.fc=m.c2;}else{S.ar=S.fr=r;S.ac=S.fc=c;}
  }
  renderSel();
}
function setRange(R){S.ar=R.r1;S.ac=R.c1;S.fr=R.r2;S.fc=R.c2;renderSel();}
function scrollTo(r,c){const td=tds[r][c];const w=$('gridwrap');const z=S.zoom/100;
  const top=td.offsetTop*z,left=td.offsetLeft*z,hh=td.offsetHeight*z,ww=td.offsetWidth*z;
  if(top-26<w.scrollTop)w.scrollTop=top-26;else if(top+hh>w.scrollTop+w.clientHeight)w.scrollTop=top+hh-w.clientHeight;
  if(left-44<w.scrollLeft)w.scrollLeft=left-44;else if(left+ww>w.scrollLeft+w.clientWidth)w.scrollLeft=left+ww-w.clientWidth;}
function nextVisible(r,dr){let x=r+dr;const hid=S.hidden[S.cur];while(hid&&hid.has(x)&&x>0&&x<ROWS-1)x+=dr;return x;}
function move(dr,dc,extend){
  if(extend){const nr=dr?nextVisible(S.fr,dr):S.fr;select(nr,S.fc+dc,true);scrollTo(S.fr,S.fc);}
  else{const m=mergeAt(S.ar,S.ac);let r=S.ar,c=S.ac;if(m){if(dr>0)r=m.r2;if(dc>0)c=m.c2;}select(dr?nextVisible(r,dr):r,c+dc,false);scrollTo(S.ar,S.ac);}
  afterChange();
}
function isEmpty(r,c){const x=sh().cells[ref(r,c)];return !x||x.raw==='';}
function jumpEdge(dr,dc,extend){
  let r=extend?S.fr:S.ar,c=extend?S.fc:S.ac;const inb=(r,c)=>r>=0&&c>=0&&r<ROWS&&c<COLS;
  const nr=r+dr,nc=c+dc;if(!inb(nr,nc))return;
  if(!isEmpty(r,c)&&!isEmpty(nr,nc)){while(inb(r+dr,c+dc)&&!isEmpty(r+dr,c+dc)){r+=dr;c+=dc;}}
  else{r=nr;c=nc;while(inb(r,c)&&isEmpty(r,c)&&inb(r+dr,c+dc)){r+=dr;c+=dc;}}
  select(r,c,extend);scrollTo(r,c);afterChange();
}
function currentRegion(r,c){
  let R={r1:r,r2:r,c1:c,c2:c};let grow=true;const ne=(r,c)=>r>=0&&c>=0&&r<ROWS&&c<COLS&&!isEmpty(r,c);
  while(grow){grow=false;
    for(let cc=R.c1-1;cc<=R.c2+1;cc++){if(ne(R.r1-1,cc)){R.r1--;grow=true;break;}}
    for(let cc=R.c1-1;cc<=R.c2+1;cc++){if(ne(R.r2+1,cc)){R.r2++;grow=true;break;}}
    for(let rr=R.r1-1;rr<=R.r2+1;rr++){if(ne(rr,R.c1-1)){R.c1--;grow=true;break;}}
    for(let rr=R.r1-1;rr<=R.r2+1;rr++){if(ne(rr,R.c2+1)){R.c2++;grow=true;break;}}
  }
  // skip title rows above a table (rows that fill less than half the width)
  const w=R.c2-R.c1+1;
  if(w>=3){const cnt=rr=>{let n=0;for(let cc=R.c1;cc<=R.c2;cc++)if(ne(rr,cc))n++;return n;};
    while(R.r1<r&&R.r1<R.r2&&cnt(R.r1)<Math.ceil(w/2))R.r1++;}
  return R;
}

/* ---------- editing ---------- */
const editor=$('editor'),fb=$('fbInput');
let pointState=null,pointDrag=false;
function placeEditor(){
  const td=tds[S.ar][S.ac];const m=mergeAt(S.ar,S.ac);const b=m?box(m.r1,m.c1,m.r2,m.c2):box(S.ar,S.ac,S.ar,S.ac);
  editor.style.left=b.left+'px';editor.style.top=b.top+'px';editor.style.height=Math.max(b.height,24)+'px';
  editor.style.width=Math.max(b.width,Math.min(460,textW(editor.value,'13px Segoe UI')+24))+'px';
  const c=sh().cells[ref(S.ar,S.ac)];editor.style.font=fontOf(c);editor.style.textAlign=c&&c.align&&editor.value[0]!=='='?c.align:'left';
}
function startEdit(initial,mode,fromFB){
  if(sh().protect){protectMsg();if(fromFB)fb.blur();return;}
  S.editing=true;S.editMode=mode;pointState=null;S.arrows=[];
  editor.value=initial;fb.value=initial;editor.style.display='block';placeEditor();
  S.lastInput=fromFB?fb:editor;
  if(!fromFB){editor.focus();const n=initial.length;editor.setSelectionRange(n,n);}
  renderSel();
}
function syncFrom(src){const other=src===editor?fb:editor;other.value=src.value;S.lastInput=src;placeEditor();renderSel();}
editor.addEventListener('input',()=>syncFrom(editor));
fb.addEventListener('input',()=>{if(!S.editing)startEdit(fb.value,'edit',true);syncFrom(fb);});
fb.addEventListener('focus',()=>{if(!S.editing){const c=sh().cells[ref(S.ar,S.ac)];startEdit(c?c.raw:'','edit',true);}S.lastInput=fb;});
editor.addEventListener('focus',()=>{S.lastInput=editor;});
function normalize(v){
  if(v[0]==='='&&v.length>1){
    let out='',inStr=false;for(const ch of v){if(ch==='"')inStr=!inStr;out+=inStr?ch:ch.toUpperCase();}
    v=out;const open=(v.replace(/"[^"]*"/g,'').match(/\(/g)||[]).length,close=(v.replace(/"[^"]*"/g,'').match(/\)/g)||[]).length;
    if(open>close)v+=')'.repeat(open-close);
  }
  return v;
}
function validate(cell,v){
  const dv=cell&&cell.dv;if(!dv||v==='')return true;
  if(dv.type==='list')return dv.items.some(x=>x.toLowerCase()===String(v).toLowerCase());
  if(v[0]==='=')return true;
  const n=XL.toNum(v);if(n===null)return false;if(dv.type==='whole'&&n!==Math.floor(n))return false;
  return (dv.min===''||dv.min==null||n>=+dv.min)&&(dv.max===''||dv.max==null||n<=+dv.max);
}
function commitEdit(dr,dc){
  if(!S.editing)return;
  let v=normalize((S.lastInput||editor).value);
  const key=ref(S.ar,S.ac);const cs=sh().cells;const cell=cs[key];const old=cell?cell.raw:'';
  if(!validate(cell,v)){
    const msg=cell.dv.type==='list'?`Choose one of: <b>${esc(cell.dv.items.join(', '))}</b>`:`Enter a ${cell.dv.type==='whole'?'whole number':'number'}${cell.dv.min!==''&&cell.dv.min!=null?' from '+cell.dv.min:''}${cell.dv.max!==''&&cell.dv.max!=null?' to '+cell.dv.max:''}.`;
    S.flags.dvBlocked=true;alertDlg('Data Validation','⛔ This value doesn\'t match the data validation restrictions defined for this cell.<br><br>'+msg,()=>{editor.focus();});return;
  }
  const extra={};
  if(v&&v[0]!=='='&&(!cell||!cell.fmt||cell.fmt==='general')){
    const dt=XL.parseDateText(v);if(dt!==null){v=String(dt);extra.fmt='date';}
    else if(/^-?[\d.,]+\s*%$/.test(v.trim())){extra.fmt='percent';const n=XL.toNum(v);extra.dec=XL.decimalsOf(n*100);}
    else if(/^-?\s*RM\s?[\d.,]+$/i.test(v.trim())){extra.fmt='currency';}
  }
  if(/^=\s*TODAY\(\)$/.test(v)&&(!cell||!cell.fmt))extra.fmt='date';
  if(v!==old||Object.keys(extra).length){if(!mut())return cancelEdit();if(!cs[key])cs[key]={raw:''};cs[key].raw=v;Object.assign(cs[key],extra);if(v===''&&Object.keys(cs[key]).length===1)delete cs[key];}
  S.editing=false;pointState=null;editor.style.display='none';editor.blur();if(document.activeElement===fb)fb.blur();
  renderCells();
  if(dr||dc)move(dr,dc,false);else{renderSel();afterChange();}
  save();
}
function cancelEdit(){S.editing=false;pointState=null;editor.style.display='none';editor.blur();fb.blur();renderSel();}
function canPoint(){
  const inp=S.lastInput;if(!inp)return false;const v=inp.value;if(v[0]!=='=')return false;
  const caret=inp.selectionStart==null?v.length:inp.selectionStart;
  if(pointState&&pointState.value===v&&caret===pointState.end)return true;
  return /[=+\-*/^(,:&<>]\s*$/.test(v.slice(0,caret));
}
function insertPoint(text,inp){
  inp=inp||S.lastInput;const v=inp.value;const caret=inp.selectionStart==null?v.length:inp.selectionStart;
  let s,e;if(pointState&&pointState.value===v&&caret===pointState.end&&pointState.inp===inp){s=pointState.start;e=pointState.end;}else{s=caret;e=caret;}
  const nv=v.slice(0,s)+text+v.slice(e);inp.value=nv;
  if(inp===editor||inp===fb)(inp===editor?fb:editor).value=nv;
  const anc=pointState&&pointState.value===v?pointState.anchor:null;
  pointState={start:s,end:s+text.length,value:nv,anchor:anc,inp};
  inp.focus();inp.setSelectionRange(s+text.length,s+text.length);
  if(inp===editor||inp===fb){placeEditor();renderSel();}else inp.dispatchEvent(new Event('input'));
}
function toggleAbs(inp){
  const v=inp.value;const caret=inp.selectionStart;
  const before=v.slice(0,caret);const m=/(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(before)||(()=>{const after=v.slice(caret);const mm=/^[A-Za-z$]*\d*/.exec(after);const full=before+mm[0];const x=/(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(full);if(x){x.extra=mm[0].length;}return x;})();
  if(!m){toast('Put the cursor on a cell address (like B5) then press F4');return;}
  const ex=m.extra||0;const start=caret+ex-m[0].length;
  const states=[[0,0],[1,1],[0,1],[1,0]];const cur=[m[1]?1:0,m[3]?1:0];let i=states.findIndex(s=>s[0]===cur[0]&&s[1]===cur[1]);const n=states[(i+1)%4];
  const rep=(n[0]?'$':'')+m[2].toUpperCase()+(n[1]?'$':'')+m[4];
  inp.value=v.slice(0,start)+rep+v.slice(start+m[0].length);const pos=start+rep.length;inp.setSelectionRange(pos,pos);
  syncFrom(inp);
}

/* ---------- mouse on grid ---------- */
let dragging=false,colResize=null;
grid.addEventListener('mousedown',e=>{
  if(e.button===2)return;
  const rz=e.target.closest('.rsz');if(rz){e.preventDefault();e.stopPropagation();const c=+rz.dataset.rc;colResize={c,x:e.clientX,w:sh().colW[c],started:false};return;}
  const fbn=e.target.closest('.fbtn');if(fbn){e.preventDefault();e.stopPropagation();filterMenu(+fbn.dataset.fc,fbn);return;}
  const td=e.target.closest('td');const th=e.target.closest('th');
  if(S.pick&&td){e.preventDefault();const r=+td.dataset.r,c=+td.dataset.c;S.pick.anchor={r,c};S.pick.input.value=S.pick.prefix+ref(r,c);S.pick.input.dispatchEvent(new Event('input'));pointDrag=true;return;}
  if(td){
    const r=+td.dataset.r,c=+td.dataset.c;
    if(S.editing){
      if(canPoint()){e.preventDefault();insertPoint(ref(r,c));pointState.anchor={r,c};pointDrag=true;renderStatus();return;}
      commitEdit(0,0);if(S.editing)return;
    }
    e.preventDefault();
    if(document.activeElement&&document.activeElement!==document.body)document.activeElement.blur();
    S.highlight=[];
    dragging=true;select(r,c,e.shiftKey);return;
  }
  if(th){
    if(S.editing)commitEdit(0,0);
    e.preventDefault();
    if(th.classList.contains('corner')){setRange({r1:0,c1:0,r2:ROWS-1,c2:COLS-1});afterChange();return;}
    if(th.dataset.col!==undefined){const c=+th.dataset.col;if(e.shiftKey){S.fr=ROWS-1;S.fc=c;S.ar=0;renderSel();}else setRange({r1:0,c1:c,r2:ROWS-1,c2:c});hdrDrag={type:'col'};afterChange();}
    if(th.dataset.row!==undefined){const r=+th.dataset.row;if(e.shiftKey){S.fr=r;S.fc=COLS-1;S.ac=0;renderSel();}else setRange({r1:r,c1:0,r2:r,c2:COLS-1});hdrDrag={type:'row'};afterChange();}
  }
});
let hdrDrag=null;
grid.addEventListener('mouseover',e=>{
  const th=e.target.closest('th');
  if(hdrDrag&&th){if(hdrDrag.type==='col'&&th.dataset.col!==undefined){S.fc=+th.dataset.col;renderSel();}if(hdrDrag.type==='row'&&th.dataset.row!==undefined){S.fr=+th.dataset.row;renderSel();}return;}
  const td=e.target.closest('td');if(!td)return;const r=+td.dataset.r,c=+td.dataset.c;
  if(S.pick&&pointDrag&&S.pick.anchor){const a=S.pick.anchor;S.pick.input.value=S.pick.prefix+((a.r===r&&a.c===c)?ref(r,c):ref(Math.min(a.r,r),Math.min(a.c,c))+':'+ref(Math.max(a.r,r),Math.max(a.c,c)));S.pick.input.dispatchEvent(new Event('input'));return;}
  if(pointDrag&&pointState&&pointState.anchor){
    const a=pointState.anchor;const txt=(a.r===r&&a.c===c)?ref(r,c):ref(Math.min(a.r,r),Math.min(a.c,c))+':'+ref(Math.max(a.r,r),Math.max(a.c,c));
    const inp=S.lastInput;inp.setSelectionRange(pointState.end,pointState.end);insertPoint(txt);pointState.anchor=a;return;
  }
  if(fillDrag){
    const s=fillDrag.src;let t={...s};
    if(r>s.r2)t.r2=r;else if(r<s.r1)t.r1=r;else if(c>s.c2)t.c2=c;else if(c<s.c1)t.c1=c;
    if(t.r1!==s.r1||t.r2!==s.r2){t.c1=s.c1;t.c2=s.c2;}
    fillDrag.tgt=t;renderSel();return;
  }
  if(dragging){S.fr=r;S.fc=c;const R=expandMerges(rect());if(R.r1<Math.min(S.ar,S.fr)||R.r2>Math.max(S.ar,S.fr)||R.c1<Math.min(S.ac,S.fc)||R.c2>Math.max(S.ac,S.fc)){/* keep simple */}renderSel();}
  else if(!S.showAllNotes){const k=ref(r,c);const cell=sh().cells[k];document.querySelectorAll('.notebox.hover').forEach(n=>n.remove());if(cell&&cell.note)showNoteBox(r,c,false);}
});
grid.addEventListener('mouseleave',()=>document.querySelectorAll('.notebox.hover').forEach(n=>n.remove()));
document.addEventListener('mousemove',e=>{
  if(colResize){const dx=(e.clientX-colResize.x)/(S.zoom/100);const w=Math.max(20,Math.round(colResize.w+dx));if(!colResize.started){if(Math.abs(dx)<2)return;if(!mut())return(colResize=null);colResize.started=true;}sh().colW[colResize.c]=w;colEls[colResize.c].style.width=w+'px';showTipText(`Width: ${w} pixels`,e.clientX,e.clientY);}
});
document.addEventListener('mouseup',()=>{
  if(colResize){const was=colResize.started;colResize=null;hideTip();if(was){render();save();afterChange();}}
  if(dragging){dragging=false;renderSel();if(S.painter)applyPainter();afterChange();}
  if(hdrDrag){hdrDrag=null;afterChange();}
  pointDrag=false;
  if(fillDrag){const f=fillDrag;fillDrag=null;applyFill(f.src,f.tgt);}
});
grid.addEventListener('dblclick',e=>{
  const rz=e.target.closest('.rsz');if(rz){autoFitCol(+rz.dataset.rc);return;}
  const td=e.target.closest('td');if(!td)return;const c=sh().cells[ref(S.ar,S.ac)];
  if(c&&c.fmt==='date'&&c.raw[0]!=='=')startEdit(XL.display(XL.toNum(c.raw),c).text,'edit');else startEdit(c?c.raw:'','edit');
});
grid.addEventListener('contextmenu',e=>{
  const td=e.target.closest('td');if(!td)return;e.preventDefault();
  const r=+td.dataset.r,c=+td.dataset.c;const R=rect();if(!(r>=R.r1&&r<=R.r2&&c>=R.c1&&c<=R.c2))select(r,c,false);
  contextMenu(e.clientX,e.clientY);
});
function showNoteBox(r,c,perm){
  const cell=sh().cells[ref(r,c)];if(!cell||!cell.note)return;const b=box(r,c,r,c);
  const n=document.createElement('div');n.className='notebox'+(perm?'':' hover');n.innerHTML=`<b>${esc(cell.noteBy||'Note')}:</b>${esc(cell.note)}`;
  n.style.left=(b.left+b.width+8)+'px';n.style.top=(b.top-2)+'px';$('ov').appendChild(n);
}

/* ---------- keyboard ---------- */
const ARROWS={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,-1],ArrowRight:[0,1]};
document.addEventListener('keydown',e=>{
  const t=e.target;
  if(e.key==='Escape'){const ds=[...document.querySelectorAll('.dlg')];if(ds.length&&!(t.closest&&t.closest('.dlg'))){e.preventDefault();ds[ds.length-1].close();return;}if($('menuLayer').children.length){closeMenus();return;}}
  if(t&&t.closest&&(t.closest('.dlg')||t.closest('.backstage')||t.id==='nameBox'||t.id==='tellMe'||t.closest('.stab')))return;
  const ctrl=e.ctrlKey||e.metaKey;
  if(S.editing){
    if(e.key==='Enter'){e.preventDefault();commitEdit(e.shiftKey?-1:1,0);return;}
    if(e.key==='Tab'){e.preventDefault();commitEdit(0,e.shiftKey?-1:1);return;}
    if(e.key==='Escape'){e.preventDefault();cancelEdit();return;}
    if(e.key==='F4'){e.preventDefault();toggleAbs(S.lastInput||editor);return;}
    if(ARROWS[e.key]&&S.editMode==='enter'&&(S.lastInput||editor).value[0]!=='='){e.preventDefault();const[a,b]=ARROWS[e.key];commitEdit(a,b);return;}
    return;
  }
  if(t&&(t.tagName==='INPUT'||t.tagName==='SELECT'||t.tagName==='TEXTAREA'))return;
  if(e.key==='Escape'){S.clip=null;S.showTargets=false;S.highlight=[];S.painter=null;closeMenus();renderSel();return;}
  if(e.altKey&&(e.key==='='||e.code==='Equal')){e.preventDefault();autoSum('SUM');return;}
  if(ctrl){
    const k=e.key.toLowerCase();
    if(ARROWS[e.key]){e.preventDefault();const[a,b]=ARROWS[e.key];jumpEdge(a,b,e.shiftKey);return;}
    if(e.key==='Home'){e.preventDefault();select(0,0,false);scrollTo(0,0);return;}
    if(e.shiftKey&&k==='l'){e.preventDefault();toggleFilter();return;}
    if(e.code==='Backquote'){e.preventDefault();toggleShowFormulas();return;}
    if(e.code==='Space'){e.preventDefault();setRange({r1:0,c1:S.ac,r2:ROWS-1,c2:S.ac});afterChange();return;}
    const map={c:copySel,x:cutSel,v:()=>paste('all'),z:undo,y:redo,b:()=>toggleProp('b'),i:()=>toggleProp('i'),u:()=>toggleProp('u'),
      a:()=>{setRange(currentRegion(S.ar,S.ac));afterChange();},f:()=>findDlg('find'),h:()=>findDlg('replace'),g:gotoDlg,d:()=>fillDir('down'),r:()=>fillDir('right'),
      s:()=>{save();toast('Saved ✓ (this practice saves automatically)');},'1':formatCellsDlg,t:formatAsTable,';':insertToday,k:()=>toast('Hyperlinks are not part of this practice')};
    if(map[k]){e.preventDefault();const sc=S.flags.sc||(S.flags.sc=[]);if(!sc.includes(k))sc.push(k);map[k]();setTimeout(afterChange,0);}
    return;
  }
  if(e.shiftKey&&e.code==='Space'){e.preventDefault();setRange({r1:S.ar,c1:0,r2:S.ar,c2:COLS-1});afterChange();return;}
  if(ARROWS[e.key]){e.preventDefault();const[a,b]=ARROWS[e.key];move(a,b,e.shiftKey);return;}
  if(e.key==='Enter'){e.preventDefault();move(e.shiftKey?-1:1,0,false);return;}
  if(e.key==='Tab'){e.preventDefault();move(0,e.shiftKey?-1:1,false);return;}
  if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();clearSel('contents');return;}
  if(e.key==='F2'){e.preventDefault();const c=sh().cells[ref(S.ar,S.ac)];startEdit(c?c.raw:'','edit');return;}
  if(e.key==='F5'){e.preventDefault();gotoDlg();return;}
  if(e.key==='F9'){e.preventDefault();render();toast('Calculated');return;}
  if(e.key==='F3'&&e.shiftKey){e.preventDefault();insertFunctionDlg();return;}
  if(e.key==='Home'){e.preventDefault();select(S.ar,0,e.shiftKey);scrollTo(S.ar,0);return;}
  if(e.key.length===1&&!e.altKey){e.preventDefault();S.fr=S.ar;S.fc=S.ac;const m=mergeAt(S.ar,S.ac);if(m){S.fr=m.r2;S.fc=m.c2;}startEdit(e.key,'enter');}
});

/* ---------- toast & tips ---------- */
let tt;function toast(m){const el=$('toast');el.innerHTML=m;el.classList.add('show');clearTimeout(tt);tt=setTimeout(()=>el.classList.remove('show'),2800);}
const tipEl=$('tip');let tipTimer;
function showTipText(html,x,y){tipEl.innerHTML=html;tipEl.style.display='block';const w=tipEl.offsetWidth,h=tipEl.offsetHeight;tipEl.style.left=Math.min(window.innerWidth-w-8,x+12)+'px';tipEl.style.top=Math.min(window.innerHeight-h-8,y+16)+'px';}
function hideTip(){clearTimeout(tipTimer);tipEl.style.display='none';}
document.addEventListener('mouseover',e=>{
  const el=e.target.closest&&e.target.closest('[data-tip]');clearTimeout(tipTimer);
  if(!el){if(!colResize)tipEl.style.display='none';return;}
  tipTimer=setTimeout(()=>{const [t,k,d]=el.dataset.tip.split('|');const r=el.getBoundingClientRect();showTipText(`<b>${esc(t)}${k?` <span class="k">(${esc(k)})</span>`:''}</b>${d?esc(d):''}`,r.left,r.bottom-10);},450);
});
document.addEventListener('mousedown',()=>hideTip(),true);

/* ---------- zoom ---------- */
function applyZoom(){$('gridinner').style.zoom=S.zoom/100;$('zSlider').value=S.zoom;$('zPct').textContent=S.zoom+'%';}
function setZoom(z){S.zoom=Math.max(50,Math.min(200,Math.round(z/10)*10));applyZoom();renderSel();if(typeof renderCharts==='function')renderCharts();}
$('zIn').onclick=()=>setZoom(S.zoom+10);$('zOut').onclick=()=>setZoom(S.zoom-10);$('zSlider').oninput=e=>setZoom(+e.target.value);
$('gridwrap').addEventListener('wheel',e=>{if(e.ctrlKey){e.preventDefault();setZoom(S.zoom+(e.deltaY<0?10:-10));}},{passive:false});

/* ---------- name box & formula bar buttons ---------- */
const nb=$('nameBox');
nb.addEventListener('focus',()=>nb.select());
nb.addEventListener('keydown',e=>{
  if(e.key==='Enter'){e.preventDefault();const v=nb.value.trim();const up=v.toUpperCase();
    const names=S.wb.names||{};const nm=Object.keys(names).find(n=>n===up);
    if(nm){const m=/^(?:'([^']+)'|([^!]+))!(.+)$/.exec(names[nm]);const s=m[1]||m[2];if(s!==S.cur)switchSheet(s);const g=parseRange(m[3].replace(/\$/g,''));nb.blur();setRange(g);scrollTo(g.r1,g.c1);afterChange();toast('Jumped to the named range '+nm);return;}
    const g=parseRange(up);
    if(g&&g.r2<ROWS&&g.c2<COLS){nb.blur();setRange(g);scrollTo(g.r1,g.c1);afterChange();toast('Jumped to '+up);return;}
    if(/^[A-Za-z_][A-Za-z0-9_.]*$/.test(v)&&!parseRef(v)){nb.blur();defineName(up,rect());return;}
    toast('“'+esc(v)+'” isn’t a cell here (A1 to '+ref(ROWS-1,COLS-1)+')');}
  if(e.key==='Escape'){nb.blur();renderSel();}
});
nb.addEventListener('blur',()=>{nb.value=nameBoxText();});
$('fbCancel').onmousedown=e=>{e.preventDefault();if(S.editing)cancelEdit();};
$('fbOk').onmousedown=e=>{e.preventDefault();if(S.editing)commitEdit(0,0);};
$('fxBtn').onmousedown=e=>{e.preventDefault();insertFunctionDlg();};

/* ---------- sheet tabs ---------- */
function renderTabs(){
  const el=$('sheettabs');
  el.innerHTML='<span class="nav">◀ ▶</span>'+S.wb.order.map(n=>`<button class="stab ${n===S.cur?'on':''}" data-s="${esc(n)}" data-tip="${esc(n)}||Click to open this sheet. Double-click to rename. Right-click for more.">${typeof sheetEmoji==='function'?sheetEmoji(n):''}${esc(n)}${S.wb.sheets[n].protect?'<span class="lock">🔒</span>':''}</button>`).join('')+
    '<button class="addsheet" id="addSheet" data-tip="New Sheet|Shift+F11|Add a new blank worksheet.">⊕</button><div class="callout" style="left:110px;bottom:36px"><span class="n">7</span><b>Sheet tabs</b> — one file (a <b>workbook</b>) can hold many pages (<b>worksheets</b>).</div>';
  el.querySelectorAll('.stab').forEach(t=>{
    t.onmousedown=e=>{if(e.target.tagName==='INPUT')return;e.preventDefault();};
    t.onclick=e=>{if(e.target.tagName==='INPUT')return;if(t.dataset.s!==S.cur)switchSheet(t.dataset.s);};
    t.ondblclick=()=>renameSheetInline(t);
    t.oncontextmenu=e=>{e.preventDefault();if(t.dataset.s!==S.cur)switchSheet(t.dataset.s);showMenu([{label:'Insert new sheet',icon:'⊕',act:addSheet},{label:'Rename',icon:'✎',act:()=>renameSheetInline($('sheettabs').querySelector('.stab.on'))},{label:'Delete',icon:'🗑',act:deleteSheet},{label:'Move right',icon:'→',act:()=>moveSheet(1)},{label:'Move left',icon:'←',act:()=>moveSheet(-1)},'-',{label:sh().protect?'Unprotect Sheet':'Protect Sheet',icon:'🔒',act:toggleProtect}],e.clientX,e.clientY-10,true);};
  });
  $('addSheet').onclick=addSheet;
  if(typeof paintCallouts==='function')paintCallouts();
  const nav=el.querySelector('.nav');nav.innerHTML='<button class="tabnav" data-d="-1">◀</button><button class="tabnav" data-d="1">▶</button>';
  nav.querySelectorAll('.tabnav').forEach(b=>{b.onmousedown=e=>e.preventDefault();b.onclick=()=>{el.scrollBy({left:+b.dataset.d*220,behavior:'smooth'});};});
  const on=el.querySelector('.stab.on');if(on){const r=on.getBoundingClientRect(),er=el.getBoundingClientRect();if(r.right>er.right||r.left<er.left+60)el.scrollLeft+=r.left-er.left-80;}
}
function switchSheet(name){if(S.editing)cancelEdit();if(!S.wb.sheets[name])return;S.cur=name;S.ar=S.ac=S.fr=S.fc=0;S.arrows=[];S.highlight=[];S.clip=S.clip&&S.clip.sheet===name?S.clip:S.clip;buildGrid();render();renderTabs();$('gridwrap').scrollTop=0;$('gridwrap').scrollLeft=0;save();afterChange();}
function renameSheetInline(t){
  if(!t)return;const old=t.dataset.s;if(isLessonSheet(old)){toast('Lesson sheets keep their names so the lessons can find them. Rename the Sandbox or a new sheet instead.');return;}
  t.innerHTML=`<input value="${esc(old)}">`;const inp=t.querySelector('input');inp.focus();inp.select();
  const done=ok=>{const nv=inp.value.trim();if(ok&&nv&&nv!==old){if(S.wb.sheets[nv]){toast('That name is already taken');renderTabs();return;}if(/[\\\/?*\[\]:]/.test(nv)){toast('Sheet names can’t contain \\ / ? * [ ] :');renderTabs();return;}mut('wb');renameSheet(old,nv);}renderTabs();};
  inp.onkeydown=e=>{e.stopPropagation();if(e.key==='Enter')done(true);if(e.key==='Escape')done(false);};inp.onblur=()=>done(true);
}
function renameSheet(old,nv){
  const o={};S.wb.order=S.wb.order.map(n=>n===old?nv:n);S.wb.order.forEach(n=>o[n]=n===nv?S.wb.sheets[old]:S.wb.sheets[n]);S.wb.sheets=o;
  for(const n of S.wb.order){const cs=S.wb.sheets[n].cells;for(const k in cs){if(cs[k].raw&&cs[k].raw[0]==='=')cs[k].raw=XL.mapRefs(cs[k].raw,info=>{if(info.sheet&&info.sheet.toUpperCase()===old.toUpperCase()){return XL.sheetPrefix(nv)+XL.fmtRef(info.a)+(info.b?':'+XL.fmtRef(info.b):'');}});}}
  for(const k in S.wb.names)S.wb.names[k]=S.wb.names[k].replace(/^(?:'([^']+)'|([^!]+))!/,(m,a,b)=>((a||b)===old?XL.sheetPrefix(nv):m));
  if(S.cur===old)S.cur=nv;save();
}
function addSheet(){if(S.wb.protectWb){toast('The workbook structure is protected (Review → Protect Workbook)');return;}mut('wb-free');let i=1;while(S.wb.sheets['Sheet'+i])i++;const n='Sheet'+i;S.wb.sheets[n]=newSheet();const idx=S.wb.order.indexOf(S.cur);S.wb.order.splice(idx+1,0,n);switchSheet(n);toast('Added '+n+' — double-click the tab to rename it');}
function deleteSheet(){if(S.wb.protectWb){toast('The workbook structure is protected');return;}if(isLessonSheet(S.cur)){toast('Lesson sheets can’t be deleted in this practice');return;}if(S.wb.order.length<2)return;mut('wb-free');const i=S.wb.order.indexOf(S.cur);delete S.wb.sheets[S.cur];S.wb.order.splice(i,1);switchSheet(S.wb.order[Math.max(0,i-1)]);toast('Sheet deleted (Ctrl+Z to undo)');}
function moveSheet(d){const o=S.wb.order;const i=o.indexOf(S.cur);const j=i+d;if(j<0||j>=o.length)return;[o[i],o[j]]=[o[j],o[i]];renderTabs();save();}

/* ---------- persistence ---------- */
const STORE='xl-practice-v2';let saveT;
function save(){clearTimeout(saveT);saveT=setTimeout(()=>{try{localStorage.setItem(STORE,JSON.stringify({v:3,wb:S.wb,cur:S.cur,modId:(MODULES[S.mod]||{}).id,step:S.step,done:S.done,ach:S.ach,labelsSeen:S.labelsSeen,tabsVisited:S.tabsVisited,flags:S.flags}));}catch(e){}},400);}
function load(){try{const d=JSON.parse(localStorage.getItem(STORE)||'null');if(d&&d.wb&&d.wb.order){let done=d.done||{},mod=0;
    if(d.v!==3){done={};for(const k in (d.done||{})){const [m,st]=k.split('-');const id=OLD_ORDER[+m];if(id&&d.done[k])done[id+'-'+st]=true;}const oid=OLD_ORDER[d.mod||0];mod=Math.max(0,MODULES.findIndex(x=>x.id===oid));}
    else mod=Math.max(0,MODULES.findIndex(x=>x.id===d.modId));
    Object.assign(S,{wb:d.wb,cur:d.wb.sheets[d.cur]?d.cur:d.wb.order[0],mod,step:d.step||0,done,ach:d.ach||{},labelsSeen:!!d.labelsSeen,tabsVisited:d.tabsVisited||{},flags:d.flags||{}});return true;}}catch(e){}return false;}
