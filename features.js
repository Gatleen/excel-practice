/* Excel practice — features: menus, dialogs, clipboard, formatting, data tools, charts */
"use strict";

/* ================= menus ================= */
function closeMenus(){$('menuLayer').innerHTML='';}
document.addEventListener('mousedown',e=>{if(!e.target.closest('.menu')&&!e.target.closest('.rb[data-menu]'))closeMenus();});
function showMenu(items,x,y,above,level){
  level=level||0;
  [...$('menuLayer').children].forEach(m=>{if(+m.dataset.level>=level)m.remove();});
  const m=document.createElement('div');m.className='menu';m.dataset.level=level;
  for(const it of items){
    if(it==='-'){m.insertAdjacentHTML('beforeend','<div class="sep"></div>');continue;}
    if(it.hdr){m.insertAdjacentHTML('beforeend',`<div class="hdr">${esc(it.hdr)}</div>`);continue;}
    if(it.html){const d=document.createElement('div');d.innerHTML=it.html;m.appendChild(d);if(it.mount)it.mount(d);continue;}
    const d=document.createElement('div');d.className='mi'+(it.dis?' dis':'');
    d.innerHTML=`<span class="mic">${it.check?'✓':(it.icon||'')}</span><span>${esc(it.label)}${it.desc?`<span class="mdesc">${esc(it.desc)}</span>`:''}</span>${it.key?`<span class="key">${esc(it.key)}</span>`:''}${it.sub?'<span class="key">▸</span>':''}`;
    if(it.tip)d.dataset.tip=it.tip;
    d.onmousedown=e=>e.preventDefault();
    if(it.sub){const open=()=>{const r=d.getBoundingClientRect();showMenu(it.sub,r.right-2,r.top-4,false,level+1);};d.onclick=open;d.onmouseenter=open;}
    else{d.onmouseenter=()=>{[...$('menuLayer').children].forEach(mm=>{if(+mm.dataset.level>level)mm.remove();});};
      d.onclick=()=>{closeMenus();if(S.editing&&!it.keepEdit)commitEdit(0,0);it.act&&it.act();};}
    m.appendChild(d);
  }
  $('menuLayer').appendChild(m);
  const w=m.offsetWidth,h=m.offsetHeight;
  m.style.left=Math.max(4,Math.min(window.innerWidth-w-4,x))+'px';
  m.style.top=Math.max(4,above?Math.min(y,window.innerHeight-h-4):Math.min(y,window.innerHeight-h-4))+'px';
  return m;
}
function menuBelow(btn,items){const r=btn.getBoundingClientRect();showMenu(items,r.left,r.bottom+2);}

/* ================= dialogs ================= */
let dlgZ=450;
function dlg(o){
  const d=document.createElement('div');d.className='dlg';d.style.zIndex=++dlgZ;if(o.width)d.style.width=o.width+'px';
  d.innerHTML=`<div class="dh"><span>${o.title}</span><button class="x">✕</button></div><div class="db">${o.body||''}</div>${o.buttons?'<div class="df">'+(o.foot?`<span class="grow">${o.foot}</span>`:'')+'</div>':''}`;
  $('modalLayer').appendChild(d);
  const close=()=>{d.remove();if(o.onClose)o.onClose();};d.close=close;
  d.querySelector('.x').onclick=close;
  if(o.buttons){const f=d.querySelector('.df');o.buttons.forEach(b=>{const bt=document.createElement('button');bt.className='btn'+(b.pri?' pri':'');bt.textContent=b.label;bt.onclick=()=>{const r=b.act?b.act(d):undefined;if(r!==false)close();};f.appendChild(bt);if(b.pri)d.pri=bt;});}
  d.addEventListener('keydown',e=>{if(e.key==='Escape'){e.preventDefault();close();}if(e.key==='Enter'&&e.target.tagName!=='TEXTAREA'&&d.pri){e.preventDefault();d.pri.click();}e.stopPropagation();});
  // position
  const w=d.offsetWidth,h=d.offsetHeight;
  if(o.pos==='right'){d.style.left=Math.max(10,window.innerWidth-w-380)+'px';d.style.top='170px';}
  else{d.style.left=Math.max(10,(window.innerWidth-w)/2)+'px';d.style.top=Math.max(10,(window.innerHeight-h)/2-30)+'px';}
  // drag
  const hd=d.querySelector('.dh');hd.onmousedown=e=>{if(e.target.tagName==='BUTTON')return;e.preventDefault();const sx=e.clientX-d.offsetLeft,sy=e.clientY-d.offsetTop;const mv=ev=>{d.style.left=(ev.clientX-sx)+'px';d.style.top=Math.max(0,ev.clientY-sy)+'px';};const up=()=>{document.removeEventListener('mousemove',mv);document.removeEventListener('mouseup',up);};document.addEventListener('mousemove',mv);document.addEventListener('mouseup',up);};
  if(o.mount)o.mount(d);
  const f=d.querySelector('input:not([type=checkbox]):not([type=radio]),select,textarea');if(f&&!o.noFocus)setTimeout(()=>{f.focus();if(f.select)f.select();},20);
  return d;
}
function alertDlg(title,html,after){dlg({title,body:`<div style="max-width:420px">${html}</div>`,buttons:[{label:'OK',pri:true,act:()=>{after&&after();}}]});}
const q=(d,sel)=>d.querySelector(sel);

/* ================= clipboard ================= */
function clipData(R){const cs=sh().cells;const data=[];for(let r=R.r1;r<=R.r2;r++){const row=[];for(let c=R.c1;c<=R.c2;c++)row.push({cell:clone(cs[ref(r,c)]),v:val(r,c)});data.push(row);}return data;}
function copySel(){if(S.editing)return;const R=rect();S.clip={sheet:S.cur,...R,data:clipData(R),cut:false};renderSel();toast('Copied — select where it should go, then Paste (Ctrl+V)');}
function cutSel(){if(S.editing)return;const R=rect();S.clip={sheet:S.cur,...R,data:clipData(R),cut:true};renderSel();toast('Cut — select the destination and Paste (Ctrl+V) to move it');}
function valueRaw(v){if(v===''||XL.isErr(v))return XL.isErr(v)?v.err:'';if(typeof v==='boolean')return v?'TRUE':'FALSE';return String(v);}
function paste(mode){
  if(!S.clip){toast('Copy something first (Ctrl+C)');return;}
  if(!mut())return;
  const R=rect();const cl=S.clip;const h=cl.data.length,w=cl.data[0].length;
  const tr=mode==='transpose';const H0=tr?w:h,W0=tr?h:w;
  const selH=R.r2-R.r1+1,selW=R.c2-R.c1+1;
  const H=selH%H0===0&&selH>H0&&!cl.cut?selH:H0,W=selW%W0===0&&selW>W0&&!cl.cut?selW:W0;
  const cs=sh().cells;
  if(cl.cut&&cl.sheet===S.cur||cl.cut){const src=S.wb.sheets[cl.sheet];for(let r=cl.r1;r<=cl.r2;r++)for(let c=cl.c1;c<=cl.c2;c++)delete src.cells[ref(r,c)];}
  for(let i=0;i<H;i++)for(let j=0;j<W;j++){
    const r=R.r1+i,c=R.c1+j;if(r>=ROWS||c>=COLS)continue;
    const si=tr?j%h:i%h,sj=tr?i%w:j%w;const src=cl.data[si][sj];const key=ref(r,c);
    const dst=cs[key]||{raw:''};
    if(mode==='values'){dst.raw=valueRaw(src.v);if(src.cell&&src.cell.fmt&&!dst.fmt){dst.fmt=src.cell.fmt;if(src.cell.dec!=null)dst.dec=src.cell.dec;}cs[key]=dst;continue;}
    if(mode==='formats'){const n=clone(src.cell)||{};n.raw=dst.raw;delete n.note;cs[key]=n;continue;}
    if(!src.cell){delete cs[key];continue;}
    const n=clone(src.cell);
    if(!cl.cut)n.raw=XL.shiftFormula(n.raw,r-(cl.r1+si),c-(cl.c1+sj));
    if(mode==='formulas'){dst.raw=n.raw;cs[key]=dst;}else cs[key]=n;
  }
  setRange({r1:R.r1,c1:R.c1,r2:Math.min(ROWS-1,R.r1+H-1),c2:Math.min(COLS-1,R.c1+W-1)});
  if(cl.cut)S.clip=null;
  render();save();afterChange();
  toast(mode==='values'?'Pasted values only — the formulas were turned into plain numbers':mode==='formats'?'Pasted formatting only':mode==='transpose'?'Pasted with rows and columns swapped':'Pasted 📋');
}
function pasteMenuItems(){return [{label:'Paste',icon:'📋',key:'Ctrl+V',act:()=>paste('all')},{label:'Paste Values',icon:'123',desc:'Numbers only — removes the formulas behind them',act:()=>paste('values')},{label:'Paste Formulas',icon:'fx',act:()=>paste('formulas')},{label:'Paste Formatting',icon:'🖌',act:()=>paste('formats')},{label:'Transpose',icon:'⤡',desc:'Turn rows into columns',act:()=>paste('transpose')}];}

/* ================= fill ================= */
function applyFill(s,t){
  if(s.r1===t.r1&&s.r2===t.r2&&s.c1===t.c1&&s.c2===t.c2){renderSel();return;}
  if(!mut())return;const cs=sh().cells;const h=s.r2-s.r1+1,w=s.c2-s.c1+1;
  const vertical=t.r1!==s.r1||t.r2!==s.r2;
  // linear series for 2+ numeric constants along direction
  const series={};
  if(vertical&&h>=2){for(let c=s.c1;c<=s.c2;c++){const vs=[];for(let r=s.r1;r<=s.r2;r++){const x=cs[ref(r,c)];vs.push(x&&x.raw&&x.raw[0]!=='='?XL.toNum(x.raw):null);}if(vs.every(v=>v!==null)){const st=(vs[vs.length-1]-vs[0])/(vs.length-1);series[c]={first:vs[0],step:st,base:s.r1};}}}
  if(!vertical&&w>=2){for(let r=s.r1;r<=s.r2;r++){const vs=[];for(let c=s.c1;c<=s.c2;c++){const x=cs[ref(r,c)];vs.push(x&&x.raw&&x.raw[0]!=='='?XL.toNum(x.raw):null);}if(vs.every(v=>v!==null)){const st=(vs[vs.length-1]-vs[0])/(vs.length-1);series['r'+r]={first:vs[0],step:st,base:s.c1};}}}
  for(let r=t.r1;r<=t.r2;r++)for(let c=t.c1;c<=t.c2;c++){
    if(r>=s.r1&&r<=s.r2&&c>=s.c1&&c<=s.c2)continue;
    const sr=s.r1+(((r-s.r1)%h)+h)%h,sc=s.c1+(((c-s.c1)%w)+w)%w;
    const src=clone(cs[ref(sr,sc)]);const key=ref(r,c);
    if(!src){delete cs[key];continue;}
    const se=vertical?series[c]:series['r'+r];
    if(se){src.raw=String(Math.round((se.first+se.step*((vertical?r:c)-se.base))*1e9)/1e9);}
    else src.raw=XL.shiftFormula(src.raw,r-sr,c-sc);
    delete src.note;cs[key]=src;
  }
  setRange(t);render();save();afterChange();
  toast(Object.keys(series).length?'Filled a number series (it continued the pattern)':'Filled! Excel adjusted the cell addresses for you');
}
function fillDir(dir){
  const R=rect();
  if(dir==='down'){if(R.r1===R.r2){if(R.r1===0)return;applyFill({...R,r1:R.r1-1,r2:R.r1-1},{...R,r1:R.r1-1});}else applyFill({...R,r2:R.r1},R);}
  else{if(R.c1===R.c2){if(R.c1===0)return;applyFill({...R,c1:R.c1-1,c2:R.c1-1},{...R,c1:R.c1-1});}else applyFill({...R,c2:R.c1},R);}
}

/* ================= clear ================= */
function clearSel(what){
  if(S.editing)return;const R=rect();const cs=sh().cells;
  if(!mut())return;
  for(let r=R.r1;r<=R.r2;r++)for(let c=R.c1;c<=R.c2;c++){const k=ref(r,c);const x=cs[k];if(!x)continue;
    if(what==='all')delete cs[k];
    else if(what==='contents'){x.raw='';}
    else if(what==='formats'){cs[k]={raw:x.raw};if(x.note)cs[k].note=x.note;if(x.dv)cs[k].dv=x.dv;}
    else if(what==='notes'){delete x.note;}
  }
  if(what==='all'||what==='formats'){const s=sh();s.cf=s.cf.filter(rule=>{const g=parseRange(rule.range);return !(g&&g.r1>=R.r1&&g.r2<=R.r2&&g.c1>=R.c1&&g.c2<=R.c2);});s.merges=s.merges.filter(m=>!(m.r1>=R.r1&&m.r2<=R.r2&&m.c1>=R.c1&&m.c2<=R.c2));}
  render();save();afterChange();
}

/* ================= formatting ================= */
function forSel(fn,noRender){
  if(S.editing)commitEdit(0,0);
  if(!mut())return false;const R=rect();const cs=sh().cells;
  for(let r=R.r1;r<=R.r2;r++)for(let c=R.c1;c<=R.c2;c++){const k=ref(r,c);if(!cs[k])cs[k]={raw:''};fn(cs[k],k,r,c,R);}
  if(!noRender){render();save();afterChange();}return true;
}
function activeCell(){return sh().cells[ref(S.ar,S.ac)]||{};}
function toggleProp(p){const v=!activeCell()[p];forSel(c=>{if(v)c[p]=true;else delete c[p];});}
function setFmt(f,extra){forSel(c=>{c.fmt=f;delete c.dec;delete c.sym;delete c.neg;delete c.thou;if(f==='general')delete c.fmt;Object.assign(c,extra||{});});}
function decimals(delta){forSel((c,k,r,cc)=>{const v=val(r,cc);if(typeof v!=='number')return;const f=c.fmt||'general';const cur=c.dec!=null?c.dec:(f==='general'?XL.decimalsOf(v):XL.defDec(f));c.dec=Math.max(0,Math.min(10,cur+delta));});}
function setAlign(a){const cur=activeCell().align;forSel(c=>{if(cur===a)delete c.align;else c.align=a;});}
function setFont(prop,v){forSel(c=>{if(v==null||v==='')delete c[prop];else c[prop]=v;});}
function growFont(d){forSel(c=>{const s=(c.fs||13)+d;c.fs=Math.max(8,Math.min(36,s));});}
function setBorder(kind){
  forSel((c,k,r,cc,R)=>{
    c.bd=c.bd||{};
    const top=r===R.r1,bot=r===R.r2,lft=cc===R.c1,rgt=cc===R.c2;
    switch(kind){
      case 'none':delete c.bd;return;
      case 'all':c.bd={t:'thin',b:'thin',l:'thin',r:'thin'};break;
      case 'outside':if(top)c.bd.t='thin';if(bot)c.bd.b='thin';if(lft)c.bd.l='thin';if(rgt)c.bd.r='thin';break;
      case 'thickbox':if(top)c.bd.t='thick';if(bot)c.bd.b='thick';if(lft)c.bd.l='thick';if(rgt)c.bd.r='thick';break;
      case 'bottom':if(bot)c.bd.b='thin';break;
      case 'top':if(top)c.bd.t='thin';break;
      case 'left':if(lft)c.bd.l='thin';break;
      case 'right':if(rgt)c.bd.r='thin';break;
      case 'dbottom':if(bot)c.bd.b='double';break;
      case 'thickbottom':if(bot)c.bd.b='thick';break;
      case 'topbottom':if(top)c.bd.t='thin';if(bot)c.bd.b='thin';break;
      case 'topdbottom':if(top)c.bd.t='thin';if(bot)c.bd.b='double';break;
    }
  });
}
const BORDER_ITEMS=()=>[{hdr:'Borders'},{label:'Bottom Border',icon:'▁',act:()=>setBorder('bottom')},{label:'Top Border',icon:'▔',act:()=>setBorder('top')},{label:'Left Border',icon:'▏',act:()=>setBorder('left')},{label:'Right Border',icon:'▕',act:()=>setBorder('right')},'-',{label:'No Border',icon:'⬚',act:()=>setBorder('none')},{label:'All Borders',icon:'⊞',act:()=>setBorder('all')},{label:'Outside Borders',icon:'□',act:()=>setBorder('outside')},{label:'Thick Outside Borders',icon:'▣',act:()=>setBorder('thickbox')},'-',{label:'Bottom Double Border',icon:'═',desc:'Used under grand totals in accounts',act:()=>setBorder('dbottom')},{label:'Thick Bottom Border',icon:'▂',act:()=>setBorder('thickbottom')},{label:'Top and Bottom Border',icon:'☰',act:()=>setBorder('topbottom')},{label:'Top and Double Bottom Border',icon:'≣',desc:'The classic accounting “total” line',act:()=>setBorder('topdbottom')}];
function toggleWrap(){const v=!activeCell().wrap;forSel(c=>{if(v)c.wrap=true;else delete c.wrap;});}
function mergeCells(center,across){
  const R=rect();const s=sh();
  const ex=s.merges.find(m=>m.r1===R.r1&&m.c1===R.c1&&m.r2===R.r2&&m.c2===R.c2);
  if(ex&&!across){unmerge();return;}
  if(R.r1===R.r2&&R.c1===R.c2){toast('Select two or more cells to merge');return;}
  let others=0;for(let r=R.r1;r<=R.r2;r++)for(let c=R.c1;c<=R.c2;c++){if((r!==R.r1||c!==R.c1)&&!isEmpty(r,c))others++;}
  const go=()=>{if(!mut())return;
    s.merges=s.merges.filter(m=>!(m.r1<=R.r2&&m.r2>=R.r1&&m.c1<=R.c2&&m.c2>=R.c1));
    const rows=across?Array.from({length:R.r2-R.r1+1},(_,i)=>R.r1+i):[R.r1];
    for(const r0 of rows){const m=across?{r1:r0,r2:r0,c1:R.c1,c2:R.c2}:R;
      for(let r=m.r1;r<=m.r2;r++)for(let c=m.c1;c<=m.c2;c++)if((r!==m.r1||c!==m.c1)&&s.cells[ref(r,c)])s.cells[ref(r,c)].raw='';
      s.merges.push({r1:m.r1,c1:m.c1,r2:m.r2,c2:m.c2});
      if(center){const tl=s.cells[ref(m.r1,m.c1)]||(s.cells[ref(m.r1,m.c1)]={raw:''});tl.align='center';}}
    render();save();afterChange();};
  if(others)dlg({title:'Merge cells',body:'Merging cells only keeps the <b>upper-left</b> value and discards the others.',buttons:[{label:'OK',pri:true,act:go},{label:'Cancel'}]});else go();
}
function unmerge(){const R=rect();const s=sh();if(!mut())return;s.merges=s.merges.filter(m=>!(m.r1<=R.r2&&m.r2>=R.r1&&m.c1<=R.c2&&m.c2>=R.c1));render();save();afterChange();}
function startPainter(){const c=clone(activeCell());delete c.raw;delete c.note;delete c.dv;S.painter=c;renderStatus();toast('🖌 Now click or drag over the cells to copy the formatting to');}
function applyPainter(){S.flags.style=true;const p=S.painter;S.painter=null;forSel(c=>{const raw=c.raw,note=c.note,dv=c.dv;for(const k in c)delete c[k];Object.assign(c,clone(p),{raw});if(note)c.note=note;if(dv)c.dv=dv;});toast('Formatting painted 🖌');}
const CELLSTYLES=[
  {hdr:'Good, Bad and Neutral'},
  {label:'Normal',act:()=>forSel(c=>{const raw=c.raw;for(const k in c)if(k!=='note'&&k!=='dv')delete c[k];c.raw=raw;})},
  {label:'Good',icon:'🟩',act:()=>forSel(c=>{c.fill='#c6efce';c.color='#006100';})},
  {label:'Bad',icon:'🟥',act:()=>forSel(c=>{c.fill='#ffc7ce';c.color='#9c0006';})},
  {label:'Neutral',icon:'🟨',act:()=>forSel(c=>{c.fill='#ffeb9c';c.color='#9c5700';})},
  {hdr:'Data and Model'},
  {label:'Input',icon:'🟧',desc:'Marks cells people should type into (assumptions)',act:()=>forSel(c=>{c.fill='#ffcc99';c.color='#3f3f76';c.bd={t:'thin',b:'thin',l:'thin',r:'thin'};})},
  {label:'Calculation',icon:'⬜',desc:'Marks cells that are worked out by formulas',act:()=>forSel(c=>{c.fill='#f2f2f2';c.color='#fa7d00';c.b=true;c.bd={t:'thin',b:'thin',l:'thin',r:'thin'};})},
  {label:'Note',icon:'🟡',act:()=>forSel(c=>{c.fill='#ffffcc';c.bd={t:'thin',b:'thin',l:'thin',r:'thin'};})},
  {hdr:'Titles and Headings'},
  {label:'Title',act:()=>forSel(c=>{c.fs=20;c.b=true;c.color='#1f3864';})},
  {label:'Heading 1',act:()=>forSel(c=>{c.fs=16;c.b=true;c.color='#1f3864';c.bd=Object.assign(c.bd||{},{b:'thick'});})},
  {label:'Heading 2',act:()=>forSel(c=>{c.fs=14;c.b=true;c.color='#1f3864';c.bd=Object.assign(c.bd||{},{b:'medium'});})},
  {label:'Total',desc:'Bold with a single top and double bottom border',act:()=>forSel(c=>{c.b=true;c.bd=Object.assign(c.bd||{},{t:'thin',b:'double'});})},
  {hdr:'Number Format'},
  {label:'Comma',act:()=>setFmt('accounting',{sym:false})},{label:'Currency',act:()=>setFmt('currency')},{label:'Percent',act:()=>setFmt('percent')},
];
function formatAsTable(color){
  S.flags.style=true;
  color=color||'#217346';
  const R=(rect().r1===rect().r2&&rect().c1===rect().c2)?currentRegion(S.ar,S.ac):rect();
  if(R.r1===R.r2){toast('Click inside a list of data first');return;}
  setRange(R);
  const light={'#217346':'#e2efda','#4472c4':'#d9e1f2','#ed7d31':'#fce4d6','#7f7f7f':'#ededed'}[color]||'#e2efda';
  forSel((c,k,r)=>{if(r===R.r1){c.fill=color;c.color='#fff';c.b=true;}else{if((r-R.r1)%2===0)c.fill=light;else delete c.fill;}if(r===R.r2){c.bd=Object.assign(c.bd||{},{b:'thin'});}},true);
  sh().filter={r1:R.r1,c1:R.c1,r2:R.r2,c2:R.c2,crit:{}};
  render();save();afterChange();toast('Formatted as a table with filter buttons');
}

/* ================= conditional formatting ================= */
function cfAdd(rule){if(!mut())return;rule.range=rectStr();sh().cf.push(rule);render();save();afterChange();}
function cfDialog(type){
  const titles={gt:'Greater Than',lt:'Less Than',between:'Between',eq:'Equal To',dup:'Duplicate Values',top:'Top 10 Items',bottom:'Bottom 10 Items'};
  const lab={gt:'Format cells that are GREATER THAN:',lt:'Format cells that are LESS THAN:',between:'Format cells that are BETWEEN:',eq:'Format cells that are EQUAL TO:',dup:'Format cells that contain duplicate values:',top:'Format cells that rank in the TOP:',bottom:'Format cells that rank in the BOTTOM:'};
  const two=type==='between',none=type==='dup';
  dlg({title:titles[type],width:420,body:`<div>${lab[type]}</div>${none?'':`<div class="row2" style="margin-top:6px"><div><input type="text" id="cf1" value="${type==='top'||type==='bottom'?10:''}"></div>${two?'<div style="flex:0;padding-top:6px">and</div><div><input type="text" id="cf2"></div>':''}</div>`}
    <label class="f">with</label><select id="cfs"><option value="red">Light Red Fill with Dark Red Text</option><option value="yellow">Yellow Fill with Dark Yellow Text</option><option value="green">Green Fill with Dark Green Text</option></select>
    <div class="hint">Applies to ${rectStr()}</div>`,
    buttons:[{label:'OK',pri:true,act:d=>{const v1=none?null:(type==='eq'?q(d,'#cf1').value:XL.toNum(q(d,'#cf1').value));if(!none&&(v1===null||v1==='')){toast('Type a value');return false;}const v2=two?XL.toNum(q(d,'#cf2').value):null;cfAdd({type,v1,v2,style:q(d,'#cfs').value});}},{label:'Cancel'}]});
}
function cfManage(){
  const s=sh();
  const rows=s.cf.map((r,i)=>`<tr><td>${esc({gt:'Greater than '+r.v1,lt:'Less than '+r.v1,between:`Between ${r.v1} and ${r.v2}`,eq:'Equal to '+r.v1,dup:'Duplicate values',top:'Top '+r.v1,bottom:'Bottom '+r.v1,above:'Above average',neg:'Negative numbers in red',bars:'Data bars',scale:'Colour scale'}[r.type])}</td><td>${esc(r.range)}</td><td><button class="btn sm" data-del="${i}">Delete</button></td></tr>`).join('');
  const d=dlg({title:'Conditional Formatting Rules Manager',width:480,body:s.cf.length?`<table class="nmtable"><tr><th>Rule</th><th>Applies to</th><th></th></tr>${rows}</table>`:'No rules on this sheet yet.',buttons:[{label:'Close',pri:true}]});
  d.querySelectorAll('[data-del]').forEach(b=>b.onclick=()=>{if(!mut())return;s.cf.splice(+b.dataset.del,1);render();save();d.close();cfManage();});
}
function cfClear(all){if(!mut())return;const s=sh();if(all)s.cf=[];else{const R=rect();s.cf=s.cf.filter(r=>{const g=parseRange(r.range);return !(g.r1<=R.r2&&g.r2>=R.r1&&g.c1<=R.c2&&g.c2>=R.c1);});}render();save();afterChange();}
const CF_ITEMS=()=>[
  {label:'Highlight Cells Rules',icon:'▤',sub:[{label:'Greater Than…',act:()=>cfDialog('gt')},{label:'Less Than…',act:()=>cfDialog('lt')},{label:'Between…',act:()=>cfDialog('between')},{label:'Equal To…',act:()=>cfDialog('eq')},{label:'Duplicate Values…',act:()=>cfDialog('dup')},{label:'Negative numbers in red',act:()=>cfAdd({type:'neg'})}]},
  {label:'Top/Bottom Rules',icon:'⇅',sub:[{label:'Top 10 Items…',act:()=>cfDialog('top')},{label:'Bottom 10 Items…',act:()=>cfDialog('bottom')},{label:'Above Average',act:()=>cfAdd({type:'above',style:'green'})}]},
  {label:'Data Bars',icon:'📊',sub:[{label:'Blue Data Bar',act:()=>cfAdd({type:'bars',color:'#63a6e0'})},{label:'Green Data Bar',act:()=>cfAdd({type:'bars',color:'#63be7b'})},{label:'Orange Data Bar',act:()=>cfAdd({type:'bars',color:'#ffb628'})}]},
  {label:'Color Scales',icon:'🌈',sub:[{label:'Red – Yellow – Green',desc:'Low values red, high values green',act:()=>cfAdd({type:'scale'})}]},
  '-',{label:'Clear Rules from Selected Cells',icon:'🧹',act:()=>cfClear(false)},{label:'Clear Rules from Entire Sheet',icon:'🧹',act:()=>cfClear(true)},{label:'Manage Rules…',icon:'⚙',act:cfManage}];

/* ================= structural: insert / delete rows & columns ================= */
function structural(axis,ins){
  const R=rect();const at=axis==='r'?R.r1:R.c1;const n=axis==='r'?R.r2-R.r1+1:R.c2-R.c1+1;const MAX=axis==='r'?ROWS:COLS;
  if(sh().protect){protectMsg();return;}
  mut('wb');const name=S.cur;const s=sh();
  const mapIdx=i=>ins?(i>=at?i+n:i):(i<at?i:i>=at+n?i-n:null);
  const mapRng=(a,b)=>{if(ins)return [a>=at?a+n:a,b>=at?b+n:b];const na=a<at?a:(a>=at+n?a-n:at);const nb=b<at?b:(b>=at+n?b-n:at-1);return nb<na?null:[na,nb];};
  const nc={};for(const k in s.cells){const p=parseRef(k);const idx=axis==='r'?p.r:p.c;const m=mapIdx(idx);if(m===null||m>=MAX)continue;nc[axis==='r'?ref(m,p.c):ref(p.r,m)]=s.cells[k];}s.cells=nc;
  const fix=raw=>raw;
  const resolve=sn=>S.wb.order.find(x=>x.toUpperCase()===String(sn).toUpperCase());
  const adjFormula=(raw,home)=>XL.mapRefs(raw,info=>{
    const target=info.sheet?resolve(info.sheet):home;if(target!==name)return;
    const pre=XL.sheetPrefix(info.sheet);
    if(!info.b){const m=mapIdx(info.a[axis]);if(m===null)return '#REF!';return pre+XL.fmtRef({...info.a,[axis]:m});}
    const lo=Math.min(info.a[axis],info.b[axis]),hi=Math.max(info.a[axis],info.b[axis]);const m=mapRng(lo,hi);if(!m)return '#REF!';
    return pre+XL.fmtRef({...info.a,[axis]:m[0]})+':'+XL.fmtRef({...info.b,[axis]:m[1]});
  });
  for(const sn of S.wb.order){const cs=S.wb.sheets[sn].cells;for(const k in cs){if(cs[k].raw&&cs[k].raw[0]==='=')cs[k].raw=adjFormula(cs[k].raw,sn);}}
  for(const k in S.wb.names){const v=adjFormula('='+S.wb.names[k],null).slice(1);if(v.includes('#REF!'))delete S.wb.names[k];else S.wb.names[k]=v;}
  const adjRect=g=>{if(!g)return null;const k1=axis==='r'?'r1':'c1',k2=axis==='r'?'r2':'c2';const m=mapRng(g[k1],g[k2]);if(!m)return null;const o={...g};o[k1]=m[0];o[k2]=Math.min(MAX-1,m[1]);return o;};
  const adjStr=str=>{const g=adjRect(parseRange(str));return g?rectStr(g):null;};
  s.cf=s.cf.map(r=>{const x=adjStr(r.range);return x?{...r,range:x}:null;}).filter(Boolean);
  s.charts=s.charts.map(ch=>{const x=adjStr(ch.range);return x?{...ch,range:x}:null;}).filter(Boolean);
  s.merges=s.merges.map(adjRect).filter(Boolean);
  if(s.filter){const f=adjRect(s.filter);s.filter=f?{...f,crit:{}}:null;}
  if(s.printArea)s.printArea=adjStr(s.printArea);
  if(axis==='c'){if(ins){s.colW.splice(at,0,...Array(n).fill(88));s.colW.length=COLS;}else{s.colW.splice(at,n);while(s.colW.length<COLS)s.colW.push(88);}}
  fullRender();afterChange();
  toast(`${ins?'Inserted':'Deleted'} ${n} ${axis==='r'?'row':'column'}${n>1?'s':''} — formulas were updated to match`);
}

/* ================= sort & filter ================= */
function detectHeader(R){
  if(R.r1===R.r2)return false;let allText=true;
  for(let c=R.c1;c<=R.c2;c++){const v=val(R.r1,c);if(typeof v!=='string'||v==='')allText=false;}
  if(!allText)return false;
  for(let r=R.r1+1;r<=R.r2;r++)for(let c=R.c1;c<=R.c2;c++)if(typeof val(r,c)==='number')return true;
  return false;
}
function sortRegion(){const s=sh();if(s.filter&&S.ac>=s.filter.c1&&S.ac<=s.filter.c2&&S.ar>=s.filter.r1&&S.ar<=s.filter.r2)return {R:{r1:s.filter.r1,r2:s.filter.r2,c1:s.filter.c1,c2:s.filter.c2},hdr:true};const R0=rect();const R=(R0.r1===R0.r2&&R0.c1===R0.c2)?currentRegion(S.ar,S.ac):R0;return {R,hdr:detectHeader(R)};}
function doSort(R,hdr,keys){
  if(!mut())return;const cs=sh().cells;const start=hdr?R.r1+1:R.r1;
  const rows=[];for(let r=start;r<=R.r2;r++){const cells=[];for(let c=R.c1;c<=R.c2;c++)cells.push(cs[ref(r,c)]);rows.push({r,cells,keys:keys.map(k=>val(r,k.col))});}
  const cmp=(a,b)=>{for(let i=0;i<keys.length;i++){const x=a.keys[i],y=b.keys[i];const ex=x===''||x===undefined,ey=y===''||y===undefined;if(ex&&ey)continue;if(ex)return 1;if(ey)return -1;let c;const tx=typeof x==='number'?0:1,ty=typeof y==='number'?0:1;if(tx!==ty)c=tx-ty;else c=typeof x==='number'?x-y:String(x).toLowerCase().localeCompare(String(y).toLowerCase());if(c)return keys[i].desc?-c:c;}return 0;};
  rows.sort(cmp);
  rows.forEach((row,i)=>{const nr=start+i;row.cells.forEach((cell,j)=>{const k=ref(nr,R.c1+j);if(!cell){delete cs[k];return;}const n=clone(cell);n.raw=XL.shiftFormula(n.raw,nr-row.r,0);cs[k]=n;});});
  render();save();afterChange();
}
function sortQuick(desc){const {R,hdr}=sortRegion();if(R.r2-R.r1<1){toast('Click inside a list of data first');return;}const col=Math.max(R.c1,Math.min(R.c2,S.ac));doSort(R,hdr,[{col,desc}]);const h=hdr?val(R.r1,col):colName(col);toast(`Sorted by ${esc(h)} — ${desc?'largest to smallest / Z→A':'smallest to largest / A→Z'}`);}
function sortDlg(){
  const {R,hdr}=sortRegion();if(R.r2-R.r1<1){toast('Click inside a list of data first');return;}
  const opts=hdr0=>{let o='';for(let c=R.c1;c<=R.c2;c++)o+=`<option value="${c}">${esc(hdr0?val(R.r1,c):'Column '+colName(c))}</option>`;return o;};
  const lvl=i=>`<div class="row2" style="margin-top:6px"><div><label class="f">${i?'Then by':'Sort by'}</label><select class="sc"><option value="">${i?'(none)':''}</option>${opts(hdr)}</select></div><div><label class="f">Order</label><select class="so"><option value="0">Smallest to Largest / A to Z</option><option value="1">Largest to Smallest / Z to A</option></select></div></div>`;
  dlg({title:'Sort',width:480,body:`<label class="chk"><input type="checkbox" id="hdrc" ${hdr?'checked':''}> My data has headers</label>${lvl(0)}${lvl(1)}<div class="hint">Range: ${rectStr(R)}</div>`,
    mount:d=>{d.querySelector('.sc').value=String(Math.max(R.c1,Math.min(R.c2,S.ac)));},
    buttons:[{label:'OK',pri:true,act:d=>{const keys=[];d.querySelectorAll('.row2').forEach(rw=>{const c=rw.querySelector('.sc').value;if(c!=='')keys.push({col:+c,desc:rw.querySelector('.so').value==='1'});});if(!keys.length)return false;doSort(R,q(d,'#hdrc').checked,keys);}},{label:'Cancel'}]});
}
function toggleFilter(){
  const s=sh();if(s.protect){protectMsg();return;}
  if(s.filter){mut();s.filter=null;render();save();afterChange();toast('Filter removed');return;}
  const R0=rect();const R=(R0.r1===R0.r2)?currentRegion(S.ar,S.ac):R0;if(R.r2-R.r1<1){toast('Click inside a list of data first');return;}
  mut();s.filter={r1:R.r1,c1:R.c1,r2:R.r2,c2:R.c2,crit:{}};render();save();afterChange();toast('Filter on — use the ▾ buttons in the header row');
}
function clearFilter(){const s=sh();if(!s.filter)return;mut();s.filter.crit={};render();save();afterChange();}
function filterMenu(col,btn){
  const s=sh();const f=s.filter;const p=plainCtx();const vals=new Set();
  for(let r=f.r1+1;r<=f.r2;r++){const v=XL.cellValue(p,S.cur,r,col);vals.add(XL.display(v,s.cells[ref(r,col)]).text);}
  const list=[...vals].sort((a,b)=>{const x=XL.toNum(a),y=XL.toNum(b);if(x!==null&&y!==null)return x-y;return a.localeCompare(b);});
  const cur=f.crit[col];const r=btn.getBoundingClientRect();const colTitle=val(f.r1,col);
  const m=showMenu([
    {label:'Sort Smallest to Largest / A→Z',icon:'↑',act:()=>{doSort({r1:f.r1,r2:f.r2,c1:f.c1,c2:f.c2},true,[{col,desc:false}]);}},
    {label:'Sort Largest to Smallest / Z→A',icon:'↓',act:()=>{doSort({r1:f.r1,r2:f.r2,c1:f.c1,c2:f.c2},true,[{col,desc:true}]);}},
    '-',{label:`Clear Filter From "${colTitle}"`,icon:'⊘',dis:!cur,act:()=>{mut();delete f.crit[col];render();save();afterChange();}},
    {html:`<div style="padding:4px 12px;width:240px"><input type="text" placeholder="Search" class="fs" style="width:100%;border:1px solid #ccc;border-radius:3px;padding:3px 6px;margin-bottom:4px"><div class="flist"><label><input type="checkbox" class="fall" ${!cur?'checked':''}> <b>(Select All)</b></label>${list.map(v=>`<label><input type="checkbox" class="fv" value="${esc(v)}" ${!cur||cur.includes(v)?'checked':''}> ${esc(v||'(Blanks)')}</label>`).join('')}</div><div style="display:flex;gap:6px;justify-content:flex-end;margin-top:6px"><button class="btn sm pri fok">OK</button><button class="btn sm fcan">Cancel</button></div></div>`,
     mount:d=>{
      d.addEventListener('mousedown',e=>e.stopPropagation());
      const all=d.querySelector('.fall');all.onchange=()=>d.querySelectorAll('.fv').forEach(x=>{if(x.parentElement.style.display!=='none')x.checked=all.checked;});
      d.querySelector('.fs').oninput=e=>{const t=e.target.value.toLowerCase();d.querySelectorAll('.fv').forEach(x=>{x.parentElement.style.display=x.value.toLowerCase().includes(t)?'':'none';});};
      d.querySelector('.fcan').onclick=closeMenus;
      d.querySelector('.fok').onclick=()=>{const ch=[...d.querySelectorAll('.fv')].filter(x=>x.checked&&x.parentElement.style.display!=='none').map(x=>x.value);closeMenus();mut();f.crit[col]=ch.length===list.length?null:ch;if(f.crit[col])S.flags.filtered=true;render();save();afterChange();const hid=S.hidden[S.cur];toast(`Showing ${f.r2-f.r1-(hid?hid.size:0)} of ${f.r2-f.r1} rows`);};
     }}
  ],r.left,r.bottom+2);
}

/* ================= data tools ================= */
function textToColumns(){
  const R=rect();
  dlg({title:'Convert Text to Columns',width:420,body:`<p style="margin:0 0 6px">Splits each cell in <b>${colName(R.c1)}${R.r1+1}:${colName(R.c1)}${R.r2+1}</b> into separate columns. Handy for bank statements or data pasted from other systems.</p><b>Delimiters</b><label class="chk"><input type="checkbox" class="dl" value="," checked> Comma</label><label class="chk"><input type="checkbox" class="dl" value=";"> Semicolon</label><label class="chk"><input type="checkbox" class="dl" value=" "> Space</label><label class="chk"><input type="checkbox" class="dl" value="\t"> Tab</label><label class="chk">Other: <input type="text" id="dlo" style="width:40px"></label>`,
    buttons:[{label:'Finish',pri:true,act:d=>{const ds=[...d.querySelectorAll('.dl:checked')].map(x=>x.value);const o=q(d,'#dlo').value;if(o)ds.push(o);if(!ds.length)return false;if(!mut())return;const re=new RegExp('['+ds.map(x=>x.replace(/[\]\\^-]/g,'\\$&')).join('')+']');const cs=sh().cells;let n=0;
      for(let r=R.r1;r<=R.r2;r++){const k=ref(r,R.c1);const x=cs[k];if(!x||!x.raw||x.raw[0]==='=')continue;const parts=x.raw.split(re).map(t=>t.trim());parts.forEach((p,i)=>{const c=R.c1+i;if(c>=COLS)return;const kk=ref(r,c);cs[kk]=Object.assign(cs[kk]||{},{raw:p});});n++;}
      render();save();afterChange();toast(`Split ${n} cell${n!==1?'s':''}`);}},{label:'Cancel'}]});
}
function removeDuplicates(){
  const R0=rect();const R=(R0.r1===R0.r2)?currentRegion(S.ar,S.ac):R0;const hdr=detectHeader(R);
  let cols='';for(let c=R.c1;c<=R.c2;c++)cols+=`<label><input type="checkbox" class="rc" value="${c}" checked> ${esc(hdr?val(R.r1,c):'Column '+colName(c))}</label>`;
  dlg({title:'Remove Duplicates',width:380,body:`<p style="margin:0 0 6px">Removes rows that are exact repeats, based on the ticked columns.</p><label class="chk"><input type="checkbox" id="rh" ${hdr?'checked':''}> My data has headers</label><div class="flist">${cols}</div>`,
    buttons:[{label:'OK',pri:true,act:d=>{const use=[...d.querySelectorAll('.rc:checked')].map(x=>+x.value);if(!use.length)return false;if(!mut())return;const h=q(d,'#rh').checked;const start=h?R.r1+1:R.r1;const cs=sh().cells;const seen=new Set();const keep=[];let removed=0;
      for(let r=start;r<=R.r2;r++){const key=use.map(c=>String(val(r,c)).toLowerCase()).join('\u0001');if(seen.has(key)){removed++;continue;}seen.add(key);const row=[];for(let c=R.c1;c<=R.c2;c++)row.push(cs[ref(r,c)]);keep.push({r,row});}
      for(let r=start;r<=R.r2;r++)for(let c=R.c1;c<=R.c2;c++)delete cs[ref(r,c)];
      keep.forEach((k,i)=>k.row.forEach((cell,j)=>{if(cell){const n=clone(cell);n.raw=XL.shiftFormula(n.raw,start+i-k.r,0);cs[ref(start+i,R.c1+j)]=n;}}));
      render();save();afterChange();alertDlg('Remove Duplicates',`<b>${removed}</b> duplicate value${removed!==1?'s':''} found and removed; <b>${keep.length}</b> unique value${keep.length!==1?'s':''} remain.`);}},{label:'Cancel'}]});
}
function dataValidationDlg(){
  const c0=activeCell().dv||{type:'any'};
  dlg({title:'Data Validation',width:420,body:`<p style="margin:0 0 6px">Control what people can type into ${rectStr()}. Great for input sheets — it stops typing mistakes.</p>
    <label class="f">Allow</label><select id="dvt"><option value="any">Any value</option><option value="whole">Whole number</option><option value="decimal">Decimal</option><option value="list">List (drop-down)</option></select>
    <div id="dvnum"><div class="row2"><div><label class="f">Minimum</label><input type="text" id="dvmin" value="${c0.min??''}"></div><div><label class="f">Maximum</label><input type="text" id="dvmax" value="${c0.max??''}"></div></div></div>
    <div id="dvlist"><label class="f">Source</label><input type="text" id="dvsrc" value="${esc(c0.src||(c0.items||[]).join(', '))}" placeholder="e.g. North, South, East  or  =$H$2:$H$4"><div class="hint">Separate items with commas, or point to a range.</div></div>`,
    mount:d=>{const t=q(d,'#dvt');t.value=c0.type;const upd=()=>{q(d,'#dvnum').style.display=t.value==='whole'||t.value==='decimal'?'':'none';q(d,'#dvlist').style.display=t.value==='list'?'':'none';};t.onchange=upd;upd();},
    buttons:[{label:'OK',pri:true,act:d=>{const t=q(d,'#dvt').value;let dv=null;
      if(t==='list'){const src=q(d,'#dvsrc').value.trim();let items;if(src[0]==='='){const g=parseRange(src.slice(1).replace(/\$/g,''));if(!g){toast('That range isn\'t valid');return false;}items=[];for(let r=g.r1;r<=g.r2;r++)for(let c=g.c1;c<=g.c2;c++){const v=val(r,c);if(v!=='')items.push(String(v));}}else items=src.split(',').map(x=>x.trim()).filter(Boolean);if(!items.length)return false;dv={type:'list',items,src};}
      else if(t!=='any')dv={type:t,min:q(d,'#dvmin').value,max:q(d,'#dvmax').value};
      forSel(c=>{if(dv)c.dv=clone(dv);else delete c.dv;});toast(dv?'Validation added'+(dv.type==='list'?' — click the ▼ next to the cell to pick':''):'Validation removed');}},{label:'Cancel'}]});
}
function dvMenu(btn){const cell=activeCell();if(!cell.dv)return;const r=btn.getBoundingClientRect();showMenu(cell.dv.items.map(it=>({label:it,act:()=>{if(!mut())return;const cs=sh().cells;const k=ref(S.ar,S.ac);cs[k]=cs[k]||{raw:''};cs[k].raw=it;render();save();afterChange();}})),r.left-150,r.bottom+2);}
function circleInvalid(){const cs=sh().cells;S.highlight=[];for(const k in cs){const x=cs[k];if(x.dv&&x.raw&&!validate(x,x.raw)){const p=parseRef(k);S.highlight.push({r1:p.r,c1:p.c,r2:p.r,c2:p.c});}}renderSel();toast(S.highlight.length?`${S.highlight.length} invalid cell(s) circled`:'No invalid data found ✓');}
function importCsvDlg(){
  dlg({title:'Import from Text/CSV',width:520,body:`<p style="margin:0 0 6px">Paste the contents of a CSV file (e.g. a bank statement export). It will be placed starting at <b>${ref(S.ar,S.ac)}</b>.</p><textarea id="csvt" rows="10" style="font-family:Consolas,monospace">Date,Description,Amount
01/11/2026,Opening balance,5000
03/11/2026,"Supplier payment, beans",-1250.50
10/11/2026,Card sales,3420
15/11/2026,Rent,-1800</textarea>`,
    buttons:[{label:'Load',pri:true,act:d=>{if(!mut())return;const rows=parseCSV(q(d,'#csvt').value);const cs=sh().cells;rows.forEach((row,i)=>row.forEach((v,j)=>{const r=S.ar+i,c=S.ac+j;if(r>=ROWS||c>=COLS)return;const k=ref(r,c);const dt=XL.parseDateText(v);cs[k]=dt!==null?{raw:String(dt),fmt:'date'}:{raw:v};if(i===0&&rows.length>1)cs[k].b=true;}));render();save();afterChange();toast(`Imported ${rows.length} rows`);}},{label:'Cancel'}]});
}
function parseCSV(t){const out=[];let row=[],f='',q2=false;for(let i=0;i<t.length;i++){const ch=t[i];if(q2){if(ch==='"'){if(t[i+1]==='"'){f+='"';i++;}else q2=false;}else f+=ch;}else if(ch==='"')q2=true;else if(ch===','){row.push(f);f='';}else if(ch==='\n'||ch==='\r'){if(ch==='\r'&&t[i+1]==='\n')i++;row.push(f);out.push(row);row=[];f='';}else f+=ch;}if(f!==''||row.length){row.push(f);out.push(row);}return out.filter(r=>r.some(x=>x!==''));}
function toCSV(){const s=sh();const u=usedRange(s);if(!u)return '';const lines=[];for(let r=0;r<=u.r2;r++){const row=[];for(let c=0;c<=u.c2;c++){let t=XL.display(val(r,c),s.cells[ref(r,c)]).text;if(/[",\n]/.test(t))t='"'+t.replace(/"/g,'""')+'"';row.push(t);}lines.push(row.join(','));}return lines.join('\n');}
function usedRange(s){let r2=-1,c2=-1;for(const k in s.cells){if(s.cells[k].raw===''&&!s.cells[k].fill)continue;const p=parseRef(k);r2=Math.max(r2,p.r);c2=Math.max(c2,p.c);}return r2<0?null:{r1:0,c1:0,r2,c2};}

/* ================= goal seek ================= */
function goalSeekDlg(){
  dlg({title:'Goal Seek',width:360,body:`<p style="margin:0 0 4px;font-size:12px;color:#555">Works backwards: “What does this input need to be for the answer to equal my target?”</p>
    <label class="f">Set cell (must contain a formula)</label><input type="text" id="gs1" value="${ref(S.ar,S.ac)}">
    <label class="f">To value</label><input type="text" id="gs2">
    <label class="f">By changing cell (must be a typed number)</label><input type="text" id="gs3">`,
    buttons:[{label:'OK',pri:true,act:d=>{const a=parseRef(q(d,'#gs1').value),b=parseRef(q(d,'#gs3').value);const target=XL.toNum(q(d,'#gs2').value);
      if(!a||!b||target===null){toast('Fill in all three boxes');return false;}
      const cs=sh().cells;const ka=ref(a.r,a.c),kb=ref(b.r,b.c);
      if(!cs[ka]||cs[ka].raw[0]!=='='){alertDlg('Goal Seek','Cell '+ka+' must contain a formula.');return false;}
      if(cs[kb]&&cs[kb].raw[0]==='='){alertDlg('Goal Seek','Cell '+kb+' must contain a value, not a formula.');return false;}
      if(!mut())return;cs[kb]=cs[kb]||{raw:'0'};const orig=cs[kb].raw;
      const f=x=>{cs[kb].raw=String(x);const v=XL.cellValue(XL.makeCtx(S.wb,S.cur),S.cur,a.r,a.c);return typeof v==='number'?v-target:NaN;};
      let x0=XL.toNum(orig)||0,x1=x0===0?1:x0*1.1;let f0=f(x0),f1=f(x1);let ok=false;
      for(let i=0;i<200;i++){if(!isFinite(f1)||!isFinite(f0))break;if(Math.abs(f1)<1e-7){ok=true;break;}const d2=f1-f0;if(d2===0)break;const x2=x1-f1*(x1-x0)/d2;x0=x1;f0=f1;x1=x2;f1=f(x1);}
      if(!ok&&Math.abs(f1)<1e-4)ok=true;
      const result=Math.round(x1*1e6)/1e6;if(ok)S.flags.goalseek=true;cs[kb].raw=String(result);render();
      dlg({title:'Goal Seek Status',width:340,body:ok?`Goal Seeking with Cell ${ka}<br>found a solution.<br><br>Target value: <b>${target}</b><br>Current value: <b>${esc(XL.display(val(a.r,a.c),cs[ka]).text)}</b><br>${kb} was changed to <b>${result.toLocaleString()}</b>`:`Goal Seeking with Cell ${ka} may not have found a solution.`,
        buttons:[{label:'OK',pri:true,act:()=>{save();afterChange();}},{label:'Cancel',act:()=>{cs[kb].raw=orig;render();save();afterChange();}}]});
    }},{label:'Cancel'}]});
}

/* ================= pivot table ================= */
function pivotDlg(){
  const R0=rect();const R=(R0.r1===R0.r2)?currentRegion(S.ar,S.ac):R0;
  if(!detectHeader(R)){alertDlg('PivotTable','Click inside a list that has a <b>header row</b> (titles at the top of each column) first.');return;}
  let opts='';for(let c=R.c1;c<=R.c2;c++)opts+=`<option value="${c}">${esc(val(R.r1,c))}</option>`;
  dlg({title:'Create PivotTable',width:420,body:`<p style="margin:0 0 6px">A PivotTable summarises a long list in seconds — e.g. total sales by region, without writing formulas.</p><div class="hint">Source: ${esc(S.cur)}!${rectStr(R)} · Output: a new worksheet</div>
    <label class="f">Rows (group by)</label><select id="pvr">${opts}</select>
    <label class="f">Values (numbers to summarise)</label><select id="pvv">${opts}</select>
    <label class="f">Summarise values by</label><select id="pva"><option>Sum</option><option>Count</option><option>Average</option><option>Max</option><option>Min</option></select>`,
    mount:d=>{for(let c=R.c1;c<=R.c2;c++){if(typeof val(R.r1+1,c)==='string'){q(d,'#pvr').value=c;break;}}for(let c=R.c2;c>=R.c1;c--){if(typeof val(R.r1+1,c)==='number'){q(d,'#pvv').value=c;break;}}},
    buttons:[{label:'OK',pri:true,act:d=>{mut('wb-free');let i=1;while(S.wb.sheets['PivotTable'+i])i++;const name='PivotTable'+i;
      const p={sheet:name,src:S.cur,R,rowF:+q(d,'#pvr').value,valF:+q(d,'#pvv').value,agg:q(d,'#pva').value};
      S.wb.pivots=S.wb.pivots||[];S.wb.pivots.push(p);S.wb.sheets[name]=newSheet({colW:[150,140,...Array(COLS-2).fill(88)]});S.wb.order.splice(S.wb.order.indexOf(S.cur)+1,0,name);
      buildPivot(p);S.flags.pivot=true;switchSheet(name);toast('PivotTable created on a new sheet. If the source data changes, use Data → Refresh All.');}},{label:'Cancel'}]});
}
function buildPivot(p){
  const src=S.wb.sheets[p.src];if(!src)return;const ctx=XL.makeCtx(S.wb,p.src);const R=p.R;const groups={};const order=[];
  for(let r=R.r1+1;r<=R.r2;r++){const k=XL.display(XL.cellValue(ctx,p.src,r,p.rowF),src.cells[ref(r,p.rowF)]).text||'(blank)';const v=XL.cellValue(ctx,p.src,r,p.valF);if(!groups[k]){groups[k]=[];order.push(k);}groups[k].push(v);}
  const agg=arr=>{const n=arr.filter(x=>typeof x==='number');switch(p.agg){case 'Count':return arr.filter(x=>x!=='').length;case 'Average':return n.length?n.reduce((a,b)=>a+b,0)/n.length:0;case 'Max':return n.length?Math.max(...n):0;case 'Min':return n.length?Math.min(...n):0;default:return n.reduce((a,b)=>a+b,0);}};
  const s=S.wb.sheets[p.sheet];s.cells={};const vh=XL.display(XL.cellValue(ctx,p.src,R.r1,p.valF)).text;
  s.cells.A1={raw:'Row Labels',b:true,fill:'#ddebf7',bd:{b:'thin'}};s.cells.B1={raw:`${p.agg} of ${vh}`,b:true,fill:'#ddebf7',bd:{b:'thin'}};
  order.sort((a,b)=>a.localeCompare(b));let all=[];
  order.forEach((k,i)=>{s.cells[ref(i+1,0)]={raw:k};s.cells[ref(i+1,1)]={raw:String(Math.round(agg(groups[k])*100)/100),fmt:'accounting',sym:false};all=all.concat(groups[k]);});
  const gr=order.length+1;s.cells[ref(gr,0)]={raw:'Grand Total',b:true,fill:'#ddebf7',bd:{t:'thin'}};s.cells[ref(gr,1)]={raw:String(Math.round(agg(all)*100)/100),b:true,fill:'#ddebf7',fmt:'accounting',sym:false,bd:{t:'thin'}};
}
function refreshAll(){(S.wb.pivots||[]).forEach(buildPivot);render();save();toast('Refreshed all PivotTables and formulas');}

/* ================= notes ================= */
function noteDlg(){
  const c=activeCell();if(sh().protect){protectMsg();return;}
  dlg({title:(c.note?'Edit':'New')+' Note — '+ref(S.ar,S.ac),width:360,body:`<textarea id="nt" rows="5" placeholder="e.g. Rate quoted by the bank on 17 Nov">${esc(c.note||'')}</textarea><div class="hint">Notes are little sticky notes on a cell — great for explaining where a number came from.</div>`,
    buttons:[{label:'Save',pri:true,act:d=>{const t=q(d,'#nt').value.trim();if(!mut())return;const cs=sh().cells;const k=ref(S.ar,S.ac);cs[k]=cs[k]||{raw:''};if(t)cs[k].note=t;else delete cs[k].note;render();save();afterChange();toast(t?'Note added — hover over the red triangle to read it':'Note removed');}},{label:'Cancel'}]});
}
function deleteNote(){const c=sh().cells[ref(S.ar,S.ac)];if(!c||!c.note){toast('This cell has no note');return;}if(!mut())return;delete c.note;render();save();}
function stepNote(d){const keys=Object.keys(sh().cells).filter(k=>sh().cells[k].note).map(parseRef).sort((a,b)=>a.r-b.r||a.c-b.c);if(!keys.length){toast('No notes on this sheet');return;}const i=keys.findIndex(p=>p.r>S.ar||(p.r===S.ar&&p.c>S.ac));let t=d>0?(i<0?keys[0]:keys[i]):(()=>{const j=keys.map(p=>p.r<S.ar||(p.r===S.ar&&p.c<S.ac)).lastIndexOf(true);return keys[j<0?keys.length-1:j];})();select(t.r,t.c);scrollTo(t.r,t.c);showNoteBox(t.r,t.c,false);}

/* ================= find / go to ================= */
function findDlg(mode){
  let last=null;
  const d=dlg({title:'Find and Replace',width:420,noFocus:true,body:`<div class="dtabs"><button data-m="find">Find</button><button data-m="replace">Replace</button></div><label class="f">Find what</label><input type="text" id="fw"><div id="rwrap"><label class="f">Replace with</label><input type="text" id="rw"></div><label class="chk"><input type="checkbox" id="fcase"> Match case</label><div class="hint" id="fres"></div>`,
    buttons:[{label:'Replace All',act:dd=>{replaceAll(dd);return false;}},{label:'Replace',act:dd=>{replaceOne(dd);return false;}},{label:'Find Next',pri:true,act:dd=>{findNext(dd);return false;}},{label:'Close'}],
    mount:dd=>{const setM=m=>{dd.querySelectorAll('.dtabs button').forEach(b=>b.classList.toggle('on',b.dataset.m===m));q(dd,'#rwrap').style.display=m==='replace'?'':'none';[...dd.querySelectorAll('.df button')].slice(0,2).forEach(b=>b.style.display=m==='replace'?'':'none');};dd.querySelectorAll('.dtabs button').forEach(b=>b.onclick=()=>setM(b.dataset.m));setM(mode);setTimeout(()=>q(dd,'#fw').focus(),30);}});
  function matches(dd){const t=q(dd,'#fw').value;if(!t)return [];const mc=q(dd,'#fcase').checked;const cs=sh().cells;const out=[];for(let r=0;r<ROWS;r++)for(let c=0;c<COLS;c++){const x=cs[ref(r,c)];if(!x)continue;const disp=XL.display(val(r,c),x).text;const hay=[x.raw,disp];if(hay.some(h=>mc?h.includes(t):h.toLowerCase().includes(t.toLowerCase())))out.push({r,c});}return out;}
  function findNext(dd){const m=matches(dd);if(!m.length){q(dd,'#fres').textContent='Excel cannot find the data you\'re searching for.';return;}const i=m.findIndex(p=>p.r>S.ar||(p.r===S.ar&&p.c>S.ac));const t=m[i<0?0:i];select(t.r,t.c);scrollTo(t.r,t.c);last=t;q(dd,'#fres').textContent=`${m.length} match${m.length>1?'es':''} found.`;}
  function rep(x,dd){const t=q(dd,'#fw').value,w=q(dd,'#rw').value;const mc=q(dd,'#fcase').checked;const re=new RegExp(t.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),mc?'g':'gi');x.raw=x.raw.replace(re,w);}
  function replaceOne(dd){const cs=sh().cells;const x=cs[ref(S.ar,S.ac)];if(last&&x&&last.r===S.ar&&last.c===S.ac){if(!mut())return;rep(x,dd);render();save();}findNext(dd);}
  function replaceAll(dd){const m=matches(dd);if(!m.length){q(dd,'#fres').textContent='Nothing to replace.';return;}if(!mut())return;m.forEach(p=>rep(sh().cells[ref(p.r,p.c)],dd));render();save();afterChange();q(dd,'#fres').textContent=`All done. We made ${m.length} replacement${m.length>1?'s':''}.`;}
}
function gotoDlg(){
  const names=Object.keys(S.wb.names||{});
  dlg({title:'Go To',width:320,body:`${names.length?`<div class="flist" style="max-height:120px">${names.map(n=>`<div style="cursor:pointer;padding:2px" data-n="${n}">${n}</div>`).join('')}</div>`:''}<label class="f">Reference</label><input type="text" id="gr" placeholder="e.g. D14 or B4:D7">`,
    mount:d=>d.querySelectorAll('[data-n]').forEach(x=>x.onclick=()=>{q(d,'#gr').value=x.dataset.n;}),
    buttons:[{label:'Special…',act:()=>{goSpecialMenu();}},{label:'OK',pri:true,act:d=>{nb.value=q(d,'#gr').value;nb.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter'}));}},{label:'Cancel'}]});
}
function goSpecial(kind){
  const cs=sh().cells;S.highlight=[];let first=null;
  for(const k in cs){const x=cs[k];if(!x.raw&&kind!=='notes')continue;const p=parseRef(k);const v=val(p.r,p.c);
    const hit=kind==='formulas'?x.raw[0]==='=':kind==='constants'?x.raw[0]!=='='&&x.raw!=='':kind==='notes'?!!x.note:kind==='errors'?XL.isErr(v):false;
    if(hit){S.highlight.push({r1:p.r,c1:p.c,r2:p.r,c2:p.c});if(!first||p.r<first.r||(p.r===first.r&&p.c<first.c))first=p;}}
  if(first)select(first.r,first.c);renderSel();
  toast(S.highlight.length?`${S.highlight.length} cell(s) highlighted in purple (press Esc to clear)`:'No cells were found.');
}
function goSpecialMenu(){showMenu([{label:'Formulas',act:()=>goSpecial('formulas')},{label:'Constants (typed values)',act:()=>goSpecial('constants')},{label:'Notes',act:()=>goSpecial('notes')},{label:'Errors',act:()=>goSpecial('errors')}],window.innerWidth/2-100,window.innerHeight/2-60);}

/* ================= functions: insert function / arguments ================= */
const CATS=['Most Recently Used','All','Financial','Logical','Text','Date & Time','Lookup & Reference','Math & Trig','Statistical'];
S.recentFns=['SUM','AVERAGE','IF','VLOOKUP','PMT','SUMIF','COUNT','MAX','NPV','ROUND'];
function fnInfo(n){const x=XL.CAT.find(c=>c[0]===n);return x?{name:x[0],cat:x[1],desc:x[2],args:x[3]}:null;}
function fnSyntax(f){return `${f.name}(${f.args.map(a=>a[2]?'['+a[0]+']':a[0]).join(', ')})`;}
function insertFunctionDlg(){
  if(sh().protect){protectMsg();return;}
  let sel='SUM';
  dlg({title:'Insert Function',width:470,body:`<label class="f">Search for a function</label><div class="row2"><div><input type="text" id="ifs" placeholder="Describe what you want, e.g. loan payment"></div><div style="flex:0"><button class="btn" id="ifgo">Go</button></div></div>
    <label class="f">Or select a category</label><select id="ifc">${CATS.map(c=>`<option>${c}</option>`).join('')}</select>
    <label class="f">Select a function</label><div class="fnlist" id="ifl"></div><div class="syntax" id="ifsyn"></div><div id="ifdesc" style="font-size:12.5px;margin-top:3px;min-height:36px"></div>`,
    mount:d=>{
      const list=()=>{const cat=q(d,'#ifc').value;const term=q(d,'#ifs').value.trim().toLowerCase();let fns;
        if(term)fns=XL.CAT.filter(c=>c[0].toLowerCase().includes(term)||c[2].toLowerCase().includes(term)||(term.includes('loan')&&c[1]==='Financial')||(term.includes('look')&&c[1].startsWith('Lookup'))).map(c=>c[0]);
        else if(cat==='Most Recently Used')fns=S.recentFns;else if(cat==='All')fns=XL.CAT.map(c=>c[0]).sort();else fns=XL.CAT.filter(c=>c[1]===cat).map(c=>c[0]);
        if(!fns.includes(sel))sel=fns[0];
        q(d,'#ifl').innerHTML=fns.map(n=>`<div class="${n===sel?'on':''}" data-f="${n}">${n}</div>`).join('');show();
        d.querySelectorAll('#ifl div').forEach(x=>{x.onclick=()=>{sel=x.dataset.f;d.querySelectorAll('#ifl div').forEach(y=>y.classList.toggle('on',y===x));show();};x.ondblclick=()=>{d.close();funcArgsDlg(sel);};});};
      const show=()=>{const f=fnInfo(sel);if(!f){q(d,'#ifsyn').textContent='';q(d,'#ifdesc').textContent='';return;}q(d,'#ifsyn').textContent=fnSyntax(f);q(d,'#ifdesc').textContent=f.desc;};
      q(d,'#ifc').onchange=()=>{q(d,'#ifs').value='';list();};q(d,'#ifs').oninput=list;q(d,'#ifgo').onclick=list;list();
    },
    buttons:[{label:'OK',pri:true,act:d=>{if(!sel)return false;setTimeout(()=>funcArgsDlg(sel),0);}},{label:'Cancel'}]});
}
function previewExpr(t){
  t=t.trim();if(!t)return '';
  try{const ast=XL.parse(t);if(ast.t==='error')return '= '+(ast.e.err||'#ERROR');const ctx=mkctx();const v=XL.evalNode(ast,ctx);
    if(v&&v.range){const g=v.range;const vals=[];for(let r=g.r1;r<=g.r2&&vals.length<6;r++)for(let c=g.c1;c<=g.c2&&vals.length<6;c++){const x=XL.cellValue(ctx,g.sheet,r,c);vals.push(typeof x==='string'?'"'+x+'"':XL.display(x).text||'0');}return '= {'+vals.join(';')+((g.r2-g.r1+1)*(g.c2-g.c1+1)>6?';…':'')+'}';}
    return '= '+(typeof v==='string'?'"'+v+'"':XL.display(v).text);}catch(e){return '= '+(e.err||'#ERROR');}
}
function funcArgsDlg(name){
  const f=fnInfo(name);if(!f)return;if(sh().protect){protectMsg();return;}
  S.recentFns=[name,...S.recentFns.filter(x=>x!==name)].slice(0,10);
  const target={r:S.ar,c:S.ac};
  let rows='';f.args.forEach((a,i)=>{rows+=`<div class="argrow"><b class="${a[2]?'opt':''}">${a[0]}</b><input type="text" data-i="${i}" autocomplete="off"><span class="av" id="av${i}"></span></div>`;});
  const d=dlg({title:'Function Arguments',width:520,pos:'right',body:`<div style="font-weight:700;margin-bottom:4px">${name}</div>${rows||'<i>This function takes no arguments.</i>'}<div class="argdesc" id="adesc">${esc(f.desc)}</div><div style="margin-top:8px">Formula result = <b id="ares"></b></div><div class="hint">💡 Click in a box, then click or drag on the sheet to fill in a cell reference.</div>`,
    foot:`<b>${esc(fnSyntax(f))}</b>`,
    onClose:()=>{S.pick=null;renderStatus();},
    buttons:[{label:'OK',pri:true,act:dd=>{const formula=build(dd);S.pick=null;
      if(S.editing&&(S.lastInput||editor).value[0]==='='){insertPoint(formula,S.lastInput||editor);return;}
      if(!mut())return;S.ar=S.fr=target.r;S.ac=S.fc=target.c;const cs=sh().cells;const k=ref(target.r,target.c);cs[k]=cs[k]||{raw:''};cs[k].raw='='+formula;render();save();afterChange();}},{label:'Cancel'}],
    mount:dd=>{
      const ins=[...dd.querySelectorAll('.argrow input')];
      const upd=()=>{ins.forEach((x,i)=>{q(dd,'#av'+i).textContent=previewExpr(x.value);});q(dd,'#ares').textContent=f.args.length===0||ins.some(x=>x.value.trim())?previewExpr(build(dd)).replace(/^= /,''):'';};
      ins.forEach((x,i)=>{x.oninput=upd;x.onfocus=()=>{S.pick={input:x,prefix:''};renderStatus();q(dd,'#adesc').innerHTML=`<b>${esc(f.args[i][0])}:</b> ${esc(f.args[i][1])}`;};x.onkeydown=e=>{if(e.key==='F4'){e.preventDefault();toggleAbsPlain(x);upd();}};});
      upd();
    }});
  function build(dd){const vals=[...dd.querySelectorAll('.argrow input')].map(x=>x.value.trim());while(vals.length&&vals[vals.length-1]==='')vals.pop();return `${name}(${vals.join(',')})`;}
}
function toggleAbsPlain(inp){const v=inp.value;const m=/(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(v.slice(0,inp.selectionStart));if(!m)return;const states=[[0,0],[1,1],[0,1],[1,0]];const cur=[m[1]?1:0,m[3]?1:0];const i=states.findIndex(s=>s[0]===cur[0]&&s[1]===cur[1]);const n=states[(i+1)%4];const rep=(n[0]?'$':'')+m[2].toUpperCase()+(n[1]?'$':'')+m[4];const start=inp.selectionStart-m[0].length;inp.value=v.slice(0,start)+rep+v.slice(inp.selectionStart);inp.setSelectionRange(start+rep.length,start+rep.length);}
function fnMenu(cat){return XL.CAT.filter(c=>c[1]===cat).map(c=>({label:c[0],tip:`${c[0]}||${c[2]}`,act:()=>funcArgsDlg(c[0])}));}
function autoSum(fn){
  if(S.editing)return;if(sh().protect){protectMsg();return;}
  fn=fn||'SUM';const R=rect();const isNum=(r,c)=>typeof val(r,c)==='number';
  if(R.r1!==R.r2||R.c1!==R.c2){
    // range selected: totals below each column
    if(R.r2+1>=ROWS)return;if(!mut())return;const cs=sh().cells;
    for(let c=R.c1;c<=R.c2;c++){const k=ref(R.r2+1,c);if(cs[k]&&cs[k].raw)continue;cs[k]={raw:`=${fn}(${ref(R.r1,c)}:${ref(R.r2,c)})`};}
    render();save();afterChange();toast(`Added ${fn} under each column`);return;
  }
  const r=S.ar,c=S.ac;let rng='';
  let up=r-1;while(up>=0&&r-up<=2&&isEmpty(up,c))up--;
  let lf=c-1;while(lf>=0&&c-lf<=2&&isEmpty(r,lf))lf--;
  if(up>=0&&isNum(up,c)){let t=up;while(t-1>=0&&isNum(t-1,c))t--;rng=ref(t,c)+':'+ref(up,c);}
  else if(lf>=0&&isNum(r,lf)){let l=lf;while(l-1>=0&&isNum(r,l-1))l--;rng=ref(r,l)+':'+ref(r,lf);}
  startEdit(`=${fn}(${rng})`,'edit');if(!S.editing)return;
  const start=fn.length+2;editor.setSelectionRange(start,editor.value.length-1);
  pointState={start,end:editor.value.length-1,value:editor.value,anchor:null,inp:editor};
  toast(rng?`Excel guessed ${rng} — press Enter to accept, or drag to choose different cells`:'Drag over the cells to add, then press Enter');
}
function insertToday(){if(!mut())return;const cs=sh().cells;const k=ref(S.ar,S.ac);const d=new Date();cs[k]=Object.assign(cs[k]||{},{raw:String(XL.dateToSerial(d.getFullYear(),d.getMonth()+1,d.getDate())),fmt:'date'});render();save();afterChange();}

/* ================= names ================= */
function absRangeStr(R,sheet){return XL.sheetPrefix(sheet||S.cur)+'$'+colName(R.c1)+'$'+(R.r1+1)+((R.r1!==R.r2||R.c1!==R.c2)?':$'+colName(R.c2)+'$'+(R.r2+1):'');}
function validName(n){return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(n)&&!parseRef(n)&&!['TRUE','FALSE'].includes(n.toUpperCase())&&n.length<=60;}
function defineName(n,R){n=n.toUpperCase();if(!validName(n)){alertDlg('Define Name','That name isn\'t valid. Names must start with a letter, have no spaces, and must not look like a cell address (e.g. use <b>TaxRate</b>, not <b>TR1</b>).');return false;}
  mut('wb-free');S.wb.names[n]=absRangeStr(R);save();renderSel();afterChange();toast(`Name “${n}” now refers to ${absRangeStr(R)}. You can use it in formulas, e.g. =B12*${n}`);return true;}
function defineNameDlg(){
  let guess='';if(S.ac>0){const v=val(S.ar,S.ac-1);if(typeof v==='string')guess=v.replace(/[^A-Za-z0-9_]/g,'');}
  dlg({title:'New Name',width:380,body:`<label class="f">Name</label><input type="text" id="dn" value="${esc(guess)}" placeholder="e.g. TaxRate"><label class="f">Refers to</label><input type="text" id="dr" value="${esc(absRangeStr(rect()))}"><div class="hint">Named cells make formulas easier to read: <code>=B12*TaxRate</code> instead of <code>=B12*$H$5</code>.</div>`,
    buttons:[{label:'OK',pri:true,act:d=>{const n=q(d,'#dn').value.trim();const r=q(d,'#dr').value.trim().replace(/^=/,'');const m=/^(?:'([^']+)'|([^!]+))!(.+)$/.exec(r);let R=rect();if(m){const g=parseRange(m[3].replace(/\$/g,''));if(g)R=g;}else{const g=parseRange(r.replace(/\$/g,''));if(g)R=g;}return defineName(n,R);}},{label:'Cancel'}]});
}
function nameManagerDlg(){
  const names=S.wb.names||{};let sel=null;
  const d=dlg({title:'Name Manager',width:540,body:`<table class="nmtable" id="nmt"></table><div class="hint">Names are shared by the whole workbook.</div>`,
    buttons:[{label:'New…',act:()=>{defineNameDlg();}},{label:'Delete',act:dd=>{if(!sel)return false;mut('wb-free');delete names[sel];save();render();draw(dd);return false;}},{label:'Close',pri:true}],mount:dd=>draw(dd)});
  function draw(dd){const keys=Object.keys(names);q(dd,'#nmt').innerHTML='<tr><th>Name</th><th>Value</th><th>Refers To</th></tr>'+(keys.length?keys.map(k=>`<tr data-k="${k}" class="${k===sel?'on':''}"><td><b>${k}</b></td><td>${esc(previewExpr(k).replace(/^= /,''))}</td><td>=${esc(names[k])}</td></tr>`).join(''):'<tr><td colspan="3"><i>No names yet. Select a cell and use Define Name.</i></td></tr>');dd.querySelectorAll('#nmt tr[data-k]').forEach(tr=>tr.onclick=()=>{sel=tr.dataset.k;draw(dd);});}
}
function createFromSelection(){
  const R=rect();if(R.c1===R.c2){toast('Select the labels AND the values, e.g. G5:H5');return;}
  let n=0;for(let r=R.r1;r<=R.r2;r++){const lab=val(r,R.c1);if(typeof lab!=='string'||!lab)continue;let nm=lab.trim().replace(/\s+/g,'_').replace(/[^A-Za-z0-9_.]/g,'');if(/^\d/.test(nm))nm='_'+nm;if(!validName(nm))continue;S.wb.names[nm.toUpperCase()]=absRangeStr({r1:r,r2:r,c1:R.c1+1,c2:R.c2});n++;}
  save();renderSel();afterChange();toast(n?`Created ${n} name(s) from the left column`:'No usable labels found');
}
function useInFormulaMenu(btn){const ks=Object.keys(S.wb.names||{});menuBelow(btn,ks.length?ks.map(k=>({label:k,keepEdit:true,act:()=>{if(S.editing&&(S.lastInput||editor).value[0]==='=')insertPoint(k,S.lastInput||editor);else startEdit('='+k,'edit');}})):[{label:'(no names defined yet)',dis:true}]);}

/* ================= auditing ================= */
function refsOf(raw){const out=[];XL.mapRefs(raw,info=>{out.push(info);});
  const names=S.wb.names||{};const clean=raw.replace(/"[^"]*"/g,'');(clean.match(/[A-Za-z_][A-Za-z0-9_.]*/g)||[]).forEach(w=>{const u=w.toUpperCase();if(names[u]){const m=/^(?:'([^']+)'|([^!]+))!(.+)$/.exec(names[u]);const g=parseRange(m[3].replace(/\$/g,''));out.push({sheet:m[1]||m[2],a:{r:g.r1,c:g.c1},b:{r:g.r2,c:g.c2}});}});return out;}
function tracePrecedents(){
  const c=activeCell();if(!c.raw||c.raw[0]!=='='){toast('Select a cell that contains a formula');return;}
  const to={r1:S.ar,c1:S.ac,r2:S.ar,c2:S.ac};const arr=[];
  refsOf(c.raw).forEach(info=>{const same=!info.sheet||info.sheet.toUpperCase()===S.cur.toUpperCase();const b=info.b||info.a;
    if(same)arr.push({from:{r1:Math.min(info.a.r,b.r),c1:Math.min(info.a.c,b.c),r2:Math.max(info.a.r,b.r),c2:Math.max(info.a.c,b.c)},to});else arr.push({ext:info.sheet,to});});
  S.arrows=S.arrows.sheet===S.cur?S.arrows.concat(arr):arr;S.arrows.sheet=S.cur;S.flags.traced=ref(S.ar,S.ac);renderSel();afterChange();
  toast(arr.length?'Blue arrows point FROM the cells this formula uses':'No cell references in this formula');
}
function traceDependents(){
  const me={r:S.ar,c:S.ac};const arr=[];const cs=sh().cells;
  for(const k in cs){const x=cs[k];if(!x.raw||x.raw[0]!=='=')continue;const p=parseRef(k);
    if(refsOf(x.raw).some(info=>{const same=!info.sheet||info.sheet.toUpperCase()===S.cur.toUpperCase();const b=info.b||info.a;return same&&me.r>=Math.min(info.a.r,b.r)&&me.r<=Math.max(info.a.r,b.r)&&me.c>=Math.min(info.a.c,b.c)&&me.c<=Math.max(info.a.c,b.c);}))arr.push({from:{r1:me.r,c1:me.c,r2:me.r,c2:me.c},to:{r1:p.r,c1:p.c,r2:p.r,c2:p.c}});}
  S.arrows=S.arrows.sheet===S.cur?S.arrows.concat(arr):arr;S.arrows.sheet=S.cur;renderSel();
  toast(arr.length?`${arr.length} formula(s) use this cell — arrows point TO them`:'No formulas on this sheet use this cell');
}
function removeArrows(){S.arrows=[];renderSel();}
function toggleShowFormulas(){S.showFormulas=!S.showFormulas;if(S.showFormulas)S.flags.showedFormulas=true;render();afterChange();toast(S.showFormulas?'Showing formulas instead of results (Ctrl+` to switch back)':'Showing results again');}
function evaluateDlg(){
  S.flags.audit=true;setTimeout(afterChange,0);
  const c=activeCell();if(!c.raw||c.raw[0]!=='='){toast('Select a cell that contains a formula');return;}
  const withVals=XL.mapRefs(c.raw,info=>{if(info.b)return;const sn=info.sheet||S.cur;const sname=S.wb.order.find(x=>x.toUpperCase()===sn.toUpperCase());if(!sname)return;const v=XL.cellValue(mkctx(),sname,info.a.r,info.a.c);return typeof v==='string'?'"'+v+'"':(XL.isErr(v)?v.err:String(v===''?0:Math.round(v*1e6)/1e6));});
  dlg({title:'Evaluate Formula — '+ref(S.ar,S.ac),width:480,body:`<label class="f">The formula</label><div class="sample" style="font-family:Consolas,monospace">${esc(c.raw)}</div><label class="f">With the cell values filled in</label><div class="sample" style="font-family:Consolas,monospace">${esc(withVals)}</div><label class="f">Result</label><div class="sample"><b>${esc(XL.display(val(S.ar,S.ac),c).text)}</b></div><div class="hint">Use this to check a formula step by step, the way an auditor would.</div>`,buttons:[{label:'Close',pri:true}]});
}
const ERRHELP={'#DIV/0!':'Dividing by zero or by an empty cell.','#NAME?':'Excel doesn\'t recognise a word in the formula — check the spelling of the function or name.','#VALUE!':'Wrong type of value — e.g. doing maths with text.','#REF!':'The formula points to a cell that no longer exists (often after deleting rows).','#N/A':'A lookup couldn\'t find what it was looking for.','#NUM!':'A number problem — e.g. IRR could not find an answer.','#CIRCULAR':'The formula refers to itself (a circular reference).','#ERROR':'The formula isn\'t written correctly — check brackets and commas.'};
function errorCheckDlg(){
  S.flags.audit=true;setTimeout(afterChange,0);
  const cs=sh().cells;const errs=[];for(const k in cs){const p=parseRef(k);const v=val(p.r,p.c);if(XL.isErr(v))errs.push({k,p,e:v.err});}
  if(!errs.length){alertDlg('Error Checking','✅ The error check of the entire sheet is complete. No errors found.');return;}
  const d=dlg({title:'Error Checking',width:460,body:errs.map(x=>`<div style="padding:5px;border-bottom:1px solid #eee;cursor:pointer" data-k="${x.k}"><b>${x.k}</b> — <span style="color:#c00">${x.e}</span><br><small>${ERRHELP[x.e]||''}</small></div>`).join(''),buttons:[{label:'Close',pri:true}]});
  d.querySelectorAll('[data-k]').forEach(x=>x.onclick=()=>{const p=parseRef(x.dataset.k);select(p.r,p.c);scrollTo(p.r,p.c);});
}

/* ================= protect, freeze, view ================= */
function toggleProtect(){const s=sh();if(S.editing)cancelEdit();mut('wb-free');s.protect=!s.protect;if(s.protect)S.flags.protected=true;renderTabs();render();save();afterChange();toast(s.protect?'🔒 Sheet protected — nobody can change cells until it is unprotected':'🔓 Sheet unprotected');}
function toggleProtectWb(){S.wb.protectWb=!S.wb.protectWb;save();toast(S.wb.protectWb?'Workbook structure protected — sheets can’t be added, deleted or renamed':'Workbook structure unprotected');}
function freeze(kind){const s=sh();if(kind==='none')s.freeze=null;else if(kind==='row')s.freeze={r:1,c:0};else if(kind==='col')s.freeze={r:0,c:1};else{if(S.ar===0&&S.ac===0){toast('Select the cell BELOW the rows and RIGHT of the columns you want to keep visible');return;}s.freeze={r:S.ar,c:S.ac};}
  $('gridwrap').scrollTop=0;$('gridwrap').scrollLeft=0;render();save();afterChange();toast(kind==='none'?'Panes unfrozen':'Frozen — scroll down/right and the frozen part stays put');}
function autoFitCol(c){const s=sh();let w=30;for(let r=0;r<ROWS;r++){const x=s.cells[ref(r,c)];if(!x||!x.raw)continue;if(mergeAt(r,c))continue;const d=XL.display(val(r,c),x);w=Math.max(w,textW(d.text,fontOf(x))+(d.acct?22:12));}s.colW[c]=Math.min(400,Math.ceil(w));buildGrid();render();save();afterChange();}
function autoFitSel(){if(!mut())return;const R=rect();for(let c=R.c1;c<=R.c2;c++)autoFitCol(c);toast('Columns resized to fit');}
function colWidthDlg(){const R=rect();dlg({title:'Column Width',width:280,body:`<label class="f">Column width (pixels)</label><input type="number" id="cw" value="${sh().colW[R.c1]}">`,buttons:[{label:'OK',pri:true,act:d=>{const w=Math.max(20,Math.min(500,+q(d,'#cw').value||88));if(!mut())return;for(let c=R.c1;c<=R.c2;c++)sh().colW[c]=w;buildGrid();render();save();}},{label:'Cancel'}]});}

/* ================= format cells dialog ================= */
function formatCellsDlg(){
  if(sh().protect){protectMsg();return;}
  const c=clone(activeCell());const sv=val(S.ar,S.ac);const sample=typeof sv==='number'?sv:-1234.5;
  const cats=[['general','General'],['number','Number'],['currency','Currency'],['accounting','Accounting'],['date','Date'],['percent','Percentage'],['text','Text']];
  let fmt=c.fmt||'general';const st={dec:c.dec,sym:c.sym!==false,neg:c.neg||'minus',thou:c.thou!==false};
  const fills=['','#ffd966','#fff2cc','#c6efce','#e2efda','#ddebf7','#9bc2e6','#fce4d6','#f4b084','#ffc7ce','#d9d9d9','#217346','#4472c4','#c00000'];
  const d=dlg({title:'Format Cells',width:560,body:`<div class="dtabs"><button data-t="num" class="on">Number</button><button data-t="align">Alignment</button><button data-t="font">Font</button><button data-t="fill">Fill</button></div>
   <div data-p="num"><div class="fmtcats"><div class="cl">${cats.map(x=>`<div data-f="${x[0]}">${x[1]}</div>`).join('')}</div><div class="cp"><label class="f" style="margin-top:0">Sample</label><div class="sample" id="fsamp"></div><div id="fopts"></div><div class="hint" id="fhelp"></div></div></div></div>
   <div data-p="align" style="display:none"><label class="f">Horizontal</label><select id="fal"><option value="">General</option><option value="left">Left</option><option value="center">Center</option><option value="right">Right</option></select><label class="chk" style="margin-top:8px"><input type="checkbox" id="fwrap" ${c.wrap?'checked':''}> Wrap text</label></div>
   <div data-p="font" style="display:none"><div class="row2"><div><label class="f">Font</label><select id="fff"><option value="">Calibri (default)</option><option>Arial</option><option>Times New Roman</option><option>Georgia</option><option>Consolas</option></select></div><div><label class="f">Size</label><select id="ffs">${[9,10,11,12,13,14,16,18,20,24].map(s=>`<option ${((c.fs||13)===s)?'selected':''}>${s}</option>`).join('')}</select></div></div>
     <label class="chk"><input type="checkbox" id="fb" ${c.b?'checked':''}> Bold</label><label class="chk"><input type="checkbox" id="fi" ${c.i?'checked':''}> Italic</label><label class="chk"><input type="checkbox" id="fu" ${c.u?'checked':''}> Underline</label>
     <label class="f">Colour</label><select id="fcol"><option value="">Automatic</option><option value="#c00000">Red</option><option value="#217346">Green</option><option value="#4472c4">Blue</option><option value="#ed7d31">Orange</option><option value="#7030a0">Purple</option><option value="#7f7f7f">Grey</option></select></div>
   <div data-p="fill" style="display:none"><label class="f">Background colour</label><div id="ffill">${fills.map(f=>`<span class="sw" data-c="${f}" style="display:inline-block;width:26px;height:26px;margin:3px;border:1px solid #bbb;border-radius:3px;cursor:pointer;background:${f||'#fff'}">${f?'':'∅'}</span>`).join('')}</div><div class="hint">Chosen: <span id="fillnow">${c.fill||'No colour'}</span></div></div>`,
   buttons:[{label:'OK',pri:true,act:dd=>{
     const res={fmt,dec:st.dec,sym:st.sym,neg:st.neg,thou:st.thou};const al=q(dd,'#fal').value,wr=q(dd,'#fwrap').checked;
     const ff=q(dd,'#fff').value,fs=+q(dd,'#ffs').value,b=q(dd,'#fb').checked,i=q(dd,'#fi').checked,u=q(dd,'#fu').checked,col=q(dd,'#fcol').value;
     forSel(x=>{['fmt','dec','sym','neg','thou'].forEach(k=>delete x[k]);if(res.fmt!=='general'){x.fmt=res.fmt;if(res.dec!=null)x.dec=res.dec;if(!res.sym&&(res.fmt==='currency'||res.fmt==='accounting'))x.sym=false;if(res.neg!=='minus'&&res.fmt!=='accounting'&&res.fmt!=='percent')x.neg=res.neg;if(!res.thou&&res.fmt==='number')x.thou=false;}
       if(al)x.align=al;else delete x.align;if(wr)x.wrap=true;else delete x.wrap;if(ff)x.ff=ff;else delete x.ff;if(fs!==13)x.fs=fs;else delete x.fs;if(b)x.b=true;else delete x.b;if(i)x.i=true;else delete x.i;if(u)x.u=true;else delete x.u;if(col)x.color=col;else delete x.color;
       if(c.fill)x.fill=c.fill;else delete x.fill;});
   }},{label:'Cancel'}],
   mount:dd=>{
     dd.querySelectorAll('.dtabs button').forEach(b=>b.onclick=()=>{dd.querySelectorAll('.dtabs button').forEach(x=>x.classList.toggle('on',x===b));dd.querySelectorAll('[data-p]').forEach(p=>p.style.display=p.dataset.p===b.dataset.t?'':'none');});
     q(dd,'#fal').value=c.align||'';q(dd,'#fff').value=c.ff||'';q(dd,'#fcol').value=c.color||'';
     dd.querySelectorAll('#ffill .sw').forEach(s=>s.onclick=()=>{c.fill=s.dataset.c||undefined;q(dd,'#fillnow').textContent=c.fill||'No colour';});
     const HELP={general:'General has no special format.',number:'For general display of numbers. Choose decimals and the 1,000 separator.',currency:'For money values. Shows the RM symbol next to the number.',accounting:'Lines up the currency symbols and decimal points in a column. Zeros show as “-” and negatives in brackets — the format used in financial statements.',date:'Shows a date serial number as a date (dd/mm/yyyy).',percent:'Multiplies by 100 and shows a % sign. 0.24 → 24%.',text:'The cell is treated as text, even if it looks like a number.'};
     const draw=()=>{dd.querySelectorAll('.cl div').forEach(x=>x.classList.toggle('on',x.dataset.f===fmt));
       const hasDec=['number','currency','accounting','percent'].includes(fmt);const dec=st.dec!=null?st.dec:(XL.defDec(fmt)||0);
       let h='';if(hasDec)h+=`<label class="f">Decimal places</label><input type="number" id="fdec" min="0" max="10" value="${dec}" style="width:80px">`;
       if(fmt==='number')h+=`<label class="chk" style="margin-top:6px"><input type="checkbox" id="fthou" ${st.thou?'checked':''}> Use 1000 Separator (,)</label>`;
       if(fmt==='currency'||fmt==='accounting')h+=`<label class="f">Symbol</label><select id="fsym"><option value="1">RM</option><option value="0" ${st.sym?'':'selected'}>None</option></select>`;
       if(fmt==='number'||fmt==='currency')h+=`<label class="f">Negative numbers</label><select id="fneg" size="4" style="height:auto"><option value="minus">-1,234.10</option><option value="red" style="color:#c00">1,234.10 (red)</option><option value="paren">(1,234.10)</option><option value="redparen" style="color:#c00">(1,234.10) (red)</option></select>`;
       q(dd,'#fopts').innerHTML=h;q(dd,'#fhelp').textContent=HELP[fmt];
       const fd=q(dd,'#fdec');if(fd)fd.oninput=()=>{st.dec=Math.max(0,+fd.value||0);samp();};
       const ft=q(dd,'#fthou');if(ft)ft.onchange=()=>{st.thou=ft.checked;samp();};
       const fsy=q(dd,'#fsym');if(fsy)fsy.onchange=()=>{st.sym=fsy.value==='1';samp();};
       const fn=q(dd,'#fneg');if(fn){fn.value=st.neg;fn.onchange=()=>{st.neg=fn.value;samp();};}
       samp();};
     const samp=()=>{const dsp=XL.display(sample,{fmt:fmt==='general'?undefined:fmt,dec:st.dec,sym:st.sym,neg:st.neg,thou:st.thou});q(dd,'#fsamp').innerHTML=`<span style="color:${dsp.color||'#222'}">${esc(dsp.text)}</span>`;};
     dd.querySelectorAll('.cl div').forEach(x=>x.onclick=()=>{fmt=x.dataset.f;st.dec=null;draw();});
     draw();
   }});
}

/* ================= print preview & page setup ================= */
function printPreview(){
  const s=sh();const u=s.printArea?parseRange(s.printArea):usedRange(s);
  if(!u){alertDlg('Print Preview','There is nothing on this sheet to print.');return;}
  const land=s.orient==='landscape';const W=land?594:420,H=land?420:594;const pad={normal:30,wide:44,narrow:16}[s.margins||'normal'];
  let t='<table>';if(s.printHead){t+='<tr><th></th>';for(let c=u.c1;c<=u.c2;c++)t+=`<th>${colName(c)}</th>`;t+='</tr>';}
  for(let r=u.r1;r<=u.r2;r++){t+='<tr>'+(s.printHead?`<th>${r+1}</th>`:'');for(let c=u.c1;c<=u.c2;c++){const x=s.cells[ref(r,c)]||{};const d=XL.display(val(r,c),x);const st=[`width:${Math.round(s.colW[c]*0.75)}px`,'max-width:'+Math.round(s.colW[c]*0.75)+'px','overflow:hidden'];if(x.b)st.push('font-weight:700');if(x.i)st.push('font-style:italic');if(x.fill)st.push('background:'+x.fill);if(x.color||d.color)st.push('color:'+(x.color||d.color));st.push('text-align:'+(x.align||d.align||'left'));const bd=x.bd||{};if(bd.b)st.push('border-bottom:'+BD[bd.b]);if(bd.t)st.push('border-top:'+BD[bd.t]);t+=`<td style="${st.join(';')}">${esc(d.text)}</td>`;}t+='</tr>';}
  t+='</table>';
  const d=dlg({title:'Print Preview — '+esc(S.cur),width:Math.min(820,W+260),body:`<div style="display:flex;gap:16px"><div style="width:200px;font-size:12.5px">
    <label class="f">Orientation</label><select id="ppo"><option value="portrait">Portrait</option><option value="landscape">Landscape</option></select>
    <label class="f">Margins</label><select id="ppm"><option value="normal">Normal</option><option value="wide">Wide</option><option value="narrow">Narrow</option></select>
    <label class="f">Scaling</label><select id="ppf"><option value="0">No Scaling</option><option value="1">Fit Sheet on One Page</option></select>
    <label class="chk" style="margin-top:8px"><input type="checkbox" id="ppg" ${s.printGrid?'checked':''}> Print gridlines</label><label class="chk"><input type="checkbox" id="pph" ${s.printHead?'checked':''}> Print headings</label>
    <div class="hint" style="margin-top:10px">${s.printArea?'Print area: '+s.printArea:'Printing the used range '+rectStr(u)+'. Set a print area in Page Layout → Print Area.'}</div><div id="ppwarn" class="hint" style="color:#c00000"></div></div>
    <div class="ppwrap" style="flex:1"><div class="page ${s.printGrid?'pgrid':''}" style="width:${W}px;height:${H}px;padding:${pad}px"><div id="ppin">${t}</div></div></div></div>`,
    buttons:[{label:'🖨 Print',pri:true,act:()=>{toast('In real Excel this sends the sheet to the printer or saves as PDF (File → Export → PDF).');return false;}},{label:'Close'}],
    mount:dd=>{q(dd,'#ppo').value=s.orient||'portrait';q(dd,'#ppm').value=s.margins||'normal';q(dd,'#ppf').value=s.fit?'1':'0';
      const fit=()=>{const tb=dd.querySelector('#ppin table');tb.style.transform='';const avail=W-pad*2;const tw=tb.offsetWidth;if(s.fit&&tw>avail){tb.style.transform=`scale(${avail/tw})`;q(dd,'#ppwarn').textContent='';}else q(dd,'#ppwarn').textContent=tw>avail?'⚠ Some columns don’t fit and will print on another page. Try Landscape or “Fit Sheet on One Page”.':'';};
      const ch=()=>{s.orient=q(dd,'#ppo').value;s.margins=q(dd,'#ppm').value;s.fit=q(dd,'#ppf').value==='1';s.printGrid=q(dd,'#ppg').checked;s.printHead=q(dd,'#pph').checked;save();dd.close();printPreview();};
      dd.querySelectorAll('select,input').forEach(x=>x.onchange=ch);setTimeout(fit,20);}});
}

/* ================= charts ================= */
const CHCOL=['#4472C4','#ED7D31','#A5A5A5','#FFC000','#5B9BD5','#70AD47','#264478','#9E480E'];
function insertChart(type){
  const R0=rect();const R=(R0.r1===R0.r2&&R0.c1===R0.c2)?currentRegion(S.ar,S.ac):R0;
  if(R.r1===R.r2&&R.c1===R.c2){toast('Select the data (with its labels) first');return;}
  if(!mut())return;const b=box(R.r1,R.c1,R.r2,R.c2);
  const wrap=$('gridwrap');const visW=(wrap.scrollLeft+wrap.clientWidth)/(S.zoom/100);let x=b.left+b.width+24,y=Math.max(30,b.top);
  if(x+440>visW){const u=usedRange(sh());const ub=u?box(u.r2,0,u.r2,0):b;y=ub.top+ub.height+24;x=Math.max(50,Math.min(b.left,visW-460));}
  const ch={id:Date.now(),type,range:rectStr(R),x,y,w:440,h:270};
  const cd=chartData(ch);ch.title=cd.series.length===1&&!/^Series\d/.test(cd.series[0].name)?cd.series[0].name:'Chart Title';
  sh().charts.push(ch);S.flags.chart=true;renderCharts();save();afterChange();scrollTo(Math.min(ROWS-1,Math.floor(y/23)),0);toast('Chart added — drag its top bar to move it. It updates when the numbers change.');
}
function chartData(ch){
  const g=parseRange(ch.range);const v=(r,c)=>val(r,c);
  let labelCol=false;if(g.c2>g.c1){labelCol=true;for(let r=g.r1+1;r<=g.r2;r++){const x=v(r,g.c1);if(typeof x==='number'){labelCol=false;break;}}}
  let hdr=false;if(g.r2>g.r1){for(let c=g.c1+(labelCol?1:0);c<=g.c2;c++){if(typeof v(g.r1,c)==='string'){hdr=true;break;}}}
  const r0=hdr?g.r1+1:g.r1,c0=labelCol?g.c1+1:g.c1;
  const labels=[];for(let r=r0;r<=g.r2;r++)labels.push(labelCol?XL.display(v(r,g.c1)).text:String(r-r0+1));
  if(g.r2===r0&&g.c2>c0){const vals=[],labs=[];for(let c=c0;c<=g.c2;c++){const x=v(r0,c);vals.push(typeof x==='number'?x:0);labs.push(hdr?XL.display(v(g.r1,c)).text:colName(c));}return {labels:labs,series:[{name:labelCol?XL.display(v(r0,g.c1)).text:'Series1',vals}]};}
  const series=[];for(let c=c0;c<=g.c2;c++){const vals=[];for(let r=r0;r<=g.r2;r++){const x=v(r,c);vals.push(typeof x==='number'?x:0);}series.push({name:hdr?XL.display(v(g.r1,c)).text:'Series'+(c-c0+1),vals});}
  return {labels,series};
}
function niceStep(range){const raw=range/5;const p=Math.pow(10,Math.floor(Math.log10(raw||1)));const n=raw/p;return (n<=1?1:n<=2?2:n<=2.5?2.5:n<=5?5:10)*p;}
const fmtK=x=>Math.abs(x)>=1e6?(x/1e6).toFixed(1).replace(/\.0$/,'')+'M':Math.abs(x)>=1e3?(x/1e3).toFixed(1).replace(/\.0$/,'')+'k':String(Math.round(x*100)/100);
function chartSVG(ch,W,H){
  const {labels,series}=chartData(ch);let s='';const legend=series.length>1||ch.type==='pie';
  const top=34,bottom=legend?52:32,left=54,right=14;const pw=W-left-right,ph=H-top-bottom;
  s+=`<text x="${W/2}" y="20" text-anchor="middle" font-size="14" fill="#444">${esc(ch.title||'')}</text>`;
  if(ch.type==='pie'){
    const vals=series[0].vals.map(v=>Math.max(0,v));const tot=vals.reduce((a,b)=>a+b,0)||1;const cx=W/2,cy=top+ph/2+4,rad=Math.min(pw,ph)/2-4;let a0=-Math.PI/2;
    vals.forEach((v,i)=>{const a1=a0+v/tot*Math.PI*2;const large=a1-a0>Math.PI?1:0;const x0=cx+rad*Math.cos(a0),y0=cy+rad*Math.sin(a0),x1=cx+rad*Math.cos(a1),y1=cy+rad*Math.sin(a1);
      s+=vals.length===1?`<circle cx="${cx}" cy="${cy}" r="${rad}" fill="${CHCOL[0]}"/>`:`<path d="M${cx},${cy} L${x0},${y0} A${rad},${rad} 0 ${large} 1 ${x1},${y1} z" fill="${CHCOL[i%8]}" stroke="#fff" stroke-width="1.5"/>`;
      const am=(a0+a1)/2;if(v/tot>0.04)s+=`<text x="${cx+rad*0.62*Math.cos(am)}" y="${cy+rad*0.62*Math.sin(am)+4}" text-anchor="middle" font-size="11" fill="#fff" font-weight="600">${Math.round(v/tot*100)}%</text>`;a0=a1;});
    let lx=10;const ly=H-18;labels.forEach((l,i)=>{s+=`<rect x="${lx}" y="${ly-9}" width="10" height="10" fill="${CHCOL[i%8]}"/><text x="${lx+14}" y="${ly}" font-size="11" fill="#555">${esc(l)}</text>`;lx+=24+textW(l,'11px Segoe UI');});
    return s;
  }
  const all=series.flatMap(x=>x.vals);let mx=Math.max(0,...all),mn=Math.min(0,...all);if(mx===mn)mx=mn+1;const step=niceStep(mx-mn);mx=Math.ceil(mx/step)*step;mn=Math.floor(mn/step)*step;
  const horiz=ch.type==='bar';
  const scale=v=>horiz?left+(v-mn)/(mx-mn)*pw:top+ph-(v-mn)/(mx-mn)*ph;
  for(let v=mn;v<=mx+1e-9;v+=step){if(horiz){const x=scale(v);s+=`<line x1="${x}" y1="${top}" x2="${x}" y2="${top+ph}" stroke="#e5e5e5"/><text x="${x}" y="${top+ph+14}" text-anchor="middle" font-size="10" fill="#777">${fmtK(v)}</text>`;}else{const y=scale(v);s+=`<line x1="${left}" y1="${y}" x2="${left+pw}" y2="${y}" stroke="#e5e5e5"/><text x="${left-6}" y="${y+3}" text-anchor="end" font-size="10" fill="#777">${fmtK(v)}</text>`;}}
  const n=labels.length;const band=(horiz?ph:pw)/n;const zero=scale(0);
  if(ch.type==='line'){
    series.forEach((se,si)=>{const pts=se.vals.map((v,i)=>`${left+band*(i+.5)},${scale(v)}`).join(' ');s+=`<polyline points="${pts}" fill="none" stroke="${CHCOL[si%8]}" stroke-width="2.5"/>`;se.vals.forEach((v,i)=>{s+=`<circle cx="${left+band*(i+.5)}" cy="${scale(v)}" r="3.5" fill="${CHCOL[si%8]}"><title>${esc(labels[i])}: ${v}</title></circle>`;});});
  }else{
    const gw=band*0.7,bw=gw/series.length;
    series.forEach((se,si)=>se.vals.forEach((v,i)=>{const p=scale(v);
      if(horiz){const y=top+band*i+(band-gw)/2+bw*si;s+=`<rect x="${Math.min(zero,p)}" y="${y}" width="${Math.abs(p-zero)}" height="${bw-1}" fill="${CHCOL[si%8]}"><title>${esc(labels[i])}: ${v}</title></rect>`;}
      else{const x=left+band*i+(band-gw)/2+bw*si;s+=`<rect x="${x}" y="${Math.min(zero,p)}" width="${bw-1}" height="${Math.abs(p-zero)}" fill="${CHCOL[si%8]}"><title>${esc(labels[i])}: ${v}</title></rect>`;}}));
  }
  labels.forEach((l,i)=>{const t=l.length>12?l.slice(0,11)+'…':l;if(horiz)s+=`<text x="${left-6}" y="${top+band*(i+.5)+3}" text-anchor="end" font-size="10" fill="#555">${esc(t)}</text>`;else s+=`<text x="${left+band*(i+.5)}" y="${top+ph+14}" text-anchor="middle" font-size="10" fill="#555">${esc(t)}</text>`;});
  s+=horiz?`<line x1="${zero}" y1="${top}" x2="${zero}" y2="${top+ph}" stroke="#999"/>`:`<line x1="${left}" y1="${zero}" x2="${left+pw}" y2="${zero}" stroke="#999"/>`;
  if(legend){let lx=left;const ly=H-14;series.forEach((se,i)=>{s+=`<rect x="${lx}" y="${ly-9}" width="10" height="10" fill="${CHCOL[i%8]}"/><text x="${lx+14}" y="${ly}" font-size="11" fill="#555">${esc(se.name)}</text>`;lx+=26+textW(se.name,'11px Segoe UI');});}
  return s;
}
function renderCharts(){
  const host=$('charts');host.innerHTML='';let mw=0,mh=0;sh().charts.forEach(c=>{mw=Math.max(mw,c.x+c.w+30);mh=Math.max(mh,c.y+c.h+30);});const gi=$('gridinner');gi.style.minWidth=mw?mw+'px':'';gi.style.minHeight=mh?mh+'px':'';
  sh().charts.forEach(ch=>{
    const d=document.createElement('div');d.className='chart';Object.assign(d.style,{left:ch.x+'px',top:ch.y+'px',width:ch.w+'px',height:ch.h+'px'});
    d.innerHTML=`<div class="chd"><span>📊 ${ch.type[0].toUpperCase()+ch.type.slice(1)} chart · ${esc(ch.range)}</span><span><button data-a="type" title="Change chart type">⇄</button><button data-a="title" title="Edit chart title">✎</button><button data-a="del" title="Delete chart">✕</button></span></div><svg viewBox="0 0 ${ch.w} ${ch.h-26}" width="${ch.w}" height="${ch.h-26}">${chartSVG(ch,ch.w,ch.h-26)}</svg><div class="rsz"></div>`;
    host.appendChild(d);
    const z=()=>S.zoom/100;
    d.querySelector('.chd').onmousedown=e=>{if(e.target.tagName==='BUTTON')return;e.preventDefault();const sx=e.clientX,sy=e.clientY,ox=ch.x,oy=ch.y;const mv=ev=>{ch.x=Math.max(0,ox+(ev.clientX-sx)/z());ch.y=Math.max(0,oy+(ev.clientY-sy)/z());d.style.left=ch.x+'px';d.style.top=ch.y+'px';};const up=()=>{document.removeEventListener('mousemove',mv);document.removeEventListener('mouseup',up);save();};document.addEventListener('mousemove',mv);document.addEventListener('mouseup',up);};
    d.querySelector('.rsz').onmousedown=e=>{e.preventDefault();e.stopPropagation();const sx=e.clientX,sy=e.clientY,ow=ch.w,oh=ch.h;const mv=ev=>{ch.w=Math.max(220,ow+(ev.clientX-sx)/z());ch.h=Math.max(160,oh+(ev.clientY-sy)/z());d.style.width=ch.w+'px';d.style.height=ch.h+'px';};const up=()=>{document.removeEventListener('mousemove',mv);document.removeEventListener('mouseup',up);renderCharts();save();};document.addEventListener('mousemove',mv);document.addEventListener('mouseup',up);};
    d.querySelectorAll('button[data-a]').forEach(b=>{b.onmousedown=e=>e.stopPropagation();b.onclick=e=>{const a=b.dataset.a;
      if(a==='del'){if(!mut())return;sh().charts=sh().charts.filter(x=>x!==ch&&x.id!==ch.id);renderCharts();save();}
      if(a==='title')dlg({title:'Chart Title',width:320,body:`<input type="text" id="ctt" value="${esc(ch.title||'')}">`,buttons:[{label:'OK',pri:true,act:dd=>{const t=q(dd,'#ctt').value;const cc=sh().charts.find(x=>x.id===ch.id);if(cc)cc.title=t;renderCharts();save();}},{label:'Cancel'}]});
      if(a==='type')showMenu(['column','bar','line','pie'].map(t=>({label:t[0].toUpperCase()+t.slice(1),check:ch.type===t,act:()=>{const cc=sh().charts.find(x=>x.id===ch.id);if(cc)cc.type=t;renderCharts();save();}})),e.clientX,e.clientY+8);};});
  });
}

/* ================= context menu ================= */
function contextMenu(x,y){
  const c=activeCell();
  showMenu([{label:'Cut',icon:'✂',key:'Ctrl+X',act:cutSel},{label:'Copy',icon:'⧉',key:'Ctrl+C',act:copySel},{label:'Paste Options',icon:'📋',sub:pasteMenuItems()},'-',
    {label:'Insert…',icon:'➕',sub:[{label:'Entire row',act:()=>structural('r',true)},{label:'Entire column',act:()=>structural('c',true)}]},
    {label:'Delete…',icon:'➖',sub:[{label:'Entire row',act:()=>structural('r',false)},{label:'Entire column',act:()=>structural('c',false)}]},
    {label:'Clear Contents',icon:'⌫',key:'Delete',act:()=>clearSel('contents')},'-',
    {label:'Filter',icon:'⏷',act:toggleFilter},{label:'Sort',icon:'⇅',sub:[{label:'Sort A to Z / Smallest to Largest',act:()=>sortQuick(false)},{label:'Sort Z to A / Largest to Smallest',act:()=>sortQuick(true)},{label:'Custom Sort…',act:sortDlg}]},'-',
    {label:c.note?'Edit Note':'New Note',icon:'🗒',act:noteDlg},c.note?{label:'Delete Note',icon:'🗑',act:deleteNote}:null,
    {label:'Format Cells…',icon:'⚙',key:'Ctrl+1',act:formatCellsDlg},{label:'Define Name…',icon:'🏷',act:defineNameDlg}].filter(Boolean),x,y,true);
}

/* ================= backstage (File) ================= */
function openBackstage(page){
  const bs=$('backstage');bs.classList.add('show');S.tabsVisited.File=true;afterChange();
  const pages={home:'Home',new:'New',open:'Open',info:'Info',save:'Save',saveas:'Save As',print:'Print',share:'Share',export:'Export',close:'Close'};
  page=page||'info';
  bs.innerHTML=`<div class="bsnav"><button class="back" id="bsBack" data-tip="Back||Return to your workbook (Esc).">←</button>${Object.keys(pages).map(k=>`<button data-p="${k}" class="${k===page?'on':''}">${pages[k]}</button>`).join('')}<div style="flex:1"></div><button data-p="options">Options</button></div><div class="bsbody" id="bsBody"></div>`;
  const body=$('bsBody');const nF=S.wb.order.reduce((a,n)=>a+Object.values(S.wb.sheets[n].cells).filter(x=>x.raw&&x.raw[0]==='=').length,0);
  const P={
    home:`<h1>Good ${new Date().getHours()<12?'morning':new Date().getHours()<18?'afternoon':'evening'}</h1><p>The <b>File</b> tab (also called <i>Backstage view</i>) is where you manage the whole file: create, open, save, print and share. Everything else in Excel happens on the other tabs.</p><div class="tiles"><div class="tile" data-go="new"><b>📄 New</b>Start a blank workbook or a template</div><div class="tile" data-go="saveas"><b>💾 Save As</b>Choose a file type: .xlsx, .csv, .pdf</div><div class="tile" data-go="print"><b>🖨 Print</b>Preview and print</div><div class="tile" data-go="export"><b>⇪ Export</b>Get your data out as CSV</div></div>`,
    new:`<h1>New</h1><div class="tiles"><div class="tile" data-act="blank"><b>➕ Blank sheet</b>Adds a new empty sheet to this practice workbook</div><div class="tile" data-act="reset"><b>⟲ Fresh practice workbook</b>Start everything over (all sheets and lesson progress)</div></div><p style="margin-top:18px;color:#666">In real Excel you also get templates here — budgets, invoices, loan calculators — which are a great way to see how others build models.</p>`,
    open:`<h1>Open</h1><p>In real Excel this lists recent files, OneDrive, SharePoint and folders on your computer.</p><p><b>Tip for university:</b> keep coursework in OneDrive so it’s backed up and you can open it on any computer.</p>`,
    info:`<h1>Info</h1><table class="ft"><tr><td>File</td><td>Kopi Corner Finance.xlsx (practice)</td></tr><tr><td>Sheets</td><td>${S.wb.order.length}: ${esc(S.wb.order.join(', '))}</td></tr><tr><td>Formulas</td><td>${nF}</td></tr><tr><td>Defined names</td><td>${Object.keys(S.wb.names).length}</td></tr><tr><td>Protected sheets</td><td>${S.wb.order.filter(n=>S.wb.sheets[n].protect).join(', ')||'None'}</td></tr><tr><td>Last saved</td><td>Automatically, in this browser</td></tr></table><h3 style="margin-top:24px">Protect Workbook</h3><p>Control what other people can change. <button class="btn" data-act="pws">${S.wb.protectWb?'Unprotect':'Protect'} workbook structure</button></p>`,
    save:`<h1>Save</h1><p>✅ This practice workbook saves automatically in your browser after every change.</p><p>In real Excel press <kbd>Ctrl</kbd>+<kbd>S</kbd> often — or turn on <b>AutoSave</b> (top-left) when the file is on OneDrive.</p>`,
    saveas:`<h1>Save As — file types</h1><table class="ft"><tr><td><b>.xlsx</b></td><td>Normal Excel workbook. Keeps formulas, formatting, charts and all sheets. <b>Use this for your work.</b></td></tr><tr><td><b>.xlsm</b></td><td>Workbook with macros (automation code).</td></tr><tr><td><b>.csv</b></td><td>Plain text, comma-separated. <b>Only the current sheet's values</b> — formulas and formatting are lost. Used to move data between systems (e.g. accounting software, bank exports).</td></tr><tr><td><b>.pdf</b></td><td>A fixed “print” copy for sending reports — can’t be edited.</td></tr></table>`,
    print:`<h1>Print</h1><p>Check how the sheet will look on paper before printing.</p><button class="btn pri" data-act="pp">Open Print Preview for “${esc(S.cur)}”</button><p style="margin-top:14px;color:#666">Tip: for wide financial statements, choose <b>Landscape</b> and <b>Fit Sheet on One Page</b>.</p>`,
    share:`<h1>Share</h1><p>In real Excel, files saved to OneDrive/SharePoint can be shared with a link so classmates can edit together (co-authoring), with Comments for discussion.</p>`,
    export:`<h1>Export</h1><p>Here is the current sheet (“${esc(S.cur)}”) as CSV text — exactly what a .csv file would contain:</p><textarea readonly id="csvOut">${esc(toCSV())}</textarea><p><button class="btn pri" data-act="copycsv">Copy to clipboard</button> <span class="hint">Notice: the formulas are gone — only the results are kept.</span></p>`,
    close:`<h1>Close</h1><p>Closing returns you to the workbook in this practice.</p><button class="btn pri" data-act="back">Back to workbook</button>`,
    options:`<h1>Options</h1><p>Excel Options control things like calculation mode, default font, AutoCorrect and the language. Most people never need to change them.</p>`
  };
  body.innerHTML=P[page]||'';
  const close=()=>{bs.classList.remove('show');bs.innerHTML='';};
  $('bsBack').onclick=close;
  bs.querySelectorAll('.bsnav [data-p]').forEach(b=>b.onclick=()=>openBackstage(b.dataset.p));
  bs.querySelectorAll('[data-go]').forEach(b=>b.onclick=()=>openBackstage(b.dataset.go));
  bs.querySelectorAll('[data-act]').forEach(b=>b.onclick=()=>{const a=b.dataset.act;
    if(a==='blank'){close();addSheet();}if(a==='reset'){close();startOver(true);}if(a==='pp'){close();printPreview();}if(a==='back')close();
    if(a==='pws'){toggleProtectWb();openBackstage('info');}
    if(a==='copycsv'){const t=$('csvOut');t.select();try{navigator.clipboard.writeText(t.value).then(()=>toast('Copied'),()=>toast('Press Ctrl+C to copy the selected text'));}catch(e){toast('Press Ctrl+C to copy the selected text');}}});
  bs.onkeydown=e=>{if(e.key==='Escape')close();};bs.tabIndex=-1;bs.focus();
}
