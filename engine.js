/* Excel practice — formula engine */
const XL=(function(){
"use strict";
function colName(c){let s='';c++;while(c>0){const m=(c-1)%26;s=String.fromCharCode(65+m)+s;c=Math.floor((c-1)/26);}return s;}
function colIdx(s){let c=0;for(const ch of s.toUpperCase())c=c*26+(ch.charCodeAt(0)-64);return c-1;}
const ref=(r,c)=>colName(c)+(r+1);
function parseRef(s){const m=/^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(s).trim());if(!m)return null;return {r:+m[2]-1,c:colIdx(m[1])};}
function parseRange(s){const p=String(s).split(':');const a=parseRef(p[0]),b=p[1]?parseRef(p[1]):a;if(!a||!b)return null;return {r1:Math.min(a.r,b.r),c1:Math.min(a.c,b.c),r2:Math.max(a.r,b.r),c2:Math.max(a.c,b.c)};}
const E=e=>({err:e});
const isErr=v=>v!==null&&typeof v==='object'&&'err' in v;

/* ---------- date helpers (Excel serial, 1900 system) ---------- */
const EPOCH=Date.UTC(1899,11,30);
function dateToSerial(y,m,d){return Math.round((Date.UTC(y,m-1,d)-EPOCH)/86400000);}
function serialToDate(n){const d=new Date(EPOCH+Math.floor(n)*86400000);return {y:d.getUTCFullYear(),m:d.getUTCMonth()+1,d:d.getUTCDate()};}
function parseDateText(s){const m=/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/.exec(String(s).trim());if(!m)return null;const d=+m[1],mo=+m[2],y=+m[3];if(mo<1||mo>12||d<1||d>31)return null;return dateToSerial(y,mo,d);}

function toNum(s){
  if(typeof s==='number')return s;
  let t=String(s).trim().replace(/,/g,'');if(t==='')return null;
  let neg=false;if(/^\(.*\)$/.test(t)){neg=true;t=t.slice(1,-1);}
  let pct=false;if(/%$/.test(t)){pct=true;t=t.slice(0,-1);}
  t=t.replace(/^(-?)\s*RM\s?/i,'$1');
  if(!/^-?(\d+\.?\d*|\.\d+)(e-?\d+)?$/i.test(t))return null;
  let n=parseFloat(t);if(pct)n/=100;return neg?-n:n;
}

/* ---------- tokenizer ---------- */
function tokenize(s){
  const t=[];let i=0;
  while(i<s.length){
    const ch=s[i];if(/\s/.test(ch)){i++;continue;}
    const rest=s.slice(i);let m;
    if(ch==='"'){let j=i+1,str='';while(j<s.length){if(s[j]==='"'){if(s[j+1]==='"'){str+='"';j+=2;continue;}break;}str+=s[j++];}if(j>=s.length)throw E('#ERROR');t.push({t:'str',v:str});i=j+1;continue;}
    if((m=/^(\d+\.?\d*|\.\d+)(%?)/.exec(rest))){t.push({t:'num',v:parseFloat(m[1])/(m[2]?100:1)});i+=m[0].length;continue;}
    if((m=/^(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!(\$?[A-Za-z]{1,3}\$?\d+)/.exec(rest))){t.push({t:'ref',sheet:m[1]||m[2],v:m[3].toUpperCase()});i+=m[0].length;continue;}
    if((m=/^([A-Za-z][A-Za-z0-9._]*)\s*\(/.exec(rest))){t.push({t:'func',v:m[1].toUpperCase()});i+=m[0].length-1;continue;}
    if((m=/^\$?[A-Za-z]{1,3}\$?\d+(?![A-Za-z0-9_])/.exec(rest))){t.push({t:'ref',v:m[0].toUpperCase()});i+=m[0].length;continue;}
    if((m=/^[A-Za-z_][A-Za-z0-9_.]*/.exec(rest))){const w=m[0].toUpperCase();if(w==='TRUE'||w==='FALSE')t.push({t:'bool',v:w==='TRUE'});else t.push({t:'name',v:w});i+=m[0].length;continue;}
    if((m=/^(<>|<=|>=)/.exec(rest))){t.push({t:'op',v:m[0]});i+=2;continue;}
    if('+-*/^&=<>'.includes(ch)){t.push({t:'op',v:ch});i++;continue;}
    if('(),:'.includes(ch)){t.push({t:ch});i++;continue;}
    throw E('#ERROR');
  }
  return t;
}
/* ---------- parser -> AST ---------- */
const astCache=new Map();
function parse(src){
  if(astCache.has(src))return astCache.get(src);
  let ast;
  try{
    const toks=tokenize(src);let p=0;
    const peek=()=>toks[p],next=()=>toks[p++];
    const isOp=(...o)=>peek()&&peek().t==='op'&&o.includes(peek().v);
    const expect=ty=>{const k=next();if(!k||k.t!==ty)throw E('#ERROR');};
    const cmp=()=>{let n=cat();while(isOp('=','<>','<','>','<=','>=')){const op=next().v;n={t:'bin',op,a:n,b:cat()};}return n;};
    const cat=()=>{let n=add();while(isOp('&')){next();n={t:'bin',op:'&',a:n,b:add()};}return n;};
    const add=()=>{let n=mul();while(isOp('+','-')){const op=next().v;n={t:'bin',op,a:n,b:mul()};}return n;};
    const mul=()=>{let n=pow();while(isOp('*','/')){const op=next().v;n={t:'bin',op,a:n,b:pow()};}return n;};
    const pow=()=>{let n=un();while(isOp('^')){next();n={t:'bin',op:'^',a:n,b:un()};}return n;};
    const un=()=>{if(isOp('-')){next();return {t:'neg',a:un()};}if(isOp('+')){next();return un();}return prim();};
    const prim=()=>{
      const k=next();if(!k)throw E('#ERROR');
      if(k.t==='num')return {t:'num',v:k.v};
      if(k.t==='str')return {t:'str',v:k.v};
      if(k.t==='bool')return {t:'bool',v:k.v};
      if(k.t==='name')return {t:'name',v:k.v};
      if(k.t==='ref'){
        if(peek()&&peek().t===':'){next();const k2=next();if(!k2||k2.t!=='ref')throw E('#ERROR');return {t:'range',sheet:k.sheet,a:k.v,b:k2.v};}
        return {t:'ref',sheet:k.sheet,v:k.v};
      }
      if(k.t==='func'){
        expect('(');const args=[];
        if(peek()&&peek().t===')'){next();return {t:'fn',name:k.v,args};}
        for(;;){
          if(peek()&&(peek().t===','||peek().t===')'))args.push({t:'empty'});else args.push(cmp());
          const s=next();if(!s)throw E('#ERROR');if(s.t===')')break;if(s.t!==',')throw E('#ERROR');
        }
        return {t:'fn',name:k.v,args};
      }
      if(k.t==='('){const n=cmp();expect(')');return n;}
      throw E('#ERROR');
    };
    if(!toks.length)throw E('#ERROR');
    ast=cmp();if(p<toks.length)throw E('#ERROR');
  }catch(e){ast={t:'error',e:e&&e.err?e:E('#ERROR')};}
  astCache.set(src,ast);return ast;
}

/* ---------- evaluation ---------- */
/* ctx: {wb, sheet, cache, visiting, hidden(sheet,r)} ; wb.sheets[name].cells */
function makeCtx(wb,sheet){return {wb,sheet,cache:new Map(),visiting:new Set()};}
function constVal(cell){
  const raw=cell.raw;if(raw==='')return '';
  if(cell.fmt==='text')return raw;
  const n=toNum(raw);if(n!==null)return n;
  const u=raw.toUpperCase();if(u==='TRUE')return true;if(u==='FALSE')return false;
  return raw;
}
function cellValue(ctx,sheetName,r,c){
  const key=sheetName+'!'+r+','+c;
  if(ctx.cache.has(key))return ctx.cache.get(key);
  const sh=ctx.wb.sheets[sheetName];if(!sh)return E('#REF!');
  if(r<0||c<0||r>=XL.ROWS||c>=XL.COLS)return E('#REF!');
  const cell=sh.cells[ref(r,c)];let v;
  if(!cell||cell.raw===''||cell.raw===undefined)v='';
  else if(cell.raw[0]==='='&&cell.raw.length>1&&cell.fmt!=='text'){
    if(ctx.visiting.has(key))return E('#CIRCULAR');
    ctx.visiting.add(key);const prev=ctx.sheet;ctx.sheet=sheetName;
    try{v=evalNode(parse(cell.raw.slice(1)),ctx);if(v&&v.range)v=rangeScalar(v,ctx);}catch(e){v=isErr(e)?e:E('#ERROR');}
    ctx.sheet=prev;ctx.visiting.delete(key);
    if(v===''){const a=parse(cell.raw.slice(1));if(a.t==='ref'||a.t==='name'||a.t==='empty')v=0;}
  }else v=constVal(cell);
  ctx.cache.set(key,v);return v;
}
function rangeScalar(rv,ctx){const g=rv.range;if(g.r1===g.r2&&g.c1===g.c2){const v=cellValue(ctx,g.sheet,g.r1,g.c1);if(isErr(v))throw v;return v;}throw E('#VALUE!');}
function mkRange(sheet,a,b){const p1=parseRef(a),p2=parseRef(b);if(!p1||!p2)throw E('#REF!');return {range:{sheet,r1:Math.min(p1.r,p2.r),c1:Math.min(p1.c,p2.c),r2:Math.max(p1.r,p2.r),c2:Math.max(p1.c,p2.c)}};}
function resolveSheet(ctx,s){if(!s)return ctx.sheet;const names=Object.keys(ctx.wb.sheets);const f=names.find(n=>n.toUpperCase()===s.toUpperCase());if(!f)throw E('#REF!');return f;}
function evalRaw(n,ctx){
  switch(n.t){
    case 'num':case 'str':case 'bool':return n.v;
    case 'empty':return '';
    case 'error':throw n.e;
    case 'ref':{const sh=resolveSheet(ctx,n.sheet);const p=parseRef(n.v);const v=cellValue(ctx,sh,p.r,p.c);if(isErr(v))throw v;return v;}
    case 'range':return mkRange(resolveSheet(ctx,n.sheet),n.a,n.b);
    case 'name':{
      const nm=(ctx.wb.names||{})[n.v];if(!nm)throw E('#NAME?');
      const m=/^(?:'([^']+)'|([^!]+))!(.+)$/.exec(nm);if(!m)throw E('#REF!');
      const sh=resolveSheet(ctx,m[1]||m[2]);const g=parseRange(m[3].replace(/\$/g,''));if(!g)throw E('#REF!');
      return {range:{sheet:sh,...g}};
    }
    case 'neg':return -N(scalar(n.a,ctx));
    case 'bin':{
      const a=scalar(n.a,ctx),b=scalar(n.b,ctx);
      switch(n.op){
        case '+':return N(a)+N(b);case '-':return N(a)-N(b);case '*':return N(a)*N(b);
        case '/':{const d=N(b);if(d===0)throw E('#DIV/0!');return N(a)/d;}
        case '^':return Math.pow(N(a),N(b));
        case '&':return S(a)+S(b);
        case '=':return compare(a,b)===0;case '<>':return compare(a,b)!==0;
        case '<':return compare(a,b)<0;case '>':return compare(a,b)>0;
        case '<=':return compare(a,b)<=0;case '>=':return compare(a,b)>=0;
      }
    }
    case 'fn':{const f=FN[n.name];if(!f)throw E('#NAME?');return f(n.args,ctx);}
  }
  throw E('#ERROR');
}
function evalNode(n,ctx){return evalRaw(n,ctx);}
function scalar(n,ctx){const v=evalRaw(n,ctx);if(v&&v.range)return rangeScalar(v,ctx);if(isErr(v))throw v;return v;}
function N(v){if(isErr(v))throw v;if(v===''||v===undefined||v===null)return 0;if(typeof v==='boolean')return v?1:0;if(typeof v==='number')return v;const n=toNum(v);if(n===null)throw E('#VALUE!');return n;}
function S(v){if(isErr(v))throw v;if(typeof v==='boolean')return v?'TRUE':'FALSE';if(typeof v==='number')return String(Math.round(v*1e10)/1e10);return v===undefined?'':String(v);}
function B(v){if(typeof v==='boolean')return v;if(typeof v==='number')return v!==0;if(v==='')return false;const u=String(v).toUpperCase();if(u==='TRUE')return true;if(u==='FALSE')return false;throw E('#VALUE!');}
function compare(a,b){
  if(a==='')a=typeof b==='string'?'':0;if(b==='')b=typeof a==='string'?'':0;
  const ta=typeof a,tb=typeof b;
  if(ta==='number'&&tb==='number')return a<b?-1:a>b?1:0;
  if(ta==='string'&&tb==='string'){const x=a.toLowerCase(),y=b.toLowerCase();return x<y?-1:x>y?1:0;}
  if(ta==='boolean'&&tb==='boolean')return a===b?0:a?1:-1;
  const rank=v=>typeof v==='number'?0:typeof v==='string'?1:2;return rank(a)-rank(b);
}
function cells2D(rv,ctx){const g=rv.range;const out=[];for(let r=g.r1;r<=g.r2;r++){const row=[];for(let c=g.c1;c<=g.c2;c++)row.push(cellValue(ctx,g.sheet,r,c));out.push(row);}return out;}
function flat(args,ctx,opt){
  opt=opt||{};const out=[];
  for(const a of args){
    if(a.t==='empty')continue;
    const v=evalRaw(a,ctx);
    if(v&&v.range){
      const g=v.range;
      for(let r=g.r1;r<=g.r2;r++){
        if(opt.skipHidden&&ctx.hidden&&ctx.hidden(g.sheet,r))continue;
        for(let c=g.c1;c<=g.c2;c++){const x=cellValue(ctx,g.sheet,r,c);if(isErr(x)&&!opt.keepErr)throw x;out.push({v:x,fromRange:true});}
      }
    }else{if(isErr(v))throw v;out.push({v,fromRange:false});}
  }
  return out;
}
function nums(args,ctx,opt){const out=[];for(const x of flat(args,ctx,opt)){if(x.fromRange){if(typeof x.v==='number')out.push(x.v);}else out.push(N(x.v));}return out;}
const sum=a=>a.reduce((x,y)=>x+y,0);
function argN(args,i,ctx,def){if(args[i]===undefined||args[i].t==='empty'){if(def===undefined)throw E('#VALUE!');return def;}return N(scalar(args[i],ctx));}
function rangeArg(args,i,ctx){const v=evalRaw(args[i],ctx);if(!v||!v.range)throw E('#VALUE!');return v;}
function criteria(c){
  if(typeof c==='number')return v=>typeof v==='number'&&v===c;
  if(typeof c==='boolean')return v=>v===c;
  const m=/^(<=|>=|<>|<|>|=)?(.*)$/.exec(String(c));const op=m[1]||'=';const rest=m[2];const rn=toNum(rest);
  if(rn!==null&&rest!==''){
    return v=>{if(typeof v!=='number')return op==='<>';return op==='='?v===rn:op==='<>'?v!==rn:op==='<'?v<rn:op==='>'?v>rn:op==='<='?v<=rn:v>=rn;};
  }
  const rx=new RegExp('^'+rest.replace(/[.+^${}()|[\]\\]/g,'\\$&').replace(/\*/g,'.*').replace(/\?/g,'.')+'$','i');
  if(op==='=')return v=>rest===''?v==='':rx.test(S(v));
  if(op==='<>')return v=>rest===''?v!=='':!rx.test(S(v));
  return v=>typeof v==='string'&&(op==='<'?v.toLowerCase()<rest.toLowerCase():op==='>'?v.toLowerCase()>rest.toLowerCase():op==='<='?v.toLowerCase()<=rest.toLowerCase():v.toLowerCase()>=rest.toLowerCase());
}
function lookupExact(arr,val){for(let i=0;i<arr.length;i++){if(compare(arr[i],val)===0&&arr[i]!=='')return i;}return -1;}
function lookupApprox(arr,val){let best=-1;for(let i=0;i<arr.length;i++){if(arr[i]==='')continue;if(typeof arr[i]!==typeof val)continue;if(compare(arr[i],val)<=0)best=i;else break;}return best;}
function round(x,d,mode){const f=Math.pow(10,d);const y=x*f;let r;if(mode==='up')r=Math.sign(y)*Math.ceil(Math.abs(y)-1e-9);else if(mode==='down')r=Math.sign(y)*Math.floor(Math.abs(y)+1e-9);else r=Math.sign(y)*Math.round(Math.abs(y)+1e-9);return r/f;}
function fvCalc(r,n,pmt,pv,t){if(r===0)return -(pv+pmt*n);const k=Math.pow(1+r,n);return -(pv*k+pmt*(1+r*t)*(k-1)/r);}
function irr(vals,guess){
  const f=r=>sum(vals.map((v,i)=>v/Math.pow(1+r,i)));const df=r=>sum(vals.map((v,i)=>-i*v/Math.pow(1+r,i+1)));
  let r=guess;for(let k=0;k<100;k++){const y=f(r),d=df(r);if(Math.abs(y)<1e-9)return r;if(d===0)break;const nr=r-y/d;if(!isFinite(nr))break;if(Math.abs(nr-r)<1e-12)return nr;r=nr;if(r<=-0.9999)r=-0.99;}
  let lo=-0.99,hi=10;if(f(lo)*f(hi)>0)throw E('#NUM!');for(let k=0;k<300;k++){const m=(lo+hi)/2;if(f(lo)*f(m)<=0)hi=m;else lo=m;}return (lo+hi)/2;
}
function textFmt(v,f){
  if(typeof v!=='number')return S(v);
  const pct=f.includes('%');let x=pct?v*100:v;const dot=f.indexOf('.');const dec=dot<0?0:(f.slice(dot+1).match(/[0#]/g)||[]).length;
  const comma=f.includes(',');let s=comma?Math.abs(x).toLocaleString('en-US',{minimumFractionDigits:dec,maximumFractionDigits:dec}):Math.abs(x).toFixed(dec);
  const pre=(f.match(/^[^0#.,]*/)||[''])[0].replace(/"/g,'');return (x<0?'-':'')+pre+s+(pct?'%':'');
}

const FN={
  SUM:(a,c)=>sum(nums(a,c)),
  AVERAGE:(a,c)=>{const n=nums(a,c);if(!n.length)throw E('#DIV/0!');return sum(n)/n.length;},
  MIN:(a,c)=>{const n=nums(a,c);return n.length?Math.min(...n):0;},
  MAX:(a,c)=>{const n=nums(a,c);return n.length?Math.max(...n):0;},
  COUNT:(a,c)=>flat(a,c,{keepErr:true}).filter(x=>typeof x.v==='number'||(!x.fromRange&&toNum(x.v)!==null&&x.v!=='')).length,
  COUNTA:(a,c)=>flat(a,c,{keepErr:true}).filter(x=>x.v!=='').length,
  COUNTBLANK:(a,c)=>flat(a,c,{keepErr:true}).filter(x=>x.v==='').length,
  PRODUCT:(a,c)=>nums(a,c).reduce((x,y)=>x*y,1),
  MEDIAN:(a,c)=>{const n=nums(a,c).sort((x,y)=>x-y);if(!n.length)throw E('#NUM!');const m=Math.floor(n.length/2);return n.length%2?n[m]:(n[m-1]+n[m])/2;},
  SUMPRODUCT:(a,c)=>{const arrs=a.map(x=>{const v=evalRaw(x,c);if(!v.range)throw E('#VALUE!');return cells2D(v,c).flat();});const L=arrs[0].length;if(arrs.some(x=>x.length!==L))throw E('#VALUE!');let s=0;for(let i=0;i<L;i++){let p=1;for(const ar of arrs){const v=ar[i];if(isErr(v))throw v;p*=typeof v==='number'?v:0;}s+=p;}return s;},
  ROUND:(a,c)=>round(argN(a,0,c),argN(a,1,c,0)),
  ROUNDUP:(a,c)=>round(argN(a,0,c),argN(a,1,c,0),'up'),
  ROUNDDOWN:(a,c)=>round(argN(a,0,c),argN(a,1,c,0),'down'),
  INT:(a,c)=>Math.floor(argN(a,0,c)),
  ABS:(a,c)=>Math.abs(argN(a,0,c)),
  MOD:(a,c)=>{const d=argN(a,1,c);if(d===0)throw E('#DIV/0!');const x=argN(a,0,c);return x-d*Math.floor(x/d);},
  SQRT:(a,c)=>{const x=argN(a,0,c);if(x<0)throw E('#NUM!');return Math.sqrt(x);},
  POWER:(a,c)=>Math.pow(argN(a,0,c),argN(a,1,c)),
  IF:(a,c)=>{if(a.length<2)throw E('#VALUE!');const t=B(scalar(a[0],c));if(t)return a[1].t==='empty'?0:scalar(a[1],c);if(!a[2])return false;return a[2].t==='empty'?0:scalar(a[2],c);},
  IFERROR:(a,c)=>{try{return scalar(a[0],c);}catch(e){if(isErr(e))return scalar(a[1],c);throw e;}},
  AND:(a,c)=>flat(a,c).filter(x=>x.v!==''&&(typeof x.v!=='string'||!x.fromRange)).every(x=>B(x.v)),
  OR:(a,c)=>flat(a,c).filter(x=>x.v!==''&&(typeof x.v!=='string'||!x.fromRange)).some(x=>B(x.v)),
  NOT:(a,c)=>!B(scalar(a[0],c)),
  SUMIF:(a,c)=>{const rg=rangeArg(a,0,c);const cr=criteria(scalar(a[1],c));const vals=cells2D(rg,c).flat();let sr=vals;if(a[2]){const s=rangeArg(a,2,c).range;const g=rg.range;sr=cells2D({range:{sheet:s.sheet,r1:s.r1,c1:s.c1,r2:s.r1+(g.r2-g.r1),c2:s.c1+(g.c2-g.c1)}},c).flat();}let t=0;vals.forEach((v,i)=>{if(cr(v)&&typeof sr[i]==='number')t+=sr[i];});return t;},
  COUNTIF:(a,c)=>{const vals=cells2D(rangeArg(a,0,c),c).flat();const cr=criteria(scalar(a[1],c));return vals.filter(v=>cr(v)).length;},
  AVERAGEIF:(a,c)=>{const rg=rangeArg(a,0,c);const cr=criteria(scalar(a[1],c));const vals=cells2D(rg,c).flat();const sr=a[2]?cells2D(rangeArg(a,2,c),c).flat():vals;const n=[];vals.forEach((v,i)=>{if(cr(v)&&typeof sr[i]==='number')n.push(sr[i]);});if(!n.length)throw E('#DIV/0!');return sum(n)/n.length;},
  SUMIFS:(a,c)=>{const sr=cells2D(rangeArg(a,0,c),c).flat();const conds=[];for(let i=1;i<a.length;i+=2)conds.push([cells2D(rangeArg(a,i,c),c).flat(),criteria(scalar(a[i+1],c))]);let t=0;sr.forEach((v,i)=>{if(conds.every(([r,f])=>f(r[i]))&&typeof v==='number')t+=v;});return t;},
  COUNTIFS:(a,c)=>{const conds=[];for(let i=0;i<a.length;i+=2)conds.push([cells2D(rangeArg(a,i,c),c).flat(),criteria(scalar(a[i+1],c))]);const L=conds[0][0].length;let n=0;for(let i=0;i<L;i++)if(conds.every(([r,f])=>f(r[i])))n++;return n;},
  VLOOKUP:(a,c)=>{const val=scalar(a[0],c);const t=cells2D(rangeArg(a,1,c),c);const col=argN(a,2,c);const approx=a[3]&&a[3].t!=='empty'?B(scalar(a[3],c)):true;if(col<1||col>t[0].length)throw E('#REF!');const first=t.map(r=>r[0]);const i=approx?lookupApprox(first,val):lookupExact(first,val);if(i<0)throw E('#N/A');return t[i][col-1];},
  HLOOKUP:(a,c)=>{const val=scalar(a[0],c);const t=cells2D(rangeArg(a,1,c),c);const row=argN(a,2,c);const approx=a[3]&&a[3].t!=='empty'?B(scalar(a[3],c)):true;if(row<1||row>t.length)throw E('#REF!');const i=approx?lookupApprox(t[0],val):lookupExact(t[0],val);if(i<0)throw E('#N/A');return t[row-1][i];},
  INDEX:(a,c)=>{const t=cells2D(rangeArg(a,0,c),c);let r=argN(a,1,c,0),k=argN(a,2,c,0);if(t.length===1&&k===0&&a.length<3){k=r;r=1;}if(r===0)r=1;if(k===0)k=1;if(r<1||r>t.length||k<1||k>t[0].length)throw E('#REF!');return t[r-1][k-1];},
  MATCH:(a,c)=>{const val=scalar(a[0],c);const arr=cells2D(rangeArg(a,1,c),c).flat();const type=argN(a,2,c,1);const i=type===0?lookupExact(arr,val):lookupApprox(arr,val);if(i<0)throw E('#N/A');return i+1;},
  XLOOKUP:(a,c)=>{const val=scalar(a[0],c);const look=cells2D(rangeArg(a,1,c),c).flat();const ret=cells2D(rangeArg(a,2,c),c).flat();const i=lookupExact(look,val);if(i<0){if(a[3]&&a[3].t!=='empty')return scalar(a[3],c);throw E('#N/A');}return ret[i];},
  PMT:(a,c)=>{const r=argN(a,0,c),n=argN(a,1,c),pv=argN(a,2,c),fv=argN(a,3,c,0),t=argN(a,4,c,0);if(n===0)throw E('#NUM!');if(r===0)return -(pv+fv)/n;const k=Math.pow(1+r,n);return -(r*(fv+pv*k))/((1+r*t)*(k-1));},
  FV:(a,c)=>fvCalc(argN(a,0,c),argN(a,1,c),argN(a,2,c,0),argN(a,3,c,0),argN(a,4,c,0)),
  PV:(a,c)=>{const r=argN(a,0,c),n=argN(a,1,c),pmt=argN(a,2,c,0),fv=argN(a,3,c,0),t=argN(a,4,c,0);if(r===0)return -(fv+pmt*n);const k=Math.pow(1+r,n);return -(fv+pmt*(1+r*t)*(k-1)/r)/k;},
  NPER:(a,c)=>{const r=argN(a,0,c),pmt=argN(a,1,c),pv=argN(a,2,c),fv=argN(a,3,c,0),t=argN(a,4,c,0);if(r===0){if(pmt===0)throw E('#NUM!');return -(pv+fv)/pmt;}const x=pmt*(1+r*t);const v=(x-fv*r)/(x+pv*r);if(v<=0)throw E('#NUM!');return Math.log(v)/Math.log(1+r);},
  RATE:(a,c)=>{const n=argN(a,0,c),pmt=argN(a,1,c),pv=argN(a,2,c),fv=argN(a,3,c,0),t=argN(a,4,c,0);let r=argN(a,5,c,0.1);const f=x=>{if(Math.abs(x)<1e-12)return pv+pmt*n+fv;const k=Math.pow(1+x,n);return pv*k+pmt*(1+x*t)*(k-1)/x+fv;};for(let i=0;i<200;i++){const y=f(r);if(Math.abs(y)<1e-10)return r;const h=1e-7;const d=(f(r+h)-y)/h;if(d===0)break;r=r-y/d;}if(Math.abs(f(r))<1e-6)return r;throw E('#NUM!');},
  NPV:(a,c)=>{const r=N(scalar(a[0],c));const v=nums(a.slice(1),c);return sum(v.map((x,i)=>x/Math.pow(1+r,i+1)));},
  IRR:(a,c)=>{const v=nums([a[0]],c);if(!v.some(x=>x>0)||!v.some(x=>x<0))throw E('#NUM!');return irr(v,argN(a,1,c,0.1));},
  SLN:(a,c)=>{const life=argN(a,2,c);if(life===0)throw E('#DIV/0!');return (argN(a,0,c)-argN(a,1,c))/life;},
  DDB:(a,c)=>{const cost=argN(a,0,c),salv=argN(a,1,c),life=argN(a,2,c),per=argN(a,3,c),f=argN(a,4,c,2);let bv=cost,dep=0;for(let p=1;p<=per;p++){dep=Math.min(bv*f/life,Math.max(0,bv-salv));bv-=dep;}return dep;},
  CONCAT:(a,c)=>flat(a,c).map(x=>S(x.v)).join(''),
  CONCATENATE:(a,c)=>a.map(x=>S(scalar(x,c))).join(''),
  LEFT:(a,c)=>S(scalar(a[0],c)).slice(0,argN(a,1,c,1)),
  RIGHT:(a,c)=>{const s=S(scalar(a[0],c));const n=argN(a,1,c,1);return n?s.slice(-n):'';},
  MID:(a,c)=>S(scalar(a[0],c)).substr(argN(a,1,c)-1,argN(a,2,c)),
  LEN:(a,c)=>S(scalar(a[0],c)).length,
  UPPER:(a,c)=>S(scalar(a[0],c)).toUpperCase(),
  LOWER:(a,c)=>S(scalar(a[0],c)).toLowerCase(),
  PROPER:(a,c)=>S(scalar(a[0],c)).toLowerCase().replace(/(^|[^a-z])([a-z])/g,(m,p,l)=>p+l.toUpperCase()),
  TRIM:(a,c)=>S(scalar(a[0],c)).trim().replace(/\s+/g,' '),
  TEXT:(a,c)=>textFmt(scalar(a[0],c),S(scalar(a[1],c))),
  TODAY:()=>{const d=new Date();return dateToSerial(d.getFullYear(),d.getMonth()+1,d.getDate());},
  DATE:(a,c)=>dateToSerial(argN(a,0,c),argN(a,1,c),argN(a,2,c)),
  YEAR:(a,c)=>serialToDate(argN(a,0,c)).y,
  MONTH:(a,c)=>serialToDate(argN(a,0,c)).m,
  DAY:(a,c)=>serialToDate(argN(a,0,c)).d,
  EOMONTH:(a,c)=>{const d=serialToDate(argN(a,0,c));const m=argN(a,1,c);const dt=new Date(Date.UTC(d.y,d.m-1+m+1,0));return dateToSerial(dt.getUTCFullYear(),dt.getUTCMonth()+1,dt.getUTCDate());},
  SUBTOTAL:(a,c)=>{let f=argN(a,0,c);if(f>100)f-=100;const opt={skipHidden:true};const rest=a.slice(1);const n=nums(rest,c,opt);
    switch(f){case 1:if(!n.length)throw E('#DIV/0!');return sum(n)/n.length;case 2:return n.length;case 3:return flat(rest,c,{skipHidden:true,keepErr:true}).filter(x=>x.v!=='').length;case 4:return n.length?Math.max(...n):0;case 5:return n.length?Math.min(...n):0;case 6:return n.reduce((x,y)=>x*y,1);case 9:return sum(n);default:throw E('#VALUE!');}},
};

/* ---------- formula reference rewriting ---------- */
/* fn(info) -> replacement string; info = {sheet, kind:'cell'|'range', a:{r,c,ar,ac}, b?} */
function mapRefs(raw,fn){
  if(!raw||raw[0]!=='=')return raw;
  let out='=',i=1;const s=raw;
  const refRe=/^(?:'([^']+)'!|([A-Za-z_][A-Za-z0-9_]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?/;
  while(i<s.length){
    const ch=s[i];
    if(ch==='"'){let j=i+1;while(j<s.length){if(s[j]==='"'){if(s[j+1]==='"'){j+=2;continue;}break;}j++;}out+=s.slice(i,j+1);i=j+1;continue;}
    const prev=s[i-1];
    if(!(prev&&/[A-Za-z0-9_.$']/.test(prev))){
      const m=refRe.exec(s.slice(i));
      if(m){
        const after=s[i+m[0].length];
        if(!(after&&/[A-Za-z0-9_(!]/.test(after))){
          const info={sheet:m[1]||m[2]||null,kind:m[7]!==undefined||m[8]?'range':'cell',
            a:{ac:!!m[3],c:colIdx(m[4]),ar:!!m[5],r:+m[6]-1}};
          if(m[8])info.b={ac:!!m[7],c:colIdx(m[8]),ar:!!m[9],r:+m[10]-1};
          const rep=fn(info);
          out+=rep===undefined?m[0]:rep;i+=m[0].length;continue;
        }
      }
      const w=/^[A-Za-z_][A-Za-z0-9_.]*/.exec(s.slice(i));if(w){out+=w[0];i+=w[0].length;continue;}
    }
    out+=ch;i++;
  }
  return out;
}
const sheetPrefix=s=>s?(/^[A-Za-z_][A-Za-z0-9_]*$/.test(s)?s+'!':"'"+s+"'!"):'';
const fmtRef=p=>(p.ac?'$':'')+colName(p.c)+(p.ar?'$':'')+(p.r+1);
function shiftFormula(raw,dr,dc){
  return mapRefs(raw,info=>{
    const mv=p=>{const q={...p};if(!q.ac)q.c+=dc;if(!q.ar)q.r+=dr;return q;};
    const a=mv(info.a);const b=info.b?mv(info.b):null;
    if(a.r<0||a.c<0||(b&&(b.r<0||b.c<0)))return '#REF!';
    return sheetPrefix(info.sheet)+fmtRef(a)+(b?':'+fmtRef(b):'');
  });
}

/* ---------- number display ---------- */
function decimalsOf(v){const s=String(Math.round(v*1e9)/1e9);const i=s.indexOf('.');return i<0?0:s.length-i-1;}
function defDec(f){return ({currency:2,accounting:2,number:2,percent:0,general:null,date:0})[f];}
/* returns {text, align, color, acct:{sym,num}} */
function display(v,cell){
  cell=cell||{};
  if(v===''||v===undefined||v===null)return {text:''};
  if(isErr(v))return {text:v.err,align:'center',err:true};
  if(typeof v==='boolean')return {text:v?'TRUE':'FALSE',align:'center'};
  if(typeof v==='string')return {text:v,align:'left'};
  const f=cell.fmt||'general';const d=cell.dec!=null?cell.dec:defDec(f);
  const loc=(x,dd)=>x.toLocaleString('en-US',{minimumFractionDigits:dd,maximumFractionDigits:dd});
  const neg=cell.neg||'minus';let red=false,paren=false;
  if(v<0&&(neg==='red'||neg==='redparen'))red=true;if(v<0&&(neg==='paren'||neg==='redparen'))paren=true;
  const wrapNeg=s=>v<0?(paren?'('+s+')':'-'+s):s;
  let text;
  switch(f){
    case 'currency':text=wrapNeg('RM'+loc(Math.abs(v),d));break;
    case 'accounting':{
      const sym=cell.sym===false?'':'RM';
      const num=Math.abs(v)<Math.pow(10,-(d+1))?'-  ':(v<0?'('+loc(Math.abs(v),d)+')':loc(v,d)+' ');
      return {text:(sym?sym+' ':'')+num,acct:{sym,num},align:'right',color:v<0&&(neg==='red'||neg==='redparen')?'#c00000':null};
    }
    case 'number':text=wrapNeg(cell.thou===false?Math.abs(v).toFixed(d):loc(Math.abs(v),d));break;
    case 'percent':text=wrapNeg((Math.abs(v)*100).toFixed(d)+'%');break;
    case 'date':{const x=serialToDate(v);text=String(x.d).padStart(2,'0')+'/'+String(x.m).padStart(2,'0')+'/'+x.y;break;}
    case 'text':text=String(v);break;
    default:
      if(cell.dec!=null)text=wrapNeg(Math.abs(v).toFixed(cell.dec));
      else{let s=String(Math.round(v*1e9)/1e9);if(s.length>12)s=Number(v.toPrecision(9)).toString();text=s;}
  }
  return {text,align:'right',color:red?'#c00000':null};
}

/* ---------- function catalogue for Insert Function ---------- */
const CAT=[
 ['SUM','Math & Trig','Adds all the numbers in a range.',[['number1','Numbers or a range to add, e.g. B4:B7'],['number2','(optional) more numbers or ranges',1]]],
 ['ROUND','Math & Trig','Rounds a number to a set number of decimal places.',[['number','The number to round'],['num_digits','How many decimal places, e.g. 2']]],
 ['ROUNDUP','Math & Trig','Rounds a number up, away from zero.',[['number','The number'],['num_digits','Decimal places']]],
 ['ROUNDDOWN','Math & Trig','Rounds a number down, toward zero.',[['number','The number'],['num_digits','Decimal places']]],
 ['SUMIF','Math & Trig','Adds the cells that meet one condition.',[['range','Cells to test, e.g. B2:B11'],['criteria','The condition, e.g. "North" or ">100"'],['sum_range','(optional) Cells to add up',1]]],
 ['SUMIFS','Math & Trig','Adds the cells that meet several conditions.',[['sum_range','Cells to add'],['criteria_range1','First range to test'],['criteria1','First condition'],['criteria_range2','(optional)',1],['criteria2','(optional)',1]]],
 ['SUMPRODUCT','Math & Trig','Multiplies matching items in ranges and adds the results (e.g. units × price).',[['array1','First range'],['array2','Second range']]],
 ['ABS','Math & Trig','The number without its sign.',[['number','Any number']]],
 ['SUBTOTAL','Math & Trig','A total that ignores rows hidden by a filter. 9 = sum, 1 = average, 2 = count.',[['function_num','9 for SUM, 1 for AVERAGE, 2 for COUNT'],['ref1','The range']]],
 ['AVERAGE','Statistical','The average (arithmetic mean).',[['number1','Numbers or a range'],['number2','(optional)',1]]],
 ['MEDIAN','Statistical','The middle value.',[['number1','Numbers or a range']]],
 ['MIN','Statistical','The smallest value.',[['number1','Numbers or a range']]],
 ['MAX','Statistical','The largest value.',[['number1','Numbers or a range']]],
 ['COUNT','Statistical','How many cells contain numbers.',[['value1','A range']]],
 ['COUNTA','Statistical','How many cells are not empty.',[['value1','A range']]],
 ['COUNTIF','Statistical','Counts cells that meet a condition.',[['range','Cells to test'],['criteria','The condition, e.g. "North" or ">100"']]],
 ['AVERAGEIF','Statistical','Average of the cells that meet a condition.',[['range','Cells to test'],['criteria','The condition'],['average_range','(optional) Cells to average',1]]],
 ['IF','Logical','Returns one value if a test is TRUE and another if FALSE.',[['logical_test','A test, e.g. B14>0'],['value_if_true','Result when TRUE, e.g. "Profit"'],['value_if_false','Result when FALSE, e.g. "Loss"']]],
 ['IFERROR','Logical','Shows something friendlier instead of an error.',[['value','The formula to try'],['value_if_error','What to show if it errors, e.g. 0']]],
 ['AND','Logical','TRUE only if all tests are TRUE.',[['logical1','First test'],['logical2','Second test']]],
 ['OR','Logical','TRUE if any test is TRUE.',[['logical1','First test'],['logical2','Second test']]],
 ['NOT','Logical','Reverses TRUE / FALSE.',[['logical','A test']]],
 ['VLOOKUP','Lookup & Reference','Looks for a value in the first column of a table and returns a value from another column in the same row.',[['lookup_value','What to look for, e.g. C2'],['table_array','The table, e.g. $H$2:$I$4 (use $ so it stays put)'],['col_index_num','Which column to return, e.g. 2'],['range_lookup','FALSE = exact match (almost always use FALSE)']]],
 ['XLOOKUP','Lookup & Reference','Modern lookup: find a value in one range and return the matching item from another.',[['lookup_value','What to look for'],['lookup_array','Where to look'],['return_array','What to return'],['if_not_found','(optional) Shown if nothing found',1]]],
 ['HLOOKUP','Lookup & Reference','Like VLOOKUP but searches across the top row.',[['lookup_value','What to look for'],['table_array','The table'],['row_index_num','Which row to return'],['range_lookup','FALSE = exact']]],
 ['INDEX','Lookup & Reference','Returns the value at a given row and column of a range.',[['array','The range'],['row_num','Row number in the range'],['column_num','(optional) Column number',1]]],
 ['MATCH','Lookup & Reference','Position of an item in a range.',[['lookup_value','What to find'],['lookup_array','Where to look'],['match_type','0 = exact match']]],
 ['PMT','Financial','Payment for a loan with fixed payments and a fixed interest rate.',[['rate','Interest rate per period, e.g. B4/12 for monthly'],['nper','Total number of payments, e.g. B5*12'],['pv','Present value — the loan amount (use a minus sign to get a positive payment)'],['fv','(optional) Value left at the end, usually 0',1],['type','(optional) 0 = pay at end of period',1]]],
 ['PV','Financial','Present value: what a series of future payments is worth today.',[['rate','Rate per period'],['nper','Number of periods'],['pmt','Payment each period'],['fv','(optional)',1]]],
 ['FV','Financial','Future value of an investment with regular payments and a fixed rate.',[['rate','Rate per period'],['nper','Number of periods'],['pmt','Payment each period (negative = money you pay in)'],['pv','(optional) Starting amount',1]]],
 ['NPER','Financial','How many periods to pay off a loan.',[['rate','Rate per period'],['pmt','Payment each period'],['pv','Loan amount']]],
 ['RATE','Financial','Interest rate per period of a loan or annuity.',[['nper','Number of periods'],['pmt','Payment each period'],['pv','Present value']]],
 ['NPV','Financial','Net present value of future cash flows at a discount rate. Add the year-0 investment separately.',[['rate','Discount rate per period'],['value1','Future cash flows, e.g. B11:B15']]],
 ['IRR','Financial','Internal rate of return — the rate that makes NPV = 0.',[['values','All cash flows including the first (negative) investment']]],
 ['SLN','Financial','Straight-line depreciation for one period.',[['cost','Cost of the asset'],['salvage','Value at end of life'],['life','Useful life in years']]],
 ['DDB','Financial','Depreciation using the double-declining-balance method.',[['cost','Cost'],['salvage','Salvage value'],['life','Life'],['period','Which period']]],
 ['CONCAT','Text','Joins text together.',[['text1','First text or cell'],['text2','Next text or cell']]],
 ['LEFT','Text','First characters of text.',[['text','The text'],['num_chars','How many characters']]],
 ['RIGHT','Text','Last characters of text.',[['text','The text'],['num_chars','How many characters']]],
 ['MID','Text','Characters from the middle of text.',[['text','The text'],['start_num','Start position'],['num_chars','How many']]],
 ['LEN','Text','Number of characters.',[['text','The text']]],
 ['UPPER','Text','Converts to CAPITALS.',[['text','The text']]],
 ['LOWER','Text','Converts to lowercase.',[['text','The text']]],
 ['PROPER','Text','Capitalises Each Word.',[['text','The text']]],
 ['TRIM','Text','Removes extra spaces.',[['text','The text']]],
 ['TEXT','Text','Formats a number as text, e.g. TEXT(B5,"#,##0.00").',[['value','A number'],['format_text','A format code in quotes']]],
 ['TODAY','Date & Time',"Today's date (updates every day).",[]],
 ['DATE','Date & Time','Builds a date from year, month, day.',[['year','e.g. 2026'],['month','1–12'],['day','1–31']]],
 ['YEAR','Date & Time','The year of a date.',[['serial_number','A date']]],
 ['MONTH','Date & Time','The month of a date.',[['serial_number','A date']]],
 ['EOMONTH','Date & Time','Last day of the month, n months away — handy for month-end closing.',[['start_date','A date'],['months','0 = this month']]],
];

return {ROWS:40,COLS:12,colName,colIdx,ref,parseRef,parseRange,toNum,isErr,makeCtx,cellValue,parse,evalNode,scalar,shiftFormula,mapRefs,sheetPrefix,fmtRef,display,decimalsOf,defDec,parseDateText,dateToSerial,CAT,FN};
})();
if(typeof module!=='undefined')module.exports=XL;
