/* InkCalc formula engine · 完成代碼 #340 */
export const ERR={DIV:'#DIV/0!',VALUE:'#VALUE!',REF:'#REF!',NAME:'#NAME?',NA:'#N/A',NUM:'#NUM!',CYCLE:'#CYCLE!'};
export class CalcError extends Error{constructor(code){super(code);this.code=code;}}
export function colNum(s){let n=0;s=s.toUpperCase();for(let i=0;i<s.length;i++)n=n*26+(s.charCodeAt(i)-64);return n;}
export function colName(n){let s='';while(n>0){const r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=Math.floor((n-1)/26);}return s;}
export function addr(c,r){return colName(c)+r;}
export function parseRef(s){
  const m=/^([A-Za-z]{1,3})([0-9]{1,7})$/.exec(String(s).replace(/\$/g,''));
  if(!m)throw new CalcError(ERR.REF);
  return{c:colNum(m[1]),r:parseInt(m[2],10)};
}
const OPS2=['<=','>=','<>'];
export function tokenize(src){
  const t=[];let i=0;const n=src.length;
  const isD=c=>c>='0'&&c<='9';
  while(i<n){
    const c=src[i];
    if(c===' '||c==='\t'||c==='\r'||c==='\n'){i++;continue;}
    if(isD(c)||(c==='.'&&isD(src[i+1]))){
      let j=i;while(j<n&&(isD(src[j])||src[j]==='.'))j++;
      if(src[j]==='e'||src[j]==='E'){let k=j+1;if(src[k]==='+'||src[k]==='-')k++;if(isD(src[k])){while(isD(src[k]))k++;j=k;}}
      t.push({k:'num',v:parseFloat(src.slice(i,j))});i=j;continue;}
    if(c==='"'){
      let j=i+1,s='';
      for(;;){
        if(j>=n)throw new CalcError(ERR.VALUE);
        if(src[j]==='"'){if(src[j+1]==='"'){s+='"';j+=2;continue;}break;}
        s+=src[j++];}
      t.push({k:'str',v:s});i=j+1;continue;}
    const rest=src.slice(i);
    let m=/^(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!/.exec(rest);
    if(m){t.push({k:'sheet',v:m[1]||m[2]});i+=m[0].length;continue;}
    m=/^([A-Za-z][A-Za-z0-9_.]*)\s*\(/.exec(rest);
    if(m){t.push({k:'func',v:m[1].toUpperCase()});i+=m[0].length;continue;}
    m=/^\$?[A-Za-z]{1,3}\$?[0-9]{1,7}(?::\$?[A-Za-z]{1,3}\$?[0-9]{1,7})?(?![A-Za-z0-9_(])/.exec(rest);
    if(m){t.push({k:'ref',v:m[0].replace(/\$/g,'').toUpperCase()});i+=m[0].length;continue;}
    m=/^[A-Za-z_][A-Za-z0-9_.]*/.exec(rest);
    if(m){const u=m[0].toUpperCase();
      if(u==='TRUE'||u==='FALSE')t.push({k:'bool',v:u==='TRUE'});
      else t.push({k:'name',v:u});
      i+=m[0].length;continue;}
    const two=src.substr(i,2);
    if(OPS2.includes(two)){t.push({k:'op',v:two});i+=2;continue;}
    if('+-*/^%&=<>(),;'.includes(c)){t.push({k:'op',v:c});i++;continue;}
    throw new CalcError(ERR.VALUE);
  }
  t.push({k:'eof'});
  return t;
}
export function parse(src){
  const t=tokenize(src);let p=0;
  const peek=()=>t[p];
  const eat=(k,v)=>{const x=t[p];if(x.k!==k||(v!==undefined&&x.v!==v))throw new CalcError(ERR.VALUE);p++;return x;};
  const acc=(k,v)=>{const x=t[p];if(x.k===k&&(v===undefined||x.v===v)){p++;return x;}return null;};
  function cmp(){let l=cat();for(;;){const x=peek();
    if(x.k==='op'&&['=','<>','<','>','<=','>='].includes(x.v)){p++;l={t:'bin',op:x.v,a:l,b:cat()};}else break;}return l;}
  function cat(){let l=add();while(acc('op','&'))l={t:'bin',op:'&',a:l,b:add()};return l;}
  function add(){let l=mul();for(;;){const x=peek();
    if(x.k==='op'&&(x.v==='+'||x.v==='-')){p++;l={t:'bin',op:x.v,a:l,b:mul()};}else break;}return l;}
  function mul(){let l=pow();for(;;){const x=peek();
    if(x.k==='op'&&(x.v==='*'||x.v==='/')){p++;l={t:'bin',op:x.v,a:l,b:pow()};}else break;}return l;}
  function pow(){let l=un();if(acc('op','^'))l={t:'bin',op:'^',a:l,b:pow()};return l;}
  function un(){if(acc('op','-'))return{t:'un',op:'-',a:un()};if(acc('op','+'))return un();return post();}
  function post(){let l=prim();while(acc('op','%'))l={t:'pct',a:l};return l;}
  function prim(){
    const x=peek();
    if(x.k==='num'){p++;return{t:'num',v:x.v};}
    if(x.k==='str'){p++;return{t:'str',v:x.v};}
    if(x.k==='bool'){p++;return{t:'bool',v:x.v};}
    if(x.k==='sheet'){p++;const r=eat('ref');return{t:'ref',v:r.v,sheet:x.v};}
    if(x.k==='ref'){p++;return{t:'ref',v:x.v};}
    if(x.k==='name'){p++;return{t:'name',v:x.v};}
    if(x.k==='func'){p++;const args=[];
      if(!acc('op',')')){for(;;){args.push(cmp());if(acc('op',',')||acc('op',';'))continue;eat('op',')');break;}}
      return{t:'call',name:x.v,args};}
    if(acc('op','(')){const e=cmp();eat('op',')');return e;}
    throw new CalcError(ERR.VALUE);
  }
  const ast=cmp();
  if(peek().k!=='eof')throw new CalcError(ERR.VALUE);
  return ast;
}
export function refsOf(ast,out){
  out=out||[];
  if(!ast||typeof ast!=='object')return out;
  if(ast.t==='ref')out.push({sheet:ast.sheet||null,ref:ast.v});
  for(const k of ['a','b'])if(ast[k])refsOf(ast[k],out);
  if(ast.args)ast.args.forEach(x=>refsOf(x,out));
  return out;
}
export function isErr(v){return v instanceof CalcError;}
export function num(v){
  if(isErr(v))throw v;
  if(v===null||v===undefined||v==='')return 0;
  if(typeof v==='number')return v;
  if(typeof v==='boolean')return v?1:0;
  if(typeof v==='string'){const s=v.trim();if(s==='')return 0;const x=Number(s);if(!isNaN(x))return x;throw new CalcError(ERR.VALUE);}
  throw new CalcError(ERR.VALUE);
}
export function txt(v){
  if(isErr(v))throw v;
  if(v===null||v===undefined)return '';
  if(typeof v==='boolean')return v?'TRUE':'FALSE';
  if(typeof v==='number')return String(Math.round(v*1e10)/1e10);
  return String(v);
}
export function truth(v){
  if(isErr(v))throw v;
  if(typeof v==='boolean')return v;
  if(typeof v==='number')return v!==0;
  if(v===null||v===undefined||v==='')return false;
  if(typeof v==='string'){const u=v.toUpperCase();
    if(u==='TRUE')return true;if(u==='FALSE')return false;
    const x=Number(v);if(!isNaN(x))return x!==0;throw new CalcError(ERR.VALUE);}
  return false;
}
export function flat(args){
  const out=[];
  for(const a of args){
    if(Array.isArray(a)){for(const row of a)for(const c of row)out.push(c);}
    else out.push(a);}
  return out;
}
function cmpVals(a,b){
  if(isErr(a))throw a;
  if(isErr(b))throw b;
  const an=typeof a==='number',bn=typeof b==='number';
  if(an&&bn)return a<b?-1:a>b?1:0;
  const as=txt(a).toUpperCase(),bs=txt(b).toUpperCase();
  return as<bs?-1:as>bs?1:0;
}
function binop(ast,ctx){
  const a=evaluate(ast.a,ctx),b=evaluate(ast.b,ctx);
  switch(ast.op){
    case '&':return txt(a)+txt(b);
    case '=':return cmpVals(a,b)===0;
    case '<>':return cmpVals(a,b)!==0;
    case '<':return cmpVals(a,b)<0;
    case '>':return cmpVals(a,b)>0;
    case '<=':return cmpVals(a,b)<=0;
    case '>=':return cmpVals(a,b)>=0;
    case '+':return num(a)+num(b);
    case '-':return num(a)-num(b);
    case '*':return num(a)*num(b);
    case '/':{const d=num(b);if(d===0)throw new CalcError(ERR.DIV);return num(a)/d;}
    case '^':{const r=Math.pow(num(a),num(b));if(!isFinite(r)||isNaN(r))throw new CalcError(ERR.NUM);return r;}
  }
  throw new CalcError(ERR.VALUE);
}
export function evaluate(ast,ctx){
  switch(ast.t){
    case 'num':case 'str':case 'bool':return ast.v;
    case 'name':{if(ctx.names&&ast.v in ctx.names)return ctx.names[ast.v];throw new CalcError(ERR.NAME);}
    case 'ref':{
      const s=ast.sheet||ctx.sheet;
      if(ast.v.includes(':')){const p=ast.v.split(':');return ctx.range(s,p[0],p[1]);}
      return ctx.cell(s,ast.v);}
    case 'pct':return num(evaluate(ast.a,ctx))/100;
    case 'un':return -num(evaluate(ast.a,ctx));
    case 'bin':return binop(ast,ctx);
    case 'call':return callFn(ast,ctx);
  }
  throw new CalcError(ERR.VALUE);
}
const F={};
function def(n,f){F[n]=f;}
const N=a=>flat(a).filter(v=>typeof v==='number');
def('SUM',a=>N(a).reduce((x,y)=>x+y,0));
def('PRODUCT',a=>N(a).reduce((x,y)=>x*y,1));
def('AVERAGE',a=>{const v=N(a);if(!v.length)throw new CalcError(ERR.DIV);return v.reduce((x,y)=>x+y,0)/v.length;});
def('MIN',a=>{const v=N(a);return v.length?Math.min(...v):0;});
def('MAX',a=>{const v=N(a);return v.length?Math.max(...v):0;});
def('COUNT',a=>N(a).length);
def('COUNTA',a=>flat(a).filter(v=>v!==null&&v!==undefined&&v!=='').length);
def('COUNTBLANK',a=>flat(a).filter(v=>v===null||v===undefined||v==='').length);
def('IF',a=>truth(a[0])?a[1]:(a.length>2?a[2]:false));
def('IFERROR',a=>isErr(a[0])?a[1]:a[0]);
def('AND',a=>flat(a).every(truth));
def('OR',a=>flat(a).some(truth));
def('NOT',a=>!truth(a[0]));
def('ABS',a=>Math.abs(num(a[0])));
def('INT',a=>Math.floor(num(a[0])));
def('MOD',a=>{const d=num(a[1]);if(d===0)throw new CalcError(ERR.DIV);return num(a[0])-d*Math.floor(num(a[0])/d);});
def('ROUND',a=>{const p=num(a[1]||0),m=Math.pow(10,p);return Math.round(num(a[0])*m)/m;});
def('ROUNDUP',a=>{const p=num(a[1]||0),m=Math.pow(10,p),v=num(a[0]);return (v<0?-1:1)*Math.ceil(Math.abs(v)*m)/m;});
def('ROUNDDOWN',a=>{const p=num(a[1]||0),m=Math.pow(10,p),v=num(a[0]);return (v<0?-1:1)*Math.floor(Math.abs(v)*m)/m;});
def('POWER',a=>Math.pow(num(a[0]),num(a[1])));
def('SQRT',a=>{const v=num(a[0]);if(v<0)throw new CalcError(ERR.NUM);return Math.sqrt(v);});
def('EXP',a=>Math.exp(num(a[0])));
def('LN',a=>{const v=num(a[0]);if(v<=0)throw new CalcError(ERR.NUM);return Math.log(v);});
def('LOG10',a=>{const v=num(a[0]);if(v<=0)throw new CalcError(ERR.NUM);return Math.log10(v);});
def('LOG',a=>{const v=num(a[0]);if(v<=0)throw new CalcError(ERR.NUM);return a.length>1?Math.log(v)/Math.log(num(a[1])):Math.log10(v);});
def('PI',()=>Math.PI);
def('SIN',a=>Math.sin(num(a[0])));
def('COS',a=>Math.cos(num(a[0])));
def('TAN',a=>Math.tan(num(a[0])));
def('RAND',()=>Math.random());
def('RANDBETWEEN',a=>{const lo=Math.ceil(num(a[0])),hi=Math.floor(num(a[1]));return lo+Math.floor(Math.random()*(hi-lo+1));});
def('CONCAT',a=>flat(a).map(txt).join(''));
def('CONCATENATE',a=>flat(a).map(txt).join(''));
def('LEN',a=>txt(a[0]).length);
def('LEFT',a=>txt(a[0]).slice(0,a.length>1?num(a[1]):1));
def('RIGHT',a=>{const n=a.length>1?num(a[1]):1;const s=txt(a[0]);return n<=0?'':s.slice(-n);});
def('MID',a=>txt(a[0]).substr(num(a[1])-1,num(a[2])));
def('UPPER',a=>txt(a[0]).toUpperCase());
def('LOWER',a=>txt(a[0]).toLowerCase());
def('TRIM',a=>txt(a[0]).trim().replace(/\s+/g,' '));
def('PROPER',a=>txt(a[0]).replace(/\w\S*/g,s=>s[0].toUpperCase()+s.slice(1).toLowerCase()));
def('VALUE',a=>num(a[0]));
def('TEXT',a=>{const v=num(a[0]),f=txt(a[1]||'');
  const m=/^0\.(0+)$/.exec(f);if(m)return v.toFixed(m[1].length);
  if(f==='0')return String(Math.round(v));
  if(f==='0%')return Math.round(v*100)+'%';
  return txt(v);});
def('FIND',a=>{const i=txt(a[1]).indexOf(txt(a[0]));if(i<0)throw new CalcError(ERR.VALUE);return i+1;});
def('SEARCH',a=>{const i=txt(a[1]).toUpperCase().indexOf(txt(a[0]).toUpperCase());if(i<0)throw new CalcError(ERR.VALUE);return i+1;});
def('SUBSTITUTE',a=>txt(a[0]).split(txt(a[1])).join(txt(a[2])));
def('REPT',a=>txt(a[0]).repeat(Math.max(0,Math.floor(num(a[1])))));
def('ISBLANK',a=>a[0]===null||a[0]===undefined||a[0]==='');
def('ISNUMBER',a=>typeof a[0]==='number');
def('ISTEXT',a=>typeof a[0]==='string');
def('ISERROR',a=>isErr(a[0]));
def('TODAY',()=>Math.floor(Date.now()/86400000)+25569);
def('NOW',()=>Date.now()/86400000+25569);
function grid(a){return Array.isArray(a)?a:[[a]];}
function match1(v,crit){
  if(typeof crit==='string'){
    const m=/^(<=|>=|<>|<|>|=)(.*)$/.exec(crit);
    if(m){const rhs=m[2]===''?'':(isNaN(Number(m[2]))?m[2]:Number(m[2]));
      const c=cmpVals(v,rhs);
      switch(m[1]){case '<':return c<0;case '>':return c>0;case '<=':return c<=0;case '>=':return c>=0;case '=':return c===0;case '<>':return c!==0;}}
    return txt(v).toUpperCase()===crit.toUpperCase();}
  return cmpVals(v,crit)===0;
}
def('COUNTIF',a=>{let n=0;for(const v of flat([a[0]]))if(match1(v,a[1]))n++;return n;});
def('SUMIF',a=>{const src=flat([a[0]]),sum=a.length>2?flat([a[2]]):src;let t=0;
  for(let i=0;i<src.length;i++)if(match1(src[i],a[1]))t+=typeof sum[i]==='number'?sum[i]:0;return t;});
def('AVERAGEIF',a=>{const src=flat([a[0]]),avg=a.length>2?flat([a[2]]):src;let t=0,n=0;
  for(let i=0;i<src.length;i++)if(match1(src[i],a[1])){t+=typeof avg[i]==='number'?avg[i]:0;n++;}
  if(!n)throw new CalcError(ERR.DIV);return t/n;});
def('SUMPRODUCT',a=>{const gs=a.map(x=>flat([x]));const n=Math.min(...gs.map(g=>g.length));let t=0;
  for(let i=0;i<n;i++){let p=1;for(const g of gs)p*=typeof g[i]==='number'?g[i]:0;t+=p;}return t;});
def('VLOOKUP',a=>{const g=grid(a[1]),k=a[0],col=Math.floor(num(a[2]));
  if(col<1||col>g[0].length)throw new CalcError(ERR.REF);
  const exact=a.length>3?!truth(a[3]):false;
  for(const row of g)if(match1(row[0],k))return row[col-1];
  if(!exact){let best=null;for(const row of g)if(cmpVals(row[0],k)<=0)best=row;if(best)return best[col-1];}
  throw new CalcError(ERR.NA);});
def('HLOOKUP',a=>{const g=grid(a[1]),k=a[0],r=Math.floor(num(a[2]));
  if(r<1||r>g.length)throw new CalcError(ERR.REF);
  for(let c=0;c<g[0].length;c++)if(match1(g[0][c],k))return g[r-1][c];
  throw new CalcError(ERR.NA);});
def('INDEX',a=>{const g=grid(a[0]),r=Math.floor(num(a[1])),c=a.length>2?Math.floor(num(a[2])):1;
  if(r<1||r>g.length||c<1||c>g[0].length)throw new CalcError(ERR.REF);return g[r-1][c-1];});
def('MATCH',a=>{const g=flat([a[1]]),k=a[0];
  for(let i=0;i<g.length;i++)if(match1(g[i],k))return i+1;throw new CalcError(ERR.NA);});
function callFn(ast,ctx){
  const f=F[ast.name];
  if(!f)throw new CalcError(ERR.NAME);
  const lazy=ast.name==='IF'||ast.name==='IFERROR';
  const args=[];
  for(let i=0;i<ast.args.length;i++){
    if(lazy&&i>=(ast.name==='IFERROR'?0:1)){
      try{args.push(evaluate(ast.args[i],ctx));}catch(e){args.push(e instanceof CalcError?e:new CalcError(ERR.VALUE));}
    }else args.push(evaluate(ast.args[i],ctx));}
  return f(args,ctx);
}
export const FUNCTIONS=Object.keys(F).sort();
export class Workbook{
  constructor(){this.sheets=new Map();this.names={};}
  sheet(n){if(!this.sheets.has(n))this.sheets.set(n,new Map());return this.sheets.get(n);}
  set(sheet,addr,input){
    const k=String(addr).toUpperCase(),m=this.sheet(sheet);
    if(typeof input==='string'&&input.startsWith('=')){
      let ast=null,err=null;
      try{ast=parse(input.slice(1));}catch(e){err=e instanceof CalcError?e:new CalcError(ERR.VALUE);}
      m.set(k,{raw:input,ast,err});
    }else m.set(k,{raw:input,ast:null,err:null});
    return this;
  }
  raw(sheet,addr){const m=this.sheets.get(sheet);return m?m.get(String(addr).toUpperCase()):undefined;}
  value(sheet,addr,stack){
    stack=stack||new Set();
    const k=String(addr).toUpperCase(),key=sheet+'!'+k;
    const c=this.raw(sheet,k);
    if(!c)return null;
    if(!c.ast)return c.err?c.err:c.raw;
    if(stack.has(key))return new CalcError(ERR.CYCLE);
    stack.add(key);
    const ctx={sheet,names:this.names,
      cell:(s,a)=>this.value(s,a,stack),
      range:(s,a,b)=>this.range(s,a,b,stack)};
    let v;
    try{v=c.err?c.err:evaluate(c.ast,ctx);}
    catch(e){v=e instanceof CalcError?e:new CalcError(ERR.VALUE);}
    stack.delete(key);
    return v;
  }
  range(sheet,a,b,stack){
    const p=parseRef(a),q=parseRef(b),out=[];
    for(let r=Math.min(p.r,q.r);r<=Math.max(p.r,q.r);r++){
      const row=[];
      for(let c=Math.min(p.c,q.c);c<=Math.max(p.c,q.c);c++)row.push(this.value(sheet,addr(c,r),stack));
      out.push(row);}
    return out;
  }
  display(sheet,addr){const v=this.value(sheet,addr);return isErr(v)?v.code:txt(v);}
}
