import*as fs from'node:fs';
const I=process.env.MAKEFUN_INPUT_DIR??'/input',O=process.env.MAKEFUN_OUTPUT_DIR??'/output';
const mk=e=>({e}),D=mk('#DIV/0!'),V=mk('#VALUE!'),RF=mk('#REF!'),NM=mk('#NAME?'),NA=mk('#N/A'),NU=mk('#NUM!'),CI=mk('#CIRC!'),E=v=>v!==null&&typeof v==='object'&&typeof v.e==='string',fin=x=>Number.isFinite(x)?x:NU,W=v=>E(v)?v:Math.trunc(v),cnt=(a,lo,hi)=>a.length<lo||a.length>hi,rf=n=>n[0]>0&&n[0]<3,tn=v=>typeof v==='number',tb=v=>typeof v==='boolean',tw=v=>typeof v==='string';
const TR=/\s*(?:(\d+(?:\.\d+)?)|("(?:[^"]|"")*")|(\$?[A-Z]\$?[1-9]\d{0,2}(?::\$?[A-Z]\$?[1-9]\d{0,2})?)(?![A-Za-z0-9_.(])|([A-Za-z_][A-Za-z0-9_.]*)|(<>|<=|>=|[-+*/^&=<>%(),]))/g;
function parse(s){const ts=[...s.matchAll(TR)],ss=[],gg=[];let i=0;const op=v=>ts[i]?.[5]===v,co=x=>[x.charCodeAt(0)-64,+x.slice(1)];
function prim(){if(op('-')||op('+'))return[4,ts[i++][5],prim()];const t=ts[i++];if(t[1])return[0,+t[1]];if(t[2])return[0,t[2].slice(1,-1).replaceAll('""','"')];
if(t[3]){const[p,q]=t[3].replaceAll('$','').split(':'),a=co(p);if(q===undefined){const n=[1,a[0],a[1],a[0],a[1]];ss.push(n);return n}const b=co(q),n=[2,Math.min(a[0],b[0]),Math.min(a[1],b[1]),Math.max(a[0],b[0]),Math.max(a[1],b[1])];gg.push(n);return n}
if(t[4]){const w=t[4].toUpperCase();if(op('(')){i++;const a=[];if(!op(')')){a.push(expr(0));while(op(',')){i++;a.push(expr(0))}}i++;return[6,w,a]}return w==='TRUE'||w==='FALSE'?[0,w==='TRUE']:[3,w]}
const e=expr(0);i++;return e}
function expr(mn){let a=prim();for(;;){const o=ts[i]?.[5];if(o===undefined||o===')'||o===',')break;if(o==='%'){i++;a=[5,a];continue}const p={'^':5,'*':4,'/':4,'+':3,'-':3,'&':2}[o]??1;if(p<mn)break;i++;a=[7,o,a,expr(p+1)]}return a}
return[expr(0),ss,gg]}
const NRE=/^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*(%?)\s*$/;
function N(v){if(tn(v))return v;if(v===null)return 0;if(E(v))return v;if(tb(v))return v?1:0;const m=NRE.exec(v);return m===null?V:m[2]==='%'?+m[1]/100:+m[1]}
const S=v=>tw(v)?v:v===null?'':E(v)?v:tb(v)?(v?'TRUE':'FALSE'):''+Number(v.toPrecision(15));
function B(v){if(tb(v))return v;if(E(v))return v;if(v===null)return false;if(tn(v))return v!==0;const u=v.toUpperCase();return u==='TRUE'?true:u==='FALSE'?false:V}
const K=v=>tn(v)?0:tw(v)?1:2,df=v=>tn(v)?0:tw(v)?'':false;
function OD(a,b){if(a===null)a=b===null?0:df(b);if(b===null)b=df(a);const x=K(a),y=K(b);if(x!==y)return x<y?-1:1;if(x===1){const p=a.toLowerCase(),q=b.toLowerCase();return p<q?-1:p>q?1:0}return+a<+b?-1:+a>+b?1:0}
for(const id of fs.readdirSync(I)){const at=new Map(),forms=[],text=fs.readFileSync(`${I}/${id}/workbook.txt`,'utf8');
for(const line of text.split('\n')){if(!line)continue;const[ref,s]=line.split('\t'),x={ref,c:ref.charCodeAt(0)-64,r:+ref.slice(1),f:s[0]==='='};if(x.f){const[a,ss,gg]=parse(s.slice(1));x.a=a;x.s=ss;x.g=gg;forms.push(x)}else x.v=s[0]==="'"?s.slice(1):s==='TRUE'?true:s==='FALSE'?false:/^-?\d+(\.\d+)?$/.test(s)?+s:s;at.set(x.r*32+x.c,x)}
const depsOf=f=>{const out=[];for(const s of f.s){const g=at.get(s[2]*32+s[1]);if(g&&g.f)out.push(g)}for(const q of f.g)for(const g of forms)if(g.c>=q[1]&&g.c<=q[3]&&g.r>=q[2]&&g.r<=q[4])out.push(g);return out};
const circ=new Set();
for(const f of forms){const sn=new Set(),st=depsOf(f);while(st.length){const w=st.pop();if(w===f){circ.add(f);break}if(!sn.has(w)){sn.add(w);st.push(...depsOf(w))}}}
const val=(c,r)=>{const x=at.get(r*32+c);if(!x)return null;if(!x.f)return x.v;if(circ.has(x))return CI;x.v??=ev(x.a)??0;return x.v};
const C=n=>{const o=[];for(let r=n[2];r<=n[4];r++)for(let c=n[1];c<=n[3];c++)o.push(val(c,r));return o};
function M(as){const o=[];for(const a of as){if(rf(a))for(const v of C(a)){if(E(v))return v;if(tn(v))o.push(v)}else{const v=N(ev(a));if(E(v))return v;o.push(v)}}return o}
function P(v,l,t){let f=-1;for(let k=0;k<l.length;k++){const x=l[k];if(x===null||E(x)||K(x)!==K(v))continue;const o=OD(x,v);if(t===0&&o===0)return k;if(t===0)continue;if(t===1?o<=0:o>=0)f=k;else break}return f}
const side=(a,l)=>{if(cnt(a,1,2))return V;const t=S(ev(a[0]));if(E(t))return t;const n=a[1]?W(N(ev(a[1]))):1;if(E(n))return n;return n<0?V:l?t.slice(0,n):n===0?'':t.slice(-n)};
const part=(a,k)=>{if(cnt(a,1,1))return V;let n=N(ev(a[0]));if(E(n))return n;n=Math.floor(n);if(n<61||n>2958465)return NU;const t=new Date((n-25569)*864e5);return[t.getUTCFullYear(),t.getUTCMonth()+1,t.getUTCDate()][k]};
const agg=(a,k)=>{const x=M(a);if(E(x))return x;if(k===1&&!x.length)return D;let s=k>1?x[0]??0:0;for(const y of x)s=k===2?Math.min(s,y):k===3?Math.max(s,y):s+y;return k===1?fin(s/x.length):k===0?fin(s):s};
const F={SUM:a=>agg(a,0),AVERAGE:a=>agg(a,1),MIN:a=>agg(a,2),MAX:a=>agg(a,3),
COUNT(a){let n=0;for(const g of a){if(rf(g)){n+=C(g).filter(tn).length;continue}const v=ev(g);if(tn(v)||tb(v)||(tw(v)&&!E(N(v))))n++}return n},
IF(a){if(cnt(a,2,3))return V;const c=B(ev(a[0]));return E(c)?c:c?ev(a[1]):a[2]?ev(a[2]):false},
VLOOKUP(a){if(cnt(a,3,4))return V;const v=ev(a[0]);if(E(v))return v;if(v===null)return NA;const q=a[1];if(!rf(q))return V;const c=W(N(ev(a[2])));if(E(c))return c;const p=a[3]?B(ev(a[3])):true;if(E(p))return p;if(c<1)return V;if(c>q[3]-q[1]+1)return RF;const k=P(v,C([2,q[1],q[2],q[1],q[4]]),p?1:0);return k<0?NA:val(q[1]+c-1,q[2]+k)},
INDEX(a){if(cnt(a,2,3))return V;const q=a[0];if(!rf(q))return V;let r=W(N(ev(a[1])));if(E(r))return r;let c=1;if(a[2]){c=W(N(ev(a[2])));if(E(c))return c}else if(q[2]===q[4]&&q[3]>q[1]){c=r;r=1}if(r<1||c<1)return V;return r>q[4]-q[2]+1||c>q[3]-q[1]+1?RF:val(q[1]+c-1,q[2]+r-1)},
MATCH(a){if(cnt(a,2,3))return V;const v=ev(a[0]);if(E(v))return v;if(v===null)return NA;const q=a[1];if(!rf(q))return V;let t=1;if(a[2]){t=W(N(ev(a[2])));if(E(t))return t;t=Math.sign(t)}if(q[2]!==q[4]&&q[1]!==q[3])return NA;const k=P(v,C(q),t);return k<0?NA:k+1},
CONCAT(a){let s='';for(const g of a){for(const v of rf(g)?C(g):[ev(g)]){const t=S(v);if(E(t))return t;s+=t}}return s},
LEFT(a){return side(a,1)},RIGHT(a){return side(a,0)},LEN(a){if(cnt(a,1,1))return V;const t=S(ev(a[0]));return E(t)?t:t.length},
DATE(a){if(cnt(a,3,3))return V;const p=[];for(const g of a){const x=W(N(ev(g)));if(E(x))return x;p.push(x)}if(p[0]<1900||p[0]>9999)return NU;const s=Date.UTC(p[0],p[1]-1,p[2])/864e5+25569;return s<61||s>2958465?NU:s},
YEAR(a){return part(a,0)},MONTH(a){return part(a,1)},DAY(a){return part(a,2)}};
function ev(n){const k=n[0],a=n[1],b=n[2],c=n[3];
if(k===0)return a;if(k===1)return val(a,b);if(k<4)return k===2?V:NM;
if(k===4){if(a==='+')return ev(b);const x=N(ev(b));return E(x)?x:x===0?0:-x}
if(k===5){const x=N(ev(a));return E(x)?x:x/100}
if(k===6)return Object.hasOwn(F,a)?F[a](b):NM;
const u=ev(b),w=ev(c),o=a;
if(o==='&'){const s=S(u);if(E(s))return s;const t=S(w);return E(t)?t:s+t}
if(o[0]==='='||o[0]==='<'||o[0]==='>'){if(E(u))return u;if(E(w))return w;const z=OD(u,w);return{'=':z===0,'<>':z!==0,'<':z<0,'>':z>0,'<=':z<=0,'>=':z>=0}[o]}
const x=N(u);if(E(x))return x;const y=N(w);if(E(y))return y;
if(o==='^'){if(x===0&&(y===0||y<0))return y===0?NU:D;const p=Math.pow(x,y);return Number.isNaN(p)?NU:fin(p)}
return o==='+'?fin(x+y):o==='-'?fin(x-y):o==='*'?fin(x*y):y===0?D:fin(x/y)}
const X=v=>E(v)?v.e:tb(v)?(v?'TRUE':'FALSE'):tw(v)?JSON.stringify(v):v===null?'0':String(v);
fs.mkdirSync(`${O}/${id}`,{recursive:true});fs.writeFileSync(`${O}/${id}/values.txt`,forms.map(x=>`${x.ref}\t${X(val(x.c,x.r))}\n`).join(''))}
