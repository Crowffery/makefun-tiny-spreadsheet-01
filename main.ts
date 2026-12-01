import{mkdirSync as M,readdirSync as D,readFileSync as G,writeFileSync as W}from'node:fs';
const U=process.env,X=U.MAKEFUN_INPUT_DIR??'/input',Y=U.MAKEFUN_OUTPUT_DIR??'/output',
Q=/\s*(?:(\d+(?:\.\d+)?)|("(?:[^"]|"")*")|(\$?[A-Z]\$?[1-9]\d{0,2}(?::\$?[A-Z]\$?[1-9]\d{0,2})?)(?![A-Za-z0-9_.(])|([A-Za-z_][A-Za-z0-9_.]*)|(<>|<=|>=|[-+*/^&=<>%(),]))/y,
J=/^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*(%?)\s*$/,
E=e=>{throw{e}},F=x=>Number.isFinite(x)?x:E('#NUM!'),P=s=>[s.charCodeAt(0)-64,+s.slice(1)],
N=v=>typeof v=='number'?v:v==null?0:typeof v=='boolean'?+v:(v=J.exec(v))?v[2]?v[1]/100:+v[1]:E('#VALUE!'),
T=v=>typeof v=='string'?v:v==null?'':typeof v=='boolean'?v?'TRUE':'FALSE':v?''+ +v.toPrecision(15):'0',
B=v=>typeof v=='boolean'?v:v==null?!1:typeof v=='number'?!!v:(v=v.toUpperCase())=='TRUE'?!0:v=='FALSE'?!1:E('#VALUE!'),
I=v=>Math.trunc(N(v)),R=v=>typeof v=='number'?0:typeof v=='string'?1:2,
O=(a,b)=>{if(a==null&&b==null)return 0;a==null&&(a=typeof b=='number'?0:typeof b=='string'?'':!1);b==null&&(b=typeof a=='number'?0:typeof a=='string'?'':!1);let x=R(a),y=R(b);if(x-y)return x-y;x==1&&(a=a.toLowerCase(),b=b.toLowerCase());return a<b?-1:a>b?1:0},
A=(a,l,h)=>{if(a.length<l||a.length>h)E('#VALUE!')};
for(const id of D(X).sort()){
let C=new Map,L=[],Z,K=(c,r)=>(r<<5)|c;
for(let l of G(X+'/'+id+'/workbook.txt','utf8').split('\n')){
if(!l)continue;let t=l.indexOf('\t'),s=l.slice(0,t),v=l.slice(t+1),[c,r]=P(s),k=K(c,r);
if(v[0]=='='){let o={s,c,r,d:[],o:0,v:0,e:0,p:v.slice(1)};C.set(k,o);L.push(o)}
else C.set(k,{o:1,v:v[0]=="'"?v.slice(1):v=='TRUE'?!0:v=='FALSE'?!1:/^-?\d+(\.\d+)?$/.test(v)?+v:v})
}
let V=(c,r)=>{let x=C.get(K(c,r));if(!x)return null;if(x.o){if(x.e)throw x.e;return x.v}try{let v=x.f();x.v=v==null?0:v;x.o=1;return x.v}catch(e){e?.e&&(x.e=e,x.o=1);throw e}},
H=(q,f)=>{for(let r=q[1];r<=q[3];r++)for(let c=q[0];c<=q[2];c++)f(c,r)},
S=a=>{let o=[];for(let x of a)x.q?H(x.q,(c,r)=>{let v=V(c,r);typeof v=='number'&&o.push(v)}):o.push(N(x()));return o},
LK=(v,q,t)=>{let f=-1,i=0;for(let r=q[1];r<=q[3];r++)for(let c=q[0];c<=q[2];c++,i++){let x;try{x=V(c,r)}catch{continue}if(x==null||typeof x!=typeof v)continue;let o=O(x,v);if(!t){if(!o)return i}else if(t>0?o<=0:o>=0)f=i;else return f}return f},
DT=a=>{A(a,1,1);let n=Math.floor(N(a[0]()));return n<61||n>2958465?E('#NUM!'):new Date((n-25569)*864e5)},
LR=(a,l)=>{A(a,1,2);let s=T(a[0]()),n=a[1]?I(a[1]()):1;return n<0?E('#VALUE!'):l?s.slice(0,n):n?s.slice(-n):''},
FN={
SUM:a=>F(S(a).reduce((s,x)=>s+x,0)),
AVERAGE:a=>{let x=S(a);return x.length?F(x.reduce((s,v)=>s+v,0)/x.length):E('#DIV/0!')},
MIN:a=>{let x=S(a);return x.length?x.reduce((m,v)=>v<m?v:m):0},
MAX:a=>{let x=S(a);return x.length?x.reduce((m,v)=>v>m?v:m):0},
COUNT:a=>{let n=0;for(let x of a)x.q?H(x.q,(c,r)=>{try{typeof V(c,r)=='number'&&n++}catch{}}):(()=>{try{let v=x();typeof v=='number'||typeof v=='boolean'?n++:typeof v=='string'&&(N(v),n++)}catch{}})();return n},
IF:a=>(A(a,2,3),B(a[0]())?a[1]():a[2]?a[2]():!1),
VLOOKUP:a=>{A(a,3,4);let v=a[0]();v==null&&E('#N/A');let q=a[1].q||E('#VALUE!'),c=I(a[2]()),p=a[3]?B(a[3]()):!0;c<1&&E('#VALUE!');c>q[2]-q[0]+1&&E('#REF!');let k=LK(v,[q[0],q[1],q[0],q[3]],p?1:0);return k<0?E('#N/A'):V(q[0]+c-1,q[1]+k)},
INDEX:a=>{A(a,2,3);let q=a[0].q||E('#VALUE!'),r=I(a[1]()),c=a[2]?I(a[2]()):1;!a[2]&&q[1]==q[3]&&q[2]>q[0]&&(c=r,r=1);(r<1||c<1)&&E('#VALUE!');(r>q[3]-q[1]+1||c>q[2]-q[0]+1)&&E('#REF!');return V(q[0]+c-1,q[1]+r-1)},
MATCH:a=>{A(a,2,3);let v=a[0]();v==null&&E('#N/A');let q=a[1].q||E('#VALUE!'),t=a[2]?Math.sign(I(a[2]())):1;q[1]!=q[3]&&q[0]!=q[2]&&E('#N/A');let k=LK(v,q,t);return k<0?E('#N/A'):k+1},
CONCAT:a=>{let s='';for(let x of a)x.q?H(x.q,(c,r)=>s+=T(V(c,r))):s+=T(x());return s},
LEFT:a=>LR(a,1),RIGHT:a=>LR(a,0),LEN:a=>(A(a,1,1),T(a[0]()).length),
DATE:a=>{A(a,3,3);let y=I(a[0]()),m=I(a[1]()),d=I(a[2]()),s=(y<1900||y>9999)&&E('#NUM!')||Date.UTC(y,m-1,d)/864e5+25569;return s<61||s>2958465?E('#NUM!'):s},
YEAR:a=>DT(a).getUTCFullYear(),MONTH:a=>DT(a).getUTCMonth()+1,DAY:a=>DT(a).getUTCDate()
};
for(let f of L){
let ts=[],i=0,rs=[];Q.lastIndex=0;
for(let m;m=Q.exec(f.p);)ts.push(m[1]!=null?[0,+m[1]]:m[2]!=null?[0,m[2].slice(1,-1).replaceAll('""','"')]:m[3]!=null?[1,m[3].replaceAll('$','')]:m[4]!=null?[2,m[4].toUpperCase()]:[3,m[5]]);
let io=v=>ts[i]&&ts[i][0]==3&&ts[i][1]==v,
bn=(nx,os)=>()=>{let a=nx();for(;ts[i]&&ts[i][0]==3&&os.includes(ts[i][1]);){let o=ts[i++][1],b=nx(),l=a;a=()=>{if(o=='&')return T(l())+T(b());if('=<>'.includes(o[0])){let d=O(l(),b());return o=='='?!d:o=='<>'?!!d:o=='<'?d<0:o=='>'?d>0:o=='<='?d<=0:d>=0}let x=N(l()),y=N(b());return o=='+'?F(x+y):o=='-'?F(x-y):o=='*'?F(x*y):o=='/'?y?F(x/y):E('#DIV/0!'):!x&&!y?E('#NUM!'):!x&&y<0?E('#DIV/0!'):F(x**y)}}return a},
pr=()=>{let t=ts[i++];if(!t[0])return()=>t[1];if(t[0]==1){let p=t[1].split(':'),[c,r]=P(p[0]),[c2,r2]=p[1]?P(p[1]):[c,r],q=[Math.min(c,c2),Math.min(r,r2),Math.max(c,c2),Math.max(r,r2)],fn=p[1]?()=>E('#VALUE!'):()=>V(c,r);rs.push(q);fn.q=q;return fn}if(t[0]==2){if(io('(')){i++;let a=[];if(!io(')')){a.push(ex());for(;io(',');)i++,a.push(ex())}i++;return Object.hasOwn(FN,t[1])?()=>FN[t[1]](a):()=>E('#NAME?')}return t[1]=='TRUE'?()=>!0:t[1]=='FALSE'?()=>!1:()=>E('#NAME?')}let e=ex();i++;return e},
un=()=>{if(io('-')||io('+')){let o=ts[i++][1],a=un();return o=='+'?()=>a():()=>{let x=N(a());return x?-x:0}}return pr()},
pc=()=>{let a=un();for(;io('%');){i++;let l=a;a=()=>N(l())/100}return a},
ex=bn(bn(bn(bn(bn(pc,['^']),['*','/']),['+','-']),['&']),['=','<>','<','>','<=','>=']);
f.f=ex();
let sn=new Set;for(let q of rs)for(let g of L)g.c>=q[0]&&g.c<=q[2]&&g.r>=q[1]&&g.r<=q[3]&&!sn.has(g)&&(sn.add(g),f.d.push(g))
}
for(let u of L){let v=new Set,st=[...u.d];for(;st.length;){let w=st.pop();if(w==u){u.o=1;u.e={e:'#CIRC!'};break}v.has(w)||(v.add(w),st.push(...w.d))}}
M(Y+'/'+id,{recursive:!0});
W(Y+'/'+id+'/values.txt',L.map(f=>{let o;try{let v=V(f.c,f.r);o=typeof v=='boolean'?v?'TRUE':'FALSE':typeof v=='string'?JSON.stringify(v):''+(v||0)}catch(e){o=e.e}return f.s+'\t'+o+'\n'}).join(''))
}
