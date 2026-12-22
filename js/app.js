const $=i=>document.getElementById(i),esc=s=>String(s).replace(/[&<>"]/g,c=>'&#'+c.charCodeAt(0)+';');
const low=s=>s.toLowerCase().replace(/’/g,"'").trim();
const files={};let R=null,OV={};
function load(n){$('f'+n).onchange=async e=>{const f=e.target.files[0];if(!f)return;R=null;const o=$('o'+n);
try{const buf=await f.arrayBuffer();
if(/\.txt$/i.test(f.name)){files[n]={text:new TextDecoder().decode(buf)};R=null;OV={};o.textContent='読み込みました';applyLang();return}
const wb=/\.csv$/i.test(f.name)?XLSX.read(new TextDecoder().decode(buf),{type:'string',raw:true}):XLSX.read(buf);
files[n]={wb};o.innerHTML=`<label>シート <select id="s${n}">${wb.SheetNames.map(s=>`<option>${esc(s)}</option>`).join('')}</select></label><label><input type="checkbox" id="h${n}" checked> 1行目は見出し</label><label>語の列 <select id="c${n}"></select></label>${n==1?'<label>品詞の列(任意) <select id="p1"></select></label>':''}`;
const cols=()=>{R=null;OV={};const r=rows(n,true)[0]||[],len=Math.max(0,...rows(n,true).map(x=>x.length));const op=Array.from({length:len},(_,i)=>`<option value="${i}">${esc($('h'+n).checked&&r[i]||'列'+(i+1))}</option>`).join('');
$('c'+n).innerHTML=(n==2?'<option value="-1">すべての列</option>':'')+op;if(n==1)$('p1').innerHTML='<option value="-1">指定しない</option>'+op};
const attrs=()=>{if(n==1){$('at').innerHTML=[...$('c1').options].map(x=>`<label><input type="checkbox" value="${x.value}"> ${x.innerHTML}</label>`).join('')}};
$('s'+n).onchange=$('h'+n).onchange=()=>{cols();attrs();applyLang()};cols();if(n==1){o.insertAdjacentHTML('beforeend','<p>集計したい列(列の値ごとのカバー率)</p><div id="at"></div>');attrs()}applyLang()}catch(x){o.textContent='読み込めませんでした。ファイル形式を確認してください。'}}}
load(1);
$('f2').onchange=async e=>{R=null;OV={};delete files[2];const o=$('o2');o.innerHTML='';const list=[];
for(const f of e.target.files){const box=document.createElement('p');box.textContent=f.name+' ';o.append(box);
try{const buf=await f.arrayBuffer();
if(/\.txt$/i.test(f.name)){list.push({name:f.name,text:new TextDecoder().decode(buf)});continue}
const wb=/\.csv$/i.test(f.name)?XLSX.read(new TextDecoder().decode(buf),{type:'string',raw:true}):XLSX.read(buf);
box.insertAdjacentHTML('beforeend',`<label>シート <select>${wb.SheetNames.map(s=>`<option>${esc(s)}</option>`).join('')}</select></label><label><input type="checkbox" checked> 1行目は見出し</label><label>語の列 <select></select></label>`);
const[sh,col]=box.querySelectorAll('select'),hd=box.querySelector('input');
const grid=()=>XLSX.utils.sheet_to_json(wb.Sheets[sh.value],{header:1,defval:''});
const cols=()=>{const r=grid(),len=Math.max(0,...r.map(x=>x.length));col.innerHTML='<option value="-1">すべての列</option>'+Array.from({length:len},(_,i)=>`<option value="${i}">${esc(hd.checked&&r[0][i]||'列'+(i+1))}</option>`).join('');applyLang()};
sh.onchange=hd.onchange=cols;cols();
list.push({name:f.name,get text(){const c=+col.value;return grid().slice(hd.checked?1:0).map(r=>c<0?r.join(' '):r[c]??'').join('\n')}})
}catch(x){box.append('読み込めませんでした。このファイルは分析に含まれません。')}}
if(list.length)files[2]={list};applyLang()};
function rows(n,all){const r=XLSX.utils.sheet_to_json(files[n].wb.Sheets[$('s'+n).value],{header:1,defval:''});return all||!$('h'+n).checked?r:r.slice(1)}
const dict=o=>Object.assign(Object.create(null),o); // constructor などの語で誤動作しない表
const IRR=dict();('be:am,is,are,was,were,been,being|have:has,had,having|do:does,did,done,doing|go:goes,went,gone|say:said|make:made|take:took,taken|come:came|see:saw,seen|know:knew,known|get:got,gotten|give:gave,given|find:found|think:thought|tell:told|become:became|leave:left|feel:felt|bring:brought|begin:began,begun|keep:kept|hold:held|write:wrote,written|stand:stood|hear:heard|mean:meant|meet:met|run:ran|pay:paid|sit:sat|speak:spoke,spoken|lead:led|read:reads|grow:grew,grown|lose:lost|fall:fell,fallen|send:sent|build:built|understand:understood|draw:drew,drawn|break:broke,broken|spend:spent|buy:bought|teach:taught|catch:caught|choose:chose,chosen|eat:ate,eaten|drive:drove,driven|child:children|man:men|woman:women|person:people|foot:feet|tooth:teeth|mouse:mice|good:better,best|bad:worse,worst').split('|').forEach(x=>{const[b,f]=x.split(':');f.split(',').forEach(w=>IRR[w]=b)});
let V=new Set(),G=dict();
function base(w){if(G[w])return G[w];if(IRR[w])return IRR[w];w=w.replace(/'s$/,'');let c=[],m;
if(m=w.match(/^(.+)ies$/))c=[m[1]+'y',m[1]+'ie'];else if(m=w.match(/^(.+)ied$/))c=[m[1]+'y',m[1]+'ie'];
else if(m=w.match(/^(.+?)(ing|ed|er|est)$/)){const s=m[1];if(s.length>1){c=[s,s+'e'];if(/(.)\1$/.test(s))c.unshift(s.slice(0,-1))}
const hit=c.find(x=>V.has(x));if(hit)return hit;if(/^e[rs]/.test(m[2])||s.length<3||!/[aeiouy]/.test(s))return w;
return /([bdgmnprt])\1$/.test(s)?s.slice(0,-1):/(at|iz|us|[^aeiou]v|[^aeiou][aiou][^aeiouwxy])$/.test(s)&&s.length<6?s+'e':s}
else if(/[^siu]s$/.test(w)&&w.length>3)c=[w.slice(0,-1),...(/es$/.test(w)?[w.slice(0,-2)]:[])];
return c.find(x=>V.has(x))||c[0]||w}
function sufC(s){const m=s.match(/^(.{3,}?)(ability|ibility|ably|ibly|able|ible|ation|ition|tion|sion|ion|ment|ness|ance|ence|ity|ive|ous|ful|less|ally|al|ly|er|or|ist|ism|ize|ise|y)$/);if(!m)return[];const t=m[1];return[t,t+'e',t+'y',t.replace(/i$/,'y'),t+'t',t.replace(/(.)\1$/,'$1'),t+'le'].filter(x=>x!==s&&x.length>2)}
function family(w){if(G[w])return G[w];let s=base(w);for(let i=0;i<4;i++){let n=null;
const p=s.match(/^(un|in|im|il|ir|dis|non|re|mis)-?(.{3,})$/);if(p)n=V.has(p[2])?p[2]:sufC(p[2]).find(x=>V.has(x));
if(!n)n=sufC(s).find(x=>V.has(x));
if(!n)break;s=G[n]||base(n)}return s}
// 代名詞の格変化
const PRON=dict({me:'i',us:'we',him:'he',her:'she',them:'they',whom:'who'});
const PFAM=dict({my:'i',mine:'i',myself:'i',our:'we',ours:'we',ourselves:'we',your:'you',yours:'you',yourself:'you',yourselves:'you',his:'he',himself:'he',hers:'she',herself:'she',its:'it',itself:'it',their:'they',theirs:'they',themselves:'they',whose:'who'});
Object.assign(PRON,PFAM); // 代名詞はすべて主格にまとめる
// 語尾を削ってはいけない語
const KEEP=new Set('i you he she it we they this that these those something anything nothing everything thing during morning evening ceiling king ring sing bring spring string wing sibling pudding hundred indeed naked sacred wicked always perhaps sometimes besides towards afterwards whereas news physics mathematics economics species series yes ours yours hers theirs ourselves yourselves themselves'.split(' '));
const PL=dict({children:'child',men:'man',women:'woman',people:'person',feet:'foot',teeth:'tooth',mice:'mouse'});
function plural(w){w=w.replace(/'s$/,'');if(PL[w])return PL[w];if(KEEP.has(w)||w.length<4||!/[^siu]s$/.test(w))return w;
if(/ies$/.test(w)){const y=w.slice(0,-3)+'y';return V.has(w.slice(0,-1))&&!V.has(y)?w.slice(0,-1):y}
if(/(ss|sh|ch|x|zz)es$/.test(w))return w.slice(0,-2);
if(/oes$/.test(w))return V.has(w.slice(0,-1))?w.slice(0,-1):w.slice(0,-2);return w.slice(0,-1)}
// 語形→見出し語の表(data/wordlists.js がなければ規則だけで判定)
function table(src){const map=new Map(),heads=new Set(),verbs=new Set();for(const e of (src||'').split('|')){if(!e)continue;const[h,f]=e.split(':');heads.add(h);
for(const x of f?f.split(','):[]){if(!map.has(x))map.set(x,[]);map.get(x).push(h);if(/ing$/.test(x))verbs.add(h)}}return{map,heads,verbs}}
const FL=table(window.LISTS?.a),EL=table(window.LISTS?.e);
// 品詞ごとの活用形だけをまとめる
const DEM=dict({these:'this',those:'that'}); // 指示詞の複数形
const AUX=dict();("be:am,is,are,was,were,been,isn't,aren't,wasn't,weren't|have:haven't,hasn't,hadn't|do:don't,doesn't,didn't").split('|').forEach(x=>{const[h,f]=x.split(':');f.split(',').forEach(w=>AUX[w]=h)});
function lemmaOf(w,pos){if(G[w])return G[w];if(AUX[w])return AUX[w];if(DEM[w])return DEM[w];if(PRON[w])return PRON[w];if(KEEP.has(w))return w;
const c=EL.map.get(w);
if(pos=='Verb'){if(c)return c.find(h=>h===plural(w))||c.find(h=>EL.verbs.has(h))||c[0];if(EL.heads.has(w))return w;if(IRR[w]&&!PL[w]&&!/^(better|best|worse|worst)$/.test(w))return IRR[w];const p=plural(w);return p!==w?p:/(ing|ed)$/.test(w)?base(w):w}
if(pos=='Adjective'||pos=='Adverb'){const c=EL.map.get(w);if(c&&/(er|est)$/.test(w))return c[0];if(/^(better|best|worse|worst)$/.test(w))return IRR[w];if(/(er|est)$/.test(w)){const b=base(w);return V.has(b)?b:w}return w}
if(pos&&pos!='Noun'&&pos!='Other')return w;
if(c&&(/(s|a|i)$/.test(w)||PL[w]))return c.find(h=>!EL.verbs.has(h))||c[0];return EL.heads.has(w)?w:plural(w)}
// 品詞を区別せず活用形をまとめる(meanings → mean)
function flemmaOf(w,pos){if(G[w])return G[w];if(AUX[w])return AUX[w];if(DEM[w])return DEM[w];if(PRON[w])return PRON[w];if(KEEP.has(w))return w;
if(IRR[w])return IRR[w]; // be 動詞などの不規則形はリストより優先
if(FL.map.has(w))return FL.map.get(w)[0];if(FL.heads.has(w))return w;
if(pos=='Adjective'||pos=='Adverb'){const l=lemmaOf(w,pos);if(l!==w)return l}
const p=plural(w);if(KEEP.has(p))return p;return IRR[p]||(/(ing|ed)$/.test(p)?base(p):p)}
function expand(w){if($('con').value=='1')return[/'s$/.test(w)&&!/^(it|he|she|that|what|there|here|who|where|how|let)'s$/.test(w)?w.slice(0,-2):w];
const S=dict({"can't":['can','not'],"won't":['will','not'],"shan't":['shall','not'],"let's":['let','us']});if(S[w])return S[w];let m;
if(m=w.match(/^(.+)n't$/))return[m[1],'not'];
if(m=w.match(/^(.+)'(m|re|ve|ll|d)$/))return[m[1],{m:'am',re:'are',ve:'have',ll:'will',d:'would'}[m[2]]];
if(m=w.match(/^(.+)'s$/))return/^(it|he|she|that|what|there|here|who|where|how)$/.test(m[1])?[m[1],'is']:[m[1]];return[w]}
function tokens(text,phr){const raw=[...text.matchAll(/\d+(?:[.,]\d+)*(?:st|nd|rd|th|s)?(?![A-Za-z])|[A-Za-z]+(?:['’\-][A-Za-z]+)*/g)],out=[];
for(let i=0;i<raw.length;i++){let hit=null;for(const p of phr){if(p.every((x,j)=>raw[i+j]&&low(raw[i+j][0])==x&&(!j||/^\s+$/.test(text.slice(raw[i+j-1].index+raw[i+j-1][0].length,raw[i+j].index))))){hit=p;break}}
const a=raw[i].index;if(hit){i+=hit.length-1;out.push({w:hit.join(' '),a,b:raw[i].index+raw[i][0].length})}else for(const w of expand(low(raw[i][0])))out.push({w,a,b:a+raw[i][0].length})}return out}
function tag(text,T){let i=0;for(const s of text.match(/[^.!?\n]+[.!?\n]*/g)||[]){const end=i+s.length;const terms=window.nlp?nlp(s).json().flatMap(x=>x.terms):[];let p=0;i=end;
for(;T.k<T.length&&T[T.k].a<end;T.k++){const t=T[T.k];for(let j=p;j<p+6&&j<terms.length;j++){const x=terms[j];if(low(x.implicit||x.text)==t.w||low(x.text)==t.w){const g=x.tags;t.pn=g.some(y=>/^(ProperNoun|Person|Place|Organization)$/.test(y));t.pos=['Pronoun','Determiner','Preposition','Conjunction','Adverb','Adjective','Verb','Noun'].find(y=>g.includes(y))||'Other';if(g.includes('Gerund'))t.pos='Verb';p=j+1;break}}}}
refinePOS(T,text)}
function P(s){const m=low(s);return/^v|動/.test(m)?'Verb':/^n|名/.test(m)?'Noun':/^(adj|a$|j)|形/.test(m)?'Adjective':/^(adv|r$)|副/.test(m)?'Adverb':''}
function analyze(){if(!files[1]||!files[2])throw'コーパス1と2の両方を選んでください。';
const unit=$('unit').value;let L=[];const A=files[1].wb?[...document.querySelectorAll('#at input:checked')].map(x=>+x.value):[];
const names=A.map(c=>$('c1').options[[...$('c1').options].findIndex(o=>+o.value===c)].textContent);
if(files[1].wb){const c=+$('c1').value,p=+$('p1').value;L=rows(1).map((r,i)=>({v:A.map(c=>String(r[c]??'').trim()),w:low(String(r[c]??'')),pos:p<0?'':P(String(r[p])),rank:i+1}))}
else L=files[1].text.split(/[\r\n,;\t]+/).filter(x=>x.trim()).map((x,i)=>({w:low(x),rank:i+1}));
L=L.filter(x=>x.w);
// supplementary list: 分母に残したまま、カバー語として数える(コーパス1にある語はコーパス1を優先)
const SL='supplementary list',extra=$('sup').value.split(/[,、\n]+/).map(low).filter(Boolean);
const SUP=new Set(extra.flatMap(w=>w.includes(' ')?[w]:expand(w)));
extra.forEach(w=>L.push({w,sup:true,v:A.map(()=>SL)}));
let text='';const docs=files[2].list.map(f=>{if(text)text+='\n.\n';const a=text.length;text+=f.text;return{name:f.name,a,b:text.length}});
const phr=[...$('mw').value.split('\n'),...L.map(x=>x.w)].map(x=>low(x).split(/\s+/)).filter(x=>x.length>1).sort((a,b)=>b.length-a.length);
const ex=new Set($('ex').value.split(/[,\n]+/).map(low).filter(Boolean));
G=dict();$('grp').value.split('\n').forEach(l=>{const[h,m]=l.split(/[:：]/);if(m)[h,...m.split(/[,、]/)].forEach(x=>G[low(x)]=low(h))});
let T=tokens(text,phr);const LT=L.flatMap(x=>(x.w.includes(' ')?[x.w]:expand(x.w)).map(w=>({...x,w})));
V=new Set([...LT,...T].map(x=>x.w));
const prop=$('prop').checked;if(unit=='lemma'||unit=='flemma'||!prop){T.k=0;tag(text,T)}
T.forEach(t=>{if(OV[t.a])t.pos=OV[t.a]});
if(!$('num').checked)T=T.filter(t=>!/^\d/.test(t.w)||SUP.has(t.w));
let PN=[];if(!prop){const S=properNouns(T,text);SUP.forEach(w=>S.delete(w));PN=[...S];T=T.filter(t=>!S.has(t.w))}
T=T.filter(t=>!ex.has(t.w));
const stem=(w,pos)=>unit=='family'?(PRON[w]||PFAM[w]||DEM[w]||(KEEP.has(w)?w:family(FL.map.get(w)?.[0]||w))):unit=='lemma'?lemmaOf(w,pos):unit=='flemma'?flemmaOf(w,pos):w;
const band=rank=>{const c=$('bands').value.split('\n').map(l=>l.match(/(\d+)\s*[-~〜～–]\s*(\d+)\s*[:：]?\s*(.*)/)).filter(Boolean);
if(c.length){const m=c.find(m=>rank>=+m[1]&&rank<=+m[2]);return m?{o:+m[1],n:m[3]||m[1]+'-'+m[2]}:{o:1e9,n:'範囲外'}}
const s=+$('size').value;if(s<1)return{o:0,n:'全体'};const n=Math.ceil(rank/s);return{o:n,n:$('name').value.replace('{n}',n)}};
const list=new Map(),bands=new Map();for(const x of LT){const k=stem(x.w,x.pos),b=x.sup?{o:2e9,n:SL}:band(x.rank);if(!list.has(k))list.set(k,[]);list.get(k).push({pos:x.pos,b,v:x.v});
if(!bands.has(b.n))bands.set(b.n,{...b,keys:new Set(),hit:new Set(),tok:0,u:0})}
for(const[k,a]of list){a.sort((x,y)=>x.b.o-y.b.o);a.forEach(e=>bands.get(e.b.n).keys.add(k))}
const M=new Map();for(const t of T){if(PRON[t.w]||PFAM[t.w])t.pos='Pronoun';if(/^(this|these|that|those)$/.test(t.w)&&/^(Pronoun|Determiner)$/.test(t.pos))t.pos='Determiner';const k=stem(t.w,t.pos),key=unit=='lemma'?k+'|'+(t.pos||'Other'):k;let u=M.get(key);
if(!u){const e=list.get(k)?.find(e=>unit!='lemma'||!e.pos||e.pos==t.pos);u={key,k,label:unit=='lemma'?`${k} (${t.pos||'Other'})`:k,n:0,hits:[],forms:new Set(),band:e?.b.n||'',cov:!!e,v:e?e.v||[]:[]};M.set(key,u)}u.n++;u.forms.add(t.w);u.hits.push(t)}
const U=[...M.values()].sort((a,b)=>b.n-a.n||a.key.localeCompare(b.key));
for(const u of U)if(u.cov){const b=bands.get(u.band);b.tok+=u.n;b.u++;b.hit.add(u.k)}
const groups=names.map((name,i)=>{const m=new Map(),get=v=>{v=v||'-';if(!m.has(v))m.set(v,{v,keys:new Set(),hit:new Set(),tok:0,u:0});return m.get(v)};
for(const[k,a]of list)a.forEach(e=>get(e.v?.[i]).keys.add(k));for(const u of U)if(u.cov){const x=get(u.v[i]);x.tok+=u.n;x.u++;x.hit.add(u.k)}return{name,rows:[...m.values()]}});
docs.forEach((d,i)=>{d.N=0;d.ct=0;d.freq=new Map();d.band=dict();d.col=names.map(()=>dict())});
for(const u of U)for(const h of u.hits){const d=docs.findIndex(x=>h.a>=x.a&&h.a<x.b),x=docs[d];h.d=d;x.N++;x.freq.set(u,(x.freq.get(u)||0)+1);
if(u.cov){x.ct++;x.band[u.band]=(x.band[u.band]||0)+1;names.forEach((_,i)=>{const v=u.v[i]||'-';x.col[i][v]=(x.col[i][v]||0)+1})}}
for(const d of docs){d.U=d.freq.size;d.cu=[...d.freq.keys()].filter(u=>u.cov).length}
R={docs,names,groups,PN,unit,text,U,M,N:T.length,bands:[...bands.values()].sort((a,b)=>a.o-b.o)}}
const pc=(a,b)=>(b?100*a/b:0).toFixed(2)+'%';
function freq(){if(!R){$('freq').innerHTML='';return}const q=low($('q').value),a=R.U.filter(u=>u.label.includes(q));
$('freq').innerHTML='<tr><th>語</th><th>頻度</th><th>バンド</th></tr>'+a.slice(0,1000).map(u=>`<tr data-k="${esc(u.key)}"><td class="${u.cov?'':'no'}">${esc(u.label)}</td><td>${u.n}</td><td>${esc(u.band||'なし')}</td></tr>`).join('')+(a.length>1000?'<tr><td colspan="3">上位1000語を表示中。検索で絞り込めます。</td></tr>':'')}
function result(){const{U,N,bands,unit}=R,cov=U.filter(u=>u.cov),ct=cov.reduce((s,u)=>s+u.n,0),tk=unit=='token',a=tk?ct:cov.length,b=tk?N:U.length;let cu=0,cn=0;
const tr=bands.map(x=>{cu+=x.tok;cn+=x.u;return`<tr><td>${esc(x.n)}</td><td>${x.tok}</td><td>${pc(x.tok,N)}</td><td>${pc(cu,N)}</td><td>${x.u}</td><td>${pc(x.u,U.length)}</td><td>${pc(cn,U.length)}</td><td>${pc(x.hit.size,x.keys.size)}</td></tr>`}).join('');
$('res').innerHTML=`<section><h2>${unit=='family'?'word family':unit}単位のカヴァレッジ</h2><div class="big">${pc(a,b)}</div><div>${a} / ${b}(token基準では ${pc(ct,N)}、${ct} / ${N})</div><div class="bar" title="緑:バンド別のtokenカバー率 赤:未カバー">${bands.map(x=>`<i style="width:${N?100*x.tok/N:0}%" title="${esc(x.n)} ${pc(x.tok,N)}"></i>`).join('')}</div></section>
${fileTables()}<section><h2>バンド別(全体)</h2><div class="sc"><table><tr><th>バンド</th><th>token数</th><th>token率</th><th>累計</th><th>単位数</th><th>単位率</th><th>累計</th><th>リスト使用率</th></tr>${tr}<tr class="no"><td>未カバー</td><td>${N-ct}</td><td>${pc(N-ct,N)}</td><td></td><td>${U.length-cov.length}</td><td>${pc(U.length-cov.length,U.length)}</td><td></td><td></td></tr></table></div></section>
${R.groups.map(g=>`<section><h2>${esc(g.name)}</h2><div class="sc"><table><tr><th>値</th><th>token数</th><th>token率</th><th>単位数</th><th>単位率</th><th>リスト使用率</th></tr>${g.rows.map(x=>`<tr><td>${esc(x.v)}</td><td>${x.tok}</td><td>${pc(x.tok,N)}</td><td>${x.u}</td><td>${pc(x.u,U.length)}</td><td>${pc(x.hit.size,x.keys.size)}</td></tr>`).join('')}</table></div></section>`).join('')}${R.PN.length?`<section><h2>除外した固有名詞</h2><div>${esc(R.PN.join(', '))}</div></section>`:''}
<section><h2>語の出力(CSV)</h2><button data-x="1">カバーされた語</button> <button data-x="0">カバーされていない語</button> <button data-x="2">全語</button> <button data-x="3">ファイル別の結果</button> <span id="dm" class="mu"></span></section>`}
function summary(){const{docs,unit,U,N}=R,all={name:'全体',N,ct:U.reduce((s,u)=>s+(u.cov?u.n:0),0),U:U.length,cu:U.filter(u=>u.cov).length};
return[...docs,all].map(d=>[d.name,d.N,d.ct,pc(d.ct,d.N),d.U,d.cu,pc(d.cu,d.U),unit=='token'?pc(d.ct,d.N):pc(d.cu,d.U)])}
const HEAD=['ファイル','token数','カバーtoken数','token率','単位数','カバー単位数','単位率','カヴァレッジ'];
function matrix(title,keys,get,total){const row=(name,N,f)=>`<tr><td>${esc(name)}</td>${keys.map(k=>`<td>${pc(f(k),N)}</td>`).join('')}</tr>`;
return`<section><h2>${title}</h2><div class="sc"><table><tr><th>ファイル</th>${keys.map(k=>`<th>${esc(k)}</th>`).join('')}</tr>${R.docs.map(d=>row(d.name,d.N,k=>get(d,k)||0)).join('')}${row('全体',R.N,total)}</table></div></section>`}
function fileTables(){const{bands,groups}=R;return`<section><h2>ファイル別と全体</h2><div class="sc"><table><tr>${HEAD.map(x=>`<th>${x}</th>`).join('')}</tr>${summary().map(r=>`<tr>${r.map(x=>`<td>${esc(x)}</td>`).join('')}</tr>`).join('')}</table></div></section>`
+matrix('ファイル別のバンドtoken率',bands.map(b=>b.n),(d,k)=>d.band[k],k=>bands.find(b=>b.n==k).tok)
+groups.map((g,i)=>matrix(`ファイル別のtoken率:${esc(g.name)}`,g.rows.map(x=>x.v),(d,k)=>d.col[i][k],k=>g.rows.find(x=>x.v==k).tok)).join('')}
function tab(r){$('set').hidden=!!r;$('res').hidden=r!==true;$('chk').hidden=r!=='chk';$('t1').className=r?'':'on';$('t2').className=r===true?'on':'';$('t3').className=r==='chk'?'on':''}
// 判定の確認: どの語形がどの規則・リストでまとめられたか
function why(w,pos,unit){if(unit=='token'||unit=='type')return'表層形';if(G[w])return'手動指定';
if(unit!='family'){if(AUX[w])return'助動詞・縮約形の規則'}
if(PRON[w]||PFAM[w]||DEM[w])return'代名詞・指示詞の規則';if(KEEP.has(w))return'保護語(語尾を削らない)';
if(unit=='family'){const f=FL.map.get(w)?.[0];return(f?'flemmaリスト':IRR[w]?'不規則変化表':'語尾規則')+(family(f||w)!==(f||base(w))?' + 接辞規則':'')}
if(unit=='flemma')return IRR[w]?'不規則変化表':FL.map.has(w)?'flemmaリスト':FL.heads.has(w)?'リストの見出し語':'語尾規則';
if(EL.map.has(w))return'e_lemmaリスト';if(pos=='Noun'||!pos||pos=='Other')return'複数形規則';return IRR[w]?'不規則変化表':'語尾規則'}
function renderChk(){if(!R){$('chk').innerHTML='';return}const keep=$('chk').querySelector('#only')?.checked??true,q=low($('chk').querySelector('#cq')?.value||'');
const rows=R.U.filter(u=>(!keep||u.forms.size>1||[...u.forms][0]!==u.k)&&(u.label.includes(q)||[...u.forms].some(f=>f.includes(q)))).slice(0,1000).map(u=>{const cnt={};for(const h of u.hits)cnt[h.w]=(cnt[h.w]||0)+1;const pos=u.hits[0].pos;
return`<tr><td>${esc(u.label)}</td><td style="white-space:normal">${Object.entries(cnt).sort((a,b)=>b[1]-a[1]).map(([w,n])=>{const r=why(w,pos,R.unit);return`${esc(w)} (${n}${stemNow(w,pos)!==w?', '+esc(r):''})`}).join('<br>')}</td></tr>`}).join('');
$('chk').innerHTML=`<section><h2>判定の確認</h2><label><input type="checkbox" id="only" ${keep?'checked':''}> 見出し語に変換された語だけ表示</label> <input id="cq" placeholder="語を検索" value="${esc(q)}"><div class="sc"><table><tr><th>単位</th><th>語形(頻度, 根拠)</th></tr>${rows}</table></div></section>`;applyLang()}
const stemNow=(w,pos)=>R.unit=='family'?(PRON[w]||PFAM[w]||DEM[w]||(KEEP.has(w)?w:family(FL.map.get(w)?.[0]||w))):R.unit=='lemma'?lemmaOf(w,pos):R.unit=='flemma'?flemmaOf(w,pos):w;
$('chk').oninput=e=>{if(e.target.id=='cq')renderChk()};$('chk').onchange=e=>{if(e.target.id=='only')renderChk()};
$('t3').onclick=()=>tab('chk');
$('t1').onclick=()=>tab(false);$('t2').onclick=()=>tab(true);$('q').oninput=()=>{freq();applyLang()};
$('run').onclick=()=>{$('msg').textContent='分析中…';setTimeout(()=>{try{analyze();freq();result();renderChk();$('kw').hidden=true;tab(true);setTimeout(applyLang);$('msg').textContent=$('unit').value=='lemma'&&!window.nlp?'品詞解析を読み込めず、品詞は区別していません。':''}catch(e){$('msg').textContent=typeof e=='string'?e:'分析できませんでした:'+e.message}},30)};
$('set').addEventListener('change',()=>{if(R){R=null;freq();$('kw').hidden=true;$('res').innerHTML='<section>設定が変わりました。「分析する」をもう一度押してください。</section>'}});
$('freq').onclick=e=>{const k=e.target.closest('tr[data-k]')?.dataset.k;if(!k)return;const u=R.M.get(k),t=R.text,c=s=>esc(s.replace(/\s+/g,' '));
$('kt').textContent=`KWIC: ${u.label}(${u.n}件${u.n>500?'、先頭500件':''}) 語形:${[...u.forms].join(', ')}`;
$('kwic').innerHTML=u.hits.slice(0,500).map(h=>`<tr><td><small>${esc(R.docs[h.d].name)}</small> ${c(t.slice(Math.max(R.docs[h.d].a,h.a-50),h.a))}</td><td>${c(t.slice(h.a,h.b))}</td><td>${c(t.slice(h.b,Math.min(R.docs[h.d].b,h.b+50)))}</td>${R.unit=='lemma'?`<td><select data-a="${h.a}">${['Verb','Noun','Adjective','Adverb','Pronoun','Determiner','Preposition','Conjunction','Other'].map(p=>`<option${p==(h.pos||'Other')?' selected':''}>${p}</option>`).join('')}</select></td>`:''}</tr>`).join('');$('kw').hidden=false;applyLang();$('kw').scrollIntoView()};
$('kwic').onchange=e=>{const a=e.target.dataset.a;if(a==null)return;OV[a]=e.target.value;analyze();freq();result();renderChk();$('kw').hidden=true;applyLang()};
$('lang').onclick=()=>{LANG=LANG=='ja'?'en':'ja';applyLang()};
$('res').onclick=async e=>{const x=e.target.dataset.x;if(x==null)return;
const q=v=>{v=String(v);if(/^[=+\-@]/.test(v))v="'"+v;return'"'+v.replace(/"/g,'""')+'"'};
const table=x=='3'?[HEAD,...summary()]:[['word','frequency','covered','band','forms',...R.names,...R.docs.map(d=>d.name)],...R.U.filter(u=>x=='2'||u.cov==(x=='1')).map(u=>[u.label,u.n,u.cov?'yes':'no',u.band,[...u.forms].join(' '),...u.v,...R.docs.map(d=>d.freq.get(u)||0)])];const data='\ufeff'+table.map(r=>r.map(q).join(',')).join('\r\n');
const filename=['uncovered_words','covered_words','all_words','by_file'][x]+'.csv';
try{const d=window.claude?.use?await claude.use('downloads'):null;if(d)await d.save({filename,data});else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([data],{type:'text/csv'}));a.download=filename;a.click()}}catch(err){$('dm').textContent='保存されませんでした。'}};
function properNouns(T,text){const low_=new Set(),cap=new Map();for(const t of T){const s=text.slice(t.a,t.b);if(/^[a-z]/.test(s))low_.add(t.w);else if(/^[A-Z]/.test(s)&&t.w!='i'&&!/^i'/.test(t.w)){const mid=!/(^|[.!?\n]["”')\s]*)$/.test(text.slice(Math.max(0,t.a-6),t.a));cap.set(t.w,cap.get(t.w)||mid||t.pn)}}
return new Set([...cap].filter(([w,ok])=>ok&&!low_.has(w)).map(x=>x[0]))}
