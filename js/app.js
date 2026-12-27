const $=i=>document.getElementById(i),esc=s=>String(s).replace(/[&<>"]/g,c=>'&#'+c.charCodeAt(0)+';');
const low=s=>s.toLowerCase().replace(/’/g,"'").trim();
// 文字コードの判定と読み込み。UTF-8でなければWindows-1252。曲がった引用符などは半角にそろえる
// (そろえないと巨大な文字列のメモリが2倍になる。KWICの表示は半角の引用符になる。20MB超のファイルでは、Latin-1にない文字は空白にする)
const NORM=[[/[\u2018\u2019\u201B\u2032\u00B4]/g,"'"],[/[\u201C\u201D\u2033]/g,'"'],[/[\u2013\u2014\u2212]/g,' - '],[/\u2026/g,'...'],[/[\u00A0\u2009\u200A\u202F]/g,' '],[/[\u200B\uFEFF]/g,'']];
// 1文字1バイトの文字列に詰め直す(ブラウザは2バイト文字列を返すことがあり、巨大な文字列ではメモリが2倍になる)
function repack(t){const o=[];for(let i=0;i<t.length;i+=8192){const n=Math.min(8192,t.length-i),c=new Array(n);for(let k=0;k<n;k++){const x=t.charCodeAt(i+k);c[k]=x>255?32:x}o.push(String.fromCharCode.apply(null,c))}return o.join('')}
function dec(b){const u=new Uint8Array(b),CH=1<<24;
for(const enc of ['utf-8','windows-1252']){try{const td=new TextDecoder(enc,{fatal:enc=='utf-8'}),out=[];
for(let i=0;i<u.length;i+=CH){let t=td.decode(u.subarray(i,i+CH),{stream:i+CH<u.length});for(const[r,x]of NORM)t=t.replace(r,x);if(u.length>2e7)t=repack(t);out.push(t)}
return out.join('')}catch(e){if(enc!='utf-8')throw e}}}
// CSVは自前で読む(Excel用ライブラリを通さないので、巨大なファイルでも軽い)
function parseCSV(s){const rows=[],n=s.length;let row=[],i=s.charCodeAt(0)===0xFEFF?1:0;
while(i<n){let c=s.charCodeAt(i);
if(c===34){let j=i+1,b='';for(;;){const k=s.indexOf('"',j);if(k<0){b+=s.slice(j);i=n;break}b+=s.slice(j,k);if(s.charCodeAt(k+1)===34){b+='"';j=k+2}else{i=k+1;break}}row.push(b)}
else{let j=i;while(j<n){const d=s.charCodeAt(j);if(d===44||d===10||d===13)break;j++}row.push(s.slice(i,j));i=j}
const d=s.charCodeAt(i);
if(d===44){i++;if(i>=n)row.push('')}
else if(d===13||d===10){i+=d===13&&s.charCodeAt(i+1)===10?2:1;if(!(row.length==1&&row[0]===''))rows.push(row);row=[]}
else if(i>=n){rows.push(row);row=[]}}
if(row.length)rows.push(row);return rows}
const csvBook=s=>({SheetNames:['Sheet1'],Sheets:{Sheet1:{__rows:parseCSV(s)}}});
const gridOf=(wb,n)=>{const sh=wb.Sheets[n];return sh.__rows||XLSX.utils.sheet_to_json(sh,{header:1,defval:''})};
const maxLen=r=>r.reduce((m,x)=>Math.max(m,x.length),0);
const files={};let R=null,OV={};
function load(n){$('f'+n).onchange=async e=>{const f=e.target.files[0];if(!f)return;R=null;const o=$('o'+n);
try{const buf=await f.arrayBuffer();
if(/\.txt$/i.test(f.name)){files[n]={text:dec(buf)};R=null;OV={};o.textContent='読み込みました';applyLang();return}
const wb=/\.csv$/i.test(f.name)?csvBook(dec(buf)):XLSX.read(buf);
files[n]={wb};o.innerHTML=`<label>シート <select id="s${n}">${wb.SheetNames.map(s=>`<option>${esc(s)}</option>`).join('')}</select></label><label><input type="checkbox" id="h${n}" checked> 1行目は見出し</label><label>語の列 <select id="c${n}"></select></label>${n==1?'<label>品詞の列(任意) <select id="p1"></select></label>':''}`;
const cols=()=>{R=null;OV={};const r=sheetRows(n,true)[0]||[],len=maxLen(sheetRows(n,true));const op=Array.from({length:len},(_,i)=>`<option value="${i}">${esc($('h'+n).checked&&r[i]||'列'+(i+1))}</option>`).join('');
$('c'+n).innerHTML=(n==2?'<option value="-1">すべての列</option>':'')+op;if(n==1)$('p1').innerHTML='<option value="-1">指定しない</option>'+op};
const attrs=()=>{if(n==1){$('at').innerHTML=[...$('c1').options].map(x=>`<label><input type="checkbox" value="${x.value}"> ${x.innerHTML}</label>`).join('')}};
$('s'+n).onchange=$('h'+n).onchange=()=>{cols();attrs();applyLang()};cols();if(n==1){o.insertAdjacentHTML('beforeend','<p>集計したい列(列の値ごとのカバー率)</p><div id="at"></div>');attrs()}applyLang()}catch(x){o.textContent='読み込めませんでした。ファイル形式を確認してください。('+(x?.message||x)+')'}}}
load(1);
$('f2').onchange=async e=>{R=null;OV={};delete files[2];const o=$('o2');o.innerHTML='';const list=[];
for(const f of e.target.files){const box=document.createElement('p');box.textContent=f.name+' ';o.append(box);
try{const buf=await f.arrayBuffer();
if(/\.txt$/i.test(f.name)){list.push({name:f.name,text:dec(buf)});continue}
const wb=/\.csv$/i.test(f.name)?csvBook(dec(buf)):XLSX.read(buf);
box.insertAdjacentHTML('beforeend',`<label>シート <select>${wb.SheetNames.map(s=>`<option>${esc(s)}</option>`).join('')}</select></label><label><input type="checkbox" checked> 1行目は見出し</label><label>語の列 <select></select></label><label>区分の列(任意) <select></select></label>`);
const[sh,col,grp]=box.querySelectorAll('select'),hd=box.querySelector('input');
const grid=()=>gridOf(wb,sh.value);
const cols=()=>{const r=grid(),len=maxLen(r);const op=Array.from({length:len},(_,i)=>`<option value="${i}">${esc(hd.checked&&r[0]?.[i]||'列'+(i+1))}</option>`).join('');col.innerHTML='<option value=\"-1\">すべての列</option>'+op;grp.innerHTML='<option value=\"-1\">なし</option>'+op;applyLang()};
sh.onchange=hd.onchange=cols;cols();
list.push({name:f.name,parts(){const c=+col.value,g=+grp.value,rs=grid().slice(hd.checked?1:0),cell=r=>c<0?r.join(' '):r[c]??'';
if(g<0)return[{name:f.name,rows:rs.map(cell)}];
const m=new Map();for(const r of rs){const v=String(r[g]??'').trim()||'(空)';if(!m.has(v))m.set(v,[]);m.get(v).push(cell(r))}
return[...m].map(([v,a])=>({name:`${f.name} [${v}]`,rows:a}))}})
}catch(x){box.append('読み込めませんでした。このファイルは分析に含まれません。('+(x?.message||x)+')')}}
if(list.length)files[2]={list};applyLang()};
function sheetRows(n,all){const r=gridOf(files[n].wb,$('s'+n).value);return all||!$('h'+n).checked?r:r.slice(1)}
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
const DEM=dict({these:'this',those:'that',an:'a'}); // 指示詞の複数形
const AUX=dict();("be:am,is,are,was,were,been,isn't,aren't,wasn't,weren't|have:haven't,hasn't,hadn't|do:don't,doesn't,didn't|can:can't,cannot|could:couldn't|will:won't|would:wouldn't|shall:shan't|should:shouldn't|must:mustn't|might:mightn't|need:needn't").split('|').forEach(x=>{const[h,f]=x.split(':');f.split(',').forEach(w=>AUX[w]=h)});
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
let REPL=Object.create(null); // 語の置き換え(gonna → going to など)
function expand(w){if(REPL[w])return REPL[w];if($('con').value=='1')return[/'s$/.test(w)&&!/^(it|he|she|that|what|there|here|who|where|how|let)'s$/.test(w)?w.slice(0,-2):w];
const S=dict({"can't":['can','not'],"won't":['will','not'],"shan't":['shall','not'],"let's":['let','us']});if(S[w])return S[w];let m;
if(m=w.match(/^(.+)n't$/))return[m[1],'not'];
if(m=w.match(/^(.+)'(m|re|ve|ll|d)$/))return[m[1],{m:'am',re:'are',ve:'have',ll:'will',d:'would'}[m[2]]];
if(m=w.match(/^(.+)'s$/))return/^(it|he|she|that|what|there|here|who|where|how)$/.test(m[1])?[m[1],'is']:[m[1]];return[w]}
const TOK=/\d+(?:[.,]\d+)*(?:st|nd|rd|th|s)?(?![A-Za-z\u00C0-\u00D6\u00D8-\u00F6\u00F8-\u00FF])|[A-Za-z\u00C0-\u00D6\u00D8-\u00F6\u00F8-\u00FF]+(?:['’\-][A-Za-z\u00C0-\u00D6\u00D8-\u00F6\u00F8-\u00FF]+)*/g; // アクセント付きのラテン文字(é, ï など)も語に含める
// 全文を配列に溜めず、1語ずつ cb(語, 開始位置, 終了位置) に渡す(大きな文書向け)
function scan(text,phr,cb,EC=new Map()){const re=new RegExp(TOK.source,'g'),first=new Set(phr.map(p=>p[0]));let m;
while(m=re.exec(text)){const a=m.index,raw=m[0];
if(first.size){const w0=low(raw);if(first.has(w0)){let hit=null;
for(const p of phr){if(p[0]!==w0)continue;const r2=new RegExp(TOK.source,'g');r2.lastIndex=a+raw.length;let end=a+raw.length,ok=true;
for(let j=1;j<p.length&&ok;j++){const n=r2.exec(text);ok=n&&low(n[0])==p[j]&&/^\s+$/.test(text.slice(end,n.index));if(ok)end=n.index+n[0].length}
if(ok){hit={p,end};break}}
if(hit){cb(hit.p.join(' '),a,hit.end);re.lastIndex=hit.end;continue}}}
let ws=EC.get(raw);if(!ws){ws=expand(low(raw));EC.set(raw,ws)}
for(const w of ws)cb(w,a,a+raw.length)}}
function tag(text,T){let i=0;for(const s of text.match(/[^.!?\n]+[.!?\n]*/g)||[]){const end=i+s.length;const terms=window.nlp?nlp(s).json().flatMap(x=>x.terms):[];let p=0;i=end;
for(;T.k<T.length&&T[T.k].a<end;T.k++){const t=T[T.k];for(let j=p;j<p+6&&j<terms.length;j++){const x=terms[j];if(low(x.implicit||x.text)==t.w||low(x.text)==t.w){const g=x.tags;t.pn=g.some(y=>/^(ProperNoun|Person|Place|Organization)$/.test(y));t.pos=['Pronoun','Determiner','Preposition','Conjunction','Adverb','Adjective','Verb','Noun'].find(y=>g.includes(y))||'Other';if(g.includes('Gerund'))t.pos='Verb';p=j+1;break}}}}
refinePOS(T,text)}
function P(s){const m=low(s);return/^v|動/.test(m)?'Verb':/^n|名/.test(m)?'Noun':/^(adj|a$|j)|形/.test(m)?'Adjective':/^(adv|r$)|副/.test(m)?'Adverb':''}
function analyze(){if(!files[1]||!files[2])throw'コーパス1と2の両方を選んでください。';
const unit=$('unit').value;let L=[];const A=files[1].wb?[...document.querySelectorAll('#at input:checked')].map(x=>+x.value):[];
const names=A.map(c=>$('c1').options[[...$('c1').options].findIndex(o=>+o.value===c)].textContent);
if(files[1].wb){const c=+$('c1').value,p=+$('p1').value;L=sheetRows(1).map((r,i)=>({v:A.map(c=>String(r[c]??'').trim()),w:low(String(r[c]??'')),pos:p<0?'':P(String(r[p])),rank:i+1}))}
else L=files[1].text.split(/[\r\n,;\t]+/).filter(x=>x.trim()).map((x,i)=>({w:low(x),rank:i+1}));
L=L.filter(x=>x.w);
// supplementary list: 分母に残したまま、カバー語として数える(コーパス1にある語はコーパス1を優先)
const SL='supplementary list',extra=$('sup').value.split(/[,、\n]+/).map(low).filter(Boolean);
const SUP=new Set(extra.flatMap(w=>w.includes(' ')?[w]:expand(w)));
extra.forEach(w=>L.push({w,sup:true,v:A.map(()=>SL)}));
const parts=files[2].list.flatMap(f=>f.parts?f.parts():[{name:f.name,rows:[f.text]}]);
// 全文を連結せず、行(CSVの1セル)ごとに保持する。位置は連結した場合と同じ通し番号で表す
const rows=[],starts=[];let end0=0;const docs=parts.map(f=>{const a=end0;for(const r of f.rows){starts.push(end0);rows.push(r);end0+=r.length+1}return{name:f.name,a,b:end0,nr:f.rows.length}});
const text=end0<=4e6?rows.join('\n'):null;
const phr=[...$('mw').value.split('\n'),...L.map(x=>x.w)].map(x=>low(x).split(/\s+/)).filter(x=>x.length>1).sort((a,b)=>b.length-a.length);
const ex=new Set($('ex').value.split(/[,\n]+/).map(low).filter(Boolean));
REPL=dict();for(const l of $('repl').value.split('\n')){const[x,y]=l.split(/[=＝→]/);if(y&&x.trim()&&y.trim())REPL[low(x)]=low(y).split(/\s+/).filter(Boolean)}
G=dict();$('grp').value.split('\n').forEach(l=>{const[h,m]=l.split(/[:：]/);if(m)[h,...m.split(/[,、]/)].forEach(x=>G[low(x)]=low(h))});
const LT=L.flatMap(x=>(x.w.includes(' ')?[x.w]:expand(x.w)).map(w=>({...x,w})));
const prop=$('prop').checked,numOK=$('num').checked,needTag=(unit=='lemma'||unit=='flemma'||!prop)&&!!window.nlp&&!!text,tagged=needTag&&(unit=='lemma'||unit=='flemma');
// 語形(+品詞)ごとに頻度を集計。KWIC用に出現位置は先頭100件だけ保持する
const eachDoc=(r,fn)=>{if(nd===1)fn(r.tot,0);else for(let k=0;k<r.dj.length;k++)fn(r.dc[k],r.dj[k])},OLIM=end0<=5e6?1e9:200,REC=new Map(),FLG=new Map(),nd=docs.length; // 小さな文書は全出現位置を保持
let di=0;
const add=(t,src,base)=>{const w=t.w;if(ex.has(w)||(!numOK&&/^\d/.test(w)&&!SUP.has(w)))return;
if(OV[base+t.a])t.pos=OV[base+t.a];if(PRON[w]||PFAM[w])t.pos='Pronoun';if(/^(this|these|that|those)$/.test(w)&&/^(Pronoun|Determiner)$/.test(t.pos))t.pos='Determiner';
const c=src.charCodeAt(t.a);let f=FLG.get(w)||0;
if((c>96&&c<123)||(c>222&&c!=247))f|=1;else if(((c>64&&c<91)||(c>191&&c<223&&c!=215))&&w!='i'&&!/^i'/.test(w)&&(t.pn||!/(^|[.!?\n]["”')\s]*)$/.test(src.slice(Math.max(0,t.a-6),t.a))))f|=2;FLG.set(w,f);
while(di<nd-1&&base+t.a>=docs[di].b)di++;
const key=w+'|'+(t.pos||'');let r=REC.get(key);if(!r){r={w,pos:t.pos||'',tot:0,dj:[],dc:[],o:[]};REC.set(key,r)}
r.tot++;if(nd>1){const q=r.dj.length;if(q&&r.dj[q-1]===di)r.dc[q-1]++;else{r.dj.push(di);r.dc.push(1)}}if(r.o.length<OLIM*2)r.o.push(base+t.a,base+t.b)};
if(needTag){const T=[];scan(text,phr,(w,a,b)=>T.push({w,a,b}));T.k=0;tag(text,T);T.forEach(t=>add(t,text,0))}
else{const EC=new Map();for(let i=0;i<rows.length;i++){const r=rows[i],base=starts[i];scan(r,phr,(w,a,b)=>add({w,a,b,pos:''},r,base),EC)}}
V=new Set([...LT.map(x=>x.w),...[...REC.values()].map(r=>r.w)]);
let PN=[],RECS=[...REC.values()];
if(!prop){const S=new Set([...FLG].filter(([w,f])=>(f&2)&&!(f&1)).map(x=>x[0]));SUP.forEach(w=>S.delete(w));PN=[...S];RECS=RECS.filter(r=>!S.has(r.w))}
const N=RECS.reduce((s,r)=>s+r.tot,0);
const stem=(w,pos)=>unit=='family'?(PRON[w]||PFAM[w]||DEM[w]||(KEEP.has(w)?w:family(FL.map.get(w)?.[0]||w))):unit=='lemma'?lemmaOf(w,pos):unit=='flemma'?flemmaOf(w,pos):w;
const band=rank=>{const c=$('bands').value.split('\n').map(l=>l.match(/(\d+)\s*[-~〜～–]\s*(\d+)\s*[:：]?\s*(.*)/)).filter(Boolean);
if(c.length){const m=c.find(m=>rank>=+m[1]&&rank<=+m[2]);return m?{o:+m[1],n:m[3]||m[1]+'-'+m[2]}:{o:1e9,n:'範囲外'}}
const s=+$('size').value;if(s<1)return{o:0,n:'全体'};const n=Math.ceil(rank/s);return{o:n,n:$('name').value.replace('{n}',n)}};
const list=new Map(),bands=new Map();for(const x of LT){const k=stem(x.w,x.pos),b=x.sup?{o:2e9,n:SL}:band(x.rank);if(!list.has(k))list.set(k,[]);list.get(k).push({pos:x.pos,b,v:x.v});
if(!bands.has(b.n))bands.set(b.n,{...b,keys:new Set(),hit:new Set(),tok:0,u:0})}
for(const[k,a]of list){a.sort((x,y)=>x.b.o-y.b.o);a.forEach(e=>bands.get(e.b.n).keys.add(k))}
const M=new Map();for(const r of RECS){const k=stem(r.w,r.pos),key=unit=='lemma'?k+'|'+(r.pos||'Other'):k;let u=M.get(key);
if(!u){const e=list.get(k)?.find(e=>unit!='lemma'||!e.pos||e.pos==r.pos);u={key,k,label:unit=='lemma'?`${k} (${r.pos||'Other'})`:k,n:0,recs:[],forms:new Set(),band:e?.b.n||'',cov:!!e,v:e?e.v||[]:[]};M.set(key,u)}u.n+=r.tot;u.forms.add(r.w);u.recs.push(r)}
const U=[...M.values()].sort((a,b)=>b.n-a.n||a.key.localeCompare(b.key));
for(const u of U)if(u.cov){const b=bands.get(u.band);b.tok+=u.n;b.u++;b.hit.add(u.k)}
const groups=names.map((name,i)=>{const m=new Map(),get=v=>{v=v||'-';if(!m.has(v))m.set(v,{v,keys:new Set(),hit:new Set(),tok:0,u:0});return m.get(v)};
for(const[k,a]of list)a.forEach(e=>get(e.v?.[i]).keys.add(k));for(const u of U)if(u.cov){const x=get(u.v[i]);x.tok+=u.n;x.u++;x.hit.add(u.k)}return{name,rows:[...m.values()]}});
// 文書ごとの集計。文書が多いとき(200超)は、語ごとの文書別頻度の表は作らない(メモリ節約)
const wideDocs=nd<=200;docs.forEach(d=>{d.N=0;d.ct=0;d.U=0;d.cu=0;d.freq=new Map();d.band=dict();d.col=names.map(()=>dict())});
for(const u of U){const tmp=new Map();for(const r of u.recs)eachDoc(r,(c,i)=>tmp.set(i,(tmp.get(i)||0)+c));
for(const[i,c]of tmp){const x=docs[i];x.N+=c;x.U++;if(wideDocs)x.freq.set(u,c);
if(u.cov){x.cu++;x.ct+=c;x.band[u.band]=(x.band[u.band]||0)+c;names.forEach((_,j)=>{const v=u.v[j]||'-';x.col[j][v]=(x.col[j][v]||0)+c})}}}
SEQ=null;R={ctx:{list,stem,ex,numOK,phr,SUP,PN:new Set(PN)},docs,rows,starts,names,groups,PN,unit,U,M,N,tagged,big:OLIM<1e9,bands:[...bands.values()].sort((a,b)=>a.o-b.o)}}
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
return`<section><h2>${title}</h2><div class="sc"><table><tr><th>ファイル</th>${keys.map(k=>`<th>${esc(k)}</th>`).join('')}</tr>${R.docs.slice(0,300).map(d=>row(d.name,d.N,k=>get(d,k)||0)).join('')}${row('全体',R.N,total)}</table></div></section>`}
function fileTables(){const{bands,groups}=R;return`<section><h2>ファイル別と全体</h2>${R.docs.length>300?'<div class="mu">ファイルが多いため、表示は先頭300件と全体です。全件は「ファイル別の結果」のCSVで出力できます。</div>':''}<div class="sc"><table><tr>${HEAD.map(x=>`<th>${x}</th>`).join('')}</tr>${(()=>{const sm=summary();return sm.length>301?[...sm.slice(0,300),sm[sm.length-1]]:sm})().map(r=>`<tr>${r.map(x=>`<td>${esc(x)}</td>`).join('')}</tr>`).join('')}</table></div></section>`
+matrix('ファイル別のバンドtoken率',bands.map(b=>b.n),(d,k)=>d.band[k],k=>bands.find(b=>b.n==k).tok)
+groups.map((g,i)=>matrix(`ファイル別のtoken率:${esc(g.name)}`,g.rows.map(x=>x.v),(d,k)=>d.col[i][k],k=>g.rows.find(x=>x.v==k).tok)).join('')}
function tab(r){$('set').hidden=!!r;$('res').hidden=r!==true;$('chk').hidden=r!=='chk';$('colp').hidden=r!=='col';$('csp').hidden=r!=='cs';$('t1').className=r?'':'on';$('t2').className=r===true?'on':'';$('t3').className=r==='chk'?'on':'';$('t4').className=r==='col'?'on':'';$('t5').className=r==='cs'?'on':''}
// 判定の確認: どの語形がどの規則・リストでまとめられたか
function why(w,pos,unit){if(unit=='token'||unit=='type')return'表層形';if(G[w])return'手動指定';
if(unit!='family'){if(AUX[w])return'助動詞・縮約形の規則'}
if(PRON[w]||PFAM[w]||DEM[w])return'代名詞・指示詞の規則';if(KEEP.has(w))return'保護語(語尾を削らない)';
if(unit=='family'){const f=FL.map.get(w)?.[0];return(f?'flemmaリスト':IRR[w]?'不規則変化表':'語尾規則')+(family(f||w)!==(f||base(w))?' + 接辞規則':'')}
if(unit=='flemma')return IRR[w]?'不規則変化表':FL.map.has(w)?'flemmaリスト':FL.heads.has(w)?'リストの見出し語':'語尾規則';
if(EL.map.has(w))return'e_lemmaリスト';if(pos=='Noun'||!pos||pos=='Other')return'複数形規則';return IRR[w]?'不規則変化表':'語尾規則'}
function renderChk(){if(!R){$('chk').innerHTML='';return}const keep=$('chk').querySelector('#only')?.checked??true,q=low($('chk').querySelector('#cq')?.value||'');
const rows=R.U.filter(u=>(!keep||u.forms.size>1||[...u.forms][0]!==u.k)&&(u.label.includes(q)||[...u.forms].some(f=>f.includes(q)))).slice(0,1000).map(u=>{const cnt=dict();for(const r of u.recs)cnt[r.w]=(cnt[r.w]||0)+r.tot;const pos=u.recs[0].pos;
return`<tr><td>${esc(u.label)}</td><td style="white-space:normal">${Object.entries(cnt).sort((a,b)=>b[1]-a[1]).map(([w,n])=>{const r=why(w,pos,R.unit);return`${esc(w)} (${n}${stemNow(w,pos)!==w?', '+esc(r):''})`}).join('<br>')}</td></tr>`}).join('');
$('chk').innerHTML=`<section><h2>判定の確認</h2><label><input type="checkbox" id="only" ${keep?'checked':''}> 見出し語に変換された語だけ表示</label> <input id="cq" placeholder="語を検索" value="${esc(q)}"><div class="sc"><table><tr><th>単位</th><th>語形(頻度, 根拠)</th></tr>${rows}</table></div></section>`;applyLang()}
const stemNow=(w,pos)=>R.unit=='family'?(PRON[w]||PFAM[w]||DEM[w]||(KEEP.has(w)?w:family(FL.map.get(w)?.[0]||w))):R.unit=='lemma'?lemmaOf(w,pos):R.unit=='flemma'?flemmaOf(w,pos):w;
$('chk').oninput=e=>{if(e.target.id=='cq')renderChk()};$('chk').onchange=e=>{if(e.target.id=='only')renderChk()};
$('t3').onclick=()=>tab('chk');
$('t1').onclick=()=>tab(false);$('t2').onclick=()=>tab(true);$('q').oninput=()=>{freq();applyLang()};
$('run').onclick=()=>{$('msg').textContent='分析中…(大きなファイルは1分ほどかかります)';setTimeout(()=>{try{analyze();freq();result();renderChk();$('kw').hidden=true;tab(true);setTimeout(applyLang);$('msg').textContent=R.unit=='lemma'&&!R.tagged?'品詞判定を省略したため、lemmaは簡易判定です(大きな文書では省略します)。':''}catch(e){$('msg').textContent=typeof e=='string'?e:'分析できませんでした:'+e.message}},30)};
$('set').addEventListener('change',()=>{if(R){R=null;freq();$('kw').hidden=true;$('res').innerHTML='<section>設定が変わりました。「分析する」をもう一度押してください。</section>'}});
$('freq').onclick=e=>{const k=e.target.closest('tr[data-k]')?.dataset.k;if(!k)return;const u=R.M.get(k),c=s=>esc(s.replace(/\s+/g,' ')),rowOf=a=>{let lo=0,hi=R.starts.length-1;while(lo<hi){const m=(lo+hi+1)>>1;if(R.starts[m]<=a)lo=m;else hi=m-1}return lo};
$('kt').textContent=`KWIC: ${u.label}(${u.n}件${u.n>500?'、先頭500件を表示':''}${R.big?'(大きな文書のため語形ごとに先頭200件から)':''}) 語形:${[...u.forms].join(', ')}`;
$('kwic').innerHTML=u.recs.flatMap(r=>{const o=[];for(let i=0;i<r.o.length;i+=2)o.push({a:r.o[i],b:r.o[i+1],pos:r.pos});return o}).sort((x,y)=>x.a-y.a).slice(0,500).map(h=>{h.d=R.docs.findIndex(x=>h.a>=x.a&&h.a<x.b);const ri=rowOf(h.a),rs=R.rows[ri],la=h.a-R.starts[ri],lb=h.b-R.starts[ri];return`<tr><td><small>${esc(R.docs[h.d].name)}</small> ${c(rs.slice(Math.max(0,la-50),la))}</td><td>${c(rs.slice(la,lb))}</td><td>${c(rs.slice(lb,lb+50))}</td>${R.tagged?`<td><select data-a="${h.a}">${['Verb','Noun','Adjective','Adverb','Pronoun','Determiner','Preposition','Conjunction','Other'].map(p=>`<option${p==(h.pos||'Other')?' selected':''}>${p}</option>`).join('')}</select></td>`:''}</tr>`}).join('');$('kw').hidden=false;applyLang();$('kw').scrollIntoView()};
$('kwic').onchange=e=>{const a=e.target.dataset.a;if(a==null)return;OV[a]=e.target.value;analyze();freq();result();renderChk();$('kw').hidden=true;applyLang()};
$('lang').onclick=()=>{LANG=LANG=='ja'?'en':'ja';applyLang()};
$('res').onclick=async e=>{const x=e.target.dataset.x;if(x==null)return;
const q=v=>{v=String(v);if(/^[=+\-@]/.test(v))v="'"+v;return'"'+v.replace(/"/g,'""')+'"'};
const wide=R.docs.length<=200,table=x=='3'?[HEAD,...summary()]:[['word','frequency','covered','band','forms',...R.names,...(wide?R.docs.map(d=>d.name):[])],...R.U.filter(u=>x=='2'||u.cov==(x=='1')).map(u=>[u.label,u.n,u.cov?'yes':'no',u.band,[...u.forms].join(' '),...u.v,...(wide?R.docs.map(d=>d.freq.get(u)||0):[])])];const data='\ufeff'+table.map(r=>r.map(q).join(',')).join('\r\n');
const filename=['uncovered_words','covered_words','all_words','by_file'][x]+'.csv';
try{const d=window.claude?.use?await claude.use('downloads'):null;if(d)await d.save({filename,data});else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([data],{type:'text/csv'}));a.download=filename;a.click()}}catch(err){$('dm').textContent='保存されませんでした。'}};
function properNouns(T,text){const low_=new Set(),cap=new Map();for(const t of T){const s=text.slice(t.a,t.b);if(/^[a-z]/.test(s))low_.add(t.w);else if(/^[A-Z]/.test(s)&&t.w!='i'&&!/^i'/.test(t.w)){const mid=!/(^|[.!?\n]["”')\s]*)$/.test(text.slice(Math.max(0,t.a-6),t.a));cap.set(t.w,cap.get(t.w)||mid||t.pn)}}
return new Set([...cap].filter(([w,ok])=>ok&&!low_.has(w)).map(x=>x[0]))}

// 共起語分析: ノード語と共起語の「組」ごとに、論文(中山)と同じ logDice と ΔP を計算する
// logDice = 14 + log2(2×共起頻度 / (ノード語の頻度 + 共起語の頻度))
// ΔP(2|1) = a/(a+b) − c/(c+d)  (a:共起 b:ノード語だけ c:共起語だけ d:どちらもない。範囲の語数で近似)
// 語のID列(行の前に -1)。共起語の2つの分析で共有し、分析をやり直すまで保持する
let SEQ=null;
function seq(){if(SEQ&&SEQ.R===R)return SEQ;const C=R.ctx,nd=R.docs.length;
const sc=new Map(),sk=w=>{let k=sc.get(w);if(k===undefined){k=C.stem(w,'');sc.set(w,k)}return k};
const vid=new Map(),keys=[];let ids=new Int32Array(1<<20),n=0;const push=x=>{if(n===ids.length){const g=new Int32Array(n*2);g.set(ids);ids=g}ids[n++]=x};
const EC=new Map();for(const row of R.rows){push(-1);scan(row,C.phr,w=>{if(C.ex.has(w)||C.PN.has(w)||(!C.numOK&&/^\d/.test(w)&&!C.SUP.has(w)))return;const k=sk(w);let i=vid.get(k);if(i===undefined){i=keys.length;vid.set(k,i);keys.push(k)}push(i)},EC)}
const V=keys.length,fk=new Int32Array(V),rowDoc=new Int32Array(R.rows.length),docTok=new Array(nd).fill(0);
{let r=0;R.docs.forEach((d,i)=>{for(let q=0;q<d.nr;q++)rowDoc[r++]=i})}
let N=0;{let row=-1;for(let i=0;i<n;i++){const x=ids[i];if(x<0){row++;continue}fk[x]++;N++;docTok[rowDoc[row]]++}}
return SEQ={R,sk,vid,keys,ids,n,fk,rowDoc,docTok,N,V}}
let CR=null;
function collocate(){if(!R)throw'先に分析タブで「分析する」を実行してください。';const C=R.ctx,all=$('call').checked,
nodes=$('cnode').value.split(/[,、\n]+/).map(low).filter(Boolean),Lw=+$('cl').value,Rw=+$('cr').value,S=Lw+Rw,
min=Math.max(1,+$('cmin').value||1),min10=+$('cmin10').value||0,minLD=+$('cld').value,dirOnly=$('cdir').checked,nd=R.docs.length;
if(!nodes.length&&!all)throw'ノード語を入力するか、「コーパス1の全語をノード語にする」を選んでください。';
// 1. 全文を語のID列にする(行の前に -1 を置いて、範囲が行をまたがないようにする)
const {sk,vid,keys,ids,n,fk,rowDoc,docTok,N,V}=seq(),dist=nd>1&&nd<=64;
const nodeIds=[...new Set((all?[...C.list.keys()]:nodes.map(sk)).filter(k=>vid.has(k)).map(k=>vid.get(k)))],missing=all?[]:nodes.filter(w=>!vid.has(sk(w)));
// 2. ノード語を数語ずつまとめて走査し、共起語を数える
const rows=[],lg=x=>x>0&&Number.isFinite(x)?x:0,ll=(x,e)=>x>0&&e>0?x*Math.log(x/e):0,slotOf=new Int32Array(V).fill(-1);let capped=false,nodeF=0;
for(let s0=0;s0<nodeIds.length&&!capped;){const batch=[];let cost=0;while(s0<nodeIds.length&&(batch.length<1||cost<1.5e6)){const id=nodeIds[s0++];batch.push(id);cost+=Math.min(fk[id]*S,V)}
const P=batch.map((id,i)=>{slotOf[id]=i;return{id,m:new Map(),O:[],R:[],L:[],K:[],D:[]}});
for(let i=0,row=-1;i<n;i++){const id=ids[i];if(id<0){row++;continue}const sl=slotOf[id];if(sl<0)continue;const p=P[sl],doc=rowDoc[row];
const hit=c=>{let x=p.m.get(c);if(x===undefined){x=p.O.length;p.m.set(c,x);p.O.push(0);p.R.push(0);p.L.push(-1);p.K.push(c);if(dist)for(let q=0;q<nd;q++)p.D.push(0)}p.O[x]++;if(p.L[x]!==row){p.L[x]=row;p.R[x]++}if(dist)p.D[x*nd+doc]++};
for(let j=i-1,e=Math.max(0,i-Lw);j>=e&&ids[j]>=0;j--)hit(ids[j]);for(let j=i+1,e=Math.min(n-1,i+Rw);j<=e&&ids[j]>=0;j++)hit(ids[j])}
for(const p of P){slotOf[p.id]=-1;const fn=fk[p.id];nodeF+=fn;
for(let x=0;x<p.K.length;x++){const O=p.O[x],c=p.K[x],fc=fk[c];if(O<min||O/N*1e7<min10)continue;
const ld=14+Math.log2(2*O/(fn+fc));if(ld<minLD)continue;
const a=O,b=Math.max(0,fn*S-O),cc=Math.max(0,fc-O),d=Math.max(0,N-a-b-cc),t=a+b+cc+d,r1=a+b,r2=cc+d,c1=a+cc,c2=b+d,
dp12=a/(a+b)-cc/(cc+d),dp21=a/(a+cc)-b/(b+d);if(dirOnly&&dp12<dp21)continue;
const E=fn*S*fc/N;let rf=0,dpv=NaN,dpn=NaN;
if(dist){let sum=0,mv=1;for(let q=0;q<nd;q++){const dq=p.D[x*nd+q];if(dq>0)rf++;const v=docTok[q]/N;mv=Math.min(mv,v);sum+=Math.abs(dq/O-v)}dpv=sum/2;dpn=mv<1?dpv/(1-mv):NaN}else rf=nd>1?NaN:1;
const ent=C.list.get(keys[c])?.[0];
rows.push({n:keys[p.id],k:keys[c],O,fn,fc,ld,mi:Math.log2(O/E),t:(O-E)/Math.sqrt(O),ll:2*(ll(a,r1*c1/t)+ll(b,r1*c2/t)+ll(cc,r2*c1/t)+ll(d,r2*c2/t)),dp12,dp21,rf,dpv,dpn,rr:p.R[x],cov:!!ent,band:ent?.b.n||''})}}
if(rows.length>3e5)capped=true}
CR={rows,nodeF,N,Lw,Rw,nodes:nodeIds.length,missing,capped,nd};renderCol()}
function renderCol(){if(!CR)return;const{rows,N}=CR,key=$('csort').value,ord=[...rows].sort((a,b)=>(key=='dpv'?a[key]-b[key]:b[key]-a[key])||0),pc2=pc;
const tokAll=rows.reduce((s,r)=>s+r.O,0),cov=rows.filter(r=>r.cov),tokCov=cov.reduce((s,r)=>s+r.O,0);
const types=new Map();for(const r of rows){const t=types.get(r.k)||{cov:r.cov,band:r.band,O:0};t.O+=r.O;types.set(r.k,t)}
const seen=new Set([...types].filter(([k,t])=>t.cov).map(x=>x[0])),tc=[...types.values()].filter(t=>t.cov).length;
const bt=R.bands.map(b=>{const m=[...types.values()].filter(t=>t.cov&&t.band==b.n),o=m.reduce((s,t)=>s+t.O,0);return`<tr><td>${esc(b.n)}</td><td>${o}</td><td>${pc2(o,tokAll)}</td><td>${m.length}</td><td>${pc2(m.length,types.size)}</td><td>${pc2([...b.keys].filter(k=>seen.has(k)).length,b.keys.size)}</td></tr>`}).join('');
const f=(x,d=2)=>Number.isFinite(x)?x.toFixed(d):'-';
$('cres').innerHTML=`<section><h2>共起語のカヴァレッジ</h2><div class="big">${pc2(tokCov,tokAll)}</div><div>共起token ${tokCov} / ${tokAll}(共起語の種類では ${pc2(tc,types.size)}、${tc} / ${types.size})</div>
<div class="mu">ノード語 ${CR.nodes} 語、組 ${rows.length} 件、範囲は左${CR.Lw}語・右${CR.Rw}語、全体 ${N} 語。コーパス1の ${R.ctx.list.size} 語のうち ${seen.size} 語が共起語として出現(${pc2(seen.size,R.ctx.list.size)})。${CR.missing.length?'<br>文書に出現しないノード語: '+esc(CR.missing.join(', ')):''}${CR.capped?'<br>組が多すぎるため途中で打ち切りました。最小頻度などの条件を厳しくしてください。':''}</div></section>
<section><h2>バンド別</h2><div class="sc"><table><tr><th>バンド</th><th>共起token数</th><th>token率</th><th>共起語の種類</th><th>種類率</th><th>リスト使用率</th></tr>${bt}<tr class="no"><td>未カバー</td><td>${tokAll-tokCov}</td><td>${pc2(tokAll-tokCov,tokAll)}</td><td>${types.size-tc}</td><td>${pc2(types.size-tc,types.size)}</td><td></td></tr></table></div></section>
<section><h2>共起語の一覧</h2><button id="cexp">CSVで出力</button> <span class="mu">ΔP(共起語|ノード語) が ΔP(ノード語|共起語) 以上なら、ノード語が共起語を引き寄せています。</span><div class="sc"><table><tr><th>ノード語</th><th>共起語</th><th>共起頻度</th><th>ノード語の頻度</th><th>共起語の頻度</th><th>logDice</th><th>MI</th><th>t値</th><th>LL</th><th>ΔP(共起語|ノード語)</th><th>ΔP(ノード語|共起語)</th><th>方向</th><th>出現ファイル数</th><th>DP</th><th>出現行数</th><th>バンド</th></tr>${ord.slice(0,1000).map(r=>`<tr><td>${esc(r.n)}</td><td class="${r.cov?'':'no'}">${esc(r.k)}</td><td>${r.O}</td><td>${r.fn}</td><td>${r.fc}</td><td>${f(r.ld)}</td><td>${f(r.mi)}</td><td>${f(r.t)}</td><td>${f(r.ll)}</td><td>${f(r.dp12,3)}</td><td>${f(r.dp21,3)}</td><td>${r.dp12>=r.dp21?'ノード語→共起語':'共起語→ノード語'}</td><td>${Number.isFinite(r.rf)?r.rf+'/'+CR.nd:'-'}</td><td>${f(r.dpv,3)}</td><td>${r.rr}</td><td>${esc(r.band||'なし')}</td></tr>`).join('')}</table></div></section>`;applyLang()}
async function saveCSV(filename,table){const q=v=>{v=String(v);if(/^[=+\-@]/.test(v))v="'"+v;return'"'+v.replace(/"/g,'""')+'"'};const data='\ufeff'+table.map(r=>r.map(q).join(',')).join('\r\n');
try{const d=window.claude?.use?await claude.use('downloads'):null;if(d)await d.save({filename,data});else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([data],{type:'text/csv'}));a.download=filename;a.click()}}catch(e){$('cmsg').textContent='保存されませんでした。'}}
$('t4').onclick=()=>tab('col');
$('crun').onclick=()=>{$('cmsg').textContent='分析中…(大きなファイルは1分ほどかかります)';setTimeout(()=>{try{collocate();$('cmsg').textContent=''}catch(e){$('cmsg').textContent=typeof e=='string'?e:'分析できませんでした:'+e.message}},30)};
$('csort').onchange=renderCol;
$('cres').onclick=e=>{if(e.target.id=='cexp'&&CR)saveCSV('collocates.csv',[['node','collocate','co-frequency','node frequency','collocate frequency','logDice','MI','t','LL','deltaP(collocate|node)','deltaP(node|collocate)','direction','files with pair','DP','rows with pair','covered','band'],...CR.rows.map(r=>[r.n,r.k,r.O,r.fn,r.fc,r.ld,r.mi,r.t,r.ll,r.dp12,r.dp21,r.dp12>=r.dp21?'node->collocate':'collocate->node',r.rf,r.dpv,r.rr,r.cov?'yes':'no',r.band])])};

// ---- 共起語リストによるカヴァレッジ: リストの (ノード語, 共起語) が文書にどれだけ現れるか ----
$('f3').onchange=async e=>{const f=e.target.files[0],o=$('o3');delete files[3];LR=null;$('lres').innerHTML='';if(!f)return;
try{const buf=await f.arrayBuffer();let wb,txt=/\.txt$/i.test(f.name);
if(txt)wb={SheetNames:['Sheet1'],Sheets:{Sheet1:{__rows:dec(buf).split(/\r?\n/).map(l=>l.trim().split(/[\t,]+|\s+/)).filter(r=>r.length>1)}}};
else wb=/\.csv$/i.test(f.name)?csvBook(dec(buf)):XLSX.read(buf);
files[3]={wb};o.innerHTML=`<label>シート <select id="s3">${wb.SheetNames.map(s=>`<option>${esc(s)}</option>`).join('')}</select></label><label><input type="checkbox" id="h3" ${txt?'':'checked'}> 1行目は見出し</label><label>ノード語の列 <select id="c3a"></select></label><label>共起語の列 <select id="c3b"></select></label><label>区分の列(任意。レベルなど) <select id="c3l"></select></label><div>追加の語の列(3語以上の表現) <span id="c3x"></span></div>`;
const cols=()=>{const r=gridOf(wb,$('s3').value),len=maxLen(r),op=Array.from({length:len},(_,i)=>`<option value="${i}">${esc($('h3').checked&&r[0]?.[i]||'列'+(i+1))}</option>`).join('');
$('c3a').innerHTML=op;$('c3b').innerHTML=op;$('c3b').value=len>1?'1':'0';$('c3l').innerHTML='<option value="-1">なし</option>'+op;$('c3x').innerHTML=Array.from({length:len},(_,i)=>`<label><input type="checkbox" value="${i}" ${txt&&i>=2?'checked':''}> ${esc($('h3').checked&&r[0]?.[i]||'列'+(i+1))}</label>`).join('');applyLang()};
$('s3').onchange=$('h3').onchange=cols;cols()}catch(x){o.textContent='読み込めませんでした。('+(x?.message||x)+')'}};
let LR=null;
function listCoverage(){if(!R)throw'先に分析タブで「分析する」を実行してください。';if(!files[3])throw'共起語リストのファイルを選んでください。';
const S=seq(),Lw=+$('cl').value,Rw=+$('cr').value,both=$('cord').checked,seqMode=document.querySelector('input[name=cmode]:checked').value=='seq',{ids,n,vid,fk,rowDoc,N,V}=S,nd=R.docs.length;
const g=gridOf(files[3].wb,$('s3').value).slice($('h3').checked?1:0),a=+$('c3a').value,b=+$('c3b').value,l=+$('c3l').value,seqTypes=new Set($('cseqt').value.split(/[,、]+/).map(low).filter(Boolean)),xs=[...document.querySelectorAll('#c3x input:checked')].map(x=>+x.value).sort((p,q)=>p-q);
// 1. リストの表現(2語以上)を、分析と同じ単位(token/lemma/flemma/word family)にそろえる
const ents=new Map();let skipped=0;
for(const r of g){const ws=[a,b,...xs].flatMap(c=>low(String(r[c]??'')).split(/\s+/)).filter(Boolean);if(ws.length<2){skipped++;continue}
const lv=l<0?'':String(r[l]??'').trim(),sq=seqMode||seqTypes.has(low(lv)),ks=ws.map(S.sk);let key=ks.join('\t');if(both&&ws.length==2&&!sq&&ks[1]<ks[0])key=ks[1]+'\t'+ks[0];
if(!ents.has(key)){const ii=ks.map(k=>vid.get(k));ents.set(key,{nw:ws[0],cw:ws.slice(1).join(' '),w:ws.length,nk:ks[0],ids:ii,ok:ii.every(x=>x!==undefined),seq:sq,lv,O:0,R:0,last:-1})}}
const nodeMap=new Map(),multi=new Map(),has=new Uint8Array(V),reg=(x,y,e,rev)=>{if(!nodeMap.has(x))nodeMap.set(x,new Map());if(!nodeMap.get(x).has(y)){nodeMap.get(x).set(y,{e,rev});has[x]=1}};
for(const e of ents.values()){if(!e.ok)continue;if(e.w==2&&!e.seq){reg(e.ids[0],e.ids[1],e,false);if(both)reg(e.ids[1],e.ids[0],e,true)}else{if(!multi.has(e.ids[0]))multi.set(e.ids[0],[]);multi.get(e.ids[0]).push(e);has[e.ids[0]]=1}}
// 2. 文書を走査し、ノード語の範囲内にリストの共起語があれば、その語をすべてカバーされたと数える
const cov=new Uint8Array(n),seen=new Int32Array(V),hit=new Int32Array(V),cnt=(e,row)=>{e.O++;if(e.last!==row){e.last=row;e.R++}};
for(let i=0,row=-1;i<n;i++){const id=ids[i];if(id<0){row++;continue}if(!has[id])continue;seen[id]++;let h=false;
const lo=Math.max(0,i-Lw),hi=Math.min(n-1,i+Rw),m=nodeMap.get(id),mu=multi.get(id);
if(m){const f=j=>{const x=m.get(ids[j]);if(!x)return;h=true;cov[i]=1;cov[j]=1;if(!x.rev)cnt(x.e,row)};for(let j=i-1;j>=lo&&ids[j]>=0;j--)f(j);for(let j=i+1;j<=hi&&ids[j]>=0;j++)f(j)}
if(mu)for(const e of mu){const k=e.ids.length;
if(e.seq){let ok=true;for(let t=1;t<k&&ok;t++)ok=ids[i+t]===e.ids[t];if(ok){for(let t=0;t<k;t++)cov[i+t]=1;cnt(e,row);h=true}}
else{const need=new Map(),pos=new Map();for(let t=1;t<k;t++)need.set(e.ids[t],(need.get(e.ids[t])||0)+1);
for(let j=i-1;j>=lo&&ids[j]>=0;j--)if(need.has(ids[j])){if(!pos.has(ids[j]))pos.set(ids[j],[]);pos.get(ids[j]).push(j)}
for(let j=i+1;j<=hi&&ids[j]>=0;j++)if(need.has(ids[j])){if(!pos.has(ids[j]))pos.set(ids[j],[]);pos.get(ids[j]).push(j)}
if([...need].every(([x,c])=>(pos.get(x)?.length||0)>=c)){cov[i]=1;for(const p of pos.values())for(const j of p)cov[j]=1;cnt(e,row);h=true}}}
if(h)hit[id]++}
// 3. 集計
const tot=new Array(nd).fill(0),cd=new Array(nd).fill(0);let covTok=0;
for(let i=0,row=-1;i<n;i++){if(ids[i]<0){row++;continue}const d=rowDoc[row];tot[d]++;if(cov[i]){cd[d]++;covTok++}}
const E=[...ents.values()],found=E.filter(e=>e.O>0),lv=new Map();
for(const e of E){const k=e.lv||'(区分なし)';if(!lv.has(k))lv.set(k,{k,n:0,f:0,O:0});const x=lv.get(k);x.n++;if(e.O>0)x.f++;x.O+=e.O}
const nodes=new Map();for(const e of E){const id=e.ids[0];if(!nodes.has(e.nk))nodes.set(e.nk,{k:e.nk,n:0,f:0,O:0,fn:id===undefined?0:fk[id],seen:id===undefined?0:seen[id],hit:id===undefined?0:hit[id]});const x=nodes.get(e.nk);x.n++;if(e.O>0)x.f++;x.O+=e.O}
const nodeSeen=[...nodes.values()].reduce((s,x)=>s+x.seen,0),nodeHit=[...nodes.values()].reduce((s,x)=>s+x.hit,0);
LR={E,found:found.length,sumO:E.reduce((s,e)=>s+e.O,0),covTok,N,tot,cd,lv:[...lv.values()],nodes:[...nodes.values()],nodeSeen,nodeHit,Lw,Rw,both,skipped,multi:E.filter(e=>e.w>2&&!e.seq).length,nseq:E.filter(e=>e.seq).length};renderList()}
function renderList(){if(!LR)return;const x=LR,p=pc;
const fd=x.E.length;
$('lres').innerHTML=`<section><h2>共起語リストによるカヴァレッジ</h2><div class="big">${p(x.covTok,x.N)}</div><div>リストの共起(ノード語と共起語の組)に含まれる語の数 ${x.covTok} / ${x.N} 語</div>
<div class="mu">リストの ${fd} 組のうち、文書に現れた組 ${x.found}(${p(x.found,fd)})、共起の出現回数 ${x.sumO}。リストのノード語が現れた ${x.nodeSeen} 回のうち、リストの共起語を伴った回数 ${x.nodeHit}(${p(x.nodeHit,x.nodeSeen)})。範囲は左${x.Lw}語・右${x.Rw}語。${x.nseq?`<br>連続した並びで照合した表現 ${x.nseq} 件。`:''}${x.multi?`<br>範囲内にすべてある(順不同)で照合した3語以上の表現 ${x.multi} 件。`:''}${x.skipped?`<br>2語に満たない行 ${x.skipped} 件は読み飛ばしました。`:''}</div></section>
<section><h2>ファイル別</h2><div class="sc"><table><tr><th>ファイル</th><th>語数</th><th>カバーされた語数</th><th>カバー率</th></tr>${R.docs.slice(0,300).map((d,i)=>`<tr><td>${esc(d.name)}</td><td>${x.tot[i]}</td><td>${x.cd[i]}</td><td>${p(x.cd[i],x.tot[i])}</td></tr>`).join('')}<tr><td>全体</td><td>${x.N}</td><td>${x.covTok}</td><td>${p(x.covTok,x.N)}</td></tr></table></div></section>
${x.lv.length>1?`<section><h2>区分別</h2><div class="sc"><table><tr><th>区分</th><th>リストの組数</th><th>文書に現れた組</th><th>割合</th><th>出現回数</th></tr>${x.lv.map(v=>`<tr><td>${esc(v.k)}</td><td>${v.n}</td><td>${v.f}</td><td>${p(v.f,v.n)}</td><td>${v.O}</td></tr>`).join('')}</table></div></section>`:''}
<section><h2>ノード語別</h2><button data-l="nodes">CSVで出力</button><div class="sc"><table><tr><th>ノード語</th><th>リストの共起語数</th><th>文書に現れた組</th><th>共起の出現回数</th><th>ノード語の頻度</th><th>共起語を伴った割合</th></tr>${[...x.nodes].sort((a,b)=>b.O-a.O).slice(0,1000).map(v=>`<tr><td>${esc(v.k)}</td><td>${v.n}</td><td>${v.f}</td><td>${v.O}</td><td>${v.fn}</td><td>${p(v.hit,v.seen)}</td></tr>`).join('')}</table></div></section>
<section><h2>組の一覧</h2><button data-l="found">文書に現れた組(CSV)</button> <button data-l="missing">現れなかった組(CSV)</button> <button data-l="all">すべて(CSV)</button><div class="sc"><table><tr><th>ノード語</th><th>共起語</th><th>出現回数</th><th>出現行数</th><th>区分</th></tr>${[...x.E].sort((a,b)=>b.O-a.O).slice(0,1000).map(e=>`<tr><td class="${e.O?'':'no'}">${esc(e.nw)}</td><td class="${e.O?'':'no'}">${esc(e.cw)}</td><td>${e.O}</td><td>${e.R}</td><td>${esc(e.lv)}</td></tr>`).join('')}</table></div></section>`;applyLang()}
$('lrun').onclick=()=>{$('lmsg').textContent='分析中…(大きなファイルは1分ほどかかります)';setTimeout(()=>{try{listCoverage();$('lmsg').textContent=''}catch(e){$('lmsg').textContent=typeof e=='string'?e:'分析できませんでした:'+e.message}},30)};
$('lres').onclick=e=>{const t=e.target.dataset.l;if(!t||!LR)return;
if(t=='nodes')saveCSV('list_by_node.csv',[['node','listed collocates','pairs found','pair occurrences','node frequency','node occurrences with a listed collocate','share'],...LR.nodes.map(v=>[v.k,v.n,v.f,v.O,v.fn,v.hit,v.seen?v.hit/v.seen:0])]);
else saveCSV(t+'_pairs.csv',[['node','collocate','occurrences','rows with pair','level','found'],...LR.E.filter(e=>t=='all'||(t=='found')==(e.O>0)).map(e=>[e.nw,e.cw,e.O,e.R,e.lv,e.O>0?'yes':'no'])])};


// ---- 共起語検索: ノード語の共起語を、統計指標(logDice, ΔP, MI, 分布の指標など)で検索する ----
const CSPOS=['Verb','Noun','Adjective','Adverb','Pronoun','Determiner','Preposition','Conjunction','Other'];
const CSJ={Verb:'動詞',Noun:'名詞',Adjective:'形容詞',Adverb:'副詞',Pronoun:'代名詞',Determiner:'限定詞',Preposition:'前置詞',Conjunction:'接続詞',Other:'その他'};
const CSCOLS=[['node','ノード語'],['npos','ノード品詞'],['coll','共起語'],['cpos','共起語品詞'],['O','共起頻度'],['fn','ノード語の頻度'],['fc','共起語の頻度'],['ld','logDice'],['mi','MI'],['mi3','MI3'],['t','t値'],['ll','LL'],['or','オッズ比'],['dp12','ΔP(共起語|ノード語)'],['dp21','ΔP(ノード語|共起語)'],['dir','方向'],['rng','出現した区切り'],['jd',"Juilland's D"],['dp','DP'],['dpn','DPnorm'],['d2',"Carroll's D2"],['rs',"Rosengren's S"],['rr','出現行数']];
const CSNUM=CSCOLS.filter(c=>!['node','npos','coll','cpos','dir'].includes(c[0]));
$('csnpos').innerHTML=CSPOS.map(p=>`<label><input type="checkbox" value="${p}"> ${CSJ[p]}</label>`).join('');
$('cscpos').innerHTML=CSPOS.map(p=>`<label><input type="checkbox" value="${p}"> ${CSJ[p]}</label>`).join('');
$('csfilters').innerHTML=[0,1,2,3].map(i=>`<div><select id="csfm${i}"><option value="">(条件なし)</option>${CSNUM.map(c=>`<option value="${c[0]}">${c[1]}</option>`).join('')}</select> <select id="csfo${i}"><option>≥</option><option>≤</option></select> <input id="csfv${i}" type="number" step="any" style="width:90px"></div>`).join('');
$('csfm0').value='O';$('csfv0').value=1;$('csfm1').value='ld';$('csfv1').value=5;$('csfm1').value='';$('csfv1').value='';
$('t5').onclick=()=>tab('cs');
$('f4').onchange=async e=>{const f=e.target.files[0],o=$('o4');delete files[4];CS=null;$('csres').innerHTML='';if(!f)return;
try{const buf=await f.arrayBuffer();
if(/\.txt$/i.test(f.name)){files[4]={name:f.name,parts:()=>[{name:f.name,rows:[dec(buf)]}]};o.textContent='読み込みました';return}
const wb=/\.csv$/i.test(f.name)?csvBook(dec(buf)):XLSX.read(buf);
o.innerHTML=`<label>シート <select id="s4">${wb.SheetNames.map(s=>`<option>${esc(s)}</option>`).join('')}</select></label><label><input type="checkbox" id="h4" checked> 1行目は見出し</label><label>本文の列 <select id="c4"></select></label><label>区分の列(任意) <select id="g4"></select></label>`;
const grid=()=>gridOf(wb,$('s4').value),cols=()=>{const r=grid(),len=maxLen(r),op=Array.from({length:len},(_,i)=>`<option value="${i}">${esc($('h4').checked&&r[0]?.[i]||'列'+(i+1))}</option>`).join('');$('c4').innerHTML='<option value="-1">すべての列</option>'+op;$('g4').innerHTML='<option value="-1">なし</option>'+op;applyLang()};
$('s4').onchange=$('h4').onchange=()=>{CS=null;cols()};cols();
files[4]={name:f.name,parts(){const c=+$('c4').value,g=+$('g4').value,rs=grid().slice($('h4').checked?1:0),cell=r=>c<0?r.join(' '):String(r[c]??'');
if(g<0)return[{name:f.name,rows:rs.map(cell)}];const m=new Map();for(const r of rs){const v=String(r[g]??'').trim()||'(空)';if(!m.has(v))m.set(v,[]);m.get(v).push(cell(r))}return[...m].map(([v,a])=>({name:`${f.name} [${v}]`,rows:a}))}}}catch(x){o.textContent='読み込めませんでした。('+(x?.message||x)+')'}};
function csParts(){const m=document.querySelector('input[name=cssrc]:checked').value;
if(m=='own'){if(!files[4])throw'このタブで検索対象のファイルを選ぶか、コーパス1・2を選んでください。';return files[4].parts()}
if(m=='c2'){if(!files[2])throw'コーパス2が読み込まれていません。';return files[2].list.flatMap(f=>f.parts?f.parts():[{name:f.name,rows:[f.text]}])}
if(!files[1])throw'コーパス1が読み込まれていません。';return[{name:'コーパス1',rows:files[1].wb?sheetRows(1).map(r=>String(r[+$('c1').value]??'')):[files[1].text]}]}
function csStem(unit){return(w,pos)=>unit=='family'?(PRON[w]||PFAM[w]||DEM[w]||(KEEP.has(w)?w:family(FL.map.get(w)?.[0]||w))):unit=='lemma'?lemmaOf(w,pos):unit=='flemma'?flemmaOf(w,pos):w}
let CS=null,CSSORT=['ld',-1];
function csearch(){const parts=csParts(),unit=$('csunit').value,Lw=+$('csl').value,Rw=+$('csr').value,S=Lw+Rw,numOK=$('num').checked;
const nposSel=[...document.querySelectorAll('#csnpos input:checked')].map(x=>x.value),cposSel=[...document.querySelectorAll('#cscpos input:checked')].map(x=>x.value),posMode=nposSel.length>0||cposSel.length>0;
const V0=V,G0=G;REPL=dict();for(const l of $('repl').value.split('\n')){const[x,y]=l.split(/[=＝→]/);if(y&&x.trim()&&y.trim())REPL[low(x)]=low(y).split(/\s+/).filter(Boolean)}
G=dict();$('grp').value.split('\n').forEach(l=>{const[h,m]=l.split(/[:：]/);if(m)[h,...m.split(/[,、]/)].forEach(x=>G[low(x)]=low(h))});
try{const ex=new Set($('ex').value.split(/[,\n]+/).map(low).filter(Boolean)),stemU=csStem(unit);
// 1. 全文を語のID列にする(セルの前に -1 を置き、範囲がセルをまたがないようにする)
const rows=[],rowPart=[];parts.forEach((p,i)=>{for(const r of p.rows){rows.push(r);rowPart.push(i)}});
let ids=new Int32Array(1<<20),n=0;const push=x=>{if(n===ids.length){const g=new Int32Array(n*2);g.set(ids);ids=g}ids[n++]=x},keys=[],kvid=new Map(),keyId=k=>{let i=kvid.get(k);if(i===undefined){i=keys.length;kvid.set(k,i);keys.push(k)}return i};
const bad=w=>ex.has(w)||(!numOK&&/^\d/.test(w));
if(posMode){const text=rows.join('\n');if(text.length>4e6||!window.nlp)throw'品詞の指定は、約400万文字までのコーパスで使えます。品詞の指定を外してください。';
const starts=[];let e0=0;for(const r of rows){starts.push(e0);e0+=r.length+1}
const T=[];scan(text,[],(w,a,b)=>T.push({w,a,b}));T.k=0;tag(text,T);V=new Set(T.map(t=>t.w));
let ri=-1,nextStart=-1;for(const t of T){while(ri+1<rows.length&&starts[ri+1]<=t.a){ri++;push(-1)}if(bad(t.w))continue;let p=t.pos||'Other';if(PRON[t.w]||PFAM[t.w])p='Pronoun';if(/^(this|these|that|those)$/.test(t.w)&&/^(Pronoun|Determiner)$/.test(p))p='Determiner';if(!CSPOS.includes(p))p='Other';push(keyId(stemU(t.w,p)+'|'+p))}
while(ri+1<rows.length){ri++;push(-1)}}
else{const fv=new Map(),forms=[],EC=new Map();for(const r of rows){push(-1);scan(r,[],w=>{if(bad(w))return;let i=fv.get(w);if(i===undefined){i=forms.length;fv.set(w,i);forms.push(w)}push(i)},EC)}
V=new Set(forms);const fmap=new Int32Array(forms.length);forms.forEach((w,i)=>fmap[i]=keyId(stemU(w,'')));for(let i=0;i<n;i++)if(ids[i]>=0)ids[i]=fmap[ids[i]]}
const Vn=keys.length,fk=new Int32Array(Vn);let N=0;for(let i=0;i<n;i++)if(ids[i]>=0){fk[ids[i]]++;N++}
if(!N)throw'語が見つかりませんでした。設定を確認してください。';
// 2. 分布の単位(区切り)
const mode=$('csparts').value;let nd,partOfRow=null;const K=Math.max(2,+$('csk').value||10);
if(mode=='equal')nd=K;else{const raw=mode=='row'?rows.map((_,i)=>i):rowPart,cnt=mode=='row'?rows.length:parts.length;nd=Math.min(cnt,200);partOfRow=Int32Array.from(raw,x=>cnt>200?Math.floor(x*200/cnt):x)}
const partTok=new Array(nd).fill(0);{let row=-1,k=0;for(let i=0;i<n;i++){if(ids[i]<0){row++;continue}partTok[partOfRow?partOfRow[row]:Math.min(nd-1,Math.floor(k*nd/N))]++;k++}}
// 3. ノード語と共起語の候補
const posOf=i=>keys[i].slice(keys[i].lastIndexOf('|')+1),stemOf=i=>posMode?keys[i].slice(0,keys[i].lastIndexOf('|')):keys[i];
const nodeTxt=$('csnode').value.split(/[,、\n]+/).map(low).filter(Boolean),nmin=Math.max(1,+$('csnmin').value||1);
let nodeIds=[];if(nodeTxt.length){const want=new Set(nodeTxt.map(w=>stemU(w,'')));for(let i=0;i<Vn;i++)if(want.has(stemOf(i)))nodeIds.push(i)}else for(let i=0;i<Vn;i++)nodeIds.push(i);
nodeIds=nodeIds.filter(i=>fk[i]>=nmin&&(!nposSel.length||nposSel.includes(posOf(i))));
const collOk=new Uint8Array(Vn);for(let i=0;i<Vn;i++)collOk[i]=!cposSel.length||cposSel.includes(posOf(i))?1:0;
const flt=[0,1,2,3].map(i=>({m:$('csfm'+i).value,o:$('csfo'+i).value,v:$('csfv'+i).value})).filter(f=>f.m&&f.v!=='').map(f=>({m:f.m,ge:f.o=='≥',v:+f.v})),dirOnly=$('csdir').checked;
// 4. ノード語を数語ずつ走査して共起を数える
const out=[],slotOf=new Int32Array(Vn).fill(-1),lg=Math.log2,llf=(x,e)=>x>0&&e>0?x*Math.log(x/e):0,budget=Math.max(2e4,15e7/(nd*8+120));let capped=false;
for(let s0=0;s0<nodeIds.length&&!capped;){const batch=[];let cost=0;while(s0<nodeIds.length&&(batch.length<1||cost<budget)){const id=nodeIds[s0++];batch.push(id);cost+=Math.min(fk[id]*S,Vn)}
const P=batch.map((id,i)=>{slotOf[id]=i;return{id,m:new Map(),O:[],R:[],L:[],K:[],D:[]}});
for(let i=0,row=-1,k=0;i<n;i++){const id=ids[i];if(id<0){row++;continue}const kk=k++,sl=slotOf[id];if(sl<0)continue;const p=P[sl],pt=partOfRow?partOfRow[row]:Math.min(nd-1,Math.floor(kk*nd/N));
const hit=c=>{if(!collOk[c])return;let x=p.m.get(c);if(x===undefined){x=p.O.length;p.m.set(c,x);p.O.push(0);p.R.push(0);p.L.push(-1);p.K.push(c);if(nd>1)for(let q=0;q<nd;q++)p.D.push(0)}p.O[x]++;if(p.L[x]!==row){p.L[x]=row;p.R[x]++}if(nd>1)p.D[x*nd+pt]++};
for(let j=i-1,e=Math.max(0,i-Lw);j>=e&&ids[j]>=0;j--)hit(ids[j]);for(let j=i+1,e=Math.min(n-1,i+Rw);j<=e&&ids[j]>=0;j++)hit(ids[j])}
for(const p of P){slotOf[p.id]=-1;const fn=fk[p.id];
for(let x=0;x<p.K.length;x++){const O=p.O[x],c=p.K[x],fc=fk[c],a=O,b=Math.max(0,fn*S-O),cc=Math.max(0,fc-O),d=Math.max(0,N-a-b-cc),t=a+b+cc+d,r1=a+b,r2=cc+d,c1=a+cc,c2=b+d,E=fn*S*fc/N;
const dp12=a/(a+b)-cc/(cc+d),dp21=a/(a+cc)-b/(b+d);
const r={node:stemOf(p.id),npos:posMode?posOf(p.id):'',coll:stemOf(c),cpos:posMode?posOf(c):'',O,fn,fc,ld:14+lg(2*O/(fn+fc)),mi:lg(O/E),mi3:lg(O*O*O/E),t:(O-E)/Math.sqrt(O),
ll:2*(llf(a,r1*c1/t)+llf(b,r1*c2/t)+llf(cc,r2*c1/t)+llf(d,r2*c2/t)),or:((a+.5)*(d+.5))/((b+.5)*(cc+.5)),dp12,dp21,dir:dp12>=dp21?'ノード語→共起語':'共起語→ノード語',rr:p.R[x],rng:NaN,jd:NaN,dp:NaN,dpn:NaN,d2:NaN,rs:NaN};
let ok=!(dirOnly&&dp12<dp21);
if(ok&&nd>1){const f=[],v=[],rt=[];let rg=0,sRt=0,mv=1;for(let q=0;q<nd;q++){const fq=p.D[x*nd+q],vq=partTok[q]/N;f.push(fq);v.push(vq);const rq=partTok[q]?fq/partTok[q]:0;rt.push(rq);sRt+=rq;if(fq>0)rg++;mv=Math.min(mv,vq)}
let dsum=0,sq=0,rs=0;for(let q=0;q<nd;q++){dsum+=Math.abs(f[q]/O-v[q]);rs+=Math.sqrt(v[q]*f[q])}
const mu=sRt/nd;for(const q of rt)sq+=(q-mu)*(q-mu);const sd=Math.sqrt(sq/nd);let H=0;if(sRt>0)for(const q of rt){const pq=q/sRt;if(pq>0)H-=pq*lg(pq)}
r.rng=rg;r.dp=dsum/2;r.dpn=mv<1?r.dp/(1-mv):NaN;r.jd=mu>0?1-(sd/mu)/Math.sqrt(nd-1):NaN;r.d2=H/lg(nd);r.rs=rs*rs/O}
if(ok)for(const f of flt){const val=r[f.m];if(!(f.ge?val>=f.v:val<=f.v)){ok=false;break}}
if(ok)out.push(r)}}
if(out.length>3e5)capped=true}
CS={rows:out,N,nd,Lw,Rw,unit,posMode,nodes:nodeIds.length,capped,mode,partNames:parts.map(p=>p.name)};CSSORT=['ld',-1];renderCS()}finally{V=V0;G=G0}}
function renderCS(){if(!CS)return;const cols=CSCOLS.filter(c=>CS.posMode||!['npos','cpos'].includes(c[0])),[k,dir]=CSSORT,txt=['node','npos','coll','cpos','dir'].includes(k),
rows=[...CS.rows].sort((a,b)=>{const x=a[k],y=b[k];if(txt)return(x<y?-1:x>y?1:0)*dir;const nx=Number.isFinite(x),ny=Number.isFinite(y);return nx&&ny?dir<0?y-x:x-y:nx?-1:ny?1:0});
const f=x=>typeof x=='number'?(Number.isFinite(x)?(Number.isInteger(x)?x:x.toFixed(3)):'-'):esc(x);
$('csres').innerHTML=`<section><h2>共起語検索の結果</h2><div class="mu">${CS.rows.length} 組(${CS.nodes} 語のノード語、全体 ${CS.N} 語、範囲 左${CS.Lw}語・右${CS.Rw}語、分布の区切り ${CS.nd} 個)。列の見出しをクリックすると並べ替えます。${CS.capped?'<br>組が多すぎるため途中で打ち切りました。条件を厳しくしてください。':''}${CS.nd<2?'<br>区切りが1つのため、分布の指標は出ません。':''}</div>
<button id="csexp">CSVで出力</button><div class="sc"><table><tr>${cols.map(c=>`<th data-s="${c[0]}" style="cursor:pointer">${c[1]}${k==c[0]?(dir>0?' ▲':' ▼'):''}</th>`).join('')}</tr>${rows.slice(0,1000).map(r=>`<tr>${cols.map(c=>`<td style="${['node','coll','npos','cpos','dir'].includes(c[0])?'text-align:left':''}">${f(r[c[0]])}</td>`).join('')}</tr>`).join('')}</table></div>${rows.length>1000?'<div class="mu">先頭1000件を表示しています。全件はCSVで出力できます。</div>':''}</section>`;applyLang()}
$('csrun').onclick=()=>{$('csmsg').textContent='分析中…(大きなファイルは1分ほどかかります)';setTimeout(()=>{try{csearch();$('csmsg').textContent=''}catch(e){$('csmsg').textContent=typeof e=='string'?e:'分析できませんでした:'+e.message}},30)};
$('csres').onclick=e=>{const s=e.target.dataset?.s;if(s&&CS){CSSORT=[s,CSSORT[0]==s?-CSSORT[1]:(['node','npos','coll','cpos','dir'].includes(s)?1:-1)];renderCS();return}
if(e.target.id=='csexp'&&CS){const cols=CSCOLS.filter(c=>CS.posMode||!['npos','cpos'].includes(c[0]));saveCSV('collocation_search.csv',[cols.map(c=>c[1]),...CS.rows.map(r=>cols.map(c=>r[c[0]]))])}};
