const W={raw:['مواد اولیه','🧻'],part:['قطعات','⚙️'],prod:['محصول','📦']};
const F={code:'کد کالا',name:'نام کالا',unit:'واحد سنجش',init:'موجودی اولیه',mtype:'نوع کاغذ یا ماده',supplier:'تأمین‌کننده',width:'عرض کاغذ / ماده',gsm:'گرماژ کاغذ',supply:'نوع تأمین',pw:'عرض',len:'طول',layers:'تعداد لایه'};
const X={raw:['mtype','supplier','width','gsm'],part:['supply'],prod:['pw','len','layers']};
const T={in:'رسید',out:'حواله'};
let db={items:[],docs:[]},cfg={mode:'light'};
try{db=JSON.parse(localStorage.anbari)||db}catch(e){}
try{cfg=JSON.parse(localStorage.anbariCfg)||cfg}catch(e){}
let page='home',wh='raw',type='in',edit=null,q='',rt='stock',flt={};
const $=s=>document.querySelector(s);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const en=s=>String(s??'').trim().replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/٫/g,'.').replace(/[٬,]/g,'');
const fa=n=>(+n).toLocaleString('fa-IR',{maximumFractionDigits:3});
const today=()=>{const p={};new Intl.DateTimeFormat('en-US-u-ca-persian',{timeZone:'Asia/Tehran',year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(new Date).forEach(x=>p[x.type]=x.value);return `${p.year}/${p.month}/${p.day}`};
const save=()=>{try{localStorage.anbari=JSON.stringify(db);return true}catch(e){alert('ذخیره نشد؛ حافظه پر است یا مرورگر اجازه نمی‌دهد.')}};
const items=()=>db.items.filter(i=>i.wh===wh);
const find=(c,w=wh)=>db.items.find(i=>i.wh===w&&i.code===c);
const stock=i=>Math.round((+i.init+db.docs.filter(d=>d.wh===i.wh&&d.code===i.code).reduce((s,d)=>s+(d.type==='in'?d.qty:-d.qty),0))*1000)/1000;
const qtyName=()=>wh==='prod'?'وزن یا تعداد':'مقدار';
const keys=()=>['code','name','unit',...X[wh]];
const match=o=>Object.values(o).join(' ').toLowerCase().includes(q.toLowerCase());

const itemRow=(i,report)=>{const o={};keys().forEach(k=>o[F[k]]=i[k]);o[report?'موجودی':F.init]=report?stock(i):+i.init;return o};
const docRow=d=>{const i=find(d.code,d.wh)||{},o={'شماره':d.no,'تاریخ':d.date,[F.code]:d.code};['name','unit',...X[d.wh]].forEach(k=>o[F[k]]=d[k]??i[k]);o[qtyName()]=d.qty;return o};
const rows=kind=>kind==='items'?items().map(i=>itemRow(i)):kind==='report'?repRows():db.docs.filter(d=>d.wh===wh&&d.type===type).map(docRow);
function exp(kind){
 const doc=kind==='docs'||(kind==='report'&&rt!=='stock'),dt=kind==='report'?rt:type;
 const head=doc?['شماره','تاریخ',...keys().map(k=>F[k]),qtyName()]:[...keys().map(k=>F[k]),kind==='report'?'موجودی':F.init];
 const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows(kind),{header:head}),'Sheet1');
 wb.Workbook={Views:[{RTL:true}]};
 XLSX.writeFile(wb,`${W[wh][0]}-${doc?T[dt]:kind==='items'?'کالاها':'موجودی'}-${today().replace(/\//g,'-')}.xlsx`);
}
const norm=s=>String(s).replace(/ي/g,'ی').replace(/ك/g,'ک').replace(/[\s‌أ]/g,c=>c==='أ'?'ا':'');
async function imp(file,kind){
 let data;try{const wb=XLSX.read(await file.arrayBuffer());data=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:''})}catch(e){return alert('فایل خوانده نشد.')}
 let ok=0,bad=[];
 data.forEach((r,n)=>{
  const m={};for(const k in r)m[norm(k)]=r[k];
  const g=(...names)=>{if(names[0]===F.width)names.push('عرض کاغذ','عرض ماده');if(names[0]===F.gsm)names.push('گرماژ');for(const x of names){const v=m[norm(x)];if(v!==undefined&&v!=='')return String(v).trim()}};
  const code=g(F.code);
  if(!code)return bad.push(n+2);
  if(kind==='items'){
   const old=find(code),i=old||{wh,code,init:0};
   for(const k of ['name','unit',...X[wh]]){const v=g(F[k]);if(v!==undefined)i[k]=v}
   const s=g(F.init,'موجودی','مقدار');
   if(s!==undefined){const v=Number(en(s));if(!(v>=0)||(old&&stock(old)-old.init+v<0))return bad.push(n+2);i.init=v}
   if(!i.name)return bad.push(n+2);
   if(!old)db.items.push(i);
  }else if(!addDoc(code,g('مقدار','وزن یا تعداد'),g('تاریخ'),g('شماره'),Object.fromEntries(['unit',...X[wh]].map(k=>[k,g(F[k])]).filter(x=>x[1]))))return bad.push(n+2);
  ok++;
 });
 save();render();alert(`${fa(ok)} ردیف وارد شد.`+(bad.length?`\nردیف‌های رد شده (کد، نام یا مقدار نادرست، یا موجودی ناکافی): ${bad.join('، ')}`:''));
}
function addDoc(code,qty,date,no,extra={}){
 const i=find(code),n=Number(en(qty));
 if(!i||!(n>0)||(type==='out'&&n>stock(i)))return false;
 db.docs.push({...extra,id:Date.now()+Math.random(),wh,type,code,qty:n,date:en(date)||today(),no:no||String(db.docs.filter(d=>d.wh===wh&&d.type===type).length+1)});
 return true;
}
const excel=(kind,canImport=true)=>`<div class="row"><button class="s" onclick="exp('${kind}')">📤 خروجی اکسل</button>${canImport?`<button class="s" onclick="$('#f').click()">📥 ورود اکسل</button><input id="f" type="file" accept=".xlsx,.xls,.csv" hidden onchange="imp(this.files[0],'${kind}')">`:''}</div>`;
const card=(o,btn='')=>`<div class="card">${Object.entries(o).map(([k,v])=>`<div>${k}: <b>${esc(typeof v==='number'?fa(v):v)}</b></div>`).join('')}${btn}</div>`;
const tabs=(obj,cur,fn)=>`<div class="row tabs">${Object.entries(obj).map(([k,v])=>`<button class="s ${k===cur?'on':''}" onclick="${fn}('${k}')">${Array.isArray(v)?v[1]+' '+v[0]:v}</button>`).join('')}</div>`;
const setWh=w=>{wh=w;edit=null;q='';flt={};render()};
const setType=t=>{type=t;render()};
const go=p=>{page=p;edit=null;q='';flt={};render();scrollTo(0,0)};
function draw(){
 let h='';
 if(page==='items')h=items().map((i,n)=>[i,n]).filter(([i])=>match(i)).map(([i,n])=>card(itemRow(i),`<div class="row"><button class="s" onclick="editItem(${n})">✏️ ویرایش</button><button class="s" onclick="delItem(${n})">🗑️ حذف</button></div>`));
 if(page==='docs')h=db.docs.filter(d=>d.wh===wh&&d.type===type).reverse().map(d=>[d,docRow(d)]).filter(([,o])=>match(o)).map(([d,o])=>card(o,`<button class="s" onclick="delDoc(${d.id})">🗑️ حذف</button>`));
 if(page==='report'){const r=repRows();h=r.map(o=>card(o));$('#count').textContent='تعداد نتیجه: '+fa(r.length)}
 $('#list').innerHTML=h.length?h.slice(0,100).join('')+(h.length>100?'<p>برای دیدن بقیه جست‌وجو کنید.</p>':''):'<p>موردی نیست. از فرم بالا ثبت کنید یا فایل اکسل وارد کنید.</p>';
}
const search=()=>`<input placeholder="🔍 جست‌وجو" oninput="q=this.value;draw()"><div id="list"></div>`;
const base={unit:['کیلوگرم','عدد','متر','برگ','رول','بند','لیتر','کارتن'],mtype:['کاغذ','چسب','مرکب']};
const lists=()=>['unit',...X[wh]].map(k=>`<datalist id="l-${k}">${[...new Set([...(base[k]||[]),...[...items(),...db.docs.filter(d=>d.wh===wh)].map(x=>x[k]).filter(Boolean)])].map(v=>`<option value="${esc(v)}">`).join('')}</datalist>`).join('');
const docFields=i=>['unit',...X[wh]].map(k=>`<label>${F[k]}<input name="${k}" list="l-${k}" value="${esc(i[k])}"></label>`).join('');
function itemForm(){
 const i=edit||{};
 return `<form class="card" onsubmit="saveItem(event)"><b>${edit?'ویرایش کالا':'کالای جدید'}</b>${[...keys(),'init'].map(k=>`<input name="${k}" placeholder="${F[k]}" value="${esc(i[k])}" list="l-${k}" ${k==='code'&&edit?'readonly':''} ${k==='code'||k==='name'?'required':''} ${k==='init'?'inputmode="decimal"':''}>`).join('')}${lists()}<button>💾 ذخیره</button></form>`;
}
function saveItem(e){
 e.preventDefault();const o=Object.fromEntries(new FormData(e.target));o.code=o.code.trim();o.init=Number(en(o.init||0));
 if(!(o.init>=0))return alert('موجودی اولیه باید عدد باشد.');
 if(!edit&&find(o.code))return alert('این کد قبلاً ثبت شده است.');
 if(edit){if(stock(edit)-edit.init+o.init<0)return alert('با این مقدار موجودی منفی می‌شود.');Object.assign(edit,o)}else db.items.push({wh,...o});
 save();edit=null;render();
}
function editItem(n){edit=items()[n];render();scrollTo(0,0)}
function delItem(n){const i=items()[n];if(db.docs.some(d=>d.wh===wh&&d.code===i.code))return alert('این کالا رسید یا حواله دارد و حذف نمی‌شود.');if(confirm('حذف شود؟')){db.items.splice(db.items.indexOf(i),1);save();render()}}
function delDoc(id){const d=db.docs.find(x=>x.id===id);if(d.type==='in'&&stock(find(d.code))<d.qty)return alert('با حذف این رسید موجودی منفی می‌شود.');if(confirm('حذف شود؟')){db.docs=db.docs.filter(x=>x!==d);save();render()}}
const options=s=>'<option value="">انتخاب کالا</option>'+items().filter(i=>(i.code+' '+i.name).includes(s)).map(i=>`<option value="${esc(i.code)}">${esc(i.code)} - ${esc(i.name)}</option>`).join('');
function info(c){const i=find(c);$('#info').innerHTML=(i?card({[F.name]:i.name,'موجودی':stock(i)}):'')+docFields(i||{})}
function saveDoc(e){
 e.preventDefault();const f=e.target;
 if(!addDoc(f.code.value,f.qty.value,f.date.value,f.no.value.trim(),Object.fromEntries(['unit',...X[wh]].map(k=>[k,f.elements[k].value.trim()]))))return alert('کالا و مقدار درست وارد کنید. حواله نباید بیشتر از موجودی باشد.');
 if(save())alert(T[type]+' ثبت شد.');render();
}
function backup(){const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([JSON.stringify(db)],{type:'application/json'}));a.download=`anbari-backup-${today().replace(/\//g,'-')}.json`;a.click()}
async function restore(file){try{const d=JSON.parse(await file.text());if(!Array.isArray(d.items)||!Array.isArray(d.docs))throw 0;if(confirm('اطلاعات فعلی با پشتیبان جایگزین شود؟')){db=d;save();render()}}catch(e){alert('فایل پشتیبان معتبر نیست.')}}
function setCfg(k,v){cfg[k]=v;try{localStorage.anbariCfg=JSON.stringify(cfg)}catch(e){}render()}
function render(){
 Object.assign(document.documentElement.dataset,cfg);
 $('#n').innerHTML=[['home','M3 11l9-8 9 8M5 10v10h14V10M10 20v-6h4v6','خانه'],['items','M21 8l-9-5-9 5v8l9 5 9-5zM3 8l9 5 9-5M12 13v8','کالاها'],['docs','M6 3h12v18l-3-2-3 2-3-2-3 2zM9 8h6M9 12h6','رسید و حواله'],['report','M4 20h16M7 20v-7M12 20V5M17 20v-11','موجودی'],['set','M4 7h10M18 7h2M4 17h2M10 17h10M16 5v4M8 15v4','تنظیمات']].map(([p,d,t])=>`<button class="${p===page?'on':''}" onclick="go('${p}')"><svg viewBox="0 0 24 24"><path d="${d}"/></svg>${t}</button>`).join('');
 let h='';
 if(page==='home')h=`<button onclick="go('dash')">📈 داشبورد مدیریتی</button><button class="s" onclick="go('items')">➕ تعریف کالا، قطعه یا محصول جدید</button>`+Object.entries(W).map(([k,[t,i]])=>`<button class="big" onclick="wh='${k}';go('report')"><i>${i}</i>انبار ${t}: ${fa(db.items.filter(x=>x.wh===k).length)} کالا</button>`).join('')+`<div class="row"><button class="big s" onclick="setType('in');go('docs')"><i>⬇️</i>ثبت رسید</button><button class="big s" onclick="setType('out');go('docs')"><i>⬆️</i>ثبت حواله</button></div>`;
 else if(page==='dash')h=dash();
 else if(page==='set')h=`<div class="card"><b>حالت نمایش</b>${tabs({light:'☀️ روشن',dark:'🌙 مشکی'},cfg.mode,"setMode")}<b>رنگ</b></div><div class="card"><b>پشتیبان‌گیری</b><button onclick="backup()">💾 گرفتن بکاپ</button><button class="s" onclick="$('#b').click()">♻️ بازیابی بکاپ</button><input type="file" id="b" accept=".json" hidden onchange="restore(this.files[0])"></div>`;
 else{
  h=tabs(W,wh,'setWh');
  if(page==='items')h+=excel('items')+itemForm();
  if(page==='docs')h+=tabs(T,type,'setType')+`<button class="s" onclick="go('items')">➕ تعریف کالای جدید</button>`+excel('docs')+`<form class="card" onsubmit="saveDoc(event)"><input placeholder="جست‌وجوی کد یا نام" oninput="this.form.code.innerHTML=options(this.value);info('')"><select name="code" required onchange="info(this.value)">${options('')}</select><div id="info">${docFields({})}</div>${lists()}<input name="qty" inputmode="decimal" placeholder="${qtyName()}" required><label>تاریخ<input name="date" value="${today()}" readonly onclick="openCal(this)"></label><input name="no" placeholder="شماره ${T[type]} (خودکار)"><button>✅ ثبت ${T[type]}</button></form>`;
  if(page==='report')h+=filters()+excel('report',false)+'<b id="count"></b>';
  h+=search();
 }
 $('#m').innerHTML=h;if($('#list'))draw();
}
const setMode=v=>setCfg('mode',v);
const npd=s=>String(s).split('/').map(x=>x.padStart(2,'0')).join('/');
function repRows(){
 const ok=o=>['unit',...X[wh]].every(k=>!flt[k]||String(o[F[k]]??'')===flt[k]);
 if(rt==='stock')return items().filter(i=>{const s=stock(i);return !flt.st||(flt.st==='has'?s>0:s<=0)}).map(i=>itemRow(i,1)).filter(o=>ok(o)&&match(o));
 return db.docs.filter(d=>d.wh===wh&&d.type===rt&&(!flt.from||npd(d.date)>=flt.from)&&(!flt.to||npd(d.date)<=flt.to)).map(docRow).filter(o=>ok(o)&&match(o));
}
const setRt=v=>{rt=v;render()};
function setF(k,v){flt[k]=v;draw()}
function filters(){
 const all=rt==='stock'?items().map(i=>itemRow(i)):db.docs.filter(d=>d.wh===wh&&d.type===rt).map(docRow);
 const sel=(k,label,opts)=>`<label>${label}<select onchange="setF('${k}',this.value)"><option value="">همه</option>${opts.map(([v,t])=>`<option value="${esc(v)}" ${flt[k]===v?'selected':''}>${esc(t)}</option>`).join('')}</select></label>`;
 const date=(k,label)=>`<label>${label}<input readonly value="${flt[k]||''}" placeholder="انتخاب تاریخ" onclick="openCal(this)" onchange="setF('${k}',this.value)"></label>`;
 return tabs({stock:'موجودی',in:'رسیدها',out:'حواله‌ها'},rt,'setRt')+'<div class="card">'+['unit',...X[wh]].map(k=>sel(k,F[k],[...new Set(all.map(o=>String(o[F[k]]??'')).filter(Boolean))].map(v=>[v,v]))).join('')+(rt==='stock'?sel('st','وضعیت موجودی',[['has','دارای موجودی'],['zero','تمام‌شده']]):date('from','از تاریخ')+date('to','تا تاریخ'))+'<button class="s" onclick="flt={};render()">حذف فیلترها</button></div>';
}
function dash(){
 const now=today(),month=now.slice(0,7),mine=db.docs.filter(d=>npd(d.date).startsWith(month)),zero=db.items.filter(i=>stock(i)<=0);
 const kpi=(t,n)=>`<div>${t}<b>${fa(n)}</b></div>`;
 const box=(t,a)=>`<div class="card"><b>${t}</b>${a.join('')||'<div>موردی نیست.</div>'}</div>`;
 const name=d=>esc((find(d.code,d.wh)||{}).name);
 const max=Math.max(1,...Object.keys(W).map(w=>mine.filter(d=>d.wh===w).length));
 const top={};mine.filter(d=>d.type==='out').forEach(d=>{const k=d.wh+'|'+d.code;(top[k]=top[k]||{d,n:0}).n++});
 return `<button class="s" onclick="go('home')">→ بازگشت</button><h3>داشبورد</h3><div class="kpi">${kpi('کل اقلام',db.items.length)+kpi('اقلام تمام‌شده',zero.length)+kpi('رسیدهای این ماه',mine.filter(d=>d.type==='in').length)+kpi('حواله‌های این ماه',mine.filter(d=>d.type==='out').length)}</div>`
 +box('گردش انبارها در این ماه',Object.entries(W).map(([w,[t]])=>{const n=mine.filter(d=>d.wh===w).length;return `<div>${t}: ${fa(n)} سند<div class="bar" style="width:${n/max*100}%"></div></div>`}))
 +box('پرمصرف‌ترین کالاها (تعداد حواله)',Object.values(top).sort((a,b)=>b.n-a.n).slice(0,5).map(x=>`<div>${name(x.d)}: <b>${fa(x.n)}</b></div>`))
 +box('کالاهای تمام‌شده',zero.slice(0,10).map(i=>`<div>${esc(i.name)} (${W[i.wh][0]})</div>`))
 +box('آخرین اسناد',db.docs.slice(-5).reverse().map(d=>`<div>${T[d.type]}: ${name(d)}، ${fa(d.qty)} ${esc(d.unit??(find(d.code,d.wh)||{}).unit)}</div>`));
}
const tick=()=>{const p={},d=new Date;new Intl.DateTimeFormat('fa-IR-u-ca-persian',{timeZone:'Asia/Tehran',weekday:'long',day:'numeric',month:'long',year:'numeric'}).formatToParts(d).forEach(x=>p[x.type]=x.value);$('#clock').innerHTML=`${p.weekday}، ${p.day} ${p.month} ${p.year}<br>${d.toLocaleTimeString('fa-IR',{timeZone:'Asia/Tehran'})}`};
const MONTHS='فروردین اردیبهشت خرداد تیر مرداد شهریور مهر آبان آذر دی بهمن اسفند'.split(' ');
const jf=new Intl.DateTimeFormat('en-US-u-ca-persian',{timeZone:'UTC',year:'numeric',month:'2-digit',day:'2-digit'});
const jal=d=>{const p={};jf.formatToParts(d).forEach(x=>p[x.type]=x.value);return `${p.year}/${p.month}/${p.day}`};
const pad=n=>String(n).padStart(2,'0');
let calInput,cy,cm;
function openCal(el){calInput=el;[cy,cm]=(el.value||today()).split('/').map(Number);drawCal()}
function drawCal(){
 const target=`${cy}/${pad(cm)}/01`,d=new Date(Date.UTC(cy+621,2,21,12)+(cm<=7?(cm-1)*31:(cm-1)*30+6)*864e5);
 while(jal(d)>target)d.setUTCDate(d.getUTCDate()-1);
 while(jal(d)<target)d.setUTCDate(d.getUTCDate()+1);
 const len=cm<=6?31:cm<12?30:+jal(new Date(+d+29*864e5)).split('/')[1]===12?30:29;
 let h=[...'شیدسچپج'].map(x=>`<b>${x}</b>`).join('')+'<span></span>'.repeat((d.getUTCDay()+1)%7);
 for(let n=1;n<=len;n++){const v=`${cy}/${pad(cm)}/${pad(n)}`;h+=`<button type="button" class="${v===calInput.value?'':'s'}" onclick="pick('${v}')">${fa(n)}</button>`}
 $('#cal').innerHTML=`<div><div class="row"><button class="s" onclick="move(-12)">سال قبل</button><button class="s" onclick="move(12)">سال بعد</button></div><div class="row"><button class="s" onclick="move(-1)">ماه قبل</button><b style="text-align:center;align-self:center">${MONTHS[cm-1]} ${String(cy).replace(/\d/g,x=>'۰۱۲۳۴۵۶۷۸۹'[x])}</b><button class="s" onclick="move(1)">ماه بعد</button></div><div class="days">${h}</div><div class="row"><button onclick="pick(today())">امروز</button><button class="s" onclick="$('#cal').hidden=true">بستن</button></div></div>`;
 $('#cal').hidden=false;
}
function move(n){const t=cy*12+cm-1+n;cy=Math.floor(t/12);cm=t%12+1;drawCal()}
function pick(v){calInput.value=v;$('#cal').hidden=true;calInput.dispatchEvent(new Event('change'))}
setInterval(tick,1000);tick();render();
navigator.storage?.persist?.();
if('serviceWorker'in navigator)navigator.serviceWorker.register('sw.js');
