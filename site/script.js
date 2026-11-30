const $=s=>document.querySelector(s);
const el=(t,a={},...c)=>{const e=document.createElement(t);for(const k in a)k==='class'?e.className=a[k]:e.setAttribute(k,a[k]);for(const x of c.flat())if(x!=null)e.append(x);return e};
const fmt=ms=>new Intl.DateTimeFormat('vi-VN',{timeZone:'Asia/Ho_Chi_Minh',dateStyle:'short',timeStyle:'short'}).format(new Date(ms));
let C={contestants:[]},votes={},offset=0,q='',st='',loaded=false,updated=0;
const now=()=>Date.now()+offset;
const label=c=>`${c.number} - ${c.name}`;
const num=(a,b)=>String(a.number).localeCompare(String(b.number),'vi',{numeric:true});

function status(){
  if(!loaded)return{k:'load',l:'Đang tải…'};
  const a=Date.parse(C.start),b=Date.parse(C.end),n=now();
  if(isNaN(a)||isNaN(b))return{k:'unset',l:'Chưa thiết lập lịch bình chọn'};
  if(n>=b)return{k:'closed',l:'Cổng bình chọn đã đóng'};
  if(n<a)return{k:'upcoming',l:'Sắp mở bình chọn',t:a};
  return{k:'open',l:'Đang mở bình chọn',t:b};
}
function link(c){
  if(!C.formUrl||C.formUrl.startsWith('DÁN'))return null;
  if(!C.formEntryId)return C.formUrl;
  const u=new URL(C.formUrl);u.searchParams.set('usp','pp_url');u.searchParams.set('entry.'+C.formEntryId,label(c));return u.href;
}
function embedUrl(c,embed){
  const u=new URL(C.formUrl);u.search='';if(embed)u.searchParams.set('embedded','true');
  if(C.formEntryId){u.searchParams.set('usp','pp_url');u.searchParams.set('entry.'+C.formEntryId,label(c))}
  return u.href;
}
function voteBtn(c,s,href){
  const ok=s.k==='open'&&href;
  const b=el('button',{type:'button',class:'btn'+(ok?'':' off')},s.k==='open'?'BÌNH CHỌN':s.k==='upcoming'?'Chưa mở bình chọn':'Đã đóng bình chọn');
  if(ok)b.addEventListener('click',()=>openVote(c));else b.disabled=true;
  return b;
}
function openVote(c){
  const close=()=>{m.remove();document.removeEventListener('keydown',esc)};
  const esc=e=>{if(e.key==='Escape')close()};
  const fr=el('iframe',{src:embedUrl(c,true),title:'Biểu mẫu bình chọn',loading:'lazy'});
  const m=el('div',{class:'modal',role:'dialog','aria-modal':'true'},
    el('div',{class:'mbox'},
      el('div',{class:'mbar'},el('b',{},'Bình chọn cho '+c.name),el('button',{type:'button',class:'x','aria-label':'Đóng'},'✕')),
      fr,
      el('p',{class:'mfoot'},'Không hiển thị hoặc cần đăng nhập? ',el('a',{href:embedUrl(c,false),target:'_blank',rel:'noopener'},'Mở biểu mẫu ở tab mới'))));
  m.querySelector('.x').addEventListener('click',close);
  m.addEventListener('click',e=>{if(e.target===m)close()});
  document.addEventListener('keydown',esc);document.body.append(m);
}
function render(){
  const s=status();st=s.k;
  const b=$('#badge');b.textContent=s.l;b.className='badge '+s.k;
  $('#when').textContent=s.k==='unset'||s.k==='load'?'':`Từ ${fmt(Date.parse(C.start))} đến ${fmt(Date.parse(C.end))} (giờ Việt Nam)`;
  const k=q.trim().toLowerCase();
  const list=C.contestants.filter(c=>!k||String(c.number).toLowerCase().includes(k)||c.name.toLowerCase().includes(k)).sort(num);
  const g=$('#grid');g.replaceChildren();
  if(!list.length)g.append(el('p',{class:'empty'},loaded?(C.contestants.length?'Không có thí sinh phù hợp với từ khóa.':'Danh sách thí sinh sẽ được công bố sớm.'):'Đang tải danh sách…'));
  list.forEach(c=>{
    const ph=el('div',{class:'ph'},'Chưa có ảnh',el('span',{class:'sbd'},'SBD '+c.number));
    if(c.photo){const im=el('img',{src:c.photo,alt:'Ảnh chân dung '+c.name,loading:'lazy'});im.onload=()=>{ph.firstChild.remove();ph.prepend(im)};}
    const href=link(c),v=votes[label(c)];
    g.append(el('article',{class:'card'},ph,el('div',{class:'cb'},el('h3',{},c.name),el('p',{class:'cls'},c.className||''),el('p',{class:'bio'},c.bio||''),
      v!=null?el('div',{class:'n'},v.toLocaleString('vi-VN'),el('small',{},' lượt bình chọn')):'',
      voteBtn(c,s,href))));
  });
  const r=$('#rank');r.replaceChildren();
  [...C.contestants].sort((x,y)=>(votes[label(y)]||0)-(votes[label(x)]||0)||num(x,y)).forEach((c,i)=>
    r.append(el('li',{},el('span',{class:'pos'},String(i+1)),el('span',{class:'nm'},c.name,el('small',{},`SBD ${c.number} · ${c.className||''}`)),el('b',{},votes[label(c)]!=null?votes[label(c)].toLocaleString('vi-VN'):'–'))));
  if(loaded&&!C.contestants.length)r.append(el('p',{class:'empty'},'Chưa có dữ liệu.'));
  $('#upd').textContent=updated?`Cập nhật lúc ${fmt(updated)}. Số liệu làm mới mỗi phút.`:(C.resultsCsvUrl?'':'Bảng xếp hạng sẽ hiển thị khi Ban tổ chức kết nối dữ liệu.');
  tick();
}
function tick(){
  const s=status();if(s.k!==st){render();return}
  const cd=$('#cd');cd.replaceChildren();
  if(s.t){const t=Math.max(0,Math.floor((s.t-now())/1e3));
    [['Ngày',Math.floor(t/86400)],['Giờ',Math.floor(t%86400/3600)],['Phút',Math.floor(t%3600/60)],['Giây',t%60]].forEach(([l,v])=>cd.append(el('span',{},el('b',{},String(v).padStart(2,'0')),el('i',{},l))));}
}
function parseCsv(t){const rows=[];let r=[],f='',q=false;for(let i=0;i<t.length;i++){const c=t[i];
  if(q){if(c==='"'&&t[i+1]==='"'){f+='"';i++}else if(c==='"')q=false;else f+=c}
  else if(c==='"')q=true;else if(c===','){r.push(f);f=''}else if(c==='\n'){r.push(f);rows.push(r);r=[];f=''}else if(c!=='\r')f+=c}
  if(f||r.length){r.push(f);rows.push(r)}return rows}
async function loadVotes(){
  if(!C.resultsCsvUrl)return;
  try{const u=C.resultsCsvUrl+(C.resultsCsvUrl.includes('?')?'&':'?')+'t='+Date.now();
    const rows=parseCsv(await (await fetch(u)).text());const v={};
    rows.slice(1).forEach(r=>{if(r[0])v[r[0].trim()]=Number(r[1])||0});votes=v;updated=now();render()}catch{}
}
(async()=>{
  $('#q').addEventListener('input',e=>{q=e.target.value;render()});
  try{C=await (await fetch('config.json',{cache:'no-store'})).json()}catch{}
  loaded=true;
  const im=$('#logoimg');im.onload=()=>{im.hidden=false;$('#logotxt').hidden=true};im.src=C.logo||'logo.png';
  try{const r=await fetch(location.href,{method:'HEAD',cache:'no-store'});const d=r.headers.get('date');if(d)offset=new Date(d)-Date.now()}catch{}
  render();loadVotes();setInterval(loadVotes,60000);setInterval(tick,1000);
})();
