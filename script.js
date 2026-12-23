const $=id=>document.getElementById(id),PX=300/2.54;
let data=[{s:'Contoh',d:'SENIN',r:[{t:570,c:'001',v:'Sukasirna',n:25},{t:600,c:'002',v:'Hegarmanah',n:18},{t:660,c:'003',v:'Mekarjaya',n:30}]}],real=false;
const mins=v=>{if(typeof v=='number')return Math.round(v%1*1440);const m=String(v??'').match(/(\d{1,2})[:.](\d{2})/);return m?+m[1]*60+ +m[2]:null};
const hm=m=>String(Math.floor(m/60)%24).padStart(2,'0')+'.'+String(m%60).padStart(2,'0');

function parse(wb){
  const re={d:/meeting\s*day|^hari$/i,s:/officer|staf|petugas/i,c:/center\s*id|kode/i,t:/^(time|jam|waktu)/i,n:/total\s*member|anggota/i,v:/desa/i},map=new Map;
  for(const sn of wb.SheetNames){
    const a=XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1,defval:''});
    const base=XLSX.utils.decode_range(wb.Sheets[sn]['!ref']||'A1').s.r;
    let col,i=0,day='',staf='';
    for(;i<a.length&&!col;i++){
      const m={};a[i].forEach((x,j)=>{for(const k in re)if(!(k in m)&&re[k].test(String(x).trim()))m[k]=j});
      if(['d','s','c','v','n'].every(k=>k in m))col=m;
    }
    if(!col)continue;
    for(;i<a.length;i++){
      const r=a[i],g=k=>String(r[col[k]]??'').split('\n')[0].trim();
      if(/total/i.test(g('s'))||/total/i.test(g('d'))){staf='';continue}
      if(g('d'))day=g('d').toUpperCase();
      if(g('s'))staf=g('s');
      if(!g('c')||!staf||!day)continue;
      const key=staf+'|'+day;
      if(!map.has(key))map.set(key,{s:staf,d:day,r:[]});
      map.get(key).r.push({b:base+i+1,c:g('c').replace(/^C-\s*/i,''),v:g('v'),n:g('n')||'-',t:'t'in col?mins(r[col.t]):null});
    }
  }
  return [...map.values()];
}

const ov=new Map,key=(g,x)=>g.s+'|'+g.d+'|'+x.c;
function slots(g){
  const start=mins($('start').value)??570,step=Math.max(1,+$('step').value||30);
  const N=Math.max(1,Math.floor(+$('rows').value)||8),out=Array.from({length:N},()=>[]),bad=[];
  for(const x of g.r){
    const i=(x.t-start)/step;
    const why=x.t==null?'Jam kosong atau tidak terbaca':i<0?'Lebih awal dari Waktu awal':!Number.isInteger(i)?'Tidak pas dengan Selisih waktu':i>=N?'Melewati baris terakhir':'';
    if(why)bad.push([g,x,why]);else out[i].push(x);
  }
  for(const a of out)if(a.length>1)for(const x of a)bad.push([g,x,'Bentrok, '+a.length+' center di jam yang sama']);
  return{out,bad,start,step};
}

function draw(g,cv){
  const cm=(id,d)=>Math.min(50,Math.max(2,+$(id).value||d));
  const W=Math.round(cm('w',10)*PX),H=Math.round(cm('h',8)*PX),s=slots(g);
  const rows=s.out.map((a,i)=>[hm((a.length==1?ov.get(key(g,a[0])):null)??s.start+i*s.step),a.map(x=>x.c+' - '+x.v).join(' / ')||'-',a.map(x=>x.n).join(' / ')||'-']);
  cv.width=W;cv.height=H;
  const c=cv.getContext('2d'),lw=Math.max(2,Math.round(W*.001)),rh=(H-lw)/rows.length,xs=[0,.17,.78,1].map(p=>lw/2+p*(W-lw));
  c.fillStyle='#fff';c.fillRect(0,0,W,H);
  c.fillStyle='#f8caca';s.out.forEach((a,i)=>{if(a.length>1)c.fillRect(0,lw/2+i*rh,W,rh)});
  c.fillStyle=c.strokeStyle='#000';c.lineWidth=lw;c.textBaseline='middle';
  rows.forEach((r,i)=>r.forEach((t,j)=>{
    const cw=xs[j+1]-xs[j],pad=cw*.04,left=j==1;
    let f=rh*.55;const font=()=>c.font=f+'px Arial';font();
    const tw=c.measureText(t).width;if(tw>cw-2*pad){f*=(cw-2*pad)/tw;font()}
    c.textAlign=left?'left':'center';
    c.fillText(t,left?xs[j]+pad:xs[j]+cw/2,lw/2+(i+.5)*rh);
  }));
  c.beginPath();
  for(let i=0;i<=rows.length;i++){const y=lw/2+i*rh;c.moveTo(0,y);c.lineTo(W,y)}
  xs.forEach(x=>{c.moveTo(x,0);c.lineTo(x,H)});
  c.stroke();
  return s;
}

const crc=b=>{let c=~0;for(const x of b){c^=x;for(let k=0;k<8;k++)c=c>>>1^(0xedb88320&-(c&1))}return~c>>>0};
async function png(cv){
  const blob=await new Promise(r=>cv.toBlob(r,'image/png'));
  if(!blob)throw{message:'Ukuran gambar terlalu besar. Kecilkan lebar atau tinggi.'};
  const b=new Uint8Array(await blob.arrayBuffer()),p=new Uint8Array(21),v=new DataView(p.buffer);
  v.setUint32(0,9);p.set([112,72,89,115],4);v.setUint32(8,11811);v.setUint32(12,11811);p[16]=1;
  v.setUint32(17,crc(p.subarray(4,17)));
  return new Blob([b.subarray(0,33),p,b.subarray(33)],{type:'image/png'});
}
const fname=g=>(g.s+'_'+g.d[0]+g.d.slice(1).toLowerCase()).replace(/[\\/:*?"<>|]+/g,'').replace(/\s+/g,'_')+'.png';

async function save(filename,blob){
  const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=filename;a.click();
  setTimeout(()=>URL.revokeObjectURL(a.href),1e4);
}
const current=()=>data[$('pick').selectedIndex]||data[0];
let bad=[];
const ready=()=>real&&!bad.length;
function show(){
  draw(current(),$('cv'));
  bad=real?data.flatMap(g=>slots(g).bad):[];
  $('warn').textContent=!real?'Contoh tampilan.':bad.length?`Proses digagalkan: ada ${bad.length} center yang tidak cocok. Pastikan ulang datanya, perbaiki Excel, lalu unggah lagi.`:'Semua jam cocok. Gambar siap diunduh.';
  $('el').textContent=ov.size?'Jam manual: '+[...ov].map(([k,t])=>{const[s,d,c]=k.split('|');return`${c} jadi ${hm(t)} (${s}, ${d})`}).join('; '):'';
  $('err').hidden=!bad.length;
  $('list').replaceChildren(...bad.map(([g,x,why])=>{const li=document.createElement('li');li.textContent=`Baris Excel ${x.b}: ${g.s}, ${g.d}, ${x.t==null?'tanpa jam':hm(x.t)}, ${x.c} - ${x.v}. ${why}.`;return li}));
  $('zip').disabled=$('one').disabled=!ready();
}
$('fit').onclick=()=>{
  const t=data.flatMap(g=>g.r.map(x=>x.t)).filter(x=>x!=null);if(!t.length)return;
  const a=Math.min(...t);
  $('start').value=hm(a).replace('.',':');
  $('rows').value=Math.ceil((Math.max(...t)-a)/(+$('step').value||30))+1;show()};
$('csv').onclick=()=>run(async()=>{
  const q=v=>'"'+String(v).replace(/"/g,'""')+'"';
  const rows=[['Baris Excel','Staf','Hari','Jam','Kode Center','Desa','Masalah'],...bad.map(([g,x,w])=>[x.b,g.s,g.d,x.t==null?'':hm(x.t),x.c,x.v,w])];
  await save('masalah_jadwal.csv',new Blob(['\ufeff'+rows.map(r=>r.map(q).join(';')).join('\n')]));
  return'Daftar masalah diunduh.';
});
async function run(job){
  $('zip').disabled=$('one').disabled=true;
  try{$('msg').textContent=await job()}
  catch(e){$('msg').textContent=e.code=='declined'?'Unduhan dibatalkan.':'Gagal: '+e.message}
  $('zip').disabled=$('one').disabled=!ready();
}
$('one').onclick=()=>run(async()=>{const g=current(),cv=document.createElement('canvas');draw(g,cv);await save(fname(g),await png(cv));return'Gambar diunduh.'});
$('zip').onclick=()=>run(async()=>{
  const z=new JSZip,cv=document.createElement('canvas'),list=data;
  for(let i=0;i<list.length;i++){
    $('msg').textContent=`Membuat gambar ${i+1} dari ${list.length}…`;
    if(!ready())throw{message:'Ada center yang tidak cocok. Periksa lalu ulangi.'};
    draw(list[i],cv);
    z.file(fname(list[i]),await png(cv));
  }
  await save('jadwal_center.zip',await z.generateAsync({type:'blob'}));
  return`${list.length} gambar diunduh.`;
});
$('file').onchange=async e=>{
  const f=e.target.files[0];if(!f)return;
  try{
    const g=parse(XLSX.read(await f.arrayBuffer()));
    if(!g.length)throw 0;
    data=g;real=true;codes();
    $('pick').replaceChildren(...g.map(x=>new Option(x.s+', '+x.d)));
    $('pick').disabled=false;
    $('info').textContent=`${f.name}: ${g.length} gambar, ${new Set(g.map(x=>x.s)).size} staf, ${g.reduce((n,x)=>n+x.r.length,0)} center.`;
    $('msg').textContent='';
  }catch{real=false;$('info').textContent='File tidak terbaca. Pastikan ada kolom Hari, Staf, Kode Center, Desa, dan Jumlah Anggota.'}
  e.target.value='';
  show();
};
const codes=()=>$('codes').replaceChildren(...data.flatMap(g=>g.r.map(x=>new Option(x.v+', '+g.s+', '+g.d,x.c))));
const bare=c=>c.replace(/^0+/,'');
function found(){
  const c=bare($('ec').value.trim());
  if(c)for(const g of[current(),...data]){const x=g.r.find(y=>bare(y.c)===c);if(x)return{g,x}}
}
function info(){
  const f=found();
  if(!f){$('ei').textContent=$('ec').value?'Kode center tidak ditemukan.':'';return}
  $('pick').selectedIndex=data.indexOf(f.g);show();
  if(!slots(f.g).out.some(a=>a.length==1&&a[0]===f.x)){$('ei').textContent='Jam center ini di Excel belum cocok, perbaiki dulu.';return}
  const t=ov.get(key(f.g,f.x))??f.x.t;
  $('et').value=hm(t).replace('.',':');
  $('ei').textContent=`${f.x.c} - ${f.x.v} (${f.g.s}, ${f.g.d}), jam di gambar ${hm(t)}.`;
}
$('ec').onchange=info;
$('ea').onclick=()=>{const f=found(),t=mins($('et').value);if(f&&t!=null)ov.set(key(f.g,f.x),t);info()};
$('er').onclick=()=>{const f=found();if(f)ov.delete(key(f.g,f.x));info()};
codes();
for(const id of['start','step','w','h','rows','pick'])$(id).oninput=show;
show();
