
const el=id=>document.getElementById(id),fmt=x=>Math.round(x).toLocaleString('id-ID'),rp=x=>'Rp '+fmt(x)
let data=[],shown=[],header
const clean=x=>String(x??'').trim(),key=x=>clean(x).toUpperCase()
function load(b,n){
let read=name=>{if(!b.Sheets[name])throw Error('Lembar '+name+' tidak ditemukan.');return XLSX.utils.sheet_to_json(b.Sheets[name],{header:1,defval:'',range:0})}
let a=read('Usulan'),h=read('Harga Satuan'),catalog=read('Katalog AO'),prices=new Map(),issues=[],codes=new Map(catalog.slice(1).map(r=>[key(r[0]),key(r[1])]))
if(key(a[0][12])!=='ID HARGA'||key(h[0][3])!=='HARGA MDU'||key(a[0][6])!=='PEKERJAAN')throw Error('Periksa susunan kolom Template-Usulan-2027.xlsx.')
let valid=new Set(read('Panduan').slice(1).filter(r=>['AI','AO'].includes(key(r[0]))&&key(r[2])).map(r=>key(r[0])+'|'+key(r[2])))
if(!valid.size)throw Error('Daftar kategori pada Panduan kosong.')
header=a[0].slice(0,13);data=[]
h.slice(1).forEach((r,i)=>{let id=key(r[0]);if(!id){if(r.slice(1,6).some(x=>clean(x)))issues.push('Harga Satuan '+(i+2)+' • ID kosong');return}
let parts=r.slice(3,6);if(prices.has(id)||!key(r[2])||parts.length!==3||parts.some(x=>!Number.isInteger(x)||x<0)){prices.set(id,null);issues.push('Harga Satuan '+(i+2)+' • '+id+' ganda atau data harga tidak valid');return}prices.set(id,[key(r[2]),parts])})
let skip=0
a.slice(1).forEach((r,i)=>{if(!r.slice(2,13).some(x=>clean(x)))return
let [year,t,c,k,u,p,j,l,why,prk,v,s,id]=r.map(clean),price=prices.get(key(id)),err=[]
if(year!=='2027'||!['AO','AI'].includes(key(t)))err.push('tahun atau jenis')
if(!valid.has(key(t)+'|'+key(c)))err.push('kategori tidak sesuai dengan Jenis '+t)
if(!j||!u||!c||!/^P[123]$/i.test(p))err.push('pekerjaan, unit, kategori atau prioritas')
if(typeof r[10]!=='number'||r[10]<=0)err.push('volume')
if(!price)err.push('ID Harga '+(id||'kosong')+' tidak tersedia atau tidak valid')
else if(price[0]!==key(s))err.push('satuan berbeda')
if(err.length){skip++;issues.push('Usulan '+(i+2)+' dilewati • '+err.join(', '));return}
if(key(t)==='AO'&&(!k||codes.get(key(k))!==key(c)))issues.push('Usulan '+(i+2)+' tetap dihitung • periksa kode dan kategori AO')
let z=price[1].map(x=>r[10]*x);data.push([i+2,j,u,c,z.reduce((a,b)=>a+b,0),key(t),key(p),l,id,r[10],s,...z,r.slice(0,13)])})
for(let [id,i,label] of [['type',5,'jenis'],['prio',6,'prioritas'],['u',2,'unit'],['c',3,'kategori']])el(id).replaceChildren(new Option('Semua '+label,''),...Array.from(new Set(data.map(r=>r[i]))).sort().map(x=>new Option(x,x)))
el('name').textContent=n;el('note').textContent=data.length+' usulan dihitung  •  '+skip+' dilewati  •  Volume × (MDU + ACC + jasa)'
el('issues').hidden=!issues.length;el('bad').textContent=issues.length+' catatan pemeriksaan';el('errors').textContent=issues.join('\n')
el('app').hidden=false;el('start').hidden=true;el('msg').textContent='';reset()}
function reset(){for(let id of ['type','prio','u','c','q'])el(id).value='';categories()}
function draw(){shown=data.filter(r=>(!el('type').value||r[5]===el('type').value)&&(!el('prio').value||r[6]===el('prio').value)&&(!el('u').value||el('u').value===r[2])&&(!el('c').value||el('c').value===r[3])&&r[1].toLowerCase().includes(el('q').value.toLowerCase())).sort((a,b)=>b[4]-a[4]);let sum=shown.reduce((s,r)=>s+r[4],0);el('total').textContent=shown.length?rp(sum):'—';el('count').textContent=fmt(shown.length);el('avg').textContent=shown.length?rp(sum/shown.length):'—';el('parts').textContent=['MDU','ACC','Jasa'].map((n,i)=>n+'   '+rp(shown.reduce((a,r)=>a+r[11+i],0))).join('　 •　 ');el('save').disabled=!shown.length;
['units','cats'].forEach((id,k)=>{let g=new Map(),box=el(id);box.replaceChildren();for(let r of shown)g.set(r[k+2],(g.get(r[k+2])||0)+r[4]);let max=Math.max(1,...Array.from(g.values(),Math.abs));for(let [x,y] of [...g].sort((a,b)=>b[1]-a[1])){let d=document.createElement('div');d.innerHTML='<div class=pair><span></span><strong></strong></div><div class=bar><i></i></div>';d.querySelector('span').textContent=x;d.querySelector('strong').textContent=rp(y);d.querySelector('i').style.cssText='width:'+Math.abs(y)/max*100+'%;background:'+(y<0?'#cf593a':k?'#337bb2':'#009988');box.append(d)}});el('body').replaceChildren();for(let r of shown.slice(0,500)){let tr=el('body').insertRow();[...r.slice(0,4),...r.slice(5,11),fmt(r[4])].forEach(x=>tr.insertCell().textContent=x)}el('footer').textContent=shown.length>500?'Menampilkan 500 nilai terbesar. Unduh untuk seluruh hasil.':shown.length?'Diurutkan dari nilai terbesar. Nomor baris mengacu pada lembar sumber.':'Tidak ada data yang sesuai. Periksa filter dan kolom.'}

el('sync').onsubmit=async e=>{
e.preventDefault();let status=el('status'),dl=el('dl'),url=new URL(el('url').value),m=url.pathname.match(/^\/spreadsheets\/(?:u\/\d+\/)?d\/([a-zA-Z0-9_-]{10,})(?:\/|$)/)
dl.hidden=true
if(url.origin!=='https://docs.google.com'||!m){status.textContent='Gunakan tautan standar Google Sheets dari menu Bagikan.';return}
let link='https://docs.google.com/spreadsheets/d/'+m[1]+'/export?format=xlsx'
dl.href=link;status.textContent='Mengambil data…'
for(let id of ['go','url','file','demo'])el(id).disabled=true
try{
let res=await fetch(link,{credentials:'omit',cache:'no-store',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(25000)})
if(!res.ok)throw Error()
let buf=await res.arrayBuffer()
if(new Uint8Array(buf)[0]!==80)throw Error()
load(XLSX.read(buf),'Google Sheets • '+m[1].slice(-6)+' • '+new Date().toLocaleString('id-ID'))
status.textContent='Data berhasil diperbarui. Klik Perbarui data lagi setelah mengedit spreadsheet.'
}catch(ex){dl.hidden=false;status.textContent='Pembaruan gagal. Periksa izin baca dan empat lembar template. Jika browser memblokir akses, unduh Excel lalu buka file tersebut. Data sebelumnya tetap ditampilkan bila tersedia.'}
finally{for(let id of ['go','url','file','demo'])el(id).disabled=false}
}
el('url').oninput=()=>{el('status').textContent='';el('dl').hidden=true}
el('file').onchange=async e=>{let f=e.target.files[0];if(!f)return;el('status').textContent='';el('dl').hidden=true;try{load(XLSX.read(await f.arrayBuffer()),f.name)}catch(err){el('msg').textContent='Gagal membaca file. '+err.message;el('app').hidden=true;el('start').hidden=false}e.target.value=''}
el('demo').onclick=async()=>{
 try{const response=await fetch('./Contoh-Simulasi.xlsx');if(!response.ok)throw Error();load(XLSX.read(await response.arrayBuffer()),'SIMULASI • Data fiktif');el('status').textContent='';el('dl').hidden=true}
 catch{el('msg').textContent='Pilih Buka Excel lalu buka Contoh-Simulasi.xlsx dari paket.'}
}
for(let id of ['prio','u','c','q'])el(id).oninput=draw;
function categories(){let t=el('type').value;el('c').replaceChildren(new Option('Semua kategori',''),...Array.from(new Set(data.filter(r=>!t||r[5]===t).map(r=>r[3]))).sort().map(x=>new Option(x,x)));draw()}
el('type').oninput=categories;el('reset').onclick=reset
el('save').onclick=()=>{let b=XLSX.utils.book_new();XLSX.utils.book_append_sheet(b,XLSX.utils.aoa_to_sheet([['Baris',...header,'Total MDU','Total ACC','Total jasa','Anggaran (Rp)'],...shown.map(r=>[r[0],...r[14],...r.slice(11,14),r[4]])]),'Rincian');XLSX.writeFile(b,'Rincian-Usulan-2027.xlsx')}
