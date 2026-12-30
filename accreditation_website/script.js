const KEY='accreditation-v1',$=id=>document.getElementById(id),ORGS=[...new Set(BASE.map(p=>p.org))];
const esc=s=>String(s).replace(/[&<>"]/g,c=>'&#'+c.charCodeAt(0)+';');
const WORD={A:'Accredited',X:'Absent','':'Pending'};
let S={marks:{},added:[]},sel='',open={},blocked=false;
function load(){try{const v=localStorage.getItem(KEY);if(v)S=JSON.parse(v)}catch(e){blocked=true;$('saved').textContent='Warning: saved records cannot be read. Export before closing.'}}
function save(){if(blocked)return;try{localStorage.setItem(KEY,JSON.stringify(S))}catch(e){$('saved').textContent='Warning: saving failed. Export to Excel now.'}}
const all=()=>BASE.concat(S.added).map(p=>({...p,...(S.marks[p.id]||{s:'',at:''})})).sort((a,b)=>a.name.localeCompare(b.name));
const say=t=>$('msg').textContent=t;
const digits=s=>s.replace(/\D/g,'').replace(/^234/,'0');
function match(p){const q=$('q').value.trim().toLowerCase();if(!q)return true;const d=digits(q);return (p.name+' '+p.org+' '+(p.em||'')).toLowerCase().includes(q)||(d&&/^[\d\s+()-]+$/.test(q)&&p.ph.includes(d))}
function radios(p,g){const lock=p.s&&!open[p.id];return ['A','X'].map(v=>`<label><input type="radio" class="${v=='X'?'n':''}" name="${g}${p.id}" data-id="${p.id}" value="${v}" ${p.s==v?'checked':''} ${lock?'disabled':''}> ${WORD[v]}</label>`).join('')+(p.s?(lock?`<button data-fix="${p.id}">Correct</button>`:`<button data-clear="${p.id}">Reset to pending</button>`):'')}
const cls=p=>p.s=='A'?'ok':p.s=='X'?'no':'';
function draw(){
const P=all(),n=(a,s)=>a.filter(p=>p.s==s).length;
$('tot').innerHTML=[['Participants',P.length],['Accredited',n(P,'A')],['Absent',n(P,'X')],['Pending',n(P,'')]].map(x=>`<div>${x[0]}<b>${x[1]}</b></div>`).join('');
$('orgs').innerHTML=ORGS.map(o=>{const a=P.filter(p=>p.org==o),y=n(a,'A'),x=n(a,'X'),w=v=>100*v/a.length+'%';return `<div><strong>${esc(o)}</strong>: ${y} of ${a.length} accredited (${Math.round(100*y/a.length)}%), ${x} absent, ${n(a,'')} pending</div><div class="bar"><i style="width:${w(y)}"></i><u style="width:${w(x)}"></u></div>`}).join('');
const m=P.filter(match);
$('pick').innerHTML=`<option value="">Choose a participant (${m.length})</option>`+m.map(p=>`<option value="${p.id}">${esc(p.name)}${p.s?' ('+WORD[p.s]+')':''}</option>`).join('');
$('pick').value=m.some(p=>p.id==sel)?sel:'';
const p=m.find(p=>p.id==sel);
$('one').innerHTML=p?`<table><tr class="${cls(p)}"><td><strong>${esc((p.t+' '+p.name).trim())}</strong><br>${esc(p.org)}${p.em?'<br>'+esc(p.em):''}${p.res?'<br>Lives in: '+esc(p.res):''}<br>${esc(p.lga||'LGA not given')} | ${esc(p.ph||'No phone number')}${p.ph&&P.filter(x=>x.ph==p.ph).length>1?'<br><em>Phone number shared with another record. Confirm identity.</em>':''}${p.s?`<br>Marked ${WORD[p.s].toLowerCase()} at ${esc(p.at)}`:''}<td>${radios(p,'one')}</tr></table>`:'';
const f=$('f').value;
$('list').innerHTML=m.filter(p=>f=='all'||p.s==f).map(p=>`<tr class="${cls(p)}"><td>${esc(p.name)}<td>${esc(p.org)}<td>${esc(p.lga)}<td>${esc(p.ph)}<td>${radios(p,'row')}</tr>`).join('')||'<tr><td colspan="5">No matching records.</tr>';
}
document.addEventListener('change',e=>{const t=e.target;
if(t.type=='radio'){load();const id=t.dataset.id,old=S.marks[id];
if(old&&!open[id]){say('Already marked '+WORD[old.s].toLowerCase()+' at '+old.at+'. Press Correct to change it.')}
else{S.marks[id]={s:t.value,at:new Date().toLocaleString('en-GB')};delete open[id];save();say(all().find(p=>p.id==id).name+': '+WORD[t.value].toLowerCase()+'.')}
draw()}
if(t.id=='pick'){sel=t.value;say('');draw()}
if(t.id=='f')draw()});
document.addEventListener('click',e=>{const d=e.target.dataset;
if(d.fix){open[d.fix]=1;say('Choose the correct mark, or reset to pending.');draw()}
if(d.clear){load();delete S.marks[d.clear];delete open[d.clear];save();say('Reset to pending.');draw()}});
$('q').oninput=()=>{const m=all().filter(match);if($('q').value&&m.length==1)sel=m[0].id;draw()};
$('ao').innerHTML=ORGS.map(o=>`<option>${esc(o)}</option>`).join('');
$('add').onclick=()=>{load();const name=$('an').value.trim().replace(/\s+/g,' '),ph=digits($('ap').value);
if(!name){say('Enter a name for the walk-in.');return $('msg').scrollIntoView()}
const d=all().find(p=>p.name.toLowerCase()==name.toLowerCase());
if(d){sel=d.id;say('That name is already registered. It is selected here.')}else{sel='w'+Date.now();S.added.push({id:sel,t:'',name,org:$('ao').value,lga:$('al').value.trim(),ph});save();say(name+' added.')}
$('q').value='';$('an').value=$('ap').value=$('al').value='';draw();$('msg').scrollIntoView()};
// minimal .xlsx writer (uncompressed zip), works offline
const CRC=[...Array(256)].map((_,n)=>{for(let k=0;k<8;k++)n=n&1?0xedb88320^(n>>>1):n>>>1;return n>>>0});
function zip(files){const enc=new TextEncoder,out=[],dir=[];let off=0;
const le=(...a)=>new Uint8Array(a.flatMap(([v,n])=>[...Array(n)].map((_,i)=>(v>>>8*i)&255)));
for(const [name,text] of files){const nm=enc.encode(name),b=enc.encode(text);let c=~0;for(const x of b)c=CRC[(c^x)&255]^(c>>>8);c=~c>>>0;
const com=[[20,2],[0,2],[0,2],[0,2],[33,2],[c,4],[b.length,4],[b.length,4],[nm.length,2],[0,2]];
const h=le([0x04034b50,4],...com);out.push(h,nm,b);dir.push(le([0x02014b50,4],[20,2],...com,[0,2],[0,2],[0,2],[0,4],[off,4]),nm);off+=h.length+nm.length+b.length}
const size=dir.reduce((s,a)=>s+a.length,0);return new Blob([...out,...dir,le([0x06054b50,4],[0,4],[files.length,2],[files.length,2],[size,4],[off,4],[0,2])])}
function sheet(rows){return '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="1" width="36" customWidth="1"/><col min="2" max="9" width="24" customWidth="1"/></cols><sheetData>'+rows.map(r=>'<row>'+r.map(v=>typeof v=='number'?`<c><v>${v}</v></c>`:`<c t="inlineStr"><is><t>${esc(v)}</t></is></c>`).join('')+'</row>').join('')+'</sheetData></worksheet>'}
$('xl').onclick=()=>{load();const P=all(),ns='http://schemas.openxmlformats.org/',rt=ns+'officeDocument/2006/relationships',ct='application/vnd.openxmlformats-officedocument.spreadsheetml.';
const rec=[['Name','Title','Organisation','LGA','Phone','Status','Marked at','Email','LGA of residence'],...P.map(p=>[p.name,p.t,p.org,p.lga,p.ph,WORD[p.s],p.at,p.em||'',p.res||''])];
const sum=[['Organisation','Registered','Accredited','Absent','Pending'],...ORGS.map(o=>{const a=P.filter(p=>p.org==o);return[o,a.length,...['A','X',''].map(s=>a.filter(p=>p.s==s).length)]})];
const file=zip([['[Content_Types].xml',`<Types xmlns="${ns}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}sheet.main+xml"/>${[1,2].map(i=>`<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="${ct}worksheet+xml"/>`).join('')}</Types>`],
['_rels/.rels',`<Relationships xmlns="${ns}package/2006/relationships"><Relationship Id="r1" Type="${rt}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
['xl/workbook.xml',`<workbook xmlns="${ns}spreadsheetml/2006/main" xmlns:r="${rt}"><sheets><sheet name="Records" sheetId="1" r:id="r1"/><sheet name="Summary" sheetId="2" r:id="r2"/></sheets></workbook>`],
['xl/_rels/workbook.xml.rels',`<Relationships xmlns="${ns}package/2006/relationships">${[1,2].map(i=>`<Relationship Id="r${i}" Type="${rt}/worksheet" Target="worksheets/sheet${i}.xml"/>`).join('')}</Relationships>`],
['xl/worksheets/sheet1.xml',sheet(rec)],['xl/worksheets/sheet2.xml',sheet(sum)]]);
const a=document.createElement('a');a.href=URL.createObjectURL(file);a.download='accreditation_records.xlsx';a.click();say('Excel file saved to your downloads.')};
addEventListener('storage',()=>{load();draw()});
load();draw();
