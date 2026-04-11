const DB='deep-zone-finder-db',STORE='countryData',PASSKEY='deep-zone-admin-pass-v2',AU_REMOTE_NOTE='Zone 4 remote area charge applicable: 1500/- or more.';
const DEFAULT_ADMIN_HASH='';
const PUBLIC_MODE_KEY='deep-zone-public-mode';
let isPublicMode=false;
const PUBLIC_DATA_FILES={
au:['australia.xlsx','Australia.xlsx','australia.xls','Australia.xls','data/australia.xlsx','data/Australia.xlsx','data/australia.xls','data/Australia.xls'],
nz:['newzealand.xlsx','new-zealand.xlsx','newzealand.xls','new-zealand.xls','nz.xlsx','nz.xls','data/newzealand.xlsx','data/new-zealand.xlsx','data/newzealand.xls','data/new-zealand.xls','data/nz.xlsx','data/nz.xls'],
us:['usa.xlsx','us.xlsx','USA.xlsx','usa.xls','us.xls','USA.xls','data/usa.xlsx','data/us.xlsx','data/USA.xlsx','data/usa.xls','data/us.xls','data/USA.xls'],
ca:['canada.xlsx','Canada.xlsx','canada.xls','Canada.xls','ca.xlsx','ca.xls','data/canada.xlsx','data/Canada.xlsx','data/canada.xls','data/Canada.xls','data/ca.xlsx','data/ca.xls']
};
const COUNTRY_ORDER=['au','nz','us','ca'];
const ZONE_COLORS={1:'#22c55e',2:'#3b82f6',3:'#8b5cf6',4:'#ef4444',5:'#f97316',6:'#14b8a6',7:'#eab308',8:'#f43f5e'};
let current='au',adminUnlocked=false,authStatus=false,passwordSet=false;
const dataStore={au:[],nz:[],us:[],ca:[]},pending={au:null,nz:null,us:null,ca:null},source={au:'empty',nz:'empty',us:'empty',ca:'empty'},savedCounts={au:0,nz:0,us:0,ca:0};

function escapeHtml(v){return String(v??'').replace(/[&<>"']/g,m=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]))}
function cellText(v){return String(v??'').trim()}
function nkey(v){return cellText(v).toLowerCase().replace(/[^a-z0-9]+/g,'')}
function digitsOnly(v){return String(v??'').replace(/\D+/g,'')}
function alphaNum(v){return String(v??'').toUpperCase().replace(/[^A-Z0-9]+/g,'')}
function zoneNo(v){const m=String(v??'').match(/\d+/);return m?Number(m[0]):NaN}
function noSvc(v){return['1','true','yes','y','x','no service','noservice','ns'].includes(cellText(v).toLowerCase())}
function hasDb(){return typeof indexedDB!=='undefined'}
function cname(c){return COUNTRY_CONFIG[c].name}
function gdata(c){return dataStore[c]||[]}
function sdata(c,d,s){dataStore[c]=d;source[c]=d.length?s:'empty';updateCard(c);updateSearchUi()}
function note(c,t){document.getElementById('note-'+c).textContent=t}
function padNumber(n,size){return String(n).padStart(size,'0')}
function normalizeAuPostcode(v,last){const digits=digitsOnly(v);return digits?digits.padStart(4,'0').slice(-4):(last||'')}
function normalizeNzPostcode(v,last){const digits=digitsOnly(v);if(!digits)return last||'';const clean=digits.replace(/^0+(?=\d)/,'');return clean||'0'}
function normalizeCanadaFsa(v){const clean=alphaNum(v).slice(0,3);return clean.length>=2?clean:''}
function parseUsZipRange(v){const clean=cellText(v).replace(/\s+/g,'');const m=clean.match(/^(\d{1,3})(?:-(\d{1,3}))?$/);if(!m)return null;let start=Number(m[1]),end=m[2]?Number(m[2]):start;if(end<start){const tmp=start;start=end;end=tmp}return{start,end,label:start===end?padNumber(start,3):padNumber(start,3)+'-'+padNumber(end,3)}}
function findHeaderMap(rows,spec){for(let i=0;i<rows.length;i++){const header=Array.isArray(rows[i])?rows[i]:[];const indexes={};let ok=true;for(const [key,options] of Object.entries(spec)){const idx=header.findIndex(cell=>options.some(opt=>nkey(cell)===nkey(opt)));if(idx===-1){ok=false;break}indexes[key]=idx}if(ok)return{headerIndex:i,header,indexes}}return null}
function openDb(){return new Promise((resolve,reject)=>{if(!hasDb()){reject(new Error('IndexedDB is not available in this browser.'));return}const req=indexedDB.open(DB,1);req.onupgradeneeded=()=>{const db=req.result;if(!db.objectStoreNames.contains(STORE))db.createObjectStore(STORE)};req.onsuccess=()=>resolve(req.result);req.onerror=()=>reject(req.error)})}
async function dbSave(c,data){const db=await openDb();return new Promise((resolve,reject)=>{const tx=db.transaction(STORE,'readwrite');tx.objectStore(STORE).put({data:data,updatedAt:Date.now()},c);tx.oncomplete=()=>{db.close();resolve()};tx.onerror=()=>{db.close();reject(tx.error)}})}
async function dbLoad(c){const db=await openDb();return new Promise((resolve,reject)=>{const tx=db.transaction(STORE,'readonly'),req=tx.objectStore(STORE).get(c);req.onsuccess=()=>resolve(req.result&&Array.isArray(req.result.data)?req.result.data:[]);req.onerror=()=>reject(req.error);tx.oncomplete=()=>db.close();tx.onerror=()=>{db.close();reject(tx.error)}})}
async function dbClear(c){const db=await openDb();return new Promise((resolve,reject)=>{const tx=db.transaction(STORE,'readwrite');tx.objectStore(STORE).delete(c);tx.oncomplete=()=>{db.close();resolve()};tx.onerror=()=>{db.close();reject(tx.error)}})}
function closeAdminPanels(){document.getElementById('admin-panel').classList.remove('open');document.getElementById('unlock-panel').classList.remove('open')}
function openAdminArea(){if(isPublicMode)return;closeAdminPanels();if(!authStatus){if(passwordSet){document.getElementById('unlock-panel').classList.add('open');document.getElementById('unlock-password').focus()}else document.getElementById('admin-panel').classList.add('open')}else document.getElementById('admin-panel').classList.add('open')}
function togglePublicMode(){try{isPublicMode=!isPublicMode;localStorage.setItem(PUBLIC_MODE_KEY,isPublicMode?'true':'false');const note=document.getElementById('public-mode-note');const state=document.getElementById('public-mode-state');if(note)note.textContent=isPublicMode?'✓ Public/Shared Mode is ON. Others see only search. (Ctrl+Shift+P to toggle)':'✗ Public/Shared Mode is OFF. Admin panel visible. (Ctrl+Shift+P to toggle)';if(state)state.textContent=isPublicMode?'ON':'OFF';updateFileUploadUi();updateLockUi();if(isPublicMode){closeAdminPanels()}else{openAdminArea()}}catch(e){}}
function getPublicMode(){try{const value=localStorage.getItem(PUBLIC_MODE_KEY);return value==='true'}catch(e){return false}}
function setupKeyboardShortcuts(){document.addEventListener('keydown',e=>{if(e.ctrlKey&&e.shiftKey&&e.key.toLowerCase()==='p'){e.preventDefault();togglePublicMode()}})}
async function loadAuthStatus(){try{const resp=await fetch('/api/auth',{credentials:'same-origin'});const data=await resp.json();authStatus=!!data.authenticated;passwordSet=!!data.passwordSet;updateLockUi();}catch(e){authStatus=false;passwordSet=false;updateLockUi();}}
function hashText(t){let h=2166136261;for(let i=0;i<t.length;i++){h^=t.charCodeAt(i);h+=(h<<1)+(h<<4)+(h<<7)+(h<<8)+(h<<24)}return(h>>>0).toString(16)}
function setDashboardLockState(){document.getElementById('dashboard-toggle').style.display='flex';document.getElementById('dashboard-search').style.display='block';document.getElementById('dashboard-legend').style.display='grid'}
function updateLockUi(){if(isPublicMode){document.getElementById('admin-open-btn').style.display='none';return}const btn=document.getElementById('admin-open-btn'),state=document.getElementById('lock-state'),noteBox=document.getElementById('lock-note');if(!passwordSet){btn.textContent='Admin Panel';state.className='state unlocked';state.textContent='Open';noteBox.textContent='No admin panel password is set right now.';setDashboardLockState();return}btn.style.display='inline-flex';btn.textContent=authStatus?'Admin Panel':'Unlock Admin';state.className='state '+(authStatus?'unlocked':'locked');state.textContent=authStatus?'Unlocked':'Locked';noteBox.textContent=authStatus?'Admin panel password is set and this session is currently unlocked.':'Admin panel password is set. Enter password each time you click Admin to unlock the panel.';setDashboardLockState()}
async function saveAdminPassword(){const current=document.getElementById('current-password')?.value.trim()||'';const p=document.getElementById('new-password').value.trim(),c=document.getElementById('confirm-password').value.trim();if(p.length<4){document.getElementById('lock-note').textContent='Password must be at least 4 characters.';return}if(p!==c){document.getElementById('lock-note').textContent='Password and confirm password do not match.';return}try{const resp=await fetch('/api/set-password',{method:'POST',headers:{'Content-Type':'application/json'},credentials:'same-origin',body:JSON.stringify({oldPassword:current,newPassword:p})});const data=await resp.json();if(!resp.ok){document.getElementById('lock-note').textContent=data.error||'Could not save admin panel password.';return}authStatus=true;passwordSet=true;document.getElementById('current-password')&&(document.getElementById('current-password').value='');document.getElementById('new-password').value='';document.getElementById('confirm-password').value='';document.getElementById('lock-note').textContent='Admin panel password saved successfully.';updateLockUi()}catch(e){document.getElementById('lock-note').textContent='Could not save admin panel password.'}}
async function removeAdminPassword(){try{const resp=await fetch('/api/remove-password',{method:'POST',headers:{'Content-Type':'application/json'},credentials:'same-origin',body:JSON.stringify({password:document.getElementById('current-password')?.value.trim()||''})});const data=await resp.json();if(!resp.ok){document.getElementById('lock-note').textContent=data.error||'Could not remove admin panel password.';return}authStatus=true;passwordSet=false;document.getElementById('current-password')&&(document.getElementById('current-password').value='');document.getElementById('new-password').value='';document.getElementById('confirm-password').value='';document.getElementById('lock-note').textContent='Admin panel password removed.';updateLockUi()}catch(e){document.getElementById('lock-note').textContent='Could not remove admin panel password.'}}
async function unlockAdmin(){const p=document.getElementById('unlock-password').value;if(!p){document.getElementById('unlock-note').textContent='Enter the password first.';return}try{const resp=await fetch('/api/login',{method:'POST',headers:{'Content-Type':'application/json'},credentials:'same-origin',body:JSON.stringify({password:p})});const data=await resp.json();if(!resp.ok){document.getElementById('unlock-note').textContent=data.error||'Wrong password.';return}authStatus=true;document.getElementById('unlock-password').value='';document.getElementById('unlock-note').textContent='Admin panel unlocked.';updateLockUi();closeAdminPanels();document.getElementById('admin-panel').classList.add('open')}catch(e){document.getElementById('unlock-note').textContent='Could not unlock admin panel.'}}
function openPicker(c){if(typeof XLSX==='undefined'){alert('Excel library is not loaded. Please connect to the internet once and reload.');return}document.getElementById('file-'+c).click()}
function normalizeUsRecord(r){const range=parseUsZipRange(r&&(r.zipRange??r.destZip??r.range));if(!range)return null;const zoneText=cellText(r&&r.zone).toUpperCase();const noService=!!(r&&r.noService)||zoneText==='NA';const zone=noService?null:zoneNo(zoneText);if(!noService&&!Number.isFinite(zone))return null;return{zipRange:range.label,start:range.start,end:range.end,zone:Number.isFinite(zone)?zone:null,noService}}
function colorForRecord(record){if(record.noService)return'#ef4444';const zone=Number(record.zone);return ZONE_COLORS[zone]||'#94a3b8'}
function zonePill(record){const label=record.noService?'NA':'Zone '+record.zone;return'<span class="zone"><span class="dot" style="background:'+colorForRecord(record)+'"></span>'+escapeHtml(label)+'</span>'}
function labelForRecord(record){return record.noService?'NA':'Zone '+record.zone}
function compareLabels(a,b){if(a===b)return 0;if(a==='NA')return 1;if(b==='NA')return-1;return zoneNo(a)-zoneNo(b)}
function legendCardHtml(item){return'<div class="mini"><strong><span class="dot" style="background:'+escapeHtml(item.color)+'"></span>'+escapeHtml(item.title)+'</strong><p>'+escapeHtml(item.text)+'</p></div>'}

const COUNTRY_CONFIG={
au:{
name:'Australia',
searchLabel:'Search Australia by postcode, suburb, or zone digit',
placeholder:'Examples: 2000, SYDNEY, 2',
defaultHint:'Type 3 letters, 2+ postcode digits, or a single zone digit 1-4.',
invalidMessage:'Use 3 letters, 2+ postcode digits, or a single zone digit 1-4.',
noDataHint:'Open Admin Panel, upload the Australia Excel file, then search.',
emptyNote:'No Australia file loaded.',
legend:[
{title:'Zone 1',text:'Type a single digit like 1 to show only Zone 1 rows.',color:'#22c55e'},
{title:'Postcode',text:'Numbers with 2 or more digits search by Australia postcode prefix.',color:'#3b82f6'},
{title:'Suburb',text:'Text with 3 or more letters searches suburb names.',color:'#8b5cf6'},
{title:'Zone 4',text:'Zone 4 may carry the remote area charge from your uploaded sheet.',color:'#ef4444'}
],
columns:[
{head:'Postcode',render:r=>'<span class="code">'+escapeHtml(r.postcode)+'</span>'},
{head:'Suburb',render:r=>escapeHtml(r.suburb)},
{head:'Zone',render:r=>zonePill(r)},
{head:'Status',render:r=>r.noService?'<span class="tag warn">No Service</span>':Number(r.zone)===4?'<span class="tag remote">Remote Charge</span>':'<span class="tag ok">Available</span>'}
],
detectQuery(q){const text=cellText(q);if(/^[1-4]$/.test(text))return{kind:'zone',value:Number(text)};if(/^\d{2,}$/.test(text))return{kind:'postcode',value:digitsOnly(text)};if(text.length>=3)return{kind:'text',value:text.toUpperCase()};return null},
hint(q){const text=cellText(q);if(/^[1-4]$/.test(text))return'Press Enter to show only Zone '+text+' results.';if(/^\d{2,}$/.test(text))return'Press Enter to search by postcode.';return text.length>=3?'Press Enter to search by suburb name.':this.defaultHint},
parseRows(rows){if(!Array.isArray(rows)||!rows.length)throw new Error('The Excel file is empty.');const info=findHeaderMap(rows,{postcode:['postcode','post code','post_code'],suburb:['suburb','town','city'],zone:['zone']});if(!info)throw new Error('Australia file needs PostCode, Suburb, and Zone columns.');const noServiceIndex=info.header.findIndex(cell=>['no service','noservice','no_service'].includes(nkey(cell)));let last='';const out=rows.slice(info.headerIndex+1).map(row=>{const postcode=normalizeAuPostcode(row[info.indexes.postcode],last);if(postcode)last=postcode;const suburb=cellText(row[info.indexes.suburb]).toUpperCase();const zone=zoneNo(row[info.indexes.zone]);if(!postcode||!suburb||!Number.isFinite(zone))return null;return{postcode,suburb,zone,noService:noSvc(noServiceIndex===-1?'':row[noServiceIndex])}}).filter(Boolean);if(!out.length)throw new Error('Australia file needs PostCode, Suburb, and Zone columns.');return out},
normalizeSaved(rows){if(!Array.isArray(rows))return[];let last='';return rows.map(r=>{const postcode=normalizeAuPostcode(r&&r.postcode,last);if(postcode)last=postcode;const suburb=cellText(r&&r.suburb).toUpperCase();const zone=zoneNo(r&&r.zone);if(!postcode||!suburb||!Number.isFinite(zone))return null;return{postcode,suburb,zone,noService:!!(r&&r.noService)}}).filter(Boolean)},
search(rows,query){if(query.kind==='zone')return rows.filter(r=>Number(r.zone)===query.value);if(query.kind==='postcode')return rows.filter(r=>digitsOnly(r.postcode).startsWith(query.value));return rows.filter(r=>r.suburb.includes(query.value))},
sort(rows){return[...rows].sort((a,b)=>a.zone-b.zone||a.postcode.localeCompare(b.postcode)||a.suburb.localeCompare(b.suburb))},
resultNotes(rows){const notes=[];if(rows.some(r=>Number(r.zone)===4))notes.push({className:'warnbox remote',text:AU_REMOTE_NOTE});if(rows.some(r=>r.noService))notes.push({className:'warnbox',text:'Some matching rows are marked as No Service in your Excel file.'});return notes}
},
nz:{
name:'New Zealand',
searchLabel:'Search New Zealand by postcode, town, or zone digit',
placeholder:'Examples: 110, AUCKLAND, 2',
defaultHint:'Type 3 letters, 2+ postcode digits, or a single zone digit 1-4.',
invalidMessage:'Use 3 letters, 2+ postcode digits, or a single zone digit 1-4.',
noDataHint:'Open Admin Panel, upload the New Zealand Excel file, then search.',
emptyNote:'No New Zealand file loaded.',
legend:[
{title:'Zone 1',text:'Type a single digit like 1 to show only Zone 1 rows.',color:'#22c55e'},
{title:'Postcode',text:'Numbers with 2 or more digits search New Zealand postcode prefixes.',color:'#3b82f6'},
{title:'Town',text:'Text with 3 or more letters searches town names.',color:'#8b5cf6'},
{title:'Saved Data',text:'Uploaded New Zealand rows stay in this browser only after you click Save.',color:'#ef4444'}
],
columns:[
{head:'Postcode',render:r=>'<span class="code">'+escapeHtml(r.postcode)+'</span>'},
{head:'Town',render:r=>escapeHtml(r.town)},
{head:'Zone',render:r=>zonePill(r)},
{head:'Status',render:()=>'<span class="tag ok">Available</span>'}
],
detectQuery(q){const text=cellText(q);if(/^[1-4]$/.test(text))return{kind:'zone',value:Number(text)};if(/^\d{2,}$/.test(text))return{kind:'postcode',value:digitsOnly(text)};if(text.length>=3)return{kind:'text',value:text.toUpperCase()};return null},
hint(q){const text=cellText(q);if(/^[1-4]$/.test(text))return'Press Enter to show only Zone '+text+' results.';if(/^\d{2,}$/.test(text))return'Press Enter to search by postcode.';return text.length>=3?'Press Enter to search by town name.':this.defaultHint},
parseRows(rows){if(!Array.isArray(rows)||!rows.length)throw new Error('The Excel file is empty.');const info=findHeaderMap(rows,{postcode:['postcode','post code','post_code'],town:['town','suburb','city'],zone:['zone']});if(!info)throw new Error('New Zealand file needs POSTCODE, Town, and Zone columns.');let last='';const out=rows.slice(info.headerIndex+1).map(row=>{const postcode=normalizeNzPostcode(row[info.indexes.postcode],last);if(postcode)last=postcode;const town=cellText(row[info.indexes.town]).toUpperCase();const zone=zoneNo(row[info.indexes.zone]);if(!postcode||!town||!Number.isFinite(zone))return null;return{postcode,town,zone,noService:false}}).filter(Boolean);if(!out.length)throw new Error('New Zealand file needs POSTCODE, Town, and Zone columns.');return out},
normalizeSaved(rows){if(!Array.isArray(rows))return[];let last='';return rows.map(r=>{const postcode=normalizeNzPostcode(r&&r.postcode,last);if(postcode)last=postcode;const town=cellText((r&&r.town)||(r&&r.suburb)).toUpperCase();const zone=zoneNo(r&&r.zone);if(!postcode||!town||!Number.isFinite(zone))return null;return{postcode,town,zone,noService:false}}).filter(Boolean)},
search(rows,query){if(query.kind==='zone')return rows.filter(r=>Number(r.zone)===query.value);if(query.kind==='postcode')return rows.filter(r=>digitsOnly(r.postcode).startsWith(query.value));return rows.filter(r=>r.town.includes(query.value))},
sort(rows){return[...rows].sort((a,b)=>a.zone-b.zone||a.postcode.localeCompare(b.postcode)||a.town.localeCompare(b.town))},
resultNotes(){return[]}
},
us:{
name:'USA',
searchLabel:'Search USA by ZIP code or zone digit',
placeholder:'Examples: 10001, 902, 5',
defaultHint:'Type 3-5 ZIP digits or a single zone digit 1-8.',
invalidMessage:'Use 3-5 ZIP digits or a single zone digit 1-8.',
noDataHint:'Open Admin Panel, upload the USA Excel file, then search.',
emptyNote:'No USA file loaded.',
legend:[
{title:'ZIP Prefix',text:'Enter 3 to 5 ZIP digits. The page matches the first 3 digits against Dest ZIP ranges.',color:'#22c55e'},
{title:'Zone Search',text:'Type a single digit like 5 to show only Zone 5 USA ZIP ranges.',color:'#3b82f6'},
{title:'NA Ranges',text:'If the sheet marks a range as NA, the result shows it as not available.',color:'#8b5cf6'},
{title:'Sheet Format',text:'The USA upload should keep the repeated Dest ZIP and Zone column pairs.',color:'#ef4444'}
],
columns:[
{head:'Dest ZIP',render:r=>'<span class="code">'+escapeHtml(r.zipRange)+'</span>'},
{head:'Zone',render:r=>zonePill(r)},
{head:'Status',render:r=>r.noService?'<span class="tag warn">Not Available</span>':'<span class="tag ok">Available</span>'}
],
detectQuery(q){const text=cellText(q);if(/^[1-8]$/.test(text))return{kind:'zone',value:Number(text)};const digits=digitsOnly(text);if(digits.length>=3)return{kind:'zip',value:Number(digits.slice(0,3))};return null},
hint(q){const text=cellText(q);if(/^[1-8]$/.test(text))return'Press Enter to show only Zone '+text+' ZIP ranges.';return digitsOnly(text).length>=3?'Press Enter to search by ZIP prefix.':this.defaultHint},
parseRows(rows){if(!Array.isArray(rows)||!rows.length)throw new Error('The Excel file is empty.');let info=null;for(let i=0;i<rows.length;i++){const header=(rows[i]||[]).map(nkey),pairs=[];for(let j=0;j<header.length-1;j++)if(header[j]==='destzip'&&header[j+1]==='zone'){pairs.push({zipIndex:j,zoneIndex:j+1});j++}if(pairs.length){info={headerIndex:i,pairs};break}}if(!info)throw new Error('USA file needs repeated Dest ZIP and Zone column pairs.');const out=[];rows.slice(info.headerIndex+1).forEach(row=>{info.pairs.forEach(pair=>{const zipRange=cellText(row[pair.zipIndex]),zoneText=cellText(row[pair.zoneIndex]).toUpperCase();if(!zipRange)return;const parsed=parseUsZipRange(zipRange);if(!parsed)return;const noService=zoneText==='NA';const zone=noService?null:zoneNo(zoneText);if(!noService&&!Number.isFinite(zone))return;out.push({zipRange:parsed.label,start:parsed.start,end:parsed.end,zone:Number.isFinite(zone)?zone:null,noService})})});if(!out.length)throw new Error('USA file needs repeated Dest ZIP and Zone column pairs.');return out},
normalizeSaved(rows){return Array.isArray(rows)?rows.map(normalizeUsRecord).filter(Boolean):[]},
search(rows,query){if(query.kind==='zone')return rows.filter(r=>!r.noService&&Number(r.zone)===query.value);return rows.filter(r=>query.value>=r.start&&query.value<=r.end)},
sort(rows){return[...rows].sort((a,b)=>a.start-b.start||a.end-b.end||String(a.zone??'NA').localeCompare(String(b.zone??'NA')))},
resultNotes(rows){const notes=[];if(rows.some(r=>r.noService))notes.push({className:'warnbox',text:'Some matching ZIP ranges are marked as NA in your USA sheet.'});return notes}
},
ca:{
name:'Canada',
searchLabel:'Search Canada by postal code, FSA, or zone digit',
placeholder:'Examples: M5V, H2, 3',
defaultHint:'Type 2-3 postal characters like M5V or a single zone digit 1-4.',
invalidMessage:'Use 2-3 postal characters like M5V or a single zone digit 1-4.',
noDataHint:'Open Admin Panel, upload the Canada Excel file, then search.',
emptyNote:'No Canada file loaded.',
legend:[
{title:'FSA Search',text:'Enter 2-3 postal characters like M5V or a full postal code. The page uses the FSA prefix.',color:'#22c55e'},
{title:'Zone Search',text:'Type a single digit like 3 to show only Zone 3 FSAs.',color:'#3b82f6'},
{title:'Sheet Format',text:'The Canada upload should contain Full FSA List and Zone columns.',color:'#8b5cf6'},
{title:'Browser Save',text:'Saved Canada data stays in this browser only after you click Save.',color:'#ef4444'}
],
columns:[
{head:'FSA',render:r=>'<span class="code">'+escapeHtml(r.fsa)+'</span>'},
{head:'Zone',render:r=>zonePill(r)},
{head:'Status',render:()=>'<span class="tag ok">Available</span>'}
],
detectQuery(q){const text=cellText(q),code=alphaNum(text);if(/^[1-4]$/.test(text))return{kind:'zone',value:Number(text)};if(code.length>=2&&/[A-Z]/.test(code))return{kind:'postal',value:code.slice(0,3)};return null},
hint(q){const text=cellText(q),code=alphaNum(text);if(/^[1-4]$/.test(text))return'Press Enter to show only Zone '+text+' FSAs.';return code.length>=2&&/[A-Z]/.test(code)?'Press Enter to search by FSA or postal code.':this.defaultHint},
parseRows(rows){if(!Array.isArray(rows)||!rows.length)throw new Error('The Excel file is empty.');const info=findHeaderMap(rows,{fsa:['full fsa list','fullfsalist','fsa'],zone:['zone']});if(!info)throw new Error('Canada file needs Full FSA List and Zone columns.');const out=rows.slice(info.headerIndex+1).map(row=>{const fsa=normalizeCanadaFsa(row[info.indexes.fsa]),zone=zoneNo(row[info.indexes.zone]);if(!fsa||!Number.isFinite(zone))return null;return{fsa,zone,noService:false}}).filter(Boolean);if(!out.length)throw new Error('Canada file needs Full FSA List and Zone columns.');return out},
normalizeSaved(rows){return Array.isArray(rows)?rows.map(r=>{const fsa=normalizeCanadaFsa((r&&r.fsa)||(r&&r.postcode)),zone=zoneNo(r&&r.zone);if(!fsa||!Number.isFinite(zone))return null;return{fsa,zone,noService:false}}).filter(Boolean):[]},
search(rows,query){if(query.kind==='zone')return rows.filter(r=>Number(r.zone)===query.value);return rows.filter(r=>r.fsa.startsWith(query.value))},
sort(rows){return[...rows].sort((a,b)=>a.zone-b.zone||a.fsa.localeCompare(b.fsa))},
resultNotes(){return[]}
}
};

function updateLegend(){document.getElementById('dashboard-legend').innerHTML=COUNTRY_CONFIG[current].legend.map(legendCardHtml).join('')}
function updateCard(c){const live=gdata(c).length,b=document.getElementById('badge-'+c);document.getElementById('active-'+c).textContent=String(live);document.getElementById('saved-'+c).textContent=String(savedCounts[c]);document.getElementById('save-'+c).disabled=source[c]!=='session';b.className='state '+source[c];b.textContent=source[c]==='saved'?'Saved':source[c]==='session'?'Session':source[c]==='public'?'Public':'Empty';if(!live&&!pending[c])note(c,COUNTRY_CONFIG[c].emptyNote)}
function parseSheetRowsFromBuffer(buffer){const wb=XLSX.read(new Uint8Array(buffer),{type:'array'}),ws=wb.Sheets[wb.SheetNames[0]];return XLSX.utils.sheet_to_json(ws,{header:1,defval:'',raw:false})}
function pickFile(e,c){const file=e.target.files&&e.target.files[0];if(!file)return;const r=new FileReader();r.onload=x=>{try{const rows=parseSheetRowsFromBuffer(x.target.result),data=COUNTRY_CONFIG[c].parseRows(rows);pending[c]={data,file:file};sdata(c,data,'session');note(c,'Loaded '+data.length+' records from "'+file.name+'". Search is ready now. Click Save to store it.');setCountry(c)}catch(err){note(c,'Upload failed: '+err.message);document.getElementById('save-'+c).disabled=true}};r.readAsArrayBuffer(file);e.target.value=''}
async function saveData(c){const pendingFile=pending[c]&&pending[c].file;if(!pendingFile){alert('Choose an Excel file first.');return}try{const form=new FormData();form.append('file',pendingFile);form.append('country',c);const resp=await fetch('/api/upload',{method:'POST',credentials:'same-origin',body:form});const data=await resp.json();if(!resp.ok){note(c,'Upload failed: '+(data.error||'Server error.'));return}savedCounts[c]=pending[c].data.length;source[c]='saved';pending[c]=null;note(c,'Saved '+savedCounts[c]+' records successfully to server.');updateCard(c);updateSearchUi();if(current===c)clearSearch();await loadPublicData()}catch(err){note(c,'Upload failed: '+err.message)}}
function clearData(c){pending[c]=null;const done=()=>{savedCounts[c]=0;sdata(c,[],'empty');note(c,'All '+cname(c)+' data was cleared.');if(current===c)clearSearch()};if(hasDb())dbClear(c).then(done).catch(done);else done()}
function loadSaved(){if(!hasDb()){COUNTRY_ORDER.forEach(c=>note(c,'IndexedDB is not available. Upload works for this session only.'));return Promise.resolve()}return Promise.all(COUNTRY_ORDER.map(c=>dbLoad(c).then(data=>{const normalized=COUNTRY_CONFIG[c].normalizeSaved(data);savedCounts[c]=normalized.length;if(source[c]==='public'){updateCard(c);return}if(normalized.length){sdata(c,normalized,'saved');note(c,'Loaded '+normalized.length+' saved records from this browser.')}else updateCard(c)}).catch(()=>{if(source[c]!=='public'){sdata(c,[],'empty');note(c,'Saved data could not be read.')}})))}
const PUBLIC_DATA_REQUIRED_FILES={au:'australia.xlsx',nz:'newzealand.xlsx',us:'usa.xlsx',ca:'canada.xlsx'};
function publicFileHint(c){return PUBLIC_DATA_REQUIRED_FILES[c] ? 'Add '+PUBLIC_DATA_REQUIRED_FILES[c]+' to /data or upload it from the Admin Panel.' : 'Upload the Excel file from the Admin Panel.'}
function loadPublicDataForCountry(c){const candidates=PUBLIC_DATA_FILES[c]||[];if(!candidates.length||typeof fetch!=='function')return Promise.resolve(false);const tryNext=index=>{if(index>=candidates.length){if(isPublicMode)note(c,'No shared '+COUNTRY_CONFIG[c].name+' file was found. '+publicFileHint(c));return Promise.resolve(false)};const path=candidates[index];return fetch(path,{cache:'no-store'}).then(res=>{if(!res.ok)throw new Error('Missing public data file');return res.arrayBuffer()}).then(buffer=>{const rows=parseSheetRowsFromBuffer(buffer),data=COUNTRY_CONFIG[c].parseRows(rows);if(!data.length)throw new Error('No records in public data file');pending[c]=null;savedCounts[c]=0;sdata(c,data,'public');note(c,'Loaded '+data.length+' shared records from '+path+'.');return true}).catch(()=>tryNext(index+1))};return tryNext(0)}
function loadPublicData(){return Promise.all(COUNTRY_ORDER.map(c=>loadPublicDataForCountry(c))).then(results=>results.some(Boolean))}
function setCountry(c){current=c;COUNTRY_ORDER.forEach(code=>document.getElementById('tab-'+code).classList.toggle('active',code===c));updateSearchUi();clearSearch()}
function updateSearchUi(){const config=COUNTRY_CONFIG[current],live=gdata(current).length,input=document.getElementById('search-input');document.getElementById('search-label').textContent=config.searchLabel;input.placeholder=config.placeholder;const box=document.getElementById('status-box');if(live){box.className='status ok';box.textContent=config.name+' data ready: '+live+' records are '+(source[current]==='saved'?'saved in browser storage.':'loaded for this session.')+' Use search to view matching rows.';document.getElementById('hint').textContent=config.defaultHint}else{box.className='status warn';if(isPublicMode){box.textContent='No '+config.name+' data loaded. Public mode is enabled, so upload is hidden. '+publicFileHint(current);document.getElementById('hint').textContent='If you want to change the sheet, first turn Public Mode off and upload the file in the Admin Panel.'}else{box.textContent='No '+config.name+' data loaded. Open Admin Panel and upload the Excel file first. '+publicFileHint(current);document.getElementById('hint').textContent=config.noDataHint}}updateLegend()}
function onInput(){const q=cellText(document.getElementById('search-input').value),live=gdata(current).length,h=document.getElementById('hint'),config=COUNTRY_CONFIG[current];if(!live){h.textContent=config.noDataHint;return}h.textContent=q?config.hint(q):config.defaultHint}
function showMsg(msg){document.getElementById('results').style.display='block';document.getElementById('count').textContent='Search message';document.getElementById('banner').innerHTML='<div class="empty">'+escapeHtml(msg)+'</div>';document.getElementById('thead').innerHTML='';document.getElementById('tbody').innerHTML=''}
function renderTable(country,rows){const columns=COUNTRY_CONFIG[country].columns;document.getElementById('thead').innerHTML=columns.map(col=>'<th>'+escapeHtml(col.head)+'</th>').join('');document.getElementById('tbody').innerHTML=rows.map(row=>'<tr>'+columns.map(col=>'<td>'+col.render(row)+'</td>').join('')+'</tr>').join('')}
function doSearch(){const q=cellText(document.getElementById('search-input').value),data=gdata(current),config=COUNTRY_CONFIG[current];if(!data.length){showMsg('No '+config.name+' data is loaded yet. Open Admin Panel and upload the Excel file first.');return}if(!q){clearSearch();return}const query=config.detectQuery(q);if(!query){showMsg(config.invalidMessage);return}renderResults(config.sort(config.search(data,query)),q)}
function renderResults(res,q,options){const meta=options||{},allData=!!meta.allData,config=COUNTRY_CONFIG[current];document.getElementById('results').style.display='block';if(!res.length){document.getElementById('count').textContent=allData?'0 uploaded rows':'0 results';document.getElementById('banner').innerHTML='<div class="empty">'+escapeHtml(allData?'No '+config.name+' data is loaded yet.':'No results found for "'+q+'".')+'</div>';document.getElementById('thead').innerHTML='';document.getElementById('tbody').innerHTML='';return}const labels=[...new Set(res.map(labelForRecord))].sort(compareLabels),singleZone=labels.length===1?labels[0]:'',zoneNumber=singleZone.startsWith('Zone ')?zoneNo(singleZone):NaN,cls=!allData&&Number.isFinite(zoneNumber)&&zoneNumber>=1&&zoneNumber<=4?' zone'+zoneNumber:'';let head=allData?config.name+' Uploaded Data':'Multiple matches',text=allData?'All uploaded rows are visible below. Use the search box to filter them.':'Matched: '+labels.join(', ')+'.';if(!allData&&labels.length===1){head=singleZone==='NA'?'Not Available':singleZone;text=singleZone==='NA'?'The matching rows are marked as NA in your uploaded '+config.name+' sheet.':'All matching rows are in '+singleZone+' for '+config.name+'.'}const notes=(config.resultNotes?config.resultNotes(res):[]).map(item=>'<div class="'+item.className+'">'+escapeHtml(item.text)+'</div>').join('');document.getElementById('banner').innerHTML='<div class="banner'+cls+'"><h3>'+escapeHtml(head)+'</h3><p>'+escapeHtml(text)+'</p>'+notes+'</div>';document.getElementById('count').textContent=allData?'Showing all '+res.length+' uploaded '+config.name+' row'+(res.length===1?'':'s')+'.':'Showing '+res.length+' result'+(res.length===1?'':'s')+' for "'+q+'".';renderTable(current,res)}
function clearSearch(){document.getElementById('search-input').value='';document.getElementById('results').style.display='none';document.getElementById('banner').innerHTML='';document.getElementById('thead').innerHTML='';document.getElementById('tbody').innerHTML='';onInput()}
function init(){isPublicMode=getPublicMode();Promise.all([loadAuthStatus(),loadPublicData()]).then(()=>loadSaved()).then(()=>{COUNTRY_ORDER.forEach(updateCard);current=COUNTRY_ORDER.find(c=>gdata(c).length)||'au';COUNTRY_ORDER.forEach(code=>document.getElementById('tab-'+code).classList.toggle('active',code===current));updateLockUi();updateSearchUi();clearSearch();updateFileUploadUi();setupKeyboardShortcuts()})}
function updateFileUploadUi(){if(isPublicMode){document.querySelectorAll('.file-btn').forEach(el=>el.style.display='none');document.querySelectorAll('[id^="save-"]').forEach(el=>el.style.display='none');document.querySelectorAll('[id^="file-"]').forEach(el=>el.style.display='none');document.getElementById('admin-panel').style.display='none'}else{document.querySelectorAll('.file-btn').forEach(el=>el.style.display='');document.querySelectorAll('[id^="save-"]').forEach(el=>el.style.display='');document.querySelectorAll('[id^="file-"]').forEach(el=>el.style.display='');document.getElementById('admin-panel').style.display='block'}}
init();
