function lev(a,b){if(Math.abs(a.length-b.length)>2)return 9;const d=Array.from({length:a.length+1},(_,i)=>[i]);for(let j=1;j<=b.length;j++)d[0][j]=j;
  for(let i=1;i<=a.length;i++)for(let j=1;j<=b.length;j++)d[i][j]=Math.min(d[i-1][j]+1,d[i][j-1]+1,d[i-1][j-1]+(a[i-1]===b[j-1]?0:1));return d[a.length][b.length]}
/* ===== Name normalisation: agents / customers / places / containers =====
   One partner = one name on the dashboard (GS = GEODIS, CP = CARGO PARTNER, GW = GEBRUEDER WEISS …).
   The alias table is editable in Settings → Lists → "Agent / customer aliases". */
const DEFAULT_ALIASES=`GEODIS | GS, GOEDIS, GEOIDS, GEODSI, GEODIES, GEODIS ARABIA, GEODIS EUROPE, GEODIS UK, GEODIS GERMANY, GEODIS FRANCE, @geodis.com
CARGO PARTNER | CP, =CARGO, CARGO-PARTNER, CARGOPARTNER, CARGO PARTENR, CARGO PARTNR, CARGO PARTENER, @cargo-partner.com
GEBRUEDER WEISS | GW, GEBRUDER WEISS, GEBRUEDER, GEBRUDER, GEBR WEISS, @gw-world.com
CP WORLD | CPWORLD
DHL | DHL GLOBAL FORWARDING, DGF, @dhl.com
COMPASS | COMPPAS
DEUGRO | DEURGO
TEAMWORK | TEAMWROK
BEJOICE | BEJO, BEJUO, BEJOICE SHIPPING
RELIANCE | RELINACE
PAYLOAD | PAYLOUD
CARDINAL | CARDNIAL
REGIONAL | REGION
ALZAFER | AL ZAFER
EGYTRANS ARABIA | EGYTRANS KSA
SCHNEIDER | SHENIDER, SHNIDER, SCHNEIDER TK
SINOTECH | SINOTEDH
TRANSPED | TRASPED
DOLPHIN | DOLPHINE, DOLPHINR
BUSHJET | BUJSHET
BESIEG | BESIG
BROEKMAN | BROKEMAN, BROEKMAN LOG
ORIGIN LOGISTICS | ORIGIN, ORIGIN MS
PACE | PACE GLOBAL, PACE LOG
PROJECT CARGO | PROJECTCARGO
CARGO SYSTEMS | CARGO SYSTEM
VELOGIC | VELOG
GRACE LOGISTICS | GRACE, GRACE LOG
ALO LOGISTICS | ALO
FLOGIS | FLOG
CRANE | CRANEWW, CRANE WW
VNFT | VNT`;
const escRe=s=>s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');
function normKey(s){return String(s||'').toUpperCase().replace(/Ü/g,'UE').replace(/Ö/g,'OE').replace(/Ä/g,'AE').normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/[^A-Z0-9&@. ]+/g,' ').replace(/\s+/g,' ').trim()}
let _alias={src:null,exact:{},rules:[]};
function aliasTable(){const src=(App.S.aliases!=null?App.S.aliases:DEFAULT_ALIASES);if(src===_alias.src)return _alias;const exact={},rules=[];
  src.split('\n').forEach(line=>{const i=line.indexOf('|');const C=normKey(i>=0?line.slice(0,i):line);if(!C)return;exact[C]=C;const al=i>=0?line.slice(i+1).split(','):[];
    const add=k=>{if(k.length>=4)rules.push({re:new RegExp('(^| )'+escRe(k)+'( |$)'),C});else rules.push({pre:k+' ',C})};add(C);
    al.map(a=>a.trim()).filter(Boolean).forEach(a=>{if(a.startsWith('@')){rules.push({dom:a.slice(1).toLowerCase(),C});return}const only=a.startsWith('=');const k=normKey(only?a.slice(1):a);if(!k)return;exact[k]=C;if(!only)add(k)})});
  return _alias={src,exact,rules}}
/* canonical name for an agent / customer / partner */
function canonName(s){if(s==null)return '';if(typeof s!=='string')s=String(s);return memoStr('canon',s,canonName0)}
function canonName0(s){if(s==null)return '';let raw=String(s).trim();if(!raw)return '';const T=aliasTable();const low=raw.toLowerCase();
  if(/^(www\.)?[a-z0-9-]+(\.[a-z]{2,6}){1,3}$/i.test(raw))raw=raw.replace(/^www\./i,'').split('.')[0];
  for(const r of T.rules)if(r.dom&&low.includes('@'+r.dom))return r.C;
  const k=normKey(raw.replace(/\S+@\S+/g,m=>m.split('@')[1]||m)).replace(/[@.]/g,' ').replace(/\s+/g,' ').trim();if(!k)return '';
  if(T.exact[k])return T.exact[k];for(const r of T.rules){if(r.re&&r.re.test(k))return r.C;if(r.pre&&k.startsWith(r.pre))return r.C}
  if(k.length>=6){const lim=k.length>=9?2:1;for(const c of new Set(Object.values(T.exact)))if(c.length>=6&&Math.abs(c.length-k.length)<=lim&&lev(k,c)<=lim)return c}
  return k}
/* airline codes / shipping lines written inside agent columns ("GW - MS", "Geodis - AF", "LH") */
let _carr={src:null,set:new Set()};function carrierSet(){const L=App.S.lists.carriers;if(_carr.src===L)return _carr.set;const s=new Set();L.forEach(c=>{const p=c.split(/\s+[–-]\s+/);s.add(normKey(p[0]));if(p[1])s.add(normKey(p[1]))});['KLM','3U','5X','MSC','CMA','CMA CGM','HPL','EVERGREEN'].forEach(x=>s.add(x));_carr={src:L,set:s};return s}
function isCarrier(t){const k=normKey(t);return carrierSet().has(k)||/^[A-Z][0-9]$|^[0-9][A-Z]$/.test(k)}
const NOT_AGENT=/\b(sent|missing|waiting|pending|no |not |msds|imo|cancel|feedback|rate|offer|tbc|n\/a)\b/i;
/* split "CP - GW - Venture & Tasker" into canonical agent names, dropping refs / numbers */
function splitAgents(s,keepCarriers){const k=(keepCarriers?'1':'0')+String(s==null?'':s);return memoStr('split',k,()=>splitAgents0(s,keepCarriers)).slice()}
function splitAgents0(s,keepCarriers){if(NOT_AGENT.test(String(s||''))&&!/[-,&]/.test(String(s||'')))return [];return [...new Set(String(s||'').split(/\s*(?:[-–,;\/&+\n]|\band\b)\s*/i).map(x=>x.trim()).filter(x=>x&&!/^(deals)?\d{4,}$/i.test(x)&&!/^deals\d+/i.test(x)&&!/^s\d{6,}/i.test(x)&&!NOT_AGENT.test(x)&&!notAgentToken(x)&&(keepCarriers||!isCarrier(x))).map(canonName).filter(Boolean))]}
function notAgentToken(x){const k=normKey(x);if(App.S.lists.incoterms.includes(k)||['FTL','LTL','FCL','LCL','AIR','SEA','EXW'].includes(k))return true;if(LOC.countries.some(c=>c.n.toUpperCase()===k))return true;if(/^[A-Z]{3}$|^[A-Z]{5}$/.test(k)&&findPlace(k)&&!aliasTable().exact[k])return true;return false}
function carriersIn(s){return String(s||'').split(/\s*(?:[-–,;\/&+\n]|\band\b)\s*/i).map(x=>x.trim()).filter(x=>x&&isCarrier(x)).map(x=>normKey(x))}

/* containers → EGYTRANS equipment names (20 FT, 40 FT, 40 HC, 45 HC, 20 RF, 40 HC RF, 20 OT, 40 OT, 20 FR, 40 FR, 20 Tank) */
function canonCont(size,type){size=String(size);type=String(type||'').toUpperCase().replace(/\s+/g,'');
  if(size==='45')return '45 HC';
  if(/RF|RH|HR|REEF/.test(type))return size==='20'?'20 RF':'40 HC RF';
  if(/HC|HQ/.test(type))return '40 HC';if(/OT/.test(type))return size+' OT';if(/FR|FLAT/.test(type))return size+' FR';if(/TK|TANK/.test(type))return '20 Tank';
  return size+' FT'}
function parseContainers(txt){const out={};let m;const re=/(?:(\d{1,3})\s*[x×*]\s*)?(20|40|45)\s*(?:'|’|ft|feet|foot)?\s*(HC\s*RF|HQ\s*RF|GP|DV|DC|HC|HQ|RF|RH|HR|FR|OT|TK|TANK|STD|NOR|FT)?/gi;
  const s=String(txt||'');if(/^\s*(deals)?\d{5,}\s*$/i.test(s))return out;
  while(m=re.exec(s)){if(!m[0].trim())break;const before=s.slice(Math.max(0,m.index-1),m.index);if(/\d/.test(before))continue;const q=+(m[1]||1);if(q>99)continue;const k=canonCont(m[2],m[3]);out[k]=(out[k]||0)+q}
  return out}

/* places written the way the team writes them (Alex, OCT, 10 Ramdan, Eraq, PSD West …) */
const PLACE_ALIASES={
 'alex':{cc:'EG',port:'EGALY',air:'HBE',city:'Alexandria'},'alexandria':{cc:'EG',port:'EGALY',air:'HBE',city:'Alexandria'},'dekheila':{cc:'EG',port:'EGEDK'},
 'cai':{cc:'EG',air:'CAI',city:'Cairo'},'cairo':{cc:'EG',air:'CAI',city:'Cairo'},'oct':{cc:'EG',city:'6th of October'},'6 oct':{cc:'EG',city:'6th of October'},'6 october':{cc:'EG',city:'6th of October'},'6th of october':{cc:'EG',city:'6th of October'},
 '10 ramdan':{cc:'EG',city:'10th of Ramadan'},'10 ramadan':{cc:'EG',city:'10th of Ramadan'},'10th of ramadan':{cc:'EG',city:'10th of Ramadan'},'10th ramadan':{cc:'EG',city:'10th of Ramadan'},
 'giza':{cc:'EG',city:'Giza'},'sadat':{cc:'EG',city:'Sadat City'},'sadat city':{cc:'EG',city:'Sadat City'},'mansora':{cc:'EG',city:'Mansoura'},'mansoura':{cc:'EG',city:'Mansoura'},
 'assiut':{cc:'EG',city:'Assiut'},'asyut':{cc:'EG',city:'Assiut'},'hurgada':{cc:'EG',air:'HRG',city:'Hurghada'},'hurghada':{cc:'EG',air:'HRG',city:'Hurghada'},'obour':{cc:'EG',city:'Obour'},'badr':{cc:'EG',city:'Badr City'},
 'tanta':{cc:'EG',city:'Tanta'},'zagazig':{cc:'EG',city:'Zagazig'},'ismailia':{cc:'EG',city:'Ismailia'},'sharm':{cc:'EG',air:'SSH',city:'Sharm El Sheikh'},'luxor':{cc:'EG',air:'LXR',city:'Luxor'},'aswan':{cc:'EG',air:'ASW',city:'Aswan'},
 'sokhna':{cc:'EG',port:'EGSOK'},'ain sokhna':{cc:'EG',port:'EGSOK'},'damietta':{cc:'EG',port:'EGDAM'},'port said':{cc:'EG',port:'EGPSD'},'psd':{cc:'EG',port:'EGPSD'},'psd west':{cc:'EG',port:'EGPSD',city:'Port Said West'},'psd east':{cc:'EG',port:'EGEPS'},'east port said':{cc:'EG',port:'EGEPS'},'suez':{cc:'EG',port:'EGSUZ'},'adabiya':{cc:'EG',port:'EGADA'},'safaga':{cc:'EG',port:'EGSGA'},
 'eraq':{cc:'IQ'},'iraq':{cc:'IQ'},'saudi':{cc:'SA'},'ksa':{cc:'SA'},'saudi arabia':{cc:'SA'},'jed':{cc:'SA',air:'JED',port:'SAJED',city:'Jeddah'},'jeddah':{cc:'SA',air:'JED',port:'SAJED',city:'Jeddah'},'dammam':{cc:'SA',air:'DMM',port:'SADMM',city:'Dammam'},'riyadh':{cc:'SA',air:'RUH',city:'Riyadh'},
 'dubai':{cc:'AE',air:'DXB',port:'AEJEA',city:'Dubai'},'jebel ali':{cc:'AE',port:'AEJEA'},'sohar':{cc:'OM',port:'OMSOH'},'cochin':{cc:'IN',air:'COK',port:'INCOK',city:'Cochin'},'nhava sheva':{cc:'IN',port:'INNSA'},'shekou':{cc:'CN',port:'CNSHK'},'nansha':{cc:'CN',port:'CNNSA'},'ningbo':{cc:'CN',port:'CNNGB',air:'NGB',city:'Ningbo'},'qingdao':{cc:'CN',port:'CNTAO',air:'TAO',city:'Qingdao'},'shanghai':{cc:'CN',port:'CNSHA',air:'PVG',city:'Shanghai'},'bangkok':{cc:'TH',air:'BKK',port:'THLCH',city:'Bangkok'},'casablanca':{cc:'MA',air:'CMN',port:'MACAS',city:'Casablanca'}
};
function resolvePlace(v,mode){const s=String(v||'').trim().replace(/\s+/g,' ');if(!s)return {};const low=s.toLowerCase();const sea=mode==='FCL'||mode==='LCL'||mode==='BB';const air=mode==='AIR';
  const a=PLACE_ALIASES[low];if(a){if(air&&a.air)return {port:a.air,cc:a.cc};if(sea&&a.port)return {port:a.port,cc:a.cc};if(!air&&!sea&&a.port&&!a.city)return {port:a.port,cc:a.cc};return {cc:a.cc,city:a.city||''}}
  const up=s.toUpperCase();const code=(up.match(/^([A-Z]{5}|[A-Z]{3})$/)||[])[1];
  if(code){const p=findPlace(code);if(p){if(sea&&p.t==='A')return {cc:p.cc,city:p.name.replace(/\s*\(.*\)/,'')};if(air&&p.t==='S')return {cc:p.cc,city:p.name};return {port:p.code,cc:p.cc}}}
  const cc=countryCodeByName(s);if(cc&&LOC.byCC[cc]&&(LOC.byCC[cc].toLowerCase()===low||s.length<=4||countryName(cc).toLowerCase().startsWith(low)))return {cc};
  const kind=air?'A':sea?'S':'';const P=allPlaces(kind);const q=P.find(x=>x.name.toLowerCase()===low)||P.find(x=>x.name.toLowerCase().replace(/\s*\(.*\)/,'')===low)||P.find(x=>x.name.toLowerCase().startsWith(low+' '));
  if(q)return {port:q.code,cc:q.cc};if(cc)return {cc};return {city:s.replace(/\b\w/g,c=>c.toUpperCase())}}

/* merge duplicate agent records (e.g. "GS", "Geodis", "GEODIS UK") into one */
function normalizeAgents(){const A=Store.list('agents');const groups={};A.forEach(a=>{const c=canonName(a.name);(groups[c]=groups[c]||[]).push(a)});
  const remap={};const keep=[],drop=[];Object.entries(groups).forEach(([c,list])=>{if(!c)return;list.sort((x,y)=>(x.createdAt||'').localeCompare(y.createdAt||''));const k=list[0];
    const merged=Object.assign({},k);list.slice(1).forEach(o=>{['company','country','coverage','network','email','phone','notes'].forEach(f=>{if(!merged[f]&&o[f])merged[f]=o[f]});remap[o.id]=k.id;drop.push(o.id)});
    if(merged.name!==c||list.length>1){merged.name=c;keep.push(merged)}});
  if(!keep.length&&!drop.length)return 0;
  if(keep.length)Store.putMany('agents',keep);if(drop.length){Store.removeMany('agents',drop);
    const touched=Store.list('rfqs').filter(r=>(r.agentsReq||[]).some(id=>remap[id])||(r.rates||[]).some(x=>remap[x.agentId]));
    touched.forEach(r=>{r.agentsReq=[...new Set((r.agentsReq||[]).map(id=>remap[id]||id))];(r.rates||[]).forEach(x=>{if(remap[x.agentId])x.agentId=remap[x.agentId]})});if(touched.length)Store.putMany('rfqs',touched)}
  return drop.length}

/* reporting month from a file / worksheet name, e.g. "sheet Nov.xlsx" + "NOv" → 2026-11 (never from row dates) */
function monthFromName(file,sheet){const a=monthFromName1(file);return a||monthFromName1(sheet)}
function monthFromName1(s){s=String(s||'').toLowerCase();const M=['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];
  let mi=-1;M.forEach((m,i)=>{if(mi<0&&new RegExp('(^|[^a-z])'+m+'([a-z]*)?([^a-z]|$)').test(s))mi=i});if(mi<0)return '';
  const y=(s.match(/\b(20\d{2})\b/)||[])[1]||String(new Date().getFullYear());return y+'-'+String(mi+1).padStart(2,'0')}
