/* ===== Excel export ===== */
const XL={
  need(){if(!window.XLSX){toast('Excel library not loaded – check internet connection');return false}return true},
  flat(r){const sh=calcShipment(r),f=fin(r);const o=(r.options||[]).find(x=>x.id===r.wonOption)||(r.options||[])[0]||{};
    return {Ref:r.ref,Received:dOnly(r.receivedAt),Customer:r.customer,Source:r.source,Salesperson:r.sales,'Pricing person':r.pricer,Mode:modeL(r.mode),Direction:dirL(r.dir),Incoterm:r.incoterm,
      'Origin country':countryName(r.originCountry),'POL/AOL':r.originPort,'Origin city':r.originCity,'Destination country':countryName(r.destCountry),'POD/AOD':r.destPort,'Destination city':r.destCity,
      Commodity:r.commodity,'HS code':r.hs,DG:r.dg?'Yes':'No',Pieces:sh.pcs,'Gross kg':sh.gw,CBM:sh.cbm,Chargeable:sh.ch,'Weight bracket':brk(r),'Status (sheet)':r.statusRaw||'',Containers:Object.entries(sh.cont).map(([t,q])=>q+'x'+t).join(' '),TEU:sh.teu,
      'Agents contacted':rfqAgentsAll(r).join(', '),Agent:rfqAgent(r),Carrier:o.carrier||r.carrier||'',Status:stL(r.status),'Lost reason':r.lostReason||'',Feedback:r.feedback||'','Quoted at':r.quotedAt?r.quotedAt.slice(0,16).replace('T',' '):'',
      'Response hours':responseHours(r)!=null?r2(responseHours(r)):'', 'Sell USD':f.has?f.sell:'','Cost USD':f.has?f.cost:'','Profit USD':f.has?f.profit:'','Margin %':f.has&&f.sell?r2(f.profit/f.sell*100):'',Imported:r.imported?'Yes':'','Created by':r.createdBy,'Updated by':r.updatedBy}},
  exportRows(list,name){if(!XL.need())return;const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(list.map(XL.flat)),name.slice(0,30));XLSX.writeFile(wb,`${name} ${today()}.xlsx`)},
  exportTable(rows,name){if(!XL.need())return;const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows),name.slice(0,30));XLSX.writeFile(wb,`${name} ${today()}.xlsx`)},
  backup(){if(!XL.need())return;const wb=XLSX.utils.book_new();const L=Store.list('rfqs');const sh=r=>calcShipment(r);
    XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(L.map(XL.flat)),'Requests');
    XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(L.flatMap(r=>(r.rates||[]).map(rt=>({Ref:r.ref,Customer:r.customer,Mode:modeL(r.mode),Lane:laneOf(r),Agent:agentName(rt.agentId),Carrier:rt.carrier,Routing:rt.routing,Transit:rt.transit,'Free time':rt.freeTime,Validity:rt.validity,'Total USD':rateTotalUSD(rt,sh(r)),Charges:(rt.lines||[]).map(l=>l.desc+' '+(l.cur||rt.cur)+' '+l.price+basisShort(l)).join('; ')})))),'Agent rates');
    XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(Store.list('agents').map(a=>({Name:a.name,Company:a.company,Country:countryName(a.country),Coverage:a.coverage,Network:a.network,Email:a.email,Phone:a.phone,Modes:(a.modes||[]).join(','),Notes:a.notes}))),'Agents');
    XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(Store.list('customers').map(c=>({Name:c.name,Type:c.type,Salesperson:c.sales,Contact:c.contact,Email:c.email,Phone:c.phone,Notes:c.notes}))),'Customers');
    XLSX.writeFile(wb,`Pricing backup ${today()}.xlsx`)}
};

/* ===== Excel import (daily reports / history) ===== */
const IMP_FIELDS=[
 ['date','Date received',['date','request date','received','received date','rcvd','rfq date','inquiry date','day']],
 ['ref','Reference',['rfq ref','rfq ref.','ref','reference','ref no','rfq','rfq no','request no','inquiry no','file no','deal no','no','#']],
 ['sales','Salesperson (or Agent / House Client)',['sales','salesman','sales person','salesperson','sales rep','sales name','requested by','sales man']],
 ['pricer','Pricing person',['pricing','pricer','handled by','pic','pricing person','priced by']],
 ['customer','Customer / client',['client','customer','account','customer name','client name','company','shipper','consignee']],
 ['source','Source (Sales/Agent/House)',['source','request type','classification','client type','customer type','inquiry type']],
 ['network','Network',['network','networks']],
 ['dir','Direction (Import/Export/Cross)',['import / cross','import/cross','direction','imp/exp','import/export','import / export','exp/imp','trade','bound','im/ex']],
 ['mode','Shipping mode',['shipping mode','mode','service','shipment type','air/sea','transport','freight type','product','mode of transport']],
 ['weight','Weight kg (air)',['weight air','weight (air)','weight','gross weight','gw','g.w','kg','kgs','weight (kg)','actual weight','weight kg','g.w.']],
 ['tier','Weight tier (MIN/45+/100+…)',['w tier air','w. tier (air)','w tier','weight tier','tier','bracket','weight bracket','category']],
 ['chargeable','Chargeable weight',['chargeable','ch.w','cw','c.w','chargeable weight','ch. weight']],
 ['cbm','Volume (CBM)',['cbm','volume','m3','vol']],
 ['pcs','Pieces',['pcs','pieces','packages','pkgs','no of pcs']],
 ['containers','Container 1',['container','containers','equipment','cntr','cont','container type','cntr type','20/40']],
 ['containers2','Container 2',['container 2','container2','containers 2','equipment 2']],
 ['originPort','POL / AOL (port, airport, city or country)',['pol','aol','origin port','port of loading','airport of loading','from','loading port','departure','origin airport','origin']],
 ['originCountry','Origin country',['origin country','from country','country of origin','pol country','aol country']],
 ['destPort','POD / AOD',['pod','aod','destination port','port of discharge','airport of destination','to','discharge port','arrival','destination airport','destination']],
 ['destCountry','Destination country',['destination country','to country','pod country','aod country','dest country']],
 ['incoterm','Terms (Incoterm)',['terms','incoterm','incoterms','term','shipping terms']],
 ['carrier','Shipping line',['local shipping lines','shipping line','shipping lines','line','liner','carrier']],
 ['carrier2','Airline',['local airlines','airline','airlines']],
 ['agentsSent','Agents sent (CP - GW - GS …)',['agent name sent','agent names sent','agents sent','sent to','agents','agents contacted','sent to agents']],
 ['agent','Offer by rate from (selected agent)',['offer by rate from','offer by','rate from','offered by','selected agent','agent','agent name','partner','overseas agent','nominated agent']],
 ['commodity','Commodity',['commodity','cargo','goods','description','cargo description']],
 ['status','Status',['status','result','gained/lost','won/lost','outcome','gained / lost','g/l']],
 ['lostReason','Reason',['reason','lost reason','reason of lost','loss reason','lost because']],
 ['cost','Net cost',['net cost','cost','buy','buying','net','cost price','buying rate','buy rate','total cost']],
 ['sell','Selling price',['selling price','sell','selling','sale','revenue','quoted','offer','selling rate','sell rate','total sell']],
 ['profit','Profit',['profit','gp','gross profit','margin','profit usd']],
 ['currency','Currency',['currency','cur','curr','ccy']],
 ['quotedDate','Quoted date',['quoted date','quote date','sent date','reply date','quotation date','date quoted']],
 ['notes','Notes',['notes','remarks','comment','comments']]
];
const IMP_SIG='v2|';
const Imp={wb:null,file:'',sheet:'',rows:[],hdr:0,map:{},pricer:'',last:null,
  render(m){const S=App.S;const batches=Store.list('batches').sort((a,b)=>(b.createdAt||'').localeCompare(a.createdAt||''));
    if(!Imp.pricer){const u=(App.user||'').toLowerCase();Imp.pricer=S.lists.pricers.find(p=>u&&(p.toLowerCase()===u||u.startsWith(p.toLowerCase())))||''}
    m.innerHTML=`<h1>📑 ${tr('Excel import')}</h1>
    <div class="card"><p class="mut">${tr('IMPORT_HELP')}</p>
      <div class="bar"><button class="btn p" onclick="Imp.pick()">📂 ${tr('Choose file')}</button><span class="mut">${esc(Imp.file)}</span>
      ${Imp.wb?`<label class="f" style="flex-direction:row;align-items:center">${tr('Sheet')}&nbsp;<select onchange="Imp.loadSheet(this.value)">${opts(Imp.wb.SheetNames,Imp.sheet)}</select></label>
      <label class="f" style="flex-direction:row;align-items:center">${tr('Header row')}&nbsp;<input type="number" min="1" style="width:70px" value="${Imp.hdr+1}" onchange="Imp.hdr=Math.max(0,this.value-1);Imp.guess();Imp.render($('#main'))"></label>`:''}</div>
      ${Imp.last?`<div class="info">✓ ${esc(Imp.last)}</div>`:''}</div>
    ${Imp.wb?(Imp.isListSheet()?Imp.listHtml():Imp.mapHtml()):''}
    <div class="card"><h2>${tr('Import batches')}</h2>${batches.length?`<div class="tw"><table class="t"><thead><tr><th>${tr('File')}</th><th>${tr('Sheet')}</th><th>${tr('Pricing person')}</th><th>${tr('New')}</th><th>${tr('Updated')}</th><th>${tr('Unchanged')}</th><th>${tr('Date')}</th><th>${tr('By')}</th><th></th></tr></thead><tbody>${batches.map(b=>`<tr><td>${esc(b.name)}</td><td>${esc(b.sheet)}</td><td>${esc(b.pricer||'')}</td><td>${b.added??b.count}</td><td>${b.updated??''}</td><td>${b.same??''}</td><td>${esc((b.createdAt||'').slice(0,16).replace('T',' '))}</td><td>${esc(b.createdBy||'')}</td><td><button class="btn sm d" onclick="Imp.delBatch('${b.id}')">🗑 ${tr('Delete rows')}</button></td></tr>`).join('')}</tbody></table></div>`:`<div class="empty">${tr('No data yet')}</div>`}</div>`},
  pick(){if(!XL.need())return;const f=$('#filePick');f.accept='.xlsx,.xls,.xlsm,.csv';f.onchange=async()=>{const file=f.files[0];f.value='';if(!file)return;Imp.file=file.name;Imp.last=null;Imp.pricer='';{const fn=normKey(file.name).replace(/\bABDUL/g,'ABDEL');const hit=App.S.lists.pricers.find(p=>fn.includes(normKey(p).replace(/\bABDUL/g,'ABDEL')));if(hit)Imp.pricer=hit}
    const buf=await file.arrayBuffer();Imp.wb=XLSX.read(buf,{type:'array',cellDates:true});
    // pick the sheet that looks most like a daily report
    let best=Imp.wb.SheetNames[0],sc=-1;Imp.wb.SheetNames.forEach(n=>{Imp.loadSheet(n,true);const s=Object.keys(Imp.map).length+(Imp.map.date!=null?5:0)+(Imp.map.ref!=null?3:0);if(s>sc){sc=s;best=n}});Imp.loadSheet(best)};f.click()},
  trimSheet(ws){/* sheets formatted to column XFD: keep only columns/rows that really hold data */let mr=0,mc=0;Object.keys(ws).forEach(k=>{if(k[0]==='!')return;const c=XLSX.utils.decode_cell(k);const v=ws[k];if(v&&v.v!==''&&v.v!=null){if(c.r>mr)mr=c.r;if(c.c>mc)mc=c.c}});return {s:{r:0,c:0},e:{r:mr,c:Math.min(mc,200)}}},
  loadSheet(n,quiet){Imp.sheet=n;const ws=Imp.wb.Sheets[n];const rg=Imp.trimSheet(ws);Imp.rows=XLSX.utils.sheet_to_json(ws,{header:1,defval:'',raw:true,blankrows:true,range:rg});Imp.txt=XLSX.utils.sheet_to_json(ws,{header:1,defval:'',raw:false,blankrows:true,range:rg});
    Imp.hdr=Math.max(0,Imp.rows.findIndex(r=>r.filter(c=>String(c).trim()&&isNaN(c)).length>=3));Imp.guess();if(!quiet)Imp.render($('#main'))},
  headers(){return (Imp.rows[Imp.hdr]||[]).map((h,i)=>String(h||'').trim()||('Column '+(i+1)))},
  norm(s){return s.toLowerCase().replace(/[_\-.:()]+/g,' ').replace(/\s*\/\s*/g,' / ').replace(/\s+/g,' ').trim()},
  guess(){const H=Imp.headers();const sig=IMP_SIG+H.join('|').toLowerCase();const saved=App.S.importMaps[sig];if(saved){Imp.map=Object.assign({},saved);return}
    const N=H.map(Imp.norm);const used=new Set();Imp.map={};
    [0,1].forEach(pass=>IMP_FIELDS.forEach(([k,,syn])=>{if(Imp.map[k]!=null)return;const S2=syn.map(Imp.norm);
      const i=N.findIndex((h,i)=>!used.has(i)&&!/^column \d+$/.test(h)&&S2.some(s=>pass===0?h===s:(s.length>3&&(h===s||h.startsWith(s+' ')||h.endsWith(' '+s)||h.includes(' '+s+' ')))));if(i>=0){Imp.map[k]=i;used.add(i)}}))},
  isListSheet(){return Imp.map.date==null&&Imp.map.ref==null&&Imp.map.sales!=null&&Imp.map.status!=null},
  listHtml(){return `<div class="card"><h2>${tr('Master lists sheet')}</h2><p class="mut">${tr('LISTS_HELP')}</p><div class="bar"><button class="btn p" onclick="Imp.useLists()">✓ ${tr('Use as master lists')}</button></div></div>`},
  useLists(){const H=Imp.headers().map(h=>Imp.norm(h));const col=name=>{const i=H.indexOf(name);return i<0?[]:Imp.rows.slice(Imp.hdr+1).map(r=>String(r[i]??'').trim()).filter(Boolean)};const S=App.S;const L=S.lists;
    const srcWords=['agent','house client','branches','nosco'];const sales=col('sales');if(sales.length){L.salespeople=sales.filter(x=>!srcWords.includes(x.toLowerCase()));const src=sales.filter(x=>srcWords.includes(x.toLowerCase()));if(src.length)L.sources=['Sales'].concat(src)}
    const set=(k,v)=>{if(v.length)L[k]=[...new Set(v)]};set('networks',col('network'));set('incoterms',col('terms'));set('coloaders',col('co loader').concat(col('co-loader')));set('lostReasons',col('reason'));set('containers',col('equipment'));
    const ci=H.indexOf('code');const air=ci<0?[]:Imp.rows.slice(Imp.hdr+1).filter(r=>String(r[ci]||'').trim()).map(r=>String(r[ci]).trim()+' – '+String(r[ci+1]||'').trim()).filter(x=>!/–\s*$/.test(x));
    const lines=col('local shipping lines');if(air.length||lines.length)L.carriers=[...new Set(air.concat(lines))];
    col('currency').forEach(c=>{const k=c.toUpperCase();if(!S.currencies[k])S.currencies[k]=1});
    App.saveSettings(S);Imp.last=tr('Master lists updated');Imp.wb=null;Imp.render($('#main'))},
  mapHtml(){const H=Imp.headers();const S=App.S;const prev=Imp.build(Imp.rows.slice(Imp.hdr+1,Imp.hdr+60),Imp.hdr+1).slice(0,10);const total=Imp.build(Imp.rows.slice(Imp.hdr+1),Imp.hdr+1).length;
    return `<div class="card"><h2>${tr('Column mapping')}</h2>
      <div class="fg" style="margin-bottom:10px"><label class="f">${tr('Pricing person for this file')}<select onchange="Imp.pricer=this.value;Imp.render($('#main'))">${opts(S.lists.pricers,Imp.pricer,'—')}</select></label></div>
      <div class="fg">${IMP_FIELDS.map(([k,l])=>`<label class="f">${tr(l)}<select onchange="Imp.map['${k}']=this.value===''?null:+this.value;Imp.render($('#main'))">${opts(H.map((h,i)=>[i,h]),Imp.map[k]??'',tr('— not in file —'))}</select></label>`).join('')}</div>
      <p class="mut sm" style="margin-top:8px">${tr('DEDUP_HELP')}</p></div>
    <div class="card"><h2>${tr('Preview')} <span class="mut sm">(${total} ${tr('Rows')})</span></h2><div class="tw"><table class="t"><thead><tr><th>${tr('Reference')}</th><th>${tr('Date')}</th><th>${tr('Customer')}</th><th>${tr('Source')}</th><th>${tr('Mode')}</th><th>${tr('Dir')}</th><th>${tr('From')}</th><th>${tr('To')}</th><th>${tr('kg / cbm / cont')}</th><th>${tr('Bracket')}</th><th>${tr('Agents sent')}</th><th>${tr('Agent')}</th><th>${tr('Status')}</th><th class="n">${tr('Profit')}</th></tr></thead><tbody>
      ${prev.map(r=>{const sh=calcShipment(r),f=fin(r);return `<tr><td>${esc(r.ref)}</td><td>${esc(dOnly(r.receivedAt))}</td><td>${esc(r.customer)}</td><td>${esc(r.source)}${r.sales?'<div class="sm mut">'+esc(r.sales)+'</div>':''}</td><td>${modeL(r.mode)}</td><td>${dirL(r.dir)}</td><td>${esc(shortPlace(r,'origin'))}</td><td>${esc(shortPlace(r,'dest'))}</td><td>${r.mode==='FCL'?Object.entries(sh.cont).map(([t,q])=>q+'×'+t).join(' '):sh.ch?fmt(sh.ch,1):''}</td><td>${brk(r)}</td><td class="sm">${esc(splitAgents(r.agentsSent).join(', '))}</td><td>${esc(canonName(r.agentName))}</td><td><span class="tag ${r.status}">${stL(r.status)}</span></td><td class="n">${f.has?'$'+fmt(f.profit):''}</td></tr>`}).join('')}</tbody></table></div>
      <div class="bar" style="margin-top:10px"><div class="sp"></div><button class="btn p" onclick="Imp.go()">⬆ ${tr('Import rows')}</button></div></div>`},
  normStatus(v,reason,hasSell){const s=String(v||'').toLowerCase();const rs=String(reason||'').toLowerCase();
    if(/gain|won|win|confirm|book|approv|accept|success|^ok$|done|nominated|execut/.test(s))return 'Won';if(/lost|lose|declin|reject|expens|failed/.test(s))return 'Lost';if(/cancel/.test(s))return 'Cancelled';
    if(/wait/.test(s)&&/agent/.test(s))return 'Sent';if(/wait|pending|follow|feedback|quoted|offer/.test(s))return 'Quoted';if(/missing|new|open|under|pricing|progress/.test(s))return 'New';
    if(/cancel/.test(rs))return 'Cancelled';return hasSell?'Quoted':'New'},
  normMode(v,hasCont,hasWt){const s=String(v||'').toLowerCase();if(/air/.test(s))return 'AIR';if(/fcl|full/.test(s))return 'FCL';if(/lcl|consol|groupage/.test(s))return 'LCL';if(/break|bulk/.test(s))return 'BB';if(/charter/.test(s))return 'CHT';if(/transit/.test(s))return 'TRN';
    if(/truck|land|road|inland|ftl|ltl/.test(s))return 'LAND';if(/local/.test(s))return 'LOC';if(/sea|ocean|marine/.test(s))return hasCont?'FCL':'LCL';if(/custom|clear/.test(s))return 'OTHER';if(hasCont)return 'FCL';if(hasWt)return 'AIR';return 'OTHER'},
  normDir(v){const s=String(v||'').toLowerCase();if(/imp|inbound|^in$|^i$/.test(s))return 'IMP';if(/exp|outbound|^out$|^e$/.test(s))return 'EXP';if(/cross|third/.test(s))return 'CROSS';if(/other|service/.test(s))return 'SRV';return ''},
  normTier(v){const s=String(v||'').toLowerCase().trim();if(!s)return '';if(/^(min|-\s*45|<\s*45)$/.test(s))return 'MIN';const m=s.match(/^\+?\s*(\d+)\s*\+?$/);return m&&/\+/.test(s)?m[1]+'+':''},
  normRef(v){return String(v==null?'':v).trim().replace(/\s+/g,'').toLowerCase()},
  build(rows,base){base=base==null?Imp.hdr+1:base;const HD=Imp.headers();const g=(row,k)=>Imp.map[k]!=null?row[Imp.map[k]]:'';const S=App.S;const str=(row,k)=>String(g(row,k)??'').trim().replace(/\s+/g,' ');
    return rows.map((row,i)=>{
      const date=parseDateAny(g(row,'date')),cust=str(row,'customer'),modeRaw=str(row,'mode'),pol=str(row,'originPort'),pod=str(row,'destPort'),wt=num(g(row,'weight'));
      const c1=str(row,'containers'),c2=str(row,'containers2');
      /* a record = a row with a Date or an RFQ Ref (formula-only / zero rows are not records) */
      const refv=str(row,'ref');if(!refv&&!date)return null;if(!refv&&![cust,modeRaw,pol,pod,wt||'',c1].some(Boolean))return null;
      let cont=parseContainers(c1+' '+c2);const mode0=Imp.normMode(modeRaw,Object.keys(cont).length,wt||str(row,'tier'));if(!['FCL','OTHER','BB','TRN'].includes(mode0))cont={};
      const mode=Imp.normMode(modeRaw,Object.keys(cont).length,wt||str(row,'tier'));
      const o=resolvePlace(pol,mode),d=resolvePlace(pod,mode);const oc=countryCodeByName(str(row,'originCountry'))||o.cc||'',dc=countryCodeByName(str(row,'destCountry'))||d.cc||'';
      const money=v=>{if(typeof v==='number')return v;const s=String(v||'').trim();return /^[$€£]?\s*-?[\d,]*\.?\d+\s*(usd|eur|euro|gbp|egp|\$)?$/i.test(s)?num(s):0};const sell=money(g(row,'sell')),cost=money(g(row,'cost')),profit=money(g(row,'profit'));
      let dir=Imp.normDir(g(row,'dir'));if(!dir){const home='EG';dir=oc===home&&dc!==home?'EXP':dc===home?'IMP':(oc&&dc?'CROSS':'')}
      // "Sales" column holds either a salesperson or the request source (Agent / House Client / Branches / NOSCO)
      let sales=str(row,'sales'),source=str(row,'source');const srcHit=S.lists.sources.find(x=>x.toLowerCase()===sales.toLowerCase()&&x.toLowerCase()!=='sales');
      if(srcHit){source=source||srcHit;sales=''}else if(!source)source=sales?'Sales':'';else source=S.lists.sources.find(x=>x.toLowerCase().startsWith(source.toLowerCase().slice(0,4)))||source;
      const qd=parseDateAny(g(row,'quotedDate'));const reason=str(row,'lostReason');const stRaw=str(row,'status');
      const r={imported:true,ref:str(row,'ref'),receivedAt:(date||today())+'T09:00',quotedAt:qd?qd+'T12:00:00.000Z':'',customer:canonName(cust),sales,pricer:str(row,'pricer')||Imp.pricer,source,filePricer:!str(row,'pricer'),
        mode,dir,incoterm:str(row,'incoterm').toUpperCase(),originCountry:oc,originPort:o.port||'',originCity:o.port?'':(o.city||''),destCountry:dc,destPort:d.port||'',destCity:d.port?'':(d.city||''),
        commodity:str(row,'commodity'),grossWeight:wt||'',chargeable:num(g(row,'chargeable'))||'',cbm:num(g(row,'cbm'))||'',pcs:num(g(row,'pcs'))||'',tier:Imp.normTier(g(row,'tier')),pieces:[],
        containers:Object.entries(cont).map(([type,qty])=>({type,qty})),
        agentName:splitAgents(str(row,'agent'))[0]||'',offerAgents:splitAgents(str(row,'agent')),offerCarrier:carriersIn(str(row,'agent')).join(', '),agentsSent:splitAgents(str(row,'agentsSent')).join(', '),network:canonName(str(row,'network')),carrier:str(row,'carrier')||str(row,'carrier2'),
        impSell:sell,impCost:cost,impProfit:profit,impCur:(str(row,'currency').toUpperCase().slice(0,3))||'USD',
        status:Imp.normStatus(stRaw,reason,sell),statusRaw:stRaw,lostReason:reason,notes:str(row,'notes'),rates:[],options:[],agentsReq:[],services:[]};
      if(!S.currencies[r.impCur])r.impCur='USD';
      const key=r.ref?'ref:'+Imp.normRef(r.ref):['row',r.receivedAt.slice(0,10),normKey(r.customer),r.originPort||oc||pol.toLowerCase(),r.destPort||dc||pod.toLowerCase(),r.mode,wt||'',c1.toLowerCase()].join('|');
      r.id='imp_'+hash(key);if(!r.ref)r.ref='XL-'+r.id.slice(4,10).toUpperCase();
      const txt=(Imp.txt||[])[base+i]||[];r.raw={};HD.forEach((h,j)=>{const v=String(txt[j]??row[j]??'').trim();if(v&&v!=='0')r.raw[h]=v});r.dateText=String(txt[Imp.map.date]??'');const dv=g(row,'date');r.dateReliable=dv instanceof Date||(typeof dv==='number'&&dv>20000&&dv<80000);if(!date){const mm=String(dv||'').match(/^(\d{1,2})[\/.\-](\d{1,2})$/);const rm=monthFromName(Imp.file,Imp.sheet);const y=(rm||today()).slice(0,4);r.receivedAt=mm?`${y}-${mm[2].padStart(2,'0')}-${mm[1].padStart(2,'0')}T09:00`:(rm?rm+'-01T09:00':r.receivedAt);r.dateReliable=false}
      r.src=[{f:Imp.file,s:Imp.sheet,row:base+i+1}];r.repMonth=monthFromName(Imp.file,Imp.sheet);return r}).filter(Boolean)},
  sigOf(r){const k=['receivedAt','customer','sales','pricer','source','mode','dir','incoterm','originCountry','originPort','originCity','destCountry','destPort','destCity','commodity','grossWeight','chargeable','cbm','pcs','tier','containers','agentName','offerAgents','agentsSent','network','carrier','impSell','impCost','impProfit','impCur','status','lostReason','notes','quotedAt'];return JSON.stringify(k.map(x=>r[x]??''))},
  go(){const built=Imp.build(Imp.rows.slice(Imp.hdr+1));if(!built.length){toast(tr('Nothing to import'));return}
    /* same RFQ Ref used for a different shipment (other mode / POL / POD) inside one file → separate record, flagged */
    const groups={};built.forEach(r=>{if(r.ref.startsWith('XL-'))return;(groups[Imp.normRef(r.ref)]=groups[Imp.normRef(r.ref)]||[]).push(r)});
    Object.values(groups).forEach(g=>{const routes=[];g.forEach(r=>{const rt=[r.mode,r.originPort||r.originCountry||normKey(r.originCity),r.destPort||r.destCountry||normKey(r.destCity)].join('|');let i=routes.indexOf(rt);if(i<0){routes.push(rt);i=routes.length-1}r.refPart=i+1;if(i>0)r.id=r.id+'_'+(i+1)});if(routes.length>1)g.forEach(r=>r.refShared=routes.length)});
    const byId=new Map();built.forEach(r=>{const p=byId.get(r.id);if(p){/* same ref + same route twice in one file: later row wins, blanks filled from the earlier one, both locations kept */Object.keys(r).forEach(k=>{if(r[k]===''||r[k]==null||(Array.isArray(r[k])&&!r[k].length))r[k]=p[k]});r.src=p.src.concat(r.src);r.dupInFile=(p.dupInFile||1)+1}byId.set(r.id,r)});
    const RANK={New:0,Sent:1,Rates:1,Quoted:2,Won:3,Lost:3,Cancelled:3};
    const H=Imp.headers();const S=App.S;S.importMaps[IMP_SIG+H.join('|').toLowerCase()]=Imp.map;App.saveSettings(S);
    let added=0,updated=0,same=0,kept=0;const out=[];
    byId.forEach(r0=>{let r=r0;const ex=Store.data.rfqs[r.id];if(ex&&!ex.deleted){if(!ex.imported){kept++;return}
        /* the same RFQ in another person's sheet: the first sheet owns the record; other sheets only fill blanks or move the status forward */
        if(ex.src&&ex.src[0]&&ex.src[0].f!==Imp.file){const m=JSON.parse(JSON.stringify(ex));Object.keys(r).forEach(k=>{const e=m[k],v=r[k];if((e===''||e==null||(Array.isArray(e)&&!e.length))&&!(v===''||v==null||(Array.isArray(v)&&!v.length)))m[k]=v});
          if((RANK[r.status]||0)>(RANK[m.status]||0)){m.status=r.status;m.statusRaw=r.statusRaw;if(r.lostReason)m.lostReason=r.lostReason}m.raw=Object.assign({},r.raw,ex.raw);m.src=ex.src;r.src.forEach(s=>m.src.push(s));m.src=m.src.filter((s,i,a)=>a.findIndex(x=>x.f===s.f&&x.s===s.s&&x.row===s.row)===i);m.otherFiles=true;r=m}
        else if(ex.otherFiles){/* owner sheet re-imported: keep what the other sheets added */Object.keys(ex).forEach(k=>{const e=ex[k],v=r[k];if((v===''||v==null||(Array.isArray(v)&&!v.length))&&!(e===''||e==null||(Array.isArray(e)&&!e.length)))r[k]=e});
          if((RANK[ex.status]||0)>(RANK[r.status]||0)){r.status=ex.status;r.statusRaw=ex.statusRaw;r.lostReason=ex.lostReason||r.lostReason}r.raw=Object.assign({},ex.raw,r.raw);r.otherFiles=true}
        if(ex.pricer&&(r.filePricer||!r.pricer))r.pricer=ex.pricer;const srcs=(ex.src||[]).slice();(r.src||[]).forEach(s=>{if(!srcs.some(x=>x.f===s.f&&x.s===s.s&&x.row===s.row))srcs.push(s)});r.src=srcs;if(!r.repMonth)r.repMonth=ex.repMonth;
        if(Imp.sigOf(ex)===Imp.sigOf(r)){same++;if(srcs.length!==(ex.src||[]).length){ex.src=srcs;out.push(ex)}return}updated++;r.createdAt=ex.createdAt;r.createdBy=ex.createdBy;r.batchId=ex.batchId;r.batchName=ex.batchName}else{added++}
      r.batchId=r.batchId||'';r.batchName=r.batchName||Imp.file;out.push(r)});
    const b=Store.put('batches',{name:Imp.file,sheet:Imp.sheet,pricer:Imp.pricer,count:byId.size,added,updated,same});out.forEach(r=>{if(!r.batchId)r.batchId=b.id});
    if(out.length)Store.putMany('rfqs',out);
    const ags=new Set(Store.list('agents').map(a=>canonName(a.name)));const names=new Set();out.forEach(r=>{if(r.agentName)names.add(r.agentName);splitAgents(r.agentsSent).forEach(x=>names.add(x))});
    const newA=[...names].filter(n=>n&&!ags.has(n));if(newA.length)Store.putMany('agents',newA.map(n=>({name:n})));
    const cs=new Set(Store.list('customers').map(a=>canonName(a.name)));const newC=[...new Set(out.map(r=>r.customer).filter(Boolean))].filter(n=>!cs.has(n));
    if(newC.length)Store.putMany('customers',newC.map(n=>({name:n,type:(out.find(r=>r.customer===n)||{}).source||''})));
    Imp.last=`${Imp.file}: ${added} ${tr('new')}, ${updated} ${tr('updated')}, ${same} ${tr('unchanged (already in the system)')}${kept?`, ${kept} ${tr('kept (entered in the app)')}`:''}.`;
    toast('✓ '+Imp.last,5000);Imp.wb=null;Imp.file='';Imp.render($('#main'))},
  delBatch(id){const ids=Store.list('rfqs').filter(r=>r.batchId===id).map(r=>r.id);if(!confirm(`${tr('Delete')} ${ids.length} ${tr('Rows')}?`))return;Store.removeMany('rfqs',ids);Store.remove('batches',id);UI.route()}
};
function hash(s){let h=5381;for(let i=0;i<s.length;i++)h=((h<<5)+h+s.charCodeAt(i))|0;return (h>>>0).toString(36)+s.length.toString(36)}

/* ===== Agents ===== */
function agentStats(name,list){const n=canonName(name).toLowerCase();let sent=0,replied=0,cheapest=0,quoted=0,won=0,lost=0,gaps=[],rt=[];
  list.forEach(r=>{const all=rfqAgentsAll(r).map(x=>x.toLowerCase());const sel=rfqAgent(r).toLowerCase()===n;if(!all.includes(n)&&!sel)return;sent++;
    const a=Store.list('agents').find(x=>canonName(x.name).toLowerCase()===n);const mine=(r.rates||[]).filter(x=>a&&x.agentId===a.id);
    if(mine.length||(r.imported&&sel))replied++;
    if(mine.length&&r.rates.length){const sh=calcShipment(r);const best=Math.min(...r.rates.map(x=>rateTotalUSD(x,sh)));const my=Math.min(...mine.map(x=>rateTotalUSD(x,sh)));if(my<=best+0.01)cheapest++;if(best>0)gaps.push((my-best)/best*100);
      const h=hoursBetween(r.sentAt||r.receivedAt,mine[0].receivedAt);if(h!=null&&h>=0)rt.push(h)}
    if(sel){quoted++;if(r.status==='Won')won++;if(r.status==='Lost')lost++}});
  return {sent,replied,cheapest,quoted,won,lost,conv:(won+lost)?won/(won+lost)*100:NaN,gap:gaps.length?gaps.reduce((a,b)=>a+b,0)/gaps.length:NaN,resp:rt.length?rt.reduce((a,b)=>a+b,0)/rt.length:null}}
/* same rules as agentStats(), computed for every agent in a single pass over the requests */
function agentStatsAll(list){const first={};Store.list('agents').forEach(x=>{const k=canonName(x.name).toLowerCase();if(!(k in first))first[k]=x.id});const acc={};
  list.forEach(r=>{const all=new Set(rfqAgentsAll(r).map(x=>x.toLowerCase()));const selN=rfqAgent(r).toLowerCase();all.add(selN);
    all.forEach(n=>{if(!n&&selN!==n)return;const sel=selN===n;if(!sel&&!rfqAgentsAll(r).map(x=>x.toLowerCase()).includes(n))return;const s=acc[n]=acc[n]||{sent:0,replied:0,cheapest:0,quoted:0,won:0,lost:0,gaps:[],rt:[]};s.sent++;
      const aid=first[n];const mine=(r.rates||[]).filter(x=>aid!=null&&x.agentId===aid);if(mine.length||(r.imported&&sel))s.replied++;
      if(mine.length&&r.rates.length){const sh=calcShipment(r);const best=Math.min(...r.rates.map(x=>rateTotalUSD(x,sh)));const my=Math.min(...mine.map(x=>rateTotalUSD(x,sh)));if(my<=best+0.01)s.cheapest++;if(best>0)s.gaps.push((my-best)/best*100);
        const h=hoursBetween(r.sentAt||r.receivedAt,mine[0].receivedAt);if(h!=null&&h>=0)s.rt.push(h)}
      if(sel){s.quoted++;if(r.status==='Won')s.won++;if(r.status==='Lost')s.lost++}})});
  const fin_=s=>({sent:s.sent,replied:s.replied,cheapest:s.cheapest,quoted:s.quoted,won:s.won,lost:s.lost,conv:(s.won+s.lost)?s.won/(s.won+s.lost)*100:NaN,gap:s.gaps.length?s.gaps.reduce((a,b)=>a+b,0)/s.gaps.length:NaN,resp:s.rt.length?s.rt.reduce((a,b)=>a+b,0)/s.rt.length:null});
  const zero=fin_({sent:0,replied:0,cheapest:0,quoted:0,won:0,lost:0,gaps:[],rt:[]});return name=>{const s=acc[canonName(name).toLowerCase()];return s?fin_(s):Object.assign({},zero)}}
const Agents={
  render(m){const L=filtered(null,['agent']);const A=Store.list('agents').sort((a,b)=>a.name.localeCompare(b.name));const ST=agentStatsAll(L);
    const rows=A.map(a=>Object.assign({a},ST(a.name))).sort((x,y)=>y.sent-x.sent);
    m.innerHTML=`<div class="bar"><h1 style="margin:0">🌐 ${tr('Agents')}</h1><span class="mut">${A.length}</span><div class="sp"></div><button class="btn" onclick="XL.exportTable(Agents.table(),'Agents')">⬇ ${tr('Export Excel')}</button><button class="btn p" onclick="Agents.edit()">+ ${tr('Add')}</button></div>${filterBar()}
     <div class="card tight"><div class="tw"><table class="t"><thead><tr><th>${tr('Name')}</th><th>${tr('Country')}</th><th>${tr('Network')}</th><th>${tr('Email')}</th><th class="n">${tr('Sent')}</th><th class="n">${tr('Replies')}</th><th class="n">${tr('Times cheapest')}</th><th class="n">${tr('Avg gap to best')}</th><th class="n">Reply time</th><th class="n">Quoted with</th><th class="n">${tr('Won')}</th><th class="n">${tr('Lost')}</th><th class="n">${tr('Win rate')}</th><th></th></tr></thead><tbody>
     ${rows.map(x=>`<tr><td><b>${esc(x.a.name)}</b>${x.a.company?`<div class="sm mut">${esc(x.a.company)}</div>`:''}</td><td>${esc(countryName(x.a.country))}</td><td>${esc(x.a.network||'')}</td><td class="sm">${esc(x.a.email||'')}</td><td class="n">${x.sent}</td><td class="n">${x.replied}</td><td class="n grn b">${x.cheapest}</td><td class="n">${isNaN(x.gap)?'–':'+'+fmt(x.gap,1)+'%'}</td><td class="n">${fmtHours(x.resp)}</td><td class="n">${x.quoted}</td><td class="n grn">${x.won}</td><td class="n red">${x.lost}</td><td class="n b">${pct(x.conv)}</td>
       <td style="white-space:nowrap"><button class="btn sm n" onclick="Agents.feedback('${x.a.id}')">📝 ${tr('Feedback')}</button> <button class="btn sm" onclick="Agents.edit('${x.a.id}')">✎</button> <button class="btn sm" onclick="F.agent='${esc(x.a.name).replace(/'/g,"\\'")}';location.hash='#dash'">📊</button></td></tr>`).join('')||`<tr><td colspan="14" class="empty">${tr('No data yet')}</td></tr>`}</tbody></table></div></div>`;},
  table(){const L=filtered(null,['agent']);const ST=agentStatsAll(L);return Store.list('agents').map(a=>{const s=ST(a.name);return {Agent:a.name,Company:a.company,Country:countryName(a.country),Network:a.network,Email:a.email,Phone:a.phone,Sent:s.sent,Replies:s.replied,'Times cheapest':s.cheapest,'Avg gap to best %':isNaN(s.gap)?'':r2(s.gap),'Quoted with':s.quoted,Won:s.won,Lost:s.lost,'Win rate %':isNaN(s.conv)?'':r2(s.conv)}})},
  edit(id,fromEd){const a=id?Store.get('agents',id):{name:'',company:'',country:'',coverage:'',network:'',email:'',phone:'',modes:['AIR','FCL','LCL'],notes:''};const S=App.S;
    Modal.open(mhead(id?tr('Edit')+' – '+esc(a.name):tr('Add')+' '+tr('Agent'))+`<div class="fg">
      <label class="f">${tr('Name')}*<input id="aName" value="${esc(a.name)}"></label><label class="f">${tr('Company')}<input id="aCo" value="${esc(a.company||'')}"></label>
      <label class="f">${tr('Country')}${acHtml('country','id="aCountry"',countryName(a.country)||a.country)}</label><label class="f w2">${tr('Coverage (countries / cities)')}<input id="aCov" value="${esc(a.coverage||'')}" placeholder="e.g. China, Hong Kong, Vietnam"></label>
      <label class="f">${tr('Network')}${acHtml('list:networks','id="aNet"',a.network)}</label><label class="f w2">${tr('Email (comma separated)')}<input id="aMail" value="${esc(a.email||'')}"></label><label class="f">${tr('Phone / WhatsApp')}<input id="aPhone" value="${esc(a.phone||'')}"></label>
      <div class="wf chips">${MODES.map(([k,l])=>`<span class="chip ${(a.modes||[]).includes(k)?'on':''}" data-m="${k}" onclick="this.classList.toggle('on')">${tr(l)}</span>`).join('')}</div>
      <label class="f wf">${tr('Notes')}<textarea id="aNotes">${esc(a.notes||'')}</textarea></label></div>
      <div class="bar" style="margin-top:12px">${id?`<button class="btn d" onclick="if(confirm('Delete agent?')){Store.remove('agents','${id}');Modal.close();UI.route()}">🗑 ${tr('Delete')}</button>`:''}<div class="sp"></div><button class="btn" onclick="Modal.close()">${tr('Cancel')}</button><button class="btn p" id="aSave">${tr('Save')}</button></div>`);
    $('#aSave').onclick=()=>{const name=$('#aName').value.trim();if(!name){toast('Name required');return}
      const rec=Object.assign({},a,{name,company:$('#aCo').value,country:countryCodeByName($('#aCountry').value)||$('#aCountry').value,coverage:$('#aCov').value,network:$('#aNet').value,email:$('#aMail').value.replace(/;/g,','),phone:$('#aPhone').value,modes:$$('#mbox [data-m].on').map(x=>x.dataset.m),notes:$('#aNotes').value});
      const saved=Store.put('agents',rec);Modal.close();if(fromEd&&Ed.R){Ed.R.agentsReq.push(saved.id);Ed.save(1);Ed.render()}else UI.route()}},
  feedback(id){const a=Store.get('agents',id);const L=filtered(null,['agent']);const s=agentStats(a.name,L);
    const mine=L.filter(r=>rfqAgent(r).toLowerCase()===a.name.toLowerCase());const reasons={};mine.filter(r=>r.status==='Lost').forEach(r=>{const k=r.lostReason||'Not specified';reasons[k]=(reasons[k]||0)+1});
    const lanes={};L.filter(r=>rfqAgentsAll(r).map(x=>x.toLowerCase()).includes(a.name.toLowerCase())).forEach(r=>{const k=laneOf(r)+' ('+((MODES.find(x=>x[0]===r.mode)||[,r.mode])[1])+')';lanes[k]=(lanes[k]||0)+1});
    const per=periodRange(F.period).join(' to ').replace('0000 to 9999','all time');
    const txt=`Dear ${a.name} team,\n\nPlease find below our performance review for the period ${per}:\n\n• Requests sent to you: ${s.sent}\n• Requests you replied to: ${s.replied}${s.resp!=null?' (average reply time '+fmtHours(s.resp)+')':''}\n• Your rate was the most competitive: ${s.cheapest} time(s)${isNaN(s.gap)?'':'\n• On average your rates were '+fmt(s.gap,1)+'% above the best rate we received'}\n• Shipments quoted to our customers with your rates: ${s.quoted}\n• Won: ${s.won}   • Lost: ${s.lost}${isNaN(s.conv)?'':'   • Success rate: '+fmt(s.conv,1)+'%'}\n${Object.keys(reasons).length?'\nMain reasons for lost shipments:\n'+Object.entries(reasons).sort((x,y)=>y[1]-x[1]).map(([k,v])=>'  - '+k+': '+v).join('\n')+'\n':''}${Object.keys(lanes).length?'\nMain lanes:\n'+Object.entries(lanes).sort((x,y)=>y[1]-x[1]).slice(0,8).map(([k,v])=>'  - '+k+': '+v).join('\n')+'\n':''}\n${s.lost>s.won?'We kindly ask you to review your rates on the above lanes so we can convert more business together.':'Thank you for your support – let us keep growing together.'}\n\nBest regards,\n${App.user}\n${App.S.company.name}`;
    Modal.open(mhead('📝 '+tr('Agent feedback')+' – '+esc(a.name))+`<p class="mut sm">Period and filters follow the current filter bar (${esc(per)}).</p><textarea id="fbTxt" rows="18">${esc(txt)}</textarea>
      <div class="bar" style="margin-top:10px"><div class="sp"></div><button class="btn" onclick="copyText($('#fbTxt').value)">📋 Copy</button><button class="btn" onclick="window.open('https://wa.me/${(a.phone||'').replace(/[^\d]/g,'')}?text='+encodeURIComponent($('#fbTxt').value),'_blank')">🟢 WhatsApp</button><button class="btn p" onclick="location.href='mailto:${encodeURIComponent(a.email||'')}?subject='+encodeURIComponent('Performance review – ${esc(App.S.company.name).replace(/'/g,'')}')+'&body='+encodeURIComponent($('#fbTxt').value)">✉ Email</button></div>`,true)}
};

/* ===== Customers ===== */
const Custs={q:'',
  render(m){const L=filtered(null,['customer']);const names=new Map();Store.list('customers').forEach(c=>{const k=canonName(c.name);if(!names.has(k))names.set(k,Object.assign({},c,{name:k}))});L.forEach(r=>{const k=canonName(r.customer);if(k&&!names.has(k))names.set(k,{name:k})});
    const by={};L.forEach(r=>{const k=canonName(r.customer);(by[k]=by[k]||[]).push(r)});
    const rows=[...names.values()].filter(c=>!Custs.q||c.name.toLowerCase().includes(Custs.q.toLowerCase())).map(c=>Object.assign({c},agg(by[c.name]||[]))).sort((a,b)=>b.n-a.n);
    m.innerHTML=`<div class="bar"><h1 style="margin:0">🏢 ${tr('Customers')}</h1><span class="mut">${rows.length}</span><div class="sp"></div><button class="btn" onclick="XL.exportTable(Custs.table(),'Customers')">⬇ ${tr('Export Excel')}</button><button class="btn p" onclick="Custs.edit()">+ ${tr('Add')}</button></div>${filterBar()}
     <div class="card tight"><input placeholder="🔍 ${tr('Search')}" value="${esc(Custs.q)}" onchange="Custs.q=this.value;UI.route()"></div>
     <div class="card tight"><div class="tw"><table class="t"><thead><tr><th>${tr('Name')}</th><th>${tr('Type')}</th><th>${tr('Salesperson')}</th><th>${tr('Contact')}</th><th class="n">${tr('Requests')}</th><th class="n">${tr('Won')}</th><th class="n">${tr('Lost')}</th><th class="n">${tr('Conversion')}</th><th class="n">${tr('Revenue')}</th><th class="n">${tr('Profit')}</th><th class="n">${tr('Lost profit')}</th><th></th></tr></thead><tbody>
     ${rows.map(x=>`<tr><td><b>${esc(x.c.name)}</b></td><td>${esc(x.c.type||'')}</td><td>${esc(x.c.sales||'')}</td><td class="sm">${esc([x.c.contact,x.c.email,x.c.phone].filter(Boolean).join(' · '))}</td><td class="n">${x.n}</td><td class="n grn">${x.won}</td><td class="n red">${x.lost}</td><td class="n b">${pct(x.conv)}</td><td class="n">$${fmt(x.rev)}</td><td class="n grn">$${fmt(x.profit)}</td><td class="n red">$${fmt(x.lostProfit)}</td>
       <td style="white-space:nowrap"><button class="btn sm n" onclick="F.customer='${esc(x.c.name).replace(/'/g,"\\'")}';location.hash='#dash'">📊 Dashboard</button> ${x.c.id?`<button class="btn sm" onclick="Custs.edit('${x.c.id}')">✎</button>`:''}</td></tr>`).join('')||`<tr><td colspan="12" class="empty">${tr('No data yet')}</td></tr>`}</tbody></table></div></div>`},
  table(){const L=filtered(null,['customer']);const by={};L.forEach(r=>{const k=canonName(r.customer)||'–';(by[k]=by[k]||[]).push(r)});return Object.entries(by).map(([k,v])=>{const a=agg(v);return {Customer:k,Requests:a.n,Won:a.won,Lost:a.lost,Open:a.open,'Conversion %':isNaN(a.conv)?'':r2(a.conv),'Revenue USD':r2(a.rev),'Cost USD':r2(a.cost),'Profit USD':r2(a.profit),'Lost profit USD':r2(a.lostProfit)}})},
  edit(id){const c=id?Store.get('customers',id):{name:'',type:'',sales:'',contact:'',email:'',phone:'',notes:''};const S=App.S;
    Modal.open(mhead(id?esc(c.name):tr('Add')+' '+tr('Customer'))+`<div class="fg"><label class="f w2">${tr('Name')}*<input id="cName" value="${esc(c.name)}"></label><label class="f">${tr('Type')}<select id="cType">${opts(S.lists.sources,c.type,'—')}</select></label>
      <label class="f">${tr('Salesperson')}${acHtml('list:salespeople','id="cSales"',c.sales)}</label><label class="f">${tr('Contact')}<input id="cCon" value="${esc(c.contact||'')}"></label><label class="f">${tr('Email')}<input id="cMail" value="${esc(c.email||'')}"></label><label class="f">${tr('Phone')}<input id="cPh" value="${esc(c.phone||'')}"></label><label class="f wf">${tr('Notes')}<textarea id="cNotes">${esc(c.notes||'')}</textarea></label></div>
      <div class="bar" style="margin-top:12px">${id?`<button class="btn d" onclick="if(confirm('Delete customer?')){Store.remove('customers','${id}');Modal.close();UI.route()}">🗑</button>`:''}<div class="sp"></div><button class="btn" onclick="Modal.close()">${tr('Cancel')}</button><button class="btn p" id="cSave">${tr('Save')}</button></div>`);
    $('#cSave').onclick=()=>{const name=$('#cName').value.trim();if(!name)return;Store.put('customers',Object.assign({},c,{name,type:$('#cType').value,sales:$('#cSales').value,contact:$('#cCon').value,email:$('#cMail').value,phone:$('#cPh').value,notes:$('#cNotes').value}));Modal.close();UI.route()}}
};

/* ===== Reports (pivot) ===== */
const Rep={d1:'customer',d2:'',
  presets:[['Monthly summary','month',''],['Weekly summary','week',''],['Customer × mode','customer','mode'],['Customer × direction','customer','dir'],['Agents','agent',''],['Agent × lane','agent','lane'],['Lanes','lane',''],['Lost analysis','reason','customer'],['Weight brackets','bracket','mode'],['Salesperson','sales',''],['Pricing person','pricer',''],['Source','source',''],['Carrier','carrier','']],
  data(){const L=filtered();const out=[];groupAgg(L,Rep.d1).sort((a,b)=>b.n-a.n||String(a.key).localeCompare(b.key)).forEach(g=>{out.push(Object.assign({k1:g.key,k2:''},g));
      if(Rep.d2){const sub=L.filter(r=>DIMS[Rep.d1][1](r)===g.key);groupAgg(sub,Rep.d2).sort((a,b)=>b.n-a.n).forEach(s=>out.push(Object.assign({k1:'',k2:s.key,sub:1},s)))}});
    if(Rep.d1==='month'||Rep.d1==='week')out.sort((a,b)=>0);return {rows:out,tot:agg(L)}},
  render(m){const {rows,tot}=Rep.data();const D=Object.entries(DIMS).map(([k,v])=>[k,tr(v[0])]);
    const row=(x,cls)=>`<tr class="${cls||''}" ${x.sub?'style="color:#475569"':''}><td>${x.sub?'':'<b>'+esc(x.k1)+'</b>'}</td>${Rep.d2?`<td>${esc(x.k2)}</td>`:''}<td class="n">${x.n}</td><td class="n grn">${x.won}</td><td class="n red">${x.lost}</td><td class="n">${x.open}</td><td class="n b">${pct(x.conv)}</td><td class="n">$${fmt(x.rev)}</td><td class="n">$${fmt(x.cost)}</td><td class="n grn b">$${fmt(x.profit)}</td><td class="n">${pct(x.margin)}</td><td class="n red">$${fmt(x.lostProfit)}</td><td class="n">${fmtHours(x.avgResp)}</td><td class="n">${fmt(x.kg)}</td><td class="n">${fmt(x.cbm,1)}</td><td class="n">${fmt(x.teu)}</td></tr>`;
    m.innerHTML=`<div class="bar"><h1 style="margin:0">📈 ${tr('Reports')}</h1><div class="sp"></div><button class="btn" onclick="Rep.xls()">⬇ ${tr('Export Excel')}</button><button class="btn" onclick="XL.exportRows(filtered(),'Report data')">⬇ Raw data</button></div>${filterBar({status:1})}
    <div class="card tight"><div class="pill-tabs">${Rep.presets.map(p=>`<button class="${Rep.d1===p[1]&&Rep.d2===p[2]?'on':''}" onclick="Rep.d1='${p[1]}';Rep.d2='${p[2]}';UI.route()">${p[0]}</button>`).join('')}</div>
     <div class="fg"><label class="f">${tr('Group by')}<select onchange="Rep.d1=this.value;UI.route()">${opts(D,Rep.d1)}</select></label><label class="f">${tr('Then by')}<select onchange="Rep.d2=this.value;UI.route()">${opts(D,Rep.d2,'—')}</select></label></div></div>
    <div class="card tight"><div class="tw"><table class="t"><thead><tr><th>${tr(DIMS[Rep.d1][0])}</th>${Rep.d2?`<th>${tr(DIMS[Rep.d2][0])}</th>`:''}<th class="n">${tr('Requests')}</th><th class="n">${tr('Won')}</th><th class="n">${tr('Lost')}</th><th class="n">${tr('Open')}</th><th class="n">${tr('Conversion')}</th><th class="n">${tr('Revenue')}</th><th class="n">${tr('Cost')}</th><th class="n">${tr('Profit')}</th><th class="n">${tr('Margin')}</th><th class="n">${tr('Lost profit')}</th><th class="n">${tr('Avg response')}</th><th class="n">Air kg</th><th class="n">LCL cbm</th><th class="n">TEU</th></tr></thead>
      <tbody>${rows.map(x=>row(x)).join('')}${row(Object.assign({k1:tr('Total'),k2:''},tot),'best')}</tbody></table></div></div>`},
  xls(){const {rows,tot}=Rep.data();const map=x=>{const o={[DIMS[Rep.d1][0]]:x.k1};if(Rep.d2)o[DIMS[Rep.d2][0]]=x.k2;return Object.assign(o,{Requests:x.n,Won:x.won,Lost:x.lost,Open:x.open,'Conversion %':isNaN(x.conv)?'':r2(x.conv),'Revenue USD':r2(x.rev),'Cost USD':r2(x.cost),'Profit USD':r2(x.profit),'Margin %':isNaN(x.margin)?'':r2(x.margin),'Lost profit USD':r2(x.lostProfit),'Avg response h':x.avgResp==null?'':r2(x.avgResp),'Air kg':r2(x.kg),'LCL cbm':r2(x.cbm),TEU:x.teu})};
    XL.exportTable(rows.map(map).concat([map(Object.assign({k1:'TOTAL',k2:''},tot))]),'Report '+DIMS[Rep.d1][0])}
};
