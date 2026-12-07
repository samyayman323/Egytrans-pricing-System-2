/* ===== Partner report (EGYTRANS × GEODIS / CARGO PARTNER / GW …) =====
   Automates the monthly intercompany analysis:
   direction (Network → partner→EGYTRANS; Client / Agent Name Sent / Offer by rate from → EGYTRANS→partner),
   GEODIS-WON status basis, 6 pending categories, Air / Ocean, REVIEW REQUIRED, ageing, win rates,
   reconciliation checks and a 4-sheet Excel workbook. Every row stays traceable to file / sheet / Excel row. */
const PR_CATS=['Waiting for EGYTRANS Sales feedback','Waiting for {P} Sales feedback','Waiting for customer confirmation','Waiting for missing shipment details','Internal pricing / quotation preparation','Other / follow-up required'];
const PR_ROLE_SYN={network:['network','networks'],agentsSent:['agent name sent','agent names sent','agents sent','sent to','agents contacted','sent to agents'],agentNo:['agent # sent','agent no sent','agents #','no of agents'],
  offerBy:['offer by rate from','offer by','rate from','offered by','selected agent'],client:['client','customer','account','customer name','client name'],notes:['notes','remarks','comment','comments'],
  status:['status','result','outcome'],reason:['reason','lost reason'],sales:['sales','salesman','sales person','salesperson','sales name'],mode:['shipping mode','mode','shipment type'],
  local:['local shipping lines','local airlines','shipping line','airline','local shipping'],weight:['weight air','weight (air)','weight','gross weight','weight kg'],cont:['container','container 2','equipment'],ref:['rfq ref','ref','reference','rfq'],date:['date']};
function prRole(h){const n=String(h).toLowerCase().replace(/[_\-.:()]+/g,' ').replace(/\s*\/\s*/g,' / ').replace(/\s+/g,' ').trim();
  for(const [k,syn] of Object.entries(PR_ROLE_SYN))if(syn.includes(n))return k;for(const [k,syn] of Object.entries(PR_ROLE_SYN))if(syn.some(s=>s.length>3&&n.includes(s)))return k;return 'other'}
/* keywords of a partner, from the alias table */
function prKeywords(C){const T=aliasTable();const kw=[];Object.entries(T.exact).forEach(([k,c])=>{if(c===C)kw.push({k,kind:k===C?'strict':(k.length<=3?'short':'alias')})});return kw}
/* find partner mentions inside one cell → [{kw,kind}] */
function prMatch(text,C,role){if(!text)return [];const T=aliasTable();const out=[];const K=normKey(text);if(!K)return out;
  if(role==='agentsSent'||role==='offerBy'||role==='client'||role==='network'){splitAgents(text).forEach(a=>{if(a===C){const raw=normKey(text);const hit=prKeywords(C).find(x=>new RegExp('(^| )'+escRe(x.k)+'( |$)').test(raw));const kind=hit?(hit.kind==='alias'&&hit.k.length>=5&&lev(hit.k,C)<=2?'misspell':hit.kind):'alias';out.push({kw:hit?hit.k:C,kind})}})}
  else prKeywords(C).forEach(x=>{const re=new RegExp('(^| )'+escRe(x.k)+'( |$)','g');let m;while(m=re.exec(K)){if(x.kind==='short'){const next=K.slice(m.index+m[0].length).split(' ')[0];const two=normKey(x.k+' '+next);if(next&&T.exact[two]&&T.exact[two]!==C)continue}out.push({kw:x.k,kind:x.kind});break}});
  if(C.length>=5)K.split(' ').forEach(w=>{if(w.length>=5&&w!==C&&!T.exact[w]&&lev(w,C)<=(C.length>=6?2:1))out.push({kw:w,kind:'misspell'})});
  return out}
function prCols(r){if(r.raw&&Object.keys(r.raw).length)return Object.entries(r.raw).map(([h,v])=>({h,role:prRole(h),v:String(v)}));
  return [['Network',r.network],['Agent Name Sent',rfqAgentsAll(r).join(' - ')],['Offer by rate from',rfqAgent(r)],['Client',r.customer],['Status',stL(r.status)],['Reason',r.lostReason],['Notes',[r.notes,r.feedback].filter(Boolean).join(' | ')],['Sales',r.sales||r.source],['Shipping mode',modeL(r.mode)]]
    .filter(x=>x[1]).map(([h,v])=>({h,role:prRole(h),v:String(v)}))}
function prStatusRec(v){const s=String(v||'').toLowerCase();if(/gain|won|win|confirm|book/.test(s))return 'Gained';if(/lost|lose|declin|reject|cancel/.test(s))return 'Lost';return 'Pending'}
function prWinner(row){const ob=row.offerBy?splitAgents(row.offerBy):[];/* airlines / free text excluded */const n=row.notes||'';const m=n.match(/(?:gained|won|taken|awarded|booked|confirmed)\s+(?:by|to|with|via)\s+([A-Za-z][\w&.\-]*(?:\s+[A-Za-z][\w&.\-]*)?)/i)||n.match(/\b([A-Za-z][\w&.\-]+)\s+(?:took|won|got)\b/i);
  const w=new Set(ob);if(m)w.add(canonName(m[1]));w.delete('');return [...w]}
function prPendingCat(row,P){const f=t=>{t=String(t||'').toLowerCase();if(!t)return 0;
    if(/missing|msds|dimension|dims\b|weight|details|cargo info/.test(t))return 4;if(/customer\s*confirm|client\s*confirm|waiting\s*(for\s*)?(the\s*)?(customer|client)/.test(t))return 3;
    if(/under pricing|pricing in progress|preparing|quotation prep|internal pricing/.test(t))return 5;if(/no service|re-?route|declin/.test(t))return 6;
    if(/odoo|sent offer|offer sent|shared with (sales|customer|client)|rate added|sent by mail/.test(t))return 1;
    if(new RegExp('wait\\w*\\s*(for\\s*)?('+escRe(P.toLowerCase())+'|agent)').test(t)||/agent feedback/.test(t))return /replied|received|got (the )?rate|answered/.test(t)?1:2;
    if(/sales/.test(t)&&/wait|feedback/.test(t))return 1;return 0};
  const a=f(row.reason),b=f(row.notes),c=f(row.statusRaw);const cat=a||b||c||6;const src=a?'Reason':b?'Notes':c?'Status':'none';
  const def=/agent/i.test(row.statusRaw)?2:/sales/i.test(row.statusRaw)?1:0;return {cat,src,override:def&&cat!==def?`default for "${row.statusRaw}" is ${def}, ${src} says ${cat}`:''}}
const PR={partner:'GEODIS',month:'',tab:'sum',
  partners(){const T=aliasTable();const s=new Set(Object.values(T.exact));Store.list('rfqs').forEach(r=>{rfqAgentsAll(r).forEach(a=>s.add(a));if(r.network)s.add(canonName(r.network))});return [...s].filter(Boolean).sort()},
  months(){const s=new Set();Store.list('rfqs').forEach(r=>{const m=r.imported?r.repMonth:ym(r.receivedAt);if(m)s.add(m)});return [...s].sort().reverse()},
  analyse(P,month){const own='EGYTRANS';const E2P=`${own} → ${P}`,P2E=`${P} → ${own}`;const rows=[];const all=Store.list('rfqs').filter(r=>!month||(r.imported?(r.repMonth||'Month Not Identified'):ym(r.receivedAt))===month);
    all.forEach(r=>{const cols=prCols(r);const by=role=>cols.filter(c=>c.role===role).map(c=>c.v).join(' | ');
      const locs=[];const kinds=new Set();const kws=new Set();cols.forEach(c=>{const m=prMatch(c.v,P,c.role);if(m.length){locs.push(c.h);m.forEach(x=>{kinds.add(x.kind);kws.add(x.kw)})}});
      if(!locs.length)return;
      const roles=new Set(cols.filter(c=>locs.includes(c.h)).map(c=>c.role));const net=by('network'),sales=by('sales');
      const row={r,src:(r.src&&r.src[0])||{f:'(entered in app)',s:'',row:''},srcAll:r.src||[],kw:[...kws].join(', '),locs,network:net,agentsSent:by('agentsSent'),client:by('client'),notes:by('notes'),offerBy:by('offerBy'),
        statusRaw:by('status'),reason:by('reason'),sales,modeRaw:by('mode'),local:by('local'),dateText:r.imported?(r.dateText||dOnly(r.receivedAt)):dOnly(r.receivedAt),ref:r.ref,weight:r.mode==='AIR'?(num(r.grossWeight)||num(r.chargeable)||''):'' ,flags:[],ev:[]};
      if(kinds.has('misspell'))row.flags.push('Misspelling');if(kinds.has('short'))row.flags.push(`${[...kws].filter(k=>k.length<=3).join('/')} = ${P} (alias)`);if(locs.length>1)row.flags.push('Multiple '+P+' Matches');
      // direction
      const salesEmp=sales&&!App.S.lists.sources.some(x=>x.toLowerCase()===sales.toLowerCase());
      if(roles.has('network')){row.dir=P2E;row.ev.push('Network = '+P)}
      else if(roles.has('client')&&!net){row.dir=E2P;row.ev.push('Client = '+P+', Network blank')}
      else if(roles.has('agentsSent')){row.dir=E2P;row.ev.push(P+' in Agent Name Sent')}
      else if(roles.has('offerBy')&&salesEmp){row.dir=E2P;row.ev.push(P+' in Offer by rate from + Sales "'+sales+'"')}
      else{row.dir='REVIEW REQUIRED';row.ev.push(P+' only in '+locs.join(', ')+' – direction not established');row.flags.push('REVIEW REQUIRED')}
      if(roles.has('client')&&net&&!roles.has('network')){row.flags.push('Contradictory Evidence');row.ev.push('Client = '+P+' but Network = '+net)}
      const others=splitAgents(row.agentsSent+' - '+row.offerBy).filter(a=>a!==P);row.others=[...new Set(others)];if(row.others.length)row.flags.push('Multiple Agents');
      // mode
      const mr=row.modeRaw.toUpperCase();let mode=/AIR/.test(mr)?'Air Freight':/FCL|LCL|BREAK|BULK|SEA|OCEAN/.test(mr)?'Ocean Freight':'';row.modeDetail=/FCL/.test(mr)?'FCL':/LCL/.test(mr)?'LCL':/BREAK|BULK/.test(mr)?'Breakbulk':mr?'Air':'';
      if(!mode){if(Object.keys(calcShipment(r).cont).length){mode='Ocean Freight';row.modeDetail='FCL';row.flags.push('Mode Inferred');row.ev.push('mode inferred from container')}else if(r.mode==='AIR'&&(num(r.grossWeight)||r.tier)){mode='Air Freight';row.flags.push('Mode Inferred');row.ev.push('mode inferred from air weight / tier')}else mode='Unknown'}
      const ch=row.notes.match(/chang\w*\s+to\s+(lcl|fcl|air|sea|ocean)/i);if(ch){const nm=/air/i.test(ch[1])?'Air Freight':'Ocean Freight';if(nm!==mode||true){row.flags.push('Mode Changed');row.ev.push('Notes: "'+ch[0]+'" (recorded: '+(row.modeRaw||'blank')+')');mode=nm;row.modeDetail=ch[1].toUpperCase()}}
      row.mode=mode;
      // status
      row.rec=prStatusRec(row.statusRaw||stL(r.status));row.winner=prWinner(row);row.stat=row.rec;
      if(row.dir===E2P&&row.rec==='Gained'){if(row.winner.includes(P)){row.stat='Gained';row.ev.push(P+' identified as winner');if(row.winner.length>1)row.flags.push('Multiple Winners')}
        else if(row.winner.length){row.stat='Lost';row.ev.push('winner: '+row.winner.join(', ')+' (not '+P+')');row.flags.push('Status Changed')}
        else{row.stat='Lost';row.ev.push('recorded Gained, winner not recorded');row.flags.push('Winner Not Recorded','Status Changed')}}
      if(!row.statusRaw)row.flags.push('No Status');
      if(row.stat==='Pending'){const pc=prPendingCat(row,P);row.cat=pc.cat;row.catSrc=pc.src;if(pc.override)row.ev.push('pending override: '+pc.override)}
      // ageing
      if(r.dateReliable===false||!r.receivedAt){row.age=null;row.flags.push('Unreliable Date')}else row.age=Math.floor((new Date(today())-new Date(dOnly(r.receivedAt)))/864e5);
      if(r.refShared){row.flags.push('Same RFQ Ref – different shipment');row.ev.push('RFQ Ref '+r.ref+' used for '+r.refShared+' different shipments (this is #'+(r.refPart||1)+')')}
      if(row.srcAll.length>1){row.flags.push('Possible Duplicate');row.dup=row.srcAll.map(s=>`${s.f} / ${s.s} / row ${s.row}`).join('; ')}
      rows.push(row)});
    // similar opportunities with different references
    rows.forEach(a=>{const k=[dOnly(a.r.receivedAt),canonName(a.r.customer),a.r.originPort||a.r.originCountry,a.r.destPort||a.r.destCountry,a.mode].join('|');a._k=k});
    rows.forEach(a=>{const sim=rows.filter(b=>b!==a&&b._k===a._k&&b.ref!==a.ref);if(sim.length){a.flags.push('Possible Repeat');a.dup=(a.dup?a.dup+'; ':'')+'similar: '+sim.map(b=>b.ref).join(', ')}});
    const cat=i=>PR_CATS[i-1].replace('{P}',P);rows.forEach(x=>{x.catName=x.cat?cat(x.cat):'';x.flags=[...new Set(x.flags)]});
    return {P,E2P,P2E,rows,all,cat,month}},
  sum(A){const g=(f)=>A.rows.filter(f);const t=(L)=>({n:L.length,g:L.filter(x=>x.stat==='Gained').length,l:L.filter(x=>x.stat==='Lost').length,p:L.filter(x=>x.stat==='Pending').length,kg:L.reduce((s,x)=>s+num(x.weight),0)});
    const out=[];['Air Freight','Ocean Freight'].forEach(m=>[A.E2P,A.P2E].forEach(d=>out.push(Object.assign({m,d},t(g(x=>x.mode===m&&x.dir===d))))));
    [A.E2P,A.P2E].forEach(d=>out.push(Object.assign({m:'TOTAL',d},t(g(x=>x.dir===d)))));out.push(Object.assign({m:'CONSOLIDATED',d:'Total'},t(A.rows)));return out},
  render(m){const parts=PR.partners();if(!parts.includes(PR.partner))PR.partner=parts.includes('GEODIS')?'GEODIS':parts[0]||'';const months=PR.months();
    const A=PR.analyse(PR.partner,PR.month);const S=PR.sum(A);const rv=A.rows.filter(x=>x.dir==='REVIEW REQUIRED');const pend=A.rows.filter(x=>x.stat==='Pending');
    const wr=(L)=>{const g=L.filter(x=>x.stat==='Gained').length,l=L.filter(x=>x.stat==='Lost').length;return [L.length?g/L.length*100:NaN,(g+l)?g/(g+l)*100:NaN]};
    const recG=A.rows.filter(x=>x.rec==='Gained'),chg=A.rows.filter(x=>x.rec!==x.stat);
    const tbl=(h,rows)=>`<div class="tw"><table class="t"><thead><tr>${h.map(x=>`<th>${x}</th>`).join('')}</tr></thead><tbody>${rows.join('')}</tbody></table></div>`;
    const checks=PR.checks(A,S);
    m.innerHTML=`<div id="dashCap"><div class="bar"><h1 style="margin:0">🤝 ${tr('Partner report')}</h1><div class="sp"></div>
      <label class="f" style="flex-direction:row;align-items:center;gap:6px">${tr('Partner')}<select onchange="PR.partner=this.value;UI.route()">${opts(parts,PR.partner)}</select></label>
      <label class="f" style="flex-direction:row;align-items:center;gap:6px">${tr('Reporting month')}<select onchange="PR.month=this.value;UI.route()">${opts(months,PR.month,tr('All months'))}</select></label>
      <button class="btn n noprint" onclick="PR.xlsx()">⬇ Excel (4 sheets)</button><button class="btn noprint" onclick="Pdf.dashboard()">⬇ PDF</button></div>
     <p class="mut sm">${tr('PR_HELP')}</p>
     <div class="kpis">${kpi('Non-Routed · '+A.P2E,fmt(S[5].n),`${S[5].g} ${tr('Gained')} · ${S[5].l} ${tr('Lost')} · ${S[5].p} ${tr('Pending')}`,'b')}${kpi('Routed · '+A.E2P,fmt(S[4].n),`${S[4].g} ${tr('Gained')} · ${S[4].l} ${tr('Lost')} · ${S[4].p} ${tr('Pending')}`,'')}
       ${kpi(tr('Won by')+' '+A.P,fmt(A.rows.filter(x=>x.dir===A.E2P&&x.stat==='Gained').length),tr('of')+' '+S[4].n+' '+A.E2P,'g')}${kpi(tr('Won by other agents'),fmt(A.rows.filter(x=>x.dir===A.E2P&&x.rec==='Gained'&&x.stat==='Lost'&&x.winner.length).length),tr('recorded Gained, winner ≠')+' '+A.P,'r')}
       ${kpi(tr('Pending'),fmt(pend.length),A.rows.filter(x=>x.age>7&&x.stat==='Pending').length+' > 7 '+tr('days'),'a')}${kpi('REVIEW REQUIRED',fmt(rv.length),tr('direction not confirmed'),rv.length?'r':'')}</div>
     ${Hist.block(A.P,PR.month,A,S)}
     <div class="grid g2">
      <div class="card"><h2>1. ${tr('Main intercompany summary')}</h2>${tbl([tr('Transport Mode'),tr('Flow Type'),tr('Inquiries'),tr('Gained'),tr('Lost'),tr('Pending')],S.map(x=>`<tr class="${x.m==='CONSOLIDATED'?'best':''}"><td><b>${x.m}</b></td><td>${esc(x.d)}</td><td class="n">${x.n}</td><td class="n grn">${x.g}</td><td class="n red">${x.l}</td><td class="n">${x.p}</td></tr>`))}<p class="sm mut">CONSOLIDATED = ${S[4].n} + ${S[5].n} + ${rv.length} REVIEW</p></div>
      <div class="card"><h2>3. ${tr('Pending pipeline')}</h2>${tbl([tr('Pending Category'),A.E2P,A.P2E,'REVIEW',tr('Total')],PR_CATS.map((c,i)=>{const L=pend.filter(x=>x.cat===i+1);return `<tr><td>${esc(A.cat(i+1))}</td><td class="n">${L.filter(x=>x.dir===A.E2P).length}</td><td class="n">${L.filter(x=>x.dir===A.P2E).length}</td><td class="n">${L.filter(x=>x.dir==='REVIEW REQUIRED').length}</td><td class="n b">${L.length}</td></tr>`}).concat([`<tr class="best"><td><b>TOTAL PENDING</b></td><td class="n">${pend.filter(x=>x.dir===A.E2P).length}</td><td class="n">${pend.filter(x=>x.dir===A.P2E).length}</td><td class="n">${pend.filter(x=>x.dir==='REVIEW REQUIRED').length}</td><td class="n b">${pend.length}</td></tr>`]))}</div>
      <div class="card"><h2>4. ${tr('Win rates')}</h2>${tbl([tr('Transport Mode'),tr('Flow Type'),'Gained / Inquiries','Gained / (Gained+Lost)'],S.filter(x=>x.m!=='CONSOLIDATED').map(x=>{const L=A.rows.filter(y=>(x.m==='TOTAL'||y.mode===x.m)&&y.dir===x.d);const w=wr(L);return `<tr><td>${x.m}</td><td>${esc(x.d)}</td><td class="n">${pct(w[0])}</td><td class="n b">${pct(w[1])}</td></tr>`}))}
        <h3>${tr('Recorded basis vs')} ${A.P}-WON (${A.E2P})</h3>${(()=>{const L=A.rows.filter(x=>x.dir===A.E2P);const rg=L.filter(x=>x.rec==='Gained').length,ag=L.filter(x=>x.stat==='Gained').length,al=L.filter(x=>x.stat==='Lost').length,rl=L.filter(x=>x.rec==='Lost').length,ch=L.filter(x=>x.rec!==x.stat).length;const r1=(rg+rl)?rg/(rg+rl)*100:NaN,r2_=(ag+al)?ag/(ag+al)*100:NaN;
          return tbl(['',tr('Value')],[`<tr><td>${tr('Recorded Gained')}</td><td class="n">${rg}</td></tr>`,`<tr><td>Gained (${A.P}-WON)</td><td class="n grn">${ag}</td></tr>`,`<tr><td>Lost (${A.P}-WON)</td><td class="n red">${al}</td></tr>`,`<tr><td>${tr('Records changed')}</td><td class="n">${ch}</td></tr>`,`<tr><td>${tr('Win rate recorded → adjusted')}</td><td class="n">${pct(r1)} → ${pct(r2_)}</td></tr>`])})()}</div>
      <div class="card"><h2>5. ${tr('Business volume')}</h2>${tbl([tr('Flow Type'),'Air inquiries','Air kg','kg Gained','kg Lost','kg Pending','FCL','LCL','Breakbulk'],[A.E2P,A.P2E].map(d=>{const L=A.rows.filter(x=>x.dir===d);const air=L.filter(x=>x.mode==='Air Freight');const kg=f=>fmt(air.filter(f).reduce((s,x)=>s+num(x.weight),0));
          return `<tr><td>${esc(d)}</td><td class="n">${air.length}</td><td class="n b">${kg(()=>1)}</td><td class="n">${kg(x=>x.stat==='Gained')}</td><td class="n">${kg(x=>x.stat==='Lost')}</td><td class="n">${kg(x=>x.stat==='Pending')}</td><td class="n">${L.filter(x=>x.modeDetail==='FCL').length}</td><td class="n">${L.filter(x=>x.modeDetail==='LCL').length}</td><td class="n">${L.filter(x=>x.modeDetail==='Breakbulk').length}</td></tr>`}))}<p class="sm mut">${tr('Weights of rows flagged Possible Duplicate are counted once (one record per reference).')}</p></div>
      <div class="card"><h2>6. ${tr('Major bottlenecks')}</h2>${tbl([tr('Pending Category'),tr('Records'),'> 7 d','> 14 d',tr('Age unknown'),tr('Next action')],PR_CATS.map((c,i)=>{const L=pend.filter(x=>x.cat===i+1);if(!L.length)return '';const act=['Chase EGYTRANS Sales for feedback','Chase '+A.P+' for reply','Ask customer to confirm','Request missing details (dims / weight / MSDS)','Finish quotation','Assign owner and follow up'][i];
          return `<tr><td>${esc(A.cat(i+1))}</td><td class="n b">${L.length}</td><td class="n">${L.filter(x=>x.age>7).length}</td><td class="n red">${L.filter(x=>x.age>14).length}</td><td class="n">${L.filter(x=>x.age==null).length}</td><td>${act}<div class="sm mut">${L.slice(0,8).map(x=>esc(x.ref)).join(', ')}${L.length>8?' …':''}</div></td></tr>`}))}</div>
      <div class="card"><h2>7. ${tr('Recommendations')}</h2><ul style="margin:0;padding-inline-start:18px;line-height:1.7">${PR.recos(A,S).map(x=>`<li>${esc(x)}</li>`).join('')}</ul></div>
      <div class="card"><h2>8. ${tr('Data quality checks')}</h2>${tbl([tr('Check'),tr('Difference'),''],checks.map(c=>`<tr><td>${esc(c[0])}</td><td class="n">${c[1]}</td><td><span class="tag ${c[1]===0?'Won':'Lost'}">${c[1]===0?'PASS':'FAIL'}</span></td></tr>`))}</div>
     </div>
     <div class="card"><h2>2. REVIEW REQUIRED (${rv.length})</h2>${rv.length?PR.rowTable(rv.slice(0,200)):`<div class="alert ok">✓ ${tr('None')}</div>`}</div>
     <div class="card"><h2>${tr('Status changes')} (${chg.length})</h2>${chg.length?tbl([tr('Source'),tr('Reference'),tr('Recorded'),tr('Reporting'),tr('Winner'),tr('Evidence')],chg.map(x=>`<tr><td class="sm">${esc(x.src.f)} / ${esc(x.src.s)} / ${x.src.row}</td><td>${esc(x.ref)}</td><td>${x.rec}</td><td><b>${x.stat}</b></td><td>${esc(x.winner.join(', ')||'not recorded')}</td><td class="sm">${esc(x.ev.join('; '))}</td></tr>`)):`<div class="alert ok">✓ ${tr('None')}</div>`}</div>
     <div class="card"><h2>${tr('Row-by-Row')} (${A.rows.length})</h2>${PR.rowTable(A.rows)}</div></div>`},
  rowTable(L){return `<div class="tw"><table class="t"><thead><tr><th>${tr('Source')}</th><th>${tr('Reference')}</th><th>${tr('Date')}</th><th>${tr('Keyword')}</th><th>${tr('Found in')}</th><th>${tr('Flow')}</th><th>${tr('Mode')}</th><th>${tr('Recorded')}</th><th>${tr('Status')}</th><th>${tr('Pending Category')}</th><th>${tr('Evidence')}</th><th>${tr('Flags')}</th></tr></thead><tbody>
    ${L.map(x=>`<tr class="click" onclick="location.hash='#rfq/${x.r.id}'"><td class="sm">${esc(x.src.f)}<br>${esc(x.src.s)} · ${tr('row')} ${x.src.row}</td><td><b>${esc(x.ref)}</b></td><td>${esc(x.dateText)}</td><td>${esc(x.kw)}</td><td class="sm">${esc(x.locs.join(', '))}</td><td>${esc(x.dir)}</td><td>${esc(x.mode)}</td><td>${esc(x.statusRaw||'–')}</td><td><span class="tag ${x.stat==='Gained'?'Won':x.stat==='Lost'?'Lost':'Quoted'}">${x.stat}</span></td><td class="sm">${esc(x.catName)}</td><td class="sm">${esc(x.ev.join('; '))}</td><td class="sm red">${esc(x.flags.join(', '))}</td></tr>`).join('')}</tbody></table></div>`},
  checks(A,S){const rv=A.rows.filter(x=>x.dir==='REVIEW REQUIRED').length;const pend=A.rows.filter(x=>x.stat==='Pending');
    return [['Matched rows − (classified + review)',A.rows.length-(S[4].n+S[5].n+rv)],['Directional + review − consolidated',(S[4].n+S[5].n+rv)-S[6].n],['Inquiries − (Gained + Lost + Pending)',S[6].n-(S[6].g+S[6].l+S[6].p)],
      ['Pending categories − total pending',pend.length-PR_CATS.reduce((s,c,i)=>s+pend.filter(x=>x.cat===i+1).length,0)],['Status changes not explained',A.rows.filter(x=>x.rec!==x.stat&&!x.ev.length).length],['Rows without a source location',A.rows.filter(x=>!x.src||x.src.row==null).length]]},
  recos(A,S){const o=[];const E=A.rows.filter(x=>x.dir===A.E2P);const won=E.filter(x=>x.stat==='Gained').length,other=E.filter(x=>x.rec==='Gained'&&x.stat==='Lost'&&x.winner.length).length,nw=E.filter(x=>x.flags.includes('Winner Not Recorded')).length;
    const pend=A.rows.filter(x=>x.stat==='Pending');const p1=pend.filter(x=>x.cat===1).length,p2=pend.filter(x=>x.cat===2).length,old=pend.filter(x=>x.age>14).length;
    if(other)o.push(`${other} ${A.E2P} inquiries were won by other agents – compare ${A.P}'s rates on those lanes and share the gap with ${A.P}.`);
    if(nw)o.push(`${nw} recorded-Gained rows have no winner recorded – fill "Offer by rate from" for every Gained row.`);
    if(p2)o.push(`${p2} inquiries are waiting for ${A.P} – send ${A.P} a weekly open-items list.`);
    if(p1)o.push(`${p1} inquiries are waiting for EGYTRANS Sales feedback – review them in the weekly sales meeting.`);
    if(old)o.push(`${old} pending inquiries are older than 14 days – close them as Lost or follow up.`);
    const rv=A.rows.filter(x=>x.dir==='REVIEW REQUIRED').length;if(rv)o.push(`${rv} rows mention ${A.P} without clear direction – fill the Network column for inquiries received from ${A.P}.`);
    const P2=A.rows.filter(x=>x.dir===A.P2E);if(P2.length){const g=P2.filter(x=>x.stat==='Gained').length;o.push(`${A.P} sent ${P2.length} inquiries to EGYTRANS; ${g} gained (${pct(P2.length?g/P2.length*100:NaN)}).`)}
    if(!o.length)o.push('No issues found for this selection.');return o},
  xlsx(){if(!XL.need())return;const A=PR.analyse(PR.partner,PR.month);const S=PR.sum(A);const wb=XLSX.utils.book_new();const RB="'Row-by-Row'";
    const H=['Source File','Source Row','Matched Keyword','Network','Agent Name Sent','Client','Notes','Transport Mode','Flow Direction','Status','Pending Category','Classification Evidence','Worksheet','Date As Recorded','RFQ Ref','Sales','Offer by rate from','Match Locations','Mode As Recorded','Status As Recorded','Reason','Air Weight KG','Other Agents Identified','Identified Winner','Flags','Duplicate / Possible Repeat Reference'];
    const rows=A.rows.map(x=>[x.src.f,x.src.row,x.kw,x.network,x.agentsSent,x.client,x.notes,x.mode,x.dir,x.stat,x.catName,x.ev.join('; '),x.src.s,x.dateText,x.ref,x.sales,x.offerBy,x.locs.join(', '),x.modeRaw,x.statusRaw,x.reason,x.weight===''?'':num(x.weight),x.others.join(', '),x.winner.join(', '),x.flags.join(', '),x.dup||'']);
    const rb=XLSX.utils.aoa_to_sheet([H].concat(rows));rb['!cols']=H.map((h,i)=>({wch:[22,8,12,14,30,22,40,14,24,10,34,60,10,14,16,18,18,24,12,22,22,10,24,18,30,30][i]}));rb['!autofilter']={ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:rows.length,c:H.length-1}})};
    const n=rows.length+1;const col=c=>`${RB}!$${c}$2:$${c}$${Math.max(n,2)}`;const cf=(mode,dir,st)=>`COUNTIFS(${mode?col('H')+',"'+mode+'",':''}${col('I')},"${dir}"${st?','+col('J')+',"'+st+'"':''})`;
    const ms=[['EGYTRANS × '+A.P+' — Intercompany Business Performance',''],['Reporting month',A.month||'All months'],['Generated',today()],[],['Transport Mode','Flow Type','Inquiries','Gained','Lost','Pending']];
    const fcell=(f,v)=>({t:'n',f,v});
    S.forEach(x=>{const m=x.m==='TOTAL'||x.m==='CONSOLIDATED'?'':x.m;if(x.m==='CONSOLIDATED'){ms.push([x.m,x.d,fcell(`COUNTA(${col('A')})`,x.n),fcell(`COUNTIF(${col('J')},"Gained")`,x.g),fcell(`COUNTIF(${col('J')},"Lost")`,x.l),fcell(`COUNTIF(${col('J')},"Pending")`,x.p)]);return}
      ms.push([x.m,x.d,fcell(cf(m,x.d,''),x.n),fcell(cf(m,x.d,'Gained'),x.g),fcell(cf(m,x.d,'Lost'),x.l),fcell(cf(m,x.d,'Pending'),x.p)])});
    const rvN=A.rows.filter(x=>x.dir==='REVIEW REQUIRED').length;ms.push([],['REVIEW REQUIRED','Records'],['Air Freight',fcell(cf('Air Freight','REVIEW REQUIRED',''),A.rows.filter(x=>x.dir==='REVIEW REQUIRED'&&x.mode==='Air Freight').length)],['Ocean Freight',fcell(cf('Ocean Freight','REVIEW REQUIRED',''),A.rows.filter(x=>x.dir==='REVIEW REQUIRED'&&x.mode==='Ocean Freight').length)],['Unknown / Unclassified',fcell(cf('Unknown','REVIEW REQUIRED',''),A.rows.filter(x=>x.dir==='REVIEW REQUIRED'&&x.mode==='Unknown').length)],['TOTAL',fcell(`COUNTIF(${col('I')},"REVIEW REQUIRED")`,rvN)]);
    ms.push([],['Pending Category',A.E2P,A.P2E,'Total']);const pend=A.rows.filter(x=>x.stat==='Pending');
    PR_CATS.forEach((c,i)=>{const nm=A.cat(i+1);ms.push([nm,fcell(`COUNTIFS(${col('K')},"${nm}",${col('I')},"${A.E2P}")`,pend.filter(x=>x.cat===i+1&&x.dir===A.E2P).length),fcell(`COUNTIFS(${col('K')},"${nm}",${col('I')},"${A.P2E}")`,pend.filter(x=>x.cat===i+1&&x.dir===A.P2E).length),fcell(`COUNTIF(${col('K')},"${nm}")`,pend.filter(x=>x.cat===i+1).length)])});
    const pr=ms.length+1;ms.push(['TOTAL PENDING',fcell(`SUM(B${pr-6}:B${pr-1})`,pend.filter(x=>x.dir===A.E2P).length),fcell(`SUM(C${pr-6}:C${pr-1})`,pend.filter(x=>x.dir===A.P2E).length),fcell(`SUM(D${pr-6}:D${pr-1})`,pend.length)]);
    ms.push([],['Data quality check','Difference','Result']);PR.checks(A,S).forEach(c=>{const r=ms.length+1;ms.push([c[0],c[1],{t:'s',f:`IF(B${r}=0,"PASS","FAIL")`,v:c[1]===0?'PASS':'FAIL'}])});
    ms.push([],['Recommendations']);PR.recos(A,S).forEach(x=>ms.push([x]));
    const msws=XLSX.utils.aoa_to_sheet(ms);msws['!cols']=[{wch:44},{wch:28},{wch:12},{wch:10},{wch:10},{wch:10}];
    const rec=[['Total worksheets / files',[...new Set(A.rows.flatMap(x=>x.srcAll.map(s=>s.f+'|'+s.s)))].length],['Total records in selection',A.all.length],['Total '+A.P+'-related unique rows',A.rows.length],['Possible duplicates',A.rows.filter(x=>x.flags.includes('Possible Duplicate')).length],['Possible repeats (different ref)',A.rows.filter(x=>x.flags.includes('Possible Repeat')).length],['REVIEW REQUIRED',rvN],[],['Keyword','Rows']];
    const kwc={};A.rows.forEach(x=>x.kw.split(', ').forEach(k=>kwc[k]=(kwc[k]||0)+1));Object.entries(kwc).forEach(e=>rec.push(e));rec.push([],['Column','Rows containing keyword']);
    const cc={};A.rows.forEach(x=>x.locs.forEach(l=>cc[l]=(cc[l]||0)+1));Object.entries(cc).forEach(e=>rec.push(e));
    rec.push([],['Recorded-Gained reconciliation'],['Source File','Worksheet','Source Row','Flow Direction','Original Status','Identified Winner',A.P+'-WON Status','Evidence']);A.rows.filter(x=>x.rec==='Gained').forEach(x=>rec.push([x.src.f,x.src.s,x.src.row,x.dir,x.statusRaw,x.winner.join(', ')||'not recorded',x.stat,x.ev.join('; ')]));
    rec.push([],['Duplicates / repeats'],['RFQ Ref','Locations']);A.rows.filter(x=>x.dup).forEach(x=>rec.push([x.ref,x.dup]));rec.push([],['Manual count','No manual count was supplied. No previous month\'s count has been reused.']);
    const recws=XLSX.utils.aoa_to_sheet(rec);recws['!cols']=[{wch:30},{wch:40},{wch:10},{wch:24},{wch:22},{wch:22},{wch:14},{wch:60}];
    const rules=[['Rule','Description'],['Reporting month','From file name / worksheet name (e.g. "Nov"); never from row dates. "Month Not Identified" if absent.'],['Records','A record is a row with a Date or RFQ Ref; blank / formula-only / zero rows are ignored.'],['Keywords','From Settings → aliases for '+A.P+': '+prKeywords(A.P).map(k=>k.k).join(', ')+'. Standalone tokens only; misspellings (edit distance ≤2) flagged.'],
      ['Direction',`Network = ${A.P} → ${A.P2E}. Client = ${A.P} with blank Network, Agent Name Sent, or Offer by rate from + EGYTRANS salesperson → ${A.E2P}. Otherwise REVIEW REQUIRED.`],['Mode','AIR → Air Freight; FCL / LCL / Break bulk → Ocean Freight; blank mode inferred from container / air weight (flagged); "changed to …" in Notes applied (flagged).'],
      ['Status',`${A.E2P}: Gained only when ${A.P} is the identified winner (Offer by rate from / Notes); other winner → Lost; no winner → Lost (Winner Not Recorded). ${A.P2E}: recorded outcome.`],['Pending','One category per row, evidence order Reason → Notes → Status; defaults: Waiting Sales → EGYTRANS Sales, Waiting agent → '+A.P+'.'],
      ['Duplicates','One record per RFQ Ref in the app; every file / sheet / row where it appeared is listed and flagged Possible Duplicate. Similar rows with different refs flagged Possible Repeat.'],['Ageing','Days from the recorded Excel date to today, only when the date is a real Excel date; otherwise "Not Reliably Determined".'],[],
      ['No.','Source File','Worksheet','Source Row','Issue','Why confirmation is needed']];
    A.rows.filter(x=>x.flags.some(f=>/REVIEW|Contradictory|Winner Not Recorded|Misspelling|Unreliable/.test(f))).forEach((x,i)=>rules.push([i+1,x.src.f,x.src.s,x.src.row,x.flags.join(', '),x.ev.join('; ')]));
    const rws=XLSX.utils.aoa_to_sheet(rules);rws['!cols']=[{wch:18},{wch:90},{wch:12},{wch:10},{wch:40},{wch:60}];
    XLSX.utils.book_append_sheet(wb,msws,'Management Summary');XLSX.utils.book_append_sheet(wb,rb,'Row-by-Row');XLSX.utils.book_append_sheet(wb,recws,'Reconciliation');XLSX.utils.book_append_sheet(wb,rws,'Rules and open points');
    wb.Workbook={CalcPr:{fullCalcOnLoad:true}};XLSX.writeFile(wb,`EGYTRANS x ${A.P} ${A.month||'all'} ${today()}.xlsx`)}
};
