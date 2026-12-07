/* ===== Historical partner totals + "given vs received" for every agent =====
   Historical totals: summary figures that exist only as a table (e.g. GEODIS Jan–Oct), stored per partner and period.
   Routed (Sales → partner) = EGYTRANS → partner, Non-Routed (partner → Sales) = partner → EGYTRANS. */
const HIST_ROWS=[['Air Freight','E2P'],['Air Freight','P2E'],['Ocean Freight','E2P'],['Ocean Freight','P2E']];
const flowLabel=(f,P)=>f==='E2P'?`Routed – EGYTRANS → ${P}`:`Non-Routed – ${P} → EGYTRANS`;
const Hist={
  list(P){return Store.list('hist').filter(h=>!P||h.partner===P).sort((a,b)=>(a.from||'').localeCompare(b.from||''))},
  inRange(h,a,b){return (h.from||'')+'-01'>=a.slice(0,10)&&(h.to||h.from||'')+'-28'<=b.slice(0,10)},
  /* parse a pasted table such as "Air Freight  Routed (Sales → Geodis)  351  25 (7.12%)  321 (91.45%)  5 (1.43%)" */
  parse(text){const out={};String(text||'').split('\n').forEach(line=>{const L=line.toLowerCase();if(/total|consolidated/.test(L))return;
      const mode=/air/.test(L)?'Air Freight':/ocean|sea|fcl|lcl/.test(L)?'Ocean Freight':'';if(!mode)return;
      const flow=/non[\s-]*routed|→\s*sales|->\s*sales|to sales/.test(L)?'P2E':/routed|sales\s*(→|->)/.test(L)?'E2P':'';if(!flow)return;
      const nums=line.replace(/\([^)]*%\)/g,' ').replace(/\d+(\.\d+)?\s*%/g,' ').replace(/[,]/g,'').match(/\b\d+\b/g)||[];if(nums.length<2)return;
      const [n,g,l,p]=nums.map(Number);out[mode+'|'+flow]={n,g:g||0,l:l||0,p:p||0}});return out},
  edit(id,P){const h=id?Store.get('hist',id):{partner:P||PR.partner,from:new Date().getFullYear()+'-01',to:new Date().getFullYear()+'-10',rows:{},note:''};Hist.D=JSON.parse(JSON.stringify(h));Hist.draw()},
  draw(){const h=Hist.D;const parts=PR.partners();
    Modal.open(mhead('📚 '+tr('Historical totals'))+`<p class="mut sm">${tr('HIST_HELP')}</p>
      <div class="fg"><label class="f">${tr('Partner')}<select id="hP">${opts(parts,h.partner)}</select></label><label class="f">${tr('From')}<input type="month" id="hF" value="${esc(h.from)}"></label><label class="f">${tr('To')}<input type="month" id="hT" value="${esc(h.to)}"></label><label class="f w2">${tr('Notes')}<input id="hN" value="${esc(h.note||'')}"></label></div>
      <details class="card tight" style="background:#f8fafc;margin-top:10px" open><summary style="cursor:pointer;font-weight:600;color:var(--pri)">📋 ${tr('Paste the summary table')}</summary><textarea id="hPaste" rows="6" style="margin-top:8px" placeholder="Air Freight	Routed (Sales → Geodis)	351	25 (7.12%)	321 (91.45%)	5 (1.43%)"></textarea><div class="bar" style="margin-top:6px"><button class="btn n" onclick="Hist.sync();Object.assign(Hist.D.rows,Hist.parse($('#hPaste').value));Hist.draw()">🔎 ${tr('Read text')}</button></div></details>
      <div class="tw" style="margin-top:10px"><table class="t"><thead><tr><th>${tr('Transport Mode')}</th><th>${tr('Flow Type')}</th><th>${tr('Inquiries')}</th><th>${tr('Gained')}</th><th>${tr('Lost')}</th><th>${tr('Pending')}</th><th>${tr('Check')}</th></tr></thead><tbody>
      ${HIST_ROWS.map(([m,f])=>{const v=h.rows[m+'|'+f]||{};const ok=!v.n||(+v.g||0)+(+v.l||0)+(+v.p||0)===+v.n;return `<tr><td>${m}</td><td>${esc(flowLabel(f,h.partner))}</td>${['n','g','l','p'].map(k=>`<td><input type="number" min="0" style="width:80px" data-hk="${m}|${f}|${k}" value="${esc(v[k]??'')}"></td>`).join('')}<td><span class="tag ${ok?'Won':'Lost'}">${ok?'PASS':'G+L+P ≠ '+v.n}</span></td></tr>`}).join('')}</tbody></table></div>
      <div class="bar" style="margin-top:12px">${h.id?`<button class="btn d" onclick="if(confirm('Delete?')){Store.remove('hist','${h.id}');Modal.close();UI.route()}">🗑 ${tr('Delete')}</button>`:''}<div class="sp"></div><button class="btn" onclick="Modal.close()">${tr('Cancel')}</button><button class="btn p" onclick="Hist.save()">${tr('Save')}</button></div>`,true)},
  sync(){const h=Hist.D;h.partner=$('#hP').value;h.from=$('#hF').value;h.to=$('#hT').value||h.from;h.note=$('#hN').value;$$('#mbox [data-hk]').forEach(el=>{const [m,f,k]=el.dataset.hk.split('|');const key=m+'|'+f;h.rows[key]=h.rows[key]||{};h.rows[key][k]=el.value===''?'':+el.value})},
  save(){Hist.sync();const h=Hist.D;if(!h.from){toast(tr('From')+'?');return}Store.put('hist',h);Modal.close();UI.route()},
  /* totals of history entries inside a period (reporting-month string 'YYYY-MM' or '' = all) */
  totals(P,month){const t={};const L=Hist.list(P).filter(h=>!month||(h.from<=month&&(h.to||h.from)>=month&&h.from===(h.to||h.from)));
    L.forEach(h=>HIST_ROWS.forEach(([m,f])=>{const v=h.rows[m+'|'+f];if(!v)return;const k=m+'|'+f;t[k]=t[k]||{n:0,g:0,l:0,p:0};['n','g','l','p'].forEach(x=>t[k][x]+=num(v[x]))}));return {t,L}},
  block(P,month,A,S){const {t,L}=Hist.totals(P,month);const all=Hist.list(P);
    const head=`<div class="bar"><h2 style="margin:0">📚 ${tr('Historical totals')} – ${esc(P)}</h2><div class="sp"></div><button class="btn sm p noprint" onclick="Hist.edit(null,'${esc(P).replace(/'/g,"\\'")}')">+ ${tr('Add historical totals')}</button></div>`;
    if(!all.length)return `<div class="card">${head}<p class="mut sm">${tr('HIST_EMPTY')}</p></div>`;
    const sumRow=(m,f)=>{const h=t[m+'|'+f]||{n:0,g:0,l:0,p:0};const live=S.find(x=>x.m===m&&x.d===(f==='E2P'?A.E2P:A.P2E))||{n:0,g:0,l:0,p:0};return {h,live,c:{n:h.n+live.n,g:h.g+live.g,l:h.l+live.l,p:h.p+live.p}}};
    const cell=(x)=>`<td class="n">${x.n}</td><td class="n grn">${x.g} <span class="mut sm">${pct(x.n?x.g/x.n*100:NaN)}</span></td><td class="n red">${x.l}</td><td class="n">${x.p}</td>`;
    const tot={h:{n:0,g:0,l:0,p:0},live:{n:0,g:0,l:0,p:0},c:{n:0,g:0,l:0,p:0}};const body=HIST_ROWS.map(([m,f])=>{const r=sumRow(m,f);['h','live','c'].forEach(k=>['n','g','l','p'].forEach(x=>tot[k][x]+=r[k][x]));return `<tr><td>${m}</td><td>${esc(flowLabel(f,P))}</td>${cell(r.h)}${cell(r.live)}${cell(r.c)}</tr>`}).join('');
    return `<div class="card">${head}
      <div class="sm mut" style="margin:6px 0">${all.map(h=>`<a href="#" onclick="Hist.edit('${h.id}');return false">${esc(h.from)}${h.to&&h.to!==h.from?' → '+esc(h.to):''}</a>${h.note?' ('+esc(h.note)+')':''}`).join(' · ')}</div>
      ${month&&!L.length?`<p class="mut sm">${tr('HIST_MONTH')}</p>`:`<div class="tw"><table class="t"><thead><tr><th rowspan="2">${tr('Transport Mode')}</th><th rowspan="2">${tr('Flow Type')}</th><th colspan="4" style="text-align:center">${tr('Historical (entered)')}</th><th colspan="4" style="text-align:center">${tr('From imported sheets')}</th><th colspan="4" style="text-align:center">${tr('Combined')}</th></tr>
        <tr>${[1,2,3].map(()=>`<th class="n">${tr('Inquiries')}</th><th class="n">${tr('Gained')}</th><th class="n">${tr('Lost')}</th><th class="n">${tr('Pending')}</th>`).join('')}</tr></thead><tbody>${body}<tr class="best"><td colspan="2"><b>TOTAL</b></td>${cell(tot.h)}${cell(tot.live)}${cell(tot.c)}</tr></tbody></table></div>
        <p class="sm mut">${tr('HIST_NOTE')}</p>`}</div>`}
};
/* ===== Given vs received per agent (dashboard) ===== */
const Exch={
  calc(list){const m={};const get=a=>m[a]=m[a]||{a,sent:0,sentWon:0,sentLost:0,recv:0,recvWon:0,recvLost:0};const known=new Set(Store.list('agents').map(x=>canonName(x.name)));
    list.forEach(r=>{const net=canonName(r.network);const to=new Set(rfqAgentsAll(r));const cl=canonName(r.customer);if(cl&&known.has(cl)&&!net)to.add(cl);if(net)to.delete(net);
      const win=new Set((r.offerAgents&&r.offerAgents.length)?r.offerAgents:[rfqAgent(r)]);to.forEach(a=>{const x=get(a);x.sent++;if(r.status==='Won'&&win.has(a))x.sentWon++;else if(r.status==='Won'||r.status==='Lost')x.sentLost++});
      if(net){const x=get(net);x.recv++;if(r.status==='Won')x.recvWon++;else if(r.status==='Lost')x.recvLost++}});
    const [a,b]=periodRange(F.period);Store.list('hist').filter(h=>Hist.inRange(h,a,b)).forEach(h=>{const x=get(h.partner);x.hist=true;HIST_ROWS.forEach(([mo,f])=>{const v=h.rows[mo+'|'+f];if(!v)return;if(f==='E2P'){x.sent+=num(v.n);x.sentWon+=num(v.g);x.sentLost+=num(v.l)}else{x.recv+=num(v.n);x.recvWon+=num(v.g);x.recvLost+=num(v.l)}})});
    return Object.values(m).filter(x=>x.a).sort((p,q)=>(q.sent+q.recv)-(p.sent+p.recv))},
  card(list){const X=Exch.calc(list);if(!X.length)return '';const max=Math.max(...X.map(x=>Math.max(x.sent,x.recv)),1);
    const bar=(v,c)=>`<div class="trk" style="height:10px;background:#eef2f7;border-radius:4px;overflow:hidden;min-width:60px"><div style="height:100%;width:${v/max*100}%;background:${c==='g'?'var(--acc)':'var(--pri)'}"></div></div>`;
    return `<div class="card"><div class="bar"><h2 style="margin:0">🔄 ${tr('Agents – given vs received')}</h2><div class="sp"></div><span class="mut sm noprint">${tr('EXCH_HELP')}</span></div>
    <div class="tw" style="max-height:420px;overflow-y:auto"><table class="t"><thead><tr><th>${tr('Agent')}</th><th class="n">${tr('We sent them')}</th><th></th><th class="n">${tr('Won by them')}</th><th class="n">${tr('Win rate')}</th><th class="n">${tr('They sent us')}</th><th></th><th class="n">${tr('We won')}</th><th class="n">${tr('Win rate')}</th><th class="n">${tr('Balance')}</th></tr></thead><tbody>
    ${X.map(x=>`<tr class="click" onclick="PR.partner='${esc(x.a).replace(/'/g,"\\'")}';location.hash='#partner'"><td><b>${esc(x.a)}</b>${x.hist?' <span class="tag">'+tr('incl. history')+'</span>':''}</td><td class="n b">${x.sent}</td><td>${bar(x.sent,'')}</td><td class="n grn">${x.sentWon}</td><td class="n">${pct((x.sentWon+x.sentLost)?x.sentWon/(x.sentWon+x.sentLost)*100:NaN)}</td>
      <td class="n b">${x.recv}</td><td>${bar(x.recv,'g')}</td><td class="n grn">${x.recvWon}</td><td class="n">${pct((x.recvWon+x.recvLost)?x.recvWon/(x.recvWon+x.recvLost)*100:NaN)}</td><td class="n ${x.recv-x.sent<0?'red':'grn'}">${x.recv-x.sent>0?'+':''}${x.recv-x.sent}</td></tr>`).join('')}</tbody></table></div></div>`}
};
Object.assign(EN,{HIST_HELP:'Enter summary figures that you only have as a table (e.g. GEODIS January–October). Paste the table and press "Read text", or type the numbers. Routed (Sales → partner) = EGYTRANS → partner; Non-Routed (partner → Sales) = partner → EGYTRANS.',
  HIST_EMPTY:'No historical totals yet. Add the summary you have for earlier months (e.g. GEODIS January–October) so the full year is visible.',
  HIST_MONTH:'Historical totals cover a period, not this single month – choose "All months" to see them.',
  HIST_NOTE:'Historical totals are entered figures (no row detail). Do not enter a period here that you also import as sheets, or it is counted twice.',
  EXCH_HELP:'Win rate = won ÷ (won + lost). "Won by them" counts only when that agent is the recorded winner.'});
Object.assign(AR,{HIST_HELP:'أدخل الأرقام الإجمالية المتوفرة لديك كجدول فقط (مثل GEODIS من يناير إلى أكتوبر). الصق الجدول ثم اضغط «قراءة النص» أو اكتب الأرقام. Routed (المبيعات ← الشريك) = EGYTRANS ← الشريك، و Non-Routed (الشريك ← المبيعات) = الشريك ← EGYTRANS.',
  HIST_EMPTY:'لا توجد إجماليات تاريخية بعد. أضف الملخص المتوفر للأشهر السابقة (مثل GEODIS من يناير إلى أكتوبر) لتظهر السنة كاملة.',
  HIST_MONTH:'الإجماليات التاريخية تغطي فترة وليس هذا الشهر وحده؛ اختر «كل الأشهر» لعرضها.',
  HIST_NOTE:'الإجماليات التاريخية أرقام مُدخلة دون تفاصيل صفوف. لا تُدخل هنا فترة تستوردها أيضًا كشيتات حتى لا تُحتسب مرتين.',
  EXCH_HELP:'نسبة الفوز = الفوز ÷ (الفوز + الخسارة). ولا يُحتسب «فاز بها هو» إلا إذا كان هذا الوكيل هو الفائز المسجَّل.',
  'Historical totals':'الإجماليات التاريخية','Add historical totals':'إضافة إجماليات تاريخية','Paste the summary table':'الصق جدول الملخص','Historical (entered)':'تاريخي (مُدخل)','From imported sheets':'من الشيتات المستوردة','Combined':'الإجمالي المجمَّع',
  'Agents – given vs received':'الوكلاء – ما أرسلناه وما استلمناه','We sent them':'أرسلنا إليهم','Won by them':'فاز بها هو','They sent us':'أرسلوا إلينا','We won':'فزنا بها','Balance':'الفرق','incl. history':'يشمل التاريخي'});
