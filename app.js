const $=s=>document.querySelector(s),pad=n=>String(n).padStart(2,'0');
const esc=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const now=new Date();
const st={co:[],en:{},pr:[],set:{},y:now.getFullYear(),m:now.getMonth()+1,view:'home',sel:null};
const won=n=>n.toLocaleString('ko-KR')+'원',dim=(y,m)=>new Date(y,m,0).getDate(),ds=(y,m,d)=>`${y}-${pad(m)}-${pad(d)}`;
const todayS=()=>{const t=new Date();return ds(t.getFullYear(),t.getMonth()+1,t.getDate())};
function toast(t,err){const e=$('#toast');e.textContent=t;e.className=err?'e':'';e.hidden=false;clearTimeout(toast.h);toast.h=setTimeout(()=>e.hidden=true,err?5000:2500)}
function setSave(s){const e=$('#save');e.className=s==='ok'?'ok':s==='err'?'err':'';e.textContent=s==='ok'?'✓ 저장됨':s==='err'?'저장 실패':'저장 중…'}
async function load(){await DB.open();
st.co=(await DB.all('companies')).sort((a,b)=>a.id-b.id);st.en={};for(const e of await DB.all('entries'))st.en[e.k]=e.qty;
st.pay=await DB.all('payments');st.pr=await DB.all('prices');if(!st.pr.length){const p={date:'0000-01-01',price:6000};await DB.put('prices',p);st.pr=[p]}
st.pr.sort((a,b)=>a.date<b.date?-1:1);st.set={};for(const s of await DB.all('settings'))st.set[s.key]=s.value}
function priceOn(d){let p=6000;for(const x of st.pr){if(x.date<=d)p=x.price;else break}return p}
function calc(y,m){const n=dim(y,m);
const rows=st.co.map(c=>{let q=0,a=0;const days=[];for(let d=1;d<=n;d++){const dt=ds(y,m,d),v=st.en[c.id+'|'+dt]||0;days.push(v);q+=v;a+=v*priceOn(dt)}return{id:c.id,name:c.name,days,q,a,v:vat(a)}});
return{n,rows,agg:vagg(rows),q:rows.reduce((s,r)=>s+r.q,0),a:rows.reduce((s,r)=>s+r.a,0),days:Array.from({length:n},(_,i)=>rows.reduce((s,r)=>s+r.days[i],0))}}
const kn=(a,b)=>a.name.localeCompare(b.name,'ko'),ord=rs=>[...rs.filter(r=>r.q>0).sort(kn),...rs.filter(r=>!(r.q>0)).sort(kn)];
const shown=r=>r.q>0&&r.a>0,hidePay=r=>r.bill===0;
const xv=v=>v.err?['오류','오류','오류','오류']:[v.net,v.tax,v.sum,v.ok];
function sheetRows0(y,m){const c=calc(y,m),D=Array.from({length:c.n},(_,i)=>(i+1)+'일');
return[['업체명',...D,'월간 총수량','월간 총금액(부가세 포함)','금액(부가세 미포함)','부가세 금액','합산 금액','일치 여부'],...c.rows.filter(shown).map(r=>[r.name,...r.days,r.q,r.a,...xv(r.v)]),['전체 합계',...c.days,c.q,c.a,...xv(c.agg)]]}
const fname=(y,m)=>`장부_${y}-${pad(m)}.xlsx`,xlsxBlob=(y,m)=>XLSX.buildMulti([{name:`${y}-${pad(m)}`,rows:sheetRows(y,m)},{name:'업체별 요약',rows:summaryRows(y,m)}]);
const vat=T=>{if(!Number.isSafeInteger(T)||T<0)return{T,err:1,ok:'오류'};
/* 공급가액 십원 자리 = 부가세 일원 자리 (최우선 조건). 후보 중 T/1.1에 가장 가까운 값, 동점이면 큰 값 */
const q=(T*10-(T*10)%11)/11,p0=(q-q%10)/10;let net=-1,best=Infinity;
for(let p=p0-1;p<=p0+1;p++){if(p<0)continue;const n=p*10+((T%10)-(p%10)+10)%10;if(n>T)continue;const sc=Math.abs(T*10-11*n);if(sc<best||(sc===best&&n>net)){best=sc;net=n}}
if(net<0)return{T,err:1,ok:'오류'};const tax=T-net,sum=net+tax;
if(![net,tax,sum].every(Number.isSafeInteger)||tax%10!==Math.floor(net/10)%10)return{T,err:1,ok:'오류'};
return{T,net,tax,sum,ok:sum===T?'참':'거짓'}};
function sheetRows(y,m){const r=sheetRows0(y,m),n=r[0].length-7,v=vat(calc(y,m).a),f=(l,x)=>[l,...Array(n+1).fill(''),v.err?'오류':x];
return[...r,[],f('총합계 금액(부가세 포함)',v.T),f('금액(부가세 미포함)',v.net),f('부가세 금액',v.tax),f('합산 금액(미포함+부가세)',v.sum),f('합산 금액과 총합계 일치 여부',v.ok)]}
function summaryRows(y,m){const c=calc(y,m),x=v=>v.err?['오류','오류','오류','오류']:[v.net,v.tax,v.T,v.ok];
return[['업체명','월간 수량','금액(부가세 미포함)','부가세 금액','총 합계 금액(부가세 포함)','일치 여부'],...c.rows.filter(shown).map(r=>[r.name,r.q,...x(r.v)]),['전체 합계',c.q,...x(c.agg)]]}
function csHtml(y,m,hide){const c=calc(y,m),row=(n,q,v,b)=>{const x=v.err?['오류','오류','오류','오류']:[won(v.net),won(v.tax),won(v.T),v.ok];
return`<tr${b?' class="allrow"':''}><td>${esc(n)}</td><td class="sv">${q}</td>${x.map((t,k)=>`<td class="sv ${k===3?(t==='참'?'okc':'bad'):''}">${t}</td>`).join('')}</tr>`};
return`<b>${y}년 ${m}월 업체별 수량·금액</b><div style="overflow-x:auto"><table class="pl" style="width:100%;margin-top:6px"><thead><tr><th>업체명</th><th>수량</th><th>금액<br>(부가세 미포함)</th><th>부가세 금액</th><th>총 합계 금액<br>(부가세 포함)</th><th>일치</th></tr></thead><tbody>${c.rows.filter(shown).map(r=>row(r.name,r.q,r.v)).join('')}${row('전체 합계',c.q,c.agg,1)}</tbody></table></div>`}
const fbM=c=>`<div style="display:flex;justify-content:space-between;align-items:center;gap:10px"><div><small>${st.y}년 ${st.m}월</small><div>전체 수량 <b>${c.q}</b> · 총합계(부가세 포함) <b>${c.agg.err?'오류':won(c.a)}</b></div></div><button class="p" data-act="mdet">업체별 상세</button></div>`;
function vagg(rows){return vat(rows.reduce((s,r)=>s+r.a,0))}
const vcells=v=>v.err?Array(5).fill('오류'):[won(v.T),won(v.net),won(v.tax),won(v.sum),v.ok];
const VH='<th class="vh">총합계<br>(부가세 포함)</th><th class="vh">금액<br>(부가세 미포함)</th><th class="vh">부가세 금액</th><th class="vh">합산 금액</th><th class="vh">일치 여부</th>';
function vatTable(y,m){const c=calc(y,m),row=(n,v,b)=>`<tr${b?' class="allrow"':''}><td>${esc(n)}</td>${vcells(v).map((t,k)=>`<td class="sv ${k===4?(t==='참'?'okc':'bad'):''}">${t}</td>`).join('')}</tr>`;
return`<div style="overflow-x:auto"><table class="pl" style="width:100%"><thead><tr><th>업체명</th>${VH}</tr></thead><tbody>${c.rows.map(r=>row(r.name,r.v)).join('')}${row('전체 합계',c.agg,1)}</tbody></table></div>`}
const xsHtml=(y,m)=>csHtml(y,m,1)+'<div style="height:12px"></div>'+sumHtml(y,m);
function updMonth(){const c=calc(st.y,st.m),S=(id,t)=>{const e=$('#'+id);if(e)e.textContent=t};
for(const r of c.rows){S('t'+r.id,r.q);vcells(r.v).forEach((t,k)=>S(`m${r.id}_${k+1}`,t))}
c.days.forEach((q,i)=>S('ad'+(i+1),q));S('tall',c.q);vcells(c.agg).forEach((t,k)=>S(`mall_${k+1}`,t));
const fb=$('#fb');if(fb)fb.innerHTML=fbM(c)}
function sumHtml(y,m){const v=vat(calc(y,m).a),w=x=>v.err?'오류':won(x);
return`<b>${y}년 ${m}월 합계</b><table class="pl" style="width:100%;margin-top:6px"><tbody>${[['총합계 금액(부가세 포함)',w(v.T)],['금액(부가세 미포함)',w(v.net)],['부가세 금액',w(v.tax)],['합산 금액(미포함+부가세)',w(v.sum)],['합산 금액과 총합계 일치 여부',v.ok]].map(([a,b])=>`<tr><td>${a}</td><td class="sv ${b==='참'?'okc':b==='거짓'||b==='오류'?'bad':''}">${b}</td></tr>`).join('')}</tbody></table>`}
function dayCalc(date){const price=priceOn(date),rows=st.co.map(c=>{const q=st.en[c.id+'|'+date]||0;return{id:c.id,name:c.name,q,amt:q*price}});
const q=rows.reduce((s,r)=>s+r.q,0),sum=rows.reduce((s,r)=>s+r.amt,0),tot=q*price;
return{date,price,rows,q,sum,tot,err:![q,sum,tot].every(Number.isSafeInteger),match:sum===tot?'참':'거짓'}}
const fbHtml=c=>`<small>조회 날짜 ${c.date} · 적용 단가 ${won(c.price)}</small><div>전체 수량 <b>${c.q}</b> · 전체 업체 총합계(부가세 포함) <b>${c.err?'오류':won(c.sum)}</b></div><small>날짜 전체 금액 ${c.err?'오류':won(c.tot)} · 일치 여부 ${c.err?'오류':c.match}</small>`;
function setDay(v){st.day=v;const[y,m]=v.split('-');st.y=+y;st.m=+m;render()}
function shiftDay(n){const d=new Date(st.day+'T00:00:00');d.setDate(d.getDate()+n);setDay(ds(d.getFullYear(),d.getMonth()+1,d.getDate()))}
const ymk=(y,m)=>`${y}-${pad(m)}`;
function billMap(){const M={};for(const[k,q]of Object.entries(st.en)){const i=k.indexOf('|'),c=k.slice(0,i),d=k.slice(i+1),ym=d.slice(0,7);M[c]=M[c]||{};M[c][ym]=(M[c][ym]||0)+q*priceOn(d)}return M}
function payCalc(ym,pays=st.pay){const B=billMap(),P={};for(const p of pays){P[p.cid]=P[p.cid]||{};P[p.cid][p.ym]=(P[p.cid][p.ym]||0)+p.amount}
return st.co.map(c=>{const b=B[c.id]||{},p=P[c.id]||{};let carry=0;for(const k of new Set([...Object.keys(b),...Object.keys(p)]))if(k<ym)carry+=(b[k]||0)-(p[k]||0);
const bill=b[ym]||0,paid=p[ym]||0;return{id:c.id,name:c.name,bill,paid,carry,due:carry+bill-paid,pays:pays.filter(x=>x.cid===c.id&&(x.ym===ym||x.date.slice(0,7)===ym))}})}
function allocate(cid,ym,amount,first,pays=st.pay){const B=billMap()[cid]||{},P={};for(const p of pays)if(p.cid===cid)P[p.ym]=(P[p.ym]||0)+p.amount;let rest=amount;const out=[];
if(first)for(const k of[...new Set([...Object.keys(B),...Object.keys(P)])].filter(k=>k<ym).sort()){const u=(B[k]||0)-(P[k]||0);if(u>0&&rest>0){const t=Math.min(u,rest);out.push({ym:k,amount:t});rest-=t}}
if(rest>0)out.push({ym,amount:rest});return out}
const stat=r=>{const t=r.carry+r.bill;if(t<=0&&r.paid===0)return r.due<0?['선입금','ac']:['청구 없음','gy'];if(r.due<0)return['초과 입금','ac'];if(r.due===0)return['완납','ok'];return r.paid===0?['미입금','er']:['일부 입금','wn']};
const newGid=()=>Date.now()+'-'+Math.random().toString(36).slice(2,6);
function payRow(r,ym){const[sl,sc]=stat(r),gs=[...new Set(r.pays.map(p=>p.gid))];
const lst=gs.map(g=>{const ps=st.pay.filter(p=>p.gid===g),tot=ps.reduce((a,p)=>a+p.amount,0),pre=ps.filter(p=>p.ym<ym).reduce((a,p)=>a+p.amount,0);
return`<div class="dl"><span>${ps[0].date.slice(5).replace('-','/')} 입금 ${won(tot)}${pre?` <small>(이월분 ${won(pre)} 포함)</small>`:''}</span><span><button class="ib" data-act="pedit" data-id="${r.id}" data-g="${g}" aria-label="수정">✎</button><button class="ib" data-act="pdel" data-id="${r.id}" data-g="${g}" aria-label="삭제">🗑</button></span></div>`}).join('');
return`<div class="prow k-${sc}"><div class="ph"><b>${esc(r.name)}</b><span class="chip c-${sc}">${sl}</span></div><div class="am am4"><div><small>당월 청구</small><b>${won(r.bill)}</b></div><div><small>당월 입금</small><b>${won(r.paid)}</b></div><div><small>이월 미수금</small><b>${won(r.carry)}</b></div><div><small>현재 미수금</small><b class="${r.due>0?'bad':'okc'}">${won(r.due)}</b></div></div>${lst?`<div class="dls">${lst}</div>`:''}<div class="row" style="margin-top:10px">${r.due>0?`<button class="p" data-act="pok" data-id="${r.id}">입금 확인 (${won(r.due)})</button>`:''}<button class="s" data-act="pwr" data-id="${r.id}">입금 작성</button></div></div>`}
function payListHtml(){const ym=ymk(st.y,st.m);let rs=payCalc(ym).filter(r=>!hidePay(r));if(st.pf)rs=rs.filter(r=>r.due>0);const q=(st.pq||'').trim();if(q)rs=rs.filter(r=>r.name.includes(q));
return rs.length?rs.map(r=>payRow(r,ym)).join(''):'<div class="empty">표시할 업체가 없습니다.</div>'}
function payFb(){const rs=payCalc(ymk(st.y,st.m)).filter(r=>!hidePay(r)),S=f=>rs.reduce((a,r)=>a+f(r),0),n=k=>rs.filter(r=>stat(r)[0]===k).length,over=S(r=>Math.max(-r.due,0));
return`<small>${st.y}년 ${st.m}월 · 완납 ${n('완납')}곳 · 일부 입금 ${n('일부 입금')}곳 · 미입금 ${n('미입금')}곳</small><small>당월 청구 ${won(S(r=>r.bill))} · 당월 입금 ${won(S(r=>r.paid))} · 이월 미수 ${won(S(r=>Math.max(r.carry,0)))}</small><div>전체 미수금 <b>${won(S(r=>Math.max(r.due,0)))}</b>${over?` <small style="display:inline">(선입금·초과 ${won(over)} 별도)</small>`:''}</div>`}
function vPay(){if(!st.co.length)return mbar()+'<div class="empty">업체를 먼저 등록하세요.</div>';
return mbar()+`<div class="bar"><input class="f" id="pq" placeholder="업체명 검색" value="${esc(st.pq||'')}" style="flex:1"><button class="${st.pf?'p':'s'}" data-act="pf">미수금 있는 업체만</button></div><div id="pl">${payListHtml()}</div><div style="height:140px"></div><div id="fb">${payFb()}</div>`}
function payForm(cid,gid){const ym=ymk(st.y,st.m),c=st.co.find(x=>x.id===cid),grp=gid?st.pay.filter(p=>p.gid===gid):[];st.pd={cid,ym,gid};
const amt=grp.reduce((s,p)=>s+p.amount,0),dt=grp[0]?grp[0].date:todayS(),span=grp.some(p=>p.ym<ym),r=payCalc(ym,gid?st.pay.filter(p=>p.gid!==gid):st.pay).find(x=>x.id===cid);
modal(`<h3>${esc(c.name)} 입금 ${gid?'수정':'작성'}</h3><div class="row"><input class="f" type="date" id="pdt" value="${dt}"><input class="f" id="pam" inputmode="numeric" placeholder="입금액(원)" value="${amt||''}"></div>${r.carry>0?`<label style="display:flex;gap:10px;align-items:center;margin:8px 0"><input type="checkbox" id="pcf" ${!gid||span?'checked':''} style="width:24px;height:24px">이월 미수금(${won(r.carry)})부터 먼저 채우기</label>`:''}<div id="ppv" class="pv"></div><div class="row" style="justify-content:flex-end"><button class="s" data-act="close">취소</button><button class="p" data-act="psave">저장</button></div>`);payPrev();setTimeout(()=>$('#pam').focus(),50)}
function payPrev(){const d=st.pd,a=$('#pam');if(!d||!a||$('#modal').hidden)return;if(/\D/.test(a.value))a.value=a.value.replace(/\D/g,'');
const v=parseInt(a.value,10)||0,cf=!!($('#pcf')&&$('#pcf').checked),ps=d.gid?st.pay.filter(p=>p.gid!==d.gid):st.pay,al=v>0?allocate(d.cid,d.ym,v,cf,ps):[];
$('#ppv').textContent=al.length?'적용: '+al.map(x=>`${+x.ym.slice(5)}월분 ${won(x.amount)}`).join(' + '):''}
function go(v,sel){st.view=v;st.sel=sel??null;render()}
function render(){
$('#tabs').innerHTML=[['reg','업체 등록'],['ledger','장부 조회 및 수정'],['excel','월별 엑셀 장부'],['pay','입금 확인'],['set','설정 및 백업']].map(([k,t])=>`<button data-go="${k}" class="${st.view===k?'on':''}">${t}</button>`).join('');
const v=st.view;$('#main').innerHTML=v==='ledger'?vLedger():v==='excel'?vExcel():v==='pay'?vPay():v==='set'?vSet():vHome()}
function vHome(){if(!st.co.length)return`<div class="empty"><p>등록된 업체가 없습니다.</p><button class="p" data-act="add">업체 등록</button></div>`;
return`<div class="grid">${st.co.map(c=>`<div class="card" data-go="ledger" data-id="${c.id}">${esc(c.name)}<span class="t"><button data-act="edit" data-id="${c.id}" aria-label="수정">✎</button><button data-act="del" data-id="${c.id}" aria-label="삭제">🗑</button></span></div>`).join('')}</div>`}
const mbar=()=>`<div class="bar"><button class="s" data-act="pm">◀ 이전 달</button><h2>${st.y}년 ${st.m}월</h2><button class="s" data-act="nm">다음 달 ▶</button></div>`;
const lmbar=()=>`<div class="bar"><button class="${st.lm==='day'?'p':'s'}" data-act="lmd">일별 조회·수정</button><button class="${st.lm==='month'?'p':'s'}" data-act="lmm">월간 장부</button></div>`;
function vLedger(){return lmbar()+(st.lm==='month'?vMonth():vDay())}
function vDay(){const bar=`<div class="bar"><button class="s" data-act="pd">◀ 전날</button><input class="f" type="date" id="dd" value="${st.day}"><button class="s" data-act="nd">다음날 ▶</button></div>`;
if(!st.co.length)return bar+'<div class="empty">업체를 먼저 등록하세요.</div>';const c=dayCalc(st.day);
return bar+`<div class="sc" style="max-height:none"><table class="dv" style="width:100%"><thead><tr><th>업체명</th><th>수량</th><th>금액(부가세 포함)</th></tr></thead><tbody>${ord(c.rows).map(r=>`<tr class="${r.id===st.sel?'sel':''}"><td>${esc(r.name)}</td><td><input inputmode="numeric" pattern="[0-9]*" data-c="${r.id}" data-date="${st.day}" value="${r.q||''}" aria-label="${esc(r.name)} 수량"></td><td class="tot" id="a${r.id}">${won(r.amt)}</td></tr>`).join('')}</tbody></table></div><div style="height:120px"></div><div id="fb">${fbHtml(c)}</div>`}
function vMonth(){const n=dim(st.y,st.m);if(!st.co.length)return mbar()+'<div class="empty">업체를 먼저 등록하세요.</div>';
const c=calc(st.y,st.m);
return mbar()+`<div class="sc"><table><thead><tr><th>업체명</th>${Array.from({length:n},(_,i)=>`<th>${i+1}일</th>`).join('')}<th>월계</th>${VH}</tr></thead><tbody>${ord(c.rows).map(r=>`<tr class="${r.id===st.sel?'sel':''}" data-row="${r.id}"><td>${esc(r.name)}</td>${r.days.map((v,i)=>`<td><input inputmode="numeric" pattern="[0-9]*" data-c="${r.id}" data-d="${i+1}" value="${v||''}" aria-label="${esc(r.name)} ${i+1}일"></td>`).join('')}<td class="tot" id="t${r.id}">${r.q}</td>${vcells(r.v).map((t,k)=>`<td class="tot vc" id="m${r.id}_${k+1}">${t}</td>`).join('')}</tr>`).join('')}<tr class="allrow"><td>전체 합계</td>${c.days.map((q,i)=>`<td id="ad${i+1}">${q}</td>`).join('')}<td class="tot" id="tall">${c.q}</td>${vcells(c.agg).map((t,k)=>`<td class="tot vc" id="mall_${k+1}">${t}</td>`).join('')}</tr></tbody></table></div><div style="height:100px"></div><div id="fb">${fbM(c)}</div>`}
function vExcel(){const Y=now.getFullYear();
return`<div class="panel"><h3>월별 통합 엑셀</h3><div class="row"><select id="xy">${[Y-4,Y-3,Y-2,Y-1,Y,Y+1].map(y=>`<option ${y===st.y?'selected':''}>${y}</option>`).join('')}</select><select id="xm">${Array.from({length:12},(_,i)=>`<option value="${i+1}" ${i+1===st.m?'selected':''}>${i+1}월</option>`).join('')}</select></div>
<div class="row"><button class="p" data-act="xdl">엑셀 생성·저장</button><button class="s" data-act="xsh">공유</button><button class="s" data-act="xmail">Gmail로 발송</button></div>
<div id="xs" style="margin:12px 0">${xsHtml(st.y,st.m)}</div><small>전체 업체가 한 시트에 통합됩니다. 생성·저장은 인터넷 없이 가능하고, Gmail 발송은 인터넷이 필요합니다.</small></div>`}
function vSet(){const cur=priceOn(todayS());
return`<div class="panel"><h3>단가</h3><p>현재 단가 <b>${won(cur)}</b></p><div class="row"><input class="f" id="np" inputmode="numeric" placeholder="새 단가(원)"><input class="f" id="nd" type="date" value="${todayS()}"><button class="p" data-act="price">변경 적용</button></div><small>선택한 날짜부터 새 단가가 적용되고 이전 날짜 단가는 유지됩니다.</small>
<div style="margin-top:10px">${[...st.pr].reverse().map(p=>`<div>${p.date==='0000-01-01'?'처음부터':p.date} ~ : ${won(p.price)}</div>`).join('')}</div></div>
<div class="panel"><h3>백업 및 복원</h3><div class="row"><button class="p" data-act="bk">전체 백업(JSON)</button><button class="s" data-act="rs">백업 불러오기</button><input type="file" id="rf" accept=".json,application/json" hidden></div></div>
<div class="panel"><h3>Gmail 발송 설정</h3><div class="row"><input class="f" id="gc" placeholder="Google OAuth 클라이언트 ID" value="${esc(st.set.cid||'')}" style="width:100%"><input class="f" id="ge" type="email" placeholder="받을 Gmail 주소" value="${esc(st.set.email||'')}"><button class="s" data-act="gsave">저장</button></div><small>비밀번호는 저장하지 않으며 Google 로그인 창에서 인증합니다.</small></div>`}
function modal(html){const m=$('#modal');m.innerHTML=`<div>${html}</div>`;m.hidden=false}const closeM=()=>$('#modal').hidden=true;
function coForm(id){const c=st.co.find(x=>x.id===id);
modal(`<h3>${c?'업체명 수정':'업체 등록'}</h3><input class="f" id="cn" style="width:100%" placeholder="업체명" value="${c?esc(c.name):''}">${c?'':'<div class="row"><button class="s" data-act="tpl">양식 다운로드</button><button class="s" data-act="upl">양식 업로드</button><input type="file" id="uf" accept=".xlsx,.csv,.txt" hidden></div><small>여러 업체를 한 번에 등록하려면 양식에 업체명을 적어 업로드하세요.</small>'}<div class="row" style="justify-content:flex-end"><button class="s" data-act="close">취소</button><button class="p" data-act="csave" data-id="${id||''}">저장</button></div>`);setTimeout(()=>$('#cn').focus(),50)}
async function guard(f){try{await f()}catch(e){console.error(e);toast('오류: '+(e.message||e),1);setSave('err')}}
async function backupObj(){return{app:'ledger-pwa',ver:1,at:new Date().toISOString(),companies:st.co,entries:await DB.all('entries'),payments:await DB.all('payments'),prices:st.pr,settings:Object.entries(st.set).map(([key,value])=>({key,value}))}}
async function saveAs(blob,name){if(window.showSaveFilePicker){try{const h=await showSaveFilePicker({suggestedName:name,id:'ledger-backup',types:[{description:'장부 백업(JSON)',accept:{'application/json':['.json']}}]});
const w=await h.createWritable();await w.write(blob);await w.close();return toast('백업 파일을 저장했습니다: '+h.name)}catch(e){if(e&&e.name==='AbortError')return toast('저장을 취소했습니다');console.error(e)}}
dl(blob,name);toast('백업 파일을 다운로드 폴더에 저장했습니다')}
function dl(blob,name){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),4000)}
async function restore(file){const j=JSON.parse(await file.text());
if(j.app!=='ledger-pwa'||!Array.isArray(j.companies)||!Array.isArray(j.entries)||!Array.isArray(j.prices))throw new Error('올바른 백업 파일이 아닙니다');
const replace=confirm('[확인] 전체 교체: 현재 데이터를 지우고 백업으로 바꿉니다.\n[취소] 병합: 현재 데이터를 유지하고 백업 내용을 합칩니다.');
if(!confirm((replace?'전체 교체':'병합')+' 복원을 진행할까요?'))return;
const before=await backupObj();localStorage.setItem('ledger-last-before-restore',String(before.entries.length));
if(replace){for(const s of['companies','entries','prices','settings','payments'])await DB.clear(s);
for(const c of j.companies)await DB.put('companies',c);for(const e of j.entries)await DB.put('entries',e);for(const p of j.prices)await DB.put('prices',p);for(const s of j.settings||[])await DB.put('settings',s);for(const p of j.payments||[])await DB.put('payments',p)}
else{const map={};for(const c of j.companies){let ex=st.co.find(x=>x.name===c.name);if(!ex){const id=await DB.put('companies',{name:c.name});ex={id};st.co.push({id,name:c.name})}map[c.id]=ex.id}
for(const e of j.entries){const cid=map[e.cid];if(cid)await DB.put('entries',{k:cid+'|'+e.date,cid,date:e.date,qty:e.qty})}
for(const p of j.prices)await DB.put('prices',p);for(const p of j.payments||[]){const cid=map[p.cid];if(!cid||st.pay.some(x=>x.cid===cid&&x.gid===p.gid&&x.ym===p.ym))continue;const{id,...r}=p;await DB.put('payments',{...r,cid})}}
await load();const ok=(await DB.all('entries')).length;render();toast(`복원 완료: 업체 ${st.co.length}곳, 기록 ${ok}건 확인`)}
function loadGIS(){return new Promise((ok,no)=>{if(window.google&&google.accounts)return ok();const s=document.createElement('script');s.src='https://accounts.google.com/gsi/client';s.onload=ok;s.onerror=()=>no(new Error('Google 로그인 모듈을 불러오지 못했습니다'));document.head.append(s)})}
async function sendGmail(y,m){const cid=st.set.cid,to=st.set.email;
if(!cid||!to)return toast('설정에서 클라이언트 ID와 받을 Gmail 주소를 먼저 입력하세요',1);
if(!navigator.onLine)return toast('인터넷 연결 후 발송할 수 있습니다. 엑셀은 먼저 저장해 두세요',1);
if(!confirm(`받는 주소: ${to}\n첨부: ${fname(y,m)}\n발송할까요?`))return;
await loadGIS();const tok=await new Promise((ok,no)=>google.accounts.oauth2.initTokenClient({client_id:cid,scope:'https://www.googleapis.com/auth/gmail.send',callback:r=>r.access_token?ok(r.access_token):no(new Error(r.error||'인증 실패'))}).requestAccessToken());
const b64=await new Promise(ok=>{const r=new FileReader();r.onload=()=>ok(r.result.split(',')[1]);r.readAsDataURL(xlsxBlob(y,m))});
const u=s=>'=?UTF-8?B?'+btoa(String.fromCharCode(...new TextEncoder().encode(s)))+'?=';
const body=btoa(String.fromCharCode(...new TextEncoder().encode(`${y}년 ${m}월 통합 장부를 첨부합니다.`)));
const msg=[`To: ${to}`,`Subject: ${u(`${y}년 ${m}월 통합 장부`)}`,'MIME-Version: 1.0','Content-Type: multipart/mixed; boundary="B"','','--B','Content-Type: text/plain; charset=UTF-8','Content-Transfer-Encoding: base64','',body,'--B',`Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet; name="${u(fname(y,m))}"`,'Content-Transfer-Encoding: base64',`Content-Disposition: attachment; filename="${u(fname(y,m))}"`,'',b64.match(/.{1,76}/g).join('\r\n'),'--B--'].join('\r\n');
const raw=btoa(msg).replace(/\+/g,'-').replace(/\//g,'_').replace(/=+$/,'');
const r=await fetch('https://gmail.googleapis.com/gmail/v1/users/me/messages/send',{method:'POST',headers:{Authorization:'Bearer '+tok,'Content-Type':'application/json'},body:JSON.stringify({raw})});
if(!r.ok)throw new Error('Gmail 발송 실패 ('+r.status+')');toast('Gmail 발송 완료')}
async function readXlsx(buf){const u=new Uint8Array(buf),dv=new DataView(buf),td=new TextDecoder();
let e=u.length-22;while(e>=0&&dv.getUint32(e,true)!==0x06054b50)e--;if(e<0)throw new Error('엑셀(.xlsx) 파일이 아닙니다');
const n=dv.getUint16(e+10,true),F={};let p=dv.getUint32(e+16,true);
for(let i=0;i<n;i++){const nl=dv.getUint16(p+28,true);F[td.decode(u.subarray(p+46,p+46+nl))]={m:dv.getUint16(p+10,true),cs:dv.getUint32(p+20,true),lo:dv.getUint32(p+42,true)};p+=46+nl+dv.getUint16(p+30,true)+dv.getUint16(p+32,true)}
const get=async k=>{const f=F[k];if(!f)return null;const s=f.lo+30+dv.getUint16(f.lo+26,true)+dv.getUint16(f.lo+28,true);let d=u.subarray(s,s+f.cs);
if(f.m===8)d=new Uint8Array(await new Response(new Blob([d]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());return td.decode(d)};
const dom=x=>new DOMParser().parseFromString(x,'application/xml'),ss=[],sx=await get('xl/sharedStrings.xml');
if(sx)for(const si of dom(sx).getElementsByTagName('si'))ss.push([...si.getElementsByTagName('t')].map(t=>t.textContent).join(''));
const key=F['xl/worksheets/sheet1.xml']?'xl/worksheets/sheet1.xml':Object.keys(F).find(k=>/^xl\/worksheets\/[^/]+\.xml$/.test(k));
if(!key)throw new Error('시트를 찾을 수 없습니다');const out=[];
for(const c of dom(await get(key)).getElementsByTagName('c')){if(!/^A\d+$/.test(c.getAttribute('r')||''))continue;const t=c.getAttribute('t'),v=c.getElementsByTagName('v')[0];
out.push(((t==='s'?ss[+v?.textContent]:t==='inlineStr'?[...c.getElementsByTagName('t')].map(x=>x.textContent).join(''):v?.textContent)||'').trim())}
return out}
async function importCo(f){let names=/\.xlsx$/i.test(f.name)?await readXlsx(await f.arrayBuffer()):(await f.text()).replace(/^\uFEFF/,'').split(/\r?\n/).map(l=>l.split(',')[0].replace(/^"|"$/g,'').trim());
names=[...new Set(names.filter(Boolean))].filter(n=>n!=='업체명');
if(!names.length)return toast('업체명이 없습니다. 양식의 A열을 확인하세요',1);
const have=new Set(st.co.map(c=>c.name)),add=names.filter(n=>!have.has(n));
if(!add.length)return toast('모두 이미 등록된 업체입니다',1);
if(!confirm(`${add.length}개 업체를 등록할까요?\n${add.slice(0,8).join(', ')}${add.length>8?' 외 '+(add.length-8)+'개':''}${names.length>add.length?`\n(이미 있는 ${names.length-add.length}개는 제외)`:''}`))return;
for(const n of add)await DB.put('companies',{name:n});await load();closeM();go('home');toast(`${add.length}개 업체를 등록했습니다`)}
document.addEventListener('click',e=>guard(async()=>{
const g=e.target.closest('[data-go]');if(e.target.closest('[data-act]')==null&&g){go(g.dataset.go,g.dataset.id?+g.dataset.id:null);if(g.dataset.id)setTimeout(()=>document.querySelector('tr.sel')?.scrollIntoView({block:'center'}),50);return}
const b=e.target.closest('[data-act]');if(!b)return;const a=b.dataset.act,id=+b.dataset.id||null;
if(a==='add')coForm();else if(a==='edit')coForm(id);else if(a==='close')closeM();
else if(a==='lmd'){st.lm='day';render()}else if(a==='lmm'){st.lm='month';render()}
else if(a==='pd'||a==='nd')shiftDay(a==='pd'?-1:1);
else if(a==='mdet'){modal(csHtml(st.y,st.m)+'<div style="height:12px"></div>'+sumHtml(st.y,st.m)+'<div class="row" style="justify-content:flex-end"><button class="p" data-act="close">닫기</button></div>');const md=$('#modal>div');md.style.width='min(780px,96vw)';md.style.maxHeight='88vh';md.style.overflow='auto'}
else if(a==='pf'){st.pf=!st.pf;render()}
else if(a==='pwr')payForm(id);else if(a==='pedit')payForm(id,b.dataset.g);
else if(a==='pok'){const ym=ymk(st.y,st.m),r=payCalc(ym).find(x=>x.id===id);if(!r||!(r.due>0))return;const gid=newGid();
for(const x of allocate(id,ym,r.due,true))await DB.put('payments',{cid:id,date:todayS(),amount:x.amount,ym:x.ym,gid});await load();render();toast(`${r.name} ${won(r.due)} 입금 확인`)}
else if(a==='pdel'){const ps=st.pay.filter(p=>p.gid===b.dataset.g);if(!ps.length)return;if(!confirm(`${ps[0].date} 입금 ${won(ps.reduce((s,p)=>s+p.amount,0))}을(를) 삭제할까요?`))return;
for(const p of ps)await DB.del('payments',p.id);await load();render();toast('삭제했습니다')}
else if(a==='psave'){const d=st.pd,v=parseInt($('#pam').value,10),date=$('#pdt').value;if(!(v>0)||!date)return toast('입금일과 입금액을 입력하세요',1);
const old=d.gid?st.pay.filter(p=>p.gid===d.gid):[],ps=st.pay.filter(p=>p.gid!==d.gid||!d.gid),gid=d.gid||newGid();
for(const x of allocate(d.cid,d.ym,v,!!($('#pcf')&&$('#pcf').checked),ps))await DB.put('payments',{cid:d.cid,date,amount:x.amount,ym:x.ym,gid});
for(const p of old)await DB.del('payments',p.id);await load();closeM();render();toast('입금을 저장했습니다')}
else if(a==='tpl'){dl(XLSX.build([['업체명','← 아래 칸(A열)에 업체명을 한 줄에 하나씩 입력하세요']],'업체'),'업체등록양식.xlsx');toast('양식을 저장했습니다')}
else if(a==='upl')$('#uf').click();
else if(a==='csave'){const n=$('#cn').value.trim();if(!n)return toast('업체명을 입력하세요',1);
if(st.co.some(c=>c.name===n&&c.id!==id))return toast('이미 있는 업체명입니다',1);
if(id)await DB.put('companies',{...st.co.find(c=>c.id===id),name:n});else await DB.put('companies',{name:n});
await load();closeM();go('home');toast('저장했습니다')}
else if(a==='del'){const c=st.co.find(x=>x.id===id);if(!confirm(`'${c.name}' 업체를 삭제할까요?\n이 업체의 장부·입금 기록도 함께 삭제됩니다.\n(삭제 전 백업을 권장합니다)`))return;
await DB.del('companies',id);for(const e of await DB.all('entries'))if(e.cid===id)await DB.del('entries',e.k);for(const p of st.pay)if(p.cid===id)await DB.del('payments',p.id);await load();render();toast('삭제했습니다')}
else if(a==='pm'||a==='nm'){st.m+=a==='pm'?-1:1;if(st.m<1){st.m=12;st.y--}if(st.m>12){st.m=1;st.y++}render()}
else if(a==='xdl'||a==='xsh'||a==='xmail'){const y=+$('#xy').value,m=+$('#xm').value;st.y=y;st.m=m;
if(a==='xdl'){dl(xlsxBlob(y,m),fname(y,m));toast('엑셀을 생성했습니다')}
else if(a==='xsh'){const f=new File([xlsxBlob(y,m)],fname(y,m),{type:XLSX_T});if(navigator.canShare&&navigator.canShare({files:[f]}))await navigator.share({files:[f]});else toast('이 기기는 공유를 지원하지 않습니다. 저장을 이용하세요',1)}
else await sendGmail(y,m)}
else if(a==='price'){const p=parseInt($('#np').value,10),d=$('#nd').value;if(!p||p<0||!d)return toast('단가와 적용 날짜를 입력하세요',1);
await DB.put('prices',{date:d,price:p});await load();render();toast('단가를 변경했습니다')}
else if(a==='bk'){const o=await backupObj();await saveAs(new Blob([JSON.stringify(o)],{type:'application/json'}),`장부백업_${todayS()}.json`)}
else if(a==='rs')$('#rf').click();
else if(a==='gsave'){await DB.put('settings',{key:'cid',value:$('#gc').value.trim()});await DB.put('settings',{key:'email',value:$('#ge').value.trim()});await load();toast('저장했습니다')}
}));
st.day=todayS();st.lm='day';
const XLSX_T='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
document.addEventListener('change',e=>guard(async()=>{if(e.target.id==='dd'&&e.target.value){setDay(e.target.value);return}if(e.target.id==='xy'||e.target.id==='xm'){st.y=+$('#xy').value;st.m=+$('#xm').value;$('#xs').innerHTML=xsHtml(st.y,st.m);return}if(e.target.id==='uf'&&e.target.files[0]){const f=e.target.files[0];e.target.value='';await importCo(f);return}if(e.target.id==='rf'&&e.target.files[0]){await restore(e.target.files[0]);e.target.value=''}}));
$('#main').addEventListener('input',e=>guard(async()=>{const i=e.target;if(i.id==='pq'){st.pq=i.value;$('#pl').innerHTML=payListHtml();return}if(!i.dataset.c)return;
const v=i.value.replace(/\D/g,'');if(v!==i.value)i.value=v;const cid=+i.dataset.c,date=i.dataset.date||ds(st.y,st.m,+i.dataset.d),k=cid+'|'+date,q=v===''?0:parseInt(v,10);
setSave('saving');
if(q){await DB.put('entries',{k,cid,date,qty:q});st.en[k]=q}else{await DB.del('entries',k);delete st.en[k]}
if(i.dataset.date){const c=dayCalc(date);for(const r of c.rows){const a=$('#a'+r.id);if(a)a.textContent=won(r.amt)}$('#fb').innerHTML=fbHtml(c)}else updMonth();setSave('ok')}));
$('#modal').addEventListener('input',payPrev);$('#modal').addEventListener('change',payPrev);
$('#home').onclick=()=>go('home');
$('#tabs').addEventListener('click',e=>{if(e.target.dataset.go==='reg'){e.stopPropagation();coForm()}},true);
(async()=>{try{await load();if(navigator.storage&&navigator.storage.persist)navigator.storage.persist();
if('serviceWorker'in navigator)navigator.serviceWorker.register('sw.js').catch(()=>{});render()}catch(e){document.body.innerHTML='<p style="padding:20px">저장소를 열 수 없습니다: '+esc(e.message||e)+'</p>'}})();
