const $=s=>document.querySelector(s),esc=s=>String(s??'').replace(/[&<>"']/g,c=>'&#'+c.charCodeAt(0)+';');
const R=n=>(+n||0).toLocaleString('pt-BR',{style:'currency',currency:'BRL'});
const iso=d=>new Date(d-d.getTimezoneOffset()*6e4).toISOString().slice(0,10);
const day=n=>{const d=new Date;d.setDate(d.getDate()+n);return d};
const br=s=>s?s.split('-').reverse().join('/'):'';
const AREAS=['Trabalho','Estudos','Saúde','Família','Casa','Lazer','Finanças','Pessoal'];
const WD=['Domingo','Segunda','Terça','Quarta','Quinta','Sexta','Sábado'];
const S={
 ev:['Compromisso',[['t','O quê'],['date','Data','date'],['time','Hora','time'],['h','Duração (horas)','number'],['area','Área',AREAS]]],
 rot:['Ocupação da semana',[['t','O quê'],['wd','Dia',WD],['time','Hora','time'],['h','Duração (horas)','number'],['area','Área',AREAS]]],
 task:['Tarefa do cronograma',[['t','Tarefa'],['date','Prazo','date'],['area','Área',AREAS]]],
 hab:['Hábito',[['t','Hábito'],['meta','Vezes por semana','number'],['area','Área',AREAS]]],
 din:['Lançamento',[['t','Descrição'],['v','Valor (R$)','number'],['tipo','Tipo',['Gasto do dia a dia','Despesa fixa mensal','Receita mensal','Receita avulsa']],['date','Data (ou início)','date']]],
 inv:['Investimento',[['t','Nome'],['v','Saldo atual (R$)','number'],['ap','Aporte mensal (R$)','number'],['tx','Rendimento estimado (% ao ano)','number']]],
 plan:['Plano futuro',[['t','Plano'],['tipo','Tipo',['Viagem','Compra','Outro']],['v','Custo estimado (R$)','number'],['g','Já guardado (R$)','number'],['date','Para quando','date']]]
};
let items=[],col=null,ready=false,edit=null,arm=null;
const of=k=>items.filter(i=>i.k===k),sum=(a,f)=>a.reduce((s,x)=>s+(+f(x)||0),0);
function local(){try{localStorage.setItem('painel',JSON.stringify(items))}catch(e){$('#st').textContent='Não foi possível salvar neste navegador.'}}
async function save(o){
 const i=items.findIndex(x=>x.id===o.id);i<0?items.push(o):items[i]=o;render();
 try{col?await col.doc(o.id).set(o):local()}catch(e){$('#st').textContent='Não foi possível salvar. Tente de novo.'}
}
async function del(id){
 items=items.filter(x=>x.id!==id);render();
 try{col?await col.doc(id).delete():local()}catch(e){$('#st').textContent='Não foi possível excluir. Tente de novo.'}
}
const months=d=>{const n=new Date,x=new Date(d+'T12:00');return Math.max(1,(x.getFullYear()-n.getFullYear())*12+x.getMonth()-n.getMonth())};
const need=p=>Math.max(0,p.v-p.g)/months(p.date);
function money(){
 const m=iso(new Date).slice(0,7),d=of('din');
 const pick=(tipo,rec)=>sum(d.filter(x=>x.tipo===tipo&&(rec?x.date.slice(0,7)<=m:x.date.slice(0,7)===m)),x=>x.v);
 const rec=pick('Receita mensal',1)+pick('Receita avulsa'),fix=pick('Despesa fixa mensal',1),gas=pick('Gasto do dia a dia'),ap=sum(carteira(),x=>x.ap),pl=sum(of('plan'),need);
 return{rec,fix,gas,ap,pl,livre:rec-fix-gas-ap-pl};
}
/*B3*/
function lerB3(wb){
 const out={},n=v=>typeof v==='number'?v:(+String(v??'').trim()||0);
 for(const aba of wb.SheetNames)for(const r of XLSX.utils.sheet_to_json(wb.Sheets[aba])){
  const prod=String(r['Produto']||'').trim();
  if(!prod||r['Natureza']==='Tomador')continue;
  const v=n(r['Valor Atualizado'])||n(r['Valor Atualizado MTM'])||n(r['Valor Atualizado CURVA'])||n(r['Valor Atualizado FECHAMENTO']);
  if(!v)continue;
  const rf=r['Vencimento']&&r['Emissor'];
  const nome=rf?`${prod} (vence ${r['Vencimento']})`:aba==='Tesouro Direto'?prod:prod.split(' - ')[0].trim();
  const cls={'Acoes':'Ações','Empréstimos':'Emprestados (aluguel)','Fundo de Investimento':'Fundos e FIIs'}[aba]||aba;
  const k=cls+'|'+(r['Código']||nome);
  (out[k]=out[k]||{cls,t:nome,v:0}).v+=v;
 }
 return Object.values(out).map(x=>({...x,v:Math.round(x.v*100)/100}));
}
/*fim*/
const one=id=>items.find(i=>i.id===id)||{},cfg=()=>({ap:0,tx:0,...one('cfg')}),b3=()=>one('b3').list||[];
const carteira=()=>of('inv').concat(b3().length||cfg().ap?[{v:sum(b3(),x=>x.v),ap:cfg().ap,tx:cfg().tx}]:[]);
function painelB3(){
 const l=b3(),tot=sum(l,x=>x.v),c=cfg();
 let h=`<h2>Carteira da B3</h2><label style="max-width:420px">Enviar a planilha de posição (.xlsx)<input type="file" id="arq" accept=".xlsx"></label><p class="mut" id="msg">Cada envio substitui a carteira anterior. Só nomes, classes e valores são salvos.</p>`;
 if(!l.length)return h;
 h+=`<small>Total na posição de ${br(one('b3').date)}</small><div class="big">${R(tot)}</div>`;
 h+=box([...new Set(l.map(x=>x.cls))].map(cl=>{const g=l.filter(x=>x.cls===cl).sort((a,b)=>b.v-a.v),s=sum(g,x=>x.v);return `<div class="row"><details style="flex:1"><summary>${esc(cl)}: <b>${R(s)}</b> (${(s/tot*100).toFixed(1).replace('.',',')}%)</summary>${g.map(x=>`<div class="row"><div>${esc(x.t)}</div><b>${R(x.v)}</b></div>`).join('')}</details>${bar(s/tot*100)}</div>`}).join(''));
 return h+`<form data-cfg><label>Aporte mensal na carteira (R$)<input name="ap" type="number" min="0" step="0.01" value="${c.ap}"></label><label>Rendimento estimado (% ao ano)<input name="tx" type="number" min="0" step="0.01" value="${c.tx}"></label><button class="pri">Salvar previsão</button></form>`;
}
const streak=h=>{let n=0,i=(h.days||[]).includes(iso(new Date))?0:-1;while((h.days||[]).includes(iso(day(i-n))))n++;return n};
const week=h=>[0,1,2,3,4,5,6].filter(i=>(h.days||[]).includes(iso(day(-i)))).length;
const pct=(a,b)=>b?Math.min(100,Math.round(a/b*100)):0;
const bar=(p,c='var(--acc)')=>`<div class="bar"><i style="width:${p}%;background:${c}"></i></div>`;
const box=(h,empty)=>`<div class="box">${h||`<div class="row mut">${empty}</div>`}</div>`;
const acts=x=>`<button data-e="${x.id}">Editar</button><button data-x="${x.id}">${arm===x.id?'Confirmar exclusão':'Excluir'}</button>`;
const row=(x,main,extra='')=>`<div class="row"><div>${main}</div>${extra}${acts(x)}</div>`;
function form(k){
 const e=edit&&edit.k===k?edit:{};
 return `<h2>${e.id?'Editar':'Adicionar'}: ${S[k][0].toLowerCase()}</h2><form data-k="${k}">`+S[k][1].map(([n,l,t='text'])=>{
  const val=e[n]??(t==='date'?iso(new Date):'');
  return `<label>${l}${Array.isArray(t)?`<select name="${n}">${t.map(o=>`<option${o===val?' selected':''}>${o}</option>`).join('')}</select>`:`<input name="${n}" type="${t}" value="${esc(val)}" ${t==='number'?'min="0" step="0.01"':''} ${n==='time'?'':'required'}>`}</label>`}).join('')+`<button class="pri">Salvar</button></form>`;
}
function agenda(n){
 let out=[];
 for(let i=0;i<n;i++){const d=day(i),s=iso(d);
  out.push(...of('ev').filter(x=>x.date===s).concat(of('rot').filter(x=>x.wd===WD[d.getDay()])).map(x=>({...x,on:s})))}
 return out.sort((a,b)=>(a.on+(a.time||'')).localeCompare(b.on+(b.time||'')));
}
const agRow=x=>`<b>${esc(x.time||'Sem hora')}</b> ${esc(x.t)}<br><small>${br(x.on)}, ${esc(x.area)}, ${esc(x.h)} h</small>`;
const habRow=h=>row(h,`${esc(h.t)}<br><small>${week(h)} de ${esc(h.meta)} na semana, sequência de ${streak(h)} dia(s)</small>`,
 `<span>${[6,5,4,3,2,1,0].map(i=>{const d=day(-i),s=iso(d),on=(h.days||[]).includes(s);return `<button class="d${on?' on':''}" data-h="${h.id}" data-d="${s}" aria-pressed="${on}" aria-label="${br(s)}" title="${br(s)}">${'DSTQQSS'[d.getDay()]}</button>`}).join(' ')}</span>`);
const taskRow=t=>row(t,`<label style="flex-direction:row;gap:8px;color:var(--ink);font-size:15px"><input type="checkbox" data-c="${t.id}" ${t.done?'checked':''}><span>${esc(t.t)}<br><small class="${!t.done&&t.date<iso(new Date)?'neg':''}">${br(t.date)}, ${esc(t.area)}</small></span></label>`);
function tips(){
 const m=money(),a=[],late=of('task').filter(t=>!t.done&&t.date<iso(new Date)).length,h=agenda(7);
 if(!items.length)return['Comece pela aba Dinheiro com sua receita mensal e despesas fixas, depois cadastre 2 ou 3 hábitos.'];
 if(late)a.push(`${late} tarefa(s) atrasada(s): escolha uma para hoje e dê novo prazo às demais.`);
 of('hab').filter(x=>week(x)<x.meta).slice(0,2).forEach(x=>a.push(`Faltam ${x.meta-week(x)} vez(es) de “${x.t}” nos últimos 7 dias. Reserve um horário fixo.`));
 if(m.livre<0)a.push(`O mês está ${R(-m.livre)} no vermelho. Revise gastos, aportes ou o prazo de algum plano.`);
 else if(m.rec&&m.fix/m.rec>.5)a.push('As despesas fixas passam de metade da receita. Vale renegociar contas e assinaturas.');
 if(m.rec&&!carteira().length)a.push('Considere montar uma reserva de emergência de 3 a 6 meses de despesas.');
 const hs=sum(h,x=>x.h);if(hs>60)a.push(`Semana cheia (${hs} h marcadas). Proteja um tempo de descanso.`);
 if(hs&&!h.some(x=>x.area==='Lazer'||x.area==='Saúde'))a.push('Nada de lazer ou saúde na semana. Marque pelo menos um momento para você.');
 return a.length?a:['Tudo em dia. Mantenha o ritmo.'];
}
function split(m){
 const p=[['Fixas',m.fix,'var(--acc)'],['Dia a dia',m.gas,'var(--bad)'],['Investimentos',m.ap,'var(--ok)'],['Planos',m.pl,'var(--sun)'],['Livre',Math.max(0,m.livre),'var(--line)']];
 const t=Math.max(m.rec,sum(p,x=>x[1]))||1;
 return `<small>Livre para gastar com você neste mês</small><div class="big ${m.livre<0?'neg':''}">${R(m.livre)}</div><div class="bar">${p.map(x=>`<i style="width:${x[1]/t*100}%;background:${x[2]}"></i>`).join('')}</div><p>${p.map(x=>`<span style="margin-right:14px;white-space:nowrap"><b style="color:${x[2]}">■</b> ${x[0]} ${R(x[1])}</span>`).join('')}</p><small>Receita do mês: ${R(m.rec)}</small>`;
}
function forecast(){
 const inv=carteira(),m=money();
 const at=n=>sum(inv,x=>{const r=Math.pow(1+x.tx/100,1/12)-1;let v=+x.v;for(let i=0;i<n;i++)v=v*(1+r)+ +x.ap;return v});
 if(!inv.length)return box('','Cadastre um investimento para ver a previsão.');
 const pts=[...Array(25).keys()].map(at),mx=Math.max(...pts)||1;
 return box(`<svg viewBox="0 0 600 140" role="img" aria-label="Evolução prevista em 24 meses"><polyline fill="none" stroke="var(--ok)" stroke-width="4" points="${pts.map((v,i)=>i*25+','+(134-v/mx*128)).join(' ')}"/></svg>`+[0,6,12,24].map(n=>`<div class="row"><div>${n?'Em '+n+' meses':'Hoje'}</div><b>${R(pts[n])}</b></div>`).join('')+`<div class="row mut">Estimativa com seus aportes e rendimentos informados, antes de impostos e inflação. Não é garantia.${m.livre>0?` Guardando metade do valor livre, seriam mais ${R(m.livre*6)} em 12 meses.`:''}</div>`);
}
const V={
 'hoje':['Hoje',()=>{const m=money(),a=agenda(1),h=of('hab');
  return split(m)+`<h2>Agenda de hoje</h2>`+box(a.map(x=>`<div class="row"><div>${agRow(x)}</div></div>`).join(''),'Nada marcado. Adicione na aba Agenda.')+`<h2>Sugestões e melhorias</h2>`+box(tips().map(t=>`<div class="row"><div>${esc(t)}</div></div>`).join(''))+`<h2>Hábitos</h2>`+box(h.map(habRow).join(''),'Nenhum hábito ainda.')}],
 'agenda':['Agenda',()=>`<h2>Próximos 14 dias</h2>`+box(agenda(14).map(x=>row(x,agRow(x))).join(''),'Sua agenda está livre.')+form('ev')+`<h2>Rotina semanal</h2>`+box(of('rot').map(x=>row(x,`${esc(x.wd)} ${esc(x.time)} ${esc(x.t)}<br><small>${esc(x.area)}, ${esc(x.h)} h</small>`)).join(''),'Cadastre trabalho, aulas e outras ocupações fixas.')+form('rot')+`<h2>Cronograma</h2>`+box(of('task').sort((a,b)=>a.done-b.done||a.date.localeCompare(b.date)).map(taskRow).join(''),'Nenhuma tarefa com prazo.')+form('task')],
 'habitos':['Hábitos',()=>`<h2>Últimos 7 dias</h2>`+box(of('hab').map(habRow).join(''),'Cadastre um hábito e marque os dias feitos.')+form('hab')],
 'progresso':['Progresso',()=>{const a=agenda(7),t=of('task'),h=of('hab');
  return `<h2>Geral</h2>`+box([['Tarefas concluídas',pct(t.filter(x=>x.done).length,t.length)],['Meta semanal de hábitos',pct(sum(h,x=>Math.min(week(x),x.meta)),sum(h,x=>x.meta))],['Planos já guardados',pct(sum(of('plan'),x=>Math.min(x.g,x.v)),sum(of('plan'),x=>x.v))]].map(([n,p])=>`<div class="row"><div>${n}: <b>${p}%</b>${bar(p,'var(--ok)')}</div></div>`).join(''))+`<h2>Por área da vida</h2>`+box(AREAS.map(n=>{const tk=t.filter(x=>x.area===n),hb=h.filter(x=>x.area===n),hr=sum(a.filter(x=>x.area===n),x=>x.h),tot=tk.length+sum(hb,x=>x.meta),p=pct(tk.filter(x=>x.done).length+sum(hb,x=>Math.min(week(x),x.meta)),tot);return `<div class="row"><div>${n} <small>${hr} h na semana, ${tot?p+'% de progresso':'sem metas'}</small>${bar(p)}</div></div>`}).join(''))}],
 'dinheiro':['Dinheiro',()=>{const m=iso(new Date).slice(0,7);
  return split(money())+form('din')+`<h2>Lançamentos</h2>`+box(of('din').sort((a,b)=>b.date.localeCompare(a.date)).map(x=>row(x,`${esc(x.t)}<br><small>${esc(x.tipo)}, ${br(x.date)}</small>`,`<b>${R(x.v)}</b>`)).join(''),'Comece pela sua receita mensal.')+painelB3()+`<h2>Outros investimentos (fora da planilha)</h2>`+box(of('inv').map(x=>row(x,`${esc(x.t)}<br><small>aporte ${R(x.ap)}, ${esc(x.tx)}% ao ano</small>`,`<b>${R(x.v)}</b>`)).join(''),'Nenhum investimento.')+form('inv')+`<h2>Previsão de evolução</h2>`+forecast()}],
 'planos':['Planos',()=>`<h2>Viagens, compras e outros planos</h2>`+box(of('plan').sort((a,b)=>a.date.localeCompare(b.date)).map(p=>row(p,`<b>${esc(p.t)}</b> <small>${esc(p.tipo)}, até ${br(p.date)}</small><br>${R(p.g)} de ${R(p.v)}. ${+p.g>=+p.v?'Valor completo!':p.date<iso(new Date)?'<span class="neg">Prazo vencido, escolha nova data.</span>':`Guarde <b>${R(need(p))}</b> por mês (${months(p.date)} mês(es)).`}${bar(pct(p.g,p.v),'var(--sun)')}`)).join(''),'Qual é sua próxima viagem ou compra?')+form('plan')]
};
function render(){
 const k=V[location.hash.slice(1)]?location.hash.slice(1):'hoje';
 $('nav').innerHTML=Object.entries(V).map(([i,v])=>`<a href="#${i}" class="${i===k?'on':''}">${v[0]}</a>`).join('');
 $('#v').innerHTML=ready?V[k][1]():'';
}
addEventListener('hashchange',()=>{arm=null;render()});
$('#v').addEventListener('submit',e=>{e.preventDefault();if('cfg' in e.target.dataset){const f=new FormData(e.target);save({id:'cfg',k:'cfg',ap:+f.get('ap'),tx:+f.get('tx')});return}const k=e.target.dataset.k,o=Object.fromEntries(new FormData(e.target));
 const old=edit&&edit.k===k?edit:{id:'i'+Date.now().toString(36)+Math.random().toString(36).slice(2,6),k};edit=null;save({...old,...o})});
$('#v').addEventListener('change',async e=>{
 if(e.target.id!=='arq'||!e.target.files[0])return;
 const f=e.target.files[0];
 try{const list=lerB3(XLSX.read(await f.arrayBuffer()));
  if(!list.length)throw 0;
  save({id:'b3',k:'b3',date:(f.name.match(/\d{4}-\d\d-\d\d/)||[iso(new Date)])[0],list});
 }catch(err){$('#msg').textContent='Não reconheci a planilha. Envie o arquivo de posição em .xlsx baixado da Área do Investidor.'}
});
$('#v').addEventListener('click' ,e=>{const b=e.target.closest('button,input[type=checkbox]');if(!b)return;const d=b.dataset,f=id=>items.find(x=>x.id===id);
 if(d.h){const h=f(d.h),s=h.days||[];save({...h,days:s.includes(d.d)?s.filter(x=>x!==d.d):[...s,d.d]})}
 if(d.c)save({...f(d.c),done:b.checked});
 if(d.e){edit=f(d.e);render();const el=$(`form[data-k="${edit.k}"]`);if(el)el.scrollIntoView({block:'center'});else{location.hash=edit.k==='hab'?'habitos':'agenda'}}
 if(d.x){if(arm===d.x){arm=null;del(d.x)}else{arm=d.x;render()}}
});
function useLocal(){try{items=JSON.parse(localStorage.getItem('painel'))||[]}catch(e){}ready=true;$('#st').textContent='Dados salvos somente neste navegador.';render()}
(async()=>{render();
 if(!window.claude){useLocal();return}
 try{const db=await claude.use('db'),user=await claude.use('user');
  if(!db||!user){useLocal();return}
  col=db.collection('data/users/'+await user.id());
  col.onSnapshot(s=>{items=s.docs.map(d=>({...d.data()}));ready=true;$('#st').textContent='Seus dados ficam salvos na sua área privada.';
   if(!$('#v').contains(document.activeElement)||document.activeElement.tagName!=='INPUT')render()},
   ()=>{$('#st').textContent='Não foi possível carregar seus dados. Reabra a página.'});
 }catch(e){$('#st').textContent='Não foi possível carregar seus dados. Reabra a página.'}
})();
