const STORE_KEY="kodsfin_v2_data";
const $=s=>document.querySelector(s);
const fmt=n=>new Intl.NumberFormat("pt-BR",{style:"currency",currency:"BRL"}).format(Number(n)||0);
const num=v=>typeof v==="number"?v:Number(String(v??"").replace(/[R$\s]/g,"").replace(/\./g,"").replace(",","."))||0;
const esc=s=>String(s??"").replace(/[&<>"']/g,m=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[m]));
const uid=()=> "kf-"+Date.now().toString(36)+"-"+Math.random().toString(36).slice(2,8);
const today=()=>{const d=new Date();return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`};
const monthNames=["Janeiro","Fevereiro","Março","Abril","Maio","Junho","Julho","Agosto","Setembro","Outubro","Novembro","Dezembro"];
const categoryTargets=[
 ["Saúde",1],["Vestuário",2],["Alimentação",20],["Moradia",20],["Transporte",6],["Educação",1],["Outros",0],
 ["Lazer curto",15],["Lazer longo",15],["Investimento curto",5],["Investimento médio",5],["Investimento longo",10]
];
const state={lancamentos:[],contas:[],receitas:[],categorias:[],cartoes:[],view:"dashboard",editing:null,year:String(new Date().getFullYear()),month:String(new Date().getMonth()+1).padStart(2,"0"),charts:{}};

function seedData(){
  state.lancamentos=Array.isArray(window.KODSFIN_SEED)?window.KODSFIN_SEED.map(x=>({...x})): [];
  state.contas=[];state.receitas=[];
  state.categorias=makeCategories(state.lancamentos);
  state.cartoes=Array.isArray(window.KODSFIN_CARDS)?window.KODSFIN_CARDS.map(x=>({...x})):[];
}
function makeCategories(rows){
  const set=new Map();
  rows.forEach(x=>{if(x.Categoria)set.set(`${x.Tipo}|${x.Categoria}`,{ID:`cat-${x.Tipo}-${x.Categoria}`,Nome:x.Categoria,Tipo:x.Tipo})});
  [["Receita","Renda"],["Despesa","Moradia"],["Despesa","Alimentação"],["Despesa","Transporte"],["Investimento","Investimento"],["Lazer","Lazer"]].forEach(([t,n])=>set.set(`${t}|${n}`,{ID:`cat-${t}-${n}`,Nome:n,Tipo:t}));
  return [...set.values()];
}
function load(){
  try{
    const raw=localStorage.getItem(STORE_KEY);
    if(raw){const d=JSON.parse(raw);state.lancamentos=d.lancamentos||[];state.lancamentos.forEach(x=>{if(!x.Conta&&x.Origem==="Histórico Excel"&&["NUBANK","ITAU","C6"].includes(String(x.Descrição||"").toUpperCase()))x.Conta=String(x.Descrição).toUpperCase()});state.contas=d.contas||[];state.receitas=d.receitas||[];state.categorias=d.categorias?.length?d.categorias:makeCategories(state.lancamentos);state.cartoes=Array.isArray(d.cartoes)?d.cartoes:(Array.isArray(window.KODSFIN_CARDS)?window.KODSFIN_CARDS.map(x=>({...x})):[]);
    if(d.seedVersion!==3){const manual=state.lancamentos.filter(x=>x.Origem!=="Histórico Excel");state.lancamentos=[...(Array.isArray(window.KODSFIN_SEED)?window.KODSFIN_SEED.map(x=>({...x})):[]),...manual];state.cartoes=Array.isArray(window.KODSFIN_CARDS)?window.KODSFIN_CARDS.map(x=>({...x})):[];state.categorias=[...makeCategories(state.lancamentos),...(d.categorias||[]).filter(c=>!makeCategories(state.lancamentos).some(s=>s.ID===c.ID))];}
  }
    else seedData();
  }catch(e){seedData();toast("Não foi possível recuperar os dados salvos; histórico inicial carregado.")}
}
function persist(){
  try{localStorage.setItem(STORE_KEY,JSON.stringify({lancamentos:state.lancamentos,contas:state.contas,receitas:state.receitas,categorias:state.categorias,cartoes:state.cartoes,updatedAt:new Date().toISOString(),seedVersion:3}));$("#saveState").textContent="Salvo automaticamente";}
  catch(e){$("#saveState").textContent="Armazenamento cheio — exporte o Excel";}
  $("#footerCount").textContent=`${state.lancamentos.length.toLocaleString("pt-BR")} lançamentos`;
}
function toast(msg){const el=$("#toast");el.textContent=msg;el.classList.add("show");clearTimeout(toast.t);toast.t=setTimeout(()=>el.classList.remove("show"),2600)}
function monthOf(d){return String(d||"").slice(0,7)}
function isValidRow(x){return x&&x.ID&&x.Data&&Number.isFinite(Number(x.Valor))}
function selectedRows(){return state.lancamentos.filter(x=>String(x.Data||"").slice(0,4)===state.year&&(state.month==="all"||String(x.Data).slice(5,7)===state.month)&&x.Status!=="Cancelado")}
function sum(arr,fn){return arr.reduce((a,x)=>a+fn(x),0)}
function updateFilters(){
  const years=new Set(["2024","2025","2026","2027",String(new Date().getFullYear())]);
  state.lancamentos.forEach(x=>{if(x.Data)years.add(String(x.Data).slice(0,4))});
  const y=$("#yearFilter");y.innerHTML=[...years].sort().map(v=>`<option value="${v}">${v}</option>`).join("");y.value=years.has(state.year)?state.year:[...years].sort().at(-1);
  state.year=y.value;
  $("#monthFilter").innerHTML=`<option value="all">Ano inteiro</option>`+monthNames.map((m,i)=>`<option value="${String(i+1).padStart(2,"0")}">${m}</option>`).join("");
  $("#monthFilter").value=state.month;
}
function periodLabel(){return state.month==="all"?`Ano de ${state.year}`:`${monthNames[Number(state.month)-1]} de ${state.year}`}
function setView(v){
  state.view=v;$("#sidebar").classList.remove("open");
  document.querySelectorAll(".nav").forEach(b=>b.classList.toggle("active",b.dataset.view===v));
  const names={dashboard:"Visão geral",lancamentos:"Lançamentos",contas:"Contas a pagar",receitas:"Contas a receber",planejamento:"Planejamento",investimentos:"Investimentos",cartoes:"Cartões e bancos",categorias:"Categorias","dados":"Dados e Excel"};
  $("#pageTitle").textContent=names[v]||"KodsFin";
  $("#newEntryBtn").style.display=["dashboard","lancamentos","investimentos","cartoes"].includes(v)?"inline-flex":"none";
  render();
}
function render(){updateFilters();const f={dashboard:renderDashboard,lancamentos:renderLancamentos,contas:renderContas,receitas:renderReceitas,planejamento:renderPlanning,investimentos:renderInvestments,cartoes:renderCartoes,categorias:renderCategories,dados:renderData};(f[state.view]||renderDashboard)();persist()}
function metric(label,value,icon,color,foot){return `<div class="metric" style="--accent:${color};--glow:${color}"><div class="metric-head">${label}<span class="metric-icon">${icon}</span></div><div class="metric-value" style="color:${color}">${value}</div><div class="metric-foot">${foot||periodLabel()}</div></div>`}
function renderDashboard(){
 const rows=selectedRows(),income=sum(rows.filter(x=>x.Tipo==="Receita"),x=>num(x.Valor)),expense=sum(rows.filter(x=>x.Tipo==="Despesa"),x=>num(x.Valor)),invest=sum(rows.filter(x=>x.Tipo==="Investimento"),x=>num(x.Valor)),leisure=sum(rows.filter(x=>x.Tipo==="Lazer"),x=>num(x.Valor)),balance=income-expense-invest-leisure;
 const paidBills=state.contas.filter(x=>x.Status==="Pendente"),pendingIncome=state.receitas.filter(x=>x.Status==="Pendente");
 const prev=[...state.lancamentos].filter(x=>x.Status!=="Cancelado"&&String(x.Data).slice(0,4)===state.year&&(state.month==="all"||String(x.Data).slice(5,7)===state.month));
 const expenseCats={};rows.filter(x=>x.Tipo==="Despesa").forEach(x=>expenseCats[x.Categoria||"Sem categoria"]=(expenseCats[x.Categoria||"Sem categoria"]||0)+num(x.Valor));
 const cats=Object.entries(expenseCats).sort((a,b)=>b[1]-a[1]).slice(0,7),maxCat=Math.max(1,...cats.map(x=>x[1]));
 $("#content").innerHTML=`
 <div class="panel-head"><div><h3 class="section-title">${periodLabel()}</h3><span>Resumo dos valores registrados no período selecionado</span></div><span class="tag">Visão consolidada</span></div>
 <div class="cards">
 ${metric("Receitas",fmt(income),"↗","#35d39a","Entradas registradas")}
 ${metric("Despesas",fmt(expense),"↘","#ff7185","Saídas por categoria")}
 ${metric("Lazer",fmt(leisure),"☀","#f3b65b","Lazer curto e lazer longo")}
 ${metric("Investimentos",fmt(invest),"◈","#76a9ff","Aportes e reserva")}
 ${metric("Resultado",fmt(balance),balance>=0?"＋":"−",balance>=0?"#35d39a":"#ff7185","Receitas menos despesas, lazer e investimentos")}
 </div>
 <div class="dash-grid">
   <section class="panel"><div class="panel-head"><h3>Fluxo financeiro</h3><div class="legend"><span><i style="background:#35d39a"></i>Receitas</span><span><i style="background:#ff7185"></i>Despesas</span></div></div>${renderFlowChart()}</section>
   <section class="panel"><div class="panel-head"><h3>Despesas por categoria</h3><span>${fmt(expense)} total</span></div>${cats.length?`<div class="category-list">${cats.map(([name,val])=>`<div class="cat-row"><span class="cat-name">${esc(name)}</span><span class="track"><i style="width:${val/maxCat*100}%"></i></span><span class="cat-value">${fmt(val)}</span></div>`).join("")}</div>`:`<div class="empty">Sem despesas neste período.</div>`}</section>
 </div>
 <div class="lower-grid">
   <section class="panel"><div class="panel-head"><h3>Próximos compromissos</h3><span>Contas pendentes</span></div>${renderPending(paidBills,"Vencimento","conta")}</section>
   <section class="panel"><div class="panel-head"><h3>Recebimentos previstos</h3><span>Valores a receber</span></div>${renderPending(pendingIncome,"Data Prevista","receita")}</section>
 </div>
 <div class="notice" style="margin-top:14px">Histórico importado: os valores da planilha original são mensais e não informam o dia exato nem se cada item foi efetivamente pago. Eles são identificados como <b>Histórico</b> e mantidos separados dos lançamentos manuais.</div>`;
}
function renderFlowChart(){
 const data=[];
 for(let i=5;i>=0;i--){let d;if(state.month==="all")d=new Date(Number(state.year),11-i,1);else d=new Date(Number(state.year),Number(state.month)-1-i,1);
 const key=`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}`;
 const arr=state.lancamentos.filter(x=>monthOf(x.Data)===key&&x.Status!=="Cancelado");
 data.push({label:d.toLocaleDateString("pt-BR",{month:"short"}),income:sum(arr.filter(x=>x.Tipo==="Receita"),x=>num(x.Valor)),expense:sum(arr.filter(x=>x.Tipo==="Despesa"),x=>num(x.Valor))})}
 const max=Math.max(1,...data.flatMap(x=>[x.income,x.expense]));
 return `<div class="chart">${data.map(x=>`<div class="bar-group"><div class="bar-pair"><div class="bar income" title="Receitas: ${fmt(x.income)}" style="height:${Math.max(2,x.income/max*100)}%"></div><div class="bar expense" title="Despesas: ${fmt(x.expense)}" style="height:${Math.max(2,x.expense/max*100)}%"></div></div><div class="bar-label">${x.label}</div></div>`).join("")}</div>`;
}
function renderPending(arr,dateField,kind){
 const sorted=arr.filter(x=>x.Status==="Pendente").sort((a,b)=>String(a[dateField]).localeCompare(String(b[dateField]))).slice(0,5);
 return sorted.length?`<div class="summary-list">${sorted.map(x=>`<div class="summary-item"><div><b>${esc(x.Descrição)}</b><div class="muted small">${dateBR(x[dateField])} · ${esc(x.Categoria||"Sem categoria")}</div></div><strong>${fmt(x.Valor)}</strong></div>`).join("")}</div>`:`<div class="empty">Nenhum item pendente.</div>`;
}
function dateBR(s){if(!s)return "—";let [y,m,d]=String(s).slice(0,10).split("-");return `${d}/${m}/${y}`}
function renderLancamentos(){
 $("#content").innerHTML=`<div class="toolbar"><input id="searchLaunch" class="search" placeholder="Buscar descrição ou categoria..."><select id="typeLaunch" class="control"><option value="">Todos os tipos</option><option>Receita</option><option>Despesa</option><option>Investimento</option><option>Lazer</option></select><select id="statusLaunch" class="control"><option value="">Todos os status</option><option>Pago</option><option>Recebido</option><option>Pendente</option><option>Histórico</option><option>Cancelado</option></select><button class="btn btn-primary" id="addLaunch">＋ Novo lançamento</button></div><div id="launchTable"></div>`;
 ["searchLaunch","typeLaunch","statusLaunch"].forEach(id=>$("#"+id).addEventListener("input",updateLaunchTable));$("#addLaunch").onclick=()=>openEntry();updateLaunchTable();
}
function updateLaunchTable(){
 const q=($("#searchLaunch")?.value||"").toLowerCase(),t=$("#typeLaunch")?.value||"",s=$("#statusLaunch")?.value||"";
 const data=state.lancamentos.filter(x=>String(x.Data).startsWith(state.year)&&(state.month==="all"||String(x.Data).slice(5,7)===state.month)&&(!q||`${x.Descrição} ${x.Categoria}`.toLowerCase().includes(q))&&(!t||x.Tipo===t)&&(!s||x.Status===s)).sort((a,b)=>String(b.Data).localeCompare(String(a.Data)));
 $("#launchTable").innerHTML=data.length?`<div class="table-wrap"><table class="table"><thead><tr><th>Período</th><th>Tipo</th><th>Descrição</th><th>Categoria</th><th>Conta / cartão</th><th>Valor</th><th>Status</th><th>Origem / Ações</th></tr></thead><tbody>${data.map(x=>`<tr><td>${dateBR(x.Data)}</td><td>${esc(x.Tipo)}</td><td>${esc(x.Descrição)}</td><td>${esc(x.Categoria||"—")}</td><td>${esc(x.Conta||"—")}</td><td class="amount">${fmt(x.Valor)}</td><td><span class="tag ${String(x.Status).toLowerCase()}">${esc(x.Status)}</span></td><td><div class="actions"><span class="muted small">${esc(x.Origem||"Manual")}</span>${x.Origem==="Histórico Excel"?"":`<button class="mini-btn" onclick="editEntry('${x.ID}')">Editar</button><button class="mini-btn" onclick="deleteLaunch('${x.ID}')">Excluir</button>`}</div></td></tr>`).join("")}</tbody></table></div>`:`<div class="panel empty">Nenhum lançamento encontrado para este filtro.</div>`;
}
function renderContas(){renderSchedulePage("contas","Contas a pagar","Vencimento","Despesa")}
function renderReceitas(){renderSchedulePage("receitas","Contas a receber","Data Prevista","Receita")}
function renderSchedulePage(kind,title,dateField,type){
 const arr=state[kind];
 $("#content").innerHTML=`<div class="toolbar"><input id="scheduleSearch" class="search" placeholder="Buscar..."><select id="scheduleStatus" class="control"><option value="">Todos os status</option><option>Pendente</option><option>${type==="Despesa"?"Pago":"Recebido"}</option><option>Cancelado</option></select><button class="btn btn-primary" id="scheduleAdd">＋ Adicionar</button></div><div id="scheduleTable"></div>`;
 $("#scheduleAdd").onclick=()=>openSchedule(kind);$("#scheduleSearch").oninput=()=>updateScheduleTable(kind,dateField);$("#scheduleStatus").onchange=()=>updateScheduleTable(kind,dateField);updateScheduleTable(kind,dateField);
}
function updateScheduleTable(kind,dateField){
 const q=($("#scheduleSearch")?.value||"").toLowerCase(),s=$("#scheduleStatus")?.value||"";
 const arr=state[kind].filter(x=>(!q||`${x.Descrição} ${x.Categoria}`.toLowerCase().includes(q))&&(!s||x.Status===s)).sort((a,b)=>String(a[dateField]).localeCompare(String(b[dateField])));
 const isBills=kind==="contas";
 $("#scheduleTable").innerHTML=arr.length?`<div class="table-wrap"><table class="table"><thead><tr><th>${isBills?"Vencimento":"Data prevista"}</th><th>Descrição</th><th>Categoria</th><th>Conta / cartão</th><th>Valor</th><th>Status</th><th>Ações</th></tr></thead><tbody>${arr.map(x=>`<tr><td>${dateBR(x[dateField])}</td><td>${esc(x.Descrição)}</td><td>${esc(x.Categoria||"—")}</td><td>${esc(x.Conta||"—")}</td><td class="amount">${fmt(x.Valor)}</td><td><span class="tag ${String(x.Status).toLowerCase()}">${esc(x.Status)}</span></td><td><div class="actions">${x.Status==="Pendente"?`<button class="mini-btn" onclick="settleSchedule('${kind}','${x.ID}')">${isBills?"Marcar pago":"Marcar recebido"}</button>`:""}<button class="mini-btn" onclick="editSchedule('${kind}','${x.ID}')">Editar</button><button class="mini-btn" onclick="deleteSchedule('${kind}','${x.ID}')">Excluir</button></div></td></tr>`).join("")}</tbody></table></div>`:`<div class="panel empty">Nenhum registro cadastrado.</div>`;
}
function renderPlanning(){
 const rows=selectedRows(),income=sum(rows.filter(x=>x.Tipo==="Receita"),x=>num(x.Valor));
 const spent=sum(rows.filter(x=>x.Tipo==="Despesa"),x=>num(x.Valor));
 const invested=sum(rows.filter(x=>x.Tipo==="Investimento"),x=>num(x.Valor));
 $("#content").innerHTML=`<div class="cards" style="margin-bottom:14px">${metric("Renda registrada",fmt(income),"↗","#35d39a","Base para distribuição")}${metric("Despesas",fmt(spent),"↘","#ff7185","Realizado na planilha")}${metric("Investimentos",fmt(invested),"◈","#76a9ff","Reserva e aportes")}${metric("Percentual investido",income?`${(invested/income*100).toFixed(1)}%`:"0,0%","％","#76a9ff","Investimentos ÷ receitas")}</div>
 <section class="panel"><div class="panel-head"><h3>Distribuição de referência da planilha</h3><span>Percentuais definidos na aba FINANÇAS</span></div><div class="budget-grid">${categoryTargets.map(([n,p])=>`<div class="budget-card"><strong>${esc(n)}</strong><div class="pct">${p}%</div><small>${fmt(income*p/100)} sobre a receita do período</small></div>`).join("")}</div></section>
 <div class="notice" style="margin-top:14px">Os percentuais acima foram lidos da estrutura de planejamento da sua planilha. São referências de distribuição, não limites automáticos nem metas recalculadas a partir dos gastos. Você pode ajustar esses percentuais no código/estrutura do KodsFin em uma próxima evolução.</div>`;
}
function renderInvestments(){
 const rows=selectedRows(),inv=rows.filter(x=>x.Tipo==="Investimento"),total=sum(inv,x=>num(x.Valor)),income=sum(rows.filter(x=>x.Tipo==="Receita"),x=>num(x.Valor));
 const byCat={};inv.forEach(x=>byCat[x.Categoria||"Sem categoria"]=(byCat[x.Categoria||"Sem categoria"]||0)+num(x.Valor));
 $("#content").innerHTML=`<div class="cards">${metric("Total investido",fmt(total),"◈","#76a9ff","Período selecionado")}${metric("Receitas",fmt(income),"↗","#35d39a","Base de cálculo")}${metric("Taxa de aporte",income?`${(total/income*100).toFixed(1)}%`:"0,0%","％","#76a9ff","Investimentos ÷ receitas")}${metric("Registros de aporte",String(inv.length),"▤","#f5c46a","Lançamentos classificados como investimento")}</div>
 <div class="panel" style="margin-top:14px"><div class="panel-head"><h3>Investimentos por objetivo</h3><span>${periodLabel()}</span></div>${Object.keys(byCat).length?`<div class="category-list">${Object.entries(byCat).sort((a,b)=>b[1]-a[1]).map(([k,v])=>`<div class="cat-row"><span class="cat-name">${esc(k)}</span><span class="track"><i style="width:${v/Math.max(...Object.values(byCat))*100}%"></i></span><span class="cat-value">${fmt(v)}</span></div>`).join("")}</div>`:`<div class="empty">Não há aportes registrados neste período.</div>`}</div>`;
}
function renderCategories(){
 const cats=state.categorias.slice().sort((a,b)=>String(a.Tipo).localeCompare(String(b.Tipo))||String(a.Nome).localeCompare(String(b.Nome)));
 $("#content").innerHTML=`<div class="toolbar"><button class="btn btn-primary" id="addCategory">＋ Nova categoria</button></div><div class="table-wrap"><table class="table"><thead><tr><th>Categoria</th><th>Tipo</th><th>Uso</th><th></th></tr></thead><tbody>${cats.map(c=>`<tr><td>${esc(c.Nome)}</td><td>${esc(c.Tipo)}</td><td>${state.lancamentos.filter(x=>x.Categoria===c.Nome).length} lançamentos</td><td><button class="mini-btn" onclick="removeCategory('${c.ID}')">Excluir</button></td></tr>`).join("")}</tbody></table></div>`;
 $("#addCategory").onclick=()=>{const n=prompt("Nome da categoria:");if(!n?.trim())return;const t=prompt("Tipo: Receita, Despesa, Investimento ou Lazer","Despesa");if(!["Receita","Despesa","Investimento","Lazer"].includes(t))return toast("Tipo inválido");state.categorias.push({ID:uid(),Nome:n.trim(),Tipo:t});persist();renderCategories();toast("Categoria adicionada")};
}

function renderCartoes(){
 const historicalRows=state.cartoes.filter(x=>String(x.Data||"").slice(0,4)===state.year&&(state.month==="all"||String(x.Data||"").slice(5,7)===state.month));
 const manualRows=state.lancamentos.filter(x=>x.Origem!=="Histórico Excel"&&x.Conta&&x.Tipo==="Despesa"&&String(x.Data||"").slice(0,4)===state.year&&(state.month==="all"||String(x.Data||"").slice(5,7)===state.month)).map(x=>({ID:`manual-${x.ID}`,Banco:x.Conta,Descrição:x.Descrição,Data:x.Data,Periodo:String(x.Data).slice(0,7),Valor:num(x.Valor),Origem:"Lançamento KodsFin"}));
 const rows=[...historicalRows,...manualRows];
 const banks=[...new Set(rows.map(x=>x.Banco).filter(Boolean))].sort((a,b)=>a.localeCompare(b));
 const totals=banks.map(b=>({bank:b,total:sum(rows.filter(x=>x.Banco===b),x=>num(x.Valor))}));
 const total=sum(rows,x=>num(x.Valor));
 const byBank=totals.filter(x=>x.total!==0);
 const max=Math.max(1,...byBank.map(x=>x.total));
 const grouped=rows.reduce((m,x)=>{const k=`${x.Banco}|${x.Descrição}`;m[k]=(m[k]||0)+num(x.Valor);return m},{});
 const detail=Object.entries(grouped).map(([k,v])=>{const [Banco,Descrição]=k.split("|");return {Banco,Descrição,Valor:v}}).sort((a,b)=>b.Valor-a.Valor);
 const monthRows=rows.slice().sort((a,b)=>String(b.Data).localeCompare(String(a.Data))||a.Banco.localeCompare(b.Banco));
 $("#content").innerHTML=`
 <div class="notice"><b>Detalhamento por banco/cartão.</b> O histórico foi lido das seções NUBANK, ITAU e C6 da sua planilha original. Novos lançamentos feitos no KodsFin com o campo Conta / banco / cartão também aparecem aqui. O detalhamento histórico é apenas informativo e não é somado novamente às despesas gerais, evitando duplicidade. Os dados importados são mensais; não representam compras individuais.</div>
 <div class="cards">
 ${totals.map(x=>metric(x.bank,fmt(x.total),"▣","#76a9ff",periodLabel())).join("")}
 ${metric("Total dos cartões",fmt(total),"◈","#35d39a","Soma dos bancos no período")}
 </div>
 <div class="dash-grid">
  <section class="panel"><div class="panel-head"><h3>Comparativo por banco/cartão</h3><span>${periodLabel()}</span></div>
   ${byBank.length?`<div class="category-list">${byBank.map(x=>`<div class="cat-row"><span class="cat-name">${esc(x.bank)}</span><span class="track"><i style="width:${x.total/max*100}%"></i></span><span class="cat-value">${fmt(x.total)}</span></div>`).join("")}</div>`:`<div class="empty">Sem valores para o período.</div>`}
  </section>
  <section class="panel"><div class="panel-head"><h3>Composição por descrição</h3><span>Valores agrupados</span></div>
   ${detail.length?`<div class="category-list">${detail.slice(0,10).map(x=>`<div class="cat-row"><span class="cat-name">${esc(x.Banco)} · ${esc(x.Descrição)}</span><span class="track"><i style="width:${x.Valor/Math.max(1,...detail.map(d=>d.Valor))*100}%"></i></span><span class="cat-value">${fmt(x.Valor)}</span></div>`).join("")}</div>`:`<div class="empty">Sem detalhamento neste período.</div>`}
  </section>
 </div>
 <section class="panel" style="margin-top:14px"><div class="panel-head"><h3>Histórico por mês, banco e categoria</h3><span>${monthRows.length} registros</span></div>
  ${monthRows.length?`<div class="table-wrap"><table class="table"><thead><tr><th>Período</th><th>Banco / cartão</th><th>Descrição</th><th>Valor</th><th>Origem</th></tr></thead><tbody>${monthRows.map(x=>`<tr><td>${dateBRMonth(x.Periodo||String(x.Data).slice(0,7))}</td><td><span class="tag">${esc(x.Banco)}</span></td><td>${esc(x.Descrição)}</td><td class="amount">${fmt(x.Valor)}</td><td>${esc(x.Origem||"Histórico Excel")}</td></tr>`).join("")}</tbody></table></div>`:`<div class="empty">Nenhum registro encontrado para este filtro.</div>`}
 </section>`;
}
function renderData(){
 $("#content").innerHTML=`<div class="notice"><b>Histórico importado.</b> Foram carregados ${state.lancamentos.filter(x=>x.Origem==="Histórico Excel").length} lançamentos gerais e ${state.cartoes.length} linhas de detalhamento por banco/cartão, a partir da aba FINANÇAS. O KodsFin agora é a interface principal; os dados são salvos automaticamente neste navegador.</div>
 <div class="split">
 <section class="info-card"><h3>Exportar para Excel</h3><p>Gera um arquivo .xlsx com lançamentos, contas a pagar, contas a receber, categorias, orçamento de referência e resumo mensal. Use o Excel para análises, fórmulas, tabelas dinâmicas e simulações.</p><div class="data-actions"><button class="btn btn-primary" id="exportExcel">↓ Exportar KodsFin.xlsx</button><button class="btn btn-ghost" id="backupJson">↓ Backup JSON</button></div></section>
 <section class="info-card"><h3>Importar planilha Excel</h3><p>Importa os dados da aba FINANÇAS do seu CONTROLE PESSOAL.xlsx, incluindo o detalhamento Nubank, Itaú e C6. O arquivo original não é alterado. Os IDs históricos evitam duplicação quando o mesmo arquivo é importado novamente.</p><div class="data-actions"><button class="btn btn-primary" id="importSource">↑ Selecionar Excel</button><button class="btn btn-ghost" id="restoreSeed">Limpar todo o histórico</button></div></section>
 <section class="info-card"><h3>Armazenamento</h3><p>O KodsFin salva automaticamente os dados no armazenamento local do navegador. Não limpe os dados do site sem antes exportar um backup Excel ou JSON.</p><div class="data-actions"><span class="tag">${state.lancamentos.length} lançamentos</span><span class="tag">${state.contas.length} contas</span><span class="tag">${state.receitas.length} recebimentos</span><span class="tag">${state.cartoes.length} linhas de cartões</span></div></section>
 <section class="info-card"><h3>Como trabalhar</h3><p>Use o KodsFin para registrar novos lançamentos. Mantenha sua planilha CONTROLE PESSOAL original para análises e fórmulas. Quando quiser atualizar o histórico do KodsFin com mudanças feitas no Excel, importe o arquivo original novamente. A importação não modifica a planilha.</p></section>
 </div>`;
 $("#exportExcel").onclick=exportExcel;$("#backupJson").onclick=backupJSON;$("#importSource").onclick=()=>$("#excelInput").click();$("#restoreSeed").onclick=restoreSeed;
}
function dateBRMonth(ym){const [y,m]=ym.split("-");return `${monthNames[Number(m)-1]}/${y}`}
function renderFlowMonth(year,month){
 const key=`${year}-${String(month).padStart(2,"0")}`,a=state.lancamentos.filter(x=>monthOf(x.Data)===key&&x.Status!=="Cancelado");
 return {period:key,income:sum(a.filter(x=>x.Tipo==="Receita"),x=>num(x.Valor)),expense:sum(a.filter(x=>x.Tipo==="Despesa"),x=>num(x.Valor)),invest:sum(a.filter(x=>x.Tipo==="Investimento"),x=>num(x.Valor)),leisure:sum(a.filter(x=>x.Tipo==="Lazer"),x=>num(x.Valor))};
}
function buildWorkbook(){
 if(typeof XLSX==="undefined")throw new Error("Biblioteca Excel não carregada. Verifique a conexão e tente novamente.");
 const wb=XLSX.utils.book_new();
 const add=(name,arr,headers)=>{const ws=XLSX.utils.json_to_sheet(arr.length?arr:[Object.fromEntries(headers.map(h=>[h,""]))]);XLSX.utils.book_append_sheet(wb,ws,name)};
 const fields=["ID","Data","Tipo","Descrição","Categoria","Conta","Valor","Status","Observação","Origem","LinhaOrigem"];
 add("Lançamentos",state.lancamentos,fields);add("Cartões e bancos",state.cartoes,["ID","Periodo","Data","Banco","Descrição","Valor","Origem","LinhaOrigem"]);add("Contas a pagar",state.contas,["ID","Descrição","Categoria","Valor","Vencimento","Status","Observação"]);add("Contas a receber",state.receitas,["ID","Descrição","Categoria","Valor","Data Prevista","Status","Observação"]);add("Categorias",state.categorias,["ID","Nome","Tipo"]);
 add("Orçamento",categoryTargets.map(([Categoria,Percentual])=>({Categoria,Percentual:Percentual/100})),["Categoria","Percentual"]);
 const summary=[];for(let y=2024;y<=2027;y++)for(let m=1;m<=12;m++){const r=renderFlowMonth(y,m);summary.push({...r,resultado:r.income-r.expense-r.invest-r.leisure})}
 add("Resumo mensal",summary,["period","income","expense","invest","leisure","resultado"]);
 return wb;
}
function exportExcel(){
 try{const wb=buildWorkbook();XLSX.writeFile(wb,`KodsFin_${today()}.xlsx`);toast("Excel exportado com sucesso")}catch(e){console.error(e);toast(e.message||"Falha ao exportar Excel")}
}
function backupJSON(){
 const blob=new Blob([JSON.stringify({lancamentos:state.lancamentos,contas:state.contas,receitas:state.receitas,categorias:state.categorias,cartoes:state.cartoes,exportadoEm:new Date().toISOString()},null,2)],{type:"application/json"});
 downloadBlob(blob,`KodsFin_backup_${today()}.json`);toast("Backup JSON criado");
}
function downloadBlob(blob,name){const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000)}
function restoreSeed(){if(!confirm("ATENÇÃO: esta ação apagará TODOS os dados do KodsFin neste navegador: histórico importado, lançamentos manuais, cartões e bancos, contas a pagar e contas a receber. O KodsFin ficará zerado. A planilha Excel original não será alterada. Deseja continuar?"))return;state.lancamentos=[];state.contas=[];state.receitas=[];state.cartoes=[];state.categorias=makeCategories([]);state.editing=null;persist();render();toast("KodsFin limpo: todos os registros foram apagados")}
function importFile(file){
 if(typeof XLSX==="undefined")return toast("Biblioteca Excel indisponível. Verifique a internet.");
 const reader=new FileReader();reader.onload=e=>{try{const wb=XLSX.read(e.target.result,{type:"array",cellDates:true});let imported=0;
  if(wb.Sheets["FINANÇAS"]){const ws=wb.Sheets["FINANÇAS"],grid=XLSX.utils.sheet_to_json(ws,{header:1,defval:null,raw:true});const yearStart=2024;
   // A aba FINANÇAS é a fonte de verdade: reconstruímos o histórico a cada importação.
   // Assim, itens excluídos ou zerados no Excel também desaparecem do KodsFin.
   const importedRows=[];
   for(let r=5;r<45;r++){const account=grid[r]?.[0],category=grid[r]?.[1],description=grid[r]?.[2];if(!account||!description)continue;
    for(let c=3;c<51;c++){const value=grid[r]?.[c];if(typeof value!=="number"||!Number.isFinite(value)||Math.abs(value)<0.000001)continue;
     const header=grid[4]?.[c];let year,month;
     if(header instanceof Date){year=header.getFullYear();month=header.getMonth()+1}
     else if(typeof header==="number"&&XLSX?.SSF){const dt=XLSX.SSF.parse_date_code(header);year=dt.y;month=dt.m}
     else {year=2024+Math.floor((c-3)/12);month=(c-3)%12+1}
     const period=`${year}-${String(month).padStart(2,"0")}`,id=`hist-${r+1}-${period}`;
     const type={"Receita":"Receita","Despesa":"Despesa","Lazer":"Lazer","Reserva":"Investimento"}[account]||"Outro";
     const obj={ID:id,Data:`${period}-01`,Tipo:type,Descrição:String(description),Categoria:String(category||account),Conta:["NUBANK","ITAU","C6"].includes(String(description).toUpperCase())?String(description).toUpperCase():"",Valor:Math.round(value*100)/100,Status:"Histórico",Observação:`Importado da aba FINANÇAS, linha ${r+1}. Referência mensal; sem dia exato ou status individual de pagamento.`,Origem:"Histórico Excel",LinhaOrigem:r+1};
     importedRows.push(obj);
    }
   }
   const manualRows=state.lancamentos.filter(x=>x.Origem!=="Histórico Excel");
   imported=importedRows.length;
   state.lancamentos=[...importedRows,...manualRows];
   // Importa a visão por banco/cartão como detalhamento separado. Ela é informativa
   // e não entra novamente nos totais gerais, pois a aba FINANÇAS já consolida as faturas.
   const cardRows=[];
   for(let r=0;r<grid.length;r++){
    const bank=String(grid[r]?.[0]||"").trim().toUpperCase();
    if(!bank||!["NUBANK","ITAU","C6"].includes(bank)||String(grid[r]?.[1]||"").trim().toUpperCase()!=="TIPO")continue;
    for(let rr=r+1;rr<grid.length;rr++){
     if(String(grid[rr]?.[1]||"").trim().toUpperCase()==="TOTAL"||String(grid[rr]?.[2]||"").trim().toUpperCase()==="TOTAL")break;
     const desc=grid[rr]?.[2];if(!desc)continue;
     for(let c=3;c<51;c++){
      const value=grid[rr]?.[c];if(typeof value!=="number"||!Number.isFinite(value)||Math.abs(value)<0.000001)continue;
      const header=grid[4]?.[c];let year,month;
      if(header instanceof Date){year=header.getFullYear();month=header.getMonth()+1}
      else if(typeof header==="number"&&XLSX?.SSF){const dt=XLSX.SSF.parse_date_code(header);year=dt.y;month=dt.m}
      else {year=2024+Math.floor((c-3)/12);month=(c-3)%12+1}
      const period=`${year}-${String(month).padStart(2,"0")}`,id=`card-${bank}-${rr+1}-${period}`;
      cardRows.push({ID:id,Banco:bank,Descrição:String(desc),Data:`${period}-01`,Periodo:period,Valor:Math.round(value*100)/100,LinhaOrigem:rr+1,Origem:"Histórico Excel"});
     }
    }
   }
   // Também substitui o detalhamento antigo, inclusive quando a planilha não tiver mais linhas.
   state.cartoes=[...state.cartoes.filter(x=>x.Origem!=="Histórico Excel"),...cardRows];
  }else if(wb.Sheets["Lançamentos"]){
   const raw=XLSX.utils.sheet_to_json(wb.Sheets["Lançamentos"],{defval:""});raw.forEach((x,i)=>{const obj={...x,ID:x.ID||uid(),Data:normalizeDate(x.Data),Valor:num(x.Valor),Origem:x.Origem||"Importado"};const ix=state.lancamentos.findIndex(y=>y.ID===obj.ID);if(ix>=0)state.lancamentos[ix]=obj;else{state.lancamentos.push(obj);imported++}});
   const billSheet=wb.Sheets["Contas a pagar"]||wb.Sheets["Contas"],recSheet=wb.Sheets["Contas a receber"]||wb.Sheets["Receitas"];
   const bills=billSheet?XLSX.utils.sheet_to_json(billSheet,{defval:""}):[];
   const recs=recSheet?XLSX.utils.sheet_to_json(recSheet,{defval:""}):[];
   state.contas=mergeById(state.contas,bills);state.receitas=mergeById(state.receitas,recs);
  }else{throw new Error("Não encontrei a aba FINANÇAS nem Lançamentos neste arquivo.")}
  state.categorias=makeCategories(state.lancamentos);persist();updateFilters();render();toast(`${imported} registros históricos sincronizados com a aba FINANÇAS.`)
 }catch(err){console.error(err);alert(err.message||"Não foi possível importar este arquivo.")}};
 reader.readAsArrayBuffer(file);
}
function mergeById(oldRows,newRows){const m=new Map(oldRows.map(x=>[x.ID,x]));newRows.forEach(x=>{const id=x.ID||uid();m.set(id,{...x,ID:id,Valor:num(x.Valor)})});return [...m.values()]}
function normalizeDate(v){
 if(!v)return today();if(v instanceof Date)return `${v.getFullYear()}-${String(v.getMonth()+1).padStart(2,"0")}-${String(v.getDate()).padStart(2,"0")}`;
 if(typeof v==="number"&&XLSX?.SSF){const d=XLSX.SSF.parse_date_code(v);return `${d.y}-${String(d.m).padStart(2,"0")}-${String(d.d).padStart(2,"0")}`}
 const s=String(v);if(/^\d{4}-\d{2}-\d{2}/.test(s))return s.slice(0,10);const m=s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/);return m?`${m[3]}-${m[2].padStart(2,"0")}-${m[1].padStart(2,"0")}`:today();
}
function openEntry(id=null){
 state.editing=id;const old=id?state.lancamentos.find(x=>x.ID===id):null,form=$("#entryForm");
 $("#modalTitle").textContent=old?"Editar lançamento":"Novo lançamento";
 form.reset();form.elements.Tipo.value=old?.Tipo||(state.view==="investimentos"?"Investimento":"Despesa");form.elements.Data.value=normalizeDate(old?.Data||today());form.elements["Descrição"].value=old?.Descrição||"";form.elements.Categoria.value=old?.Categoria||"";form.elements.Valor.value=old?.Valor??"";form.elements.Status.value=old?.Status||(form.elements.Tipo.value==="Receita"?"Recebido":"Pago");form.elements.Origem.value=old?.Origem||"Manual";form.elements.Conta.value=old?.Conta||"";form.elements["Observação"].value=old?.Observação||"";
 $("#entryType").onchange=()=>{if(!old)$("#entryStatus").value=$("#entryType").value==="Receita"?"Recebido":"Pago"};
 $("#modal").classList.remove("hidden");setTimeout(()=>form.elements["Descrição"].focus(),80);
}
function editEntry(id){openEntry(id)}
function deleteLaunch(id){if(!confirm("Excluir este lançamento?"))return;state.lancamentos=state.lancamentos.filter(x=>x.ID!==id);persist();updateLaunchTable();toast("Lançamento excluído")}
function openSchedule(kind,id=null){
 state.editing=id?`${kind}|${id}`:null;const old=id?state[kind].find(x=>x.ID===id):null,isBills=kind==="contas",dateField=isBills?"Vencimento":"Data Prevista";
 const form=$("#entryForm");$("#modalTitle").textContent=old?"Editar registro":isBills?"Nova conta a pagar":"Nova conta a receber";form.reset();
 form.elements.Tipo.value=isBills?"Despesa":"Receita";form.elements.Data.value=normalizeDate(old?.[dateField]||today());form.elements["Descrição"].value=old?.Descrição||"";form.elements.Categoria.value=old?.Categoria||"";form.elements.Valor.value=old?.Valor??"";form.elements.Status.value=old?.Status||"Pendente";form.elements.Origem.value="Manual";form.elements.Conta.value=old?.Conta||"";form.elements["Observação"].value=old?.Observação||"";
 $("#entryType").value=isBills?"Despesa":"Receita";$("#entryType").disabled=true;$("#entryStatus").innerHTML=(isBills?["Pendente","Pago","Cancelado"]:["Pendente","Recebido","Cancelado"]).map(x=>`<option>${x}</option>`).join("");$("#entryStatus").value=old?.Status||"Pendente";$("#modal").classList.remove("hidden");
}
function editSchedule(kind,id){openSchedule(kind,id)}
function settleSchedule(kind,id){
 const row=state[kind].find(x=>x.ID===id);if(!row)return;const isBills=kind==="contas";row.Status=isBills?"Pago":"Recebido";
 const ledgerId=`from-${kind}-${id}`;
 const obj={ID:ledgerId,Data:today(),Tipo:isBills?"Despesa":"Receita",Descrição:row.Descrição,Categoria:row.Categoria||"Outros",Valor:num(row.Valor),Status:row.Status,Conta:row.Conta||"",Observação:`Baixa registrada a partir de ${isBills?"contas a pagar":"contas a receber"}.`,Origem:"Baixa de conta"};
 const ix=state.lancamentos.findIndex(x=>x.ID===ledgerId);if(ix>=0)state.lancamentos[ix]=obj;else state.lancamentos.push(obj);
 persist();renderScheduleTableCurrent(kind);toast(isBills?"Conta marcada como paga":"Recebimento confirmado");
}
function renderScheduleTableCurrent(kind){updateScheduleTable(kind,kind==="contas"?"Vencimento":"Data Prevista")}
function deleteSchedule(kind,id){if(!confirm("Excluir este registro?"))return;state[kind]=state[kind].filter(x=>x.ID!==id);persist();renderScheduleTableCurrent(kind);toast("Registro excluído")}
function removeCategory(id){if(!confirm("Excluir esta categoria? Lançamentos existentes não serão alterados."))return;state.categorias=state.categorias.filter(x=>x.ID!==id);persist();renderCategories()}
function closeModal(){ $("#modal").classList.add("hidden");$("#entryType").disabled=false;$("#entryStatus").innerHTML=["Pago","Recebido","Pendente","Histórico","Cancelado"].map(x=>`<option>${x}</option>`).join("");state.editing=null}
$("#entryForm").addEventListener("submit",e=>{
 e.preventDefault();const f=e.currentTarget,fd=new FormData(f),o=Object.fromEntries(fd.entries());o.Data=normalizeDate(o.Data);o.Valor=num(o.Valor);
 if(state.editing&&String(state.editing).includes("|")){
  const [kind,id]=String(state.editing).split("|"),ix=state[kind].findIndex(x=>x.ID===id),field=kind==="contas"?"Vencimento":"Data Prevista";const obj={...state[kind][ix],Descrição:o["Descrição"],Categoria:o.Categoria,Valor:o.Valor,[field]:o.Data,Status:o.Status,Conta:o.Conta||"",Observação:o["Observação"]};state[kind][ix]=obj;
 }else if(state.view==="contas"||state.view==="receitas"||String(state.editing||"").startsWith("contas|")||String(state.editing||"").startsWith("receitas|")){
  const kind=String(state.editing||"").split("|")[0]||(state.view==="contas"?"contas":"receitas"),field=kind==="contas"?"Vencimento":"Data Prevista",id=String(state.editing||"").split("|")[1]||uid();const obj={ID:id,Descrição:o["Descrição"],Categoria:o.Categoria,Valor:o.Valor,[field]:o.Data,Status:o.Status,Conta:o.Conta||"",Observação:o["Observação"]};const ix=state[kind].findIndex(x=>x.ID===id);if(ix>=0)state[kind][ix]=obj;else state[kind].push(obj);
 }else{
  const id=state.editing||uid(),obj={...o,ID:id,Origem:o.Origem||"Manual"};const ix=state.lancamentos.findIndex(x=>x.ID===id);if(ix>=0)state.lancamentos[ix]=obj;else state.lancamentos.push(obj);
 }
 closeModal();persist();render();toast("Registro salvo");
});
$("#closeModal").onclick=closeModal;$("#cancelModal").onclick=closeModal;$("#modal").addEventListener("click",e=>{if(e.target.id==="modal")closeModal()});
$("#newEntryBtn").onclick=()=>openEntry();$("#importBtn").onclick=()=>$("#excelInput").click();$("#excelInput").onchange=e=>{if(e.target.files[0])importFile(e.target.files[0]);e.target.value=""};
$("#yearFilter").onchange=e=>{state.year=e.target.value;render()};$("#monthFilter").onchange=e=>{state.month=e.target.value;render()};
document.querySelectorAll(".nav").forEach(b=>b.onclick=()=>setView(b.dataset.view));
$("#mobileMenu").onclick=()=>$("#sidebar").classList.toggle("open");
document.addEventListener("keydown",e=>{if(e.key==="Escape")closeModal()});
load();updateFilters();setView("dashboard");
