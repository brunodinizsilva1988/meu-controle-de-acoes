import { PublicClientApplication } from "@azure/msal-browser";
import { getDocument, GlobalWorkerOptions } from "pdfjs-dist";
import pdfWorkerUrl from "pdfjs-dist/build/pdf.worker.mjs?url";

"use strict";
GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

const STORE_KEY = "meu-controle-acoes-v1";
const DEFAULT_SECTORS = {};
const COLORS = ["#15916d","#397fb0","#d1a04b","#7c6bb0","#d36d72","#48a5a0","#8c9aaa","#c58b5a"];
const $ = id => document.getElementById(id);
let localCachePending=false,activeCacheKey=null;
let pendingRemoteState=null,pendingRemoteMeta=null;
let state = loadState();
let editingId = null;
let stagedImport = [];
let toastTimer = null;
const MONTHS = ["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"];
const DEFAULT_DIVIDEND_CALENDAR = {};
function emptyState(){return {transactions:[],sectors:{},snapshots:{},dividendCalendar:{},schemaVersion:2};}
function normaliseState(obj){
 const value={...emptyState(),...(obj||{})};
 value.transactions=Array.isArray(value.transactions)?value.transactions:[];
 value.sectors={...(value.sectors||{})};
 value.snapshots=value.snapshots||{};
 value.dividendCalendar={...(value.dividendCalendar||{})};
 for(const ticker of [...Object.keys(value.sectors),...value.transactions.map(x=>x.ticker)]){
  if(!Array.isArray(value.dividendCalendar[ticker]))value.dividendCalendar[ticker]=[];
 }
 value.schemaVersion=2;
 return value;
}
let cacheLoadedState=null;
function loadState(){return emptyState();}
function loadAccountPendingCache(account){
 const accountKey=account?.homeAccountId||account?.localAccountId||account?.username||"unknown";
 activeCacheKey=`${STORE_KEY}:${accountKey}`;
 localCachePending=false;
 try{
  const raw=localStorage.getItem(activeCacheKey);
  if(raw){const cached=JSON.parse(raw);if(cached&&Array.isArray(cached.transactions)){state=normaliseState(cached);localCachePending=true;return;}}
 }catch(e){console.warn("Não foi possível recuperar alterações locais pendentes",e);}
 state=emptyState();
}
function persistLocalOnly(pending=localCachePending){
 localCachePending=!!pending;
 if(!activeCacheKey)return;
 try{
  if(localCachePending)localStorage.setItem(activeCacheKey,JSON.stringify(state));
  else localStorage.removeItem(activeCacheKey);
 }catch(e){console.warn("Cache local de recuperação indisponível",e);}
}
function persist(){
 if(cloudReady&&!isLoadingRemote&&!conflictDetected){persistLocalOnly(true);scheduleCloudSave();}
 else{persistLocalOnly(localCachePending);if(!cloudReady)setSaveStatus("Não conectado ao OneDrive · alterações não sincronizadas",true);}
}
function uid(){return "op-"+Date.now().toString(36)+"-"+Math.random().toString(36).slice(2,8);}
function todayISO(){const d=new Date();return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;}
function fmtMoney(n){return Number(n||0).toLocaleString("pt-BR",{style:"currency",currency:"BRL"});}
function fmtQty(n){return Number(n||0).toLocaleString("pt-BR",{maximumFractionDigits:0});}
function fmtPrice(n){return Number(n||0).toLocaleString("pt-BR",{style:"currency",currency:"BRL",minimumFractionDigits:2,maximumFractionDigits:6});}
function fmtAverage(n){return Number(n||0).toLocaleString("pt-BR",{style:"currency",currency:"BRL",minimumFractionDigits:2,maximumFractionDigits:2});}
function parseBR(v){let s=String(v??"").trim().replace(/\s/g,"");if(!s)return NaN;if(s.includes(","))s=s.replace(/\./g,"").replace(",",".");return Number(s);}
function esc(s){return String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function showToast(msg){const el=$("toast");el.textContent=msg;el.classList.add("show");clearTimeout(toastTimer);toastTimer=setTimeout(()=>el.classList.remove("show"),3200);}
function txCost(t){if(t.side==="buy")return Number.isFinite(Number(t.totalCost))?Number(t.totalCost):t.quantity*t.unitPrice+(t.fees||0);return t.quantity*t.unitPrice;}
function sortTx(a,b){return a.date.localeCompare(b.date)||(a.id||"").localeCompare(b.id||"");}
function ensureCalendarTicker(ticker){if(!state.dividendCalendar)state.dividendCalendar={...DEFAULT_DIVIDEND_CALENDAR};if(!Array.isArray(state.dividendCalendar[ticker]))state.dividendCalendar[ticker]=[];}
function allTickers(){return [...new Set([...Object.keys(state.sectors),...Object.keys(state.dividendCalendar||{}),...state.transactions.map(t=>t.ticker)])].sort();}
function yearsAvailable(){const ys=new Set(state.transactions.map(t=>Number(t.date.slice(0,4))));const y=new Date().getFullYear();ys.add(y);return [...ys].sort((a,b)=>a-b);}
function cutoffForYear(year){return year<new Date().getFullYear()?`${year}-12-31`:todayISO();}
function calcPositions(cutoff=todayISO()){
 const map={};
 const txs=state.transactions.filter(t=>t.date<=cutoff).slice().sort(sortTx);
 for(const t of txs){
  if(!map[t.ticker])map[t.ticker]={ticker:t.ticker,quantity:0,cost:0,buys:0,sells:0,buyCost:0,sellGross:0,sellFees:0};
  const p=map[t.ticker];const q=Number(t.quantity)||0;
  if(t.side==="sell"){
   if(p.quantity<=0)continue;
   const sold=Math.min(q,p.quantity);
   const avg=p.cost/p.quantity;
   p.quantity-=sold;p.cost-=avg*sold;p.sells+=sold;p.sellGross+=sold*t.unitPrice;p.sellFees+=(t.fees||0);
   if(p.quantity<1e-8){p.quantity=0;p.cost=0;}
  }else{
   const c=txCost(t);p.quantity+=q;p.cost+=c;p.buys+=q;p.buyCost+=c;
  }
 }
 return Object.values(map).filter(p=>p.quantity>0.000001).map(p=>({...p,avg:p.cost/p.quantity,sector:state.sectors[p.ticker]||"Outros"})).sort((a,b)=>b.quantity-a.quantity);
}
function validateSale(date,ticker,q,excludeId=null){
 let qty=0,cost=0;
 for(const t of state.transactions.filter(x=>x.id!==excludeId&&x.ticker===ticker&&x.date<=date).slice().sort(sortTx)){
  if(t.side==="sell"){const sell=Math.min(t.quantity,qty);if(qty>0){cost-=cost/qty*sell;qty-=sell;}if(qty<1e-8){qty=0;cost=0;}}
  else{qty+=t.quantity;cost+=txCost(t);}
 }
 return {qty,cost};
}
function setView(name){
 document.querySelectorAll(".navtab").forEach(b=>b.classList.toggle("active",b.dataset.view===name));
 document.querySelectorAll(".view").forEach(s=>s.classList.toggle("active",s.id==="view-"+name));
 if(name==="transactions")renderHistory();
 if(name==="reports")renderReport();
 if(name==="calendar")renderCalendar();
 window.scrollTo({top:0,behavior:"smooth"});
}
document.querySelectorAll(".navtab").forEach(b=>b.addEventListener("click",()=>setView(b.dataset.view)));
$("quickBuy").addEventListener("click",()=>{setView("transactions");$("tradeSide").value="buy";$("ticker").focus();});
function renderKpis(){
 const p=calcPositions();const shares=p.reduce((s,x)=>s+x.quantity,0);const cost=p.reduce((s,x)=>s+x.cost,0);const tickerCount=p.length;
 const year=new Date().getFullYear(),yearBuys=state.transactions.filter(t=>t.side==="buy"&&t.date.startsWith(String(year))).reduce((s,t)=>s+t.quantity,0);
 const cards=[
  ["Ações em carteira",fmtQty(shares),"Quantidade total acumulada","stack","#15916d","#e8f6f0"],
  ["Empresas na carteira",fmtQty(tickerCount),"Tickers com posição positiva","layers","#397fb0","#edf5fb"],
  ["Custo de aquisição",fmtMoney(cost),"Custo histórico, não cotação atual","wallet","#c18c3f","#fff7e8"],
  ["Compras no ano",fmtQty(yearBuys),"Ações compradas em "+year,"plus","#7c6bb0","#f2effa"]
 ];
 $("kpis").innerHTML=cards.map(([label,value,note,ic,color,pale])=>`<div class="kpi" style="--kpi-color:${color};--kpi-pale:${pale}"><div class="kpi-top"><span class="kpi-label">${label}</span><span class="kpi-icon">${icon(ic,color)}</span></div><div class="kpi-value">${value}</div><div class="kpi-note">${note}</div></div>`).join("");
}
function icon(name,color="currentColor"){
 const p={
  stack:'<path d="m12 3 9 5-9 5-9-5 9-5Z"/><path d="m3 12 9 5 9-5M3 16l9 5 9-5"/>',
  layers:'<path d="m12 3 9 5-9 5-9-5 9-5Z"/><path d="m3 12 9 5 9-5"/>',
  wallet:'<rect x="3" y="5" width="18" height="15" rx="2"/><path d="M3 8h18M16 14h2"/>',
  plus:'<path d="M12 5v14M5 12h14"/>',
  chart:'<path d="M4 19V5M4 19h17"/><path d="m7 14 4-4 3 3 6-7"/>',
  file:'<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h5"/>',
  shield:'<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10Z"/><path d="m9 12 2 2 4-4"/>',
  search:'<circle cx="10.8" cy="10.8" r="6.8"/><path d="m16 16 5 5"/>',
  calendar:'<rect x="3" y="4" width="18" height="17" rx="2"/><path d="M16 2v4M8 2v4M3 9h18"/>'
 };
 return `<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="${color}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">${p[name]||p.chart}</svg>`;
}
function renderEvolution(){
 const years=yearsAvailable();const points=years.map(y=>({year:y,q:calcPositions(cutoffForYear(y)).reduce((s,p)=>s+p.quantity,0)}));
 if(!points.length){$("evolutionChart").innerHTML='<div class="empty">Sem operações registradas.</div>';return;}
 const W=620,H=220,L=43,R=18,T=18,B=38,iw=W-L-R,ih=H-T-B,max=Math.max(10,...points.map(p=>p.q))*1.13;
 const coords=points.map((p,i)=>({x:L+(points.length===1?iw/2:i*iw/(points.length-1)),y:T+ih-(p.q/max)*ih,...p}));
 let grid="";for(let i=0;i<=4;i++){const y=T+ih-i*ih/4;const val=Math.round(max*i/4);grid+=`<line x1="${L}" y1="${y}" x2="${W-R}" y2="${y}" stroke="#edf1f4" stroke-dasharray="3 5"/><text x="${L-9}" y="${y+3}" fill="#91a0ad" font-size="9" text-anchor="end">${fmtQty(val)}</text>`;}
 const line=coords.map((p,i)=>(i?"L":"M")+p.x+" "+p.y).join(" ");
 const area=`${line} L ${coords[coords.length-1].x} ${T+ih} L ${coords[0].x} ${T+ih} Z`;
 $("evolutionChart").innerHTML=`<svg class="chartsvg" viewBox="0 0 ${W} ${H}" role="img" aria-label="Evolução da quantidade de ações"><defs><linearGradient id="areaFill" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stop-color="#16936f" stop-opacity=".22"/><stop offset="100%" stop-color="#16936f" stop-opacity=".015"/></linearGradient></defs>${grid}<path d="${area}" fill="url(#areaFill)"/><path d="${line}" fill="none" stroke="#15916d" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/>${coords.map(p=>`<circle cx="${p.x}" cy="${p.y}" r="4.5" fill="#fff" stroke="#15916d" stroke-width="2.5"/><text x="${p.x}" y="${p.y-12}" text-anchor="middle" font-size="10" font-weight="700" fill="#24475f">${fmtQty(p.q)}</text><text x="${p.x}" y="${H-12}" text-anchor="middle" font-size="10" fill="#8293a2">${p.year}</text>`).join("")}</svg>`;
}
function donutHTML(items,label){
 const total=items.reduce((s,x)=>s+x.value,0);
 if(!total)return '<div class="empty">Sem dados para exibir.</div>';
 const cx=100,cy=100,R=94,r=50;
 const point=(rad,a)=>({x:cx+rad*Math.cos(a),y:cy+rad*Math.sin(a)});
 let angle=-Math.PI/2,parts=[];
 items.forEach((item,i)=>{
  const sweep=item.value/total*Math.PI*2,end=angle+sweep,large=sweep>Math.PI?1:0;
  const p1=point(R,angle),p2=point(R,end),q2=point(r,end),q1=point(r,angle);
  const d=`M ${p1.x.toFixed(2)} ${p1.y.toFixed(2)} A ${R} ${R} 0 ${large} 1 ${p2.x.toFixed(2)} ${p2.y.toFixed(2)} L ${q2.x.toFixed(2)} ${q2.y.toFixed(2)} A ${r} ${r} 0 ${large} 0 ${q1.x.toFixed(2)} ${q1.y.toFixed(2)} Z`;
  const mid=angle+sweep/2,lp=point((R+r)/2,mid),pct=Math.round(item.value/total*100);
  const name=String(item.label).length>9?String(item.label).slice(0,8):item.label;
  const font=item.label.length>6?7:8;
  parts.push(`<path d="${d}" fill="${COLORS[i%COLORS.length]}" stroke="#fff" stroke-width="1.7"><title>${esc(item.label)}: ${fmtQty(item.value)} · ${pct}%</title></path><text class="donut-label" x="${lp.x.toFixed(2)}" y="${(lp.y-1).toFixed(2)}" text-anchor="middle"><tspan x="${lp.x.toFixed(2)}" font-size="${font}">${esc(name)}</tspan><tspan x="${lp.x.toFixed(2)}" dy="9">${pct}%</tspan></text>`);
  angle=end;
 });
 return `<div class="donut-area"><svg class="donut" viewBox="0 0 200 200" role="img" aria-label="${esc(label)}: ${fmtQty(total)}"><circle cx="100" cy="100" r="96" fill="#f7fafb"/>${parts.join("")}<circle cx="100" cy="100" r="48" fill="#fff" stroke="#edf2f5"/><text x="100" y="96" text-anchor="middle" font-size="22" font-weight="800" fill="#102a43">${fmtQty(total)}</text><text x="100" y="111" text-anchor="middle" font-size="8" font-weight="800" letter-spacing="1" fill="#8798a6">${esc(label.toUpperCase())}</text></svg></div>`;
}
function renderBars(){
 const p=calcPositions().sort((a,b)=>b.quantity-a.quantity);if(!p.length){$("tickerBars").innerHTML='<div class="empty">Sem posição registrada.</div>';return;}
 const max=Math.max(...p.map(x=>x.quantity));
 $("tickerBars").innerHTML=`<div class="barlist">${p.map(x=>`<div class="barline"><span class="barname">${esc(x.ticker)}</span><div class="bartrack"><div class="barfill" style="width:${x.quantity/max*100}%"></div></div><span class="barvalue">${fmtQty(x.quantity)}</span></div>`).join("")}</div>`;
}
function renderPortfolio(){
 const p=calcPositions(),total=p.reduce((s,x)=>s+x.quantity,0),cost=p.reduce((s,x)=>s+x.cost,0);
 $("portfolioBody").innerHTML=p.length?p.map(x=>`<tr><td><span class="ticker-chip"><span class="ticker-dot"></span>${esc(x.ticker)}</span></td><td><select class="sector-select" data-sector="${esc(x.ticker)}"><option ${x.sector==="Bancos"?"selected":""}>Bancos</option><option ${x.sector==="Seguros"?"selected":""}>Seguros</option><option ${x.sector==="Energia"?"selected":""}>Energia</option><option ${x.sector==="Outros"?"selected":""}>Outros</option></select></td><td class="num"><strong>${fmtQty(x.quantity)}</strong></td><td class="num">${fmtAverage(x.avg)}</td><td class="num">${fmtMoney(x.cost)}</td><td class="num pct">${(x.quantity/total*100).toLocaleString("pt-BR",{maximumFractionDigits:0})}%</td></tr>`).join(""):'<tr><td colspan="6" class="empty">Nenhuma ação em carteira.</td></tr>';
 $("portfolioFoot").innerHTML=p.length?`<tr><td colspan="2"><strong>Total</strong></td><td class="num"><strong>${fmtQty(total)}</strong></td><td class="num">—</td><td class="num"><strong>${fmtMoney(cost)}</strong></td><td class="num"><strong>100%</strong></td></tr>`:"";
 document.querySelectorAll("[data-sector]").forEach(sel=>sel.addEventListener("change",()=>{state.sectors[sel.dataset.sector]=sel.value;persist();renderDashboardCharts();}));
}
function renderDashboardCharts(){
 const p=calcPositions();
 $("tickerDonut").innerHTML=donutHTML(p.map(x=>({label:x.ticker,value:x.quantity})),"ações");
 const sums={};p.forEach(x=>sums[x.sector]=(sums[x.sector]||0)+x.quantity);
 const order=["Seguros","Bancos","Energia","Outros"];
 $("sectorDonut").innerHTML=donutHTML(order.filter(k=>sums[k]).map(k=>({label:k,value:sums[k]})),"ações");
 renderBars();renderEvolution();
}
function renderDashboard(){renderKpis();renderDashboardCharts();renderPortfolio();}
function refreshTickerList(){
 $("tickerList").innerHTML=allTickers().map(t=>`<option value="${esc(t)}"></option>`).join("");
}
function updatePreview(){
 const q=Number($("quantity").value),price=parseBR($("unitPrice").value),fees=parseBR($("fees").value||"0"),side=$("tradeSide").value;
 if(Number.isInteger(q)&&q>0&&Number.isFinite(price)&&price>0&&Number.isFinite(fees)&&fees>=0){
  const gross=q*price;const total=side==="buy"?gross+fees:gross-fees;
  $("calcPreview").innerHTML=side==="buy"?`Custo estimado da compra: <strong>${fmtMoney(total)}</strong> · custo efetivo por ação: <strong>${fmtPrice(total/q)}</strong>`:`Valor líquido estimado da venda: <strong>${fmtMoney(total)}</strong> · preço médio de aquisição não é recalculado pela cotação da venda.`;
 }else $("calcPreview").textContent="Preencha quantidade e preço para visualizar o custo total da operação.";
}
["quantity","unitPrice","fees","tradeSide"].forEach(id=>$(id).addEventListener("input",updatePreview));
$("tradeSide").addEventListener("change",updatePreview);
function resetTradeForm(){
 editingId=null;$("tradeForm").reset();$("tradeDate").value=todayISO();$("tradeDate").max=todayISO();$("fees").value="0";$("formTitle").textContent="Novo lançamento manual";$("saveTrade").textContent="Salvar operação";$("cancelEdit").hidden=true;updatePreview();
}
$("cancelEdit").addEventListener("click",resetTradeForm);
$("tradeForm").addEventListener("submit",e=>{
 e.preventDefault();
 const date=$("tradeDate").value,side=$("tradeSide").value,ticker=$("ticker").value.trim().toUpperCase(),quantity=Number($("quantity").value),unitPrice=parseBR($("unitPrice").value),fees=parseBR($("fees").value||"0");
 if(!date||date>todayISO()||!ticker||!Number.isInteger(quantity)||quantity<=0||!Number.isFinite(unitPrice)||unitPrice<=0||!Number.isFinite(fees)||fees<0){showToast("Confira a data (não pode ser futura), ticker, quantidade, preço e taxas.");return;}
 if(state.snapshots?.[date.slice(0,4)]){showToast("Esse exercício está fechado. Reabra o ano no relatório IRPF antes de alterar operações.");return;}
 if(side==="sell"){
  const available=validateSale(date,ticker,quantity,editingId);
  if(available.qty+1e-8<quantity){showToast(`Venda não registrada: você tinha ${fmtQty(available.qty)} ação(ões) de ${ticker} nessa data.`);return;}
 }
 const obj={id:editingId||uid(),date,ticker,side,quantity,unitPrice,fees,source:"Lançamento manual"};
 if(editingId){const index=state.transactions.findIndex(t=>t.id===editingId);if(index>=0)state.transactions[index]=obj;}
 else state.transactions.push(obj);
 state.transactions.sort(sortTx);if(!state.sectors[ticker])state.sectors[ticker]="Outros";ensureCalendarTicker(ticker);
 persist();resetTradeForm();renderAll();showToast(editingId?"Operação atualizada.":"Operação registrada com sucesso.");
});
function renderHistory(){
 const years=[...new Set(state.transactions.map(t=>t.date.slice(0,4)))].sort().reverse();
 const oldYear=$("filterYear").value,oldTicker=$("filterTicker").value;
 $("filterYear").innerHTML='<option value="all">Todos os anos</option>'+years.map(y=>`<option value="${y}">${y}</option>`).join("");
 $("filterTicker").innerHTML='<option value="all">Todos os ativos</option>'+allTickers().map(t=>`<option value="${esc(t)}">${esc(t)}</option>`).join("");
 if(years.includes(oldYear))$("filterYear").value=oldYear;if(allTickers().includes(oldTicker))$("filterTicker").value=oldTicker;
 const y=$("filterYear").value,tick=$("filterTicker").value;
 const rows=state.transactions.filter(x=>(y==="all"||x.date.startsWith(y))&&(tick==="all"||x.ticker===tick)).slice().sort((a,b)=>sortTx(b,a));
 $("historyBody").innerHTML=rows.length?rows.map(t=>{
  const buy=t.side==="buy",amount=buy?txCost(t):t.quantity*t.unitPrice;
  return `<tr><td>${new Date(t.date+"T12:00:00").toLocaleDateString("pt-BR")}</td><td><span class="ticker-chip">${esc(t.ticker)}</span></td><td><span class="pill ${buy?"buy":"sell"}">${buy?"Compra":"Venda"}</span></td><td class="num">${fmtQty(t.quantity)}</td><td class="num">${fmtPrice(t.unitPrice)}</td><td class="num">${fmtMoney(t.fees||0)}</td><td class="num"><strong>${fmtMoney(amount)}</strong></td><td>${esc(t.source||"Manual")}</td><td>${state.snapshots?.[t.date.slice(0,4)]?'<span style="color:#8b9aa7;font-size:10px">Ano fechado</span>':`<button class="btn btn-small" data-edit="${esc(t.id)}">Editar</button> <button class="btn btn-small btn-danger" data-delete="${esc(t.id)}">Excluir</button>`}</td></tr>`;
 }).join(""):'<tr><td colspan="9" class="empty">Nenhuma operação encontrada.</td></tr>';
 document.querySelectorAll("[data-edit]").forEach(b=>b.addEventListener("click",()=>editTrade(b.dataset.edit)));
 document.querySelectorAll("[data-delete]").forEach(b=>b.addEventListener("click",()=>deleteTrade(b.dataset.delete)));
}
$("filterYear").addEventListener("change",renderHistory);$("filterTicker").addEventListener("change",renderHistory);
function deleteTrade(id){
 const t=state.transactions.find(x=>x.id===id);if(!t)return;
 if(state.snapshots?.[t.date.slice(0,4)]){showToast("Reabra o exercício no IRPF antes de excluir uma operação.");return;}
 if(!confirm(`Excluir o lançamento de ${t.ticker} em ${new Date(t.date+"T12:00:00").toLocaleDateString("pt-BR")}? O preço médio e os relatórios serão recalculados.`))return;
 state.transactions=state.transactions.filter(x=>x.id!==id);persist();renderAll();showToast("Lançamento excluído e carteira recalculada.");
}
function editTrade(id){
 const t=state.transactions.find(x=>x.id===id);if(!t)return;
 if(state.snapshots?.[t.date.slice(0,4)]){showToast("Esse exercício está fechado. Reabra o ano no relatório IRPF antes de editar.");return;}
 editingId=id;$("tradeDate").value=t.date;$("tradeSide").value=t.side;$("ticker").value=t.ticker;$("quantity").value=t.quantity;$("unitPrice").value=String(t.unitPrice).replace(".",",");$("fees").value=String(t.fees||0).replace(".",",");
 $("formTitle").textContent="Editar operação";$("saveTrade").textContent="Salvar alterações";$("cancelEdit").hidden=false;updatePreview();$("tradeForm").scrollIntoView({behavior:"smooth",block:"center"});
}
function reportForYear(year){
 const cut=cutoffForYear(year);const positions=calcPositions(cut);
 const buys={},sells={};
 for(const t of state.transactions.filter(x=>x.date.startsWith(String(year)))){
  if(t.side==="buy")buys[t.ticker]=(buys[t.ticker]||0)+t.quantity;
  else sells[t.ticker]=(sells[t.ticker]||0)+t.quantity;
 }
 return {cut,positions:positions.map(p=>({...p,annualBuys:buys[p.ticker]||0,annualSells:sells[p.ticker]||0})),buyQty:Object.values(buys).reduce((s,n)=>s+n,0),sellQty:Object.values(sells).reduce((s,n)=>s+n,0)};
}
function renderReport(){
 const ys=yearsAvailable().sort((a,b)=>b-a),prior=Number($("reportYear").value);
 $("reportYear").innerHTML=ys.map(y=>`<option value="${y}">${y}</option>`).join("");
 if(ys.includes(prior))$("reportYear").value=String(prior);else $("reportYear").value=String(ys[0]||new Date().getFullYear());
 const year=Number($("reportYear").value),frozen=state.snapshots?.[String(year)],r=frozen||reportForYear(year),shares=r.positions.reduce((s,p)=>s+p.quantity,0),cost=r.positions.reduce((s,p)=>s+p.cost,0);
 const provisional=year===new Date().getFullYear();
 $("reportTitle").textContent=provisional?`Posição provisória em ${new Date(r.cut+"T12:00:00").toLocaleDateString("pt-BR")}`:`Posição em 31/12/${year}`;
 $("reportSubtitle").textContent=`Ano-base ${year} · preço médio acumulado desde a primeira compra registrada.`;
 $("reportStatus").textContent=frozen?"Exercício fechado":(provisional?"Ano em andamento":"Histórico calculado");
 $("closeYearBtn").disabled=!frozen&&year>=new Date().getFullYear();
 $("closeYearBtn").textContent=frozen?"Reabrir exercício":(year>=new Date().getFullYear()?"Disponível após 31/12":"Fechar exercício");
 $("reportKpis").innerHTML=[["Quantidade em carteira",fmtQty(shares)+" ações"],["Custo de aquisição",fmtMoney(cost)],["Compras / vendas no ano",fmtQty(r.buyQty)+" / "+fmtQty(r.sellQty)]].map(x=>`<div class="report-kpi"><span>${x[0]}</span><strong>${x[1]}</strong></div>`).join("");
 $("reportBody").innerHTML=r.positions.length?r.positions.map(p=>`<tr><td><span class="ticker-chip"><span class="ticker-dot"></span>${esc(p.ticker)}</span></td><td class="num"><strong>${fmtQty(p.quantity)}</strong></td><td class="num">${fmtAverage(p.avg)}</td><td class="num">${fmtMoney(p.cost)}</td><td class="num">${fmtQty(p.annualBuys)}</td><td class="num">${fmtQty(p.annualSells)}</td></tr>`).join(""):'<tr><td colspan="6" class="empty">Não há posição em carteira na data selecionada.</td></tr>';
 $("reportFoot").innerHTML=r.positions.length?`<tr><td><strong>Total</strong></td><td class="num"><strong>${fmtQty(shares)}</strong></td><td class="num">—</td><td class="num"><strong>${fmtMoney(cost)}</strong></td><td class="num"><strong>${fmtQty(r.buyQty)}</strong></td><td class="num"><strong>${fmtQty(r.sellQty)}</strong></td></tr>`:"";
 $("reportNote").textContent=frozen?`Fotografia preservada em ${new Date(frozen.closedAt).toLocaleDateString("pt-BR")}. As operações desse ano estão protegidas contra alterações até que você reabra o exercício.`:(provisional?`Relatório provisório: considera as operações registradas até ${new Date(r.cut+"T12:00:00").toLocaleDateString("pt-BR")}. Após 31/12/${year}, o relatório passará a representar a posição de encerramento do ano.`:`Relatório calculado com todas as operações registradas até 31/12/${year}. Feche o exercício para preservar uma fotografia histórica e proteger os lançamentos daquele ano.`);
}
$("closeYearBtn").addEventListener("click",()=>{
 const year=String($("reportYear").value);
 if(state.snapshots?.[year]){
  if(!confirm(`Reabrir o exercício ${year}? O relatório voltará a ser calculado pelos lançamentos e poderá ser alterado.`))return;
  delete state.snapshots[year];persist();renderAll();showToast(`Exercício ${year} reaberto.`);return;
 }
 if(Number(year)>=new Date().getFullYear())return;
 const r=reportForYear(Number(year));
 state.snapshots=state.snapshots||{};
 state.snapshots[year]={...r,closedAt:new Date().toISOString()};
 persist();renderReport();renderHistory();showToast(`Exercício ${year} fechado e preservado.`);
});
$("reportYear").addEventListener("change",renderReport);
function csvNumber(value,decimals=2){return Number(value||0).toLocaleString("pt-BR",{useGrouping:false,minimumFractionDigits:decimals,maximumFractionDigits:decimals});}
function csvCell(v){return '"'+String(v??"").replace(/"/g,'""')+'"';}
function reportRowsForExport(){
 const y=Number($("reportYear").value),r=state.snapshots?.[String(y)]||reportForYear(y);
 return {year:y,rows:[["Ano-base","Ativo","Quantidade em carteira","Preço médio acumulado (R$)","Custo de aquisição (R$)","Compras no ano","Vendas no ano"],...r.positions.map(p=>[y,p.ticker,String(p.quantity),csvNumber(p.avg),csvNumber(p.cost),String(p.annualBuys),String(p.annualSells)])]};
}
$("exportReport").addEventListener("click",()=>{
 const {year,rows}=reportRowsForExport();
 const content="\uFEFF"+rows.map(row=>row.map(csvCell).join(";")).join("\r\n");
 downloadFile(`relatorio_irpf_acoes_${year}_ptBR.csv`,content,"text/csv;charset=utf-8");
});
function xmlEsc(s){return String(s??"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;").replace(/'/g,"&apos;");}
function colName(n){let s="";while(n){let r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=Math.floor((n-1)/26);}return s;}
function crc32(bytes){let crc=-1;for(let i=0;i<bytes.length;i++){crc^=bytes[i];for(let j=0;j<8;j++)crc=(crc>>>1)^((crc&1)?0xEDB88320:0);}return (crc^(-1))>>>0;}
function makeZipStored(files){
 const enc=new TextEncoder(),local=[],central=[];let offset=0;
 const u16=(n)=>[n&255,(n>>>8)&255],u32=(n)=>[n&255,(n>>>8)&255,(n>>>16)&255,(n>>>24)&255];
 for(const [name,content] of Object.entries(files)){
  const nameB=enc.encode(name),data=enc.encode(content),crc=crc32(data);
  const localHeader=[...u32(0x04034b50),...u16(20),...u16(0),...u16(0),...u16(0),...u16(0),...u32(crc),...u32(data.length),...u32(data.length),...u16(nameB.length),...u16(0)];
  local.push(new Uint8Array([...localHeader,...nameB]),data);
  const centralHeader=[...u32(0x02014b50),...u16(20),...u16(20),...u16(0),...u16(0),...u16(0),...u16(0),...u32(crc),...u32(data.length),...u32(data.length),...u16(nameB.length),...u16(0),...u16(0),...u16(0),...u16(0),...u32(0),...u32(offset)];
  central.push(new Uint8Array([...centralHeader,...nameB]));
  offset+=localHeader.length+nameB.length+data.length;
 }
 const centralSize=central.reduce((s,x)=>s+x.length,0),centralOffset=offset;
 const end=new Uint8Array([...u32(0x06054b50),...u16(0),...u16(0),...u16(central.length),...u16(central.length),...u32(centralSize),...u32(centralOffset),...u16(0)]);
 const chunks=[...local,...central,end],size=chunks.reduce((s,x)=>s+x.length,0),out=new Uint8Array(size);let p=0;for(const c of chunks){out.set(c,p);p+=c.length;}return out;
}
function exportReportXlsx(){
 const y=Number($("reportYear").value),r=state.snapshots?.[String(y)]||reportForYear(y);
 const rows=[["Ano-base","Ativo","Quantidade em carteira","Preço médio acumulado (R$)","Custo de aquisição (R$)","Compras no ano","Vendas no ano"],...r.positions.map(p=>[y,p.ticker,p.quantity,p.avg,p.cost,p.annualBuys,p.annualSells])];
 const moneyCols=new Set([3,4]);
 const sheetRows=rows.map((row,ri)=>`<row r="${ri+1}">${row.map((v,ci)=>{
  const ref=`${colName(ci+1)}${ri+1}`;
  if(ri===0)return `<c r="${ref}" t="inlineStr" s="1"><is><t>${xmlEsc(v)}</t></is></c>`;
  if(typeof v==="number")return `<c r="${ref}"${moneyCols.has(ci)?' s="2"':''}><v>${Number(v).toFixed(moneyCols.has(ci)?6:0)}</v></c>`;
  return `<c r="${ref}" t="inlineStr"><is><t>${xmlEsc(v)}</t></is></c>`;
 }).join("")}</row>`).join("");
 const widths=[12,14,23,27,24,16,16];
 const cols=`<cols>${widths.map((w,i)=>`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join("")}</cols>`;
 const sheet=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1:G${rows.length}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>${cols}<sheetFormatPr defaultRowHeight="19"/><sheetData>${sheetRows}</sheetData><autoFilter ref="A1:G${rows.length}"/></worksheet>`;
 const files={
  "[Content_Types].xml":`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`,
  "_rels/.rels":`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  "xl/workbook.xml":`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Relatório IRPF" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  "xl/_rels/workbook.xml.rels":`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
  "xl/styles.xml":`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;R$&quot; #,##0.00"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Aptos"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="10"/><name val="Aptos"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF163B58"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`,
  "xl/worksheets/sheet1.xml":sheet
 };
 const bytes=makeZipStored(files);downloadBlob(`relatorio_irpf_acoes_${y}.xlsx`,new Blob([bytes],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));
}
$("exportExcel").addEventListener("click",exportReportXlsx);
function downloadBlob(name,blob){
 try{const url=URL.createObjectURL(blob),a=document.createElement("a");a.href=url;a.download=name;a.style.display="none";document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);showToast(`Download solicitado: ${name}. Confira a pasta Downloads.`);}catch(e){showToast("O navegador bloqueou o download. Tente novamente.");}
}
function downloadFile(name,content,type){
 try{
  const blob=new Blob([content],{type});const url=URL.createObjectURL(blob);const a=document.createElement("a");
  a.href=url;a.download=name;a.style.display="none";document.body.appendChild(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),60000);
  showToast(`Download solicitado: ${name}. Confira a pasta Downloads (Ctrl+J no Chrome).`);
 }catch(e){showToast("O navegador bloqueou o download. Tente novamente ou use outro navegador.");}
}
let activeBackupUrl=null;
function createBackup(){
 // Build a complete, self-contained backup from the current in-memory state.
 const payload={
  app:"Meu Controle de Ações",
  version:1,
  exportedAt:new Date().toISOString(),
  transactions:state.transactions.map(t=>({...t})),
  sectors:{...state.sectors},
  snapshots:{...(state.snapshots||{})},
  dividendCalendar:{...(state.dividendCalendar||{})}
 };
 const name=`backup_controle_acoes_${todayISO()}.json`;
 const json=JSON.stringify(payload,null,2);
 const blob=new Blob([json],{type:"application/json;charset=utf-8"});

 // Keep the object URL alive while the user can still click the visible download link.
 if(activeBackupUrl){try{URL.revokeObjectURL(activeBackupUrl);}catch(e){}}
 activeBackupUrl=URL.createObjectURL(blob);
 const link=$("backupFallbackLink");
 link.href=activeBackupUrl;
 link.download=name;
 link.classList.remove("hidden");
 $("backupNoticeTitle").textContent="Backup preparado — confirme o download";
 $("backupNoticeText").textContent=`Arquivo ${name} preparado com ${payload.transactions.length} operações. O navegador tentará iniciar o download agora. Se o arquivo não aparecer, clique no botão verde “Baixar arquivo JSON” abaixo. Depois confira Ctrl+J no Chrome.`;
 $("backupNotice").classList.remove("hidden");

 // Trigger the download synchronously in the original button click. No await,
 // file picker, or timeout is used here, so the browser's user gesture is preserved.
 try{
  link.click();
  showToast("Solicitação de download enviada. Confira Ctrl+J; se não aparecer, clique em Baixar arquivo JSON abaixo.");
 }catch(err){
  console.warn("Download automático bloqueado; use o link visível.",err);
  showToast("Backup preparado. Clique no botão verde ‘Baixar arquivo JSON’ abaixo.");
 }
}
$("backupFallbackLink").addEventListener("click",()=>{
 showToast("Download solicitado. Confira a lista de downloads com Ctrl+J no Chrome.");
});
window.addEventListener("pagehide",()=>{
 if(activeBackupUrl){try{URL.revokeObjectURL(activeBackupUrl);}catch(e){}activeBackupUrl=null;}
});
$("backupBtn").addEventListener("click",createBackup);
$("backupNoticeClose").addEventListener("click",()=>$("backupNotice").classList.add("hidden"));
$("restoreBtn").addEventListener("click",()=>$("backupFile").click());
$("backupFile").addEventListener("change",e=>{
 const f=e.target.files?.[0];if(!f)return;const reader=new FileReader();
 reader.onload=()=>{try{const obj=JSON.parse(reader.result);if(!Array.isArray(obj.transactions)||!obj.sectors)throw new Error("Formato inválido");if(!confirm("Restaurar o backup? Os dados atualmente salvos neste navegador serão substituídos."))return;state=normaliseState(obj);state.transactions.sort(sortTx);persist();renderAll();showToast("Backup restaurado com sucesso.");}catch(err){showToast("Não foi possível restaurar: arquivo JSON inválido.");}e.target.value="";};
 reader.readAsText(f);
});
$("exportCsv").addEventListener("click",()=>{
 const rows=[["Data","Ticker","Operação","Quantidade","Preço unitário","Taxas","Custo/valor bruto","Origem"],...state.transactions.slice().sort(sortTx).map(t=>[t.date,t.ticker,t.side==="buy"?"Compra":"Venda",t.quantity,t.unitPrice,t.fees||0,t.side==="buy"?txCost(t):t.quantity*t.unitPrice,t.source||"Manual"])];
 downloadFile("historico_operacoes_acoes.csv","\uFEFF"+rows.map(row=>row.map(v=>'"'+String(v??"").replace(/"/g,'""')+'"').join(";")).join("\r\n"),"text/csv;charset=utf-8");
});

/* PDF reader: PDF.js is bundled into the app; the source PDF is only read in browser memory. */
function openPdfModal(){$("pdfModal").classList.add("open");$("pdfFile").value="";$("importReview").classList.add("hidden");$("importRows").innerHTML="";$("confirmImport").disabled=true;$("importMessage").className="import-message";$ ("importMessage").textContent="O PDF será processado localmente. O documento original não será enviado ao OneDrive nem gravado no servidor.";}
function closePdfModal(){$("pdfModal").classList.remove("open");$("pdfFile").value="";stagedImport=[];$("importReview").classList.add("hidden");}
$("openPdf").addEventListener("click",openPdfModal);$("openPdf2").addEventListener("click",openPdfModal);$("closePdf").addEventListener("click",closePdfModal);$("cancelPdf").addEventListener("click",closePdfModal);
$("pdfModal").addEventListener("click",e=>{if(e.target===$("pdfModal"))closePdfModal();});
$("pdfFile").addEventListener("change",async e=>{
 let file=e.target.files?.[0];if(!file)return;
 let pdf=null,data=null;
 $("importMessage").className="import-message";$("importMessage").textContent="Lendo a nota localmente no navegador…";
 $("importReview").classList.add("hidden");$("confirmImport").disabled=true;
 try{
  const fileName=file.name;
  let buffer=await file.arrayBuffer();data=new Uint8Array(buffer);
  pdf=await getDocument({data,disableAutoFetch:true,useSystemFonts:true}).promise;
  let allText="",lines=[];
  for(let n=1;n<=pdf.numPages;n++){
   const page=await pdf.getPage(n),content=await page.getTextContent(),grouped=[];
   content.items.forEach(item=>{const y=item.transform?Math.round(item.transform[5]*2)/2:0;let row=grouped.find(x=>Math.abs(x.y-y)<2.5);if(!row){row={y,items:[]};grouped.push(row);}row.items.push(item);});
   grouped.sort((a,b)=>b.y-a.y);
   const pageLines=grouped.map(row=>row.items.sort((a,b)=>(a.transform?.[4]||0)-(b.transform?.[4]||0)).map(x=>x.str).join(" ").replace(/\s+/g," ").trim()).filter(Boolean);
   lines.push(...pageLines);allText+=pageLines.join("\n")+"\n";
  }
  stagedImport=parseInterNote(allText,lines);
  const settle=stagedImport[0]?.settlementDate||null;
  // Explicitly release the PDF.js document, clear the byte buffer and file input.
  try{await pdf.destroy();}catch(_){}pdf=null;if(data)data.fill(0);data=null;if(buffer)new Uint8Array(buffer).fill(0);buffer=null;allText="";lines=[];file=null;e.target.value="";
  if(!stagedImport.length)throw new Error("Não identifiquei operações no padrão de nota digital do Inter. PDFs digitalizados e outras corretoras ainda precisam de leitor próprio.");
  renderImportReview(fileName,settle);
 }catch(err){
  if(pdf){try{await pdf.destroy();}catch(_){}}if(data)data.fill(0);data=null;if(buffer)new Uint8Array(buffer).fill(0);buffer=null;file=null;e.target.value="";
  $("importMessage").className="import-message warn";
  $("importMessage").textContent=err?.message||"Não foi possível ler o PDF. Nenhum documento foi enviado ou salvo.";
 }
});
function parseMoney(s){return Number(String(s).replace(/\./g,"").replace(",", "."));}
function parseInterNote(text,lines){
 const d=text.match(/Data\s+preg[aã]o\s*:\s*(\d{2}\/\d{2}\/\d{4})/i);
 if(!d)throw new Error("Não encontrei a data do pregão. Verifique se este é um PDF digital do Inter.");
 const [day,month,year]=d[1].split("/");const date=`${year}-${month}-${day}`;
 const note=text.match(/N[º°o]\s*Nota\s*:\s*(\d+)/i);
 const settlement=text.match(/Liquido\s+para\s+(\d{2}\/\d{2}\/\d{4})/i);
 const settlementDate=settlement?settlement[1].split("/").reverse().join("-"):null;
 const ops=[];
 const pattern=/\b([CV])\s+(?:VIS|FRACIONARIO|FRACION[ÁA]RIO)\s+([A-Z]{4}\d{1,2}F?)\b.*?\s+(\d{1,6})\s+([\d.]+,\d{2,6})\s+([\d.]+,\d{2})\s+[DC]\b/i;
 for(const line of lines){
  const m=line.match(pattern);if(!m)continue;
  let ticker=m[2].toUpperCase();if(ticker.endsWith("F"))ticker=ticker.slice(0,-1);
  const quantity=Number(m[3]),unitPrice=parseMoney(m[4]),gross=parseMoney(m[5]);
  if(!ticker||!quantity||!Number.isFinite(unitPrice)||!Number.isFinite(gross))continue;
  if(ops.some(x=>x.ticker===ticker&&x.quantity===quantity&&Math.abs(x.unitPrice-unitPrice)<.000001&&x.side===(m[1]==="C"?"buy":"sell")))continue;
  ops.push({date,ticker,side:m[1]==="C"?"buy":"sell",quantity,unitPrice,gross,selected:true});
 }
 if(!ops.length)throw new Error("A data do pregão foi identificada, mas não encontrei linhas de operações reconhecíveis. Por enquanto, o leitor está preparado para o formato digital do Inter.");
 const feeLabels=[
  /Taxa\s+de\s+Liquida[cç][aã]o\s*\/\s*CCP\s*\(2\)\s*([\d.]+,\d{2})/i,
  /Taxa\s+de\s+Registro\s*\(3\)\s*([\d.]+,\d{2})/i,
  /Emolumentos\s*([\d.]+,\d{2})/i,
  /Taxa\s+de\s+Transfer[eê]ncia\s+de\s+Ativos\s*([\d.]+,\d{2})/i,
  /Corretagem\s*([\d.]+,\d{2})/i,
  /\bISS\s*([\d.]+,\d{2})/i,
  /\bOutras\s*([\d.]+,\d{2})/i
 ];
 let fees=0;for(const re of feeLabels){const m=text.match(re);if(m)fees+=parseMoney(m[1]);}
 const grossTotal=ops.reduce((s,x)=>s+x.gross,0);
 let allocated=0;
 ops.forEach((op,i)=>{
  const fee=i===ops.length-1?Math.round((fees-allocated)*100)/100:Math.round((fees*op.gross/grossTotal)*100)/100;
  allocated+=fee;op.fees=fee;
  const duplicate=state.transactions.some(t=>t.ticker===op.ticker&&t.side===op.side&&t.quantity===op.quantity&&Math.abs(t.unitPrice-op.unitPrice)<0.03&&Math.abs((new Date(t.date+"T12:00:00")-new Date(op.date+"T12:00:00"))/86400000)<=7);
  op.duplicate=duplicate;if(duplicate)op.selected=false;
  op.noteNo=note?note[1]:"";op.settlementDate=settlementDate;
 });
 return ops;
}
function renderImportReview(fileName,settlementDate){
 const settlementText=settlementDate?` Data de liquidação identificada: ${new Date(settlementDate+"T12:00:00").toLocaleDateString("pt-BR")}.`:"";
 $("importMessage").className="import-message good";
 const dup=stagedImport.filter(x=>x.duplicate).length,totalFees=stagedImport.reduce((s,x)=>s+x.fees,0);
 $("importMessage").textContent=`${stagedImport.length} operação(ões) identificada(s) em ${fileName}.${dup?` ${dup} possível(is) duplicidade(s) foi/foram desmarcada(s).`:""} Despesas identificadas: ${fmtMoney(totalFees)}.${settlementText} Confira a seleção antes de importar.`;
 $("importRows").innerHTML=stagedImport.map((x,i)=>`<tr><td><input type="checkbox" data-import="${i}" ${x.selected?"checked":""}></td><td>${new Date(x.date+"T12:00:00").toLocaleDateString("pt-BR")}</td><td><strong>${esc(x.ticker)}</strong></td><td><span class="pill ${x.side==="buy"?"buy":"sell"}">${x.side==="buy"?"Compra":"Venda"}</span></td><td class="num">${fmtQty(x.quantity)}</td><td class="num">${fmtPrice(x.unitPrice)}</td><td class="num">${fmtMoney(x.fees)}</td><td class="num">${fmtMoney(x.side==="buy"?x.gross+x.fees:x.gross-x.fees)}</td><td>${x.duplicate?'<span style="color:#9a7735;font-weight:750">Possível duplicada</span>':'<span style="color:#238365">Nova operação</span>'}</td></tr>`).join("");
 $("importReview").classList.remove("hidden");$("importFootnote").textContent="As taxas identificadas na nota foram distribuídas proporcionalmente ao valor bruto de cada operação. IRRF não é incorporado ao custo de aquisição. Se houver várias operações, confira o rateio e desmarque qualquer item que não queira importar.";
 document.querySelectorAll("[data-import]").forEach(c=>c.addEventListener("change",e=>{stagedImport[Number(e.target.dataset.import)].selected=e.target.checked;updateImportButton();}));
 updateImportButton();
}
function updateImportButton(){const n=stagedImport.filter(x=>x.selected).length;$("confirmImport").disabled=n===0;$("confirmImport").textContent=n?`Confirmar ${n} operação(ões)`:"Nenhuma operação selecionada";}
$("confirmImport").addEventListener("click",()=>{
 const chosen=stagedImport.filter(x=>x.selected);
 if(!chosen.length)return;
 for(const x of chosen){
  if(x.side==="sell"){const avail=validateSale(x.date,x.ticker,x.quantity);if(avail.qty+1e-8<x.quantity){showToast(`Não importei a venda de ${x.ticker}: quantidade maior que a posição na data.`);return;}}
 }
 chosen.forEach(x=>{state.transactions.push({id:uid(),date:x.date,ticker:x.ticker,side:x.side,quantity:x.quantity,unitPrice:x.unitPrice,fees:x.fees,source:"Nota PDF Inter",noteNo:x.noteNo||"",settlementDate:x.settlementDate||null});if(!state.sectors[x.ticker])state.sectors[x.ticker]="Outros";ensureCalendarTicker(x.ticker);});
 state.transactions.sort(sortTx);persist();renderAll();closePdfModal();showToast(`${chosen.length} operação(ões) importada(s). O PDF original foi descartado da memória temporária.`);
});
function renderCalendar(){
 if(!$("calendarMonthGrid")||!$("calendarEditor"))return;
 const tickers=allTickers();
 for(const t of tickers)ensureCalendarTicker(t);
 $("calendarMonthGrid").innerHTML=MONTHS.map(month=>{
  const names=tickers.filter(t=>(state.dividendCalendar[t]||[]).includes(month));
  return `<div class="month-card"><div class="month-name">${month}</div><div class="month-tickers">${names.length?names.map((t,i)=>`<span class="month-ticker" style="background:${COLORS[tickers.indexOf(t)%COLORS.length]}1a;color:${COLORS[tickers.indexOf(t)%COLORS.length]}">${esc(t)}</span>`).join(""):'<span class="month-empty">Sem previsão cadastrada</span>'}</div></div>`;
 }).join("");
 const head=`<div class="calendar-header"><span>Ativo</span>${MONTHS.map(m=>`<span>${m}</span>`).join("")}</div>`;
 const body=tickers.map(t=>`<div class="calendar-edit-row"><div class="calendar-edit-ticker">${esc(t)}</div>${MONTHS.map(m=>{
  const checked=(state.dividendCalendar[t]||[]).includes(m);
  return `<label class="month-toggle"><input type="checkbox" data-cal-ticker="${esc(t)}" data-cal-month="${m}" ${checked?"checked":""}><span>${m}</span></label>`;
 }).join("")}</div>`).join("");
 $("calendarEditor").innerHTML=head+(body||'<div class="empty">Nenhuma empresa cadastrada.</div>');
 document.querySelectorAll("[data-cal-ticker]").forEach(el=>el.addEventListener("change",()=>{
  const ticker=el.dataset.calTicker,month=el.dataset.calMonth;ensureCalendarTicker(ticker);
  const set=new Set(state.dividendCalendar[ticker]);
  if(el.checked)set.add(month);else set.delete(month);
  state.dividendCalendar[ticker]=MONTHS.filter(m=>set.has(m));
  persist();renderCalendar();showToast(`Calendário de ${ticker} atualizado.`);
 }));
}

function setSaveStatus(message,isWarning=false){
 const el=$("saveStatus");if(!el)return;el.textContent=message;el.style.color=isWarning?"#a27528":"";
 const retry=$("retrySyncBtn");if(retry)retry.classList.toggle("hidden",!isWarning||conflictDetected);
}
function setAuthError(message){$("authError").textContent=message||"";}
let msalApp=null,msAccount=null,cloudReady=false,isLoadingRemote=false,cloudItemId=null,cloudETag=null,saveTimer=null,conflictDetected=false,pendingSeedState=null;
let localRevision=0,syncedRevision=0,cloudSaveInFlight=false,remoteConflictMeta=null;
const GRAPH_SCOPE="Files.ReadWrite.AppFolder";
const GRAPH_ROOT="https://graph.microsoft.com/v1.0";
async function graphToken(){
 if(!msalApp||!msAccount)throw new Error("Entre com sua conta Microsoft.");
 try{return (await msalApp.acquireTokenSilent({scopes:[GRAPH_SCOPE],account:msAccount})).accessToken;}
 catch(e){await msalApp.acquireTokenRedirect({scopes:[GRAPH_SCOPE],account:msAccount});throw e;}
}
async function graphRequest(path,options={}){
 const token=await graphToken();const headers={...(options.headers||{}),Authorization:`Bearer ${token}`};
 return fetch(GRAPH_ROOT+path,{...options,headers});
}
async function cloudMetadata(){
 // Calling the special-folder endpoint first ensures that OneDrive creates the app folder.
 const root=await graphRequest("/me/drive/special/approot");
 if(!root.ok)throw new Error(`Não consegui abrir a pasta exclusiva do aplicativo no OneDrive (${root.status}).`);
 const res=await graphRequest("/me/drive/special/approot:/carteira.json");
 if(res.status===404)return null;
 if(!res.ok)throw new Error(`Falha ao consultar carteira.json no OneDrive (${res.status}).`);
 return await res.json();
}
async function cloudDownload(itemId){
 const res=await graphRequest(`/me/drive/items/${encodeURIComponent(itemId)}/content`);
 if(!res.ok)throw new Error(`Falha ao ler carteira.json no OneDrive (${res.status}).`);
 return await res.json();
}
function showGate(message){$("authGate").classList.remove("hidden");$("firstRunPanel").classList.add("hidden");$("localRecoveryPanel")?.classList.add("hidden");$("localOnlyRecoveryPanel")?.classList.add("hidden");$("gateLogin").classList.remove("hidden");setAuthError(message||"");}
function showFirstRun(){$("authGate").classList.remove("hidden");$("gateLogin").classList.add("hidden");$("localRecoveryPanel")?.classList.add("hidden");$("localOnlyRecoveryPanel")?.classList.add("hidden");$("firstRunPanel").classList.remove("hidden");setAuthError("");}
function hideGate(){$("authGate").classList.add("hidden");$("microsoftLogin").classList.add("hidden");$("microsoftLogout").classList.remove("hidden");}
async function acceptCloudState(obj,meta){
 isLoadingRemote=true;state=normaliseState(obj);cloudItemId=meta.id;cloudETag=meta.eTag;cloudReady=true;conflictDetected=false;persistLocalOnly(false);isLoadingRemote=false;
 localRevision=0;syncedRevision=0;remoteConflictMeta=null;
 $("syncConflictPanel")?.classList.add("hidden");
 hideGate();renderAll();setSaveStatus("Sincronizado com OneDrive · "+new Date().toLocaleTimeString("pt-BR",{hour:"2-digit",minute:"2-digit"}));
}
async function connectCloud(account){
 try{
  msAccount=account;msalApp.setActiveAccount(account);loadAccountPendingCache(account);setAuthError("Conectando ao OneDrive…");
  const meta=await cloudMetadata();
  if(!meta){
   cloudReady=false;cloudItemId=null;cloudETag=null;
   if(localCachePending&&state.transactions.length)showLocalOnlyRecovery();else showFirstRun();
   return;
  }
  const remote=await cloudDownload(meta.id);
  if(localCachePending&&state.transactions.length){pendingRemoteState=remote;pendingRemoteMeta=meta;showLocalRecovery();return;}
  await acceptCloudState(remote,meta);
 }catch(e){console.error(e);showGate(`Não consegui acessar a pasta exclusiva do aplicativo no OneDrive. ${e.message||"Confira as permissões da conta Microsoft."}`);}
}
function showLocalRecovery(){
 $("gateLogin").classList.add("hidden");$("firstRunPanel").classList.add("hidden");$("localOnlyRecoveryPanel")?.classList.add("hidden");$("localRecoveryPanel")?.classList.remove("hidden");
 setAuthError("Encontrei alterações locais que ainda não tinham sido confirmadas no OneDrive. Escolha qual versão manter.");
 const localQty=state.transactions.filter(t=>t.side!=="sell").reduce((s,t)=>s+t.quantity,0);
 const remoteQty=(pendingRemoteState?.transactions||[]).filter(t=>t.side!=="sell").reduce((s,t)=>s+t.quantity,0);
 $("localRecoverySummary").textContent=`Cache deste dispositivo: ${state.transactions.length} operações / ${fmtQty(localQty)} ações. OneDrive: ${(pendingRemoteState?.transactions||[]).length} operações / ${fmtQty(remoteQty)} ações.`;
}
function showLocalOnlyRecovery(){
 $("gateLogin").classList.add("hidden");$("firstRunPanel").classList.add("hidden");$("localRecoveryPanel")?.classList.add("hidden");$("localOnlyRecoveryPanel")?.classList.remove("hidden");
 const qty=state.transactions.filter(t=>t.side!=="sell").reduce((s,t)=>s+t.quantity,0);
 $("localOnlyRecoverySummary").textContent=`Cache local encontrado: ${state.transactions.length} operações / ${fmtQty(qty)} ações. Ainda não há carteira na nuvem.`;
 setAuthError("Há dados locais pendentes de uma tentativa anterior. Você pode preservar esse conteúdo criando a carteira no OneDrive.");
}
$("createCloudFromLocalBtn")?.addEventListener("click",()=>{
 if(confirm("Criar carteira.json no seu OneDrive usando os dados locais pendentes deste dispositivo?"))createCloudFileFromState(state);
});
$("useCloudRecoveryBtn")?.addEventListener("click",async()=>{
 if(!pendingRemoteState||!pendingRemoteMeta)return;
 await acceptCloudState(pendingRemoteState,pendingRemoteMeta);pendingRemoteState=null;pendingRemoteMeta=null;
 $("localRecoveryPanel")?.classList.add("hidden");showToast("A versão do OneDrive foi carregada.");
});
$("pushLocalRecoveryBtn")?.addEventListener("click",async()=>{
 if(!pendingRemoteState||!pendingRemoteMeta)return;
 if(!confirm("Enviar o cache deste dispositivo para o OneDrive, substituindo a versão que está na nuvem? Faça isso somente se reconhecer as alterações locais como as mais recentes."))return;
 cloudItemId=pendingRemoteMeta.id;cloudETag=pendingRemoteMeta.eTag;cloudReady=true;conflictDetected=false;localRevision=1;syncedRevision=0;remoteConflictMeta=null;persistLocalOnly(true);
 pendingRemoteState=null;pendingRemoteMeta=null;$("localRecoveryPanel")?.classList.add("hidden");hideGate();renderAll();setSaveStatus("Enviando alterações locais para o OneDrive…");await saveCloudState();
});
async function initMicrosoft(){
 const config=window.APP_CONFIG||{};
 if(!config.CLIENT_ID||config.CLIENT_ID.includes("PREENCHER")){showGate("O aplicativo ainda precisa ser registrado na Microsoft e receber o Application (client) ID. Nenhum dado será enviado até essa configuração ser feita.");return;}
 try{
  msalApp=new PublicClientApplication({auth:{clientId:config.CLIENT_ID,authority:"https://login.microsoftonline.com/consumers",redirectUri:window.location.origin+window.location.pathname},cache:{cacheLocation:"sessionStorage",storeAuthStateInCookie:false}});
  await msalApp.initialize();
  const redirect=await msalApp.handleRedirectPromise();
  const account=redirect?.account||msalApp.getAllAccounts()[0];
  if(account){await connectCloud(account);}else showGate("");
 }catch(e){console.error(e);showGate("Falha ao iniciar a autenticação Microsoft. Confira o Client ID e o endereço de redirecionamento cadastrado.");}
}
async function loginMicrosoft(){
 if(!msalApp){await initMicrosoft();if(!msalApp)return;}
 await msalApp.loginRedirect({scopes:[GRAPH_SCOPE],prompt:"select_account"});
}
async function logoutMicrosoft(){
 if(msalApp&&msAccount)await msalApp.logoutRedirect({account:msAccount,postLogoutRedirectUri:window.location.origin+window.location.pathname});
}
function scheduleCloudSave(){
 if(!cloudReady||isLoadingRemote||conflictDetected)return;
 localRevision++;clearTimeout(saveTimer);setSaveStatus("Salvando no OneDrive…");
 saveTimer=setTimeout(()=>{saveTimer=null;saveCloudState();},650);
}
async function saveCloudState(){
 if(!cloudReady||conflictDetected||cloudSaveInFlight)return;
 setSaveStatus("Salvando no OneDrive…");
 cloudSaveInFlight=true;const revisionAtStart=localRevision;
 try{
  const payload={...state,schemaVersion:2,updatedAt:new Date().toISOString()};
  const headers={"Content-Type":"application/json;charset=utf-8"};
  if(cloudItemId&&cloudETag)headers["If-Match"]=cloudETag;
  const path=cloudItemId?`/me/drive/items/${encodeURIComponent(cloudItemId)}/content`:`/me/drive/special/approot:/carteira.json:/content`;
  const res=await graphRequest(path,{method:"PUT",headers,body:JSON.stringify(payload)});
  if(res.status===412){
   conflictDetected=true;remoteConflictMeta=await cloudMetadata().catch(()=>null);
   setSaveStatus("Conflito: outro dispositivo atualizou a carteira",true);
   $("syncConflictPanel")?.classList.remove("hidden");
   showToast("A carteira também foi alterada em outro dispositivo. Escolha qual versão manter.");
   return;
  }
  if(!res.ok)throw new Error(`O OneDrive recusou a gravação (${res.status}).`);
  const meta=await res.json();cloudItemId=meta.id;cloudETag=meta.eTag;syncedRevision=revisionAtStart;persistLocalOnly(localRevision>syncedRevision);
  if(localRevision>syncedRevision){
   setSaveStatus("Salvando alterações recentes no OneDrive…");
   setTimeout(()=>saveCloudState(),120);
  }else{
   setSaveStatus("Sincronizado com OneDrive · "+new Date().toLocaleTimeString("pt-BR",{hour:"2-digit",minute:"2-digit"}));
  }
 }catch(e){console.error(e);persistLocalOnly(true);setSaveStatus("Falha na sincronização · alterações locais pendentes",true);showToast("Não consegui confirmar a gravação no OneDrive. Suas alterações locais foram preservadas; tente sincronizar novamente.");}
 finally{cloudSaveInFlight=false;}
}
async function refreshFromCloud(force=false){
 if(!cloudReady||!cloudItemId)return;
 try{
  const meta=await cloudMetadata();if(!meta)return;
  if(meta.eTag!==cloudETag){
   if(!force&&(localRevision>syncedRevision||cloudSaveInFlight||saveTimer)){
    conflictDetected=true;remoteConflictMeta=meta;
    $("syncConflictPanel")?.classList.remove("hidden");
    setSaveStatus("A carteira mudou em outro dispositivo · escolha como resolver",true);
    return;
   }
   const remote=await cloudDownload(meta.id);await acceptCloudState(remote,meta);
   localRevision=syncedRevision=0;remoteConflictMeta=null;conflictDetected=false;
   $("syncConflictPanel")?.classList.add("hidden");
   if(!force)showToast("Novas alterações recebidas do OneDrive.");
  }
 }catch(e){console.warn("Atualização remota indisponível",e);}
}
$("gateLogin").addEventListener("click",loginMicrosoft);
$("microsoftLogin").addEventListener("click",loginMicrosoft);
$("microsoftLogout").addEventListener("click",logoutMicrosoft);
$("reloadCloudBtn")?.addEventListener("click",async()=>{
 if(!remoteConflictMeta)return;
 if(confirm("Carregar a versão mais recente do OneDrive? Isso descartará as alterações locais ainda não sincronizadas deste dispositivo.")){
  const remote=await cloudDownload(remoteConflictMeta.id);await acceptCloudState(remote,remoteConflictMeta);
  $("syncConflictPanel")?.classList.add("hidden");showToast("Versão do OneDrive carregada.");
 }
});
$("keepLocalBtn")?.addEventListener("click",async()=>{
 if(!remoteConflictMeta)return;
 if(confirm("Manter as alterações deste dispositivo e substituir a versão mais recente do OneDrive? A outra versão deixará de ser a atual.")){
  cloudETag=remoteConflictMeta.eTag;cloudItemId=remoteConflictMeta.id;conflictDetected=false;$("syncConflictPanel")?.classList.add("hidden");
  await saveCloudState();
 }
});
$("retrySyncBtn")?.addEventListener("click",()=>{if(cloudReady&&!conflictDetected)saveCloudState();});
window.addEventListener("online",()=>{if(cloudReady&&!conflictDetected&&localRevision>syncedRevision)saveCloudState();});
async function createCloudFileFromState(seed){
 try{
  const existing=await cloudMetadata();
  if(existing)throw new Error("Já existe uma carteira no OneDrive. Atualize a página e entre novamente para carregar os dados existentes; não vou sobrescrevê-los.");
  state=normaliseState(seed);const payload={...state,schemaVersion:2,updatedAt:new Date().toISOString()};
  const res=await graphRequest("/me/drive/special/approot:/carteira.json:/content",{method:"PUT",headers:{"Content-Type":"application/json;charset=utf-8"},body:JSON.stringify(payload)});
  if(!res.ok)throw new Error(`Não consegui criar carteira.json (${res.status}).`);
  const meta=await res.json();cloudItemId=meta.id;cloudETag=meta.eTag;cloudReady=true;conflictDetected=false;localRevision=0;syncedRevision=0;remoteConflictMeta=null;persistLocalOnly(false);hideGate();renderAll();setSaveStatus("Carteira inicial criada e sincronizada no OneDrive.");showToast("Sua carteira foi migrada para o OneDrive.");
 }catch(e){setAuthError(e.message||"Falha ao inicializar sua carteira no OneDrive.");}
}
$("seedFile").addEventListener("change",e=>{
 const file=e.target.files?.[0];if(!file)return;
 const reader=new FileReader();
 reader.onload=()=>{
  try{
   const obj=JSON.parse(reader.result);if(!Array.isArray(obj.transactions)||obj.transactions.length<1)throw new Error("O arquivo não contém uma lista de operações válida.");
   pendingSeedState=normaliseState(obj);
   const buys=pendingSeedState.transactions.filter(t=>t.side!=="sell"),qty=buys.reduce((s,t)=>s+t.quantity,0),cost=buys.reduce((s,t)=>s+txCost(t),0);
   $("seedPreview").textContent=`${pendingSeedState.transactions.length} operações · ${fmtQty(qty)} ações compradas · ${fmtMoney(cost)} de custo histórico.`;
   $("importSeedBtn").disabled=false;
  }catch(err){pendingSeedState=null;$("seedPreview").textContent=err.message||"Arquivo JSON inválido.";$("importSeedBtn").disabled=true;}
  e.target.value="";
  reader.onload=null;
 };
 reader.readAsText(file);
});
$("importSeedBtn").addEventListener("click",()=>{if(pendingSeedState&&confirm("Confirmar a criação da sua carteira no OneDrive com os dados importados da planilha?"))createCloudFileFromState(pendingSeedState);});
$("startBlankBtn").addEventListener("click",()=>{if(confirm("Criar uma carteira vazia no seu OneDrive?"))createCloudFileFromState(emptyState());});
async function checkForRemoteChanges(){if(document.visibilityState==="visible"&&cloudReady&&!conflictDetected)await refreshFromCloud(false);}
document.addEventListener("visibilitychange",checkForRemoteChanges);setInterval(checkForRemoteChanges,45000);
function renderAll(){refreshTickerList();renderDashboard();renderHistory();renderReport();renderCalendar();}
$("tradeDate").value=todayISO();$("tradeDate").max=todayISO();$("fees").value="0";$("reportYear").value=String(new Date().getFullYear());
renderAll();initMicrosoft();
