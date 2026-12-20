import { api as apiDados, D, quandoMudar, quandoErro, quandoEntrar, usuario, entrar, criarConta, reenviarConfirmacao,
  conferirConfirmacao, esqueciSenha, trocarSenha, sair, acharEspaco, criarEspaco, assinar, souDono, trocarIniciais,
  adicionarPessoa, tirarPessoa, copia, lerCopia, trazer, nomeSemana as nomeLongo, juntar } from './dados.js';
import { xlsxSemana, xlsxRelatorio, pdfSemana, pdfRelatorio } from './exportar.js';
const $ = s => document.querySelector(s);
const tela = $('#tela'), janela = $('#janela');
const MESES = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];
const est = {ini:'', eu:null, aba:'semanas', semanas:[], contas:[], lembretes:[], listas:[], lista:null, sel:null, ano:0, versao:'',
  rel:{lista:'', modo:'mes', ano:0, mes:0, de:'', ate:'', base:'pagamento', busca:''}};

let pendente = Promise.resolve(); // última gravação em andamento: relatórios e arquivos esperam por ela
let apertado = false, aoSoltar = null;
addEventListener('pointerdown',()=>{apertado=true;},true);
for (const ev of ['pointerup','pointercancel']) addEventListener(ev,()=>{apertado=false; const f=aoSoltar; aoSoltar=null; if (f) setTimeout(f);},true);
/* redesenhar a lista no meio de um clique faria o clique se perder */
const quandoSoltar = f => { if (apertado) aoSoltar = f; else f(); };

/* ---------- utilidades ---------- */
function h(tag, props, ...filhos){
  const e = document.createElement(tag);
  for (const [k,v] of Object.entries(props||{})){
    if (v === undefined || v === null || v === false) continue;
    if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
    else if (k === 'class') e.className = v;
    else if (k === 'value') e.value = v;
    else e.setAttribute(k, v === true ? '' : v);
  }
  e.append(...filhos.flat(9).filter(f => f !== null && f !== undefined && f !== false));
  return e;
}
async function api(metodo, url, corpo){ return apiDados(metodo, url, corpo); }
function avisar(txt, {ruim, acao, rotulo}={}){
  const a = h('div', {class:'aviso'+(ruim?' ruim':'')}, h('span',{},txt));
  if (acao) a.append(h('button',{onclick:()=>{a.remove();acao();}}, rotulo));
  $('#avisos').replaceChildren(a);
  setTimeout(()=>a.remove(), acao||ruim ? 9000 : 3500);
}
const falha = e => avisar(e.message, {ruim:true});
const p2 = n => String(n).padStart(2,'0');
const iso = d => `${d.getFullYear()}-${p2(d.getMonth()+1)}-${p2(d.getDate())}`;
const dt = s => { const [a,m,d] = s.split('-').map(Number); return new Date(a,m-1,d); };
const hoje = () => iso(new Date());
const br = s => s ? s.split('-').reverse().join('/') : '';
const mais = (s,n) => { const d = dt(s); d.setDate(d.getDate()+n); return iso(d); };
const reais = c => 'R$ ' + (c/100).toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2});
const diaTxt = {0:'domingo',1:'segunda',2:'terça',3:'quarta',4:'quinta',5:'sexta',6:'sábado'};

/* "25", "25/12", "25/12/26" ou "25122026" viram data, usando a mais próxima da semana aberta */
function lerData(txt, perto){
  txt = txt.trim();
  let m = txt.match(/^(\d{1,2})(?:[\/.\- ](\d{1,2})(?:[\/.\- ](\d{2}|\d{4}))?)?$/) || txt.match(/^(\d{2})(\d{2})(\d{2}|\d{4})?$/);
  if (!m) return null;
  const d = +m[1], ref = dt(perto);
  const faz = (a,mm) => { const x = new Date(a,mm,d); return x.getDate()===d && x.getMonth()===((mm%12)+12)%12 ? x : null; };
  let op = [];
  if (m[3]) op = [faz(m[3].length===2 ? 2000+ +m[3] : +m[3], m[2]-1)];
  else if (m[2]) { if (+m[2]<1||+m[2]>12) return null; op = [-1,0,1].map(i => faz(ref.getFullYear()+i, m[2]-1)); }
  else op = [-1,0,1].map(i => faz(ref.getFullYear(), ref.getMonth()+i));
  if (m[2] && (+m[2]<1||+m[2]>12)) return null;
  op = op.filter(Boolean).sort((a,b)=>Math.abs(a-ref)-Math.abs(b-ref));
  if (!op.length || op[0].getFullYear()<2000 || op[0].getFullYear()>2099) return null;
  return iso(op[0]);
}
/* devolve centavos, null (vazio) ou undefined (inválido) */
function lerValor(txt){
  let s = txt.replace(/R\$/i,'').replace(/\s/g,'');
  if (!s) return null;
  if (s.includes(',')) { if (!/^(\d+|\d{1,3}(\.\d{3})+),\d{0,2}$/.test(s)) return undefined; s = s.replace(/\./g,'').replace(',','.'); }
  else if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g,'');
  else if (!/^\d+(\.\d{1,2})?$/.test(s)) return undefined;
  const c = Math.round(parseFloat(s)*100);
  return c >= 0 && c <= 1e12 ? c : undefined;
}
function nomeSemana(s, curto){
  const a = dt(s.inicio), b = dt(s.fim), M = i => curto ? MESES[i].slice(0,3).toLowerCase() : MESES[i];
  const ano = curto ? '' : ` de ${b.getFullYear()}`, de = curto ? '/' : ' de ';
  const fim = `${b.getDate()}${de}${M(b.getMonth())}${ano}`;
  if (s.inicio === s.fim) return fim;
  if (!curto && a.getFullYear() !== b.getFullYear()) return `${a.getDate()} de ${M(a.getMonth())} de ${a.getFullYear()} a ${fim}`;
  if (a.getMonth() !== b.getMonth()) return `${a.getDate()}${de}${M(a.getMonth())} a ${fim}`;
  return `${a.getDate()} a ${fim}`;
}
const contasDe = id => est.contas.filter(c => c.semana === id).sort((a,b) => a.vencimento < b.vencimento ? -1 : a.vencimento > b.vencimento ? 1 : 0);
function somas(l){
  const r = {total:0, pago:0, abertas:0, semValor:0};
  for (const c of l){ const v = c.valor ?? 0; r.total += v; if (c.pagamento) r.pago += v; else r.abertas++; if (c.valor === null) r.semValor++; }
  return r;
}
const poeEm = (l, x) => { const i = l.findIndex(y => y.id === x.id); if (i < 0) l.push(x); else l[i] = x; };
const plural = (n,a,b) => `${n} ${n===1?a:b}`;
function dialogo(...f){ janela.replaceChildren(...f); if (!janela.open) janela.showModal(); }
function confirmar(titulo, txt, rotulo, fn){
  dialogo(h('h2',{},titulo), h('p',{},txt), h('div',{class:'fim'},
    h('button',{class:'bt',onclick:()=>janela.close()},'Cancelar'),
    h('button',{class:'bt perigo',onclick:()=>{janela.close();fn();}},rotulo)));
}
const nomeArquivo = s => s.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_');
function salvarArquivo(blob, nome){
  // Dentro do aplicativo Android, quem salva na pasta Downloads é o próprio aplicativo.
  if (window.PagamentosAndroid){
    const r = new FileReader();
    r.onload = () => window.PagamentosAndroid.salvar(nome, blob.type || 'application/octet-stream', String(r.result).split(',')[1]);
    r.readAsDataURL(blob); return;
  }
  const u = URL.createObjectURL(blob), a = h('a',{href:u,download:nome});
  document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 60000);
  avisar('Arquivo salvo na pasta Downloads.');
}
// Os arquivos são feitos aqui mesmo, no aparelho.
async function baixar(url){
  await pendente;
  try {
    const u = new URL(url, location.href), q = u.searchParams, pdf = q.get('tipo') === 'pdf', ext = pdf ? '.pdf' : '.xlsx';
    const marca = async () => ({nome:nomeProg(), png:await desenhoPNG(est.ini, 256)});
    if (u.pathname.endsWith('/baixar/semana')){
      const d = await api('GET','/api/dados'), s = d.semanas.find(x => x.id === q.get('id'));
      if (!s) throw new Error('semana não encontrada');
      const cs = d.contas.filter(c => c.semana === s.id).sort((a,b) => a.vencimento < b.vencimento ? -1 : a.vencimento > b.vencimento ? 1 : 0);
      const aba = d.listas.length > 1 ? (d.listas.find(l => l.id === s.lista) || {}).nome || '' : '';
      salvarArquivo(pdf ? pdfSemana(s, cs, aba, await marca()) : xlsxSemana(s, cs, aba), nomeArquivo(juntar(juntar('Pagamentos', aba), nomeLongo(s))) + ext);
    } else {
      q.delete('tipo');
      const r = await api('GET','/api/relatorio?' + q);
      salvarArquivo(pdf ? pdfRelatorio(r, await marca()) : xlsxRelatorio(r), nomeArquivo(juntar(juntar('Pagamentos', r.aba), r.titulo)) + ext);
    }
  } catch(e){ falha(e); }
}

/* ---------- semanas ---------- */
async function carregar(){
  const d = await api('GET','/api/dados');
  Object.assign(est, {semanas:d.semanas, contas:d.contas, lembretes:d.lembretes, listas:d.listas, versao:d.versao});
  const f = $('#faixa'); f.hidden = !d.aviso; f.textContent = d.aviso || '';
  if (!est.listas.some(l => l.id === est.lista)) est.lista = est.listas[0].id;
  escolherSemana();
}
function escolherSemana(){
  if (!ordenadas().some(s => s.id === est.sel)){
    const o = ordenadas(), t = hoje();
    const s = o.find(s => s.inicio <= t && t <= s.fim) || o[o.length-1];
    est.sel = s ? s.id : null;
    est.ano = s ? +s.inicio.slice(0,4) : new Date().getFullYear();
  }
}
const ordenadas = () => est.semanas.filter(s => s.lista === est.lista).sort((a,b) => a.inicio < b.inicio ? -1 : a.inicio > b.inicio ? 1 : 0);

function desenharLado(){
  const lado = $('.lado'); if (!lado) return;
  const rol = lado.scrollTop, f = [];
  f.push(h('button',{class:'bt forte',onclick:()=>editarSemana()},'+ Nova semana'));
  f.push(h('div',{class:'ano'},
    h('button',{'aria-label':'Ano anterior',onclick:()=>{est.ano--;desenharLado();}},'‹'), String(est.ano),
    h('button',{'aria-label':'Próximo ano',onclick:()=>{est.ano++;desenharLado();}},'›')));
  const doAno = ordenadas().filter(s => +s.inicio.slice(0,4) === est.ano).reverse();
  if (!doAno.length) f.push(h('p',{class:'dica'},'Nenhuma semana neste ano.'));
  let mes = '';
  for (const s of doAno){
    const m = s.inicio.slice(0,7);
    if (m !== mes){ mes = m; f.push(h('div',{class:'mes'}, MESES[+m.slice(5)-1])); }
    const t = somas(contasDe(s.id));
    f.push(h('button',{class:'sem'+(s.id===est.sel?' ativo':''),'aria-current':s.id===est.sel?'true':null,onclick:()=>{est.sel=s.id;desenharSemanas();}},
      h('b',{},h('span',{},nomeSemana(s,true)),h('span',{},reais(t.total))),
      s.titulo ? h('small',{},s.titulo) : null,
      t.abertas ? h('small',{class:'falta'},plural(t.abertas,'conta em aberto','contas em aberto')) : null));
  }
  lado.replaceChildren(...f); lado.scrollTop = rol;
}

function campoData(c, campo, rotulo, sem, salvar, vazioTxt){
  const inp = h('input',{class:'t',inputmode:'numeric','aria-label':rotulo,placeholder:vazioTxt,value:br(c[campo]),autocomplete:'off'});
  const nativo = h('input',{type:'date',tabindex:'-1','aria-hidden':'true',min:'2000-01-01',max:'2099-12-31'});
  const aplicar = v => { inp.value = br(v); inp.classList.remove('erro'); if (v !== c[campo]){ c[campo] = v; salvar(); } };
  inp.addEventListener('focus',()=>inp.select());
  inp.addEventListener('change',()=>{
    const t = inp.value.trim();
    if (!t && campo === 'pagamento') return aplicar('');
    const v = t ? lerData(t, sem.inicio) : '';
    if (!v){ if (!t && !c.id) { c[campo]=''; return; } inp.classList.add('erro'); return avisar('Não entendi a data. Escreva, por exemplo, 25 ou 25/12.',{ruim:true}); }
    aplicar(v);
  });
  nativo.addEventListener('change',()=>{ if (nativo.value && dt(nativo.value).getFullYear()>=2000) aplicar(nativo.value); });
  const cal = h('button',{class:'cal',type:'button',tabindex:'-1','aria-label':'Abrir calendário: '+rotulo,title:'Calendário',onclick:()=>{ nativo.value = c[campo] || sem.inicio; nativo.showPicker(); }});
  cal.innerHTML = '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="1.5" y="3" width="13" height="11.5" rx="1.5"/><path d="M1.5 6.5h13M5 1v3.5M11 1v3.5"/></svg>';
  return {inp, cx: h('div',{class:'dataCx'},inp,cal,nativo), aplicar};
}

function linhaConta(c, sem, nova){
  const tr = h('tr',{class:nova?'nova':''});
  let fila = Promise.resolve();
  const pintar = () => {
    if (nova) return;
    tr.className = c.pagamento ? 'paga' : (c.vencimento < hoje() ? 'vencida' : '');
    hojeBt.hidden = !!c.pagamento; pag.inp.hidden = !c.pagamento && document.activeElement !== pag.inp && !pag.inp.classList.contains('erro');
  };
  const salvar = () => {
    if (nova) return;
    if (!c.descricao.trim() || !c.vencimento) return;
    pintar(); totais(); quandoSoltar(desenharLado);
    const foto = {...c};
    fila = fila.then(()=>api('PUT','/api/conta',foto)).then(estadoBackup).catch(falha);
    pendente = fila;
  };
  const ven = campoData(c,'vencimento','Vencimento',sem,salvar,nova?'Ex.: 25':'');
  const pag = campoData(c,'pagamento','Pago em',sem,salvar,nova?'Se já pagou':'');
  const hojeBt = h('button',{class:'hoje',type:'button',title:'Marca como paga com a data de hoje',onclick:()=>{
    pag.inp.hidden=false; pag.aplicar(hoje());
    avisar(`“${c.descricao}” marcada como paga hoje.`,{rotulo:'Desfazer',acao:()=>{ pag.aplicar(''); pintar(); if (!tr.isConnected && est.aba === 'semanas') desenharSemanas(); }});
  }},'Paguei hoje');
  if (!nova) { pag.cx.prepend(hojeBt); pag.inp.addEventListener('blur',()=>setTimeout(pintar)); pag.inp.addEventListener('change',()=>setTimeout(pintar)); }
  const texto = (campo, rotulo, ph, extra) => {
    const i = h('input',{class:'t','aria-label':rotulo,placeholder:ph,value:c[campo],maxlength:'120',autocomplete:'off',...extra});
    i.addEventListener('change',()=>{
      const v = i.value.trim();
      if (!v && campo === 'descricao' && !nova){ i.value = c.descricao; return avisar('A conta precisa de um nome.',{ruim:true}); }
      if (v !== c[campo]){ c[campo] = v; salvar(); }
    });
    return i;
  };
  const des = texto('descricao','Conta', nova?'O que está sendo pago':'', {list:'nomes'});
  const det = texto('detalhe','Detalhe', nova?'Ex.: casa 12':'');
  const fmt = v => v === null ? '' : (v/100).toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2});
  const val = h('input',{class:'t',inputmode:'decimal','aria-label':'Valor',placeholder:nova?'0,00':'sem valor',value:fmt(c.valor),autocomplete:'off'});
  val.addEventListener('focus',()=>val.select());
  val.addEventListener('change',()=>{
    const v = lerValor(val.value);
    if (v === undefined){ val.classList.add('erro'); return avisar('Não entendi o valor. Escreva, por exemplo, 82,05.',{ruim:true}); }
    val.classList.remove('erro'); val.value = fmt(v);
    if (v !== c.valor){ c.valor = v; salvar(); }
  });
  let indo = false;
  const incluir = async () => {
    for (const i of [ven.inp,des,det,pag.inp,val]) i.dispatchEvent(new Event('change'));
    if (tr.querySelector('.erro')) return tr.querySelector('.erro').focus();
    if (!c.descricao){ des.focus(); return avisar('Escreva o que está sendo pago.',{ruim:true}); }
    if (!c.vencimento){ ven.inp.focus(); return avisar('Coloque a data de vencimento.',{ruim:true}); }
    if (indo) return; indo = true;
    try { poeEm(est.contas, await api('PUT','/api/conta',c)); desenharSemanas(); estadoBackup(); $('tr.nova input').focus(); $('tr.nova').scrollIntoView({block:'nearest'}); }
    catch(e){ falha(e); } finally { indo = false; }
  };
  const excluir = async () => {
    try {
      await fila; await api('DELETE','/api/conta?id='+encodeURIComponent(c.id));
      est.contas = est.contas.filter(x => x.id !== c.id); desenharSemanas(); estadoBackup();
      avisar(`“${c.descricao}” foi excluída.`,{rotulo:'Desfazer',acao:async()=>{ try{ await api('PUT','/api/conta',c); poeEm(est.contas, c); est.sel=c.semana; irPara('semanas'); }catch(e){falha(e);} }});
    } catch(e){ falha(e); }
  };
  tr.addEventListener('keydown',e=>{
    if (e.key !== 'Enter' || e.target.tagName !== 'INPUT') return;
    e.preventDefault();
    if (nova) return incluir();
    const i = [...tr.querySelectorAll('input.t')].indexOf(e.target), prox = tr.nextElementSibling;
    e.target.blur();
    const alvo = prox && prox.querySelectorAll('input.t')[i]; if (alvo && !alvo.hidden) alvo.focus();
  });
  tr.append(h('td',{class:'c1'},ven.cx),h('td',{class:'c2'},des),h('td',{class:'c3'},det),h('td',{class:'c4'},pag.cx),h('td',{class:'c5'},val),
    h('td',{class:'c6'}, nova ? h('button',{class:'add',title:'Incluir conta','aria-label':'Incluir conta',onclick:incluir},'+') : h('button',{class:'x',title:'Excluir conta','aria-label':'Excluir '+c.descricao,onclick:excluir},'×')));
  if (!nova) pintar();
  return tr;
}

function totais(){
  const cx = $('.totais'); if (!cx) return;
  const t = somas(contasDe(est.sel));
  cx.replaceChildren(
    h('div',{class:'grande'},h('span',{},'Total da semana'),h('span',{},reais(t.total))),
    h('div',{},h('span',{},'Já pago'),h('span',{},reais(t.pago))),
    h('div',{class:t.total-t.pago?'falta':''},h('span',{},'Falta pagar'),h('span',{},reais(t.total-t.pago))),
    t.semValor ? h('div',{class:'falta'},h('span',{},plural(t.semValor,'conta ainda sem valor','contas ainda sem valor'))) : '');
}

function desenharSemanas(){
  const rol = $('.folha') ? $('.folha').scrollTop : 0;
  const s = est.semanas.find(x => x.id === est.sel);
  if (s) est.lista = s.lista;
  const folha = h('section',{class:'folha'});
  tela.replaceChildren(h('div',{class:'comAbas'}, barraAbas(), h('div',{class:'semanas'}, h('aside',{class:'lado'}), folha)));
  desenharLado();
  if (!s){
    folha.append(h('div',{class:'vazio'},h('h1',{},est.listas.length>1 ? `Comece pela primeira semana de “${est.listas.find(l=>l.id===est.lista).nome}”` : 'Comece pela primeira semana'),h('p',{class:'sub'},'Escolha os dias, por exemplo de segunda a sexta, e lance as contas.'),h('button',{class:'bt forte',onclick:()=>editarSemana()},'+ Nova semana')));
    return;
  }
  const nomes = [...new Map(est.contas.filter(c => (est.semanas.find(x=>x.id===c.semana)||{}).lista === s.lista).map(c => [c.descricao.toLowerCase(), c.descricao])).values()].sort((a,b)=>a.localeCompare(b,'pt-BR'));
  const sx = encodeURIComponent(s.id);
  folha.append(
    h('div',{class:'cabFolha'},
      h('div',{}, h('h1',{},nomeSemana(s)), h('p',{class:'sub'}, s.titulo || `de ${diaTxt[dt(s.inicio).getDay()]} a ${diaTxt[dt(s.fim).getDay()]}`)),
      h('div',{class:'linhaBt'},
        h('button',{class:'bt',onclick:()=>editarSemana(s)},'Mudar datas'),
        h('button',{class:'bt',onclick:()=>copiarSemana(s)},'Copiar semana'),
        h('button',{class:'bt',onclick:()=>baixar('/baixar/semana?tipo=pdf&id='+sx)},'Gerar PDF'),
        h('button',{class:'bt',onclick:()=>baixar('/baixar/semana?tipo=xlsx&id='+sx)},'Gerar Excel'))),
    h('div',{class:'rola'},h('table',{class:'grade'},
      h('thead',{},h('tr',{},h('th',{class:'c1'},'Vencimento'),h('th',{class:'c2'},'Conta'),h('th',{class:'c3'},'Detalhe'),h('th',{class:'c4'},'Pago em'),h('th',{class:'c5 dir'},'Valor (R$)'),h('th',{class:'c6'}))),
      h('tbody',{}, contasDe(s.id).map(c => linhaConta(c,s,false)),
        linhaConta({id:'',semana:s.id,vencimento:'',descricao:'',detalhe:'',pagamento:'',valor:null},s,true)))),
    h('datalist',{id:'nomes'},nomes.map(n=>h('option',{value:n}))),
    h('p',{class:'dica'},'Para incluir, preencha a última linha e aperte Enter. Para corrigir, clique em cima e escreva: salva sozinho.'),
    h('div',{class:'totais'}));
  totais(); folha.scrollTop = rol;
}

function barraAbas(){
  const troca = id => { est.lista = id; est.sel = null; escolherSemana(); desenharSemanas(); };
  return h('div',{class:'abas'},
    est.listas.map(l => h('button',{class:l.id===est.lista?'ativo':'','aria-current':l.id===est.lista?'true':null,title:l.id===est.lista?'Clique para mudar o nome ou excluir':null,onclick:()=>l.id===est.lista?editarAba(l):troca(l.id)},l.nome)),
    h('button',{class:'mais',onclick:()=>editarAba()},'+ Nova aba'));
}
function editarAba(l){
  const n = h('input',{value:l?l.nome:'',maxlength:'40',autocomplete:'off',placeholder:'Ex.: Orlando'}), err = h('p',{class:'errTxt',role:'alert'});
  const ok = async () => { try {
    const r = await api('PUT','/api/lista',{id:l?l.id:'',nome:n.value});
    if (l) l.nome = r.nome; else { poeEm(est.listas, r); est.lista = r.id; est.sel = null; escolherSemana(); }
    janela.close(); desenharSemanas(); estadoBackup();
  } catch(e){ err.textContent = e.message[0].toUpperCase()+e.message.slice(1); } };
  const ss = l ? est.semanas.filter(s => s.lista === l.id) : [], nc = est.contas.filter(c => ss.some(s => s.id === c.semana)).length;
  dialogo(h('form',{onsubmit:e=>{e.preventDefault();ok();}},h('h2',{},l?'Editar aba':'Nova aba'),
    l?null:h('p',{class:'sub'},'Cada aba tem as suas semanas e os seus totais, sem misturar com as outras.'),
    h('label',{class:'campo',style:'margin-top:14px'},'Nome da pessoa ou do assunto',n),err,
    h('div',{class:'fim'},
      l && est.listas.length>1 ? h('button',{type:'button',class:'bt liso',style:'margin-right:auto;color:var(--verm)',onclick:()=>confirmar(`Excluir a aba “${l.nome}”?`, ss.length?`Serão apagadas ${plural(ss.length,'semana','semanas')} e ${plural(nc,'conta','contas')} desta aba.`:'Esta aba está vazia.','Excluir aba',async()=>{
        try{ await api('DELETE','/api/lista?id='+encodeURIComponent(l.id)); est.sel=null; est.lista=null; if (est.rel.lista===l.id) est.rel.lista=''; await carregar(); desenharSemanas(); estadoBackup(); avisar('Aba excluída.'); }catch(e){falha(e);} })},'Excluir aba') : null,
      h('button',{type:'button',class:'bt',onclick:()=>janela.close()},'Cancelar'),h('button',{class:'bt forte'},l?'Salvar':'Criar aba'))));
  n.focus(); n.select();
}
/* copiar as contas de uma semana para outra (ex.: novembro para dezembro) */
function maisMeses(x, n){
  const d = dt(x), alvo = new Date(d.getFullYear(), d.getMonth() + n + 1, 0);
  return iso(new Date(alvo.getFullYear(), alvo.getMonth(), Math.min(d.getDate(), alvo.getDate())));
}
const mesesEntre = (a, b) => (dt(b).getFullYear() - dt(a).getFullYear()) * 12 + dt(b).getMonth() - dt(a).getMonth();
// "2 de 10" vira "3 de 10"; devolve null quando a parcela já era a última
function proximaParcela(detalhe){
  const m = detalhe.match(/(\d+)\s*(de|\/)\s*(\d+)/i);
  if (!m) return detalhe;
  const n = +m[1] + 1, total = +m[3];
  if (n > total) return null;
  return detalhe.slice(0, m.index) + `${n} ${m[2]} ${m[3]}` + detalhe.slice(m.index + m[0].length);
}
function copiarSemana(s){
  const contas = contasDe(s.id);
  if (!contas.length) return avisar('Esta semana ainda não tem contas para copiar.', {ruim:true});
  const outras = ordenadas().filter(x => x.id !== s.id).reverse();
  const novaIni = maisMeses(s.inicio, 1), novaFim = maisMeses(s.fim, 1);
  const destino = h('select',{},
    h('option',{value:'nova'},`Uma semana nova: ${nomeSemana({inicio:novaIni,fim:novaFim})}`),
    outras.map(x => h('option',{value:x.id},nomeSemana(x))));
  const a = h('input',{type:'date',value:novaIni}), b = h('input',{type:'date',value:novaFim});
  const datas = h('div',{class:'par'},h('label',{class:'campo'},'Primeiro dia',a),h('label',{class:'campo'},'Último dia',b));
  const mover = h('input',{type:'checkbox',checked:true}), valores = h('input',{type:'checkbox',checked:true}), parcelas = h('input',{type:'checkbox',checked:true});
  const marcas = contas.map(c => { const x = h('input',{type:'checkbox',checked:true}); return [c, x, h('label',{class:'marcar',style:'margin:6px 0 0'},x,`${br(c.vencimento).slice(0,5)}  ${c.descricao}${c.detalhe?` (${c.detalhe})`:''}${c.valor===null?'':' · '+reais(c.valor)}`)]; });
  const inicioDestino = () => destino.value === 'nova' ? a.value : est.semanas.find(x => x.id === destino.value).inicio;
  const explica = h('p',{class:'sub',style:'margin-top:4px'});
  const ver = () => { datas.hidden = destino.value !== 'nova'; const n = inicioDestino() ? mesesEntre(s.inicio, inicioDestino()) : 0; explica.textContent = n > 0 ? `Os vencimentos andam ${n === 1 ? '1 mês' : n + ' meses'} (${br(contas[0].vencimento).slice(0,5)} vira ${br(maisMeses(contas[0].vencimento, n)).slice(0,5)}).` : 'Os vencimentos ficam nas mesmas datas.'; };
  destino.addEventListener('change',ver); a.addEventListener('change',()=>{ if (a.value) b.value = maisMeses(novaFim, mesesEntre(novaIni, a.value)); ver(); }); ver();
  formConta(`Copiar ${nomeSemana(s,true)}`, 'As contas vão sem a data de pagamento, para você marcar quando pagar.', [
    h('label',{class:'campo'},'Para onde',destino), datas,
    h('label',{class:'marcar'},mover,'Passar os vencimentos para o mês da semana de destino'), explica,
    h('label',{class:'marcar',style:'margin-top:8px'},valores,'Manter os valores (depois é só corrigir o que mudou)'),
    h('label',{class:'marcar',style:'margin-top:8px'},parcelas,'Avançar as parcelas (2 de 10 vira 3 de 10; a última não é copiada)'),
    h('div',{class:'sec',style:'margin-top:16px'},h('h2',{},'Quais contas'),h('div',{style:'max-height:190px;overflow:auto'},marcas.map(m=>m[2])))],
    'Copiar', false, async()=>{
      const escolhidas = marcas.filter(m => m[1].checked).map(m => m[0]);
      if (!escolhidas.length) throw new Error('marque pelo menos uma conta');
      let alvo;
      if (destino.value === 'nova'){
        alvo = await api('PUT','/api/semana',{id:'',inicio:a.value,fim:b.value,titulo:'',lista:s.lista});
        poeEm(est.semanas, alvo);
      } else alvo = est.semanas.find(x => x.id === destino.value);
      const n = mover.checked ? mesesEntre(s.inicio, alvo.inicio) : 0;
      let feitas = 0, ultimas = 0;
      for (const c of escolhidas){
        const detalhe = parcelas.checked ? proximaParcela(c.detalhe) : c.detalhe;
        if (detalhe === null){ ultimas++; continue; }
        poeEm(est.contas, await api('PUT','/api/conta',{id:'',semana:alvo.id,vencimento:maisMeses(c.vencimento,n),descricao:c.descricao,detalhe,pagamento:'',valor:valores.checked?c.valor:null}));
        feitas++;
      }
      est.sel = alvo.id; est.ano = +alvo.inicio.slice(0,4); desenharSemanas(); estadoBackup();
      avisar(`${plural(feitas,'conta copiada','contas copiadas')}` + (ultimas ? `. ${plural(ultimas,'parcela terminou','parcelas terminaram')} e não ${ultimas===1?'foi':'foram'} copiada${ultimas===1?'':'s'}.` : '.'));
    });
}

function editarSemana(s){
  let ini, fim;
  if (s) [ini,fim] = [s.inicio,s.fim];
  else {
    const o = ordenadas();
    let d = dt(o.length ? mais(o[o.length-1].fim,1) : hoje());
    if (o.length) while (d.getDay() !== 1) d.setDate(d.getDate()+1);
    else d.setDate(d.getDate() - (d.getDay()+6)%7);
    ini = iso(d); fim = mais(ini,4);
  }
  const a = h('input',{type:'date',value:ini,min:'2000-01-01',max:'2099-12-31'}), b = h('input',{type:'date',value:fim,min:'2000-01-01',max:'2099-12-31'});
  const ab = h('select',{},est.listas.map(l=>h('option',{value:l.id,selected:l.id===est.lista},l.nome)));
  const t = h('input',{value:s?s.titulo:'',maxlength:'80',placeholder:'Ex.: Pagamentos do Natal'});
  const prev = h('p',{class:'bom'}), err = h('p',{class:'errTxt',role:'alert'});
  const ver = () => {
    const ok = a.value && b.value && b.value >= a.value;
    prev.textContent = ok ? `${nomeSemana({inicio:a.value,fim:b.value})} (${diaTxt[dt(a.value).getDay()]} a ${diaTxt[dt(b.value).getDay()]})` : '';
  };
  a.addEventListener('change',()=>{ if (!s && a.value) b.value = mais(a.value,4); ver(); }); b.addEventListener('change',ver); ver();
  const ok = async () => {
    try {
      const r = await api('PUT','/api/semana',{id:s?s.id:'',inicio:a.value,fim:b.value,titulo:t.value,lista:ab.value});
      if (s) Object.assign(s,r); else poeEm(est.semanas, r);
      est.sel = r.id; est.ano = +r.inicio.slice(0,4); janela.close(); desenharSemanas(); estadoBackup();
      if (!s) $('tr.nova input').focus();
    } catch(e){ err.textContent = e.message; }
  };
  dialogo(h('form',{onsubmit:e=>{e.preventDefault();ok();}},
    h('h2',{},s?'Mudar datas da semana':'Nova semana'), prev,
    h('div',{class:'par'},h('label',{class:'campo'},'Primeiro dia',a),h('label',{class:'campo'},'Último dia',b)),
    h('label',{class:'campo'},'Descrição (opcional)',t), est.listas.length>1?h('label',{class:'campo',style:'margin-top:14px'},'Aba',ab):null, err,
    h('div',{class:'fim'},
      s ? h('button',{type:'button',class:'bt liso',style:'margin-right:auto;color:var(--verm)',onclick:()=>{
        const n = contasDe(s.id).length;
        confirmar('Excluir esta semana?', n ? `A semana de ${nomeSemana(s)} e ${n===1?'a conta':'as '+n+' contas'} dela serão apagadas.` : `A semana de ${nomeSemana(s)} será apagada.`, 'Excluir semana', async()=>{
          try{ await api('DELETE','/api/semana?id='+encodeURIComponent(s.id)); est.sel=null; await carregar(); desenharSemanas(); estadoBackup(); avisar('Semana excluída.'); }catch(e){falha(e);} });
      }},'Excluir semana') : null,
      h('button',{type:'button',class:'bt',onclick:()=>janela.close()},'Cancelar'),
      h('button',{class:'bt forte'},s?'Salvar':'Criar semana'))));
}

/* ---------- lembretes ---------- */
const abertos = () => est.lembretes.filter(l => !l.feito).sort((a,b) => a.data < b.data ? -1 : a.data > b.data ? 1 : 0);
const contasAgora = () => { const a = mais(hoje(),1); return est.contas.filter(c => !c.pagamento && c.vencimento <= a).sort((x,y) => x.vencimento < y.vencimento ? -1 : 1); };
function contarAvisos(){
  const a = mais(hoje(),1), n = abertos().filter(l => l.data <= a).length + contasAgora().length, e = $('#conta');
  e.hidden = !n; e.textContent = n; e.title = plural(n,'aviso para agora','avisos para agora');
}
function quandoTxt(d){
  const t = hoje();
  return d === t ? h('b',{class:'mau'},'Hoje') : d === mais(t,1) ? h('b',{class:'mau'},'Amanhã') : d < t ? h('b',{style:'color:var(--verm)'},'Atrasado') : h('b',{},br(d));
}
const regra = l => `${br(l.data)}, ${diaTxt[dt(l.data).getDay()]}` + (l.mensal ? `. Repete todo mês${l.ate ? ' até '+br(l.ate) : ''}` : '');
function desenharLembretes(){
  contarAvisos();
  const a = mais(hoje(),1), ab = abertos(), cs = contasAgora(), feitos = est.lembretes.filter(l => l.feito).sort((x,y) => x.feito < y.feito ? 1 : -1);
  const trocar = l => { const i = est.lembretes.findIndex(x => x.id === l.id); if (i < 0) est.lembretes.push(l); else est.lembretes[i] = l; desenharLembretes(); estadoBackup(); };
  const voltar = antes => async () => { try { trocar(await api('PUT','/api/lembrete',antes)); } catch(e){ falha(e); } };
  const feito = l => async () => { try {
    const n = await api('POST','/api/lembrete/feito?id='+encodeURIComponent(l.id)); trocar(n);
    avisar(n.feito ? 'Lembrete concluído.' : `Feito. O próximo é em ${br(n.data)}.`,{rotulo:'Desfazer',acao:voltar(l)});
  } catch(e){ falha(e); } };
  const linha = l => h('div',{class:'lemb'},quandoTxt(l.data),h('div',{class:'oque'},l.texto,h('small',{},regra(l))),
    h('div',{class:'linhaBt'},h('button',{class:'bt',onclick:()=>editarLembrete(l,trocar)},'Editar'),h('button',{class:'bt forte',onclick:feito(l)},'Feito')));
  const linhaC = c => h('div',{class:'lemb'},quandoTxt(c.vencimento),h('div',{class:'oque'},'Pagar '+c.descricao+(c.detalhe?` (${c.detalhe})`:'')+(est.listas.length>1?`, em ${(est.listas.find(l=>l.id===(est.semanas.find(s=>s.id===c.semana)||{}).lista)||{}).nome}`:''),h('small',{},`Vence em ${br(c.vencimento)}, ${c.valor===null?'sem valor':reais(c.valor)}`)),
    h('div',{class:'linhaBt'},h('button',{class:'bt',onclick:()=>{est.sel=c.semana;est.ano=+est.semanas.find(s=>s.id===c.semana).inicio.slice(0,4);irPara('semanas');}},'Abrir semana')));
  const agora = ab.filter(l => l.data <= a), depois = ab.filter(l => l.data > a);
  tela.replaceChildren(h('div',{class:'pag'},
    h('div',{class:'cabFolha'},h('div',{},h('h1',{},'Lembretes'),h('p',{class:'sub'},'Os avisos aparecem aqui, e no número ao lado de Lembretes, um dia antes e no dia.')),
      h('button',{class:'bt forte',onclick:()=>editarLembrete(null,trocar)},'+ Novo lembrete')),
    h('div',{class:'bloco'},h('h2',{},'Para agora'), agora.length+cs.length ? [agora.map(linha),cs.map(linhaC)] : h('p',{class:'sub'},'Nada para hoje nem para amanhã.')),
    h('div',{class:'bloco'},h('h2',{},'Próximos'), depois.length ? depois.map(linha) : h('p',{class:'sub'},'Nenhum lembrete marcado. As contas em aberto já avisam sozinhas, não precisa criar lembrete para elas.')),
    feitos.length ? h('div',{class:'bloco'},h('h2',{},'Concluídos'),feitos.slice(0,30).map(l=>h('div',{class:'lemb'},h('b',{},br(l.feito)),h('div',{class:'oque'},l.texto),h('button',{class:'bt',onclick:voltar({...l,feito:''})},'Reabrir')))) : ''));
}
function editarLembrete(l, trocar){
  const tx = h('input',{value:l?l.texto:'',maxlength:'160',placeholder:'Ex.: pegar o boleto do condomínio'});
  const da = h('input',{type:'date',value:l?l.data:mais(hoje(),1),min:'2000-01-01',max:'2099-12-31'});
  const ate = h('input',{type:'date',value:l?l.ate:'',min:'2000-01-01',max:'2099-12-31'});
  const me = h('input',{type:'checkbox',checked:!!(l&&l.mensal)}), cAte = h('label',{class:'campo',style:'margin-top:14px'},'Repetir até (deixe vazio se não tem fim)',ate);
  const ver = () => { cAte.hidden = !me.checked; }; me.addEventListener('change',ver); ver();
  const err = h('p',{class:'errTxt',role:'alert'});
  const ok = async () => { try {
    const mesmo = l && l.mensal && l.data === da.value;
    const n = await api('PUT','/api/lembrete',{id:l?l.id:'',texto:tx.value,data:da.value,mensal:me.checked,dia:mesmo?l.dia:0,ate:ate.value,feito:''});
    janela.close(); trocar(n); if (!l) avisar('Lembrete criado.');
  } catch(e){ err.textContent = e.message; } };
  dialogo(h('form',{onsubmit:e=>{e.preventDefault();ok();}},h('h2',{},l?'Editar lembrete':'Novo lembrete'),
    h('label',{class:'campo',style:'margin-top:14px'},'Lembrar de',tx),h('label',{class:'campo',style:'margin-top:14px'},'Dia',da),
    h('label',{class:'marcar'},me,'Repetir todo mês neste dia'),cAte,err,
    h('div',{class:'fim'},
      l ? h('button',{type:'button',class:'bt liso',style:'margin-right:auto;color:var(--verm)',onclick:async()=>{ try{
        await api('DELETE','/api/lembrete?id='+encodeURIComponent(l.id)); est.lembretes = est.lembretes.filter(x=>x.id!==l.id); janela.close(); desenharLembretes(); estadoBackup();
        avisar('Lembrete excluído.',{rotulo:'Desfazer',acao:async()=>{try{trocar(await api('PUT','/api/lembrete',l));}catch(e){falha(e);}}});
      }catch(e){err.textContent=e.message;} }},'Excluir') : null,
      h('button',{type:'button',class:'bt',onclick:()=>janela.close()},'Cancelar'),h('button',{class:'bt forte'},'Salvar'))));
  tx.focus();
}

/* ---------- relatórios ---------- */
function periodo(){
  const r = est.rel;
  if (r.modo === 'mes') return [`${r.ano}-${p2(r.mes+1)}-01`, iso(new Date(r.ano,r.mes+1,0))];
  if (r.modo === 'ano') return [`${r.ano}-01-01`,`${r.ano}-12-31`];
  return [r.de,r.ate];
}
function desenharRelatorios(){
  const r = est.rel;
  if (!r.ano){ const d = new Date(); r.ano = d.getFullYear(); r.mes = d.getMonth(); }
  const modo = (m,t) => h('button',{class:r.modo===m?'ativo':'','aria-pressed':String(r.modo===m),onclick:()=>{ if(m==='periodo'&&r.modo!=='periodo')[r.de,r.ate]=periodo(); r.modo=m; desenharRelatorios(); }},t);
  const passo = n => { if (r.modo==='mes'){ const d = new Date(r.ano,r.mes+n,1); r.ano=d.getFullYear(); r.mes=d.getMonth(); } else r.ano += n; desenharRelatorios(); };
  let quando;
  if (r.modo === 'periodo'){
    const de = h('input',{type:'date',value:r.de,onchange:e=>{r.de=e.target.value;buscarRel();}}), ate = h('input',{type:'date',value:r.ate,onchange:e=>{r.ate=e.target.value;buscarRel();}});
    quando = [h('label',{class:'campo'},'De',de),h('label',{class:'campo'},'Até',ate)];
  } else {
    const anos = []; const atual = new Date().getFullYear();
    const todos = est.contas.flatMap(c=>[c.vencimento,c.pagamento]).filter(Boolean).map(x=>+x.slice(0,4));
    for (let a = Math.min(r.ano,atual-1,...todos); a <= Math.max(r.ano,atual+1,...todos); a++) anos.push(a);
    quando = h('div',{class:'campo'},h('span',{},r.modo==='mes'?'Qual mês':'Qual ano'),h('div',{class:'linhaBt'},
      h('button',{class:'passo','aria-label':'Anterior',onclick:()=>passo(-1)},'‹'),
      r.modo==='mes' ? h('select',{'aria-label':'Mês',onchange:e=>{r.mes=+e.target.value;desenharRelatorios();}},MESES.map((m,i)=>h('option',{value:String(i),selected:i===r.mes},m))) : null,
      h('select',{'aria-label':'Ano',onchange:e=>{r.ano=+e.target.value;desenharRelatorios();}},anos.map(a=>h('option',{value:String(a),selected:a===r.ano},String(a)))),
      h('button',{class:'passo','aria-label':'Próximo',onclick:()=>passo(1)},'›')));
  }
  let tmo;
  tela.replaceChildren(h('div',{class:'pag'},
    h('div',{class:'filtros'},
      h('div',{class:'campo'},h('span',{},'Ver por'),h('div',{class:'seg'},modo('mes','Mês'),modo('ano','Ano'),modo('periodo','Período'))),
      quando,
      est.listas.length>1 ? h('label',{class:'campo'},'Aba',h('select',{onchange:e=>{r.lista=e.target.value;buscarRel();}},h('option',{value:'',selected:!r.lista},'Todas juntas'),est.listas.map(l=>h('option',{value:l.id,selected:l.id===r.lista},l.nome)))) : null,
      h('label',{class:'campo'},'Contar pela',h('select',{onchange:e=>{r.base=e.target.value;buscarRel();}},
        h('option',{value:'pagamento',selected:r.base==='pagamento'},'data em que paguei'),h('option',{value:'vencimento',selected:r.base==='vencimento'},'data de vencimento'))),
      h('label',{class:'campo'},'Só uma conta',h('input',{type:'search',placeholder:'Ex.: luz',value:r.busca,oninput:e=>{r.busca=e.target.value;clearTimeout(tmo);tmo=setTimeout(buscarRel,250);}}))),
    h('div',{id:'resRel'})));
  buscarRel();
}
let vezRel = 0;
async function buscarRel(){
  const cx = $('#resRel'), r = est.rel, [de,ate] = periodo(), vez = ++vezRel;
  const q = new URLSearchParams({de,ate,base:r.base,busca:r.busca.trim(),lista:est.listas.length>1?r.lista:''}).toString();
  let x;
  await pendente;
  try { x = await api('GET','/api/relatorio?'+q); } catch(e){ if (vez===vezRel) cx.replaceChildren(h('p',{class:'nota'},e.message)); return; }
  if (vez !== vezRel || !cx.isConnected) return;
  const pg = r.base === 'pagamento';
  const tab = (col,g,fn) => h('table',{},h('thead',{},h('tr',{},h('th',{},col),h('th',{class:'cen'},'Contas'),h('th',{class:'dir'},'Total'))),
    h('tbody',{},g.map(i=>h('tr',{},h('td',{},fn?h('button',{class:'link',onclick:()=>fn(i)},i.nome):i.nome),h('td',{class:'cen'},String(i.qtd)),h('td',{class:'dir'},reais(i.total)))),
      h('tr',{class:'soma'},h('td',{},'Total'),h('td',{class:'cen'},String(x.itens.length)),h('td',{class:'dir'},reais(x.total)))));
  const verSemana = i => { est.sel = i.id; est.ano = +est.semanas.find(s=>s.id===i.id).inicio.slice(0,4); irPara('semanas'); };
  const verMes = i => { r.modo='mes'; r.ano=+i.id.slice(0,4); r.mes=+i.id.slice(5)-1; desenharRelatorios(); };
  const tem = x.itens.length > 0;
  cx.replaceChildren(
    h('div',{class:'resumo'},
      h('div',{},h('p',{class:'sub'},`${pg?'Total pago':'Total das contas'}${x.aba?' em '+x.aba:''}: ${x.titulo}${x.busca?` (só “${x.busca}”)`:''}`),h('p',{class:'num'},reais(x.total)),
        pg ? null : h('p',{},`Já pago ${reais(x.pago)}, em aberto ${reais(x.aberto)}`)),
      h('div',{class:'linhaBt'},h('button',{class:'bt',disabled:!tem,onclick:()=>baixar('/baixar/relatorio?tipo=pdf&'+q)},'Gerar PDF'),h('button',{class:'bt',disabled:!tem,onclick:()=>baixar('/baixar/relatorio?tipo=xlsx&'+q)},'Gerar Excel'))),
    x.foraQtd ? h('div',{class:'nota'},h('span',{},`${plural(x.foraQtd,'conta vence','contas vencem')} neste período e ${x.foraQtd===1?'está':'estão'} sem a data de pagamento (${reais(x.foraTotal)}). ${x.foraQtd===1?'Ela não entra':'Elas não entram'} neste total.`),h('button',{class:'bt',onclick:()=>{r.base='vencimento';desenharRelatorios();}},'Ver pelo vencimento')) : '',
    tem ? h('div',{},
      x.porMes.length>1 ? h('div',{class:'sec'},h('h2',{},'Mês a mês'),tab('Mês',x.porMes,verMes)) : null,
      x.porLista.length>1 ? h('div',{class:'sec'},h('h2',{},'Por aba'),tab('Aba',x.porLista,i=>{r.lista=i.id;desenharRelatorios();})) : null,
      h('div',{class:'duas'},h('div',{class:'sec'},h('h2',{},'Por semana'),tab('Semana',x.porSemana,verSemana)),h('div',{class:'sec'},h('h2',{},'Por conta'),tab('Conta',x.porConta))),
      h('div',{class:'sec'},h('h2',{},'Todos os lançamentos'),h('div',{class:'rola'},h('table',{},h('thead',{},h('tr',{},h('th',{},'Vencimento'),h('th',{},'Conta'),h('th',{},'Detalhe'),h('th',{},'Pago em'),h('th',{class:'dir'},'Valor'))),
        h('tbody',{},x.itens.map(i=>h('tr',{},h('td',{},br(i.vencimento)),h('td',{},i.descricao),h('td',{},i.detalhe),h('td',{},i.pagamento?br(i.pagamento):h('span',{class:'mau'},'em aberto')),h('td',{class:'dir'},i.valor===null?'sem valor':reais(i.valor)))))))))
    : h('div',{class:'vazio',style:'margin:8vh auto'},h('p',{class:'sub'},'Nenhum lançamento para este filtro.')));
}

/* ---------- backup ---------- */
const chaveCopia = () => 'ultimaCopia:' + (D.espaco ? D.espaco.id : '');
const ultimaCopia = () => { try { return localStorage.getItem(chaveCopia()) || ''; } catch { return ''; } };
const diasDesde = s => s ? Math.floor((Date.now() - new Date(s)) / 864e5) : Infinity;
function estadoBackup(){
  if (!est.eu) return;
  contarAvisos();
  const b = $('#estadoBackup'), semRede = !navigator.onLine;
  let t = 'Tudo salvo', ruim = false;
  if (semRede){ t = D.pendente ? 'Sem internet: envia quando voltar' : 'Sem internet'; ruim = true; }
  else if (D.pendente) t = 'Salvando…';
  else if (estadoPasta === 'pedir'){ t = 'Ligar o backup'; ruim = true; }
  else if (estadoPasta === 'erro'){ t = 'Backup com problema'; ruim = true; }
  else if (est.contas.length && diasDesde(ultimaCopia()) > 7){ t = 'Faça uma cópia'; ruim = true; }
  b.textContent = t; b.classList.toggle('ruim', ruim);
}
addEventListener('online', estadoBackup); addEventListener('offline', estadoBackup);
async function baixarCopia(){
  await pendente;
  const d = new Date(), dia = `${d.getFullYear()}-${p2(d.getMonth()+1)}-${p2(d.getDate())}`;
  salvarArquivo(new Blob([copia()], {type:'application/json'}), `Copia dos pagamentos ${dia}.json`);
  try { localStorage.setItem(chaveCopia(), d.toISOString()); } catch {}
  estadoBackup(); if (est.aba === 'backup') desenharBackup();
}
/* backup automático no Drive: o computador grava uma cópia por dia numa pasta escolhida uma vez */
const temPasta = 'showDirectoryPicker' in window && !window.PagamentosAndroid;
let pastaBackup = null, estadoPasta = '', vezAuto = null;
const nomeAuto = /^Copia automatica dos pagamentos (\d{4}-\d{2}-\d{2})\.json$/;
function banco(){ return new Promise((ok, f) => { const r = indexedDB.open('pagamentos-local', 1); r.onupgradeneeded = () => r.result.createObjectStore('k'); r.onsuccess = () => ok(r.result); r.onerror = () => f(r.error); }); }
async function guardarPasta(h){ try { const d = await banco(); await new Promise((ok, f) => { const x = d.transaction('k','readwrite'); x.objectStore('k').put(h, 'pasta:' + D.espaco.id); x.oncomplete = ok; x.onerror = () => f(x.error); }); } catch {} }
async function lerPasta(){ try { const d = await banco(); return await new Promise(ok => { const r = d.transaction('k').objectStore('k').get('pasta:' + D.espaco.id); r.onsuccess = () => ok(r.result || null); r.onerror = () => ok(null); }); } catch { return null; } }
async function iniciarPasta(){
  if (!temPasta || !D.espaco) return;
  pastaBackup = pastaBackup || await lerPasta();
  if (!pastaBackup){ estadoPasta = ''; return estadoBackup(); }
  const p = await pastaBackup.queryPermission({mode:'readwrite'}).catch(() => 'denied');
  estadoPasta = p === 'granted' ? 'ok' : 'pedir';
  if (estadoPasta === 'ok') agendarCopiaAuto(1000);
  estadoBackup();
}
async function escolherPastaBackup(){
  try {
    pastaBackup = await window.showDirectoryPicker({id:'backup-pagamentos', mode:'readwrite'});
    await guardarPasta(pastaBackup); estadoPasta = 'ok';
    await copiaAuto();
    if (estadoPasta === 'ok') avisar('Backup automático ligado.');
  } catch(e){ if (e.name !== 'AbortError') falha(new Error('Não consegui usar essa pasta. Escolha outra.')); }
  if (est.aba === 'backup') desenharBackup();
}
async function liberarPasta(){
  const p = await pastaBackup.requestPermission({mode:'readwrite'}).catch(() => 'denied');
  estadoPasta = p === 'granted' ? 'ok' : 'pedir';
  if (estadoPasta === 'ok'){ await copiaAuto(); avisar('Backup automático ligado de novo.'); }
  estadoBackup(); if (est.aba === 'backup') desenharBackup();
}
function agendarCopiaAuto(ms = 5000){ if (estadoPasta !== 'ok') return; clearTimeout(vezAuto); vezAuto = setTimeout(copiaAuto, ms); }
async function copiaAuto(){
  if (!pastaBackup || estadoPasta !== 'ok' || !D.espaco) return;
  try {
    const d = new Date(), dia = iso(d);
    const f = await pastaBackup.getFileHandle(`Copia automatica dos pagamentos ${dia}.json`, {create:true});
    const w = await f.createWritable(); await w.write(copia()); await w.close();
    try { localStorage.setItem(chaveCopia(), d.toISOString()); localStorage.setItem('ultimaAuto:' + D.espaco.id, d.toISOString()); } catch {}
    for await (const [n] of pastaBackup.entries()){   // guarda os últimos 60 dias
      const m = n.match(nomeAuto); if (m && diasDesde(m[1] + 'T12:00:00') > 60) await pastaBackup.removeEntry(n).catch(() => {});
    }
    estadoPasta = 'ok';
  } catch(e){ estadoPasta = e.name === 'NotAllowedError' || e.name === 'SecurityError' ? 'pedir' : 'erro'; }
  estadoBackup();
}
function blocoAuto(){
  if (!temPasta) return h('div',{class:'bloco'},h('h2',{},'Backup automático'),
    h('p',{class:'sub'},'O backup automático no Drive é feito pelo computador. Aqui, use “Baixar cópia agora” quando quiser uma cópia extra.'));
  let u = ''; try { u = localStorage.getItem('ultimaAuto:' + D.espaco.id) || ''; } catch {}
  const quando = u ? `${br(iso(new Date(u)))} às ${new Date(u).toTimeString().slice(0,5)}` : '';
  const conteudo = !pastaBackup ? [
      h('p',{},'Escolha uma vez a pasta do Google Drive. Depois, sempre que o sistema estiver aberto neste computador, ele grava sozinho uma cópia por dia lá dentro e guarda os últimos 60 dias.'),
      h('p',{class:'sub',style:'margin-top:6px'},'Sugestão: G:\\Meu Drive\\Backup Pagamentos da Semana. Se o navegador perguntar, permita a edição e escolha “Permitir em todas as visitas”.'),
      h('div',{class:'linhaBt'},h('button',{class:'bt forte',onclick:escolherPastaBackup},'Escolher a pasta do Drive'))]
    : estadoPasta === 'pedir' ? [
      h('p',{class:'mau'},'O navegador pediu para confirmar o acesso à pasta. Clique no botão e permita, de preferência “em todas as visitas”.'),
      h('div',{class:'linhaBt'},h('button',{class:'bt forte',onclick:liberarPasta},'Continuar o backup automático'),h('button',{class:'bt',onclick:escolherPastaBackup},'Trocar pasta'))]
    : [h('p',{class:estadoPasta === 'erro' ? 'mau' : 'bom'}, estadoPasta === 'erro' ? 'Não consegui gravar na pasta. Confira se o Google Drive está aberto no computador, ou troque a pasta.' : `Ligado na pasta “${pastaBackup.name}”.` + (quando ? ` Última cópia: ${quando}.` : '')),
      h('div',{class:'linhaBt'},h('button',{class:'bt',onclick:async()=>{ await copiaAuto(); if (estadoPasta === 'ok') avisar('Cópia gravada.'); desenharBackup(); }},'Gravar uma cópia agora'),h('button',{class:'bt',onclick:escolherPastaBackup},'Trocar pasta'))];
  return h('div',{class:'bloco'},h('h2',{},'Backup automático no Drive'),conteudo);
}
function desenharBackup(){
  estadoBackup();
  const u = ultimaCopia(), semRede = !navigator.onLine;
  const arq = h('input',{type:'file',accept:'.json,application/json',hidden:true,onchange:async e=>{
    const f = e.target.files[0]; if (!f) return; const t = await f.text(); e.target.value = '';
    let dados; try { dados = lerCopia(t); } catch(x){ return falha(x); }
    perguntarTrazer(dados, f.name);
  }});
  tela.replaceChildren(h('div',{class:'pag'},h('h1',{},'Backup'),
    h('div',{class:'bloco'},h('h2',{},'Seus lançamentos ficam na nuvem'),
      h('p',{},'Tudo o que você lança fica guardado no Firebase, do Google, e aparece em todos os aparelhos em que você entrar. Sem internet, o aplicativo continua funcionando e envia quando a conexão voltar.'),
      h('p',{class:semRede || D.pendente ? 'mau' : 'bom',style:'margin-top:8px'}, semRede ? 'Sem internet agora: o que você lançar fica guardado neste aparelho até a conexão voltar.' : D.pendente ? 'Enviando as últimas mudanças…' : 'Tudo enviado para a nuvem.')),
    blocoAuto(),
    h('div',{class:'bloco'},h('h2',{},'Cópia de segurança'),
      h('p',{},'Se alguém apagar algo sem querer, a nuvem apaga para todos. A cópia é o que permite voltar atrás. Use este botão para uma cópia extra quando quiser.'),
      h('p',{class:diasDesde(u) > 7 ? 'mau' : 'bom',style:'margin-top:8px'}, u ? `Última cópia baixada neste aparelho: ${br(iso(new Date(u)))}` : 'Nenhuma cópia baixada neste aparelho ainda.'),
      h('div',{class:'linhaBt'},h('button',{class:'bt forte',onclick:baixarCopia},'Baixar cópia agora'))),
    h('div',{class:'bloco'},h('h2',{},'Trazer lançamentos de um arquivo'),
      h('p',{class:'sub'},'Use para trazer os lançamentos do programa do PC (o arquivo da pasta “Backup Pagamentos da Semana”, no Drive) ou para voltar a uma cópia.'),
      souDono() ? h('div',{class:'linhaBt'},h('button',{class:'bt',onclick:()=>arq.click()},'Escolher arquivo'),arq) : h('p',{class:'mau',style:'margin-top:8px'},'Só quem criou o sistema pode trazer arquivos.')),
    h('p',{class:'dica'},nomeProg()+', versão '+est.versao)));
}
function perguntarTrazer(dados, nome){
  const vazio = !est.contas.length && !est.semanas.length && !est.lembretes.length, umaAba = dados.listas.length === 1;
  const modo = h('select',{},h('option',{value:'trocar',selected:vazio},'Trocar tudo pelo que está no arquivo'),h('option',{value:'juntar',selected:!vazio},'Juntar, como aba nova'));
  const aba = h('input',{maxlength:'40',autocomplete:'off',placeholder:'Ex.: Jonata'});
  const cAba = h('label',{class:'campo',style:'margin-top:14px'},'Nome da aba nova',aba), aviso = h('p',{class:'mau',style:'margin-top:10px'});
  const ver = () => { cAba.hidden = modo.value !== 'juntar' || !umaAba; aviso.textContent = modo.value === 'trocar' && !vazio ? 'Atenção: isso apaga os lançamentos de agora em todos os aparelhos. Baixe uma cópia antes, se ainda não baixou.' : ''; };
  modo.addEventListener('change', ver); ver();
  formConta(`Trazer “${nome}”`, `O arquivo tem ${plural(dados.listas.length,'aba','abas')}, ${plural(dados.semanas.length,'semana','semanas')}, ${plural(dados.contas.length,'conta','contas')} e ${plural(dados.lembretes.length,'lembrete','lembretes')}.`,
    [h('label',{class:'campo'},'Como trazer',modo), cAba, aviso], 'Trazer', false, async()=>{
      if (modo.value === 'juntar' && umaAba && !aba.value.trim()) throw new Error('escreva o nome da aba nova');
      await trazer(dados, modo.value, aba.value);
      est.sel = null; est.lista = null; await carregar(); irPara('semanas'); avisar('Lançamentos trazidos.');
    });
}

/* ---------- logo com iniciais ---------- */
const nomeProg = () => (est.ini+' Sistema de Pagamentos').trim();
const VISTO = (x,y,r) => `<circle cx="${x}" cy="${y}" r="${r}" fill="#2f9e77" stroke="#17324d" stroke-width="5"/><path d="M${x-.44*r} ${y}l${.33*r} ${.33*r} ${.61*r}-${.67*r}" fill="none" stroke="#fff" stroke-width="${r*.28}" stroke-linecap="round" stroke-linejoin="round"/>`;
function logoSVG(ini, lado, fundo='#17324d'){
  ini = ini.replace(/[^\p{L}]/gu,'').slice(0,4); const curto = !ini || lado < 40;
  const dentro = curto
    ? '<path d="M14 10h52a4 4 0 0 1 4 4v72l-10-7-10 7-10-7-10 7-10-7-10 7V14a4 4 0 0 1 4-4z" fill="#fff"/><path d="M23 28h34M23 46h18" stroke="#8fa6bb" stroke-width="9"/>'+VISTO(68,62,23)
    : `<path d="M22 14h46a4 4 0 0 1 4 4v62l-9-6-9 6-9-6-9 6-9-6-9 6V18a4 4 0 0 1 4-4z" fill="#fff"/><text x="45" y="38" text-anchor="middle" font-family="'Segoe UI','Open Sans',system-ui,sans-serif" font-weight="700" font-size="${[34,27,21,16][ini.length-1]}" fill="#17324d">${ini}</text><path d="M28 48h24M28 58h14" stroke="#8fa6bb" stroke-width="5" stroke-linecap="round"/>`+VISTO(70,63,18);
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 96 96" width="${lado}" height="${lado}"><rect width="96" height="96" rx="21" fill="${fundo}"/>${dentro}</svg>`;
}
const svgURL = s => 'data:image/svg+xml,'+encodeURIComponent(s);
const logoImg = (ini, lado, fundo) => h('img',{src:svgURL(logoSVG(ini,Math.max(lado,40),fundo)),alt:'',width:lado,height:lado});
const marcaEl = lado => h('div',{class:'marca'},logoImg(est.ini,lado),nomeProg());
function pintarMarca(){ document.title = nomeProg(); $('#favicon').href = svgURL(logoSVG(est.ini,64)); $('#marca').replaceChildren(logoImg(est.ini,36,'#2d4864'),nomeProg()); }
async function desenhoPNG(ini, lado){
  const i = new Image(); i.src = svgURL(logoSVG(ini,lado)); await i.decode();
  const c = document.createElement('canvas'); c.width = c.height = lado; c.getContext('2d').drawImage(i,0,0,lado,lado); return c.toDataURL('image/png');
}
async function trocarLogo(ini){
  ini = ini.trim().toUpperCase();
  if (!/^\p{L}{0,4}$/u.test(ini)) throw new Error('use só letras, no máximo 4');
  est.ini = await trocarIniciais(ini); pintarMarca();
}
function editarLogo(){
  const i = h('input',{value:est.ini,maxlength:'4',autocomplete:'off',style:'text-transform:uppercase'}), v = h('div',{style:'display:flex;align-items:center;gap:16px;font-size:19px;font-weight:600'});
  const ver = () => { const t = i.value.trim().toUpperCase(); v.replaceChildren(logoImg(t,96),h('span',{},(t+' Sistema de Pagamentos').trim())); };
  i.addEventListener('input',ver); ver();
  formConta('Mudar o logo','',[v,h('label',{class:'campo'},'Iniciais (até 4 letras, ou vazio para ficar sem)',i)],'Salvar',false,async()=>{ await trocarLogo(i.value); avisar('Logo trocado.'); });
}

/* ---------- entrar, criar conta, recuperar senha ---------- */
function sairDaTela(){
  Object.assign(est,{eu:null,semanas:[],contas:[],lembretes:[],listas:[],sel:null,ano:0}); est.lista=null; est.rel = {lista:'',modo:'mes',ano:0,mes:0,de:'',ate:'',base:'pagamento',busca:''};
  $('.topo').hidden = true; $('#faixa').hidden = true; $('#avisos').replaceChildren(); if (janela.open) janela.close(); janela.replaceChildren();
}
const campoSenha = (rot, extra) => { const i = h('input',{type:'password',maxlength:'100',...extra}); return [i, h('label',{class:'campo'},rot,i)]; };
const campoEmail = (v='') => { const i = h('input',{type:'email',autocomplete:'username',maxlength:'120',value:v,inputmode:'email'}); return [i, h('label',{class:'campo'},'E-mail',i)]; };
function cartao(titulo, sub, campos, botao, enviar, ...pe){
  const err = h('p',{class:'errTxt',role:'alert'}), bt = h('button',{class:'bt forte'},botao);
  tela.replaceChildren(h('div',{class:'entrada'},h('form',{class:'cartao',onsubmit:async e=>{
    e.preventDefault(); err.textContent=''; bt.disabled=true;
    try { await enviar(); } catch(x){ err.textContent = x.message[0].toUpperCase()+x.message.slice(1); } finally { bt.disabled=false; }
  }},marcaEl(34),
    h('h1',{},titulo), sub ? h('p',{class:'sub'},sub) : null, campos, err, botao ? bt : null, h('div',{class:'pe'},pe))));
  const f = tela.querySelector('input'); if (f) f.focus();
}
const iguais = (a,b,n) => { if (a.value !== b.value) throw new Error(n+' não ficou igual nas duas vezes'); };
function telaAguarde(t){ tela.replaceChildren(h('div',{class:'entrada'},h('div',{class:'cartao'},marcaEl(34),h('p',{class:'sub',style:'margin-top:18px'},t)))); }
function telaEntrar(email=''){
  const [e,ce] = campoEmail(email), [s,cs] = campoSenha('Senha',{autocomplete:'current-password'});
  cartao('Entrar','',[ce,cs],'Entrar',async()=>{ await entrar(e.value, s.value).catch(x=>{ s.select(); throw x; }); },
    h('button',{type:'button',class:'bt liso',onclick:()=>telaCriar(e.value)},'Criar conta'),
    h('button',{type:'button',class:'bt liso',onclick:()=>telaEsqueci(e.value)},'Esqueci a senha'));
}
function telaCriar(email=''){
  const n = h('input',{maxlength:'40',autocomplete:'name'}), [e,ce] = campoEmail(email);
  const [a,ca] = campoSenha('Escolha uma senha',{autocomplete:'new-password'}), [b,cb] = campoSenha('Repita a senha',{autocomplete:'new-password'});
  cartao('Criar conta','Use um e-mail que você abre: vamos mandar um link para confirmar que é seu.',
    [h('label',{class:'campo'},'Seu nome',n), ce, ca, h('small',{},'Pelo menos 6 caracteres.'), cb],'Criar conta',async()=>{
      if (!n.value.trim()) throw new Error('escreva o seu nome');
      iguais(a,b,'a senha'); await criarConta(n.value, e.value, a.value);
    }, h('button',{type:'button',class:'bt liso',onclick:()=>telaEntrar(e.value)},'Já tenho conta'));
}
function telaEsqueci(email=''){
  const [e,ce] = campoEmail(email);
  cartao('Recuperar a senha','Escreva o seu e-mail. Vamos mandar um link para você criar uma senha nova.',[ce],'Mandar o link',async()=>{
    await esqueciSenha(e.value); telaEntrar(e.value);
    avisar('Se existir uma conta com esse e-mail, o link chega em alguns minutos. Olhe também no Spam.');
  }, h('button',{type:'button',class:'bt liso',onclick:()=>telaEntrar(e.value)},'Voltar'));
}
function telaConfirmar(){
  cartao('Confirme o seu e-mail',`Mandamos um link para ${usuario().email}. Abra o e-mail (olhe também no Spam), clique no link e depois volte aqui.`,[],'Já confirmei',async()=>{
    if (!(await conferirConfirmacao())) throw new Error('ainda não aparece como confirmado; clique no link do e-mail e tente de novo');
    aoEntrar(usuario());
  }, h('button',{type:'button',class:'bt liso',onclick:async()=>{ try { await reenviarConfirmacao(); avisar('E-mail mandado de novo.'); } catch(x){ falha(x); } }},'Mandar o e-mail de novo'),
     h('button',{type:'button',class:'bt liso',onclick:()=>sair()},'Sair'));
}
function telaComecar(){
  const u = usuario(), nome = (u.displayName || '').trim();
  const ic = h('input',{maxlength:'4',autocomplete:'off',style:'text-transform:uppercase'});
  const t = nome.split(/\s+/).filter(x=>x && !/^(d[aeo]s?|e)$/i.test(x)).map(x=>x[0]).join('').replace(/[^\p{L}]/gu,'').slice(0,3).toUpperCase();
  ic.value = t.length > 1 ? t : '';
  cartao(nome ? `Bem-vindo(a), ${nome.split(' ')[0]}!` : 'Bem-vindo(a)!', '', [
    h('div',{class:'bloco',style:'margin-top:16px'},h('h2',{},'Alguém vai te dar acesso?'),
      h('p',{},'Peça para quem criou o sistema adicionar este e-mail em “Quem tem acesso”:'),h('p',{class:'cam',style:'margin:6px 0 10px'},u.email),
      h('button',{type:'button',class:'bt',onclick:()=>aoEntrar(u)},'Já me adicionaram')),
    h('div',{class:'bloco'},h('h2',{},'Ou crie o seu próprio sistema'),
      h('p',{class:'sub'},'Você fica responsável por ele e escolhe quem mais pode entrar.'),
      h('label',{class:'campo',style:'margin-top:12px'},'Iniciais para o logo (pode mudar depois)',ic))],
    'Criar meu sistema', async()=>{ await criarEspaco(ic.value); aoEntrar(u); },
    h('button',{type:'button',class:'bt liso',onclick:()=>sair()},'Sair'));
}
function telaProblema(t){
  cartao('Não consegui abrir', t[0].toUpperCase()+t.slice(1)+'.', [], 'Tentar de novo', async()=>{ aoEntrar(usuario()); },
    h('button',{type:'button',class:'bt liso',onclick:()=>sair()},'Sair'));
}
let vezEntrada = 0;
async function aoEntrar(u){
  const vez = ++vezEntrada;
  sairDaTela();
  if (!u) return telaEntrar();
  if (!u.emailVerified) return telaConfirmar();
  telaAguarde('Abrindo os lançamentos…');
  const guardado = 'espaco:' + u.uid;
  let esp;
  try { esp = await acharEspaco(); if (esp) try { localStorage.setItem(guardado, esp.id); } catch {} }
  catch(e){ let id = ''; try { id = localStorage.getItem(guardado) || ''; } catch {} if (!id) return vez === vezEntrada && telaProblema(e.message); esp = {id}; }
  if (vez !== vezEntrada) return;
  if (!esp) return telaComecar();
  try { await assinar(esp); } catch(e){ return vez === vezEntrada && telaProblema(e.message); }
  if (vez !== vezEntrada) return;
  est.eu = {id:u.uid, nome:u.displayName || u.email, email:u.email};
  est.ini = D.espaco.iniciais || ''; pintarMarca();
  await carregar();
  $('#eu').textContent = est.eu.nome; $('.topo').hidden = false; irPara('semanas'); estadoBackup();
  pastaBackup = null; estadoPasta = ''; iniciarPasta();
}
function minhaConta(){
  const dono = souDono(), eu = usuario().email.toLowerCase(), lista = h('div',{});
  const pessoas = () => lista.replaceChildren(...D.espaco.membros.map(m => h('div',{class:'lemb',style:'grid-template-columns:1fr auto'},
    h('span',{class:'oque'}, m + (m === eu ? ' (você)' : '')),
    dono && m !== eu ? h('button',{class:'bt',onclick:()=>{ try { tirarPessoa(m); pessoas(); avisar('Acesso retirado.'); } catch(x){ falha(x); } }},'Tirar acesso') : '')));
  pessoas();
  const novo = h('input',{type:'email',placeholder:'email@exemplo.com','aria-label':'E-mail da pessoa',autocomplete:'off'});
  dialogo(h('h2',{},est.eu.nome), h('p',{class:'sub'}, usuario().email + (dono ? ' · criou este sistema' : '')),
    h('div',{class:'linhaBt',style:'margin-top:16px'},h('button',{class:'bt',onclick:pedirSenha},'Trocar minha senha'),
      dono ? h('button',{class:'bt',onclick:editarLogo},'Mudar o logo') : null),
    h('div',{class:'sec'},h('h2',{},'Quem tem acesso'),
      h('p',{class:'sub',style:'margin-bottom:6px'},'Essas pessoas veem e mexem em todas as abas.'), lista,
      dono ? h('form',{class:'linhaBt dar',onsubmit:e=>{ e.preventDefault(); try { adicionarPessoa(novo.value); novo.value=''; pessoas(); avisar('Pronto. A pessoa cria a conta com esse e-mail e já entra aqui.'); } catch(x){ falha(x); } }},
        novo, h('button',{class:'bt forte'},'Dar acesso')) : null),
    h('div',{class:'fim'},h('button',{class:'bt',onclick:()=>janela.close()},'Fechar'),h('button',{class:'bt forte',onclick:async()=>{ await pendente; await sair(); }},'Sair da conta')));
}
function formConta(titulo, txt, campos, rotulo, perigo, enviar){
  const err = h('p',{class:'errTxt',role:'alert'});
  dialogo(h('form',{onsubmit:async e=>{e.preventDefault();try{await enviar();if (janela.open) janela.close();}catch(x){err.textContent=x.message[0].toUpperCase()+x.message.slice(1);}}},h('h2',{},titulo),txt?h('p',{},txt):null,
    campos.map(c=>h('div',{style:'margin-top:14px'},c)),err,h('div',{class:'fim'},h('button',{type:'button',class:'bt',onclick:()=>janela.close()},'Cancelar'),h('button',{class:'bt '+(perigo?'perigo':'forte')},rotulo))));
  const f = janela.querySelector('input:not([hidden]),select'); if (f) f.focus();
}
function pedirSenha(){
  const [s,cs] = campoSenha('Sua senha atual',{autocomplete:'current-password'}), [a,ca] = campoSenha('Nova senha',{autocomplete:'new-password'}), [b,cb] = campoSenha('Repita a nova senha',{autocomplete:'new-password'});
  formConta('Trocar minha senha','',[cs,ca,cb],'Salvar',false,async()=>{ iguais(a,b,'a senha'); await trocarSenha(s.value, a.value); avisar('Senha trocada.'); });
}

/* ---------- mudanças vindas de outros aparelhos ---------- */
const impressao = () => JSON.stringify(['semanas','contas','lembretes','listas'].map(c => [...est[c]].sort((a,b) => a.id < b.id ? -1 : 1)));
let redesenhar = false;
const ocupado = () => { const a = document.activeElement; return janela.open || apertado || (a && tela.contains(a) && /^(INPUT|SELECT|TEXTAREA)$/.test(a.tagName)); };
quandoMudar(qual => {
  if (!est.eu) return;
  if (qual === 'espaco' && est.ini !== (D.espaco.iniciais || '')){ est.ini = D.espaco.iniciais || ''; pintarMarca(); }
  estadoBackup(); agendarCopiaAuto();
  if (!redesenhar){ redesenhar = true; setTimeout(tentarRedesenhar, 150); }
});
async function tentarRedesenhar(){
  if (!est.eu){ redesenhar = false; return; }
  if (ocupado()){ setTimeout(tentarRedesenhar, 800); return; }   // não atrapalha quem está digitando
  redesenhar = false;
  const antes = impressao(); await carregar();
  if (impressao() === antes) return;
  ({semanas:desenharSemanas,lembretes:desenharLembretes,relatorios:buscarRel,backup:desenharBackup})[est.aba]();
}
quandoErro(t => avisar(t, {ruim:true}));

/* ---------- início ---------- */
function irPara(aba){
  est.aba = aba;
  document.querySelectorAll('nav button').forEach(b=>{const a=b.dataset.aba===aba;b.classList.toggle('ativo',a);a?b.setAttribute('aria-current','page'):b.removeAttribute('aria-current');});
  tela.scrollTop = 0;
  ({semanas:desenharSemanas,lembretes:desenharLembretes,relatorios:desenharRelatorios,backup:desenharBackup})[aba]();
}
document.querySelectorAll('nav button').forEach(b=>b.addEventListener('click',()=>{ if (b.dataset.aba==='relatorios' && est.aba==='semanas') est.rel.lista = est.lista; irPara(b.dataset.aba); }));
$('#estadoBackup').addEventListener('click',()=>irPara('backup'));
$('#eu').addEventListener('click',minhaConta);
pintarMarca(); telaAguarde('Abrindo…');
quandoEntrar(u => aoEntrar(u));
setInterval(estadoBackup,20000);
if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(()=>{});
