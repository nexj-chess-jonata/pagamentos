// dados.js — liga a tela ao Firebase. Faz aqui as contas que, no programa do PC, ficavam no servidor.
import { initializeApp } from './lib/firebase-app.js';
import { getAuth, onAuthStateChanged, signInWithEmailAndPassword, createUserWithEmailAndPassword, signOut,
  sendEmailVerification, sendPasswordResetEmail, updateProfile, reauthenticateWithCredential, EmailAuthProvider,
  updatePassword } from './lib/firebase-auth.js';
import { initializeFirestore, persistentLocalCache, persistentMultipleTabManager, doc, collection, getDoc, getDocs,
  setDoc, deleteDoc, updateDoc, writeBatch, onSnapshot, query, where, arrayUnion, arrayRemove } from './lib/firebase-firestore.js';

const CONFIG = {
  apiKey: 'AIzaSyDsIb1OlqnF-chr_uOmHnb186iDIGNC6IM',
  authDomain: 'jfp-pagamentos.firebaseapp.com',
  projectId: 'jfp-pagamentos',
  storageBucket: 'jfp-pagamentos.firebasestorage.app',
  messagingSenderId: '257043548067',
  appId: '1:257043548067:web:d7863210f276f021293c16'
};
export const VERSAO = '2.0';

const app = initializeApp(CONFIG);
export const auth = getAuth(app);
auth.languageCode = 'pt-BR';
let db;
try { db = initializeFirestore(app, {localCache: persistentLocalCache({tabManager: persistentMultipleTabManager()})}); }
catch { db = initializeFirestore(app, {}); }

/* ---------- mensagens ---------- */
const ERROS = {
  'auth/invalid-credential': 'e-mail ou senha errados',
  'auth/invalid-login-credentials': 'e-mail ou senha errados',
  'auth/wrong-password': 'senha errada',
  'auth/user-not-found': 'não existe conta com esse e-mail',
  'auth/invalid-email': 'confira o e-mail',
  'auth/missing-email': 'escreva o seu e-mail',
  'auth/missing-password': 'escreva a senha',
  'auth/email-already-in-use': 'já existe uma conta com esse e-mail; use Entrar',
  'auth/weak-password': 'a senha precisa ter pelo menos 6 caracteres',
  'auth/too-many-requests': 'muitas tentativas; espere alguns minutos e tente de novo',
  'auth/network-request-failed': 'sem internet; confira a conexão',
  'auth/requires-recent-login': 'por segurança, saia da conta e entre de novo antes de fazer isso',
  'auth/unauthorized-domain': 'este endereço ainda não foi liberado no Firebase',
  'permission-denied': 'sem permissão para isso',
  'unavailable': 'sem internet; confira a conexão',
};
export const msg = e => ERROS[e && e.code] || (e && e.message) || 'algo deu errado';
const erro = e => new Error(msg(e));

/* ---------- datas e textos (os mesmos do programa do PC) ---------- */
export const MESES = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];
export const dt = s => { const [a,m,d] = s.split('-').map(Number); return new Date(a, m-1, d); };
const p2 = n => String(n).padStart(2,'0');
export const iso = d => `${d.getFullYear()}-${p2(d.getMonth()+1)}-${p2(d.getDate())}`;
export const hojeISO = () => iso(new Date());
export const brData = s => s ? s.split('-').reverse().join('/') : '';
export const reais = c => 'R$ ' + (c/100).toLocaleString('pt-BR', {minimumFractionDigits:2, maximumFractionDigits:2});
export const juntar = (a, b) => a && b ? a + ' - ' + b : (a || '') + (b || '');
const dataOK = s => typeof s === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(s) && iso(dt(s)) === s && s >= '2000' && s < '2100';
const chave = s => String(s).toLowerCase().split(/\s+/).filter(Boolean).join(' ').normalize('NFD').replace(/[\u0300-\u036f]/g,'');
const novoID = () => crypto.getRandomValues(new Uint8Array(8)).reduce((s,b) => s + b.toString(16).padStart(2,'0'), '');
const falha = t => { throw new Error(t); };

export function nomeSemana(s){
  const a = dt(s.inicio), b = dt(s.fim);
  const fim = `${b.getDate()} de ${MESES[b.getMonth()]} de ${b.getFullYear()}`;
  if (s.inicio === s.fim) return fim;
  if (a.getFullYear() !== b.getFullYear()) return `${a.getDate()} de ${MESES[a.getMonth()]} de ${a.getFullYear()} a ${fim}`;
  if (a.getMonth() !== b.getMonth()) return `${a.getDate()} de ${MESES[a.getMonth()]} a ${fim}`;
  return `${a.getDate()} a ${fim}`;
}

/* ---------- formatos guardados ---------- */
const COLS = ['listas','semanas','contas','lembretes'];
const FORMA = {
  listas: x => ({id:x.id, nome:x.nome || 'Sem nome', ordem:Number(x.ordem) || 0}),
  semanas: x => ({id:x.id, inicio:x.inicio, fim:x.fim, titulo:x.titulo || '', lista:x.lista || 'geral'}),
  contas: x => ({id:x.id, semana:x.semana, vencimento:x.vencimento, descricao:x.descricao || '', detalhe:x.detalhe || '', pagamento:x.pagamento || '', valor:Number.isInteger(x.valor) ? x.valor : null}),
  lembretes: x => ({id:x.id, texto:x.texto || '', data:x.data, mensal:!!x.mensal, dia:x.dia || 0, ate:x.ate || '', feito:x.feito || ''}),
};

/* ---------- estado ---------- */
export const D = {espaco:null, listas:[], semanas:[], contas:[], lembretes:[], pendente:false, semRede:false};
let aoMudar = () => {}, aoErro = () => {}, assinaturas = [];
export const quandoMudar = f => { aoMudar = f; };
export const quandoErro = f => { aoErro = f; };
const ref = (c, id) => doc(db, 'espacos', D.espaco.id, c, id);
// A gravação vale na hora na tela; o Firebase envia quando houver internet.
const gravar = p => { p.catch(e => aoErro(e.code === 'permission-denied' ? 'O Firebase recusou a gravação. Confira se o seu acesso continua liberado.' : msg(e))); };
const poeLocal = (c, x) => { const i = D[c].findIndex(y => y.id === x.id); if (i < 0) D[c].push(x); else D[c][i] = x; };
function poe(c, x){ const {id, ...resto} = FORMA[c](x); gravar(setDoc(ref(c, id), resto)); poeLocal(c, FORMA[c](x)); }
function tira(c, id){ gravar(deleteDoc(ref(c, id))); D[c] = D[c].filter(y => y.id !== id); }
function lote(ops){
  for (let i = 0; i < ops.length; i += 400){
    const b = writeBatch(db);
    for (const [tipo, c, x] of ops.slice(i, i + 400)){
      if (tipo === 'poe'){ const {id, ...resto} = FORMA[c](x); b.set(ref(c, id), resto); }
      else b.delete(ref(c, x));
    }
    gravar(b.commit());
  }
  for (const [tipo, c, x] of ops){ if (tipo === 'poe') poeLocal(c, FORMA[c](x)); else D[c] = D[c].filter(y => y.id !== x); }
}

/* ---------- conta de acesso ---------- */
export const usuario = () => auth.currentUser;
export const quandoEntrar = f => onAuthStateChanged(auth, f);
export async function entrar(email, senha){
  try { await signInWithEmailAndPassword(auth, email.trim(), senha); } catch(e){ throw erro(e); }
}
export async function criarConta(nome, email, senha){
  nome = nome.trim().split(/\s+/).join(' ');
  if (!nome) falha('escreva o seu nome');
  try {
    const r = await createUserWithEmailAndPassword(auth, email.trim(), senha);
    await updateProfile(r.user, {displayName: nome});
    await sendEmailVerification(r.user);
  } catch(e){ throw erro(e); }
}
export async function reenviarConfirmacao(){ try { await sendEmailVerification(auth.currentUser); } catch(e){ throw erro(e); } }
export async function conferirConfirmacao(){
  try { await auth.currentUser.reload(); if (auth.currentUser.emailVerified) await auth.currentUser.getIdToken(true); }
  catch(e){ throw erro(e); }
  return auth.currentUser.emailVerified;
}
export async function esqueciSenha(email){
  if (!email.trim()) falha('escreva o seu e-mail');
  try { await sendPasswordResetEmail(auth, email.trim()); } catch(e){ if (e.code !== 'auth/user-not-found') throw erro(e); }
}
export async function trocarSenha(atual, nova){
  const u = auth.currentUser;
  try { await reauthenticateWithCredential(u, EmailAuthProvider.credential(u.email, atual)); }
  catch(e){ throw new Error(['auth/invalid-credential','auth/wrong-password','auth/invalid-login-credentials'].includes(e.code) ? 'sua senha atual está errada' : msg(e)); }
  try { await updatePassword(u, nova); } catch(e){ throw erro(e); }
}
export async function sair(){ pararTudo(); D.espaco = null; await signOut(auth); }

/* ---------- espaço compartilhado ---------- */
// Cada sistema é um "espaço": quem cria é o dono e escolhe os e-mails que podem entrar.
export async function acharEspaco(){
  const u = auth.currentUser, email = u.email.toLowerCase();
  try {
    const m = await getDoc(doc(db, 'espacos', u.uid));
    if (m.exists()) return {id:m.id, ...m.data()};
  } catch(e){ if (e.code !== 'permission-denied') throw erro(e); }
  try {
    const q = await getDocs(query(collection(db, 'espacos'), where('membros', 'array-contains', email)));
    return q.empty ? null : {id:q.docs[0].id, ...q.docs[0].data()};
  } catch(e){ throw erro(e); }
}
export async function criarEspaco(iniciais){
  const u = auth.currentUser;
  const e = {dono:u.uid, donoNome:u.displayName || '', membros:[u.email.toLowerCase()], iniciais:limpaIniciais(iniciais), criado:new Date().toISOString()};
  try {
    await setDoc(doc(db, 'espacos', u.uid), e);
    await setDoc(doc(db, 'espacos', u.uid, 'listas', 'geral'), {nome:'Meus pagamentos'});
  } catch(x){ throw erro(x); }
  return {id:u.uid, ...e};
}
export function pararTudo(){ assinaturas.forEach(f => f()); assinaturas = []; }
// assinar acompanha o espaço ao vivo: o que um aparelho grava aparece nos outros.
export function assinar(esp){
  pararTudo();
  D.espaco = esp; for (const c of COLS) D[c] = [];
  const pend = {};
  return new Promise((pronto, falhou) => {
    const prontos = new Set(), ver = () => { if (prontos.size === COLS.length + 1) pronto(); };
    const caiu = e => { falhou(erro(e)); aoErro(e.code === 'permission-denied' ? 'Seu acesso a este sistema foi retirado ou ainda não foi liberado.' : msg(e)); };
    assinaturas.push(onSnapshot(doc(db, 'espacos', esp.id), s => {
      if (s.exists()) D.espaco = {id:s.id, ...s.data()};
      prontos.add('espaco'); ver(); aoMudar('espaco');
    }, caiu));
    for (const c of COLS){
      assinaturas.push(onSnapshot(collection(db, 'espacos', esp.id, c), {includeMetadataChanges:true}, s => {
        D[c] = s.docs.map(d => FORMA[c]({...d.data(), id:d.id}));
        if (c === 'listas') D.listas.sort((a, b) => a.ordem - b.ordem || (a.id < b.id ? -1 : 1));   // abas na ordem em que foram criadas
        pend[c] = s.metadata.hasPendingWrites; D.pendente = Object.values(pend).some(Boolean); D.semRede = s.metadata.fromCache;
        prontos.add(c); ver(); aoMudar(c);
      }, caiu));
    }
  });
}
export const souDono = () => !!(D.espaco && auth.currentUser && D.espaco.dono === auth.currentUser.uid);
function limpaIniciais(s){
  s = String(s || '').trim().toUpperCase();
  if (!/^\p{L}{0,4}$/u.test(s)) falha('use só letras nas iniciais, no máximo 4');
  return s;
}
export async function trocarIniciais(s){
  if (!souDono()) falha('só quem criou o sistema pode mudar o logo');
  s = limpaIniciais(s);
  gravar(updateDoc(doc(db, 'espacos', D.espaco.id), {iniciais:s}));
  D.espaco.iniciais = s;
  return s;
}
export function adicionarPessoa(email){
  email = email.trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) falha('confira o e-mail');
  if (D.espaco.membros.includes(email)) falha('esse e-mail já tem acesso');
  if (D.espaco.membros.length >= 20) falha('o limite é de 20 pessoas');
  gravar(updateDoc(doc(db, 'espacos', D.espaco.id), {membros:arrayUnion(email)}));
  D.espaco.membros = [...D.espaco.membros, email];
}
export function tirarPessoa(email){
  if (email === auth.currentUser.email.toLowerCase()) falha('você não pode tirar o seu próprio acesso');
  gravar(updateDoc(doc(db, 'espacos', D.espaco.id), {membros:arrayRemove(email)}));
  D.espaco.membros = D.espaco.membros.filter(x => x !== email);
}

/* ---------- validações (as mesmas do programa do PC) ---------- */
function validaSemana(s){
  if (!dataOK(s.inicio) || !dataOK(s.fim)) falha('confira as datas da semana');
  if (s.fim < s.inicio) falha('o último dia precisa ser depois do primeiro');
}
function validaConta(c){
  if (!dataOK(c.vencimento)) falha('confira a data de vencimento');
  if (c.pagamento && !dataOK(c.pagamento)) falha('confira a data do pagamento');
  if (!String(c.descricao || '').trim()) falha('escreva o que está sendo pago');
  if (c.valor !== null && !(Number.isInteger(c.valor) && c.valor >= 0 && c.valor <= 1e12)) falha('confira o valor');
}
function validaLembrete(l){
  if (!String(l.texto || '').trim()) falha('escreva do que você quer lembrar');
  if (!dataOK(l.data)) falha('confira a data do lembrete');
  if (l.ate && !dataOK(l.ate)) falha('confira até quando repete');
  if (l.mensal && l.ate && l.ate < l.data) falha('o fim da repetição precisa ser depois da data do lembrete');
  if (l.feito && !dataOK(l.feito) || l.dia < 0 || l.dia > 31) falha('lembrete inválido');
}
function mesSeguinte(data, dia){
  const t = dt(data), ultimo = new Date(t.getFullYear(), t.getMonth() + 2, 0);
  if (dia < 1) dia = t.getDate();
  return iso(new Date(ultimo.getFullYear(), ultimo.getMonth(), Math.min(dia, ultimo.getDate())));
}
function concluir(l, hoje){
  if (l.mensal){ const p = mesSeguinte(l.data, l.dia); if (!l.ate || p <= l.ate){ l.data = p; return; } }
  l.feito = hoje;
}
const nomeLista = id => D.listas.length > 1 ? (D.listas.find(l => l.id === id) || {}).nome || '' : '';

/* ---------- relatório ---------- */
function tituloPeriodo(de, ate){
  const a = dt(de), b = dt(ate), ultimo = new Date(b.getFullYear(), b.getMonth(), b.getDate() + 1).getDate() === 1;
  if (a.getDate() === 1 && ultimo && a.getFullYear() === b.getFullYear()){
    if (a.getMonth() === b.getMonth()) return `${MESES[a.getMonth()]} de ${a.getFullYear()}`;
    if (a.getMonth() === 0 && b.getMonth() === 11) return `Ano de ${a.getFullYear()}`;
  }
  return nomeSemana({inicio:de, fim:ate});
}
export function relatorio(de, ate, base, busca, lista){
  const r = {de, ate, base, busca, titulo:tituloPeriodo(de, ate), itens:[], total:0, pago:0, aberto:0, semValor:0, foraQtd:0, foraTotal:0, aba:nomeLista(lista)};
  const sem = Object.fromEntries(D.semanas.map(s => [s.id, s]));
  const pl = {}, ps = {}, pc = {}, pm = {}, q = chave(busca || '');
  const somar = (m, id, nome, v) => { (m[id] ||= {id, nome, qtd:0, total:0}); m[id].qtd++; m[id].total += v; };
  const dentro = x => x && x >= de && x <= ate;
  for (const c of D.contas){
    const s = sem[c.semana]; if (!s) continue;
    if (lista && s.lista !== lista) continue;
    if (q && !chave(c.descricao + ' ' + c.detalhe).includes(q)) continue;
    const v = c.valor ?? 0;
    let ref = c.vencimento;
    if (base === 'pagamento'){ ref = c.pagamento; if (!c.pagamento && dentro(c.vencimento)){ r.foraQtd++; r.foraTotal += v; } }
    if (!dentro(ref)) continue;
    const aba = nomeLista(s.lista);
    const nomeSem = !lista && aba ? aba + ': ' + nomeSemana(s) : nomeSemana(s);
    r.itens.push({...c, nomeSemana:nomeSem});
    r.total += v; if (c.pagamento) r.pago += v; else r.aberto += v; if (c.valor === null) r.semValor++;
    somar(ps, s.id, nomeSem, v); somar(pl, s.lista, aba, v); somar(pc, chave(c.descricao), c.descricao.trim(), v);
    const m = dt(ref); somar(pm, ref.slice(0,7), `${MESES[m.getMonth()]} de ${m.getFullYear()}`, v);
  }
  const rf = i => base === 'pagamento' ? i.pagamento : i.vencimento;
  r.itens.sort((a, b) => rf(a) < rf(b) ? -1 : rf(a) > rf(b) ? 1 : 0);
  r.porSemana = Object.values(ps).sort((a, b) => sem[a.id].inicio !== sem[b.id].inicio ? (sem[a.id].inicio < sem[b.id].inicio ? -1 : 1) : (a.id < b.id ? -1 : 1));
  r.porConta = Object.values(pc).sort((a, b) => a.total !== b.total ? b.total - a.total : (a.nome < b.nome ? -1 : 1));
  r.porLista = Object.keys(pl).length > 1 ? Object.values(pl).sort((a, b) => b.total - a.total) : [];
  r.porMes = Object.values(pm).sort((a, b) => a.id < b.id ? -1 : 1);
  return r;
}

/* ---------- pedidos da tela ---------- */
// A tela foi escrita para conversar com o programa do PC; aqui as mesmas perguntas são respondidas com o Firebase.
export async function api(metodo, url, corpo){
  const u = new URL(url, location.href), q = u.searchParams, rota = metodo + ' ' + u.pathname.replace(/^.*\/api\//, '/api/');
  if (!D.espaco) throw new Error('Entre de novo na sua conta.');
  switch (rota){
    case 'GET /api/dados':
      return {semanas:D.semanas.map(x=>({...x})), contas:D.contas.map(x=>({...x})), lembretes:D.lembretes.map(x=>({...x})), listas:D.listas.map(x=>({...x})), aviso:'', versao:VERSAO};
    case 'PUT /api/semana': {
      const s = FORMA.semanas({...corpo, titulo:String(corpo.titulo || '').trim()});
      validaSemana(s);
      if (!D.listas.some(l => l.id === s.lista)) falha('essa aba não existe mais');
      if (D.semanas.some(x => x.id !== s.id && x.lista === s.lista && x.inicio === s.inicio && x.fim === s.fim)) falha('já existe uma semana com essas datas nesta aba; abra ela na lista e inclua a conta lá');
      if (!s.id) s.id = novoID();
      poe('semanas', s); return {...s};
    }
    case 'DELETE /api/semana': {
      const id = q.get('id');
      lote([['tira','semanas',id], ...D.contas.filter(c => c.semana === id).map(c => ['tira','contas',c.id])]);
      return {ok:true};
    }
    case 'PUT /api/conta': {
      const c = FORMA.contas({...corpo, descricao:String(corpo.descricao || '').trim(), detalhe:String(corpo.detalhe || '').trim(), valor:corpo.valor ?? null});
      validaConta(c);
      if (!D.semanas.some(s => s.id === c.semana)) falha('essa semana não existe mais');
      if (!c.id) c.id = novoID();
      poe('contas', c); return {...c};
    }
    case 'DELETE /api/conta': tira('contas', q.get('id')); return {ok:true};
    case 'PUT /api/lista': {
      const nome = String(corpo.nome || '').trim().split(/\s+/).join(' ');
      if (!nome || [...nome].length > 40) falha('escreva o nome da aba, com até 40 letras');
      if (D.listas.some(l => l.id !== corpo.id && chave(l.nome) === chave(nome))) falha('já existe uma aba com esse nome');
      const velha = D.listas.find(x => x.id === corpo.id);
      const l = {id: velha ? velha.id : novoID(), nome, ordem: velha ? velha.ordem : Date.now()};
      poe('listas', l); return {...l};
    }
    case 'DELETE /api/lista': {
      const id = q.get('id');
      if (D.listas.length < 2) falha('precisa existir pelo menos uma aba');
      const ss = D.semanas.filter(s => s.lista === id).map(s => s.id);
      lote([['tira','listas',id], ...ss.map(s => ['tira','semanas',s]), ...D.contas.filter(c => ss.includes(c.semana)).map(c => ['tira','contas',c.id])]);
      return {ok:true};
    }
    case 'PUT /api/lembrete': {
      const l = FORMA.lembretes({...corpo, texto:String(corpo.texto || '').trim()});
      if (!l.mensal){ l.ate = ''; l.dia = 0; }
      validaLembrete(l);
      if (l.mensal && !l.dia) l.dia = dt(l.data).getDate();
      if (!l.id) l.id = novoID();
      poe('lembretes', l); return {...l};
    }
    case 'POST /api/lembrete/feito': {
      const l = D.lembretes.find(x => x.id === q.get('id'));
      if (!l) falha('esse lembrete não existe mais');
      const n = {...l}; concluir(n, hojeISO()); poe('lembretes', n); return {...n};
    }
    case 'DELETE /api/lembrete': tira('lembretes', q.get('id')); return {ok:true};
    case 'GET /api/relatorio': {
      const de = q.get('de'), ate = q.get('ate');
      if (!dataOK(de) || !dataOK(ate) || ate < de) falha('confira as datas do período');
      return relatorio(de, ate, q.get('base') === 'vencimento' ? 'vencimento' : 'pagamento', q.get('busca') || '', q.get('lista') || '');
    }
  }
  throw new Error('pedido desconhecido: ' + rota);
}

/* ---------- cópia de segurança ---------- */
// O arquivo tem o mesmo formato do backup do programa do PC: serve nos dois sentidos.
export function copia(){
  const so = (c, campos) => D[c].map(x => Object.fromEntries(campos.map(k => [k, x[k]])));
  return JSON.stringify({programa:'pagamentos-da-semana', versao:1,
    semanas:so('semanas',['id','inicio','fim','titulo','lista']),
    contas:so('contas',['id','semana','vencimento','descricao','detalhe','pagamento','valor']),
    lembretes:so('lembretes',['id','texto','data','mensal','dia','ate','feito']),
    listas:so('listas',['id','nome'])}, null, 1);
}
export function lerCopia(texto){
  let d; try { d = JSON.parse(texto); } catch { falha('o arquivo está danificado ou não é um backup deste programa'); }
  if (!d || d.programa !== 'pagamentos-da-semana') falha('este arquivo não é um backup deste programa');
  if (d.versao > 1) falha('este backup foi feito por uma versão mais nova do programa');
  const listas = (d.listas && d.listas.length ? d.listas : [{id:'geral', nome:'Meus pagamentos'}]).map((l, i) => FORMA.listas({...l, ordem:i}));
  const ids = new Set(listas.map(l => l.id));
  const semanas = (d.semanas || []).map(s => FORMA.semanas({...s, lista:s.lista || listas[0].id}));
  semanas.forEach(s => { validaSemana(s); if (!s.id || !ids.has(s.lista)) falha('o arquivo tem uma semana inválida'); });
  const sids = new Set(semanas.map(s => s.id));
  const contas = (d.contas || []).map(FORMA.contas);
  contas.forEach(c => { validaConta(c); if (!c.id || !sids.has(c.semana)) falha('o arquivo tem uma conta inválida'); });
  const lembretes = (d.lembretes || []).map(FORMA.lembretes);
  lembretes.forEach(l => { validaLembrete(l); if (!l.id) falha('o arquivo tem um lembrete inválido'); });
  return {listas, semanas, contas, lembretes};
}
// trazer: "trocar" apaga o que existe e põe o arquivo; "juntar" acrescenta o arquivo como abas novas.
export async function trazer(dados, modo, nomeAba){
  const ops = [];
  if (modo === 'trocar'){
    // não apaga o que vai ser regravado: no Firebase, um lote não deve mexer duas vezes no mesmo item
    for (const c of COLS){ const fica = new Set(dados[c].map(x => x.id)); for (const x of D[c]) if (!fica.has(x.id)) ops.push(['tira', c, x.id]); }
    for (const c of COLS) for (const x of dados[c]) ops.push(['poe', c, x]);
  } else {
    const novo = {};
    for (const l of dados.listas){
      novo[l.id] = novoID();
      let nome = dados.listas.length === 1 && nomeAba ? nomeAba.trim() : l.nome, n = 2;
      while (D.listas.some(x => chave(x.nome) === chave(nome)) || ops.some(o => o[1] === 'listas' && chave(o[2].nome) === chave(nome))) nome = `${l.nome} (${n++})`;
      ops.push(['poe','listas',{id:novo[l.id], nome, ordem:Date.now() + ops.length}]);
    }
    const sem = {};
    for (const s of dados.semanas){ sem[s.id] = novoID(); ops.push(['poe','semanas',{...s, id:sem[s.id], lista:novo[s.lista]}]); }
    for (const c of dados.contas) ops.push(['poe','contas',{...c, id:novoID(), semana:sem[c.semana]}]);
    for (const l of dados.lembretes) ops.push(['poe','lembretes',{...l, id:novoID()}]);
  }
  lote(ops);
  aoMudar('tudo');
}
