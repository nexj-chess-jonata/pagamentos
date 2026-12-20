// exportar.js — gera os arquivos de Excel e PDF no próprio aparelho, iguais aos do programa do PC.
import { nomeSemana, reais, brData, juntar, dt } from './dados.js';

/* ---------- Excel ---------- */
const E = {nada:0,titulo:1,data:2,texto:3,valor:4,nota:5,total:6,cab:7,dataR:8,textoR:9,valorR:10,tituloR:11,totalTexto:12,numR:13};
const ESTILOS = String.raw`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2"><numFmt numFmtId="164" formatCode="[$-416]dd/mmm;@"/><numFmt numFmtId="165" formatCode="_-&quot;R$&quot;\ * #,##0.00_-;\-&quot;R$&quot;\ * #,##0.00_-"/></numFmts>
<fonts count="4"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="12"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="14"/><name val="Calibri"/><family val="2"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDFE8F1"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="14">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="164" fontId="1" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="165" fontId="1" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="165" fontId="2" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="14" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="right"/></xf>
<xf numFmtId="1" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

const cData = (e, s) => s ? {estilo:e, numero:(dt(s) - new Date(1899,11,30)) / 864e5} : {estilo:e};
const cValor = (e, v) => v === null || v === undefined ? {estilo:e} : {estilo:e, numero:v/100};
const cTxt = (e, s) => ({estilo:e, texto:s});
const esc = s => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g,'')
  .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');

// ZIP sem compressão: o Excel abre normalmente e não precisa de biblioteca.
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++){ let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
const crc32 = b => { let c = 0xFFFFFFFF; for (const x of b) c = CRC[(c ^ x) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
function zip(arquivos){
  const enc = new TextEncoder(), partes = [], central = []; let pos = 0;
  for (const [nome, texto] of arquivos){
    const n = enc.encode(nome), d = enc.encode(texto), c = crc32(d);
    const h = new DataView(new ArrayBuffer(30));
    h.setUint32(0,0x04034b50,true); h.setUint16(4,20,true); h.setUint16(6,0x800,true); h.setUint32(14,c,true); h.setUint32(18,d.length,true); h.setUint32(22,d.length,true); h.setUint16(26,n.length,true);
    const ch = new DataView(new ArrayBuffer(46));
    ch.setUint32(0,0x02014b50,true); ch.setUint16(4,20,true); ch.setUint16(6,20,true); ch.setUint16(8,0x800,true); ch.setUint32(16,c,true); ch.setUint32(20,d.length,true); ch.setUint32(24,d.length,true); ch.setUint16(28,n.length,true); ch.setUint32(42,pos,true);
    partes.push(h, n, d); central.push(ch, n); pos += 30 + n.length + d.length;
  }
  const tam = central.reduce((s,x) => s + x.byteLength, 0), f = new DataView(new ArrayBuffer(22));
  f.setUint32(0,0x06054b50,true); f.setUint16(8,arquivos.length,true); f.setUint16(10,arquivos.length,true); f.setUint32(12,tam,true); f.setUint32(16,pos,true);
  return new Blob([...partes, ...central, f], {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}

function montarXLSX(abas){
  const cab = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', arqs = [];
  let tipos = '', rels = '', folhas = '', nomes = '';
  abas.forEach((a, i) => {
    const n = i + 1;
    tipos += `<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
    rels += `<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${n}.xml"/>`;
    folhas += `<sheet name="${esc(a.nome)}" sheetId="${n}" r:id="rId${n}"/>`;
    if (a.repetir) nomes += `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">'${esc(a.nome)}'!$${a.repetir}:$${a.repetir}</definedName>`;
    let s = cab + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0"/></sheetViews><cols>';
    a.larguras.forEach((l, j) => { s += `<col min="${j+1}" max="${j+1}" width="${l.toFixed(2)}" customWidth="1"/>`; });
    s += '</cols><sheetData>';
    a.linhas.forEach((linha, l) => {
      if (!linha) return;
      s += `<row r="${l+1}">`;
      linha.forEach((x, c) => {
        const ref = String.fromCharCode(65 + c) + (l + 1), st = x.estilo || 0;
        if (x.formula) s += `<c r="${ref}" s="${st}"><f>${esc(x.formula)}</f><v>${x.numero.toFixed(2)}</v></c>`;
        else if (x.numero !== undefined) s += `<c r="${ref}" s="${st}"><v>${x.numero.toFixed(2)}</v></c>`;
        else if (x.texto) s += `<c r="${ref}" s="${st}" t="inlineStr"><is><t xml:space="preserve">${esc(x.texto)}</t></is></c>`;
        else if (st) s += `<c r="${ref}" s="${st}"/>`;
      });
      s += '</row>';
    });
    s += `</sheetData><pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="${a.paisagem?'landscape':'portrait'}" fitToHeight="0"/></worksheet>`;
    arqs.push([`xl/worksheets/sheet${n}.xml`, s]);
  });
  if (nomes) nomes = '<definedNames>' + nomes + '</definedNames>';
  return zip([
    ['[Content_Types].xml', cab+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'+tipos+'</Types>'],
    ['_rels/.rels', cab+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ['xl/workbook.xml', cab+'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'+folhas+'</sheets>'+nomes+'<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'],
    ['xl/_rels/workbook.xml.rels', cab+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+rels+`<Relationship Id="rId${abas.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', ESTILOS],
    ...arqs]);
}

export const soma = contas => contas.reduce((r, c) => { if (c.valor !== null){ r[0] += c.valor; if (c.pagamento) r[1] += c.valor; } return r; }, [0,0]);

export function xlsxSemana(s, contas, nomeAba){
  const l = [[cTxt(E.titulo, nomeSemana(s)), cTxt(E.titulo, juntar(nomeAba, s.titulo)), {}, cTxt(E.titulo,'pago em:'), cTxt(E.titulo,'valor:')]];
  for (const c of contas) l.push([cData(E.data,c.vencimento), cTxt(E.texto,c.descricao), {estilo:E.texto}, cData(E.data,c.pagamento), cValor(E.valor,c.valor), cTxt(E.nota,c.detalhe)]);
  l.push([{estilo:E.data},{estilo:E.texto},{estilo:E.texto},{estilo:E.data},{estilo:E.valor}]);
  while (l.length < 19 || l.length < contas.length + 4) l.push(null);
  const [t] = soma(contas);
  l.push([{},{},{},{},{estilo:E.total, formula:`SUM(E2:E${l.length})`, numero:t/100}]);
  return montarXLSX([{nome:'Pagamentos', larguras:[Math.max(34, [...nomeSemana(s)].length + 4),34,6,16,18,24], linhas:l}]);
}

export function xlsxRelatorio(r){
  let sub = r.base === 'pagamento' ? 'Contado pela data em que foi pago' : 'Contado pela data de vencimento (pagas e em aberto)';
  if (r.busca) sub += ` · filtro: "${r.busca}"`;
  const res = [[cTxt(E.tituloR, juntar('Pagamentos: '+r.titulo, r.aba))],[cTxt(E.nota, sub)], null];
  const bloco = (nome, g) => {
    res.push([cTxt(E.cab,nome), cTxt(E.cab,'Contas'), cTxt(E.cab,'Total')]);
    const ini = res.length + 1; let t = 0;
    for (const x of g){ t += x.total; res.push([cTxt(E.textoR,x.nome), {estilo:E.numR, numero:x.qtd}, cValor(E.valorR,x.total)]); }
    if (g.length) res.push([cTxt(E.totalTexto,'Total'), {}, {estilo:E.total, formula:`SUM(C${ini}:C${res.length})`, numero:t/100}]);
    res.push(null);
  };
  if (r.porMes.length > 1) bloco('Mês', r.porMes);
  if (r.porLista.length > 1) bloco('Aba', r.porLista);
  bloco('Semana', r.porSemana); bloco('Conta', r.porConta);
  const it = [['Vencimento','Conta','Detalhe','Pago em','Valor','Semana'].map(x => cTxt(E.cab,x))];
  for (const c of r.itens) it.push([cData(E.dataR,c.vencimento), cTxt(E.textoR,c.descricao), cTxt(E.textoR,c.detalhe), cData(E.dataR,c.pagamento), cValor(E.valorR,c.valor), cTxt(E.textoR,c.nomeSemana)]);
  if (r.itens.length) it.push([{},{},{},cTxt(E.totalTexto,'Total'),{estilo:E.total, formula:`SUM(E2:E${it.length})`, numero:r.total/100}]);
  return montarXLSX([
    {nome:'Resumo', larguras:[46,10,20], linhas:res},
    {nome:'Lançamentos', larguras:[13,34,22,13,18,38], linhas:it, paisagem:true, repetir:1}]);
}

/* ---------- PDF ---------- */
function novoPDF(titulo, sub, marca){
  const p = new window.jspdf.jsPDF({unit:'mm', format:'a4'});
  p.setProperties({title:titulo});
  const gerado = new Date().toLocaleString('pt-BR',{day:'2-digit',month:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit'}).replace(',','');
  const d = {p, y:15, nome:marca.nome};
  d.rodape = () => {
    p.setFont('helvetica','normal'); p.setFontSize(8); p.setTextColor(110,120,115);
    p.text(`${marca.nome}. Gerado em ${gerado}`, 15, 289); p.text(`Página ${p.getNumberOfPages()}`, 195, 289, {align:'right'});
  };
  d.pagina = () => { d.rodape(); p.addPage(); d.y = 15; };
  if (marca.png) p.addImage(marca.png, 'PNG', 180, 12, 15, 15);
  p.setTextColor(23,50,77); p.setFont('helvetica','bold'); p.setFontSize(17);
  for (const l of p.splitTextToSize(titulo, 160)){ p.text(l, 15, d.y + 6); d.y += 8; }
  if (sub){
    p.setFont('helvetica','normal'); p.setFontSize(10); p.setTextColor(90,100,95);
    for (const l of p.splitTextToSize(sub, 160)){ p.text(l, 15, d.y + 4); d.y += 5.5; }
  }
  d.y += 4;
  return d;
}
function cabe(p, s, w){
  let r = [...String(s)], t = r.join('');
  while (r.length && p.getTextWidth(t) > w - 3){ r.pop(); t = r.join('').trimEnd() + '...'; }
  return t;
}
function celula(d, x, w, h, txt, alin, fundo){
  const p = d.p;
  if (fundo){ p.setFillColor(223,232,241); p.rect(x, d.y, w, h, 'FD'); } else p.rect(x, d.y, w, h);
  const tx = alin === 'R' ? x + w - 1.5 : alin === 'C' ? x + w/2 : x + 1.5;
  p.text(cabe(p, txt, w), tx, d.y + h/2 + 1.2, {align: alin === 'R' ? 'right' : alin === 'C' ? 'center' : 'left'});
}
function tabela(d, cab, larg, alin, linhas){
  const p = d.p;
  const topo = () => {
    p.setFont('helvetica','bold'); p.setFontSize(9.5); p.setTextColor(23,50,77); p.setDrawColor(188,200,212); p.setLineWidth(0.2);
    let x = 15; cab.forEach((c,i) => { celula(d, x, larg[i], 7.5, c, alin[i], true); x += larg[i]; }); d.y += 7.5;
    p.setFont('helvetica','normal');
  };
  if (d.y > 250) d.pagina();
  topo();
  for (const l of linhas){
    if (d.y + 7 > 279){ d.pagina(); topo(); }
    let x = 15; l.forEach((c,i) => { celula(d, x, larg[i], 7, c, alin[i], false); x += larg[i]; }); d.y += 7;
  }
}
function linhaTotal(d, rot, val, forte){
  const p = d.p; if (d.y > 262) d.pagina();
  p.setFont('helvetica', forte ? 'bold' : 'normal'); p.setFontSize(forte ? 14 : 10.5); p.setTextColor(23,50,77);
  const h = forte ? 9 : 6;
  p.text(rot, 150, d.y + h/2 + 1.5, {align:'right'}); p.text(val, 195, d.y + h/2 + 1.5, {align:'right'}); d.y += h;
}
function secao(d, s){
  const p = d.p; if (d.y > 245) d.pagina();
  d.y += 5; p.setFont('helvetica','bold'); p.setFontSize(12); p.setTextColor(23,50,77); p.text(s, 15, d.y + 5); d.y += 8;
}
const fim = d => { d.rodape(); return d.p.output('blob'); };
const valorTxt = v => v === null ? 'sem valor' : reais(v);
const pagoTxt = s => s ? brData(s) : 'em aberto';
const LARG = [26,60,36,26,32], ALIN = ['C','L','L','C','R'], CAB = ['Vencimento','Conta','Detalhe','Pago em','Valor'];

export function pdfSemana(s, contas, nomeAba, marca){
  const d = novoPDF('Pagamentos de ' + nomeSemana(s), juntar(nomeAba, s.titulo), marca);
  tabela(d, CAB, LARG, ALIN, contas.map(c => [brData(c.vencimento), c.descricao, c.detalhe, pagoTxt(c.pagamento), valorTxt(c.valor)]));
  const [t, pago] = soma(contas);
  d.y += 3; linhaTotal(d, 'Total da semana', reais(t), true);
  if (pago !== t){ linhaTotal(d, 'Já pago', reais(pago)); linhaTotal(d, 'Falta pagar', reais(t - pago)); }
  return fim(d);
}

export function pdfRelatorio(r, marca){
  let sub = r.base === 'pagamento' ? 'Contado pela data em que foi pago.' : 'Contado pela data de vencimento, com contas pagas e em aberto.';
  if (r.busca) sub += ` Filtro: "${r.busca}".`;
  if (r.foraQtd) sub += `\nFora deste total: ${r.foraQtd} com vencimento no período e sem data de pagamento (${reais(r.foraTotal)}).`;
  const d = novoPDF(juntar('Pagamentos: ' + r.titulo, r.aba), sub, marca), p = d.p;
  p.setFont('helvetica','bold'); p.setFontSize(20); p.setTextColor(23,50,77);
  p.text(`${r.base === 'pagamento' ? 'Total pago' : 'Total das contas'}: ${reais(r.total)}`, 15, d.y + 7); d.y += 10;
  if (r.base !== 'pagamento'){ p.setFont('helvetica','normal'); p.setFontSize(10.5); p.text(`Já pago: ${reais(r.pago)}   |   Em aberto: ${reais(r.aberto)}`, 15, d.y + 4); d.y += 6; }
  const gr = (tit, col, g) => { secao(d, tit); tabela(d, [col,'Contas','Total'], [115,25,40], ['L','C','R'], g.map(x => [x.nome, String(x.qtd), reais(x.total)])); };
  if (!r.itens.length){ secao(d, 'Nenhum lançamento neste período.'); return fim(d); }
  if (r.porMes.length > 1) gr('Por mês', 'Mês', r.porMes);
  if (r.porLista.length > 1) gr('Por aba', 'Aba', r.porLista);
  gr('Por semana', 'Semana', r.porSemana); gr('Por conta', 'Conta', r.porConta);
  secao(d, 'Lançamentos');
  tabela(d, CAB, LARG, ALIN, r.itens.map(c => [brData(c.vencimento), c.descricao, c.detalhe, pagoTxt(c.pagamento), valorTxt(c.valor)]));
  return fim(d);
}
