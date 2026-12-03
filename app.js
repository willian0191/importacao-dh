/* Gerador de Documento Hábil — Bolsas de Pesquisa
 * Substitui a planilha "Bolsas Pesquisa.xlsm":
 *   Power Query (importa Novo.csv)  -> importarCSV()
 *   Tabela "Projetos" (BOLSISTAS)    -> colunas editáveis da grade (passo 3)
 *   Abas "Dados do Documento Hábil" e "Extração" + mapa XML -> gerarXML()
 */
'use strict';

/* ============================ NÚCLEO (sem DOM) ============================ */

const PADRAO = {
  dataGeracao: '', sequencial: '1', anoReferencia: '', ugResponsavel: '154811', cpfResponsavel: '',
  ugEmitente: '154811', anoDH: '', tipoDH: 'RP', dataEmissao: '', dataVencimento: '',
  ugPagadora: '154811', emitenteDocOrigem: '154811',
  situacao: 'DSP061', ugEmpenho: '154811', subitem: '1', contaVPD: '394110100',
  tipoOB: 'OBC', agenciaUG: '0368', contaPagadora: 'UNICA',
  centroCusto: 'CC-GENERICO', mesCusto: '', anoCusto: '', ugCusto: '154811', siorgPadrao: '240360',
  modeloObservacao: 'LIQUIDAÇÃO DO OFÍCIO {DOCUMENTO} REFERENTE A DESPESA COM PAGAMENTO DE BOLSISTAS CONTEMPLADOS PELOS EDITAIS DO CAMPUS POUSO ALEGRE IFSULDEMINAS.'
};
// Campos que mudam a cada lote: não ficam nos parâmetros salvos, só junto do lote em andamento.
const VOLATEIS = ['dataGeracao', 'sequencial', 'anoReferencia', 'anoDH', 'dataEmissao', 'dataVencimento', 'mesCusto', 'anoCusto'];

function hojeISO(d = new Date()) {
  const p = n => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}
function valoresVolateisPadrao(d = new Date()) {
  const ant = new Date(d.getFullYear(), d.getMonth() - 1, 1);
  return {
    dataGeracao: hojeISO(d), sequencial: '1', anoReferencia: String(d.getFullYear()), anoDH: String(d.getFullYear()),
    dataEmissao: hojeISO(d), dataVencimento: '', mesCusto: String(ant.getMonth() + 1), anoCusto: String(ant.getFullYear())
  };
}

const soDigitos = s => String(s ?? '').replace(/\D/g, '');
const semAcento = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '');
const chaveCol = s => semAcento(s).toLowerCase().replace(/[^a-z0-9]/g, '');

function cpfValido(cpf) {
  if (!/^\d{11}$/.test(cpf) || /^(\d)\1{10}$/.test(cpf)) return false;
  const d = cpf.split('').map(Number);
  for (const n of [9, 10]) {
    let s = 0;
    for (let i = 0; i < n; i++) s += d[i] * (n + 1 - i);
    if ((s * 10) % 11 % 10 !== d[n]) return false;
  }
  return true;
}

/** "1.100,00" | "708,33" | "500" | "1100.5" -> número; inválido -> NaN */
function lerValor(txt) {
  if (typeof txt === 'number') return txt;
  let s = String(txt ?? '').trim().replace(/^R\$\s*/i, '').replace(/\s/g, '');
  if (!s) return NaN;
  if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
  else if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, '');
  return /^-?\d+(\.\d+)?$/.test(s) ? Number(s) : NaN;
}
const fmtBRL = v => (isFinite(v) ? v : 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
const fmtValorCampo = v => isFinite(v) ? v.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '';
/** Valor no XML: igual ao Excel (500, 708.33, 1100) */
const fmtValorXML = v => String(Math.round(v * 100) / 100);

/** dd/mm/aaaa | aaaa-mm-dd | dd-mm-aaaa -> aaaa-mm-dd ('' se inválida) */
function lerData(txt) {
  const s = String(txt ?? '').trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
  if (m) {
    const ano = m[3].length === 2 ? '20' + m[3] : m[3];
    return `${ano}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  }
  return '';
}
const isoParaBR = iso => iso ? iso.split('-').reverse().join('/') : '';

/** Parser de CSV com aspas; detecta separador ',' ou ';' */
function parseCSV(texto) {
  texto = texto.replace(/^﻿/, '');
  const primeira = texto.split(/\r?\n/, 1)[0] || '';
  const conta = ch => (primeira.replace(/"[^"]*"/g, '').split(ch).length - 1);
  const sep = conta(';') > conta(',') ? ';' : ',';
  const linhas = []; let campo = '', linha = [], aspas = false;
  for (let i = 0; i < texto.length; i++) {
    const c = texto[i];
    if (aspas) {
      if (c === '"') { if (texto[i + 1] === '"') { campo += '"'; i++; } else aspas = false; }
      else campo += c;
    } else if (c === '"') aspas = true;
    else if (c === sep) { linha.push(campo); campo = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && texto[i + 1] === '\n') i++;
      linha.push(campo); linhas.push(linha); linha = []; campo = '';
    } else campo += c;
  }
  if (campo !== '' || linha.length) { linha.push(campo); linhas.push(linha); }
  return linhas.filter(l => l.some(v => v.trim() !== ''));
}

let _id = 0;
const novoId = () => 'r' + (++_id) + '_' + Math.random().toString(36).slice(2, 7);
function linhaVazia() {
  return { id: novoId(), nome: '', cpf: '', banco: '', agencia: '', conta: '', valor: NaN,
           empenho: '', documento: '', ateste: '', processo: '', siorg: '' };
}

/** Faz o papel da consulta "Dados" do Power Query */
function importarCSV(texto) {
  const tab = parseCSV(texto);
  if (tab.length < 2) throw new Error('O arquivo não tem linhas de dados.');
  const cab = tab[0].map(chaveCol);
  const idx = nomes => { for (const n of nomes) { const i = cab.indexOf(n); if (i >= 0) return i; } return -1; };
  const iNome = idx(['nome', 'bolsista']), iCpf = idx(['cpf']), iCod = idx(['codigobanco', 'codbanco']),
        iBanco = idx(['banco']), iAg = idx(['agencia']), iConta = idx(['conta']), iValor = idx(['valor']);
  const faltando = [];
  if (iCpf < 0) faltando.push('CPF');
  if (iCod < 0 && iBanco < 0) faltando.push('codigo_banco');
  if (iAg < 0) faltando.push('Agência');
  if (iConta < 0) faltando.push('Conta');
  if (iValor < 0) faltando.push('Valor');
  if (faltando.length) throw new Error('Colunas não encontradas no CSV: ' + faltando.join(', '));

  const notas = [];
  if (iCod < 0) notas.push('Não há coluna codigo_banco: o código do banco foi lido da coluna Banco. Confira.');
  const linhas = [];
  tab.slice(1).forEach((l, k) => {
    const r = linhaVazia(), n = k + 2;
    r.nome = (l[iNome] ?? '').trim();
    const cpfBruto = (l[iCpf] ?? '').trim();
    r.cpf = soDigitos(cpfBruto);
    if (r.cpf && r.cpf.length < 11) { r.cpf = r.cpf.padStart(11, '0'); notas.push(`Linha ${n}: CPF completado com zeros à esquerda (${r.cpf}).`); }
    const codBruto = (iCod >= 0 ? l[iCod] : l[iBanco]) ?? '';
    r.banco = soDigitos(codBruto);
    if (r.banco.length > 3) r.banco = r.banco.slice(-3);
    if (r.banco && r.banco.length < 3) r.banco = r.banco.padStart(3, '0');
    r.agencia = soDigitos(l[iAg]);
    if (r.agencia && r.agencia.length < 4) r.agencia = r.agencia.padStart(4, '0');
    const contaBruta = (l[iConta] ?? '').trim();
    r.conta = contaBruta.replace(/[^0-9A-Za-z]/g, '').toUpperCase();
    if (r.conta !== contaBruta) notas.push(`Linha ${n}: conta "${contaBruta}" ajustada para "${r.conta}".`);
    r.valor = lerValor(l[iValor]);
    linhas.push(r);
  });
  return { linhas, notas };
}

/** Reabre um XML gerado anteriormente */
function importarXML(texto, DOMParserImpl) {
  const doc = new DOMParserImpl().parseFromString(texto, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('XML inválido.');
  const um = (el, nome) => { const e = el.getElementsByTagNameNS('*', nome)[0]; return e ? e.textContent.trim() : ''; };
  const filho = (el, nome) => el.getElementsByTagNameNS('*', nome)[0];
  const cfg = {};
  const h = filho(doc, 'header');
  if (h) Object.assign(cfg, { dataGeracao: lerData(um(h, 'dataGeracao')), sequencial: um(h, 'sequencialGeracao'),
    anoReferencia: um(h, 'anoReferencia'), ugResponsavel: um(h, 'ugResponsavel'), cpfResponsavel: um(h, 'cpfResponsavel') });
  const dets = Array.from(doc.getElementsByTagNameNS('*', 'CprDhCadastrar'));
  if (!dets.length) throw new Error('Nenhum documento hábil encontrado no XML.');
  const linhas = dets.map((d, i) => {
    const db = filho(d, 'dadosBasicos'), pco = filho(d, 'pco'), cc = filho(d, 'centroCusto'), ob = filho(d, 'predocOB');
    const fav = filho(ob, 'numDomiBancFavo');
    if (i === 0) Object.assign(cfg, {
      ugEmitente: um(d, 'codUgEmit'), anoDH: um(d, 'anoDH'), tipoDH: um(d, 'codTipoDH'),
      dataEmissao: um(db, 'dtEmis'), dataVencimento: um(db, 'dtVenc'), ugPagadora: um(db, 'codUgPgto'),
      emitenteDocOrigem: um(filho(db, 'docOrigem'), 'codIdentEmit'),
      situacao: um(pco, 'codSit'), ugEmpenho: um(pco, 'codUgEmpe'), subitem: um(pco, 'codSubItemEmpe'), contaVPD: um(pco, 'numClassA'),
      centroCusto: um(cc, 'codCentroCusto'), mesCusto: um(cc, 'mesReferencia'), anoCusto: um(cc, 'anoReferencia'), ugCusto: um(cc, 'codUgBenef'),
      tipoOB: um(ob, 'codTipoOB'), contaPagadora: um(filho(ob, 'numDomiBancPgto'), 'conta')
    });
    const r = linhaVazia();
    Object.assign(r, {
      cpf: um(db, 'codCredorDevedor'), valor: Number(um(db, 'vlr')), documento: um(db, 'numDocOrigem'),
      processo: um(db, 'txtProcesso'), ateste: um(db, 'dtAteste'), empenho: um(pco, 'numEmpe'), siorg: um(cc, 'codSIORG'),
      banco: um(fav, 'banco'), agencia: um(fav, 'agencia'), conta: um(fav, 'conta')
    });
    return r;
  });
  return { cfg, linhas };
}

const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const observacao = (cfg, r) => (cfg.modeloObservacao || '').replace(/\{DOCUMENTO\}/g, r.documento);
const siorgDe = (cfg, r) => (r.siorg || cfg.siorgPadrao || '').trim();

/** Gera o XML de submissão — mesma estrutura do mapa XML da planilha */
function gerarXML(cfg, linhas) {
  const L = [];
  const t = (n, s) => L.push('\t'.repeat(n) + s);
  const el = (n, tag, v) => t(n, `<${tag}>${esc(v)}</${tag}>`);
  L.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
  L.push('<sb:arquivo xmlns:ns2="http://services.docHabil.cpr.siafi.tesouro.fazenda.gov.br/" xmlns:sb="http://www.tesouro.gov.br/siafi/submissao" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">');
  t(1, '<sb:header>');
  el(2, 'sb:codigoLayout', 'DH001');
  el(2, 'sb:dataGeracao', isoParaBR(cfg.dataGeracao));
  el(2, 'sb:sequencialGeracao', cfg.sequencial);
  el(2, 'sb:anoReferencia', cfg.anoReferencia);
  el(2, 'sb:ugResponsavel', cfg.ugResponsavel);
  el(2, 'sb:cpfResponsavel', cfg.cpfResponsavel);
  t(1, '</sb:header>');
  t(1, '<sb:detalhes>');
  const obc = cfg.tipoOB !== 'OBP';
  for (const r of linhas) {
    const v = fmtValorXML(r.valor), obs = observacao(cfg, r);
    t(2, '<sb:detalhe>');
    t(3, '<ns2:CprDhCadastrar>');
    el(4, 'codUgEmit', cfg.ugEmitente);
    el(4, 'anoDH', cfg.anoDH);
    el(4, 'codTipoDH', cfg.tipoDH);
    t(4, '<dadosBasicos>');
    el(5, 'dtEmis', cfg.dataEmissao);
    el(5, 'dtVenc', cfg.dataVencimento);
    el(5, 'codUgPgto', cfg.ugPagadora);
    el(5, 'vlr', v);
    el(5, 'txtObser', obs);
    el(5, 'txtProcesso', r.processo);
    el(5, 'dtAteste', r.ateste);
    el(5, 'codCredorDevedor', r.cpf);
    el(5, 'dtPgtoReceb', cfg.dataVencimento);
    t(5, '<docOrigem>');
    el(6, 'codIdentEmit', cfg.emitenteDocOrigem);
    el(6, 'dtEmis', r.ateste);
    el(6, 'numDocOrigem', r.documento);
    el(6, 'vlr', v);
    t(5, '</docOrigem>');
    t(4, '</dadosBasicos>');
    t(4, '<pco>');
    el(5, 'numSeqItem', 1);
    el(5, 'codSit', cfg.situacao);
    el(5, 'codUgEmpe', cfg.ugEmpenho);
    t(5, '<pcoItem>');
    el(6, 'numSeqItem', 1);
    el(6, 'numEmpe', r.empenho);
    el(6, 'codSubItemEmpe', cfg.subitem);
    el(6, 'vlr', v);
    el(6, 'numClassA', cfg.contaVPD);
    t(5, '</pcoItem>');
    t(4, '</pco>');
    t(4, '<centroCusto>');
    el(5, 'numSeqItem', 1);
    el(5, 'codCentroCusto', cfg.centroCusto);
    el(5, 'mesReferencia', cfg.mesCusto);
    el(5, 'anoReferencia', cfg.anoCusto);
    el(5, 'codUgBenef', cfg.ugCusto);
    el(5, 'codSIORG', siorgDe(cfg, r));
    t(5, '<relPcoItem>');
    el(6, 'numSeqPai', 1);
    el(6, 'numSeqItem', 1);
    el(6, 'vlr', v);
    t(5, '</relPcoItem>');
    t(4, '</centroCusto>');
    t(4, '<dadosPgto>');
    el(5, 'codCredorDevedor', r.cpf);
    el(5, 'vlr', v);
    t(5, '<predoc>');
    el(6, 'txtObser', obs);
    t(6, '<predocOB>');
    el(7, 'codTipoOB', cfg.tipoOB);
    el(7, 'codCredorDevedor', r.cpf);
    t(7, '<numDomiBancFavo>');
    el(8, 'banco', obc ? r.banco : '001');
    el(8, 'agencia', obc ? r.agencia : cfg.agenciaUG);
    el(8, 'conta', obc ? r.conta : 'PAGAMENTO');
    t(7, '</numDomiBancFavo>');
    t(7, '<numDomiBancPgto>');
    el(8, 'conta', cfg.contaPagadora);
    t(7, '</numDomiBancPgto>');
    el(7, 'txtProcesso', r.processo);
    t(6, '</predocOB>');
    t(5, '</predoc>');
    t(4, '</dadosPgto>');
    t(3, '</ns2:CprDhCadastrar>');
    t(2, '</sb:detalhe>');
  }
  t(1, '</sb:detalhes>');
  t(1, '<sb:trailler>');
  el(2, 'sb:quantidadeDetalhe', linhas.length);
  t(1, '</sb:trailler>');
  L.push('</sb:arquivo>');
  return L.join('\r\n');
}

/* ------------------------------ Validação ------------------------------ */
const RE_DOC = /^[A-Za-z0-9\-\/.()]+$/;
/** Tamanhos máximos aceitos pelo SIAFI (comentários da planilha original) */
const MAX = { documento: 17, processo: 20 };
const ROTULOS = { nome: 'Nome', cpf: 'CPF', banco: 'Banco', agencia: 'Agência', conta: 'Conta', valor: 'Valor',
  empenho: 'Empenho', documento: 'Documento', ateste: 'Data de ateste', processo: 'Processo', siorg: 'SIORG' };

function validarLinha(cfg, r) {
  const p = [];
  const erro = (campo, msg) => p.push({ nivel: 'erro', campo, msg });
  const aviso = (campo, msg) => p.push({ nivel: 'aviso', campo, msg });
  if (!r.nome) aviso('nome', 'Nome em branco (não vai para o XML, mas ajuda na conferência).');
  if (!r.cpf) erro('cpf', 'CPF em branco.');
  else if (!/^\d{11}$/.test(r.cpf)) erro('cpf', 'CPF deve ter 11 dígitos, só números.');
  else if (!cpfValido(r.cpf)) erro('cpf', 'CPF com dígito verificador inválido.');
  if (!isFinite(r.valor)) erro('valor', 'Valor em branco ou inválido.');
  else if (r.valor <= 0) erro('valor', 'Valor deve ser maior que zero.');
  else if (Math.abs(r.valor * 100 - Math.round(r.valor * 100)) > 1e-6) erro('valor', 'Valor com mais de 2 casas decimais.');
  if (cfg.tipoOB !== 'OBP') {
    if (!/^\d{3}$/.test(r.banco)) erro('banco', 'Código do banco deve ter 3 dígitos.');
    if (!/^\d{4}$/.test(r.agencia)) erro('agencia', 'Agência deve ter 4 dígitos.');
    if (!r.conta) erro('conta', 'Conta em branco.');
    else if (!/^[0-9A-Z]+$/.test(r.conta)) erro('conta', 'Conta com caracteres inválidos.');
  }
  if (!r.empenho) erro('empenho', 'Empenho em branco.');
  else if (!/^\d{4}NE\d{6}$/.test(r.empenho)) erro('empenho', 'Empenho fora do formato AAAANE000000.');
  if (!r.documento) erro('documento', 'Documento de origem em branco.');
  else if (r.documento.length > MAX.documento) erro('documento', `Documento com mais de ${MAX.documento} caracteres.`);
  else if (!RE_DOC.test(r.documento)) erro('documento', 'Documento aceita só letras, números e - / . ( ) — sem espaço ou acento.');
  if (!r.ateste) erro('ateste', 'Data de ateste em branco.');
  else if (cfg.dataEmissao && r.ateste > cfg.dataEmissao) erro('ateste', 'Ateste deve ser igual ou anterior à data de emissão.');
  if (!r.processo) erro('processo', 'Processo em branco.');
  else if (r.processo.length > MAX.processo) erro('processo', `Processo com mais de ${MAX.processo} caracteres.`);
  else if (!RE_DOC.test(r.processo)) erro('processo', 'Processo aceita só números, letras e - / . ( ) — sem espaço ou acento.');
  const s = siorgDe(cfg, r);
  if (!s) erro('siorg', 'SIORG em branco e sem SIORG padrão.');
  else if (!/^\d+$/.test(s)) erro('siorg', 'SIORG deve conter só números.');
  return p;
}

function validarCfg(cfg, hoje = hojeISO()) {
  const p = [];
  const erro = msg => p.push({ nivel: 'erro', msg });
  const ug = (k, nome) => { if (!/^\d{6}$/.test(cfg[k] || '')) erro(`${nome} deve ter 6 dígitos.`); };
  if (!cfg.dataGeracao) erro('Data de geração do arquivo em branco.');
  if (!/^\d+$/.test(cfg.sequencial || '') || +cfg.sequencial < 1) erro('Sequencial de geração inválido.');
  if (!/^\d{4}$/.test(cfg.anoReferencia || '')) erro('Ano de referência do arquivo inválido.');
  ug('ugResponsavel', 'UG responsável');
  if (!cpfValido(cfg.cpfResponsavel || '')) erro('CPF do operador ausente ou inválido.');
  ug('ugEmitente', 'UG emitente'); ug('ugPagadora', 'UG pagadora'); ug('emitenteDocOrigem', 'Emitente do doc. origem');
  ug('ugEmpenho', 'UG empenho'); ug('ugCusto', 'UG custo');
  if (!/^\d{4}$/.test(cfg.anoDH || '')) erro('Ano DH inválido.');
  if (!cfg.tipoDH) erro('Tipo DH em branco.');
  if (!cfg.dataEmissao) erro('Data de emissão em branco.');
  if (!cfg.dataVencimento) erro('Data de vencimento/pagamento em branco.');
  else {
    if (cfg.dataEmissao && cfg.dataVencimento < cfg.dataEmissao) erro('Vencimento anterior à data de emissão.');
    if (cfg.dataVencimento < hoje) erro('Data de pagamento deve ser igual ou posterior à data corrente.');
  }
  if (!cfg.situacao) erro('Situação em branco.');
  if (!cfg.subitem) erro('Subitem em branco.');
  if (!cfg.contaVPD) erro('Conta VPD em branco.');
  if (!cfg.centroCusto) erro('Centro de custo em branco.');
  const mes = +cfg.mesCusto;
  if (!(mes >= 1 && mes <= 12)) erro('Mês de referência do custo deve ser de 1 a 12.');
  if (!/^\d{4}$/.test(cfg.anoCusto || '')) erro('Ano de referência do custo inválido.');
  if (cfg.tipoOB === 'OBP' && !/^\d{4}$/.test(cfg.agenciaUG || '')) erro('Agência da UG (OBP) deve ter 4 dígitos.');
  if (!cfg.contaPagadora) erro('Conta pagadora em branco.');
  if (!(cfg.modeloObservacao || '').trim()) erro('Modelo de observação em branco.');
  return p;
}

/** Validação completa do lote: retorna { geral, porLinha: Map(id -> problemas), avisosLote } */
function validarLote(cfg, linhas, hoje) {
  const porLinha = new Map();
  linhas.forEach(r => porLinha.set(r.id, validarLinha(cfg, r)));
  const avisosLote = [];
  const grupos = new Map();
  linhas.forEach((r, i) => { if (r.cpf) { if (!grupos.has(r.cpf)) grupos.set(r.cpf, []); grupos.get(r.cpf).push(i); } });
  for (const [cpf, idxs] of grupos) {
    if (idxs.length < 2) continue;
    const ls = idxs.map(i => linhas[i]);
    const iguais = new Set(ls.map(r => `${fmtValorXML(r.valor)}|${r.documento}|${r.empenho}`)).size < ls.length;
    const nome = ls.find(r => r.nome)?.nome || cpf;
    avisosLote.push({
      nivel: 'aviso', linhas: idxs.map(i => i + 1),
      msg: iguais
        ? `${nome} (${cpf}) aparece ${ls.length} vezes com mesmo valor, documento e empenho — possível duplicidade.`
        : `${nome} (${cpf}) aparece ${ls.length} vezes (valores ${ls.map(r => fmtBRL(r.valor)).join(' e ')}) — será gerado um DH para cada linha.`
    });
    idxs.forEach(i => porLinha.get(linhas[i].id).push({ nivel: 'aviso', campo: 'cpf', msg: `CPF repetido (${idxs.indexOf(i) + 1}ª ocorrência).`, dup: true }));
  }
  return { geral: validarCfg(cfg, hoje), porLinha, avisosLote };
}

if (typeof module !== 'undefined') {
  module.exports = { MAX, PADRAO, valoresVolateisPadrao, parseCSV, importarCSV, importarXML, gerarXML, validarLote, lerValor, lerData, cpfValido };
}

/* ============================== INTERFACE ============================== */
if (typeof document !== 'undefined') (function () {
  const $ = s => document.querySelector(s);
  const $$ = s => Array.from(document.querySelectorAll(s));
  const K_CFG = 'gerador-dh:parametros', K_LOTE = 'gerador-dh:lote';
  const ls = {
    get(k) { try { return JSON.parse(localStorage.getItem(k)); } catch { return null; } },
    set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* armazenamento indisponível */ } },
    del(k) { try { localStorage.removeItem(k); } catch { } }
  };

  let cfg = Object.assign({}, PADRAO, ls.get(K_CFG) || {}, valoresVolateisPadrao());
  let linhas = [];
  const sel = new Set();
  let ultimoClique = null;
  let passoAtual = 1;

  const lote = ls.get(K_LOTE);
  if (lote && Array.isArray(lote.linhas) && lote.linhas.length) {
    linhas = lote.linhas.map(r => Object.assign(linhaVazia(), r, { id: novoId(), valor: r.valor === null ? NaN : r.valor }));
    Object.assign(cfg, lote.volateis || {});
  }

  function salvar() {
    const fixo = {}; for (const k in cfg) if (!VOLATEIS.includes(k)) fixo[k] = cfg[k];
    ls.set(K_CFG, fixo);
    if (linhas.length) {
      const vol = {}; VOLATEIS.forEach(k => vol[k] = cfg[k]);
      ls.set(K_LOTE, { volateis: vol, linhas: linhas.map(r => Object.assign({}, r, { valor: isFinite(r.valor) ? r.valor : null })) });
    } else ls.del(K_LOTE);
  }

  function toast(msg, ms = 3200) {
    const t = $('#toast'); t.textContent = msg; t.hidden = false;
    clearTimeout(toast._t); toast._t = setTimeout(() => t.hidden = true, ms);
  }

  /* ---------- Passos ---------- */
  function irPara(n) {
    passoAtual = n;
    $$('[data-painel]').forEach(p => p.hidden = +p.dataset.painel !== n);
    $$('#passos button').forEach(b => b.classList.toggle('ativo', +b.dataset.passo === n));
    document.body.classList.toggle('largo', n === 3);
    if (n === 3) renderGrid();
    if (n === 4) renderConferencia();
    window.scrollTo({ top: 0 });
  }
  $$('#passos button').forEach(b => b.onclick = () => irPara(+b.dataset.passo));
  $$('[data-ir]').forEach(b => b.onclick = () => irPara(+b.dataset.ir));

  /* ---------- Passo 1: parâmetros ---------- */
  function preencherCfg() { $$('[data-cfg]').forEach(i => i.value = cfg[i.dataset.cfg] ?? ''); }
  $$('[data-cfg]').forEach(i => i.addEventListener('input', () => {
    let v = i.value;
    if (['cpfResponsavel', 'ugResponsavel', 'ugEmitente', 'ugPagadora', 'emitenteDocOrigem', 'ugEmpenho', 'ugCusto', 'agenciaUG', 'siorgPadrao'].includes(i.dataset.cfg)) {
      v = soDigitos(v); if (v !== i.value) i.value = v;
    }
    cfg[i.dataset.cfg] = v; salvar(); atualizarRodape();
  }));
  $('#btnRestaurarPadrao').onclick = () => {
    if (!confirm('Restaurar os parâmetros fixos para os valores padrão da planilha? (Dados da submissão e datas não mudam.)')) return;
    for (const k in PADRAO) if (!VOLATEIS.includes(k) && k !== 'cpfResponsavel') cfg[k] = PADRAO[k];
    preencherCfg(); salvar(); toast('Parâmetros restaurados.');
  };

  /* ---------- Passo 2: importação ---------- */
  async function lerArquivoTexto(arq) {
    const buf = await arq.arrayBuffer();
    try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); }
    catch { return new TextDecoder('windows-1252').decode(buf); }
  }
  async function processarCsv(arq) {
    const box = $('#resultadoImportacao');
    try {
      const { linhas: novas, notas } = importarCSV(await lerArquivoTexto(arq));
      if (linhas.length) {
        const substituir = confirm(`Já existem ${linhas.length} bolsistas no lote.\n\nOK = substituir pelo novo arquivo\nCancelar = acrescentar ao final`);
        linhas = substituir ? novas : linhas.concat(novas);
      } else linhas = novas;
      sel.clear(); salvar();
      const total = novas.reduce((s, r) => s + (isFinite(r.valor) ? r.valor : 0), 0);
      box.innerHTML = `<div class="import-ok"><b>${arq.name}</b>: ${novas.length} bolsistas importados, total ${fmtBRL(total)}.` +
        (notas.length ? `<br><br>Ajustes feitos na importação:<br>${notas.map(esc).join('<br>')}` : '') + `</div>`;
      atualizarRodape();
      setTimeout(() => irPara(3), notas.length ? 1800 : 600);
    } catch (e) {
      box.innerHTML = `<div class="import-erro">${esc(e.message)}</div>`;
    }
  }
  const zona = $('#zonaCsv');
  $('#arquivoCsv').onchange = e => { if (e.target.files[0]) processarCsv(e.target.files[0]); e.target.value = ''; };
  zona.ondragover = e => { e.preventDefault(); zona.classList.add('sobre'); };
  zona.ondragleave = () => zona.classList.remove('sobre');
  zona.ondrop = e => { e.preventDefault(); zona.classList.remove('sobre'); if (e.dataTransfer.files[0]) processarCsv(e.dataTransfer.files[0]); };

  $('#btnAbrirXml').onclick = () => $('#arquivoXml').click();
  $('#arquivoXml').onchange = async e => {
    const arq = e.target.files[0]; e.target.value = '';
    if (!arq) return;
    try {
      const r = importarXML(await lerArquivoTexto(arq), DOMParser);
      if (linhas.length && !confirm(`Substituir o lote atual (${linhas.length} bolsistas) pelo conteúdo de ${arq.name}?`)) return;
      Object.assign(cfg, r.cfg); linhas = r.linhas; sel.clear();
      preencherCfg(); salvar(); atualizarRodape();
      toast(`${arq.name}: ${linhas.length} documentos carregados. Os nomes não existem no XML.`);
      irPara(3);
    } catch (err) { toast('Não foi possível ler o XML: ' + err.message, 5000); }
  };

  $('#btnLimpar').onclick = () => {
    if (!linhas.length) return toast('O lote já está vazio.');
    if (!confirm(`Apagar os ${linhas.length} bolsistas do lote atual? Os parâmetros fixos são mantidos.`)) return;
    linhas = []; sel.clear(); Object.assign(cfg, valoresVolateisPadrao());
    preencherCfg(); salvar(); renderGrid(); atualizarRodape(); $('#resultadoImportacao').innerHTML = '';
    toast('Lote apagado.');
  };

  /* ---------- Passo 3: grade ---------- */
  const COLS = [
    { k: 'nome', cls: 'nome' }, { k: 'cpf', cls: 'w-cpf', max: 11 }, { k: 'banco', cls: 'w-banco', max: 3 }, { k: 'agencia', cls: 'w-ag', max: 4 },
    { k: 'conta', cls: 'w-conta', max: 12 }, { k: 'valor', cls: 'w-val' }, { k: 'empenho', cls: 'w-emp', max: 12 },
    { k: 'documento', cls: 'w-doc', max: MAX.documento, ph: 'OSPB-122/26-CEXT' },
    { k: 'ateste', cls: 'w-data', tipo: 'date' }, { k: 'processo', cls: 'w-proc', max: MAX.processo }, { k: 'siorg', cls: 'w-siorg', max: 10 }
  ];
  function normalizar(k, v) {
    v = String(v ?? '').trim();
    switch (k) {
      case 'cpf': return soDigitos(v);
      case 'banco': { const d = soDigitos(v); return d ? d.slice(-3).padStart(3, '0') : ''; }
      case 'agencia': { const d = soDigitos(v); return d ? d.padStart(4, '0') : ''; }
      case 'conta': return v.replace(/[^0-9A-Za-z]/g, '').toUpperCase();
      case 'valor': return lerValor(v);
      case 'ateste': return lerData(v);
      case 'empenho': return v.toUpperCase().replace(/\s/g, '');
      case 'documento': case 'processo': return v.replace(/\s/g, '');
      case 'siorg': return soDigitos(v);
      default: return v;
    }
  }
  const visiveis = () => {
    const q = semAcento($('#busca').value).toLowerCase().trim();
    const so = $('#soPendentes').checked;
    let val = so ? validarLote(cfg, linhas) : null;
    return linhas.filter(r => {
      if (q && !semAcento(r.nome).toLowerCase().includes(q) && !r.cpf.includes(soDigitos(q) || '§')) return false;
      if (so && !val.porLinha.get(r.id).some(p => p.nivel === 'erro')) return false;
      return true;
    });
  };
  function valorCelula(r, k) {
    if (k === 'valor') return fmtValorCampo(r.valor);
    return r[k] ?? '';
  }
  const tbody = $('#grid tbody');
  function renderGrid() {
    const tb = tbody;
    const vis = visiveis();
    $('#gridVazio').hidden = linhas.length > 0;
    const frag = document.createDocumentFragment();
    vis.forEach(r => {
      const tr = document.createElement('tr');
      tr.dataset.id = r.id;
      let html = `<td class="c-sel-td"><input type="checkbox" class="chk" ${sel.has(r.id) ? 'checked' : ''}></td><td class="n">${linhas.indexOf(r) + 1}</td>`;
      COLS.forEach((c, ci) => {
        const inp = `<input data-k="${c.k}" data-ci="${ci}" type="${c.tipo || 'text'}" value="${esc(valorCelula(r, c.k))}"` +
          `${c.k === 'siorg' ? ` placeholder="${esc(cfg.siorgPadrao)}"` : c.ph ? ` placeholder="${c.ph}"` : ''}` +
          `${c.max ? ` maxlength="${c.max}"` : ''} class="${c.cls}">`;
        html += `<td class="${c.cls}">` + (c.k === 'nome' ? `<div class="cel-nome">${inp}<span class="tags"></span></div>` : inp) + `</td>`;
      });
      html += `<td><button class="btn-x" title="Remover linha">×</button></td>`;
      tr.innerHTML = html;
      frag.appendChild(tr);
    });
    tb.replaceChildren(frag);
    atualizarMarcacoes();
  }
  /** Atualiza destaques de erro, etiquetas e seleção sem recriar as células (não perde o foco) */
  function atualizarMarcacoes() {
    const val = validarLote(cfg, linhas);
    tbody.querySelectorAll('tr').forEach(tr => {
      const probs = val.porLinha.get(tr.dataset.id); if (!probs) return;
      tr.classList.toggle('sel', sel.has(tr.dataset.id));
      tr.querySelector('.chk').checked = sel.has(tr.dataset.id);
      tr.querySelectorAll('input[data-k]').forEach(inp => {
        const p = probs.find(p => p.campo === inp.dataset.k && p.nivel === 'erro');
        inp.classList.toggle('invalido', !!p);
        inp.title = p ? p.msg : (inp.dataset.k === 'nome' ? inp.value : inp.dataset.k === 'documento' ? `Máximo ${MAX.documento} caracteres` : '');
      });
      const nErros = probs.filter(p => p.nivel === 'erro').length, dup = probs.find(p => p.dup);
      tr.querySelector('.tags').innerHTML = (nErros ? `<span class="tag erro" title="${nErros} erro(s)">${nErros}</span>` : '') +
        (dup ? `<span class="tag aviso" title="${esc(dup.msg)}">repetido</span>` : '');
    });
    const vis = visiveis();
    $('#selTodos').checked = vis.length > 0 && vis.every(r => sel.has(r.id));
    $('#massaInfo').textContent = `${sel.size} selecionado${sel.size === 1 ? '' : 's'}`;
  }
  const linhaPorId = id => linhas.find(r => r.id === id);

  tbody.addEventListener('change', e => {
    const tr = e.target.closest('tr'); if (!tr) return;
    const k = e.target.dataset.k; if (!k) return;
    const r = linhaPorId(tr.dataset.id);
    r[k] = normalizar(k, e.target.value);
    e.target.value = valorCelula(r, k);
    salvar(); atualizarMarcacoes(); atualizarRodape();
  });
  tbody.addEventListener('click', e => {
    const tr = e.target.closest('tr'); if (!tr) return;
    const id = tr.dataset.id;
    if (e.target.classList.contains('btn-x')) {
      const r = linhaPorId(id);
      if (!confirm(`Remover ${r.nome || r.cpf || 'esta linha'} do lote?`)) return;
      linhas = linhas.filter(x => x.id !== id); sel.delete(id); salvar(); renderGrid(); atualizarRodape(); return;
    }
    if (e.target.classList.contains('chk')) {
      const vis = visiveis().map(r => r.id);
      const marcar = e.target.checked;
      if (e.shiftKey && ultimoClique && vis.includes(ultimoClique)) {
        const [a, b] = [vis.indexOf(ultimoClique), vis.indexOf(id)].sort((x, y) => x - y);
        vis.slice(a, b + 1).forEach(x => marcar ? sel.add(x) : sel.delete(x));
      } else marcar ? sel.add(id) : sel.delete(id);
      ultimoClique = id; atualizarMarcacoes();
    }
  });
  // Colar bloco copiado do Excel (várias linhas/colunas) a partir da célula atual
  tbody.addEventListener('paste', e => {
    const k = e.target.dataset && e.target.dataset.k; if (!k) return;
    const txt = (e.clipboardData || window.clipboardData).getData('text');
    if (!/[\t\n]/.test(txt.replace(/\r?\n$/, ''))) return;
    e.preventDefault();
    const mat = txt.replace(/\r?\n$/, '').split(/\r?\n/).map(l => l.split('\t'));
    const vis = visiveis();
    const r0 = vis.findIndex(r => r.id === e.target.closest('tr').dataset.id);
    const c0 = +e.target.dataset.ci;
    let n = 0; const recusados = [];
    mat.forEach((lin, i) => {
      const r = vis[r0 + i]; if (!r) return;
      lin.forEach((v, j) => {
        const c = COLS[c0 + j]; if (!c) return;
        const nv = normalizar(c.k, v);
        if (MAX[c.k] && nv.length > MAX[c.k]) { recusados.push(`linha ${linhas.indexOf(r) + 1} (${ROTULOS[c.k]})`); return; }
        r[c.k] = nv; n++;
      });
    });
    salvar(); renderGrid(); atualizarRodape();
    toast(`${n} células coladas em ${Math.min(mat.length, vis.length - r0)} linhas.` +
      (recusados.length ? ` ${recusados.length} valor(es) acima do tamanho máximo foram recusados: ${recusados.slice(0, 5).join(', ')}${recusados.length > 5 ? '…' : ''}.` : ''), recusados.length ? 7000 : 3200);
  });
  $('#selTodos').onchange = e => { visiveis().forEach(r => e.target.checked ? sel.add(r.id) : sel.delete(r.id)); atualizarMarcacoes(); };
  $('#btnDesmarcar').onclick = () => { sel.clear(); atualizarMarcacoes(); };
  $('#busca').oninput = renderGrid;
  $('#soPendentes').onchange = renderGrid;
  $('#btnAplicar').onclick = () => {
    if (!sel.size) return toast('Selecione as linhas primeiro (Shift+clique marca um intervalo).');
    const campos = { empenho: '#mEmpenho', documento: '#mDocumento', ateste: '#mAteste', processo: '#mProcesso', siorg: '#mSiorg' };
    const aplicar = {};
    for (const k in campos) { const v = $(campos[k]).value.trim(); if (v) aplicar[k] = normalizar(k, v); }
    for (const k in aplicar) if (MAX[k] && aplicar[k].length > MAX[k]) return toast(`${ROTULOS[k]} passa de ${MAX[k]} caracteres. Corrija antes de aplicar.`, 4500);
    if (!Object.keys(aplicar).length) return toast('Preencha ao menos um campo para aplicar.');
    linhas.forEach(r => { if (sel.has(r.id)) Object.assign(r, aplicar); });
    salvar(); renderGrid(); atualizarRodape();
    toast(`${Object.keys(aplicar).length} campo(s) aplicados a ${sel.size} linha(s).`);
  };
  $('#btnAdicionarLinha').onclick = () => {
    const r = linhaVazia(); linhas.push(r); salvar(); $('#busca').value = ''; $('#soPendentes').checked = false; renderGrid(); atualizarRodape();
    const el = tbody.querySelector(`tr[data-id="${r.id}"] input[data-k="nome"]`); if (el) { el.scrollIntoView({ block: 'center' }); el.focus(); }
  };

  /* ---------- Passo 4: conferência ---------- */
  function resumo(chave, rotulo) {
    const m = new Map();
    linhas.forEach(r => { const c = r[chave] || '(em branco)'; const g = m.get(c) || { n: 0, v: 0 }; g.n++; g.v += isFinite(r.valor) ? r.valor : 0; m.set(c, g); });
    const ord = [...m.entries()].sort((a, b) => a[0].localeCompare(b[0], 'pt-BR', { numeric: true }));
    const tot = ord.reduce((s, [, g]) => s + g.v, 0);
    return `<thead><tr><th>${rotulo}</th><th class="num">Bolsistas</th><th class="num">Valor</th></tr></thead><tbody>` +
      ord.map(([c, g]) => `<tr><td>${esc(c)}</td><td class="num">${g.n}</td><td class="num">${fmtBRL(g.v)}</td></tr>`).join('') +
      `</tbody><tfoot><tr><td>Total</td><td class="num">${linhas.length}</td><td class="num">${fmtBRL(tot)}</td></tr></tfoot>`;
  }
  function coletarProblemas() {
    const val = validarLote(cfg, linhas);
    const lista = [];
    val.geral.forEach(p => lista.push({ ...p, onde: 'Parâmetros', passo: 1 }));
    linhas.forEach((r, i) => {
      const ps = val.porLinha.get(r.id).filter(p => !p.dup);
      for (const nivel of ['erro', 'aviso']) {
        const doNivel = ps.filter(p => p.nivel === nivel);
        if (!doNivel.length) continue;
        const brancos = doNivel.filter(p => / em branco/.test(p.msg) && p.campo !== 'nome');
        const outros = doNivel.filter(p => !brancos.includes(p));
        const partes = [];
        if (brancos.length) partes.push('falta preencher ' + brancos.map(p => ROTULOS[p.campo]).join(', '));
        outros.forEach(p => partes.push(p.msg.replace(/\.$/, '')));
        lista.push({ nivel, msg: partes.join('; ') + '.', onde: `Linha ${i + 1} · ${r.nome || r.cpf || 'sem nome'}`, passo: 3, id: r.id, campo: doNivel[0].campo });
      }
    });
    val.avisosLote.forEach(p => lista.push({ ...p, onde: `Linhas ${p.linhas.join(', ')}`, passo: 3 }));
    if (!linhas.length) lista.unshift({ nivel: 'erro', msg: 'Nenhum bolsista no lote.', onde: 'Lote', passo: 2 });
    lista.sort((a, b) => (a.nivel === 'erro' ? 0 : 1) - (b.nivel === 'erro' ? 0 : 1));
    return lista;
  }
  function renderConferencia() {
    const total = linhas.reduce((s, r) => s + (isFinite(r.valor) ? r.valor : 0), 0);
    const probs = coletarProblemas();
    const nE = probs.filter(p => p.nivel === 'erro').length, nA = probs.length - nE;
    const cpfs = new Set(linhas.map(r => r.cpf).filter(Boolean)).size;
    $('#kpis').innerHTML =
      `<div class="kpi"><span>Registros (DHs)</span><b>${linhas.length}</b></div>` +
      `<div class="kpi"><span>Valor total</span><b>${fmtBRL(total)}</b></div>` +
      `<div class="kpi"><span>CPFs distintos</span><b>${cpfs}</b></div>` +
      `<div class="kpi ${nE ? 'erro' : 'ok'}"><span>Erros (bloqueiam a exportação)</span><b>${nE}</b></div>` +
      `<div class="kpi ${nA ? 'aviso' : 'ok'}"><span>Avisos</span><b>${nA}</b></div>`;
    $('#resumoDoc').innerHTML = resumo('documento', 'Documento');
    $('#resumoEmp').innerHTML = resumo('empenho', 'Empenho');
    const box = $('#listaProblemas');
    if (!probs.length) { box.innerHTML = '<div class="tudo-ok">Nenhuma divergência encontrada. O arquivo está pronto para exportar.</div>'; return; }
    const MAX = 200;
    box.innerHTML = probs.slice(0, MAX).map((p, i) =>
      `<div class="problema ${p.nivel}"><span class="tipo">${p.nivel}</span><span><a data-i="${i}">${esc(p.onde)}</a> — ${esc(p.msg)}</span></div>`).join('') +
      (probs.length > MAX ? `<p class="ajuda">… e mais ${probs.length - MAX}. Use “Só pendências” no passo 3.</p>` : '');
    box.onclick = e => {
      const a = e.target.closest('a[data-i]'); if (!a) return;
      const p = probs[+a.dataset.i];
      $('#busca').value = ''; $('#soPendentes').checked = false;
      irPara(p.passo);
      if (p.id) {
        const el = tbody.querySelector(`tr[data-id="${p.id}"] input[data-k="${p.campo}"]`);
        if (el) { el.scrollIntoView({ block: 'center' }); el.focus(); }
      }
    };
  }
  $('#btnPrevia').onclick = () => {
    const pre = $('#previa');
    if (!pre.hidden) { pre.hidden = true; return; }
    const xml = gerarXML(cfg, linhas.slice(0, 2));
    pre.textContent = xml + (linhas.length > 2 ? `\n\n… prévia mostra 2 de ${linhas.length} documentos` : '');
    pre.hidden = false;
  };
  $('#btnExportar').onclick = () => {
    const probs = coletarProblemas();
    const nE = probs.filter(p => p.nivel === 'erro').length, nA = probs.length - nE;
    if (nE) { renderConferencia(); return toast(`Corrija ${nE} erro(s) antes de exportar. A lista está acima.`, 4500); }
    if (nA && !confirm(`Há ${nA} aviso(s) na conferência. Exportar mesmo assim?`)) return;
    let nome = $('#nomeArquivo').value.trim() || 'PESQUISA.xml';
    if (!/\.xml$/i.test(nome)) nome += '.xml';
    const blob = new Blob([gerarXML(cfg, linhas)], { type: 'application/xml' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = nome;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
    const total = linhas.reduce((s, r) => s + r.valor, 0);
    toast(`${nome} gerado: ${linhas.length} documentos, ${fmtBRL(total)}.`, 5000);
  };

  /* ---------- Rodapé ---------- */
  function atualizarRodape() {
    const total = linhas.reduce((s, r) => s + (isFinite(r.valor) ? r.valor : 0), 0);
    $('#rRegistros').textContent = `${linhas.length} registro${linhas.length === 1 ? '' : 's'}`;
    $('#rTotal').textContent = fmtBRL(total);
    const st = $('#rStatus');
    if (!linhas.length) { st.textContent = 'Importe o CSV para começar'; st.className = ''; }
    else {
      const nE = coletarProblemas().filter(p => p.nivel === 'erro').length;
      st.textContent = nE ? `${nE} pendência${nE === 1 ? '' : 's'} para corrigir` : 'Pronto para exportar';
      st.className = nE ? 'erro' : 'ok';
    }
    if (passoAtual === 4) renderConferencia();
  }

  /* ---------- Tema claro/escuro ---------- */
  const ICONES = {
    escuro: '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/></svg>',
    claro: '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></svg>'
  };
  function aplicarTema(t) {
    document.documentElement.dataset.tema = t;
    const outro = t === 'escuro' ? 'claro' : 'escuro';
    $('#btnTema').innerHTML = ICONES[outro] + `<span>Modo ${outro}</span>`;
    try { localStorage.setItem('gerador-dh:tema', t); } catch { }
  }
  $('#btnTema').onclick = () => aplicarTema(document.documentElement.dataset.tema === 'escuro' ? 'claro' : 'escuro');
  aplicarTema(document.documentElement.dataset.tema === 'claro' ? 'claro' : 'escuro');

  preencherCfg();
  atualizarRodape();
  if (linhas.length) toast(`Lote em andamento recuperado: ${linhas.length} bolsistas.`);
})();
