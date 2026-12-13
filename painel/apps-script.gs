/**
 * Domi Cerimonial · "Monte o Seu Grande Dia"
 * Recebe as respostas do jogo na aba "Respostas" e entrega os dados ao painel.
 *
 * Instalação (já feita na conta da Montaggio):
 *   1. script.google.com > Novo projeto > colar este arquivo.
 *   2. Trocar PLANILHA_ID pelo ID da planilha e CHAVE_PAINEL por uma chave longa (é a senha do painel).
 *   3. Implantar > Nova implantação > App da Web
 *      Executar como: Eu · Quem pode acessar: Qualquer pessoa.
 *   4. Copiar a URL /exec para CONFIG.LEAD_ENDPOINT do jogo e ENDPOINT do painel.
 *
 * Segurança:
 *   - Qualquer pessoa pode ENVIAR respostas (o jogo é público), mas tudo é
 *     validado aqui: só campos conhecidos, tamanhos limitados, telefone só com
 *     dígitos e o texto livre ("Outros") só em linguagem natural.
 *   - LER as respostas exige a chave do painel.
 *   - Nome e WhatsApp só são gravados com o consentimento marcado (LGPD).
 */

const CHAVE_PAINEL = 'TROQUE-POR-UMA-CHAVE-LONGA';
const PLANILHA_ID = 'COLE-AQUI-O-ID-DA-PLANILHA';   // o trecho entre /d/ e /edit na URL da planilha
const ABA = 'Respostas';
const CAB = ['ID', 'Início', 'Atualizado', 'Tipo', 'Status', 'Etapa', 'Progresso (%)', 'Contatado',
  'Nome', 'WhatsApp', 'Consentimento', 'Quem celebra', 'Data do evento', 'Convidados',
  'Formato / local', 'Estilo / tema', 'Look', 'Momentos / estrutura', 'Preocupações',
  'Outros (texto livre)', 'Detalhes', 'Origem', 'Respostas (JSON)'];
const COL = {}; CAB.forEach(function (k, i) { COL[k] = i + 1; });
const TIPOS = ['Casamento', 'Bodas', 'Aniversário', 'Corporativo'];
const STATUS = ['Jogando', 'Viu o convite', 'Deixou contato', 'Chamou no WhatsApp'];
const TXT_MAX = 150;

/* ---------------------------------------------------------------- entrada */
function doGet() { return json({ ok: true, servico: 'Domi Cerimonial · respostas do jogo' }); }

function doPost(e) {
  var b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, erro: 'formato' }); }
  if (!b || typeof b !== 'object') return json({ ok: false, erro: 'formato' });
  return b.acao ? painel(b) : registrar(b);
}

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------------------------------------------------------------- planilha */
function aba() {
  var ss = SpreadsheetApp.openById(PLANILHA_ID);
  var sh = ss.getSheetByName(ABA);
  if (!sh) sh = ss.insertSheet(ABA, 0);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, CAB.length).setValues([CAB]).setFontWeight('bold')
      .setBackground('#431c6d').setFontColor('#f2dba0');
    sh.setFrozenRows(1);
    formatar(sh, 2);
  }
  return sh;
}

// texto puro: o Sheets não transforma telefone em número nem "13/12/2027" em data americana
function formatar(sh, de) {
  var n = sh.getMaxRows() - de + 1; if (n < 1) return;
  ['ID', 'WhatsApp', 'Data do evento', 'Convidados'].forEach(function (k) { sh.getRange(de, COL[k], n, 1).setNumberFormat('@'); });
  sh.getRange(de, COL['Início'], n, 2).setNumberFormat('dd/MM/yyyy HH:mm');
}
function garantirLinha(sh, linha) {
  var max = sh.getMaxRows();
  if (linha > max) { sh.insertRowsAfter(max, 1000); formatar(sh, max + 1); }
}

function acharLinha(sh, id) {
  var n = sh.getLastRow(); if (n < 2) return 0;
  var f = sh.getRange(2, 1, n - 1, 1).createTextFinder(id).matchEntireCell(true).findNext();
  return f ? f.getRow() : 0;
}

/* ---------------------------------------------------------------- validação */
function limpo(v, max) {
  if (v == null) return '';
  return String(v).replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max || 80);
}
// na célula, texto começando com = + - @ viraria fórmula
function celula(v) { var s = String(v == null ? '' : v); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function inteiro(v, min, max) { var n = Math.round(Number(v)); return isFinite(n) ? Math.min(max, Math.max(min, n)) : min; }

/* Mesma regra do jogo: frase em linguagem natural, até 150 caracteres, sem código nem links. */
function textoNatural(raw) {
  var t = String(raw || '').normalize('NFC').replace(/\s+/g, ' ').trim();
  if (!t || t.length > TXT_MAX) return { ok: false };
  if (!/^[\p{L}\p{M}\p{N} .,!?:'"()%\-–—\/]+$/u.test(t)) return { ok: false };
  var letras = (t.match(/\p{L}/gu) || []).length, semEspaco = t.replace(/ /g, '').length;
  var codigo = /(https?:|www\.|\/\/|--|[\p{L}\p{N}_]\(|\)\s*\{|\)\.\p{L}|\.[a-z]{2,4}\b(?!\s)|\b(function|return|const|var|let|eval|script|select|insert|update|delete|drop|from|where|null|undefined|true|false)\b)/iu;
  if (letras < 3 || letras / semEspaco < 0.6 || codigo.test(t) || /(\S)\1{4,}/u.test(t)) return { ok: false };
  return { ok: true, t: t };
}

const CAMPOS = {
  data: 's', nome: 's', whatsapp: 'tel', origem: 's', nome1: 's', nome2: 's', estilos: 'a', estilosNao: 'a',
  trajes: 'a', formato: 's', convidados: 's', momentos: 'a', preocupacao: 'a', preocupacaoOutros: 'livre',
  anos: 'n', boda: 's', aniversariante: 's', paraMim: 'b', surpresa: 'b', idade: 'n', temas: 'a', local: 's',
  empresa: 's', evento: 's', objetivo: 's', participantes: 's', estrutura: 'a', consentimento: 'c'
};
const PESSOAIS = ['nome', 'whatsapp', 'nome1', 'nome2', 'aniversariante', 'consentimento'];

function limpar(r) {
  var o = {}; if (!r || typeof r !== 'object') return o;
  Object.keys(CAMPOS).forEach(function (k) {
    if (!(k in r) || r[k] == null || r[k] === '') return;
    var v = r[k], t = CAMPOS[k];
    if (t === 's') { var s = limpo(v, 80); if (s) o[k] = s; }
    else if (t === 'n') { var n = Number(v); if (isFinite(n)) o[k] = Math.round(n); }
    else if (t === 'b') o[k] = !!v;
    else if (t === 'a') o[k] = (Array.isArray(v) ? v : [v]).filter(function (x) { return x != null && x !== ''; }).slice(0, 20).map(function (x) { return limpo(x, 60); });
    else if (t === 'tel') { var d = String(v).replace(/\D/g, ''); if (d.length >= 10 && d.length <= 13) o[k] = d; }
    else if (t === 'livre') { var z = textoNatural(v); if (z.ok) o[k] = z.t; }
    else if (t === 'c') { if (v && v.aceito === true) o[k] = { aceito: true, texto: limpo(v.texto, 300), em: limpo(v.em, 40) }; }
  });
  return o;
}

/* ---------------------------------------------------------------- jogo → planilha */
function registrar(b) {
  var id = String(b.sid || '');
  if (!/^[a-z0-9-]{8,40}$/i.test(id)) return json({ ok: false, erro: 'sid' });
  if (['progresso', 'lead', 'whatsapp'].indexOf(b.evt) < 0) return json({ ok: false, erro: 'evt' });

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return json({ ok: false, erro: 'ocupado' });
  try {
    var sh = aba(), agora = new Date(), linha = acharLinha(sh, id);
    var atual = linha ? sh.getRange(linha, 1, 1, CAB.length).getValues()[0] : null;
    var val = function (k) { return atual ? atual[COL[k] - 1] : ''; };
    var tipo = TIPOS.indexOf(b.tipo) >= 0 ? b.tipo : val('Tipo');
    if (TIPOS.indexOf(tipo) < 0) return json({ ok: false, erro: 'tipo' });
    if (!atual && b.evt === 'whatsapp') return json({ ok: false, erro: 'sessao' });   // o contato (com consentimento) pode abrir a linha

    var resp = {}; try { resp = JSON.parse(val('Respostas (JSON)') || '{}'); } catch (e) { resp = {}; }
    var status = val('Status') || STATUS[0];
    var etapa = Number(val('Etapa')) || 0, pct = Number(val('Progresso (%)')) || 0;
    var sobe = function (s) { if (STATUS.indexOf(s) > STATUS.indexOf(status)) status = s; };

    if (b.evt === 'progresso') {
      var r = limpar(b.respostas);
      PESSOAIS.forEach(function (k) { delete r[k]; });   // dado pessoal só com consentimento
      Object.keys(r).forEach(function (k) { resp[k] = r[k]; });
      etapa = Math.max(etapa, inteiro(b.etapa, 0, 40));
      pct = Math.max(pct, inteiro(b.pct, 0, 100));
      if (b.convite) sobe('Viu o convite');
    } else if (b.evt === 'lead') {
      var l = limpar(b.respostas);
      if (!l.consentimento || !l.whatsapp || !l.nome) return json({ ok: false, erro: 'lead' });
      Object.keys(l).forEach(function (k) { resp[k] = l[k]; });
      sobe('Deixou contato'); pct = Math.max(pct, 100);
    } else {
      if (STATUS.indexOf(status) < 2) return json({ ok: false, erro: 'sem_contato' });
      sobe('Chamou no WhatsApp');
    }

    var valores = montar(id, atual ? val('Início') : agora, agora, tipo, status, etapa, pct, resp);
    if (!linha) { linha = Math.max(sh.getLastRow(), 1) + 1; garantirLinha(sh, linha); sh.getRange(linha, COL['Contatado']).insertCheckboxes(); }
    var contatado = atual ? val('Contatado') === true : false;
    valores[COL['Contatado'] - 1] = contatado;
    sh.getRange(linha, 1, 1, CAB.length).setValues([valores]);
    return json({ ok: true });
  } finally { lock.releaseLock(); }
}

function montar(id, inicio, agora, tipo, status, etapa, pct, r) {
  var j = function (a) { return (a || []).join(', '); };
  var quem = tipo === 'Corporativo' ? r.empresa
    : tipo === 'Aniversário' ? [r.aniversariante, r.idade ? r.idade + ' anos' : ''].filter(Boolean).join(' · ')
    : [r.nome1, r.nome2].filter(Boolean).join(' & ');
  var detalhes = tipo === 'Bodas' ? (r.boda ? 'Bodas de ' + r.boda : '') + (r.anos ? ' (' + r.anos + ' anos)' : '')
    : tipo === 'Aniversário' ? (r.surpresa ? 'Festa surpresa' : r.paraMim ? 'A festa é de quem jogou' : '')
    : tipo === 'Corporativo' ? (r.objetivo || '') : '';
  var linha = [];
  linha[COL['ID'] - 1] = id;
  linha[COL['Início'] - 1] = inicio;
  linha[COL['Atualizado'] - 1] = agora;
  linha[COL['Tipo'] - 1] = tipo;
  linha[COL['Status'] - 1] = status;
  linha[COL['Etapa'] - 1] = etapa;
  linha[COL['Progresso (%)'] - 1] = pct;
  linha[COL['Contatado'] - 1] = false;
  linha[COL['Nome'] - 1] = celula(r.nome || '');
  linha[COL['WhatsApp'] - 1] = r.whatsapp || '';
  linha[COL['Consentimento'] - 1] = r.consentimento ? 'Sim, em ' + r.consentimento.em : '';
  linha[COL['Quem celebra'] - 1] = celula(quem || '');
  linha[COL['Data do evento'] - 1] = celula(r.data || '');
  linha[COL['Convidados'] - 1] = celula(r.convidados || r.participantes || '');
  linha[COL['Formato / local'] - 1] = celula(r.formato || r.local || r.evento || '');
  linha[COL['Estilo / tema'] - 1] = celula(j(r.estilos || r.temas));
  linha[COL['Look'] - 1] = celula(j(r.trajes));
  linha[COL['Momentos / estrutura'] - 1] = celula(j(r.momentos || r.estrutura));
  linha[COL['Preocupações'] - 1] = celula(j(r.preocupacao));
  linha[COL['Outros (texto livre)'] - 1] = celula(r.preocupacaoOutros || '');
  linha[COL['Detalhes'] - 1] = celula(detalhes);
  linha[COL['Origem'] - 1] = celula(r.origem || '');
  linha[COL['Respostas (JSON)'] - 1] = JSON.stringify(r);
  return linha;
}

/* ---------------------------------------------------------------- planilha → painel */
function painel(b) {
  if (!b.chave || String(b.chave) !== CHAVE_PAINEL) { Utilities.sleep(600); return json({ ok: false, erro: 'chave' }); }
  var sh = aba();

  if (b.acao === 'listar') {
    var n = sh.getLastRow();
    var vals = n < 2 ? [] : sh.getRange(2, 1, n - 1, CAB.length).getValues();
    var itens = vals.filter(function (v) { return v[0]; }).map(function (v) {
      var g = function (k) { return v[COL[k] - 1]; };
      var r = {}; try { r = JSON.parse(g('Respostas (JSON)') || '{}'); } catch (e) { }
      return {
        id: String(g('ID')), inicio: g('Início'), atualizado: g('Atualizado'), tipo: g('Tipo'), status: g('Status'),
        etapa: g('Etapa'), pct: g('Progresso (%)'), contatado: g('Contatado') === true, respostas: r
      };
    });
    return json({ ok: true, agora: new Date(), itens: itens });
  }

  if (b.acao === 'contatado') {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) return json({ ok: false, erro: 'ocupado' });
    try {
      var linha = acharLinha(sh, String(b.id || ''));
      if (!linha) return json({ ok: false, erro: 'id' });
      sh.getRange(linha, COL['Contatado']).setValue(b.valor === true);
      return json({ ok: true });
    } finally { lock.releaseLock(); }
  }
  return json({ ok: false, erro: 'acao' });
}

/* Rode uma vez no editor para autorizar o acesso à planilha e criar a aba "Respostas". */
function instalar() { aba(); }
