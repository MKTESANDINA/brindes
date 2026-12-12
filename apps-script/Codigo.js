/**
 * Sistema de saída de brindes · Promo Shopper
 * Base de dados na Planilha Google. Cole este código em Extensões > Apps Script da planilha
 * e publique uma NOVA VERSÃO da implantação (a URL continua a mesma).
 *
 * Abas criadas sozinhas:
 *  - "Lançamentos": uma linha por envio do formulário (com a campanha).
 *  - "Campanhas":   uma linha por campanha (nome, brinde, semanas).
 *  - "Clientes":    os clientes de cada campanha (região, setor, SAP, cota...).
 *  - "Usuarios":    quem pode entrar (Matrícula, Nome, Ativo). A matrícula é a senha.
 *                   Ativo = SIM (ou vazio) libera; NÃO bloqueia na hora.
 *                   Perfil (coluna E) = ADMIN ou PROMOTOR (vazio = PROMOTOR).
 *                   Enquanto ninguém for ADMIN, todos veem tudo. Depois do primeiro
 *                   ADMIN, promotor só lança saídas; Acompanhamento, Dashboard e
 *                   Upload ficam só para ADMIN.
 *
 * Desde a versão 3 tudo exige login. O site manda a matrícula, recebe um token
 * assinado (vale 12 horas) e envia esse token em toda leitura e gravação.
 *
 * GET  ?acao=info                -> versão e se exige login (sem token)
 * POST {acao:"login", matricula} -> token (a matrícula é o acesso)
 * GET  ?acao=campanhas           -> lista de campanhas com clientes
 * GET  ?campanha=<id>            -> lançamentos da campanha
 * POST {acao:"campanha", ...}    -> cria ou substitui uma campanha (upload)
 * POST {acao:"excluirCampanha", id}   -> tira a campanha do sistema (fica na lixeira; nada é apagado)
 * POST {acao:"restaurarCampanha", id} -> volta a campanha da lixeira
 * GET  ?acao=log                 -> histórico de exclusões e restaurações (aba "Log")
 * POST {campanha, pdv, sem, ...} -> grava um lançamento
 */
const VERSAO = 10;
const ABA = 'Lançamentos';
const COLS = ['Data/hora', 'Campanha', 'Linha', 'Código SAP', 'Razão social', 'Semana', 'Quantidade', 'Promotor', 'Observação', 'ts', 'Matrícula'];
const ABA_CAMP = 'Campanhas';
const COLS_CAMP = ['ID', 'Nome', 'Brinde', 'Semana 1', 'Semana 2', 'Semana 3', 'Semana 4', 'Título', 'Origem', 'Atualizada em', 'Status', 'Excluída em', 'Excluída por'];
const ABA_LOG = 'Log';
const COLS_LOG = ['Data/hora', 'Ação', 'Campanha (ID)', 'Campanha', 'Usuário', 'Matrícula'];
const ABA_CLI = 'Clientes';
const ABA_USU = 'Usuarios';
const COLS_USU = ['Matrícula', 'Nome', 'Ativo', 'Último acesso', 'Perfil'];
const HORAS_SESSAO = 12;
const COLS_CLI = ['Campanha', 'ID', 'Região', 'Setor', 'Código SAP', 'Razão social', 'Canal', 'Cota', 'Semana 1', 'Semana 2', 'Semana 3', 'Semana 4', 'Unidade', 'Responsável'];

function aba_(nome, cols) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.appendRow(cols);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, cols.length).setFontWeight('bold').setBackground('#e4000f').setFontColor('#ffffff');
  }
  return sh;
}

function linhas_(sh, n) {
  const last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, n).getValues() : [];
}

/* ---------- Acesso ---------- */
function segredo_() {
  const pr = PropertiesService.getScriptProperties();
  let k = pr.getProperty('SEGREDO');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); pr.setProperty('SEGREDO', k); }
  return k;
}
function assina_(txt) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(txt, segredo_())).replace(/=+$/, '');
}
function limpaMat_(m) { return String(m == null ? '' : m).replace(/^'/, '').trim().toUpperCase(); }
/** Cria a aba Usuarios já preenchida na primeira vez (lista em USUARIOS_INICIAIS, no fim do arquivo). */
function abaUsuarios_() {
  const sh = aba_(ABA_USU, COLS_USU);
  if (sh.getLastRow() < 2 && USUARIOS_INICIAIS.length) {
    sh.getRange(1, 1, 1, COLS_USU.length).setValues([COLS_USU]);
    sh.getRange(2, 1, USUARIOS_INICIAIS.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, USUARIOS_INICIAIS.length, COLS_USU.length)
      .setValues(USUARIOS_INICIAIS.map(u => [u[0], u[1], 'SIM', '', u[2]]));
    sh.autoResizeColumns(1, COLS_USU.length);
  }
  return sh;
}
function usuario_(mat) {
  const sh = abaUsuarios_();
  sh.getRange('A:A').setNumberFormat('@'); // matrícula como texto (mantém zeros à esquerda)
  const rows = linhas_(sh, COLS_USU.length);
  const i = rows.findIndex(r => limpaMat_(r[0]) === mat && mat !== '');
  if (i < 0) return null;
  const ativo = String(rows[i][2] || 'SIM').trim().toUpperCase();
  if (ativo === 'NÃO' || ativo === 'NAO' || ativo === 'N') return null;
  const temAdmin = rows.some(r => String(r[4] || '').trim().toUpperCase() === 'ADMIN');
  const admin = !temAdmin || String(rows[i][4] || '').trim().toUpperCase() === 'ADMIN';
  return { linha: i + 2, mat, nome: String(rows[i][1] || mat).trim(), perfil: admin ? 'ADMIN' : 'PROMOTOR', sh };
}
function limpaNome_(n) { return String(n == null ? '' : n).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim().toUpperCase(); }
function nomes_() {
  return linhas_(abaUsuarios_(), COLS_USU.length)
    .filter(r => limpaMat_(r[0]) && String(r[1]).trim() && !/^N(AO|ÃO)?$/i.test(String(r[2] || '').trim()))
    .map(r => String(r[1]).replace(/\s+/g, ' ').trim())
    .sort((a, b) => a.localeCompare(b, 'pt-BR'));
}
function login_(x) {
  const mat = limpaMat_(x.matricula);
  let u = usuario_(mat);
  if (u && x.nome != null && limpaNome_(u.nome) !== limpaNome_(x.nome)) u = null; // nome e matrícula têm de ser da mesma pessoa
  if (!u) { Utilities.sleep(800); return { ok: false, erro: 'Matrícula não cadastrada ou bloqueada.' }; }
  u.sh.getRange(u.linha, 4).setValue(new Date());
  const exp = Date.now() + HORAS_SESSAO * 3600 * 1000;
  const base = Utilities.base64EncodeWebSafe(mat, Utilities.Charset.UTF_8).replace(/=+$/, '') + '.' + exp;
  return { ok: true, token: base + '.' + assina_(base), nome: u.nome, matricula: mat, perfil: u.perfil, exp };
}
/** Devolve o usuário do token, ou null se o token for inválido, vencido ou a pessoa foi bloqueada. */
function confere_(token) {
  const t = String(token || '').split('.');
  if (t.length !== 3) return null;
  const base = t[0] + '.' + t[1];
  if (assina_(base) !== t[2] || !(Number(t[1]) > Date.now())) return null;
  let mat;
  try { mat = Utilities.newBlob(Utilities.base64DecodeWebSafe(t[0])).getDataAsString(); } catch (e) { return null; }
  return usuario_(mat);
}
const SEM_LOGIN = { ok: false, auth: false, erro: 'Faça login com a sua matrícula.' };

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.acao === 'info') { const pr = PropertiesService.getScriptProperties();
    return json_({ ok: true, versao: VERSAO, login: true, nomes: false, github: pr.getProperty('GITHUB_ULTIMA'), githubErro: pr.getProperty('GITHUB_ERRO') }); } // login só com a matrícula
  if (!confere_(p.token)) return json_(SEM_LOGIN);
  if (p.acao === 'campanhas') {
    const todas = campanhas_();
    return json_({ ok: true, versao: VERSAO, campanhas: todas.filter(c => !c.excluida),
      lixeira: todas.filter(c => c.excluida).map(c => ({ id: c.id, nome: c.nome, brinde: c.brinde, excluidaEm: c.excluidaEm, excluidaPor: c.excluidaPor, clientes: c.pdvs.length })) });
  }
  if (p.acao === 'log') return json_({ ok: true, log: linhas_(aba_(ABA_LOG, COLS_LOG), COLS_LOG.length).reverse().slice(0, 200)
    .map(r => ({ ts: r[0] ? new Date(r[0]).getTime() : null, acao: String(r[1]), id: String(r[2]), nome: String(r[3]), usuario: String(r[4]), mat: String(r[5]) })) });
  const camp = p.campanha || '';
  const rows = linhas_(aba_(ABA, COLS), COLS.length);
  const lancamentos = rows
    .filter(r => !camp || r[1] === camp)
    .map(r => ({ campanha: r[1], pdv: Number(r[2]), sap: String(r[3]), nome: r[4], sem: Number(r[5]) - 1,
                 qtd: Number(r[6]), promotor: r[7], obs: r[8], ts: Number(r[9]) }));
  return json_({ ok: true, lancamentos });
}

function campanhas_() {
  const num = v => (v === '' || v === null ? null : Number(v));
  const cli = {};
  linhas_(aba_(ABA_CLI, COLS_CLI), COLS_CLI.length).forEach(r => {
    (cli[r[0]] = cli[r[0]] || []).push({ id: Number(r[1]), reg: String(r[2]), set: String(r[3]), sap: String(r[4]),
      nome: String(r[5]), canal: String(r[6]), meta: Number(r[7]) || 0, w: [num(r[8]), num(r[9]), num(r[10]), num(r[11])],
      uni: String(r[12] || ''), resp: String(r[13] || '') });
  });
  return linhas_(aba_(ABA_CAMP, COLS_CAMP), COLS_CAMP.length).filter(r => r[0]).map(r => ({
    id: String(r[0]), nome: String(r[1]), brinde: String(r[2]), semanas: [r[3], r[4], r[5], r[6]].map(String),
    titulo: String(r[7] || ''), origem: String(r[8] || ''), atualizada: r[9] ? new Date(r[9]).getTime() : null,
    excluida: String(r[10] || '').toUpperCase() === 'EXCLUÍDA', excluidaEm: r[11] ? new Date(r[11]).getTime() : null, excluidaPor: String(r[12] || ''),
    pdvs: cli[r[0]] || [] }));
}

function salvarCampanha_(c) {
  if (!c || !/^[a-z0-9-]{2,60}$/.test(c.id || '') || !c.nome || !Array.isArray(c.pdvs) || !c.pdvs.length)
    return { ok: false, erro: 'Campanha inválida.' };
  const shC = aba_(ABA_CAMP, COLS_CAMP), shL = aba_(ABA_CLI, COLS_CLI);
  const sem = (c.semanas || []).concat(['', '', '', '']).slice(0, 4);
  const linhaCamp = [c.id, String(c.nome).slice(0, 80), String(c.brinde || '').slice(0, 80), ...sem,
                     String(c.titulo || ''), String(c.origem || 'upload'), new Date(), 'ATIVA', '', ''];
  cabecalho_(shC, COLS_CAMP);
  shC.getRange(2, 4, Math.max(shC.getLastRow(), 2), 4).setNumberFormat('@'); // semanas como texto
  const camps = linhas_(shC, COLS_CAMP.length);
  const i = camps.findIndex(r => r[0] === c.id);
  if (i >= 0) shC.getRange(i + 2, 1, 1, COLS_CAMP.length).setValues([linhaCamp]);
  else shC.getRange(camps.length + 2, 1, 1, COLS_CAMP.length).setValues([linhaCamp]);
  // troca os clientes desta campanha, mantendo os das outras
  const outros = linhas_(shL, COLS_CLI.length).filter(r => r[0] !== c.id);
  const novos = c.pdvs.map(p => [c.id, Number(p.id), p.reg || 'Sem região', p.set || 'Sem setor', String(p.sap || ''),
    String(p.nome || ''), p.canal || '', Number(p.meta) || 0,
    ...[0, 1, 2, 3].map(k => (p.w && p.w[k] != null ? p.w[k] : '')), p.uni || '', p.resp || '']);
  const todos = outros.concat(novos);
  const last = shL.getLastRow();
  if (last > 1) shL.getRange(2, 1, last - 1, COLS_CLI.length).clearContent();
  if (todos.length) {
    shL.getRange(2, 5, todos.length, 1).setNumberFormat('@'); // SAP como texto
    shL.getRange(2, 1, todos.length, COLS_CLI.length).setValues(todos);
  }
  return { ok: true, clientes: novos.length };
}

function cabecalho_(sh, cols) {
  const h = sh.getRange(1, 1, 1, cols.length).getValues()[0];
  if (h.some((v, i) => v !== cols[i])) sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#e4000f').setFontColor('#ffffff');
}

/** Exclusão sem apagar nada: marca a campanha como EXCLUÍDA e registra no Log. Clientes e lançamentos ficam guardados. */
function statusCampanha_(id, excluir, u) {
  const sh = aba_(ABA_CAMP, COLS_CAMP);
  cabecalho_(sh, COLS_CAMP);
  const rows = linhas_(sh, COLS_CAMP.length);
  const i = rows.findIndex(r => String(r[0]) === String(id));
  if (i < 0) return { ok: false, erro: 'Campanha não encontrada.' };
  const exc = r => String(r[10] || '').toUpperCase() === 'EXCLUÍDA';
  if (excluir && exc(rows[i])) return { ok: false, erro: 'Esta campanha já está na lixeira.' };
  if (!excluir && !exc(rows[i])) return { ok: false, erro: 'Esta campanha já está ativa.' };
  if (excluir && rows.filter(r => r[0] && !exc(r)).length <= 1) return { ok: false, erro: 'Precisa ficar pelo menos uma campanha ativa.' };
  sh.getRange(i + 2, 11, 1, 3).setValues([excluir ? ['EXCLUÍDA', new Date(), u.nome] : ['ATIVA', '', '']]);
  const log = aba_(ABA_LOG, COLS_LOG);
  log.appendRow([new Date(), excluir ? 'Exclusão' : 'Restauração', String(id), String(rows[i][1]), u.nome, "'" + u.mat]);
  return { ok: true };
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const x = JSON.parse(e.postData.contents);
    if (x.acao === 'login') return json_(login_(x));
    const u = confere_(x.token);
    if (!u) return json_(SEM_LOGIN);
    if (/^(campanha|excluirCampanha|restaurarCampanha)$/.test(x.acao) && u.perfil !== 'ADMIN')
      return json_({ ok: false, erro: 'Só administradores podem mexer nas campanhas.' });
    if (x.acao === 'excluirCampanha') return json_(statusCampanha_(x.id, true, u));
    if (x.acao === 'restaurarCampanha') return json_(statusCampanha_(x.id, false, u));
    if (x.acao === 'campanha') return json_(salvarCampanha_(x.campanha));
    const sem = Number(x.sem), qtd = Number(x.qtd), pdv = Number(x.pdv);
    if (!x.campanha || !(pdv > 0) || !(sem >= 0 && sem <= 3) || !(qtd >= 0))
      return json_({ ok: false, erro: 'Dados inválidos.' });
    const ts = Date.now();
    const sh = aba_(ABA, COLS);
    if (sh.getRange(1, COLS.length).getValue() === '') sh.getRange(1, COLS.length).setValue(COLS[COLS.length - 1]);
    sh.appendRow([new Date(ts), String(x.campanha), pdv, "'" + String(x.sap || ''), String(x.nome || ''),
                      sem + 1, qtd, u.nome.slice(0, 80), String(x.obs || '').slice(0, 300), ts, "'" + u.mat]);
    return json_({ ok: true, ts });
  } catch (err) {
    return json_({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Atualização automática pelo GitHub ----------
   O código oficial fica no GitHub (pasta apps-script/ do repositório). A cada 5 minutos o script
   confere se mudou e, se mudou, troca o próprio código e publica uma nova versão na MESMA
   implantação (a URL /exec não muda). Para ligar: rode uma vez instalarAtualizacaoAutomatica().
   Requer a "API Google Apps Script" ativada em https://script.google.com/home/usersettings */
const GITHUB_BASE = 'https://mktesandina.github.io/brindes/apps-script/';
const IMPLANTACAO_ID = 'AKfycbxY3Swhiy_8iiQ8QO6oF-MZuYWkIdF7BhOTT6HVjoOWcnjRbZgzZiyWjO7pgzoMYyzc';

function instalarAtualizacaoAutomatica() {
  abaUsuarios_(); // garante a aba Usuarios antes de trocar o código
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'atualizarDoGitHub')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('atualizarDoGitHub').timeBased().everyMinutes(5).create();
  const r = atualizarDoGitHub(true);
  Logger.log('Atualização automática ligada. ' + JSON.stringify(r));
  return r;
}

function atualizarDoGitHub(forcar) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return { ok: true, msg: 'Já está atualizando.' };
  try {
    const pega = n => {
      const r = UrlFetchApp.fetch(GITHUB_BASE + n + '?t=' + Date.now(), { muteHttpExceptions: true });
      if (r.getResponseCode() !== 200) throw new Error('GitHub respondeu ' + r.getResponseCode() + ' para ' + n);
      return r.getContentText('UTF-8');
    };
    const codigo = pega('Codigo.js'), manifesto = pega('appsscript.json');
    JSON.parse(manifesto);
    if (!/function doGet\(/.test(codigo) || !/function atualizarDoGitHub\(/.test(codigo)) throw new Error('Código do GitHub incompleto; nada foi trocado.');
    const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, codigo + manifesto, Utilities.Charset.UTF_8));
    const pr = PropertiesService.getScriptProperties();
    if (!forcar && pr.getProperty('GITHUB_HASH') === hash) return { ok: true, msg: 'Sem mudanças.' };
    const id = ScriptApp.getScriptId(), api = 'https://script.googleapis.com/v1/projects/' + id;
    const chama = (metodo, url, corpo) => {
      const r = UrlFetchApp.fetch(url, { method: metodo, contentType: 'application/json', muteHttpExceptions: true,
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, payload: corpo ? JSON.stringify(corpo) : undefined });
      const t = r.getContentText();
      if (r.getResponseCode() >= 300) throw new Error(metodo + ' ' + url.replace(api, '') + ': ' + r.getResponseCode() + ' ' + t.slice(0, 300));
      return t ? JSON.parse(t) : {};
    };
    chama('put', api + '/content', { files: [
      { name: 'appsscript', type: 'JSON', source: manifesto },
      { name: 'Codigo', type: 'SERVER_JS', source: codigo }] });
    const v = chama('post', api + '/versions', { description: 'GitHub ' + new Date().toISOString() });
    chama('put', api + '/deployments/' + IMPLANTACAO_ID, { deploymentConfig: {
      scriptId: id, versionNumber: v.versionNumber, manifestFileName: 'appsscript', description: 'GitHub v' + v.versionNumber } });
    pr.setProperty('GITHUB_HASH', hash);
    pr.setProperty('GITHUB_ULTIMA', new Date().toISOString() + ' v' + v.versionNumber);
    pr.deleteProperty('GITHUB_ERRO');
    return { ok: true, msg: 'Atualizado para a versão ' + v.versionNumber };
  } catch (err) {
    PropertiesService.getScriptProperties().setProperty('GITHUB_ERRO', new Date().toISOString() + ' ' + String(err).slice(0, 400));
    if (forcar === true) throw err;
    return { ok: false, erro: String(err) };
  } finally {
    lock.releaseLock();
  }
}

/* Base inicial de acesso. Fica vazia aqui porque este repositório é público:
   as matrículas são senhas e não podem ir para o GitHub. A aba Usuarios da planilha é a fonte. */
const USUARIOS_INICIAIS = [];
