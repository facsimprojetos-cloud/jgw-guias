/**
 * JGW Guias — sincronização entre a planilha do AppSheet e o Supabase.
 *
 * O botão "Atualizar com o AppSheet" do app (jgw.gutgestao.com.br) chama este script (doPost), que:
 *   1. devolve para a planilha o que o escritório tratou no Supabase
 *      (status da Conferência, correção de guia/tipo, baixas, serviços novos no Controle
 *       e linhas do Controle de colocações/trocas que o escritório desfez);
 *   2. manda as abas da planilha para o Supabase (lançamentos novos dos motoristas no AppSheet);
 *   3. pede ao Supabase para processar e reavaliar com as regras novas;
 *   4. devolve de novo para a planilha o que mudou no passo 3.
 *
 * COMO INSTALAR (uma vez):
 *   a) Cole este arquivo no Apps Script da planilha JGW (Extensões → Apps Script → + → Script).
 *   b) Configurações do projeto → Propriedades do script → adicione JGW_TOKEN com o mesmo token
 *      que o script atual usa para mandar a planilha ao Supabase.
 *   c) Implantar → Nova implantação → Tipo "App da Web" → Executar como: Eu → Quem pode acessar: Qualquer pessoa.
 *      Copie o endereço que termina em /exec e cole em WEB_APP_URL abaixo.
 *   d) Rode a função registrarWebApp uma vez (autorize quando o Google pedir).
 *   e) Rode testarSincronizacao para conferir. Depois disso o botão do app já funciona.
 *
 * Cuidados: não escreve por cima de colunas com fórmula. Só apaga linha do Controle quando o escritório
 * desfez a colocação/troca no app, e só se o ID Serviço (ou a linha + número da guia) bater.
 */

const SUPABASE_URL = 'https://swledaccsxcqpffjvtdh.supabase.co';
const SUPABASE_KEY = 'sb_publishable_CP90sN-553zB3BfUW05NTA_S5ZVPNrP';
const WEB_APP_URL = ''; // cole aqui o endereço do web app (termina em /exec)

// Nome da função do script atual que gera a "Conferência Serviços" a partir do "Lançamento".
// Se ela já roda sozinha por gatilho, deixe vazio.
const FUNCAO_ANTES_DE_ENVIAR = '';

const ABAS_ENVIAR = ['Motoristas', 'Caminhão', 'Clientes', 'Caçambas', 'TURNOS', 'Lançamento', 'Controle de Serviços', 'Conferência Serviços'];
const ABA_CONF = 'Conferência Serviços';
const ABA_CTRL = 'Controle de Serviços';
const LOTE = 500;

function token_() {
  const t = PropertiesService.getScriptProperties().getProperty('JGW_TOKEN');
  if (!t) throw new Error('Falta a propriedade JGW_TOKEN no Apps Script da planilha.');
  return t;
}

function rpc_(fn, args) {
  const r = UrlFetchApp.fetch(SUPABASE_URL + '/rest/v1/rpc/' + fn, {
    method: 'post', contentType: 'application/json', headers: { apikey: SUPABASE_KEY },
    payload: JSON.stringify(args), muteHttpExceptions: true
  });
  const c = r.getResponseCode(), t = r.getContentText();
  if (c >= 300) throw new Error(fn + ' (' + c + '): ' + t.slice(0, 300));
  return t ? JSON.parse(t) : null;
}

// ======================= entrada do web app =======================
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (x) {}
  if (!body.token || body.token !== token_()) return saida_({ erro: 'não autorizado' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return saida_({ erro: 'Já tem uma atualização rodando. Tente de novo em 1 minuto.' });
  try { return saida_(sincronizar()); }
  catch (err) { return saida_({ erro: String((err && err.message) || err) }); }
  finally { lock.releaseLock(); }
}
function saida_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ======================= processo completo =======================
function sincronizar() {
  const t0 = Date.now();
  const antes = devolverParaPlanilha_();
  if (FUNCAO_ANTES_DE_ENVIAR && typeof globalThis[FUNCAO_ANTES_DE_ENVIAR] === 'function') globalThis[FUNCAO_ANTES_DE_ENVIAR]();
  SpreadsheetApp.flush();
  const enviado = enviarAbas_();
  const resumo = rpc_('jgw_processar', { p_token: token_() });
  const depois = devolverParaPlanilha_();
  return {
    ok: true, segundos: Math.round((Date.now() - t0) / 1000),
    para_planilha: {
      conferencia: antes.conferencia + depois.conferencia,
      controle_atualizados: antes.controle_atualizados + depois.controle_atualizados,
      controle_novos: antes.controle_novos + depois.controle_novos,
      controle_apagados: antes.controle_apagados + depois.controle_apagados,
      nao_achados: antes.nao_achados.concat(depois.nao_achados)
    },
    da_planilha: enviado, resumo: resumo
  };
}

// ======================= planilha → Supabase =======================
function enviarAbas_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tok = token_(), contagem = {};
  ABAS_ENVIAR.forEach(function (aba) {
    const sh = ss.getSheetByName(aba);
    if (!sh) return;
    const v = sh.getDataRange().getDisplayValues();
    const cab = v[0] || [], linhas = [];
    for (let i = 1; i < v.length; i++) {
      if (!v[i].some(function (x) { return String(x).trim() !== ''; })) continue;
      const o = { _linha: i + 1 };
      cab.forEach(function (h, j) { if (h) o[h] = v[i][j]; });
      linhas.push(o);
    }
    for (let k = 0; k === 0 || k * LOTE < linhas.length; k++) {
      rpc_('jgw_importar_lote', { p_token: tok, p_aba: aba, p_parte: k + 1, p_linhas: linhas.slice(k * LOTE, (k + 1) * LOTE), p_limpar: k === 0 });
    }
    contagem[aba] = linhas.length;
  });
  return contagem;
}

// ======================= Supabase → planilha =======================
const guiaNum_ = function (s) { return String(s || '').replace(/\s*DEV\s*\d*\s*$/i, '').replace(/\D/g, '').replace(/^0+/, ''); };
const data_ = function (s) { if (!s) return ''; const p = String(s).split('/'); return p.length === 3 ? new Date(+p[2], +p[1] - 1, +p[0]) : s; };

function devolverParaPlanilha_() {
  const tok = token_();
  const x = rpc_('jgw_exportar', { p_token: tok });
  const res = { conferencia: 0, controle_atualizados: 0, controle_novos: 0, controle_apagados: 0, nao_achados: [] };
  const okMov = [], okServ = [], okExc = [];
  x.excluir = x.excluir || [];
  if (!x.conferencia.length && !x.controle.length && !x.excluir.length) return res;
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ---- Conferência Serviços: status, motivo, data de confirmação e correções de guia/tipo
  if (x.conferencia.length) {
    const sh = ss.getSheetByName(ABA_CONF);
    const rg = sh.getDataRange(), v = rg.getValues(), f = rg.getFormulas(), cab = v[0];
    const col = {}; cab.forEach(function (h, j) { col[h] = j; });
    const porAnexo = {};
    for (let i = 1; i < v.length; i++) { const a = v[i][col['Anexo']]; if (a) porAnexo[a] = i; }
    x.conferencia.forEach(function (m) {
      let i = m.anexo && porAnexo[m.anexo] !== undefined ? porAnexo[m.anexo] : null;
      if (i === null && m.linha && v[m.linha - 1] && guiaNum_(v[m.linha - 1][col['GUIA']]) === m.guia) i = m.linha - 1;
      if (i === null) { res.nao_achados.push('Conferência guia ' + m.guia + ' (linha ' + m.linha + ')'); return; }
      const escrever = function (nome, valor) {
        const j = col[nome]; if (j === undefined || f[i][j]) return;
        sh.getRange(i + 1, j + 1).setValue(valor);
      };
      escrever('Status Conferência', m.status);
      escrever('Motivo Divergência', m.status === 'CONFIRMADA' ? '' : m.motivo);
      escrever('Data Confirmação', data_(m.data_confirmacao));
      if (guiaNum_(v[i][col['GUIA']]) !== m.guia) escrever('GUIA', m.guia + (m.tipo === 'Devolução' ? ' DEV' : ''));
      if (col['Tipo de Guia'] !== undefined && v[i][col['Tipo de Guia']] !== m.tipo) escrever('Tipo de Guia', m.tipo);
      okMov.push(m.id); res.conferencia++;
    });
  }

  // ---- Controle de Serviços: baixas, edições e serviços novos confirmados no app
  if (x.controle.length) {
    const sh = ss.getSheetByName(ABA_CTRL);
    const rg = sh.getDataRange(), v = rg.getValues(), f = rg.getFormulas(), cab = v[0];
    const col = {}; cab.forEach(function (h, j) { col[h] = j; });
    const porId = {};
    for (let i = 1; i < v.length; i++) { const id = v[i][col['ID Serviço']]; if (id) porId[id] = i; }
    const CAMPOS = ['GUIA', 'Tipo de Guia', 'Data', 'Cliente', 'Preço da Caçamba', 'Desconto', 'Valor Total', 'Tipo', 'À Receber', 'Motorista', 'PLACA',
      'Nº Caçamba', 'Data Retirada', 'Guia de Retirada', 'Pago', 'Status pagamento', 'Tipo de pagamento', 'Mês de acerto', 'Caçamba-lixo',
      'Anexo Colocação', 'Anexo Devolução', 'Mês', 'ID Serviço'];
    const valor = function (nome, s) {
      const c = s[nome];
      if (nome === 'Data' || nome === 'Data Retirada') return data_(c);
      if (c === null || c === undefined) return '';
      return c;
    };
    let ultima = sh.getLastRow();
    x.controle.forEach(function (s) {
      let i = porId[s.id] !== undefined ? porId[s.id] : null;
      if (i === null && s.linha && v[s.linha - 1] && guiaNum_(v[s.linha - 1][col['GUIA']]) === s.GUIA) i = s.linha - 1;
      if (i === null && !s.novo) { res.nao_achados.push('Controle guia ' + s.GUIA + ' (linha ' + s.linha + ')'); return; }
      if (i === null) {
        // serviço novo: vai para a primeira linha vazia; colunas com fórmula copiam a fórmula da linha de cima
        ultima++;
        const linhaNova = ultima;
        cab.forEach(function (h, j) {
          if (f[v.length - 1] && f[v.length - 1][j]) sh.getRange(v.length, j + 1).copyTo(sh.getRange(linhaNova, j + 1));
          else if (CAMPOS.indexOf(h) >= 0) sh.getRange(linhaNova, j + 1).setValue(valor(h, s));
        });
        okServ.push({ id: s.id, linha: linhaNova }); res.controle_novos++;
        return;
      }
      CAMPOS.forEach(function (h) {
        const j = col[h]; if (j === undefined || f[i][j]) return;
        const novo = valor(h, s), atual = v[i][j];
        const igual = (novo instanceof Date && atual instanceof Date) ? novo.getTime() === atual.getTime() : String(novo) === String(atual);
        if (!igual) sh.getRange(i + 1, j + 1).setValue(novo);
      });
      okServ.push({ id: s.id, linha: i + 1 }); res.controle_atualizados++;
    });
  }

  // ---- Controle: apaga as linhas de colocações/trocas desfeitas no app (de baixo para cima)
  if (x.excluir.length) {
    SpreadsheetApp.flush();
    const sh = ss.getSheetByName(ABA_CTRL);
    const v = sh.getDataRange().getValues(), cab = v[0];
    const col = {}; cab.forEach(function (h, j) { col[h] = j; });
    const linhas = [];
    x.excluir.forEach(function (e) {
      let i = null;
      for (let k = 1; k < v.length; k++) if (String(v[k][col['ID Serviço']]) === e.id) { i = k; break; }
      if (i === null && e.linha && v[e.linha - 1] && !v[e.linha - 1][col['ID Serviço']] && guiaNum_(v[e.linha - 1][col['GUIA']]) === e.guia) i = e.linha - 1;
      if (i === null) { okExc.push(e.id); res.nao_achados.push('Controle guia ' + e.guia + ' para apagar (confira se ainda está na planilha)'); return; }
      linhas.push(i + 1); okExc.push(e.id);
    });
    linhas.sort(function (a, b) { return b - a; }).forEach(function (l) { sh.deleteRow(l); res.controle_apagados++; });
  }

  SpreadsheetApp.flush();
  rpc_('jgw_exportado', { p_token: tok, p: { gerado_em: x.gerado_em, movimentos: okMov, servicos: okServ, excluidos: okExc } });
  return res;
}

// ======================= instalação e teste =======================
function registrarWebApp() {
  const url = WEB_APP_URL || ScriptApp.getService().getUrl();
  if (!url || !/\/exec$/.test(url)) throw new Error('Cole em WEB_APP_URL o endereço do web app que termina em /exec.');
  rpc_('jgw_registrar_planilha', { p_token: token_(), p_url: url });
  Logger.log('Planilha ligada ao app: ' + url);
}

function testarSincronizacao() {
  Logger.log(JSON.stringify(sincronizar(), null, 2));
}
