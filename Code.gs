// Locações V8 — Code.gs
// Cole este arquivo inteiro no Apps Script, no lugar do anterior.
// A senha NÃO fica aqui: fica em Configurações do projeto > Propriedades do script,
// com o nome SENHA (mínimo de 6 caracteres).

const VERSAO_API = 8;
const ABA = 'Registros';
const ABA_ANTIGA = 'Dados';            // formato da V7: só é lida, nunca alterada
const CHAVE_ANTIGA = 'locacoes_v6';
const PASTA_CONTRATOS = 'Contratos - Locacoes V6';
const COLS = ['tipo', 'mes', 'sala', 'inquilino', 'valor', 'situacao', 'JSON'];
const PREFIXO_COPIA = 'Copia ';
const MAX_COPIAS = 15;
const MAX_CELULA = 49000;
const MIN_SENHA = 6;
const MAX_FALHAS = 10;                // tentativas erradas a cada 10 minutos


// Sem senha, só diz que está no ar. O campo "erro" é mostrado pelo app antigo (V7).
function doGet() {
  return responder({ api: VERSAO_API, erro: 'Esta planilha exige a versão 8 do app. Atualize a página.' });
}


function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    const recusa = conferirSenha(p.senha);
    if (recusa) return responder(recusa);

    switch (p.acao) {
      case 'ler':             return responder(comTrava(acaoLer));
      case 'rev':             return responder({ ok: true, rev: lerMeta().rev });
      case 'salvar':          return responder(comTrava(function () { return acaoSalvar(p); }));
      case 'trocarSenha':     return responder(trocarSenha(p.nova));
      case 'uploadContrato':  return responder(uploadContrato(p));
      case 'excluirContrato': return responder(excluirContrato(p));
      case 'igpm':            return responder(buscarIgpm());
      default:                return responder({ ok: false, erro: 'Ação desconhecida.' });
    }
  } catch (erro) {
    return responder({ ok: false, erro: String(erro.message || erro) });
  }
}


function responder(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}


function comTrava(fn) {
  const trava = LockService.getScriptLock();
  trava.waitLock(10000);
  try { return fn(); } finally { trava.releaseLock(); }
}


// ===== SENHA =====

function conferirSenha(senha) {
  const certa = String(PropertiesService.getScriptProperties().getProperty('SENHA') || '').trim();
  if (certa.length < MIN_SENHA) {
    return { ok: false, codigo: 'semSenha', erro: 'Cadastre a propriedade SENHA (mínimo de 6 caracteres) em Configurações do projeto > Propriedades do script.' };
  }
  const cache = CacheService.getScriptCache();
  const falhas = Number(cache.get('falhas')) || 0;
  if (falhas >= MAX_FALHAS) {
    return { ok: false, codigo: 'bloqueado', erro: 'Muitas tentativas com senha errada. Aguarde 10 minutos.' };
  }
  if (String(senha || '') !== certa) {
    comTrava(function () { cache.put('falhas', String((Number(cache.get('falhas')) || 0) + 1), 600); });
    Utilities.sleep(700);
    return { ok: false, codigo: 'senha', erro: 'Senha incorreta.' };
  }
  return null;
}


function trocarSenha(nova) {
  nova = String(nova || '').trim();
  if (nova.length < MIN_SENHA) return { ok: false, erro: 'A nova senha precisa ter pelo menos 6 caracteres.' };
  PropertiesService.getScriptProperties().setProperty('SENHA', nova);
  return { ok: true };
}


// ===== LEITURA =====

function lerMeta() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA);
  if (!s || s.getLastRow() < 2) return { rev: 0, linhas: 0, ultimoId: '' };
  const meta = JSON.parse(s.getRange(2, COLS.length).getValue());
  if (typeof meta.rev !== 'number') throw new Error('A linha de controle da aba Registros está danificada.');
  return meta;
}


function acaoLer() {
  const meta = lerMeta();
  const dados = meta.rev ? montarDados(meta) : lerFormatoAntigo();
  return { ok: true, rev: meta.rev, dados: dados };
}


function montarDados(meta) {
  const dados = { salas: {}, meses: {}, config: {} };
  if (!meta.linhas) return dados;
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA);
  // Linha danificada gera erro de propósito: ignorá-la faria a próxima gravação apagá-la.
  s.getRange(3, COLS.length, meta.linhas, 1).getValues().forEach(function (l, i) {
    let r;
    try { r = JSON.parse(l[0]); } catch (x) { throw new Error('A linha ' + (i + 3) + ' da aba Registros está danificada.'); }
    if (r.t === 'config') dados.config = r.d;
    else if (r.t === 'sala') dados.salas[r.s] = r.d;
    else if (r.t === 'mes') { dados.meses[r.m] = r.d; dados.meses[r.m].unidades = {}; }
    else if (r.t === 'lanc') dados.meses[r.m].unidades[r.s] = r.d;
    else throw new Error('Registro desconhecido na linha ' + (i + 3) + ' da aba Registros.');
  });
  return dados;
}


function lerFormatoAntigo() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_ANTIGA);
  if (s) {
    const linhas = s.getDataRange().getValues();
    for (let i = 1; i < linhas.length; i++) {
      if (linhas[i][0] === CHAVE_ANTIGA && linhas[i][1]) {
        const d = JSON.parse(linhas[i][1]);
        return { salas: d.salas || {}, meses: d.meses || {}, config: {} };
      }
    }
  }
  return { salas: {}, meses: {}, config: {} };
}


// ===== GRAVAÇÃO =====

function acaoSalvar(p) {
  const d = p.dados;
  if (!d || typeof d.salas !== 'object' || typeof d.meses !== 'object' || !d.salas || !d.meses) {
    return { ok: false, erro: 'Dados incompletos: nada foi gravado.' };
  }
  const meta = lerMeta();
  if (p.revBase !== meta.rev) {
    return { ok: false, conflito: true, rev: meta.rev, ultimoId: meta.ultimoId, erro: 'Outro aparelho gravou antes.' };
  }
  // Nunca trocar um cadastro existente por um vazio
  if (!Object.keys(d.salas).length) {
    const atual = meta.rev ? montarDados(meta) : lerFormatoAntigo();
    if (Object.keys(atual.salas).length) {
      return { ok: false, erro: 'Gravação recusada: o cadastro enviado está vazio e a planilha tem salas.' };
    }
  }

  const linhas = montarLinhas(d);
  const nova = { rev: meta.rev + 1, linhas: linhas.length, ultimoId: String(p.idSalvamento || ''), gravadoEm: new Date().toISOString() };
  linhas.unshift(['controle', '', '', '', '', '', JSON.stringify(nova)]);
  linhas.forEach(function (l) {
    if (l[COLS.length - 1].length > MAX_CELULA) throw new Error('Registro grande demais (sala ' + l[2] + '): nada foi gravado.');
  });

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(ABA);
  if (!s) {
    s = ss.insertSheet(ABA);
    s.getRange(1, 1, 1, COLS.length).setValues([COLS]);
    s.setFrozenRows(1);
  } else {
    copiaDoDia(ss, s);
  }

  // Tudo entra em uma única operação; só depois as linhas que sobraram são limpas.
  const antes = s.getLastRow();
  const fim = linhas.length + 1;
  if (s.getMaxRows() < fim) s.insertRowsAfter(s.getMaxRows(), fim - s.getMaxRows());
  const area = s.getRange(2, 1, linhas.length, COLS.length);
  area.setNumberFormat('@');
  area.setValues(linhas);
  SpreadsheetApp.flush();
  if (antes > fim) s.getRange(fim + 1, 1, antes - fim, COLS.length).clearContent();

  // Só confirma depois de reler o que ficou na planilha
  const relido = s.getRange(2, COLS.length, linhas.length, 1).getValues();
  for (let i = 0; i < linhas.length; i++) {
    if (relido[i][0] !== linhas[i][COLS.length - 1]) throw new Error('A conferência da gravação falhou na linha ' + (i + 2) + '.');
  }
  return { ok: true, rev: nova.rev };
}


function montarLinhas(d) {
  const linhas = [];
  function linha(tipo, mes, sala, inquilino, valor, situacao, json) {
    linhas.push([tipo, mes, sala, String(inquilino || ''), valor === undefined || valor === null ? '' : String(valor), situacao, JSON.stringify(json)]);
  }
  linha('config', '', '', '', '', '', { t: 'config', d: d.config || {} });
  Object.keys(d.salas).sort().forEach(function (k) {
    const s = d.salas[k];
    linha('sala', '', k, s.nome, s.loc, s.status === 'ocup' ? 'ocupada' : 'vazia', { t: 'sala', s: k, d: s });
  });
  Object.keys(d.meses).sort().forEach(function (m) {
    const geral = Object.assign({}, d.meses[m]);
    const unidades = geral.unidades || {};
    delete geral.unidades;
    linha('mes', m, '', '', '', '', { t: 'mes', m: m, d: geral });
    Object.keys(unidades).sort().forEach(function (k) {
      const u = unidades[k];
      linha('lanc', m, k, u.inquilino, u.loc_mes, u.pago ? 'pago' : 'a pagar', { t: 'lanc', m: m, s: k, d: u });
    });
  });
  return linhas;
}


// Uma cópia oculta por dia, tirada antes da primeira gravação do dia.
// Se falhar, não impede a gravação.
function copiaDoDia(ss, s) {
  try {
    const nome = PREFIXO_COPIA + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd');
    if (ss.getSheetByName(nome)) return;
    s.copyTo(ss).setName(nome).hideSheet();
    const copias = ss.getSheets().filter(function (a) { return /^Copia \d{4}-\d{2}-\d{2}$/.test(a.getName()); })
      .sort(function (a, b) { return a.getName() < b.getName() ? -1 : 1; });
    while (copias.length > MAX_COPIAS) ss.deleteSheet(copias.shift());
  } catch (erro) { console.error('Cópia do dia: ' + erro); }
}


// ===== IGP-M (Banco Central, série 189) =====

function buscarIgpm() {
  const url = 'https://api.bcb.gov.br/dados/serie/bcdata.sgs.189/dados/ultimos/12?formato=json';
  const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'Accept': 'application/json' } });
  if (resp.getResponseCode() !== 200) {
    return { ok: false, erro: 'Banco Central respondeu com codigo ' + resp.getResponseCode() };
  }
  return { ok: true, dados: JSON.parse(resp.getContentText()) };
}


// ===== CONTRATOS EM PDF (Google Drive) =====

function getPastaContratos() {
  const busca = DriveApp.getFoldersByName(PASTA_CONTRATOS);
  if (busca.hasNext()) return busca.next();
  return DriveApp.createFolder(PASTA_CONTRATOS);
}


function uploadContrato(p) {
  const bytes = Utilities.base64Decode(p.arquivoBase64);
  const blob = Utilities.newBlob(bytes, p.mimeType || 'application/pdf', p.nomeArquivo);
  const arquivo = getPastaContratos().createFile(blob);
  arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return {
    ok: true,
    id: arquivo.getId(),
    url: 'https://drive.google.com/file/d/' + arquivo.getId() + '/view',
    nome: arquivo.getName(),
    tamanho: arquivo.getSize()
  };
}


function excluirContrato(p) {
  try {
    const arquivo = DriveApp.getFileById(p.id);
    const pastas = arquivo.getParents();
    let daPasta = false;
    while (pastas.hasNext()) if (pastas.next().getName() === PASTA_CONTRATOS) daPasta = true;
    if (!daPasta) return { ok: true, aviso: 'Arquivo fora da pasta de contratos: mantido no Drive.' };
    arquivo.setTrashed(true);
    return { ok: true };
  } catch (erro) {
    return { ok: true, aviso: String(erro) }; // já removido manualmente
  }
}
