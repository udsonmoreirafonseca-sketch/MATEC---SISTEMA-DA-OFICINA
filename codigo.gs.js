/********************
 * WEB APP
 ********************/
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MATEC - Sistema da Oficina')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/********************
 * CONTROLE DE ACESSO
 ********************/
function getUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (e) {
    return '';
  }
}

function getConfigValue_(key) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Config');
  if (!sh) return '';
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === key) {
      return String(values[i][1]).trim();
    }
  }
  return '';
}

function isAdmin() {
  const email = getUserEmail_().toLowerCase();
  const admins = (getConfigValue_('ADMIN_EMAILS') || '')
    .split(';')
    .map(s => s.trim().toLowerCase())
    .filter(Boolean);

  if (!email) return { ok: true, isAdmin: false, email: '' };
  return { ok: true, isAdmin: admins.includes(email), email };
}

/********************
 * DASHBOARD PÚBLICO
 ********************/
function getDashboardPublic() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('OrdensServico');
  if (!sh) {
    return { ok: true, total: 0, abertas: 0, andamento: 0, concluidas: 0, canceladas: 0 };
  }

  const data = sh.getDataRange().getValues();
  const idxStatus = 4; // STATUS
  let total = 0, abertas = 0, andamento = 0, concluidas = 0, canceladas = 0;

  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    total++;
    const status = String(data[i][idxStatus] || '').toLowerCase();
    if (status.includes('aberta')) abertas++;
    else if (status.includes('and')) andamento++;
    else if (status.includes('concl')) concluidas++;
    else if (status.includes('cancel')) canceladas++;
  }

  return { ok: true, total, abertas, andamento, concluidas, canceladas };
}

/********************
 * VEÍCULOS (FUNCIONÁRIO)
 * PLACA OPCIONAL
 ********************/
function addVeiculo(payload) {
  const admin = isAdmin();
  if (!admin.ok || !admin.isAdmin) {
    return { ok: false, message: "Acesso restrito." };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Veiculos');
  if (!sh) return { ok: false, message: "Aba 'Veiculos' não encontrada." };

  const placa = String(payload.placa || '').trim().toUpperCase(); // OPCIONAL
  const modelo = String(payload.modelo || '').trim();
  const cor = String(payload.cor || '').trim();
  const obs = String(payload.obs || '').trim();

  if (!modelo) return { ok: false, message: "Informe o modelo do veículo." };

  // Evita duplicar placa (apenas se a placa foi informada)
  if (placa) {
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1] || '').toUpperCase() === placa) {
        return { ok: false, message: "Essa placa já está cadastrada." };
      }
    }
  }

  // Gera ID: V0001, V0002...
  const lastRow = sh.getLastRow();
  let nextNum = 1;
  if (lastRow >= 2) {
    const lastId = String(sh.getRange(lastRow, 1).getValue() || '');
    const m = lastId.match(/V(\d+)/i);
    if (m) nextNum = parseInt(m[1], 10) + 1;
    else nextNum = lastRow;
  }
  const idVeiculo = 'V' + String(nextNum).padStart(4, '0');

  sh.appendRow([
    idVeiculo,
    placa || '',     // pode ficar vazio
    modelo,
    cor,
    obs,
    new Date()
  ]);

  return { ok: true, idVeiculo };
}

function listVeiculos() {
  const admin = isAdmin();
  if (!admin.ok || !admin.isAdmin) return { ok: true, veiculos: [] };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Veiculos');
  if (!sh) return { ok: true, veiculos: [] };

  const data = sh.getDataRange().getValues();
  const veiculos = [];
  for (let i = 1; i < data.length; i++) {
    const [id, placa, modelo, cor] = data[i];
    if (!id) continue;
    veiculos.push({ id, placa, modelo, cor });
  }
  return { ok: true, veiculos };
}

/********************
 * ORDENS DE SERVIÇO (FUNCIONÁRIO)
 ********************/
function addOS(payload) {
  const admin = isAdmin();
  if (!admin.ok || !admin.isAdmin) {
    return { ok: false, message: "Acesso restrito." };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('OrdensServico');
  if (!sh) return { ok: false, message: "Aba 'OrdensServico' não encontrada." };

  const idVeiculo = String(payload.idVeiculo || '').trim();
  const servico = String(payload.servico || '').trim();
  const status = String(payload.status || 'Aberta').trim();
  const valor = String(payload.valor || '').trim();
  const obs = String(payload.obs || '').trim();

  if (!idVeiculo) return { ok: false, message: "Selecione um veículo." };
  if (!servico) return { ok: false, message: "Informe o serviço." };

  // Gera ID: OS0001, OS0002...
  const lastRow = sh.getLastRow();
  let nextNum = 1;
  if (lastRow >= 2) {
    const lastId = String(sh.getRange(lastRow, 1).getValue() || '');
    const m = lastId.match(/OS(\d+)/i);
    if (m) nextNum = parseInt(m[1], 10) + 1;
    else nextNum = lastRow;
  }
  const idOS = 'OS' + String(nextNum).padStart(4, '0');

  sh.appendRow([idOS, new Date(), idVeiculo, servico, status, valor, obs]);

  return { ok: true, idOS };
}

function listOS(limit) {
  const admin = isAdmin();
  if (!admin.ok || !admin.isAdmin) return { ok: true, os: [] };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('OrdensServico');
  if (!sh) return { ok: true, os: [] };

  const data = sh.getDataRange().getValues();
  const out = [];

  // Cabeçalho: ID_OS | DATA_ABERTURA | ID_VEICULO | SERVICO | STATUS | VALOR | OBSERVACOES
  for (let i = data.length - 1; i >= 1; i--) {
    const [idOS, dataAbertura, idVeiculo, servico, status, valor] = data[i];
    if (!idOS) continue;
    out.push({ idOS, dataAbertura, idVeiculo, servico, status, valor });
    if (limit && out.length >= limit) break;
  }
  return { ok: true, os: out };
}

/********************
 * RESÍDUOS (FUNCIONÁRIO) + RELATÓRIO PÚBLICO
 ********************/
function addResiduo(payload) {
  const admin = isAdmin();
  if (!admin.ok || !admin.isAdmin) return { ok: false, message: "Acesso restrito." };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Residuos');
  if (!sh) return { ok: false, message: "Aba 'Residuos' não encontrada." };

  const idOS = String(payload.idOS || '').trim(); // opcional
  const tipo = String(payload.tipo || '').trim();
  const qtd = String(payload.qtd || '').trim();
  const un = String(payload.un || '').trim();
  const destino = String(payload.destino || '').trim();
  const obs = String(payload.obs || '').trim();

  if (!tipo) return { ok: false, message: "Informe o tipo de resíduo." };
  if (!qtd) return { ok: false, message: "Informe a quantidade." };
  if (!un) return { ok: false, message: "Informe a unidade." };
  if (!destino) return { ok: false, message: "Informe o destino." };

  // ID: R0001, R0002...
  const lastRow = sh.getLastRow();
  let nextNum = 1;
  if (lastRow >= 2) {
    const lastId = String(sh.getRange(lastRow, 1).getValue() || '');
    const m = lastId.match(/R(\d+)/i);
    if (m) nextNum = parseInt(m[1], 10) + 1;
    else nextNum = lastRow;
  }
  const idReg = 'R' + String(nextNum).padStart(4, '0');

  sh.appendRow([idReg, new Date(), idOS, tipo, qtd, un, destino, obs]);
  return { ok: true, idReg };
}

function getResiduoReportPublic(monthStr) {
  // monthStr: "2026-01" (YYYY-MM). Se vier vazio, usa mês atual.
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Residuos');
  if (!sh) return { ok: true, month: monthStr || '', items: [] };

  const tz = Session.getScriptTimeZone() || 'America/Manaus';

  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const month = (monthStr && /^\d{4}-\d{2}$/.test(monthStr)) ? monthStr : `${y}-${m}`;

  const data = sh.getDataRange().getValues();
  // Cabeçalho: ID_REGISTRO | DATA | ID_OS | TIPO_RESIDUO | QUANTIDADE | UNIDADE | DESTINO | OBSERVACOES
  const map = {}; // key: tipo|un -> total

  for (let i = 1; i < data.length; i++) {
    const dt = data[i][1];
    if (!(dt instanceof Date)) continue;
    const ym = Utilities.formatDate(dt, tz, 'yyyy-MM');
    if (ym !== month) continue;

    const tipo = String(data[i][3] || '').trim();
    const qtd = parseFloat(String(data[i][4] || '').replace(',', '.'));
    const un = String(data[i][5] || '').trim();

    if (!tipo || !un || isNaN(qtd)) continue;

    const key = `${tipo}||${un}`;
    map[key] = (map[key] || 0) + qtd;
  }

  const items = Object.keys(map).sort().map(k => {
    const [tipo, un] = k.split('||');
    return { tipo, un, total: map[k] };
  });

  return { ok: true, month, items };
}
