/**
 * Vegas Vigilância — Sistema de Agendamento de Atendimentos
 * Backend (Google Apps Script)
 *
 * Regras de negócio:
 *  - Agendamentos somente de segunda a sexta-feira.
 *  - Máximo de 2 atendimentos por turno (Manhã: 09:00 e 10:30 / Tarde: 14:00 e 15:30).
 *  - Turno lotado bloqueia novas marcações naquele turno/data.
 */

const SHEET_NAME = 'Agendamentos';

const HEADERS = [
  'ID_Agendamento', 'Data_Criacao', 'Nome_Cliente', 'Telefone_Contato',
  'Email', 'Endereco_Cliente', 'Tipo_Atendimento', 'Data_Agendada', 'Turno',
  'Horario_Agendado', 'Status'
];

// Chave interna -> rótulo exibido + horários do turno (1 vaga por horário).
const TURNOS = {
  Manha: { label: 'Manhã', horarios: ['09:00', '10:30'] },
  Tarde: { label: 'Tarde', horarios: ['14:00', '15:30'] }
};

const TIPOS_ATENDIMENTO = ['Instalação', 'Manutenção', 'Orçamento', 'Suporte'];
const LIMITE_POR_TURNO = 2;

// ---------------------------------------------------------------------------
// Web App
// ---------------------------------------------------------------------------

function doGet(e) {
  const pagina = e && e.parameter && e.parameter.page;

  if (pagina === 'admin') {
    return HtmlService.createTemplateFromFile('Admin')
      .evaluate()
      .setTitle('Painel de Agendamentos — Vegas Vigilância')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Agendamento de Atendimento — Vegas Vigilância')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Usado pelos templates (Index.html / Admin.html) para reaproveitar
 * fragmentos compartilhados, como o logo em base64 (LogoBase64.html).
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ---------------------------------------------------------------------------
// Planilha
// ---------------------------------------------------------------------------

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  const firstRow = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  const hasHeaders = HEADERS.every((h, i) => firstRow[i] === h);

  if (!hasHeaders) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
    // Data_Agendada é gravada como texto 'yyyy-MM-dd' para evitar que o
    // Sheets reinterprete o valor como Date de acordo com o locale.
    const colDataAgendada = HEADERS.indexOf('Data_Agendada') + 1;
    sheet.getRange(2, colDataAgendada, sheet.getMaxRows() - 1, 1).setNumberFormat('@');
  }

  return sheet;
}

function parseDateStr_(dateStr) {
  const [ano, mes, dia] = dateStr.split('-').map(Number);
  return new Date(ano, mes - 1, dia);
}

function formatDateStr_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function isDiaUtil_(date) {
  const dia = date.getDay(); // 0 = domingo, 6 = sábado
  return dia >= 1 && dia <= 5;
}

/**
 * Conta quantos agendamentos ativos (Status != Cancelado) existem
 * para cada combinação Turno|Horário em uma data específica.
 */
function getOcupacaoPorData_(dateStr) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  const ocupacao = {};

  if (lastRow < 2) return ocupacao;

  const colData = HEADERS.indexOf('Data_Agendada');
  const colTurno = HEADERS.indexOf('Turno');
  const colHorario = HEADERS.indexOf('Horario_Agendado');
  const colStatus = HEADERS.indexOf('Status');

  const linhas = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();

  linhas.forEach(linha => {
    const valorData = linha[colData];
    const dataLinha = valorData instanceof Date ? formatDateStr_(valorData) : String(valorData).trim();
    const status = String(linha[colStatus] || '').trim();

    if (dataLinha === dateStr && status !== 'Cancelado') {
      const chave = linha[colTurno] + '|' + linha[colHorario];
      ocupacao[chave] = (ocupacao[chave] || 0) + 1;
    }
  });

  return ocupacao;
}

// ---------------------------------------------------------------------------
// API chamada pelo frontend
// ---------------------------------------------------------------------------

function getTiposAtendimento() {
  return TIPOS_ATENDIMENTO;
}

/**
 * Retorna a disponibilidade de horários/turnos para uma data (yyyy-MM-dd).
 */
function getDisponibilidade(dateStr) {
  let date;
  try {
    date = parseDateStr_(dateStr);
  } catch (e) {
    return { valido: false, mensagem: 'Data inválida.' };
  }

  if (!isDiaUtil_(date)) {
    return { valido: false, mensagem: 'Só é possível agendar de segunda a sexta-feira.' };
  }

  const hoje = new Date();
  hoje.setHours(0, 0, 0, 0);
  if (date < hoje) {
    return { valido: false, mensagem: 'Não é possível agendar em uma data passada.' };
  }

  const ocupacao = getOcupacaoPorData_(dateStr);
  const resultado = { valido: true, turnos: {} };

  Object.keys(TURNOS).forEach(chaveTurno => {
    const turno = TURNOS[chaveTurno];

    const horarios = turno.horarios.map(h => {
      const ocupados = ocupacao[turno.label + '|' + h] || 0;
      return { horario: h, disponivel: ocupados < 1 };
    });

    const totalOcupado = turno.horarios.reduce(
      (acc, h) => acc + (ocupacao[turno.label + '|' + h] || 0), 0
    );

    resultado.turnos[chaveTurno] = {
      label: turno.label,
      horarios: horarios,
      lotado: totalOcupado >= LIMITE_POR_TURNO
    };
  });

  return resultado;
}

/**
 * Cria um agendamento. Revalida todas as regras no servidor (nunca confia
 * apenas no que foi validado no cliente) e usa LockService para impedir que
 * duas submissões simultâneas estourem o limite de 2 por turno.
 */
function criarAgendamento(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    return { sucesso: false, mensagem: 'Sistema ocupado, tente novamente em instantes.' };
  }

  try {
    const nome = String(payload.nome || '').trim();
    const telefone = String(payload.telefone || '').trim();
    const email = String(payload.email || '').trim();
    const endereco = String(payload.endereco || '').trim();
    const tipoAtendimento = String(payload.tipoAtendimento || '').trim();
    const dateStr = String(payload.data || '').trim();
    const turnoKey = String(payload.turno || '').trim();
    const horario = String(payload.horario || '').trim();

    if (!nome || !telefone || !endereco || !dateStr || !turnoKey || !horario) {
      return { sucesso: false, mensagem: 'Preencha todos os campos obrigatórios.' };
    }
    if (TIPOS_ATENDIMENTO.indexOf(tipoAtendimento) === -1) {
      return { sucesso: false, mensagem: 'Tipo de atendimento inválido.' };
    }
    if (!TURNOS[turnoKey]) {
      return { sucesso: false, mensagem: 'Turno inválido.' };
    }

    const turno = TURNOS[turnoKey];
    if (turno.horarios.indexOf(horario) === -1) {
      return { sucesso: false, mensagem: 'Horário inválido para o turno selecionado.' };
    }

    let date;
    try {
      date = parseDateStr_(dateStr);
    } catch (e) {
      return { sucesso: false, mensagem: 'Data inválida.' };
    }

    if (!isDiaUtil_(date)) {
      return { sucesso: false, mensagem: 'Só é possível agendar de segunda a sexta-feira.' };
    }

    const hoje = new Date();
    hoje.setHours(0, 0, 0, 0);
    if (date < hoje) {
      return { sucesso: false, mensagem: 'Não é possível agendar em uma data passada.' };
    }

    // Revalidação de vaga dentro do lock — garante a trava real do limite.
    const ocupacao = getOcupacaoPorData_(dateStr);
    const chaveHorario = turno.label + '|' + horario;

    if ((ocupacao[chaveHorario] || 0) >= 1) {
      return { sucesso: false, mensagem: 'Este horário acabou de ser preenchido por outro cliente. Escolha outro.' };
    }

    const totalTurno = turno.horarios.reduce(
      (acc, h) => acc + (ocupacao[turno.label + '|' + h] || 0), 0
    );
    if (totalTurno >= LIMITE_POR_TURNO) {
      return { sucesso: false, mensagem: 'Este turno acabou de lotar para a data selecionada. Escolha outro turno ou data.' };
    }

    const sheet = getSheet_();
    const id = 'AGD-' +
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMddHHmmss') +
      '-' + Math.floor(100 + Math.random() * 900);
    const dataCriacao = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');

    sheet.appendRow([
      id,
      dataCriacao,
      nome,
      telefone,
      email,
      endereco,
      tipoAtendimento,
      dateStr,
      turno.label,
      horario,
      'Agendado'
    ]);

    return { sucesso: true, mensagem: 'Agendamento confirmado com sucesso!', id: id };
  } catch (err) {
    return { sucesso: false, mensagem: 'Erro ao processar agendamento: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Retorna todos os agendamentos cadastrados (mais recentes primeiro) para
 * alimentar o painel administrativo (Admin.html).
 */
function getAgendamentos() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const linhas = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();

  const agendamentos = linhas.map(linha => {
    const obj = {};
    HEADERS.forEach((h, i) => {
      const valor = linha[i];
      obj[h] = valor instanceof Date ? formatDateStr_(valor) : valor;
    });
    return obj;
  });

  // Mais recentes primeiro (por data agendada + turno + horário).
  agendamentos.sort((a, b) => {
    const chaveA = a.Data_Agendada + ' ' + a.Horario_Agendado;
    const chaveB = b.Data_Agendada + ' ' + b.Horario_Agendado;
    return chaveB.localeCompare(chaveA);
  });

  return agendamentos;
}
