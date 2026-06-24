const DATA_SHEET_NAME = 'Página1';
const CONFIG_SHEET_NAME = 'Configurações';

const CONFIG_CELLS = {
  title: 'B1',
  whatsappLink: 'B2',
  status: 'B3',
  closedMessage: 'B4',
  observacao: 'B5',
  imageUrl: 'B6',
  idRetiro: 'B7',
  perguntaExtraStatus: 'B8',
  perguntaExtraTexto: 'B9'
};

function doGet(e) {
  const config = getConfig_();

  return jsonResponse_({
    status: config.status,
    message: config.closedMessage,
    title: config.title,
    whatsappLink: config.whatsappLink,
    observacao: config.observacao,
    imageUrl: config.imageUrl,
    perguntaExtraStatus: config.perguntaExtraStatus,
    perguntaExtraTexto: config.perguntaExtraTexto
  });
}

function doPost(e) {
  const params = e && e.parameter ? e.parameter : {};
  const requiredFields = ['nome', 'pais', 'cidade', 'estado', 'telefone'];
  const missingField = requiredFields.find(field => !String(params[field] || '').trim());

  if (missingField) {
    return jsonResponse_({
      result: 'error',
      status: 'Dados do formulário ausentes.'
    });
  }

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(DATA_SHEET_NAME);
  const config = getConfig_();

  if (!sheet) {
    return jsonResponse_({
      result: 'error',
      status: `A aba "${DATA_SHEET_NAME}" não foi encontrada.`
    });
  }

  if (!config.whatsappLink) {
    return jsonResponse_({
      result: 'error',
      status: 'O link de redirecionamento não foi configurado.'
    });
  }

  // If the extra question is active, it becomes required to have an answer in params.
  // We check if it's active in config, but since the frontend handles the required flag,
  // we just capture whatever is sent. If it's strictly required when active, we can enforce it here.
  let perguntaExtraResposta = '';
  if (config.perguntaExtraStatus === 'aberto') {
      if (!String(params['perguntaExtra'] || '').trim()) {
          return jsonResponse_({
              result: 'error',
              status: 'A pergunta extra é obrigatória.'
          });
      }
      perguntaExtraResposta = params['perguntaExtra'];
  }

  sheet.appendRow([
    new Date(),
    params.nome,
    params.pais,
    params.cidade,
    params.estado,
    params.telefone,
    config.idRetiro,
    perguntaExtraResposta
  ]);

  return jsonResponse_({
    result: 'success',
    status: 'Dados recebidos com sucesso.',
    whatsappLink: config.whatsappLink
  });
}

function getConfig_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = spreadsheet.getSheetByName(CONFIG_SHEET_NAME);

  if (!configSheet) {
    throw new Error(`A aba "${CONFIG_SHEET_NAME}" não foi encontrada.`);
  }

  return {
    title: String(configSheet.getRange(CONFIG_CELLS.title).getValue() || 'Cadastro').trim(),
    whatsappLink: String(configSheet.getRange(CONFIG_CELLS.whatsappLink).getValue() || '').trim(),
    status: String(configSheet.getRange(CONFIG_CELLS.status).getValue() || 'aberto').trim().toLowerCase(),
    closedMessage: String(configSheet.getRange(CONFIG_CELLS.closedMessage).getValue() || 'Atualmente não estamos recebendo inscrições.').trim(),
    observacao: String(configSheet.getRange(CONFIG_CELLS.observacao).getValue() || '').trim(),
    imageUrl: String(configSheet.getRange(CONFIG_CELLS.imageUrl).getValue() || '').trim(),
    idRetiro: String(configSheet.getRange(CONFIG_CELLS.idRetiro).getValue() || '').trim(),
    perguntaExtraStatus: String(configSheet.getRange(CONFIG_CELLS.perguntaExtraStatus).getValue() || 'fechado').trim().toLowerCase(),
    perguntaExtraTexto: String(configSheet.getRange(CONFIG_CELLS.perguntaExtraTexto).getValue() || '').trim()
  };
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
