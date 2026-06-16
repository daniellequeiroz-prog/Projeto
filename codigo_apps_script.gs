function doGet(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    // Parse manual dos parâmetros
    const params = {};
    if (e.queryString) {
      e.queryString.split('&').forEach(pair => {
        const parts = pair.split('=');
        const key = decodeURIComponent(parts[0] || '');
        const val = decodeURIComponent((parts[1] || '').replace(/\+/g, ' '));
        params[key] = val;
      });
    }

    // Gerar ID único de 10 caracteres (letras maiúsculas + números)
    const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789';
    let id = '';
    for (let i = 0; i < 10; i++) {
      id += chars.charAt(Math.floor(Math.random() * chars.length));
    }

    Logger.log('Parâmetros recebidos: ' + JSON.stringify(params));

    const lastRow = Math.max(sheet.getLastRow(), 1);
    const row = lastRow + 1;

    sheet.getRange(row, 1).setValue(id);                            // A - ID

    sheet.getRange(row, 3).setValue(params.nome            || '');  // C
    sheet.getRange(row, 4).setValue(params.sobrenome       || '');  // D
    sheet.getRange(row, 5).setValue(params.apelido         || '');  // E
    sheet.getRange(row, 6).setValue(params.telefone        || '');  // F
    sheet.getRange(row, 7).setValue(params.email           || '');  // G
    sheet.getRange(row, 8).setValue(params.cargo           || '');  // H
    sheet.getRange(row, 9).setValue(params.nascimento      || '');  // I
    sheet.getRange(row, 10).setValue(params.vendedor       || '');  // J
    sheet.getRange(row, 14).setValue(params.aceite === 'Sim' ? 'Sim' : 'Não'); // N
    sheet.getRange(row, 15).setValue(new Date().toLocaleString('pt-BR', { timeZone: 'America/Sao_Paulo' })); // O
    sheet.getRange(row, 16).setValue(params.estabelecimento || ''); // P

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    Logger.log('Erro: ' + error.toString());
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'erro', mensagem: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  return doGet(e);
}
