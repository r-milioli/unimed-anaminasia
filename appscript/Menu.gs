/**
 * Menu na planilha para atalhos.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Acolhimento')
    .addItem('Inicializar sistema', 'inicializarSistema')
    .addItem('Abrir app (implantar antes)', 'mostrarDicaApp_')
    .addToUi();
}

function mostrarDicaApp_() {
  SpreadsheetApp.getUi().alert(
    'Para abrir o app:\n\n' +
      '1. No editor Apps Script: Implantar > Gerenciar implantações\n' +
      '2. Copie o URL do App da Web\n' +
      '3. Abra o link no navegador ( Conta Google liberada na aba Usuarios )'
  );
}
