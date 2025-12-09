/**
 * ui.gs
 * Funciones de interfaz: renderizado de plantillas HTML para la aplicación web.
 */

function doGet() {
  const templateName = shouldShowLegalScreen() ? 'menu' : 'index';
  return HtmlService.createTemplateFromFile(templateName)
    .evaluate()
    .setTitle('Bolsa de horas')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getIndexHtml() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .getContent();
}

function shouldShowLegalScreen() {
  const email = getCurrentUserEmail();
  const status = getEmpleadoLegalStatus(email);
  return Boolean(status && status.hasColumn && status.found && !status.accepted);
}

function acceptLegalTermsAndGetIndex() {
  const email = getCurrentUserEmail();
  registrarAceptacionLegalParaUsuario(email);
  return getIndexHtml();
}

/**
 * Permite incluir fragmentos HTML mediante <?!= include('nombre'); ?>.
 * @param {string} filename
 * @return {string}
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
