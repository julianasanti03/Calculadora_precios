/*********** CONFIG ***********/
const DEST_FILE_ID = '1UOZ7DrlLyNcBkQih5USzqvHxukPy_AGqdhAI8qlxYZs';

const SRC_SHEET_NAME  = 'Reporte_precios';   // hoja origen (este archivo)
const DEST_SHEET_NAME = 'Reporte_precios';   // hoja destino (archivo DEST_FILE_ID)

const START_ROW_1 = 2; // dejamos la fila 1 para headers (incluye meses en B1/C1)

/*********** MENÚ ***********/
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Pricing')
    .addItem('Enviar Reporte_precios a Calculadora', 'enviarReportePrecios')
    .addToUi();
}

/*********** FUNCIÓN PRINCIPAL ***********/
function enviarReportePrecios() {
  const ssSrc = SpreadsheetApp.getActive();
  const shSrc = ssSrc.getSheetByName(SRC_SHEET_NAME);
  if (!shSrc) throw new Error(`No encontré la hoja origen "${SRC_SHEET_NAME}".`);

  // Meses (dropdown) - necesitamos SOLO el valor visible
  const mesB = shSrc.getRange('B1').getDisplayValue().trim();
  const mesC = shSrc.getRange('C1').getDisplayValue().trim();

  // (NUEVO) Traer cuenta/proveedor desde origen (Reporte_precios!J15/J16)
  const cuenta   = shSrc.getRange('J15').getDisplayValue().trim();
  const proveedor = shSrc.getRange('J16').getDisplayValue().trim();

  // Datos A2:C
  const lastRow = shSrc.getLastRow();
  if (lastRow < START_ROW_1) {
    SpreadsheetApp.getUi().alert('No hay datos para enviar en Reporte_precios.');
    return;
  }

  const values = shSrc.getRange(START_ROW_1, 1, lastRow - START_ROW_1 + 1, 3).getValues();
  // Opcional: filtra filas vacías por SKU
  const clean = values.filter(r => String(r[0] || '').trim() !== '');

  // --- Abrir destino ---
  const ssDest = SpreadsheetApp.openById(DEST_FILE_ID);
  const shDest = ssDest.getSheetByName(DEST_SHEET_NAME);
  if (!shDest) throw new Error(`No encontré la hoja destino "${DEST_SHEET_NAME}" en el archivo destino.`);

  // 1) Poner meses en destino (B1 y C1)
  shDest.getRange('B1').setValue(mesB);
  shDest.getRange('C1').setValue(mesC);

  // (NUEVO) Pegar cuenta/proveedor en destino (mismo lugar)
  shDest.getRange('J15').setValue(cuenta);
  shDest.getRange('J16').setValue(proveedor);

  // 2) Limpiar SOLO A2:C en destino
  const lastDest = shDest.getLastRow();
  if (lastDest >= START_ROW_1) {
    shDest.getRange(START_ROW_1, 1, lastDest - START_ROW_1 + 1, 3).clearContent();
  }

  // 3) Escribir datos
  if (clean.length) {
    shDest.getRange(START_ROW_1, 1, clean.length, 3).setValues(clean);
  }

  SpreadsheetApp.getActive().toast(
    `Enviado a calculadora: ${clean.length} filas | Meses: ${mesB} vs ${mesC} | ${cuenta} / ${proveedor}`,
    'Reporte_precios',
    5
  );
}
