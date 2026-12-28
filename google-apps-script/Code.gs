/**
 * Entrega los datos del tablero solo a quien manda la contraseña correcta.
 * Se pega en Extensiones → Apps Script de la planilla del tablero.
 *
 * La contraseña NO se escribe acá: va en Configuración del proyecto (engranaje) →
 * Propiedades de la secuencia de comandos, como CLAVE_TABLERO (mínimo 12 caracteres).
 *
 * Implementar → Nueva implementación → Aplicación web. Ejecutar como: Yo.
 * Quién tiene acceso: Cualquier usuario. La dirección que termina en /exec va en
 * API_URL, en index.html.
 */
const HOJA_DATOS = "Base";
const LARGO_MINIMO_CLAVE = 12;

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const clave = PropertiesService.getScriptProperties().getProperty("CLAVE_TABLERO");
    if (!clave || clave.length < LARGO_MINIMO_CLAVE) return responder({ ok: false, error: "sin configurar" });
    if (body.clave !== clave) return responder({ ok: false, error: "clave incorrecta" });
    const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_DATOS);
    if (!hoja) return responder({ ok: false, error: "no existe la hoja " + HOJA_DATOS });
    // Valores tal como se ven en la planilla, igual que la exportación a CSV.
    return responder({ ok: true, filas: hoja.getDataRange().getDisplayValues() });
  } catch (err) {
    return responder({ ok: false, error: "error al leer la planilla" });
  }
}

function responder(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
