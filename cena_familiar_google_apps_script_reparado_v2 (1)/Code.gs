/**
 * CENA FAMILIAR NAVIDEÑA - VERSION REPARADA
 * La hoja se crea automáticamente si todavía no existe la propiedad SPREADSHEET_ID.
 * Ejecuta setup() desde ESTE MISMO proyecto antes de publicar la aplicación web.
 */
const CONFIG = {
  title: 'Cena Familiar',
  date: '24 de diciembre de 2026',
  time: '8:00 p. m.',
  venue: 'Quinta "La Audiencia del Frayle"',
  sheetName: 'Confirmados',
  spreadsheetName: 'CENA FAMILIAR - Lista privada de confirmados'
};

/**
 * Ejecutar manualmente una vez desde el editor de Apps Script.
 * IMPORTANTE: debe ejecutarse en el mismo proyecto que contiene doGet().
 */
function setup() {
  const ss = getOrCreateSpreadsheet_();
  const sheet = getOrCreateSheet_(ss);
  Logger.log('Configuración correcta. Hoja privada: ' + ss.getUrl());
  return ss.getUrl();
}

/** Obtiene la hoja privada guardada en las propiedades de ESTE proyecto.
 * Si no existe o el ID ya no es válido, crea una nueva hoja.
 */
function getOrCreateSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SPREADSHEET_ID');
  let ss = null;

  if (id) {
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (err) {
      console.warn('El ID guardado no se pudo abrir; se creará una hoja nueva: ' + err);
      props.deleteProperty('SPREADSHEET_ID');
      id = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.create(CONFIG.spreadsheetName);
    props.setProperty('SPREADSHEET_ID', ss.getId());
  }
  return ss;
}

function getOrCreateSheet_(ss) {
  let sheet = ss.getSheetByName(CONFIG.sheetName);
  if (!sheet) sheet = ss.insertSheet(CONFIG.sheetName);

  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'Fecha de registro', 'Nombre de familia/persona',
      'Adultos', 'Niños', 'Total de personas', 'Teléfono'
    ]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, 6)
      .setFontWeight('bold')
      .setBackground('#123d2b')
      .setFontColor('#ffffff');
    sheet.autoResizeColumns(1, 6);
  }
  return sheet;
}

function doGet() {
  const template = HtmlService.createTemplateFromFile('Index');
  template.event = CONFIG;
  return template.evaluate()
    .setTitle('Confirmación - Cena Familiar')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function submitRsvp(formData) {
  if (!formData) throw new Error('No se recibieron los datos.');

  const name = String(formData.name || '').trim().slice(0, 100);
  const phone = String(formData.phone || '').trim().slice(0, 30);
  const adults = Number(formData.adults);
  const children = Number(formData.children);

  if (!name) throw new Error('Escribe el nombre de la familia o persona.');
  if (!Number.isInteger(adults) || adults < 0 || adults > 40) {
    throw new Error('La cantidad de adultos no es válida.');
  }
  if (!Number.isInteger(children) || children < 0 || children > 40) {
    throw new Error('La cantidad de niños no es válida.');
  }
  if (adults + children < 1) {
    throw new Error('Registra al menos una persona.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    // Ya no muestra el error "formulario aún no está configurado":
    // recupera la hoja existente o crea una si falta la configuración.
    const ss = getOrCreateSpreadsheet_();
    const sheet = getOrCreateSheet_(ss);
    sheet.appendRow([
      new Date(), name, adults, children, adults + children, phone
    ]);
    return { ok: true, message: '¡Gracias! Tu asistencia quedó registrada.' };
  } catch (err) {
    console.error(err);
    throw new Error('No se pudo guardar la confirmación. El organizador debe ejecutar setup() y autorizar el proyecto. Detalle: ' + err.message);
  } finally {
    lock.releaseLock();
  }
}
