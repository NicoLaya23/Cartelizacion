/**
 * CARTELIZACIÓN — Google Sheets + Apps Script (versión simple: buscar y generar)
 *
 * Hojas que usa:
 *   Productos : A = Código | B = Descripción   (tu base; si hay más columnas, se ignoran)
 *   Ingresos  : historial de todo lo cartelizado (se llena solo)
 *
 * Los PDF se guardan en tu Drive, en la carpeta "Cartelización PDFs".
 */

const HOJA_PRODUCTOS = 'Productos';
const HOJA_INGRESOS  = 'Ingresos';
const CARPETA_PDF    = 'Cartelización PDFs';

/* ---------- Web app ---------- */

function doGet(e) {
  // Modo API: la página externa (app.html) pide la lista de productos
  if (e && e.parameter && e.parameter.accion === 'productos') {
    return respuestaJson(() => obtenerProductos());
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Cartelización')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Modo API: la página externa pide generar el PDF
function doPost(e) {
  return respuestaJson(() => {
    const datos = JSON.parse(e.postData.contents);
    if (datos.accion === 'generar') return generarCarteles(datos.items);
    throw new Error('Acción desconocida');
  });
}

function respuestaJson(fn) {
  let salida;
  try { salida = { ok: true, data: fn() }; }
  catch (err) { salida = { ok: false, error: err.message }; }
  return ContentService.createTextOutput(JSON.stringify(salida))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Menú en la planilla ---------- */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Cartelización')
    .addItem('Preparar hojas', 'prepararHojas')
    .addToUi();
}

function prepararHojas() {
  const ss = SpreadsheetApp.getActive();

  let prod = ss.getSheetByName(HOJA_PRODUCTOS);
  if (!prod) {
    prod = ss.insertSheet(HOJA_PRODUCTOS);
    prod.appendRow(['Código', 'Descripción']);
    prod.getRange('A:A').setNumberFormat('@');   // códigos como texto (no pierde ceros)
    prod.setFrozenRows(1);
  }

  let ing = ss.getSheetByName(HOJA_INGRESOS);
  if (!ing) {
    ing = ss.insertSheet(HOJA_INGRESOS);
    ing.appendRow(['Fecha carga', 'Código', 'Descripción', 'Vencimiento', 'PDF']);
    ing.setFrozenRows(1);
  }
}

/* ---------- Base de productos (solo consulta) ---------- */

function obtenerProductos() {
  const hoja = SpreadsheetApp.getActive().getSheetByName(HOJA_PRODUCTOS);
  if (!hoja || hoja.getLastRow() < 2) return [];
  return hoja.getRange(2, 1, hoja.getLastRow() - 1, 2).getDisplayValues()
    .filter(f => f[0].trim() !== '')
    .map(f => ({ codigo: f[0].trim(), descripcion: f[1].trim() }));
}

/* ---------- Generar el PDF ---------- */

/**
 * items: [{codigo, vencimiento}]   vencimiento = 'aaaa-mm', 'aaaa-mm-dd' o '' (en blanco)
 */
function generarCarteles(items) {
  if (!items || !items.length) throw new Error('No hay productos para cartelizar.');

  const base = {};
  obtenerProductos().forEach(p => base[p.codigo] = p);

  const limpios = items.map(it => {
    const p = base[String(it.codigo).trim()];
    if (!p) throw new Error('Código no encontrado: ' + it.codigo);
    return { codigo: p.codigo, descripcion: p.descripcion, vencimiento: it.vencimiento || '' };
  });

  const tz    = Session.getScriptTimeZone();
  const ahora = new Date();
  const nombre = 'Carteles ' + Utilities.formatDate(ahora, tz, 'yyyy-MM-dd HH.mm') +
                 (limpios.length === 1 ? ' - ' + limpios[0].codigo : '');

  const pdf = HtmlService.createHtmlOutput(armarHtmlCarteles(limpios)).getBlob()
                .getAs('application/pdf').setName(nombre + '.pdf');
  const archivo = obtenerCarpeta().createFile(pdf);
  // Cualquiera con el link lo puede ver: evita errores con varias cuentas o compañeros
  try { archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  const id  = archivo.getId();
  const url = 'https://drive.google.com/file/d/' + id + '/view';
  const descarga = 'https://drive.google.com/uc?export=download&id=' + id;

  const hoja = SpreadsheetApp.getActive().getSheetByName(HOJA_INGRESOS);
  if (hoja) {
    const filas = limpios.map(it => [
      ahora, it.codigo, it.descripcion,
      it.vencimiento ? aVto(it.vencimiento) : '(en blanco)', url
    ]);
    hoja.getRange(hoja.getLastRow() + 1, 1, filas.length, filas[0].length).setValues(filas);
  }

  return { url: url, descarga: descarga, nombre: nombre };
}

/* ---------- Diseño del cartel ---------- */

function armarHtmlCarteles(items) {
  const carteles = items.map(it => {
    const v = it.vencimiento ? aVto(it.vencimiento) : '';
    const vto = v
      ? `<div class="vto-fecha" style="font-size:${v.length > 5 ? 86 : 120}px">${v}</div>`
      : `<div class="vto-blanco">&nbsp;</div>`;
    return `
      <div class="cartel">
        <table class="marco"><tr><td class="desc" style="font-size:${tamDesc(it.descripcion)}px">${esc(it.descripcion)}</td></tr></table>
        <div class="linea"></div>
        <table class="datos"><tr>
          <td class="codigo" style="font-size:${tamCodigo(it.codigo)}px">${esc(it.codigo)}</td>
          <td class="vto">
            <div class="etq">VTO</div>
            ${vto}
          </td>
        </tr></table>
      </div>`;
  }).join('');

  return `<html><head><meta charset="utf-8"><style>
    @page { size: A4 landscape; margin: 1.2cm; }
    body { font-family: Arial, Helvetica, sans-serif; margin: 0; }
    .cartel { page-break-after: always; border: 4px solid #000; padding: 0 1.4cm;
              height: 18cm; box-sizing: border-box; overflow: hidden; }
    .cartel:last-child { page-break-after: auto; }
    .marco { width: 100%; height: 8.4cm; border-collapse: collapse; }
    .desc { text-align: center; vertical-align: middle; font-weight: bold;
            line-height: 1.12; text-transform: uppercase; letter-spacing: 2px; }
    .linea { border-top: 2px solid #000; }
    .datos { width: 100%; height: 7.6cm; margin: 0.5cm 0; border-collapse: collapse; table-layout: fixed; }
    .codigo { width: 56%; text-align: center; vertical-align: middle; font-size: 150px;
              font-weight: bold; border-right: 2px solid #000; }
    .vto { width: 44%; text-align: center; vertical-align: middle; }
    .etq { font-size: 36px; font-weight: bold; }
    .vto-fecha { font-weight: bold; line-height: 1.1; }
    .vto-blanco { font-size: 120px; line-height: 1.1; }
  </style></head><body>${carteles}</body></html>`;
}

/* ---------- Utilidades ---------- */

function tamCodigo(cod) {          // achica el código si tiene muchos dígitos
  const n = String(cod).length;
  return Math.min(150, Math.floor(820 / Math.max(n, 1)));
}

function tamDesc(txt) {             // achica la letra si la descripción es larga
  const n = String(txt).length;
  return n <= 22 ? 92 : n <= 32 ? 80 : n <= 42 ? 68 : 58;
}

function obtenerCarpeta() {
  const it = DriveApp.getFoldersByName(CARPETA_PDF);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_PDF);
}

function aVto(v) {                 // 'aaaa-mm' -> 'mm/aa' ; 'aaaa-mm-dd' -> 'dd/mm/aa'
  const p = String(v).split('-');
  if (p.length === 3) return `${p[2]}/${p[1]}/${p[0].slice(-2)}`;
  if (p.length === 2) return `${p[1]}/${p[0].slice(-2)}`;
  return String(v);
}

function esc(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
