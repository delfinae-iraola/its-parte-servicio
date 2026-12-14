const CONFIG = {
  SPREADSHEET_ID: '1w35AnIyKKum28oCF_jCgInlFiSkGBc9dcCBZ94WgedU',
  SHEET_NAME: 'PARTES',
  FOLDER_ID: '18v5215ZIWaBbuJWV2sfQ6N_bOM-rxrm9',
  TIMEZONE: 'America/Argentina/Buenos_Aires'
};

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const accion = p.accion || 'estado';
    let respuesta;

    if (accion === 'historial') {
      respuesta = obtenerHistorialData_(Number(p.limite) || 8);
    } else if (accion === 'buscarSerie') {
      respuesta = buscarPorSerieData_(p.serie || '');
    } else {
      respuesta = {ok:true, servicio:'Base Central Partes ITS', mensaje:'API activa'};
    }

    return responderGet_(respuesta, p.callback);
  } catch (err) {
    return responderGet_({ok:false,error:err.message}, (e && e.parameter && e.parameter.callback) || '');
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error('No se recibieron datos.');
    const data = JSON.parse(e.postData.contents);
    const accion = data.accion || 'guardarParte';

    if (accion === 'guardarParte') return jsonResponse_(guardarParteData_(data));
    if (accion === 'historial') return jsonResponse_(obtenerHistorialData_(Number(data.limite)||100));
    if (accion === 'buscarSerie') return jsonResponse_(buscarPorSerieData_(data.serie||''));

    throw new Error('Acción no reconocida: ' + accion);
  } catch (err) {
    return jsonResponse_({ok:false,error:err.message});
  }
}

function guardarParteData_(data) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const hoja = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!hoja) throw new Error('No existe la hoja "'+CONFIG.SHEET_NAME+'".');

  const ahora = new Date();
  const idParte = data.idParte || ('ITS-' + Utilities.formatDate(ahora,CONFIG.TIMEZONE,'yyyyMMdd-HHmmss'));
  let linkPdf = '';
  let nombrePdf = '';

  if (data.pdfBase64) {
    nombrePdf = limpiarNombreArchivo_(
      'Revision tecnica Iraola ' +
      (data.entidad || data.cliente || 'Hospital') + ' ' +
      formatearFechaArchivo_(data.inicio) + ' ' +
      (data.serie || '')
    ) + '.pdf';

    const blob = Utilities.newBlob(Utilities.base64Decode(data.pdfBase64), MimeType.PDF, nombrePdf);
    const archivo = DriveApp.getFolderById(CONFIG.FOLDER_ID).createFile(blob);
    linkPdf = archivo.getUrl();
  }

  const fila = [
    idParte,
    convertirFecha_(data.inicio),
    convertirHora_(data.inicio),
    convertirHora_(data.fin),
    data.tecnico || '',
    data.cliente || '',
    data.entidad || '',
    data.departamento || '', // aquí se guarda Sector para mantener la planilla actual
    data.localidad || '',
    data.contacto || '',
    data.seguimiento || '',
    data.email || '',
    data.email || '',
    data.producto || '',
    data.modelo || '',
    data.serie || '',
    data.falla || '',
    data.procedimiento || '',
    Number(data.horasLabor) || '',
    convertirAsistencia_(data.asistencia),
    convertirSiNo_(data.reparacion),
    convertirSiNo_(data.garantia),
    convertirRepuestosATexto_(data.repuestos || []),
    linkPdf,
    ahora
  ];
  hoja.appendRow(fila);
  SpreadsheetApp.flush();

  return {ok:true,idParte:idParte,pdf:linkPdf,nombrePdf:nombrePdf,mensaje:'Parte guardado correctamente.'};
}

function obtenerHistorialData_(limite) {
  const hoja = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_NAME);
  const last = hoja.getLastRow();
  if (last < 2) return {ok:true,resultados:[]};
  const n = Math.min(Math.max(Number(limite)||8,1),100,last-1);
  const start = Math.max(2,last-n+1);
  const datos = hoja.getRange(start,1,n,25).getValues().reverse();
  return {ok:true,resultados:datos.map(filaAObjeto_)};
}

function buscarPorSerieData_(serie) {
  const q = String(serie||'').trim().toLowerCase();
  if (!q) return {ok:true,resultados:[]};
  const hoja = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_NAME);
  const last = hoja.getLastRow();
  if (last < 2) return {ok:true,resultados:[]};
  const datos = hoja.getRange(2,1,last-1,25).getValues();
  return {ok:true,resultados:datos.filter(r=>String(r[15]||'').toLowerCase().includes(q)).reverse().map(filaAObjeto_)};
}

function filaAObjeto_(r) {
  return {
    idParte:r[0],fecha:formatearFechaSalida_(r[1]),horaInicio:formatearHoraSalida_(r[2]),
    horaFin:formatearHoraSalida_(r[3]),tecnico:r[4],cliente:r[5],entidad:r[6],
    sector:r[7],localidad:r[8],contacto:r[9],seguimiento:r[10],email:r[11],
    emailDestino:r[12],producto:r[13],modelo:r[14],serie:r[15],falla:r[16],
    procedimiento:r[17],horasLabor:r[18],asistencia:r[19],reparacion:r[20],
    garantia:r[21],repuestos:r[22],pdf:r[23],fechaRegistro:formatearFechaHoraSalida_(r[24])
  };
}

function convertirRepuestosATexto_(repuestos) {
  if (!Array.isArray(repuestos)) return '';
  return repuestos.filter(r=>r&&(r.pn||r.qty||r.desc))
    .map(r=>[r.pn||'',r.qty||'',r.desc||''].join(' | ')).join('\n');
}
function convertirAsistencia_(v){return v==='oficina'?'Oficina ITS':v==='cliente'?'Cliente':(v||'');}
function convertirSiNo_(v){return v==='si'?'Sí':v==='no'?'No':(v||'');}
function convertirFecha_(v){if(!v)return '';const d=new Date(v);if(isNaN(d))return '';return new Date(d.getFullYear(),d.getMonth(),d.getDate());}
function convertirHora_(v){if(!v)return '';const d=new Date(v);if(isNaN(d))return '';return (d.getHours()*60+d.getMinutes())/1440;}
function formatearFechaArchivo_(v){const d=v?new Date(v):new Date();return Utilities.formatDate(isNaN(d)?new Date():d,CONFIG.TIMEZONE,'dd-MM-yyyy');}
function formatearFechaSalida_(v){if(!v)return '';return v instanceof Date?Utilities.formatDate(v,CONFIG.TIMEZONE,'dd/MM/yyyy'):String(v);}
function formatearHoraSalida_(v){
  if(v===''||v===null||v===undefined)return '';
  if(v instanceof Date)return Utilities.formatDate(v,CONFIG.TIMEZONE,'HH:mm');
  if(typeof v==='number'){const m=Math.round(v*1440),hh=Math.floor(m/60)%24,mm=m%60;return String(hh).padStart(2,'0')+':'+String(mm).padStart(2,'0');}
  return String(v);
}
function formatearFechaHoraSalida_(v){if(!v)return '';return v instanceof Date?Utilities.formatDate(v,CONFIG.TIMEZONE,'dd/MM/yyyy HH:mm'):String(v);}
function limpiarNombreArchivo_(t){return String(t||'').replace(/[\\\/:*?"<>|]/g,' ').replace(/\s+/g,' ').trim();}

function jsonResponse_(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function responderGet_(obj, callback) {
  const json = JSON.stringify(obj);
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
