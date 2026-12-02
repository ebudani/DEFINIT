/**
 * Cruce de leads con la CARTERA DE CLIENTES (ventas con mail y teléfono), en la carpeta "Leads Euge".
 * Cada lead se busca en la cartera por teléfono y mail (y, si no aparece, por nombre). Así se sabe si
 * compró dentro de los 90 días, cuánto tardó y si ya era cliente, también en franquicias.
 *
 * Los archivos solo se leen. Nombres, mails y teléfonos se usan en memoria para cruzar; a la planilla
 * privada de resultados llegan solo cantidades (pestaña "vista", la que usa la sección Leads).
 */

var CARPETA_LEADS_ID = '1O_UcRDzs2fPujZzlLXVx2xxPdDs0te75';
var PATRON_CARTERA = /^cartera de clientes.*\.xlsx$/i;
// "Aguardando Assinatura" también cuenta como compra (definición confirmada el 02/12/2026).
var ESTADOS_VENTA = { 'Finalizado': true, 'Pago': true, 'Parcialmente Cancelado': true, 'Aguardando Assinatura': true };

function analizarLeadsCartera() {
  // Si corre por el disparador automático, el disparador se borra (es de una sola vez).
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'analizarLeadsCartera') ScriptApp.deleteTrigger(t); });
  var props = PropertiesService.getScriptProperties();
  var inicio = Date.now(), libro = libroAnalisis(), temporales = [];
  try {
    var archivo = masRecienteEn(CARPETA_LEADS_ID, PATRON_CARTERA);
    if (!archivo) throw new Error('No hay archivo "CARTERA DE CLIENTES…" en la carpeta de leads.');
    var ic = indiceCartera(archivo); // armado en prepararCartera (o acá, si no estaba)
    var fecha = ic.f, valor = ic.v, local = ic.l, esVenta = ic.e, porTel = ic.t, porMail = ic.m, porNombre = ic.nm, maxVenta = ic.maxVenta;
    ic = null;
    var segCartera = Math.round((Date.now() - inicio) / 1000);

    var leadsBase = leerLeadsBase(temporales);
    var DIA = 864e5, PLAZO = DIAS_CONVERSION * DIA, corte = maxVenta - PLAZO;
    var leads = [];
    leadsBase.forEach(function (l) {
      var idx = {};
      (porTel[l.tel] || []).concat(porMail[l.mail] || []).forEach(function (k) { idx[k] = true; });
      var ks = Object.keys(idx);
      if (!ks.length && l.nom) ks = (porNombre[l.nom] || []).map(String);
      var d0 = Math.floor(l.ms / DIA) * DIA, primera = null, previa = false, val = 0;
      ks.forEach(function (s) {
        var k = +s;
        if (!esVenta[k] || fecha[k] == null) return;
        if (fecha[k] < d0) { previa = true; return; }
        if (fecha[k] <= d0 + PLAZO) { val += valor[k]; if (primera == null || fecha[k] < fecha[primera]) primera = k; }
      });
      l.yaEraCliente = previa;
      l.dias = primera == null ? null : Math.floor((fecha[primera] - d0) / DIA);
      l.valor = val;
      l.mismo = primera != null && local[primera] === l.local;
      l.mes = Utilities.formatDate(new Date(l.ms), 'UTC', 'yyyy-MM');
      l.completo = d0 <= corte;
      leads.push(l);
    });

    escribirVistaCartera(libro, leads, maxVenta, corte);
    escribir(libro, 'leads_claves', [['i', 'A', 'B', 'C']].concat(leads.map(function (l, k) { return [k].concat(clavesVista(l)); })));
    // La facturación neta sale de Venta_Items_Sesiones (otra ejecución: el archivo es grande).
    ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'agregarFacturacionLeads') ScriptApp.deleteTrigger(t); });
    ScriptApp.newTrigger('agregarFacturacionLeads').timeBased().after(60 * 1000).create();
    props.setProperty('carteraFirma', firmaCartera());
    props.deleteProperty('carteraProgramado');
    escribir(libro, 'info', [['dato', 'valor'],
      ['archivos', archivo.getName() + ' + ' + archivoLeadsBase().getName()],
      ['calculado', fecha_(new Date())],
      ['método', 'Cruce de cada lead con la cartera por teléfono y mail (y por nombre si no aparece). Compró = venta finalizada, paga o aguardando firma dentro de los ' + DIAS_CONVERSION + ' días.'],
      ['ventas de la cartera hasta', Utilities.formatDate(new Date(maxVenta), 'UTC', 'yyyy-MM-dd')],
      ['leads (sin repetidos 24 h)', leads.length],
      ['segundos: cartera / total', segCartera + ' / ' + Math.round((Date.now() - inicio) / 1000)],
      ['privacidad', 'Solo cantidades: ningún nombre, mail ni teléfono.']]);
  } catch (e) {
    props.deleteProperty('carteraProgramado');
    // Queda a la vista en la planilla privada: las ejecuciones automáticas no muestran el error en otro lado.
    try { escribir(libro, 'info', [['dato', 'valor'], ['error', fecha_(new Date()) + ' · ' + String(e && e.stack || e)]]); } catch (e2) { /* sin planilla */ }
    throw e;
  } finally {
    temporales.forEach(function (id) { try { Drive.Files.remove(id); } catch (e) { /* ya no está */ } });
  }
}

/** Firma de los archivos de la carpeta de leads: si cambia la cartera o la base de leads, hay que recalcular. */
function firmaCartera() {
  var c = masRecienteEn(CARPETA_LEADS_ID, PATRON_CARTERA), l = archivoLeadsBase();
  var v = masReciente(listarCarpeta(), /^venta_items_sesiones.*\.xlsx$/i); // de ahí sale la facturación neta
  return (c ? c.getId() + ':' + c.getLastUpdated().getTime() : '-') + '|' + l.getLastUpdated().getTime() + '|' +
    (v ? v.getLastUpdated().getTime() : '-') + '|v4';
}

/** Lo llama la ejecución de cada hora: si cambiaron los archivos, programa el cruce (corre aparte, tarda varios minutos). */
function programarCartera() {
  var props = PropertiesService.getScriptProperties();
  // Si una ejecución se cortó por tiempo, la marca queda puesta: pasada una hora se vuelve a programar.
  var programado = props.getProperty('carteraProgramado');
  if (programado && Date.now() - new Date(programado).getTime() < 3600e3) return;
  if (props.getProperty('carteraFirma') === firmaCartera()) return;
  ScriptApp.newTrigger('prepararCartera').timeBased().after(60 * 1000).create();
  props.setProperty('carteraProgramado', new Date().toISOString());
}

/**
 * Primer paso del cruce, en su propia ejecución: convierte (y deja guardados) la cartera, la base de leads y
 * las ventas. Así el cruce y la facturación solo leen, y cada uno entra en el límite de 6 minutos.
 */
function prepararCartera() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'prepararCartera') ScriptApp.deleteTrigger(t); });
  var cartera = masRecienteEn(CARPETA_LEADS_ID, PATRON_CARTERA);
  if (cartera) convertirCache(cartera);
  convertirCache(archivoLeadsBase());
  var ventas = masReciente(listarCarpeta(), /^venta_items_sesiones.*\.xlsx$/i);
  if (ventas) convertirCache(ventas);
  // Leer la cartera (cientos de miles de filas) y los leads es lo más lento: queda hecho acá.
  if (cartera) indiceCartera(cartera);
  leerLeadsBase();
  ScriptApp.newTrigger('analizarLeadsCartera').timeBased().after(60 * 1000).create();
}

/**
 * Cartera lista para cruzar: por fila, fecha, valor, local y si es venta (Finalizado / Pago / Parcialmente
 * Cancelado), e índices por teléfono, mail y nombre. Se guarda (JSON privado) y se rearma si cambia la cartera.
 */
function indiceCartera(archivo) {
  var firma = archivo.getId() + ':' + archivo.getLastUpdated().getTime() + ':i2';
  var guardado = leerJson('cartera', firma);
  if (guardado) return guardado;
  var c = tablaCon(SpreadsheetApp.openById(convertirCache(archivo)).getSheets(), { nombre: /^nombre$/i, email: /^e-?mail$/i,
    tel: /^(telefone|tel[eé]fono)$/i, fecha: /^fecha de venta$/i, suc: /^sucursal$/i, valor: /^valor$/i, estado: /^status$/i });
  var ic = { f: [], v: [], l: [], e: [], t: {}, m: {}, nm: {}, maxVenta: 0 };
  var agregar = function (mapa, k, i) { if (k) (mapa[k] = mapa[k] || []).push(i); };
  for (var i = 0; i < c.n; i++) {
    var f = fechaHoraMs(c.col.fecha[i]), venta = ESTADOS_VENTA[String(c.col.estado[i]).trim()] ? 1 : 0;
    ic.f.push(f); ic.v.push(num(c.col.valor[i])); ic.l.push(claveLead(nombreLocal(c.col.suc[i]))); ic.e.push(venta);
    if (venta && f > ic.maxVenta) ic.maxVenta = f;
    agregar(ic.t, telefono10(c.col.tel[i]), i);
    agregar(ic.m, mailLimpio(c.col.email[i]), i);
    var tk = tokensNombre(c.col.nombre[i]);
    if (tk.length >= 2) agregar(ic.nm, claveCompleta(tk), i);
  }
  guardarJson('cartera', firma, ic);
  return ic;
}

/**
 * Base de leads de Natalia, sin repetidos (misma persona dentro de las 24 h = mismo lead), ordenada por fecha.
 * La usan el cruce con la cartera y el de facturación: tiene que dar exactamente la misma lista en los dos.
 */
function leerLeadsBase() {
  var archivo = archivoLeadsBase(), firma = archivo.getId() + ':' + archivo.getLastUpdated().getTime() + ':l2';
  var guardado = leerJson('leads', firma);
  if (guardado) return guardado;
  var leads = calcularLeadsBase(archivo);
  guardarJson('leads', firma, leads);
  return leads;
}

function calcularLeadsBase(archivo) {
  var tl = convertirCache(archivo);
  var t = tablaCon(SpreadsheetApp.openById(tl).getSheets(), { fecha: /^fecha y hora/i, origen: /^source$/i,
    calificacion: /^rating$/i, nombre: /^name$/i, apellido: /^surname$/i, email: /^email$/i,
    tel: /^phone$/i, cel: /^mobile_phone$/i, codtel: /^phone_area_code$/i, codcel: /^mobile_phone_area_code$/i, local: /^store$/i });
  var filas = [];
  for (var i = 0; i < t.n; i++) {
    var ms = fechaHoraMs(t.col.fecha[i]);
    if (ms == null) continue;
    var tkL = tokensNombre(t.col.nombre[i]).concat(tokensNombre(t.col.apellido[i]));
    // El teléfono viene partido (código de área + número): se une para compararlo con la cartera, que lo trae entero.
    var tel = telefono10(String(t.col.codcel[i] || '') + String(t.col.cel[i] || '')) || telefono10(String(t.col.codtel[i] || '') + String(t.col.tel[i] || '')),
      mail = mailLimpio(t.col.email[i]);
    var persona = tel || mail || claveCompleta(tkL);
    if (!persona) continue;
    filas.push({ ms: ms, tel: tel, mail: mail, nom: tkL.length >= 2 ? claveCompleta(tkL) : '', parcial: tkL.length >= 2 ? tkL[0] + '|' + tkL[tkL.length - 1] : '', persona: persona,
      local: claveLead(t.col.local[i]), origen: origenLimpio(reparar(String(t.col.origen[i] || '-')).trim() || '-'),
      calif: reparar(String(t.col.calificacion[i] || '-')).trim() || '-' });
  }
  filas.sort(function (a, b) { return a.ms - b.ms || (a.persona < b.persona ? -1 : 1); });
  var ultimo = {}, vistos = {}, leads = [];
  filas.forEach(function (l) {
    var p = ultimo[l.persona];
    if (p != null && l.ms - p < 864e5) return;
    ultimo[l.persona] = l.ms;
    l.yaEraLead = !!vistos[l.persona]; vistos[l.persona] = true;
    leads.push(l);
  });
  return leads;
}

/** Claves de los bloques A (tipo), B (calificación) y C (origen) de la pestaña "vista" para un lead. */
var TOP_ORIGENES = null;
function clavesVista(l) {
  var tipo = l.yaEraCliente ? 'ya_cliente' : l.yaEraLead ? 'ya_lead' : 'nuevo';
  return [['A', l.mes, l.local, tipo].join('|'), ['B', l.mes, l.local, l.calif].join('|'),
    ['C', l.mes, l.local, TOP_ORIGENES && TOP_ORIGENES[l.origen] ? l.origen : 'otros'].join('|')];
}

function fecha_(d) { return Utilities.formatDate(d, 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd HH:mm'); }
function mailLimpio(v) { var m = String(v || '').trim().toLowerCase(); return /@.+\./.test(m) ? m : ''; }

function masRecienteEn(carpetaId, patron) {
  var res = [], it = DriveApp.getFolderById(carpetaId).getFiles();
  while (it.hasNext()) { var f = it.next(); if (patron.test(f.getName())) res.push(f); }
  return res.sort(function (a, b) { return b.getLastUpdated() - a.getLastUpdated(); })[0] || null;
}

/** Misma pestaña "vista" (bloques A, B y C) que usa la sección Leads, con el cruce de la cartera. */
/** Semana de un lead: "sem " + el lunes. Con el prefijo, la planilla no lo convierte en fecha. */
function semanaDe(ms) {
  var DIA = 864e5, dia = Math.floor(ms / DIA) * DIA;
  return 'sem ' + Utilities.formatDate(new Date(dia - ((new Date(dia).getUTCDay() + 6) % 7) * DIA), 'UTC', 'yyyy-MM-dd');
}

function escribirVistaCartera(libro, leads, maxVenta, corte) {
  var cuenta = {};
  leads.forEach(function (l) { cuenta[l.origen] = (cuenta[l.origen] || 0) + 1; });
  var top = TOP_ORIGENES = {};
  Object.keys(cuenta).sort(function (a, b) { return cuenta[b] - cuenta[a]; }).slice(0, 25).forEach(function (o) { top[o] = true; });
  var A = {}, B = {}, C = {}, S = {};
  var anio = new Date(maxVenta).getUTCFullYear();
  var sumar = function (mapa, k, l) {
    var x = mapa[k] = mapa[k] || [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
    x[0]++;
    if (l.dias != null) {
      x[1]++; x[2] += l.valor;
      var d = l.dias, i = d === 0 ? 3 : d <= 3 ? 4 : d <= 7 ? 5 : d <= 15 ? 6 : d <= 30 ? 7 : d <= 60 ? 8 : 9;
      x[i]++; x[10] += d; if (l.mismo) x[11]++;
    } else if (l.completo) x[12]++;
    else x[13]++;
  };
  leads.forEach(function (l) {
    var k = clavesVista(l);
    sumar(A, k[0], l); sumar(B, k[1], l); sumar(C, k[2], l);
    // Por semana (lunes a domingo), solo el año en curso: lo usa el Embudo.
    if (new Date(l.ms).getUTCFullYear() === anio) sumar(S, ['S', semanaDe(l.ms), l.local, l.calif === 'Presupuesto' ? 'Presupuesto' : 'otro'].join('|'), l);
  });
  var filas = [['bloque', 'mes', 'local', 'clave', 'leads', 'compraron', 'facturacion', 'd0', 'd1_3', 'd4_7', 'd8_15', 'd16_30', 'd31_60', 'd61_90', 'dias_suma', 'mismo_local', 'no_concretaron', 'en_curso']];
  [A, B, C, S].forEach(function (mapa) {
    Object.keys(mapa).sort().forEach(function (k) {
      var x = mapa[k];
      filas.push(k.split('|').concat([x[0], x[1], Math.round(x[2])], x.slice(3, 10), [x[10], x[11], x[12], x[13]]));
    });
  });
  filas.push(['info', 'ventas 2018-01-01 a ' + Utilities.formatDate(new Date(maxVenta), 'UTC', 'yyyy-MM-dd'), 'plazo ' + DIAS_CONVERSION + ' días',
    'no concretó hasta ' + Utilities.formatDate(new Date(corte), 'UTC', 'yyyy-MM-dd'), '', '', '', '', '', '', '', '', '', '', '', '', '', '']);
  escribir(libro, 'vista', filas.map(function (f) { return f.slice(); }));
  libro.setActiveSheet(libro.getSheetByName('vista'));
  libro.moveActiveSheet(1);
  // La sección Leads del tablero lee esta pestaña de la Base comercial (solo cantidades por mes, local, tipo, calificación y origen).
  escribir(base(), 'leads_vista', filas);
}
