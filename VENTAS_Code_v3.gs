// ============================================================
// VENTAS_Code_v3.gs  —  Peru ImportStore (script de TIENDA)
var _VERSION_ = 'v3.4';
//
// ARQUITECTURA CENTRALIZADA v3:
//   • Todo dato vive en el DASHBOARD central.
//   • PRODUCTOS es GLOBAL (sin TiendaID) — inventario compartido.
//   • Ventas diarias, VENDEDORES y ABONOS filtran por TiendaID.
//   • El abono inicial en el formulario se trata como un abono
//     normal: va SOLO a la hoja ABONOS (no como campo en la fila
//     de venta). La fila de venta cachea AbonoPagado/Saldo.
//
// ESQUEMA DD-Mmm (19 cols):
//   TiendaID|IDVenta|Fecha|Hora|Vendedor|Cliente|DNI|Telefono|
//   Departamento|TipoEntrega|InfoAdicional|Producto|Cantidad|
//   PrecioUnit|Total|AbonoPagado|SaldoPendiente|NroOp|Estado
//
// ESQUEMA PRODUCTOS (9 cols, GLOBAL — sin TiendaID):
//   ID|Nombre|Categoria|PrecioCosto|PrecioVenta|
//   StockInicial|Reingresos|Vendido|StockDisponible
//
// ESQUEMA ABONOS (9 cols):
//   TiendaID|IDBaseVenta|HojaDia|FilaRef|Fecha|Hora|Monto|NroOp|Vendedor
// ============================================================

function doGet(e) {
  return HtmlService.createTemplateFromFile('Vendedor')
    .evaluate()
    .setTitle('Peru ImportStore — Ventas')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ─── CONFIG ──────────────────────────────────────────────────

function getNombreTienda_() {
  try {
    var myId  = SpreadsheetApp.getActiveSpreadsheet().getId();
    var tSheet = getDashSS_().getSheetByName('TIENDAS');
    if (!tSheet || tSheet.getLastRow() < 2) return 'Mi Tienda';
    var data = tSheet.getRange(2,1,tSheet.getLastRow()-1,3).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][2]) === myId) return String(data[i][1]);
    }
    return 'Mi Tienda';
  } catch(e) { return PropertiesService.getScriptProperties().getProperty('TIENDA_NOMBRE') || 'Mi Tienda'; }
}
function getDashboardId_() {
  return PropertiesService.getScriptProperties().getProperty('DASHBOARD_ID') || '';
}
function getMyTiendaId_() {
  var myId   = SpreadsheetApp.getActiveSpreadsheet().getId();
  var dashSS = getDashSS_();
  var tSheet = dashSS.getSheetByName('TIENDAS');
  if (!tSheet || tSheet.getLastRow() < 2)
    throw new Error('No hay tiendas registradas en el Dashboard.');
  var data = tSheet.getRange(2,1,tSheet.getLastRow()-1,3).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][2]) === myId) return String(data[i][0]);
  }
  throw new Error('Esta hoja no está registrada como tienda. Contacta al administrador.');
}
function getDashSS_() {
  var id = getDashboardId_();
  if (!id) throw new Error(
    'Esta tienda no está conectada al Dashboard.\n' +
    'Ve a Peru ImportStore → Conectar con Dashboard.'
  );
  try { return SpreadsheetApp.openById(id); }
  catch (e) { throw new Error('No se puede abrir el Dashboard: ' + e.message); }
}

var _MESES = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];

function getNombreHojaHoy_() {
  var d = new Date();
  return String(d.getDate()).padStart(2,'0') + '-' + _MESES[d.getMonth()];
}
function _parseFechaHoja_(str) {
  if (!str) return null;
  var p = String(str).split('-');
  if (p.length !== 2) return null;
  var dia = parseInt(p[0], 10), mes = _MESES.indexOf(p[1]);
  if (mes === -1 || !isFinite(dia)) return null;
  return new Date(new Date().getFullYear(), mes, dia);
}
function _ordenarHojasPorFecha_(arr) {
  return arr.slice().sort(function(a, b) {
    var da = _parseFechaHoja_(a), db = _parseFechaHoja_(b);
    if (!da || !db) return 0;
    return db - da;
  });
}
function _hojasPorRango_(desde, hasta) {
  var hojas = [], dD = _parseFechaHoja_(desde);
  var dH = hasta ? _parseFechaHoja_(hasta) : dD;
  if (!dD) return [getNombreHojaHoy_()];
  if (!dH || dH < dD) dH = dD;
  var cur = new Date(dD);
  while (cur <= dH) {
    hojas.push(String(cur.getDate()).padStart(2,'0') + '-' + _MESES[cur.getMonth()]);
    cur.setDate(cur.getDate() + 1);
  }
  return hojas;
}

// ─── INIT HOJAS EN DASHBOARD ──────────────────────────────────

function _initProductosSheet_(dashSS) {
  var s = dashSS.getSheetByName('PRODUCTOS');
  if (!s) {
    s = dashSS.insertSheet('PRODUCTOS');
    s.getRange(1,1,1,9).setValues([[
      'ID','Nombre','Categoria','Precio Costo','Precio Venta',
      'Stock Inicial','Reingresos','Vendido','Stock Disponible'
    ]]).setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
    s.setFrozenRows(1);
    [110,220,130,110,110,100,100,80,120].forEach(function(w,i){ s.setColumnWidth(i+1,w); });
  }
  return s;
}

function _initVendedoresSheet_(dashSS) {
  var s = dashSS.getSheetByName('VENDEDORES');
  if (!s) {
    s = dashSS.insertSheet('VENDEDORES');
    s.getRange(1,1,1,5).setValues([['TiendaID','ID','Nombre','Activo','Correo']])
      .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
    s.setFrozenRows(1);
    [130,80,200,60,220].forEach(function(w,i){ s.setColumnWidth(i+1,w); });
  }
  return s;
}

function _initAbonosSheet_(dashSS) {
  var s = dashSS.getSheetByName('ABONOS');
  if (!s) {
    s = dashSS.insertSheet('ABONOS');
    s.getRange(1,1,1,9).setValues([[
      'TiendaID','ID Base Venta','Hoja Dia','Fila Ref','Fecha','Hora','Monto','Nro. Operacion','Vendedor'
    ]]).setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
    s.setFrozenRows(1);
    [130,180,80,70,90,70,90,130,110].forEach(function(w,i){ s.setColumnWidth(i+1,w); });
  }
  return s;
}

function _crearHojaDiaria_(dashSS, nombre) {
  var s = dashSS.getSheetByName(nombre);
  if (s) return s;
  // Insertar SIEMPRE como última pestaña (a la derecha)
  s = dashSS.insertSheet(nombre, dashSS.getNumSheets());
  var hdrs = ['TiendaID','ID Venta','Fecha','Hora','Vendedor','Cliente','DNI',
              'Telefono','Departamento','Tipo Entrega','Info Adicional',
              'Producto','Cantidad','Precio Unit.','Total',
              'Abono Pagado','Saldo Pendiente','Nro. Operacion','Estado'];
  s.getRange(1,1,1,19).setValues([hdrs])
    .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
  s.setFrozenRows(1);
  [130,160,85,70,110,130,90,100,120,110,160,180,70,90,85,85,100,130,65]
    .forEach(function(w,i){ s.setColumnWidth(i+1,w); });
  s.getRange(2,15,500,3).setNumberFormat('"S/ "#,##0.00');
  return s;
}

/**
 * Reconstruye la hoja local del vendedor para un día concreto leyendo
 * todas las ventas de esa tienda desde la hoja diaria del Dashboard,
 * agrupadas por baseId (una fila resumen por venta).
 * Se usa cuando la hoja local fue eliminada o quedó vacía.
 */
function _backfillHojaLocal_(localSheet, dashSS, tid, hojaDia) {
  var srcSheet = dashSS.getSheetByName(hojaDia);
  if (!srcSheet || srcSheet.getLastRow() < 2) return 0;
  var tz = Session.getScriptTimeZone();
  var data = srcSheet.getRange(2, 1, srcSheet.getLastRow() - 1, 19).getValues();

  // Agrupar filas por baseId
  var grupos = {}, orden = [];
  for (var i = 0; i < data.length; i++) {
    var r = data[i];
    if (!r[1] || String(r[0]) !== tid) continue;
    var baseId = String(r[1]).replace(/-\d{2}$/, '');
    if (!grupos[baseId]) {
      grupos[baseId] = {
        baseId: baseId, fila01: null, productos: [], cantTotal: 0
      };
      orden.push(baseId);
    }
    var g = grupos[baseId];
    g.productos.push(String(r[11] || '').trim());
    g.cantTotal += Number(r[12]) || 0;
    if (String(r[1]).slice(-3) === '-01') g.fila01 = r;
  }

  if (!orden.length) return 0;

  var filas = orden.map(function(bid) {
    var g = grupos[bid];
    var r = g.fila01 || data[0];
    var nuevoSaldoLocal = Number(r[16]) || 0;
    var estadoLocal     = String(r[18] || '');
    var fechaStr        = r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'dd/MM/yyyy') : String(r[2] || '');
    var horaStr         = r[3] instanceof Date ? Utilities.formatDate(r[3], tz, 'HH:mm:ss')  : String(r[3] || '');
    return [
      String(r[0] || ''), g.baseId,
      fechaStr, horaStr,
      String(r[4] || ''), String(r[5] || ''),
      String(r[6] || ''), String(r[7] || ''), String(r[8] || ''),
      String(r[9] || ''), String(r[10] || ''),
      g.productos.join(' | '), g.cantTotal, '',
      Number(r[14]) || 0, Number(r[15]) || 0, nuevoSaldoLocal,
      String(r[17] || ''), estadoLocal
    ];
  });

  // Recalcular Total de la venta como suma de subtotales del Dashboard
  // (porque en el Dashboard r[14] es el total del producto -01 solamente,
  // pero el saldo+abono en col 17/16 sí contemplan la venta completa).
  for (var k = 0; k < orden.length; k++) {
    var bid2 = orden[k];
    var totalGen = 0;
    for (var j = 0; j < data.length; j++) {
      var r2 = data[j];
      if (!r2[1] || String(r2[0]) !== tid) continue;
      if (String(r2[1]).replace(/-\d{2}$/, '') !== bid2) continue;
      totalGen += Number(r2[14]) || 0;
    }
    filas[k][14] = totalGen;
  }

  var startRow = localSheet.getLastRow() + 1;
  localSheet.getRange(startRow, 1, filas.length, 19).setValues(filas);
  for (var f = 0; f < filas.length; f++) {
    var bg = filas[f][18] === 'P' ? '#e6f4ea' : ((startRow + f) % 2 === 0 ? '#f5f7ff' : '#fff');
    localSheet.getRange(startRow + f, 1, 1, 19).setBackground(bg);
  }
  return filas.length;
}

// ─── PRODUCTOS GLOBAL (sin TiendaID) ─────────────────────────
// Cols 0-indexed: [0]ID [1]Nombre [2]Cat [3]Costo [4]Venta [5]StockIni [6]Reingresos [7]Vendido [8]StockDisp

function getStock() {
  try {
    var dashSS = getDashSS_();
    var sheet  = dashSS.getSheetByName('PRODUCTOS');
    if (!sheet || sheet.getLastRow() < 2) return { success: true, products: [] };
    var data = sheet.getRange(2,1,sheet.getLastRow()-1,9).getValues();
    var products = data.filter(function(r){ return r[1]; }).map(function(r) {
      var stock = Math.max(0, (parseInt(r[5])||0) + (parseInt(r[6])||0) - (parseInt(r[7])||0));
      return {
        nombre:    String(r[1]||''),
        categoria: String(r[2]||''),
        precio:    Number(parseFloat(r[4])||0),
        stock:     stock,
        agotado:   stock <= 0
      };
    });
    return { success: true, products: products };
  } catch(e) { return { success: false, error: e.message }; }
}

function getProductosLocal() {
  try {
    var dashSS = getDashSS_();
    var sheet  = dashSS.getSheetByName('PRODUCTOS');
    if (!sheet || sheet.getLastRow() < 2)
      return { success: true, productos: [], tienda: getNombreTienda_() };
    var data = sheet.getRange(2,1,sheet.getLastRow()-1,9).getValues();
    var productos = data.filter(function(r){ return r[1]; }).map(function(r,i) {
      var disp = Math.max(0,(parseInt(r[5])||0)+(parseInt(r[6])||0)-(parseInt(r[7])||0));
      return {
        row: i+2, id: String(r[0]||''), nombre: String(r[1]||''),
        categoria: String(r[2]||''),
        precioCosto: Number(parseFloat(r[3])||0), precioVenta: Number(parseFloat(r[4])||0),
        stockInicial: Number(parseInt(r[5])||0), reingresos: Number(parseInt(r[6])||0),
        vendido: Number(parseInt(r[7])||0), stockDisponible: disp
      };
    });
    return { success: true, productos: productos, tienda: getNombreTienda_() };
  } catch(e) { return { success: false, error: e.message }; }
}

function agregarProductoLocal(data) {
  var lock = LockService.getScriptLock();
  try {
    if (!data || !data.nombre || !String(data.nombre).trim())
      return { success: false, error: 'El nombre es obligatorio.' };
    var nombreLimpio = String(data.nombre).trim();
    if (nombreLimpio.length < 2)  return { success: false, error: 'El nombre debe tener al menos 2 caracteres.' };
    var pV = parseFloat(data.precioVenta);
    if (!isFinite(pV) || pV <= 0) return { success: false, error: 'El precio de venta debe ser mayor a 0.' };
    var pC = parseFloat(data.precioCosto) || 0;
    if (pC < 0)                   return { success: false, error: 'El precio de costo no puede ser negativo.' };
    var si = parseInt(data.stockInicial);
    if (!isFinite(si) || si < 0)  return { success: false, error: 'El stock inicial no puede ser negativo.' };

    lock.waitLock(10000);
    var dashSS = getDashSS_();
    var sheet  = _initProductosSheet_(dashSS);

    if (sheet.getLastRow() > 1) {
      var ex = sheet.getRange(2,2,sheet.getLastRow()-1,1).getValues();
      var nbL = nombreLimpio.toLowerCase();
      for (var i = 0; i < ex.length; i++) {
        if (String(ex[i][0]).toLowerCase() === nbL) {
          lock.releaseLock();
          return { success: false, error: 'Ya existe "'+nombreLimpio+'" en el inventario.' };
        }
      }
    }

    var newRow = sheet.getLastRow() + 1;
    var newId  = 'PROD-' + String(newRow).padStart(4,'0');
    sheet.getRange(newRow,1,1,8).setValues([[
      newId, nombreLimpio, (String(data.categoria)||'').trim(),
      pC, pV, si, 0, 0
    ]]);
    sheet.getRange(newRow,9).setFormula('=F'+newRow+'+G'+newRow+'-H'+newRow);
    sheet.getRange(newRow,1,1,8).setBackground(newRow%2===0?'#eef2ff':'#fff');
    sheet.getRange(newRow,9).setBackground('#e8f5e9').setFontWeight('bold');
    sheet.getRange(newRow,4,1,2).setNumberFormat('"S/ "#,##0.00');
    lock.releaseLock();
    return { success: true, id: newId };
  } catch(e) {
    try { lock.releaseLock(); } catch(_) {}
    return { success: false, error: e.message };
  }
}

function reabastecerProducto(nombreProducto, cantidad) {
  try {
    if (!nombreProducto) return { success: false, error: 'Selecciona un producto.' };
    var cant = parseInt(cantidad);
    if (!isFinite(cant) || cant <= 0) return { success: false, error: 'La cantidad debe ser mayor a 0.' };
    var dashSS = getDashSS_();
    var sheet  = dashSS.getSheetByName('PRODUCTOS');
    if (!sheet) return { success: false, error: 'Hoja PRODUCTOS no encontrada.' };
    var data = sheet.getRange(1,1,sheet.getLastRow(),8).getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] === nombreProducto) {
        sheet.getRange(i+1,7).setValue((parseInt(data[i][6])||0) + cant); // col 7 = Reingresos
        return { success: true };
      }
    }
    return { success: false, error: 'Producto no encontrado.' };
  } catch(e) { return { success: false, error: e.message }; }
}

function actualizarPreciosLocal(nombreProducto, precioCosto, precioVenta) {
  try {
    if (!nombreProducto) return { success: false, error: 'Selecciona un producto.' };
    var cN = (precioCosto !== null && precioCosto !== '') ? parseFloat(precioCosto) : null;
    var vN = (precioVenta !== null && precioVenta !== '') ? parseFloat(precioVenta) : null;
    if (cN !== null && (!isFinite(cN) || cN < 0)) return { success: false, error: 'Precio de costo inválido.' };
    if (vN !== null && (!isFinite(vN) || vN <= 0)) return { success: false, error: 'Precio de venta debe ser mayor a 0.' };
    if (cN === null && vN === null) return { success: false, error: 'Indica al menos un precio para actualizar.' };
    var dashSS = getDashSS_();
    var sheet  = dashSS.getSheetByName('PRODUCTOS');
    if (!sheet) return { success: false, error: 'Hoja PRODUCTOS no encontrada.' };
    var data = sheet.getRange(1,1,sheet.getLastRow(),5).getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] === nombreProducto) {
        if (cN !== null) sheet.getRange(i+1,4).setValue(cN); // col 4 = PrecioCosto
        if (vN !== null) sheet.getRange(i+1,5).setValue(vN); // col 5 = PrecioVenta
        return { success: true };
      }
    }
    return { success: false, error: 'Producto no encontrado.' };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── VENDEDORES ───────────────────────────────────────────────

function getVendedores() {
  try {
    var dashSS = getDashSS_();
    var tid    = getMyTiendaId_();
    var sheet  = dashSS.getSheetByName('VENDEDORES');
    if (!sheet || sheet.getLastRow() < 2) return { success: true, vendedores: [] };
    var data = sheet.getRange(2,1,sheet.getLastRow()-1,5).getValues();
    return { success: true,
      vendedores: data.filter(function(r){ return String(r[0])===tid && r[2] && r[3]!==false; })
                      .map(function(r){ return String(r[2]); }) };
  } catch(e) { return { success: false, error: e.message }; }
}

function getVendedoresCompleto() {
  try {
    var dashSS = getDashSS_();
    var tid    = getMyTiendaId_();
    var sheet  = dashSS.getSheetByName('VENDEDORES');
    if (!sheet || sheet.getLastRow() < 2) return { success: true, vendedores: [] };
    var data = sheet.getRange(2,1,sheet.getLastRow()-1,5).getValues();
    return { success: true,
      vendedores: data.filter(function(r){ return String(r[0])===tid && r[2] && r[3]!==false; })
                      .map(function(r){ return { id: String(r[1]), nombre: String(r[2]), correo: String(r[4]||'') }; }) };
  } catch(e) { return { success: false, error: e.message }; }
}

function agregarVendedorLocal(nombre, correo) {
  try {
    if (!nombre || !nombre.trim()) return { success: false, error: 'Nombre obligatorio.' };
    nombre = nombre.trim();
    if (nombre.length < 2) return { success: false, error: 'Nombre demasiado corto.' };
    correo = String(correo || '').toLowerCase().trim();
    var dashSS = getDashSS_();
    var tid    = getMyTiendaId_();
    var sheet  = _initVendedoresSheet_(dashSS);
    if (sheet.getLastRow() > 1) {
      var data = sheet.getRange(2,1,sheet.getLastRow()-1,5).getValues();
      for (var i = 0; i < data.length; i++) {
        if (String(data[i][0])===tid && String(data[i][2]).toLowerCase()===nombre.toLowerCase() && data[i][3]!==false)
          return { success: false, error: 'Ya existe "'+nombre+'" en esta tienda.' };
        if (correo && String(data[i][0])===tid && String(data[i][4]||'').toLowerCase()===correo && data[i][3]!==false)
          return { success: false, error: 'El correo "'+correo+'" ya está registrado.' };
      }
    }
    var newId = 'V' + String(sheet.getLastRow()).padStart(4,'0');
    sheet.appendRow([tid, newId, nombre, true, correo]);
    return { success: true, id: newId };
  } catch(e) { return { success: false, error: e.message }; }
}

function desactivarVendedorLocal(vendedorId) {
  try {
    var dashSS = getDashSS_();
    var tid    = getMyTiendaId_();
    var sheet  = dashSS.getSheetByName('VENDEDORES');
    if (!sheet || sheet.getLastRow() < 2) return { success: false, error: 'Sin vendedores.' };
    var data = sheet.getRange(2,1,sheet.getLastRow()-1,4).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0])===tid && String(data[i][1])===String(vendedorId)) {
        sheet.getRange(i+2,4).setValue(false);
        sheet.getRange(i+2,1,1,4).setBackground('#f5f5f5').setFontColor('#aaa');
        return { success: true };
      }
    }
    return { success: false, error: 'Vendedor no encontrado.' };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── REGISTRAR VENTA ─────────────────────────────────────────
// Cols diaria (19): [0]TiendaID [1]IDVenta [2]Fecha [3]Hora [4]Vendedor [5]Cliente
//   [6]DNI [7]Tel [8]Dep [9]TipoEntrega [10]InfoAdicional [11]Producto
//   [12]Cant [13]PrecioUnit [14]Total [15]AbonoPagado [16]SaldoPend [17]NroOp [18]Estado

function registrarVenta(ventaData) {
  var lock = LockService.getScriptLock();
  try {
    if (!ventaData) return { success: false, error: 'Datos vacíos.' };
    if (!ventaData.vendedor || !String(ventaData.vendedor).trim())
      return { success: false, error: 'Selecciona un vendedor.' };
    if (!ventaData.cliente || !String(ventaData.cliente).trim())
      return { success: false, error: 'Ingresa el nombre del cliente.' };
    if (!ventaData.productos || !ventaData.productos.length)
      return { success: false, error: 'Agrega al menos un producto.' };

    var tel = String(ventaData.telefono || '').trim();
    if (tel && !/^[\d +\-()]{5,20}$/.test(tel))
      return { success: false, error: 'Teléfono inválido (5-20 caracteres).' };

    lock.waitLock(15000);

    var dashSS    = getDashSS_();
    var tid       = getMyTiendaId_();
    var prodSheet = dashSS.getSheetByName('PRODUCTOS');
    if (!prodSheet) { lock.releaseLock(); return { success: false, error: 'No hay hoja PRODUCTOS en el Dashboard.' }; }

    var prodData = prodSheet.getRange(1,1,prodSheet.getLastRow(),9).getValues();

    // Validar productos y agrupar pedido
    var pedido = {}, errs = [];
    ventaData.productos.forEach(function(item, idx) {
      var n = String(item.nombre||'').trim(), c = parseInt(item.cantidad), p = parseFloat(item.precio);
      if (!n)                 errs.push('Fila '+(idx+1)+': producto vacío.');
      if (!isFinite(c)||c<=0) errs.push('Fila '+(idx+1)+': cantidad inválida.');
      if (!isFinite(p)||p<=0) errs.push('Fila '+(idx+1)+': precio inválido.');
      pedido[n] = (pedido[n]||0) + (c||0);
    });
    if (errs.length) { lock.releaseLock(); return { success: false, error: errs.join('\n') }; }

    // Validar stock global
    var errStock = [];
    for (var nombre in pedido) {
      var disp = -1;
      for (var j = 1; j < prodData.length; j++) {
        if (prodData[j][1] === nombre) {
          disp = Math.max(0,(parseInt(prodData[j][5])||0)+(parseInt(prodData[j][6])||0)-(parseInt(prodData[j][7])||0));
          break;
        }
      }
      if (disp === -1) errStock.push('"'+nombre+'" no existe en el inventario.');
      else if (disp < pedido[nombre]) errStock.push('"'+nombre+'": pides '+pedido[nombre]+' pero hay '+disp+'.');
    }
    if (errStock.length) { lock.releaseLock(); return { success: false, error: errStock.join('\n') }; }

    var totalGeneral = ventaData.productos.reduce(function(s,p){ return s+parseFloat(p.cantidad)*parseFloat(p.precio); }, 0);
    var abonoNum     = parseFloat(ventaData.abono) || 0;
    var descNum      = parseFloat(ventaData.descuento) || 0;
    if (abonoNum < 0)                          { lock.releaseLock(); return { success: false, error: 'El abono no puede ser negativo.' }; }
    if (descNum < 0)                           { lock.releaseLock(); return { success: false, error: 'El descuento no puede ser negativo.' }; }
    if (abonoNum + descNum > totalGeneral+0.001) { lock.releaseLock(); return { success: false, error: 'El abono + descuento supera el total.' }; }

    var hojaNombre = getNombreHojaHoy_();
    var sheet      = _crearHojaDiaria_(dashSS, hojaNombre);
    var tz         = Session.getScriptTimeZone();
    var now        = new Date();
    var fechaStr   = Utilities.formatDate(now, tz, 'dd/MM/yyyy');
    var horaStr    = Utilities.formatDate(now, tz, 'HH:mm:ss');
    var baseId     = Utilities.formatDate(now, tz, 'yyyyMMddHHmmss');

    var lastRow = sheet.getLastRow();
    var dni     = String(ventaData.dni            || '').trim();
    var dep     = String(ventaData.departamento   || '').trim();
    var tipo    = String(ventaData.tipoEntrega    || '').trim();
    var info    = String(ventaData.infoAdicional  || '').trim();

    // La venta se registra con AbonoPagado=0, Saldo=totalGeneral
    // El abono se procesa separadamente en ABONOS (ver abajo)
    var filas = ventaData.productos.map(function(item, idx) {
      var total = parseFloat(item.cantidad) * parseFloat(item.precio);
      return [
        tid,
        baseId + '-' + String(idx+1).padStart(2,'0'),
        fechaStr, horaStr,
        String(ventaData.vendedor).trim(), String(ventaData.cliente).trim(),
        dni, tel, dep, tipo, info,
        String(item.nombre).trim(), parseInt(item.cantidad), parseFloat(item.precio), total,
        0,                          // AbonoPagado — se actualiza abajo si hay abono
        idx === 0 ? totalGeneral : 0, // SaldoPendiente — total de toda la venta, no solo el primer producto
        '',                         // NroOp — va en ABONOS
        ''                          // Estado
      ];
    });

    sheet.getRange(lastRow+1, 1, filas.length, 19).setValues(filas);
    for (var k = 0; k < filas.length; k++) {
      sheet.getRange(lastRow+1+k,1,1,19).setBackground((lastRow+k)%2===0?'#f5f7ff':'#fff');
    }

    // Descontar stock global
    for (var prod in pedido) {
      for (var j2 = 1; j2 < prodData.length; j2++) {
        if (prodData[j2][1] === prod) {
          prodSheet.getRange(j2+1,8).setValue((parseInt(prodData[j2][7])||0) + pedido[prod]);
          break;
        }
      }
    }

    // Registrar abono inicial y/o descuento inicial en ABONOS (si hay)
    var filaRef01 = lastRow + 1; // fila del primer producto en el sheet diario
    var numOpStr  = String(ventaData.numOperacion||'').trim();
    var totalPagado = 0;
    if (abonoNum > 0) {
      _guardarAbono_(dashSS, tid, baseId, hojaNombre, filaRef01,
                     abonoNum, numOpStr, String(ventaData.vendedor).trim(), now, tz);
      totalPagado += abonoNum;
    }
    if (descNum > 0) {
      _guardarAbono_(dashSS, tid, baseId, hojaNombre, filaRef01,
                     descNum, '[DESCUENTO] ' + numOpStr,
                     String(ventaData.vendedor).trim(), now, tz);
      totalPagado += descNum;
    }
    if (totalPagado > 0) {
      // Actualizar caché en la fila -01
      var nuevoSaldo = Math.max(0, totalGeneral - totalPagado);
      sheet.getRange(filaRef01, 16).setValue(totalPagado);    // col 16 = AbonoPagado
      sheet.getRange(filaRef01, 17).setValue(nuevoSaldo);     // col 17 = SaldoPendiente
      if (abonoNum > 0) sheet.getRange(filaRef01, 18).setValue(numOpStr); // NroOp referencia
      if (nuevoSaldo <= 0.001) {
        sheet.getRange(filaRef01, 19).setValue('P');
        sheet.getRange(filaRef01, 1, 1, 19).setBackground('#e6f4ea');
      }
    }

    // Copia local en el archivo del vendedor — UNA fila resumen por venta
    // Si la hoja local fue eliminada o está vacía, se reconstruye con todas
    // las ventas del día desde el Dashboard antes de añadir la nueva.
    var localCopyError = null;
    var localHojaNombre = tid + '_' + hojaNombre;
    var localRowWritten = null;
    var localBackfilled = 0;
    try {
      var localSS         = SpreadsheetApp.getActiveSpreadsheet();
      var localExistia    = !!localSS.getSheetByName(localHojaNombre);
      var localSheet      = _crearHojaDiaria_(localSS, localHojaNombre);
      var localLast       = localSheet.getLastRow();

      // Si la hoja recién se creó (no existía) o quedó vacía (solo encabezado),
      // reconstruimos con todas las ventas del día desde el Dashboard.
      // Esto cubre el caso: usuario eliminó la pestaña local manualmente.
      if (!localExistia || localLast <= 1) {
        localBackfilled = _backfillHojaLocal_(localSheet, dashSS, tid, hojaNombre);
        localLast = localSheet.getLastRow();
        // El backfill ya incluye la venta recién registrada (porque ya está
        // escrita en el Dashboard arriba), así que no añadimos otra fila.
        localRowWritten = localLast;
      } else {
        // Camino normal: añadir SOLO la fila de esta venta
        var nomResumen  = ventaData.productos.map(function(item) { return String(item.nombre).trim(); }).join(' | ');
        var cantTotal   = ventaData.productos.reduce(function(s, item) { return s + (parseInt(item.cantidad) || 0); }, 0);

        var nuevoSaldoLocal = Math.max(0, totalGeneral - totalPagado);
        var estadoLocal     = nuevoSaldoLocal <= 0.001 ? 'P' : '';
        var filaResumen = [
          tid, baseId,
          fechaStr, horaStr,
          String(ventaData.vendedor).trim(), String(ventaData.cliente).trim(),
          dni, tel, dep, tipo, info,
          nomResumen, cantTotal, '',
          totalGeneral, totalPagado, nuevoSaldoLocal, numOpStr, estadoLocal
        ];
        localSheet.getRange(localLast + 1, 1, 1, 19).setValues([filaResumen]);
        var bgColor = estadoLocal === 'P' ? '#e6f4ea' : (localLast % 2 === 0 ? '#f5f7ff' : '#fff');
        localSheet.getRange(localLast + 1, 1, 1, 19).setBackground(bgColor);
        localRowWritten = localLast + 1;
      }
    } catch(localErr) {
      localCopyError = localErr.message;
    }

    lock.releaseLock();
    return { success: true, ids: filas.map(function(f){ return f[1]; }), hoja: hojaNombre,
             version: _VERSION_, localCopyError: localCopyError,
             localHoja: localHojaNombre, localRow: localRowWritten,
             localBackfilled: localBackfilled };
  } catch(e) {
    try { lock.releaseLock(); } catch(_) {}
    return { success: false, error: e.message };
  }
}

/** Escribe una fila en ABONOS sin tocar la fila de venta (lo hace el caller). */
function _guardarAbono_(dashSS, tid, baseId, hojaNombre, filaRef, monto, numOp, vendedor, now, tz) {
  var abonosSheet = _initAbonosSheet_(dashSS);
  abonosSheet.appendRow([
    tid, baseId, hojaNombre, filaRef,
    Utilities.formatDate(now, tz, 'dd/MM/yyyy'),
    Utilities.formatDate(now, tz, 'HH:mm:ss'),
    monto, numOp || '', vendedor || ''
  ]);
}

// ─── BUSCAR VENTAS ───────────────────────────────────────────

function _mapRowVenta_(r, rowNum, tz, hoja) {
  return {
    row:           rowNum,
    hoja:          hoja || '',
    id:            String(r[1]  || ''),
    fecha:         r[2]  instanceof Date ? Utilities.formatDate(r[2],  tz, 'dd/MM/yyyy') : String(r[2]  || ''),
    hora:          r[3]  instanceof Date ? Utilities.formatDate(r[3],  tz, 'HH:mm:ss')  : String(r[3]  || ''),
    vendedor:      String(r[4]  || ''),
    cliente:       String(r[5]  || ''),
    dni:           String(r[6]  || ''),
    telefono:      String(r[7]  || ''),
    departamento:  String(r[8]  || ''),
    tipoEntrega:   String(r[9]  || ''),
    infoAdicional: String(r[10] || ''),
    producto:      String(r[11] || ''),
    cantidad:      Number(r[12] || 0),
    precio:        Number(r[13] || 0),
    total:         Number(r[14] || 0),
    abono:         Number(r[15] || 0),
    saldo:         Number(r[16] || 0),
    numOp:         String(r[17] || ''),
    estado:        String(r[18] || '')
  };
}

function buscarVentas(query, hojaNombre) {
  try {
    var dashSS = getDashSS_();
    var tid    = getMyTiendaId_();
    var nombre = hojaNombre || getNombreHojaHoy_();
    var sheet  = dashSS.getSheetByName(nombre);
    if (!sheet || sheet.getLastRow() < 2) return { success: true, ventas: [], hoja: nombre };
    var tz   = Session.getScriptTimeZone();
    var data = sheet.getRange(2,1,sheet.getLastRow()-1,19).getValues();
    var q    = (query||'').toLowerCase().trim();
    var ventas = [];
    for (var i = 0; i < data.length; i++) {
      var r = data[i];
      if (!r[1] || String(r[0]) !== tid) continue;
      if (q && r.join('|').toLowerCase().indexOf(q) === -1) continue;
      ventas.push(_mapRowVenta_(r, i+2, tz, nombre));
    }
    return { success: true, ventas: ventas, hoja: nombre };
  } catch(e) { return { success: false, error: e.message }; }
}

function buscarEnTodo(query) {
  try {
    if (!query || !query.trim()) return { success: false, error: 'Ingresa un término de búsqueda.' };
    var dashSS = getDashSS_();
    var tid    = getMyTiendaId_();
    var tz     = Session.getScriptTimeZone();
    var q      = query.toLowerCase().trim();
    var hojas  = dashSS.getSheets().map(function(s){ return s.getName(); })
                   .filter(function(n){ return /^\d{2}-[A-Za-z]{3}$/.test(n); });
    var resultados = [];
    for (var h = 0; h < hojas.length; h++) {
      var sheet = dashSS.getSheetByName(hojas[h]);
      if (!sheet || sheet.getLastRow() < 2) continue;
      var data = sheet.getRange(2,1,sheet.getLastRow()-1,19).getValues();
      for (var i = 0; i < data.length; i++) {
        var r = data[i];
        if (!r[1] || String(r[0]) !== tid) continue;
        if (r.join('|').toLowerCase().indexOf(q) === -1) continue;
        var v = _mapRowVenta_(r, i+2, tz, hojas[h]);
        v.hoja = hojas[h];
        resultados.push(v);
      }
    }
    return { success: true, ventas: resultados };
  } catch(e) { return { success: false, error: e.message }; }
}

/** Nueva función: ventas de esta tienda en rango de fechas. */
function getVentasEnRango(desde, hasta) {
  try {
    var dashSS = getDashSS_();
    var tid    = getMyTiendaId_();
    var tz     = Session.getScriptTimeZone();
    var todasHojas = dashSS.getSheets().map(function(s){ return s.getName(); })
                    .filter(function(n){ return /^\d{2}-[A-Za-z]{3}$/.test(n); });
  var hojas = desde ? _hojasPorRango_(desde, hasta) : _ordenarHojasPorFecha_(todasHojas);
    var ventas = [];
    for (var h = 0; h < hojas.length; h++) {
      var sheet = dashSS.getSheetByName(hojas[h]);
      if (!sheet || sheet.getLastRow() < 2) continue;
      var data = sheet.getRange(2,1,sheet.getLastRow()-1,19).getValues();
      for (var i = 0; i < data.length; i++) {
        var r = data[i];
        if (!r[1] || String(r[0]) !== tid) continue;
        var v = _mapRowVenta_(r, i+2, tz, hojas[h]);
        ventas.push(v);
      }
    }
    return { success: true, ventas: ventas, hojas: hojas };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── ACTUALIZAR ESTADO ───────────────────────────────────────

function actualizarEstado(fila, hojaNombre, estado, numOp) {
  try {
    var dashSS = getDashSS_();
    var tid    = getMyTiendaId_();
    var sheet  = dashSS.getSheetByName(hojaNombre);
    if (!sheet) return { success: false, error: 'Hoja no encontrada: ' + hojaNombre };
    var row = sheet.getRange(fila,1,1,19).getValues()[0];
    if (String(row[0]) !== tid) return { success: false, error: 'Acceso denegado.' };

    var estadoActual = String(row[18]||'');
    // Leemos saldo de la celda (col 17) en vez de calcularlo: row[14] solo
    // contiene el total del primer producto, no el total de la venta completa.
    var saldo        = parseFloat(row[16])||0;

    if (estadoActual === 'P') return { success: false, error: 'Esta venta ya está PAGADA.' };
    if (estado === 'P' && saldo > 0.001)
      return { success: false, error: 'Saldo pendiente S/ '+saldo.toFixed(2)+'. Registra el depósito primero.' };

    if (estado) sheet.getRange(fila,19).setValue(estado); // col 19 = Estado
    if (numOp)  sheet.getRange(fila,18).setValue(numOp);  // col 18 = NroOp (referencia)

    var range = sheet.getRange(fila,1,1,19);
    if      (estado === 'P') range.setBackground('#e6f4ea');
    else if (estado === 'N') range.setBackground('#fef9e7');
    else if (estado === 'E') range.setBackground('#dbeafe');
    return { success: true };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── HELPERS DE REPORTE ──────────────────────────────────────

function _nombreReporte_(tipo) {
  var d    = new Date();
  var tz   = Session.getScriptTimeZone();
  var dia  = Utilities.formatDate(d, tz, 'dd');
  var anio = Utilities.formatDate(d, tz, 'yyyy');
  return tipo + '_' + dia + '-' + _MESES[d.getMonth()] + '-' + anio;
}

// ─── REPORTE DE ENVÍO ────────────────────────────────────────
// Recibe grupos ya procesados desde el frontend y genera una hoja
// de consolidación para despacho: un pedido por fila, productos
// en una sola celda "Cant x ProdA + Cant x ProdB".

function generarReporteEnvio(grupos) {
  try {
    if (!grupos || !grupos.length) return { success: false, error: 'Sin datos para generar el reporte.' };
    var ss  = SpreadsheetApp.getActiveSpreadsheet(); // hoja del vendedor, no el Dashboard
    var tz  = Session.getScriptTimeZone();
    var now = new Date();
    var dia    = Utilities.formatDate(now, tz, 'dd');
    var hora   = Utilities.formatDate(now, tz, 'HHmm');
    var anio   = Utilities.formatDate(now, tz, 'yyyy');
    var nombreHoja = 'ENVIO_' + dia + '-' + _MESES[now.getMonth()] + '-' + anio + '_' + hora;

    // Crear o limpiar hoja
    var rSheet = ss.getSheetByName(nombreHoja);
    if (rSheet) ss.deleteSheet(rSheet);
    rSheet = ss.insertSheet(nombreHoja);

    // Encabezado
    var headers = [
      'N°','Fecha','Hora','ID Venta','Vendedor','Cliente','DNI','Teléfono',
      'Tipo Entrega','Departamento','Info Adicional','Detalle Productos',
      'Total','Abonado','Saldo','Estado'
    ];
    rSheet.getRange(1,1,1,headers.length).setValues([headers])
      .setBackground('#0f2c5c').setFontColor('#ffffff').setFontWeight('bold');
    rSheet.setFrozenRows(1);

    var filas = [];
    for (var i = 0; i < grupos.length; i++) {
      var g = grupos[i];
      // Consolidar productos: "2x ProdA + 1x ProdB"
      var detalle = (g.productos || []).map(function(p) {
        return p.cantidad + 'x ' + p.nombre;
      }).join(' + ');
      var estadoTxt = g.estado === 'P' ? 'PAGADO' : g.estado === 'E' ? 'ENVIADO' : (g.estado === 'N' ? 'NOTIFICADO' : 'PENDIENTE');
      filas.push([
        i + 1,
        g.fecha || '',
        g.hora  || '',
        g.baseId || '',
        g.vendedor     || '',
        g.cliente      || '',
        g.dni          || '',
        g.telefono     || '',
        g.tipoEntrega  || '',
        g.departamento || '',
        g.infoAdicional|| '',
        detalle,
        Number(g.totalVenta) || 0,
        Number(g.abono)      || 0,
        Number(g.saldo)      || 0,
        estadoTxt
      ]);
    }

    rSheet.getRange(2, 1, filas.length, headers.length).setValues(filas);

    // Alternar colores de fila
    for (var r = 0; r < filas.length; r++) {
      rSheet.getRange(r+2, 1, 1, headers.length).setBackground(r%2===0 ? '#f5f7ff' : '#ffffff');
    }

    // Autoajustar columnas
    for (var c = 1; c <= headers.length; c++) rSheet.autoResizeColumn(c);

    var ssId = ss.getId();
    var gid  = rSheet.getSheetId();
    return {
      success:    true,
      nombreHoja: nombreHoja,
      filas:      filas.length,
      url:     'https://docs.google.com/spreadsheets/d/' + ssId + '/edit#gid=' + gid,
      xlsxUrl: 'https://docs.google.com/spreadsheets/d/' + ssId + '/export?format=xlsx&gid=' + gid
    };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── REPORTE COBROS PENDIENTES (TIENDA) ──────────────────────
// Genera hoja COBROS_PENDIENTES_DD-Mmm-YYYY en el Dashboard
// filtrando solo ventas con saldo > 0 de esta tienda.

function generarReporteSaldoTienda(desde, hasta) {
  try {
    var dashSS   = getDashSS_();
    var vendorSS = SpreadsheetApp.getActiveSpreadsheet();
    var tid      = getMyTiendaId_();
    var tz     = Session.getScriptTimeZone();
    var hoy    = new Date();

    var hojasFiltro, label;
    if (desde) {
      hojasFiltro = _hojasPorRango_(desde, hasta);
      label = desde + (hasta && hasta !== desde ? ' al ' + hasta : '');
    } else {
      hojasFiltro = dashSS.getSheets()
        .map(function(s){ return s.getName(); })
        .filter(function(n){ return /^\d{2}-[A-Za-z]{3}$/.test(n); });
      label = 'Todas las fechas';
    }

    var filas = [];
    hojasFiltro.forEach(function(diaHoja) {
      var sheet = dashSS.getSheetByName(diaHoja);
      if (!sheet || sheet.getLastRow() < 2) return;
      var data = sheet.getRange(2,1,sheet.getLastRow()-1,19).getValues();
      data.forEach(function(r) {
        if (!r[1] || String(r[0]) !== tid) return;
        if (String(r[1]).slice(-3) !== '-01') return;
        var saldo = parseFloat(r[16]) || 0;
        if (saldo <= 0.001) return;
        if (String(r[18]||'') === 'P') return;

        var fechaD = null;
        try {
          if (r[2] instanceof Date) { fechaD = r[2]; }
          else {
            var pts = String(r[2]).split('/');
            if (pts.length === 3) fechaD = new Date(parseInt(pts[2]), parseInt(pts[1])-1, parseInt(pts[0]));
          }
        } catch(_) {}
        var diasPend = fechaD ? Math.floor((hoy - fechaD) / 86400000) : '';
        var fechaStr = fechaD ? Utilities.formatDate(fechaD, tz, 'dd/MM/yyyy') : String(r[2]||'');

        filas.push([
          diaHoja, fechaStr, diasPend,
          String(r[1]||''), String(r[4]||''), String(r[5]||''),
          String(r[7]||''), String(r[6]||''), String(r[9]||''), String(r[8]||''),
          parseFloat(r[14])||0, parseFloat(r[15])||0, saldo, String(r[18]||'—')
        ]);
      });
    });

    filas.sort(function(a,b){ return (b[2]||0) - (a[2]||0); });

    var nombreHoja = _nombreReporte_('COBROS_PENDIENTES');
    var existente  = vendorSS.getSheetByName(nombreHoja);
    if (existente) vendorSS.deleteSheet(existente);
    var rSheet = vendorSS.insertSheet(nombreHoja);

    var NCOLS = 14;
    rSheet.getRange(1,1,1,NCOLS).merge()
      .setValue('COBROS PENDIENTES — ' + getNombreTienda_() + ' — ' + label)
      .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold').setFontSize(12);
    rSheet.getRange(2,1,1,NCOLS).setValues([[
      'Hoja','Fecha Venta','Días Pend.','ID Venta','Vendedor','Cliente',
      'Teléfono','DNI','Tipo Entrega','Departamento','Total','Abonado','Saldo','Estado'
    ]]).setBackground('#1a4fa0').setFontColor('#fff').setFontWeight('bold');
    rSheet.setFrozenRows(2);

    var totalG = 0, abonadoG = 0, saldoG = 0;
    if (filas.length > 0) {
      rSheet.getRange(3,1,filas.length,NCOLS).setValues(filas);
      rSheet.getRange(3,11,filas.length,3).setNumberFormat('"S/ "#,##0.00');
      for (var i = 0; i < filas.length; i++) {
        rSheet.getRange(i+3,1,1,NCOLS).setBackground(i%2===0?'#fff8f0':'#fff');
        if (typeof filas[i][2] === 'number' && filas[i][2] > 30)
          rSheet.getRange(i+3,3).setFontColor('#dc2626').setFontWeight('bold');
        rSheet.getRange(i+3,13).setFontColor('#dc2626').setFontWeight('bold');
        totalG += filas[i][10]; abonadoG += filas[i][11]; saldoG += filas[i][12];
      }
      var totRow = filas.length + 3;
      rSheet.getRange(totRow,1,1,NCOLS).setValues([[
        '','TOTALES','','','','','','','','', totalG, abonadoG, saldoG, ''
      ]]).setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
      rSheet.getRange(totRow,11,1,3).setNumberFormat('"S/ "#,##0.00');
    } else {
      rSheet.getRange(3,1).setValue('Sin cobros pendientes en el período seleccionado.');
    }
    [70,90,75,170,110,140,100,90,100,130,90,90,90,60]
      .forEach(function(w,i){ rSheet.setColumnWidth(i+1,w); });

    var ssId = vendorSS.getId();
    var gid  = rSheet.getSheetId();
    return {
      success: true, label: label, filas: filas.length, saldoTotal: saldoG,
      nombreHoja: nombreHoja,
      url:     'https://docs.google.com/spreadsheets/d/' + ssId + '/edit#gid=' + gid,
      xlsxUrl: 'https://docs.google.com/spreadsheets/d/' + ssId + '/export?format=xlsx&gid=' + gid
    };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── ABONOS ──────────────────────────────────────────────────

function registrarAbono(fila, hojaNombre, montoAbono, numOp, vendedor) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var dashSS = getDashSS_();
    var tid    = getMyTiendaId_();
    var sheet  = dashSS.getSheetByName(hojaNombre);
    if (!sheet) { lock.releaseLock(); return { success: false, error: 'Hoja no encontrada.' }; }

    var tz       = Session.getScriptTimeZone();
    var now      = new Date();
    var row      = sheet.getRange(fila,1,1,19).getValues()[0];
    if (String(row[0]) !== tid) { lock.releaseLock(); return { success: false, error: 'Acceso denegado.' }; }

    var baseId     = String(row[1]).replace(/-\d{2}$/,'');
    var abonoAct   = parseFloat(row[15])||0;
    // El saldo lo leemos directo de la celda (col 17) porque row[14] solo
    // contiene el total del primer producto, no el total de la venta completa.
    var saldoAct   = parseFloat(row[16])||0;
    var montoNum   = parseFloat(montoAbono)||0;

    if (montoNum <= 0)             { lock.releaseLock(); return { success: false, error: 'El monto debe ser mayor a 0.' }; }
    if (saldoAct <= 0.001)         { lock.releaseLock(); return { success: false, error: 'Esta venta ya está pagada.' }; }
    if (montoNum > saldoAct+0.001) {
      lock.releaseLock();
      return { success: false, error: 'El pago (S/ '+montoNum.toFixed(2)+') supera el saldo (S/ '+saldoAct.toFixed(2)+').' };
    }

    var nuevoAbono = abonoAct + montoNum;
    var nuevoSaldo = Math.max(0, saldoAct - montoNum);

    // Actualizar caché en daily sheet
    sheet.getRange(fila,16).setValue(nuevoAbono);
    sheet.getRange(fila,17).setValue(nuevoSaldo);
    if (nuevoSaldo <= 0.001) {
      sheet.getRange(fila,19).setValue('P');
      sheet.getRange(fila,1,1,19).setBackground('#e6f4ea');
    }

    _guardarAbono_(dashSS, tid, baseId, hojaNombre, fila,
                   montoNum, numOp||'', vendedor||'', now, tz);

    lock.releaseLock();
    return { success: true, nuevoAbono: nuevoAbono, nuevoSaldo: nuevoSaldo,
             estadoAuto: nuevoSaldo <= 0.001 ? 'P' : '' };
  } catch(e) {
    try { lock.releaseLock(); } catch(_) {}
    return { success: false, error: e.message };
  }
}

function getAbonosPorVenta(baseId) {
  try {
    var dashSS = getDashSS_();
    var tid    = getMyTiendaId_();
    var sheet  = dashSS.getSheetByName('ABONOS');
    if (!sheet || sheet.getLastRow() < 2) return { success: true, abonos: [] };
    var tz   = Session.getScriptTimeZone();
    var data = sheet.getRange(2,1,sheet.getLastRow()-1,9).getValues();
    var abonos = data
      .filter(function(r){ return String(r[0])===tid && String(r[1])===String(baseId); })
      .map(function(r,i) {
        return {
          num:      i+1,
          fecha:    r[4] instanceof Date ? Utilities.formatDate(r[4],tz,'dd/MM/yyyy') : String(r[4]||''),
          hora:     r[5] instanceof Date ? Utilities.formatDate(r[5],tz,'HH:mm:ss')  : String(r[5]||''),
          monto:    Number(r[6]||0),
          numOp:    String(r[7]||''),
          vendedor: String(r[8]||'')
        };
      });
    return { success: true, abonos: abonos };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── HOJAS DISPONIBLES ───────────────────────────────────────

function getHojasDisponibles() {
  try {
    var dashSS = getDashSS_();
    var hojas  = dashSS.getSheets().map(function(s){ return s.getName(); })
                   .filter(function(n){ return /^\d{2}-[A-Za-z]{3}$/.test(n); });
    return _ordenarHojasPorFecha_(hojas);
  } catch(e) { return []; }
}

function getHojaHoy()      { return getNombreHojaHoy_(); }
function getTiendaNombre() { return getNombreTienda_(); }
function getVersion()      { return _VERSION_; }

function diagnostico() {
  try {
    var activeSS = SpreadsheetApp.getActiveSpreadsheet();
    var dashSS   = getDashSS_();
    var activeId = activeSS.getId();
    var dashId   = dashSS.getId();
    var tabs     = activeSS.getSheets().map(function(s) {
      return { nombre: s.getName(), filas: s.getLastRow() };
    });
    return {
      version: _VERSION_,
      activeSpreadsheetId: activeId,
      activeSpreadsheetName: activeSS.getName(),
      dashboardId: dashId,
      dashboardName: dashSS.getName(),
      sonElMismo: activeId === dashId,
      tiendaId: getMyTiendaId_(),
      hojaHoy: getNombreHojaHoy_(),
      hojaLocalEsperada: getMyTiendaId_() + '_' + getNombreHojaHoy_(),
      tabsEnArchivoActivo: tabs
    };
  } catch(e) {
    return { error: e.message };
  }
}

// ─── OTRAS TIENDAS (inventario global, misma hoja PRODUCTOS) ─

function getOtrasTiendasInventario() {
  try {
    var dashSS = getDashSS_();
    var tid    = getMyTiendaId_();
    var t      = dashSS.getSheetByName('TIENDAS');
    if (!t || t.getLastRow() < 2) return { success: true, tiendas: [], miSheetId: tid };
    var tiendas = t.getRange(2,1,t.getLastRow()-1,4).getValues()
      .filter(function(r){ return r[0] && r[1]; })
      .map(function(r){
        return { id:String(r[0]), nombre:String(r[1]), sheetId:String(r[0]),
                 url:String(r[3]||''), esEsta:String(r[0])===tid };
      });
    return { success: true, tiendas: tiendas, miSheetId: tid };
  } catch(e) { return { success: false, error: e.message }; }
}

/** Con inventario global, todos ven el mismo catálogo — no hay "inventario de otra tienda". */
function getInventarioDeTienda(sheetId) {
  return getProductosLocal();
}

function buscarProductoEnTodasLasTiendas(query) {
  try {
    var q = (query||'').toLowerCase().trim();
    if (!q) return { success: false, error: 'Ingresa el nombre del producto a buscar.' };
    var inv = getProductosLocal();
    if (!inv.success) return inv;
    var matches = inv.productos.filter(function(p){
      return p.nombre.toLowerCase().indexOf(q) !== -1 || p.categoria.toLowerCase().indexOf(q) !== -1;
    });
    return { success: true, query: query, productos: matches };
  } catch(e) { return { success: false, error: e.message }; }
}
