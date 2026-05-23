// ============================================================
// INVENTARIO_Code_v3.gs  —  Peru ImportStore DASHBOARD
//
// ARQUITECTURA CENTRALIZADA v3:
//   • PRODUCTOS: hoja GLOBAL (sin TiendaID) — inventario único
//     compartido por todas las tiendas.
//   • Ventas (DD-Mmm), VENDEDORES y ABONOS filtran por TiendaID.
//   • getDashboard360() lee SOLO localmente — sin openById.
//   • Nueva función: generarReporteVendedores(params)
//
// ESQUEMA DD-Mmm (19 cols):
//   TiendaID|IDVenta|Fecha|Hora|Vendedor|Cliente|DNI|Telefono|
//   Departamento|TipoEntrega|InfoAdicional|Producto|Cantidad|
//   PrecioUnit|Total|AbonoPagado|SaldoPendiente|NroOp|Estado
//
// ESQUEMA PRODUCTOS (9 cols, GLOBAL):
//   ID|Nombre|Categoria|PrecioCosto|PrecioVenta|
//   StockInicial|Reingresos|Vendido|StockDisponible
// ============================================================

function doGet(e) {
  return HtmlService.createTemplateFromFile('Admin')
    .evaluate()
    .setTitle('Peru ImportStore — Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ─── HELPERS ─────────────────────────────────────────────────

var _MESES = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];

function getNombreHojaHoy_() {
  var d = new Date();
  return String(d.getDate()).padStart(2,'0') + '-' + _MESES[d.getMonth()];
}
function _parseFechaHoja_(str) {
  if (!str) return null;
  var p = String(str).split('-');
  if (p.length !== 2) return null;
  var dia = parseInt(p[0],10), mes = _MESES.indexOf(p[1]);
  if (mes === -1 || !isFinite(dia)) return null;
  return new Date(new Date().getFullYear(), mes, dia);
}
function _ordenarHojasDesc_(arr) {
  return arr.slice().sort(function(a,b){
    var da = _parseFechaHoja_(a), db = _parseFechaHoja_(b);
    if (!da||!db) return 0; return db-da;
  });
}
function _hojasPorRango_(desde, hasta) {
  var hojas = [], dD = _parseFechaHoja_(desde);
  var dH = hasta ? _parseFechaHoja_(hasta) : dD;
  if (!dD) return [getNombreHojaHoy_()];
  if (!dH || dH < dD) dH = dD;
  var cur = new Date(dD);
  while (cur <= dH) {
    hojas.push(String(cur.getDate()).padStart(2,'0')+'-'+_MESES[cur.getMonth()]);
    cur.setDate(cur.getDate()+1);
  }
  return hojas;
}

// ─── CONFIG APP VENDEDORES ────────────────────────────────────
// La URL se guarda en la hoja CONFIG del Dashboard (celda B1).

function _getConfigSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s  = ss.getSheetByName('CONFIG');
  if (!s) {
    s = ss.insertSheet('CONFIG');
    s.getRange(1,1,1,2).setValues([['VENDOR_APP_URL', '']])
      .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
    s.setColumnWidth(1, 160); s.setColumnWidth(2, 500);
  }
  return s;
}

function getVendorAppUrl() {
  try {
    var s = _getConfigSheet_();
    return String(s.getRange(1,2).getValue() || '');
  } catch(e) { return ''; }
}

function setVendorAppUrl(url) {
  try {
    url = String(url || '').trim();
    var s = _getConfigSheet_();
    s.getRange(1,2).setValue(url);
    return { success: true };
  } catch(e) { return { success: false, error: e.message }; }
}

function getDashboardId() {
  return SpreadsheetApp.getActiveSpreadsheet().getId();
}

function setVendorAppUrlDeTienda(tiendaId, url) {
  try {
    url = String(url || '').trim();
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('TIENDAS');
    if (!sheet || sheet.getLastRow() < 2) return { success: false, error: 'Hoja TIENDAS no encontrada.' };
    var data = sheet.getRange(2,1,sheet.getLastRow()-1,1).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]) === String(tiendaId)) {
        sheet.getRange(i+2, 4).setValue(url);
        return { success: true };
      }
    }
    return { success: false, error: 'Tienda no encontrada.' };
  } catch(e) { return { success: false, error: e.message }; }
}

function getVendorAppUrlDeTienda(tiendaId) {
  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('TIENDAS');
    if (!sheet || sheet.getLastRow() < 2) return '';
    var data  = sheet.getRange(2,1,sheet.getLastRow()-1,4).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]) === String(tiendaId)) return String(data[i][3]||'');
    }
    return '';
  } catch(e) { return ''; }
}

// ─── TIENDAS ─────────────────────────────────────────────────

function getTodasTiendas() {
  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('TIENDAS');
    if (!sheet || sheet.getLastRow() < 2) return { success: true, tiendas: [] };
    var tiendas = sheet.getRange(2,1,sheet.getLastRow()-1,5).getValues()
      .filter(function(r){ return r[0] && r[1]; })
      .map(function(r){
        return {
          id:           String(r[0]),
          nombre:       String(r[1]),
          sheetId:      String(r[0]),   // sheetId === TiendaID (compatibilidad)
          ventasSheetId: String(r[2]||''),
          vendorUrl:    String(r[3]||''),
          fecha: r[4] instanceof Date
            ? Utilities.formatDate(r[4], Session.getScriptTimeZone(), 'dd/MM/yyyy')
            : String(r[4]||'')
        };
      });
    return { success: true, tiendas: tiendas };
  } catch(e) { return { success: false, error: e.message }; }
}

function registrarTienda(nombreTienda) {
  try {
    if (!nombreTienda || !String(nombreTienda).trim()) return { success: false, error: 'Nombre obligatorio.' };
    nombreTienda = String(nombreTienda).trim();
    if (nombreTienda.length < 2) return { success: false, error: 'Nombre muy corto.' };

    var adminSS = SpreadsheetApp.getActiveSpreadsheet();
    var tz      = Session.getScriptTimeZone();
    var tSheet  = adminSS.getSheetByName('TIENDAS');
    if (!tSheet) {
      tSheet = adminSS.insertSheet('TIENDAS');
      tSheet.getRange(1,1,1,5).setValues([['TiendaID','Nombre Tienda','VentasSheetID','VendorAppURL','Fecha']])
        .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
      tSheet.setFrozenRows(1);
      [100,200,220,320,100].forEach(function(w,i){ tSheet.setColumnWidth(i+1,w); });
    } else if (tSheet.getLastColumn() < 5) {
      tSheet.getRange(1,1,1,5).setValues([['TiendaID','Nombre Tienda','VentasSheetID','VendorAppURL','Fecha']])
        .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
      [100,200,220,320,100].forEach(function(w,i){ tSheet.setColumnWidth(i+1,w); });
    }

    if (tSheet.getLastRow() > 1) {
      var data = tSheet.getRange(2,1,tSheet.getLastRow()-1,2).getValues();
      for (var i = 0; i < data.length; i++) {
        if (String(data[i][1]).toLowerCase() === nombreTienda.toLowerCase())
          return { success: false, error: 'Ya existe una tienda llamada "'+nombreTienda+'".' };
      }
    }

    var newId    = 'T' + String(tSheet.getLastRow()).padStart(3,'0');
    var ventasSS = SpreadsheetApp.create('VENTAS_' + nombreTienda);
    var ventasId = ventasSS.getId();
    var ventasUrl = ventasSS.getUrl();
    ventasSS.getActiveSheet().setName('Inicio');

    tSheet.appendRow([newId, nombreTienda, ventasId, '', Utilities.formatDate(new Date(),tz,'dd/MM/yyyy')]);
    var nr = tSheet.getLastRow();
    tSheet.getRange(nr,1,1,5).setBackground(nr%2===0?'#eef2ff':'#fff');
    return { success: true, id: newId, nombre: nombreTienda, ventasSheetId: ventasId, ventasUrl: ventasUrl };
  } catch(e) { return { success: false, error: 'Error: ' + e.message }; }
}

// ─── DASHBOARD 360° (lee localmente, sin openById) ────────────
// Cols DD-Mmm (0-indexed):
//   [0]TiendaID [1]IDVenta [2]Fecha [3]Hora [4]Vendedor [5]Cliente [6]DNI
//   [7]Tel [8]Dep [9]TipoEntrega [10]InfoAdicional [11]Producto [12]Cant
//   [13]PrecioUnit [14]Total [15]AbonoPagado [16]SaldoPend [17]NroOp [18]Estado

function getDashboard360(params) {
  try {
    var tiendas = getTodasTiendas();
    if (!tiendas.success) return tiendas;
    if (!tiendas.tiendas.length)
      return { success: true, tiendas: [], noTiendas: true,
               global: { totalVentas: 0, saldoPendiente: 0, totalRegistros: 0 }, label: 'Sin tiendas' };

    var hojasFiltro = [], label = '';
    if (params && typeof params === 'object' && params.desde) {
      hojasFiltro = _hojasPorRango_(params.desde, params.hasta);
      label = params.desde + (params.hasta && params.hasta !== params.desde ? ' al '+params.hasta : '');
    } else if (params && typeof params === 'string') {
      hojasFiltro = [params]; label = params;
    } else {
      var hoy = getNombreHojaHoy_(); hojasFiltro = [hoy]; label = 'Hoy ('+hoy+')';
    }

    var dashSS = SpreadsheetApp.getActiveSpreadsheet();
    var map = {};
    tiendas.tiendas.forEach(function(t) {
      map[t.sheetId] = { tienda: t.nombre, sheetId: t.sheetId, url: t.url,
                         totalVentas:0, saldoPendiente:0, pagadas:0, notif:0,
                         vendMap:{}, prodMap:{}, totalReg:0, stockAlertas:0 };
    });

    hojasFiltro.forEach(function(diaHoja) {
      var sheet = dashSS.getSheetByName(diaHoja);
      if (!sheet || sheet.getLastRow() < 2) return;
      var data = sheet.getRange(2,1,sheet.getLastRow()-1,19).getValues();
      data.forEach(function(r) {
        if (!r[1]) return;
        var tid = String(r[0]), acc = map[tid];
        if (!acc) return;
        var total  = parseFloat(r[14])||0;
        var saldo  = parseFloat(r[16])||0;
        var estado = String(r[18]||'');
        var vend   = String(r[4]||'Sin asignar');
        var prod   = String(r[11]||'');
        acc.totalReg++; acc.totalVentas += total; acc.saldoPendiente += saldo;
        if (estado==='P') acc.pagadas++;
        if (estado==='N') acc.notif++;
        if (!acc.vendMap[vend]) acc.vendMap[vend] = { vendedor:vend, registros:0, total:0 };
        acc.vendMap[vend].registros++; acc.vendMap[vend].total += total;
        if (prod) {
          if (!acc.prodMap[prod]) acc.prodMap[prod] = { nombre:prod, cantidad:0, total:0 };
          acc.prodMap[prod].cantidad += Number(r[12]||0); acc.prodMap[prod].total += total;
        }
      });
    });

    // Stock bajo — PRODUCTOS global (no hay TiendaID)
    var prodSheet = dashSS.getSheetByName('PRODUCTOS');
    var stockAlertasGlobal = 0;
    if (prodSheet && prodSheet.getLastRow() > 1) {
      var pData = prodSheet.getRange(2,1,prodSheet.getLastRow()-1,9).getValues();
      pData.forEach(function(r) {
        if (!r[1]) return;
        var disp = (parseInt(r[5])||0)+(parseInt(r[6])||0)-(parseInt(r[7])||0);
        if (disp <= 5) stockAlertasGlobal++;
      });
      // Distribuir stockAlertas a todas las tiendas (inventario global, alerta global)
      tiendas.tiendas.forEach(function(t) { map[t.sheetId].stockAlertas = stockAlertasGlobal; });
    }

    var resultados = tiendas.tiendas.map(function(t) {
      var acc = map[t.sheetId];
      return {
        tienda: t.nombre, sheetId: t.sheetId, url: t.url,
        totalRegistros: acc.totalReg, totalVentas: acc.totalVentas,
        saldoPendiente: acc.saldoPendiente, ventasPagadas: acc.pagadas,
        ventasNotif: acc.notif, stockAlertas: acc.stockAlertas,
        vendedores: Object.keys(acc.vendMap).map(function(k){ return acc.vendMap[k]; })
                      .sort(function(a,b){ return b.total-a.total; }),
        topProductos: Object.keys(acc.prodMap).map(function(k){ return acc.prodMap[k]; })
                        .sort(function(a,b){ return b.cantidad-a.cantidad; }).slice(0,5)
      };
    });

    return {
      success: true, tiendas: resultados, label: label,
      global: {
        totalVentas:    resultados.reduce(function(s,t){ return s+(t.totalVentas||0); }, 0),
        saldoPendiente: resultados.reduce(function(s,t){ return s+(t.saldoPendiente||0); }, 0),
        totalRegistros: resultados.reduce(function(s,t){ return s+(t.totalRegistros||0); }, 0)
      }
    };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── VENTAS DE UNA TIENDA ─────────────────────────────────────

function _mapRowVenta_(r, rowNum, tz, hoja) {
  return {
    row: rowNum, hoja: hoja||'',
    id:           String(r[1]||''),
    fecha:        r[2] instanceof Date ? Utilities.formatDate(r[2],tz,'dd/MM/yyyy') : String(r[2]||''),
    hora:         r[3] instanceof Date ? Utilities.formatDate(r[3],tz,'HH:mm:ss')  : String(r[3]||''),
    vendedor:     String(r[4]||''),
    cliente:      String(r[5]||''),
    dni:          String(r[6]||''),
    telefono:     String(r[7]||''),
    departamento: String(r[8]||''),
    tipoEntrega:  String(r[9]||''),
    infoAdicional:String(r[10]||''),
    producto:     String(r[11]||''),
    cantidad:     Number(r[12]||0),
    precio:       Number(r[13]||0),
    total:        Number(r[14]||0),
    abono:        Number(r[15]||0),
    saldo:        Number(r[16]||0),
    numOp:        String(r[17]||''),
    estado:       String(r[18]||'')
  };
}

function getVentasDeStore(sheetId, fecha) {
  try {
    if (!sheetId) return { success: false, error: 'Falta el sheetId.' };
    var dashSS = SpreadsheetApp.getActiveSpreadsheet();
    var hoja   = fecha || getNombreHojaHoy_();
    var sheet  = dashSS.getSheetByName(hoja);
    if (!sheet || sheet.getLastRow() < 2) return { success: true, ventas: [], hoja: hoja };
    var tz   = Session.getScriptTimeZone();
    var data = sheet.getRange(2,1,sheet.getLastRow()-1,19).getValues();
    var ventas = [];
    for (var i = 0; i < data.length; i++) {
      var r = data[i];
      if (!r[1] || String(r[0]) !== sheetId) continue;
      ventas.push(_mapRowVenta_(r, i+2, tz, hoja));
    }
    return { success: true, ventas: ventas, hoja: hoja };
  } catch(e) { return { success: false, error: e.message }; }
}

function getVentasDeStoreEnRango(sheetId, desde, hasta) {
  try {
    if (!sheetId) return { success: false, error: 'Falta el sheetId.' };
    var hojas = desde ? _hojasPorRango_(desde, hasta) : [getNombreHojaHoy_()];
    var todas = [];
    var label = hojas.length === 1 ? hojas[0] : (hojas[0]+' al '+hojas[hojas.length-1]);
    hojas.forEach(function(h) {
      var r = getVentasDeStore(sheetId, h);
      if (r.success && r.ventas && r.ventas.length)
        r.ventas.forEach(function(v){ v._hoja = h; todas.push(v); });
    });
    return { success: true, ventas: todas, hoja: label };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── PRODUCTOS GLOBAL ─────────────────────────────────────────
// getProductosDeStore ignora sheetId — devuelve catálogo global

function getProductosDeStore(sheetId) {
  try {
    var dashSS = SpreadsheetApp.getActiveSpreadsheet();
    var sheet  = dashSS.getSheetByName('PRODUCTOS');
    if (!sheet || sheet.getLastRow() < 2) return { success: true, productos: [] };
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
    return { success: true, productos: productos };
  } catch(e) { return { success: false, error: e.message }; }
}

function agregarProductoAStore(sheetId, data) {
  // sheetId ignorado — inventario global
  var lock = LockService.getScriptLock();
  try {
    if (!data || !data.nombre || !String(data.nombre).trim()) return { success: false, error: 'Nombre obligatorio.' };
    var nombreLimpio = String(data.nombre).trim();
    if (nombreLimpio.length < 2) return { success: false, error: 'Nombre mínimo 2 caracteres.' };
    var pV = parseFloat(data.precioVenta);
    if (!isFinite(pV)||pV<=0)    return { success: false, error: 'Precio de venta debe ser mayor a 0.' };
    var pC = parseFloat(data.precioCosto)||0;
    if (pC < 0)                  return { success: false, error: 'Precio de costo no puede ser negativo.' };
    var si = parseInt(data.stockInicial);
    if (!isFinite(si)||si<0)     return { success: false, error: 'Stock inicial no puede ser negativo.' };

    lock.waitLock(10000);
    var dashSS = SpreadsheetApp.getActiveSpreadsheet();
    var sheet  = dashSS.getSheetByName('PRODUCTOS');
    if (!sheet) {
      sheet = dashSS.insertSheet('PRODUCTOS');
      sheet.getRange(1,1,1,9).setValues([['ID','Nombre','Categoria','Precio Costo','Precio Venta',
        'Stock Inicial','Reingresos','Vendido','Stock Disponible']])
        .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
      sheet.setFrozenRows(1);
      [110,220,130,110,110,100,100,80,120].forEach(function(w,i){ sheet.setColumnWidth(i+1,w); });
    }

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

function reabastecerEnStore(sheetId, nombreProducto, cantidad) {
  // sheetId ignorado — inventario global
  try {
    if (!nombreProducto) return { success: false, error: 'Selecciona un producto.' };
    var cant = parseInt(cantidad);
    if (!isFinite(cant)||cant<=0) return { success: false, error: 'Cantidad debe ser mayor a 0.' };
    var dashSS = SpreadsheetApp.getActiveSpreadsheet();
    var sheet  = dashSS.getSheetByName('PRODUCTOS');
    if (!sheet) return { success: false, error: 'Hoja PRODUCTOS no encontrada.' };
    var data = sheet.getRange(1,1,sheet.getLastRow(),8).getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] === nombreProducto) {
        sheet.getRange(i+1,7).setValue((parseInt(data[i][6])||0) + cant);
        return { success: true };
      }
    }
    return { success: false, error: 'Producto no encontrado.' };
  } catch(e) { return { success: false, error: e.message }; }
}

function actualizarPreciosEnStore(sheetId, nombreProducto, precioCosto, precioVenta) {
  // sheetId ignorado — inventario global
  try {
    if (!nombreProducto) return { success: false, error: 'Selecciona un producto.' };
    var cN = (precioCosto!==null&&precioCosto!=='') ? parseFloat(precioCosto) : null;
    var vN = (precioVenta!==null&&precioVenta!=='') ? parseFloat(precioVenta) : null;
    if (cN!==null&&(!isFinite(cN)||cN<0)) return { success: false, error: 'Precio de costo inválido.' };
    if (vN!==null&&(!isFinite(vN)||vN<=0)) return { success: false, error: 'Precio de venta debe ser mayor a 0.' };
    if (cN===null&&vN===null) return { success: false, error: 'Indica al menos un precio.' };
    var dashSS = SpreadsheetApp.getActiveSpreadsheet();
    var sheet  = dashSS.getSheetByName('PRODUCTOS');
    if (!sheet) return { success: false, error: 'Hoja PRODUCTOS no encontrada.' };
    var data = sheet.getRange(1,1,sheet.getLastRow(),5).getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] === nombreProducto) {
        if (cN!==null) sheet.getRange(i+1,4).setValue(cN);
        if (vN!==null) sheet.getRange(i+1,5).setValue(vN);
        return { success: true };
      }
    }
    return { success: false, error: 'Producto no encontrado.' };
  } catch(e) { return { success: false, error: e.message }; }
}

// Aliases
function agregarProductoATienda(sheetId, data)                    { return agregarProductoAStore(sheetId, data); }
function reabastecerEnTienda(sheetId, nombre, cant)               { return reabastecerEnStore(sheetId, nombre, cant); }
function actualizarPreciosEnTienda(sheetId, nombre, costo, venta) { return actualizarPreciosEnStore(sheetId, nombre, costo, venta); }
function getProductosDeTienda(sheetId)                            { return getProductosDeStore(sheetId); }

// ─── VENDEDORES POR TIENDA ────────────────────────────────────

function getVendedoresDeTienda(sheetId) {
  try {
    if (!sheetId) return { success: false, error: 'Falta el sheetId.' };
    var dashSS = SpreadsheetApp.getActiveSpreadsheet();
    var sheet  = dashSS.getSheetByName('VENDEDORES');
    if (!sheet || sheet.getLastRow() < 2) return { success: true, vendedores: [] };
    var data = sheet.getRange(2,1,sheet.getLastRow()-1,5).getValues();
    return { success: true,
      vendedores: data.filter(function(r){ return String(r[0])===sheetId && r[2] && r[3]!==false; })
                      .map(function(r){ return { id: String(r[1]), nombre: String(r[2]), correo: String(r[4]||'') }; }) };
  } catch(e) { return { success: false, error: e.message }; }
}

function agregarVendedorAStore(sheetId, nombre, correo) {
  try {
    if (!sheetId)                  return { success: false, error: 'Falta el sheetId.' };
    if (!nombre||!nombre.trim())   return { success: false, error: 'Nombre obligatorio.' };
    nombre = nombre.trim();
    if (nombre.length < 2)         return { success: false, error: 'Nombre demasiado corto.' };
    correo = String(correo || '').toLowerCase().trim();
    var dashSS = SpreadsheetApp.getActiveSpreadsheet();
    var sheet  = dashSS.getSheetByName('VENDEDORES');
    if (!sheet) {
      sheet = dashSS.insertSheet('VENDEDORES');
      sheet.getRange(1,1,1,5).setValues([['TiendaID','ID','Nombre','Activo','Correo']])
        .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
      sheet.setFrozenRows(1);
      [130,80,200,60,220].forEach(function(w,i){ sheet.setColumnWidth(i+1,w); });
    }
    if (sheet.getLastRow() > 1) {
      var data = sheet.getRange(2,1,sheet.getLastRow()-1,5).getValues();
      for (var i = 0; i < data.length; i++) {
        if (String(data[i][0])===sheetId && String(data[i][2]).toLowerCase()===nombre.toLowerCase() && data[i][3]!==false)
          return { success: false, error: 'Ya existe "'+nombre+'" en esta tienda.' };
        if (correo && String(data[i][0])===sheetId && String(data[i][4]||'').toLowerCase()===correo && data[i][3]!==false)
          return { success: false, error: 'El correo "'+correo+'" ya está registrado.' };
      }
    }
    var newId = 'V' + String(sheet.getLastRow()).padStart(4,'0');
    sheet.appendRow([sheetId, newId, nombre, true, correo]);
    var nr = sheet.getLastRow();
    sheet.getRange(nr,1,1,5).setBackground(nr%2===0?'#eef2ff':'#fff');
    return { success: true, id: newId };
  } catch(e) { return { success: false, error: e.message }; }
}

function desactivarVendedorEnStore(sheetId, vendedorId) {
  try {
    if (!sheetId) return { success: false, error: 'Falta el sheetId.' };
    var dashSS = SpreadsheetApp.getActiveSpreadsheet();
    var sheet  = dashSS.getSheetByName('VENDEDORES');
    if (!sheet || sheet.getLastRow() < 2) return { success: false, error: 'Sin vendedores.' };
    var data = sheet.getRange(2,1,sheet.getLastRow()-1,4).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0])===sheetId && String(data[i][1])===String(vendedorId)) {
        sheet.getRange(i+2,4).setValue(false);
        sheet.getRange(i+2,1,1,4).setBackground('#f5f5f5').setFontColor('#aaa');
        return { success: true };
      }
    }
    return { success: false, error: 'Vendedor no encontrado.' };
  } catch(e) { return { success: false, error: e.message }; }
}

function getVendedoresPorTienda(sheetId) { return getVendedoresDeTienda(sheetId); }
function agregarVendedor(sheetId,_n,nombre) { return agregarVendedorAStore(sheetId,nombre); }
function desactivarVendedor(sheetId,id)     { return desactivarVendedorEnStore(sheetId,id); }

// ─── HOJAS DISPONIBLES ───────────────────────────────────────

function getHojasDeStore(sheetId) {
  try {
    var hojas = SpreadsheetApp.getActiveSpreadsheet().getSheets()
      .map(function(s){ return s.getName(); })
      .filter(function(n){ return /^\d{2}-[A-Za-z]{3}$/.test(n); });
    return { success: true, hojas: _ordenarHojasDesc_(hojas) };
  } catch(e) { return { success: false, hojas: [], error: e.message }; }
}

function getHojasDeTodasLasTiendas() {
  try {
    var hojas = SpreadsheetApp.getActiveSpreadsheet().getSheets()
      .map(function(s){ return s.getName(); })
      .filter(function(n){ return /^\d{2}-[A-Za-z]{3}$/.test(n); });
    return { success: true, hojas: _ordenarHojasDesc_(hojas) };
  } catch(e) { return { success: false, hojas: [], error: e.message }; }
}

// ─── HELPERS DE REPORTE ──────────────────────────────────────

function _nombreReporte_(tipo) {
  var d   = new Date();
  var tz  = Session.getScriptTimeZone();
  var dia = Utilities.formatDate(d, tz, 'dd');
  var anio = Utilities.formatDate(d, tz, 'yyyy');
  return tipo + '_' + dia + '-' + _MESES[d.getMonth()] + '-' + anio;
}

function _urlsReporte_(ss, sheet) {
  var id  = ss.getId();
  var gid = sheet.getSheetId();
  return {
    url:     'https://docs.google.com/spreadsheets/d/' + id + '/edit#gid=' + gid,
    xlsxUrl: 'https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx&gid=' + gid
  };
}

// ─── REPORTE COBROS PENDIENTES (DASHBOARD) ────────────────────
// Crea hoja COBROS_PENDIENTES_DD-Mmm-YYYY con todas las ventas
// que tienen saldo > 0, filtrable por tienda y rango de fechas.

function generarReporteCuentasPorCobrar(params) {
  try {
    var tiendas = getTodasTiendas();
    if (!tiendas.success) return tiendas;

    var dashSS = SpreadsheetApp.getActiveSpreadsheet();
    var tz     = Session.getScriptTimeZone();
    var hoy    = new Date();

    var hojasFiltro = [], label = '';
    if (params && typeof params === 'object' && params.desde) {
      hojasFiltro = _hojasPorRango_(params.desde, params.hasta);
      label = params.desde + (params.hasta && params.hasta !== params.desde ? ' al ' + params.hasta : '');
    } else {
      hojasFiltro = dashSS.getSheets()
        .map(function(s){ return s.getName(); })
        .filter(function(n){ return /^\d{2}-[A-Za-z]{3}$/.test(n); });
      label = 'Todas las fechas';
    }

    var filtroTienda = (params && typeof params === 'object' && params.sheetId && params.sheetId !== 'TODAS')
                       ? String(params.sheetId) : null;
    var tiendaMap = {};
    tiendas.tiendas.forEach(function(t){ tiendaMap[t.sheetId] = t.nombre; });

    var filas = [];
    hojasFiltro.forEach(function(diaHoja) {
      var sheet = dashSS.getSheetByName(diaHoja);
      if (!sheet || sheet.getLastRow() < 2) return;
      var data = sheet.getRange(2,1,sheet.getLastRow()-1,19).getValues();
      data.forEach(function(r) {
        if (!r[1]) return;
        if (String(r[1]).slice(-3) !== '-01') return; // solo fila representativa
        var tid = String(r[0]);
        if (filtroTienda && tid !== filtroTienda) return;
        var saldo = parseFloat(r[16]) || 0;
        if (saldo <= 0.001) return;
        var estado = String(r[18] || '');
        if (estado === 'P') return;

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
          tiendaMap[tid] || tid, diaHoja, fechaStr, diasPend,
          String(r[1]||''), String(r[4]||''), String(r[5]||''),
          String(r[7]||''), String(r[6]||''), String(r[9]||''), String(r[8]||''),
          parseFloat(r[14])||0, parseFloat(r[15])||0, saldo, estado || '—'
        ]);
      });
    });

    filas.sort(function(a,b){
      if (a[0] < b[0]) return -1; if (a[0] > b[0]) return 1;
      return (b[3]||0) - (a[3]||0);
    });

    var nombreHoja = _nombreReporte_('COBROS_PENDIENTES');
    var existente  = dashSS.getSheetByName(nombreHoja);
    if (existente) dashSS.deleteSheet(existente);
    var rSheet = dashSS.insertSheet(nombreHoja);

    var NCOLS = 15;
    rSheet.getRange(1,1,1,NCOLS).merge()
      .setValue('COBROS PENDIENTES — ' + label)
      .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold').setFontSize(12);
    rSheet.getRange(2,1,1,NCOLS).setValues([[
      'Tienda','Hoja','Fecha Venta','Días Pend.','ID Venta','Vendedor','Cliente',
      'Teléfono','DNI','Tipo Entrega','Departamento','Total','Abonado','Saldo','Estado'
    ]]).setBackground('#1a4fa0').setFontColor('#fff').setFontWeight('bold');
    rSheet.setFrozenRows(2);

    var totalG = 0, abonadoG = 0, saldoG = 0;
    if (filas.length > 0) {
      rSheet.getRange(3,1,filas.length,NCOLS).setValues(filas);
      rSheet.getRange(3,12,filas.length,3).setNumberFormat('"S/ "#,##0.00');
      for (var i = 0; i < filas.length; i++) {
        rSheet.getRange(i+3,1,1,NCOLS).setBackground(i%2===0?'#fff8f0':'#fff');
        if (typeof filas[i][3] === 'number' && filas[i][3] > 30)
          rSheet.getRange(i+3,4).setFontColor('#dc2626').setFontWeight('bold');
        rSheet.getRange(i+3,14).setFontColor('#dc2626').setFontWeight('bold');
        totalG += filas[i][11]; abonadoG += filas[i][12]; saldoG += filas[i][13];
      }
      var totRow = filas.length + 3;
      rSheet.getRange(totRow,1,1,NCOLS).setValues([[
        '','','','TOTALES','','','','','','','', totalG, abonadoG, saldoG, ''
      ]]).setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
      rSheet.getRange(totRow,12,1,3).setNumberFormat('"S/ "#,##0.00');
    } else {
      rSheet.getRange(3,1).setValue('Sin cobros pendientes en el período seleccionado.');
    }
    [140,70,90,75,170,110,140,100,90,100,130,90,90,90,60]
      .forEach(function(w,i){ rSheet.setColumnWidth(i+1,w); });

    var urls = _urlsReporte_(dashSS, rSheet);
    return { success: true, label: label, filas: filas.length, saldoTotal: saldoG,
             nombreHoja: nombreHoja, url: urls.url, xlsxUrl: urls.xlsxUrl };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── GENERAR REPORTE VENDEDORES ───────────────────────────────
// Crea hoja REPORTE_VENDEDORES_DD-Mmm-YYYY en el Dashboard.
// Agrupa por Tienda + Vendedor con totales de ventas y cobros.

function generarReporteVendedores(params) {
  try {
    var tiendas = getTodasTiendas();
    if (!tiendas.success) return tiendas;

    var hojasFiltro = [], label = '';
    if (params && typeof params === 'object' && params.desde) {
      hojasFiltro = _hojasPorRango_(params.desde, params.hasta);
      label = params.desde + (params.hasta && params.hasta !== params.desde ? ' al '+params.hasta : '');
    } else if (params && typeof params === 'string' && params) {
      hojasFiltro = [params]; label = params;
    } else {
      var hoy = getNombreHojaHoy_(); hojasFiltro = [hoy]; label = 'Hoy ('+hoy+')';
    }

    // Mapa tiendaSheetId → nombre tienda
    var tiendaMap = {};
    tiendas.tiendas.forEach(function(t){ tiendaMap[t.sheetId] = t.nombre; });

    // Filtro opcional por tienda
    var filtroTienda = (params && typeof params === 'object' && params.sheetId && params.sheetId !== 'TODAS')
                       ? String(params.sheetId) : null;

    // Acumular por tiendaId + vendedor
    var accMap = {};  // key = "tiendaId::vendedor"
    var dashSS = SpreadsheetApp.getActiveSpreadsheet();

    hojasFiltro.forEach(function(diaHoja) {
      var sheet = dashSS.getSheetByName(diaHoja);
      if (!sheet || sheet.getLastRow() < 2) return;
      var data = sheet.getRange(2,1,sheet.getLastRow()-1,19).getValues();
      data.forEach(function(r) {
        if (!r[1]) return;
        var tid    = String(r[0]);
        if (filtroTienda && tid !== filtroTienda) return;
        var vend   = String(r[4]||'Sin asignar');
        var key    = tid + '::' + vend;
        if (!accMap[key]) {
          accMap[key] = {
            tienda:    tiendaMap[tid] || tid,
            vendedor:  vend,
            nroVentas: 0, totalVendido: 0, totalAbonado: 0, saldoPendiente: 0,
            nroClientes: {}, // para contar clientes únicos
            productos: {}   // para top producto
          };
        }
        var acc = accMap[key];
        // Solo contar la fila -01 para totales de la transacción completa
        if (String(r[1]).slice(-3) === '-01') {
          acc.nroVentas++;
          var cliente = String(r[5]||'').trim();
          if (cliente) acc.nroClientes[cliente] = true;
        }
        acc.totalVendido   += parseFloat(r[14])||0;
        acc.totalAbonado   += parseFloat(r[15])||0;
        acc.saldoPendiente += parseFloat(r[16])||0;
        var prod = String(r[11]||'');
        if (prod) {
          if (!acc.productos[prod]) acc.productos[prod] = 0;
          acc.productos[prod] += Number(r[12]||0);
        }
      });
    });

    // Construir filas del reporte
    var filas = Object.keys(accMap).map(function(key) {
      var a = accMap[key];
      // Top producto
      var topProd = '';
      var maxQty  = 0;
      Object.keys(a.productos).forEach(function(p) {
        if (a.productos[p] > maxQty) { maxQty = a.productos[p]; topProd = p; }
      });
      return [
        a.tienda, a.vendedor, a.nroVentas,
        Object.keys(a.nroClientes).length,
        a.totalVendido, a.totalAbonado, a.saldoPendiente,
        topProd + (maxQty ? ' ('+maxQty+' uds)' : '')
      ];
    });

    // Ordenar por tienda y luego por total desc
    filas.sort(function(a,b){
      if (a[0] < b[0]) return -1;
      if (a[0] > b[0]) return 1;
      return b[4] - a[4];
    });

    // Crear/reemplazar hoja REPORTE_VENDEDORES_DD-Mmm-YYYY
    var dashSS2  = SpreadsheetApp.getActiveSpreadsheet();
    var nombreHoja2 = _nombreReporte_('REPORTE_VENDEDORES');
    var rSheet   = dashSS2.getSheetByName(nombreHoja2);
    if (rSheet) dashSS2.deleteSheet(rSheet);
    rSheet = dashSS2.insertSheet(nombreHoja2);

    // Encabezado
    var titulo = ['REPORTE DE VENTAS POR VENDEDOR — Período: ' + label];
    rSheet.getRange(1,1,1,8).merge().setValue(titulo[0])
      .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold').setFontSize(12);

    var hdrs = ['Tienda','Vendedor','Nro. Ventas','Clientes Únicos',
                'Total Vendido','Total Abonado','Saldo Pendiente','Top Producto'];
    rSheet.getRange(2,1,1,8).setValues([hdrs])
      .setBackground('#1a4fa0').setFontColor('#fff').setFontWeight('bold');
    rSheet.setFrozenRows(2);

    if (filas.length > 0) {
      rSheet.getRange(3,1,filas.length,8).setValues(filas);
      rSheet.getRange(3,5,filas.length,3).setNumberFormat('"S/ "#,##0.00');

      // Colorear filas alternadas y resaltar saldo > 0
      var tz = Session.getScriptTimeZone();
      for (var i = 0; i < filas.length; i++) {
        var bg = i%2===0 ? '#f5f7fb' : '#ffffff';
        rSheet.getRange(i+3,1,1,8).setBackground(bg);
        if (filas[i][6] > 0) rSheet.getRange(i+3,7).setFontColor('#dc2626').setFontWeight('bold');
        if (filas[i][4] > 0) rSheet.getRange(i+3,5).setFontColor('#16a34a').setFontWeight('bold');
      }

      // Fila de totales
      var totRow = filas.length + 3;
      var totals = ['', 'TOTALES GENERALES',
        filas.reduce(function(s,f){ return s+f[2]; }, 0),
        '',
        filas.reduce(function(s,f){ return s+f[4]; }, 0),
        filas.reduce(function(s,f){ return s+f[5]; }, 0),
        filas.reduce(function(s,f){ return s+f[6]; }, 0),
        ''
      ];
      rSheet.getRange(totRow,1,1,8).setValues([totals])
        .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
      rSheet.getRange(totRow,5,1,3).setNumberFormat('"S/ "#,##0.00');
    } else {
      rSheet.getRange(3,1).setValue('Sin ventas en el período seleccionado.');
    }

    // Anchos de columna
    [160,150,90,110,130,130,130,200].forEach(function(w,i){ rSheet.setColumnWidth(i+1,w); });

    var urls2 = _urlsReporte_(dashSS2, rSheet);
    return { success: true, label: label, filas: filas.length,
             nombreHoja: nombreHoja2, url: urls2.url, xlsxUrl: urls2.xlsxUrl };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── REPORTE DE ENVÍOS GLOBAL (DASHBOARD) ────────────────────
// params: { desde, hasta, sheetId } — sheetId vacío = todas las tiendas

function generarReporteEnvioGlobal(params) {
  try {
    params = params || {};
    var ss  = SpreadsheetApp.getActiveSpreadsheet();
    var tz  = Session.getScriptTimeZone();
    var now = new Date();
    var filtroTienda = params.sheetId || '';

    var hojasFiltro;
    var label;
    if (params.desde) {
      hojasFiltro = _hojasPorRango_(params.desde, params.hasta);
      label = params.desde + (params.hasta && params.hasta !== params.desde ? ' al ' + params.hasta : '');
    } else {
      hojasFiltro = ss.getSheets()
        .map(function(s){ return s.getName(); })
        .filter(function(n){ return /^\d{2}-[A-Za-z]{3}$/.test(n); });
      label = 'Todas las fechas';
    }

    // Recolectar filas -01 de cada venta
    var grupos = {};
    var orden  = [];
    hojasFiltro.forEach(function(diaHoja) {
      var sheet = ss.getSheetByName(diaHoja);
      if (!sheet || sheet.getLastRow() < 2) return;
      var data = sheet.getRange(2,1,sheet.getLastRow()-1,19).getValues();
      data.forEach(function(r) {
        if (!r[1]) return;
        var tid = String(r[0]||'');
        if (filtroTienda && tid !== filtroTienda) return;
        var baseId = String(r[1]).replace(/-\d{2}$/,'');
        if (!grupos[baseId]) {
          grupos[baseId] = {
            tid: tid, hoja: diaHoja, baseId: baseId,
            fecha: r[2] instanceof Date ? Utilities.formatDate(r[2],tz,'dd/MM/yyyy') : String(r[2]||''),
            hora:  r[3] instanceof Date ? Utilities.formatDate(r[3],tz,'HH:mm:ss')  : String(r[3]||''),
            vendedor: String(r[4]||''), cliente: String(r[5]||''),
            dni: String(r[6]||''), telefono: String(r[7]||''),
            departamento: String(r[8]||''), tipoEntrega: String(r[9]||''),
            infoAdicional: String(r[10]||''),
            totalVenta: 0, abono: 0, saldo: 0,
            estado: '', productos: []
          };
          orden.push(baseId);
        }
        var g = grupos[baseId];
        var cant  = Number(r[12]||0);
        var precio = Number(r[13]||0);
        var total  = Number(r[14]||0);
        g.productos.push({ nombre: String(r[11]||''), cantidad: cant, precio: precio, total: total });
        g.totalVenta += total;
        if (String(r[1]).slice(-3) === '-01') {
          g.abono  = Number(r[15]||0);
          g.saldo  = Number(r[16]||0);
          g.estado = String(r[18]||'');
        }
      });
    });

    if (!orden.length) return { success: false, error: 'Sin ventas en el período' + (label !== 'Todas las fechas' ? ' ' + label : '') + '.' };

    var dia  = Utilities.formatDate(now, tz, 'dd');
    var hora = Utilities.formatDate(now, tz, 'HHmm');
    var anio = Utilities.formatDate(now, tz, 'yyyy');
    var nombreHoja = 'ENVIO_' + dia + '-' + _MESES[now.getMonth()] + '-' + anio + '_' + hora;

    var rSheet = ss.getSheetByName(nombreHoja);
    if (rSheet) ss.deleteSheet(rSheet);
    rSheet = ss.insertSheet(nombreHoja);

    var headers = [
      'N°','Tienda','Fecha','Hora','ID Venta','Vendedor','Cliente','DNI','Teléfono',
      'Tipo Entrega','Departamento','Info Adicional','Detalle Productos',
      'Total','Abonado','Saldo','Estado'
    ];
    rSheet.getRange(1,1,1,headers.length).setValues([headers])
      .setBackground('#0f2c5c').setFontColor('#ffffff').setFontWeight('bold');
    rSheet.setFrozenRows(1);

    var filas = [];
    for (var k = 0; k < orden.length; k++) {
      var g = grupos[orden[k]];
      var detalle = g.productos.map(function(p){ return p.cantidad + 'x ' + p.nombre; }).join(' + ');
      var estadoTxt = g.estado === 'P' ? 'PAGADO' : g.estado === 'E' ? 'ENVIADO' : (g.estado === 'N' ? 'NOTIFICADO' : 'PENDIENTE');
      filas.push([
        k+1, g.tid, g.fecha, g.hora, g.baseId,
        g.vendedor, g.cliente, g.dni, g.telefono,
        g.tipoEntrega, g.departamento, g.infoAdicional,
        detalle,
        g.totalVenta, g.abono, g.saldo, estadoTxt
      ]);
    }

    rSheet.getRange(2, 1, filas.length, headers.length).setValues(filas);
    for (var ri = 0; ri < filas.length; ri++) {
      rSheet.getRange(ri+2, 1, 1, headers.length).setBackground(ri%2===0 ? '#f5f7ff' : '#ffffff');
    }
    for (var c = 1; c <= headers.length; c++) rSheet.autoResizeColumn(c);

    var ssId = ss.getId();
    var gid  = rSheet.getSheetId();
    return {
      success:    true,
      nombreHoja: nombreHoja,
      filas:      filas.length,
      label:      label,
      url:     'https://docs.google.com/spreadsheets/d/' + ssId + '/edit#gid=' + gid,
      xlsxUrl: 'https://docs.google.com/spreadsheets/d/' + ssId + '/export?format=xlsx&gid=' + gid
    };
  } catch(e) { return { success: false, error: e.message }; }
}

// ─── ELIMINAR VENTA ──────────────────────────────────────────
/**
 * Elimina todas las filas de una venta (baseId) de la hoja diaria indicada,
 * borra los abonos asociados en ABONOS, y devuelve el stock vendido.
 * sheetId: TiendaID (col A de TIENDAS) — para filtrar filas de esa tienda.
 */
function eliminarVenta(sheetId, hojaNombre, baseId) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(12000);
    if (!sheetId || !hojaNombre || !baseId)
      return { success: false, error: 'Faltan parámetros.' };

    var dashSS     = SpreadsheetApp.getActiveSpreadsheet();
    var ventaSheet = dashSS.getSheetByName(hojaNombre);
    if (!ventaSheet || ventaSheet.getLastRow() < 2)
      return { success: false, error: 'Hoja "' + hojaNombre + '" no encontrada.' };

    var lastRow      = ventaSheet.getLastRow();
    var data         = ventaSheet.getRange(2, 1, lastRow - 1, 19).getValues();
    var rowsToDelete = [];
    var productosVendidos = {};
    var estadoVenta = '';
    var abonoTotal  = 0;

    for (var i = 0; i < data.length; i++) {
      var r = data[i];
      if (!r[1]) continue;
      var rowTiendaId = String(r[0]);
      var rowBaseId   = String(r[1]).replace(/-\d{2}$/, '');
      if (rowTiendaId === String(sheetId) && rowBaseId === String(baseId)) {
        rowsToDelete.push(i + 2);
        var nomProd = String(r[11] || '').trim();
        var cant    = Number(r[12]) || 0;
        if (nomProd) productosVendidos[nomProd] = (productosVendidos[nomProd] || 0) + cant;
        // Capturar estado y abono de la fila -01 (única que los tiene)
        if (String(r[1]).slice(-3) === '-01') {
          estadoVenta = String(r[18] || '');
          abonoTotal  = parseFloat(r[15]) || 0;
        }
      }
    }

    if (rowsToDelete.length === 0)
      return { success: false, error: 'Venta no encontrada en la hoja.' };

    // BLOQUEAR eliminación si la venta está PAGADA
    if (estadoVenta === 'P') {
      return { success: false, error: 'No se puede eliminar una venta PAGADA. Las ventas cerradas son inmutables por trazabilidad contable.' };
    }

    rowsToDelete.sort(function(a, b) { return b - a; });
    for (var d = 0; d < rowsToDelete.length; d++) {
      ventaSheet.deleteRow(rowsToDelete[d]);
    }

    var abonosSheet = dashSS.getSheetByName('ABONOS');
    if (abonosSheet && abonosSheet.getLastRow() >= 2) {
      var abData = abonosSheet.getRange(2, 1, abonosSheet.getLastRow() - 1, 2).getValues();
      var abonosToDelete = [];
      for (var a = 0; a < abData.length; a++) {
        if (String(abData[a][0]) === String(sheetId) && String(abData[a][1]) === String(baseId)) {
          abonosToDelete.push(a + 2);
        }
      }
      abonosToDelete.sort(function(a, b) { return b - a; });
      for (var ad = 0; ad < abonosToDelete.length; ad++) {
        abonosSheet.deleteRow(abonosToDelete[ad]);
      }
    }

    var prodSheet = dashSS.getSheetByName('PRODUCTOS');
    if (prodSheet && prodSheet.getLastRow() >= 2) {
      var prodData = prodSheet.getRange(2, 1, prodSheet.getLastRow() - 1, 8).getValues();
      for (var p = 0; p < prodData.length; p++) {
        var nomProdSheet = String(prodData[p][1] || '').trim();
        if (productosVendidos[nomProdSheet] !== undefined) {
          var newVendido = Math.max(0, (Number(prodData[p][7]) || 0) - productosVendidos[nomProdSheet]);
          prodSheet.getRange(p + 2, 8).setValue(newVendido);
        }
      }
    }

    lock.releaseLock();
    return { success: true, filasEliminadas: rowsToDelete.length, productos: productosVendidos };
  } catch(e) {
    try { lock.releaseLock(); } catch(_) {}
    return { success: false, error: e.message };
  }
}
