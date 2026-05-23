// ============================================================
// INVENTARIO_onOpen_v2.gs  —  Libro Dashboard Central
// ============================================================

function onOpen() {
  // Asegurar trigger de proteccion y proteger hojas en cada apertura
  asegurarTriggerOnEditDashboard_();
  protegerHojasDashboard_();

  SpreadsheetApp.getUi()
    .createMenu('Peru ImportStore')
    .addItem('Abrir Panel Admin',        'abrirAdmin')
    .addItem('Inicializar hoja TIENDAS', 'initTiendas')
    .addSeparator()
    .addItem('Bloquear todas las hojas', 'menuBloquearDashboard')
    .addItem('Reinstalar bloqueo',       'menuReinstalarBloqueoDashboard')
    .addItem('🔓 Desbloquear todas las hojas', 'menuDesbloquearDashboard')
    .addSeparator()
    .addItem('Ver ID de este libro',     'mostrarId')
    .addToUi();
}

function abrirAdmin() {
  var html = HtmlService.createTemplateFromFile('Admin')
    .evaluate()
    .setWidth(1180)
    .setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, 'Peru ImportStore — Dashboard');
}

function initTiendas() {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('TIENDAS');
  if (!sheet) {
    sheet = ss.insertSheet('TIENDAS');
    sheet.getRange(1, 1, 1, 5)
      .setValues([['ID', 'Nombre Tienda', 'Sheet ID', 'Fecha', 'URL Sheet']])
      .setBackground('#0f2c5c').setFontColor('#fff').setFontWeight('bold');
    sheet.setFrozenRows(1);
    [80, 180, 330, 100, 380].forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
    protegerHojaDashboard_(sheet);
    SpreadsheetApp.getUi().alert('Listo. Ahora abre el Panel Admin y registra tus tiendas.');
  } else {
    SpreadsheetApp.getUi().alert('La hoja TIENDAS ya existe.\n\nID de este libro:\n' + ss.getId());
  }
}

function mostrarId() {
  var id = SpreadsheetApp.getActiveSpreadsheet().getId();
  SpreadsheetApp.getUi().alert('ID de este libro (Dashboard):\n\n' + id);
}

// ────────────────────────────────────────────────────────────
// PROTECCION DE LAS HOJAS DEL DASHBOARD
// ────────────────────────────────────────────────────────────

function protegerHojaDashboard_(sheet) {
  try {
    sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET)
         .forEach(function(p) { p.remove(); });
    var p = sheet.protect();
    p.setDescription('Solo lectura — Dashboard Peru ImportStore');
    p.setWarningOnly(false);
    var me    = Session.getEffectiveUser();
    var otros = p.getEditors().filter(function(e) { return e.getEmail() !== me.getEmail(); });
    if (otros.length) p.removeEditors(otros);
    if (p.canDomainEdit()) p.setDomainEdit(false);
  } catch (e) {
    Logger.log('Proteccion fallida en "' + sheet.getName() + '": ' + e.message);
  }
}

function protegerHojasDashboard_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var n  = 0;
  ss.getSheets().forEach(function(s) {
    protegerHojaDashboard_(s);
    n++;
  });
  return n;
}

function menuBloquearDashboard() {
  var n = protegerHojasDashboard_();
  asegurarTriggerOnEditDashboard_();
  SpreadsheetApp.getUi().alert(
    'Listo. ' + n + ' hoja(s) del Dashboard bloqueadas.\n\n' +
    'Cualquier edicion manual sera revertida automaticamente.\n' +
    'Para registrar tiendas, abre el Panel Admin.'
  );
}

function menuReinstalarBloqueoDashboard() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'onEditDashboard_') ScriptApp.deleteTrigger(t);
  });
  asegurarTriggerOnEditDashboard_();
  var n = protegerHojasDashboard_();
  SpreadsheetApp.getUi().alert('Bloqueo reinstalado.\nHojas protegidas: ' + n);
}

function menuDesbloquearDashboard() {
  var ui = SpreadsheetApp.getUi();
  var conf = ui.alert(
    'Desbloquear TODAS las hojas del Dashboard',
    '¿Seguro que quieres quitar la protección de TODAS las hojas?\n\n' +
    'El Dashboard contiene datos críticos (TIENDAS, PRODUCTOS, VENDEDORES, ABONOS y ventas diarias).\n' +
    'Editar a mano puede corromper la información de todas las tiendas.\n\n' +
    'Recomendado solo para mantenimiento o correcciones puntuales.',
    ui.ButtonSet.YES_NO
  );
  if (conf !== ui.Button.YES) return;

  var ss       = SpreadsheetApp.getActiveSpreadsheet();
  var quitadas = 0;
  ss.getSheets().forEach(function(sheet) {
    sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function(p) { p.remove(); quitadas++; });
    sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function(p) { p.remove(); quitadas++; });
  });

  var trigDel = 0;
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'onEditDashboard_') {
      ScriptApp.deleteTrigger(t);
      trigDel++;
    }
  });

  ui.alert(
    'Dashboard desbloqueado.\n\n' +
    'Protecciones removidas: ' + quitadas + '\n' +
    'Triggers de bloqueo eliminados: ' + trigDel + '\n\n' +
    'Para volver a proteger todo: menú → "Reinstalar bloqueo".'
  );
}

function asegurarTriggerOnEditDashboard_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var ya = ScriptApp.getProjectTriggers().some(function(t) {
      return t.getHandlerFunction() === 'onEditDashboard_';
    });
    if (ya) return;
    ScriptApp.newTrigger('onEditDashboard_')
      .forSpreadsheet(ss)
      .onEdit()
      .create();
  } catch (e) {
    Logger.log('No se pudo instalar trigger onEditDashboard_: ' + e.message);
  }
}

function onEditDashboard_(e) {
  try {
    if (!e || !e.range) return;
    // En el dashboard TODAS las hojas son de solo lectura
    if (e.range.getNumRows() === 1 && e.range.getNumColumns() === 1) {
      if (e.oldValue !== undefined && e.oldValue !== null) {
        e.range.setValue(e.oldValue);
      } else {
        e.range.clearContent();
      }
    } else {
      e.range.clearContent();
    }
    SpreadsheetApp.getActiveSpreadsheet().toast(
      'El Dashboard es de solo lectura. Usa el Panel Admin.',
      'Edicion bloqueada',
      4
    );
  } catch (_) { /* ignorar */ }
}
