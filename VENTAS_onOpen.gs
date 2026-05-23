// ============================================================
// VENTAS_onOpen.gs  —  Peru ImportStore (por tienda)
// Protege todas las hojas y revierte ediciones manuales.
// ============================================================

// Hojas que SIEMPRE deben estar bloqueadas
var HOJAS_SISTEMA = ['PRODUCTOS', 'VENDEDORES', 'ABONOS', 'CONFIG', 'TIENDAS'];

function onOpen() {
  var ui    = SpreadsheetApp.getUi();
  var props = PropertiesService.getScriptProperties();

  // 1) Configuración inicial si nunca se ha configurado nombre
  var nombre = props.getProperty('TIENDA_NOMBRE');
  if (!nombre) {
    var resp = ui.prompt(
      'Configuracion inicial',
      'Escribe el nombre de esta tienda (Ej: Lima Norte):',
      ui.ButtonSet.OK
    );
    var input = resp.getResponseText().trim();
    if (input) {
      props.setProperty('TIENDA_NOMBRE', input);
      SpreadsheetApp.getActiveSpreadsheet().rename('PeruImportStore_' + input + '_VENTAS');
      ui.alert('Tienda "' + input + '" configurada.');
    } else {
      ui.alert('No ingresaste un nombre. Vuelve a abrir el sheet para configurar.');
    }
  }

  // 2) SIEMPRE asegurar trigger onEdit + proteger hojas en cada apertura.
  //    Esto es lo que arregla "las celdas son editables": el trigger debe
  //    estar instalado para revertir cualquier edicion manual.
  asegurarTriggerOnEdit_();
  protegerHojasSistemaYDiarias_();

  // 3) Menu
  ui.createMenu('Peru ImportStore')
    .addItem('Abrir App Vendedor',         'abrirVendedor')
    .addItem('Gestionar Inventario',       'abrirInventario')
    .addSeparator()
    .addItem('Bloquear TODAS las hojas',   'menuProtegerTodo')
    .addItem('Reinstalar bloqueo',         'menuReinstalarBloqueo')
    .addItem('🔓 Desbloquear TODAS las hojas', 'menuDesbloquearTodo')
    .addSeparator()
    .addItem('Conectar con Dashboard',     'menuConectarDashboard')
    .addItem('Diagnostico de conexion',    'diagnostico')
    .addItem('Ver nombre de tienda',       'verNombreTienda')
    .addToUi();
}

// ────────────────────────────────────────────────────────────
// PROTECCION DE HOJAS
// ────────────────────────────────────────────────────────────

function protegerHoja_(sheet) {
  try {
    // Quitar protecciones previas para reescribir limpio
    sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET)
         .forEach(function(p) { p.remove(); });

    var p = sheet.protect();
    p.setDescription('Solo lectura — modificar via App Peru ImportStore');
    p.setWarningOnly(false);

    var me    = Session.getEffectiveUser();
    var otros = p.getEditors().filter(function(e) { return e.getEmail() !== me.getEmail(); });
    if (otros.length) p.removeEditors(otros);
    if (p.canDomainEdit()) p.setDomainEdit(false);
  } catch (e) {
    Logger.log('Proteccion fallida en "' + sheet.getName() + '": ' + e.message);
  }
}

function protegerHojasSistemaYDiarias_() {
  var ss        = SpreadsheetApp.getActiveSpreadsheet();
  var protegidas = 0;

  ss.getSheets().forEach(function(sheet) {
    var nombre   = sheet.getName();
    var esSistema = HOJAS_SISTEMA.indexOf(nombre) !== -1;
    var esDiaria  = /^\d{2}-[A-Za-z]{3}$/.test(nombre);
    if (esSistema || esDiaria) {
      protegerHoja_(sheet);
      protegidas++;
    }
  });
  return protegidas;
}

function menuProtegerTodo() {
  var n = protegerHojasSistemaYDiarias_();
  asegurarTriggerOnEdit_();
  SpreadsheetApp.getUi().alert(
    'Listo. ' + n + ' hoja(s) bloqueada(s).\n\n' +
    'Cualquier edicion manual sera revertida automaticamente.\n' +
    'Para modificar datos, usa los menus o las apps.'
  );
}

function menuReinstalarBloqueo() {
  // Forzar limpiar todos los triggers onEditBloquear y reinstalar uno limpio
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'onEditBloquear') ScriptApp.deleteTrigger(t);
  });
  asegurarTriggerOnEdit_();
  var n = protegerHojasSistemaYDiarias_();
  SpreadsheetApp.getUi().alert(
    'Bloqueo reinstalado.\n\n' +
    'Trigger: instalado\n' +
    'Hojas protegidas: ' + n
  );
}

function menuDesbloquearTodo() {
  var ui = SpreadsheetApp.getUi();
  var conf = ui.alert(
    'Desbloquear TODAS las hojas',
    '¿Seguro que quieres quitar la protección de TODAS las hojas?\n\n' +
    'Después de esto, cualquier persona con acceso al archivo podrá editar las celdas a mano y corromper los datos.\n\n' +
    'Recomendado solo para mantenimiento o correcciones puntuales.',
    ui.ButtonSet.YES_NO
  );
  if (conf !== ui.Button.YES) return;

  var ss        = SpreadsheetApp.getActiveSpreadsheet();
  var quitadas  = 0;
  ss.getSheets().forEach(function(sheet) {
    var prots = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    prots.forEach(function(p) { p.remove(); quitadas++; });
    // También quitar protecciones por rango
    var rangos = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    rangos.forEach(function(p) { p.remove(); quitadas++; });
  });

  // Quitar el trigger que revierte ediciones manuales
  var triggers = ScriptApp.getProjectTriggers();
  var trigDel  = 0;
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'onEditBloquear') {
      ScriptApp.deleteTrigger(t);
      trigDel++;
    }
  });

  ui.alert(
    'Hojas desbloqueadas.\n\n' +
    'Protecciones removidas: ' + quitadas + '\n' +
    'Triggers de bloqueo eliminados: ' + trigDel + '\n\n' +
    'Para volver a proteger todo: menú → "Reinstalar bloqueo".'
  );
}

// ────────────────────────────────────────────────────────────
// TRIGGER onEdit — revierte ediciones manuales en hojas protegidas
// ────────────────────────────────────────────────────────────

function asegurarTriggerOnEdit_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var ya = ScriptApp.getProjectTriggers().some(function(t) {
      return t.getHandlerFunction() === 'onEditBloquear';
    });
    if (ya) return; // ya hay uno

    ScriptApp.newTrigger('onEditBloquear')
      .forSpreadsheet(ss)
      .onEdit()
      .create();
  } catch (e) {
    Logger.log('No se pudo instalar trigger onEditBloquear: ' + e.message);
  }
}

function onEditBloquear(e) {
  try {
    if (!e || !e.range) return;
    var sheet  = e.range.getSheet();
    var nombre = sheet.getName();
    var esSistema = HOJAS_SISTEMA.indexOf(nombre) !== -1;
    var esDiaria  = /^\d{2}-[A-Za-z]{3}$/.test(nombre);
    if (!esSistema && !esDiaria) return;

    // Caso 1: edicion de UNA celda → oldValue disponible
    if (e.range.getNumRows() === 1 && e.range.getNumColumns() === 1) {
      if (e.oldValue !== undefined && e.oldValue !== null) {
        e.range.setValue(e.oldValue);
      } else {
        // No tenia valor previo (era vacio) → limpiar
        e.range.clearContent();
      }
    }
    // Caso 2: edicion multi-celda (paste, drag) → no hay oldValue, limpiar todo
    else {
      e.range.clearContent();
    }

    // Avisar visualmente al usuario
    SpreadsheetApp.getActiveSpreadsheet().toast(
      'Esta hoja esta protegida. Usa la App para modificar datos.',
      'Edicion bloqueada',
      4
    );
  } catch (_) { /* ignorar */ }
}

// ────────────────────────────────────────────────────────────
// DIALOGOS
// ────────────────────────────────────────────────────────────

function abrirVendedor() {
  var html = HtmlService.createTemplateFromFile('Vendedor')
    .evaluate().setWidth(900).setHeight(700);
  SpreadsheetApp.getUi().showModalDialog(html, 'Peru ImportStore — Vendedor');
}

function abrirInventario() {
  var html = HtmlService.createTemplateFromFile('Inventario')
    .evaluate().setWidth(1000).setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, 'Peru ImportStore — Inventario');
}

// ────────────────────────────────────────────────────────────
// CONEXION CON DASHBOARD
// ────────────────────────────────────────────────────────────

function menuConectarDashboard() {
  var ui   = SpreadsheetApp.getUi();
  var resp = ui.prompt(
    'Conectar con Dashboard Admin',
    'Pega el ID del libro PeruImportStore_DASHBOARD:',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var id = resp.getResponseText().trim();
  if (!id) { ui.alert('ID vacio.'); return; }

  // Validar acceso real
  try {
    var dashSS = SpreadsheetApp.openById(id);
    if (!dashSS.getSheetByName('TIENDAS')) {
      ui.alert('Aviso: el libro no tiene la hoja "TIENDAS". ¿Es el Dashboard correcto?');
    }
    PropertiesService.getScriptProperties().setProperty('DASHBOARD_ID', id);
    ui.alert('Conectado al Dashboard.\nID: ' + id);
  } catch (e) {
    ui.alert(
      'No se pudo acceder a ese libro.\n\n' +
      'Verifica que el ID sea correcto y que tu cuenta tenga permiso de lectura.\n\n' +
      'Error: ' + e.message
    );
  }
}

function verNombreTienda() {
  var nombre = PropertiesService.getScriptProperties().getProperty('TIENDA_NOMBRE') || 'No configurado';
  SpreadsheetApp.getUi().alert('Tienda: ' + nombre);
}

function diagnostico() {
  var ui       = SpreadsheetApp.getUi();
  var props    = PropertiesService.getScriptProperties();
  var nombre   = props.getProperty('TIENDA_NOMBRE') || 'NO CONFIGURADO';
  var dashId   = props.getProperty('DASHBOARD_ID')  || 'NO CONFIGURADO';
  var ss       = SpreadsheetApp.getActiveSpreadsheet();
  var prods    = ss.getSheetByName('PRODUCTOS');
  var numProds = prods ? (prods.getLastRow() - 1) : 0;

  // ¿Está el trigger instalado?
  var triggerOk = ScriptApp.getProjectTriggers().some(function(t) {
    return t.getHandlerFunction() === 'onEditBloquear';
  });

  // ¿Cuántas hojas tienen protección?
  var hojasProtegidas = 0;
  ss.getSheets().forEach(function(s) {
    if (s.getProtections(SpreadsheetApp.ProtectionType.SHEET).length > 0) hojasProtegidas++;
  });

  ui.alert(
    'Diagnostico Peru ImportStore\n' +
    '─────────────────────────────\n' +
    'Tienda:               ' + nombre + '\n' +
    'Sheet ID:             ' + ss.getId() + '\n' +
    'Productos:            ' + numProds + '\n' +
    'Hoja hoy:             ' + getNombreHojaHoy_() + '\n' +
    'Dashboard ID:         ' + dashId + '\n' +
    'Trigger bloqueo:      ' + (triggerOk ? 'OK' : 'NO INSTALADO ⚠') + '\n' +
    'Hojas con proteccion: ' + hojasProtegidas + '\n\n' +
    (triggerOk ? '' : 'Ve a menu > Reinstalar bloqueo para arreglar.')
  );
}
