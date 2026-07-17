/**
 * FACTURADOR SEMIAUTOMÁTICO — Psicología Sanitaria
 * ------------------------------------------------------------
 * Todo vive dentro de tu Google Workspace (Sheets + Drive), por lo que
 * los datos de tus pacientes NO salen de tu entorno (cumplimiento RGPD).
 *
 * Pestañas que usa (se crean solas con "⚙️ Configuración inicial"):
 *   - "Mis Datos"  : datos del emisor (tu plantilla fija, editable).
 *   - "Clientes"   : ficha de cada paciente/cliente (se reutiliza).
 *   - "Facturas"   : registro correlativo de todas las facturas emitidas.
 *
 * Genera un PDF azul índigo/blanco por cada factura y lo guarda en una
 * carpeta de tu Drive llamada "Facturas PDF".
 */

// ====== CONSTANTES ======
var HOJA_DATOS    = 'Mis Datos';
var HOJA_CLIENTES = 'Clientes';
var HOJA_FACTURAS = 'Facturas';
var CARPETA_PDF   = 'Facturas PDF';

// ====== MENÚ ======
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🧾 Facturador')
    .addItem('➕ Nueva factura', 'mostrarFormularioFactura')
    .addItem('👤 Nuevo / editar cliente', 'mostrarFormularioCliente')
    .addSeparator()
    .addItem('⚙️ Configuración inicial (crear pestañas)', 'configuracionInicial')
    .addToUi();
}

// ====== CONFIGURACIÓN INICIAL ======
/**
 * Crea las pestañas y las rellena con valores de ejemplo la primera vez.
 * Es idempotente: no borra datos existentes.
 */
function configuracionInicial() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // --- Mis Datos (clave | descripción | valor) ---
  var shDatos = ss.getSheetByName(HOJA_DATOS);
  if (!shDatos) {
    shDatos = ss.insertSheet(HOJA_DATOS);
    var filas = [
      ['Clave', 'Descripción (no editar esta columna)', 'Valor (edita aquí)'],
      ['nombre',         'Nombre y apellidos o razón social',          'Fernando Saras'],
      ['nif',            'NIF / DNI',                                   'X0000000X'],
      ['direccion',      'Domicilio fiscal (calle y número)',          'Calle Ejemplo, 1'],
      ['cp',             'Código postal',                              '00000'],
      ['ciudad',         'Ciudad',                                     'Tu ciudad'],
      ['provincia',      'Provincia',                                  'Tu provincia'],
      ['num_colegiado',  'Nº de colegiado/a (opcional pero recomendado)', 'M-00000'],
      ['email',          'Email de contacto',                          'info@fersaras.com'],
      ['telefono',       'Teléfono (opcional)',                        ''],
      ['iban',           'IBAN para transferencias',                   'ES00 0000 0000 0000 0000 0000'],
      ['serie',          'Serie / prefijo de factura (p. ej. el año)', String(new Date().getFullYear())],
      ['irpf_default',   'Retención IRPF por defecto en % (0 = sin retención)', '0'],
      ['metodo_pago',    'Método de pago por defecto',                 'Transferencia bancaria'],
      ['texto_exencion', 'Texto de exención de IVA',                   'Operación exenta de IVA conforme al art. 20.Uno.3º de la Ley 37/1992, por tratarse de asistencia sanitaria a personas físicas.'],
      ['aviso_rgpd',     'Aviso de protección de datos (RGPD)',        'Los datos personales se tratan conforme al Reglamento (UE) 2016/679 (RGPD) y la LOPDGDD 3/2018, con la única finalidad de la gestión administrativa y contable de los servicios prestados. Puedes ejercer tus derechos de acceso, rectificación, supresión y oposición escribiendo a info@fersaras.com.'],
      ['color',          'Color de marca (índigo) en HEX',             '#4F46E5'],
      ['logo_url',       'URL de logo (opcional, imagen pública)',     '']
    ];
    shDatos.getRange(1, 1, filas.length, 3).setValues(filas);
    shDatos.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#4F46E5').setFontColor('#FFFFFF');
    shDatos.setColumnWidth(1, 130);
    shDatos.setColumnWidth(2, 340);
    shDatos.setColumnWidth(3, 420);
    shDatos.setFrozenRows(1);
  }

  // --- Clientes ---
  var shCli = ss.getSheetByName(HOJA_CLIENTES);
  if (!shCli) {
    shCli = ss.insertSheet(HOJA_CLIENTES);
    var cabCli = ['ID', 'Nombre / Razón social', 'NIF / DNI', 'Dirección', 'CP', 'Ciudad', 'Provincia', 'Email', 'Teléfono', 'Notas'];
    shCli.getRange(1, 1, 1, cabCli.length).setValues([cabCli])
      .setFontWeight('bold').setBackground('#4F46E5').setFontColor('#FFFFFF');
    shCli.setFrozenRows(1);
    shCli.setColumnWidth(2, 220);
    shCli.setColumnWidth(4, 220);
  }

  // --- Facturas ---
  var shFac = ss.getSheetByName(HOJA_FACTURAS);
  if (!shFac) {
    shFac = ss.insertSheet(HOJA_FACTURAS);
    var cabFac = ['Nº Factura', 'Fecha', 'Cliente', 'NIF cliente', 'Concepto', 'Base imponible',
                  'IVA', 'IRPF', 'Total', 'Estado', 'Método de pago', 'Enlace PDF'];
    shFac.getRange(1, 1, 1, cabFac.length).setValues([cabFac])
      .setFontWeight('bold').setBackground('#4F46E5').setFontColor('#FFFFFF');
    shFac.setFrozenRows(1);
    shFac.setColumnWidth(1, 110);
    shFac.setColumnWidth(5, 260);
    shFac.setColumnWidth(12, 260);
  }

  SpreadsheetApp.getUi().alert('✅ Configuración lista.\n\nRevisa la pestaña "Mis Datos" y rellena tus datos reales. Después usa 🧾 Facturador → Nueva factura.');
}

// ====== LECTURA DE DATOS ======
function getEmisor() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_DATOS);
  if (!sh) throw new Error('Falta la pestaña "Mis Datos". Ejecuta Configuración inicial.');
  var n = sh.getLastRow() - 1;
  var map = {};
  if (n > 0) {
    sh.getRange(2, 1, n, 3).getValues().forEach(function (r) {
      if (r[0]) map[String(r[0]).trim()] = r[2];
    });
  }
  return map;
}

function getClientes() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_CLIENTES);
  if (!sh) return [];
  var n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, 10).getValues()
    .filter(function (r) { return r[0] !== '' && r[1] !== ''; })
    .map(function (r) {
      return {
        id: String(r[0]), nombre: r[1], nif: r[2], direccion: r[3], cp: r[4],
        ciudad: r[5], provincia: r[6], email: r[7], telefono: r[8], notas: r[9]
      };
    });
}

// Datos que el formulario de factura necesita al abrirse
function getDatosParaFormulario() {
  var em = getEmisor();
  return {
    clientes: getClientes(),
    irpfDefault: Number(em.irpf_default) || 0,
    metodoPago: em.metodo_pago || 'Transferencia bancaria',
    hoy: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')
  };
}

// ====== CLIENTES ======
function mostrarFormularioCliente() {
  var html = HtmlService.createTemplateFromFile('FormularioCliente')
    .evaluate().setWidth(460).setHeight(560).setTitle('Cliente / Paciente');
  SpreadsheetApp.getUi().showModalDialog(html, 'Nuevo / editar cliente');
}

/**
 * Crea un cliente nuevo (si no trae id) o actualiza uno existente.
 * Devuelve el cliente guardado (con su id).
 */
function guardarCliente(c) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_CLIENTES);
  if (!sh) throw new Error('Falta la pestaña "Clientes". Ejecuta Configuración inicial.');

  var fila = [c.id || '', c.nombre || '', c.nif || '', c.direccion || '', c.cp || '',
              c.ciudad || '', c.provincia || '', c.email || '', c.telefono || '', c.notas || ''];

  if (c.id) {
    // Actualizar fila existente
    var n = sh.getLastRow() - 1;
    var ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues() : [];
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(c.id)) {
        sh.getRange(i + 2, 1, 1, 10).setValues([fila]);
        return c;
      }
    }
  }
  // Nuevo cliente: id automático
  c.id = 'C' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMddHHmmss');
  fila[0] = c.id;
  sh.appendRow(fila);
  return c;
}

// ====== FACTURAS ======
function mostrarFormularioFactura() {
  var em = getEmisor();
  if (!em.nombre) {
    SpreadsheetApp.getUi().alert('Primero ejecuta ⚙️ Configuración inicial y rellena tus datos en "Mis Datos".');
    return;
  }
  var html = HtmlService.createTemplateFromFile('FormularioFactura')
    .evaluate().setWidth(720).setHeight(640).setTitle('Nueva factura');
  SpreadsheetApp.getUi().showModalDialog(html, 'Nueva factura');
}

/**
 * Calcula el siguiente número correlativo para una serie dada.
 * Formato: SERIE-000N  (p. ej. 2026-0001)
 */
function getSiguienteNumero(serie) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_FACTURAS);
  var n = sh.getLastRow() - 1;
  var max = 0;
  if (n > 0) {
    sh.getRange(2, 1, n, 1).getValues().forEach(function (r) {
      var num = String(r[0]);
      var partes = num.split('-');
      if (partes[0] === String(serie)) {
        var corr = parseInt(partes[1], 10);
        if (corr > max) max = corr;
      }
    });
  }
  var siguiente = max + 1;
  return serie + '-' + ('0000' + siguiente).slice(-4);
}

/**
 * Punto de entrada desde el formulario. Recibe:
 *   datos = {
 *     clienteId, fecha (yyyy-MM-dd), lineas:[{concepto,cantidad,precio,iva}],
 *     irpf (número %), metodoPago, estado
 *   }
 * Registra la factura, genera el PDF y devuelve {numero, urlPdf}.
 */
function crearFactura(datos) {
  var em = getEmisor();
  var cliente = getClientes().filter(function (c) { return String(c.id) === String(datos.clienteId); })[0];
  if (!cliente) throw new Error('Cliente no encontrado. Selecciona o crea un cliente.');

  // --- Cálculos ---
  var base = 0, ivaImporte = 0, todasExentas = true;
  var lineas = datos.lineas.map(function (l) {
    var cant = Number(l.cantidad) || 0;
    var precio = Number(l.precio) || 0;
    var ivaPct = Number(l.iva) || 0;
    var subtotal = cant * precio;
    var ivaLinea = subtotal * ivaPct / 100;
    base += subtotal;
    ivaImporte += ivaLinea;
    if (ivaPct > 0) todasExentas = false;
    return { concepto: l.concepto, cantidad: cant, precio: precio, iva: ivaPct, subtotal: subtotal };
  });

  var irpfPct = Number(datos.irpf) || 0;
  var irpfImporte = base * irpfPct / 100;
  var total = base + ivaImporte - irpfImporte;

  var serie = em.serie || String(new Date().getFullYear());
  var numero = getSiguienteNumero(serie);
  var fecha = datos.fecha
    ? Utilities.parseDate(datos.fecha, Session.getScriptTimeZone(), 'yyyy-MM-dd')
    : new Date();

  var factura = {
    numero: numero,
    fecha: fecha,
    lineas: lineas,
    base: base,
    ivaImporte: ivaImporte,
    exenta: todasExentas,
    irpfPct: irpfPct,
    irpfImporte: irpfImporte,
    total: total,
    metodoPago: datos.metodoPago || em.metodo_pago || '',
    estado: datos.estado || 'Pendiente'
  };

  // --- PDF ---
  var urlPdf = generarPdf(factura, em, cliente);

  // --- Registro en la pestaña Facturas ---
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_FACTURAS);
  var conceptoResumen = lineas.map(function (l) { return l.concepto; }).join(' · ');
  var ivaTexto = todasExentas ? 'Exenta' : eur(ivaImporte);
  var irpfTexto = irpfPct > 0 ? ('-' + eur(irpfImporte) + ' (' + irpfPct + '%)') : '—';
  sh.appendRow([
    numero,
    Utilities.formatDate(fecha, Session.getScriptTimeZone(), 'dd/MM/yyyy'),
    cliente.nombre, cliente.nif, conceptoResumen,
    eur(base), ivaTexto, irpfTexto, eur(total),
    factura.estado, factura.metodoPago, urlPdf
  ]);

  return { numero: numero, urlPdf: urlPdf };
}

// ====== GENERACIÓN DEL PDF ======
function generarPdf(f, em, cliente) {
  var html = construirHtmlFactura(f, em, cliente);
  var blob = Utilities.newBlob(html, 'text/html', 'temp.html')
    .getAs('application/pdf')
    .setName('Factura_' + f.numero + '_' + limpiaNombre(cliente.nombre) + '.pdf');

  var carpeta = getCarpetaPdf();
  var archivo = carpeta.createFile(blob);
  return archivo.getUrl();
}

function getCarpetaPdf() {
  var it = DriveApp.getFoldersByName(CARPETA_PDF);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_PDF);
}

/**
 * HTML de la factura. Diseño índigo/blanco, sobrio y estético.
 * Se usa estilo en línea porque el conversor a PDF de Apps Script
 * solo interpreta CSS básico (tablas, colores, fuentes, bordes).
 */
function construirHtmlFactura(f, em, cliente) {
  var indigo = em.color || '#4F46E5';
  var indigoOsc = '#3730A3';
  var gris = '#6B7280';
  var grisClaro = '#F3F4F6';
  var fecha = Utilities.formatDate(f.fecha, Session.getScriptTimeZone(), 'dd/MM/yyyy');

  var logo = em.logo_url
    ? '<img src="' + em.logo_url + '" style="max-height:56px;max-width:220px;" />'
    : '<div style="font-size:22px;font-weight:bold;color:#ffffff;">' + esc(em.nombre) + '</div>';

  // Filas de líneas
  var filas = f.lineas.map(function (l, i) {
    var bg = (i % 2 === 0) ? '#ffffff' : grisClaro;
    return '' +
      '<tr>' +
        '<td style="padding:10px 12px;background:' + bg + ';border-bottom:1px solid #E5E7EB;">' + esc(l.concepto) + '</td>' +
        '<td style="padding:10px 12px;background:' + bg + ';border-bottom:1px solid #E5E7EB;text-align:center;">' + l.cantidad + '</td>' +
        '<td style="padding:10px 12px;background:' + bg + ';border-bottom:1px solid #E5E7EB;text-align:right;">' + eur(l.precio) + '</td>' +
        '<td style="padding:10px 12px;background:' + bg + ';border-bottom:1px solid #E5E7EB;text-align:center;">' + (l.iva > 0 ? l.iva + '%' : 'Exento') + '</td>' +
        '<td style="padding:10px 12px;background:' + bg + ';border-bottom:1px solid #E5E7EB;text-align:right;font-weight:bold;">' + eur(l.subtotal) + '</td>' +
      '</tr>';
  }).join('');

  // Bloque de totales
  var totales = '';
  totales += filaTotal('Base imponible', eur(f.base), false, gris);
  if (f.exenta) {
    totales += filaTotal('IVA', 'Exento', false, gris);
  } else {
    totales += filaTotal('IVA', eur(f.ivaImporte), false, gris);
  }
  if (f.irpfPct > 0) {
    totales += filaTotal('Retención IRPF (' + f.irpfPct + '%)', '-' + eur(f.irpfImporte), false, gris);
  }
  totales += filaTotal('TOTAL', eur(f.total), true, indigo);

  var notaExencion = f.exenta
    ? '<p style="margin:6px 0;font-size:11px;color:' + gris + ';">' + esc(em.texto_exencion || '') + '</p>'
    : '';

  var colegiado = em.num_colegiado
    ? '<div>Nº colegiado/a: ' + esc(em.num_colegiado) + '</div>' : '';

  return '' +
  '<html><head><meta charset="utf-8"></head>' +
  '<body style="font-family:Helvetica,Arial,sans-serif;color:#111827;margin:0;padding:0;">' +
    '<div style="padding:36px 44px;">' +

      // Cabecera índigo
      '<table style="width:100%;border-collapse:collapse;background:' + indigo + ';border-radius:8px;">' +
        '<tr>' +
          '<td style="padding:22px 26px;vertical-align:middle;">' + logo + '</td>' +
          '<td style="padding:22px 26px;text-align:right;vertical-align:middle;color:#ffffff;">' +
            '<div style="font-size:26px;font-weight:bold;letter-spacing:1px;">FACTURA</div>' +
            '<div style="font-size:13px;opacity:0.9;">Nº ' + esc(f.numero) + '</div>' +
            '<div style="font-size:13px;opacity:0.9;">Fecha: ' + fecha + '</div>' +
          '</td>' +
        '</tr>' +
      '</table>' +

      // Emisor / Cliente
      '<table style="width:100%;border-collapse:collapse;margin-top:26px;">' +
        '<tr>' +
          '<td style="width:50%;vertical-align:top;padding-right:14px;">' +
            '<div style="font-size:11px;font-weight:bold;color:' + indigoOsc + ';text-transform:uppercase;letter-spacing:1px;margin-bottom:6px;">Emisor</div>' +
            '<div style="font-weight:bold;font-size:14px;">' + esc(em.nombre) + '</div>' +
            '<div style="font-size:12px;color:' + gris + ';line-height:1.6;">' +
              '<div>NIF: ' + esc(em.nif || '') + '</div>' +
              '<div>' + esc(em.direccion || '') + '</div>' +
              '<div>' + esc((em.cp || '') + ' ' + (em.ciudad || '') + ', ' + (em.provincia || '')) + '</div>' +
              colegiado +
              '<div>' + esc(em.email || '') + (em.telefono ? ' · ' + esc(em.telefono) : '') + '</div>' +
            '</div>' +
          '</td>' +
          '<td style="width:50%;vertical-align:top;padding-left:14px;">' +
            '<div style="font-size:11px;font-weight:bold;color:' + indigoOsc + ';text-transform:uppercase;letter-spacing:1px;margin-bottom:6px;">Cliente</div>' +
            '<div style="font-weight:bold;font-size:14px;">' + esc(cliente.nombre) + '</div>' +
            '<div style="font-size:12px;color:' + gris + ';line-height:1.6;">' +
              '<div>NIF: ' + esc(cliente.nif || '') + '</div>' +
              '<div>' + esc(cliente.direccion || '') + '</div>' +
              '<div>' + esc((cliente.cp || '') + ' ' + (cliente.ciudad || '') + ', ' + (cliente.provincia || '')) + '</div>' +
              (cliente.email ? '<div>' + esc(cliente.email) + '</div>' : '') +
            '</div>' +
          '</td>' +
        '</tr>' +
      '</table>' +

      // Tabla de conceptos
      '<table style="width:100%;border-collapse:collapse;margin-top:28px;font-size:13px;">' +
        '<tr>' +
          '<th style="padding:10px 12px;background:' + indigoOsc + ';color:#fff;text-align:left;">Concepto</th>' +
          '<th style="padding:10px 12px;background:' + indigoOsc + ';color:#fff;text-align:center;width:60px;">Cant.</th>' +
          '<th style="padding:10px 12px;background:' + indigoOsc + ';color:#fff;text-align:right;width:90px;">Precio</th>' +
          '<th style="padding:10px 12px;background:' + indigoOsc + ';color:#fff;text-align:center;width:70px;">IVA</th>' +
          '<th style="padding:10px 12px;background:' + indigoOsc + ';color:#fff;text-align:right;width:100px;">Importe</th>' +
        '</tr>' +
        filas +
      '</table>' +

      // Totales
      '<table style="width:100%;border-collapse:collapse;margin-top:18px;">' +
        '<tr>' +
          '<td style="width:55%;vertical-align:top;padding-top:8px;">' + notaExencion + '</td>' +
          '<td style="width:45%;">' +
            '<table style="width:100%;border-collapse:collapse;">' + totales + '</table>' +
          '</td>' +
        '</tr>' +
      '</table>' +

      // Pago
      '<div style="margin-top:26px;padding:14px 18px;background:' + grisClaro + ';border-radius:8px;font-size:12px;color:#111827;">' +
        '<strong>Forma de pago:</strong> ' + esc(f.metodoPago) +
        (em.iban ? ' &nbsp;·&nbsp; <strong>IBAN:</strong> ' + esc(em.iban) : '') +
        ' &nbsp;·&nbsp; <strong>Estado:</strong> ' + esc(f.estado) +
      '</div>' +

      // Pie / RGPD
      '<div style="margin-top:22px;border-top:1px solid #E5E7EB;padding-top:12px;font-size:10px;color:' + gris + ';line-height:1.5;">' +
        esc(em.aviso_rgpd || '') +
      '</div>' +

    '</div>' +
  '</body></html>';
}

function filaTotal(label, valor, destacado, color) {
  if (destacado) {
    return '<tr>' +
      '<td style="padding:12px 14px;background:' + color + ';color:#fff;font-weight:bold;font-size:15px;">' + esc(label) + '</td>' +
      '<td style="padding:12px 14px;background:' + color + ';color:#fff;font-weight:bold;font-size:15px;text-align:right;">' + esc(valor) + '</td>' +
    '</tr>';
  }
  return '<tr>' +
    '<td style="padding:8px 14px;color:' + color + ';border-bottom:1px solid #E5E7EB;">' + esc(label) + '</td>' +
    '<td style="padding:8px 14px;text-align:right;border-bottom:1px solid #E5E7EB;">' + esc(valor) + '</td>' +
  '</tr>';
}

// ====== HELPERS ======
function eur(n) {
  // Formato español: 1.234,56 €
  var partes = (Number(n) || 0).toFixed(2).split('.');
  var entera = partes[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  return entera + ',' + partes[1] + ' €';
}

function esc(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function limpiaNombre(s) {
  return String(s || 'cliente').replace(/[^\w\sáéíóúñ-]/gi, '').replace(/\s+/g, '_').substring(0, 40);
}

// Permite incluir otros HTML dentro de una plantilla si hiciera falta
function include(nombre) {
  return HtmlService.createHtmlOutputFromFile(nombre).getContent();
}
