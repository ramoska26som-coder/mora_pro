/**
 * ============================================================
 *  MORA PRO — Backend (Google Apps Script)
 *  Control diario de cobro de moras
 * ============================================================
 *  Reglas de robustez aplicadas:
 *   - Todas las columnas se formatean como TEXTO ('@') para que
 *     Sheets no convierta fechas ISO, booleanos ni numeros.
 *   - Escritura SIEMPRE por nombre de columna (nunca indices fijos).
 *   - Lectura con getDisplayValues() -> todo llega como string.
 *   - asegurarColumnas_() agrega columnas nuevas sin perder datos.
 * ============================================================
 */

var HOJAS = {
  SNAPSHOT:  'Mora_Snapshot',
  CLIENTES:  'Clientes',
  GESTIONES: 'Gestiones',
  PROMESAS:  'Promesas',
  USUARIOS:  'Usuarios',
  CONFIG:    'Config',
  HISTORIAL: 'Historial_Mora',
  PLANTILLAS:'Plantillas'
};

var ESQUEMA = {
  'Mora_Snapshot': ['fecha_reporte','cliente_id','num_reporte','cliente','modalidad','fecha_cuota','capital','interes','balance','atraso_dias','cartera'],
  'Clientes':      ['cliente_id','nombre','cartera','modalidad','telefono','primera_aparicion','ultima_aparicion','apariciones','notas'],
  'Gestiones':     ['id','fecha','hora','cliente_id','cliente','cartera','gestor','gestor_nombre','canal','resultado','comentario','atraso_dias','duracion_seg','timestamp'],
  'Promesas':      ['id','fecha_registro','cliente_id','cliente','cartera','gestor','gestor_nombre','fecha_promesa','hora_promesa','monto','comentario','estado','fecha_cierre','nota_cierre'],
  'Usuarios':      ['usuario','nombre','pin','rol','cartera','activo'],
  'Config':        ['clave','valor'],
  'Historial_Mora':['fecha_reporte','cartera','clientes','cuotas','saldo_total','atraso_promedio','atraso_max','subido_por','timestamp'],
  'Plantillas':    ['id','nombre','texto','orden','activo','creado_por','timestamp']
};

/**
 * Plantillas de WhatsApp que se crean la primera vez.
 * Variables disponibles: {nombre} {nombre_completo} {atraso} {cartera}
 * {modalidad} {monto} {fecha_cuota} {empresa} {gestor} {promesa_fecha} {promesa_monto} {hoy}
 */
var PLANTILLAS_DEFAULT = [
  ['Recordatorio amable',
   'Buen dia {nombre}, le saludamos de {empresa}. Le recordamos que tiene {cuotas} cuota(s) pendiente(s) por un total de {saldo}. Nos gustaria ayudarle a ponerse al dia. Cuando podria realizar su pago?'],
  ['Primer aviso',
   'Hola {nombre}, le escribimos de {empresa}. Su cuota mas antigua es del {cuota_vieja} y a la fecha registra {atraso} dias de atraso. Saldo pendiente: {saldo}. Si ya realizo el pago, favor enviarnos el comprobante.'],
  ['Detalle de saldo',
   'Estimado(a) {nombre}, este es el detalle de su cuenta con {empresa}: {cuotas} cuotas pendientes, capital {capital}, interes {interes}, para un saldo total de {saldo}. Quedamos atentos a su pago.'],
  ['Atraso alto',
   'Estimado(a) {nombre}, su cuenta con {empresa} presenta {atraso} dias de atraso y un saldo de {saldo}. Es importante que nos contacte hoy mismo para acordar un plan de pago y evitar cargos adicionales.'],
  ['Abono parcial',
   'Hola {nombre}, entendemos que no siempre se puede pagar todo de una vez. Su saldo es de {saldo} en {cuotas} cuotas. Podemos recibirle un abono parcial esta semana. Cuanto podria abonar?'],
  ['Confirmar promesa',
   'Gracias {nombre}. Queda registrado su compromiso de pago por {promesa_monto} para el {promesa_fecha}. Le enviaremos un recordatorio ese dia. Cualquier cambio, favor avisarnos con anticipacion.'],
  ['Promesa incumplida',
   'Hola {nombre}, no registramos el pago que nos habia confirmado. Su saldo sigue en {saldo} con {atraso} dias de atraso. Podemos reprogramar? Indiquenos una nueva fecha.'],
  ['Solicitar comprobante',
   'Buen dia {nombre}, nos indica que ya realizo su pago. Podria enviarnos la foto del comprobante para aplicarlo a su cuenta? Asi evitamos seguir contactandole. Gracias.'],
  ['No contesta',
   'Hola {nombre}, hemos intentado comunicarnos con usted sin exito. Le escribimos de {empresa} por su saldo pendiente de {saldo}. Por favor devuelvanos el mensaje cuando pueda.']
];

var CONFIG_DEFAULT = [
  ['empresa','Mora Pro'],
  ['meta_gestiones_dia','40'],
  ['dias_historial','60'],
  ['umbral_residual','1'],
  ['canales','Llamada,WhatsApp,SMS,Visita,Correo'],
  ['resultados','Contactado,No contesta,Numero equivocado,Promesa de pago,Se niega a pagar,Ya pago,Buzon,Tercero recibio mensaje']
];

/* ==================== ROUTER ==================== */

function doGet(e) {
  return responder_(ejecutar_(e && e.parameter ? e.parameter : {}));
}

function doPost(e) {
  var p = {};
  try {
    if (e && e.postData && e.postData.contents) p = JSON.parse(e.postData.contents);
  } catch (err) {
    if (e && e.parameter) p = e.parameter;
  }
  return responder_(ejecutar_(p));
}

function responder_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ejecutar_(p) {
  try {
    asegurarHojas_();
    var accion = String(p.accion || 'ping');
    switch (accion) {
      case 'ping':              return { ok: true, version: '1.0', hora: ahora_() };
      case 'login':             return login_(p);
      case 'datos':             return datos_(p);
      case 'subirReporte':      return subirReporte_(p);
      case 'guardarGestion':    return guardarGestion_(p);
      case 'guardarPromesa':    return guardarPromesa_(p);
      case 'cerrarPromesa':     return cerrarPromesa_(p);
      case 'guardarTelefono':   return guardarTelefono_(p);
      case 'guardarUsuario':    return guardarUsuario_(p);
      case 'eliminarUsuario':   return eliminarUsuario_(p);
      case 'guardarConfig':     return guardarConfig_(p);
      case 'guardarPlantilla':  return guardarPlantilla_(p);
      case 'eliminarPlantilla': return eliminarPlantilla_(p);
      case 'fusionarCliente':   return fusionarCliente_(p);
      default:                  return { ok: false, error: 'Accion no reconocida: ' + accion };
    }
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  }
}

/* ==================== ESTRUCTURA ==================== */

function asegurarHojas_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(ESQUEMA).forEach(function (nombre) {
    var sh = ss.getSheetByName(nombre);
    if (!sh) {
      sh = ss.insertSheet(nombre);
      sh.getRange(1, 1, 1, ESQUEMA[nombre].length).setValues([ESQUEMA[nombre]]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, ESQUEMA[nombre].length).setFontWeight('bold');
    }
    asegurarColumnas_(sh, ESQUEMA[nombre]);
    // Todo como texto: evita que Sheets convierta fechas / booleanos / numeros
    sh.getRange(1, 1, sh.getMaxRows(), Math.max(sh.getLastColumn(), ESQUEMA[nombre].length)).setNumberFormat('@');
  });
  asegurarConfigDefault_();
  asegurarUsuarioSemilla_();
  asegurarPlantillasDefault_();
}

function asegurarPlantillasDefault_() {
  var sh = hoja_(HOJAS.PLANTILLAS);
  if (leer_(HOJAS.PLANTILLAS).length) return;
  var filas = PLANTILLAS_DEFAULT.map(function (p, i) {
    return {
      id: 'T' + (i + 1), nombre: p[0], texto: p[1],
      orden: String(i + 1), activo: 'SI', creado_por: 'sistema', timestamp: ahora_()
    };
  });
  agregarFilas_(sh, filas);
}

function asegurarColumnas_(sh, requeridas) {
  var ultCol = Math.max(sh.getLastColumn(), 1);
  var actuales = sh.getRange(1, 1, 1, ultCol).getValues()[0].map(function (x) { return String(x).trim(); });
  var faltantes = requeridas.filter(function (c) { return actuales.indexOf(c) === -1; });
  if (faltantes.length) {
    sh.getRange(1, actuales.length + 1, 1, faltantes.length).setValues([faltantes]).setFontWeight('bold');
  }
}

function asegurarConfigDefault_() {
  var sh = hoja_(HOJAS.CONFIG);
  var actuales = leer_(HOJAS.CONFIG).map(function (r) { return r.clave; });
  CONFIG_DEFAULT.forEach(function (par) {
    if (actuales.indexOf(par[0]) === -1) {
      agregarFila_(sh, { clave: par[0], valor: par[1] });
    }
  });
}

function asegurarUsuarioSemilla_() {
  var filas = leer_(HOJAS.USUARIOS);
  if (!filas.length) {
    agregarFila_(hoja_(HOJAS.USUARIOS), {
      usuario: 'admin', nombre: 'Administrador', pin: '1234',
      rol: 'gerente', cartera: '', activo: 'SI'
    });
  }
}

function hoja_(nombre) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombre);
  if (!sh) throw new Error('Falta la hoja ' + nombre);
  return sh;
}

/* ==================== LECTURA / ESCRITURA ==================== */

function encabezados_(sh) {
  var n = Math.max(sh.getLastColumn(), 1);
  return sh.getRange(1, 1, 1, n).getValues()[0].map(function (x) { return String(x).trim(); });
}

function leer_(nombreHoja) {
  var sh = hoja_(nombreHoja);
  var ultFila = sh.getLastRow();
  if (ultFila < 2) return [];
  var heads = encabezados_(sh);
  var vals = sh.getRange(2, 1, ultFila - 1, heads.length).getDisplayValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var obj = {}; var vacia = true;
    for (var j = 0; j < heads.length; j++) {
      if (!heads[j]) continue;
      var v = String(vals[i][j] == null ? '' : vals[i][j]).trim();
      obj[heads[j]] = v;
      if (v !== '') vacia = false;
    }
    if (!vacia) { obj._fila = i + 2; out.push(obj); }
  }
  return out;
}

function filaDesdeObj_(sh, obj) {
  var heads = encabezados_(sh);
  var fila = [];
  for (var i = 0; i < heads.length; i++) {
    var k = heads[i];
    fila.push(k && obj[k] !== undefined && obj[k] !== null ? String(obj[k]) : '');
  }
  return fila;
}

function agregarFila_(sh, obj) {
  var fila = filaDesdeObj_(sh, obj);
  var r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, fila.length).setNumberFormat('@').setValues([fila]);
  return r;
}

function agregarFilas_(sh, objs) {
  if (!objs.length) return 0;
  var heads = encabezados_(sh);
  var matriz = objs.map(function (o) {
    return heads.map(function (k) {
      return k && o[k] !== undefined && o[k] !== null ? String(o[k]) : '';
    });
  });
  var r = sh.getLastRow() + 1;
  sh.getRange(r, 1, matriz.length, heads.length).setNumberFormat('@').setValues(matriz);
  return matriz.length;
}

function actualizarFila_(sh, numFila, obj) {
  var heads = encabezados_(sh);
  var actuales = sh.getRange(numFila, 1, 1, heads.length).getDisplayValues()[0];
  var fila = heads.map(function (k, i) {
    if (k && obj[k] !== undefined && obj[k] !== null) return String(obj[k]);
    return String(actuales[i] == null ? '' : actuales[i]);
  });
  sh.getRange(numFila, 1, 1, heads.length).setNumberFormat('@').setValues([fila]);
}

/* ==================== UTILIDADES ==================== */

function normNombre_(s) {
  return String(s || '')
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .replace(/[^A-Z0-9 ]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function idCliente_(nombre) {
  var n = normNombre_(nombre);
  if (!n) return '';
  return n.replace(/ /g, '_');
}

function num_(v) {
  if (v === null || v === undefined || v === '') return 0;
  var s = String(v).replace(/[^0-9.,-]/g, '').replace(/,/g, '');
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function hoy_() {
  return Utilities.formatDate(new Date(), 'America/Tegucigalpa', 'yyyy-MM-dd');
}

function ahora_() {
  return Utilities.formatDate(new Date(), 'America/Tegucigalpa', 'yyyy-MM-dd HH:mm:ss');
}

/**
 * Dias entre dos fechas en formato yyyy-MM-dd.
 * Devuelve null si alguna no es una fecha valida.
 */
function diasEntre_(desde, hasta) {
  var a = String(desde || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  var b = String(hasta || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!a || !b) return null;
  var d1 = Date.UTC(+a[1], +a[2] - 1, +a[3]);
  var d2 = Date.UTC(+b[1], +b[2] - 1, +b[3]);
  return Math.round((d2 - d1) / 86400000);
}

/**
 * El archivo de origen trae el atraso con valores invalidos (inf) y con
 * fechas de corte distintas segun el cliente. Por eso siempre se recalcula
 * contra la fecha del reporte, que es el unico dato confiable.
 */
function atrasoDe_(fechaCuota, fechaReporte) {
  var d = diasEntre_(fechaCuota, fechaReporte);
  if (d === null) return '';
  return String(Math.max(d, 0));
}

function nuevoId_(prefijo) {
  return prefijo + '-' + Utilities.formatDate(new Date(), 'America/Tegucigalpa', 'yyyyMMddHHmmss') +
         '-' + Math.floor(Math.random() * 1000);
}

/* ==================== AUTENTICACION ==================== */

function buscarUsuario_(usuario) {
  var u = String(usuario || '').trim().toLowerCase();
  var filas = leer_(HOJAS.USUARIOS);
  for (var i = 0; i < filas.length; i++) {
    if (String(filas[i].usuario || '').trim().toLowerCase() === u) return filas[i];
  }
  return null;
}

function login_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u) return { ok: false, error: 'Usuario no encontrado' };
  if (String(u.activo || '').toUpperCase().indexOf('S') !== 0) {
    return { ok: false, error: 'Usuario inactivo' };
  }
  if (String(u.pin || '').trim() !== String(p.pin || '').trim()) {
    return { ok: false, error: 'PIN incorrecto' };
  }
  return {
    ok: true,
    usuario: {
      usuario: u.usuario, nombre: u.nombre || u.usuario,
      rol: (u.rol || 'gestor').toLowerCase(),
      cartera: u.cartera || ''
    }
  };
}

function carterasDe_(usuario) {
  // Un gestor puede tener varias carteras separadas por coma
  return String(usuario.cartera || '')
    .split(',').map(function (c) { return normNombre_(c); })
    .filter(function (c) { return c; });
}

/* ==================== DATOS ==================== */

function datos_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u) return { ok: false, error: 'Sesion invalida. Volve a iniciar sesion.' };
  var rol = String(u.rol || 'gestor').toLowerCase();
  var esGestor = (rol === 'gestor');
  var misCarteras = carterasDe_(u);

  var cfg = {};
  leer_(HOJAS.CONFIG).forEach(function (r) { cfg[r.clave] = r.valor; });

  var diasHist = num_(cfg.dias_historial) || 60;
  var corte = new Date();
  corte.setDate(corte.getDate() - diasHist);
  var corteStr = Utilities.formatDate(corte, 'America/Tegucigalpa', 'yyyy-MM-dd');

  // --- Snapshot: solo la fecha de reporte mas reciente ---
  var snapAll = leer_(HOJAS.SNAPSHOT);
  var ultimaFecha = '';
  snapAll.forEach(function (r) { if (r.fecha_reporte > ultimaFecha) ultimaFecha = r.fecha_reporte; });
  var snapshot = snapAll.filter(function (r) { return r.fecha_reporte === ultimaFecha; });

  if (esGestor && misCarteras.length) {
    snapshot = snapshot.filter(function (r) {
      return misCarteras.indexOf(normNombre_(r.cartera)) !== -1;
    });
  }

  // --- Gestiones ---
  var gestiones = leer_(HOJAS.GESTIONES).filter(function (r) { return r.fecha >= corteStr; });
  if (esGestor && misCarteras.length) {
    gestiones = gestiones.filter(function (r) {
      return misCarteras.indexOf(normNombre_(r.cartera)) !== -1 ||
             String(r.gestor).toLowerCase() === String(u.usuario).toLowerCase();
    });
  }

  // --- Promesas: todas las pendientes + cerradas recientes ---
  var promesas = leer_(HOJAS.PROMESAS).filter(function (r) {
    return String(r.estado || '').toLowerCase() === 'pendiente' || r.fecha_registro >= corteStr;
  });
  if (esGestor && misCarteras.length) {
    promesas = promesas.filter(function (r) {
      return misCarteras.indexOf(normNombre_(r.cartera)) !== -1 ||
             String(r.gestor).toLowerCase() === String(u.usuario).toLowerCase();
    });
  }

  var clientes = leer_(HOJAS.CLIENTES);
  var historial = leer_(HOJAS.HISTORIAL);
  var plantillas = leer_(HOJAS.PLANTILLAS)
    .filter(function (t) { return String(t.activo || 'SI').toUpperCase().indexOf('S') === 0; })
    .sort(function (a, b) { return num_(a.orden) - num_(b.orden); });

  var salida = {
    ok: true,
    servidor: ahora_(),
    fecha_reporte: ultimaFecha,
    config: cfg,
    usuario: {
      usuario: u.usuario, nombre: u.nombre || u.usuario,
      rol: rol, cartera: u.cartera || ''
    },
    snapshot: snapshot,
    gestiones: gestiones,
    promesas: promesas,
    clientes: clientes,
    historial: historial,
    plantillas: plantillas
  };

  if (rol === 'gerente' || rol === 'supervisor') {
    salida.usuarios = leer_(HOJAS.USUARIOS).map(function (x) {
      return { usuario: x.usuario, nombre: x.nombre, rol: x.rol, cartera: x.cartera, activo: x.activo, pin: (rol === 'gerente' ? x.pin : '****') };
    });
  }
  return salida;
}

/* ==================== SUBIR REPORTE ==================== */

function subirReporte_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u) return { ok: false, error: 'Sesion invalida' };
  var rol = String(u.rol || '').toLowerCase();
  if (rol !== 'gerente' && rol !== 'supervisor') {
    return { ok: false, error: 'Solo gerente o supervisor puede subir el reporte' };
  }

  var filas = p.filas || [];
  var fechaRep = String(p.fecha_reporte || hoy_());
  var esPrimero = !!p.primero;
  var esUltimo  = !!p.ultimo;

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { ok: false, error: 'Otra carga esta en curso. Espera unos segundos.' };

  try {
    var shSnap = hoja_(HOJAS.SNAPSHOT);

    // Primer lote: si ya se habia cargado hoy, borro esas filas y dejo las del dia anterior
    if (esPrimero) {
      var todo = leer_(HOJAS.SNAPSHOT);
      var conservar = todo.filter(function (r) { return r.fecha_reporte !== fechaRep; });
      reescribir_(shSnap, conservar);
    }

    // --- Snapshot: un solo setValues por lote ---
    var aInsertar = filas.filter(function (f) {
      return String(f.cliente || '').trim() !== '';
    }).map(function (f) {
      var fc = String(f.fecha_cuota || '');
      return {
        fecha_reporte: fechaRep,
        cliente_id: idCliente_(f.cliente),
        num_reporte: String(f.num_reporte || ''),
        cliente: String(f.cliente).trim(),
        modalidad: String(f.modalidad || ''),
        fecha_cuota: fc,
        capital: String(num_(f.capital)),
        interes: String(num_(f.interes)),
        balance: String(num_(f.balance)),
        atraso_dias: atrasoDe_(fc, fechaRep),
        cartera: String(f.cartera || '')
      };
    });
    agregarFilas_(shSnap, aInsertar);

    // --- Registro de clientes: se arma en memoria y se escribe de una sola vez ---
    var shCli = hoja_(HOJAS.CLIENTES);
    var clientes = leer_(HOJAS.CLIENTES);
    var idx = {};
    clientes.forEach(function (c) { idx[c.cliente_id] = c; });

    var nuevos = 0;
    filas.forEach(function (f) {
      var nombre = String(f.cliente || '').trim();
      if (!nombre) return;
      var id = idCliente_(nombre);
      var c = idx[id];
      if (c) {
        c.nombre = nombre;
        if (f.cartera)   c.cartera = String(f.cartera);
        if (f.modalidad) c.modalidad = String(f.modalidad);
        if (f.telefono && !c.telefono) c.telefono = String(f.telefono);
        // Solo suma una aparicion la primera vez que se le ve en este reporte
        if (c.ultima_aparicion !== fechaRep) {
          c.apariciones = String(num_(c.apariciones) + 1);
          c.ultima_aparicion = fechaRep;
        }
      } else {
        var nc = {
          cliente_id: id, nombre: nombre,
          cartera: String(f.cartera || ''), modalidad: String(f.modalidad || ''),
          telefono: String(f.telefono || ''),
          primera_aparicion: fechaRep, ultima_aparicion: fechaRep,
          apariciones: '1', notas: ''
        };
        idx[id] = nc; clientes.push(nc); nuevos++;
      }
    });
    reescribir_(shCli, clientes);

    var resp = { ok: true, fecha_reporte: fechaRep, insertadas: aInsertar.length, clientes_nuevos: nuevos };

    // --- Cierre: limpiar reportes viejos y armar el historial del dia ---
    if (esUltimo) {
      var snap = leer_(HOJAS.SNAPSHOT);
      var delDia = [], previos = {}, fechaAnterior = '';
      snap.forEach(function (r) {
        if (r.fecha_reporte !== fechaRep && r.fecha_reporte > fechaAnterior) fechaAnterior = r.fecha_reporte;
      });
      var vistos = {};
      snap.forEach(function (r) {
        if (r.fecha_reporte === fechaRep) { delDia.push(r); vistos[r.cliente_id] = true; }
        else if (r.fecha_reporte === fechaAnterior) { previos[r.cliente_id] = true; }
      });

      var salieron = 0;
      Object.keys(previos).forEach(function (id) { if (!vistos[id]) salieron++; });

      reescribir_(shSnap, delDia);

      var agg = {};
      delDia.forEach(function (r) {
        var cart = r.cartera || 'Sin cartera';
        if (!agg[cart]) agg[cart] = { cuotas: 0, suma: 0, max: 0, saldo: 0, ids: {} };
        var a = num_(r.atraso_dias);
        agg[cart].cuotas++;
        agg[cart].suma += a;
        agg[cart].saldo += num_(r.balance);
        agg[cart].ids[r.cliente_id] = true;
        if (a > agg[cart].max) agg[cart].max = a;
      });

      var shHist = hoja_(HOJAS.HISTORIAL);
      var hist = leer_(HOJAS.HISTORIAL).filter(function (h) { return h.fecha_reporte !== fechaRep; });
      Object.keys(agg).forEach(function (cart) {
        var a = agg[cart];
        hist.push({
          fecha_reporte: fechaRep, cartera: cart,
          clientes: String(Object.keys(a.ids).length),
          cuotas: String(a.cuotas),
          saldo_total: String(Math.round(a.saldo * 100) / 100),
          atraso_promedio: String(Math.round((a.suma / a.cuotas) * 10) / 10),
          atraso_max: String(a.max),
          subido_por: u.usuario, timestamp: ahora_()
        });
      });
      reescribir_(shHist, hist);

      var idsDia = {};
      delDia.forEach(function (r) { idsDia[r.cliente_id] = true; });
      resp.clientes_del_dia = Object.keys(idsDia).length;

      resp.total_del_dia = delDia.length;
      resp.salieron_de_mora = salieron;
      resp.insertadas = delDia.length;
    }

    return resp;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Reescribe el cuerpo de una hoja completo en una sola operacion.
 * Mucho mas rapido y seguro que actualizar fila por fila.
 */
function reescribir_(sh, objs) {
  var heads = encabezados_(sh);
  var ultFila = sh.getLastRow();
  if (ultFila > 1) sh.getRange(2, 1, ultFila - 1, Math.max(sh.getLastColumn(), heads.length)).clearContent();
  if (!objs.length) return;
  var matriz = objs.map(function (o) {
    return heads.map(function (k) {
      return k && o[k] !== undefined && o[k] !== null ? String(o[k]) : '';
    });
  });
  sh.getRange(2, 1, matriz.length, heads.length).setNumberFormat('@').setValues(matriz);
}

/* ==================== GESTIONES ==================== */

function guardarGestion_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u) return { ok: false, error: 'Sesion invalida' };
  if (!p.cliente_id) return { ok: false, error: 'Falta el cliente' };

  var reg = {
    id: nuevoId_('G'),
    fecha: String(p.fecha || hoy_()),
    hora: String(p.hora || Utilities.formatDate(new Date(), 'America/Tegucigalpa', 'HH:mm')),
    cliente_id: String(p.cliente_id),
    cliente: String(p.cliente || ''),
    cartera: String(p.cartera || ''),
    gestor: u.usuario,
    gestor_nombre: u.nombre || u.usuario,
    canal: String(p.canal || ''),
    resultado: String(p.resultado || ''),
    comentario: String(p.comentario || ''),
    atraso_dias: String(p.atraso_dias || ''),
    duracion_seg: String(p.duracion_seg || ''),
    timestamp: ahora_()
  };
  agregarFila_(hoja_(HOJAS.GESTIONES), reg);

  var resp = { ok: true, gestion: reg };

  // Promesa opcional en el mismo guardado
  if (p.promesa && p.promesa.fecha_promesa) {
    var pr = guardarPromesa_({
      usuario: p.usuario,
      cliente_id: p.cliente_id,
      cliente: p.cliente,
      cartera: p.cartera,
      fecha_promesa: p.promesa.fecha_promesa,
      hora_promesa: p.promesa.hora_promesa,
      monto: p.promesa.monto,
      comentario: p.promesa.comentario
    });
    if (pr.ok) resp.promesa = pr.promesa;
  }
  if (p.telefono) guardarTelefono_({ cliente_id: p.cliente_id, telefono: p.telefono });
  return resp;
}

/* ==================== PROMESAS ==================== */

function guardarPromesa_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u) return { ok: false, error: 'Sesion invalida' };
  if (!p.cliente_id) return { ok: false, error: 'Falta el cliente' };
  if (!p.fecha_promesa) return { ok: false, error: 'Falta la fecha de promesa' };

  var reg = {
    id: nuevoId_('P'),
    fecha_registro: hoy_(),
    cliente_id: String(p.cliente_id),
    cliente: String(p.cliente || ''),
    cartera: String(p.cartera || ''),
    gestor: u.usuario,
    gestor_nombre: u.nombre || u.usuario,
    fecha_promesa: String(p.fecha_promesa),
    hora_promesa: String(p.hora_promesa || ''),
    monto: String(num_(p.monto)),
    comentario: String(p.comentario || ''),
    estado: 'Pendiente',
    fecha_cierre: '',
    nota_cierre: ''
  };
  agregarFila_(hoja_(HOJAS.PROMESAS), reg);
  return { ok: true, promesa: reg };
}

function cerrarPromesa_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u) return { ok: false, error: 'Sesion invalida' };
  var sh = hoja_(HOJAS.PROMESAS);
  var filas = leer_(HOJAS.PROMESAS);
  for (var i = 0; i < filas.length; i++) {
    if (filas[i].id === String(p.id)) {
      actualizarFila_(sh, filas[i]._fila, {
        estado: String(p.estado || 'Cumplida'),
        fecha_cierre: hoy_(),
        nota_cierre: String(p.nota_cierre || '')
      });
      return { ok: true };
    }
  }
  return { ok: false, error: 'Promesa no encontrada' };
}

/* ==================== CLIENTES ==================== */

function guardarTelefono_(p) {
  var sh = hoja_(HOJAS.CLIENTES);
  var filas = leer_(HOJAS.CLIENTES);
  for (var i = 0; i < filas.length; i++) {
    if (filas[i].cliente_id === String(p.cliente_id)) {
      var upd = { telefono: String(p.telefono || '') };
      if (p.notas !== undefined) upd.notas = String(p.notas);
      actualizarFila_(sh, filas[i]._fila, upd);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Cliente no encontrado en el registro' };
}

/**
 * Fusiona la bitacora de un cliente mal escrito hacia el ID correcto.
 * Util cuando el reporte trae el nombre con un tipeo distinto.
 */
function fusionarCliente_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u) return { ok: false, error: 'Sesion invalida' };
  var rol = String(u.rol || '').toLowerCase();
  if (rol !== 'gerente' && rol !== 'supervisor') return { ok: false, error: 'Sin permiso' };

  var origen = String(p.origen || '');
  var destino = String(p.destino || '');
  if (!origen || !destino || origen === destino) return { ok: false, error: 'IDs invalidos' };

  var movidas = 0;
  [HOJAS.GESTIONES, HOJAS.PROMESAS].forEach(function (nombre) {
    var sh = hoja_(nombre);
    leer_(nombre).forEach(function (r) {
      if (r.cliente_id === origen) {
        actualizarFila_(sh, r._fila, { cliente_id: destino });
        movidas++;
      }
    });
  });

  var shCli = hoja_(HOJAS.CLIENTES);
  var cli = leer_(HOJAS.CLIENTES);
  for (var i = cli.length - 1; i >= 0; i--) {
    if (cli[i].cliente_id === origen) shCli.deleteRow(cli[i]._fila);
  }
  return { ok: true, registros_movidos: movidas };
}

/* ==================== USUARIOS Y CONFIG ==================== */

function guardarUsuario_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u || String(u.rol).toLowerCase() !== 'gerente') return { ok: false, error: 'Solo el gerente administra usuarios' };

  var sh = hoja_(HOJAS.USUARIOS);
  var filas = leer_(HOJAS.USUARIOS);
  var destino = String(p.datos.usuario || '').trim().toLowerCase();
  if (!destino) return { ok: false, error: 'Falta el nombre de usuario' };

  var datos = {
    usuario: destino,
    nombre: String(p.datos.nombre || ''),
    pin: String(p.datos.pin || ''),
    rol: String(p.datos.rol || 'gestor').toLowerCase(),
    cartera: String(p.datos.cartera || ''),
    activo: String(p.datos.activo || 'SI')
  };

  for (var i = 0; i < filas.length; i++) {
    if (String(filas[i].usuario).trim().toLowerCase() === destino) {
      if (!datos.pin) datos.pin = filas[i].pin;
      actualizarFila_(sh, filas[i]._fila, datos);
      return { ok: true, creado: false };
    }
  }
  if (!datos.pin) return { ok: false, error: 'El usuario nuevo necesita un PIN' };
  agregarFila_(sh, datos);
  return { ok: true, creado: true };
}

function eliminarUsuario_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u || String(u.rol).toLowerCase() !== 'gerente') return { ok: false, error: 'Solo el gerente administra usuarios' };
  if (String(p.destino).toLowerCase() === String(u.usuario).toLowerCase()) {
    return { ok: false, error: 'No podes eliminar tu propio usuario' };
  }
  var sh = hoja_(HOJAS.USUARIOS);
  var filas = leer_(HOJAS.USUARIOS);
  for (var i = filas.length - 1; i >= 0; i--) {
    if (String(filas[i].usuario).toLowerCase() === String(p.destino).toLowerCase()) {
      sh.deleteRow(filas[i]._fila);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Usuario no encontrado' };
}

function guardarConfig_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u) return { ok: false, error: 'Sesion invalida' };
  var rol = String(u.rol).toLowerCase();
  if (rol !== 'gerente' && rol !== 'supervisor') return { ok: false, error: 'Sin permiso' };

  var sh = hoja_(HOJAS.CONFIG);
  var filas = leer_(HOJAS.CONFIG);
  var cambios = p.cambios || {};
  Object.keys(cambios).forEach(function (clave) {
    var encontrada = false;
    for (var i = 0; i < filas.length; i++) {
      if (filas[i].clave === clave) {
        actualizarFila_(sh, filas[i]._fila, { valor: String(cambios[clave]) });
        encontrada = true; break;
      }
    }
    if (!encontrada) agregarFila_(sh, { clave: clave, valor: String(cambios[clave]) });
  });
  return { ok: true };
}

/* ==================== PLANTILLAS DE WHATSAPP ==================== */

function guardarPlantilla_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u) return { ok: false, error: 'Sesion invalida' };
  var rol = String(u.rol || '').toLowerCase();
  if (rol !== 'gerente' && rol !== 'supervisor') {
    return { ok: false, error: 'Solo gerente o supervisor puede editar las plantillas' };
  }
  var nombre = String(p.nombre || '').trim();
  var texto = String(p.texto || '').trim();
  if (!nombre) return { ok: false, error: 'La plantilla necesita un nombre' };
  if (!texto)  return { ok: false, error: 'La plantilla necesita un mensaje' };

  var sh = hoja_(HOJAS.PLANTILLAS);
  var filas = leer_(HOJAS.PLANTILLAS);

  if (p.id) {
    for (var i = 0; i < filas.length; i++) {
      if (filas[i].id === String(p.id)) {
        actualizarFila_(sh, filas[i]._fila, {
          nombre: nombre, texto: texto,
          orden: String(p.orden !== undefined && p.orden !== '' ? p.orden : filas[i].orden),
          activo: String(p.activo || filas[i].activo || 'SI'),
          timestamp: ahora_()
        });
        return { ok: true, creada: false, id: filas[i].id };
      }
    }
    return { ok: false, error: 'Plantilla no encontrada' };
  }

  var maxOrden = 0;
  filas.forEach(function (f) { if (num_(f.orden) > maxOrden) maxOrden = num_(f.orden); });
  var reg = {
    id: nuevoId_('T'), nombre: nombre, texto: texto,
    orden: String(maxOrden + 1), activo: String(p.activo || 'SI'),
    creado_por: u.usuario, timestamp: ahora_()
  };
  agregarFila_(sh, reg);
  return { ok: true, creada: true, plantilla: reg };
}

function eliminarPlantilla_(p) {
  var u = buscarUsuario_(p.usuario);
  if (!u) return { ok: false, error: 'Sesion invalida' };
  var rol = String(u.rol || '').toLowerCase();
  if (rol !== 'gerente' && rol !== 'supervisor') {
    return { ok: false, error: 'Solo gerente o supervisor puede editar las plantillas' };
  }
  var sh = hoja_(HOJAS.PLANTILLAS);
  var filas = leer_(HOJAS.PLANTILLAS);
  for (var i = filas.length - 1; i >= 0; i--) {
    if (filas[i].id === String(p.id)) { sh.deleteRow(filas[i]._fila); return { ok: true }; }
  }
  return { ok: false, error: 'Plantilla no encontrada' };
}

/* ==================== MENU EN LA HOJA ==================== */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Mora Pro')
    .addItem('Crear / reparar hojas', 'asegurarHojas_')
    .addItem('Cerrar promesas vencidas', 'marcarPromesasVencidas')
    .addToUi();
}

/**
 * Marca como Incumplida toda promesa Pendiente cuya fecha ya paso.
 * Se puede programar como trigger diario.
 */
function marcarPromesasVencidas() {
  asegurarHojas_();
  var sh = hoja_(HOJAS.PROMESAS);
  var filas = leer_(HOJAS.PROMESAS);
  var h = hoy_();
  var n = 0;
  filas.forEach(function (r) {
    if (String(r.estado).toLowerCase() === 'pendiente' && r.fecha_promesa && r.fecha_promesa < h) {
      actualizarFila_(sh, r._fila, { estado: 'Incumplida', fecha_cierre: h, nota_cierre: 'Vencida automaticamente' });
      n++;
    }
  });
  return n;
}
