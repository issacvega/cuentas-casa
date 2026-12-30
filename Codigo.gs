// =====================================================================
// Cuentas Casa – Puente entre la app y el Sheet
// Fase 8: + avisos de pago que insisten (app y Telegram)
// Fase 7: + más rápido (caché y medición), registros sin internet sin duplicar, editar categorías
// =====================================================================
const SS = SpreadsheetApp.getActive();
// Versión del puente: súbela en cada entrega. La app la compara con la de GitHub para avisar.
const VERSION_PUENTE = 7;
const URL_CODIGO_ = 'https://raw.githubusercontent.com/issacvega/cuentas-casa/main/Codigo.gs';
const TZ = SS.getSpreadsheetTimeZone();

// Velocidad: dentro de una consulta (GET) cada hoja se lee una sola vez,
// y la respuesta se recuerda unos minutos mientras nadie registre nada.
let MEMO_ = null;          // hojas ya leídas en esta consulta
const TIEMPOS_ = {};       // ms por hoja leída (para la medición)
const CACHEABLES_ = { inicio: 1, listas: 1, registros: 1, cuentas: 1, presupuesto: 1 };
const DURACION_CACHE_ = 180; // segundos

function doGet(e) {
  MEMO_ = {};
  return responder_(e.parameter || {}, false);
}

function doPost(e) {
  let cuerpo = {};
  try { cuerpo = JSON.parse(e.postData.contents || '{}'); } catch (err) {}
  MEMO_ = null;
  return responder_(Object.assign({}, e.parameter || {}, cuerpo), true);
}

// Versión de los datos: cambia cada vez que alguien guarda algo, y así la caché vieja ya no se usa
function versionDatos_() {
  const c = CacheService.getScriptCache();
  let v = c.get('ver');
  if (!v) { v = Utilities.getUuid().slice(0, 8); c.put('ver', v, 21600); }
  return v;
}
function datosCambiaron_() {
  CacheService.getScriptCache().put('ver', Utilities.getUuid().slice(0, 8), 21600);
}

function responder_(p, esEscritura) {
  const t0 = Date.now();
  let salida, claveCache = null;
  try {
    const clave0 = PropertiesService.getScriptProperties().getProperty('CLAVE');
    if (clave0 && p.clave === clave0 && !esEscritura && CACHEABLES_[p.accion] && p.fresco !== '1') {
      claveCache = ['r', versionDatos_(), Utilities.formatDate(new Date(), TZ, 'yyyyMMdd'), p.accion, p.mes || '', p.dias || ''].join('_');
      const guardada = CacheService.getScriptCache().get(claveCache);
      if (guardada) {
        const r = JSON.parse(guardada);
        r._ms = Date.now() - t0; r._cache = true;
        return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
      }
    }
  } catch (err) { claveCache = null; }
  try {
    const clave = PropertiesService.getScriptProperties().getProperty('CLAVE');
    if (!clave || p.clave !== clave) {
      salida = { ok: false, error: 'Clave incorrecta' };
    } else {
      try { migrarSiHaceFalta_(); } catch (e) { Logger.log('Migración: ' + e); }
      switch (p.accion) {
        case 'ping': salida = { ok: true, data: ping_() }; break;
        case 'version': salida = { ok: true, data: { version: VERSION_PUENTE, sheet: Number(PropertiesService.getScriptProperties().getProperty('VERSION_SHEET') || 0) } }; break;
        case 'inicio': salida = { ok: true, data: inicio_(p) }; break;
        case 'listas': salida = { ok: true, data: listas_() }; break;
        case 'guardar': salida = { ok: true, data: guardar_(p) }; break;
        case 'registros': salida = { ok: true, data: registros_(p) }; break;
        case 'editar': salida = { ok: true, data: editar_(p) }; break;
        case 'borrar': salida = { ok: true, data: borrar_(p) }; break;
        case 'cuentas': salida = { ok: true, data: cuentas_(p) }; break;
        case 'guardarCuenta': salida = { ok: true, data: guardarCuenta_(p) }; break;
        case 'moverCuenta': salida = { ok: true, data: moverCuenta_(p) }; break;
        case 'estadoCuenta': salida = { ok: true, data: estadoCuenta_(p) }; break;
        case 'presupuesto': salida = { ok: true, data: presupuesto_(p) }; break;
        case 'guardarPlan': salida = { ok: true, data: guardarPlan_(p) }; break;
        case 'moverPresupuesto': salida = { ok: true, data: moverPresupuesto_(p) }; break;
        case 'ajustarIngreso': salida = { ok: true, data: ajustarIngreso_(p) }; break;
        case 'guardarPresupuesto': case 'guardarMeta': throw new Error('Actualiza la app: el presupuesto ahora se planea mes a mes');
        case 'guardarCategoria': salida = { ok: true, data: guardarCategoria_(p) }; break;
        case 'guardarRecurrente': salida = { ok: true, data: guardarRecurrente_(p) }; break;
        case 'programarCargos': salida = { ok: true, data: programarCargos_(hoy_(), String(p.quien || '')) }; break;
        case 'avisos': salida = { ok: true, data: avisos_() }; break;
        case 'guardarAviso': salida = { ok: true, data: guardarAviso_(p) }; break;
        case 'avisoHecho': salida = { ok: true, data: avisoHecho_(p.avisoClave, p.quien) }; break;
        case 'telegramCodigo': salida = { ok: true, data: telegramCodigo_(p) }; break;
        case 'telegramPrueba': salida = { ok: true, data: telegramPrueba_() }; break;
        case 'guardarConfAvisos': salida = { ok: true, data: guardarConfAvisos_(p) }; break;
        case 'telegramQuitar': salida = { ok: true, data: telegramQuitar_(p) }; break;
        default: salida = { ok: false, error: 'Acción desconocida: ' + p.accion };
      }
    }
  } catch (err) {
    salida = { ok: false, error: String(err && err.stack || err) };
  }
  if (esEscritura && salida.ok) datosCambiaron_();
  const texto = JSON.stringify(salida);
  if (claveCache && salida.ok && texto.length < 90000) {
    try { CacheService.getScriptCache().put(claveCache, texto, DURACION_CACHE_); } catch (err) {}
  }
  salida._ms = Date.now() - t0;
  salida._t = TIEMPOS_;
  return ContentService.createTextOutput(JSON.stringify(salida))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------------
// Utilidades
// ---------------------------------------------------------------------

// Lee una hoja completa como lista de objetos { encabezado: valor }
function tabla_(nombre) {
  if (MEMO_ && MEMO_[nombre]) return MEMO_[nombre];
  const t = Date.now();
  const hoja = SS.getSheetByName(nombre);
  if (!hoja) throw new Error('No existe la hoja ' + nombre);
  const datos = hoja.getDataRange().getValues();
  TIEMPOS_[nombre] = (TIEMPOS_[nombre] || 0) + (Date.now() - t);
  const enc = datos.shift().map(String);
  const filas = datos
    .filter((f) => f.some((v) => v !== '' && v !== null))
    .map((f) => {
      const o = {};
      enc.forEach((h, i) => { if (h) o[h] = f[i]; });
      return o;
    });
  if (MEMO_) MEMO_[nombre] = filas;
  return filas;
}

// Cuántas cuentas y categorías activas hay (para la pantalla de primeros pasos de la app)
function configurado_() {
  const ctas = tablaOpc_('Cuentas').filter((c) => String(c['Nombre'] || '').trim() && c['Activa'] === 'Sí');
  const cats = tablaOpc_('Categorías').filter((c) => String(c['Nombre'] || '').trim() && c['Activa'] === 'Sí');
  return {
    cuentas: ctas.length,
    gastos: cats.filter((c) => c['Tipo'] === 'Gasto').length,
    ingresos: cats.filter((c) => c['Tipo'] === 'Ingreso').length
  };
}

// Igual que tabla_, pero si la hoja no existe regresa una lista vacía
function tablaOpc_(nombre) {
  return SS.getSheetByName(nombre) ? tabla_(nombre) : [];
}

const esFecha_ = (v) => v instanceof Date && !isNaN(v);
const num_ = (v) => (typeof v === 'number' ? v : Number(v) || 0);
const txtFecha_ = (d) => (esFecha_(d) ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : null);
const r2_ = (n) => Math.round(n * 100) / 100;

function hoy_() {
  const s = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd').split('-').map(Number);
  return new Date(s[0], s[1] - 1, s[2]);
}

function mismoMes_(d, y, m) {
  return esFecha_(d) && d.getFullYear() === y && d.getMonth() === m;
}

// Cuántos meses hay entre el mes de una fecha y (y, m). 0 = mismo mes.
function mesesEntre_(d, y, m) {
  return (y - d.getFullYear()) * 12 + (m - d.getMonth());
}

// Configuración de la app (hoja Parámetros). Todo tiene un valor por omisión.
function config_() {
  const params = {};
  tabla_('Parámetros').forEach((x) => { if (x['Parámetro']) params[String(x['Parámetro']).trim()] = x['Valor']; });
  let personas = String(params['Personas de la app'] || '').split(';').map((t) => t.trim()).filter(Boolean).map((t) => {
    const i = t.indexOf('=');
    return i > 0 ? { nombre: t.slice(0, i).trim(), correo: t.slice(i + 1).trim().toLowerCase() } : { nombre: t.split('@')[0], correo: t.toLowerCase() };
  });
  if (!personas.length) {
    // Sin configurar: quienes aparecen en "Registrado por"
    const vistos = {};
    ['Gastos', 'Ingresos', 'Movimientos'].forEach((h) => tabla_(h).forEach((f) => {
      const c = String(f['Registrado por'] || '').trim().toLowerCase();
      if (c) vistos[c] = (vistos[c] || 0) + 1;
    }));
    personas = Object.keys(vistos).sort((a, b) => vistos[b] - vistos[a]).map((c) => {
      const n = c.split('@')[0].split(/[._\d]/)[0];
      return { nombre: n.charAt(0).toUpperCase() + n.slice(1), correo: c };
    });
  }
  const saludo = String(params['Saludo de la app'] || '').trim() || personas.map((x) => x.nombre).join(' y ');
  return { saludo: saludo, personas: personas };
}

// ---------------------------------------------------------------------
// Acciones
// ---------------------------------------------------------------------

function ping_() {
  const hoja = SS.getSheetByName('Dashboard');
  const [enc, val] = hoja.getRange(1, 1, 2, hoja.getLastColumn()).getValues();
  const dash = {};
  enc.forEach((h, i) => dash[h] = val[i]);
  return { hora: new Date().toISOString(), dashboard: dash };
}

// Meses que se pueden ver en el Inicio: desde la fecha de inicio hasta el mes actual
function mesesInicio_(hoy) {
  const ini = tabla_('Parámetros').find((x) => x['Parámetro'] === 'Fecha de inicio');
  const fi = ini && esFecha_(ini['Valor']) ? ini['Valor'] : hoy;
  const r = [];
  for (let d = new Date(fi.getFullYear(), fi.getMonth(), 1); d <= hoy && r.length < 120; d = new Date(d.getFullYear(), d.getMonth() + 1, 1)) r.push(claveMes_(d));
  return { lista: r, primero: new Date(fi.getFullYear(), fi.getMonth(), 1) };
}

function inicio_(p) {
  p = p || {};
  const hoy = hoy_();
  const dash = tabla_('Dashboard')[0];
  const pedido = mesDeTexto_(p.mes);
  // Un mes que ya pasó (y que no es el que muestra el Dashboard): resumen de cómo cerró
  if (pedido && pedido < new Date(hoy.getFullYear(), hoy.getMonth(), 1) && !(esFecha_(dash['Mes']) && claveMes_(dash['Mes']) === claveMes_(pedido))) {
    return inicioPasado_(pedido, hoy);
  }
  const mes = dash['Mes'];
  const y = mes.getFullYear(), m = mes.getMonth();
  const diasMes = new Date(y, m + 1, 0).getDate();
  const esMesActual = mismoMes_(hoy, y, m);
  const mesCerrado = hoy > new Date(y, m + 1, 0);
  const diaMes = esMesActual ? hoy.getDate() : (mesCerrado ? diasMes : 0);

  // Categorías: fija o variable
  const tipoCat = {};
  tabla_('Categorías').forEach((c) => { tipoCat[c['Nombre']] = c['Fija o variable']; });

  // Presupuesto del mes (lo que ve el Dashboard)
  const pres = tabla_('Presupuesto del mes');
  const gastosPres = pres.filter((p) => p['Tipo'] === 'Gasto');
  const ingresosPres = pres.filter((p) => p['Tipo'] === 'Ingreso');

  // Gastos: programados (fecha futura dentro del mes), ritmo diario y MSI
  const gastos = tabla_('Gastos').filter((g) => esFecha_(g['Fecha']) && g['Descripción'] !== '');
  const programado = { Fija: 0, Variable: 0, Apartado: 0 };
  const ritmoActual = new Array(diasMes).fill(0);
  const pm = new Date(y, m - 1, 1);
  const diasPrev = new Date(y, m, 0).getDate();
  const ritmoPrev = new Array(diasPrev).fill(0);
  const msi = [];

  gastos.forEach((g) => {
    const f = g['Fecha'];
    const n = Math.max(1, num_(g['Meses']));
    const cuota = num_(g['Importe']) / n;
    const fv = tipoCat[g['Categoría']] || 'Variable';

    // Programado: registrado para este mes con fecha posterior a hoy
    if (mismoMes_(f, y, m) && f > hoy) programado[fv] = (programado[fv] || 0) + cuota;

    // Ritmo: gasto variable acumulado por día (las mensualidades MSI de compras
    // anteriores cuentan el día 1)
    if (fv === 'Variable') {
      const kA = mesesEntre_(f, y, m);
      if (kA >= 0 && kA < n) ritmoActual[kA === 0 ? f.getDate() - 1 : 0] += cuota;
      const kP = mesesEntre_(f, pm.getFullYear(), pm.getMonth());
      if (kP >= 0 && kP < n) ritmoPrev[kP === 0 ? f.getDate() - 1 : 0] += cuota;
    }

    // MSI: mensualidad que cae en este mes
    if (n > 1) {
      const k = mesesEntre_(f, y, m) + 1; // número de mensualidad de este mes
      if (k >= 1 && k <= n) {
        msi.push({
          desc: String(g['Descripción']), cuenta: String(g['Cuenta']).replace(/^TDC /, ''),
          cuota: r2_(cuota), n: n, k: k, pendiente: r2_(cuota * (n - k)),
          termina: txtFecha_(new Date(f.getFullYear(), f.getMonth() + n - 1, 1))
        });
      }
    }
  });

  const acumular = (a, hasta) => {
    let t = 0;
    return a.slice(0, hasta).map((v) => r2_(t += v));
  };

  // Cómo vamos
  const sumaPres = (fv, campo) => gastosPres
    .filter((p) => p['Fija o variable'] === fv)
    .reduce((t, p) => t + num_(p[campo]), 0);
  const realFijo = sumaPres('Fija', 'Real'), realVar = sumaPres('Variable', 'Real');
  const comoVamos = {
    ingresos: { plan: num_(dash['Ingreso esperado']), real: num_(dash['Ingreso recibido']) },
    fijo: { plan: sumaPres('Fija', 'Presupuesto'), real: realFijo, programado: r2_(programado.Fija), pagado: r2_(realFijo - programado.Fija) },
    variable: { plan: sumaPres('Variable', 'Presupuesto'), real: realVar, programado: r2_(programado.Variable), pagado: r2_(realVar - programado.Variable) }
  };

  // Cierre estimado: disponible + ingresos extra al plan − lo que queda del presupuesto variable
  const extra = ingresosPres.reduce((t, p) => t + Math.max(0, num_(p['Real']) - num_(p['Presupuesto'])), 0);
  const quedaVar = Math.max(0, num_(dash['Presupuesto variable']) - num_(dash['Gasto variable']));
  const cierre = mesCerrado ? num_(dash['Disponible']) : num_(dash['Disponible']) + extra - quedaVar;

  // Alertas: categorías donde se pasaron
  const alertas = gastosPres
    .filter((p) => p['Fija o variable'] !== 'Apartado' && num_(p['Real']) > num_(p['Presupuesto']) + 0.5)
    .map((p) => ({ cat: p['Categoría'], plan: num_(p['Presupuesto']), real: r2_(num_(p['Real'])) }))
    .sort((a, b) => (b.real - b.plan) - (a.real - a.plan));

  // Dona: gasto del mes por categoría
  const porCat = gastosPres
    .filter((p) => num_(p['Real']) > 0)
    .map((p) => ({ cat: p['Categoría'], real: r2_(num_(p['Real'])) }))
    .sort((a, b) => b.real - a.real);

  // Cuentas: saldos rápidos y próximos pagos
  const saldos = tabla_('Saldos').filter((s) => s['Activa'] === 'Sí');
  const saldoDe = (nombre) => num_((saldos.find((s) => s['Cuenta'] === nombre) || {})['Saldo o deuda']);
  const pagos = [];
  saldos.forEach((s) => {
    if (s['Tipo'] === 'TDC' && esFecha_(s['Fecha límite de pago']) && num_(s['Pago pendiente']) > 0.5) {
      pagos.push({ cuenta: s['Cuenta'], fecha: txtFecha_(s['Fecha límite de pago']), monto: r2_(num_(s['Pago pendiente'])), tipo: 'TDC', estado: num_(s['Pago del estado de cuenta']) > 0 });
    }
    if ((s['Tipo'] === 'Crédito' || s['Tipo'] === 'Por pagar') && esFecha_(s['Próximo pago']) && num_(s['Saldo o deuda']) > 0.5) {
      pagos.push({ cuenta: s['Cuenta'], fecha: txtFecha_(s['Próximo pago']), monto: r2_(Math.min(num_(s['Monto del pago']), num_(s['Saldo o deuda']))), tipo: s['Tipo'] });
    }
  });
  try {
    const hechosT = hechos_();
    transferenciasMes_(hoy).forEach((t) => { if (!hechosT[t.clave]) pagos.push({ cuenta: t.nombre, fecha: t.fecha, monto: t.monto, tipo: 'Transferencia', parte: t.parte, partes: t.partes, ahorro: !!t.ahorro }); });
  } catch (e) {}
  pagos.sort((a, b) => (a.fecha < b.fecha ? -1 : 1));

  // Saldos que salen en el Inicio: columna "Mostrar en Inicio" de Cuentas (o los 2 débitos con más saldo)
  const marcadas = tabla_('Cuentas').filter((c) => c['Activa'] === 'Sí' && c['Mostrar en Inicio'] === 'Sí').map((c) => String(c['Nombre']));
  const enInicio = (marcadas.length ? marcadas : saldos.filter((s) => s['Tipo'] === 'Débito').sort((a, b) => num_(b['Saldo o deuda']) - num_(a['Saldo o deuda'])).slice(0, 2).map((s) => String(s['Cuenta'])))
    .map((n) => ({ nombre: n, saldo: r2_(saldoDe(n)), tipo: (saldos.find((s) => s['Cuenta'] === n) || {})['Tipo'] || '' }));
  const cuentasRapidas = {
    inicio: enInicio,
    porCobrar: r2_(saldos.filter((s) => s['Tipo'] === 'Por cobrar').reduce((t, s) => t + num_(s['Saldo o deuda']), 0)),
    deudaTarjetas: r2_(saldos.filter((s) => s['Tipo'] === 'TDC').reduce((t, s) => t + num_(s['Saldo o deuda']), 0))
  };

  // MSI: totales
  msi.sort((a, b) => b.pendiente - a.pendiente || b.cuota - a.cuota);
  const siguen = msi.filter((x) => x.k < x.n);
  const resumenMsi = {
    pendiente: r2_(siguen.reduce((t, x) => t + x.pendiente, 0)),
    mensualSiguiente: r2_(siguen.reduce((t, x) => t + x.cuota, 0)),
    terminanSiguiente: siguen.filter((x) => x.k + 1 === x.n).length,
    mensualDespues: r2_(siguen.filter((x) => x.k + 1 < x.n).reduce((t, x) => t + x.cuota, 0)),
    lista: siguen
  };

  return {
    saludo: config_().saludo, version: VERSION_PUENTE,
    hoy: txtFecha_(hoy), mes: txtFecha_(mes), diaMes: diaMes, diasMes: diasMes,
    esMesActual: esMesActual, mesCerrado: mesCerrado,
    disponible: r2_(num_(dash['Disponible'])), cierre: r2_(cierre),
    pctVar: num_(dash['% del presupuesto variable usado']), pctMes: num_(dash['% del mes transcurrido']),
    comoVamos: comoVamos, alertas: alertas, porCat: porCat,
    ritmo: { actual: acumular(ritmoActual, esMesActual ? hoy.getDate() : diasMes), anterior: acumular(ritmoPrev, diasPrev), diasMes: diasMes, presupuesto: num_(dash['Presupuesto variable']) },
    pagos: pagos.slice(0, 8), cuentas: cuentasRapidas, msi: resumenMsi,
    meses: mesesInicio_(hoy).lista,
    faltanCargos: esMesActual ? cargosFaltantes_(hoy).length : 0,
    apartados: esMesActual ? (function () { try { return resumenApartados_(hoy); } catch (e) { return null; } })() : null,
    planeacion: (function () { try { return estadoPlan_(hoy); } catch (e) { return null; } })(),
    // Primeros pasos: si faltan cuentas o categorías, la app pide darlas de alta antes de planear
    config: configurado_(),
    avisos: (function () { try { return avisosPendientes_(hoy); } catch (e) { return []; } })()
  };
}

// Gastos de un mes cualquiera: ritmo del gasto variable (con el mes anterior) y MSI que cayeron
function gastosDelMes_(y, m, tipoCat, primerMes) {
  const diasMes = new Date(y, m + 1, 0).getDate();
  const pm = new Date(y, m - 1, 1);
  const diasPrev = new Date(y, m, 0).getDate();
  const ritmoActual = new Array(diasMes).fill(0), ritmoPrev = new Array(diasPrev).fill(0);
  const msi = [];
  tabla_('Gastos').forEach((g) => {
    const f = g['Fecha'];
    if (!esFecha_(f) || g['Descripción'] === '') return;
    const n = Math.max(1, num_(g['Meses']));
    const cuota = num_(g['Importe']) / n;
    if ((tipoCat[g['Categoría']] || 'Variable') === 'Variable') {
      const kA = mesesEntre_(f, y, m);
      if (kA >= 0 && kA < n) ritmoActual[kA === 0 ? f.getDate() - 1 : 0] += cuota;
      const kP = mesesEntre_(f, pm.getFullYear(), pm.getMonth());
      if (kP >= 0 && kP < n) ritmoPrev[kP === 0 ? f.getDate() - 1 : 0] += cuota;
    }
    if (n > 1) {
      const k = mesesEntre_(f, y, m) + 1;
      if (k >= 1 && k <= n) msi.push({ desc: String(g['Descripción']), cuenta: String(g['Cuenta']).replace(/^TDC /, ''), cuota: r2_(cuota), n: n, k: k, cat: String(g['Categoría'] || '') });
    }
  });
  const acumular = (a) => { let t = 0; return a.map((v) => r2_(t += v)); };
  msi.sort((a, b) => b.cuota - a.cuota);
  return {
    diasMes: diasMes,
    ritmoActual: acumular(ritmoActual),
    // Si el mes anterior es antes de que empezaran a registrar, no hay con qué comparar
    ritmoPrev: pm < primerMes ? [] : acumular(ritmoPrev),
    msi: msi
  };
}

// Inicio de un mes que ya cerró: sale de Resumen mensual, Presupuesto por mes y Real por mes
function inicioPasado_(M, hoy) {
  const y = M.getFullYear(), m = M.getMonth();
  const meses = mesesInicio_(hoy);
  if (M < meses.primero) throw new Error('Ese mes es antes de que empezaran a registrar');
  const res = tabla_('Resumen mensual').find((r) => esFecha_(r['Mes']) && r['Mes'].getFullYear() === y && r['Mes'].getMonth() === m);
  if (!res) throw new Error('No encontré ese mes en el Resumen mensual');

  const colDe = (enc) => enc.findIndex((v) => esFecha_(v) && v.getFullYear() === y && v.getMonth() === m);
  const pmv = SS.getSheetByName('Presupuesto por mes').getDataRange().getValues();
  const rmv = SS.getSheetByName('Real por mes').getDataRange().getValues();
  const cP = colDe(pmv[0]), cR = colDe(rmv[0]);
  const realDe = {};
  rmv.slice(1).forEach((f) => { if (f[0]) realDe[f[0]] = cR >= 0 ? num_(f[cR]) : 0; });

  const tipoCat = {};
  tabla_('Categorías').forEach((c) => { tipoCat[c['Nombre']] = c['Fija o variable']; });

  // Por categoría de gasto: plan y real del mes
  const cats = pmv.slice(1).filter((f) => f[0] && f[1] === 'Gasto').map((f) => ({
    cat: String(f[0]), fv: f[2] || tipoCat[f[0]] || 'Variable', plan: r2_(cP >= 0 ? num_(f[cP]) : 0), real: r2_(realDe[f[0]] || 0)
  }));
  const suma = (fv, campo) => r2_(cats.filter((c) => c.fv === fv).reduce((t, c) => t + c[campo], 0));
  const fijo = { plan: suma('Fija', 'plan'), real: suma('Fija', 'real') };
  const variable = { plan: suma('Variable', 'plan'), real: suma('Variable', 'real') };
  fijo.pagado = fijo.real; fijo.programado = 0; variable.pagado = variable.real; variable.programado = 0;

  const alertas = cats.filter((c) => c.fv !== 'Apartado' && c.real > c.plan + 0.5)
    .map((c) => ({ cat: c.cat, plan: c.plan, real: c.real })).sort((a, b) => (b.real - b.plan) - (a.real - a.plan));
  const sobras = cats.filter((c) => c.fv !== 'Apartado' && c.plan - c.real > 0.5)
    .map((c) => ({ cat: c.cat, plan: c.plan, real: c.real })).sort((a, b) => (b.plan - b.real) - (a.plan - a.real));
  const porCat = cats.filter((c) => c.real > 0).map((c) => ({ cat: c.cat, real: c.real })).sort((a, b) => b.real - a.real);

  const gm = gastosDelMes_(y, m, tipoCat, meses.primero);
  const ingreso = r2_(num_(res['Ingreso real']));
  const cierre = {
    resultado: r2_(num_(res['Resultado real del mes'])),
    ingresos: ingreso,
    gastoFijo: r2_(num_(res['Gasto fijo real'])),
    gastoVariable: r2_(num_(res['Gasto variable real'])),
    creditos: r2_(num_(res['Pagos reales a créditos y deudas'])),
    ahorro: r2_(num_(res['Depósitos a ahorro']) - num_(res['Retiros y gastos de ahorro'])),
    prestamos: r2_(num_(res['Préstamos recibidos'])),
    terceros: r2_(num_(res['Cobro menos préstamos a terceros']))
  };

  return {
    pasado: true,
    saludo: config_().saludo,
    hoy: txtFecha_(hoy), mes: txtFecha_(M), diaMes: gm.diasMes, diasMes: gm.diasMes,
    esMesActual: false, mesCerrado: true,
    cierre: cierre,
    pctVar: variable.plan > 0 ? variable.real / variable.plan : 0, pctMes: 1,
    comoVamos: { ingresos: { plan: r2_(num_(res['Ingreso esperado'])), real: ingreso }, fijo: fijo, variable: variable },
    alertas: alertas, sobras: sobras, porCat: porCat,
    ritmo: { actual: gm.ritmoActual, anterior: gm.ritmoPrev, diasMes: gm.diasMes, presupuesto: variable.plan },
    msi: { total: r2_(gm.msi.reduce((t, x) => t + x.cuota, 0)), lista: gm.msi },
    meses: meses.lista
  };
}

// ---------------------------------------------------------------------
// Fase 2: listas para el formulario y guardar registros
// ---------------------------------------------------------------------

function listas_() {
  const hoy = hoy_();

  // Presupuesto del mes por categoría (plan y real)
  const pres = {};
  tabla_('Presupuesto del mes').forEach((p) => { pres[p['Categoría']] = { plan: num_(p['Presupuesto']), real: num_(p['Real']) }; });

  const categorias = tabla_('Categorías')
    .filter((c) => c['Activa'] === 'Sí' && c['Nombre'])
    .map((c) => ({
      nombre: String(c['Nombre']), tipo: c['Tipo'], fv: c['Fija o variable'] || '',
      plan: r2_((pres[c['Nombre']] || {}).plan || 0), real: r2_((pres[c['Nombre']] || {}).real || 0)
    }));

  // Tarjetas que se pueden sugerir como "tarjeta del día": columna "Sugerir como tarjeta del día" de Cuentas.
  // Si nadie la ha llenado, se consideran todas las tarjetas.
  const cfgCuentas = tabla_('Cuentas');
  const conSugerir = cfgCuentas.filter((c) => c['Tipo'] === 'TDC' && (c['Sugerir como tarjeta del día'] === 'Sí' || c['Sugerir como tarjeta del día'] === 'No'));
  const sugerible = (n) => !conSugerir.length || (cfgCuentas.find((c) => c['Nombre'] === n) || {})['Sugerir como tarjeta del día'] === 'Sí';
  const ahorroMensual = {}, conRend = {};
  cfgCuentas.forEach((c) => { ahorroMensual[c['Nombre']] = num_(c['Ahorro mensual']); conRend[c['Nombre']] = c['Genera rendimientos'] === 'Sí'; });

  // Cuentas con su saldo y, si aplica, su próximo pago
  const cuentas = tabla_('Saldos')
    .filter((s) => s['Activa'] === 'Sí' && s['Cuenta'])
    .map((s) => {
      const c = { nombre: String(s['Cuenta']), tipo: s['Tipo'], saldo: r2_(num_(s['Saldo o deuda'])), ahorroMensual: ahorroMensual[s['Cuenta']] || 0 };
      if (conRend[s['Cuenta']]) c.rendimientos = true;
      if (s['Tipo'] === 'TDC') {
        c.pago = r2_(num_(s['Pago pendiente']));
        c.fechaPago = txtFecha_(s['Fecha límite de pago']);
        const corte = num_(s['Día de corte']), diaPago = num_(s['Día de pago']);
        if (corte && diaPago && sugerible(c.nombre)) {
          // Si compras hoy, ¿cuándo lo pagas sin intereses?
          let fc = new Date(hoy.getFullYear(), hoy.getMonth(), corte);
          if (hoy.getDate() > corte) fc = new Date(hoy.getFullYear(), hoy.getMonth() + 1, corte);
          const fp = new Date(fc.getFullYear(), fc.getMonth() + (diaPago <= corte ? 1 : 0), diaPago);
          c.pagasHasta = txtFecha_(fp);
          c.diasFinanciamiento = Math.round((fp - hoy) / 86400000);
        }
      } else if (s['Tipo'] === 'Crédito' || s['Tipo'] === 'Por pagar') {
        c.pago = r2_(Math.min(num_(s['Monto del pago']) || num_(s['Saldo o deuda']), num_(s['Saldo o deuda'])));
        c.fechaPago = txtFecha_(s['Próximo pago']);
      }
      return c;
    });

  // Tarjeta del día: la que da más días para pagar
  const tdcs = cuentas.filter((c) => c.diasFinanciamiento);
  // Desempate: si dan los mismos días, la que tenga menos deuda
  tdcs.sort((a, b) => b.diasFinanciamiento - a.diasFinanciamiento || a.saldo - b.saldo);
  const tarjetaDelDia = tdcs.length ? tdcs[0].nombre : null;

  // Recientes: lo que más registran, con su categoría y cuenta
  const recientes = (hoja, campos) => {
    const filas = tabla_(hoja).filter((f) => esFecha_(f['Fecha'])).slice(-200).reverse();
    const vistos = {};
    filas.forEach((f, i) => {
      const k = String(f[campos.desc] || '').trim().toLowerCase();
      if (!k) return;
      if (!vistos[k]) {
        vistos[k] = { desc: String(f[campos.desc]).trim(), n: 0, orden: i };
        campos.extra.forEach((c) => { vistos[k][c] = f[c] || ''; });
      }
      vistos[k].n++;
    });
    return Object.keys(vistos).map((k) => vistos[k])
      .sort((a, b) => b.n - a.n || a.orden - b.orden).slice(0, 8);
  };

  // Cuentas que más usa cada persona, para llenar solos los formularios
  const tipoDe = {};
  cfgCuentas.forEach((c) => { tipoDe[c['Nombre']] = c['Tipo']; });
  const frecuentes = {};
  const cuenta = (persona, clave, cta) => {
    if (!cta) return;
    const p = (frecuentes[persona] = frecuentes[persona] || {});
    const k = (p[clave] = p[clave] || {});
    k[cta] = (k[cta] || 0) + 1;
  };
  tabla_('Ingresos').slice(-200).forEach((f) => {
    const q = String(f['Registrado por'] || '').toLowerCase();
    cuenta(q, 'ingreso', f['Cuenta']); cuenta('*', 'ingreso', f['Cuenta']);
    cuenta('cat:' + f['Categoría'], 'cuenta', f['Cuenta']);
  });
  tabla_('Movimientos').slice(-200).forEach((f) => {
    const q = String(f['Registrado por'] || '').toLowerCase();
    const t = tipoDe[f['Cuenta destino']], to = tipoDe[f['Cuenta origen']];
    const clave = t === 'TDC' || t === 'Crédito' || t === 'Por pagar' ? 'pago' : t === 'Ahorro' ? 'ahorro' : to === 'Por cobrar' ? 'cobro' : null;
    if (!clave) return;
    const cta = clave === 'cobro' ? f['Cuenta destino'] : clave === 'ahorro' ? f['Cuenta destino'] : f['Cuenta origen'];
    cuenta(q, clave, cta); cuenta('*', clave, cta);
    if (clave === 'ahorro') { cuenta(q, 'origenAhorro', f['Cuenta origen']); cuenta('*', 'origenAhorro', f['Cuenta origen']); }
  });
  // Cuántas veces usa cada persona cada cuenta (para ordenar la lista al registrar)
  const uso = {};
  const usar = (q, cta) => {
    if (!cta) return;
    [q, '*'].forEach((k) => { const u = (uso[k] = uso[k] || {}); u[cta] = (u[cta] || 0) + 1; });
  };
  [['Gastos', ['Cuenta']], ['Ingresos', ['Cuenta']], ['Movimientos', ['Cuenta origen', 'Cuenta destino']]].forEach((x) => {
    tabla_(x[0]).slice(-300).forEach((f) => {
      const q = String(f['Registrado por'] || '').toLowerCase();
      x[1].forEach((c) => usar(q, String(f[c] || '')));
    });
  });
  const masUsada = {};
  Object.keys(frecuentes).forEach((p) => {
    masUsada[p] = {};
    Object.keys(frecuentes[p]).forEach((k) => {
      const m = frecuentes[p][k];
      masUsada[p][k] = Object.keys(m).sort((a, b) => m[b] - m[a])[0];
    });
  });

  return {
    hoy: txtFecha_(hoy), categorias: categorias, cuentas: cuentas, tarjetaDelDia: tarjetaDelDia, uso: uso,
    fechaInicio: fechaInicio_() ? txtFecha_(fechaInicio_()) : '',
    recientes: {
      Gasto: recientes('Gastos', { desc: 'Descripción', extra: ['Categoría', 'Cuenta'] }),
      Ingreso: recientes('Ingresos', { desc: 'Descripción', extra: ['Categoría', 'Cuenta'] }),
      Movimiento: recientes('Movimientos', { desc: 'Descripción', extra: ['Cuenta origen', 'Cuenta destino'] })
    },
    personas: config_().personas, frecuentes: masUsada
  };
}

const HOJAS_ = { Gasto: 'Gastos', Ingreso: 'Ingresos', Movimiento: 'Movimientos', Rendimiento: 'Rendimientos' };
const TIPOS_CON_RENDIMIENTO_ = ['Débito', 'Ahorro'];

// Revisa un registro y regresa los valores a escribir, por encabezado
function validar_(r) {
  const tipo = r.tipo;
  if (!HOJAS_[tipo]) throw new Error('Tipo de registro no válido');
  const partes = String(r.fecha || '').split('-').map(Number);
  if (partes.length !== 3 || !partes[0]) throw new Error('Fecha no válida');
  const fecha = new Date(partes[0], partes[1] - 1, partes[2]);
  const importe = Number(r.importe);
  if (!isFinite(importe) || importe === 0) throw new Error('El monto no es válido');
  if (tipo !== 'Gasto' && tipo !== 'Rendimiento' && importe < 0) throw new Error('El monto debe ser positivo');
  const desc = String(r.descripcion || '').trim() || (tipo === 'Rendimiento' ? 'Rendimiento' : '');
  if (!desc) throw new Error('Falta la descripción');

  const cuentasActivas = tabla_('Cuentas').filter((c) => c['Activa'] === 'Sí').map((c) => String(c['Nombre']));
  const validaCuenta = (c) => { if (cuentasActivas.indexOf(c) < 0) throw new Error('La cuenta "' + c + '" no existe o no está activa'); };

  const valores = { 'Fecha': fecha, 'Descripción': desc, 'Importe': importe, 'Nota': String(r.nota || '').trim(), 'Registrado por': String(r.quien || '').trim() };
  if (tipo === 'Rendimiento') {
    // Lo que gana (o pierde) una cuenta de ahorro o inversión: sube el saldo, pero no es ingreso
    const c = tabla_('Cuentas').find((x) => String(x['Nombre']) === r.cuenta && x['Activa'] === 'Sí');
    if (!c) throw new Error('La cuenta "' + r.cuenta + '" no existe o no está activa');
    if (c['Genera rendimientos'] !== 'Sí') throw new Error('La cuenta "' + r.cuenta + '" no tiene activado "Genera rendimientos"');
    valores['Cuenta'] = r.cuenta;
  } else if (tipo === 'Movimiento') {
    validaCuenta(r.origen); validaCuenta(r.destino);
    if (r.origen === r.destino) throw new Error('El origen y el destino son la misma cuenta');
    valores['Cuenta origen'] = r.origen; valores['Cuenta destino'] = r.destino;
  } else {
    validaCuenta(r.cuenta);
    const cat = tabla_('Categorías').find((c) => c['Nombre'] === r.categoria && c['Activa'] === 'Sí');
    if (!cat || cat['Tipo'] !== tipo) throw new Error('La categoría "' + r.categoria + '" no es de ' + tipo.toLowerCase());
    valores['Categoría'] = r.categoria; valores['Cuenta'] = r.cuenta;
    if (tipo === 'Gasto') {
      const meses = Math.round(Number(r.meses) || 1);
      valores['Meses'] = meses > 1 ? meses : '';
    }
  }
  return valores;
}

function guardar_(p) {
  const r = typeof p.registro === 'string' ? JSON.parse(p.registro) : (p.registro || {});
  const tipo = r.tipo;
  const hojas = HOJAS_;

  // Evita guardar dos veces el mismo registro (doble toque o reintento)
  const cache = CacheService.getScriptCache();
  if (r.idPeticion && cache.get('ped_' + r.idPeticion)) return { duplicado: true, id: cache.get('ped_' + r.idPeticion) };
  // Un registro que se guardó sin internet puede llegar horas después (o dos veces):
  // su ID sale de idPeticion, así que si ya existe en la hoja, no se vuelve a escribir.
  const idFijo = r.idPeticion ? Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(r.idPeticion))
    .slice(0, 4).map((b) => ((b + 256) % 256).toString(16).padStart(2, '0')).join('') : null;

  const valores = validar_(r);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const hoja = SS.getSheetByName(hojas[tipo]);
    const enc = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0].map(String);
    const colA = hoja.getRange(1, 1, hoja.getMaxRows(), 1).getValues();
    let fila = colA.length;
    while (fila > 1 && (colA[fila - 1][0] === '' || colA[fila - 1][0] === null)) fila--;
    fila++; // primera fila vacía después del último registro
    if (fila > hoja.getMaxRows()) hoja.insertRowsAfter(hoja.getMaxRows(), 100);
    if (idFijo) {
      const cId = enc.indexOf('ID');
      if (cId >= 0 && fila > 2) {
        const ids = hoja.getRange(2, cId + 1, fila - 2, 1).getValues();
        if (ids.some((x) => String(x[0]) === idFijo)) { cache.put('ped_' + r.idPeticion, idFijo, 21600); return { duplicado: true, id: idFijo }; }
      }
    }
    const id = idFijo || Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    valores['ID'] = id;
    const filaValores = enc.map((h) => (h in valores ? valores[h] : ''));
    hoja.getRange(fila, 1, 1, enc.length).setValues([filaValores]);
    SpreadsheetApp.flush();
    if (r.idPeticion) cache.put('ped_' + r.idPeticion, id, 21600);
    lock.releaseLock();
    const aviso = avisoPorRegistro_(r);
    return { id: id, hoja: hojas[tipo], fila: fila, aviso: aviso };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// ---------------------------------------------------------------------
// Fase 3: registros del mes, editar y borrar
// ---------------------------------------------------------------------

// Busca la fila de un registro por su ID
function filaPorId_(hoja, id) {
  const enc = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0].map(String);
  const col = enc.indexOf('ID');
  if (col < 0) throw new Error('La hoja ' + hoja.getName() + ' no tiene columna ID');
  const ids = hoja.getRange(1, col + 1, hoja.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return { fila: i + 1, enc: enc };
  throw new Error('No encontré el registro (quizá ya lo borraron)');
}

function editar_(p) {
  const r = typeof p.registro === 'string' ? JSON.parse(p.registro) : (p.registro || {});
  if (!r.id) throw new Error('Falta el ID del registro');
  const valores = validar_(r);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const hoja = SS.getSheetByName(HOJAS_[r.tipo]);
    const { fila, enc } = filaPorId_(hoja, r.id);
    const actual = hoja.getRange(fila, 1, 1, enc.length).getValues()[0];
    // Se conserva quién lo registró y su ID
    delete valores['Registrado por'];
    const nueva = enc.map((h, i) => (h in valores ? valores[h] : actual[i]));
    hoja.getRange(fila, 1, 1, enc.length).setValues([nueva]);
    SpreadsheetApp.flush();
    return { id: r.id, fila: fila };
  } finally {
    lock.releaseLock();
  }
}

function borrar_(p) {
  const tipo = p.tipo, id = p.id;
  if (!HOJAS_[tipo]) throw new Error('Tipo de registro no válido');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const hoja = SS.getSheetByName(HOJAS_[tipo]);
    const { fila } = filaPorId_(hoja, id);
    hoja.deleteRow(fila);
    SpreadsheetApp.flush();
    return { id: id, borrado: true };
  } finally {
    lock.releaseLock();
  }
}

// Gastos e ingresos de un mes (p.mes = 'yyyy-MM'; si no viene, el mes actual)
function registros_(p) {
  const hoy = hoy_();
  let y = hoy.getFullYear(), m = hoy.getMonth();
  if (p.mes && /^\d{4}-\d{2}$/.test(p.mes)) { y = Number(p.mes.slice(0, 4)); m = Number(p.mes.slice(5, 7)) - 1; }
  const inicioMes = new Date(y, m, 1);

  const fila = (g) => ({
    id: String(g['ID'] || ''), fecha: txtFecha_(g['Fecha']), desc: String(g['Descripción'] || ''),
    importe: r2_(num_(g['Importe'])), cat: String(g['Categoría'] || ''), cuenta: String(g['Cuenta'] || ''),
    nota: String(g['Nota'] || ''), quien: String(g['Registrado por'] || '')
  });

  const gastos = [], msiPrev = [];
  tabla_('Gastos').filter((g) => esFecha_(g['Fecha'])).forEach((g) => {
    const n = Math.max(1, num_(g['Meses']));
    const k = mesesEntre_(g['Fecha'], y, m) + 1;
    if (k < 1 || k > n) return;
    const o = fila(g);
    o.meses = n; o.cuota = r2_(o.importe / n); o.k = k;
    if (k === 1) { o.programado = g['Fecha'] > hoy; gastos.push(o); } else msiPrev.push(o);
  });
  gastos.sort((a, b) => (a.fecha < b.fecha ? 1 : a.fecha > b.fecha ? -1 : 0));

  const ingresos = tabla_('Ingresos').filter((g) => mismoMes_(g['Fecha'], y, m)).map((g) => {
    const o = fila(g); o.programado = g['Fecha'] > hoy; return o;
  });
  ingresos.sort((a, b) => (a.fecha < b.fecha ? 1 : a.fecha > b.fecha ? -1 : 0));

  const movimientos = tabla_('Movimientos').filter((g) => mismoMes_(g['Fecha'], y, m)).map((g) => ({
    id: String(g['ID'] || ''), fecha: txtFecha_(g['Fecha']), desc: String(g['Descripción'] || ''),
    importe: r2_(num_(g['Importe'])), origen: String(g['Cuenta origen'] || ''), destino: String(g['Cuenta destino'] || ''),
    nota: String(g['Nota'] || ''), quien: String(g['Registrado por'] || ''), programado: g['Fecha'] > hoy
  }));
  movimientos.sort((a, b) => (a.fecha < b.fecha ? 1 : a.fecha > b.fecha ? -1 : 0));
  const tipos = {};
  tabla_('Cuentas').forEach((c) => { if (c['Nombre']) tipos[c['Nombre']] = c['Tipo']; });

  // Plan de ingresos del mes por categoría (Presupuesto por mes ya trae los ajustes)
  const hojaP = SS.getSheetByName('Presupuesto por mes');
  const datosP = hojaP.getDataRange().getValues();
  const colMes = datosP[0].findIndex((v) => esFecha_(v) && v.getFullYear() === y && v.getMonth() === m);
  const planIngresos = [];
  if (colMes >= 0) {
    datosP.slice(1).forEach((f) => {
      if (f[1] === 'Ingreso' && f[0]) {
        const real = ingresos.filter((x) => x.cat === f[0]).reduce((t, x) => t + x.importe, 0);
        planIngresos.push({ cat: String(f[0]), plan: num_(f[colMes]), real: r2_(real) });
      }
    });
  }
  ingresos.forEach((x) => { if (!planIngresos.some((c) => c.cat === x.cat)) planIngresos.push({ cat: x.cat, plan: 0, real: x.importe }); });

  // Ingresos de los meses de al lado (Resumen mensual)
  const resumen = tabla_('Resumen mensual').filter((r) => esFecha_(r['Mes']));
  const deMes = (dy, dm) => resumen.find((r) => r['Mes'].getFullYear() === dy && r['Mes'].getMonth() === dm) || {};
  const ant = deMes(new Date(y, m - 1, 1).getFullYear(), new Date(y, m - 1, 1).getMonth());
  const sig = deMes(new Date(y, m + 1, 1).getFullYear(), new Date(y, m + 1, 1).getMonth());

  return {
    hoy: txtFecha_(hoy), mes: txtFecha_(inicioMes),
    gastos: gastos, msiPrev: msiPrev, ingresos: ingresos, planIngresos: planIngresos,
    movimientos: movimientos, tiposCuenta: tipos,
    meses: {
      anterior: { real: r2_(num_(ant['Ingreso real'])), esperado: r2_(num_(ant['Ingreso esperado'])) },
      siguiente: { esperado: r2_(num_(sig['Ingreso esperado'])) }
    }
  };
}

// ---------------------------------------------------------------------
// Fase 4: cuentas, su configuración y estados de cuenta
// ---------------------------------------------------------------------

const CAMPOS_CUENTA_ = ['Nombre', 'Tipo', 'Activa', 'Saldo inicial', 'Límite de crédito', 'Día de corte', 'Día de pago', 'Los MSI apartan', 'Monto del pago', 'Frecuencia', 'Pagos restantes', 'Ahorro mensual', 'Genera rendimientos'];
const TIPOS_CUENTA_ = ['Débito', 'Efectivo', 'Ahorro', 'TDC', 'Crédito', 'Por cobrar', 'Por pagar'];

function cuentas_(p) {
  const hoy = hoy_();
  const dias = Math.min(120, Math.max(7, num_(p.dias) || 31));
  const desde = new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate() - dias);
  const hasta = new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate() + 31);

  const config = {};
  tabla_('Cuentas').forEach((c) => { if (c['Nombre']) config[c['Nombre']] = c; });

  // Último estado de cuenta registrado por tarjeta
  const estados = {};
  tabla_('Estados de cuenta').filter((e) => esFecha_(e['Fecha de corte'])).forEach((e) => {
    const t = e['Tarjeta'];
    if (!estados[t] || e['Fecha de corte'] > estados[t]['Fecha de corte']) estados[t] = e;
  });

  const lista = tabla_('Saldos').filter((s) => s['Cuenta']).map((s) => {
    const c = config[s['Cuenta']] || {};
    const e = estados[s['Cuenta']];
    return {
      nombre: String(s['Cuenta']), tipo: s['Tipo'], activa: s['Activa'] === 'Sí', clase: s['Clase'],
      saldo: r2_(num_(s['Saldo o deuda'])),
      limite: num_(s['Límite de crédito']) || null, corte: num_(s['Día de corte']) || null, diaPago: num_(s['Día de pago']) || null,
      msiApartan: s['Los MSI apartan'] || '', montoPago: num_(s['Monto del pago']) || null, frecuencia: s['Frecuencia'] || '',
      pagosRestantes: s['Pagos restantes'] === '' ? null : num_(s['Pagos restantes']),
      pagoPendiente: r2_(num_(s['Pago pendiente'])), fechaLimite: txtFecha_(s['Fecha límite de pago']),
      proximoCorte: txtFecha_(s['Próximo corte']), proximoPago: txtFecha_(s['Próximo pago']),
      msiPorFacturar: r2_(num_(s['MSI por facturar hoy'])), creditoUsado: r2_(num_(s['Crédito usado'])),
      creditoDisponible: r2_(num_(s['Crédito disponible'])), estadoRegistrado: num_(s['Pago del estado de cuenta']) > 0,
      saldoInicial: c['Saldo inicial'] === '' || c['Saldo inicial'] == null ? null : num_(c['Saldo inicial']),
      ahorroMensual: num_(c['Ahorro mensual']) || null,
      generaRendimientos: c['Genera rendimientos'] === 'Sí', rendimientoTotal: 0,
      primerPago: esFecha_(c['Primer pago']) ? txtFecha_(c['Primer pago']) : '',
      // Los pagos que faltaban al inicio (lo que se guarda en Cuentas), distinto de los que faltan hoy
      pagosInicio: c['Pagos restantes'] === '' || c['Pagos restantes'] == null ? null : num_(c['Pagos restantes']),
      ultimoEstado: e ? {
        corte: txtFecha_(e['Fecha de corte']), limite: txtFecha_(e['Fecha límite de pago']),
        pago: r2_(num_(e['Pago para no generar intereses'])), minimo: r2_(num_(e['Pago mínimo'])), saldo: r2_(num_(e['Saldo al corte']))
      } : null,
      movs: []
    };
  });
  const porNombre = {};
  lista.forEach((c) => { porNombre[c.nombre] = c; });
  const debe = (n) => (porNombre[n] || {}).clase === 'Debe';

  // Actividad reciente por cuenta. sube = true si el saldo (o la deuda) aumenta.
  const agrega = (cta, m) => { if (porNombre[cta]) porNombre[cta].movs.push(m); };
  const enRango = (f) => esFecha_(f) && f >= desde && f <= hasta;
  tabla_('Gastos').forEach((g) => {
    if (!enRango(g['Fecha'])) return;
    const n = Math.max(1, num_(g['Meses']));
    agrega(String(g['Cuenta']), {
      tipo: 'Gasto', id: String(g['ID'] || ''), fecha: txtFecha_(g['Fecha']), desc: String(g['Descripción']),
      importe: r2_(num_(g['Importe'])), meses: n, cat: String(g['Categoría'] || ''), cuenta: String(g['Cuenta']),
      nota: String(g['Nota'] || ''), sube: debe(g['Cuenta']), programado: g['Fecha'] > hoy
    });
  });
  tabla_('Ingresos').forEach((g) => {
    if (!enRango(g['Fecha'])) return;
    agrega(String(g['Cuenta']), {
      tipo: 'Ingreso', id: String(g['ID'] || ''), fecha: txtFecha_(g['Fecha']), desc: String(g['Descripción']),
      importe: r2_(num_(g['Importe'])), cat: String(g['Categoría'] || ''), cuenta: String(g['Cuenta']),
      nota: String(g['Nota'] || ''), sube: !debe(g['Cuenta']), programado: g['Fecha'] > hoy
    });
  });
  tabla_('Movimientos').forEach((g) => {
    if (!enRango(g['Fecha'])) return;
    const base = {
      tipo: 'Movimiento', id: String(g['ID'] || ''), fecha: txtFecha_(g['Fecha']), desc: String(g['Descripción']),
      importe: r2_(num_(g['Importe'])), origen: String(g['Cuenta origen']), destino: String(g['Cuenta destino']),
      nota: String(g['Nota'] || ''), programado: g['Fecha'] > hoy
    };
    agrega(base.origen, Object.assign({}, base, { sube: debe(base.origen), contra: base.destino }));
    agrega(base.destino, Object.assign({}, base, { sube: !debe(base.destino), contra: base.origen }));
  });
  tablaOpc_('Rendimientos').forEach((g) => {
    if (!esFecha_(g['Fecha'])) return;
    const c = porNombre[String(g['Cuenta'])];
    if (c && g['Fecha'] <= hoy) c.rendimientoTotal = r2_(c.rendimientoTotal + num_(g['Importe']));
    if (!enRango(g['Fecha'])) return;
    agrega(String(g['Cuenta']), {
      tipo: 'Rendimiento', id: String(g['ID'] || ''), fecha: txtFecha_(g['Fecha']), desc: String(g['Descripción'] || 'Rendimiento'),
      importe: r2_(num_(g['Importe'])), cuenta: String(g['Cuenta']), nota: String(g['Nota'] || ''),
      sube: num_(g['Importe']) >= 0, programado: g['Fecha'] > hoy
    });
  });
  lista.forEach((c) => c.movs.sort((a, b) => (a.fecha < b.fecha ? 1 : a.fecha > b.fecha ? -1 : 0)));

  return { hoy: txtFecha_(hoy), dias: dias, cuentas: lista, tipos: TIPOS_CUENTA_, fechaInicio: fechaInicio_() ? txtFecha_(fechaInicio_()) : '' };
}

function guardarCuenta_(p) {
  const c = typeof p.cuenta === 'string' ? JSON.parse(p.cuenta) : (p.cuenta || {});
  const nombre = String(c['Nombre'] || '').trim();
  if (!nombre) throw new Error('Falta el nombre de la cuenta');
  if (TIPOS_CUENTA_.indexOf(c['Tipo']) < 0) throw new Error('Tipo de cuenta no válido');
  const numOVacio = (v) => (v === '' || v === null || v === undefined ? '' : Number(v));
  const dia = (v) => { const d = numOVacio(v); if (d !== '' && (!(d >= 1 && d <= 31) || d % 1)) throw new Error('Los días deben ser de 1 a 31'); return d; };
  const valores = {
    'Nombre': nombre, 'Tipo': c['Tipo'], 'Activa': c['Activa'] === 'No' ? 'No' : 'Sí',
    'Saldo inicial': numOVacio(c['Saldo inicial']), 'Límite de crédito': numOVacio(c['Límite de crédito']),
    'Día de corte': dia(c['Día de corte']), 'Día de pago': dia(c['Día de pago']),
    'Los MSI apartan': ['Total', 'Mensualidad'].indexOf(c['Los MSI apartan']) >= 0 ? c['Los MSI apartan'] : '',
    'Monto del pago': numOVacio(c['Monto del pago']),
    'Frecuencia': ['Quincenal', 'Mensual'].indexOf(c['Frecuencia']) >= 0 ? c['Frecuencia'] : '',
    'Pagos restantes': numOVacio(c['Pagos restantes']), 'Ahorro mensual': numOVacio(c['Ahorro mensual']),
    'Genera rendimientos': TIPOS_CON_RENDIMIENTO_.indexOf(c['Tipo']) >= 0 && c['Genera rendimientos'] === 'Sí' ? 'Sí' : '',
    // Fecha del primer pago de un préstamo (vacía = se empieza a pagar normal)
    'Primer pago': /^\d{4}-\d{2}-\d{2}$/.test(String(c['Primer pago'] || '')) ? fechaDeIso_(c['Primer pago']) : ''
  };
  Object.keys(valores).forEach((k) => { if (typeof valores[k] === 'number' && !isFinite(valores[k])) throw new Error('"' + k + '" no es un número válido'); });
  if (c['Tipo'] === 'TDC' && (!valores['Día de corte'] || !valores['Día de pago'])) throw new Error('Una tarjeta necesita día de corte y día de pago');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const hoja = SS.getSheetByName('Cuentas');
    const datos = hoja.getRange(1, 1, 41, hoja.getLastColumn()).getValues(); // Saldos calcula hasta la fila 41
    const enc = datos[0].map(String);
    const nombres = datos.map((f) => String(f[0] || ''));
    let fila;
    let renombrar = false;
    if (c.original) {
      fila = nombres.indexOf(c.original) + 1;
      if (fila < 2) throw new Error('No encontré la cuenta ' + c.original);
      if (nombre !== c.original) {
        if (nombres.some((n, i) => i > 0 && n.trim().toLowerCase() === nombre.toLowerCase() && n !== c.original)) throw new Error('Ya existe una cuenta con ese nombre');
        renombrar = true;
      }
    } else {
      if (nombres.indexOf(nombre) >= 0) throw new Error('Ya existe una cuenta con ese nombre');
      fila = nombres.findIndex((n, i) => i > 0 && !n) + 1;
      if (fila < 2) throw new Error('Ya no caben más cuentas (máximo 40). Desactiva o reutiliza alguna.');
    }
    const actual = datos[fila - 1];
    const nueva = enc.map((h, i) => (h in valores ? valores[h] : actual[i]));
    hoja.getRange(fila, 1, 1, enc.length).setValues([nueva]);
    const cambios = renombrar ? renombrarEnRegistros_(c.original, nombre) : 0;
    SpreadsheetApp.flush();
    return { nombre: valores['Nombre'], fila: fila, nueva: !c.original, renombrada: renombrar, cambios: cambios };
  } finally {
    lock.releaseLock();
  }
}

// Cambia el nombre de una cuenta en todo lo que la usa. Las fórmulas (Saldos, listas) siguen solas
// porque toman el nombre de la hoja Cuentas.
function renombrarEnRegistros_(viejo, nuevo) {
  let n = 0;
  const hojas = { 'Gastos': ['Cuenta'], 'Ingresos': ['Cuenta'], 'Movimientos': ['Cuenta origen', 'Cuenta destino'], 'Rendimientos': ['Cuenta'],
    'Estados de cuenta': ['Tarjeta'], 'Recurrentes': ['Cuenta'], 'Categorías': ['Cuenta'], 'Meses planeados': ['Cuenta de ahorro'] };
  Object.keys(hojas).forEach((nom) => {
    const h = SS.getSheetByName(nom);
    if (!h || h.getLastRow() < 2) return;
    const enc = h.getRange(1, 1, 1, h.getLastColumn()).getValues()[0].map((x) => String(x).trim());
    hojas[nom].forEach((col) => {
      const j = enc.indexOf(col);
      if (j < 0) return;
      const rango = h.getRange(2, j + 1, h.getLastRow() - 1, 1);
      const vals = rango.getValues();
      let cambio = false;
      vals.forEach((r) => { if (String(r[0]) === viejo) { r[0] = nuevo; cambio = true; n++; } });
      if (cambio) rango.setValues(vals);
    });
  });
  ['Cuenta principal', 'Cuenta de apartados'].forEach((p) => {
    if (String(parametro_(p) || '') === viejo) { try { ponerParametro_(p, nuevo); n++; } catch (e) {} }
  });
  // Avisos ya marcados como hechos: su clave lleva el nombre de la cuenta
  const h = hechos_(), h2 = {};
  Object.keys(h).forEach((k) => { h2[k.split('|').map((x) => (x === viejo ? nuevo : x)).join('|')] = h[k]; });
  ponerHechos_(h2);
  return n;
}

// Cambia el orden de dos cuentas en la hoja Cuentas (Saldos sigue el orden de las filas)
function moverCuenta_(p) {
  const a = String(p.nombre || ''), b = String(p.con || '');
  if (!a || !b || a === b) throw new Error('Faltan las cuentas a mover');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const hoja = SS.getSheetByName('Cuentas');
    const nc = hoja.getLastColumn();
    const datos = hoja.getRange(1, 1, 41, nc).getValues();
    const nombres = datos.map((f) => String(f[0] || ''));
    const ia = nombres.indexOf(a), ib = nombres.indexOf(b);
    if (ia < 1 || ib < 1) throw new Error('No encontré la cuenta');
    hoja.getRange(ia + 1, 1, 1, nc).setValues([datos[ib]]);
    hoja.getRange(ib + 1, 1, 1, nc).setValues([datos[ia]]);
    SpreadsheetApp.flush();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function estadoCuenta_(p) {
  const e = typeof p.estado === 'string' ? JSON.parse(p.estado) : (p.estado || {});
  const fecha = (s, nombre) => {
    const x = String(s || '').split('-').map(Number);
    if (x.length !== 3 || !x[0]) throw new Error('Falta la ' + nombre);
    return new Date(x[0], x[1] - 1, x[2]);
  };
  const monto = (v, nombre, opcional) => {
    if ((v === '' || v == null) && opcional) return '';
    const n = Number(v); if (!isFinite(n) || n < 0) throw new Error('"' + nombre + '" no es válido'); return n;
  };
  const tarjetas = tabla_('Cuentas').filter((c) => c['Tipo'] === 'TDC').map((c) => String(c['Nombre']));
  if (tarjetas.indexOf(e.tarjeta) < 0) throw new Error('Esa cuenta no es una tarjeta de crédito');
  const valores = {
    'Tarjeta': e.tarjeta, 'Fecha de corte': fecha(e.corte, 'fecha de corte'), 'Fecha límite de pago': fecha(e.limite, 'fecha límite de pago'),
    'Pago para no generar intereses': monto(e.pago, 'Pago para no generar intereses'), 'Pago mínimo': monto(e.minimo, 'Pago mínimo', true),
    'Saldo al corte': monto(e.saldo, 'Saldo al corte', true), 'Intereses y comisiones': monto(e.intereses, 'Intereses y comisiones', true)
  };
  if (valores['Fecha límite de pago'] < valores['Fecha de corte']) throw new Error('La fecha límite no puede ser antes del corte');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const hoja = SS.getSheetByName('Estados de cuenta');
    const enc = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0].map(String);
    const datos = hoja.getRange(1, 1, Math.max(2, hoja.getLastRow()), enc.length).getValues();
    // Si ya hay un estado de esa tarjeta con el mismo corte, se actualiza en lugar de duplicarlo
    const iT = enc.indexOf('Tarjeta'), iC = enc.indexOf('Fecha de corte');
    let fila = -1;
    for (let i = 1; i < datos.length; i++) {
      if (datos[i][iT] === e.tarjeta && esFecha_(datos[i][iC]) && txtFecha_(datos[i][iC]) === txtFecha_(valores['Fecha de corte'])) { fila = i + 1; break; }
    }
    let id;
    const existia = fila > 0;
    if (existia) {
      id = datos[fila - 1][enc.indexOf('ID')];
    } else {
      const colA = hoja.getRange(1, 1, hoja.getMaxRows(), 1).getValues();
      fila = colA.length;
      while (fila > 1 && (colA[fila - 1][0] === '' || colA[fila - 1][0] === null)) fila--;
      fila++;
      if (fila > hoja.getMaxRows()) hoja.insertRowsAfter(hoja.getMaxRows(), 50);
      id = Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    }
    valores['ID'] = id;
    hoja.getRange(fila, 1, 1, enc.length).setValues([enc.map((h) => (h in valores ? valores[h] : ''))]);
    SpreadsheetApp.flush();
    return { id: id, fila: fila, actualizado: existia };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------
// Fase 5: presupuesto, ajustes, metas y categorías
// ---------------------------------------------------------------------

function mesDeTexto_(t) {
  if (!t || !/^\d{4}-\d{2}$/.test(t)) return null;
  return new Date(Number(t.slice(0, 4)), Number(t.slice(5, 7)) - 1, 1);
}
const claveMes_ = (d) => Utilities.formatDate(d, TZ, 'yyyy-MM');

// =====================================================================
// Fase 10: planeación mes a mes
// - Hoja "Plan del mes": una fila por categoría y mes con lo planeado. No hay monto base ni ajustes:
//   lo que diga esta hoja es el presupuesto (la hoja "Presupuesto por mes" la lee con SUMIFS).
// - Hoja "Meses planeados": qué meses ya se planearon. Si el mes en curso no está, la app se bloquea
//   hasta planearlo; si faltan pocos días para el siguiente y no está, la app avisa.
// - El "Monto mensual" de Categorías queda como sugerencia para el siguiente plan.
// =====================================================================
const HOJA_PLAN_ = 'Plan del mes';
const HOJA_MESES_ = 'Meses planeados';
const ENC_MESES_ = ['Mes', 'Estado', 'Planeado por', 'Fecha', 'Ingresos planeados', 'Sobrante usado', 'Usar de ahorro', 'Cuenta de ahorro', 'Nota'];
const DIAS_AVISO_PLAN_ = 5;

function hojaPlan_() {
  const h = SS.getSheetByName(HOJA_PLAN_) || SS.getSheetByName('Ajustes del mes');
  if (!h) throw new Error('No existe la hoja ' + HOJA_PLAN_);
  return h;
}

// Filas del plan: [{fila, mes: 'yyyy-MM', cat, monto, nota, id}]
function filasPlan_() {
  const hoja = hojaPlan_();
  const datos = hoja.getDataRange().getValues();
  const enc = datos[0].map(String);
  const iM = enc.indexOf('Mes'), iC = enc.indexOf('Categoría'), iMo = enc.indexOf('Monto'), iN = enc.indexOf('Nota'), iI = enc.indexOf('ID');
  const filas = [];
  for (let i = 1; i < datos.length; i++) {
    const f = datos[i];
    if (!esFecha_(f[iM]) || !f[iC]) continue;
    filas.push({ fila: i + 1, mes: claveMes_(f[iM]), cat: String(f[iC]), monto: num_(f[iMo]), nota: String(f[iN] || ''), id: iI >= 0 ? String(f[iI] || '') : '' });
  }
  return { hoja: hoja, enc: enc, filas: filas };
}

// Reescribe la hoja del plan con estas filas (ya sin huecos). Va dentro de un lock.
function escribirPlan_(hoja, enc, filas) {
  const vals = filas.map((x) => {
    const o = { 'Mes': mesDeTexto_(x.mes), 'Categoría': x.cat, 'Monto': r2_(x.monto), 'Nota': x.nota || '', 'ID': x.id || Utilities.getUuid().replace(/-/g, '').slice(0, 8) };
    return enc.map((h) => (h in o ? o[h] : ''));
  });
  const ultima = hoja.getLastRow();
  if (ultima > 1) hoja.getRange(2, 1, ultima - 1, enc.length).clearContent();
  if (vals.length) {
    if (vals.length + 1 > hoja.getMaxRows()) hoja.insertRowsAfter(hoja.getMaxRows(), vals.length + 50);
    hoja.getRange(2, 1, vals.length, enc.length).setValues(vals);
  }
}

function hojaMeses_() {
  let h = SS.getSheetByName(HOJA_MESES_);
  if (!h) {
    h = SS.insertSheet(HOJA_MESES_);
    h.getRange(1, 1, 1, ENC_MESES_.length).setValues([ENC_MESES_]).setFontWeight('bold');
    h.getRange('A:A').setNumberFormat('mmm yyyy');
    h.getRange('D:D').setNumberFormat('dd/mm/yyyy hh:mm');
    h.getRange('E:G').setNumberFormat('"$"#,##0.00;-"$"#,##0.00;"-"');
    h.setFrozenRows(1);
  }
  return h;
}

// { 'yyyy-MM': { estado, por, fecha, sobrante, ahorro, cuentaAhorro } }
function mesesPlaneados_() {
  const r = {};
  tabla_(hojaMeses_().getName()).forEach((x) => {
    if (!esFecha_(x['Mes'])) return;
    r[claveMes_(x['Mes'])] = {
      estado: String(x['Estado'] || ''), por: String(x['Planeado por'] || ''), fecha: esFecha_(x['Fecha']) ? txtFecha_(x['Fecha']) : '',
      ingresos: num_(x['Ingresos planeados']), sobrante: num_(x['Sobrante usado']), ahorro: num_(x['Usar de ahorro']), cuentaAhorro: String(x['Cuenta de ahorro'] || '')
    };
  });
  return r;
}

// Para el Inicio: si el mes en curso ya está planeado y si toca planear el siguiente
function estadoPlan_(hoy) {
  hoy = hoy || hoy_();
  const pl = mesesPlaneados_();
  const actual = new Date(hoy.getFullYear(), hoy.getMonth(), 1), sig = new Date(hoy.getFullYear(), hoy.getMonth() + 1, 1);
  const fin = new Date(hoy.getFullYear(), hoy.getMonth() + 1, 0);
  const dias = Math.round((fin - hoy) / 86400000) + 1; // días que quedan del mes, contando hoy
  const ini = tabla_('Parámetros').find((x) => x['Parámetro'] === 'Fecha de inicio');
  const primero = ini && esFecha_(ini['Valor']) ? new Date(ini['Valor'].getFullYear(), ini['Valor'].getMonth(), 1) : actual;
  const a = claveMes_(actual), s = claveMes_(sig);
  return {
    actual: a, actualPlaneado: !!pl[a] || actual < primero,
    siguiente: s, siguientePlaneado: !!pl[s],
    diasRestantes: dias, avisar: !pl[s] && dias <= DIAS_AVISO_PLAN_
  };
}

// Cómo cerró (o cerraría) un mes: disponible + ingresos de más − lo que queda del presupuesto variable
function cierreMes_(M, hoy) {
  hoy = hoy || hoy_();
  const res = tabla_('Resumen mensual').find((r) => esFecha_(r['Mes']) && claveMes_(r['Mes']) === claveMes_(M));
  if (!res) return 0;
  const colDe = (enc) => enc.findIndex((v) => esFecha_(v) && claveMes_(v) === claveMes_(M));
  const pm = SS.getSheetByName('Presupuesto por mes').getDataRange().getValues();
  const rm = SS.getSheetByName('Real por mes').getDataRange().getValues();
  const cP = colDe(pm[0]), cR = colDe(rm[0]);
  const realDe = {};
  rm.slice(1).forEach((f) => { if (f[0]) realDe[f[0]] = cR >= 0 ? num_(f[cR]) : 0; });
  let extra = 0;
  pm.slice(1).forEach((f) => { if (f[0] && f[1] === 'Ingreso' && f[3] === 'Sí') extra += Math.max(0, (realDe[f[0]] || 0) - (cP >= 0 ? num_(f[cP]) : 0)); });
  const cerrado = hoy > new Date(M.getFullYear(), M.getMonth() + 1, 0);
  const quedaVar = cerrado ? 0 : Math.max(0, num_(res['Presupuesto variable']) - num_(res['Gasto variable real']));
  return r2_(num_(res['Disponible']) + extra - quedaVar);
}

// Meses entre dos fechas (contando los dos): de ene a mar = 3
const mesesIncl_ = (a, b) => (b.getFullYear() - a.getFullYear()) * 12 + (b.getMonth() - a.getMonth()) + 1;

function presupuesto_(p) {
  const hoy = hoy_();
  const actual = new Date(hoy.getFullYear(), hoy.getMonth(), 1);
  const M = mesDeTexto_(p.mes) || new Date(hoy.getFullYear(), hoy.getMonth() + 1, 1);
  const y = M.getFullYear(), m = M.getMonth();
  const inicio = tabla_('Parámetros').find((x) => x['Parámetro'] === 'Fecha de inicio');
  const fechaInicio = inicio && esFecha_(inicio['Valor']) ? inicio['Valor'] : new Date(2000, 0, 1);
  const primerMes = new Date(fechaInicio.getFullYear(), fechaInicio.getMonth(), 1);

  // Presupuesto y real por mes (columnas = meses)
  const colDe = (enc, d) => enc.findIndex((v) => esFecha_(v) && v.getFullYear() === d.getFullYear() && v.getMonth() === d.getMonth());
  const pm = SS.getSheetByName('Presupuesto por mes').getDataRange().getValues();
  const rm = SS.getSheetByName('Real por mes').getDataRange().getValues();
  const cPM = colDe(pm[0], M), cRM = colDe(rm[0], M);
  const meses = [1, 2, 3].map((k) => new Date(y, m - k, 1)).filter((d) => d >= primerMes && d <= actual);
  const realDe = {}, planDe = {};
  rm.slice(1).forEach((f) => { if (f[0]) realDe[f[0]] = f; });
  pm.slice(1).forEach((f) => { if (f[0]) planDe[f[0]] = f; });

  // MSI que caen en el mes M y en el anterior, por categoría
  const msiEn = (dy, dm) => {
    const r = {};
    tabla_('Gastos').forEach((g) => {
      if (!esFecha_(g['Fecha'])) return;
      const n = Math.max(1, num_(g['Meses']));
      if (n < 2) return;
      const k = mesesEntre_(g['Fecha'], dy, dm);
      if (k >= 0 && k < n) r[g['Categoría']] = (r[g['Categoría']] || 0) + num_(g['Importe']) / n;
    });
    return r;
  };
  const ant = new Date(y, m - 1, 1);
  const msiM = msiEn(y, m), msiAnt = msiEn(ant.getFullYear(), ant.getMonth());
  const rec = {};
  const recurrentes = tabla_('Recurrentes').filter((r) => r['Descripción']);
  recurrentes.forEach((r) => { if (r['Activo'] === 'Sí' && r['Categoría']) rec[r['Categoría']] = (rec[r['Categoría']] || 0) + num_(r['Importe']); });

  // Apartados: lo juntado hasta hoy y lo juntado antes del mes que se planea
  const aparts = {}, apartsAntes = {};
  try { apartados_(hoy).forEach((a) => { aparts[a.nombre] = a; }); } catch (e) {}
  try { apartados_(hoy, ant).forEach((a) => { apartsAntes[a.nombre] = a; }); } catch (e) {}

  const planeados = mesesPlaneados_();
  const planeado = !!planeados[claveMes_(M)];
  const categorias = tabla_('Categorías').filter((c) => c['Nombre']).map((c) => {
    const n = String(c['Nombre']);
    const fr = realDe[n], fp = planDe[n];
    const fv = c['Fija o variable'] || '';
    const o = {
      nombre: n, tipo: c['Tipo'], fv: fv, activa: c['Activa'] === 'Sí',
      base: num_(c['Monto mensual']), plan: fp && cPM >= 0 ? num_(fp[cPM]) : 0,
      real: fr && cRM >= 0 ? r2_(num_(fr[cRM])) : 0,
      hist: meses.map((d) => ({ mes: txtFecha_(d), real: fr && colDe(rm[0], d) >= 0 ? r2_(num_(fr[colDe(rm[0], d)])) : 0, plan: fp && colDe(pm[0], d) >= 0 ? num_(fp[colDe(pm[0], d)]) : 0 })),
      msi: r2_(msiM[n] || 0), msiAnterior: r2_(msiAnt[n] || 0), recurrentes: r2_(rec[n] || 0),
      desde: esFecha_(c['Desde']) ? txtFecha_(c['Desde']) : '', meta: num_(c['Meta mensual']),
      cuenta: String(c['Cuenta'] || ''), metaTotal: num_(c['Meta total']), fechaMeta: esFecha_(c['Fecha meta']) ? txtFecha_(c['Fecha meta']) : '',
      saldo: aparts[n] ? aparts[n].saldo : null, saldoAntes: apartsAntes[n] ? apartsAntes[n].saldo : null
    };
    // Lo que la planeación propone: lo planeado si el mes ya tiene plan; si no, el monto de siempre
    o.sugerido = planeado ? o.plan : o.base;
    // Meta (junta una cantidad para una fecha): lo que falta entre los meses que quedan
    if (fv === 'Apartado' && o.metaTotal > 0) {
      const juntado = Math.max(0, o.saldoAntes || 0);
      const falta = Math.max(0, o.metaTotal - juntado);
      const f = esFecha_(c['Fecha meta']) ? c['Fecha meta'] : M;
      const quedan = f >= M ? mesesIncl_(M, f) : 0;
      o.esMeta = true; o.juntadoMeta = r2_(juntado); o.faltaMeta = r2_(falta); o.mesesMeta = quedan;
      o.sugeridoMeta = quedan > 0 ? Math.ceil(falta / quedan / 50) * 50 : 0;
      if (!planeado) o.sugerido = o.sugeridoMeta;
    }
    return o;
  });

  const res = tabla_('Resumen mensual').find((r) => esFecha_(r['Mes']) && r['Mes'].getFullYear() === y && r['Mes'].getMonth() === m) || {};
  const out = {
    hoy: txtFecha_(hoy), mes: txtFecha_(M), esMesActual: M.getTime() === actual.getTime(), mesInicio: txtFecha_(fechaInicio),
    planeado: planeado, infoPlan: planeados[claveMes_(M)] || null, estadoPlan: estadoPlan_(hoy),
    categorias: categorias,
    compromisos: { creditos: r2_(num_(res['Créditos y deudas'])), ahorro: r2_(num_(res['Ahorro'])) },
    cuentasActivas: tabla_('Cuentas').filter((c) => c['Activa'] === 'Sí' && c['Nombre']).map((c) => ({ nombre: String(c['Nombre']), tipo: c['Tipo'] })),
    saldosAhorro: (function () {
      const sal = tabla_('Saldos').filter((s) => s['Activa'] === 'Sí'), ap = cuentasDeApartados_(sal);
      return sal.filter((s) => s['Tipo'] === 'Ahorro' || (s['Tipo'] === 'Débito' && ap[String(s['Cuenta'])]))
        .map((s) => ({ nombre: String(s['Cuenta']), tipo: s['Tipo'], saldo: r2_(num_(s['Saldo o deuda'])) }));
    })(),
    cuentaApartados: cuentaApartados_(),
    recurrentes: recurrentes.map((r) => ({
      id: String(r['ID'] || ''), desc: String(r['Descripción']), importe: r2_(num_(r['Importe'])), cat: String(r['Categoría'] || ''),
      cuenta: String(r['Cuenta'] || ''), dia: num_(r['Día']), activo: r['Activo'] === 'Sí'
    })).sort((a, b) => a.dia - b.dia),
    avisos: (function () { try { return avisosManuales_(); } catch (e) { return []; } })(),
    detalleCompromisos: tabla_('Saldos').filter((s) => s['Activa'] === 'Sí' && num_(s['Compromiso mensual']) > 0).map((s) => ({ cuenta: String(s['Cuenta']), monto: r2_(num_(s['Compromiso mensual'])) }))
      .concat(tabla_('Cuentas').filter((c) => c['Activa'] === 'Sí' && c['Tipo'] === 'Ahorro' && num_(c['Ahorro mensual']) > 0).map((c) => ({ cuenta: String(c['Nombre']), monto: num_(c['Ahorro mensual']), ahorro: true })))
  };
  // Sobrante que se puede sumar al planear: el cierre estimado del mes anterior al que se planea
  if (M > actual) {
    try { out.sobrante = inicio_({}).cierre; } catch (e) { out.sobrante = 0; }
  } else {
    try { out.sobrante = ant >= primerMes ? cierreMes_(ant, hoy) : 0; } catch (e) { out.sobrante = 0; }
    try { const i = inicio_({}); out.cierre = i.cierre; out.disponible = i.disponible; } catch (e) {}
    if (out.esMesActual) { try { out.sinAsignar = sinAsignar_(); } catch (e) {} }
  }
  return out;
}

// Guarda el plan completo de un mes: p.mes 'yyyy-MM', p.plan [{cat, monto, alcance}], p.sobrante, p.ahorro {cuenta, monto}
function guardarPlan_(p) {
  const M = mesDeTexto_(p.mes);
  if (!M) throw new Error('Mes no válido');
  const hoy = hoy_();
  const actual = new Date(hoy.getFullYear(), hoy.getMonth(), 1);
  if (M < actual) throw new Error('No se puede planear un mes que ya pasó');
  if (M > new Date(hoy.getFullYear(), hoy.getMonth() + 1, 1)) throw new Error('Solo se puede planear este mes o el siguiente');
  const plan = typeof p.plan === 'string' ? JSON.parse(p.plan) : (p.plan || []);
  const ahorro = typeof p.ahorro === 'string' ? JSON.parse(p.ahorro || '{}') : (p.ahorro || {});
  const sobrante = p.sobrante === '' || p.sobrante == null ? 0 : Number(p.sobrante);
  if (!isFinite(sobrante)) throw new Error('Sobrante no válido');
  const usoAhorro = ahorro && ahorro.monto ? Number(ahorro.monto) : 0;
  if (!isFinite(usoAhorro) || usoAhorro < 0) throw new Error('El monto a usar de ahorro no es válido');
  if (usoAhorro > 0 && !String(ahorro.cuenta || '').trim()) throw new Error('Elige de qué cuenta sale el ahorro');

  const cats = {};
  tabla_('Categorías').forEach((c, i) => { if (c['Nombre']) cats[String(c['Nombre'])] = { tipo: c['Tipo'], fila: i + 2 }; });
  let ingresos = 0, gastos = 0;
  const vistos = {};
  plan.forEach((x) => {
    const c = cats[x.cat];
    if (!c) throw new Error('No existe la categoría ' + x.cat);
    if (vistos[x.cat]) throw new Error('La categoría ' + x.cat + ' viene dos veces');
    vistos[x.cat] = true;
    const v = Number(x.monto);
    if (!isFinite(v) || v < 0) throw new Error('Monto no válido para ' + x.cat);
    if (c.tipo === 'Ingreso') ingresos += v; else gastos += v;
  });
  const res = tabla_('Resumen mensual').find((r) => esFecha_(r['Mes']) && claveMes_(r['Mes']) === claveMes_(M)) || {};
  const compromisos = num_(res['Créditos y deudas']) + num_(res['Ahorro']);
  const balance = r2_(ingresos + sobrante + usoAhorro - compromisos - gastos);
  if (balance < -0.5) throw new Error('El plan queda en negativo por ' + dinero_(-balance) + '. Baja categorías o usa de ahorro.');

  const quien = String(p.quien || '').trim();
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const { hoja, enc, filas } = filasPlan_();
    const clave = claveMes_(M);
    const fecha = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy');
    const quedan = filas.filter((x) => x.mes !== clave);
    plan.forEach((x) => { if (Number(x.monto) > 0.004) quedan.push({ mes: clave, cat: x.cat, monto: Number(x.monto), nota: 'Plan (app, ' + fecha + (quien ? ', ' + quien : '') + ')' }); });
    quedan.sort((a, b) => (a.mes < b.mes ? -1 : a.mes > b.mes ? 1 : 0));
    escribirPlan_(hoja, enc, quedan);

    // "De aquí en adelante": el monto queda como sugerencia para los siguientes planes
    const hojaCat = SS.getSheetByName('Categorías');
    const iMonto = hojaCat.getRange(1, 1, 1, hojaCat.getLastColumn()).getValues()[0].map(String).indexOf('Monto mensual');
    plan.forEach((x) => { if (x.alcance === 'adelante' && iMonto >= 0) hojaCat.getRange(cats[x.cat].fila, iMonto + 1).setValue(Number(x.monto)); });

    // Marca el mes como planeado (o actualiza el registro si se vuelve a planear)
    const hm = hojaMeses_();
    const encM = hm.getRange(1, 1, 1, hm.getLastColumn()).getValues()[0].map(String);
    const o = { 'Mes': M, 'Estado': 'Planeado', 'Planeado por': quien, 'Fecha': new Date(), 'Ingresos planeados': r2_(ingresos), 'Sobrante usado': r2_(sobrante), 'Usar de ahorro': usoAhorro ? r2_(usoAhorro) : '', 'Cuenta de ahorro': usoAhorro ? String(ahorro.cuenta) : '', 'Nota': '' };
    const fila = encM.map((h) => (h in o ? o[h] : ''));
    const colA = hm.getLastRow() > 1 ? hm.getRange(2, 1, hm.getLastRow() - 1, 1).getValues() : [];
    const i = colA.findIndex((v) => esFecha_(v[0]) && claveMes_(v[0]) === clave);
    if (i >= 0) hm.getRange(i + 2, 1, 1, encM.length).setValues([fila]);
    else hm.getRange(hm.getLastRow() + 1, 1, 1, encM.length).setValues([fila]);
    SpreadsheetApp.flush();
    return { mes: clave, categorias: plan.filter((x) => Number(x.monto) > 0.004).length, balance: balance };
  } finally {
    lock.releaseLock();
  }
}

// Mueve presupuesto de una categoría a otra en el mes en curso (el total del mes no cambia)
function moverPresupuesto_(p) {
  const x = typeof p.mover === 'string' ? JSON.parse(p.mover) : (p.mover || {});
  const hoy = hoy_();
  const clave = claveMes_(new Date(hoy.getFullYear(), hoy.getMonth(), 1));
  const monto = Number(x.monto);
  if (!isFinite(monto) || monto <= 0) throw new Error('Pon cuánto quieres mover');
  if (!x.de || !x.a || x.de === x.a) throw new Error('Elige dos categorías distintas');
  const cats = {};
  tabla_('Categorías').forEach((c) => { if (c['Nombre']) cats[String(c['Nombre'])] = c['Tipo']; });
  // LIBRE_ = el dinero del mes que no está asignado a ninguna categoría ("Sin asignar")
  if ((x.de !== LIBRE_ && cats[x.de] !== 'Gasto') || (x.a !== LIBRE_ && cats[x.a] !== 'Gasto')) throw new Error('Solo se mueve entre categorías de gasto');
  if (x.de === LIBRE_) {
    const libre = sinAsignar_();
    if (monto > libre + 0.004) throw new Error(libre > 0.004 ? 'Solo hay ' + dinero_(libre) + ' sin asignar' : 'No hay dinero sin asignar este mes');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const { hoja, enc, filas } = filasPlan_();
    const total = (cat) => filas.filter((f) => f.mes === clave && f.cat === cat).reduce((t, f) => t + f.monto, 0);
    const de = x.de === LIBRE_ ? 0 : total(x.de), a = x.a === LIBRE_ ? 0 : total(x.a);
    if (x.de !== LIBRE_ && monto > de + 0.004) throw new Error(x.de + ' solo tiene ' + dinero_(de) + ' planeado');
    const fecha = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy');
    const nom = (c) => (c === LIBRE_ ? 'Sin asignar' : c);
    const nota = (x.de === LIBRE_ ? 'Asignado: ' : 'Movido: ') + dinero_(monto) + ' de ' + nom(x.de) + ' a ' + nom(x.a) + ' (app, ' + fecha + ')';
    const quedan = filas.filter((f) => !(f.mes === clave && (f.cat === x.de || f.cat === x.a)));
    if (x.de !== LIBRE_ && de - monto > 0.004) quedan.push({ mes: clave, cat: x.de, monto: r2_(de - monto), nota: nota });
    if (x.a !== LIBRE_) quedan.push({ mes: clave, cat: x.a, monto: r2_(a + monto), nota: nota });
    quedan.sort((u, v) => (u.mes < v.mes ? -1 : u.mes > v.mes ? 1 : 0));
    escribirPlan_(hoja, enc, quedan);
    SpreadsheetApp.flush();
    return { de: { cat: x.de, antes: r2_(de), ahora: r2_(de - monto) }, a: { cat: x.a, antes: r2_(a), ahora: r2_(a + monto) } };
  } finally {
    lock.releaseLock();
  }
}

const LIBRE_ = '__libre';

// Lo que queda sin asignar del plan del mes en curso: arrastre + ingresos planeados − compromisos − lo planeado
// en gastos (fijos y apartados como ya los cuenta el Dashboard, variables por lo planeado, no por lo gastado)
function sinAsignar_() {
  const d = tabla_('Dashboard')[0] || {};
  return r2_(num_(d['Disponible']) + num_(d['Gasto variable']) - num_(d['Presupuesto variable']));
}

// Cambia lo planeado de un ingreso del mes en curso (p.cat, p.monto). La diferencia queda "Sin asignar".
function ajustarIngreso_(p) {
  const x = typeof p.ingreso === 'string' ? JSON.parse(p.ingreso) : (p.ingreso || p);
  const monto = Number(String(x.monto).replace(/[$,\s]/g, ''));
  if (x.monto === '' || x.monto == null || !isFinite(monto) || monto < 0) throw new Error('Pon cuánto esperan recibir');
  const cat = tabla_('Categorías').find((c) => String(c['Nombre']) === String(x.cat));
  if (!cat || cat['Tipo'] !== 'Ingreso') throw new Error('Elige una categoría de ingreso');
  const hoy = hoy_();
  const clave = claveMes_(new Date(hoy.getFullYear(), hoy.getMonth(), 1));
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const { hoja, enc, filas } = filasPlan_();
    const antes = r2_(filas.filter((f) => f.mes === clave && f.cat === x.cat).reduce((t, f) => t + f.monto, 0));
    const fecha = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy');
    const nota = 'Ajustado: ' + dinero_(antes) + ' → ' + dinero_(monto) + ' (app, ' + fecha + (x.quien ? ', ' + x.quien : '') + ')';
    const quedan = filas.filter((f) => !(f.mes === clave && f.cat === x.cat));
    if (monto > 0.004) quedan.push({ mes: clave, cat: String(x.cat), monto: r2_(monto), nota: nota });
    quedan.sort((u, v) => (u.mes < v.mes ? -1 : u.mes > v.mes ? 1 : 0));
    escribirPlan_(hoja, enc, quedan);
    SpreadsheetApp.flush();
    return { cat: String(x.cat), antes: antes, ahora: r2_(monto) };
  } finally {
    lock.releaseLock();
  }
}

// Campos de un apartado que se pueden mandar: cuenta, metaTotal ('' = sin meta), fechaMeta 'yyyy-MM-dd'
function camposApartado_(c) {
  const o = {};
  if (c.cuenta !== undefined) o['Cuenta'] = String(c.cuenta || '').trim();
  if (c.metaTotal !== undefined) {
    const v = c.metaTotal === '' || c.metaTotal == null ? '' : Number(String(c.metaTotal).replace(/[$,\s]/g, ''));
    if (v !== '' && (!isFinite(v) || v < 0)) throw new Error('La meta no es válida');
    o['Meta total'] = v || '';
  }
  if (c.fechaMeta !== undefined) {
    const f = String(c.fechaMeta || '').split('-').map(Number);
    o['Fecha meta'] = f.length === 3 && f[0] ? new Date(f[0], f[1] - 1, f[2]) : '';
  }
  return o;
}

function guardarCategoria_(p) {
  const c = typeof p.categoria === 'string' ? JSON.parse(p.categoria) : (p.categoria || {});
  if (c.original) return editarCategoria_(c);
  const nombre = String(c.nombre || '').trim();
  if (!nombre) throw new Error('Falta el nombre');
  if (['Gasto', 'Ingreso'].indexOf(c.tipo) < 0) throw new Error('Tipo no válido');
  const fv = c.tipo === 'Gasto' ? (c.fv === 'Fija' ? 'Fija' : c.fv === 'Apartado' ? 'Apartado' : 'Variable') : '';
  const monto = c.monto === '' || c.monto == null ? 0 : Number(c.monto);
  // Apartado: desde qué mes se empieza a juntar (por defecto, el mes en curso) y meta mensual
  const desde = fv === 'Apartado' ? (mesDeTexto_(c.desde) || new Date(hoy_().getFullYear(), hoy_().getMonth(), 1)) : '';
  const meta = fv === 'Apartado' && c.meta !== '' && c.meta != null ? Number(String(c.meta).replace(/[$,\s]/g, '')) || '' : '';
  // Meta (juntar una cantidad para una fecha) y cuenta donde se guarda el apartado
  const extra = fv === 'Apartado' ? camposApartado_(c) : {};
  if (fv === 'Apartado' && extra['Meta total'] && !extra['Fecha meta']) throw new Error('Pon para cuándo es la meta');
  if (!isFinite(monto) || monto < 0) throw new Error('Monto no válido');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const hoja = SS.getSheetByName('Categorías');
    const datos = hoja.getRange(1, 1, 41, hoja.getLastColumn()).getValues(); // las demás hojas calculan hasta la fila 41
    const enc = datos[0].map(String);
    if (datos.some((f, i) => i > 0 && String(f[0]).toLowerCase() === nombre.toLowerCase())) throw new Error('Ya existe una categoría con ese nombre');
    const fila = datos.findIndex((f, i) => i > 0 && !f[0]) + 1;
    if (fila < 2) throw new Error('Ya no caben más categorías (máximo 40)');
    const v = Object.assign({ 'Nombre': nombre, 'Tipo': c.tipo, 'Fija o variable': fv, 'Monto mensual': monto, 'Activa': 'Sí', 'Desde': desde, 'Meta mensual': meta }, extra);
    hoja.getRange(fila, 1, 1, enc.length).setValues([enc.map((h) => (h in v ? v[h] : ''))]);
    SpreadsheetApp.flush();
    return { nombre: nombre, fila: fila };
  } finally {
    lock.releaseLock();
  }
}


// ---------------------------------------------------------------------
// Fase 6: cargos fijos (hoja Recurrentes)
// ---------------------------------------------------------------------

// Crea, edita, pausa o borra un cargo fijo. Ademas acomoda los gastos programados (fecha futura)
// que ya existen para ese cargo, para que el cambio se vea desde este mes.
function guardarRecurrente_(p) {
  const x = typeof p.recurrente === 'string' ? JSON.parse(p.recurrente) : (p.recurrente || {});
  const hoja = SS.getSheetByName('Recurrentes');
  if (!hoja) throw new Error('No existe la hoja Recurrentes');
  const hoy = hoy_();
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const datos = hoja.getDataRange().getValues();
    const enc = datos[0].map(String);
    const col = (h) => { const i = enc.indexOf(h); if (i < 0) throw new Error('A la hoja Recurrentes le falta la columna ' + h); return i; };
    const iD = col('Descripción'), iI = col('Importe'), iC = col('Categoría'), iCu = col('Cuenta'), iDia = col('Día'), iA = col('Activo'), iId = col('ID');

    // El de antes (si se esta editando)
    let fila = -1, antes = null;
    if (x.id) {
      fila = datos.findIndex((f, i) => i > 0 && String(f[iId]) === String(x.id));
      if (fila < 1) throw new Error('No encontré ese cargo fijo (quizá ya lo borraron)');
      const f = datos[fila];
      antes = { desc: String(f[iD]), importe: num_(f[iI]), cat: String(f[iC]), cuenta: String(f[iCu]), dia: num_(f[iDia]), activo: f[iA] === 'Sí' };
    }

    let nuevo = null;
    if (!x.borrar) {
      const desc = String(x.desc || '').trim();
      if (!desc) throw new Error('Falta la descripción');
      const importe = Number(x.importe);
      if (!isFinite(importe) || importe <= 0) throw new Error('El monto no es válido');
      const dia = Math.round(Number(x.dia));
      if (!(dia >= 1 && dia <= 31)) throw new Error('El día debe ser del 1 al 31');
      const cat = tabla_('Categorías').find((c) => c['Nombre'] === x.cat && c['Tipo'] === 'Gasto');
      if (!cat) throw new Error('La categoría "' + x.cat + '" no es de gasto');
      if (!tabla_('Cuentas').some((c) => c['Nombre'] === x.cuenta && c['Activa'] === 'Sí')) throw new Error('La cuenta "' + x.cuenta + '" no existe o no está activa');
      const duplicado = datos.some((f, i) => i > 0 && i !== fila && String(f[iD]).trim().toLowerCase() === desc.toLowerCase());
      if (duplicado) throw new Error('Ya hay un cargo fijo que se llama "' + desc + '"');
      nuevo = { desc: desc, importe: r2_(importe), cat: x.cat, cuenta: x.cuenta, dia: dia, activo: x.activo !== false };
    }

    // 1) Guardar en Recurrentes
    let id = x.id;
    if (x.borrar) {
      hoja.deleteRow(fila + 1);
    } else {
      const v = {};
      v[iD] = nuevo.desc; v[iI] = nuevo.importe; v[iC] = nuevo.cat; v[iCu] = nuevo.cuenta; v[iDia] = nuevo.dia; v[iA] = nuevo.activo ? 'Sí' : 'No';
      if (fila > 0) {
        const actual = datos[fila].slice();
        Object.keys(v).forEach((k) => { actual[k] = v[k]; });
        hoja.getRange(fila + 1, 1, 1, enc.length).setValues([actual]);
      } else {
        id = Utilities.getUuid().replace(/-/g, '').slice(0, 8);
        v[iId] = id;
        let f = datos.length;
        while (f > 1 && !datos[f - 1][iD]) f--;
        f++;
        if (f > hoja.getMaxRows()) hoja.insertRowsAfter(hoja.getMaxRows(), 20);
        hoja.getRange(f, 1, 1, enc.length).setValues([enc.map((h, i) => (i in v ? v[i] : ''))]);
      }
    }

    // 2) Acomodar los gastos programados que ya existen
    const hojaG = SS.getSheetByName('Gastos');
    const dg = hojaG.getDataRange().getValues();
    const eg = dg[0].map(String);
    const g = (h) => eg.indexOf(h);
    const gF = g('Fecha'), gD = g('Descripción'), gI = g('Importe'), gC = g('Categoría'), gCu = g('Cuenta'), gM = g('Meses');
    const enMes = (d, dia) => new Date(d.getFullYear(), d.getMonth(), Math.min(dia, new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate()));
    const ref = antes || nuevo;
    const coincide = (f) => esFecha_(f[gF]) && num_(f[gM]) <= 1 &&
      String(f[gD]).trim().toLowerCase() === ref.desc.trim().toLowerCase() && String(f[gC]) === ref.cat;
    const resumen = { actualizados: 0, borrados: 0, creados: 0 };
    const aBorrar = [];

    for (let i = 1; i < dg.length; i++) {
      const f = dg[i];
      if (!coincide(f) || !(f[gF] > hoy)) continue; // solo los programados (fecha futura)
      if (!nuevo || !nuevo.activo) { aBorrar.push(i + 1); continue; }
      const fila2 = f.slice();
      fila2[gD] = nuevo.desc; fila2[gI] = nuevo.importe; fila2[gC] = nuevo.cat; fila2[gCu] = nuevo.cuenta;
      const fechaNueva = enMes(f[gF], nuevo.dia);
      if (fechaNueva > hoy) fila2[gF] = fechaNueva;
      hojaG.getRange(i + 1, 1, 1, eg.length).setValues([fila2]);
      resumen.actualizados++;
    }
    aBorrar.sort((a, b) => b - a).forEach((r) => { hojaG.deleteRow(r); resumen.borrados++; });

    // Nuevo o reactivado: si este mes todavía no se cobra y no está registrado, se programa
    if (nuevo && nuevo.activo && (!antes || !antes.activo)) {
      const fecha = enMes(hoy, nuevo.dia);
      const yaEsta = dg.some((f, i) => i > 0 && mismoMes_(f[gF], hoy.getFullYear(), hoy.getMonth()) &&
        String(f[gD]).trim().toLowerCase() === nuevo.desc.toLowerCase());
      if (fecha > hoy && !yaEsta) {
        guardar_({ registro: { tipo: 'Gasto', fecha: txtFecha_(fecha), descripcion: nuevo.desc, importe: nuevo.importe, categoria: nuevo.cat, cuenta: nuevo.cuenta, meses: 1, quien: String(p.quien || '') } });
        resumen.creados++;
      }
    }
    SpreadsheetApp.flush();
    return { id: id || null, borrado: !!x.borrar, programados: resumen };
  } finally {
    lock.releaseLock();
  }
}


// ---------------------------------------------------------------------
// Cargos fijos automáticos: el día 1 se registran todos los del mes (como programados)
// ---------------------------------------------------------------------

const claveCargos_ = (d) => 'cargos_' + Utilities.formatDate(d, TZ, 'yyyy-MM');

// Cargos activos que todavía no están en Gastos este mes (si el mes ya se programó, ninguno:
// así, si borran uno a propósito, no se vuelve a crear)
function cargosFaltantes_(hoy) {
  if (PropertiesService.getScriptProperties().getProperty(claveCargos_(hoy))) return [];
  const y = hoy.getFullYear(), m = hoy.getMonth();
  const yaEstan = {};
  tabla_('Gastos').forEach((g) => { if (mismoMes_(g['Fecha'], y, m)) yaEstan[String(g['Descripción']).trim().toLowerCase()] = true; });
  return tabla_('Recurrentes').filter((r) => r['Activo'] === 'Sí' && r['Descripción'] && !yaEstan[String(r['Descripción']).trim().toLowerCase()]);
}

// Registra en Gastos los cargos fijos del mes de "hoy" que falten
function programarCargos_(hoy, quien) {
  const props = PropertiesService.getScriptProperties();
  const faltan = cargosFaltantes_(hoy);
  const ultimo = new Date(hoy.getFullYear(), hoy.getMonth() + 1, 0).getDate();
  let correo = quien;
  if (!correo) { try { correo = Session.getEffectiveUser().getEmail(); } catch (e) { correo = ''; } }
  const creados = [], errores = [];
  faltan.forEach((r) => {
    const fecha = new Date(hoy.getFullYear(), hoy.getMonth(), Math.min(Math.max(1, num_(r['Día'])), ultimo));
    try {
      guardar_({ registro: { tipo: 'Gasto', fecha: txtFecha_(fecha), descripcion: String(r['Descripción']).trim(), importe: num_(r['Importe']), categoria: r['Categoría'], cuenta: r['Cuenta'], meses: 1, nota: 'Cargo fijo', quien: correo } });
      creados.push(String(r['Descripción']));
    } catch (e) {
      // Por ejemplo, la tarjeta ya no está activa: ese se salta y los demás sí se registran
      errores.push(String(r['Descripción']) + ': ' + (e && e.message || e));
    }
  });
  props.setProperty(claveCargos_(hoy), new Date().toISOString());
  if (errores.length) props.setProperty('cargos_errores', errores.join(' | '));
  return { creados: creados.length, lista: creados, errores: errores };
}

// Lo corre el activador diario (de madrugada)
function cargosFijosDiario() {
  const r = programarCargos_(hoy_(), '');
  if (r.creados) datosCambiaron_();
}

// Ejecútala UNA vez desde el editor: crea el activador diario y revisa el mes actual
function activarAutomatico() {
  ScriptApp.getProjectTriggers().forEach((t) => { if (t.getHandlerFunction() === 'cargosFijosDiario') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('cargosFijosDiario').timeBased().everyDays(1).atHour(1).inTimezone(TZ).create();
  const r = programarCargos_(hoy_(), '');
  Logger.log('Listo: activador diario creado. Cargos que faltaban este mes: ' + r.creados + (r.creados ? ' (' + r.lista.join(', ') + ')' : ''));
}


// ---------------------------------------------------------------------
// Fase 7: editar una categoría (nombre, Fija/Variable, Activa)
// Si cambia el nombre, también se cambia en todos los registros que la usan.
// ---------------------------------------------------------------------
const HOJAS_CON_CATEGORIA_ = ['Gastos', 'Ingresos', 'Recurrentes', HOJA_PLAN_, 'Metas'];

function editarCategoria_(c) {
  const original = String(c.original);
  const nombre = String(c.nombre || '').trim();
  if (!nombre) throw new Error('Falta el nombre');
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const hoja = SS.getSheetByName('Categorías');
    const datos = hoja.getRange(1, 1, 41, hoja.getLastColumn()).getValues();
    const enc = datos[0].map(String);
    const iN = enc.indexOf('Nombre'), iT = enc.indexOf('Tipo'), iF = enc.indexOf('Fija o variable'), iA = enc.indexOf('Activa');
    const fila = datos.findIndex((f, i) => i > 0 && String(f[iN]) === original);
    if (fila < 1) throw new Error('No encontré la categoría "' + original + '"');
    const renombra = nombre !== original;
    if (renombra && datos.some((f, i) => i > 0 && i !== fila && String(f[iN]).trim().toLowerCase() === nombre.toLowerCase())) throw new Error('Ya existe una categoría con ese nombre');
    const tipo = datos[fila][iT];

    const nueva = datos[fila].slice();
    nueva[iN] = nombre;
    const eraApartado = datos[fila][iF] === 'Apartado';
    if (tipo === 'Gasto' && iF >= 0 && c.fv && !eraApartado && c.fv !== 'Apartado') nueva[iF] = c.fv === 'Fija' ? 'Fija' : 'Variable';
    if (eraApartado) {
      const iD = enc.indexOf('Desde'), iM = enc.indexOf('Meta mensual');
      if (iD >= 0 && c.desde) { const d = mesDeTexto_(c.desde); if (d) nueva[iD] = d; }
      if (iM >= 0 && c.meta !== undefined) nueva[iM] = c.meta === '' || c.meta == null ? '' : (Number(String(c.meta).replace(/[$,\s]/g, '')) || '');
      const extra = camposApartado_(c);
      Object.keys(extra).forEach((h) => { const i = enc.indexOf(h); if (i >= 0) nueva[i] = extra[h]; });
      const iMT = enc.indexOf('Meta total'), iFM = enc.indexOf('Fecha meta');
      if (iMT >= 0 && iFM >= 0 && num_(nueva[iMT]) > 0 && !esFecha_(nueva[iFM])) throw new Error('Pon para cuándo es la meta');
    }
    if (iA >= 0 && typeof c.activa === 'boolean') nueva[iA] = c.activa ? 'Sí' : 'No';
    hoja.getRange(fila + 1, 1, 1, enc.length).setValues([nueva]);

    // Renombrar en los registros
    const cambiados = {};
    if (renombra) {
      HOJAS_CON_CATEGORIA_.forEach((n) => {
        const h = SS.getSheetByName(n);
        if (!h || h.getLastRow() < 2) return;
        const e = h.getRange(1, 1, 1, h.getLastColumn()).getValues()[0].map(String);
        const col = e.indexOf('Categoría');
        if (col < 0) return;
        const rango = h.getRange(2, col + 1, h.getLastRow() - 1, 1);
        const vals = rango.getValues();
        let k = 0;
        vals.forEach((v) => { if (String(v[0]) === original) { v[0] = nombre; k++; } });
        if (k) { rango.setValues(vals); cambiados[n] = k; }
      });
    }
    SpreadsheetApp.flush();
    return { nombre: nombre, renombrada: renombra, cambiados: cambiados };
  } finally {
    lock.releaseLock();
  }
}


// =====================================================================
// Fase 8: avisos de pago que insisten (en la app y por Telegram)
// - Hoja "Avisos de pago": pagos que se hacen a mano (luz, agua, renta…), cada N meses.
// - Tarjetas y deudas (Por pagar / Crédito) avisan solas con los datos de Saldos.
// - Un aviso sigue saliendo hasta que se registra el pago o alguien toca "Ya lo pagué".
// =====================================================================
const HOJA_AVISOS_ = 'Avisos de pago';
const ENC_AVISOS_ = ['Nombre', 'Monto aprox', 'Próxima fecha', 'Cada (meses)', 'Palabras clave', 'Activo', 'ID'];

function hojaAvisos_() {
  let h = SS.getSheetByName(HOJA_AVISOS_);
  if (!h) {
    h = SS.insertSheet(HOJA_AVISOS_);
    h.getRange(1, 1, 1, ENC_AVISOS_.length).setValues([ENC_AVISOS_]).setFontWeight('bold').setBackground('#DCFCE7');
    h.setFrozenRows(1);
    h.getRange('B2:B500').setNumberFormat('"$"#,##0.00;-"$"#,##0.00;"-"');
    h.getRange('C2:C500').setNumberFormat('dd/mm/yyyy');
    h.getRange('G2:G500').setNumberFormat('@');
    h.setColumnWidth(1, 200); h.setColumnWidth(5, 220);
  }
  return h;
}

// Cuándo avisar (hoja Parámetros; se edita desde la app en ⚙️)
const PARAMS_AVISOS_ = {
  dias: ['Avisar días antes', 'Desde cuántos días antes de la fecha límite se avisa.'],
  horas: ['Horas de aviso', 'Horas (0 a 23) en que llegan los avisos por Telegram, separadas por coma.'],
  porVencer: ['Avisar por vencer', 'Todas las horas = en cada hora de aviso; Solo la primera = una vez al día.'],
  vencidos: ['Avisar vencidos', 'Todas las horas = en cada hora de aviso; Solo la primera = una vez al día.']
};
function confAvisos_() {
  const val = (k) => { const x = tabla_('Parámetros').find((r) => String(r['Parámetro']).trim() === PARAMS_AVISOS_[k][0]); return x ? x['Valor'] : ''; };
  const n = Number(val('dias'));
  let horas = String(val('horas') === '' ? '9, 18' : val('horas')).split(/[,;\s]+/).map(Number).filter((h) => Number.isInteger(h) && h >= 0 && h <= 23);
  horas = horas.filter((h, i) => horas.indexOf(h) === i).sort((a, b) => a - b);
  if (!horas.length) horas = [9, 18];
  const modo = (v, def) => (/primera/i.test(String(v)) ? 'primera' : /todas/i.test(String(v)) ? 'todas' : def);
  return {
    dias: String(val('dias')) !== '' && isFinite(n) && n >= 0 ? Math.min(15, Math.round(n)) : 4,
    horas: horas,
    porVencer: modo(val('porVencer'), 'todas'),
    vencidos: modo(val('vencidos'), 'primera')
  };
}
function diasAntesAviso_() { return confAvisos_().dias; }

function guardarConfAvisos_(p) {
  const c = typeof p.conf === 'string' ? JSON.parse(p.conf) : (p.conf || {});
  const dias = Math.round(Number(c.dias));
  if (!(dias >= 0 && dias <= 15)) throw new Error('Los días deben ser de 0 a 15');
  const horas = (c.horas || []).map(Number).filter((h) => Number.isInteger(h) && h >= 0 && h <= 23);
  if (!horas.length || horas.length > 6) throw new Error('Elige de 1 a 6 horas');
  const valores = {
    dias: dias, horas: horas.sort((a, b) => a - b).join(', '),
    porVencer: c.porVencer === 'primera' ? 'Solo la primera' : 'Todas las horas',
    vencidos: c.vencidos === 'todas' ? 'Todas las horas' : 'Solo la primera'
  };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const h = SS.getSheetByName('Parámetros');
    const col = h.getRange(1, 1, h.getLastRow(), 1).getValues().map((f) => String(f[0]).trim());
    // Las filas nuevas van debajo de "Personas de la app" (las fórmulas solo usan las filas de arriba)
    let despues = Math.max(col.indexOf('Personas de la app'), col.indexOf('Saludo de la app'), 1) + 1;
    Object.keys(PARAMS_AVISOS_).forEach((k) => {
      const [nombre, nota] = PARAMS_AVISOS_[k];
      let i = col.indexOf(nombre);
      if (i >= 0) { despues = Math.max(despues, i + 1); }
      else {
        h.insertRowsAfter(despues, 1);
        h.getRange(despues + 1, 1, 1, 3).setValues([[nombre, '', nota]]);
        col.splice(despues, 0, nombre);
        i = despues;
        despues++;
      }
      h.getRange(i + 1, 2).setValue(valores[k]);
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  MEMO_ = {};
  return confAvisos_();
}

// Quita acentos y mayúsculas para comparar textos ("Luz CFE" ≈ "luz cfe")
const normal_ = (t) => String(t || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim();

// "Ya lo pagué" de tarjetas y deudas: se guarda por aviso y fecha
function hechos_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('avisos_hechos') || '{}'); } catch (e) { return {}; }
}
function ponerHechos_(h) {
  // Solo se guardan los de los últimos 120 días
  const lim = txtFecha_(new Date(hoy_().getTime() - 120 * 86400000));
  Object.keys(h).forEach((k) => { if (String(k.split('|')[1] || '') < lim) delete h[k]; });
  PropertiesService.getScriptProperties().setProperty('avisos_hechos', JSON.stringify(h));
}

function sumarMeses_(f, n) {
  const d = f.getDate();
  const r = new Date(f.getFullYear(), f.getMonth() + n, 1);
  const ult = new Date(r.getFullYear(), r.getMonth() + 1, 0).getDate();
  return new Date(r.getFullYear(), r.getMonth(), Math.min(d, ult));
}

// Avisos manuales (hoja), tal cual
function avisosManuales_() {
  hojaAvisos_();
  return tabla_(HOJA_AVISOS_).filter((a) => a['Nombre']).map((a) => ({
    id: String(a['ID'] || ''), nombre: String(a['Nombre']).trim(), monto: r2_(num_(a['Monto aprox'])),
    fecha: txtFecha_(a['Próxima fecha']), cada: Math.max(0, Math.round(num_(a['Cada (meses)']))),
    palabras: String(a['Palabras clave'] || '').trim(), activo: a['Activo'] !== 'No'
  }));
}

// Lo que hay que pagar ya: vencido o que vence en los próximos N días y que no se ha pagado
function avisosPendientes_(hoy) {
  hoy = hoy || hoy_();
  const dias = diasAntesAviso_();
  const lim = new Date(hoy.getTime() + dias * 86400000);
  const hechos = hechos_();
  const out = [];
  const diasPara = (f) => Math.round((f - hoy) / 86400000);

  avisosManuales_().forEach((a) => {
    if (!a.activo || !a.fecha || !a.id) return;
    const f = fechaDeIso_(a.fecha);
    if (f > lim) return;
    out.push({ clave: 'm|' + a.fecha + '|' + a.id, origen: 'manual', nombre: a.nombre, monto: a.monto, fecha: a.fecha, dias: diasPara(f), cada: a.cada });
  });

  tabla_('Saldos').filter((s) => s['Activa'] === 'Sí').forEach((s) => {
    const cuenta = String(s['Cuenta']);
    if (s['Tipo'] === 'TDC' && esFecha_(s['Fecha límite de pago']) && num_(s['Pago pendiente']) > 0.5) {
      const f = s['Fecha límite de pago'];
      if (f > lim) return;
      const clave = 't|' + txtFecha_(f) + '|' + cuenta;
      if (hechos[clave]) return;
      out.push({ clave: clave, origen: 'tarjeta', nombre: cuenta, monto: r2_(num_(s['Pago pendiente'])), fecha: txtFecha_(f), dias: diasPara(f), estimado: !(num_(s['Pago del estado de cuenta']) > 0) });
    }
    if ((s['Tipo'] === 'Por pagar' || s['Tipo'] === 'Crédito') && esFecha_(s['Próximo pago']) && num_(s['Saldo o deuda']) > 0.5) {
      const f = s['Próximo pago'];
      if (f > lim) return;
      const monto = Math.min(num_(s['Monto del pago']) || num_(s['Saldo o deuda']), num_(s['Saldo o deuda']));
      // Si vence este mes y ya se pagó lo del mes, no hace falta avisar
      if (mismoMes_(f, hoy.getFullYear(), hoy.getMonth()) && num_(s['Pagado este mes']) >= monto - 0.5) return;
      const clave = 'd|' + txtFecha_(f) + '|' + cuenta;
      if (hechos[clave]) return;
      out.push({ clave: clave, origen: 'deuda', nombre: cuenta, monto: r2_(monto), fecha: txtFecha_(f), dias: diasPara(f) });
    }
  });
  try {
    transferenciasMes_(hoy).forEach((t) => {
      const f = fechaDeIso_(t.fecha);
      if (f > lim || hechos[t.clave]) return;
      out.push({ clave: t.clave, origen: 'transferencia', nombre: t.nombre, monto: t.monto, fecha: t.fecha, dias: diasPara(f), parte: t.parte, partes: t.partes, desde: t.desde, hacia: t.hacia, ahorro: !!t.ahorro });
    });
  } catch (e) {}
  out.sort((a, b) => (a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : 0));
  return out;
}

function fechaDeIso_(s) {
  const p = String(s).slice(0, 10).split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2]);
}

// Marca un aviso como pagado. Manual: pasa a su siguiente fecha (o se apaga si era de una vez).
function avisoHecho_(clave, quien) {
  const partes = String(clave || '').split('|');
  const tipo = partes[0], fecha = partes[1], ref = partes.slice(2).join('|');
  if (!tipo || !fecha || !ref) throw new Error('Aviso no válido');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (tipo === 'm') {
      const h = hojaAvisos_();
      const { fila, enc } = filaPorId_(h, ref);
      const fila0 = h.getRange(fila, 1, 1, enc.length).getValues()[0];
      const iF = enc.indexOf('Próxima fecha'), iC = enc.indexOf('Cada (meses)'), iA = enc.indexOf('Activo');
      // Si la fecha ya cambió (alguien más lo marcó), no se mueve otra vez
      if (txtFecha_(fila0[iF]) !== fecha) return { ya: true, nombre: String(fila0[enc.indexOf('Nombre')]) };
      const cada = Math.max(0, Math.round(num_(fila0[iC])));
      if (cada > 0) {
        let sig = sumarMeses_(fechaDeIso_(fecha), cada);
        // Si estaba muy atrasado, la siguiente fecha no puede quedar en el pasado
        const hoy = hoy_();
        while (sig < hoy) sig = sumarMeses_(sig, cada);
        h.getRange(fila, iF + 1).setValue(sig);
      } else {
        h.getRange(fila, iA + 1).setValue('No');
      }
      SpreadsheetApp.flush();
      return { nombre: String(fila0[enc.indexOf('Nombre')]), siguiente: cada > 0 ? txtFecha_(h.getRange(fila, iF + 1).getValue()) : null };
    }
    const hechos = hechos_();
    if (hechos[clave]) return { ya: true, nombre: ref };
    hechos[clave] = { cuando: new Date().toISOString(), quien: String(quien || '') };
    ponerHechos_(hechos);
    return { nombre: ref };
  } finally {
    lock.releaseLock();
  }
}

// Al registrar un gasto o movimiento: si su descripción coincide con un aviso pendiente, se marca solo
function avisoPorRegistro_(r) {
  try {
    const tipo = r.tipo;
    if (tipo !== 'Gasto' && tipo !== 'Movimiento') return null;
    const desc = normal_(r.descripcion);
    if (!desc) return null;
    const hoy = hoy_();
    const desde = new Date(hoy.getTime() - 45 * 86400000), hasta = new Date(hoy.getTime() + (diasAntesAviso_() + 10) * 86400000);
    const a = avisosManuales_().find((x) => {
      if (!x.activo || !x.fecha || !x.id) return false;
      const f = fechaDeIso_(x.fecha);
      if (f < desde || f > hasta) return false;
      const palabras = (x.palabras ? x.palabras.split(/[,;]/) : [x.nombre]).map(normal_).filter(Boolean);
      return palabras.some((w) => (' ' + desc + ' ').indexOf(' ' + w + ' ') >= 0 || desc === w || desc.indexOf(w) === 0);
    });
    if (!a) return null;
    const res = avisoHecho_('m|' + a.fecha + '|' + a.id, r.quien);
    if (!res.ya) telegramAvisarATodos_('✅ <b>' + escHtml_(a.nombre) + '</b> quedó como pagado (se registró "' + escHtml_(r.descripcion) + '").');
    return { nombre: a.nombre, siguiente: res.siguiente || null };
  } catch (e) {
    return null;
  }
}

// Crear, editar o borrar un aviso manual
function guardarAviso_(p) {
  const a = typeof p.aviso === 'string' ? JSON.parse(p.aviso) : (p.aviso || {});
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const h = hojaAvisos_();
    const enc = h.getRange(1, 1, 1, h.getLastColumn()).getValues()[0].map(String);
    if (a.borrar) {
      const { fila } = filaPorId_(h, a.id);
      h.deleteRow(fila);
      SpreadsheetApp.flush();
      return { borrado: true };
    }
    const nombre = String(a.nombre || '').trim();
    if (!nombre) throw new Error('Falta el nombre');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(a.fecha || ''))) throw new Error('Falta la fecha');
    const cada = Math.max(0, Math.round(Number(a.cada) || 0));
    if (cada > 24) throw new Error('Cada cuántos meses: de 0 a 24');
    const monto = Number(String(a.monto == null ? '' : a.monto).replace(/[$,\s]/g, '')) || 0;
    const valores = { 'Nombre': nombre, 'Monto aprox': monto || '', 'Próxima fecha': fechaDeIso_(a.fecha), 'Cada (meses)': cada, 'Palabras clave': String(a.palabras || '').trim(), 'Activo': a.activo === false ? 'No' : 'Sí' };
    if (a.id) {
      const { fila } = filaPorId_(h, a.id);
      const actual = h.getRange(fila, 1, 1, enc.length).getValues()[0];
      h.getRange(fila, 1, 1, enc.length).setValues([enc.map((k, i) => (k in valores ? valores[k] : actual[i]))]);
      SpreadsheetApp.flush();
      return { id: a.id };
    }
    const id = Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    valores['ID'] = id;
    h.appendRow(enc.map((k) => (k in valores ? valores[k] : '')));
    SpreadsheetApp.flush();
    return { id: id };
  } finally {
    lock.releaseLock();
  }
}

// Para la pantalla de avisos de la app
function avisos_() {
  const props = PropertiesService.getScriptProperties();
  return {
    manuales: avisosManuales_().sort((a, b) => (a.fecha || '9') < (b.fecha || '9') ? -1 : 1),
    pendientes: avisosPendientes_(hoy_()),
    diasAntes: diasAntesAviso_(),
    conf: confAvisos_(),
    cadaHora: ScriptApp.getProjectTriggers().some((t) => t.getHandlerFunction() === 'avisosCadaHora'),
    telegram: {
      configurado: !!props.getProperty('TELEGRAM_TOKEN'),
      bot: props.getProperty('TG_BOT') || '',
      chats: tgChats_().map((c) => c.nombre)
    }
  };
}

// ---------------------------------------------------------------------
// Telegram
// ---------------------------------------------------------------------
const escHtml_ = (t) => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function tg_(metodo, datos) {
  const token = PropertiesService.getScriptProperties().getProperty('TELEGRAM_TOKEN');
  if (!token) throw new Error('Falta TELEGRAM_TOKEN en las propiedades del script');
  const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + metodo, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(datos || {}), muteHttpExceptions: true
  });
  let j = {};
  try { j = JSON.parse(r.getContentText()); } catch (e) {}
  if (!j.ok) throw new Error('Telegram: ' + (j.description || r.getResponseCode()));
  return j.result;
}

function tgChats_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('TG_CHATS') || '[]'); } catch (e) { return []; }
}

function telegramAvisarATodos_(html, botones) {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TELEGRAM_TOKEN')) return 0;
  let n = 0;
  tgChats_().forEach((c) => {
    try {
      const d = { chat_id: c.id, text: html, parse_mode: 'HTML', disable_web_page_preview: true };
      if (botones) d.reply_markup = { inline_keyboard: botones };
      tg_('sendMessage', d); n++;
    } catch (e) {}
  });
  return n;
}

// $1,234.50
const dinero_ = (n) => { const t = Math.abs(n).toFixed(2).split('.'); return (n < 0 ? '-' : '') + '$' + t[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '.' + t[1]; };

// Lo que va en el botón: Telegram solo acepta 64 bytes, así que las claves largas se guardan aparte
function botonHecho_(clave) {
  const d = 'h' + clave;
  if (Utilities.newBlob(d).getBytes().length <= 64) return d;
  const k = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, clave).slice(0, 6).map((b) => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
  const props = PropertiesService.getScriptProperties();
  let m = {};
  try { m = JSON.parse(props.getProperty('tg_claves') || '{}'); } catch (e) {}
  m[k] = clave;
  const ks = Object.keys(m); if (ks.length > 200) ks.slice(0, ks.length - 200).forEach((x) => delete m[x]);
  props.setProperty('tg_claves', JSON.stringify(m));
  return 'k' + k;
}
function claveDeBoton_(data) {
  if (data.charAt(0) === 'h') return data.slice(1);
  if (data.charAt(0) === 'k') { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('tg_claves') || '{}')[data.slice(1)] || null; } catch (e) { return null; } }
  return null;
}

const DIAS_TG_ = ['dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'];
const MESES_TG_ = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
function textoAviso_(a) {
  const f = fechaDeIso_(a.fecha);
  if (a.origen === 'transferencia') {
    const cuando2 = a.dias < 0 ? '🔴 <b>Tocaba hace ' + (-a.dias) + ' día' + (a.dias === -1 ? '' : 's') + '</b>' : a.dias === 0 ? '🔵 <b>Toca HOY</b>' : a.dias === 1 ? '🔵 <b>Toca mañana</b>' : '🔵 Toca en ' + a.dias + ' días';
    return cuando2 + ' (' + DIAS_TG_[f.getDay()] + ' ' + f.getDate() + ' ' + MESES_TG_[f.getMonth()] + ')\n'
      + '<b>' + escHtml_(a.nombre) + '</b> · ' + dinero_(a.monto)
      + (a.ahorro ? '\n<i>Lo que decidiste usar de ahorro este mes</i>' : a.partes > 1 ? '\n<i>Apartados del mes · quincena ' + a.parte + ' de ' + a.partes + '</i>' : '\n<i>Apartados del mes</i>');
  }
  const cuando = a.dias < 0 ? '🔴 <b>Venció hace ' + (-a.dias) + ' día' + (a.dias === -1 ? '' : 's') + '</b>'
    : a.dias === 0 ? '🔴 <b>Vence HOY</b>' : a.dias === 1 ? '🟠 <b>Vence mañana</b>' : '🟡 Vence en ' + a.dias + ' días';
  const nombre = a.nombre.replace(/^TDC /, 'Tarjeta ').replace(/^Por pagar - /, '');
  return cuando + ' (' + DIAS_TG_[f.getDay()] + ' ' + f.getDate() + ' ' + MESES_TG_[f.getMonth()] + ')\n'
    + '<b>' + escHtml_(nombre) + '</b>' + (a.monto ? ' · ' + (a.estimado ? '~' : '') + dinero_(a.monto) : '')
    + (a.estimado ? '\n<i>Estimado: falta registrar el estado de cuenta</i>' : '');
}

// Manda los avisos pendientes. soloPorVencer: solo lo que todavía no vence (hoy o los próximos días).
function enviarAvisos_(soloPorVencer) {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TELEGRAM_TOKEN') || !tgChats_().length) return 0;
  MEMO_ = {};
  const lista = avisosPendientes_(hoy_()).filter((a) => !soloPorVencer || a.dias >= 0);
  let n = 0;
  lista.forEach((a) => {
    n += telegramAvisarATodos_(textoAviso_(a), [[{ text: a.origen === 'transferencia' ? '✅ Ya lo transferí' : '✅ Ya lo pagué', callback_data: botonHecho_(a.clave) }]]) ? 1 : 0;
  });
  return n;
}

// Activadores de versiones anteriores (siguen funcionando hasta que se corra activarTelegram otra vez)
function avisosManana() { enviarAvisos_(false); }
function avisosTarde() { enviarAvisos_(true); }

// Corre cada hora: si es una de las horas de aviso, manda lo que toque según la configuración
function avisosCadaHora() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TELEGRAM_TOKEN') || !tgChats_().length) return;
  MEMO_ = {};
  const ahora = new Date();
  const hora = Number(Utilities.formatDate(ahora, TZ, 'H'));
  const conf = confAvisos_();
  const k = conf.horas.indexOf(hora);
  if (k < 0) return;
  const turno = Utilities.formatDate(ahora, TZ, 'yyyyMMddHH');
  if (props.getProperty('aviso_turno') === turno) return; // ya se mandó en esta hora
  props.setProperty('aviso_turno', turno);
  const primera = k === 0;
  avisosPendientes_(hoy_()).filter((a) => (a.dias >= 0 ? (conf.porVencer === 'todas' || primera) : (conf.vencidos === 'todas' || primera)))
    .forEach((a) => telegramAvisarATodos_(textoAviso_(a), [[{ text: a.origen === 'transferencia' ? '✅ Ya lo transferí' : '✅ Ya lo pagué', callback_data: botonHecho_(a.clave) }]]));
}

// Revisa los mensajes del bot cada minuto: vincular, "Ya lo pagué" y /pendientes
function telegramRevisar() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TELEGRAM_TOKEN')) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    const offset = Number(props.getProperty('TG_OFFSET') || 0);
    const updates = tg_('getUpdates', { offset: offset, timeout: 0, allowed_updates: ['message', 'callback_query'] });
    if (!updates.length) return;
    props.setProperty('TG_OFFSET', String(updates[updates.length - 1].update_id + 1));
    lock.releaseLock();
    updates.forEach((u) => { try { procesarTelegram_(u); } catch (e) {} });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function procesarTelegram_(u) {
  const props = PropertiesService.getScriptProperties();
  const chats = tgChats_();
  if (u.message && u.message.text) {
    const chatId = u.message.chat.id, txt = String(u.message.text).trim();
    const vinculado = chats.find((c) => String(c.id) === String(chatId));
    const cod = (txt.match(/^\/?(?:start\s+|vincular\s*)?(\d{6})$/i) || [])[1];
    if (cod) {
      const cache = CacheService.getScriptCache();
      const quien = cache.get('tgcod_' + cod);
      if (!quien) { tg_('sendMessage', { chat_id: chatId, text: 'Ese código no sirve o ya caducó. Genera otro en la app: ⚙️ → Avisos por Telegram.' }); return; }
      cache.remove('tgcod_' + cod);
      const nombre = quien || (u.message.from && u.message.from.first_name) || 'Alguien';
      const nuevos = chats.filter((c) => String(c.id) !== String(chatId)).concat([{ id: chatId, nombre: nombre }]);
      props.setProperty('TG_CHATS', JSON.stringify(nuevos));
      tg_('sendMessage', { chat_id: chatId, parse_mode: 'HTML', text: '✅ Listo, ' + escHtml_(nombre) + '. Aquí te voy a avisar de los pagos que vienen, y te voy a seguir insistiendo hasta que se paguen.\n\nEscribe /pendientes para ver lo que falta pagar.' });
      return;
    }
    if (!vinculado) {
      tg_('sendMessage', { chat_id: chatId, text: 'Hola 👋 Para recibir avisos, abre la app Cuentas Casa → ⚙️ → Avisos por Telegram, genera un código y mándamelo aquí.' });
      return;
    }
    if (/^\/?pendientes/i.test(txt) || /^\/start/i.test(txt)) {
      MEMO_ = {};
      const lista = avisosPendientes_(hoy_());
      if (!lista.length) { tg_('sendMessage', { chat_id: chatId, text: '🎉 No hay pagos pendientes en los próximos ' + diasAntesAviso_() + ' días.' }); return; }
      lista.forEach((a) => tg_('sendMessage', { chat_id: chatId, parse_mode: 'HTML', text: textoAviso_(a), reply_markup: { inline_keyboard: [[{ text: a.origen === 'transferencia' ? '✅ Ya lo transferí' : '✅ Ya lo pagué', callback_data: botonHecho_(a.clave) }]] } }));
      return;
    }
    tg_('sendMessage', { chat_id: chatId, text: 'Escribe /pendientes para ver los pagos que faltan.' });
    return;
  }
  if (u.callback_query) {
    const q = u.callback_query, chatId = q.message && q.message.chat.id;
    const vinculado = chats.find((c) => String(c.id) === String(chatId));
    if (!vinculado) { tg_('answerCallbackQuery', { callback_query_id: q.id, text: 'Este chat no está vinculado' }); return; }
    const clave = claveDeBoton_(String(q.data || ''));
    if (!clave) { tg_('answerCallbackQuery', { callback_query_id: q.id, text: 'Ese botón ya no sirve' }); return; }
    MEMO_ = {};
    let res;
    try { res = avisoHecho_(clave, vinculado.nombre); datosCambiaron_(); }
    catch (e) { tg_('answerCallbackQuery', { callback_query_id: q.id, text: 'No se pudo: ' + (e.message || e) }); return; }
    tg_('answerCallbackQuery', { callback_query_id: q.id, text: res.ya ? 'Ya estaba marcado' : (String(clave).charAt(0) === 'x' ? '¡Listo! Marcado como transferido' : '¡Listo! Marcado como pagado') });
    const antes = q.message.text || '';
    try {
      tg_('editMessageText', { chat_id: chatId, message_id: q.message.message_id, parse_mode: 'HTML',
        text: '✅ <s>' + escHtml_(antes.split('\n').slice(1).join(' · ') || antes) + '</s>\n' + (String(clave).charAt(0) === 'x' ? 'Transferido' : 'Pagado') + ' · marcado por ' + escHtml_(vinculado.nombre)
          + (res.siguiente ? '\nPróximo aviso: ' + res.siguiente.split('-').reverse().join('/') : '') });
    } catch (e) {}
  }
}

// Código de 6 dígitos para vincular un chat (vale 10 minutos)
function telegramCodigo_(p) {
  if (!PropertiesService.getScriptProperties().getProperty('TELEGRAM_TOKEN')) throw new Error('Primero pon el TELEGRAM_TOKEN en las propiedades del script y corre activarTelegram');
  const cod = String(Math.floor(100000 + Math.random() * 900000));
  let nombre = '';
  const correo = String(p.quien || '').toLowerCase();
  if (correo) { const per = config_().personas.find((x) => x.correo === correo); nombre = per ? per.nombre : correo.split('@')[0]; }
  CacheService.getScriptCache().put('tgcod_' + cod, nombre || 'Alguien', 600);
  return { codigo: cod, bot: PropertiesService.getScriptProperties().getProperty('TG_BOT') || '' };
}

function telegramPrueba_() {
  const n = telegramAvisarATodos_('🔔 Prueba de Cuentas Casa: si ves esto, los avisos funcionan.');
  if (!n) throw new Error('No hay chats vinculados todavía');
  return { enviados: n };
}

function telegramQuitar_(p) {
  const nombre = String(p.nombre || '');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('TG_CHATS', JSON.stringify(tgChats_().filter((c) => c.nombre !== nombre)));
  return { ok: true };
}

// Ejecútala UNA vez desde el editor, después de poner TELEGRAM_TOKEN en las propiedades del script
function activarTelegram() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TELEGRAM_TOKEN')) throw new Error('Falta la propiedad TELEGRAM_TOKEN (Configuración del proyecto → Propiedades del script)');
  const yo = tg_('getMe', {});
  props.setProperty('TG_BOT', yo.username);
  try { tg_('deleteWebhook', {}); } catch (e) {}
  const mios = ['telegramRevisar', 'avisosManana', 'avisosTarde', 'avisosCadaHora'];
  ScriptApp.getProjectTriggers().forEach((t) => { if (mios.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('telegramRevisar').timeBased().everyMinutes(1).create();
  ScriptApp.newTrigger('avisosCadaHora').timeBased().everyHours(1).create();
  hojaAvisos_();
  Logger.log('Listo: bot @' + yo.username + ' conectado. Revisa mensajes cada minuto y manda avisos a las horas de ⚙️ en la app (ahora: ' + confAvisos_().horas.join(', ') + ' h).');
}


// =====================================================================
// Para compartir con otra familia: menú en el Sheet para configurarlo sin tocar código
// =====================================================================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Cuentas Casa')
    .addItem('1. Configurar por primera vez', 'configurarPrimeraVez')
    .addItem('2. Ver mi clave', 'verClave')
    .addItem('3. Avisos por Telegram (opcional)', 'configurarTelegram')
    .addSeparator()
    .addItem('Cómo actualizar', 'comoActualizar')
    .addToUi();
}

// ===== Actualizar =====
// El código más nuevo vive en GitHub. Para actualizar: pegarlo aquí, guardar e implementar una versión nueva
// en la misma implementación. La app avisa cuando hay versión nueva; los ajustes al Sheet se hacen solos.
function comoActualizar() {
  SpreadsheetApp.getUi().alert('Actualizar Cuentas Casa',
    'Tienes la versión ' + VERSION_PUENTE + '.\n\n'
    + '1. Abre el código nuevo: ' + URL_CODIGO_ + '\n'
    + '2. Aquí: Extensiones → Apps Script. Borra todo el código y pega el nuevo. Guarda.\n'
    + '3. Implementar → Gestionar implementaciones → lápiz → Versión: Nueva versión → Implementar.\n\n'
    + 'No hagas una implementación nueva: cambiaría la URL. Los ajustes al Sheet se hacen solos la primera vez que abran la app.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

// ===== Ajustes al Sheet que trae cada versión =====
// Cada paso revisa antes de cambiar, así que se puede correr las veces que sea.
function migrarSiHaceFalta_() {
  const props = PropertiesService.getScriptProperties();
  if (Number(props.getProperty('VERSION_SHEET') || 0) >= VERSION_PUENTE) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return;
  try {
    if (Number(props.getProperty('VERSION_SHEET') || 0) >= VERSION_PUENTE) return;
    migrar_();
    props.setProperty('VERSION_SHEET', String(VERSION_PUENTE));
    MEMO_ = null;
  } finally {
    lock.releaseLock();
  }
}

function migrar_() {
  // Parámetros que se agregaron con el tiempo (antes de "Cómo usar este archivo")
  const nuevos = [
    ['Días de quincena', '16, último', 'Días en que se programan las transferencias a los apartados (mitad y mitad). Números del 1 al 31 o la palabra último, separados por coma.'],
    ['Cuenta de apartados', '', 'Donde se guardan los apartados que no dicen cuenta en Categorías. Si la cambias de nombre en la app, se actualiza sola.'],
    ['Cuenta principal', '', 'De dónde sale el dinero que se pasa a los apartados. Vacío = el débito con más saldo.']
  ];
  const hp = SS.getSheetByName('Parámetros');
  if (hp) {
    nuevos.forEach((n) => {
      const col = hp.getRange(1, 1, hp.getLastRow(), 1).getValues().map((f) => String(f[0]).trim());
      if (col.indexOf(n[0]) >= 0) return;
      let i = col.indexOf('Cómo usar este archivo');
      if (i < 0) i = col.length;
      hp.insertRowBefore(i + 1);
      hp.getRange(i + 1, 1, 1, 3).setValues([n]);
    });
    // Archivos de antes: si no dice cuál es la cuenta de apartados, se toma la que se llama así (solo esta vez)
    if (!String(parametro_('Cuenta de apartados') || '').trim()) {
      const c = tabla_('Cuentas').find((x) => x['Activa'] === 'Sí' && /apartado/i.test(normal_(x['Nombre'])));
      if (c) ponerParametro_('Cuenta de apartados', String(c['Nombre']));
    }
    // Mes del dashboard: siempre desde el día 1 del mes de inicio
    const f6 = hp.getRange('B6').getFormula();
    if (f6 && f6.indexOf('DATE(YEAR') < 0 && /EDATE\(B2/i.test(f6)) hp.getRange('B6').setFormula('=EDATE(DATE(YEAR(B2),MONTH(B2),1),B5-1)');
  }
  // Meses de las tablas por mes: siempre el día 1 (con inicio a medio mes se descuadraban)
  const ini = "DATE(YEAR('Parámetros'!$B$2),MONTH('Parámetros'!$B$2),1)";
  const hr = SS.getSheetByName('Resumen mensual');
  if (hr) {
    const r = hr.getRange(2, 1, 36, 1), fs = r.getFormulas();
    if (fs[0][0] && fs[0][0].indexOf('DATE(YEAR') < 0 && /EDATE\(/i.test(fs[0][0])) r.setFormulas(fs.map((x, i) => ['=EDATE(' + ini + ',' + i + ')']));
  }
  // Saldos: un préstamo recibido este mes se empieza a pagar el mes que sigue (versión 3)
  const hs = SS.getSheetByName('Saldos');
  if (hs) {
    const enc = hs.getRange(1, 1, 1, hs.getLastColumn()).getValues()[0].map((x) => String(x).trim());
    const jPrest = enc.indexOf('Prestado este mes'), jProx = enc.indexOf('Próximo pago');
    if (enc.indexOf('Empieza a pagar el mes que sigue') < 0 && jPrest === 41 && jProx === 38) {
      if (hs.getMaxColumns() < 43) hs.insertColumnsAfter(hs.getMaxColumns(), 43 - hs.getMaxColumns());
      hs.getRange(1, 43).setValue('Empieza a pagar el mes que sigue');
      const filas = [];
      for (let r = 2; r <= 41; r++) filas.push(r);
      hs.getRange(2, 43, 40, 1).setFormulas(filas.map((r) => ["=AND(OR($B{r}=\"Cr\u00e9dito\",$B{r}=\"Por pagar\"),N(AP{r})>0,N(AP{r})>=N(T{r})-0.5)".split('{r}').join(r)]));
      hs.getRange(2, 39, 40, 1).setFormulas(filas.map((r) => ["=IF(AQ{r},IF(K{r}=\"Quincenal\",DATE(YEAR((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),15),IF(N(H{r})=0,\"\",DATE(YEAR((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MIN(N(H{r}),DAY(EOMONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1),0)))))),IF(AL{r}=0,\"\",IF(K{r}=\"Quincenal\",IF(DAY('Par\u00e1metros'!$B$3)<=15,DATE(YEAR('Par\u00e1metros'!$B$3),MONTH('Par\u00e1metros'!$B$3),15),IF(DAY('Par\u00e1metros'!$B$3)<=MIN(30,DAY(EOMONTH('Par\u00e1metros'!$B$3,0))),DATE(YEAR('Par\u00e1metros'!$B$3),MONTH('Par\u00e1metros'!$B$3),MIN(30,DAY(EOMONTH('Par\u00e1metros'!$B$3,0)))),DATE(YEAR((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),15))),IF(N(H{r})=0,\"\",IF(DAY('Par\u00e1metros'!$B$3)<=MIN(N(H{r}),DAY(EOMONTH('Par\u00e1metros'!$B$3,0))),DATE(YEAR('Par\u00e1metros'!$B$3),MONTH('Par\u00e1metros'!$B$3),MIN(N(H{r}),DAY(EOMONTH('Par\u00e1metros'!$B$3,0)))),DATE(YEAR((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MIN(N(H{r}),DAY(EOMONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1),0)))))))))".split('{r}').join(r)]));
    }
  }
  // Préstamos con fecha de primer pago (versión 4): columna en Cuentas y en Saldos
  const hc = SS.getSheetByName('Cuentas');
  if (hs && hc) {
    const encS = hs.getRange(1, 1, 1, hs.getLastColumn()).getValues()[0].map((x) => String(x).trim());
    if (encS.indexOf('Primer pago') < 0 && encS[42] === 'Empieza a pagar el mes que sigue') {
      const encC = hc.getRange(1, 1, 1, hc.getLastColumn()).getValues()[0].map((x) => String(x).trim());
      if (encC.indexOf('Primer pago') < 0) {
        const col = encC.lastIndexOf(encC.filter((x) => x).slice(-1)[0]) + 2;
        hc.getRange(1, col).setValue('Primer pago');
        hc.getRange(2, col, 40, 1).setNumberFormat('dd/mm/yyyy');
      }
      if (hs.getMaxColumns() < 44) hs.insertColumnsAfter(hs.getMaxColumns(), 44 - hs.getMaxColumns());
      hs.getRange(1, 44).setValue('Primer pago');
      const filas = [];
      for (let r = 2; r <= 41; r++) filas.push(r);
      const f_ = (t) => filas.map((r) => [t.split('{r}').join(r)]);
      hs.getRange(2, 44, 40, 1).setFormulas(f_("=IF($A{r}=\"\",\"\",IFERROR(IF(INDEX(Cuentas!$A$1:$Z$41,ROW(),MATCH(\"Primer pago\",Cuentas!$A$1:$Z$1,0))=\"\",\"\",INDEX(Cuentas!$A$1:$Z$41,ROW(),MATCH(\"Primer pago\",Cuentas!$A$1:$Z$1,0))),\"\"))")).setNumberFormat('dd/mm/yyyy');
      hs.getRange(2, 43, 40, 1).setFormulas(f_("=AND($AR{r}=\"\",OR($B{r}=\"Cr\u00e9dito\",$B{r}=\"Por pagar\"),N(AP{r})>0,N(AP{r})>=N(T{r})-0.5)"));
      hs.getRange(2, 39, 40, 1).setFormulas(f_("=IF(AND($AR{r}<>\"\",N($AR{r})>'Par\u00e1metros'!$B$3,N(AL{r})>0),$AR{r},IF(AQ{r},IF(K{r}=\"Quincenal\",DATE(YEAR((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),15),IF(N(H{r})=0,\"\",DATE(YEAR((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MIN(N(H{r}),DAY(EOMONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1),0)))))),IF(AL{r}=0,\"\",IF(K{r}=\"Quincenal\",IF(DAY('Par\u00e1metros'!$B$3)<=15,DATE(YEAR('Par\u00e1metros'!$B$3),MONTH('Par\u00e1metros'!$B$3),15),IF(DAY('Par\u00e1metros'!$B$3)<=MIN(30,DAY(EOMONTH('Par\u00e1metros'!$B$3,0))),DATE(YEAR('Par\u00e1metros'!$B$3),MONTH('Par\u00e1metros'!$B$3),MIN(30,DAY(EOMONTH('Par\u00e1metros'!$B$3,0)))),DATE(YEAR((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),15))),IF(N(H{r})=0,\"\",IF(DAY('Par\u00e1metros'!$B$3)<=MIN(N(H{r}),DAY(EOMONTH('Par\u00e1metros'!$B$3,0))),DATE(YEAR('Par\u00e1metros'!$B$3),MONTH('Par\u00e1metros'!$B$3),MIN(N(H{r}),DAY(EOMONTH('Par\u00e1metros'!$B$3,0)))),DATE(YEAR((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1)),MIN(N(H{r}),DAY(EOMONTH((EOMONTH('Par\u00e1metros'!$B$3,0)+1),0))))))))))"));
      const hr2 = SS.getSheetByName('Resumen mensual');
      if (hr2) {
        const fh = hr2.getRange(2, 8).getFormula();
        if (fh === "=IF($A2<'Par\u00e1metros'!$B$4,M2-N2,IF($A2='Par\u00e1metros'!$B$4,SUMPRODUCT((Saldos!$AL$2:$AL$41*(Saldos!$AP$2:$AP$41<=0))*((Saldos!$AL$2:$AL$41*(Saldos!$AP$2:$AP$41<=0))>=Saldos!$AO$2:$AO$41)+Saldos!$AO$2:$AO$41*((Saldos!$AL$2:$AL$41*(Saldos!$AP$2:$AP$41<=0))<Saldos!$AO$2:$AO$41))-N2,SUM(Saldos!$AL$2:$AL$41)))") hr2.getRange(2, 8, 36, 1).setFormulas(filas.slice(0, 36).map((r) => ["=IF($A{r}<'Par\u00e1metros'!$B$4,M{r}-N{r},IF($A{r}='Par\u00e1metros'!$B$4,SUMPRODUCT((Saldos!$AL$2:$AL$41*(((Saldos!$AR$2:$AR$41=\"\")*(Saldos!$AP$2:$AP$41<=0)+(Saldos!$AR$2:$AR$41<>\"\")*(Saldos!$AR$2:$AR$41<=EOMONTH($A{r},0)))>0))*((Saldos!$AL$2:$AL$41*(((Saldos!$AR$2:$AR$41=\"\")*(Saldos!$AP$2:$AP$41<=0)+(Saldos!$AR$2:$AR$41<>\"\")*(Saldos!$AR$2:$AR$41<=EOMONTH($A{r},0)))>0))>=Saldos!$AO$2:$AO$41)+Saldos!$AO$2:$AO$41*((Saldos!$AL$2:$AL$41*(((Saldos!$AR$2:$AR$41=\"\")*(Saldos!$AP$2:$AP$41<=0)+(Saldos!$AR$2:$AR$41<>\"\")*(Saldos!$AR$2:$AR$41<=EOMONTH($A{r},0)))>0))<Saldos!$AO$2:$AO$41))-N{r},SUMPRODUCT(Saldos!$AL$2:$AL$41*(((Saldos!$AR$2:$AR$41=\"\")+(Saldos!$AR$2:$AR$41<=EOMONTH($A{r},0)))>0))))".split('{r}').join(r)]));
      }
    }
  }
  // Rendimientos (versión 5): hoja propia, columna en Cuentas y en Saldos. Suben el saldo de la cuenta
  // pero no son ingresos (no cuentan en el plan, el cierre ni el arrastre).
  if (hs && hc) {
    let hrd = SS.getSheetByName('Rendimientos');
    if (!hrd) {
      // Junto a las otras hojas de captura (antes de Estados de cuenta), con su mismo color y encabezado
      const he = SS.getSheetByName('Estados de cuenta'), hm = SS.getSheetByName('Movimientos');
      hrd = he ? SS.insertSheet('Rendimientos', he.getIndex() - 1) : SS.insertSheet('Rendimientos');
      hrd.getRange(1, 1, 1, 7).setValues([['Fecha', 'Descripción', 'Importe', 'Cuenta', 'Nota', 'Registrado por', 'ID']]).setFontWeight('bold');
      try {
        if (hm) {
          if (hm.getTabColor()) hrd.setTabColor(hm.getTabColor());
          hm.getRange(1, 1, 1, 7).copyTo(hrd.getRange(1, 1, 1, 7), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
        }
      } catch (e) {}
      hrd.setFrozenRows(1);
      hrd.getRange(2, 1, hrd.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy');
      const hi = SS.getSheetByName('Ingresos');
      hrd.getRange(2, 3, hrd.getMaxRows() - 1, 1).setNumberFormat(hi ? hi.getRange(2, 3).getNumberFormat() : '"$"#,##0.00;-"$"#,##0.00;"-"');
    }
    const encC = hc.getRange(1, 1, 1, hc.getLastColumn()).getValues()[0].map((x) => String(x).trim());
    if (encC.indexOf('Genera rendimientos') < 0) {
      const col = encC.lastIndexOf(encC.filter((x) => x).slice(-1)[0]) + 2;
      if (hc.getMaxColumns() < col) hc.insertColumnsAfter(hc.getMaxColumns(), col - hc.getMaxColumns());
      hc.getRange(1, col).setValue('Genera rendimientos');
    }
    const encS = hs.getRange(1, 1, 1, hs.getLastColumn()).getValues()[0].map((x) => String(x).trim());
    if (encS.indexOf('Rendimientos') < 0 && encS[43] === 'Primer pago' && encS[18] === 'Neto actual') {
      if (hs.getMaxColumns() < 45) hs.insertColumnsAfter(hs.getMaxColumns(), 45 - hs.getMaxColumns());
      hs.getRange(1, 45).setValue('Rendimientos');
      const filas = [];
      for (let r = 2; r <= 41; r++) filas.push(r);
      const f_ = (t) => filas.map((r) => [t.split('{r}').join(r)]);
      hs.getRange(2, 45, 40, 1).setFormulas(f_("=IF($A{r}=\"\",0,SUMIFS(Rendimientos!$C$2:$C$5001,Rendimientos!$D$2:$D$5001,$A{r},Rendimientos!$A$2:$A$5001,\">=\"&'Par\u00e1metros'!$B$2,Rendimientos!$A$2:$A$5001,\"<=\"&'Par\u00e1metros'!$B$3))"))
        .setNumberFormat(hs.getRange(2, 19).getNumberFormat());
      const rs = hs.getRange(2, 19, 40, 1), fs = rs.getFormulas();
      if (fs.every((x, i) => x[0] === '=M{r}-N{r}-O{r}+P{r}+Q{r}-R{r}'.split('{r}').join(i + 2))) rs.setFormulas(f_('=M{r}-N{r}-O{r}+P{r}+Q{r}-R{r}+N(AS{r})'));
    }
  }
  ['Presupuesto por mes', 'Real por mes'].forEach((n) => {
    const h = SS.getSheetByName(n);
    if (!h) return;
    const r = h.getRange(1, 6, 1, 36), fs = r.getFormulas();
    if (fs[0][0] && fs[0][0].indexOf('DATE(YEAR') < 0 && /EDATE\(/i.test(fs[0][0])) r.setFormulas([fs[0].map((x, i) => '=EDATE(' + ini + ',' + i + ')')]);
  });
}

// Escribe un valor en Parámetros, buscando la fila por su nombre (columna A)
function ponerParametro_(nombre, valor) {
  const h = SS.getSheetByName('Parámetros');
  const col = h.getRange(1, 1, h.getLastRow(), 1).getValues();
  const i = col.findIndex((f) => String(f[0]).trim() === nombre);
  if (i < 0) throw new Error('No encontré "' + nombre + '" en Parámetros');
  h.getRange(i + 1, 2).setValue(valor);
}

function configurarPrimeraVez() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('CLAVE')) {
    const r = ui.alert('Esto ya estaba configurado', 'Si sigues, se crea una clave NUEVA (la app pedirá la nueva) y se desconecta Telegram. ¿Seguir?', ui.ButtonSet.YES_NO);
    if (r !== ui.Button.YES) return;
  }
  // 1. Quiénes la usan
  const r1 = ui.prompt('Paso 1 de 2 · ¿Quiénes van a usar la app?',
    'Escribe Nombre=correo de cada persona, separados por punto y coma.\nEjemplo: Juan=juan@gmail.com; Laura=laura@gmail.com', ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  const personas = r1.getResponseText().split(';').map((t) => t.trim()).filter(Boolean).map((t) => {
    const k = t.indexOf('=');
    return k > 0 ? { nombre: t.slice(0, k).trim(), correo: t.slice(k + 1).trim().toLowerCase() } : null;
  });
  if (!personas.length || personas.some((x) => !x || !x.nombre || x.correo.indexOf('@') < 0)) {
    ui.alert('Revisa el formato', 'Debe ser Nombre=correo, separados por punto y coma. Vuelve a empezar desde el menú Cuentas Casa.', ui.ButtonSet.OK);
    return;
  }
  // 2. Desde qué día
  const hoy = hoy_();
  const r2 = ui.prompt('Paso 2 de 2 · ¿Desde qué día empiezan?',
    'Escribe día/mes/año, por ejemplo ' + hoy.getDate() + '/' + (hoy.getMonth() + 1) + '/' + hoy.getFullYear() + '.\nLos saldos iniciales de sus cuentas deben ser los de ese día.\n(Si lo dejas vacío, empiezan hoy.)', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  let inicio = hoy;
  const txtFecha = String(r2.getResponseText() || '').trim();
  const fd = txtFecha.match(/^(\d{1,2})\s*[\/\-]\s*(\d{1,2})\s*[\/\-]\s*(\d{4})$/);
  const fm = txtFecha.match(/^(\d{1,2})\s*[\/\-]\s*(\d{4})$/);
  if (fd) inicio = new Date(Number(fd[3]), Number(fd[2]) - 1, Number(fd[1]));
  else if (fm) inicio = new Date(Number(fm[2]), Number(fm[1]) - 1, 1);
  else if (txtFecha) { ui.alert('No entendí la fecha', 'Escríbela como 23/12/2026. Vuelve a empezar desde el menú Cuentas Casa.', ui.ButtonSet.OK); return; }
  if (fd && (inicio.getDate() !== Number(fd[1]) || inicio.getMonth() !== Number(fd[2]) - 1)) { ui.alert('Esa fecha no existe', 'Revísala y vuelve a empezar desde el menú Cuentas Casa.', ui.ButtonSet.OK); return; }

  // Lo que venga de otra copia (clave, Telegram, activadores) se borra
  props.deleteAllProperties();
  ScriptApp.getProjectTriggers().forEach((t) => ScriptApp.deleteTrigger(t));
  const clave = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  props.setProperty('CLAVE', clave);

  ponerParametro_('Fecha de inicio', inicio);
  ponerParametro_('Personas de la app', personas.map((x) => x.nombre + '=' + x.correo).join('; '));
  ponerParametro_('Saludo de la app', personas.map((x) => x.nombre).join(' y '));
  ScriptApp.newTrigger('cargosFijosDiario').timeBased().everyDays(1).atHour(1).inTimezone(TZ).create();
  SpreadsheetApp.flush();

  ui.alert('¡Listo! Esta es su clave', clave + '\n\nApúntenla: la van a poner en la app (también la ven en Cuentas Casa → Ver mi clave).\n\n'
    + 'Siguiente paso: Extensiones → Apps Script → Implementar → Nueva implementación → Aplicación web. '
    + 'Ejecutar como: Yo. Quién tiene acceso: Cualquier usuario. Copien la URL que termina en /exec.', ui.ButtonSet.OK);
}

function verClave() {
  const c = PropertiesService.getScriptProperties().getProperty('CLAVE');
  SpreadsheetApp.getUi().alert('Su clave', c || 'Todavía no está configurado. Usa Cuentas Casa → Configurar por primera vez.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function configurarTelegram() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CLAVE')) { ui.alert('Primero configura', 'Usa antes Cuentas Casa → Configurar por primera vez.', ui.ButtonSet.OK); return; }
  const r = ui.prompt('Avisos por Telegram',
    'En Telegram, habla con @BotFather, manda /newbot y sigue los pasos. Al final te da un token (números, dos puntos y letras). Pégalo aquí:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const token = r.getResponseText().trim();
  if (!/^\d+:[\w-]{20,}$/.test(token)) { ui.alert('Ese no parece un token', 'Debe verse como 123456789:AAH… Revisa que lo copiaste completo.', ui.ButtonSet.OK); return; }
  props.setProperty('TELEGRAM_TOKEN', token);
  props.deleteProperty('TG_CHATS'); props.deleteProperty('TG_OFFSET');
  try {
    activarTelegram();
    ui.alert('¡Bot conectado!', 'Bot @' + props.getProperty('TG_BOT') + '. Ahora en la app: ⚙️ → Avisos por Telegram → Vincular mi Telegram.', ui.ButtonSet.OK);
  } catch (e) {
    props.deleteProperty('TELEGRAM_TOKEN');
    ui.alert('No se pudo conectar', String(e.message || e) + '\n\nSi dice Unauthorized, el token no está completo o no es el correcto.', ui.ButtonSet.OK);
  }
}

// Solo para quien comparte la plantilla: correr en la copia antes de compartirla.
// Borra los registros, el plan y los meses planeados (deja encabezados, cuentas y categorías),
// quita claves, Telegram y activadores. Por seguridad solo corre si el archivo se llama "... plantilla ...".
function prepararPlantilla() {
  if (!/plantilla/.test(normal_(SS.getName()))) {
    throw new Error('Este archivo no se llama "plantilla". Para no borrar datos reales, renómbralo (por ejemplo "Cuentas Casa (plantilla)") y vuelve a correrlo.');
  }
  ['Gastos', 'Ingresos', 'Movimientos', 'Rendimientos', 'Estados de cuenta', HOJA_PLAN_, 'Meses planeados', 'Recurrentes', 'Avisos de pago', 'Metas'].forEach((n) => {
    const h = SS.getSheetByName(n);
    if (h && h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, h.getLastColumn()).clearContent();
  });
  // Sin cuentas ni categorías: cada familia las da de alta la primera vez que abre la app
  ['Cuentas', 'Categorías'].forEach((n) => {
    const h = SS.getSheetByName(n);
    if (h && h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, h.getLastColumn()).clearContent();
  });
  SS.getSheets().filter((h) => /^respaldo/i.test(h.getName())).forEach((h) => SS.deleteSheet(h));
  ['Saludo de la app', 'Personas de la app', 'Cuenta de apartados', 'Cuenta principal'].forEach((p) => { try { ponerParametro_(p, ''); } catch (e) {} });
  PropertiesService.getScriptProperties().deleteAllProperties();
  ScriptApp.getProjectTriggers().forEach((t) => ScriptApp.deleteTrigger(t));
  Logger.log('Plantilla lista: sin cuentas, sin categorías, sin registros, sin plan, sin claves, sin Telegram y sin activadores.');
}



// =====================================================================
// Fase 9: apartados (categorías que se juntan mes a mes)
// Lo presupuestado cada mes se aparta (se cuenta como compromiso del mes) y lo que no se gasta
// se acumula. Los gastos de un apartado salen de lo juntado y no del presupuesto del mes.
// =====================================================================
function apartados_(hoy, hasta) {
  hoy = hoy || hoy_();
  const mesHoy = new Date(hoy.getFullYear(), hoy.getMonth(), 1);
  // hasta: mes hasta el que se suma (por omisión, el mes en curso); nunca después del mes en curso
  const tope = hasta && hasta < mesHoy ? new Date(hasta.getFullYear(), hasta.getMonth(), 1) : mesHoy;
  const cats = tabla_('Categorías').filter((c) => c['Nombre'] && c['Tipo'] === 'Gasto' && c['Fija o variable'] === 'Apartado');
  if (!cats.length) return [];
  const pm = SS.getSheetByName('Presupuesto por mes').getDataRange().getValues();
  const rm = SS.getSheetByName('Real por mes').getDataRange().getValues();
  const fila = (vals, n) => vals.slice(1).find((f) => String(f[0]) === n) || [];
  const ini = tabla_('Parámetros').find((x) => x['Parámetro'] === 'Fecha de inicio');
  const fechaInicio = ini && esFecha_(ini['Valor']) ? ini['Valor'] : new Date(2000, 0, 1);
  return cats.map((c) => {
    const n = String(c['Nombre']);
    const d0 = esFecha_(c['Desde']) ? c['Desde'] : fechaInicio;
    const desde = new Date(d0.getFullYear(), d0.getMonth(), 1);
    const fp = fila(pm, n), fr = fila(rm, n);
    let aportado = 0, gastado = 0, esteMes = 0;
    pm[0].forEach((v, i) => {
      if (!esFecha_(v) || v < desde || v > tope) return;
      aportado += num_(fp[i]);
      if (v.getTime() === mesHoy.getTime()) esteMes = num_(fp[i]);
    });
    rm[0].forEach((v, i) => { if (esFecha_(v) && v >= desde && v <= tope) gastado += num_(fr[i]); });
    return {
      nombre: n, activa: c['Activa'] !== 'No', desde: txtFecha_(desde), meta: num_(c['Meta mensual']),
      cuenta: String(c['Cuenta'] || ''), metaTotal: num_(c['Meta total']), fechaMeta: esFecha_(c['Fecha meta']) ? txtFecha_(c['Fecha meta']) : '',
      esteMes: r2_(esteMes), aportado: r2_(aportado), gastado: r2_(gastado), saldo: r2_(aportado - gastado),
      empieza: desde > mesHoy
    };
  });
}

// Para el Inicio: lo juntado en cada apartado y si cuadra con la cuenta donde se guarda
function resumenApartados_(hoy) {
  const lista = apartados_(hoy).filter((a) => a.activa || Math.abs(a.saldo) > 0.5);
  if (!lista.length) return null;
  const total = r2_(lista.reduce((t, a) => t + a.saldo, 0));
  // Cada apartado se guarda en una cuenta (columna Cuenta de Categorías); sin cuenta, la de Parámetros › Cuenta de apartados
  const saldos = tabla_('Saldos').filter((s) => s['Activa'] === 'Sí');
  const def = cuentaApartados_(saldos);
  const porDefecto = saldos.find((s) => String(s['Cuenta']) === def);
  const grupos = {};
  lista.forEach((a) => {
    const s = saldos.find((x) => String(x['Cuenta']) === a.cuenta) || porDefecto;
    a.cuenta = s ? String(s['Cuenta']) : '';
    const k = a.cuenta;
    grupos[k] = grupos[k] || { nombre: k, total: 0, saldo: s ? r2_(num_(s['Saldo o deuda'])) : null };
    grupos[k].total += a.saldo;
  });
  const cuentas = Object.keys(grupos).map((k) => {
    const g = grupos[k];
    g.total = r2_(g.total);
    g.diferencia = g.saldo == null ? null : r2_(g.total - g.saldo);
    return g;
  });
  const principal = cuentas.find((g) => g.nombre && porDefecto && g.nombre === String(porDefecto['Cuenta'])) || cuentas.find((g) => g.nombre);
  return {
    lista: lista, total: total, cuentas: cuentas.filter((g) => g.nombre),
    cuenta: principal ? { nombre: principal.nombre, saldo: principal.saldo, diferencia: principal.diferencia } : null
  };
}


// =====================================================================
// Fase 11: transferencias a los apartados según el plan del mes
// Lo planeado en apartados se agrupa por la cuenta donde se guarda y se reparte entre los días de quincena
// (Parámetros › "Días de quincena", por omisión "16, último"). Cada parte se quita sola cuando los movimientos
// del mes hacia esa cuenta ya cubren lo que tocaba, o si se marca "Ya lo hice".
// =====================================================================
function diasQuincena_() {
  const fila = tabla_('Parámetros').find((x) => x['Parámetro'] === 'Días de quincena');
  const txt = fila && String(fila['Valor']).trim() ? String(fila['Valor']) : '16, último';
  const out = [];
  txt.split(/[,;y]+/).forEach((t) => {
    const n = normal_(t).trim();
    if (!n) return;
    if (/^ult/.test(n)) out.push('ultimo');
    else { const v = Math.round(Number(n)); if (v >= 1 && v <= 31) out.push(v); }
  });
  return out.length ? out : [16, 'ultimo'];
}

// Valor de un renglón de Parámetros ('' si no existe)
function parametro_(nombre) {
  const f = tabla_('Parámetros').find((x) => String(x['Parámetro']).trim() === nombre);
  return f ? f['Valor'] : '';
}
function fechaInicio_() {
  const v = parametro_('Fecha de inicio');
  return esFecha_(v) ? v : null;
}

// Cuenta donde se guardan los apartados que no dicen cuenta: Parámetros › "Cuenta de apartados";
// si no, la que más usan los apartados en la columna Cuenta de Categorías. (Archivos viejos: la que diga "apartado".)
function cuentaApartados_(saldos) {
  saldos = saldos || tabla_('Saldos').filter((s) => s['Activa'] === 'Sí');
  const existe = (n) => !!n && saldos.some((s) => String(s['Cuenta']) === n);
  const p = String(parametro_('Cuenta de apartados') || '').trim();
  if (existe(p)) return p;
  const usos = {};
  tabla_('Categorías').forEach((c) => {
    const k = String(c['Cuenta'] || '').trim();
    if (c['Fija o variable'] === 'Apartado' && existe(k)) usos[k] = (usos[k] || 0) + 1;
  });
  const top = Object.keys(usos).sort((a, b) => usos[b] - usos[a])[0];
  if (top) return top;
  const viejo = saldos.find((s) => /apartado/i.test(normal_(s['Cuenta'])));
  return viejo ? String(viejo['Cuenta']) : '';
}
// Todas las cuentas que guardan apartados (para no confundirlas con la cuenta del día a día)
function cuentasDeApartados_(saldos) {
  saldos = saldos || tabla_('Saldos').filter((s) => s['Activa'] === 'Sí');
  const set = {};
  const def = cuentaApartados_(saldos);
  if (def) set[def] = true;
  tabla_('Categorías').forEach((c) => {
    const k = String(c['Cuenta'] || '').trim();
    if (c['Fija o variable'] === 'Apartado' && k && saldos.some((s) => String(s['Cuenta']) === k)) set[k] = true;
  });
  return set;
}

// Cuenta de la que sale el dinero para los apartados: Parámetros › "Cuenta principal";
// si está vacía, el débito con más saldo que no sea de apartados
function debitoPrincipal_() {
  const saldos = tabla_('Saldos').filter((s) => s['Activa'] === 'Sí');
  const p = String(parametro_('Cuenta principal') || '').trim();
  if (p && saldos.some((s) => String(s['Cuenta']) === p)) return p;
  const ap = cuentasDeApartados_(saldos);
  const deb = saldos.filter((s) => s['Tipo'] === 'Débito' && !ap[String(s['Cuenta'])])
    .sort((a, b) => num_(b['Saldo o deuda']) - num_(a['Saldo o deuda']));
  return deb.length ? String(deb[0]['Cuenta']) : '';
}

function transferenciasMes_(hoy) {
  hoy = hoy || hoy_();
  const y = hoy.getFullYear(), m = hoy.getMonth();
  const M = new Date(y, m, 1), clave = claveMes_(M), ultimo = new Date(y, m + 1, 0).getDate();
  const pm = SS.getSheetByName('Presupuesto por mes').getDataRange().getValues();
  const col = pm[0].findIndex((v) => esFecha_(v) && claveMes_(v) === clave);
  if (col < 0) return [];
  const planDe = {};
  pm.slice(1).forEach((f) => { if (f[0]) planDe[String(f[0])] = num_(f[col]); });
  const saldos = tabla_('Saldos').filter((s) => s['Activa'] === 'Sí');
  const def = cuentaApartados_(saldos);
  const porDefecto = saldos.find((s) => String(s['Cuenta']) === def);
  const totales = {};
  tabla_('Categorías').forEach((c) => {
    if (!c['Nombre'] || c['Tipo'] !== 'Gasto' || c['Fija o variable'] !== 'Apartado') return;
    const v = planDe[String(c['Nombre'])] || 0;
    if (v <= 0.004) return;
    const s = saldos.find((x) => String(x['Cuenta']) === String(c['Cuenta'] || '')) || porDefecto;
    if (!s) return;
    const k = String(s['Cuenta']);
    totales[k] = (totales[k] || 0) + v;
  });
  const movs = tabla_('Movimientos').filter((x) => esFecha_(x['Fecha']) && mismoMes_(x['Fecha'], y, m));
  const dias = diasQuincena_().map((d) => (d === 'ultimo' ? ultimo : Math.min(d, ultimo)))
    .filter((d, i, a) => a.indexOf(d) === i).sort((a, b) => a - b);
  const fechaDia = (d) => txtFecha_(new Date(y, m, d));
  const desde = debitoPrincipal_();
  const out = [];
  Object.keys(totales).forEach((cuenta) => {
    const total = r2_(totales[cuenta]), n = dias.length;
    const parte = r2_(Math.floor(total / n * 100) / 100);
    const transferido = movs.filter((x) => String(x['Cuenta destino']) === cuenta && String(x['Cuenta origen']) !== cuenta).reduce((t, x) => t + num_(x['Importe']), 0);
    let acum = 0;
    dias.forEach((d, i) => {
      const monto = i === n - 1 ? r2_(total - parte * (n - 1)) : parte;
      acum = r2_(acum + monto);
      if (transferido >= acum - 0.5) return;
      out.push({
        clave: 'x|' + fechaDia(d) + '|' + cuenta + '|' + (i + 1), nombre: 'Pasar a ' + cuenta, hacia: cuenta, desde: desde,
        monto: r2_(Math.min(monto, acum - transferido)), fecha: fechaDia(d), parte: i + 1, partes: n
      });
    });
  });
  // Usar de ahorro (decidido al planear): sacar de la cuenta de ahorro a tu débito, en la primera quincena
  const pl = mesesPlaneados_()[clave];
  if (pl && pl.ahorro > 0.5 && pl.cuentaAhorro) {
    const sacado = movs.filter((x) => String(x['Cuenta origen']) === pl.cuentaAhorro && String(x['Cuenta destino']) !== pl.cuentaAhorro).reduce((t, x) => t + num_(x['Importe']), 0);
    if (sacado < pl.ahorro - 0.5) out.push({ clave: 'x|' + fechaDia(dias[0]) + '|' + pl.cuentaAhorro + '|ahorro', nombre: 'Sacar de ' + pl.cuentaAhorro, hacia: desde, desde: pl.cuentaAhorro, monto: r2_(pl.ahorro - sacado), fecha: fechaDia(dias[0]), parte: 1, partes: 1, ahorro: true });
  }
  return out.sort((a, b) => (a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : 0));
}
