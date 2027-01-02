// ═══════════════════════════════════════════════════════════════════════════
//  App Patrimonio · lógica del servidor (Apps Script)
//  Este archivo vive en GitHub y lo carga Arranque.gs. No contiene claves:
//  llegan en CONFIG. Se ejecuta como cuerpo de función: new Function('CONFIG', código).
// ═══════════════════════════════════════════════════════════════════════════
// ───────────────────────── Receptor de MacroDroid (registro al instante) ─────────────────────────
const APPS_PERMITIDAS = ['yape', 'bcp', 'sip', 'oh', 'io', 'bbva', 'interbank', 'plin'];

function doPost_(e) {
  try {
    const bruto = (e && e.postData && e.postData.contents) || '';
    // Pedidos de la app «Patrimonio» (traen "accion")
    if (bruto.indexOf('"accion"') !== -1) {
      let pedido = null;
      try { pedido = JSON.parse(bruto); } catch (errApp) { return texto_('json inválido'); }
      return manejarApp_(pedido);
    }
    // Notificaciones de MacroDroid: deben traer la clave
    if (bruto.indexOf(CONFIG.CLAVE_MACRODROID) === -1) return texto_('clave inválida');
    let datos;
    try { datos = JSON.parse(bruto.replace(/\r?\n|\r/g, ' ')); }
    catch (errJson) {
      const app = (bruto.match(/"app"\s*:\s*"([^"]*)"/) || [])[1] || 'desconocida';
      datos = { app: app, titulo: '(formato irregular)', texto: bruto.split(CONFIG.CLAVE_MACRODROID).join('***') };
    }
    const app = String(datos.app || '');
    if (!APPS_PERMITIDAS.some(a => app.toLowerCase().includes(a)) && datos.titulo !== '(formato irregular)') return texto_('app ignorada');
    const titulo = String(datos.titulo || ''), texto = String(datos.texto || '');
    const hoja = SpreadsheetApp.getActive().getSheetByName('Notificaciones');
    const ultima = hoja.getLastRow();
    if (ultima > 1) {
      const desde = Math.max(2, ultima - 9), ahora = new Date();
      const rep = hoja.getRange(desde, 1, ultima - desde + 1, 4).getValues()
        .some(f => f[1] === app && f[2] === titulo && f[3] === texto && (ahora - new Date(f[0])) < 120000);
      if (rep) return texto_('duplicada');
    }
    hoja.appendRow([new Date(), app, titulo, texto, 'No', '']);
    // Registro inmediato del movimiento (sin esperar la ronda de 5 minutos)
    try { procesarRapido_(); } catch (eR) { console.log('rápido: ' + eR.message); }
    return texto_('ok');
  } catch (err) {
    return texto_('error: ' + err.message);
  }
}

function texto_(m) { return ContentService.createTextOutput(m).setMimeType(ContentService.MimeType.TEXT); }

function procesarRapido_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return;
  try {
    SpreadsheetApp.flush();
    const ctx = contexto_();
    procesarMacroDroid_(ctx);
    escribirFilas_(ctx);
    try { emparejarInterbank_(ctx.ss); } catch (e) { console.log('emparejar: ' + e.message); }
    if (ctx.filas.length) { try { alertas_(ctx.ss); } catch (e) { console.log('alertas: ' + e.message); } }
  } finally { lock.releaseLock(); }
}

// ───────────────────────── Préstamos: lectura y coincidencia de nombres ─────────────────────────
function prestamosActivos_(ss) {
  const h = ss.getSheetByName('Préstamos');
  const n = h.getLastRow();
  if (n < 2) return [];
  return h.getRange(2, 1, n - 1, Math.min(9, h.getMaxColumns())).getValues().map((r, i) => ({
    fila: i + 2, nombre: String(r[0]).replace(/\s*\(usted le debe\)\s*/i, '').trim(), pend: Number(r[4]) || 0, fecha: r[7], vence: r[8]
  })).filter(p => p.nombre && p.nombre.toUpperCase() !== 'TOTAL' && Math.abs(p.pend) > 0.004);
}

function tokens_(s) {
  return String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\(.*?\)/g, ' ')
    .replace(/[^a-zñ ]/g, ' ').trim().split(/\s+/).filter(w => w.length > 1);
}

// Compara un nombre de Yape («Alejandra Vil*») con el de la hoja («Alejandra Villanueva»)
function coincidencia_(yape, registro) {
  const a = tokens_(yape), b = tokens_(registro);
  if (!a.length || !b.length || a[0] !== b[0]) return 0;
  if (a.length < 2 || b.length < 2) return 1;                   // solo el primer nombre: dudoso
  const resto = b.slice(1);
  return resto.some(w => w.indexOf(a[1]) === 0 || a[1].indexOf(w) === 0) ? 2 : 1;
}

// tipo 'debo' = deudas propias (pendiente negativo) · 'cobro' = le deben (pendiente positivo)
function buscarPrestamo_(ctx, nombre, tipo) {
  const cands = (ctx.prest || []).filter(p => tipo === 'debo' ? p.pend < 0 : p.pend > 0)
    .map(p => ({ p: p, c: coincidencia_(nombre, p.nombre) })).filter(x => x.c > 0)
    .sort((x, y) => y.c - x.c);
  if (!cands.length) return null;
  const mejor = cands[0], empate = cands.filter(x => x.c === mejor.c).length > 1;
  return { fila: mejor.p.fila, nombre: mejor.p.nombre, pend: Math.abs(mejor.p.pend), exacto: mejor.c === 2 && !empate };
}

// ───────────────────────── Deudas propias ─────────────────────────
function aplicarPagoDeuda_(fila, monto, detalle) {
  const h = SpreadsheetApp.getActive().getSheetByName('Préstamos');
  const r = h.getRange(fila, 1, 1, 7).getValues()[0];
  const debe = Math.abs(Number(r[2]) || 0), pagadoAntes = Math.abs(Number(r[3]) || 0);
  const pagado = Math.round((pagadoAntes + monto) * 100) / 100;
  const hoy = Utilities.formatDate(new Date(), 'America/Lima', 'dd/MM/yyyy');
  h.getRange(fila, 4).setValue(-pagado);                         // en deudas propias, «Cobrado» se lleva en negativo
  const saldada = pagado >= debe - 0.009;
  h.getRange(fila, 7).setValue((saldada ? 'Pagada el ' + hoy : 'Pago parcial de S/ ' + monto.toFixed(2) + ' el ' + hoy) + ' · ' + detalle + ' | ' + r[6]);
  return { ok: true, saldada: saldada, pendiente: Math.max(0, Math.round((debe - pagado) * 100) / 100) };
}

// Pago de una deuda propia marcado desde la app (con el movimiento de salida o en efectivo)
function pagoDeudaApp_(prestamoFila, monto, movFila) {
  monto = Math.round(Number(monto) * 100) / 100;
  if (!(monto > 0)) return { error: 'monto inválido' };
  const ss = SpreadsheetApp.getActive(), mov = ss.getSheetByName('Movimientos');
  const p = ss.getSheetByName('Préstamos').getRange(Number(prestamoFila), 1, 1, 1).getValues()[0];
  const nombre = String(p[0]).replace(/\s*\(usted le debe\)\s*/i, '').trim();
  let detalle = 'en efectivo u otro medio';
  if (movFila) {
    const r = mov.getRange(Number(movFila), 1, 1, 10).getValues()[0];
    mov.getRange(Number(movFila), 4, 1, 2).setValues([['Interno', 'Pago de deuda a ' + nombre]]);
    mov.getRange(Number(movFila), 10).setValue('Pago de deuda propia (marcado en la app); no es gasto nuevo');
    detalle = 'movimiento del ' + Utilities.formatDate(r[0] instanceof Date ? r[0] : new Date(), 'America/Lima', 'dd/MM HH:mm') + ' · fila ' + movFila;
  } else {
    mov.getRange(mov.getLastRow() + 1, 1, 1, 10).setValues([[new Date(), Utilities.formatDate(new Date(), 'America/Lima', 'HH:mm'), 'Efectivo', 'Interno', 'Pago de deuda a ' + nombre, monto, -monto, 'App', '—', 'Pago en efectivo de deuda propia']]);
  }
  return aplicarPagoDeuda_(Number(prestamoFila), monto, detalle);
}

// ───────────────────────── Nuevo préstamo o deuda propia desde la app ─────────────────────────
function nuevoApp_(d) {
  const nombre = String(d.nombre || '').trim(), monto = Math.round(Number(d.monto) * 100) / 100;
  if (!nombre || !(monto > 0)) return { error: 'datos incompletos' };
  const hoy = Utilities.formatDate(new Date(), 'America/Lima', 'dd/MM/yyyy');
  const motivo = String(d.motivo || '').trim();
  const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos');
  const ahora = new Date(), hora = Utilities.formatDate(ahora, 'America/Lima', 'HH:mm');
  if (d.deudaPropia) {
    const fila = nuevoPrestamo_(nombre + ' (usted le debe)', -monto, 'DEUDA PROPIA: ' + (motivo || 'sin detalle') + ' · registrada en la app ' + hoy);
    // Lo que otro pagó por usted es gasto suyo, aunque todavía no salga dinero
    mov.getRange(mov.getLastRow() + 1, 1, 1, 10).setValues([[ahora, hora, 'Deuda con terceros', 'Gasto', 'Le debe a ' + nombre + (motivo ? ' – ' + motivo : ''), monto, -monto, 'App', '—', 'Deuda propia (Préstamos fila ' + fila + ')']]);
    return { ok: true, fila: fila };
  }
  const devolver = Math.round(Number(d.devolver) * 100) / 100;
  const conInteres = devolver > monto + 0.004;
  const fila = nuevoPrestamo_(nombre, monto, (motivo || 'Préstamo') + ' · registrado en la app ' + hoy + (conInteres ? '; devuelve S/ ' + devolver.toFixed(2) + ' (interés S/ ' + (devolver - monto).toFixed(2) + ')' : '; sin interés'));
  if (conInteres || d.vence) vence_(fila, d.vence || '', conInteres ? devolver : null);
  if (d.mov) {
    // Salió de un gasto suyo (p. ej. pagó por un amigo): esa parte deja de ser gasto propio
    mov.getRange(mov.getLastRow() + 1, 1, 1, 10).setValues([[ahora, hora, 'Préstamos por cobrar', 'Gasto', 'Parte de ' + nombre + ' por cobrar' + (motivo ? ' – ' + motivo : ''), monto, monto, 'App', '—', 'Gasto compartido (movimiento fila ' + d.mov + '; Préstamos fila ' + fila + ')']]);
  }
  return { ok: true, fila: fila };
}

// ───────────────────────── Dividir un gasto con amigos ─────────────────────────
// partes: [{ nombre, monto, estado: 'debe' | 'pagado', movPago: fila|null }]
function dividir_(movFila, partes) {
  const ss = SpreadsheetApp.getActive(), mov = ss.getSheetByName('Movimientos');
  movFila = Number(movFila);
  if (!(movFila > 1 && movFila <= mov.getLastRow())) return { error: 'movimiento inválido' };
  if (!Array.isArray(partes) || !partes.length) return { error: 'sin partes' };
  const g = mov.getRange(movFila, 1, 1, 10).getValues()[0];
  const total = Math.abs(Number(g[6]) || 0), suma = partes.reduce((a, p) => a + (Number(p.monto) || 0), 0);
  if (suma > total + 0.009) return { error: 'las partes suman más que el gasto' };
  const comercio = String(g[4]), dia = Utilities.formatDate(g[0] instanceof Date ? g[0] : new Date(), 'America/Lima', 'dd/MM');
  const ref = comercio + ' (' + dia + ')';
  const ahora = new Date(), hora = Utilities.formatDate(ahora, 'America/Lima', 'HH:mm'), hoy = Utilities.formatDate(ahora, 'America/Lima', 'dd/MM/yyyy');
  const filasNuevas = [];
  let porCobrar = 0;
  partes.forEach(p => {
    const nombre = String(p.nombre || '').trim(), monto = Math.round(Number(p.monto) * 100) / 100;
    if (!nombre || !(monto > 0)) return;
    if (p.estado === 'pagado') {
      if (p.movPago) {
        const fp = Number(p.movPago);
        mov.getRange(fp, 4, 1, 2).setValues([['Gasto', 'Reembolso de su parte (' + nombre + ') – ' + ref]]);
        mov.getRange(fp, 10).setValue('Gasto compartido: reduce su gasto (dividido en la app ' + hoy + ')');
      } else {
        // Le pagó en efectivo: entra a su efectivo y reduce su gasto
        filasNuevas.push([ahora, hora, 'Efectivo', 'Gasto', 'Reembolso en efectivo (' + nombre + ') – ' + ref, monto, monto, 'App', '—', 'Gasto compartido: reduce su gasto']);
      }
    } else {
      nuevoPrestamo_(nombre, monto, 'Su parte de ' + ref + ' · dividido en la app ' + hoy + '; sin interés');
      porCobrar += monto;
    }
  });
  if (porCobrar > 0) filasNuevas.push([ahora, hora, 'Préstamos por cobrar', 'Gasto', 'Partes por cobrar – ' + ref, porCobrar, porCobrar, 'App', '—', 'Gasto compartido: no es gasto propio; pasa a Préstamos']);
  if (filasNuevas.length) mov.getRange(mov.getLastRow() + 1, 1, filasNuevas.length, 10).setValues(filasNuevas);
  const nota = String(g[9] || '');
  mov.getRange(movFila, 10).setValue('Gasto compartido: su parte S/ ' + (total - suma).toFixed(2) + ' (dividido en la app ' + hoy + ')' + (nota && !/^Auto/.test(nota) ? ' | ' + nota : ''));
  return { ok: true, suParte: Math.round((total - suma) * 100) / 100 };
}

// ───────────────────────── Origen de lo que entra a Interbank ─────────────────────────
const ORIGEN_PENDIENTE = 'Por revisar: ¿de dónde vino este Plin? (su Yape, otra cuenta suya u otra persona)';
const ORIGENES = { yape: 'yape', bcp: 'bcpPen', sip: 'sipDeb', bbva: 'bbvaPen' };

// Empareja cada entrada pendiente con una salida igual de BCP, Sip o BBVA (que sí avisan por correo) en ±30 min
function emparejarInterbank_(ss) {
  const mov = ss.getSheetByName('Movimientos'), n = mov.getLastRow();
  if (n < 2) return;
  const v = mov.getRange(2, 1, n - 1, 10).getValues(), usadas = {};
  v.forEach((r, i) => {
    if (r[2] !== CTA().ibPen || String(r[9]) !== ORIGEN_PENDIENTE || !(r[0] instanceof Date)) return;
    const m = Number(r[6]);
    const j = v.findIndex((x, k) => !usadas[k] && k !== i && /^(BCP|Sip|BBVA)/.test(String(x[2])) && x[3] !== 'VIAS' &&
      Math.abs(Number(x[6]) + m) < 0.005 && x[0] instanceof Date && Math.abs(x[0] - r[0]) < 30 * 60000);
    if (j < 0) return;
    usadas[j] = true;
    mov.getRange(j + 2, 4, 1, 2).setValues([['VIAS', 'Traspaso de fondos VIAS a Interbank']]);
    mov.getRange(j + 2, 10).setValue('Auto · traspaso VIAS a Interbank (emparejado con el Plin recibido, fila ' + (i + 2) + ')');
    mov.getRange(i + 2, 5).setValue('Traspaso de fondos VIAS desde ' + v[j][2]);
    mov.getRange(i + 2, 10).setValue('Auto · origen identificado: ' + v[j][2] + ' (fila ' + (j + 2) + ')');
  });
}

// Desde la app: indica de dónde vino una entrada a Interbank
function origen_(fila, origen) {
  const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos');
  fila = Number(fila);
  const r = mov.getRange(fila, 1, 1, 10).getValues()[0];
  if (r[2] !== CTA().ibPen) return { error: 'no es una entrada a Interbank' };
  const hoy = Utilities.formatDate(new Date(), LC.ZONA, 'dd/MM HH:mm'), monto = Math.abs(Number(r[6]));
  if (origen === 'tercero') {
    mov.getRange(fila, 5).setValue('Pago VIAS de otra persona (directo a Interbank)');
    mov.getRange(fila, 10).setValue('Fondos VIAS pagados por un tercero (marcado en la app ' + hoy + ')');
    return { ok: true };
  }
  const clave = ORIGENES[origen];
  if (!clave) return { error: 'origen desconocido' };
  const cuenta = CTA()[clave];
  mov.getRange(mov.getLastRow() + 1, 1, 1, 10).setValues([[r[0], r[1], cuenta, 'VIAS', 'Traspaso de fondos VIAS a Interbank', monto, -monto, 'App', r[8], 'Traspaso VIAS (origen marcado en la app ' + hoy + ')']]);
  mov.getRange(fila, 5).setValue('Traspaso de fondos VIAS desde ' + cuenta);
  mov.getRange(fila, 10).setValue('Origen: ' + cuenta + ' (marcado en la app ' + hoy + ')');
  return { ok: true };
}

// ───────────────────────── Ajuste de efectivo por conteo ─────────────────────────
function efectivo_(saldo, tipo) {
  saldo = Math.round(Number(saldo) * 100) / 100;
  if (!(saldo >= 0)) return { error: 'monto inválido' };
  if (['Gasto', 'Ingreso', 'VIAS'].indexOf(tipo) < 0) tipo = 'Gasto';
  const ss = SpreadsheetApp.getActive();
  let actual = null;
  ss.getSheetByName('Cuentas al d\u00eda').getRange('A2:D14').getValues().forEach(r => { if (String(r[0]).trim().toLowerCase() === 'efectivo') actual = Number(r[3]) || 0; });
  if (actual === null) return { error: 'no se encontró la cuenta Efectivo' };
  const dif = Math.round((saldo - actual) * 100) / 100;
  if (Math.abs(dif) < 0.005) return { ok: true, sinCambio: true };
  const ahora = new Date(), mov = ss.getSheetByName('Movimientos');
  const nota = { Gasto: 'Ajuste por conteo: gastos menores y reembolsos en efectivo (neto)', Ingreso: 'Ajuste por conteo: ingreso propio en efectivo', VIAS: 'Ajuste por conteo: fondos VIAS en efectivo' }[tipo];
  mov.getRange(mov.getLastRow() + 1, 1, 1, 10).setValues([[ahora, Utilities.formatDate(ahora, LC.ZONA, 'HH:mm'), 'Efectivo', tipo,
    'Ajuste por conteo de efectivo (S/ ' + actual.toFixed(2) + ' → S/ ' + saldo.toFixed(2) + ')', Math.abs(dif), dif, 'App', 'CONTEO' + Utilities.formatDate(ahora, LC.ZONA, 'yyMMddHHmm'), nota]]);
  return { ok: true, diferencia: dif };
}

// ───────────────────────── Avisos: celular (ntfy) + correo con etiqueta ─────────────────────────
// nivel 1–4: cuanto más alto, más insistente suena en el celular
function aviso_(ss, nivel, asunto, cuerpo) {
  const kv = {};
  ss.getSheetByName('Pantalla').getRange('A1:B40').getValues().forEach(r => { if (r[0]) kv[String(r[0]).trim()] = r[1]; });
  // Vía principal: webhook de MacroDroid en el propio celular (ntfy.sh limita a los servidores de Google)
  const hook = String(kv.aviso_macrodroid || '').trim();
  const tg = String(kv.aviso_telegram || '').trim();
  if (tg) {
    // Bot de Telegram: el chat se descubre solo con el primer mensaje que usted le envíe al bot
    try {
      let chat = String(kv.aviso_telegram_chat || '').trim();
      if (!chat) {
        const u = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + tg + '/getUpdates', { muteHttpExceptions: true }).getContentText());
        const m = (u.result || []).map(x => x.message || x.edited_message).filter(Boolean).pop();
        if (m) { chat = String(m.chat.id); setClave_(ss, 'aviso_telegram_chat', chat); }
      }
      if (chat) {
        const ico = ['ℹ️', '⚠️', '🟠', '🚨'][Math.max(0, Math.min(3, nivel - 1))];
        const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + tg + '/sendMessage', {
          method: 'post', contentType: 'application/json', muteHttpExceptions: true,
          payload: JSON.stringify({ chat_id: chat, text: ico + ' ' + asunto + '\n\n' + cuerpo.replace(/^Señor:\s*/, '').replace(/\n*J\.A\.R\.V\.I\.S\..*$/s, '').trim(), disable_notification: nivel <= 1 })
        });
        setClave_(ss, 'aviso_ultimo', 'Telegram ' + r.getResponseCode() + ' · ' + Utilities.formatDate(new Date(), LC.ZONA, 'dd/MM HH:mm'));
      } else setClave_(ss, 'aviso_ultimo', 'Telegram: falta que usted le escriba al bot');
    } catch (e) { setClave_(ss, 'aviso_ultimo', 'Telegram error · ' + e.message.slice(0, 100)); }
  }
  const texto = cuerpo.replace(/^Señor:\s*/, '').replace(/\n*J\.A\.R\.V\.I\.S\..*$/s, '').replace(/\s+/g, ' ').trim();
  if (hook) {
    try {
      const url = hook + (hook.indexOf('?') < 0 ? '?' : '&') + 'titulo=' + encodeURIComponent(asunto) + '&texto=' + encodeURIComponent(texto.slice(0, 600)) + '&nivel=' + nivel;
      const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      setClave_(ss, 'aviso_ultimo', 'MacroDroid ' + r.getResponseCode() + ' · ' + Utilities.formatDate(new Date(), LC.ZONA, 'dd/MM HH:mm') + ' · ' + String(r.getContentText()).slice(0, 80));
    } catch (e) { setClave_(ss, 'aviso_ultimo', 'MacroDroid error · ' + e.message.slice(0, 120)); }
  }
  const tema = (hook || tg) ? '' : String(kv.aviso_ntfy || '').trim();
  if (tema) {
    try {
      const r = UrlFetchApp.fetch('https://ntfy.sh/' + encodeURIComponent(tema), {
        method: 'post', muteHttpExceptions: true, contentType: 'text/plain; charset=utf-8',
        payload: cuerpo.replace(/^Señor:\s*/, '').replace(/\n*J\.A\.R\.V\.I\.S\..*$/s, '').trim(),
        headers: { Title: '=?UTF-8?B?' + Utilities.base64Encode(asunto, Utilities.Charset.UTF_8) + '?=',
                   Priority: String([2, 3, 4, 5][Math.max(0, Math.min(3, nivel - 1))]),
                   Tags: ['information_source', 'warning', 'rotating_light', 'rotating_light'][Math.max(0, Math.min(3, nivel - 1))],
                   Click: kv.aviso_click || 'https://zapatamatias0105-ops.github.io/patrimonio/' }
      });
      setClave_(ss, 'aviso_ultimo', r.getResponseCode() + ' · ' + Utilities.formatDate(new Date(), LC.ZONA, 'dd/MM HH:mm') + ' · ' + String(r.getContentText()).slice(0, 120));
    } catch (e) { console.log('ntfy: ' + e.message); setClave_(ss, 'aviso_ultimo', 'error · ' + e.message.slice(0, 120)); }
  }
  const para = Session.getEffectiveUser().getEmail();
  if (!para) return;
  GmailApp.sendEmail(para, asunto, cuerpo, { name: 'J.A.R.V.I.S.' });
  try {
    Utilities.sleep(1500);
    const et = GmailApp.getUserLabelByName('Alertas J.A.R.V.I.S.') || GmailApp.createLabel('Alertas J.A.R.V.I.S.');
    const hilos = GmailApp.search('from:me to:me subject:"' + asunto.replace(/"/g, '') + '" newer_than:1d', 0, 3);
    hilos.forEach(h => { h.addLabel(et); h.markImportant(); });
  } catch (e) { console.log('etiqueta: ' + e.message); }
}

// ───────────────────────── Alertas: tarjeta iO y préstamos ─────────────────────────
const IO = { CORTE: 25, PAGO: 12, UMBRALES: [10, 20, 25, 30] };

function fechaLima_(d, f) { return Utilities.formatDate(d, 'America/Lima', f); }
function pad2_(x) { return String(x).padStart(2, '0'); }

function cicloIO_(hoy) {
  const y = +fechaLima_(hoy, 'yyyy'), m = +fechaLima_(hoy, 'MM'), d = +fechaLima_(hoy, 'dd');
  const mesFin = d <= IO.CORTE ? m : m + 1;
  const yf = mesFin > 12 ? y + 1 : y, mf = mesFin > 12 ? 1 : mesFin;
  const yi = mf === 1 ? yf - 1 : yf, mi = mf === 1 ? 12 : mf - 1;
  const ini = fecha_(yi + '-' + pad2_(mi) + '-' + pad2_(IO.CORTE + 1) + ' 00:00');
  const fin = fecha_(yf + '-' + pad2_(mf) + '-' + pad2_(IO.CORTE) + ' 23:59');
  // Fecha límite de pago: el día 12 siguiente
  const mp = d <= IO.PAGO ? m : m + 1, yp = mp > 12 ? y + 1 : y, mpp = mp > 12 ? 1 : mp;
  const pago = fecha_(yp + '-' + pad2_(mpp) + '-' + pad2_(IO.PAGO) + ' 23:59');
  return { ini: ini, fin: fin, pago: pago, id: yf + pad2_(mf) };
}

function setClave_(ss, clave, valor) {
  const p = ss.getSheetByName('Pantalla');
  const v = p.getRange('A1:A40').getValues();
  let libre = -1;
  for (let i = 0; i < v.length; i++) {
    const k = String(v[i][0]).trim();
    if (k === clave) { p.getRange(i + 1, 2).setValue(valor); return; }
    if (!k && libre < 0 && i > 16) libre = i;
  }
  if (libre >= 0) p.getRange(libre + 1, 1, 1, 2).setValues([[clave, valor]]);
}

function alertas_(ss) {
  const hoy = new Date(), c = cicloIO_(hoy);
  const kv = {};
  ss.getSheetByName('Pantalla').getRange('A1:B40').getValues().forEach(r => { if (r[0]) kv[String(r[0]).trim()] = r[1]; });
  const linea = Number(kv.io_linea) || 1000;
  // Consumo bruto del ciclo: toda compra con la tarjeta, pagada o no
  const mov = ss.getSheetByName('Movimientos'), n = mov.getLastRow();
  let consumo = 0;
  if (n > 1) mov.getRange(2, 1, n - 1, 7).getValues().forEach(r => {
    if (/^Tarjeta iO/.test(String(r[2])) && r[3] === 'Gasto' && Number(r[6]) < 0 && r[0] instanceof Date && r[0] >= c.ini && r[0] <= c.fin) consumo += -Number(r[6]);
  });
  // Compras del ciclo anteriores al inicio del registro automático (06/12/2026), estimadas en la hoja
  const previo = Number(kv['io_previo_' + c.id]) || 0;
  consumo = Math.round((consumo + previo) * 100) / 100;
  const pct = consumo / linea * 100;
  setClave_(ss, 'io_consumo_ciclo', consumo);
  setClave_(ss, 'io_consumo_previo', previo);
  setClave_(ss, 'io_ciclo', fechaLima_(c.ini, 'dd/MM') + ' – ' + fechaLima_(c.fin, 'dd/MM'));
  setClave_(ss, 'io_pago_limite', fechaLima_(c.pago, 'dd/MM'));
  setClave_(ss, 'io_corte', IO.CORTE);

  const props = PropertiesService.getScriptProperties();
  // Prueba automática la primera vez que se configura el tema de avisos del celular
  const tema = String(kv.aviso_ntfy || '').trim();
  const destino = String(kv.aviso_telegram || '').trim() || String(kv.aviso_macrodroid || '').trim() || tema;
  const firma = destino + '|' + String(kv.aviso_prueba || '');
  if (destino && props.getProperty('ntfy_probado') !== firma) {
    aviso_(ss, 3, 'Prueba de avisos · J.A.R.V.I.S.', 'Señor:\n\nLos avisos del celular funcionan. A partir de ahora las alertas de su tarjeta, pagos y préstamos llegarán también aquí.\n\nJ.A.R.V.I.S.');
    props.setProperty('ntfy_probado', firma);
  }
  const para = Session.getEffectiveUser().getEmail();
  const k = 'io_umbral_' + c.id, enviado = Number(props.getProperty(k)) || 0;
  const nivel = IO.UMBRALES.filter(u => pct >= u).pop() || 0;
  if (nivel > enviado && para) {
    const tono = {
      10: ['Aviso', 'Su consumo con la tarjeta iO llegó al 10 % de la línea en este ciclo.'],
      20: ['Atención', 'Su consumo con la tarjeta iO ya supera el 20 % de la línea. Conviene moderar las compras con tarjeta hasta el corte.'],
      25: ['Alerta', 'Ha superado el 25 % de la línea de su tarjeta iO. Le recomiendo frenar las compras con tarjeta hasta el corte del ' + fechaLima_(c.fin, 'dd/MM') + '.'],
      30: ['Alerta máxima', 'Ha superado el 30 % de la línea de su tarjeta iO, el límite que usted mismo fijó. Suspenda las compras con la tarjeta hasta el corte del ' + fechaLima_(c.fin, 'dd/MM') + ' y pague el total antes del ' + fechaLima_(c.pago, 'dd/MM') + '.']
    }[nivel];
    aviso_(ss, IO.UMBRALES.indexOf(nivel) + 1, tono[0] + ' · Tarjeta iO al ' + pct.toFixed(1) + ' % de la línea',
      'Señor:\n\n' + tono[1] + '\n\nConsumo del ciclo (' + fechaLima_(c.ini, 'dd/MM') + ' – ' + fechaLima_(c.fin, 'dd/MM') + '): S/ ' + consumo.toFixed(2) + ' de S/ ' + linea.toFixed(2) + '.\nFecha límite de pago: ' + fechaLima_(c.pago, 'dd/MM') + '.\n\nJ.A.R.V.I.S. · App Patrimonio');
    props.setProperty(k, String(nivel));
  }
  // Recordatorio de pago: 3 días antes y el mismo día, si queda deuda
  let deuda = 0;
  ss.getSheetByName('Cuentas al día').getRange('A2:D14').getValues().forEach(r => { if (String(r[0]).toLowerCase().indexOf('tarjeta io') === 0) deuda += -Number(r[3]) || 0; });
  const dias = Math.ceil((c.pago - hoy) / 864e5);
  const estado = Math.max(0, Math.round((deuda - consumo) * 100) / 100);   // lo que queda del estado de cuenta anterior
  setClave_(ss, 'io_estado_pendiente', estado);
  if (estado > 0.009 && para && (dias === 3 || dias === 0)) {
    const kp = 'io_pago_' + fechaLima_(c.pago, 'yyyyMMdd') + '_' + dias;
    if (!props.getProperty(kp)) {
      aviso_(ss, dias === 0 ? 4 : 3, (dias === 0 ? 'Hoy vence' : 'En 3 días vence') + ' el pago de su tarjeta iO',
        'Señor:\n\nDel estado de cuenta de su tarjeta iO queda por pagar S/ ' + estado.toFixed(2) + ' (deuda total S/ ' + deuda.toFixed(2) + '). La fecha límite de pago es el ' + fechaLima_(c.pago, 'dd/MM') + '.\n\nJ.A.R.V.I.S. · App Patrimonio');
      props.setProperty(kp, '1');
    }
  }
  // Préstamos con fecha de vencimiento: 2 días antes, el mismo día y vencidos
  prestamosActivos_(ss).filter(p => p.pend > 0 && p.vence instanceof Date).forEach(p => {
    const dv = Math.round((new Date(fechaLima_(p.vence, 'yyyy-MM-dd') + 'T00:00:00') - new Date(fechaLima_(hoy, 'yyyy-MM-dd') + 'T00:00:00')) / 864e5);
    const tipo = dv === 2 ? 'pronto' : dv === 0 ? 'hoy' : dv === -1 ? 'vencido' : null;
    if (!tipo || !para) return;
    const kv2 = 'prestamo_vence_' + p.fila + '_' + fechaLima_(p.vence, 'yyyyMMdd') + '_' + tipo;
    if (props.getProperty(kv2)) return;
    const asunto = { pronto: 'En 2 días vence el préstamo de ', hoy: 'Hoy vence el préstamo de ', vencido: 'Préstamo vencido: ' }[tipo] + p.nombre;
    aviso_(ss, tipo === 'vencido' ? 4 : tipo === 'hoy' ? 3 : 2, asunto,
      'Señor:\n\n' + p.nombre + ' debe devolverle S/ ' + p.pend.toFixed(2) + (tipo === 'vencido' ? '; el plazo venció el ' : ' a más tardar el ') + fechaLima_(p.vence, 'dd/MM/yyyy') + '.\nCuando le pague, regístrelo en la app con «Registrar cobro».\n\nJ.A.R.V.I.S. · App Patrimonio');
    props.setProperty(kv2, '1');
  });
  // Préstamos con más de 30 días sin cobrarse (salvo los que tienen un vencimiento futuro)
  prestamosActivos_(ss).filter(p => p.pend > 0 && p.fecha instanceof Date && (hoy - p.fecha) > 30 * 864e5 && !(p.vence instanceof Date && p.vence > hoy)).forEach(p => {
    const kl = 'prestamo_30d_' + p.fila + '_' + fechaLima_(p.fecha, 'yyyyMMdd');
    if (!props.getProperty(kl) && para) {
      aviso_(ss, 2, 'Préstamo sin cobrar hace más de 30 días: ' + p.nombre,
        'Señor:\n\n' + p.nombre + ' le debe S/ ' + p.pend.toFixed(2) + ' desde el ' + fechaLima_(p.fecha, 'dd/MM/yyyy') + ' (' + Math.floor((hoy - p.fecha) / 864e5) + ' días).\nCuando le pague, regístrelo en la app con «Registrar cobro».\n\nJ.A.R.V.I.S. · App Patrimonio');
      props.setProperty(kl, '1');
    }
  });
}

// ───────────────────────── Niveles de venta y stop de las acciones de Hapi ─────────────────────────
// Hoja «Niveles»: A Ticker · B Costo promedio (US$) · C Venta 1 · D Venta 2 · E Stop (%) · F Aviso antes del stop (%) · G Aviso cerca de venta (%)
// Precios: Pantalla!D:G (Google Finance, ≈20 min de retraso). Es una guía y un aviso; el precio oficial es el de Hapi.
function estadoNivel_(precio, n) {
  if (!(precio > 0) || !(n.costo > 0)) return null;
  const stopPx = n.stopPct > 0 ? n.costo * (1 - n.stopPct / 100) : 0;
  const avisoPx = n.avisoPct > 0 ? n.costo * (1 - n.avisoPct / 100) : 0;
  const ventas = [n.v1, n.v2].filter(v => v > 0);
  if (stopPx && precio <= stopPx) return { est: 'stop', sev: 4, nivel: stopPx };
  if (avisoPx && precio <= avisoPx) return { est: 'aviso', sev: 3, nivel: avisoPx, stopPx: stopPx };
  const tocado = ventas.filter(v => precio >= v).pop();
  if (tocado) return { est: 'venta', sev: 3, nivel: tocado };
  const cerca = ventas.filter(v => n.ventaCercaPct > 0 && precio >= v * (1 - n.ventaCercaPct / 100))[0];
  if (cerca) return { est: 'cerca', sev: 2, nivel: cerca };
  return { est: 'normal', sev: 0 };
}

function nivelesAcciones_(ss) {
  const hn = ss.getSheetByName('Niveles'), pan = ss.getSheetByName('Pantalla');
  if (!hn || !pan) return;
  const px = {};
  pan.getRange('D2:G40').getValues().forEach(r => {
    const t = String(r[0] || '').trim().toUpperCase();
    if (t) px[t] = { acc: numD_(r[1]), vivo: numD_(r[2]), resp: numD_(r[3]) };
  });
  const props = PropertiesService.getScriptProperties(), ahora = Date.now();
  const fmt = x => 'US$ ' + Number(x).toFixed(2);
  hn.getRange('A2:G20').getValues().forEach(r => {
    const tk = String(r[0] || '').trim().toUpperCase();
    const p = px[tk];
    if (!tk || !p || !(p.acc > 0.00001)) return;
    // Si Google Finance falló, la hoja muestra el precio de respaldo: no se avisa con un precio viejo
    if (!(p.vivo > 0) || p.vivo === p.resp) return;
    const n = { costo: numD_(r[1]), v1: numD_(r[2]), v2: numD_(r[3]), stopPct: numD_(r[4]), avisoPct: numD_(r[5]), ventaCercaPct: numD_(r[6]) };
    const e = estadoNivel_(p.vivo, n);
    if (!e) return;
    const kEst = 'niv_est_' + tk, previo = props.getProperty(kEst) || 'normal';
    if (e.est === previo) return;
    props.setProperty(kEst, e.est);
    if (e.est === 'normal') return;
    const kT = 'niv_t_' + tk + '_' + e.est, ult = Number(props.getProperty(kT)) || 0;
    if (ahora - ult < 12 * 36e5) return;                  // el mismo aviso no se repite antes de 12 horas
    props.setProperty(kT, String(ahora));
    const dif = (p.vivo / n.costo - 1) * 100;
    const base = 'Precio (Google Finance, con retraso): ' + fmt(p.vivo) + ' · costo promedio ' + fmt(n.costo) + ' (' + (dif >= 0 ? '+' : '') + dif.toFixed(1) + ' %).';
    const textos = {
      stop:  ['Stop alcanzado: ' + tk, 'Señor:\n\n' + tk + ' llegó a su stop de ' + fmt(e.nivel) + ' (−' + n.stopPct + ' % del costo promedio). ' + base + '\nVerifique el precio en Hapi y decida; ninguna orden stop está colocada.\n\nJ.A.R.V.I.S. · App Patrimonio', 4],
      aviso: ['Aviso de stop: ' + tk + ' cayó ' + n.avisoPct + ' %', 'Señor:\n\n' + tk + ' bajó más de ' + n.avisoPct + ' % respecto a su costo promedio. ' + base + '\nSu stop de ' + n.stopPct + ' % está en ' + fmt(e.stopPx) + '.\n\nJ.A.R.V.I.S. · App Patrimonio', 3],
      venta: ['Nivel de venta alcanzado: ' + tk, 'Señor:\n\n' + tk + ' alcanzó su nivel de venta de ' + fmt(e.nivel) + '. ' + base + '\nSi la orden límite está colocada en Hapi, debería ejecutarse; confírmelo en la app.\n\nJ.A.R.V.I.S. · App Patrimonio', 3],
      cerca: ['Cerca de su nivel de venta: ' + tk, 'Señor:\n\n' + tk + ' está a menos de ' + n.ventaCercaPct + ' % de su nivel de venta de ' + fmt(e.nivel) + '. ' + base + '\n\nJ.A.R.V.I.S. · App Patrimonio', 2]
    }[e.est];
    aviso_(ss, textos[2], textos[0], textos[1]);
  });
}

// ───────────────────────── Configuración ─────────────────────────
const LC = {
  INICIO: '2026-12-06 00:00',                    // Hora de Lima: no se procesa nada anterior
  ZONA: 'America/Lima',
  FIN_RIFA: '2026-12-18 23:59',
  PADRE_CEL: '678',                              // últimos dígitos del número que recibe en Sip
  PADRE_NOMBRE: 'OMAR ANDERSON',
  MI_CEL: '547',
  REMITENTES: ['notificaciones@yape.pe', 'notificacionesbcp.com.pe', 'notificaciones@io.pe',
               'bbva.com.pe', 'netinterbank.com.pe', 'operaciones.agora.pe', 'no-reply@hapi.trade'],
  CTA: {
    yape: 'Yape', bcpPen: 'BCP \u2013 Cuenta digital soles', bcpUsd: 'BCP \u2013 Cuenta digital dólares',
    sipDeb: 'Sip \u2013 Tarjeta de débito', io: 'Tarjeta iO', ioUsd: 'Tarjeta iO \u2013 dólares', ibPen: 'Interbank \u2013 Cuenta simple soles',
    ibUsd: 'Interbank \u2013 Cuenta simple dólares', hapi: 'Portafolio Hapi (expresado en S/)',
    bbvaPen: 'BBVA \u2013 Cuenta digital soles', nd: 'Por confirmar'
  }
};
const MESES = { ene:1, feb:2, mar:3, abr:4, may:5, jun:6, jul:7, ago:8, set:9, sep:9, oct:10, nov:11, dic:12,
                jan:1, apr:4, aug:8, dec:12 };

// ───────────────────────── Ejecución principal ─────────────────────────
function procesarTodo_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const ctx = contexto_();
    procesarCorreos_(ctx);
    procesarMacroDroid_(ctx);
    escribirFilas_(ctx);
    ctx.ss.getSheetByName('Pantalla').getRange('A11:B11').setValues([['auto_ultima', new Date()]]);
    try { fotoDiaria_(ctx.ss); } catch (e) { console.log('fotoDiaria: ' + e.message); }
    try { emparejarInterbank_(ctx.ss); } catch (e) { console.log('emparejar: ' + e.message); }
    try { alertas_(ctx.ss); } catch (e) { console.log('alertas: ' + e.message); }
    try { nivelesAcciones_(ctx.ss); } catch (e) { console.log('niveles: ' + e.message); }
    try { avisosFlexiones_(ctx.ss); } catch (e) { console.log('flexiones: ' + e.message); }
  } finally {
    lock.releaseLock();
  }
}

function contexto_() {
  const ss = SpreadsheetApp.getActive();
  let reg = ss.getSheetByName('_procesados');
  if (!reg) { reg = ss.insertSheet('_procesados'); reg.appendRow(['Id de correo', 'Procesado', 'Resultado']); reg.hideSheet(); }
  const ids = new Set(reg.getRange(1, 1, Math.max(1, reg.getLastRow()), 1).getValues().map(r => String(r[0])));
  const mov = ss.getSheetByName('Movimientos');
  const n = Math.max(1, mov.getLastRow());
  const movs = mov.getRange(1, 1, n, 10).getValues();
  const ops = new Set(movs.map(r => String(r[7]).split(' ')[0] + '|' + String(r[8]).trim()).filter(k => !k.endsWith('|') && !k.endsWith('|—')));
  return { ss, reg, ids, mov, movs, ops, filas: [], regNuevos: [], pagosDeuda: [], tc: leerTC_(ss), inicio: fecha_(LC.INICIO), prest: prestamosActivos_(ss) };
}

function leerTC_(ss) {
  const v = ss.getSheetByName('Pantalla').getRange('A1:B12').getValues();
  for (const r of v) if (String(r[0]).trim() === 'tc') return Number(r[1]) || 3.47;
  return 3.47;
}

// ───────────────────────── Correos ─────────────────────────
function procesarCorreos_(ctx) {
  const desde = Utilities.formatDate(new Date(Date.now() - 2 * 864e5), LC.ZONA, 'yyyy/MM/dd');
  const q = 'after:' + desde + ' {' + LC.REMITENTES.map(r => 'from:' + r).join(' ') + '}';
  const hilos = GmailApp.search(q, 0, 100);
  const compras = {};          // "Tu compra de X fue exitosa" → nombre del comercio
  const mensajes = [];
  hilos.forEach(h => h.getMessages().forEach(m => {
    if (m.getDate() < ctx.inicio) return;
    const asunto = m.getSubject() || '';
    const cm = /Tu compra de (.+?) fue exitosa/i.exec(asunto);
    if (cm) compras[Math.round(m.getDate().getTime() / 60000)] = cm[1].trim();
    if (!ctx.ids.has(m.getId())) mensajes.push(m);
  }));
  mensajes.sort((a, b) => a.getDate() - b.getDate());
  mensajes.forEach(m => {
    let res;
    try { res = leerCorreo_(m, ctx, compras); }
    catch (e) { res = 'error: ' + e.message; revisar_(ctx, m.getDate(), 'No se pudo leer el correo «' + m.getSubject() + '»', 'Correo'); }
    ctx.ids.add(m.getId());
    ctx.regNuevos.push([m.getId(), new Date(), res]);
  });
}

function leerCorreo_(m, ctx, compras) {
  const de = (m.getFrom() || '').toLowerCase();
  const asunto = m.getSubject() || '';
  const t = limpiar_(m.getPlainBody() || m.getBody() || '');

  // ── Yape ──
  if (de.includes('yape.pe')) {
    if (/notificaremos por cada yapeo/i.test(asunto)) return yapeoEnviado_(t, ctx);
    if (/Constancia de Transferencia/i.test(asunto)) return yapePago_(t, m, ctx, compras);
    if (/Tu compra de/i.test(asunto)) return 'omitido: detalle de compra (se usa para nombrar el comercio)';
    return otro_(t, m, ctx, 'Correo Yape', CTA().yape);
  }
  // ── iO ──
  if (de.includes('io.pe')) {
    if (/usando cashback/i.test(asunto)) return ioCashback_(t, ctx);
    if (/Pagaste con [ée]xito/i.test(asunto)) return ioPago_(t, ctx);
    return 'omitido: aviso de iO sin movimiento';
  }
  // ── Sip ──
  if (de.includes('agora.pe')) {
    if (/Realizaste una operaci/i.test(asunto)) return sipOperacion_(t, ctx);
    return 'omitido: aviso de Sip sin movimiento';
  }
  // ── BCP ──
  if (de.includes('notificacionesbcp')) {
    if (/Transferencia/i.test(asunto)) return bcpTransferencia_(t, ctx);
    return otro_(t, m, ctx, 'Correo BCP', CTA().bcpPen);
  }
  // ── Interbank (caja VIAS) ──
  if (de.includes('netinterbank')) {
    if (/Constancia de Pago Plin/i.test(asunto)) return plinEnviado_(t, ctx);
    if (/Solicitud de acceso|Notificaciones Plin/i.test(asunto) && !/S\/\s*\d/.test(t)) return 'omitido: aviso de Interbank';
    return otro_(t, m, ctx, 'Correo Interbank', CTA().ibPen, 'VIAS');
  }
  // ── BBVA ──
  if (de.includes('bbva.com.pe')) {
    if (/estado de (tu )?cuenta/i.test(asunto)) return 'omitido: estado de cuenta';
    return otro_(t, m, ctx, 'Correo BBVA', CTA().bbvaPen);
  }
  // ── Hapi ──
  if (de.includes('hapi.trade')) return hapi_(t, m, asunto, ctx);
  return 'omitido';
}

// Yapeo enviado
function yapeoEnviado_(t, ctx) {
  const monto = num_(/Monto de yapeo\s*S\/\s*([\d.,]+)/i, t);
  const f = fechaTexto_(/operaci[oó]n\s+(\d{1,2})\s+([a-záéíóú]+)\s+(\d{4})\s*-\s*(\d{1,2}):(\d{2})\s*([ap])/i, t);
  const b = /Beneficiario\s+(?:X*(\d{3})\s+)?Nombre del Beneficiario\s+(.+?)\s+N\S* de operaci[oó]n\s+(\d+)/i.exec(t);   // comercios (p. ej. KUPOS - PERUBUS) no traen celular
  if (!monto || !f || !b) return revisar_(ctx, new Date(), 'Yapeo enviado no reconocido', 'Correo Yape');
  const op = b[3], nombre = b[2].trim();
  if (dup_(ctx, 'Correo', op)) return 'duplicado ' + op;
  if (b[1] === LC.PADRE_CEL && nombre.toUpperCase().includes(LC.PADRE_NOMBRE)) {
    fila_(ctx, f, CTA().yape, 'Interno', 'A Sip (' + nombre + ', cel. ***' + b[1] + ')', monto, -monto, 'Correo Yape', op, 'Auto · yapeo al ***678 = transferencia a Sip');
    fila_(ctx, f, CTA().sipDeb, 'Interno', 'Desde Yape', monto, monto, 'Inferido (Sip no notifica entradas)', op, 'Auto · contrapartida');
    return 'interno Yape→Sip ' + monto;
  }
  if (/^mat[ií]as\b/i.test(nombre) && /zap/i.test(nombre)) {
    fila_(ctx, f, CTA().yape, 'VIAS', 'A su propia cuenta (' + nombre + ')', monto, -monto, 'Correo Yape', op, 'Por revisar: ¿traspaso de fondos VIAS a Interbank?');
    fila_(ctx, f, CTA().ibPen, 'VIAS', 'Desde su Yape', monto, monto, 'Inferido', op, 'Por revisar: ¿traspaso de fondos VIAS a Interbank?');
    return 'traspaso propio ' + monto;
  }
  const acr = buscarPrestamo_(ctx, nombre, 'debo');
  if (acr && acr.exacto && monto <= acr.pend + 0.009) {
    fila_(ctx, f, CTA().yape, 'Interno', 'Pago de deuda a ' + acr.nombre, monto, -monto, 'Correo Yape', op, 'Auto · pago de deuda propia (Préstamos fila ' + acr.fila + ')');
    ctx.pagosDeuda.push({ fila: acr.fila, monto: monto, detalle: 'yapeo del ' + Utilities.formatDate(f, LC.ZONA, 'dd/MM HH:mm') + ' (op. ' + op + ')' });
    return 'pago de deuda ' + monto;
  }
  fila_(ctx, f, CTA().yape, 'Gasto', nombre, monto, -monto, 'Correo Yape', op,
    acr ? 'Por revisar: ¿pago de su deuda con ' + acr.nombre + ' (fila ' + acr.fila + ')?' : 'Auto · si fue un préstamo, indíquelo');
  return 'gasto Yape ' + monto;
}

// Pago con Yape (Yape Promos, servicios, comercios)
function yapePago_(t, m, ctx, compras) {
  const monto = num_(/Monto total\s*S\/\s*([\d.,]+)/i, t);
  const f = fechaTexto_(/Fecha y hora:?\s*(\d{1,2})\s+([a-z]+)\.?\s+(\d{4})\s*-\s*(\d{1,2}):(\d{2})\s*([ap])/i, t) || m.getDate();
  const op = (/operaci[oó]n Yape:?\s*(\d+)/i.exec(t) || [])[1] || '';
  if (!monto) return revisar_(ctx, f, 'Pago con Yape no reconocido', 'Correo Yape');
  if (op && dup_(ctx, 'Correo', op)) return 'duplicado ' + op;
  const minuto = Math.round(m.getDate().getTime() / 60000);
  const comercio = compras[minuto] || compras[minuto - 1] || compras[minuto + 1];
  const donde = ((/Tu pago en (.+?) fue exitoso/i.exec(t) || [])[1] || 'Pago con Yape').trim();
  fila_(ctx, f, CTA().yape, 'Gasto', comercio ? comercio + ' (' + donde + ')' : donde, monto, -monto, 'Correo Yape', op || '—', 'Auto');
  return 'gasto Yape ' + monto;
}

// Pago de la tarjeta iO
function ioPago_(t, ctx) {
  const monto = num_(/pago:\s*S\/\s*([\d.,]+)/i, t);
  const f = fechaTexto_(/Fecha:\s*\S+,\s*(\d{1,2}) de (\S+) del? (\d{4})\s*Hora:\s*(\d{1,2}):(\d{2})\s*([ap])/i, t);
  const metodo = ((/M[ée]todo de pago:\s*(\w+)/i.exec(t) || [])[1] || '').toUpperCase();
  const op = ((/C[óo]digo de operaci[óo]n:\s*([\w-]+)/i.exec(t) || [])[1] || '').split('-')[0];
  if (!monto || !f) return revisar_(ctx, new Date(), 'Pago de iO no reconocido', 'Correo iO');
  if (dup_(ctx, 'Correo', op)) return 'duplicado ' + op;
  const origen = metodo === 'YAPE' ? CTA().yape : metodo === 'BCP' ? CTA().bcpPen : CTA().nd;
  fila_(ctx, f, origen, 'Interno', 'Pago de Tarjeta iO', monto, -monto, 'Correo iO', op, origen === CTA().nd ? 'Por revisar: ¿desde qué cuenta pagó?' : 'Auto · pagado vía ' + metodo);
  fila_(ctx, f, CTA().io, 'Interno', 'Pago recibido desde ' + (metodo || '¿?'), monto, monto, 'Correo iO', op, 'Auto · reduce la deuda');
  return 'pago iO ' + monto;
}

// Cashback de iO aplicado a la deuda
function ioCashback_(t, ctx) {
  const monto = num_(/Monto:\s*S\/\s*([\d.,]+)/i, t);
  const f = fechaTexto_(/Fecha de pago:\s*\S+,\s*(\d{1,2}) de (\S+) de (\d{4})\s*Hora:\s*(\d{1,2}):(\d{2})\s*([ap])/i, t);
  if (!monto || !f) return revisar_(ctx, new Date(), 'Cashback de iO no reconocido', 'Correo iO');
  const op = 'CB' + Utilities.formatDate(f, LC.ZONA, 'yyMMddHHmm');
  if (dup_(ctx, 'Correo', op)) return 'duplicado';
  fila_(ctx, f, CTA().io, 'Ingreso', 'Cashback aplicado a la deuda', monto, monto, 'Correo iO', op, 'Auto · beneficio no monetario');
  return 'cashback ' + monto;
}

// Operación de Sip (sale siempre de la tarjeta de débito)
function sipOperacion_(t, ctx) {
  const monto = num_(/Monto\s*S\/\s*([\d.,]+)/i, t);
  const f = fechaTexto_(/Fecha y Hora\s*(\d{2})\/(\d{2})\/(\d{4})\s*-\s*(\d{2}):(\d{2})/i, t, true);
  const op = (/Nro\.? de Operaci[óo]n\s*(\d+)/i.exec(t) || [])[1] || '';
  const tipoOp = ((/Operaci[óo]n realizada:\s*(.+?)\s+Monto/i.exec(t) || [])[1] || '').trim();
  const dest = /Enviado a\s*(.+?)\s+(\d{3})\s+Destino\s*([A-Za-zÁÉÍÓÚáéíóú]+)/i.exec(t);
  const destino = dest ? dest[3] : ((/Destino\s*([A-Za-zÁÉÍÓÚáéíóú]+)/.exec(t) || [])[1] || '');
  if (!monto || !f) return revisar_(ctx, new Date(), 'Operación de Sip no reconocida (' + tipoOp + ')', 'Correo Sip');
  if (dup_(ctx, 'Correo', op)) return 'duplicado ' + op;
  if (dest && dest[2] === LC.MI_CEL && /yape/i.test(destino)) {
    const previa = buscarIngresoPadre_(ctx, f, monto);   // si MacroDroid ya lo anotó como ingreso
    fila_(ctx, f, CTA().sipDeb, 'Interno', 'A Yape (' + dest[1].trim() + ')', monto, -monto, 'Correo Sip', op, 'Auto');
    if (previa) { previa.cambio = true; previa.r[3] = 'Interno'; previa.r[4] = 'Desde Sip'; previa.r[8] = op; previa.r[9] = 'Auto · confirmado con correo Sip'; }
    else fila_(ctx, f, CTA().yape, 'Interno', 'Desde Sip', monto, monto, 'Correo Sip', op, 'Auto');
    return 'interno Sip→Yape ' + monto;
  }
  const quien = dest ? dest[1].trim() + ' (' + destino + ')' : tipoOp || 'Operación Sip';
  fila_(ctx, f, CTA().sipDeb, 'Gasto', quien, monto, -monto, 'Correo Sip', op, 'Por revisar: ¿gasto o préstamo?');
  return 'gasto Sip ' + monto;
}

// Transferencia desde BCP
function bcpTransferencia_(t, ctx) {
  const m = /transferencia de\s*(S\/|\$|US\$)\s*([\d.,]+)/i.exec(t);
  const f = fechaTexto_(/Fecha y hora\s+(\d{1,2}) de (\S+) de (\d{4})\s*-\s*(\d{1,2}):(\d{2})\s*([AP])M/i, t);
  const op = (/N[úu]mero de operaci[óo]n\s+(\d+)/i.exec(t) || [])[1] || '';
  const a = ((/Enviado a\s+(.+?)\s+\d{4}\s+Moneda/i.exec(t) || [])[1] || 'Tercero').trim();
  if (!m || !f) return revisar_(ctx, new Date(), 'Transferencia BCP no reconocida', 'Correo BCP');
  if (dup_(ctx, 'Correo', op)) return 'duplicado ' + op;
  {
    // Si la notificación del celular llegó antes, se completa esa fila con el n.º de operación en vez de duplicarla
    const mt = parseFloat(m[2].replace(/,/g, '')), mov = ctx.ss.getSheetByName('Movimientos'), n = mov.getLastRow();
    if (m[1] === 'S/' && n > 1) {
      const v = mov.getRange(2, 1, n - 1, 9).getValues();
      for (let i = v.length - 1; i >= 0; i--) {
        const r = v[i];
        if (r[2] === CTA().ibPen && r[7] === 'MacroDroid' && Math.abs(-Number(r[6]) - mt) < 0.005 && r[0] instanceof Date && Math.abs(r[0] - f) < 30 * 60000) {
          mov.getRange(i + 2, 8, 1, 2).setValues([['Correo Interbank', op]]); return 'enlazado ' + op;
        }
      }
    }
  }
  const usd = m[1] !== 'S/', monto = parseFloat(m[2].replace(/,/g, '')), soles = r2_(usd ? monto * ctx.tc : monto);
  const cta = usd ? CTA().bcpUsd : CTA().bcpPen, det = usd ? ' (US$ ' + monto.toFixed(2) + ', TC ' + ctx.tc + ')' : '';
  if (/cross payments/i.test(a)) {
    const nota = soles > 1000 ? 'Por revisar: ¿es dinero de sus padres para la cuenta conjunta?' : 'Auto · aporte a inversión';
    fila_(ctx, f, cta, 'Interno', 'Depósito a Hapi vía Cross Payments' + det, soles, -soles, 'Correo BCP', op, nota);
    fila_(ctx, f, CTA().hapi, 'Interno', 'Depósito recibido' + det, soles, soles, 'Correo BCP', op, 'Auto · valorizado al costo');
    return 'depósito Hapi ' + soles;
  }
  fila_(ctx, f, cta, 'Gasto', a + det, soles, -soles, 'Correo BCP', op, 'Por revisar: ¿gasto, préstamo o traspaso?');
  return 'transferencia BCP ' + soles;
}

// Plin enviado desde Interbank (siempre caja VIAS)
function plinEnviado_(t, ctx) {
  const op = (/C[óo]digo de operaci[óo]n\s+(\d+)/i.exec(t) || [])[1] || '';
  const f = fechaTexto_(/Fecha y hora\s+(\d{1,2}) (\S+) (\d{4}) (\d{1,2}):(\d{2}) ([AP])M/i, t);
  const usdCta = /Cuenta cargo\s+Cuenta Simple D[óo]lares/i.test(t);
  const d = /Destinatario\s+(.+?)\s+Destino\s+(\S+)/i.exec(t);
  const m = /Monto y moneda\s+(S\/|US\$|\$)\s*([\d.,]+)/i.exec(t);
  if (!m || !f) return revisar_(ctx, new Date(), 'Plin de Interbank no reconocido', 'Correo Interbank');
  if (dup_(ctx, 'Correo', op)) return 'duplicado ' + op;
  const usd = m[1] !== 'S/', monto = parseFloat(m[2].replace(/,/g, '')), soles = r2_(usd ? monto * ctx.tc : monto);
  const cta = usdCta ? CTA().ibUsd : CTA().ibPen, quien = d ? d[1].trim() : 'Tercero', destino = d ? d[2] : '';
  fila_(ctx, f, cta, 'VIAS', quien + ' (' + destino + ')', soles, -soles, 'Correo Interbank', op, 'Auto · caja VIAS, no es gasto propio');
  if (/matias/i.test(quien) && /yape/i.test(destino)) {
    fila_(ctx, f, CTA().yape, 'VIAS', 'Desde Interbank (Plin)', soles, soles, 'Correo Interbank', op, 'Por revisar: fondos VIAS dentro de su Yape');
  }
  return 'VIAS ' + soles;
}

// Hapi: órdenes, depósitos y retiros (no afectan Movimientos: el depósito ya entra por BCP)
function hapi_(t, m, asunto, ctx) {
  if (ctx.prueba) return 'hapi (prueba): ' + asunto;
  const hoja = hojaHapi_(ctx.ss);
  const f = m.getDate();
  if (/Orden Ejecutada/i.test(asunto)) {
    const lado = ((/Compra\/Venta:\s*(\S+)/i.exec(t) || [])[1] || '').toLowerCase();
    const tk = ((/Ticker:\s*([A-Z.]+)/.exec(t) || [])[1] || '');
    const acc = num_(/Acciones:\s*([\d.,]+)/i, t);
    const precio = num_(/Precio promedio:\s*US\$\s*([\d.,]+)/i, t);
    const total = num_(/(?:Venta|Compra) total:\s*US\$\s*([\d.,]+)/i, t);
    const fee = num_(/Fee de Apex:\s*US\$\s*([\d.,]+)/i, t) || 0;
    if (!tk || !acc) return 'hapi: orden no reconocida';
    const signo = lado.startsWith('v') ? -1 : 1;
    hoja.appendRow([f, signo > 0 ? 'Compra' : 'Venta', tk, acc, precio, total, fee, m.getId()]);
    ajustarPosicion_(ctx.ss, tk, signo * acc, precio);
    if (total) sumarClave_(ctx.ss, 'hapi_efectivo_usd', -signo * total);
    return 'hapi ' + lado + ' ' + tk + ' ' + acc;
  }
  if (/dep[óo]sito lleg/i.test(asunto)) {
    const usd = num_(/USD\s*([\d.,]+)/i, t);
    hoja.appendRow([f, 'Depósito', '', '', '', usd, '', m.getId(), 'Por revisar: actualizar cuotas (¿de quién es el aporte?)']);
    if (usd) sumarClave_(ctx.ss, 'hapi_efectivo_usd', usd);
    return 'hapi depósito';
  }
  if (/Retiro completado/i.test(asunto)) {
    const usd = num_(/US\$?\s*([\d.,]+)/i, t);
    // Retiro ya registrado a mano (efectivo y cuotas ajustados): solo se enlaza el correo, sin descontar de nuevo
    const filas = hoja.getDataRange().getValues();
    for (let i = 1; i < filas.length; i++) {
      if (filas[i][1] === 'Retiro' && /PREVIO/.test(String(filas[i][7])) && usd && Math.abs((Number(filas[i][5]) || 0) - usd) <= 6) {
        hoja.getRange(i + 1, 8).setValue(m.getId());
        hoja.getRange(i + 1, 9).setValue(String(filas[i][8]) + ' · correo de retiro completado recibido');
        return 'hapi retiro (ya registrado)';
      }
    }
    hoja.appendRow([f, 'Retiro', '', '', '', usd || '', '', m.getId(), 'Por revisar: actualizar cuotas']);
    if (usd) sumarClave_(ctx.ss, 'hapi_efectivo_usd', -usd);
    return 'hapi retiro';
  }
  if (/suscripci[óo]n (?:a )?Hapi Prime/i.test(asunto)) {
    const usd = num_(/US\$?\s*([\d.,]+)/i, t) || 9.99;
    hoja.appendRow([f, 'Hapi Prime', '', '', '', usd, '', m.getId(), 'Costo de la cuenta (se reparte entre las partes)']);
    sumarClave_(ctx.ss, 'hapi_efectivo_usd', -usd);
    return 'hapi prime';
  }
  return 'omitido: aviso de Hapi';
}

function hojaHapi_(ss) {
  let h = ss.getSheetByName('Hapi \u2013 operaciones');
  if (!h) { h = ss.insertSheet('Hapi \u2013 operaciones'); h.appendRow(['Fecha', 'Tipo', 'Ticker', 'Acciones', 'Precio (US$)', 'Total (US$)', 'Fee (US$)', 'Id de correo', 'Nota']); h.setFrozenRows(1); }
  return h;
}

function ajustarPosicion_(ss, tk, delta, precio) {
  const p = ss.getSheetByName('Pantalla');
  const v = p.getRange('D2:E30').getValues();
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][0]).toUpperCase() === tk) { p.getRange(i + 2, 5).setValue(r4_((Number(v[i][1]) || 0) + delta)); return; }
  }
  for (let i = 0; i < v.length; i++) {
    if (!v[i][0]) {
      const fila = i + 2;
      p.getRange(fila, 4, 1, 2).setValues([[tk, r4_(delta)]]);
      p.getRange(fila, 6).setFormula('=IF(D' + fila + '="","",IFERROR(GOOGLEFINANCE(D' + fila + ',"price"),G' + fila + '))');
      p.getRange(fila, 7).setValue(precio || '');
      return;
    }
  }
}

// Suma un monto a una clave de la pestaña Pantalla (columna A = clave, B = valor)
function sumarClave_(ss, clave, delta) {
  const p = ss.getSheetByName('Pantalla');
  const v = p.getRange('A1:B40').getValues();
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim() === clave) { p.getRange(i + 1, 2).setValue(Math.round(((Number(v[i][1]) || 0) + delta) * 100) / 100); return; }
  }
}

// Correo de un remitente conocido con un formato que aún no se reconoce
function otro_(t, m, ctx, fuente, cuenta, tipo) {
  if (!/S\/\s*\d|US\$\s*\d/.test(t)) return 'omitido: sin montos';
  return revisar_(ctx, m.getDate(), 'Correo no reconocido: «' + m.getSubject() + '»', fuente, cuenta, tipo);
}

// ───────────────────────── MacroDroid (pestaña Notificaciones) ─────────────────────────
function procesarMacroDroid_(ctx) {
  const h = ctx.ss.getSheetByName('Notificaciones');
  const n = h.getLastRow();
  if (n < 2) return;
  const v = h.getRange(2, 1, n - 1, 6).getValues();
  const fin = fecha_(LC.FIN_RIFA);
  v.forEach((r, i) => {
    if (String(r[4]).trim() !== 'No') return;
    const cuando = r[0] instanceof Date ? r[0] : new Date(r[0]);
    if (cuando < ctx.inicio) return;
    const app = String(r[1]).toLowerCase(), texto = String(r[3]);
    let marca = 'Sí', nota = '';
    const y = /(?:Yape!\s*)?(.+?)\s+te envi[óo] un pago por S\/\s*([\d.,]+)/i.exec(texto);
    if (app.includes('yape') && y) {
      const quien = y[1].trim(), monto = parseFloat(y[2].replace(/,/g, ''));
      const esPadre = quien.toUpperCase().includes(LC.PADRE_NOMBRE);
      if (esPadre && haySipInterno_(ctx, cuando, monto)) nota = 'Auto · confirmado con correo Sip (interno)';
      else if (esPadre && (Date.now() - cuando) < 30 * 60000) { marca = 'No'; nota = 'Esperando correo de Sip'; }
      else {
        const rifa = !esPadre && cuando <= fin && monto <= 60 && (monto % 5 === 0 || monto % 6 === 0);
        let deu = esPadre ? null : buscarPrestamo_(ctx, quien, 'cobro');
        if (deu && !deu.exacto) deu = null;            // solo sugiere con nombre y apellido coincidentes
        fila_(ctx, cuando, CTA().yape, 'Ingreso', quien, monto, monto, 'MacroDroid', 'MD' + Utilities.formatDate(cuando, LC.ZONA, 'yyMMddHHmmss'),
          deu ? 'Por revisar: ¿cobro de préstamo de ' + deu.nombre + ' (fila ' + deu.fila + ')?' :
          esPadre ? 'Auto · dinero de su padre sin correo de Sip = ingreso (regla)' : rifa ? 'Por revisar: ¿pago de rifa (VIAS) o ingreso propio?' : 'Auto · si no es suyo, indíquelo');
        nota = 'Auto · registrado como ingreso';
      }
    } else if (app.replace(/\s/g, '') === 'io' && /compra con tu Tarjeta iO/i.test(texto)) {
      // Consumo con la tarjeta iO: iO no envía correo, solo esta notificación
      const c = /por\s*S\/\s*([\d.,]+)\s+en\s+(.+?)\.?\s*$/i.exec(texto);
      const cu = c ? null : /por\s*(?:US\$|USD|\$)\s*([\d.,]+)\s+en\s+(.+?)\.?\s*$/i.exec(texto);   // compra en dólares: va a la deuda en dólares
      const op = 'IO' + Utilities.formatDate(cuando, LC.ZONA, 'yyMMddHHmm');
      if (cu && !dup_(ctx, 'MacroDroid', op)) {
        const usd = parseFloat(cu[1].replace(/,/g, '')), sol = Math.round(usd * (ctx.tc || 3.5) * 100) / 100;
        fila_(ctx, cuando, CTA().ioUsd, 'Gasto', cu[2].trim() + ' (US$ ' + usd.toFixed(2) + ')', usd, -sol, 'MacroDroid', op, 'Auto · compra en dólares con tarjeta iO: monto US$ en F, equivalente en S/ en G');
        nota = 'Auto · registrado como gasto en la deuda en dólares de la iO';
      } else if (c && !dup_(ctx, 'MacroDroid', op)) {
        const monto = parseFloat(c[1].replace(/,/g, ''));
        fila_(ctx, cuando, CTA().io, 'Gasto', c[2].trim(), monto, -monto, 'MacroDroid', op, 'Auto · compra con tarjeta iO (notificación del celular)');
        nota = 'Auto · registrado como gasto en Tarjeta iO';
      } else nota = (c || cu) ? 'Duplicado' : 'Por revisar: compra iO sin monto legible';
    } else if (app.includes('interbank') && /(?:te plinearon|te pline[óo])\s*S\/\s*([\d.,]+)/i.test(texto)) {
      // Dos formatos: «Te plinearon S/ X» (sin nombre) y «Nombre Apellido te plineó S/X» (con nombre)
      const mm = /^(.*?)\s*(?:te plinearon|te pline[óo])\s*S\/\s*([\d.,]+)/i.exec(texto.trim());
      const quien = (mm[1] || '').trim(), monto = parseFloat(mm[2].replace(/,/g, ''));
      const op = 'IB' + Utilities.formatDate(cuando, LC.ZONA, 'yyMMddHHmm');
      const propio = !quien || (/mat[ií]as/i.test(quien) && /zapata/i.test(quien));
      if (!dup_(ctx, 'MacroDroid', op)) {
        if (propio) fila_(ctx, cuando, CTA().ibPen, 'VIAS', 'Plin recibido en Interbank' + (quien ? ' (' + quien + ')' : ''), monto, monto, 'MacroDroid', op, ORIGEN_PENDIENTE);
        else fila_(ctx, cuando, CTA().ibPen, 'VIAS', quien + ' (Plin)', monto, monto, 'MacroDroid', op, 'Auto · pago VIAS de otra persona directo a Interbank');
        nota = 'Auto · entrada a Interbank registrada';
      } else nota = 'Duplicado';
    } else if (app.includes('interbank') && /^(?:Plineaste|TRAN)\s*S\/\s*[\d.,]+\s*(?:a|A:)\s*/i.test(texto.trim())) {
      // Salida de Interbank (caja VIAS): «Plineaste S/ X a Nombre» o «TRAN S/ X A: Nombre (fecha)». Llegan dos avisos por operación.
      const mm = /^(?:Plineaste|TRAN)\s*S\/\s*([\d.,]+)\s*(?:a|A:)\s*(.+?)\s*(?:\(\d{1,2}\/\d{1,2}\/\d{4}[^)]*\))?\s*$/i.exec(texto.trim());
      const monto = parseFloat(mm[1].replace(/,/g, '')), quien = mm[2].trim();
      if (salidaIBRegistrada_(ctx, cuando, monto)) nota = 'Duplicado (ya registrado por correo o por el otro aviso)';
      else {
        const op = 'IBS' + Utilities.formatDate(cuando, LC.ZONA, 'yyMMddHHmm');
        fila_(ctx, cuando, CTA().ibPen, 'VIAS', quien + ' (Plin desde Interbank)', monto, -monto, 'MacroDroid', op, 'Auto · caja VIAS, no es gasto propio (notificación del celular)');
        if (/mat[ií]as/i.test(quien) && /zapata/i.test(quien)) fila_(ctx, cuando, CTA().yape, 'VIAS', 'Desde Interbank (Plin)', monto, monto, 'MacroDroid', op, 'Por revisar: fondos VIAS dentro de su Yape');
        nota = 'Auto · salida de Interbank registrada';
      }
    } else if (app.replace(/\s/g, '') === 'io' && /(devoluci|extorno|reembols)/i.test(texto) && /S\/\s*[\d.,]+/.test(texto)) {
      const monto = parseFloat(/S\/\s*([\d.,]+)/.exec(texto)[1].replace(/,/g, ''));
      fila_(ctx, cuando, CTA().io, 'Ingreso', 'Devolución en tarjeta iO', monto, monto, 'MacroDroid', 'IO' + Utilities.formatDate(cuando, LC.ZONA, 'yyMMddHHmm'), 'Por revisar: devolución (¿de qué compra?)');
      nota = 'Auto · devolución registrada';
    } else {
      nota = 'Solo contexto (sin regla automática)';
    }
    if (marca !== 'No' || nota !== String(r[5])) h.getRange(i + 2, 5, 1, 2).setValues([[marca, nota]]);
  });
}

// ¿Ya hay una salida de Interbank por ese monto cerca de esa hora (correo u otra notificación)?
function salidaIBRegistrada_(ctx, cuando, monto) {
  const todas = ctx.movs.concat(ctx.filas.map(f => f.r));
  return todas.some(r => (r[2] === CTA().ibPen || r[2] === CTA().ibUsd) && Number(r[6]) < 0 && Math.abs(-Number(r[6]) - monto) < 0.005 &&
    r[0] instanceof Date && Math.abs(r[0] - cuando) < 30 * 60000);
}

function haySipInterno_(ctx, cuando, monto) {
  const todas = ctx.movs.concat(ctx.filas.map(f => f.r));
  return todas.some(r => r[2] === CTA().yape && Math.abs(Number(r[6]) - monto) < 0.005 && /Sip/.test(String(r[7]) + String(r[4])) &&
    r[0] instanceof Date && Math.abs(r[0] - cuando) < 20 * 60000);
}

function buscarIngresoPadre_(ctx, cuando, monto) {
  for (let i = ctx.movs.length - 1; i > 0; i--) {
    const r = ctx.movs[i];
    if (r[2] === CTA().yape && r[3] === 'Ingreso' && r[7] === 'MacroDroid' && String(r[4]).toUpperCase().includes(LC.PADRE_NOMBRE) &&
        Math.abs(Number(r[6]) - monto) < 0.005 && r[0] instanceof Date && Math.abs(r[0] - cuando) < 90 * 60000) {
      const obj = { r: r, fila: i + 1, cambio: false };
      (ctx.cambios = ctx.cambios || []).push(obj);
      return obj;
    }
  }
  return null;
}

// ───────────────────────── Escritura ─────────────────────────
function fila_(ctx, f, cuenta, tipo, contraparte, monto, efecto, fuente, op, nota) {
  const r = [f, Utilities.formatDate(f, LC.ZONA, 'HH:mm'), cuenta, tipo, contraparte, r2_(monto), r2_(efecto), fuente, op, nota];
  ctx.filas.push({ r });
  ctx.ops.add(fuente.split(' ')[0] + '|' + op);
}

function revisar_(ctx, f, detalle, fuente, cuenta, tipo) {
  fila_(ctx, f, cuenta || CTA().nd, tipo || 'Gasto', detalle, '', '', fuente, '—', 'Por revisar: no se pudo clasificar solo');
  return 'por revisar';
}

function dup_(ctx, fuente, op) {
  if (!op) return false;
  for (const k of ctx.ops) if (k.endsWith('|' + op)) return true;
  return false;
}

function escribirFilas_(ctx) {
  if (ctx.filas.length) {
    const ini = ctx.mov.getLastRow() + 1;
    const datos = ctx.filas.map(x => x.r);
    ctx.mov.getRange(ini, 1, datos.length, 10).setValues(datos);
    ctx.mov.getRange(ini, 1, datos.length, 1).setNumberFormat('dd/mm/yyyy');
    ctx.mov.getRange(ini, 6, datos.length, 2).setNumberFormat('"S/ "#,##0.00;"-S/ "#,##0.00');
  }
  (ctx.cambios || []).filter(c => c.cambio).forEach(c => ctx.mov.getRange(c.fila, 1, 1, 10).setValues([c.r]));
  ctx.pagosDeuda.forEach(p => { try { aplicarPagoDeuda_(p.fila, p.monto, p.detalle); } catch (e) { console.log('pagoDeuda: ' + e.message); } });
  if (ctx.regNuevos.length) ctx.reg.getRange(ctx.reg.getLastRow() + 1, 1, ctx.regNuevos.length, 3).setValues(ctx.regNuevos);
}

// ───────────────────────── Foto diaria (para las gráficas de evolución) ─────────────────────────
// Guarda una fila por día en «Historial diario»; durante el día se va actualizando y al cerrar queda el valor final.
function fotoDiaria_(ss) {
  SpreadsheetApp.flush();
  const h = ss.getSheetByName('Historial diario');
  if (!h) return;
  const ca = ss.getSheetByName('Cuentas al d\u00eda').getRange('A2:D18').getValues();
  let liq = 0, io = 0, vias = 0;
  ca.forEach(r => {
    const l = String(r[0]).toLowerCase(), v = Number(r[3]) || 0;
    if (/^(yape|bcp|sip|bbva|efectivo)/.test(l)) liq += v;
    else if (l.indexOf('tarjeta io') === 0) io += v;   // deuda en soles + deuda en dólares (en S/)
    else if (l.indexOf('fondos vias') === 0) vias = Number(r[1]) || 0;
  });
  liq -= vias;
  let cobrar = 0;
  ss.getSheetByName('Pr\u00e9stamos').getRange('A1:E40').getValues().forEach(r => { if (String(r[0]).trim().toUpperCase() === 'TOTAL') cobrar = Number(r[4]) || 0; });
  const kv = {};
  ss.getSheetByName('Pantalla').getRange('A1:B40').getValues().forEach(r => { if (r[0]) kv[String(r[0]).trim()] = r[1]; });
  const tc = Number(kv.tc) || 0, mia = Number(kv.hapi_mi_parte_usd) || 0, tot = Number(kv.hapi_total_usd) || 0;
  const hapiS = r2_(mia * tc), patLiq = r2_(liq + cobrar + io);
  const hoy = Utilities.formatDate(new Date(), LC.ZONA, 'yyyy-MM-dd');
  const fila = [fecha_(hoy + ' 00:00'), r2_(liq), r2_(cobrar), r2_(io), patLiq, hapiS, r2_(patLiq + hapiS), Math.round(tc * 10000) / 10000, r2_(tot), new Date()];
  const n = h.getLastRow();
  if (n >= 2) {
    const ult = h.getRange(n, 1).getValue();
    if (ult instanceof Date && Utilities.formatDate(ult, LC.ZONA, 'yyyy-MM-dd') === hoy) { h.getRange(n, 1, 1, 10).setValues([fila]); rehacerLiquidez_(ss, h, liq); return; }
  }
  h.getRange(n + 1, 1, 1, 10).setValues([fila]);
  h.getRange(n + 1, 1).setNumberFormat('dd/mm/yyyy');
  h.getRange(n + 1, 10).setNumberFormat('dd/mm/yyyy hh:mm');
  rehacerLiquidez_(ss, h, liq);
}

// Movimientos anotados con fecha pasada (p. ej. gastos dictados después) corrigen la liquidez de los 7 días anteriores,
// para que la gráfica muestre cada cambio en su día. La liquidez de cada día = la de hoy − lo ocurrido después de ese día.
function rehacerLiquidez_(ss, h, liqHoy) {
  const n = h.getLastRow();
  if (n < 3) return;
  const desde = Math.max(2, n - 7), filas = h.getRange(desde, 1, n - desde, 7).getValues();
  const mov = ss.getSheetByName('Movimientos'), nm = mov.getLastRow();
  if (nm < 2) return;
  const liquida = c => /^(yape|bcp|sip|bbva|efectivo)/i.test(String(c));
  const movs = mov.getRange(2, 1, nm - 1, 7).getValues().filter(r => r[0] instanceof Date && liquida(r[2]) && r[3] !== 'VIAS');
  filas.forEach((r, i) => {
    if (!(r[0] instanceof Date)) return;
    const fin = new Date(r[0].getTime() + 864e5);
    const despues = movs.reduce((a, m) => a + (m[0] >= fin ? (Number(m[6]) || 0) : 0), 0);
    const liq = r2_(liqHoy - despues);
    if (Math.abs(liq - (Number(r[1]) || 0)) < 0.005) return;
    const pl = r2_(liq + (Number(r[2]) || 0) + (Number(r[3]) || 0));
    h.getRange(desde + i, 2).setValue(liq);
    h.getRange(desde + i, 5).setValue(pl);
    h.getRange(desde + i, 7).setValue(r2_(pl + (Number(r[5]) || 0)));
  });
}

// ───────────────────────── Utilidades ─────────────────────────
function CTA() { return LC.CTA; }
function limpiar_(s) { return String(s).replace(/<[^>]+>/g, ' ').replace(/[*|]/g, ' ').replace(/\s+/g, ' ').trim(); }
function num_(re, t) { const m = re.exec(t); return m ? parseFloat(m[1].replace(/,/g, '')) : null; }
function r2_(x) { return x === '' ? '' : Math.round(x * 100) / 100; }
function r4_(x) { return Math.round(x * 10000) / 10000; }
function fecha_(s) { return Utilities.parseDate(s, LC.ZONA, 'yyyy-MM-dd HH:mm'); }

// Convierte "05 diciembre 2026 - 01:42 p. m." (y variantes) en fecha de Lima
function fechaTexto_(re, t, numerica) {
  const m = re.exec(t);
  if (!m) return null;
  const dia = +m[1];
  const mes = numerica ? +m[2] : MESES[String(m[2]).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').slice(0, 3)];
  let h = +m[4]; const min = +m[5]; const ap = (m[6] || '').toLowerCase();
  if (ap === 'p' && h < 12) h += 12;
  if (ap === 'a' && h === 12) h = 0;
  if (!mes) return null;
  const pad = x => String(x).padStart(2, '0');
  return fecha_(m[3] + '-' + pad(mes) + '-' + pad(dia) + ' ' + pad(h) + ':' + pad(min));
}

// ───────────────────────── Prueba sin escribir nada (desde Arranque: probarLectura) ─────────────────────────
// Ejecute "probarLectura" para ver en el registro qué haría con los correos de los últimos 10 días.
function probarLectura_() {
  const ctx = contexto_();
  ctx.inicio = new Date(Date.now() - 10 * 864e5);
  ctx.ids = new Set(); ctx.ops = new Set(); ctx.prueba = true;
  procesarCorreos_(ctx);
  ctx.filas.forEach(f => Logger.log(f.r.slice(0, 10).join(' | ')));
  Logger.log('Total: ' + ctx.filas.length + ' filas (no se escribió nada).');
}

// ───────────────────────── Servicio de la app ─────────────────────────
// Lectura: GET .../exec?clave=...&accion=datos
function doGet_(e) {
  const p = (e && e.parameter) || {};
  if (p.clave !== CONFIG.APP_CLAVE) return json_({ error: 'clave' });
  if (!p.accion || p.accion === 'datos') return json_(datosApp_());
  return json_({ error: 'accion desconocida' });
}

// Escritura: POST (texto plano con JSON). Código.gs deriva aquí los pedidos que traen "accion".
function manejarApp_(d) {
  // El compañero del reto entra con su invitación, que solo sirve para las flexiones
  const invitado = !!(d && d.invitado);
  if (invitado) { if (d.accion !== 'flexiones' || !esInvitadoFlex_(d.invitado)) return json_({ error: 'clave' }); }
  else if (!d || d.clave !== CONFIG.APP_CLAVE) return json_({ error: 'clave' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return json_({ error: 'ocupado' });
  try {
    if (invitado) return json_(flexiones_(d, true));
    if (d.accion === 'ajustes') return json_(guardarAjustes_(d.v, d.t));
    if (d.accion === 'resolver') return json_(resolver_(d.fila, d.opcion));
    if (d.accion === 'cobro') return json_(cobro_(d.prestamo, d.monto, d.mov));
    if (d.accion === 'pagoDeuda') return json_(pagoDeudaApp_(d.prestamo, d.monto, d.mov));
    if (d.accion === 'nuevo') return json_(nuevoApp_(d));
    if (d.accion === 'dividir') return json_(dividir_(d.mov, d.partes));
    if (d.accion === 'origen') return json_(origen_(d.fila, d.origen));
    if (d.accion === 'efectivo') return json_(efectivo_(d.saldo, d.tipo));
    if (d.accion === 'gastoEf') return json_(gastoEf_(d.monto, d.detalle, d.tipo));
    if (d.accion === 'vence') return json_(vence_(d.fila, d.fecha, d.devolver));
    if (d.accion === 'corte') return json_(corte_(d.s));
    if (d.accion === 'niveles') return json_(guardarNiveles_(d.filas));
    if (d.accion === 'flexiones') return json_(flexiones_(d, false));
    return json_({ error: 'accion desconocida' });
  } finally {
    lock.releaseLock();
  }
}

// Niveles de venta y stop: la app envía la lista completa y se reescribe la hoja «Niveles» (A2:G20)
function guardarNiveles_(filas) {
  if (!Array.isArray(filas)) return { error: 'datos inválidos' };
  if (filas.length > 19) return { error: 'Máximo 19 acciones' };
  const ss = SpreadsheetApp.getActive(), h = ss.getSheetByName('Niveles');
  if (!h) return { error: 'No existe la hoja «Niveles»' };
  const num = v => { if (v === '' || v == null) return ''; const x = Number(String(v).replace(',', '.')); return isFinite(x) && x >= 0 ? x : NaN; };
  const salida = [], vistos = {};
  for (let i = 0; i < filas.length; i++) {
    const f = filas[i] || {};
    const tk = String(f.tk || '').trim().toUpperCase();
    if (!tk) continue;
    if (!/^[A-Z][A-Z0-9.\-]{0,9}$/.test(tk)) return { error: 'Ticker no válido: ' + tk };
    if (vistos[tk]) return { error: 'Ticker repetido: ' + tk };
    vistos[tk] = 1;
    const v = [f.costo, f.v1, f.v2, f.stop, f.aviso, f.cerca].map(num);
    if (v.some(x => x !== x)) return { error: 'Revise los números de ' + tk };
    if (!(v[0] > 0)) return { error: 'Falta el costo promedio de ' + tk };
    if ((v[3] !== '' && v[3] > 90) || (v[4] !== '' && v[4] > 90) || (v[5] !== '' && v[5] > 90)) return { error: 'Los porcentajes de ' + tk + ' deben ser 90 o menos' };
    salida.push([tk].concat(v));
  }
  h.getRange('A2:G20').clearContent();
  if (salida.length) h.getRange(2, 1, salida.length, 7).setValues(salida);
  return { ok: true, filas: salida.length };
}

function datosApp_() {
  const ss = SpreadsheetApp.getActive();
  const leer = (hoja, rango) => ss.getSheetByName(hoja).getRange(rango).getDisplayValues();
  const mov = ss.getSheetByName('Movimientos');
  const n = mov.getLastRow();
  const filas = n > 1 ? mov.getRange(2, 1, n - 1, 10).getDisplayValues() : [];
  const porRevisar = [], recientes = [];
  filas.forEach((r, i) => {
    const item = { fila: i + 2, fecha: r[0], hora: r[1], cuenta: r[2], tipo: r[3], detalle: r[4], monto: r[5], efecto: r[6], fuente: r[7], nota: r[9] };
    if (/^Por revisar/i.test(r[9])) porRevisar.push(item);
  });
  filas.slice(-30).forEach((r, k) => recientes.push({ fila: n - Math.min(30, filas.length) + k + 1, fecha: r[0], hora: r[1], cuenta: r[2], tipo: r[3], detalle: r[4], efecto: r[6], nota: r[9] }));
  const movimientos = filas.map((r, i) => ({ fila: i + 2, fecha: r[0], hora: r[1], cuenta: r[2], tipo: r[3], detalle: r[4], monto: r[5], efecto: r[6], fuente: r[7], nota: r[9] })).slice(-1500).reverse();
  const hh = ss.getSheetByName('Historial diario');
  const historial = (hh && hh.getLastRow() > 1) ? hh.getRange(2, 1, hh.getLastRow() - 1, 9).getValues()
    .filter(r => r[0] instanceof Date)
    .map(r => ({ d: Utilities.formatDate(r[0], 'America/Lima', 'yyyy-MM-dd'), liq: r[1], cob: r[2], io: r[3], patLiq: r[4], hapi: r[5], total: r[6], tc: r[7], hapiUsd: r[8] })) : [];
  const aj = ajustes_();
  return {
    movimientos: movimientos,
    historial: historial,
    cuentas: leer('Cuentas al día', 'A1:D18'),
    prestamos: leer('Préstamos', 'A1:I60'),
    pantalla: leer('Pantalla', 'A1:F40'),
    niveles: ss.getSheetByName('Niveles') ? leer('Niveles', 'A1:G20') : null,
    corte: ultimoCorte_(),
    porRevisar: porRevisar,
    recientes: recientes.reverse(),
    ajustes: aj.v, ajustesT: aj.t,
    servidor: new Date().toISOString()
  };
}

function hojaAjustes_() {
  const ss = SpreadsheetApp.getActive();
  let h = ss.getSheetByName('_ajustes');
  if (!h) { h = ss.insertSheet('_ajustes'); h.getRange('A1:B1').setValues([['{}', 0]]); h.hideSheet(); }
  return h;
}

function ajustes_() {
  const v = hojaAjustes_().getRange('A1:B1').getValues()[0];
  let o = null; try { o = JSON.parse(v[0]); } catch (e) {}
  return { v: o, t: Number(v[1]) || 0 };
}

// Colores, nombres, filtros y modo de Hapi: compartidos entre el celular y la laptop
function guardarAjustes_(v, t) {
  if (!v || typeof v !== 'object') return { error: 'ajustes inválidos' };
  const s = JSON.stringify(v);
  if (s.length > 40000) return { error: 'ajustes demasiado grandes' };
  const act = ajustes_();
  const tt = Number(t) || Date.now();
  if (tt < act.t) return { ok: false, motivo: 'hay ajustes más recientes', ajustes: act.v, ajustesT: act.t };
  hojaAjustes_().getRange('A1:B1').setValues([[s, tt]]);
  return { ok: true, ajustesT: tt };
}

// Respuesta a un movimiento "Por revisar" desde la app
function resolver_(fila, opcion) {
  const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos');
  fila = Number(fila);
  if (!(fila > 1 && fila <= mov.getLastRow())) return { error: 'fila inválida' };
  const r = mov.getRange(fila, 1, 1, 10).getValues()[0];
  const hoy = Utilities.formatDate(new Date(), 'America/Lima', 'dd/MM HH:mm');
  const opciones = {
    ok:       [r[3], 'Confirmado en la app (' + hoy + ')'],
    gasto:    ['Gasto', 'Confirmado como gasto en la app (' + hoy + ')'],
    prestamo: ['Interno', 'Préstamo por cobrar (marcado en la app ' + hoy + '; falta registrarlo en Préstamos)'],
    vias:     ['VIAS', 'Fondos VIAS (marcado en la app ' + hoy + ')'],
    ingreso:  ['Ingreso', 'Ingreso propio (confirmado en la app ' + hoy + ')'],
    reembolso:['Gasto', 'Reembolso de un gasto compartido: reduce su gasto (marcado en la app ' + hoy + ')'],
    traspaso: ['VIAS', 'Traspaso de fondos VIAS entre sus cuentas (confirmado en la app ' + hoy + ')']
  };
  const o = opciones[opcion];
  if (!o) return { error: 'opción inválida' };
  mov.getRange(fila, 4).setValue(o[0]);
  mov.getRange(fila, 10).setValue(o[1]);
  if (opcion === 'reembolso' && !/^Reembolso/i.test(String(r[4]))) mov.getRange(fila, 5).setValue('Reembolso – ' + r[4]);
  if (opcion === 'prestamo') {
    const deudor = String(r[4]).replace(/\*/g, '').replace(/\s*\(.*\)\s*$/, '').trim() || 'Por confirmar';
    const monto = Math.abs(Number(r[6]) || Number(r[5]) || 0);
    nuevoPrestamo_(deudor, monto, 'Registrado desde la app el ' + hoy + ' (movimiento fila ' + fila + ', ' + r[2] + '); sin interés');
    mov.getRange(fila, 10).setValue('Préstamo a ' + deudor + ' (registrado en Préstamos desde la app ' + hoy + ')');
  }
  return { ok: true, fila: fila, tipo: o[0] };
}

function hojaPrestamos_() { return SpreadsheetApp.getActive().getSheetByName('Pr\u00e9stamos'); }

function filaTotalPrestamos_(h) {
  const v = h.getRange(1, 1, h.getLastRow(), 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).trim().toUpperCase() === 'TOTAL') return i + 1;
  return h.getLastRow() + 1;
}

function nuevoPrestamo_(deudor, monto, nota) {
  const h = hojaPrestamos_(), t = filaTotalPrestamos_(h);
  h.insertRowBefore(t);
  h.getRange(t, 1, 1, 8).setValues([[deudor, monto, monto, 0, '=C' + t + '-D' + t, '=C' + t + '-B' + t, nota, new Date()]]);
  h.getRange(t, 8).setNumberFormat('dd/mm/yyyy');
  return t;
}

// Cobro de un préstamo, opcionalmente enlazado al movimiento con que se recibió
function cobro_(prestamoFila, monto, movFila) {
  const h = hojaPrestamos_();
  prestamoFila = Number(prestamoFila); monto = Math.round(Number(monto) * 100) / 100;
  if (!(prestamoFila > 1 && prestamoFila < filaTotalPrestamos_(h))) return { error: 'préstamo inválido' };
  if (!(monto > 0)) return { error: 'monto inválido' };
  const p = h.getRange(prestamoFila, 1, 1, 7).getValues()[0];
  const deudor = p[0], prestado = Number(p[1]) || 0, devolver = Number(p[2]) || 0, cobradoAntes = Number(p[3]) || 0;
  const cobrado = Math.round((cobradoAntes + monto) * 100) / 100;
  const hoy = Utilities.formatDate(new Date(), 'America/Lima', 'dd/MM/yyyy');
  let detalleOp = 'sin movimiento enlazado (efectivo u otro medio)';
  if (movFila) {
    const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos');
    movFila = Number(movFila);
    if (!(movFila > 1 && movFila <= mov.getLastRow())) return { error: 'movimiento inválido' };
    const r = mov.getRange(movFila, 1, 1, 10).getValues()[0];
    const op = String(r[8] || '').trim();
    detalleOp = 'movimiento del ' + Utilities.formatDate(r[0] instanceof Date ? r[0] : new Date(), 'America/Lima', 'dd/MM HH:mm') + ' en ' + r[2] + (op && op !== '—' ? ' (op. ' + op + ')' : '') + ' · fila ' + movFila;
    // Devolver un préstamo no es ingreso; solo el interés lo es
    const interesAntes = Math.max(0, cobradoAntes - prestado), interesAhora = Math.max(0, cobrado - prestado);
    const interes = Math.round((interesAhora - interesAntes) * 100) / 100;
    const capital = Math.round((monto - interes) * 100) / 100;
    const efecto = Number(r[6]) || 0;
    if (interes > 0 && capital > 0) {
      mov.getRange(movFila, 4, 1, 4).setValues([['Interno', 'Cobro de préstamo – ' + deudor, capital, capital]]);
      mov.getRange(movFila, 10).setValue('Cobro de préstamo (capital) registrado en la app ' + hoy);
      mov.getRange(mov.getLastRow() + 1, 1, 1, 10).setValues([[r[0], r[1], r[2], 'Ingreso', 'Interés del préstamo – ' + deudor, interes, interes, r[7], r[8], 'Interés cobrado (es ingreso propio)']]);
      if (Math.abs(efecto - monto) > 0.009) mov.getRange(movFila, 10).setValue('Cobro de préstamo; revisar: el movimiento era de S/ ' + efecto);
    } else {
      mov.getRange(movFila, 4).setValue(interes > 0 ? 'Ingreso' : 'Interno');
      mov.getRange(movFila, 5).setValue((interes > 0 ? 'Interés del préstamo – ' : 'Cobro de préstamo – ') + deudor);
      mov.getRange(movFila, 10).setValue((interes > 0 ? 'Interés cobrado' : 'Devolución de préstamo (no es ingreso)') + ' · registrado en la app ' + hoy);
    }
  }
  const saldado = cobrado >= devolver - 0.009;
  h.getRange(prestamoFila, 4).setValue(cobrado);
  h.getRange(prestamoFila, 7).setValue((saldado ? 'Saldado el ' + hoy : 'Cobro parcial de S/ ' + monto.toFixed(2) + ' el ' + hoy) + ' · ' + detalleOp + (p[6] ? ' | ' + p[6] : ''));
  return { ok: true, saldado: saldado, pendiente: Math.max(0, Math.round((devolver - cobrado) * 100) / 100) };
}


// ───────────────────────── Gasto rápido en efectivo ─────────────────────────
function gastoEf_(monto, detalle, tipo) {
  monto = Math.round(Number(monto) * 100) / 100;
  if (!(monto > 0)) return { error: 'monto inválido' };
  if (['Gasto', 'VIAS', 'Ingreso'].indexOf(tipo) < 0) tipo = 'Gasto';
  detalle = String(detalle || '').trim().slice(0, 80) || (tipo === 'Ingreso' ? 'Ingreso en efectivo' : 'Gasto en efectivo');
  const mov = SpreadsheetApp.getActive().getSheetByName('Movimientos'), ahora = new Date();
  const efecto = tipo === 'Ingreso' ? monto : -monto;
  mov.getRange(mov.getLastRow() + 1, 1, 1, 10).setValues([[ahora, Utilities.formatDate(ahora, LC.ZONA, 'HH:mm'), 'Efectivo', tipo, detalle, monto, efecto, 'App',
    'EF' + Utilities.formatDate(ahora, LC.ZONA, 'yyMMddHHmmss'), tipo === 'VIAS' ? 'Fondos VIAS en efectivo (registrado en la app)' : 'Registrado en la app (efectivo)']]);
  return { ok: true };
}

// ───────────────────────── Vencimiento de un préstamo ─────────────────────────
// fecha 'yyyy-mm-dd' ('' la borra); devolver: monto total a devolver (con interés), opcional
function vence_(fila, fecha, devolver) {
  const h = hojaPrestamos_();
  fila = Number(fila);
  if (!(fila > 1 && fila < filaTotalPrestamos_(h))) return { error: 'préstamo inválido' };
  if (h.getMaxColumns() < 9) h.insertColumnAfter(8);
  if (!h.getRange(1, 9).getValue()) h.getRange(1, 9).setValue('Vence');
  const c = h.getRange(fila, 9);
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(fecha || ''));
  if (m) { c.setValue(new Date(+m[1], +m[2] - 1, +m[3], 12)); c.setNumberFormat('dd/mm/yyyy'); }
  else if (fecha === '') c.clearContent();
  if (devolver != null && devolver !== '') {
    const prestado = Number(h.getRange(fila, 2).getValue()) || 0, dv = Math.round(Number(devolver) * 100) / 100;
    if (!(dv >= prestado)) return { error: 'el monto a devolver no puede ser menor que lo prestado' };
    h.getRange(fila, 3).setValue(dv);
  }
  return { ok: true };
}

// ───────────────────────── Corte semanal desde la app ─────────────────────────
function numD_(v) { if (typeof v === 'number') return v; const t = String(v || '').replace(/[^\d,.\-]/g, ''); return Number(t.indexOf(',') >= 0 ? t.replace(/\./g, '').replace(',', '.') : t) || 0; }

function ultimoCorte_() {
  const h = SpreadsheetApp.getActive().getSheetByName('Saldos'), n = h.getLastRow();
  if (n < 2) return null;
  const r = h.getRange(n, 1, 1, 22).getValues()[0];
  if (!(r[0] instanceof Date)) return null;
  return { fecha: Utilities.formatDate(r[0], LC.ZONA, 'dd/MM/yyyy HH:mm'), patLiq: r[13], patTotal: r[15], ingresos: r[16], gastoCalc: r[18], gastoReg: r[19], dif: r[20], pct: r[21] };
}

// s: { yape, bcp_pen, bcp_usd(US$), bbva_pen, bbva_usd(US$), sip_deb, sip_am, ef, io (deuda en soles, positiva), io_usd (deuda en dólares, US$, positiva), ib_pen, ib_usd (US$) }
function corte_(s) {
  if (!s || typeof s !== 'object') return { error: 'datos incompletos' };
  const campos = ['yape', 'bcp_pen', 'bcp_usd', 'bbva_pen', 'bbva_usd', 'sip_deb', 'sip_am', 'ef', 'io'];
  const v = {};
  for (const k of campos) { const x = Number(s[k]); if (!(x >= 0)) return { error: 'falta el saldo de ' + k }; v[k] = Math.round(x * 100) / 100; }
  const ss = SpreadsheetApp.getActive(), sal = ss.getSheetByName('Saldos'), n = sal.getLastRow();
  const prev = sal.getRange(n, 1, 1, 22).getValues()[0];
  if (!(prev[0] instanceof Date)) return { error: 'no se encontró el corte anterior' };
  const ahora = new Date();
  if (ahora - prev[0] < 36e5) return { error: 'ya hay un corte de hace menos de una hora' };
  const kv = {};
  ss.getSheetByName('Pantalla').getRange('A1:B40').getValues().forEach(r => { if (r[0]) kv[String(r[0]).trim()] = r[1]; });
  const tc = Number(kv.tc) || Number(prev[9]) || 3.5;
  const hapiS = Math.round((Number(kv.hapi_mi_parte_usd) || 0) * tc * 100) / 100;
  // Préstamos por cobrar a valor de capital: el interés cuenta como ingreso recién al cobrarse
  const hp = hojaPrestamos_(), t = filaTotalPrestamos_(hp);
  let prest = 0;
  hp.getRange(2, 1, Math.max(1, t - 2), 5).getValues().forEach(r => {
    const b = Number(r[1]) || 0, c = Number(r[2]) || 0, d = Number(r[3]) || 0, pend = c - d;
    if (pend > 0.004) prest += pend - Math.max(0, (c - b) - Math.max(0, d - b));
    else if (pend < -0.004) prest += pend;
  });
  prest = Math.round(prest * 100) / 100;
  // Deuda iO: soles + dólares (Saldos guarda el total en soles; la parte en dólares queda en Pantalla)
  const ioUsd = Math.max(0, Math.round((Number(s.io_usd) || 0) * 100) / 100);
  const ioTot = Math.round((v.io + ioUsd * tc) * 100) / 100;
  // Fondos VIAS dentro de sus cuentas (antes de que el nuevo corte cambie la fórmula)
  let vias = 0;
  ss.getSheetByName('Cuentas al d\u00eda').getRange('A1:B20').getValues().forEach(r => { if (/^fondos vias/i.test(String(r[0]))) vias = Number(r[1]) || 0; });
  // Ingresos propios del periodo
  const mov = ss.getSheetByName('Movimientos'), nm = mov.getLastRow();
  let ing = 0;
  if (nm > 1) mov.getRange(2, 1, nm - 1, 7).getValues().forEach(r => { if (r[3] === 'Ingreso' && r[0] instanceof Date && r[0] > prev[0] && r[0] <= ahora) ing += Number(r[6]) || 0; });
  ing = Math.round(ing * 100) / 100;
  // Aportes netos a Hapi de su parte (depósitos suyos − retiros suyos), en soles
  let aportes = 0;
  const hh = ss.getSheetByName('Hapi \u2013 operaciones');
  if (hh && hh.getLastRow() > 1) hh.getRange(2, 1, hh.getLastRow() - 1, 9).getValues().forEach(r => {
    const f = r[0] instanceof Date ? r[0] : null;
    if (!f || f <= prev[0] || f > ahora || !/Mat[ií]as/.test(String(r[8]))) return;
    if (r[1] === 'Dep\u00f3sito') aportes += (Number(r[5]) || 0) * tc;
    if (r[1] === 'Retiro') aportes -= (Number(r[5]) || 0) * tc;
  });
  aportes = Math.round(aportes * 100) / 100;
  const f = n + 1;
  sal.getRange(f, 1, 1, 22).setValues([[ahora, v.bcp_pen, v.bcp_usd, v.bbva_pen, v.bbva_usd, v.yape, v.sip_deb, v.sip_am, v.ef, tc, -ioTot, prest, vias,
    '=IF(A' + f + '="","",B' + f + '+C' + f + '*J' + f + '+D' + f + '+E' + f + '*J' + f + '+F' + f + '+G' + f + '+H' + f + '+I' + f + '+K' + f + '+L' + f + '-M' + f + ')',
    hapiS, '=IF(A' + f + '="","",N' + f + '+O' + f + ')', ing, aportes,
    '=IF(A' + f + '="","",Q' + f + '-(N' + f + '-N' + n + ')-R' + f + ')',
    '=IF(A' + f + '="","",-SUMIFS(Movimientos!$G:$G,Movimientos!$D:$D,"Gasto",Movimientos!$A:$A,">"&A' + n + ',Movimientos!$A:$A,"<="&A' + f + '))',
    '=IF(A' + f + '="","",S' + f + '-T' + f + ')', '=IF(OR(A' + f + '="",Q' + f + '=0),"",S' + f + '/Q' + f + ')']]);
  sal.getRange(f, 1, 1, 22).setNumberFormats([sal.getRange(n, 1, 1, 22).getNumberFormats()[0]]);
  setClave_(ss, 'io_usd_corte_usd', ioUsd);
  // Interbank (caja VIAS): saldo confirmado o, si no se dio, el estimado
  const vu = ss.getSheetByName('VIAS UPC'), stamp = Utilities.formatDate(ahora, LC.ZONA, 'dd/MM/yyyy HH:mm');
  const ibP = Number(s.ib_pen), ibU = Number(s.ib_usd);
  let ibEstP = null, ibEstU = null;
  ss.getSheetByName('Cuentas al d\u00eda').getRange('A2:D14').getValues().forEach(r => { const l = String(r[0]).toLowerCase();
    if (l.indexOf('interbank') === 0 && l.indexOf('soles') >= 0) ibEstP = Number(r[3]) || 0;
    if (l.indexOf('interbank') === 0 && l.indexOf('d\u00f3lares') >= 0) ibEstU = (Number(r[3]) || 0) / tc; });
  const okP = s.ib_pen !== '' && s.ib_pen != null && ibP >= 0, okU = s.ib_usd !== '' && s.ib_usd != null && ibU >= 0;
  vu.getRange('B4:C4').setValues([[okP ? ibP : (ibEstP || 0), (okP ? 'Confirmado ' : 'Estimado (no confirmado) al corte del ') + stamp + ' (corte semanal desde la app)']]);
  vu.getRange('B5:C5').setValues([[okU ? ibU : Math.round((ibEstU || 0) * 100) / 100, (okU ? 'Confirmado ' : 'Estimado (no confirmado) al corte del ') + stamp + ' (corte semanal desde la app)']]);
  SpreadsheetApp.flush();
  return { ok: true, fila: f, corte: ultimoCorte_(), anterior: { patLiq: prev[13], patTotal: prev[15] } };
}

// ───────────────────────── App «Flexiones 2027» (hojas «Flexiones» y «_flexiones») ─────────────────────────
// Reto: el día n del año tocan n flexiones. Todo se acumula: lo que sobra adelanta los días siguientes.
const FLEX = { AJ: { a1: true, h1: '18:00', a2: true, h2: '21:30', a3: true }, URL: 'https://zapatamatias0105-ops.github.io/flexiones/' };

function hojaFlex_(ss, amigo) {
  const nombre = amigo ? 'Flexiones amigo' : 'Flexiones';
  let h = ss.getSheetByName(nombre);
  if (!h) { h = ss.insertSheet(nombre); h.getRange('A:E').setNumberFormat('@'); h.appendRow(['Id', 'Fecha', 'Cantidad', 'Marca de tiempo', 'Ejercicio']); h.setFrozenRows(1); }
  return h;
}
function confFlex_(ss) {
  let h = ss.getSheetByName('_flexiones');
  if (!h) { h = ss.insertSheet('_flexiones'); h.getRange('A1').setValue('{}'); h.hideSheet(); }
  let o = {}; try { o = JSON.parse(h.getRange('A1').getValue()) || {}; } catch (e) {}
  return { h: h, o: o, aj: Object.assign({}, FLEX.AJ, o.aj || {}) };
}
function filasFlex_(h) {
  const n = h.getLastRow();
  return n > 1 ? h.getRange(2, 1, n - 1, 5).getDisplayValues().filter(r => r[0]) : [];
}
// Reto de a dos: en la configuración, duo = { c: código de invitación, yo: nombre del dueño, am: nombre del amigo }
function esInvitadoFlex_(c) {
  if (typeof c !== 'string' || !/^[0-9a-f]{64}$/.test(c)) return false;
  const duo = confFlex_(SpreadsheetApp.getActive()).o.duo;
  return !!(duo && duo.c && duo.c === c);
}
function porDiaFlex_(h) {
  const o = {};
  filasFlex_(h).forEach(r => { o[r[1]] = (o[r[1]] || 0) + (Number(r[2]) || 0); });
  return o;
}
function flexiones_(d, invitado) {
  const ss = SpreadsheetApp.getActive(), h = hojaFlex_(ss, invitado), cf = confFlex_(ss);
  // Versiones de prueba: la app envía su número; al subir, el progreso empieza de cero.
  // Una copia antigua de la app (con un número menor) se rechaza para que no mezcle datos.
  const pr = Number(d.prueba) || 0, act = Number(cf.o.prueba) || 0;
  if (pr < act) return { error: 'version' };
  if (pr > act) {
    if (invitado) return { error: 'espera' }; // solo el dueño puede reiniciar el progreso
    [h, ss.getSheetByName('Flexiones amigo')].forEach(x => {
      const n = x ? x.getLastRow() : 0;
      if (n > 1) x.getRange(2, 1, n - 1, 5).clearContent();
    });
    cf.o.prueba = pr; delete cf.o.u1; delete cf.o.u2; delete cf.o.u3;
    cf.h.getRange('A1').setValue(JSON.stringify(cf.o));
  }
  const guarda = () => cf.h.getRange('A1').setValue(JSON.stringify(cf.o));
  if (d.nombre != null) {
    const nom = String(d.nombre).replace(/[<>\u0000-\u001f]/g, '').trim().slice(0, 20);
    if (!nom) return { error: 'nombre inválido' };
    cf.o.duo = cf.o.duo || {}; cf.o.duo[invitado ? 'am' : 'yo'] = nom; guarda();
  }
  if (d.invitar && !invitado) {
    cf.o.duo = cf.o.duo || {};
    // «nueva» anula la invitación anterior; lo que el amigo ya registró se conserva
    if (!cf.o.duo.c || d.invitar === 'nueva') cf.o.duo.c = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').toLowerCase();
    guarda();
  }
  if (d.ajustes && !invitado) {
    const a = d.ajustes, hora = x => /^([01]\d|2[0-3]):[0-5]\d$/.test(x);
    if (!hora(a.h1) || !hora(a.h2)) return { error: 'hora inválida' };
    cf.o.aj = cf.aj = { a1: !!a.a1, h1: a.h1, a2: !!a.a2, h2: a.h2, a3: !!a.a3 };
    cf.h.getRange('A1').setValue(JSON.stringify(cf.o));
  }
  let filas = filasFlex_(h);
  if (Array.isArray(d.ops) && d.ops.length) {
    if (d.ops.length > 500) return { error: 'demasiados cambios' };
    const mapa = new Map(filas.map(r => [r[0], r])), antes = h.getLastRow();
    for (let i = 0; i < d.ops.length; i++) {
      const o = d.ops[i] || {}, id = String(o.id || '');
      if (!/^[a-z0-9]{6,40}$/.test(id)) return { error: 'id inválido' };
      if (o.x) { mapa.delete(id); continue; }
      if (!/^2027-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.test(o.d) || !(Number.isInteger(o.n) && o.n > 0 && o.n < 10000)) return { error: 'tanda inválida' };
      mapa.set(id, [id, o.d, String(o.n), String(Number(o.t) || 0), 'flexiones']);
    }
    filas = Array.from(mapa.values());
    // Primero se escribe y después se limpia lo que sobre: nunca queda la hoja vacía a medio camino
    if (filas.length) h.getRange(2, 1, filas.length, 5).setNumberFormat('@').setValues(filas);
    if (antes > filas.length + 1) h.getRange(filas.length + 2, 1, antes - filas.length - 1, 5).clearContent();
  }
  const series = {};
  filas.forEach(r => { series[r[0]] = { d: r[1], n: Number(r[2]), t: Number(r[3]) }; });
  const u = cf.o.duo || {}, hOtro = ss.getSheetByName(invitado ? 'Flexiones' : 'Flexiones amigo');
  const duo = { activo: !!u.c, yo: (invitado ? u.am : u.yo) || '', otro: (invitado ? u.yo : u.am) || '', unido: !!(invitado || u.am), dias: u.c && hOtro ? porDiaFlex_(hOtro) : {} };
  if (!invitado && u.c) duo.codigo = u.c;
  return invitado ? { ok: true, series: series, duo: duo } : { ok: true, series: series, ajustes: cf.aj, duo: duo };
}

function avisosFlexiones_(ss) {
  const h = ss.getSheetByName('Flexiones');
  if (!h) return;
  const ahora = new Date(), f = fechaLima_(ahora, 'yyyy-MM-dd'), hm = fechaLima_(ahora, 'HH:mm');
  if (f.slice(0, 4) !== '2027') return;
  const cf = confFlex_(ss), a = cf.aj, o = cf.o;
  const toca1 = a.a1 && hm >= a.h1 && o.u1 !== f, toca2 = a.a2 && hm >= a.h2 && o.u2 !== f;
  const domingo = fechaLima_(ahora, 'u') === '7', toca3 = a.a3 && domingo && hm >= '20:00' && o.u3 !== f;
  if (!toca1 && !toca2 && !toca3) return;
  const T = n => n * (n + 1) / 2, dia = s => Math.round((Date.parse(s + 'T00:00:00Z') - Date.parse('2026-12-31T00:00:00Z')) / 864e5);
  const filas = filasFlex_(h).map(r => [dia(r[1]), Number(r[2]) || 0]);
  const n = dia(f), total = filas.reduce((s, r) => s + r[1], 0), falta = T(n) - total;
  const cub = Math.min(365, Math.floor((Math.sqrt(8 * total + 1) - 1) / 2 + 1e-9));
  const hoy = filas.filter(r => r[0] === n).reduce((s, r) => s + r[1], 0);
  const pct = x => (Math.round(x * 1000) / 10) + ' %', pie = '\n\nAnotar: ' + FLEX.URL + '\n\nJ.A.R.V.I.S.';
  // La marca se guarda antes de enviar: es preferible perder un aviso que repetirlo cada 5 minutos
  if (toca1) o.u1 = f; if (toca2) o.u2 = o.u1 = f; if (toca3) o.u3 = f;
  cf.h.getRange('A1').setValue(JSON.stringify(o));
  if ((toca1 || toca2) && falta > 0) {
    const fl = falta === 1 ? 'falta 1 flexión' : 'faltan ' + falta + ' flexiones';
    const atraso = falta > n ? ' Incluye ' + (falta - n) + ' de días anteriores.' : '';
    aviso_(ss, toca2 ? 2 : 1, (toca2 ? 'Último aviso: ' : 'Flexiones: ') + fl + ' · día ' + n,
      'Señor:\n\nPara estar al día ' + fl + '. La meta de hoy es ' + n + ' y lleva ' + hoy + ' hechas hoy.' + atraso + pie);
  }
  if (toca3) {
    const s = filas.filter(r => r[0] > n - 7 && r[0] <= n).reduce((x, r) => x + r[1], 0), v = cub - n;
    aviso_(ss, 1, 'Flexiones: resumen semanal · día ' + n,
      'Señor:\n\nEsta semana hizo ' + s + ' flexiones. Lleva ' + total + ' en total, el ' + pct(total / 66795) + ' del objetivo del año. ' +
      (v > 0 ? 'Tiene ' + v + (v === 1 ? ' día' : ' días') + ' de ventaja.' : v === 0 ? 'Está exactamente al día.' : 'Tiene ' + (-v) + (v === -1 ? ' día' : ' días') + ' por cubrir.') +
      (n < 365 ? '\n\nLos próximos 7 días suman ' + (T(Math.min(365, n + 7)) - T(n)) + '.' : '') + pie);
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

return {
  version: '2027-01-02.1',
  doPost: doPost_,
  doGet: doGet_,
  procesarTodo: procesarTodo_,
  probarLectura: probarLectura_,
  alertas: function () { return alertas_(SpreadsheetApp.getActive()); },
  probarAviso: function () { aviso_(SpreadsheetApp.getActive(), 3, 'Prueba de aviso · App Patrimonio', 'Señor:\n\nSi lee esto en el celular, los avisos funcionan correctamente.\n\nJ.A.R.V.I.S.'); }
};
