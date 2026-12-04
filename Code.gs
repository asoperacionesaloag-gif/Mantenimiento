/**
 * App de mantenimiento AVCORP ECOPLUS – servidor (Google Apps Script)
 * Va pegado en la hoja "app mantenimiento" > Extensiones > Apps Script.
 * Antes de publicar, ejecutar una vez la función "configurar".
 */
const SAL = 'avcorp-mnt-2026';           // debe ser igual a SAL en config.js de la app
const TZ = 'America/Guayaquil';
const SS = SpreadsheetApp.openById('1WzA3H6gdc51DQ5nVjEI5y1BKdlFonURqAcNRuQlNDEM');
const hoja = n => SS.getSheetByName(n);

/* ---------- utilidades ---------- */
function hashPin(pin) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, SAL + String(pin).trim(), Utilities.Charset.UTF_8);
  return b.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
}
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function fecha(s) { if (!s) return ''; const p = String(s).split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
function fmt(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : (d || ''); }
function carpeta() {
  const c = hoja('INICIO').getRange('B6'); let id = c.getValue();
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('App mantenimiento – fotos y firmas'); c.setValue(f.getId()); return f;
}
function guardarImagen(dataUrl, nombre) {
  if (!dataUrl) return '';
  const m = String(dataUrl).match(/^data:(image\/\w+);base64,(.*)$/);
  if (!m) return '';
  const ext = m[1] === 'image/png' ? '.png' : '.jpg';
  return carpeta().createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], nombre + ext)).getUrl();
}
function siguiente(celda, prefijo) {
  const c = hoja('INICIO').getRange(celda); const n = (Number(c.getValue()) || 0) + 1; c.setValue(n);
  return prefijo + ('000' + n).slice(-4);
}
function existe(nombreHoja, col, valor) {
  const sh = hoja(nombreHoja); const last = sh.getLastRow(); if (last < 2) return 0;
  const v = sh.getRange(2, col, last - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === String(valor)) return i + 2;
  return 0;
}
function usuarios() {
  const v = hoja('USUARIOS').getDataRange().getValues().slice(1);
  return v.filter(r => r[0] !== '' && r[1] && String(r[4]).toUpperCase() !== 'NO')
          .map(r => ({ h: hashPin(r[0]), nombre: r[1], rol: r[2], equipos: String(r[3] || '').split(',').map(s => s.trim()).filter(String) }));
}
function usuarioPorHash(h) { return usuarios().find(u => u.h === h); }

/* ---------- datos que descarga la app ---------- */
function datosApp(u) {
  const eq = hoja('EQUIPOS').getDataRange().getValues().slice(1)
    .filter(r => r[0] && String(r[11]).toUpperCase() !== 'NO')
    .map(r => ({ codigo: String(r[0]), desc: r[1], tipo: r[2], grupo: r[3], ubic: r[4], resp: r[5], control: r[6] }));
  const plan = hoja('PLAN').getRange(2, 1, 59, 14).getDisplayValues().filter(r => r[0])
    .map(r => ({ equipo: r[0], control: r[3], ultimo: r[5], proximo: r[7], lectura: r[8], fechaLect: r[9], faltan: r[10], estado: r[11] }));
  const ot = hoja('OT').getDataRange().getValues().slice(1).filter(r => r[19] === 'Abierta')
    .map(r => ({ id: r[0], num: r[1], fecha: fmt(r[2]), equipo: r[3], tipo: r[5], lectura: r[7], detalle: r[8], repuestos: r[12], tecnico: r[16] }));
  const vv = hoja('VALES').getDataRange().getValues().slice(1).filter(r => r[9] === 'Solicitado');
  const vales = {};
  vv.forEach(r => { const k = r[1]; vales[k] = vales[k] || { num: k, fecha: fmt(r[2]), ot: r[3], equipo: r[4], solicita: r[8], items: [] }; vales[k].items.push({ insumo: r[5], cantidad: r[6], unidad: r[7] }); });
  const kits = hoja('KITS').getDataRange().getValues().slice(1).filter(r => r[0] && r[2])
    .map(r => ({ equipo: r[0], servicio: r[1], insumo: r[2], cantidad: r[3], unidad: r[4] }));
  const extra = datosPersonal(u);
  return Object.assign({ equipos: eq, plan: plan, otAbiertas: ot, valesPendientes: Object.values(vales), kits: kits, actualizado: Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm') }, extra);
}

/* ---------- GET: ingreso con PIN y descarga de datos ---------- */
function doGet(e) {
  const p = e.parameter || {};
  if (p.a === 'ping') return json({ ok: true });
  const u = usuarioPorHash(p.h || '');
  if (!u) return json({ ok: false, error: 'PIN no válido o usuario inactivo' });
  return json({ ok: true, usuario: u, datos: datosApp(u) });
}

/* ---------- POST: registros enviados desde el celular ---------- */
function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'Datos ilegibles' }); }
  const u = usuarioPorHash(body.h || '');
  if (!u) return json({ ok: false, error: 'PIN no válido o usuario inactivo' });
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const r = body.rec; const ahora = new Date();
    switch (r.tipo) {
      case 'OT': return json(guardarOT(r, u, ahora));
      case 'CIERRE': return json(cerrarOT(r, u, ahora));
      case 'ENTREGA': return json(entregarVale(r, u, ahora));
      case 'CHECK': return json(guardarCheck(r, u, ahora));
      case 'LECTURA': return json(guardarLectura(r, u, ahora));
      case 'SOLICITUD': return json(guardarSolicitud(r, u, ahora));
      case 'SOL_DESCARTAR': return json(descartarSolicitud(r, u, ahora));
      case 'TAREA_NUEVA': return json(nuevaTarea(r, u, ahora));
      case 'TAREA_FIN': return json(cerrarTarea(r, u, ahora));
      case 'TAREA_EXTRA': return json(tareaExtra(r, u, ahora));
    }
    return json({ ok: false, error: 'Tipo de registro desconocido' });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally { lock.releaseLock(); }
}

function guardarOT(r, u, ahora) {
  const fila = existe('OT', 1, r.id);
  if (fila) return { ok: true, id: r.id, num: hoja('OT').getRange(fila, 2).getValue(), repetido: true };
  const num = siguiente('B7', 'OT-');
  const fotos = (r.fotos || []).map((f, i) => guardarImagen(f, num + '_foto' + (i + 1))).filter(String).join('\n');
  const firma = guardarImagen(r.firma, num + '_firma_tecnico');
  const residuos = (r.residuos || []).map(x => x.tipo + (x.cantidad ? ': ' + x.cantidad + ' ' + (x.unidad || '') : '')).join('; ');
  const repuestos = (r.items || []).map(x => x.cantidad + ' ' + x.unidad + ' ' + x.insumo).join('; ');
  hoja('OT').appendRow([r.id, num, fecha(r.fecha), r.equipo, r.grupo, r.trabajo, r.origen, Number(r.lectura) || '', r.detalle,
    (r.realizados || []).join('; '), r.noRealizados || '', r.motivo || '', repuestos, residuos, r.realizadoEn || '', Number(r.costo) || '',
    u.nombre, firma, fotos, 'Abierta', '', '', '', '', ahora, u.nombre]);
  if (Number(r.lectura)) hoja('LECTURAS').appendRow([fecha(r.fecha), r.equipo, Number(r.lectura), 'Orden de trabajo ' + num, u.nombre, r.id]);
  let vale = '';
  if ((r.items || []).length) {
    vale = siguiente('B8', 'V-');
    r.items.forEach(x => hoja('VALES').appendRow([r.id + '-' + x.insumo, vale, fecha(r.fecha), num, r.equipo, x.insumo, Number(x.cantidad) || x.cantidad, x.unidad, u.nombre, 'Solicitado', '', '', '', ahora]));
  }
  return { ok: true, id: r.id, num: num, vale: vale };
}

function cerrarOT(r, u, ahora) {
  const fila = existe('OT', 1, r.otId);
  if (!fila) return { ok: false, error: 'No se encontró la orden ' + (r.otNum || r.otId) };
  const sh = hoja('OT');
  if (sh.getRange(fila, 20).getValue() === 'Cerrada') return { ok: true, id: r.id, repetido: true };
  const num = sh.getRange(fila, 2).getValue();
  const firma = guardarImagen(r.firma, num + '_firma_cierre');
  sh.getRange(fila, 20, 1, 5).setValues([['Cerrada', fecha(r.fecha), u.nombre, firma, r.obs || '']]);
  return { ok: true, id: r.id, num: num };
}

function entregarVale(r, u, ahora) {
  const sh = hoja('VALES'); const last = sh.getLastRow(); if (last < 2) return { ok: false, error: 'No hay vales' };
  const v = sh.getRange(2, 1, last - 1, 14).getValues(); let n = 0; let firma = '';
  for (let i = 0; i < v.length; i++) {
    if (v[i][1] === r.vale && v[i][9] === 'Solicitado') {
      if (!firma) firma = guardarImagen(r.firma, r.vale + '_firma_entrega');
      sh.getRange(i + 2, 10, 1, 4).setValues([['Entregado', u.nombre, fecha(r.fecha), firma]]); n++;
    }
  }
  return { ok: true, id: r.id, num: r.vale, filas: n };
}

function guardarCheck(r, u, ahora) {
  if (existe('CHECKLIST', 1, r.id)) return { ok: true, id: r.id, repetido: true };
  const fotos = (r.fotos || []).map((f, i) => guardarImagen(f, 'CL_' + r.placa + '_' + r.fecha + '_' + (i + 1))).filter(String).join('\n');
  const firma = guardarImagen(r.firma, 'CL_' + r.placa + '_' + r.fecha + '_firma');
  hoja('CHECKLIST').appendRow([r.id, fecha(r.fecha), r.placa, u.nombre, Number(r.km) || ''].concat(r.items).concat([(r.fallas || []).join('; '), r.obs || '', fotos, firma, ahora]));
  if (Number(r.km)) hoja('LECTURAS').appendRow([fecha(r.fecha), r.placa, Number(r.km), 'Check list del conductor', u.nombre, r.id]);
  return { ok: true, id: r.id };
}

function guardarLectura(r, u, ahora) {
  if (existe('LECTURAS', 6, r.id)) return { ok: true, id: r.id, repetido: true };
  hoja('LECTURAS').appendRow([fecha(r.fecha), r.equipo, Number(r.lectura), 'Lectura registrada en la app', u.nombre, r.id]);
  return { ok: true, id: r.id };
}

/* ---------- ejecutar una vez ---------- */
function configurar() {
  const f = carpeta();
  Logger.log('Hoja: ' + SS.getName());
  Logger.log('Carpeta lista: ' + f.getName() + ' -> ' + f.getUrl());
}


/* ================= PERSONAL TÉCNICO: solicitudes, tareas y cronograma ================= */
const ROLES_TECNICOS = ['Técnico', 'Jefe de mantenimiento', 'Supervisor de mantenimiento'];
const ROLES_PLANIFICAN = ['Administrador', 'Jefe de mantenimiento', 'Supervisor de mantenimiento'];
function lunes(d) { const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); const w = (x.getDay() + 6) % 7; x.setDate(x.getDate() - w); return x; }
function columna(nombreHoja, letraCol, desde) {
  const sh = hoja(nombreHoja); const last = sh.getLastRow(); if (last < desde) return [];
  return sh.getRange(letraCol + desde + ':' + letraCol + last).getValues().map(r => r[0]).filter(v => v !== '');
}
function datosPersonal(u) {
  const us = hoja('USUARIOS').getDataRange().getValues().slice(1).filter(r => r[1] && String(r[4]).toUpperCase() !== 'NO');
  const tecnicos = us.filter(r => ROLES_TECNICOS.indexOf(r[2]) >= 0).map(r => r[1]);
  const planificadores = us.filter(r => ROLES_PLANIFICAN.indexOf(r[2]) >= 0).map(r => r[1]);
  const listas = { lugares: columna('LISTAS', 'I', 2), tipos: columna('LISTAS', 'J', 2), motivos: columna('LISTAS', 'K', 2) };
  const ini = hoja('INICIO'); const jornada = Number(ini.getRange('E4').getValue()) || 8;
  const desde = lunes(new Date()); desde.setDate(desde.getDate() - 7);
  const planifica = u && ROLES_PLANIFICAN.indexOf(u.rol) >= 0;
  const tareas = hoja('TAREAS').getDataRange().getValues().slice(1).filter(r => r[0] && (
      (r[12] === 'Pendiente') || (r[12] === 'No terminada' && String(r[19]).indexOf('Replanificada') !== 0) || (r[2] instanceof Date && r[2] >= desde)))
    .filter(r => planifica || (u && r[4] === u.nombre))
    .map(r => ({ id: r[0], num: r[1], semana: fmt(r[2]), fecha: fmt(r[3]), tecnico: r[4], tipo: r[5], lugar: r[6], desc: r[7], horasEst: r[8], prioridad: r[9],
                 origen: r[10], asignada: r[11], estado: r[12], horas: r[13], motivo: r[14], cierre: fmt(r[17]), ref: r[19], equipo: r[20] }));
  const solicitudes = planifica ? hoja('SOLICITUDES').getDataRange().getValues().slice(1).filter(r => r[0] && r[10] === 'Pendiente')
    .map(r => ({ id: r[0], num: r[1], fecha: fmt(r[2]), por: r[3], lugar: r[4], equipo: r[5], desc: r[6], tipo: r[7], prioridad: r[8] })) : [];
  return { tecnicos: tecnicos, planificadores: planificadores, listas: listas, jornada: jornada, tareas: tareas, solicitudes: solicitudes };
}
function guardarSolicitud(r, u, ahora) {
  if (existe('SOLICITUDES', 1, r.id)) return { ok: true, id: r.id, repetido: true };
  const num = siguiente('E7', 'S-');
  const fotos = (r.fotos || []).map((f, i) => guardarImagen(f, num + '_foto' + (i + 1))).filter(String).join('\n');
  hoja('SOLICITUDES').appendRow([r.id, num, fecha(r.fecha), u.nombre, r.lugar || '', r.equipo || '', r.desc || '', r.trabajo || '', r.prioridad || 'Normal', fotos, 'Pendiente', '', ahora]);
  return { ok: true, id: r.id, num: num };
}
function descartarSolicitud(r, u, ahora) {
  const f = existe('SOLICITUDES', 1, r.solId); if (!f) return { ok: true, id: r.id };
  hoja('SOLICITUDES').getRange(f, 11, 1, 2).setValues([['Descartada', 'Descartada por ' + u.nombre]]);
  return { ok: true, id: r.id };
}
function nuevaTarea(r, u, ahora) {
  const sh = hoja('TAREAS'); const fila = existe('TAREAS', 1, r.id);
  if (fila) return { ok: true, id: r.id, num: sh.getRange(fila, 2).getValue(), repetido: true };
  const num = siguiente('E6', 'T-'); const f = fecha(r.fecha);
  let origen = r.origen || 'Planificada', ref = '';
  if (r.solicitudId) {
    const fs = existe('SOLICITUDES', 1, r.solicitudId);
    if (fs) { const s = hoja('SOLICITUDES'); const sn = s.getRange(fs, 2).getValue(); origen = 'Solicitud ' + sn; ref = sn;
      const prev = s.getRange(fs, 12).getValue(); s.getRange(fs, 11, 1, 2).setValues([['Planificada', prev ? prev + ', ' + num : num]]); }
  }
  if (r.deTareaId) {
    const ft = existe('TAREAS', 1, r.deTareaId);
    if (ft) { const prevNum = sh.getRange(ft, 2).getValue(); const prevRef = String(sh.getRange(ft, 20).getValue()); if (prevRef.indexOf('S-') === 0) ref = prevRef; origen = 'Replanificada de ' + prevNum; sh.getRange(ft, 20).setValue('Replanificada en ' + num); }
  }
  sh.appendRow([r.id, num, lunes(f), f, r.tecnico, r.trabajo, r.lugar, r.desc, Number(r.horas) || '', r.prioridad || 'Normal', origen, u.nombre, 'Pendiente', '', '', '', '', '', ahora, ref, r.equipo || '']);
  return { ok: true, id: r.id, num: num };
}
function cerrarTarea(r, u, ahora) {
  const sh = hoja('TAREAS'); const f = existe('TAREAS', 1, r.tareaId);
  if (!f) return { ok: false, error: 'No se encontró la tarea ' + (r.tareaNum || '') };
  const num = sh.getRange(f, 2).getValue();
  const fotos = (r.fotos || []).map((x, i) => guardarImagen(x, num + '_foto' + (i + 1))).filter(String).join('\n');
  sh.getRange(f, 13, 1, 6).setValues([[r.estado, Number(r.horas) || 0, r.motivo || '', r.comentario || '', fotos, fecha(r.fecha)]]);
  const ref = sh.getRange(f, 20).getValue();
  if (r.estado === 'Terminada' && ref) { const fs = existe('SOLICITUDES', 2, ref); if (fs) hoja('SOLICITUDES').getRange(fs, 11).setValue('Terminada'); }
  return { ok: true, id: r.id, num: num };
}
function tareaExtra(r, u, ahora) {
  if (existe('TAREAS', 1, r.id)) return { ok: true, id: r.id, repetido: true };
  const num = siguiente('E6', 'T-'); const f = fecha(r.fecha);
  const fotos = (r.fotos || []).map((x, i) => guardarImagen(x, num + '_foto' + (i + 1))).filter(String).join('\n');
  hoja('TAREAS').appendRow([r.id, num, lunes(f), f, u.nombre, r.trabajo, r.lugar, r.desc, '', '', 'No planificada', r.pedidoPor || '', 'Terminada', Number(r.horas) || 0, '', r.comentario || '', fotos, f, ahora, '', '']);
  return { ok: true, id: r.id, num: num };
}
