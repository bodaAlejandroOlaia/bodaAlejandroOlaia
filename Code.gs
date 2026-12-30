// Web de la boda de Olaia y Alejandro.
// Guarda cada confirmación en la pestaña "Respuestas", recalcula la pestaña "Resumen"
// y manda un correo de aviso con los totales del momento.

// A quién avisar. Si lo dejas vacío, se avisa a la cuenta dueña de la hoja.
// Para varias personas, separa con comas: 'alejandro@ejemplo.com,olaia@ejemplo.com'
const AVISAR_A = '';

const SHEET_NAME = 'Respuestas';
const SUMMARY_NAME = 'Resumen';
const GUESTS_NAME = 'Invitados';
const SONGS_NAME = 'Canciones';
const RANK_NAME = 'Canciones · resumen';
const MENUS = {normal: 'Normal', vegetariano: 'Vegetariano', infantil: 'Infantil', embarazada: 'Embarazada'}; // Las dos últimas solo se conservan para respuestas históricas.
const MENUS_NUEVOS = ['normal','vegetariano'];
const MAX_CANCIONES = 3;
const HEADERS = ['Fecha', 'Nombre', 'Asistencia', 'Autobús a la iglesia', 'Origen autobús', 'Su menú', 'Con',
                 'Acompañantes', 'Total personas', 'Adultos', 'Niños', 'Menú normal', 'Menú vegetariano',
                 'Menú infantil', 'Menú embarazada', 'Alergias', 'Mensaje', 'Recordatorio', 'Correo electrónico', 'Idioma', 'Nombre de pila', 'Recordatorio enviado', 'Canciones JSON', 'Recibo'];
// Orígenes libres hasta que se confirmen las paradas de esta boda.
const ORIGENES = ['Bermeo','Bilbao']; // Salidas provisionales; sincronizar con BUS_ORIGINS en el HTML.
const COL = Object.fromEntries(HEADERS.map((h, i) => [h, i]));

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let token = '', guardado = false;
  try {
    if(!e || !e.postData || e.postData.contents.length>40000) throw new Error('Solicitud inválida');
    const d = JSON.parse(e.postData.contents);
    token = String(d.recibo || '');
    if (!/^[a-f0-9]{32}$/.test(token)) throw new Error('Recibo inválido: actualiza la invitación');

    // Campo trampa: si viene relleno, es un bot
    if (d.web) return ok();
    if(CacheService.getScriptCache().get('rsvp:'+token)==='ok') return ok();

    if (!['Sí','No'].includes(d.asistencia)) throw new Error('Asistencia inválida');
    const si = d.asistencia === 'Sí';
    const principal = validarNombre(d.nombre_partes);
    const acompanantes = si ? d.acompanantes_detalle : [];
    if (!Array.isArray(acompanantes) || acompanantes.length > 1) throw new Error('Acompañantes inválidos');
    if (si && !['Solo/a','Acompañado/a'].includes(d.con)) throw new Error('Grupo inválido');
    if (si && ((d.con === 'Solo/a') !== (acompanantes.length === 0))) throw new Error('Grupo incoherente');
    if (si && !['Sí','No'].includes(d.autobus_iglesia)) throw new Error('Autobús inválido');
    const bus = si && d.autobus_iglesia === 'Sí';
    const origen = String(d.origen_autobus || '').trim();
    if (bus && (!origen || origen.length>100 || (ORIGENES.length && !ORIGENES.includes(origen)))) throw new Error('Origen inválido');
    const canciones = validarCanciones(si ? (d.canciones || []) : []);
    const personas = si ? [{nombre: principal.completo, menu: validarMenu(d.su_menu)},
      ...acompanantes.map(p => ({nombre: validarNombre(p).completo, menu: validarMenu(p.menu)}))] : [];
    if (new Set(personas.map(p => clave(p.nombre))).size !== personas.length) throw new Error('Nombre repetido en el grupo');
    const cnt = m => personas.filter(p => p.menu === m).length;
    const recordatorio = si && d.recordatorio === true;
    const correo = recordatorio ? String(d.correo || '').trim() : '';
    if (recordatorio && !correoValido(correo)) throw new Error('Correo inválido');
    const f = {
      nombre: clean(principal.completo),
      asistencia: si ? 'Sí' : 'No',
      autobus: si ? (bus ? 'Sí' : 'No') : '',
      origen: bus ? clean(origen,100) : '',
      su_menu: si ? d.su_menu : '',
      con: si ? d.con : '',
      acompanantes: si ? clean(personas.slice(1).map(p => p.nombre + ' (' + p.menu + ')').join(', '), 6500) : '',
      total: personas.length,
      adultos: personas.length - cnt('infantil'),
      ninos: cnt('infantil'),
      normal: cnt('normal'),
      vegetariano: cnt('vegetariano'),
      infantil: cnt('infantil'),
      embarazada: cnt('embarazada'),
      alergias: si ? clean(d.alergias) : '',
      mensaje: clean(d.mensaje),
      canciones: canciones,
      recordatorio: recordatorio ? 'Sí' : 'No',
      correo: clean(correo),
      idioma: d.idioma === 'eu' ? 'eu' : 'es',
      nombrePila: clean(principal.nombre)
    };

    const sh = hojaRespuestas();
    if(sh.getLastRow()>1 && sh.getRange(2,COL['Recibo']+1,sh.getLastRow()-1,1).createTextFinder(token).matchEntireCell(true).findNext()){guardado=true;CacheService.getScriptCache().put('rsvp:'+token,'ok',600);return ok();}
    sh.appendRow([new Date(), f.nombre, f.asistencia, f.autobus, f.origen, f.su_menu, f.con, f.acompanantes,
                  f.total, f.adultos, f.ninos, f.normal, f.vegetariano, f.infantil, f.embarazada,
                  f.alergias, f.mensaje, f.recordatorio, f.correo, f.idioma, f.nombrePila, '', JSON.stringify(f.canciones), token]);

    guardado = true;
    CacheService.getScriptCache().put('rsvp:'+token, 'ok', 600);
    // Guardar primero: un fallo de resumen o aviso no invalida una respuesta ya registrada.
    try { const r = actualizarResumen(); avisar(f,r); } catch (err) { console.error(err); }
    return ok();
  } catch (err) {
    if (!guardado && /^[a-f0-9]{32}$/.test(token)) {
      try { CacheService.getScriptCache().put('rsvp:'+token, 'error', 600); } catch (ignored) {}
    }
    console.error(err);
    return ContentService.createTextOutput(JSON.stringify({ok:false})).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// Menú "Boda" en la hoja: recalcular a mano (por ejemplo, después de borrar una fila) o empezar de cero
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Boda')
    .addItem('Configurar hoja y crear pestañas', 'configurarHoja')
    .addItem('Actualizar resumen', 'actualizarResumen')
    .addItem('Activar recordatorio del 22 de abril', 'activarRecordatorio')
    .addItem('Vista previa del correo (castellano)', 'vistaPreviaES')
    .addItem('Vista previa del correo (euskera)', 'vistaPreviaEU')
    .addItem('Enviar prueba a mi correo (castellano)', 'pruebaCorreoES')
    .addItem('Enviar prueba a mi correo (euskera)', 'pruebaCorreoEU')
    .addSeparator()
    .addItem('Borrar todas las respuestas', 'borrarTodo')
    .addToUi();
}

// Deja la hoja a cero: borra las respuestas, la lista de invitados y el resumen. Pide confirmación.
function borrarTodo() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('Borrar todas las respuestas',
    'Se borrarán todas las respuestas, los invitados, canciones y resumen. No se puede deshacer. ¿Seguir?',
    ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  const ss = libroBoda();
  const sh = hojaRespuestas();
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  [GUESTS_NAME, SUMMARY_NAME, SONGS_NAME, RANK_NAME].forEach(n => { const s = ss.getSheetByName(n); if (s) s.clearContents(); });
  actualizarResumen();
}

function hojaRespuestas() {
  const ss = libroBoda();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getMaxColumns() < HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), HEADERS.length - sh.getMaxColumns());
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  const cab = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  if(cab.join('|')!==HEADERS.join('|')) throw new Error('Cabeceras distintas: usa una hoja NUEVA de Olaia y Alejandro, no la hoja de otra boda.');
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  return sh;
}

// Calcula los totales. Si alguien responde dos veces con el mismo nombre, cuenta solo la última.
function calcular() {
  const sh = hojaRespuestas();
  const filas = sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues()
    : [];
  const ultima = new Map();
  filas.forEach(r => { if (String(r[COL['Nombre']]).trim()) ultima.set(clave(r[COL['Nombre']]), r); });
  const R = [...ultima.values()];
  const vienen = R.filter(r => r[COL['Asistencia']] === 'Sí');
  const suma = h => vienen.reduce((a, r) => a + (Number(r[COL[h]]) || 0), 0);
  // Plazas de autobús: cuenta a todo el grupo de quien pide autobús
  const buses = new Map(ORIGENES.map(origen=>[clave(origen),{origen,plazas:0}]));
  vienen.filter(r=>r[COL['Autobús a la iglesia']]==='Sí').forEach(r=>{
    const origen=String(r[COL['Origen autobús']]||'').trim();
    const k=clave(origen); if(!buses.has(k)) buses.set(k,{origen,plazas:0});
    buses.get(k).plazas+=Number(r[COL['Total personas']])||0;
  });
  return {
    respuestas: R.length,
    si: vienen.length,
    no: R.length - vienen.length,
    personas: suma('Total personas'),
    adultos: suma('Adultos'),
    ninos: suma('Niños'),
    normal: suma('Menú normal'),
    vegetariano: suma('Menú vegetariano'),
    infantil: suma('Menú infantil'),
    embarazada: suma('Menú embarazada'),
    buses:[...buses.values()],
    alergias: vienen.filter(r => String(r[COL['Alergias']]).trim()).map(r => [r[COL['Nombre']], r[COL['Alergias']]]),
    mensajes: R.filter(r => String(r[COL['Mensaje']]).trim()).map(r => [r[COL['Nombre']], r[COL['Mensaje']]]),
    duplicadas: filas.length - R.length,
    recordatorios: vienen.filter(r => r[COL['Recordatorio']] === 'Sí' && correoValido(r[COL['Correo electrónico']])).length,
    antiguas: R.filter(r => !r[COL['Nombre de pila']]).map(r=>r[COL['Nombre']]),
    vienen: vienen
  };
}

function actualizarResumen() {
  const ss = libroBoda();
  const sh = ss.getSheetByName(SUMMARY_NAME) || ss.insertSheet(SUMMARY_NAME, 0);

  // "Invitaciones enviadas" se rellena a mano en B2: se conserva al recalcular
  const inv = sh.getLastRow() >= 2 ? sh.getRange('B2').getValue() : '';
  const r = calcular();
  r.invitaciones = Number(inv) || 0;

  const filas = [
    ['Resumen de la boda', ''],
    ['Invitaciones enviadas (rellenar a mano)', inv === '' ? '' : inv],
    ['Respuestas recibidas', r.respuestas],
    ['Pendientes de responder', r.invitaciones ? Math.max(r.invitaciones - r.respuestas, 0) : '—'],
    ['Respuestas "sí"', r.si],
    ['Respuestas "no"', r.no],
    ['', ''],
    ['Personas que vienen', r.personas],
    ...(r.ninos ? [['Adultos (según menú)', r.adultos], ['Niños (según menú antiguo)', r.ninos]] : []),
    ['', ''],
    ['Menú normal', r.normal],
    ['Menú vegetariano', r.vegetariano],
    ...(r.infantil ? [['Menú infantil (anterior)', r.infantil]] : []),
    ...(r.embarazada ? [['Menú embarazada (anterior)', r.embarazada]] : []),
    ['', ''],
    ['Autobús a la iglesia (personas)', ''],
    ...r.buses.map(b=>[clean(b.origen,100),b.plazas]),
    ['Total plazas',r.buses.reduce((a,b)=>a+b.plazas,0)],
    ['', ''],
    ['Alergias e intolerancias', '']
  ];
  // clean() otra vez: al leer la hoja se pierde la protección contra fórmulas
  r.alergias.forEach(([nom, txt]) => filas.push([clean(nom), clean(txt)]));
  if (!r.alergias.length) filas.push(['(ninguna)', '']);
  filas.push(['', ''], ['Mensajes de los invitados', '']);
  r.mensajes.forEach(([nom, txt]) => filas.push([clean(nom), clean(txt)]));
  if (!r.mensajes.length) filas.push(['(ninguno)', '']);
  filas.push(['', ''], ['Actualizado', new Date()]);
  if (r.duplicadas) filas.push(['Respuestas repetidas ignoradas', r.duplicadas]);
  filas.push(['Recordatorios solicitados', r.recordatorios]);
  // Las inscripciones anteriores pueden tener un solo apellido: no inferimos identidades.
  if (r.antiguas.length) {
    filas.push(['', ''], ['Respuestas antiguas: revisar nombre y apellidos', r.antiguas.length]);
    r.antiguas.forEach(n => filas.push([clean(n), 'Comprobar si coincide con otra respuesta']));
  }
  const grupos = new Map();
  r.vienen.forEach(row => {
    const titular = row[COL['Nombre']];
    const personas = [titular, ...String(row[COL['Acompañantes']] || '').split(', ').filter(Boolean)];
    // Quitar el menú con la expresión completa.
    personas.forEach(n => { const k = clave(String(n).replace(/ \((normal|vegetariano|infantil|embarazada)\)$/, '')); if (!grupos.has(k)) grupos.set(k, []); grupos.get(k).push(titular); });
  });
  const revisar = [...grupos].filter(([,g])=>g.length>1);
  if (revisar.length) {
    filas.push(['',''], ['Coincidencias entre grupos (revisar a mano)', revisar.length]);
    revisar.forEach(([n,g])=>filas.push([clean(n),clean(g.join(' / '))]));
  }

  sh.clearContents();
  if(sh.getMaxRows()<filas.length)sh.insertRowsAfter(sh.getMaxRows(),filas.length-sh.getMaxRows());
  sh.getRange(1, 1, filas.length, 2).setValues(filas);
  sh.getRange('A1').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, filas.length, 1).setFontWeight('bold');
  sh.getRange('B2').setBackground('#fff4c2');
  sh.setColumnWidth(1, 280);
  sh.setColumnWidth(2, 320);
  actualizarInvitados(r.vienen);
  actualizarCanciones(r.vienen);
  return r;
}

// Pestaña "Invitados": una persona por fila, con su menú, quién la ha apuntado y el autobús
function actualizarInvitados(vienen) {
  const ss = libroBoda();
  const sh = ss.getSheetByName(GUESTS_NAME) || ss.insertSheet(GUESTS_NAME, 1);
  const cab = ['Nombre', 'Menú', 'Viene con / apuntado por', 'Autobús a la iglesia', 'Alergias (de su grupo)'];
  const filas = [cab];
  vienen.forEach(r => {
    const quien = String(r[COL['Nombre']]);
    const busTxt = r[COL['Autobús a la iglesia']] === 'Sí' ? 'Sí, desde ' + r[COL['Origen autobús']] : 'No';
    const alergias = String(r[COL['Alergias']] || '');
    filas.push([quien, MENUS[r[COL['Su menú']]] || r[COL['Su menú']], '(ha respondido)', busTxt, alergias]);
    // Acompañantes guardados como "Mikel (normal), Uxue (infantil)"
    String(r[COL['Acompañantes']] || '').split(', ').filter(s => s.trim()).forEach(s => {
      const m = s.match(/^(.*) \((normal|vegetariano|infantil|embarazada)\)$/);
      filas.push([m ? m[1] : s, m ? MENUS[m[2]] : '', quien, busTxt, alergias]);
    });
  });
  if (filas.length === 1) filas.push(['(todavía nadie)', '', '', '', '']);
  sh.clearContents();
  // clean(): al leer la hoja se pierde la protección contra fórmulas
  if(sh.getMaxRows()<filas.length)sh.insertRowsAfter(sh.getMaxRows(),filas.length-sh.getMaxRows());
  sh.getRange(1, 1, filas.length, cab.length).setValues(filas.map((f, i) => i ? f.map(v => clean(v)) : f));

  // Nombres repetidos en rojo: conserva el aviso visual de la versión anterior.
  // Se aplica a personas de grupos distintos; no se elimina ninguna persona automáticamente.
  const claves = filas.map((f, i) => i && f[0] !== '(todavía nadie)' ? clave(f[0]) : '');
  const veces = new Map();
  claves.forEach(k => { if (k) veces.set(k, (veces.get(k) || 0) + 1); });
  const rep = claves.map(k => !!k && veces.get(k) > 1);
  sh.getRange(1, 1, sh.getMaxRows(), cab.length).setBackground(null).setFontColor(null);
  sh.getRange(1, 1, filas.length, cab.length)
    .setBackgrounds(rep.map(r => Array(cab.length).fill(r ? '#f6c9c4' : null)))
    .setFontColors(rep.map(r => Array(cab.length).fill(r ? '#9c1c14' : null)));
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, cab.length).setFontWeight('bold');
  [220, 120, 220, 190, 260].forEach((w, i) => sh.setColumnWidth(i + 1, w));
}

function avisar(f, r) {
  const to = AVISAR_A || Session.getEffectiveUser().getEmail();
  if (!to) return;
  const nombre = f.nombre.replace(/^'/, '');
  const si = f.asistencia === 'Sí';
  const asunto = si
    ? `Olaia y Alejandro: ${nombre} viene (${f.total} ${f.total === 1 ? 'persona' : 'personas'})`
    : `Olaia y Alejandro: ${nombre} no puede venir`;
  const L = [`Nombre: ${nombre}`, `Asistencia: ${f.asistencia}`];
  if (si) {
    L.push(`Autobús a la iglesia: ${f.autobus === 'Sí' ? 'Sí, desde ' + f.origen : 'No'}`);
    L.push(`Su menú: ${f.su_menu}`, `Viene: ${f.con}`);
    if (f.acompanantes) L.push(`Acompañantes: ${f.acompanantes}`);
    L.push(`Total: ${f.total} (normal ${f.normal}, vegetariano ${f.vegetariano})`);
    if (f.recordatorio === 'Sí') L.push('Recordatorio solicitado (' + f.idioma + ')');
    if (f.alergias) L.push(`Alergias: ${f.alergias}`);
  }
  if(f.mensaje) L.push(`Mensaje: ${f.mensaje}`);
  if(f.canciones.length) L.push('Canciones: '+f.canciones.map(c=>c.title+' — '+c.artist).join('; '));
  L.push('', 'Totales hasta ahora',
    `Respuestas: ${r.respuestas}${r.invitaciones ? ` de ${r.invitaciones} invitaciones` : ''} (sí ${r.si}, no ${r.no})`,
    `Personas: ${r.personas}`,
    `Menús: normal ${r.normal}, vegetariano ${r.vegetariano}`+(r.infantil?', infantil (anterior) '+r.infantil:'')+(r.embarazada?', embarazada (anterior) '+r.embarazada:''),
    `Autobús a la iglesia: ${r.buses.map(b=>b.plazas+' desde '+b.origen).join(', ') || '0 plazas'}`,
    '', `Hoja con todo: ${libroBoda().getUrl()}`);
  try {
    MailApp.sendEmail(to, asunto, L.join('\n'));
  } catch (err) {
    // Si falla el correo (p. ej. cupo diario agotado), la fila ya está guardada
    console.error(err);
  }
}

// Nombre normalizado para detectar respuestas repetidas: sin tildes, mayúsculas ni espacios de más
function clave(v) {
  return String(v).replace(/^'/, '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toLowerCase().replace(/\s+/g, ' ').trim();
}

// Recorta el texto y evita que algo como "=..." se interprete como fórmula
function clean(v, limite = 500) {
  const s = String(v == null ? '' : v).slice(0, limite);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function ok() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------------- NUEVAS VALIDACIONES Y RECORDATORIOS ----------------
function validarNombre(p) {
  if (!p || typeof p !== 'object') throw new Error('Faltan nombre y dos apellidos');
  const normalizar = v => String(v || '').normalize('NFC').trim().replace(/\s+/g,' ');
  const valores = ['nombre','apellido1','apellido2'].map(k => normalizar(p[k]));
  if (valores.some(v => v.length > 100 || !/\p{L}/u.test(v) || !/^[\p{L}\p{M} .’'\-]+$/u.test(v))) throw new Error('Nombre o apellidos inválidos');
  return {nombre:valores[0], completo:valores.join(' ')};
}
function validarMenu(m) {
  if (!MENUS_NUEVOS.includes(m)) throw new Error('Menú inválido');
  return m;
}
function correoValido(v) {
  const s = String(v || '').replace(/^'/,'').trim();
  return s.length <= 254 && /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(s);
}
const BODA_TZ = 'Europe/Madrid';
const DIA_RECORDATORIO = '2027-04-22';
const WEB_BODA = ''; // URL de su invitación, si desean incluirla.
const MAPA_IGLESIA = 'https://www.google.com/maps/search/?api=1&query=Parroquia%20de%20Santa%20Mar%C3%ADa%20de%20Getxo%2C%20Andra%20Mari%2C%20Getxo%2C%20Bizkaia%2C%20Espa%C3%B1a';
const MAPA_OLAGORTA = 'https://www.google.com/maps/search/?api=1&query=Olagorta%2C%20Bizkaia%2C%20Espa%C3%B1a';
// Rutas y horarios provisionales; confirmar antes de enviar el recordatorio.
const TRANSPORTE = {
  es:{ida:'Salidas previstas desde Bermeo y Bilbao. Paradas y horarios pendientes de confirmar.',vuelta:'23:00 y 01:00 h (horarios provisionales).'},
  eu:{ida:'Bermeotik eta Bilbotik irtetea aurreikusten da. Geltokiak eta ordutegiak baieztatzeko daude.',vuelta:'23:00 eta 01:00 (behin-behineko ordutegiak).'}
};
// IDs de archivos de Google Drive accesibles por la cuenta que ejecuta Apps Script.
// PNG de los bocetos incluidos en el ZIP; CABECERA es opcional, con Brittany.
const IMAGENES_DRIVE = {iglesia:'',olagorta:'',cabecera:'',alianzas:''};
function configurarHoja(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss)throw new Error('Abre el proyecto vinculado a una hoja NUEVA.');
  PropertiesService.getScriptProperties().setProperty('BODA_SHEET_ID',ss.getId());
  hojaRespuestas(); actualizarResumen();
}
function validarCanciones(list,max=MAX_CANCIONES){
  if(!Array.isArray(list)||list.length>max)throw new Error('Canciones inválidas');
  return list.map(c=>{
    if(!c||typeof c.title!=='string'||typeof c.artist!=='string')throw new Error('Canción inválida');
    const title=c.title.trim(),artist=c.artist.trim();
    if(!title||!artist||title.length>150||artist.length>150)throw new Error('Completa título y artista');
    return {title,artist};
  }).filter((c,i,a)=>a.findIndex(x=>clave(x.title)===clave(c.title)&&clave(x.artist)===clave(c.artist))===i);
}
function leerCanciones(r){
  try{return validarCanciones(JSON.parse(r[COL['Canciones JSON']]||'[]'),10);}catch(e){return [];}
}
function actualizarCanciones(vienen){
  const ss=libroBoda(), sh=ss.getSheetByName(SONGS_NAME)||ss.insertSheet(SONGS_NAME), ranking=ss.getSheetByName(RANK_NAME)||ss.insertSheet(RANK_NAME);
  const fila=[['Invitado','Canción','Artista']], resumen=new Map();
  vienen.forEach(r=>leerCanciones(r).forEach(c=>{
    fila.push([clean(r[COL['Nombre']]),clean(c.title,150),clean(c.artist,150)]);
    const k=JSON.stringify([clave(c.title),clave(c.artist)]);
    if(!resumen.has(k))resumen.set(k,{...c,n:0});
    resumen.get(k).n++;
  }));
  const top=[['Canción','Artista','Peticiones'],...[...resumen.values()].sort((a,b)=>b.n-a.n||a.title.localeCompare(b.title)).map(c=>[clean(c.title,150),clean(c.artist,150),c.n])];
  [[sh,fila],[ranking,top]].forEach(([sheet,rows])=>{
    sheet.clearContents();
    if(sheet.getMaxRows()<rows.length)sheet.insertRowsAfter(sheet.getMaxRows(), rows.length-sheet.getMaxRows());
    sheet.getRange(1,1,rows.length,3).setValues(rows);
    sheet.setFrozenRows(1);sheet.getRange(1,1,1,3).setFontWeight('bold').setBackground('#4a2e1e').setFontColor('#fbf7ee');
    [260,260,200].forEach((w,i)=>sheet.setColumnWidth(i+1,w));
  });
}
function libroBoda() {
  const activo = SpreadsheetApp.getActiveSpreadsheet();
  const id = PropertiesService.getScriptProperties().getProperty('BODA_SHEET_ID');
  if (activo && (!id || activo.getId()===id)) return activo;
  if (!id) throw new Error('Abre la hoja y ejecuta configurarHoja primero');
  return SpreadsheetApp.openById(id);
}
function activarRecordatorio() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Ejecuta esta función desde el proyecto vinculado a la hoja de boda');
  const fecha = new Date('2027-04-22T10:00:00+02:00');
  if (Date.now() >= fecha.getTime()) throw new Error('La fecha programada ya ha pasado');
  configurarHoja();
  // Autoriza MailApp, y muestra el cupo disponible en este momento.
  const cuota = MailApp.getRemainingDailyQuota();
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='enviarRecordatorios').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('enviarRecordatorios').timeBased().at(fecha).create();
  console.log('Recordatorio activado para el 22/4/2027 aproximadamente a las 10:00 (Madrid). Cuota actual: ' + cuota);
}
function enviarRecordatorios() {
  if (Utilities.formatDate(new Date(), BODA_TZ, 'yyyy-MM-dd') !== DIA_RECORDATORIO) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = hojaRespuestas();
    const rows = sh.getLastRow()>1 ? sh.getRange(2,1,sh.getLastRow()-1,HEADERS.length).getValues() : [];
    const ultima = new Map(), enviados = new Set();
    rows.forEach((r,i)=>{
      const key = clave(r[COL['Nombre']]);
      if (!key) return;
      ultima.set(key,{r,fila:i+2});
      if (r[COL['Recordatorio enviado']]) enviados.add(key);
    });
    const media = cargarImagenes();
    let cuota = MailApp.getRemainingDailyQuota(), pendientes = 0;
    const inicio = Date.now();
    for (const [k,{r,fila}] of ultima) {
      if (enviados.has(k) || r[COL['Asistencia']] !== 'Sí' || r[COL['Recordatorio']] !== 'Sí' || !correoValido(r[COL['Correo electrónico']])) continue;
      if (cuota <= 0 || Date.now()-inicio > 240000) { pendientes++; continue; }
      const correo = String(r[COL['Correo electrónico']]).replace(/^'/,'').trim();
      const email = construirCorreo(r[COL['Idioma']], r[COL['Nombre de pila']] || r[COL['Nombre']], r[COL['Autobús a la iglesia']] === 'Sí' ? r[COL['Origen autobús']] : '', media.cid);
      try {
        MailApp.sendEmail({to:correo, subject:email.subject, body:email.body, htmlBody:email.html, name:r[COL['Idioma']]==='eu'?'Olaia eta Alejandro':'Olaia y Alejandro', inlineImages:media.blobs});
        cuota--;
      } catch (e) {
        pendientes++;
        console.error('Fallo al enviar recordatorio en fila '+fila+': '+e.message);
        continue;
      }
      // Tras enviar, anotar la fecha. Si falla el guardado, detener: no reenviar a ciegas.
      sh.getRange(fila, COL['Recordatorio enviado']+1).setValue(new Date());
      SpreadsheetApp.flush();
      enviados.add(k);
    }
    console.log('Recordatorios pendientes: '+pendientes+'; cuota restante: '+cuota);
    // Solo reintentar el mismo día; no se programa ningún correo después de la boda.
    if (pendientes && cuota>0 && Utilities.formatDate(new Date(),BODA_TZ,'HH')<'23') {
      ScriptApp.newTrigger('enviarRecordatorios').timeBased().after(30*60*1000).create();
    }
  } finally { lock.releaseLock(); }
}
function escapeHtml(v) {
  return String(v == null ? '' : v).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}
function cargarImagenes(){
  const blobs={},cid={},preview={};
  // Las imágenes se cargan una vez por lote. No es necesario hacer los archivos públicos.
  Object.keys(IMAGENES_DRIVE).forEach(k=>{
    const id=IMAGENES_DRIVE[k];if(!id)return;
    try{
      const b=DriveApp.getFileById(id).getBlob();
      if(!['image/png','image/jpeg','image/gif'].includes(b.getContentType()))throw new Error('Usa PNG, JPG o GIF');
      blobs[k]=b;cid[k]='cid:'+k;preview[k]='data:'+b.getContentType()+';base64,'+Utilities.base64Encode(b.getBytes());
    }catch(e){console.error('No se pudo cargar imagen '+k+': '+e.message);}
  });
  if(!blobs.alianzas){
    const base64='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';
    blobs.alianzas=Utilities.newBlob(Utilities.base64Decode(base64),'image/png','alianzas.png');
    cid.alianzas='cid:alianzas'; preview.alianzas='data:image/png;base64,'+base64;
  }
  return {blobs,cid,preview};
}
function construirCorreo(idioma,nombre,origen,imagenes){
  const eu=idioma==='eu', h=escapeHtml, lang=eu?'eu':'es', media=imagenes||{};
  const nombrePila=String(nombre||'').replace(/^'/,'').trim();
  const t=eu?{
    subject:'Bihar ezkonduko gara! · Olaia eta Alejandro', pareja:'Olaia eta Alejandro', titulo:'Bihar da egun handia!',
    saludo:'Kaixo, '+nombrePila+'!', intro:'Irrikitan gaude bihar zurekin egun berezi hau ospatzeko. Hona hemen informazio guztia, eskura izan dezazun.',
    fecha:'2027ko apirilaren 23a, ostirala', ceremonia:'Zeremonia', iglesia:'Andra Mari Eliza · Getxo', fiesta:'Bazkaria', despues:'Zeremoniaren ondoren', mapa:'Nola heldu',
    bus:'Autobusa', pedido:o=>'Autobusa eskatu duzu hemendik: '+o+'.', consultar:'Mesedez, baieztatu irteerako lekua eta ordua Olaiarekin edo Alejandrorekin.', ida:'Joateko autobusa', vuelta:'Itzulerako autobusak',
    cierre:'Etorri gozatzeko, dantzatzeko eta ospatzeko gogoz!', despedida:'Bihar arte!', abrazo:'Besarkada bat,', pie:'Mezu oroigarri hau eskatu zenuelako jaso duzu.', web:'Gonbidapena ikusi'
  }:{
    subject:'¡Mañana nos casamos! · Olaia y Alejandro', pareja:'Olaia y Alejandro', titulo:'¡Mañana es el gran día!',
    saludo:'¡Hola, '+nombrePila+'!', intro:'¡Ya no queda nada! Mañana nos casamos y estamos deseando compartir este día tan especial contigo. Te recordamos los lugares y horarios para que tengas toda la información a mano.',
    fecha:'Viernes, 23 de abril de 2027', ceremonia:'La ceremonia', iglesia:'Iglesia de Andra Mari · Getxo', fiesta:'La celebración', despues:'Después de la ceremonia', mapa:'Cómo llegar',
    bus:'Autobuses', pedido:o=>'Has solicitado autobús para tu grupo desde '+o+'.', consultar:'Por favor, confirma el punto y la hora de salida con Olaia o Alejandro.', ida:'Autobús de ida', vuelta:'Autobuses de vuelta',
    cierre:'¡Ven con ganas de disfrutar, bailar y celebrar!', despedida:'¡Nos vemos mañana!', abrazo:'Un abrazo,', pie:'Recibes este mensaje porque solicitaste el recordatorio.', web:'Consultar la invitación'
  };
  const trans=TRANSPORTE[lang], origenRaw=String(origen||'').replace(/^'/,'').trim(), o=eu&&origenRaw==='Bilbao'?'Bilbo':origenRaw;
  const img=(k,alt,w)=>media[k]?'<img src="'+h(media[k])+'" alt="'+h(alt)+'" width="'+w+'" style="display:block;width:100%;max-width:'+w+'px;height:auto;margin:0 auto;border:0;outline:none">':'';
  const cab=media.cabecera?img('cabecera',t.pareja,330):'<div style="font-family:Georgia,serif;font-style:italic;font-size:34px;line-height:1.2;color:#4a2e1e">'+h(t.pareja)+'</div>';
  const rings=img('alianzas','',85);
  const btn=(url,txt)=>'<table role="presentation" align="center" cellpadding="0" cellspacing="0" style="margin:15px auto 0"><tr><td style="border:1px solid #4a2e1e;border-radius:4px"><a href="'+h(url)+'" style="display:inline-block;padding:10px 24px;color:#4a2e1e;text-decoration:none;font-size:14px">'+h(txt)+'</a></td></tr></table>';
  const section=(title,body)=>'<tr><td style="padding:25px 12px;border-top:1px solid #d5c5b3;text-align:center"><div style="font-size:23px;margin:0 0 8px;font-weight:normal">'+h(title)+'</div>'+body+'</td></tr>';
  const p=text=>'<p style="font-size:16px;line-height:1.65;margin:10px 0">'+h(text)+'</p>';
  const infoBus=(o?p(t.pedido(o)):'')+(trans.ida?p(t.ida+': '+trans.ida):o?p(t.consultar):'')+(trans.vuelta?p(t.vuelta+': '+trans.vuelta):'');
  const html='<!doctype html><html lang="'+lang+'"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head><body style="margin:0;padding:0;background:#f0e9dd;color:#4a2e1e;font-family:Marcellus,Georgia,serif"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#f0e9dd"><tr><td align="center" style="padding:18px 8px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#fbf7ee" style="max-width:560px;border:1px solid #dfd1bd;color:#4a2e1e;font-family:Marcellus,Georgia,serif;text-align:center"><tr><td style="padding:36px 23px 24px"><div style="font-size:12px;letter-spacing:4px;margin:0 0 20px">2027.04.23</div>'+cab+'<div style="margin:18px auto 12px">'+rings+'</div><div style="font-size:25px;line-height:1.3;margin:18px 0 20px">'+h(t.titulo)+'</div>'+p(t.saludo)+p(t.intro)+'</td></tr><tr><td style="padding:0 22px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0">'+
    section(t.ceremonia,img('iglesia',t.iglesia,340)+'<div style="font-size:23px;margin-top:8px">13:00 h</div>'+p(t.iglesia)+btn(MAPA_IGLESIA,t.mapa))+
    section(t.fiesta,img('olagorta','Olagorta',340)+'<div style="font-size:23px;margin-top:8px">Olagorta</div>'+p(t.despues)+btn(MAPA_OLAGORTA,t.mapa))+
    (infoBus?section(t.bus,infoBus):'')+
    section(t.despedida,p(t.cierre)+p(t.abrazo)+cab+(WEB_BODA?btn(WEB_BODA,t.web):'')+'<p style="font-size:11px;color:#795e49;line-height:1.5;margin:26px 0 0">'+h(t.pie)+'</p>')+
    '</table></td></tr></table></td></tr></table></body></html>';
  const body=[t.saludo,t.intro,t.fecha,t.ceremonia+' · 13:00 h',t.iglesia,MAPA_IGLESIA,t.fiesta,'Olagorta',t.despues,MAPA_OLAGORTA,o?t.pedido(o):'',trans.ida?t.ida+': '+trans.ida:o?t.consultar:'',trans.vuelta?t.vuelta+': '+trans.vuelta:'',t.cierre,t.despedida,t.abrazo,t.pareja,WEB_BODA?t.web+': '+WEB_BODA:'',t.pie].filter(Boolean).join('\n\n');
  return {subject:t.subject,html,body};
}

function vistaPreviaES() { mostrarVistaPrevia('es'); }
function vistaPreviaEU() { mostrarVistaPrevia('eu'); }
function mostrarVistaPrevia(idioma) {
  const correo = construirCorreo(idioma, 'Ane', '', cargarImagenes().preview);
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(correo.html).setWidth(590).setHeight(700), correo.subject);
}

// Recibo (solo estado, nunca nombre, correo ni otros datos de invitados).
// Callback fijo y token aleatorio de 128 bits; GET no modifica la hoja.
function doGet(e) {
  const token = String(e && e.parameter && e.parameter.recibo || '');
  const estado = /^[a-f0-9]{32}$/.test(token) ? CacheService.getScriptCache().get('rsvp:'+token) : null;
  return ContentService.createTextOutput('window.__bodaReceipt && window.__bodaReceipt('+JSON.stringify({token:token.slice(0,32),estado:estado || 'pendiente'})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}
function pruebaCorreoES() { enviarPrueba('es'); }
function pruebaCorreoEU() { enviarPrueba('eu'); }
function enviarPrueba(idioma) {
  const to = Session.getEffectiveUser().getEmail();
  if (!to) throw new Error('No se puede determinar el correo de tu cuenta');
  const media=cargarImagenes();
  const email = construirCorreo(idioma,'Ane','',media.cid);
  MailApp.sendEmail({to,subject:'[PRUEBA] '+email.subject,body:email.body,htmlBody:email.html,name:idioma==='eu'?'Olaia eta Alejandro':'Olaia y Alejandro',inlineImages:media.blobs});
}

