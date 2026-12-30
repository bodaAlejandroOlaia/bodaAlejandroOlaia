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
    fecha:'2027ko apirilaren 23a, ostirala', fechaCorta:'2027.04.23', ceremonia:'Zeremonia', iglesia:'Andra Mari Eliza · Getxo', fiesta:'Bazkaria', despues:'Zeremoniaren ondoren', mapa:'Nola heldu',
    bus:'Autobusa', pedido:o=>'Autobusa eskatu duzu hemendik: '+o+'.', consultar:'Mesedez, baieztatu irteerako lekua eta ordua Olaiarekin edo Alejandrorekin.', ida:'Joateko autobusa', vuelta:'Itzulerako autobusak',
    cierre:'Etorri gozatzeko, dantzatzeko eta ospatzeko gogoz!', despedida:'Bihar arte!', abrazo:'Besarkada bat,', pie:'Mezu oroigarri hau eskatu zenuelako jaso duzu.', web:'Gonbidapena ikusi'
  }:{
    subject:'¡Mañana nos casamos! · Olaia y Alejandro', pareja:'Olaia y Alejandro', titulo:'¡Mañana es el gran día!',
    saludo:'¡Hola, '+nombrePila+'!', intro:'¡Ya no queda nada! Mañana nos casamos y estamos deseando compartir este día tan especial contigo. Te recordamos los lugares y horarios para que tengas toda la información a mano.',
    fecha:'Viernes, 23 de abril de 2027', fechaCorta:'23.04.2027', ceremonia:'La ceremonia', iglesia:'Iglesia de Andra Mari · Getxo', fiesta:'La celebración', despues:'Después de la ceremonia', mapa:'Cómo llegar',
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
  const html='<!doctype html><html lang="'+lang+'"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head><body style="margin:0;padding:0;background:#f0e9dd;color:#4a2e1e;font-family:Marcellus,Georgia,serif"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#f0e9dd"><tr><td align="center" style="padding:18px 8px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#fbf7ee" style="max-width:560px;border:1px solid #dfd1bd;color:#4a2e1e;font-family:Marcellus,Georgia,serif;text-align:center"><tr><td style="padding:36px 23px 24px"><div style="font-size:12px;letter-spacing:4px;margin:0 0 20px">'+h(t.fechaCorta)+'</div>'+cab+'<div style="margin:18px auto 12px">'+rings+'</div><div style="font-size:25px;line-height:1.3;margin:18px 0 20px">'+h(t.titulo)+'</div>'+p(t.saludo)+p(t.intro)+'</td></tr><tr><td style="padding:0 22px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0">'+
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

