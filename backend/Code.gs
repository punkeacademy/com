/*******************************************************
 * PUNKE - Backend (Google Apps Script)
 * Base de datos: Google Sheets
 *******************************************************/

const CONFIG_BACK = {
  ADMIN_EMAILS: ['admin1@punke.com', 'admin2@punke.com'],
  TOKEN_TTL_MS: 24 * 60 * 60 * 1000
};

const SHEETS = {
  USUARIOS: 'Usuarios',
  CURSOS: 'Cursos',
  INSCRIPCIONES: 'Inscripciones',
  FORO: 'Foro',
  SESIONES: 'Sesiones',
  ASISTENCIA: 'Asistencia',
  CERTIFICADOS: 'Certificados',
  PAGOS: 'Pagos',
  TOKENS: 'Tokens',
  LOGS: 'Logs'
};

/* ---------- SETUP INICIAL ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const schemas = {
    Usuarios: ['id','nombre','email','password','rol','fecha'],
    Cursos: ['id','titulo','descripcion','tutor','precio','imagen','categoria','nivel','modulos','preguntas','rating','estudiantes'],
    Inscripciones: ['id','usuarioId','cursoId','progreso','modulosCompletados','evaluacion','aprobado','fecha'],
    Foro: ['id','cursoId','usuarioId','usuario','mensaje','fecha'],
    Sesiones: ['id','cursoId','titulo','fecha','hora','enlace'],
    Asistencia: ['id','sesionId','usuarioId','presente','fecha'],
    Certificados: ['id','usuarioId','cursoId','fecha','enviado'],
    Pagos: ['id','usuarioId','cursoId','monto','estado','fecha','aprobadoPor'],
    Tokens: ['token','usuarioId','expira'],
    Logs: ['fecha','usuario','accion','detalle']
  };

  for (const name in schemas) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.appendRow(schemas[name]);
      sheet.getRange(1,1,1,schemas[name].length)
        .setFontWeight('bold').setBackground('#2563EB').setFontColor('#ffffff');
    }
  }

  // Admins por defecto
  const userSheet = ss.getSheetByName('Usuarios');
  if (userSheet.getLastRow() <= 1) {
    userSheet.appendRow(['u_admin1','Admin Uno','admin1@punke.com','admin123','admin', new Date().toISOString()]);
    userSheet.appendRow(['u_admin2','Admin Dos','admin2@punke.com','admin123','admin', new Date().toISOString()]);
  }

  // Cursos de ejemplo
  const cursoSheet = ss.getSheetByName('Cursos');
  if (cursoSheet.getLastRow() <= 1) {
    cursoSheet.appendRow(['c1','Fundamentos de JavaScript','Aprende JS desde cero con proyectos reales','Tutor Demo',0,'','Programación','Principiante','4','','4.8','0']);
    cursoSheet.appendRow(['c2','Diseño UI/UX Profesional','Diseño moderno de interfaces','Tutor Demo',49,'','Diseño','Intermedio','4','','4.9','0']);
    cursoSheet.appendRow(['c3','Marketing Digital','Estrategias digitales','Tutor Demo',39,'','Marketing','Principiante','4','','4.7','0']);
    cursoSheet.appendRow(['c4','Python para Data Science','Análisis de datos','Tutor Demo',59,'','Programación','Avanzado','4','','4.9','0']);
    cursoSheet.appendRow(['c5','Fotografía Profesional','Aprende fotografía','Tutor Demo',29,'','Arte','Principiante','4','','4.6','0']);
    cursoSheet.appendRow(['c6','Excel Avanzado','Domina Excel','Tutor Demo',0,'','Ofimática','Intermedio','4','','4.5','0']);
  }

  return 'Setup completo correctamente';
}

/* ---------- ROUTER ---------- */
function doGet(e) { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }

function handleRequest(e) {
  try {
    const params = e.parameter || {};
    let body = {};
    if (e.postData && e.postData.contents) {
      try { body = JSON.parse(e.postData.contents); } catch(err) {}
    }
    const data = Object.assign({}, params, body);
    const action = data.action;

    const actions = {
      login, register, getCourses, getCourse, enroll,
      getMyCourses, getPayments, approvePayment, getUsers, createUser, deleteUser,
      getSessions, createSession, saveAttendance, getForum, postForum,
      sendCertificate, submitEvaluation, rateTutor, updateProgress, getStats,
      getPendingPayments, getInscriptionsByCourse
    };

    let result;
    if (actions[action]) {
      result = actions[action](data);
    } else {
      result = { ok:false, error:'Acción no válida: ' + action };
    }

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ ok:false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/* ---------- HELPERS ---------- */
function getSheet(name) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
}

function sheetToObjects(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
}

function normalizeRole(role) {
  const r = String(role || '').toLowerCase().trim();
  if (['student','estudiante','alumno'].includes(r)) return 'estudiante';
  if (['teacher','tutor','instructor','profesor'].includes(r)) return 'tutor';
  if (['admin','administrator','administrador'].includes(r)) return 'admin';
  return 'estudiante';
}

function newId(prefix) {
  return prefix + '_' + Utilities.getUuid().substring(0, 8);
}

function nowIso() { return new Date().toISOString(); }

function log(user, action, detail) {
  try {
    getSheet(SHEETS.LOGS).appendRow([nowIso(), user || 'anon', action, detail || '']);
  } catch(e) {}
}

/* ---------- AUTH ---------- */
function login(d) {
  const email = String(d.email || '').toLowerCase().trim();
  const pass = String(d.password || '');
  if (!email || !pass) return { ok:false, error:'Credenciales incompletas' };

  const users = sheetToObjects(getSheet(SHEETS.USUARIOS));
  const user = users.find(u => String(u.email).toLowerCase().trim() === email && String(u.password) === pass);
  if (!user) return { ok:false, error:'Credenciales inválidas' };

  const token = Utilities.getUuid();
  const expira = new Date(Date.now() + CONFIG_BACK.TOKEN_TTL_MS).toISOString();
  getSheet(SHEETS.TOKENS).appendRow([token, user.id, expira]);
  log(user.email, 'login', '');

  return {
    ok: true,
    token,
    user: {
      id: user.id,
      nombre: user.nombre,
      email: user.email,
      rol: normalizeRole(user.rol)
    }
  };
}

function register(d) {
  const nombre = String(d.nombre || '').trim();
  const email = String(d.email || '').toLowerCase().trim();
  const pass = String(d.password || '');
  const rol = normalizeRole(d.rol);

  if (!nombre || !email || !pass) return { ok:false, error:'Datos incompletos' };
  if (pass.length < 6) return { ok:false, error:'Contraseña mínimo 6 caracteres' };

  const users = sheetToObjects(getSheet(SHEETS.USUARIOS));
  if (users.find(u => String(u.email).toLowerCase().trim() === email)) {
    return { ok:false, error:'Email ya registrado' };
  }

  const id = newId('u');
  getSheet(SHEETS.USUARIOS).appendRow([id, nombre, email, pass, rol, nowIso()]);
  log(email, 'register', rol);

  const token = Utilities.getUuid();
  const expira = new Date(Date.now() + CONFIG_BACK.TOKEN_TTL_MS).toISOString();
  getSheet(SHEETS.TOKENS).appendRow([token, id, expira]);

  return { ok:true, token, user: { id, nombre, email, rol } };
}

/* ---------- CURSOS ---------- */
function getCourses() {
  const cursos = sheetToObjects(getSheet(SHEETS.CURSOS));
  return { ok:true, cursos };
}

function getCourse(d) {
  const id = String(d.id || '');
  const cursos = sheetToObjects(getSheet(SHEETS.CURSOS));
  const curso = cursos.find(c => c.id === id);
  if (!curso) return { ok:false, error:'Curso no encontrado' };
  return { ok:true, curso };
}

function enroll(d) {
  const usuarioId = String(d.usuarioId || '');
  const cursoId = String(d.cursoId || '');
  if (!usuarioId || !cursoId) return { ok:false, error:'Datos incompletos' };

  const inscripciones = sheetToObjects(getSheet(SHEETS.INSCRIPCIONES));
  if (inscripciones.find(i => i.usuarioId === usuarioId && i.cursoId === cursoId)) {
    return { ok:false, error:'Ya inscrito' };
  }

  const cursos = sheetToObjects(getSheet(SHEETS.CURSOS));
  const curso = cursos.find(c => c.id === cursoId);
  if (!curso) return { ok:false, error:'Curso no encontrado' };

  const precio = Number(curso.precio) || 0;
  const estado = precio > 0 ? 'pendiente' : 'activa';

  if (precio > 0) {
    getSheet(SHEETS.PAGOS).appendRow([
      newId('p'), usuarioId, cursoId, precio, 'pendiente', nowIso(), ''
    ]);
    return { ok:true, mensaje:'Pago pendiente de aprobación', estado };
  }

  getSheet(SHEETS.INSCRIPCIONES).appendRow([
    newId('i'), usuarioId, cursoId, 0, '', '', 'no', nowIso()
  ]);
  log(usuarioId, 'enroll', cursoId);
  return { ok:true, mensaje:'Inscripción exitosa', estado };
}

function getMyCourses(d) {
  const usuarioId = String(d.usuarioId || '');
  if (!usuarioId) return { ok:false, error:'ID requerido' };

  const inscripciones = sheetToObjects(getSheet(SHEETS.INSCRIPCIONES))
    .filter(i => i.usuarioId === usuarioId);
  const cursos = sheetToObjects(getSheet(SHEETS.CURSOS));
  const pagos = sheetToObjects(getSheet(SHEETS.PAGOS))
    .filter(p => p.usuarioId === usuarioId && p.estado === 'pendiente');

  const result = inscripciones.map(i => {
    const c = cursos.find(x => x.id === i.cursoId) || {};
    return { ...i, curso: c };
  });

  return { ok:true, cursos: result, pendientes: pagos };
}

function updateProgress(d) {
  const usuarioId = String(d.usuarioId || '');
  const cursoId = String(d.cursoId || '');
  const progreso = Number(d.progreso) || 0;
  const modulosCompletados = String(d.modulosCompletados || '');
  const sheet = getSheet(SHEETS.INSCRIPCIONES);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][1] === usuarioId && rows[i][2] === cursoId) {
      sheet.getRange(i+1, 4).setValue(progreso);
      sheet.getRange(i+1, 5).setValue(modulosCompletados);
      return { ok:true };
    }
  }
  return { ok:false, error:'Inscripción no encontrada' };
}

function submitEvaluation(d) {
  const usuarioId = String(d.usuarioId || '');
  const cursoId = String(d.cursoId || '');
  const respuestas = d.respuestas || [];
  const correctas = [1,2,0,3,1]; // ejemplo
  let aciertos = 0;
  for (let i = 0; i < correctas.length; i++) {
    if (Number(respuestas[i]) === correctas[i]) aciertos++;
  }
  const nota = Math.round((aciertos / correctas.length) * 100);
  const aprobado = nota >= 80 ? 'si' : 'no';

  const sheet = getSheet(SHEETS.INSCRIPCIONES);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][1] === usuarioId && rows[i][2] === cursoId) {
      sheet.getRange(i+1, 6).setValue(nota);
      sheet.getRange(i+1, 7).setValue(aprobado);
      return { ok:true, nota, aprobado: aprobado === 'si' };
    }
  }
  return { ok:false, error:'Inscripción no encontrada' };
}

function rateTutor(d) {
  log(d.usuarioId, 'rateTutor', d.cursoId + ':' + d.estrellas);
  return { ok:true, mensaje:'Gracias por tu evaluación' };
}

/* ---------- PAGOS ---------- */
function getPayments(d) {
  const pagos = sheetToObjects(getSheet(SHEETS.PAGOS));
  const users = sheetToObjects(getSheet(SHEETS.USUARIOS));
  const cursos = sheetToObjects(getSheet(SHEETS.CURSOS));
  const enriched = pagos.map(p => ({
    ...p,
    usuario: users.find(u => u.id === p.usuarioId) || {},
    curso: cursos.find(c => c.id === p.cursoId) || {}
  }));
  return { ok:true, pagos: enriched };
}

function getPendingPayments() {
  const pagos = sheetToObjects(getSheet(SHEETS.PAGOS)).filter(p => p.estado === 'pendiente');
  const users = sheetToObjects(getSheet(SHEETS.USUARIOS));
  const cursos = sheetToObjects(getSheet(SHEETS.CURSOS));
  const enriched = pagos.map(p => ({
    ...p,
    usuario: users.find(u => u.id === p.usuarioId) || {},
    curso: cursos.find(c => c.id === p.cursoId) || {}
  }));
  return { ok:true, pagos: enriched };
}

function approvePayment(d) {
  const pagoId = String(d.pagoId || '');
  const aprobadoPor = String(d.aprobadoPor || 'admin');
  const sheet = getSheet(SHEETS.PAGOS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === pagoId) {
      const usuarioId = rows[i][1];
      const cursoId = rows[i][2];
      const monto = rows[i][3];
      sheet.getRange(i+1, 5).setValue('aprobado');
      sheet.getRange(i+1, 7).setValue(aprobadoPor);

      // Crear inscripción
      const inscripciones = sheetToObjects(getSheet(SHEETS.INSCRIPCIONES));
      if (!inscripciones.find(x => x.usuarioId === usuarioId && x.cursoId === cursoId)) {
        getSheet(SHEETS.INSCRIPCIONES).appendRow([
          newId('i'), usuarioId, cursoId, 0, '', '', 'no', nowIso()
        ]);
      }

      // Enviar correo
      const users = sheetToObjects(getSheet(SHEETS.USUARIOS));
      const u = users.find(x => x.id === usuarioId);
      if (u && u.email) {
        try {
          MailApp.sendEmail({
            to: u.email,
            subject: 'Punke - Pago aprobado',
            htmlBody: buildApprovalEmail(u.nombre || 'Estudiante', monto)
          });
        } catch(err) {}
      }

      log(aprobadoPor, 'approvePayment', pagoId);
      return { ok:true, mensaje:'Pago aprobado' };
    }
  }
  return { ok:false, error:'Pago no encontrado' };
}

function buildApprovalEmail(nombre, monto) {
  return `
    <div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto;padding:20px;">
      <h2 style="color:#2563EB;font-family:Georgia,serif;">Punke</h2>
      <p>Hola <strong>${nombre}</strong>,</p>
      <p>Tu pago de <strong>$${monto} USD</strong> ha sido aprobado correctamente.</p>
      <p>Ya tienes acceso completo al curso en tu panel de estudiante.</p>
      <p style="margin-top:24px;"><a href="https://tudominio.com/student.html" style="background:#2563EB;color:#fff;padding:12px 24px;border-radius:6px;text-decoration:none;display:inline-block;">Ir a mis cursos</a></p>
      <p style="color:#6B7280;font-size:12px;margin-top:30px;">Equipo Punke</p>
    </div>
  `;
}

/* ---------- USUARIOS ---------- */
function getUsers() {
  const users = sheetToObjects(getSheet(SHEETS.USUARIOS))
    .map(u => ({ id:u.id, nombre:u.nombre, email:u.email, rol: normalizeRole(u.rol), fecha:u.fecha }));
  return { ok:true, usuarios: users };
}

function createUser(d) {
  const nombre = String(d.nombre || '').trim();
  const email = String(d.email || '').toLowerCase().trim();
  const rol = normalizeRole(d.rol);
  const pass = String(d.password || 'punke123');
  if (!nombre || !email) return { ok:false, error:'Datos incompletos' };
  const id = newId('u');
  getSheet(SHEETS.USUARIOS).appendRow([id, nombre, email, pass, rol, nowIso()]);
  return { ok:true, user:{ id, nombre, email, rol } };
}

function deleteUser(d) {
  const id = String(d.id || '');
  const sheet = getSheet(SHEETS.USUARIOS);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === id) {
      sheet.deleteRow(i+1);
      return { ok:true };
    }
  }
  return { ok:false, error:'Usuario no encontrado' };
}

/* ---------- SESIONES / ASISTENCIA ---------- */
function getSessions(d) {
  const cursoId = String(d.cursoId || '');
  let sesiones = sheetToObjects(getSheet(SHEETS.SESIONES));
  if (cursoId) sesiones = sesiones.filter(s => s.cursoId === cursoId);
  return { ok:true, sesiones };
}

function createSession(d) {
  const cursoId = String(d.cursoId || '');
  const titulo = String(d.titulo || '').trim();
  const fecha = String(d.fecha || '');
  const hora = String(d.hora || '');
  const enlace = String(d.enlace || '');
  if (!cursoId || !titulo) return { ok:false, error:'Datos incompletos' };
  getSheet(SHEETS.SESIONES).appendRow([newId('s'), cursoId, titulo, fecha, hora, enlace]);
  return { ok:true, mensaje:'Sesión creada' };
}

function saveAttendance(d) {
  const sesionId = String(d.sesionId || '');
  const usuarioId = String(d.usuarioId || '');
  const presente = String(d.presente || 'no');
  getSheet(SHEETS.ASISTENCIA).appendRow([newId('a'), sesionId, usuarioId, presente, nowIso()]);
  return { ok:true };
}

function getInscriptionsByCourse(d) {
  const cursoId = String(d.cursoId || '');
  const inscripciones = sheetToObjects(getSheet(SHEETS.INSCRIPCIONES)).filter(i => i.cursoId === cursoId);
  const users = sheetToObjects(getSheet(SHEETS.USUARIOS));
  const enriched = inscripciones.map(i => ({
    ...i,
    usuario: users.find(u => u.id === i.usuarioId) || {}
  }));
  return { ok:true, inscripciones: enriched };
}

/* ---------- FORO ---------- */
function getForum(d) {
  const cursoId = String(d.cursoId || '');
  const mensajes = sheetToObjects(getSheet(SHEETS.FORO)).filter(m => m.cursoId === cursoId);
  return { ok:true, mensajes };
}

function postForum(d) {
  const cursoId = String(d.cursoId || '');
  const usuarioId = String(d.usuarioId || '');
  const usuario = String(d.usuario || '');
  const mensaje = String(d.mensaje || '').trim();
  if (!cursoId || !mensaje) return { ok:false, error:'Mensaje vacío' };
  getSheet(SHEETS.FORO).appendRow([newId('f'), cursoId, usuarioId, usuario, mensaje, nowIso()]);
  return { ok:true };
}

/* ---------- CERTIFICADOS ---------- */
function sendCertificate(d) {
  const usuarioId = String(d.usuarioId || '');
  const cursoId = String(d.cursoId || '');
  const users = sheetToObjects(getSheet(SHEETS.USUARIOS));
  const cursos = sheetToObjects(getSheet(SHEETS.CURSOS));
  const u = users.find(x => x.id === usuarioId);
  const c = cursos.find(x => x.id === cursoId);
  if (!u || !c) return { ok:false, error:'Datos no encontrados' };

  try {
    MailApp.sendEmail({
      to: u.email,
      subject: 'Punke - Tu constancia del curso ' + c.titulo,
      htmlBody: buildCertificateEmail(u.nombre, c.titulo)
    });
    getSheet(SHEETS.CERTIFICADOS).appendRow([newId('cert'), usuarioId, cursoId, nowIso(), 'si']);
    log('admin', 'sendCertificate', usuarioId + ':' + cursoId);
    return { ok:true, mensaje:'Constancia enviada' };
  } catch(err) {
    return { ok:false, error: err.toString() };
  }
}

function buildCertificateEmail(nombre, curso) {
  return `
    <div style="font-family:Georgia,serif;max-width:640px;margin:0 auto;padding:40px;background:#F7F9FA;">
      <div style="background:#ffffff;padding:48px;border-top:6px solid #2563EB;border-radius:8px;text-align:center;">
        <h1 style="color:#2563EB;margin:0 0 8px 0;">Punke</h1>
        <p style="color:#6B7280;font-size:13px;letter-spacing:2px;text-transform:uppercase;">Constancia de finalización</p>
        <p style="margin-top:32px;font-size:15px;color:#374151;">Se otorga la presente constancia a</p>
        <h2 style="color:#111827;font-size:28px;margin:12px 0;font-family:Georgia,serif;">${nombre}</h2>
        <p style="font-size:15px;color:#374151;">por haber completado satisfactoriamente el curso</p>
        <h3 style="color:#2563EB;font-size:20px;margin:12px 0 32px 0;font-family:Georgia,serif;">${curso}</h3>
        <p style="color:#6B7280;font-size:12px;">Fecha: ${new Date().toLocaleDateString('es-ES', {year:'numeric',month:'long',day:'numeric'})}</p>
        <p style="color:#9CA3AF;font-size:11px;margin-top:32px;">Este documento certifica la finalización del curso en la plataforma Punke.</p>
      </div>
    </div>
  `;
}

/* ---------- STATS ---------- */
function getStats() {
  const users = sheetToObjects(getSheet(SHEETS.USUARIOS));
  const cursos = sheetToObjects(getSheet(SHEETS.CURSOS));
  const inscripciones = sheetToObjects(getSheet(SHEETS.INSCRIPCIONES));
  const pagos = sheetToObjects(getSheet(SHEETS.PAGOS));
  return {
    ok:true,
    stats: {
      usuarios: users.length,
      cursos: cursos.length,
      inscripciones: inscripciones.length,
      pagosPendientes: pagos.filter(p => p.estado === 'pendiente').length
    }
  };
}