/**
 * AVBARBER X DGRBARBER · Reservas a Google Calendar
 * --------------------------------------------------
 * Todo va en UNA cuenta de Google (la de la barbería). Dentro se crean dos calendarios
 * separados, "Adam" y "Dario": cada reserva entra solo en el calendario de su barbero.
 *
 * 1) Ejecuta la función "instalar" (botón ▶ Ejecutar). Te pedirá permisos: acéptalos.
 *    Crea los calendarios "Adam" y "Dario" y la hoja "Horarios AVBARBER X DGRBARBER"
 *    (el enlace sale en el registro).
 * 3) Implementar > Nueva implementación > Aplicación web
 *    - Ejecutar como: Yo
 *    - Quién tiene acceso: Cualquier usuario
 * 4) Copia la URL que termina en /exec y pégala en la web (API_URL).
 */
/* CORREO DE CADA UNO: aquí le llega a cada barbero el aviso de sus reservas nuevas
   y cancelaciones (y solo las suyas). Pon el correo que cada uno tenga en la app de Gmail. */
const CORREO_PERSONAL = {
  adam:  '',
  dario: ''
};
const INVITAR_A_SU_CALENDARIO = false; // true = además mete la cita en el calendario de ese correo
const AVISO_AL_RESERVAR = false; // true = el calendario también avisa nada más entrar la reserva (en iPhone no es fiable; mejor el correo)
const CANCELAR_HASTA = 60;    // el cliente puede cancelar hasta X minutos antes de la cita
const EMAIL_AL_CANCELAR = false; // (antiguo) correo al cancelar; mejor usa los avisos de abajo

/* ---- AVISO AL MOMENTO de cada reserva nueva o cancelación ----
   Opción A · WhatsApp (CallMeBot): pon el teléfono (con +34) y la apikey que le da el bot a cada uno.
   Opción B · Correo: true = manda un correo a cada barbero (al de CORREO_PERSONAL; si está vacío,
   a la cuenta de la barbería). Le salta en la app de Gmail.
   Se pueden usar las dos a la vez. Deja vacío lo que no uses. */
const AVISO_WHATSAPP = {
  adam:  { tel: '', apikey: '' },
  dario: { tel: '', apikey: '' }
};
const AVISO_CORREO = true;

const WEB_URL = 'https://avbarberxdgrbarber.github.io';  // dirección de la web (sale en los correos al cliente)

/* ---- No hace falta tocar nada de aquí para abajo ---- */
const TZ = 'Europe/Madrid';
const SLOT = 30, DAYS_AHEAD = 28, MIN_NOTICE = 30;
const NOMBRES = {adam:'Adam', dario:'Dario'};
const SERVICIOS = {corte:['Corte',5], barba:['Corte y barba',7], skin:['Corte y skincare',7], completo:['Corte completo',9]};
const DIAS = ['domingo','lunes','martes','miercoles','jueves','viernes','sabado'];
const HORARIO_INICIAL = [
  ['Lunes','',''],['Martes','15:30','21:00'],['Miércoles','15:30','21:00'],['Jueves','15:30','21:00'],
  ['Viernes','15:00','18:30'],['Sábado','10:00','14:00'],['Domingo','','']
];

function out(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
const toMin = t => { const p = String(t).split(':'); return (+p[0])*60 + (+p[1]); };
function dt(date, time){ return Utilities.parseDate(date+' '+time, TZ, 'yyyy-MM-dd HH:mm'); }
function nowMadrid(){ return { date: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), min: toMin(Utilities.formatDate(new Date(), TZ, 'HH:mm')) }; }
function dow(date){ return +Utilities.formatDate(dt(date,'12:00'), TZ, 'u') % 7; }
const props = () => PropertiesService.getScriptProperties();
function cal(barber){
  if (!NOMBRES[barber]) throw new Error('Barbero no válido');
  const id = props().getProperty('cal_'+barber);
  const c = id && CalendarApp.getCalendarById(id);
  if (!c) throw new Error('Falta ejecutar "instalar" (no encuentro el calendario de ' + NOMBRES[barber] + ')');
  return c;
}

/* ---- Horarios desde la hoja de Google ---- */
function hoja(){
  const id = props().getProperty('SHEET_ID');
  if (!id) throw new Error('Falta ejecutar "instalar" en el editor del script');
  return SpreadsheetApp.openById(id);
}
function normDia(s){ return String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g,'').trim(); }
function okHora(s){ return /^\d{1,2}:\d{2}$/.test(String(s).trim()); }
function leerHorarios(){
  const cache = CacheService.getScriptCache(), c = cache.get('horarios');
  if (c) return JSON.parse(c);
  const ss = hoja(), res = {};
  Object.keys(NOMBRES).forEach(b => {
    res[b] = {};
    const sh = ss.getSheetByName(NOMBRES[b]); if (!sh) return;
    sh.getDataRange().getDisplayValues().slice(1).forEach(r => {
      const d = DIAS.indexOf(normDia(r[0])), a = String(r[1]).trim(), z = String(r[2]).trim();
      if (d < 0 || !okHora(a) || !okHora(z) || toMin(z) <= toMin(a)) return;
      const pad = s => s.length === 4 ? '0'+s : s;
      (res[b][d] = res[b][d] || []).push([pad(a), pad(z)]);
    });
  });
  res.especiales = leerEspeciales(ss);
  cache.put('horarios', JSON.stringify(res), 60);
  return res;
}
/* Pestaña "Días especiales": Fecha | Barbero (Adam, Dario o Ambos) | Desde | Hasta
   Si Desde y Hasta están vacíos, ese día está cerrado. Varias filas del mismo día = turno partido. */
function parseFecha(t){
  t = String(t).trim(); let m;
  if ((m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/))) return m[1] + '-' + ('0'+m[2]).slice(-2) + '-' + ('0'+m[3]).slice(-2);
  if ((m = t.match(/^(\d{1,2})[\/\-\.](\d{1,2})(?:[\/\-\.](\d{2,4}))?$/))){
    let y = m[3] ? (m[3].length === 2 ? '20' + m[3] : m[3]) : null;
    const mm = ('0'+m[2]).slice(-2), dd = ('0'+m[1]).slice(-2);
    if (!y){ const hoy = nowMadrid().date; y = hoy.slice(0,4); if (y + '-' + mm + '-' + dd < hoy) y = String(+y + 1); }
    return y + '-' + mm + '-' + dd;
  }
  return null;
}
function leerEspeciales(ss){
  const res = {}; Object.keys(NOMBRES).forEach(b => res[b] = {});
  const sh = ss.getSheetByName('Días especiales'); if (!sh) return res;
  const hoy = nowMadrid().date;
  sh.getDataRange().getDisplayValues().slice(1).forEach(r => {
    const f = parseFecha(r[0]); if (!f || f < hoy) return;
    const quien = normDia(r[1]), a = String(r[2]).trim(), z = String(r[3]).trim();
    const barberos = Object.keys(NOMBRES).filter(b => !quien || quien === 'ambos' || quien === 'todos' || quien === normDia(NOMBRES[b]));
    const pad = s => s.length === 4 ? '0'+s : s;
    barberos.forEach(b => {
      if (!res[b][f]) res[b][f] = [];
      if (okHora(a) && okHora(z) && toMin(z) > toMin(a)) res[b][f].push([pad(a), pad(z)]);
    });
  });
  return res;
}
function rangosDia(barber, date){
  const h = leerHorarios(), esp = (h.especiales || {})[barber] || {};
  return esp[date] !== undefined ? esp[date] : (h[barber][dow(date)] || []);
}
/* Al editar la hoja se borra la caché para que la web lo vea al momento */
function alEditar(){ CacheService.getScriptCache().remove('horarios'); }

function busy(barber, date){
  const start = dt(date,'00:00'), end = new Date(start.getTime() + 24*3600*1000);
  return cal(barber).getEvents(start, end).filter(ev => ev.getTitle().indexOf('❌') !== 0).map(ev => {
    if (ev.isAllDayEvent()) return [0, 1440];
    const s = ev.getStartTime() < start ? 0 : toMin(Utilities.formatDate(ev.getStartTime(), TZ, 'HH:mm'));
    const e = ev.getEndTime() > end ? 1440 : toMin(Utilities.formatDate(ev.getEndTime(), TZ, 'HH:mm')) || 1440;
    return [s, e];
  });
}

function doGet(e){
  try {
    const p = e.parameter;
    if (p.action === 'hours') return out({ok:true, hours: leerHorarios()});
    if (p.action === 'reviews') return out({ok:true, reviews: leerOpiniones()});
    if (p.action === 'busy'){
      if (!/^\d{4}-\d{2}-\d{2}$/.test(p.date)) return out({ok:false, error:'Fecha no válida'});
      return out({ok:true, busy: busy(p.barber, p.date)});
    }
    return out({ok:true, msg:'AVBARBER X DGRBARBER reservas funcionando'});
  } catch(err){ return out({ok:false, error:String(err.message||err)}); }
}

function doPost(e){
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'book') return out(reservar(d));
    if (d.action === 'cancel') return out(cancelar(d));
    if (d.action === 'mine') return out(misCitas(d));
    if (d.action === 'review') return out(opinar(d));
    if (d.action === 'register') return out(registrar(d));
    if (d.action === 'login') return out(entrar(d));
    return out({ok:false, error:'Acción no válida'});
  } catch(err){ return out({ok:false, error:String(err.message||err)}); }
}

function avisar(barber, texto){
  const w = AVISO_WHATSAPP[barber];
  if (w && w.tel && w.apikey){
    try {
      UrlFetchApp.fetch('https://api.callmebot.com/whatsapp.php?phone=' + encodeURIComponent(w.tel) +
        '&text=' + encodeURIComponent(texto) + '&apikey=' + encodeURIComponent(w.apikey), {muteHttpExceptions:true});
    } catch(e){}
  }
  if (AVISO_CORREO){
    try { MailApp.sendEmail(CORREO_PERSONAL[barber] || Session.getEffectiveUser().getEmail(), texto.split('\n')[0] + ' · ' + NOMBRES[barber], texto); } catch(e){}
  }
}
function okEmail(e){ return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e); }
function correoCliente(to, asunto, texto){
  if (!to || MailApp.getRemainingDailyQuota() < 1) return;
  try { MailApp.sendEmail({to: to, subject: asunto, body: texto + '\n\nAVBARBER X DGRBARBER\n' + WEB_URL, name: 'AVBARBER X DGRBARBER'}); } catch(e){}
}
function fechaBonita(date, time){
  const d = dt(date, '12:00');
  const dias = ['domingo','lunes','martes','miércoles','jueves','viernes','sábado'];
  return dias[dow(date)] + ' ' + Utilities.formatDate(d, TZ, 'd/M') + ' a las ' + time;
}
/* Se ejecuta sola cada 10 minutos: recordatorio al cliente 1 hora antes, y aviso al cliente
   si el barbero le borra o le cambia la cita desde el calendario. */
function vigilar(){
  const ahora = Date.now(), p = props(), all = p.getProperties(), porBarbero = {};
  Object.keys(all).forEach(k => {
    if (k.indexOf('b_') !== 0) return;
    try { const b = JSON.parse(all[k]); if (b.email && b.start && b.start > ahora - 3600000) (porBarbero[b.barber] = porBarbero[b.barber] || []).push([k, b]); } catch(e){}
  });
  Object.keys(porBarbero).forEach(barber => {
    const evs = {};
    try { cal(barber).getEvents(new Date(ahora - 3600000), new Date(ahora + (DAYS_AHEAD + 2) * 86400000)).forEach(ev => evs[ev.getId()] = ev); } catch(e){ return; }
    porBarbero[barber].forEach(([k, b]) => {
      const ev = evs[b.id];
      let cambiado = false;
      if (!ev || ev.getTitle().indexOf('❌') === 0){
        if (!b.avisoCanc && b.start > ahora){
          correoCliente(b.email, 'Tu cita ha sido cancelada · ' + fechaBonita(b.date, b.time),
            'Hola ' + (b.nombre||'') + ',\n\n' + NOMBRES[barber] + ' ha tenido que cancelar tu cita de ' + b.svc + ' del ' + fechaBonita(b.date, b.time) + '. Perdona las molestias.\n\nPuedes reservar otra hora en la web.');
          b.avisoCanc = 1; cambiado = true; quitarHistorial(b.tel, k.slice(2));
        }
      } else {
        const st = ev.getStartTime().getTime();
        if (st !== b.start){
          b.start = st; b.date = Utilities.formatDate(new Date(st), TZ, 'yyyy-MM-dd'); b.time = Utilities.formatDate(new Date(st), TZ, 'HH:mm'); b.recordado = 0;
          correoCliente(b.email, 'Tu cita ha cambiado · ' + fechaBonita(b.date, b.time),
            'Hola ' + (b.nombre||'') + ',\n\nTu cita de ' + b.svc + ' con ' + NOMBRES[barber] + ' ha cambiado. Ahora es el ' + fechaBonita(b.date, b.time) + '.\n\nSi no te viene bien, cancélala en la web con tu código y reserva otra hora.');
          cambiado = true;
        }
        const falta = b.start - ahora;
        if (!b.recordado && falta > 0 && falta <= 65 * 60000){
          correoCliente(b.email, 'Recordatorio: tu cita es a las ' + b.time,
            'Hola ' + (b.nombre||'') + ',\n\nTe recordamos tu cita de hoy:\n· ' + b.svc + ' con ' + NOMBRES[barber] + '\n· A las ' + b.time + '\n\nSi se falta a la cita acordada, será sancionado con 5€ el próximo servicio.');
          b.recordado = 1; cambiado = true;
        }
      }
      if (cambiado) p.setProperty(k, JSON.stringify(b));
    });
  });
}

/* Ejecuta esta función desde el editor para dar permiso y probar los avisos */
function probarAvisos(){
  Object.keys(NOMBRES).forEach(b => avisar(b, '✅ Prueba de avisos de la web para ' + NOMBRES[b]));
  Logger.log('Avisos de prueba enviados');
}

function limpio(s, max){ return String(s||'').replace(/[\r\n<>]/g,' ').trim().slice(0, max||40); }
function soloTel(s){ return limpio(s,16).replace(/[^\d+]/g,''); }

function reservar(d){
  const svc = SERVICIOS[d.service];
  if (!NOMBRES[d.barber] || !svc) return {ok:false, error:'Datos no válidos'};
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d.date) || !/^\d{2}:\d{2}$/.test(d.time)) return {ok:false, error:'Fecha u hora no válidas'};
  const nombre = limpio(d.nombre), ap1 = limpio(d.ap1), ap2 = limpio(d.ap2), tel = soloTel(d.tel);
  const email = limpio(d.email, 80).toLowerCase();
  if (!nombre || !ap1 || !ap2 || tel.replace('+','').length < 9) return {ok:false, error:'Faltan tus datos'};
  if (!okEmail(email)) return {ok:false, error:'Pon un correo válido'};

  const rangos = rangosDia(d.barber, d.date), t = toMin(d.time), now = nowMadrid();
  if (!rangos.some(r => t >= toMin(r[0]) && t + SLOT <= toMin(r[1]))) return {ok:false, error:'Esa hora está fuera del horario', taken:true};
  if (d.date < now.date || (d.date === now.date && t < now.min + MIN_NOTICE)) return {ok:false, error:'Esa hora ya ha pasado', taken:true};
  const limite = Utilities.formatDate(new Date(Date.now() + DAYS_AHEAD*86400000), TZ, 'yyyy-MM-dd');
  if (d.date > limite) return {ok:false, error:'Todavía no se puede reservar ese día'};

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (busy(d.barber, d.date).some(b => t < b[1] && t + SLOT > b[0]))
      return {ok:false, error:'Vaya, alguien acaba de coger esa hora. Elige otra.', taken:true};
    const code = Utilities.getUuid().replace(/-/g,'').slice(0,6).toUpperCase();
    const start = dt(d.date, d.time), end = new Date(start.getTime() + SLOT*60000);
    const ev = cal(d.barber).createEvent(
      '✂️ ' + svc[0] + ' · ' + nombre + ' ' + ap1 + ' ' + ap2,
      start, end,
      {description: 'Servicio: ' + svc[0] + ' (' + svc[1] + '€)\nCliente: ' + nombre + ' ' + ap1 + ' ' + ap2 + '\nTeléfono: ' + tel + '\nCorreo: ' + email + '\nCódigo: ' + code + '\n\nReservado desde la web.'}
    );
    ev.removeAllReminders();   // sin recordatorios en el calendario: los avisos van por correo
    const yaMin = Math.floor((start.getTime() - Date.now()) / 60000) - 2;
    if (AVISO_AL_RESERVAR && yaMin > 5 && yaMin <= 40320) ev.addPopupReminder(yaMin);
    if (INVITAR_A_SU_CALENDARIO && CORREO_PERSONAL[d.barber]) { try { ev.addGuest(CORREO_PERSONAL[d.barber]); } catch(e){} }
    props().setProperty('b_'+code, JSON.stringify({barber:d.barber, id:ev.getId(), tel, email, nombre, date:d.date, time:d.time, start:start.getTime(), svc:svc[0], service:d.service, cliente:nombre+' '+ap1+' '+ap2}));
    correoCliente(email, 'Cita confirmada · ' + fechaBonita(d.date, d.time),
      'Hola ' + nombre + ',\n\nTu cita está confirmada:\n· Barbero: ' + NOMBRES[d.barber] + '\n· Servicio: ' + svc[0] + ' (' + svc[1] + '€)\n· Día: ' + fechaBonita(d.date, d.time) +
      '\n\nCódigo de cita: ' + code + '\nSi necesitas cancelarla, entra en la web, pulsa «Cancelar cita» y pon este código y tu teléfono (hasta ' + CANCELAR_HASTA + ' minutos antes).' +
      '\n\nTe mandaremos un recordatorio 1 hora antes.\n\nSi se falta a la cita acordada, será sancionado con 5€ el próximo servicio.');
    avisar(d.barber, '✂️ Nueva cita\n' + fechaBonita(d.date, d.time) + '\n' + svc[0] + ' (' + svc[1] + '€)\n' + nombre + ' ' + ap1 + ' ' + ap2 + '\n' + tel);
    const hist = JSON.parse(props().getProperty('h_'+tel) || '[]'); hist.push([d.barber, start.getTime(), code]);
    props().setProperty('h_'+tel, JSON.stringify(hist.slice(-20)));
    const lista = JSON.parse(props().getProperty('m_'+tel) || '[]'); lista.push(code);
    props().setProperty('m_'+tel, JSON.stringify(lista.slice(-15)));
    return {ok:true, code};
  } finally { lock.releaseLock(); }
}

function cancelar(d){
  const code = String(d.code||'').trim().toUpperCase(), tel = d.token ? telDeToken(d.token) : soloTel(d.tel);
  if (!tel) return {ok:false, error:'Vuelve a iniciar sesión.'};
  const cache = CacheService.getScriptCache(), k = 'ctry_'+tel, n = +(cache.get(k)||0);
  if (n >= 8) return {ok:false, error:'Demasiados intentos. Prueba en 10 minutos.'};
  const raw = props().getProperty('b_'+code), b = raw && JSON.parse(raw);
  if (!b || b.tel !== tel){ cache.put(k, String(n+1), 600); return {ok:false, error:'No encuentro esa cita. Revisa el código y el teléfono.'}; }
  const now = nowMadrid(), t = toMin(b.time);
  const minsHasta = (b.date === now.date) ? t - now.min : (b.date < now.date ? -1 : 99999);
  if (minsHasta < CANCELAR_HASTA) return {ok:false, error:'Ya no se puede cancelar online. Llama o escribe a ' + NOMBRES[b.barber] + '.'};
  const ev = cal(b.barber).getEventById(b.id);
  if (ev){ ev.setTitle('❌ CANCELADA · ' + ev.getTitle().replace(/^✂️\s*/,'')); ev.removeAllReminders(); ev.setColor(CalendarApp.EventColor.GRAY); }
  props().deleteProperty('b_'+code);
  quitarHistorial(b.tel, code);
  correoCliente(b.email, 'Cita cancelada · ' + fechaBonita(b.date, b.time),
    'Hola ' + (b.nombre||'') + ',\n\nTu cita de ' + b.svc + ' con ' + NOMBRES[b.barber] + ' del ' + fechaBonita(b.date, b.time) + ' se ha cancelado correctamente.\n\nPuedes reservar otra cuando quieras en la web.');
  avisar(b.barber, '❌ Cita cancelada\n' + fechaBonita(b.date, b.time) + '\n' + b.svc + '\n' + b.cliente + '\n' + b.tel);
  if (EMAIL_AL_CANCELAR){
    try { MailApp.sendEmail(CORREO_PERSONAL[b.barber] || Session.getEffectiveUser().getEmail(), 'Cita cancelada (' + NOMBRES[b.barber] + '): ' + b.date + ' ' + b.time,
      b.cliente + ' (' + b.tel + ') ha cancelado su cita de ' + b.svc + ' del ' + b.date + ' a las ' + b.time + '. La hora vuelve a estar libre en la web.'); } catch(e){}
  }
  return {ok:true};
}

function misCitas(d){
  const tel = telDeToken(d.token); if (!tel) return {ok:false, error:'Vuelve a iniciar sesión.'};
  const now = nowMadrid(), res = [];
  JSON.parse(props().getProperty('m_'+tel) || '[]').forEach(code => {
    const raw = props().getProperty('b_'+code); if (!raw) return;
    const b = JSON.parse(raw); if (b.date < now.date) return;
    // Si el barbero la ha borrado, cancelado o movido en su calendario, se refleja aquí
    let ev = null; try { ev = cal(b.barber).getEventById(b.id); } catch(e){}
    const cancelada = !ev || ev.getTitle().indexOf('❌') === 0;
    const date = ev ? Utilities.formatDate(ev.getStartTime(), TZ, 'yyyy-MM-dd') : b.date;
    const time = ev ? Utilities.formatDate(ev.getStartTime(), TZ, 'HH:mm') : b.time;
    res.push({code, barber:b.barber, service:b.service, date, time, cancelada});
  });
  res.sort((a,b) => (a.date+a.time).localeCompare(b.date+b.time));
  return {ok:true, citas:res};
}
function nuevoToken(tel){ const t = Utilities.getUuid().replace(/-/g,''); props().setProperty('t_'+t, tel); return t; }
function telDeToken(t){ return t ? props().getProperty('t_'+String(t).replace(/[^a-f0-9]/g,'')) : null; }

/* Limpieza diaria de citas pasadas (se programa sola con "instalar") */
function limpiar(){
  const all = props().getProperties(), hoy = nowMadrid().date;
  Object.keys(all).forEach(k => {
    if (k.indexOf('b_') === 0){ try { if (JSON.parse(all[k]).date < hoy) props().deleteProperty(k); } catch(e){} }
  });
  Object.keys(all).forEach(k => {
    if (k.indexOf('m_') === 0){
      const quedan = JSON.parse(all[k]).filter(c => props().getProperty('b_'+c));
      quedan.length ? props().setProperty(k, JSON.stringify(quedan)) : props().deleteProperty(k);
    }
  });
}

/* ---- Opiniones de clientes (pestaña "Opiniones" de la hoja) ----
   Solo pueden opinar clientes con cuenta que ya hayan tenido cita con ese barbero.
   Para borrar una opinión, borra su fila en la hoja. */
function quitarHistorial(tel, code){
  if (!tel) return;
  const h = JSON.parse(props().getProperty('h_'+tel) || '[]').filter(x => x[2] !== code);
  props().setProperty('h_'+tel, JSON.stringify(h));
}
function hojaOpiniones(){
  const ss = hoja();
  let sh = ss.getSheetByName('Opiniones');
  if (!sh){
    sh = ss.insertSheet('Opiniones');
    sh.getRange(1,1,1,6).setValues([['Fecha','Barbero','Nombre','Estrellas','Opinión','Teléfono']]).setFontWeight('bold');
    sh.setColumnWidth(5, 380);
  }
  return sh;
}
function leerOpiniones(){
  const cache = CacheService.getScriptCache(), c = cache.get('opiniones');
  if (c) return JSON.parse(c);
  const res = {}; Object.keys(NOMBRES).forEach(b => res[b] = []);
  hojaOpiniones().getDataRange().getDisplayValues().slice(1).forEach(r => {
    const b = Object.keys(NOMBRES).find(k => normDia(NOMBRES[k]) === normDia(r[1]));
    const st = Math.round(+r[3]);
    if (!b || !(st >= 1 && st <= 5)) return;
    res[b].push({f: r[0], n: String(r[2]).slice(0,40), s: st, t: String(r[4]).slice(0,400)});
  });
  Object.keys(res).forEach(b => res[b].reverse());
  cache.put('opiniones', JSON.stringify(res), 60);
  return res;
}
function opinar(d){
  const tel = telDeToken(d.token); if (!tel) return {ok:false, error:'Inicia sesión para opinar.'};
  if (!NOMBRES[d.barber]) return {ok:false, error:'Elige un barbero.'};
  const st = Math.round(+d.stars); if (!(st >= 1 && st <= 5)) return {ok:false, error:'Elige de 1 a 5 estrellas.'};
  const texto = String(d.text||'').replace(/[<>]/g,'').replace(/\s+/g,' ').trim().slice(0,400);
  if (texto.length < 3) return {ok:false, error:'Escribe tu opinión.'};
  const ahora = Date.now();
  const vino = JSON.parse(props().getProperty('h_'+tel) || '[]').some(x => x[0] === d.barber && x[1] <= ahora);
  if (!vino) return {ok:false, error:'Solo puedes opinar de ' + NOMBRES[d.barber] + ' después de haber tenido una cita con él.'};
  const raw = props().getProperty('u_'+tel), u = raw ? JSON.parse(raw) : {nombre:'Cliente', ap1:''};
  const nombre = u.nombre + (u.ap1 ? ' ' + u.ap1.charAt(0) + '.' : '');
  const fecha = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = hojaOpiniones(), vals = sh.getDataRange().getDisplayValues();
    let fila = -1;
    for (let i = 1; i < vals.length; i++) if (String(vals[i][5]).replace(/^'/,'') === tel && normDia(vals[i][1]) === normDia(NOMBRES[d.barber])) { fila = i + 1; break; }
    const row = [fecha, NOMBRES[d.barber], nombre, st, texto, "'" + tel];
    if (fila > 0) sh.getRange(fila, 1, 1, 6).setValues([row]); else sh.appendRow(row);
  } finally { lock.releaseLock(); }
  CacheService.getScriptCache().remove('opiniones');
  return {ok:true};
}

/* ---- Cuentas de clientes (teléfono + PIN) ---- */
function hash(tel, pin){
  let salt = props().getProperty('SALT');
  if (!salt){ salt = Utilities.getUuid(); props().setProperty('SALT', salt); }
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + tel + ':' + pin));
}
function registrar(d){
  const tel = soloTel(d.tel), pin = String(d.pin||'');
  const nombre = limpio(d.nombre), ap1 = limpio(d.ap1), ap2 = limpio(d.ap2), email = limpio(d.email, 80).toLowerCase();
  if (!nombre || !ap1 || !ap2 || tel.replace('+','').length < 9 || !/^\d{4}$/.test(pin) || !okEmail(email)) return {ok:false, error:'Revisa tus datos'};
  if (props().getProperty('u_'+tel)) return {ok:false, error:'Ese teléfono ya tiene cuenta. Inicia sesión.'};
  props().setProperty('u_'+tel, JSON.stringify({nombre, ap1, ap2, tel, email, h: hash(tel, pin)}));
  return {ok:true, user:{nombre, ap1, ap2, tel, email, token: nuevoToken(tel)}};
}
function entrar(d){
  const tel = soloTel(d.tel), pin = String(d.pin||'');
  const cache = CacheService.getScriptCache(), k = 'try_'+tel, n = +(cache.get(k)||0);
  if (n >= 5) return {ok:false, error:'Demasiados intentos. Prueba en 10 minutos.'};
  const raw = props().getProperty('u_'+tel), u = raw && JSON.parse(raw);
  if (!u || u.h !== hash(tel, pin)){ cache.put(k, String(n+1), 600); return {ok:false, error:'Teléfono o PIN incorrectos.'}; }
  return {ok:true, user:{nombre:u.nombre, ap1:u.ap1, ap2:u.ap2, tel:u.tel, email:u.email||'', token: nuevoToken(tel)}};
}

/* ---- Ejecuta esta función UNA vez desde el editor ---- */
function instalar(){
  const colores = {adam: CalendarApp.Color.RED, dario: CalendarApp.Color.BLUE};
  Object.keys(NOMBRES).forEach(b => {
    let c = props().getProperty('cal_'+b) && CalendarApp.getCalendarById(props().getProperty('cal_'+b));
    if (!c) c = CalendarApp.getOwnedCalendarsByName(NOMBRES[b])[0] || CalendarApp.createCalendar(NOMBRES[b], {color: colores[b], timeZone: TZ});
    props().setProperty('cal_'+b, c.getId());
    Logger.log('Calendario "' + c.getName() + '" ✓');
  });
  let id = props().getProperty('SHEET_ID'), ss;
  if (id){ ss = SpreadsheetApp.openById(id); }
  else {
    ss = SpreadsheetApp.create('Horarios AVBARBER X DGRBARBER');
    Object.keys(NOMBRES).forEach((b, i) => {
      const sh = i === 0 ? ss.getSheets()[0].setName(NOMBRES[b]) : ss.insertSheet(NOMBRES[b]);
      sh.getRange(1,1,1,3).setValues([['Día','Desde','Hasta']]).setFontWeight('bold');
      sh.getRange(2,1,HORARIO_INICIAL.length,3).setNumberFormat('@').setValues(HORARIO_INICIAL);
      sh.getRange(HORARIO_INICIAL.length+3,1).setValue('Deja "Desde" y "Hasta" vacíos los días que no trabajas. Para turno partido, añade otra fila con el mismo día. Escribe las horas así: 15:30');
      sh.setColumnWidths(1,3,120);
    });
    props().setProperty('SHEET_ID', ss.getId());
  }
  if (!ss.getSheetByName('Días especiales')){
    const sp = ss.insertSheet('Días especiales');
    sp.getRange(1,1,1,4).setValues([['Fecha','Barbero','Desde','Hasta']]).setFontWeight('bold');
    sp.getRange(2,1,200,4).setNumberFormat('@');
    sp.getRange(1,6).setValue('Ejemplo → Fecha: 24/12/2026 · Barbero: Adam, Dario o Ambos · Desde y Hasta vacíos = cerrado ese día · Para turno partido, otra fila con la misma fecha. Este horario manda sobre el normal ese día.');
    sp.setColumnWidths(1,4,120);
  }
  if (!ss.getSheetByName('Opiniones')){
    const so = ss.insertSheet('Opiniones');
    so.getRange(1,1,1,6).setValues([['Fecha','Barbero','Nombre','Estrellas','Opinión','Teléfono']]).setFontWeight('bold');
    so.setColumnWidth(5, 380);
  }
  CacheService.getScriptCache().remove('horarios');
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('alEditar').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('limpiar').timeBased().everyDays(1).atHour(4).create();
  ScriptApp.newTrigger('vigilar').timeBased().everyMinutes(10).create();
  Logger.log('Hoja de horarios: ' + ss.getUrl());
}
