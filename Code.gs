// BARBERÍA — backend en Google Apps Script.
// Pegar en: tu Google Sheet → Extensiones → Apps Script. Ejecutar setup() una vez.

const HOJAS = {
  servicios: [
    ["nombre", "minutos", "precio"],
    ["Corte clásico", 30, 8000],
    ["Corte + barba", 60, 11000],
    ["Barba", 30, 5000],
    ["Corte niño", 30, 6500],
    ["Platinado", 90, 25000]
  ],
  barberos: [
    ["id", "nombre", "especialidad", "bio", "domicilio", "trabajos"],
    [1, "Nico", "Degradé y fade", "Más de 8 años cortando. Especialista en fades prolijos.", "si", "Fade bajo|Degradé alto|Textura"],
    [2, "Facu", "Barba y navaja", "Barbero clásico: toalla caliente y navaja.", "no", "Barba full|Perfilado|Corte clásico"],
    [3, "Lucho", "Estilos modernos", "Cortes de tendencia y color.", "si", "Platinado|Mullet|Crop"]
  ],
  horarios: [
    ["barbero", "dia", "desde", "hasta"],
    [1, "lun", "10:00", "19:00"], [1, "mar", "10:00", "19:00"], [1, "mie", "10:00", "19:00"],
    [1, "jue", "10:00", "19:00"], [1, "vie", "10:00", "20:00"], [1, "sab", "09:00", "15:00"],
    [2, "mar", "12:00", "20:00"], [2, "mie", "12:00", "20:00"], [2, "jue", "12:00", "20:00"],
    [2, "vie", "12:00", "20:00"], [2, "sab", "09:00", "17:00"],
    [3, "lun", "14:00", "21:00"], [3, "mar", "14:00", "21:00"], [3, "jue", "14:00", "21:00"],
    [3, "vie", "14:00", "21:00"], [3, "sab", "10:00", "18:00"]
  ],
  ocupados: [
    ["barbero", "fecha", "hora", "minutos", "cliente", "telefono", "servicio", "domicilio", "direccion", "precio"]
  ]
};

// Ejecutar UNA vez: crea las 4 pestañas con datos de ejemplo (todo como texto).
function setup() {
  const ss = SpreadsheetApp.getActive();
  for (const n in HOJAS) {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    s.clear();
    s.getRange("A:J").setNumberFormat("@");
    const d = HOJAS[n];
    s.getRange(1, 1, d.length, d[0].length).setValues(d.map(r => r.map(String)));
    s.setFrozenRows(1);
  }
}

function leer(n) {
  const v = SpreadsheetApp.getActive().getSheetByName(n).getDataRange().getDisplayValues();
  const h = v.shift().map(x => x.toLowerCase());
  return v.filter(r => r[0] !== "").map(r => Object.fromEntries(h.map((k, i) => [k, r[i]])));
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

const m = s => { const p = String(s).split(":"); return +p[0] * 60 + +p[1]; };

// La web pide los datos. De "ocupados" solo se publican barbero/fecha/hora/minutos (sin datos de clientes).
function doGet() {
  const oc = leer("ocupados").map(o => ({ barbero: o.barbero, fecha: o.fecha, hora: o.hora, minutos: o.minutos }));
  return json({ servicios: leer("servicios"), barberos: leer("barberos"), horarios: leer("horarios"), ocupados: oc });
}

// La web reserva. El candado evita que dos personas tomen el mismo horario a la vez.
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const r = JSON.parse(e.postData.contents);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(r.fecha) || !/^\d{2}:\d{2}$/.test(r.hora)) return json({ ok: false, error: "datos" });
    const sv = leer("servicios").find(x => x.nombre == r.servicio);
    if (!sv || !leer("barberos").some(b => b.id == r.barbero)) return json({ ok: false, error: "datos" });
    r.minutos = sv.minutos;
    const ini = m(r.hora), fin = ini + +r.minutos;
    const choca = leer("ocupados").some(o => o.barbero == r.barbero && o.fecha == r.fecha && ini < m(o.hora) + +o.minutos && m(o.hora) < fin);
    if (choca) return json({ ok: false, error: "ocupado" });
    const s = SpreadsheetApp.getActive().getSheetByName("ocupados");
    s.appendRow(["barbero", "fecha", "hora", "minutos", "cliente", "telefono", "servicio", "domicilio", "direccion", "precio"].map(k => String(r[k] ?? "").slice(0, 200)));
    return json({ ok: true });
  } catch (x) {
    return json({ ok: false, error: "error" });
  } finally {
    lock.releaseLock();
  }
}
