/**
 * Evaluación de presentación de Reto, MT1003B grupo 515 (concursantes + jueces) — el "cerebro" que vive en Google (Apps Script).
 * Guarda las calificaciones en una hoja privada. La lista de alumnos (matrículas) y la
 * contraseña del profe viven aquí, NO en la página pública.
 *
 * Instalación (una sola vez):
 *  1. script.google.com → Proyecto nuevo → pegar este archivo.
 *  2. Llenar ALUMNOS y ADMIN_INICIAL (solo en el editor; en GitHub van vacíos).
 *  3. Ejecutar setup (crea la hoja «Evaluación Reto 515 - respuestas»).
 *  4. Implementar → Aplicación web · Ejecutar como: yo · Acceso: cualquier persona.
 *  5. Pegar la URL /exec en CONFIG.API de index.html.
 */

const EQUIPOS = ["Equipo 2", "Equipo 3", "Equipo 4", "Equipo 5"];
/* Puntos máximos de cada criterio, en el orden de la rúbrica (suman 100). */
const MAX = [15, 15, 15, 15, 15, 15, 10];
const CRIT = [ // [nombre, cuántos indicadores]
  ["Cliente objetivo y oportunidad", 1],
  ["Solución, propuesta de valor y experiencia", 1],
  ["Creatividad y diferenciación", 1],
  ["Validación y resultados", 1],
  ["Prototipo", 1],
  ["Plan de marketing", 1],
  ["Storytelling y presentación", 1]
];
const LANG = "es";
const M = LANG === "en" ? {
  act: "Unknown action.", pass: "Wrong password.", peso: "The weight goes from 0 to 100.", ronda: "RONDA: The teacher restarted the evaluation. Log in again.",
  nombre: "Type your name.", mat: "We could not find that ID. Check it: it starts with A0…", faltan: "Missing scores.", rango: "Score out of range.",
  equipo: "You cannot evaluate that team.", ya: "You already submitted your scores."
} : {
  act: "Acción desconocida.", pass: "Contraseña incorrecta.", peso: "La ponderación va de 0 a 100.", ronda: "RONDA: El profe reinició la evaluación. Entra de nuevo.",
  nombre: "Escribe tu nombre.", mat: "No encontramos esa matrícula. Revísala: empieza con A0…", faltan: "Faltan calificaciones.", rango: "Calificación fuera de rango.",
  equipo: "Ese equipo no lo puedes evaluar.", ya: "Ya enviaste tus calificaciones."
};
const PESO_ALUMNOS_INICIAL = 30; // % que vale el promedio de los compañeros; el resto, jueces
const ADMIN_INICIAL = "CAMBIAR";
/* [matrícula, "Apellidos, Nombre", equipo] — solo en el editor de Apps Script */
const ALUMNOS = [];

const ND = MAX.length;
const COLS = ["tipo", "id", "nombre", "equipo_propio", "equipo_evaluado"]
  .concat(MAX.map(function (m, i) { return "i" + (i + 1) + " (" + m + ")"; }), ["total", "estado", "actualizado"]);
const I0 = 5;               // primer indicador (base 0)
const I_TOT = I0 + ND;      // total
const I_EST = I_TOT + 1;    // estado
const I_ACT = I_TOT + 2;    // actualizado
const col = function (i) { // 0 → A, 26 → AA
  let s = ""; i++;
  while (i > 0) { const r = (i - 1) % 26; s = String.fromCharCode(65 + r) + s; i = Math.floor((i - 1) / 26); }
  return s;
};

function setup() {
  const p = props();
  const id = p.getProperty("SHEET_ID");
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create("Evaluación Reto 515 - respuestas");
  p.setProperty("SHEET_ID", ss.getId());
  if (!p.getProperty("ADMIN_PASS")) p.setProperty("ADMIN_PASS", ADMIN_INICIAL);
  if (!p.getProperty("PESO_ALUMNOS")) p.setProperty("PESO_ALUMNOS", String(PESO_ALUMNOS_INICIAL));

  const a = ss.getSheetByName("Alumnos") || ss.insertSheet("Alumnos");
  if (ALUMNOS.length) {
    a.clear();
    a.getRange(1, 1, 1, 3).setValues([["matricula", "nombre", "equipo"]]).setFontWeight("bold");
    a.getRange(2, 1, ALUMNOS.length, 1).setNumberFormat("@");
    a.getRange(2, 1, ALUMNOS.length, 3).setValues(ALUMNOS);
    a.setFrozenRows(1);
    a.autoResizeColumns(1, 3);
  }

  const e = ss.getSheetByName("Evaluaciones") || ss.insertSheet("Evaluaciones", 0);
  e.getRange(1, 1, 1, e.getMaxColumns()).clearContent();
  e.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight("bold");
  e.setFrozenRows(1);
  e.getRange("B:B").setNumberFormat("@");

  resumen(ss);
  ["Sheet1", "Hoja 1", "Hoja1"].forEach(function (n) {
    const s = ss.getSheetByName(n);
    if (s && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
  CacheService.getScriptCache().remove("alumnos");
  Logger.log(ss.getUrl());
}

/* Pestaña Resumen: promedios con fórmulas (solo lo enviado) y la ponderación vigente. */
function resumen(ss) {
  const r = ss.getSheetByName("Resumen") || ss.insertSheet("Resumen", 0);
  r.clear();
  const T = col(I_TOT), EST = col(I_EST);
  r.getRange("A1:B2").setValues([["Peso alumnos (%)", peso()], ["Peso jueces (%)", ""]]);
  r.getRange("B2").setFormula("=100-B1");
  r.getRange("A1:A2").setFontWeight("bold");
  const head = ["Equipo", "Prom. alumnos", "Alumnos que enviaron", "Prom. jueces", "Jueces que enviaron", "Calificación final"];
  r.getRange(4, 1, 1, head.length).setValues([head]).setFontWeight("bold");
  EQUIPOS.forEach(function (eq, i) {
    const row = i + 5;
    const f = function (tipo) {
      return 'AVERAGEIFS(Evaluaciones!$' + T + ':$' + T + ',Evaluaciones!$E:$E,$A' + row + ',Evaluaciones!$A:$A,"' + tipo + '",Evaluaciones!$' + EST + ':$' + EST + ',"enviado")';
    };
    const n = function (tipo) {
      return '=COUNTIFS(Evaluaciones!$E:$E,$A' + row + ',Evaluaciones!$A:$A,"' + tipo + '",Evaluaciones!$' + EST + ':$' + EST + ',"enviado")';
    };
    r.getRange(row, 1).setValue(eq);
    r.getRange(row, 2).setFormula("=IFERROR(ROUND(" + f("alumno") + ",1),\"\")");
    r.getRange(row, 3).setFormula(n("alumno"));
    r.getRange(row, 4).setFormula("=IFERROR(ROUND(" + f("juez") + ",1),\"\")");
    r.getRange(row, 5).setFormula(n("juez"));
    r.getRange(row, 6).setFormula('=IF(AND(C' + row + '>0,E' + row + '>0),ROUND((' + f("alumno") + '*$B$1+' + f("juez") + '*$B$2)/100,1),IF(C' + row + '>0,ROUND(' + f("alumno") + ',1),IF(E' + row + '>0,ROUND(' + f("juez") + ',1),"")))');
  });
  r.getRange(5, 6, EQUIPOS.length, 1).setFontWeight("bold");
  r.autoResizeColumns(1, 6);
}

function props() { return PropertiesService.getScriptProperties(); }
function libro() { return SpreadsheetApp.openById(props().getProperty("SHEET_ID")); }
function peso() { const v = Number(props().getProperty("PESO_ALUMNOS")); return isNaN(v) ? PESO_ALUMNOS_INICIAL : v; }

function doGet() { return salida({ ok: true, msg: "Evaluación activa" }); }

function doPost(e) {
  let out;
  try {
    const d = JSON.parse(e.postData.contents);
    switch (d.action) {
      case "login": out = login(quien(d)); break;
      case "draft": out = guardar(quien(d), d, false); break;
      case "submit": out = guardar(quien(d), d, true); break;
      case "profe": admin(d); out = tablero(); break;
      case "peso": admin(d); cambiaPeso(d.alumnos); out = tablero(); break;
      case "reset": admin(d); reiniciar(); out = tablero(); break;
      default: throw new Error(M.act);
    }
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return salida(out);
}

function salida(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function admin(d) {
  if (String(d.pass || "") !== props().getProperty("ADMIN_PASS")) {
    Utilities.sleep(1500);
    throw new Error(M.pass);
  }
}

function ronda() { return props().getProperty("RONDA") || "1"; }

function cambiaPeso(v) {
  v = Math.round(Number(v));
  if (!(v >= 0 && v <= 100)) throw new Error(M.peso);
  props().setProperty("PESO_ALUMNOS", String(v));
  const r = libro().getSheetByName("Resumen");
  if (r) r.getRange("B1").setValue(v);
}

/* Borra todas las respuestas y cambia la "ronda" para que los teléfonos olviden lo que tenían guardado. */
function reiniciar() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = libro().getSheetByName("Evaluaciones");
    if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
    props().setProperty("RONDA", String(Date.now()));
  } finally {
    lock.releaseLock();
  }
}

function norm(m) { return String(m || "").toUpperCase().replace(/[^A-Z0-9]/g, ""); }
/* Jueces: el nombre es su llave. Sin acentos, sin mayúsculas, espacios simples. */
function llaveJuez(n) {
  return "JUEZ:" + String(n || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9ñ]+/g, " ").trim();
}

function alumnos() {
  const c = CacheService.getScriptCache();
  const hit = c.get("alumnos");
  if (hit) return JSON.parse(hit);
  const sh = libro().getSheetByName("Alumnos");
  const v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues() : [];
  const out = v.filter(function (r) { return r[0]; }).map(function (r) { return { m: norm(r[0]), n: String(r[1]).trim(), e: String(r[2]).trim() }; });
  c.put("alumnos", JSON.stringify(out), 600);
  return out;
}

function pila(nombre) { // "Amaya Pineda, María Fernanda" → "María Fernanda"
  const i = nombre.indexOf(",");
  return i >= 0 ? nombre.slice(i + 1).trim() : nombre;
}

/* Devuelve {tipo, id, nombre (para la hoja), saludo, equipo} */
function quien(d) {
  if (d.tipo === "juez") {
    const nombre = String(d.nombre || "").replace(/\s+/g, " ").trim().slice(0, 80);
    if (nombre.length < 2) throw new Error(M.nombre);
    return { tipo: "juez", id: llaveJuez(nombre), nombre: nombre, saludo: nombre.split(" ")[0], equipo: "" };
  }
  const a = alumnos().filter(function (x) { return x.m === norm(d.matricula); })[0];
  if (!a) {
    Utilities.sleep(700);
    throw new Error(M.mat);
  }
  return { tipo: "alumno", id: a.m, nombre: a.n, saludo: pila(a.n), equipo: a.e };
}

function filas() {
  const sh = libro().getSheetByName("Evaluaciones");
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).getValues().filter(function (r) { return r[1]; });
}

function de(id, rows) {
  const ev = {};
  let enviado = false;
  rows.forEach(function (r) {
    if (String(r[1]) !== id) return;
    const t = r[I_ACT] instanceof Date ? r[I_ACT].getTime() : (Date.parse(r[I_ACT]) || 0);
    ev[r[4]] = { d: r.slice(I0, I0 + ND).map(Number), t: t };
    if (r[I_EST] === "enviado") enviado = true;
  });
  return { evals: ev, enviado: enviado };
}

function login(q) {
  const yo = de(q.id, filas());
  return { ok: true, tipo: q.tipo, id: q.id, matricula: q.tipo === "alumno" ? q.id : "", nombre: q.saludo, nombreCompleto: q.nombre,
    equipo: q.equipo, evals: yo.evals, enviado: yo.enviado, ronda: ronda() };
}

function puntos(x) {
  if (!x || x.length !== ND) throw new Error(M.faltan);
  return x.map(function (v, i) {
    v = Number(v);
    if (!(v >= 0 && v <= MAX[i]) || Math.round(v) !== v) throw new Error(M.rango);
    return v;
  });
}

/* draft: un equipo, estado "borrador".  submit: todos los que le tocan, estado "enviado". */
function guardar(q, d, final) {
  if (d.ronda && String(d.ronda) !== ronda()) throw new Error(M.ronda);
  const toca = EQUIPOS.filter(function (x) { return x !== q.equipo; });
  const evals = {};
  if (final) {
    toca.forEach(function (eq) { evals[eq] = puntos(d.evals && d.evals[eq]); });
  } else {
    if (toca.indexOf(d.equipo) < 0) throw new Error(M.equipo);
    evals[d.equipo] = puntos(d.d);
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = libro().getSheetByName("Evaluaciones");
    const rows = filas();
    if (de(q.id, rows).enviado) {
      if (final) return { ok: true, ya: true };
      throw new Error(M.ya);
    }
    const idx = {};
    rows.forEach(function (r, i) { idx[String(r[1]) + "|" + r[4]] = i + 2; });
    const ahora = new Date();
    const nuevas = [];
    Object.keys(evals).forEach(function (eq) {
      const v = evals[eq];
      const tot = v.reduce(function (s, x) { return s + x; }, 0);
      const fila = [q.tipo, q.id, q.nombre, q.equipo, eq].concat(v, [tot, final ? "enviado" : "borrador", ahora]);
      const at = idx[q.id + "|" + eq];
      if (at) sh.getRange(at, 1, 1, fila.length).setValues([fila]);
      else nuevas.push(fila);
    });
    if (nuevas.length) sh.getRange(sh.getLastRow() + 1, 1, nuevas.length, COLS.length).setValues(nuevas);
    return { ok: true, t: ahora.getTime() };
  } finally {
    lock.releaseLock();
  }
}

/* Promedios exactos; se redondea solo al final. */
function tablero() {
  const rows = filas();
  const pA = peso();
  const acc = {};
  EQUIPOS.forEach(function (x) {
    acc[x] = { alumno: { n: 0, b: 0, s: MAX.map(function () { return 0; }) }, juez: { n: 0, b: 0, s: MAX.map(function () { return 0; }) } };
  });
  const est = {};
  const jueces = {};
  rows.forEach(function (r) {
    const tipo = r[0] === "juez" ? "juez" : "alumno", id = String(r[1]);
    est[id] = est[id] || { k: 0, env: false };
    est[id].k++;
    if (r[I_EST] === "enviado") est[id].env = true;
    if (tipo === "juez" && !jueces[id]) jueces[id] = String(r[2]);
    const t = acc[r[4]] && acc[r[4]][tipo];
    if (!t) return;
    if (r[I_EST] === "enviado") {
      t.n++;
      for (let i = 0; i < ND; i++) t.s[i] += Number(r[I0 + i]) || 0;
    } else t.b++;
  });
  const r1 = function (x) { return Math.round(x * 10) / 10; };
  const grupo = function (t) {
    if (!t.n) return { n: 0, borradores: t.b, prom: null, total: null };
    const prom = t.s.map(function (s) { return s / t.n; });
    return { n: t.n, borradores: t.b, prom: prom.map(r1), px: prom, total: r1(prom.reduce(function (s, x) { return s + x; }, 0)), _p: prom };
  };
  return {
    ok: true,
    ronda: ronda(),
    pesoAlumnos: pA,
    max: MAX,
    crit: CRIT,
    equipos: EQUIPOS.map(function (x) {
      const a = grupo(acc[x].alumno), j = grupo(acc[x].juez);
      let fin = null, base = "";
      if (a.n && j.n) { fin = MAX.map(function (_, i) { return (a._p[i] * pA + j._p[i] * (100 - pA)) / 100; }); base = "ambos"; }
      else if (a.n) { fin = a._p; base = "solo alumnos"; }
      else if (j.n) { fin = j._p; base = "solo jueces"; }
      delete a._p; delete j._p;
      return { nombre: x, alumnos: a, jueces: j, base: base,
        final: fin ? r1(fin.reduce(function (s, v) { return s + v; }, 0)) : null,
        finalIndicadores: fin ? fin.map(r1) : null };
    }),
    alumnos: alumnos().map(function (x) {
      const s = est[x.m] || { k: 0, env: false };
      return { nombre: x.n, matricula: x.m, equipo: x.e, estado: s.env ? "enviado" : (s.k ? "en curso" : "sin empezar"), k: s.env ? EQUIPOS.length - 1 : s.k };
    }),
    jueces: Object.keys(jueces).map(function (id) {
      const s = est[id];
      return { nombre: jueces[id], estado: s.env ? "enviado" : "en curso", k: s.env ? EQUIPOS.length : s.k };
    })
  };
}
