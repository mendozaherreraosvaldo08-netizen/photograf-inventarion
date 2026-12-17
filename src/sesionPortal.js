/* =========================================================================
   Un solo inicio de sesión para las apps de Photograf.
   El inventario ya no tiene lista de nombres ni contraseña de sucursal:
   la persona entra UNA vez en la pantalla de Photograf (el portal del
   equipo) y el portal la regresa aquí con un "pase" que vence a la misma
   hora que su sesión del portal (12 horas).

   - El pase llega en la dirección como "#pase=…" y se guarda en este
     celular; la dirección se limpia enseguida.
   - Al abrir la app con internet, se le pregunta al portal si el pase
     sigue sirviendo (si el dueño quitó la cuenta, ya no entra).
   - Sin internet se sigue usando el pase guardado hasta que venza.
   ========================================================================= */

import { signInWithCustomToken, signOut, onAuthStateChanged } from "firebase/auth";
import { auth } from "./firebase";

export const PORTAL = String(import.meta.env.VITE_PORTAL_URL || "https://photograf-equipo.vercel.app").replace(/\/+$/, "");
const KEY = "pf_pase_portal";

function leerGuardado() { try { return localStorage.getItem(KEY) || ""; } catch (e) { return ""; } }
function guardar(p) { try { localStorage.setItem(KEY, p); } catch (e) { /* modo privado: dura lo que dure la pestaña */ } }
export function borrarSesion() { try { localStorage.removeItem(KEY); } catch (e) { /* nada */ } }

/* lo que dice el pase (no es secreto; quien decide si vale es el portal) */
function contenido(pase) {
  try {
    const d = String(pase).split(".")[0].replace(/-/g, "+").replace(/_/g, "/");
    const bin = atob(d + "===".slice(0, (4 - (d.length % 4)) % 4));
    const j = JSON.parse(new TextDecoder().decode(Uint8Array.from(bin, (c) => c.charCodeAt(0))));
    if (!j || typeof j.exp !== "number" || j.a !== "inventario") return null;
    return j;
  } catch (e) { return null; }
}

/* si el portal nos acaba de regresar con "#pase=…", lo guarda y limpia la dirección */
export function tomarPaseDeLaDireccion() {
  try {
    const h = window.location.hash || "";
    if (h.indexOf("#pase=") !== 0) return;
    const pase = decodeURIComponent(h.slice(6));
    if (contenido(pase)) guardar(pase);
    window.history.replaceState(null, "", window.location.pathname + window.location.search);
  } catch (e) { /* nada */ }
}

/* la sesión guardada en este celular, o null si no hay o ya venció */
export function sesionGuardada() {
  const pase = leerGuardado();
  const c = pase ? contenido(pase) : null;
  if (!c || c.exp * 1000 <= Date.now()) { if (pase) borrarSesion(); return null; }
  return { pase, id: c.u || "", nombre: c.n || "", rol: c.r || "", sucursal: c.s || "", exp: c.exp };
}

/* manda a la pantalla de Photograf; "salir" = cerrar sesión para entrar con otra cuenta */
export function irAEntrar(salir) {
  const volver = window.location.origin + window.location.pathname;
  window.location.replace(PORTAL + "/?entrar=inventario" + (salir ? "&salir=1" : "") + "&volver=" + encodeURIComponent(volver));
}

/* ¿el pase sigue sirviendo? → { usuario } | "invalido" | "sin-conexion" */
export async function verificarConPortal(pase) {
  try {
    const r = await fetch(PORTAL + "/api/sesion", { headers: { Authorization: "Bearer " + pase }, cache: "no-store" });
    if (r.status === 401) return "invalido";
    const d = await r.json();
    return d && d.ok && d.usuario ? { usuario: d.usuario } : "sin-conexion";
  } catch (e) { return "sin-conexion"; }
}

/* ---------- permiso de Firebase ----------
   Firestore solo acepta a quien tenga el permiso que da /api/acceso con el
   pase de Photograf. Firebase lo recuerda en el celular, así que sin
   internet se sigue trabajando con la sesión que ya había. */
export function uidFirebase(id) { return "portal_" + String(id || "").replace(/[^A-Za-z0-9_-]/g, "_").slice(0, 100); }
/* la sesión de Firebase que ya hay en este celular (o null) */
export function sesionFirebase() { return new Promise((res) => { const u = onAuthStateChanged(auth, (x) => { u(); res(x || null); }); }); }
/* pide el permiso y entra a Firebase → "ok" | "invalido" | "sin-conexion" */
export async function entrarAFirebase(pase) {
  try {
    const r = await fetch("/api/acceso", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ pase }), cache: "no-store" });
    if (r.status === 401) return "invalido";
    const d = await r.json().catch(() => null);
    if (!r.ok || !d || !d.token) return "sin-conexion";
    await signInWithCustomToken(auth, d.token);
    return "ok";
  } catch (e) { return "sin-conexion"; }
}
export function salirDeFirebase() { try { return signOut(auth).catch(() => {}); } catch (e) { return Promise.resolve(); } }

export function esDueno(cuenta) { return !!cuenta && cuenta.rol === "dueno"; }
export function puedeAbrirAdmin(cuenta) { return !!cuenta && (cuenta.rol === "dueno" || cuenta.rol === "gerente"); }

/* "Querétaro" (portal) ↔ "queretaro" / "Photograf Querétaro" (inventario) */
function normal(s) { return String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim(); }
export function sucursalDeCuenta(cuenta, ids, nombres) {
  const n = normal(cuenta && cuenta.sucursal);
  if (!n) return null;
  for (const id of ids) {
    if (normal(id) === n || normal(id).replace(/ /g, "") === n.replace(/ /g, "")) return id;
    const nom = normal(nombres && nombres[id]);
    if (nom && (nom === n || nom.replace(/^photograf /, "") === n)) return id;
  }
  return null;
}
