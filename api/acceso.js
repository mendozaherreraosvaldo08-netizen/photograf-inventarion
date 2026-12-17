/* =========================================================================
   Permiso de Firebase para la app de Inventario.
   La app manda su pase de Photograf (el que le dio el portal al entrar).
   Esta función le pregunta AL PORTAL si el pase sigue sirviendo y, si sí,
   entrega un permiso de Firebase (custom token) a nombre de esa persona,
   con su rol y su sucursal. Las reglas de Firestore solo aceptan a quien
   tenga ese permiso (marca "photograf").
   - Usa la misma llave de servicio que los respaldos (variables FIREBASE_*).
   - Pase falso, vencido o de una cuenta dada de baja → 401, sin permiso.
   - Portal caído → 503 (la app sigue con la sesión de Firebase que ya tenga).
   ========================================================================= */
import { initializeApp, cert, getApps } from "firebase-admin/app";
import { getAuth } from "firebase-admin/auth";

const PORTAL = String(process.env.PORTAL_URL || "https://photograf-equipo.vercel.app").replace(/\/+$/, "");
/* el portal solo responde a Inventario desde su dirección registrada */
const ORIGEN = String(process.env.INVENTARIO_ORIGEN || "https://photograf-deploy.vercel.app").replace(/\/+$/, "");

function appAdmin() {
  if (getApps().length) return getApps()[0];
  const privateKey = (process.env.FIREBASE_PRIVATE_KEY || "").replace(/\\n/g, "\n");
  return initializeApp({ credential: cert({ projectId: process.env.FIREBASE_PROJECT_ID, clientEmail: process.env.FIREBASE_CLIENT_EMAIL, privateKey }) });
}

/* uid de Firebase: letras, números, guion y guion bajo, máximo 128 */
function uidDe(id) { return "portal_" + String(id || "").replace(/[^A-Za-z0-9_-]/g, "_").slice(0, 100); }
function texto(v, n) { return typeof v === "string" ? v.slice(0, n) : ""; }

export default async function handler(req, res) {
  res.setHeader("Cache-Control", "no-store");
  if (req.method !== "POST") { res.status(405).json({ ok: false, error: "método no permitido" }); return; }
  const body = req.body && typeof req.body === "object" ? req.body : (() => { try { return JSON.parse(req.body || "{}"); } catch (e) { return {}; } })();
  const pase = typeof body.pase === "string" ? body.pase.trim() : "";
  if (!pase || pase.length > 2000) { res.status(400).json({ ok: false, error: "falta el pase" }); return; }
  if (!process.env.FIREBASE_PROJECT_ID || !process.env.FIREBASE_CLIENT_EMAIL || !process.env.FIREBASE_PRIVATE_KEY) {
    res.status(500).json({ ok: false, error: "faltan las variables de Firebase en Vercel" }); return;
  }

  let usuario = null;
  try {
    const r = await fetch(PORTAL + "/api/sesion", { headers: { Authorization: "Bearer " + pase, Origin: ORIGEN }, cache: "no-store" });
    if (r.status === 401 || r.status === 403) { res.status(401).json({ ok: false, error: "tu sesión ya no sirve: vuelve a entrar" }); return; }
    const d = await r.json().catch(() => null);
    if (!r.ok || !d || !d.ok || !d.usuario || !d.usuario.id) { res.status(503).json({ ok: false, error: "no se pudo revisar tu sesión" }); return; }
    usuario = d.usuario;
  } catch (e) { res.status(503).json({ ok: false, error: "no se pudo revisar tu sesión" }); return; }

  try {
    const token = await getAuth(appAdmin()).createCustomToken(uidDe(usuario.id), {
      photograf: true,
      rol: texto(usuario.rol, 20),
      sucursal: texto(usuario.sucursal, 60),
    });
    res.status(200).json({ ok: true, token });
  } catch (e) {
    res.status(500).json({ ok: false, error: "no se pudo dar el permiso de Firebase" });
  }
}
