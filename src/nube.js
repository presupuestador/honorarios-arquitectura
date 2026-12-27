import { initializeApp, deleteApp } from 'firebase/app';
import {
  getAuth,
  initializeAuth,
  inMemoryPersistence,
  browserLocalPersistence,
  browserSessionPersistence,
  setPersistence,
  connectAuthEmulator,
  createUserWithEmailAndPassword,
  signInWithEmailAndPassword,
  sendPasswordResetEmail,
  sendEmailVerification,
  signOut
} from 'firebase/auth';
import {
  initializeFirestore,
  connectFirestoreEmulator,
  collection,
  doc,
  getDoc,
  setDoc,
  runTransaction,
  writeBatch
} from 'firebase/firestore';
import { firebaseConfig } from './firebaseConfig.js';

const EMULADOR = import.meta.env.VITE_FIREBASE_EMULADOR === '1';
const config = EMULADOR ? { apiKey: 'demo', projectId: 'demo-honorarios' } : firebaseConfig;

const app = config.apiKey ? initializeApp(config) : null;
export const auth = app ? getAuth(app) : null;
export const db = app ? initializeFirestore(app, { ignoreUndefinedProperties: true }) : null;

const usarEmulador = (a) => connectAuthEmulator(a, 'http://127.0.0.1:9099', { disableWarnings: true });
if (auth) auth.languageCode = 'es';
if (app && EMULADOR) {
  usarEmulador(auth);
  connectFirestoreEmulator(db, '127.0.0.1', 8080);
}

export const refMatriz = () => doc(db, 'matriz', 'v1');
export const refCuenta = (uid) => doc(db, 'cuentas', uid);
export const refPresupuestos = (uid) => collection(db, 'cuentas', uid, 'presupuestos');
export const refPropuestas = () => collection(db, 'propuestas');

// La primera vez que entra el administrador, deja la matriz inicial guardada en la base.
// La transacción lee del servidor: nunca pisa una matriz que ya exista.
export const guardarMatrizInicial = (rubros) =>
  runTransaction(db, async (t) => {
    const snap = await t.get(refMatriz());
    if (snap.data()?.rubros?.length) return;
    t.set(refMatriz(), { rubros, updatedAt: new Date().toISOString() }, { merge: true });
  });

// ============================================================================
// INGRESO
// ============================================================================
const CLAVE_MODO_ADMIN = 'hon_modo_admin';

const fallo = (code) => Object.assign(new Error(code), { code });

export const esCorreoValido = (t) => /^\S+@\S+\.\S+$/.test(String(t || ''));

// Crea el usuario si todavía no existe, con una clave al azar que nadie conoce, y le manda un correo
// para que elija la suya. Sirve para el alta y para recuperar la contraseña. Usa una conexión aparte
// para no iniciar sesión con esa clave provisoria.
export async function enviarEnlaceDeClave(correo) {
  const appAlta = initializeApp(config, `alta-${Date.now()}`);
  try {
    const authAlta = initializeAuth(appAlta, { persistence: inMemoryPersistence });
    if (EMULADOR) usarEmulador(authAlta);
    await createUserWithEmailAndPassword(authAlta, correo, `${crypto.randomUUID()}Aa1!`);
  } catch (err) {
    if (err?.code !== 'auth/email-already-in-use') throw err;
  } finally {
    await deleteApp(appAlta);
  }
  await sendPasswordResetEmail(auth, correo);
}

async function abrirCuenta(user, { comoAdmin, nombre = '' }) {
  if (!user.emailVerified) {
    await sendEmailVerification(user);
    throw fallo('hon/correo-sin-confirmar');
  }
  if (comoAdmin) {
    const permiso = await getDoc(doc(db, 'admins', user.email));
    if (!permiso.exists()) throw fallo('hon/sin-permiso');
    return { id: user.uid, nombre: 'Dirección del Estudio', email: user.email, isAdmin: true };
  }
  const snap = await getDoc(refCuenta(user.uid));
  if (snap.exists()) return { id: user.uid, nombre: snap.data().nombre, email: user.email, isAdmin: false };
  if (!nombre.trim()) throw fallo('hon/falta-nombre');
  await setDoc(refCuenta(user.uid), {
    nombre: nombre.trim(),
    email: user.email,
    estudioProfile: { arquitectoFirma: nombre.trim() },
    createdAt: new Date().toISOString()
  });
  return { id: user.uid, nombre: nombre.trim(), email: user.email, isAdmin: false };
}

export async function ingresar({ correo, clave, nombre, comoAdmin, recordar }) {
  await setPersistence(auth, recordar ? browserLocalPersistence : browserSessionPersistence);
  const { user } = await signInWithEmailAndPassword(auth, correo, clave);
  try {
    const cuenta = await abrirCuenta(user, { comoAdmin, nombre });
    localStorage.setItem(CLAVE_MODO_ADMIN, comoAdmin ? '1' : '');
    return cuenta;
  } catch (err) {
    await signOut(auth);
    throw err;
  }
}

// Sesión que quedó abierta en este equipo, o null
export async function recuperarSesion() {
  if (!auth) return null;
  await auth.authStateReady();
  if (!auth.currentUser) return null;
  try {
    return await abrirCuenta(auth.currentUser, { comoAdmin: localStorage.getItem(CLAVE_MODO_ADMIN) === '1' });
  } catch {
    return null; // Sin conexión o sin permiso: se vuelve a la pantalla de ingreso
  }
}

export const cerrarSesionNube = () => signOut(auth);

export function mensajeErrorAcceso(err) {
  switch (err?.code) {
    case 'auth/invalid-credential':
    case 'auth/wrong-password':
    case 'auth/user-not-found':
      return 'Correo o contraseña incorrectos. Si es tu primera vez con el ingreso nuevo, tocá "Creá tu cuenta".';
    case 'auth/invalid-email':
      return 'Ingresá un correo electrónico válido.';
    case 'auth/too-many-requests':
    case 'auth/quota-exceeded':
      return 'Demasiados intentos por ahora. Probá de nuevo más tarde.';
    case 'auth/network-request-failed':
    case 'unavailable':
      return 'No hay conexión. Revisá internet y probá de nuevo.';
    case 'auth/operation-not-allowed':
      return 'Falta habilitar "Correo electrónico/contraseña" en Firebase Authentication.';
    case 'permission-denied':
      return 'La base de datos no permitió el acceso a esta cuenta. Avisá al administrador.';
    case 'hon/sin-permiso':
      return 'Ese usuario no tiene permiso de administrador.';
    default:
      return 'No se pudo ingresar. Probá de nuevo.';
  }
}

// ============================================================================
// PRESUPUESTOS QUE QUEDARON EN EL NAVEGADOR (LA APP ANTES NO TENÍA NUBE)
// ============================================================================
function leer(clave, vacio) {
  try {
    return JSON.parse(localStorage.getItem(clave)) || vacio;
  } catch {
    return vacio;
  }
}

const marcaSubida = (idLocal) => `hon_subido_a_nube_${idLocal}`;

export const descartarCuentaLocal = (idLocal) => localStorage.setItem(marcaSubida(idLocal), new Date().toISOString());

export function cuentasDelNavegador() {
  return leer('hon_users_v1', [])
    .filter((u) => u?.id && !localStorage.getItem(marcaSubida(u.id)))
    .map((u) => ({
      id: u.id,
      nombre: u.nombre,
      email: u.email,
      perfil: leer(`hon_profile_${u.id}`, {}),
      overrides: leer(`hon_overrides_${u.id}`, {}),
      privados: leer(`hon_priv_rubros_${u.id}`, []),
      presupuestos: leer(`hon_propuestas_${u.id}`, []).filter(
        (p) => p?.id && ((p.itemsCotizados || []).length > 0 || p.cliente?.nombre)
      )
    }))
    .filter((c) => c.presupuestos.length || c.privados.length || Object.keys(c.overrides).length);
}

// La copia del navegador no se borra. Lo que ya esté en la nube tiene prioridad.
export async function subirCuentaLocal(local, cuenta) {
  const enNube = (await getDoc(refCuenta(cuenta.id))).data() || {};
  const perfilNube = Object.fromEntries(Object.entries(enNube.estudioProfile || {}).filter(([, v]) => v));
  const privadosNube = enNube.rubrosPrivados || [];
  const operaciones = [
    (lote) =>
      lote.set(
        refCuenta(cuenta.id),
        {
          estudioProfile: { ...local.perfil, ...perfilNube },
          overridesRubros: { ...local.overrides, ...enNube.overridesRubros },
          rubrosPrivados: [
            ...privadosNube,
            ...local.privados.filter((r) => !privadosNube.some((x) => x.id === r.id))
          ],
          email: cuenta.email
        },
        { merge: true }
      ),
    ...local.presupuestos.map(({ id, ...datos }) => (lote) => lote.set(doc(refPresupuestos(cuenta.id), id), datos)),
    ...leer('hon_proposals_v1', [])
      .filter((p) => p.status === 'PENDIENTE' && p.email === local.email)
      .map((p) => {
        const id = `${cuenta.id}_${p.id}`;
        return (lote) => lote.set(doc(refPropuestas(), id), { ...p, id, uid: cuenta.id, email: cuenta.email });
      })
  ];
  for (let i = 0; i < operaciones.length; i += 100) {
    const lote = writeBatch(db);
    operaciones.slice(i, i + 100).forEach((op) => op(lote));
    await lote.commit();
  }
  descartarCuentaLocal(local.id);
}
