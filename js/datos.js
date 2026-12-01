// Capa de datos: Firebase (Auth + Firestore) o modo demostración (localStorage).
// Las pantallas solo usan las funciones de "Datos".
import { FIREBASE } from './config.js';
import { SEMILLA } from './semilla.js';
import { id as nuevoId } from './util.js';

const FB = 'https://www.gstatic.com/firebasejs/10.12.2/';
export const DEMO = !FIREBASE.apiKey || new URLSearchParams(location.search).has('demo');

function trozos(lista, n = 400) {
  const out = [];
  for (let i = 0; i < lista.length; i += n) out.push(lista.slice(i, i + n));
  return out;
}
const limpio = o => JSON.parse(JSON.stringify(o)); // Firestore no acepta undefined

// ───────────────────────── Firebase ─────────────────────────
async function crearFirebase() {
  const [{ initializeApp }, A, F] = await Promise.all([
    import(FB + 'firebase-app.js'), import(FB + 'firebase-auth.js'), import(FB + 'firebase-firestore.js'),
  ]);
  const app = initializeApp(FIREBASE);
  const auth = A.getAuth(app);
  const db = F.initializeFirestore(app, { localCache: F.persistentLocalCache({ tabManager: F.persistentMultipleTabManager() }) });
  const ref = (c, i) => F.doc(db, c, i);

  return {
    alEntrar(cb) {
      return A.onAuthStateChanged(auth, async u => {
        if (!u) return cb(null);
        let perfil = null;
        try { perfil = (await F.getDoc(ref('usuarios', u.uid))).data() || null; } catch (e) { /* sin permiso */ }
        cb({ uid: u.uid, email: u.email, nombre: perfil?.nombre || u.email, rol: perfil?.rol || null });
      });
    },
    entrar: (mail, clave) => A.signInWithEmailAndPassword(auth, mail, clave),
    salir: () => A.signOut(auth),
    olvideClave: mail => A.sendPasswordResetEmail(auth, mail),

    escucharCatalogos(cb) {
      return F.onSnapshot(ref('config', 'catalogos'), s => cb(s.exists() ? s.data() : null));
    },
    guardarCatalogos: cat => F.setDoc(ref('config', 'catalogos'), limpio(cat)),

    escucharCargas(desde, cb, err) {
      const q = F.query(F.collection(db, 'cargas'), F.where('fecha', '>=', desde));
      return F.onSnapshot(q, s => cb(s.docs.map(d => ({ ...d.data(), id: d.id, creada: d.data().creada?.toMillis?.() ?? d.data().creada ?? 0 }))), err);
    },
    async guardarCarga(c, usuario) {
      const { id, ...datos } = c;
      if (id) return F.updateDoc(ref('cargas', id), limpio({ ...datos, editada: Date.now(), creada: undefined }));
      return F.addDoc(F.collection(db, 'cargas'), {
        ...limpio(datos), creada: F.serverTimestamp(), usuario: { uid: usuario.uid, nombre: usuario.nombre },
      });
    },
    borrarCarga: id => F.deleteDoc(ref('cargas', id)),
    async importarCargas(lista) {
      for (const t of trozos(lista)) {
        const b = F.writeBatch(db);
        t.forEach(c => { const { id, ...d } = c; b.set(ref('cargas', id), limpio(d)); });
        await b.commit();
      }
    },

    escucharRecepciones(desde, cb, err) {
      const q = F.query(F.collection(db, 'recepciones'), F.where('fecha', '>=', desde));
      return F.onSnapshot(q, s => cb(s.docs.map(d => ({ ...d.data(), id: d.id }))), err);
    },
    async guardarRecepciones(lista) {
      for (const t of trozos(lista)) {
        const b = F.writeBatch(db);
        t.forEach(r => { const { id, ...d } = r; b.set(ref('recepciones', id), limpio({ ...d, subida: Date.now() })); });
        await b.commit();
      }
    },

    escucharUsuarios(cb) {
      return F.onSnapshot(F.collection(db, 'usuarios'), s => cb(s.docs.map(d => ({ ...d.data(), uid: d.id }))));
    },
    // Crea el usuario con una segunda instancia de Firebase para no cerrar la sesión del administrador.
    async crearUsuario(mail, clave, nombre, rol) {
      const sec = initializeApp(FIREBASE, 'alta-' + Date.now());
      const a2 = A.getAuth(sec);
      try {
        const { user } = await A.createUserWithEmailAndPassword(a2, mail, clave);
        await F.setDoc(ref('usuarios', user.uid), { nombre, rol, email: mail });
        await A.signOut(a2);
      } finally {
        const { deleteApp } = await import(FB + 'firebase-app.js');
        deleteApp(sec);
      }
    },
    guardarUsuario: (u) => F.setDoc(ref('usuarios', u.uid), { nombre: u.nombre, rol: u.rol, email: u.email || '' }),
  };
}

// ───────────────────────── Demostración ─────────────────────────
function crearDemo() {
  const CLAVE = 'cargas_demo_v1';
  const rol = new URLSearchParams(location.search).get('rol') === 'encargado' ? 'encargado' : 'admin';
  const yo = { uid: 'demo-' + rol, email: 'demo@ejemplo', nombre: rol === 'admin' ? 'Administrador (demo)' : 'Encargado (demo)', rol };
  let st;
  try { st = JSON.parse(localStorage.getItem(CLAVE)); } catch (e) { st = null; }
  st = st || { catalogos: SEMILLA, cargas: {}, recepciones: {}, usuarios: { [yo.uid]: yo } };
  const subs = new Set();
  const guardar = () => {
    try { localStorage.setItem(CLAVE, JSON.stringify(st)); } catch (e) { /* sin espacio o bloqueado */ }
    subs.forEach(f => f());
  };
  const escuchar = f => { subs.add(f); f(); return () => subs.delete(f); };

  return {
    alEntrar(cb) { setTimeout(() => cb(yo)); return () => {}; },
    entrar: async () => {}, salir: async () => { localStorage.removeItem(CLAVE); location.reload(); }, olvideClave: async () => {},
    escucharCatalogos: cb => escuchar(() => cb(st.catalogos)),
    guardarCatalogos: async c => { st.catalogos = limpio(c); guardar(); },
    escucharCargas: (desde, cb) => escuchar(() => cb(Object.values(st.cargas).filter(c => c.fecha >= desde))),
    guardarCarga: async (c, u) => {
      if (c.id) st.cargas[c.id] = { ...st.cargas[c.id], ...limpio(c), editada: Date.now() };
      else { const i = nuevoId(); st.cargas[i] = { ...limpio(c), id: i, creada: Date.now(), usuario: { uid: u.uid, nombre: u.nombre } }; }
      guardar();
    },
    borrarCarga: async i => { delete st.cargas[i]; guardar(); },
    importarCargas: async l => { l.forEach(c => { st.cargas[c.id] = limpio(c); }); guardar(); },
    escucharRecepciones: (desde, cb) => escuchar(() => cb(Object.values(st.recepciones).filter(r => r.fecha >= desde))),
    guardarRecepciones: async l => { l.forEach(r => { st.recepciones[r.id] = { ...limpio(r), subida: Date.now() }; }); guardar(); },
    escucharUsuarios: cb => escuchar(() => cb(Object.values(st.usuarios))),
    crearUsuario: async (email, _c, nombre, rol) => { const i = nuevoId(); st.usuarios[i] = { uid: i, email, nombre, rol }; guardar(); },
    guardarUsuario: async u => { st.usuarios[u.uid] = u; guardar(); },
  };
}

export const Datos = DEMO ? crearDemo() : await crearFirebase();
