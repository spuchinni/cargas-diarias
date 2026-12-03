// Capa de datos: Firebase (Auth + Firestore) o modo demostración (localStorage).
// Las pantallas solo usan las funciones de "Datos".
import { FIREBASE } from './config.js';
import { id as nuevoId } from './util.js';

const FB = 'https://www.gstatic.com/firebasejs/10.12.2/';
export const DEMO = !FIREBASE.apiKey || new URLSearchParams(location.search).has('demo');

// Los encargados entran con un usuario (ej. "juan"); en Firebase queda como juan@<DOMINIO>.
// Quien tiene mail real entra con su mail.
export const DOMINIO = 'gestion-cargas.ada';
export const aMail = u => (u.includes('@') ? u : `${u}@${DOMINIO}`).trim().toLowerCase();
// juan@dominio o juan.r2@dominio (cuenta nueva después de darle otra contraseña) → "juan".
export const deMail = m => String(m || '').replace('@' + DOMINIO, '').replace(/\.r\d+$/, '');
const clave = u => u.trim().toLowerCase(); // nombre de usuario como clave de "logins"

function trozos(lista, n = 400) {
  const out = [];
  for (let i = 0; i < lista.length; i += n) out.push(lista.slice(i, i + n));
  return out;
}
const limpio = o => JSON.parse(JSON.stringify(o)); // Firestore no acepta undefined

// ───────────────────────── Firebase ─────────────────────────
async function crearFirebase() {
  const [{ initializeApp, deleteApp }, A, F] = await Promise.all([
    import(FB + 'firebase-app.js'), import(FB + 'firebase-auth.js'), import(FB + 'firebase-firestore.js'),
  ]);
  const app = initializeApp(FIREBASE);
  const auth = A.getAuth(app);
  // La sesión se cierra al cerrar la ventana.
  await A.setPersistence(auth, A.browserSessionPersistence);
  const db = F.initializeFirestore(app, { localCache: F.persistentLocalCache({ tabManager: F.persistentMultipleTabManager() }) });
  const ref = (c, i) => F.doc(db, c, i);
  const lista = (q, cb, err) => F.onSnapshot(q, s => cb(s.docs.map(d => ({ ...d.data(), id: d.id }))), err);

  return {
    alEntrar(cb) {
      return A.onAuthStateChanged(auth, async u => {
        if (!u) return cb(null);
        let perfil = null;
        try { perfil = (await F.getDoc(ref('usuarios', u.uid))).data() || null; } catch (e) { /* sin permiso */ }
        cb({ uid: u.uid, email: u.email, nombre: perfil?.nombre || deMail(u.email),
          rol: perfil?.bloqueado ? null : perfil?.rol || null, bloqueado: !!perfil?.bloqueado });
      });
    },
    // logins/<usuario> dice con qué cuenta entra hoy ese usuario (cambia al darle una contraseña nueva).
    async entrar(usuario, pass) {
      let mail = aMail(usuario);
      try { const l = await F.getDoc(ref('logins', clave(usuario))); if (l.exists()) mail = l.data().email; } catch (e) { /* prueba directo */ }
      return A.signInWithEmailAndPassword(auth, mail, pass);
    },
    salir: () => A.signOut(auth),

    // Colecciones de recursos: fleteros, lugares, choferes.
    escuchar: (col, cb, err) => lista(F.collection(db, col), cb, err),
    async guardar(col, doc) {
      const { id, ...d } = doc;
      if (id) { await F.setDoc(ref(col, id), limpio(d), { merge: true }); return id; }
      const r = await F.addDoc(F.collection(db, col), { ...limpio(d), creado: Date.now() });
      return r.id;
    },

    // Viajes con algún tramo desde "desde", o todavía abiertos.
    escucharViajes(desde, cb, err) {
      const a = new Map(), b = new Map();
      const junto = () => cb([...new Map([...a, ...b]).values()]);
      const conv = d => ({ ...d.data(), id: d.id, creada: d.data().creada?.toMillis?.() ?? d.data().creada ?? 0 });
      const u1 = F.onSnapshot(F.query(F.collection(db, 'viajes'), F.where('ultima', '>=', desde)),
        s => { a.clear(); s.docs.forEach(d => a.set(d.id, conv(d))); junto(); }, err);
      const u2 = F.onSnapshot(F.query(F.collection(db, 'viajes'), F.where('cerrado', '==', false)),
        s => { b.clear(); s.docs.forEach(d => b.set(d.id, conv(d))); junto(); }, err);
      return () => { u1(); u2(); };
    },
    async guardarViaje(v, usuario) {
      const { id, ...datos } = v;
      if (id) return F.updateDoc(ref('viajes', id), limpio({ ...datos, creada: undefined, usuario: undefined, editado: Date.now(), editadoPor: usuario.nombre }));
      const r = await F.addDoc(F.collection(db, 'viajes'), {
        ...limpio(datos), creada: F.serverTimestamp(), usuario: { uid: usuario.uid, nombre: usuario.nombre },
      });
      return r.id;
    },
    borrarViaje: id => F.deleteDoc(ref('viajes', id)),
    borrar: (col, id) => F.deleteDoc(ref(col, id)),

    escucharRecepciones(desde, cb, err) {
      return lista(F.query(F.collection(db, 'recepciones'), F.where('fecha', '>=', desde)), cb, err);
    },
    async guardarRecepciones(l) {
      for (const t of trozos(l)) {
        const b = F.writeBatch(db);
        t.forEach(r => { const { id, ...d } = r; b.set(ref('recepciones', id), limpio({ ...d, subida: Date.now() })); });
        await b.commit();
      }
    },

    escucharUsuarios: cb => F.onSnapshot(F.collection(db, 'usuarios'), s => cb(s.docs.map(d => ({ ...d.data(), uid: d.id })))),
    // Crea el usuario con una segunda instancia de Firebase para no cerrar la sesión del administrador.
    // El administrador cambia nombre, rol o bloqueo de un usuario (no su contraseña).
    guardarUsuario: (uid, cambios) => F.setDoc(ref('usuarios', uid), limpio(cambios), { merge: true }),
    // Nombre de usuario corto para entrar (ej. "fojeda" en vez de juan@empresa.com).
    // mailCuenta = mail de la cuenta de Firebase (por si el perfil no lo tiene guardado).
    async cambiarUsuario(u, nuevo, mailCuenta) {
      const mail = u.email || mailCuenta;
      const real = u.mailReal || (mail && !mail.endsWith('@' + DOMINIO) ? mail : null);
      await F.setDoc(ref('logins', nuevo), { email: mail });
      if (u.usuario && u.usuario !== nuevo && !u.usuario.includes('@')) await F.deleteDoc(ref('logins', u.usuario));
      await F.setDoc(ref('usuarios', u.uid), limpio({ usuario: nuevo, email: mail, mailReal: real || undefined }), { merge: true });
    },
    // Cada uno cambia su propia contraseña (Firebase pide la actual).
    async cambiarClave(actual, nueva) {
      const u = auth.currentUser;
      await A.reauthenticateWithCredential(u, A.EmailAuthProvider.credential(u.email, actual));
      await A.updatePassword(u, nueva);
    },
    async crearUsuario(usuario, pass, nombre, rol) {
      const mail = aMail(usuario);
      const uid = await this._cuenta(mail, pass);
      await F.setDoc(ref('usuarios', uid), { nombre, rol, email: mail, usuario: clave(usuario), version: 1 });
      await F.setDoc(ref('logins', clave(usuario)), { email: mail });
    },
    // Contraseña nueva para otro usuario: Firebase no deja cambiarla sin servidor, así que se crea
    // una cuenta nueva (juan.r2@…) con esa contraseña, se copia el perfil y "juan" pasa a entrar con ella.
    // La cuenta vieja queda bloqueada. Vale también para los que entran con mail real
    // (juan@empresa.com sigue entrando escribiendo ese mail).
    async nuevaClave(u, pass) {
      const usuario = clave(u.usuario || deMail(u.email));
      const version = (u.version || 1) + 1;
      const mail = `${usuario.replace(/[^a-z0-9._-]/g, '_')}.r${version}@${DOMINIO}`;
      const real = u.mailReal || (!u.email.endsWith('@' + DOMINIO) ? u.email : null);
      const uid = await this._cuenta(mail, pass);
      await F.setDoc(ref('usuarios', uid), limpio({ nombre: u.nombre, rol: u.rol, email: mail, usuario, version, bloqueado: !!u.bloqueado, antes: u.uid, mailReal: real || undefined }));
      await F.setDoc(ref('logins', usuario), { email: mail });
      if (real) await F.setDoc(ref('logins', clave(real)), { email: mail }); // sigue pudiendo entrar con su mail
      await F.setDoc(ref('usuarios', u.uid), { bloqueado: true, reemplazado: uid }, { merge: true });
      return 'ok';
    },
    // Crea una cuenta con una segunda instancia de Firebase para no cerrar la sesión del administrador.
    async _cuenta(mail, pass) {
      const sec = initializeApp(FIREBASE, 'alta-' + Date.now());
      const a2 = A.getAuth(sec);
      try {
        const { user } = await A.createUserWithEmailAndPassword(a2, mail, pass);
        await A.signOut(a2);
        return user.uid;
      } finally { deleteApp(sec); }
    },
  };
}

// ───────────────────────── Demostración ─────────────────────────
function crearDemo() {
  const CLAVE = 'cargas_demo_v3';
  const pedido = new URLSearchParams(location.search).get('rol');
  const rol = ['encargado', 'robot', 'facturacion'].includes(pedido) ? pedido : 'admin';
  const yo = { uid: 'demo-' + rol, email: 'demo', nombre: { admin: 'Administrador (demo)', encargado: 'Encargado (demo)', robot: 'Robot (demo)', facturacion: 'Facturación (demo)' }[rol], rol };
  let st;
  try { st = JSON.parse(localStorage.getItem(CLAVE)); } catch (e) { st = null; }
  st = st || { fleteros: {}, lugares: {}, choferes: {}, viajes: {}, recepciones: {}, usuarios: { [yo.uid]: yo } };
  let dentro = sessionStorage.getItem('demo_dentro') === '1';
  let alCambiar = () => {};
  const subs = new Set();
  const guardar = () => {
    try { localStorage.setItem(CLAVE, JSON.stringify(st)); } catch (e) { /* sin espacio */ }
    subs.forEach(f => f());
  };
  const escuchar = f => { subs.add(f); f(); return () => subs.delete(f); };

  return {
    alEntrar(cb) { alCambiar = cb; setTimeout(() => cb(dentro ? yo : null)); return () => {}; },
    entrar: async () => { dentro = true; sessionStorage.setItem('demo_dentro', '1'); alCambiar(yo); },
    salir: async () => { dentro = false; sessionStorage.removeItem('demo_dentro'); alCambiar(null); },
    escuchar: (col, cb) => escuchar(() => cb(Object.values(st[col] || {}))),
    guardar: async (col, d) => { const i = d.id || nuevoId(); st[col] = st[col] || {}; st[col][i] = { ...(st[col][i] || {}), ...limpio(d), id: i }; guardar(); return i; },
    escucharViajes: (desde, cb) => escuchar(() => cb(Object.values(st.viajes).filter(v => v.ultima >= desde || v.cerrado === false))),
    guardarViaje: async (v, u) => {
      if (v.id) { st.viajes[v.id] = { ...st.viajes[v.id], ...limpio(v), editado: Date.now(), editadoPor: u.nombre }; guardar(); return v.id; }
      const i = nuevoId();
      st.viajes[i] = { ...limpio(v), id: i, creada: Date.now(), usuario: { uid: u.uid, nombre: u.nombre } };
      guardar(); return i;
    },
    borrarViaje: async i => { delete st.viajes[i]; guardar(); },
    borrar: async (col, i) => { delete (st[col] || {})[i]; guardar(); },
    escucharRecepciones: (desde, cb) => escuchar(() => cb(Object.values(st.recepciones).filter(r => r.fecha >= desde))),
    guardarRecepciones: async l => { l.forEach(r => { st.recepciones[r.id] = { ...limpio(r), subida: Date.now() }; }); guardar(); },
    escucharUsuarios: cb => escuchar(() => cb(Object.values(st.usuarios))),
    guardarUsuario: async (uid, c) => { st.usuarios[uid] = { ...st.usuarios[uid], ...c }; guardar(); },
    cambiarClave: async () => {},
    nuevaClave: async () => 'ok',
    cambiarUsuario: async (u, nuevo) => { st.usuarios[u.uid] = { ...st.usuarios[u.uid], usuario: nuevo }; guardar(); },
    crearUsuario: async (usuario, _c, nombre, rol) => { const i = nuevoId(); st.usuarios[i] = { uid: i, email: aMail(usuario), nombre, rol }; guardar(); },
  };
}

export const Datos = DEMO ? crearDemo() : await crearFirebase();
