// Firebase connection for Snap Booth — its own free project "snapbooth-wcw" (not shared with any other site)
const V = '10.12.2';
const base = `https://www.gstatic.com/firebasejs/${V}/`;
const [{ initializeApp }, A, D] = await Promise.all([
  import(base + 'firebase-app.js'), import(base + 'firebase-auth.js'), import(base + 'firebase-database.js'),
]);

export const OWNER = 'tanaphon@wangchan.ac.th';
const app = initializeApp({
  apiKey: 'AIzaSyC80uQAj36Gh2rsKTvjuCLn_0CArrhYSdY',
  authDomain: 'snapbooth-wcw.firebaseapp.com',
  projectId: 'snapbooth-wcw',
  appId: '1:486091173385:web:13267d118dc1629e4792d8',
  databaseURL: 'https://snapbooth-wcw-default-rtdb.asia-southeast1.firebasedatabase.app',
}, 'snapbooth');

export const auth = A.getAuth(app);
export const db = D.getDatabase(app);
export const { ref, onValue, update, get, set, remove, runTransaction, serverTimestamp } = D;
export const R = (p = '') => D.ref(db, 'booth' + (p ? '/' + p : ''));
export const onUser = cb => A.onAuthStateChanged(auth, cb);
export const ready = new Promise(r => { const off = A.onAuthStateChanged(auth, u => { off(); r(u); }); });
export async function anon(){ await ready; if (!auth.currentUser) await A.signInAnonymously(auth); return auth.currentUser; }
export async function google(){ const p = new A.GoogleAuthProvider(); p.setCustomParameters({ prompt: 'select_account' }); return A.signInWithPopup(auth, p); }
export const logout = () => A.signOut(auth);
export const emailKey = e => String(e || '').toLowerCase().replaceAll('.', ',');

// random secret used as the private address of a customer's photo
export function secret(n = 10){
  const a = 'abcdefghijkmnpqrstuvwxyz23456789', b = crypto.getRandomValues(new Uint8Array(n));
  return [...b].map(x => a[x % a.length]).join('');
}
export const qNo = n => 'A' + String(n).padStart(3, '0');
export const today = () => new Date().toLocaleDateString('sv');

// customer/staff ticket creation: atomic { seq+1, q/n, keys/n } — retried if someone else took the number first
export async function takeTicket(name, extra = {}){
  for (let i = 0; i < 6; i++) {
    const cur = (await D.get(R('seq'))).val() || 0, n = cur + 1, k = secret();
    const t = { n, name: (name || '').trim().slice(0, 30) || 'ลูกค้า', status: 'waiting', ord: n,
      createdAt: Date.now(), uid: auth.currentUser.uid, ...extra };
    try {
      await D.update(R(), { seq: n, ['q/' + n]: t, ['keys/' + n]: k });
      return { ...t, k };
    } catch (e) { if (i === 5) throw e; await new Promise(r => setTimeout(r, 150 + Math.random() * 300)); }
  }
}
