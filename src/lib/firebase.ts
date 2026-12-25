import { initializeApp } from 'firebase/app';
import { getAuth, GoogleAuthProvider } from 'firebase/auth';
import {
  getFirestore,
  initializeFirestore,
  persistentLocalCache,
  persistentMultipleTabManager,
  type Firestore,
} from 'firebase/firestore';
import firebaseConfig from '../../firebase-applet-config.json';

const app = initializeApp(firebaseConfig);

let firestoreDb: Firestore;
let offlinePersistenceEnabled = false;

try {
  // Hybrid Desktop Accounting Engine: Enable IndexedDB persistent local cache with multi-tab sync
  firestoreDb = initializeFirestore(
    app,
    {
      localCache: persistentLocalCache({
        tabManager: persistentMultipleTabManager(),
      }),
    },
    firebaseConfig.firestoreDatabaseId
  );
  offlinePersistenceEnabled = true;
} catch {
  // Fallback if Firestore was already initialized or IndexedDB is restricted in the current context
  firestoreDb = getFirestore(app, firebaseConfig.firestoreDatabaseId);
}

export const db = firestoreDb;
export const isOfflinePersistenceActive = offlinePersistenceEnabled;
export const auth = getAuth(app);
export const googleProvider = new GoogleAuthProvider();
