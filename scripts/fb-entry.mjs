export { initializeApp } from 'firebase/app';
export {
  initializeAuth, getAuth, indexedDBLocalPersistence, browserLocalPersistence, onAuthStateChanged,
  signInWithEmailAndPassword, createUserWithEmailAndPassword, sendEmailVerification,
  sendPasswordResetEmail, signOut, updateProfile, reload
} from 'firebase/auth';
export {
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager, memoryLocalCache,
  doc, collection, onSnapshot, setDoc, updateDoc, deleteDoc, writeBatch, deleteField, FieldPath,
  serverTimestamp, getDoc, terminate, clearIndexedDbPersistence, waitForPendingWrites, runTransaction
} from 'firebase/firestore';
