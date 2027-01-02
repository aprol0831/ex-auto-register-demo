// public/firebase.js 的來源。升級套件後執行 npm run build。
export {initializeApp} from 'firebase/app';
export {getAuth,connectAuthEmulator,onAuthStateChanged,signInWithPopup,signInWithCredential,GoogleAuthProvider,signOut} from 'firebase/auth';
export {getFirestore,connectFirestoreEmulator,collection,doc,query,orderBy,limit,onSnapshot,runTransaction,setDoc,deleteDoc,serverTimestamp} from 'firebase/firestore';
