import { initializeApp } from 'firebase/app';
import { initializeFirestore } from 'firebase/firestore';

const firebaseConfig = {
  apiKey: "AIzaSyCQKDbZF3T6kVYl_qIWxcalwH2ATgR3uZU",
  authDomain: "steam-logic-5cf5x.firebaseapp.com",
  projectId: "steam-logic-5cf5x",
  storageBucket: "steam-logic-5cf5x.firebasestorage.app",
  messagingSenderId: "224545956217",
  appId: "1:224545956217:web:f06167c0c0a83a20b88fa8"
};

// Initialize Firebase App
const app = initializeApp(firebaseConfig);

// Initialize Firestore with the custom database ID and long polling enabled 
// to prevent iframe cross-origin WebSocket block errors.
export const db = initializeFirestore(app, {
  experimentalForceLongPolling: true,
}, "ai-studio-fahrtkostenrechn-8804c5ef-c7f2-4a67-951b-bf4e12c0a40b");
