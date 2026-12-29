import { initializeApp } from "https://www.gstatic.com/firebasejs/11.0.2/firebase-app.js";
import {
  getFirestore,
  doc,
  setDoc,
  onSnapshot,
} from "https://www.gstatic.com/firebasejs/11.0.2/firebase-firestore.js";

const firebaseConfig = {
  apiKey: "AIzaSyAtevAhrJSAD_eTIreW6y6h1SU7_ezCCEw",
  authDomain: "reto-52-semanas.firebaseapp.com",
  projectId: "reto-52-semanas",
  storageBucket: "reto-52-semanas.firebasestorage.app",
  messagingSenderId: "812821748697",
  appId: "1:812821748697:web:c283e841ba0882eb7b57c8",
};

const DOC_COLLECTION = "retos";
const DOC_ID = "principal";

let db = null;
let docRef = null;
let ready = false;
let lastPushedAt = null;
let lastKnownRemoteMs = 0;

function setStatus(mode, text) {
  if (typeof window.setCloudSyncStatus === "function") {
    window.setCloudSyncStatus(mode, text);
  }
}

function formatClock(iso) {
  try {
    return new Intl.DateTimeFormat("es-DO", {
      hour: "2-digit",
      minute: "2-digit",
    }).format(new Date(iso));
  } catch {
    return "";
  }
}

function nextMonotonicISO(candidateISO) {
  const candidateMs = candidateISO ? Date.parse(candidateISO) : Date.now();
  const safeMs = Math.max(Date.now(), candidateMs, lastKnownRemoteMs + 1000);
  lastKnownRemoteMs = safeMs;
  return new Date(safeMs).toISOString();
}

async function saveToCloud(payload) {
  if (!ready || !docRef) {
    setStatus("offline", "Guardado local (sin conexión)");
    return;
  }

  // Garantiza que una edición local siempre sea más reciente que el último estado remoto,
  // incluso si el reloj del celular está atrasado respecto a la PC.
  const safeUpdatedAt = nextMonotonicISO(payload.updatedAt);
  lastPushedAt = safeUpdatedAt;

  try {
    setStatus("syncing", "Sincronizando con la nube...");
    await setDoc(docRef, {
      startDate: String(payload.startDate),
      weeklyStep: Number(payload.weeklyStep),
      actuals: payload.actuals.map((v) => (v === null || v === undefined ? null : Number(v))),
      updatedAt: safeUpdatedAt,
    });
    const time = formatClock(safeUpdatedAt);
    setStatus("synced", time ? `Sincronizado en la nube (${time})` : "Sincronizado en la nube");
  } catch (err) {
    console.warn("Error al sincronizar con Firestore:", err);
    setStatus("offline", "Error al sincronizar (guardado local)");
  }
}

window.cloudSync = {
  save: saveToCloud,
};

function startSync() {
  try {
    const app = initializeApp(firebaseConfig);
    db = getFirestore(app);
    docRef = doc(db, DOC_COLLECTION, DOC_ID);
    ready = true;

    setStatus("syncing", "Conectando a la nube...");

    onSnapshot(
      docRef,
      (snapshot) => {
        // Ignorar snapshots locales intermedios generados por nuestra propia escritura
        if (snapshot.metadata && snapshot.metadata.hasPendingWrites) {
          return;
        }

        if (!snapshot.exists()) {
          if (typeof window.getCurrentAppPayload === "function") {
            saveToCloud(window.getCurrentAppPayload());
          }
          return;
        }

        const remote = snapshot.data();
        if (!remote || !Array.isArray(remote.actuals)) return;

        const remoteMs = remote.updatedAt ? Date.parse(remote.updatedAt) : 0;
        if (remoteMs > lastKnownRemoteMs) {
          lastKnownRemoteMs = remoteMs;
        }

        // Ignorar eco de nuestro propio guardado reciente
        if (remote.updatedAt && remote.updatedAt === lastPushedAt) {
          return;
        }

        const localPayload =
          typeof window.getCurrentAppPayload === "function"
            ? window.getCurrentAppPayload()
            : null;
        const localMs =
          localPayload && localPayload.updatedAt
            ? Date.parse(localPayload.updatedAt)
            : 0;

        if (!localMs || remoteMs > localMs) {
          if (typeof window.applyRemoteState === "function") {
            window.applyRemoteState(remote);
          }
          const time = remote.updatedAt ? formatClock(remote.updatedAt) : "";
          setStatus(
            "synced",
            time ? `Sincronizado en la nube (${time})` : "Sincronizado en la nube"
          );
        } else if (localMs === remoteMs) {
          const time = remote.updatedAt ? formatClock(remote.updatedAt) : "";
          setStatus(
            "synced",
            time ? `Sincronizado en la nube (${time})` : "Sincronizado en la nube"
          );
        }
      },
      (err) => {
        console.warn("Error escuchando Firestore:", err);
        setStatus("offline", "Guardado local (sin conexión)");
      }
    );

    window.addEventListener("online", () => {
      if (typeof window.getCurrentAppPayload === "function") {
        saveToCloud(window.getCurrentAppPayload());
      }
    });

    window.addEventListener("offline", () => {
      setStatus("offline", "Guardado local (sin conexión)");
    });
  } catch (err) {
    console.warn("No se pudo iniciar Firebase:", err);
    setStatus("offline", "Guardado local (sin conexión)");
  }
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", startSync);
} else {
  startSync();
}
