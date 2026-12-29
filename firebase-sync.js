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

function setStatus(mode, text) {
  if (typeof window.setCloudSyncStatus === "function") {
    window.setCloudSyncStatus(mode, text);
  }
}

async function saveToCloud(payload) {
  if (!ready || !docRef) {
    setStatus("offline", "Guardado local (sin conexión)");
    return;
  }

  try {
    setStatus("syncing", "Sincronizando con la nube...");
    lastPushedAt = payload.updatedAt;
    await setDoc(docRef, {
      startDate: payload.startDate,
      weeklyStep: payload.weeklyStep,
      actuals: payload.actuals,
      updatedAt: payload.updatedAt,
    });
    const time = new Intl.DateTimeFormat("es-DO", {
      hour: "2-digit",
      minute: "2-digit",
    }).format(new Date(payload.updatedAt));
    setStatus("synced", `Sincronizado en la nube (${time})`);
  } catch (err) {
    console.warn("Error al sincronizar con Firestore:", err);
    setStatus("offline", "Guardado local (sin conexión)");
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
        if (!snapshot.exists()) {
          // Primera vez: subir el estado local actual a Firestore
          if (typeof window.getCurrentAppPayload === "function") {
            saveToCloud(window.getCurrentAppPayload());
          }
          return;
        }

        const remote = snapshot.data();
        if (!remote || !Array.isArray(remote.actuals)) return;

        // Ignorar eco de nuestro propio guardado reciente
        if (remote.updatedAt && remote.updatedAt === lastPushedAt) {
          return;
        }

        const localPayload =
          typeof window.getCurrentAppPayload === "function"
            ? window.getCurrentAppPayload()
            : null;

        const remoteTime = remote.updatedAt ? Date.parse(remote.updatedAt) : 0;
        const localTime =
          localPayload && localPayload.updatedAt
            ? Date.parse(localPayload.updatedAt)
            : 0;

        // Si el remoto es más reciente (o el dispositivo local aún no ha guardado), aplicar remoto
        if (!localTime || remoteTime >= localTime) {
          if (typeof window.applyRemoteState === "function") {
            window.applyRemoteState(remote);
          }
          const time = remote.updatedAt
            ? new Intl.DateTimeFormat("es-DO", {
                hour: "2-digit",
                minute: "2-digit",
              }).format(new Date(remote.updatedAt))
            : "";
          setStatus(
            "synced",
            time
              ? `Sincronizado en la nube (${time})`
              : "Sincronizado en la nube"
          );
        } else if (localPayload) {
          // Si local es más nuevo (editado offline), subirlo a la nube
          saveToCloud(localPayload);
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
