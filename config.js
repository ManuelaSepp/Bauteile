// ===== Einstellungen für die Inventur-App =====
// 1) Firebase: Werte aus der Firebase-Konsole einfügen
//    (Projekteinstellungen -> Allgemein -> Meine Apps -> Web-App -> "Konfiguration").
//    Solange apiKey leer ist, läuft die App im LOKAL-MODUS (Daten nur auf diesem Gerät).
window.FIREBASE_CONFIG = {
  apiKey: "",
  authDomain: "",
  projectId: "",
  storageBucket: "",
  messagingSenderId: "",
  appId: ""
};

// 2) Wer darf rein? Die Google-Adresse(n), mit der/denen du dich anmeldest.
//    Muss mit den Firestore-Regeln (firestore.rules) übereinstimmen.
window.ERLAUBTE_EMAILS = ["deine.adresse@gmail.com"];

// 3) Adresse der App (steht in den QR-Codes). Repository heißt "Bauteile".
window.APP_URL = "https://manuelasepp.github.io/Bauteile/";
