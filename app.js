// ============================================================
// RAPPORTINO DI CANTIERE DIGITALE (Mod. 22.03)
// - Caposquadra (telefono): compila la pagina 1 e la invia. Dopo l'invio non la vede più.
// - Responsabile (PC): riceve i rapportini, scrive le ore (pagina 2), convalida e scrive su Excel.
// I dati passano da Firebase (Firestore); le regole di sicurezza stanno in firebase/firestore.rules.
// Gli elenchi di operai e commesse arrivano dal file Excel Master_Operai (mai scritti nel codice).
// ============================================================

import { firebaseConfig, DOMINIO_ACCESSI } from './firebase-config.js';
import { initializeApp, deleteApp } from 'https://www.gstatic.com/firebasejs/10.14.1/firebase-app.js';
import {
  getAuth, initializeAuth, inMemoryPersistence, onAuthStateChanged, signInWithEmailAndPassword,
  createUserWithEmailAndPassword, signOut, connectAuthEmulator, updatePassword, reauthenticateWithCredential,
  EmailAuthProvider
} from 'https://www.gstatic.com/firebasejs/10.14.1/firebase-auth.js';
import {
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager, doc, collection, getDoc,
  getDocFromCache, getDocFromServer, getDocs, setDoc, updateDoc, deleteDoc, onSnapshot, query, where, serverTimestamp, writeBatch,
  waitForPendingWrites, connectFirestoreEmulator, arrayUnion, arrayRemove
} from 'https://www.gstatic.com/firebasejs/10.14.1/firebase-firestore.js';

// ---------------------------------------------------------------- utilità
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const oggiISO = () => new Date().toLocaleDateString('sv-SE'); // AAAA-MM-GG
const dataIT = iso => { const [a, m, g] = String(iso || '').split('-'); return g ? `${g}/${m}/${a}` : ''; };
const dataOraIT = ts => {
  const d = ts?.toDate ? ts.toDate() : (ts ? new Date(ts) : null);
  return d ? d.toLocaleString('it-IT', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '';
};
const num = v => { const n = parseFloat(String(v ?? '').replace(',', '.')); return isNaN(n) ? 0 : n; };
const fmtOre = n => (Math.round(n * 100) / 100).toString().replace('.', ',');
const MESI = ['Gennaio', 'Febbraio', 'Marzo', 'Aprile', 'Maggio', 'Giugno', 'Luglio', 'Agosto', 'Settembre', 'Ottobre', 'Novembre', 'Dicembre'];
const VOCI_ORE = [['or', 'Ord. D'], ['sd', 'Straord. D'], ['on', 'Ord. N'], ['sn', 'Straord. N'], ['v', 'Viaggio'], ['rol', 'ROL']];
// Tutte le colonne delle ore in Excel (D..J): la Malattia (J) si usa solo per le assenze (8.7)
const VOCI_ORE_EXCEL = [...VOCI_ORE, ['malattia', 'Malattia']];
// righe ore della pagina 2: nelle assenze compare anche la Malattia
const vociVisibili = () => (stato.aperto?.dati?.assenza ? VOCI_ORE_EXCEL : VOCI_ORE);
const ls = {
  get(k) { try { return JSON.parse(localStorage.getItem(k)); } catch (_) { return null; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (_) {} },
  del(k) { try { localStorage.removeItem(k); } catch (_) {} }
};

function avviso(testo, tipo = '') {
  const el = document.createElement('div');
  el.className = `avviso-pop ${tipo}`;
  el.textContent = testo;
  $('avvisi').appendChild(el);
  setTimeout(() => el.remove(), tipo === 'errore' ? 7000 : 4000);
}

// Finestra di dialogo: restituisce il valore del bottone premuto (o null se chiusa)
function finestra(titolo, html, bottoni = [{ testo: 'OK', valore: true, primario: true }]) {
  $('finestraTitolo').textContent = titolo;
  $('finestraCorpo').innerHTML = html;
  const box = $('finestraBottoni');
  box.innerHTML = '';
  $('finestra').hidden = false;
  return new Promise(resolve => {
    bottoni.forEach(b => {
      const btn = document.createElement('button');
      btn.className = `btn ${b.primario ? 'primario' : ''} ${b.pericolo ? 'pericolo' : ''}`;
      btn.textContent = b.testo;
      btn.onclick = () => { $('finestra').hidden = true; resolve(b.valore); };
      box.appendChild(btn);
    });
  });
}
const conferma = (titolo, html, si = 'Conferma') =>
  finestra(titolo, html, [{ testo: 'Annulla', valore: false }, { testo: si, valore: true, primario: true }]);

function mostraSchermo(id) {
  ['scrAvvio', 'scrConfig', 'scrLogin', 'scrNonAbilitato', 'scrApp'].forEach(s => { $(s).hidden = s !== id; });
}

const codiceValido = c => /^[a-z0-9._-]{2,40}$/.test(c);
// Il codice di accesso nasce dal nome: "Mario Rossi" → "mario.rossi" (senza accenti, maiuscole e spazi).
// I codici vecchi (es. "001") restano uguali.
const normCodice = c => String(c || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim()
  .replace(/[^a-z0-9._-]+/g, '.').replace(/^\.+|\.+$/g, '');
const emailDi = codice => `${normCodice(codice)}@${DOMINIO_ACCESSI}`;

function messaggioErrore(err) {
  const c = err?.code || '';
  if (/invalid-credential|wrong-password|user-not-found|invalid-email/.test(c)) return 'Nome o PIN errati';
  if (/network-request-failed|unavailable/.test(c)) return 'Nessuna connessione a internet: riprova quando c\'è campo';
  if (/too-many-requests/.test(c)) return 'Troppi tentativi: aspetta qualche minuto e riprova';
  if (/email-already-in-use/.test(c)) return 'Esiste già un utente con questo nome (anche eliminato): aggiungi per esempio la seconda iniziale o un numero';
  if (/weak-password/.test(c)) return 'Password troppo corta: almeno 6 caratteri';
  if (/permission-denied/.test(c)) return 'Operazione non permessa per questo utente';
  if (/operation-not-allowed/.test(c)) return 'Accesso con password non attivato in Firebase (vedi la guida)';
  return err?.message || String(err);
}

// ---------------------------------------------------------------- avvio
// Intestazione come sul modulo cartaceo (pagina 1 completa, pagina 2 solo la riga di identificazione).
// I testi e il logo si cambiano in "Elenchi e utenti > Intestazione del modulo"; questi sono i valori di partenza.
// Grafica 2025 (Edizione 02): ragione sociale, due sedi, dati fiscali e contatti; 5 caselle nella riga di identificazione.
const INTESTAZIONE_BASE = {
  ragioneSociale: 'VI.CLA. FUTURE S.r.l.',
  sedeLegale: 'Viale Michelangelo n. 33 – 80129 Napoli (Na) - Italia',
  sedeAmministrativa: 'Strada Consortile snc - 81032 Carinaro (CE) - Italia',
  datiFiscali: 'P.IVA/C.F./n° di Iscrizione C.C.I.A.A. di Napoli: 05485601214 - R.E.A. NA-756780',
  telefono: 'Tel +39 081 3041343 - Fax +39 081 5029730',
  contatti: 'e-mail: info@vicla.it - web: www.vicla.it - pec: info@pec.vicla.it',
  titolo: 'MODELLO del SISTEMA di GESTIONE INTEGRATO QUALITÀ, AMBIENTE, SALUTE e SICUREZZA',
  sottotitolo: 'RAPPORTO DI LAVORO',
  identificazione: 'Mod. 22.03',
  edizione: '02',
  revisione: '00',
  dataRevisione: '07/04/2025',
  norma1: 'UNI EN ISO 9001:2015',
  norma2: 'UNI EN ISO 14001:2015',
  norma3: 'UNI ISO 45001:2018',
  // titoli delle colonne degli orari: seguono le stesse regole dell'intestazione (un rapportino inviato conserva i suoi)
  colPartenza: 'ORARIO PARTENZA DA DEPOSITO',
  colCantiere: 'ORARIO DI LAVORO IN CANTIERE',
  colRientro: 'ORARIO RIENTRO IN DEPOSITO'
};
const titoloColonna = (t, k) => t[k] || INTESTAZIONE_BASE[k];
const LOGO_BASE = 'icons/logo-vicla.png';
let intestazione = { ...INTESTAZIONE_BASE, logo: '' };
// Intestazione di un rapportino: quella salvata al momento dell'invio (anche nella grafica vecchia), altrimenti l'attuale
const intestazioneDi = r => (r.intestazione ? { logo: intestazione.logo, ...r.intestazione } : intestazione);

function testataModulo(pagina, t = intestazione) {
  return t.ragioneSociale ? testataNuova(pagina, t) : testataVecchia(pagina, t);
}
function logoDi(t) {
  // il logo è un'immagine caricata dall'ufficio (data:image/...) oppure quello originale dell'app
  return /^data:image\/(png|jpeg|webp);base64,/.test(t.logo || '') ? t.logo : LOGO_BASE;
}
function testataNuova(pagina, t) {
  const righe = `<div class="t2-id">
      <div>Identificazione: ${esc(t.identificazione)}</div><div>Edizione: ${esc(t.edizione)}</div><div>Revisione.: ${esc(t.revisione)}</div>
      <div>Data: ${esc(t.dataRevisione)}</div><div>Pagina ${pagina} di 2</div>
    </div>
    <div class="t2-norme"><div>Rif. Norme</div><div>${esc(t.norma1)}</div><div>${esc(t.norma2)}</div><div>${esc(t.norma3)}</div></div>`;
  if (pagina === 2) return `<div class="testata t2">${righe}</div>`;
  return `<div class="testata t2">
    <div class="t2-alto">
      <div class="t-logo"><img src="${logoDi(t)}" alt="Logo"></div>
      <div class="t2-dati">
        <div class="t2-rs">${esc(t.ragioneSociale)}</div>
        <div class="t2-sedi">
          <div>Sede legale:<br>${esc(t.sedeLegale)}</div>
          <div>Sede Amministrativa:<br>${esc(t.sedeAmministrativa)}</div>
        </div>
        <div class="t2-fisc">${[t.datiFiscali, t.telefono, t.contatti].filter(Boolean).map(r => `<div>${esc(r)}</div>`).join('')}</div>
      </div>
    </div>
    <div class="t-titolo">${esc(t.titolo)}</div>
    <div class="t-sotto">${esc(t.sottotitolo)}</div>
    ${righe}
  </div>`;
}
// Grafica precedente (Revisione 03 del 2016): resta per i rapportini inviati prima dell'aggiornamento
function testataVecchia(pagina, t) {
  const griglia = `<div class="t-griglia">
      <div>Identificazione: ${esc(t.identificazione)}</div><div>Revisione: ${esc(t.revisione)}</div><div>Data: ${esc(t.dataRevisione)}</div><div>Pagina ${pagina} di 2</div>
      <div>Rif. Norme</div><div>${esc(t.norma1)}</div><div>${esc(t.norma2)}</div><div>${esc(t.norma3)}</div>
    </div>`;
  if (pagina === 2) return `<div class="testata">${griglia}</div>`;
  // il logo è un'immagine caricata dall'ufficio (data:image/...) oppure quello originale dell'app
  const logo = /^data:image\/(png|jpeg|webp);base64,/.test(t.logo || '') ? t.logo : LOGO_BASE;
  return `<div class="testata">
    <div class="t-alto">
      <div class="t-logo"><img src="${logo}" alt="Logo"></div>
      <div class="t-sede">
        ${[t.sedeLegale, t.sedeOperativa, t.telefono, t.sito].filter(Boolean).map(r => `<div>${esc(r)}</div>`).join('')}
      </div>
    </div>
    <div class="t-titolo">${esc(t.titolo)}</div>
    <div class="t-sotto">${esc(t.sottotitolo)}</div>
    ${griglia}
  </div>`;
}
// Le intestazioni del modulo in compilazione e della pagina 2 seguono sempre l'intestazione attuale
function aggiornaTestate() {
  document.querySelectorAll('.testata-pos').forEach(el => { el.innerHTML = testataModulo(Number(el.dataset.pagina)); });
  // titoli delle colonne nel modulo in compilazione
  $('titoloPartenza').textContent = titoloColonna(intestazione, 'colPartenza');
  $('titoloCantiere').textContent = titoloColonna(intestazione, 'colCantiere');
  $('titoloRientro').textContent = titoloColonna(intestazione, 'colRientro');
}
aggiornaTestate();
$('versioneApp').textContent = `Versione ${self.APP_VERSION} del ${self.APP_VERSION_DATE}`;
$('versioneAccesso').textContent = `Versione ${self.APP_VERSION} del ${self.APP_VERSION_DATE}`;
// Aggiornamenti: il service worker controlla se c'è una versione nuova ogni volta che l'app torna in primo piano
// (l'app installata sul telefono spesso non si chiude davvero) e ogni 30 minuti. Quando la versione nuova è pronta
// compare una barra con "Aggiorna": niente ricarica automatica, per non perdere ore che si stanno scrivendo.
if ('serviceWorker' in navigator && location.protocol !== 'file:') {
  const avevaControllo = !!navigator.serviceWorker.controller; // false alla primissima installazione
  navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).then(reg => {
    const controlla = () => reg.update().catch(() => {});
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') controlla(); });
    setInterval(controlla, 30 * 60 * 1000);
  }).catch(() => {});
  navigator.serviceWorker.addEventListener('controllerchange', () => { if (avevaControllo) mostraAggiornamento(); });
}
// Tema: Automatico (segue il telefono/PC) → Chiaro → Scuro → Automatico… La scelta resta su questo dispositivo.
const TEMI = { auto: { icona: '◐', nome: 'Automatico' }, chiaro: { icona: '☀', nome: 'Chiaro' }, scuro: { icona: '🌙', nome: 'Scuro' } };
function applicaTema(t) {
  if (t === 'chiaro' || t === 'scuro') document.documentElement.dataset.tema = t;
  else { delete document.documentElement.dataset.tema; t = 'auto'; }
  document.querySelectorAll('[data-tema-btn]').forEach(b => {
    b.textContent = TEMI[t].icona;
    b.title = `Tema: ${TEMI[t].nome} (tocca per cambiare)`;
    b.setAttribute('aria-label', b.title);
  });
  const scuro = t === 'scuro' || (t === 'auto' && matchMedia('(prefers-color-scheme: dark)').matches);
  document.querySelector('meta[name="theme-color"]')?.setAttribute('content', scuro ? '#10151c' : '#1f3a5f');
  return t;
}
const temaSalvato = (() => { try { return localStorage.getItem('rapp_tema'); } catch (_) { return null; } })();
let temaAttuale = applicaTema(temaSalvato || 'auto');
document.querySelectorAll('[data-tema-btn]').forEach(b => {
  b.onclick = () => {
    temaAttuale = applicaTema({ auto: 'chiaro', chiaro: 'scuro', scuro: 'auto' }[temaAttuale]);
    try { localStorage.setItem('rapp_tema', temaAttuale); } catch (_) {} // letto anche dallo script in <head>
    avviso(`Tema: ${TEMI[temaAttuale].nome}`);
  };
});

// Telefono: l'app installata resta in orizzontale (dove il sistema lo permette); nel browser l'avviso si può chiudere

function mostraAggiornamento() {
  if (document.getElementById('barraAggiorna')) return;
  const barra = document.createElement('div');
  barra.id = 'barraAggiorna';
  barra.className = 'barra-aggiorna';
  barra.innerHTML = '<span>È disponibile la versione nuova dell\'app.</span><button class="btn primario piccolo" type="button">Aggiorna</button>';
  barra.querySelector('button').onclick = () => location.reload();
  document.body.appendChild(barra);
}

// Prove sul PC: con l'indirizzo http://localhost:...?emulatore l'app usa il simulatore di Firebase
// (dati finti, nessun account). Online questa modalità non si attiva mai.
const EMULATORE = new URLSearchParams(location.search).has('emulatore') && ['localhost', '127.0.0.1'].includes(location.hostname);
const config = EMULATORE
  ? { apiKey: 'demo-key', authDomain: 'demo-rapportino.firebaseapp.com', projectId: 'demo-rapportino', appId: 'demo' }
  : firebaseConfig;
const configurato = !Object.values(config).some(v => String(v).includes('DA-COMPILARE'));
let app, auth, db;
// All'apertura Firebase verifica online l'accesso già fatto e, con il campo debole, aspetterebbe 30 secondi.
// Solo durante l'avvio quella verifica ha 2 secondi: poi si entra con l'accesso salvato nel telefono.
// Le regole del database continuano a controllare ogni lettura e scrittura.
let avvioAccesso = true;
const fetchVero = self.fetch.bind(self);
self.fetch = (url, opzioni) => avvioAccesso && self.AbortSignal?.timeout && /accounts:lookup|securetoken/.test(String(url))
  ? fetchVero(url, { ...opzioni, signal: AbortSignal.timeout(2000) })
  : fetchVero(url, opzioni);
if (!configurato) {
  mostraSchermo('scrConfig');
} else {
  app = initializeApp(config);
  auth = getAuth(app);
  // Cache sul telefono: gli elenchi si vedono anche senza campo e i rapportini inviati senza campo
  // restano in coda e partono da soli appena torna la connessione
  db = initializeFirestore(app, { localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager() }) });
  if (EMULATORE) {
    connectAuthEmulator(auth, 'http://127.0.0.1:9099', { disableWarnings: true });
    connectFirestoreEmulator(db, '127.0.0.1', 8080);
    document.title += ' (PROVA)';
  }
  onAuthStateChanged(auth, utenteCambiato);
}

// ---------------------------------------------------------------- stato
const stato = {
  utente: null,          // { uid, nome, ruolo, codice }
  elenchi: { operai: [], commesse: [] },
  responsabili: { voci: [], predefinito: '' }, // responsabili di commessa (dal database)
  orarioStandard: {},    // orari del pulsante "Orario standard" (dal database)
  orarioDeposito: {},    // orario speciale del pulsante con la commessa COMM.0 (dal database)
  festivi: [],           // giorni festivi in più (santo patrono, chiusure), oltre ai nazionali (dal database)
  presenti: new Map(),   // nome -> { partenza, dalle, alle, rientro }
  automezzi: [],         // elenco dei mezzi (dal database)
  mezziScelti: new Set(), // mezzi spuntati nel rapportino in compilazione
  autisti: new Map(),    // mezzo -> autista nel rapportino in compilazione
  arrivati: [],
  assenze: [],           // voci di assenza con le colonne Excel delle ore (dal database, 8.7)
  solleciti: new Map(),  // "AAAA-MM-GG|NOME" -> sollecito al caposquadra per un rapportino mancante (8.7)
  aperto: null,         // rapportino aperto dal responsabile: { id, dati, blocchi }
  cartellaPronta: false,
  annulla: []            // funzioni per chiudere gli ascolti di Firestore all'uscita
};

// ---------------------------------------------------------------- accesso
async function utenteCambiato(user) {
  avvioAccesso = false;
  stato.annulla.forEach(f => { try { f(); } catch (_) {} });
  stato.annulla = [];
  stato.areaAperta = false;
  $('avvisoPonte').hidden = true;
  $('avvisoDaScrivere').hidden = true;
  $('avvisoCartella').hidden = true; // la barra della cartella riguarda solo il responsabile sul PC
  $('avvisoArchivio').hidden = true;
  if (!user) {
    stato.utente = null;
    mostraSchermo('scrLogin');
    return;
  }
  let profilo;
  try {
    const ref = doc(db, 'utenti', user.uid);
    // Con il campo debole non si resta ad aspettare: dopo 1,5 secondi si usa il profilo già nel telefono.
    // Al primo accesso la copia non c'è ancora, e allora si attende la risposta del server.
    const dalServer = getDoc(ref);
    let snap;
    try {
      snap = await Promise.race([dalServer, new Promise((_, no) => setTimeout(no, 1500))]);
    } catch (_) {
      snap = await getDocFromCache(ref).catch(() => dalServer);
    }
    profilo = snap.exists() ? snap.data() : null;
  } catch (err) {
    $('nonAbilitatoTesto').textContent = 'Non riesco a leggere il tuo profilo. Al primo accesso serve internet: riprova quando c\'è campo.';
    mostraSchermo('scrNonAbilitato');
    return;
  }
  if (!profilo || profilo.attivo !== true) {
    $('nonAbilitatoTesto').textContent = 'Questo utente non è abilitato a usare il rapportino. Rivolgiti all\'ufficio.';
    mostraSchermo('scrNonAbilitato');
    return;
  }
  // sviluppatore: l'unico che vede "Elenchi e utenti" (lo impongono anche le regole del database)
  const sviluppatore = profilo.ruolo === 'responsabile' && profilo.sviluppatore === true;
  stato.utente = { uid: user.uid, nome: profilo.nome, ruolo: profilo.ruolo, codice: profilo.codice, sviluppatore };
  $('barraUtente').textContent = `${profilo.nome} · ${profilo.ruolo === 'responsabile' ? 'Responsabile' : 'Caposquadra'}`;
  mostraSchermo('scrApp');
  avviaCompilazione();
  if (profilo.ruolo === 'responsabile') {
    $('menuResponsabile').hidden = false;
    // "Elenchi e utenti" nascosto per tutti: lo sviluppatore lo apre con 5 tocchi sul simbolo GC + PIN
    stato.areaAperta = false;
    document.querySelector('.scheda-btn[data-vista="gestione"]').hidden = true;
    avviaResponsabile();
    mostraVista('arrivati');
    // 5 tocchi sul simbolo nella schermata di accesso: dopo l'ingresso chiede subito il PIN
    if (ingressoSviluppatore && sviluppatore) apriAreaSviluppatore();
  } else {
    $('menuResponsabile').hidden = true;
    mostraVista('compila');
  }
  ingressoSviluppatore = false;
  $('sottotitoloAccesso').textContent = 'Mod. 22.03 digitale';
}

// Occhio accanto al PIN: mostra o nasconde le cifre, per controllare di averle scritte bene
function mostraPin(si) {
  $('loginPassword').type = si ? 'text' : 'password';
  $('btnOcchioPin').setAttribute('aria-pressed', si);
  $('btnOcchioPin').title = si ? 'Nascondi il PIN' : 'Mostra il PIN';
  $('btnOcchioPin').setAttribute('aria-label', $('btnOcchioPin').title);
}
$('btnOcchioPin').onclick = () => { mostraPin($('loginPassword').type === 'password'); $('loginPassword').focus(); };

$('formLogin').addEventListener('submit', async e => {
  e.preventDefault();
  const codice = normCodice($('loginCodice').value);
  $('loginErrore').hidden = true;
  $('btnLogin').disabled = true;
  try {
    await signInWithEmailAndPassword(auth, emailDi(codice), $('loginPassword').value);
    $('loginPassword').value = '';
    mostraPin(false); // al prossimo accesso il PIN torna nascosto
  } catch (err) {
    $('loginErrore').textContent = messaggioErrore(err);
    $('loginErrore').hidden = false;
  } finally {
    $('btnLogin').disabled = false;
  }
});

// Il collegamento "Prima configurazione" è nascosto: compare solo aprendo l'indirizzo con ?configura
// (oltre alla regola del database che rifiuta una seconda configurazione).
$('btnApriSetup').hidden = !(EMULATORE || new URLSearchParams(location.search).has('configura'));
$('btnApriSetup').onclick =() => { $('formLogin').hidden = true; $('formSetup').hidden = false; };
$('btnChiudiSetup').onclick = () => { $('formSetup').hidden = true; $('formLogin').hidden = false; };

// Prima configurazione: crea l'account e, nello stesso momento, il profilo responsabile e il segno "setup fatto".
// Le regole permettono questa operazione una volta sola.
$('formSetup').addEventListener('submit', async e => {
  e.preventDefault();
  const nome = $('setupNome').value.trim();
  const codice = normCodice($('setupCodice').value);
  $('setupErrore').hidden = true;
  if (!codiceValido(codice)) {
    $('setupErrore').textContent = 'Codice utente: solo lettere minuscole, numeri, punto, trattino (2-40 caratteri), senza spazi';
    $('setupErrore').hidden = false;
    return;
  }
  $('btnSetup').disabled = true;
  try {
    const cred = await createUserWithEmailAndPassword(auth, emailDi(codice), $('setupPassword').value);
    try {
      const batch = writeBatch(db);
      batch.set(doc(db, 'utenti', cred.user.uid), { nome, codice, ruolo: 'responsabile', sviluppatore: true, attivo: true, creatoIl: serverTimestamp() });
      batch.set(doc(db, 'config', 'setup'), { fattoIl: serverTimestamp(), da: cred.user.uid });
      await batch.commit();
      utenteCambiato(cred.user); // il profilo ora esiste: rilegge e apre l'app
    } catch (err) {
      await cred.user.delete().catch(() => {});
      throw /permission-denied/.test(err?.code) ? new Error('La prima configurazione è già stata fatta: entra con il tuo codice') : err;
    }
    $('formSetup').hidden = true;
    $('formLogin').hidden = false;
  } catch (err) {
    $('setupErrore').textContent = messaggioErrore(err);
    $('setupErrore').hidden = false;
  } finally {
    $('btnSetup').disabled = false;
  }
});

async function esci() {
  const coda = ls.get(chiaveCoda()) || 0;
  if (coda > 0) {
    const ok = await conferma('Rapportini non ancora partiti',
      `<p>Hai <b>${coda}</b> rapportino/i non ancora arrivato/i al responsabile (manca la connessione).</p>
       <p>Se esci adesso <b>potrebbero andare persi</b>. Aspetta di avere campo, poi esci.</p>`, 'Esci lo stesso');
    if (!ok) return;
    ls.del(chiaveCoda());
  }
  await signOut(auth);
}
$('btnEsci').onclick = esci;
$('btnEsciNonAbilitato').onclick = () => signOut(auth);

// ---------------------------------------------------------------- viste
const VISTE = { compila: 'vistaCompila', inviato: 'vistaInviato', arrivati: 'vistaArrivati', convalidati: 'vistaConvalidati', dettaglio: 'vistaDettaglio', gestione: 'vistaGestione' };
function mostraVista(nome) {
  if (nome === 'gestione' && !stato.areaAperta) return;
  Object.entries(VISTE).forEach(([k, id]) => { $(id).hidden = k !== nome; });
  document.querySelectorAll('.scheda-btn').forEach(b => b.classList.toggle('attiva', b.dataset.vista === nome || (nome === 'dettaglio' && b.dataset.vista === 'arrivati') || (nome === 'inviato' && b.dataset.vista === 'compila')));
  window.scrollTo(0, 0);
  // rapportino aperto: tutta la larghezza dello schermo per le due pagine affiancate, ognuna dall'inizio
  document.querySelector('.contenuto').classList.toggle('largo', nome === 'dettaglio');
  if (nome === 'dettaglio') document.querySelectorAll('.affiancati > .modulo').forEach(m => { m.scrollTop = 0; });
  if (nome === 'convalidati') caricaConvalidati();
}
document.querySelectorAll('.scheda-btn').forEach(b => { b.onclick = () => mostraVista(b.dataset.vista); });

// ================================================================
// PAGINA 1 · COMPILAZIONE (caposquadra, e anche responsabile)
// ================================================================
const chiaveBozza = () => `rapp_bozza_${stato.utente?.uid}`;
const chiaveCoda = () => `rapp_coda_${stato.utente?.uid}`;
const CAMPI_TESTO = { localita: 'rLocalita', responsabile: 'rResponsabile', mensaDalle: 'rMensaDalle', mensaAlle: 'rMensaAlle', lavorazioni: 'rLavorazioni', notizie: 'rNotizie', controlli: 'rControlli' };

// Il caposquadra è chi è entrato; se compila l'ufficio (responsabile, es. copiando un cartaceo) lo sceglie dall'elenco operai
const compilaUfficio = () => stato.utente?.ruolo === 'responsabile';

function riempiCapisquadra() {
  const sel = $('rCaposquadraScelta');
  const attuale = sel.value || ls.get(chiaveBozza())?.caposquadra || '';
  const voci = [...stato.elenchi.operai];
  if (attuale && !voci.includes(attuale)) voci.unshift(attuale);
  sel.innerHTML = '<option value="">— Scegli il caposquadra —</option>' + voci.map(n => `<option ${n === attuale ? 'selected' : ''}>${esc(n)}</option>`).join('');
  aggiornaFirmaCapo();
}
function aggiornaFirmaCapo() {
  if (!compilaUfficio()) { $('firmaCapo').textContent = stato.utente.nome; return; }
  const capo = $('rCaposquadraScelta').value;
  $('firmaCapo').textContent = `${capo || '…'} · compilato dall'ufficio (${stato.utente.nome})`;
}

function avviaCompilazione() {
  $('rCaposquadra').value = stato.utente.nome;
  $('rCaposquadra').hidden = compilaUfficio();
  $('rCaposquadraScelta').hidden = !compilaUfficio();
  aggiornaFirmaCapo();
  caricaBozza();
  const off = onSnapshot(doc(db, 'elenchi', 'correnti'), snap => {
    const d = snap.exists() ? snap.data() : {};
    stato.elenchi = { operai: d.operai || [], commesse: d.commesse || [], nascoste: d.nascoste || [], viaggi: d.viaggi || {}, file: d.file || '', aggiornatoIl: d.aggiornatoIl };
    $('erroreElenchi').hidden = stato.elenchi.operai.length > 0;
    $('erroreElenchi').textContent = 'Gli elenchi di operai e commesse non sono ancora stati caricati dall\'ufficio (Elenchi e utenti > Aggiorna elenchi).';
    riempiCommesse();
    riempiCapisquadra();
    disegnaOperai();
    mostraInfoElenchi();
    disegnaGestioneAssenze();
    if (!$('vistaConvalidati').hidden && convalidati.length) disegnaConvalidati(); // i mancanti usano l'elenco operai
  }, err => avviso(`Elenchi non disponibili: ${messaggioErrore(err)}`, 'errore'));
  stato.annulla.push(off);
  // elenco automezzi: lo gestisce il responsabile in "Elenchi e utenti"
  const offM = onSnapshot(doc(db, 'elenchi', 'automezzi'), snap => {
    stato.automezzi = snap.exists() ? (snap.data().voci || []) : [];
    if (snap.exists() || !snap.metadata.fromCache) {
      for (const m of [...stato.mezziScelti]) if (!stato.automezzi.includes(m)) stato.mezziScelti.delete(m);
    }
    disegnaMezzi();
    disegnaGestioneMezzi();
  }, () => {});
  stato.annulla.push(offM);
  // responsabili di commessa: li gestisce lo sviluppatore
  const offR = onSnapshot(doc(db, 'elenchi', 'responsabili'), snap => {
    const d = snap.exists() ? snap.data() : {};
    stato.responsabili = { voci: d.voci || [], predefinito: d.predefinito || '' };
    riempiResponsabili();
    disegnaGestioneResponsabili();
  }, () => {});
  stato.annulla.push(offR);
  // orario standard: lo imposta lo sviluppatore; finché non lo salva valgono gli orari di partenza
  const offO = onSnapshot(doc(db, 'elenchi', 'orarioStandard'), snap => {
    // (8.2) anche la pausa: un orario salvato prima, senza i campi della pausa, usa 12:00-13:00; salvata vuota resta vuota
    stato.orarioStandard = snap.exists() ? { mensaDalle: ORARIO_STANDARD_BASE.mensaDalle, mensaAlle: ORARIO_STANDARD_BASE.mensaAlle, ...snap.data() } : { ...ORARIO_STANDARD_BASE };
    aggiornaPulsanteStandard();
    riallineaPausa();
    aggiornaTastoPausa(); // la scritta "Metti pausa …" segue la pausa scelta nell'area sviluppatore
    disegnaGestioneOrarioStandard();
  }, () => {});
  stato.annulla.push(offO);
  const offD = onSnapshot(doc(db, 'elenchi', 'orarioDeposito'), snap => {
    stato.orarioDeposito = snap.exists() ? snap.data() : { ...ORARIO_DEPOSITO_BASE };
    aggiornaPulsanteStandard();
    disegnaGestioneOrarioDeposito();
  }, () => {});
  stato.annulla.push(offD);
  // giorni festivi in più, oltre ai nazionali: le ore di quei giorni sono tutte straordinario
  const offF = onSnapshot(doc(db, 'elenchi', 'festivi'), snap => {
    stato.festivi = snap.exists() ? (snap.data().voci || []) : [];
    disegnaFestivi();
  }, () => {});
  stato.annulla.push(offF);
  // intestazione del modulo (testi e logo): la decide l'ufficio
  const offI = onSnapshot(doc(db, 'elenchi', 'intestazione'), snap => {
    // un'intestazione salvata con la grafica vecchia (senza ragione sociale) non vale più: si usa la nuova, tenendo il logo
    const salvata = snap.exists() ? snap.data() : {};
    intestazione = salvata.ragioneSociale ? { ...INTESTAZIONE_BASE, logo: '', ...salvata } : { ...INTESTAZIONE_BASE, logo: salvata.logo || '' };
    aggiornaTestate();
    disegnaGestioneIntestazione();
  }, () => {});
  stato.annulla.push(offI);
  controllaCoda();
  recuperaCopie(stato.utente.uid).catch(() => {});
}

// Automezzi: elenco a comparsa; ogni mezzo scelto compare sotto con la ✕ per toglierlo (se ne possono scegliere più)
function disegnaMezzi() {
  const box = $('rAutomezzi');
  if (!stato.automezzi.length) {
    box.innerHTML = '<span class="tenue">Nessun automezzo in elenco (lo inserisce l\'ufficio)</span>';
    return;
  }
  const scelti = stato.automezzi.filter(m => stato.mezziScelti.has(m));
  const liberi = stato.automezzi.filter(m => !stato.mezziScelti.has(m));
  box.innerHTML = `
    ${liberi.length ? `<select id="sceltaMezzo" aria-label="Aggiungi automezzo">
      <option value="">${scelti.length ? '+ Aggiungi un altro automezzo' : '— Scegli l\'automezzo —'}</option>
      ${liberi.map(m => `<option>${esc(m)}</option>`).join('')}
    </select>` : ''}
    <div class="mezzi-scelti">${scelti.map(m => {
      // l'autista si sceglie tra gli operai presenti in questo rapportino
      const autista = stato.autisti.get(m) || '';
      const presenti = stato.elenchi.operai.filter(n => stato.presenti.has(n));
      return `<div class="riga-mezzo"><span class="chip si">${esc(m)}
        <button type="button" class="togli-mezzo" data-togli="${esc(m)}" aria-label="Togli ${esc(m)}">✕</button></span>
        <label class="scelta-autista"><span>Autista:</span><select data-autista-mezzo="${esc(m)}" aria-label="Autista di ${esc(m)}">
          <option value="">${presenti.length ? '— Scegli —' : 'Segna prima i presenti'}</option>
          ${presenti.map(n => `<option ${n === autista ? 'selected' : ''}>${esc(n)}</option>`).join('')}
        </select></label></div>`;
    }).join('')}</div>`;
}
$('rAutomezzi').addEventListener('change', e => {
  const mezzoAutista = e.target.dataset.autistaMezzo;
  if (mezzoAutista !== undefined) {
    if (e.target.value) stato.autisti.set(mezzoAutista, e.target.value);
    else stato.autisti.delete(mezzoAutista);
    salvaBozza();
    return;
  }
  if (e.target.id !== 'sceltaMezzo' || !e.target.value) return;
  stato.mezziScelti.add(e.target.value);
  disegnaMezzi();
  salvaBozza();
});
$('rAutomezzi').addEventListener('click', e => {
  const m = e.target.dataset.togli;
  if (m === undefined) return;
  stato.mezziScelti.delete(m);
  stato.autisti.delete(m);
  disegnaMezzi();
  salvaBozza();
});

function riempiCommesse() {
  const sel = $('rCommessa');
  const attuale = sel.value || ls.get(chiaveBozza())?.commessa || '';
  // sul telefono solo le commesse vere (le assenze le gestisce il responsabile)
  const voci = stato.elenchi.commesse.filter(c => !stato.elenchi.nascoste.includes(c));
  if (attuale && !voci.includes(attuale)) voci.unshift(attuale);
  sel.innerHTML = '<option value="">— Scegli la commessa —</option>' + voci.map(c => `<option ${c === attuale ? 'selected' : ''}>${esc(c)}</option>`).join('');
  commessaDiPrima = sel.value;
  aggiornaPulsanteStandard();
}

function disegnaOperai() {
  const box = $('listaOperai');
  if (stato.elenchi.operai.length === 0) {
    // elenco non ancora arrivato: le X della bozza restano da parte
    box.innerHTML = '<div class="nessuno">Elenco operai in arrivo…</div>';
    aggiornaContaPresenti();
    return;
  }
  // chi era segnato ma non è più nell'elenco viene tolto
  for (const nome of [...stato.presenti.keys()]) if (!stato.elenchi.operai.includes(nome)) stato.presenti.delete(nome);
  box.innerHTML = stato.elenchi.operai.map((nome, i) => rigaOperaio(nome, i)).join('');
  filtraOperai();
  aggiornaContaPresenti();
}

// Una riga della tabella come sul modulo: nome, casella P, partenza, Dalle/Alle, rientro
function rigaOperaio(nome, i) {
  const o = stato.presenti.get(nome);
  const v = k => esc(o?.[k] || '');
  return `<div class="operaio ${o ? 'presente' : ''}" data-nome="${esc(nome)}">
    <div class="o-nome" data-tocca title="${esc(nome)}"><span class="o-num">${i + 1}.</span><span class="o-testo">${esc(nome)}</span></div>
    <button type="button" class="o-p casella-p" data-tocca aria-pressed="${!!o}" aria-label="Presente: ${esc(nome)}"></button>
    <div class="o-ora o-partenza"><span class="o-et">Partenza deposito</span><input type="time" data-orario="partenza" value="${v('partenza')}"></div>
    <div class="o-ora o-cantiere"><span class="o-et">Dalle</span><input type="time" data-orario="dalle" value="${v('dalle')}"><span class="o-et">Alle</span><input type="time" data-orario="alle" value="${v('alle')}"></div>
    <div class="o-ora o-rientro"><span class="o-et">Rientro deposito</span><input type="time" data-orario="rientro" value="${v('rientro')}"></div>
  </div>`;
}

// Orari scritti nella riga (si leggono dallo schermo: niente si perde se un evento non è arrivato)
const CHIAVI_ORARI = ['partenza', 'dalle', 'alle', 'rientro'];
function orariRiga(div) {
  const o = {};
  CHIAVI_ORARI.forEach(k => { o[k] = div.querySelector(`[data-orario="${k}"]`)?.value || ''; });
  return o;
}
// Orari del riquadro "Stessi orari per tutti i presenti" (solo quelli scritti)
function orariComuni() {
  const v = {};
  document.querySelectorAll('[data-tutti]').forEach(inp => { if (inp.value) v[inp.dataset.tutti] = inp.value; });
  return v;
}
function segnaPresente(div) {
  const nome = div.dataset.nome;
  if (stato.presenti.has(nome)) stato.presenti.delete(nome);
  else {
    // chi viene segnato tiene gli orari già scritti nella riga; quelli vuoti si prendono dagli orari comuni
    const o = orariRiga(div);
    const comuni = orariComuni();
    CHIAVI_ORARI.forEach(k => { if (!o[k] && comuni[k]) o[k] = comuni[k]; });
    div.querySelectorAll('[data-orario]').forEach(inp => { inp.value = o[inp.dataset.orario]; });
    stato.presenti.set(nome, o);
  }
  const si = stato.presenti.has(nome);
  div.classList.toggle('presente', si);
  div.querySelector('.casella-p').setAttribute('aria-pressed', si);
  if (!si) div.querySelectorAll('[data-orario]').forEach(inp => { inp.value = ''; });
  aggiornaContaPresenti();
  salvaBozza();
}

$('listaOperai').addEventListener('click', e => {
  if (e.target.closest('[data-tocca]')) segnaPresente(e.target.closest('.operaio'));
});
// Orario scritto in una riga: se l'operaio non ha la X, la mette (chi ha un orario era presente)
function orarioCambiato(e) {
  const k = e.target.dataset.orario;
  if (!k) return;
  const div = e.target.closest('.operaio');
  const o = stato.presenti.get(div.dataset.nome);
  if (o) { o[k] = e.target.value; salvaBozza(); }
  else if (e.target.value) segnaPresente(div);
}
$('listaOperai').addEventListener('input', orarioCambiato);
$('listaOperai').addEventListener('change', orarioCambiato);
// "Stessi orari per tutti": appena si scrive un orario vale per tutti i presenti (il tasto resta)
document.querySelectorAll('[data-tutti]').forEach(inp => inp.addEventListener('change', () => {
  if (!inp.value) return;
  for (const o of stato.presenti.values()) o[inp.dataset.tutti] = inp.value;
  document.querySelectorAll(`#listaOperai .operaio.presente [data-orario="${inp.dataset.tutti}"]`).forEach(x => { x.value = inp.value; });
  salvaBozza();
}));

function filtraOperai() {
  const f = $('cercaOperaio').value.trim().toLowerCase();
  document.querySelectorAll('#listaOperai .operaio').forEach(div => {
    div.hidden = !!f && !div.dataset.nome.toLowerCase().includes(f);
  });
}
$('cercaOperaio').addEventListener('input', filtraOperai);

function aggiornaContaPresenti() {
  $('contaPresenti').textContent = stato.presenti.size;
  $('orariTutti').hidden = stato.presenti.size < 1;
  // l'autista deve essere tra i presenti: se un operaio viene tolto, il suo mezzo resta senza autista
  for (const [m, a] of [...stato.autisti]) if (!stato.presenti.has(a)) stato.autisti.delete(m);
  disegnaMezzi();
}

function applicaOrariATutti() {
  const valori = {};
  document.querySelectorAll('[data-tutti]').forEach(inp => { if (inp.value) valori[inp.dataset.tutti] = inp.value; });
  if (Object.keys(valori).length === 0) { avviso('Scrivi prima almeno un orario qui sopra', 'errore'); return; }
  for (const o of stato.presenti.values()) Object.assign(o, valori);
  document.querySelectorAll('#listaOperai .operaio.presente').forEach(div => {
    div.querySelectorAll('[data-orario]').forEach(inp => { if (valori[inp.dataset.orario]) inp.value = valori[inp.dataset.orario]; });
  });
  salvaBozza();
  const n = stato.presenti.size;
  avviso(`Orari applicati a ${n} ${n === 1 ? 'operaio' : 'operai'}`, 'ok');
}
$('btnApplicaTutti').onclick = applicaOrariATutti;

// Orario standard: si imposta nell'area sviluppatore (elenchi/orarioStandard). Il pulsante riempie il riquadro
// e applica subito gli orari ai presenti; le righe degli operai restano sempre modificabili.
const ORARIO_STANDARD_BASE = { nome: 'Orario standard 8 & 1', partenza: '07:00', dalle: '07:30', alle: '16:30', rientro: '17:00', mensaDalle: '12:00', mensaAlle: '13:00' };
// Solo per il deposito COMM.0 c'è un orario speciale (elenchi/orarioDeposito), che comprende anche la pausa.
const ORARIO_DEPOSITO_BASE = { nome: 'Orario magazzino 8 & 1', partenza: '06:30', dalle: '07:00', alle: '17:00', rientro: '17:30', mensaDalle: '12:00', mensaAlle: '14:00' };
const eDeposito = c => /^COMM\.0$/i.test(String(c || '').trim());
const haOrari = s => CHIAVI_ORARI.some(k => s[k]);
// Con COMM.0 vale l'orario speciale; se lì non ci sono orari, resta quello standard
const orarioDelPulsante = () => (eDeposito($('rCommessa').value) && haOrari(stato.orarioDeposito) ? stato.orarioDeposito : stato.orarioStandard);
function aggiornaPulsanteStandard() {
  const s = orarioDelPulsante();
  const speciale = s === stato.orarioDeposito;
  $('btnOrarioStandard').textContent = s.nome || (speciale ? ORARIO_DEPOSITO_BASE : ORARIO_STANDARD_BASE).nome;
  $('btnOrarioStandard').hidden = !haOrari(s);
}
$('btnOrarioStandard').onclick = () => {
  const s = orarioDelPulsante();
  document.querySelectorAll('[data-tutti]').forEach(inp => { inp.value = s[inp.dataset.tutti] || ''; });
  // la pausa: quella dell'orario magazzino (anche vuota) oppure quella dell'orario standard, se è stata impostata (8.2)
  if (s === stato.orarioDeposito || s.mensaDalle || s.mensaAlle) {
    $('rMensaDalle').value = s.mensaDalle || '';
    $('rMensaAlle').value = s.mensaAlle || '';
    aggiornaTastoPausa();
  }
  applicaOrariATutti();
};
// Lasciando COMM.0 per un'altra commessa, la pausa del magazzino non deve restare per sbaglio
let commessaDiPrima = '';
$('rCommessa').addEventListener('change', () => {
  const era = commessaDiPrima;
  commessaDiPrima = $('rCommessa').value;
  const d = stato.orarioDeposito;
  if (eDeposito(era) && !eDeposito(commessaDiPrima) && d.mensaAlle && $('rMensaDalle').value === d.mensaDalle && $('rMensaAlle').value === d.mensaAlle) {
    const p = pausaPredefinita();
    $('rMensaDalle').value = p.da;
    $('rMensaAlle').value = p.a;
    aggiornaTastoPausa();
    salvaBozza();
  }
  aggiornaPulsanteStandard();
});
let orarioDepositoToccato = false;
function disegnaGestioneOrarioDeposito() {
  if (stato.utente?.ruolo !== 'responsabile') return;
  $('avvisoViaggioDeposito').hidden = viaggioDi('COMM.0') !== 0;
  if (orarioDepositoToccato) return;
  document.querySelectorAll('[data-deposito]').forEach(inp => { inp.value = stato.orarioDeposito[inp.dataset.deposito] || ''; });
}
$('formOrarioDeposito').addEventListener('input', () => { orarioDepositoToccato = true; });
$('formOrarioDeposito').addEventListener('submit', async e => {
  e.preventDefault();
  const v = {};
  document.querySelectorAll('[data-deposito]').forEach(inp => { v[inp.dataset.deposito] = inp.value.trim(); });
  v.nome = v.nome.replace(/\s+/g, ' ') || ORARIO_DEPOSITO_BASE.nome;
  try {
    await setDoc(doc(db, 'elenchi', 'orarioDeposito'), { ...v, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome });
    orarioDepositoToccato = false;
    disegnaGestioneOrarioDeposito();
    avviso('Orario di COMM.0 salvato', 'ok');
  } catch (err) { avviso(messaggioErrore(err), 'errore'); }
});
let orarioStandardToccato = false; // lo sviluppatore sta scrivendo: non sovrascrivere i suoi campi
function disegnaGestioneOrarioStandard() {
  if (stato.utente?.ruolo !== 'responsabile' || orarioStandardToccato) return;
  document.querySelectorAll('[data-standard]').forEach(inp => { inp.value = stato.orarioStandard[inp.dataset.standard] || ''; });
}
$('formOrarioStandard').addEventListener('input', () => { orarioStandardToccato = true; });
$('formOrarioStandard').addEventListener('submit', async e => {
  e.preventDefault();
  const v = {};
  document.querySelectorAll('[data-standard]').forEach(inp => { v[inp.dataset.standard] = inp.value.trim(); });
  v.nome = v.nome.replace(/\s+/g, ' ') || ORARIO_STANDARD_BASE.nome;
  try {
    await setDoc(doc(db, 'elenchi', 'orarioStandard'), { ...v, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome });
    orarioStandardToccato = false;
    disegnaGestioneOrarioStandard();
    avviso('Orario standard salvato', 'ok');
  } catch (err) { avviso(messaggioErrore(err), 'errore'); }
});

// Bozza sul telefono finché il rapportino non viene inviato (se si chiude l'app non si perde il lavoro)
// Responsabile di commessa: resta la scelta della bozza, altrimenti il predefinito.
// Un nome tolto dall'elenco, o scritto a mano con una versione vecchia, resta scelto finché non lo si cambia.
function riempiResponsabili() {
  const sel = $('rResponsabile');
  const { voci, predefinito } = stato.responsabili;
  const attuale = ls.get(chiaveBozza())?.responsabile || predefinito;
  const tutte = attuale && !voci.includes(attuale) ? [attuale, ...voci] : voci;
  sel.innerHTML = '<option value="">— Scegli —</option>' + tutte.map(n => `<option ${n === attuale ? 'selected' : ''}>${esc(n)}</option>`).join('');
}

// Pausa mensa (8.1, scelta di Gianni): niente pausa già scritta, il caposquadra la scrive a mano solo se l'ha fatta.
// Il tasto "Togli pausa" compare solo quando c'è qualcosa da cancellare (sul telefono un orario è scomodo da svuotare).
// Pausa mensa (8.2, scelta di Gianni): il rapportino nuovo parte con la pausa dell'"Orario standard" (area sviluppatore,
// di partenza 12:00-13:00). Se gli orari scritti non la toccano mai (es. turno di notte) sparisce da sola, e ricompare se
// tornano a toccarla. Da lì decide il caposquadra: il tasto la toglie o la rimette; se la cambia a mano l'app non la tocca più.
const pausaPredefinita = () => {
  const s = 'mensaDalle' in stato.orarioStandard ? stato.orarioStandard : ORARIO_STANDARD_BASE;
  return { da: s.mensaDalle || '', a: s.mensaAlle || '' };
};
function aggiornaTastoPausa() {
  const p = pausaPredefinita(), scritta = $('rMensaDalle').value || $('rMensaAlle').value;
  $('btnPausa').textContent = scritta ? 'Nessuna pausa' : `Metti pausa ${p.da}–${p.a}`;
  $('btnPausa').hidden = !scritta && !(p.da && p.a);
}
$('btnPausa').onclick = () => {
  pausaManuale = true;
  const p = pausaPredefinita(), scritta = $('rMensaDalle').value || $('rMensaAlle').value;
  $('rMensaDalle').value = scritta ? '' : p.da;
  $('rMensaAlle').value = scritta ? '' : p.a;
  aggiornaTastoPausa();
  salvaBozza();
};
['rMensaDalle', 'rMensaAlle'].forEach(id => $(id).addEventListener('input', () => { pausaManuale = true; aggiornaTastoPausa(); }));
let pausaAuto = false, pausaManuale = false;
// Pausa già scritta all'apertura di un rapportino nuovo: se poi arriva dal database una pausa diversa
// (l'app l'aveva scritta prima di averla scaricata), si aggiorna, ma solo se nessuno l'ha toccata
let pausaScritta = null;
function riallineaPausa() {
  const p = pausaPredefinita();
  if (!pausaScritta || pausaManuale || pausaAuto) return;
  if ($('rMensaDalle').value !== pausaScritta.da || $('rMensaAlle').value !== pausaScritta.a) return;
  $('rMensaDalle').value = p.da; $('rMensaAlle').value = p.a;
  pausaScritta = p;
  aggiornaTastoPausa();
  salvaBozza();
}
function pausaSecondoOrari() {
  if (pausaManuale) return;
  const p = pausaPredefinita();
  if (!p.da || !p.a) return;
  const turni = [...stato.presenti.values()].filter(o => o.dalle && o.alle);
  if (!turni.length) return;
  const tocca = turni.some(o => (fasciaInLavoro(p.da, p.a, o.dalle, o.alle) || []).length > 0);
  const da = $('rMensaDalle'), a = $('rMensaAlle');
  if (!tocca && da.value === p.da && a.value === p.a) { da.value = a.value = ''; pausaAuto = true; aggiornaTastoPausa(); }
  else if (tocca && pausaAuto && !da.value && !a.value) { da.value = p.da; a.value = p.a; pausaAuto = false; aggiornaTastoPausa(); }
}

function salvaBozza() {
  if (!stato.utente) return;
  pausaSecondoOrari();
  const b = { commessa: $('rCommessa').value, data: $('rData').value, presenti: Object.fromEntries(stato.presenti), automezzi: [...stato.mezziScelti], autisti: Object.fromEntries(stato.autisti), caposquadra: $('rCaposquadraScelta').value, pausaAuto, pausaManuale };
  for (const [k, id] of Object.entries(CAMPI_TESTO)) b[k] = $(id).value;
  ls.set(chiaveBozza(), b);
}
function caricaBozza() {
  const b = ls.get(chiaveBozza()) || {};
  $('rData').value = b.data || oggiISO();
  for (const [k, id] of Object.entries(CAMPI_TESTO)) $(id).value = b[k] || '';
  // rapportino nuovo: pausa già scritta; in una bozza si rispetta quello che c'è, anche se vuoto
  if (!('mensaDalle' in b)) { const p = pausaPredefinita(); $('rMensaDalle').value = p.da; $('rMensaAlle').value = p.a; pausaScritta = p; }
  else pausaScritta = null;
  pausaAuto = !!b.pausaAuto;
  pausaManuale = !!b.pausaManuale;
  aggiornaTastoPausa();
  riempiResponsabili();
  stato.presenti = new Map(Object.entries(b.presenti || {}));
  $('rCaposquadraScelta').value = '';
  riempiCapisquadra();
  stato.mezziScelti = new Set(Array.isArray(b.automezzi) ? b.automezzi : []);
  stato.autisti = new Map(Object.entries(b.autisti || {}));
  riempiCommesse();
  disegnaOperai();
  disegnaMezzi();
}
function svuotaModulo() {
  ls.del(chiaveBozza());
  $('rCommessa').value = '';
  document.querySelectorAll('[data-tutti]').forEach(inp => { inp.value = ''; });
  $('cercaOperaio').value = '';
  caricaBozza();
}
['rCommessa', 'rData', ...Object.values(CAMPI_TESTO)].forEach(id => $(id).addEventListener('input', salvaBozza));
$('rCommessa').addEventListener('change', salvaBozza);
$('rCaposquadraScelta').addEventListener('change', () => { salvaBozza(); aggiornaFirmaCapo(); });

$('btnSvuota').onclick = async () => {
  if (await conferma('Svuotare il rapportino?', '<p>Verranno tolti tutti i dati scritti finora.</p>', 'Svuota')) svuotaModulo();
};

$('formRapportino').addEventListener('submit', async e => {
  e.preventDefault();
  const commessa = $('rCommessa').value;
  const data = $('rData').value;
  const errori = [];
  if (!commessa) errori.push('scegli la <b>commessa</b>');
  if (compilaUfficio() && !$('rCaposquadraScelta').value) errori.push('scegli il <b>caposquadra</b>');
  if (!data) errori.push('scrivi la <b>data</b>');
  if (stato.presenti.size === 0) errori.push('segna almeno un <b>operaio presente</b> (casella P)');
  if (data && data > oggiISO()) errori.push('la data è nel futuro: controlla');
  const mezziInviati = stato.automezzi.filter(m => stato.mezziScelti.has(m));
  mezziInviati.filter(m => !stato.autisti.get(m)).forEach(m => errori.push(`scegli l'<b>autista</b> di <b>${esc(m)}</b>`));
  if (errori.length) {
    await finestra('Manca qualcosa', `<ul>${errori.map(x => `<li>${x}</li>`).join('')}</ul>`);
    return;
  }

  // gli orari si rileggono dallo schermo prima dell'invio
  document.querySelectorAll('#listaOperai .operaio.presente').forEach(div => {
    if (stato.presenti.has(div.dataset.nome)) stato.presenti.set(div.dataset.nome, orariRiga(div));
  });
  // ordine dell'elenco, come sul modulo
  const operai = stato.elenchi.operai.filter(n => stato.presenti.has(n)).map(nome => ({ nome, ...stato.presenti.get(nome) }));
  const senzaOrari = operai.filter(o => !o.dalle && !o.alle);
  if (senzaOrari.length && !await conferma('Mancano gli orari', `
    <p>${senzaOrari.length === operai.length ? 'Nessun operaio ha' : `${senzaOrari.length} operai su ${operai.length} non hanno`} l'orario di lavoro in cantiere (Dalle … Alle …):</p>
    <ul>${senzaOrari.map(o => `<li>${esc(o.nome)}</li>`).join('')}</ul>
    <p>Se hai scritto gli orari in "Stessi orari per tutti i presenti", controlla che compaiano nelle righe.</p>`, 'Continua lo stesso')) return;
  const autistiMezzi = mezziInviati.map(mezzo => ({ mezzo, autista: stato.autisti.get(mezzo) }));
  const doppi = [...new Set(autistiMezzi.map(x => x.autista).filter((a, i, v) => v.indexOf(a) !== i))];
  if (doppi.length && !await conferma('Stesso autista su più automezzi', `
    <ul>${doppi.map(a => `<li><b>${esc(a)}</b>: ${autistiMezzi.filter(x => x.autista === a).map(x => esc(x.mezzo)).join(', ')}</li>`).join('')}</ul>
    <p>È giusto? Può capitare se si sono alternati alla guida.</p>`, 'Continua lo stesso')) return;
  const ok = await conferma('Inviare il rapportino?', `
    <p><b>${dataIT(data)}</b> · commessa <b>${esc(commessa)}</b></p>
    <p>${operai.length} operai presenti:</p>
    <ul>${operai.map(o => `<li>${esc(o.nome)}${o.dalle || o.alle ? ` <span class="aiuto">(${esc(o.dalle)}–${esc(o.alle)})</span>` : ''}</li>`).join('')}</ul>
    ${autistiMezzi.length ? `<p>Automezzi:</p><ul>${autistiMezzi.map(x => `<li>${esc(x.mezzo)} – Autista: ${esc(x.autista)}</li>`).join('')}</ul>` : ''}
    <p class="errore">Dopo l'invio <b>non potrai più vederlo né modificarlo</b>.</p>`, 'Invia');
  if (!ok) return;

  const dati = {
    stato: 'arrivato',
    data,
    mese: data.slice(0, 7),
    commessa,
    localita: $('rLocalita').value.trim(),
    responsabileCommessa: $('rResponsabile').value.trim(),
    caposquadraUid: stato.utente.uid,
    caposquadraNome: compilaUfficio() ? $('rCaposquadraScelta').value : stato.utente.nome,
    compilatoDaUfficio: compilaUfficio(),
    compilatoDaNome: stato.utente.nome,
    operai,
    automezzi: mezziInviati, // nell'ordine dell'elenco
    autistiMezzi,
    // testi dell'intestazione in vigore al momento dell'invio (es. la revisione del modulo)
    intestazione: Object.fromEntries(Object.keys(INTESTAZIONE_BASE).map(k => [k, intestazione[k] ?? INTESTAZIONE_BASE[k]])),
    mensaDalle: $('rMensaDalle').value,
    mensaAlle: $('rMensaAlle').value,
    lavorazioni: $('rLavorazioni').value.trim(),
    altreNotizie: $('rNotizie').value.trim(),
    controlli: $('rControlli').value.trim(),
    compilatoIl: new Date().toISOString(),
    inviatoIl: serverTimestamp(),
    versioneApp: self.APP_VERSION
  };
  inviaRapportino(dati);
});

// L'invio parte subito; se manca il campo resta in coda sul telefono e parte da solo quando torna la rete.
// Il modulo si svuota in ogni caso: il caposquadra non rivede il rapportino inviato.
function inviaRapportino(dati) {
  const bozza = ls.get(chiaveBozza());
  const ref = doc(collection(db, 'rapportini'));
  const chiave = chiaveCoda();
  const uid = stato.utente.uid;
  ls.set(chiave, (ls.get(chiave) || 0) + 1);
  let consegnato = false;
  salvaCopia(uid, ref.id, dati);

  const scrittura = setDoc(ref, dati).then(() => {
    consegnato = true;
    togliCopia(uid, ref.id);
    ls.set(chiave, Math.max(0, (ls.get(chiave) || 1) - 1));
    controllaCoda();
  });

  svuotaModulo();
  $('inviatoTitolo').textContent = 'Invio in corso…';
  $('inviatoTesto').textContent = '';
  mostraVista('inviato');

  const attesa = setTimeout(() => {
    if (consegnato) return;
    $('inviatoTitolo').textContent = 'Rapportino in partenza';
    $('inviatoTesto').textContent = 'Ora non c\'è connessione: il rapportino è conservato sul telefono e partirà da solo. Quando torna il campo tieni aperta l\'app: può volerci qualche minuto. Non rifare il rapportino e non premere Esci.';
    controllaCoda();
  }, 6000);

  scrittura.then(() => {
    clearTimeout(attesa);
    $('inviatoTitolo').textContent = 'Rapportino inviato';
    $('inviatoTesto').textContent = `Il rapportino del ${dataIT(dati.data)} è arrivato al responsabile.`;
  }).catch(async err => {
    clearTimeout(attesa);
    ls.set(chiave, Math.max(0, (ls.get(chiave) || 1) - 1));
    controllaCoda();
    // invio rifiutato: il rapportino torna nel modulo per non perderlo
    if (bozza) { ls.set(chiaveBozza(), bozza); caricaBozza(); togliCopia(uid, ref.id); }
    mostraVista('compila');
    await finestra('Invio non riuscito', `<p>${esc(messaggioErrore(err))}</p><p>Il rapportino è stato rimesso nel modulo: puoi riprovare.</p>`);
  });
}

// Copia di sicurezza: se l'app viene chiusa, Firebase non può più dire che un invio è stato rifiutato
// (per esempio perché l'utente nel frattempo è stato disattivato). La copia resta sul telefono finché
// l'arrivo non è sicuro e all'apertura successiva il rapportino riparte, sempre con lo stesso identificativo.
const chiaveCopie = uid => `rapp_copie_${uid}`;
function salvaCopia(uid, id, dati) {
  const { inviatoIl, ...copia } = dati; // l'ora di invio la mette il server
  ls.set(chiaveCopie(uid), { ...(ls.get(chiaveCopie(uid)) || {}), [id]: copia });
}
function togliCopia(uid, id) {
  const copie = ls.get(chiaveCopie(uid)) || {};
  delete copie[id];
  if (Object.keys(copie).length) ls.set(chiaveCopie(uid), copie);
  else ls.del(chiaveCopie(uid));
}
async function recuperaCopie(uid) {
  const ids = Object.keys(ls.get(chiaveCopie(uid)) || {});
  if (!ids.length) return;
  // prima parte la coda normale di Firebase: la maggior parte delle copie si toglie così
  try { await waitForPendingWrites(db); } catch (_) { return; }
  for (const id of ids) {
    if (stato.utente?.uid !== uid) return;
    const copia = (ls.get(chiaveCopie(uid)) || {})[id];
    if (!copia) continue;
    const ref = doc(db, 'rapportini', id);
    // Il responsabile può leggere: se il rapportino c'è già non va mai riscritto, perderebbe le ore.
    // Il caposquadra non può leggere, ma il database gli rifiuta la scrittura su un rapportino già esistente.
    try {
      if ((await getDocFromServer(ref)).exists()) { togliCopia(uid, id); continue; }
    } catch (err) {
      if (err?.code !== 'permission-denied') return; // niente rete: si riprova alla prossima apertura
    }
    try {
      await setDoc(ref, { ...copia, inviatoIl: serverTimestamp() });
      togliCopia(uid, id);
      avviso(`Rapportino del ${dataIT(copia.data)} recuperato e inviato`, 'ok');
    } catch (err) {
      if (err?.code !== 'permission-denied') return;
      // rifiutato: se l'utente è attivo vuol dire che il rapportino è già arrivato; altrimenti la copia resta
      const profilo = await getDocFromServer(doc(db, 'utenti', uid)).catch(() => null);
      if (profilo?.exists() && profilo.data().attivo === true) togliCopia(uid, id);
    }
  }
}

function controllaCoda() {
  const n = ls.get(chiaveCoda()) || 0;
  $('avvisoCoda').hidden = n === 0;
  $('avvisoCoda').textContent = `⏳ ${n} rapportino/i in attesa di connessione: partiranno da soli. Quando torna il campo tieni aperta l'app: può volerci qualche minuto. Non rifarli e non premere Esci.`;
  if (n > 0) {
    waitForPendingWrites(db).then(() => { ls.del(chiaveCoda()); $('avvisoCoda').hidden = true; }).catch(() => {});
  }
}

$('btnNuovo').onclick = () => mostraVista('compila');

// ================================================================
// RESPONSABILE
// ================================================================
function avviaResponsabile() {
  // elenco dei rapportini arrivati, aggiornato in tempo reale
  const off = onSnapshot(query(collection(db, 'rapportini'), where('stato', '==', 'arrivato')), snap => {
    stato.arrivati = snap.docs.map(d => ({ id: d.id, ...d.data() }))
      .sort((a, b) => (b.data || '').localeCompare(a.data || '') || ((b.inviatoIl?.seconds || 0) - (a.inviatoIl?.seconds || 0)));
    disegnaArrivati();
  }, err => avviso(`Rapportini non disponibili: ${messaggioErrore(err)}`, 'errore'));
  stato.annulla.push(off);

  // assenze (8.7): voci come FERIE o MALATTIA con le colonne Excel delle ore; le decide lo sviluppatore
  const offA = onSnapshot(doc(db, 'elenchi', 'assenze'), snap => {
    stato.assenze = snap.exists() && Array.isArray(snap.data().voci) ? snap.data().voci : ASSENZE_BASE.map(a => ({ ...a }));
    disegnaGestioneAssenze();
  }, () => {});
  stato.annulla.push(offA);
  // operai senza rapportino già sollecitati al caposquadra (rapportini mancanti, 8.7)
  const offS = onSnapshot(collection(db, 'solleciti'), snap => {
    stato.solleciti = new Map(snap.docs.map(d => [d.id, d.data()]));
    if (!$('vistaConvalidati').hidden) disegnaConvalidati();
  }, () => {});
  stato.annulla.push(offS);

  // rapportini già convalidati (es. dal telefono o da casa) in attesa di essere scritti su Excel in ufficio
  const offDaScrivere = onSnapshot(query(collection(db, 'rapportini'), where('daScrivereExcel', '==', true)), snap => {
    stato.daScrivere = snap.docs.map(d => ({ id: d.id, ...d.data() }))
      .filter(r => r.stato === 'convalidato' && !r.fileExcel)
      .sort((a, b) => (a.data || '').localeCompare(b.data || '') || ((a.convalidatoIl?.seconds || 0) - (b.convalidatoIl?.seconds || 0)));
    aggiornaBarraDaScrivere();
  }, () => {});
  stato.annulla.push(offDaScrivere);

  if (stato.utente.sviluppatore) {
    const offU = onSnapshot(collection(db, 'utenti'), snap => disegnaUtenti(snap.docs.map(d => ({ uid: d.id, ...d.data() }))),
      err => avviso(`Elenco utenti non aggiornato: ${messaggioErrore(err)} (ricarica la pagina)`, 'errore'));
    stato.annulla.push(offU);
    // PIN degli utenti (li legge solo lo sviluppatore)
    const offP = onSnapshot(collection(db, 'accessi'), snap => {
      stato.pinUtenti = Object.fromEntries(snap.docs.map(d => [d.id, d.data().pin]));
      if (stato.utentiLista) disegnaUtenti(stato.utentiLista);
    }, err => avviso(`PIN non disponibili: ${messaggioErrore(err)}`, 'errore'));
    stato.annulla.push(offP);
  }

  // anni nell'elenco Convalidati: dal 2026 (inizio del rapportino digitale) all'anno in corso
  const annoOggi = Number(oggiISO().slice(0, 4));
  if (!$('annoConvalidati').options.length) {
    for (let a = annoOggi; a >= Math.min(2026, annoOggi); a--) $('annoConvalidati').add(new Option(a, a));
  }
  // la cartella Excel serve solo sul PC: sul telefono o sul tablet non si controlla nemmeno
  if (dispositivoMobile()) {
    stato.cartellaPronta = false;
    $('avvisoPonte').hidden = true;
    aggiornaInfoScrittura();
  } else {
    aggiornaStatoCartelle(true);
  }
}

function voceRapportino(r) {
  const conv = r.stato === 'convalidato';
  const extra = conv
    ? `<span class="etichetta ok">Convalidato ${esc(dataOraIT(r.convalidatoIl))}</span>`
    : `<span class="etichetta">Inviato ${esc(dataOraIT(r.inviatoIl))}</span>`;
  // spunta "scritto in Excel" con file e giorno (dal salvataggio della convalida)
  const giorno = r.giornoExcel || Number(String(r.data || '').slice(8, 10));
  const excel = !conv ? '' : r.fileExcel
    ? `<div class="spunta-excel" title="Cartella: ${esc(r.cartellaExcel || '')}"><span class="spunta">✓</span>Scritto in Excel · ${esc(r.fileExcel)} · giorno ${giorno}</div>`
    : '<div class="spunta-excel no">⏳ Da scrivere in Excel</div>';
  const nOperai = (r.operai?.length || 0) - (r.operaiTolti?.length || 0) + (r.operaiAggiunti?.length || 0);
  // (9.6) scheda con il giorno grande a sinistra (come un foglio di calendario), commessa in evidenza, icone
  const [, mm, gg] = String(r.data || '').split('-');
  const attesa = conv ? 0 : giorniDiAttesa(r.data);
  const sotto = r.assenza
    ? `<span class="etichetta-assenza">Assenza</span> ${esc(operaiDelRapportino(r).join(', '))} · segnata da ${esc(r.compilatoDaNome || '')}`
    : `<span title="Caposquadra">👷 ${esc(r.caposquadraNome)}</span><span class="sr-operai" title="Operai">👥 ${nOperai}</span>${r.correttoDaNome ? '<span class="tenue">corretto dall\'ufficio</span>' : ''}`;
  const destra = conv
    ? extra
    : `<span class="sr-ora">${esc(orarioInvio(r))}</span>${attesa > 2 ? `<span class="sr-attesa">in attesa da ${attesa} giorni</span>` : ''}`;
  return `<button class="voce scheda-rapp ${conv && r.fileExcel ? 'scritta' : ''} ${attesa > 2 ? 'vecchio' : ''}" data-id="${esc(r.id)}">
    <div class="sr-cal"><b>${esc(gg || '')}</b><span>${esc(MESI_BREVI[Number(mm) - 1] || '')}</span></div>
    <div class="sr-corpo">
      <div class="sr-riga1"><span class="sr-commessa">${esc(r.commessa)}</span>${r.localita ? `<span class="sr-localita">${esc(r.localita)}</span>` : ''}</div>
      <div class="sr-riga2">${sotto}</div>
      ${excel}
    </div>
    <div class="sr-destra">${destra}<span class="sr-freccia" aria-hidden="true">›</span></div>
  </button>`;
}
// Giorni passati dalla data del rapportino a oggi (per i rapportini che aspettano da tanto)
function giorniDiAttesa(dataISO) {
  const [a, m, g] = String(dataISO || '').split('-').map(Number);
  if (!a) return 0;
  const [oa, om, og] = oggiISO().split('-').map(Number);
  return Math.round((Date.UTC(oa, om - 1, og) - Date.UTC(a, m - 1, g)) / 86400000);
}
// "inviato alle 17:02" se il giorno è lo stesso del rapportino, altrimenti "inviato il 02/12 alle 16:49"
function orarioInvio(r) {
  const d = r.inviatoIl?.toDate ? r.inviatoIl.toDate() : (r.inviatoIl ? new Date(r.inviatoIl) : null);
  if (!d || isNaN(d)) return '';
  const ora = d.toLocaleTimeString('it-IT', { hour: '2-digit', minute: '2-digit' });
  const giorno = d.toLocaleDateString('sv-SE');
  return giorno === r.data ? `inviato alle ${ora}` : `inviato il ${giorno.slice(8, 10)}/${giorno.slice(5, 7)} alle ${ora}`;
}

function disegnaArrivati() {
  // le assenze segnate dall'ufficio non sono rapportini da convalidare: non stanno qui (9.0)
  const lista = stato.arrivati.filter(r => !r.assenza);
  const n = lista.length;
  $('contaArrivati').textContent = n;
  $('contaArrivati').classList.toggle('zero', n === 0);
  // (9.6) riepilogo in cima e rapportini raggruppati per giorno (dal più recente)
  const operaiTot = lista.reduce((s, r) => s + operaiDelRapportino(r).length, 0);
  const vecchi = lista.filter(r => giorniDiAttesa(r.data) > 2).length;
  const giorni = [...new Set(lista.map(r => r.data))].sort().reverse();
  const titoloGiorno = d => { const t = giornoLungo(d); return t.charAt(0).toUpperCase() + t.slice(1, -5); }; // "Mercoledì 02/12"
  $('listaArrivati').innerHTML = n ? `
    <div class="riepilogo-arrivati">
      <span><b>${n}</b> da convalidare</span><span><b>${operaiTot}</b> operai</span>
      ${vecchi ? `<span class="attenzione"><b>${vecchi}</b> in attesa da più di 2 giorni</span>` : ''}
    </div>
    ${giorni.map(d => {
      const delGiorno = lista.filter(r => r.data === d);
      return `<div class="gruppo-giorno">
        <div class="gruppo-titolo"><b>${esc(titoloGiorno(d))}</b><span class="periodo-conta">${delGiorno.length} rapportin${delGiorno.length === 1 ? 'o' : 'i'}</span></div>
        <div class="elenco">${delGiorno.map(voceRapportino).join('')}</div>
      </div>`;
    }).join('')}` : '<div class="nessuno">Nessun rapportino da convalidare</div>';
  // i rapportini mancanti dei Convalidati contano anche gli arrivati
  if (!$('vistaConvalidati').hidden && convalidati.length) disegnaConvalidati();
}
$('listaArrivati').addEventListener('click', e => {
  const v = e.target.closest('.voce');
  if (v) apriRapportino(stato.arrivati.find(r => r.id === v.dataset.id));
});

let offConvalidati = null;
let convalidati = [];
// Elenco Convalidati per ANNO → MESE → SETTIMANA (lunedì-domenica), in base alla DATA del rapportino
const mesiAperti = new Set(); // mesi aperti dall'utente (restano aperti quando l'elenco si aggiorna)

function caricaConvalidati() {
  if (offConvalidati) offConvalidati();
  const anno = $('annoConvalidati').value;
  if (!anno) return;
  const mesi = Array.from({ length: 12 }, (_, i) => `${anno}-${String(i + 1).padStart(2, '0')}`);
  offConvalidati = onSnapshot(query(collection(db, 'rapportini'), where('stato', '==', 'convalidato'), where('mese', 'in', mesi)), snap => {
    convalidati = snap.docs.map(d => ({ id: d.id, ...d.data() }))
      .sort((a, b) => (b.data || '').localeCompare(a.data || '') || ((b.convalidatoIl?.seconds || 0) - (a.convalidatoIl?.seconds || 0)));
    disegnaConvalidati();
  }, err => avviso(messaggioErrore(err), 'errore'));
  stato.annulla.push(() => offConvalidati && offConvalidati());
}
$('annoConvalidati').addEventListener('change', () => { mesiAperti.clear(); filtriMese.clear(); caricaConvalidati(); });

// Settimana ISO (lunedì-domenica): numero e lunedì della settimana di una data "AAAA-MM-GG"
function settimanaDi(iso) {
  const [a, m, g] = iso.split('-').map(Number);
  const d = new Date(Date.UTC(a, m - 1, g));
  const giornoSett = d.getUTCDay() || 7; // lunedì = 1 … domenica = 7
  const lunedi = new Date(d); lunedi.setUTCDate(d.getUTCDate() - giornoSett + 1);
  const giovedi = new Date(d); giovedi.setUTCDate(d.getUTCDate() + 4 - giornoSett);
  const inizioAnno = new Date(Date.UTC(giovedi.getUTCFullYear(), 0, 1));
  const numero = Math.ceil(((giovedi - inizioAnno) / 86400000 + 1) / 7);
  return { numero, lunedi: lunedi.toISOString().slice(0, 10) };
}
const ggmm = d => d.toISOString().slice(8, 10) + '/' + d.toISOString().slice(5, 7);

function disegnaConvalidati() {
  const box = $('listaConvalidati');
  const anno = $('annoConvalidati').value;
  // le assenze non sono rapportini di cantiere: si vedono nell'elenco "Assenze segnate" dei mancanti (9.0)
  const elencoConv = convalidati.filter(r => !r.assenza);
  $('totaleConvalidati').textContent = elencoConv.length ? `${elencoConv.length} rapportini nel ${anno}` : '';
  if (!elencoConv.length) { box.innerHTML = `<div class="nessuno">Nessun rapportino convalidato nel ${esc(anno)}</div>`; return; }

  // raggruppa: mese -> settimana (chiave = lunedì) -> rapportini
  const perMese = new Map();
  for (const r of elencoConv) {
    const mese = String(r.data || '').slice(0, 7);
    if (!perMese.has(mese)) perMese.set(mese, new Map());
    const s = settimanaDi(r.data);
    const sett = perMese.get(mese);
    if (!sett.has(s.lunedi)) sett.set(s.lunedi, { numero: s.numero, voci: [] });
    sett.get(s.lunedi).voci.push(r);
  }
  const mesiOrdinati = [...perMese.keys()].sort().reverse();
  if (!mesiAperti.size) mesiAperti.add(mesiOrdinati[0]); // il mese più recente parte aperto

  box.innerHTML = mesiOrdinati.map(mese => {
    const settimaneTutte = [...perMese.get(mese).entries()].sort((a, b) => b[0].localeCompare(a[0]));
    const delMese = settimaneTutte.flatMap(([, s]) => s.voci);
    const totale = delMese.length;
    const [a, m] = mese.split('-').map(Number);
    // filtri del mese: ognuno tiene i suoi; si sommano (caposquadra E operaio E giorno E commessa)
    const f = filtriMese.get(mese) || {};
    const attivi = FILTRI_CONVALIDATI.some(([k]) => f[k]);
    const passa = r => (!f.capo || nomeCaposquadra(r.caposquadraNome) === f.capo) && (!f.operaio || operaiDelRapportino(r).includes(f.operaio))
      && (!f.giorno || r.data === f.giorno) && (!f.commessa || r.commessa === f.commessa);
    const settimane = settimaneTutte.map(([l, s]) => [l, { ...s, voci: s.voci.filter(passa) }]).filter(([, s]) => s.voci.length);
    const trovati = settimane.reduce((s, [, x]) => s + x.voci.length, 0);
    const mancanti = mancantiDelMese(mese);
    const nMancanti = mancanti.reduce((s, x) => s + x.nomi.length, 0);
    return `<details class="periodo-mese" data-mese="${mese}" ${mesiAperti.has(mese) ? 'open' : ''}>
      <summary><span class="periodo-nome">${MESI[m - 1]} ${a}</span><span class="periodo-conta">${attivi ? `${trovati} su ${totale}` : `${totale} rapportin${totale === 1 ? 'o' : 'i'}`}</span></summary>
      ${barraFiltri(mese, delMese, f, attivi, trovati, totale, nMancanti)}
      ${pannelloMancanti(mese, mancanti)}
      ${settimane.length ? '' : '<div class="nessuno">Nessun rapportino con questi filtri</div>'}
      ${settimane.map(([lunedi, s]) => {
        const l = new Date(lunedi + 'T00:00:00Z'), dom = new Date(l); dom.setUTCDate(l.getUTCDate() + 6);
        return `<div class="periodo-settimana">
          <div class="settimana-titolo"><b>Settimana ${s.numero}</b><span>lun ${ggmm(l)} – dom ${ggmm(dom)}</span><span class="periodo-conta">${s.voci.length}</span></div>
          <div class="elenco">${s.voci.map(voceRapportino).join('')}</div>
        </div>`;
      }).join('')}
    </details>`;
  }).join('');
}

// ---- filtri dei Convalidati (per ogni mese; filtrano i rapportini già caricati, nessuna lettura in più)
const filtriMese = new Map(); // mese "AAAA-MM" -> { capo, operaio, giorno, commessa }
const FILTRI_CONVALIDATI = [['capo', 'Caposquadra'], ['operaio', 'Operaio'], ['giorno', 'Giorno'], ['commessa', 'Commessa']];
const GIORNI_BREVI = ['dom', 'lun', 'mar', 'mer', 'gio', 'ven', 'sab'];
// operai del rapportino: segnati dal caposquadra meno quelli tolti, più quelli aggiunti dall'ufficio
function operaiDelRapportino(r) {
  const tolti = r.operaiTolti || [];
  const segnati = (r.operai || []).map(o => o.nome).filter(n => !tolti.includes(n));
  return [...segnati, ...(r.operaiAggiunti || []).filter(n => !segnati.includes(n))];
}
// Il caposquadra può essere scritto in due modi: "Amore Vincenzo" (nome del suo utente, quando invia dal telefono)
// e "AMORE V." (riga del file Excel, quando compila l'ufficio). Per il filtro è la stessa persona: si usa il nome
// del file Excel se c'è un operaio con lo stesso cognome e la stessa iniziale del nome (9.2). I rapportini non cambiano.
const senzaAccenti = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
function nomeCaposquadra(nome) {
  const n = String(nome || '').trim();
  const operai = stato.elenchi.operai || [];
  if (!n || operai.includes(n)) return n;
  const p = senzaAccenti(n).split(' ');
  if (p.length < 2) return n;
  // cognome e nome in tutti e due gli ordini ("Amore Vincenzo" e "Vincenzo Amore"), anche con cognome di due parole
  const chiavi = new Set([`${p.slice(0, -1).join(' ')} ${p.at(-1)[0]}.`, `${p.slice(1).join(' ')} ${p[0][0]}.`]);
  const trovati = operai.filter(o => chiavi.has(senzaAccenti(o)));
  return trovati.length === 1 ? trovati[0] : n;
}

function barraFiltri(mese, voci, f, attivi, trovati, totale, nMancanti) {
  const ordina = v => [...new Set(v.filter(Boolean))].sort((x, y) => x.localeCompare(y, 'it'));
  const valori = {
    capo: ordina(voci.map(r => nomeCaposquadra(r.caposquadraNome))).map(v => [v, v]),
    operaio: ordina(voci.flatMap(operaiDelRapportino)).map(v => [v, v]),
    giorno: [...new Set(voci.map(r => r.data).filter(Boolean))].sort().map(d => [d, giornoBreve(d)]),
    commessa: ordina(voci.map(r => r.commessa)).map(v => [v, v])
  };
  return `<div class="filtri-mese" data-mese="${mese}">
    ${FILTRI_CONVALIDATI.map(([k, et]) => {
      // un valore scelto che non c'è più (es. rapportino eliminato) resta nel menu, così si vede e si può togliere
      const opz = f[k] && !valori[k].some(([v]) => v === f[k]) ? [[f[k], f[k]], ...valori[k]] : valori[k];
      return `<label class="filtro ${f[k] ? 'attivo' : ''}"><span>${et}</span>
        <select data-filtro="${k}"><option value="">Tutti</option>
          ${opz.map(([v, t]) => `<option value="${esc(v)}" ${v === f[k] ? 'selected' : ''}>${esc(t)}</option>`).join('')}
        </select></label>`;
    }).join('')}
    <div class="filtri-esito">
      ${attivi ? `<span>Trovati <b>${trovati}</b> su ${totale}</span>
        <button type="button" class="btn piccolo" data-togli-filtri>Togli filtri</button>` : ''}
      <button type="button" class="btn piccolo ${mancantiAperti.has(mese) ? 'primario' : ''} ${nMancanti ? 'con-mancanti' : ''}" data-mancanti>
        ${mancantiAperti.has(mese) ? 'Chiudi rapportini mancanti' : `Rapportini mancanti${nMancanti ? ` (${nMancanti})` : ' ✓'}`}</button>
    </div>
  </div>`;
}
$('listaConvalidati').addEventListener('change', e => {
  const sel = e.target.closest('[data-filtro]');
  if (!sel) return;
  const mese = sel.closest('.filtri-mese').dataset.mese;
  filtriMese.set(mese, { ...(filtriMese.get(mese) || {}), [sel.dataset.filtro]: sel.value });
  disegnaConvalidati();
});
// ricorda quali mesi sono aperti, così restano aperti quando arriva un nuovo rapportino
$('listaConvalidati').addEventListener('toggle', e => {
  const d = e.target.closest('.periodo-mese');
  const g = e.target.closest('.manc-tutti');
  if (g) { if (g.open) giorniManc.add(g.dataset.giorno); else giorniManc.delete(g.dataset.giorno); return; }
  if (!d) return;
  if (d.open) mesiAperti.add(d.dataset.mese); else mesiAperti.delete(d.dataset.mese);
}, true);
$('listaConvalidati').addEventListener('click', e => {
  const togli = e.target.closest('[data-togli-filtri]');
  if (togli) { filtriMese.delete(togli.closest('.filtri-mese').dataset.mese); disegnaConvalidati(); return; }
  const manc = e.target.closest('[data-mancanti]');
  if (manc) {
    const mese = manc.closest('.filtri-mese').dataset.mese;
    if (mancantiAperti.has(mese)) mancantiAperti.delete(mese); else mancantiAperti.add(mese);
    disegnaConvalidati();
    // all'apertura si legge anche il file Excel del mese, una volta (poi "Ricontrolla con Excel")
    if (mancantiAperti.has(mese) && !excelDelMese.has(mese)) leggiExcelDelMese(mese, true);
    return;
  }
  const ric = e.target.closest('[data-ricontrolla-excel]');
  if (ric) { leggiExcelDelMese(ric.dataset.ricontrollaExcel, true); return; }
  const vai = e.target.closest('[data-vai-giorno]');
  if (vai) {
    // clic sul giorno dei mancanti: filtro Giorno su quel giorno, per vedere quali squadre hanno mandato il rapportino
    const mese = vai.dataset.vaiGiorno.slice(0, 7);
    filtriMese.set(mese, { ...(filtriMese.get(mese) || {}), giorno: vai.dataset.vaiGiorno });
    disegnaConvalidati();
    return;
  }
  const mot = e.target.closest('[data-motivo]');
  if (mot) { indicaMotivo(mot.dataset.motivo, mot.dataset.nome); return; }
  // assenze segnate: riscrivi in Excel o togli
  const ass = e.target.closest('[data-ass-riscrivi], [data-ass-togli]');
  if (ass) {
    const id = ass.dataset.assRiscrivi || ass.dataset.assTogli;
    const r = [...convalidati, ...stato.arrivati].find(x => x.id === id);
    if (!r) return;
    if (ass.dataset.assRiscrivi) {
      ass.disabled = true;
      scriviAssenzaExcel(r).finally(() => { ass.disabled = false; });
    } else togliAssenza(r);
    return;
  }
  const v = e.target.closest('.voce');
  if (v) apriRapportino(convalidati.find(r => r.id === v.dataset.id));
});

// ---------------------------------------------------------------- rapportini mancanti e assenze (8.7)
// Per ogni giorno lavorativo passato: gli operai dell'elenco che non sono in nessun rapportino (arrivato o convalidato).
// Per ognuno l'ufficio indica il motivo:
// - un'assenza (FERIE, MALATTIA, …): diventa un piccolo rapportino convalidato dall'ufficio ("Assenze (ufficio)"),
//   scritto in Excel come gli altri (voce in colonna C, ore nelle colonne scelte nell'area sviluppatore);
// - una dimenticanza: si aggiunge l'operaio a un rapportino di quel giorno, oppure si sollecita il caposquadra.
// Le voci di assenza e le colonne sono state decise da Gianni guardando il file Excel (01/12/2026).
const COLONNE_ASSENZA = [['or', 'OR (D)'], ['sd', 'SD (E)'], ['on', 'ON (F)'], ['sn', 'SN (G)'], ['v', 'V (H)'], ['rol', 'ROL/FERIE (I)'], ['malattia', 'Malattia (J)']];
const ASSENZE_BASE = [
  { voce: 'FERIE', colonne: ['rol'], ore: 8 },
  { voce: 'MALATTIA', colonne: ['malattia'], ore: 8 },
  { voce: 'COMM.26', colonne: ['rol'], ore: null },
  { voce: 'SMONTO NOTTE', colonne: ['rol'], ore: 8 },
  { voce: 'SMONTO NOTTE S/O', colonne: [], ore: null },
  { voce: 'CORSO RFI', colonne: ['or', 'v'], ore: null },
  { voce: 'ASSENTE', colonne: [], ore: null }
];
const CAPO_ASSENZE = 'Assenze (ufficio)';
const mancantiAperti = new Set(); // mesi con l'elenco dei mancanti aperto
const giorniManc = new Set();     // giorni senza nessun rapportino con l'elenco degli operai aperto
const chiaveSollecito = (data, nome) => `${data}_${normCodice(nome)}`;
const etichettaColonna = k => (COLONNE_ASSENZA.find(([c]) => c === k) || [k, k])[1];
function giornoBreve(d) {
  const [aa, mm, gg] = d.split('-').map(Number);
  return `${GIORNI_BREVI[new Date(Date.UTC(aa, mm - 1, gg)).getUTCDay()]} ${String(gg).padStart(2, '0')}/${String(mm).padStart(2, '0')}`;
}
const GIORNI_LUNGHI = ['domenica', 'lunedì', 'martedì', 'mercoledì', 'giovedì', 'venerdì', 'sabato'];
function giornoLungo(d) {
  const [aa, mm, gg] = d.split('-').map(Number);
  return `${GIORNI_LUNGHI[new Date(Date.UTC(aa, mm - 1, gg)).getUTCDay()]} ${dataIT(d)}`;
}

// Giorni lavorativi del mese fino a ieri (niente sabato, domenica e festivi), dal primo giorno che ha rapportini nel database
function mancantiDelMese(mese) {
  // le righe "SCORTA 1", "SCORTA 2"… del file Excel sono posti di riserva per i nuovi assunti, non operai (9.1)
  const operai = (stato.elenchi.operai || []).filter(n => !/^\s*SCORTA\b/i.test(n));
  if (!operai.length) return [];
  const tutti = [...convalidati, ...stato.arrivati];
  const primo = tutti.reduce((min, r) => (r.data && (!min || r.data < min) ? r.data : min), '');
  const d = new Date(); d.setDate(d.getDate() - 1);
  const ieri = d.toLocaleDateString('sv-SE');
  const [a, m] = mese.split('-').map(Number);
  const esito = [];
  for (let g = 1; g <= new Date(a, m, 0).getDate(); g++) {
    const data = `${mese}-${String(g).padStart(2, '0')}`;
    if (!primo || data < primo || data > ieri || giornoSpeciale(data)) continue;
    const delGiorno = tutti.filter(r => r.data === data);
    const presenti = new Set(delGiorno.flatMap(operaiDelRapportino).map(n => n.trim().toUpperCase()));
    const senzaRapportino = operai.filter(n => !presenti.has(n.trim().toUpperCase()));
    // (9.4) chi ha la riga di quel giorno già compilata in Excel (anche scritta a mano) non è mancante
    const inExcel = excelDelMese.get(mese)?.righe;
    const excel = inExcel ? senzaRapportino.filter(n => inExcel.has(`${data}|${n.trim().toUpperCase()}`))
      .map(nome => ({ nome, ...inExcel.get(`${data}|${nome.trim().toUpperCase()}`) })) : [];
    const nomi = senzaRapportino.filter(n => !excel.some(x => x.nome === n));
    if (nomi.length || excel.length) esito.push({ data, nomi, excel, rapportini: delGiorno.length });
  }
  return esito;
}

// ---- dati già scritti nel file Excel del mese (9.4): si leggono una volta quando si aprono i "Rapportini mancanti"
// su un PC con il file collegato (Ponte o Chrome); sul telefono non si può. "Ricontrolla con Excel" li rilegge.
const excelDelMese = new Map(); // mese -> { stato: 'lettura'|'ok'|'no', righe: Map("AAAA-MM-GG|NOME" -> { commessa, ore }), file, motivo }
async function trovaFileDelMese(anno, mese) {
  const files = await CartellaExcel.listExcelFiles();
  const master = CartellaExcel.masterName(files);
  return files.find(f => f !== master && /presenze/i.test(f) && f.includes(String(anno)) &&
    (() => { const p = ExcelXlsm.parseMonthAndYear(f); return p.month === mese && p.year === anno; })()) || '';
}
async function leggiExcelDelMese(mese, chiedi = false) {
  if (excelDelMese.get(mese)?.stato === 'lettura') return;
  excelDelMese.set(mese, { stato: 'lettura' });
  disegnaConvalidati();
  let esito;
  try {
    let pronta = false;
    if (dispositivoMobile()) throw new Error('sul telefono il file Excel non si può leggere');
    if (stato.handleFintoExcel) pronta = !!stato.cartellaPronta;
    else {
      const s = await CartellaExcel.restore(true);
      aggiornaBarraPonte();
      pronta = s === 'pronta' || (chiedi && s === 'da-confermare' && await CartellaExcel.confirmAccess().catch(() => false));
      if (pronta) cartellaPronta();
    }
    if (!pronta) throw new Error('cartella dei file Excel non collegata su questo PC');
    const [a, m] = mese.split('-').map(Number);
    const file = await trovaFileDelMese(a, m);
    if (!file) throw new Error(`nella cartella collegata non c'è il file presenze di ${MESI[m - 1]} ${a}`);
    const { workers, righe } = await ExcelXlsm.readRigheCompilate(await CartellaExcel.readBytes(file));
    const nomeDi = new Map(workers.map(w => [w.index, w.name.trim().toUpperCase()]));
    const mappa = new Map();
    for (const r of righe) {
      const nome = nomeDi.get(r.index);
      if (nome) mappa.set(`${mese}-${String(r.giorno).padStart(2, '0')}|${nome}`, { commessa: r.commessa, ore: r.ore });
    }
    esito = { stato: 'ok', righe: mappa, file, cartella: CartellaExcel.name() };
  } catch (err) {
    esito = { stato: 'no', motivo: err.message };
  }
  excelDelMese.set(mese, esito);
  disegnaConvalidati();
}
const oreExcelTesto = ore => Object.entries(ore || {}).map(([k, v]) => `${(VOCI_ORE_EXCEL.find(([c]) => c === k) || [k, k])[1]} ${fmtOre(v)}`).join(', ');

// Riga in cima ai mancanti: se il file Excel del mese è stato letto (9.4)
function statoExcelMancanti(mese) {
  const x = excelDelMese.get(mese);
  const tasto = `<button type="button" class="btn piccolo" data-ricontrolla-excel="${mese}">${x?.stato === 'ok' ? 'Ricontrolla con Excel' : 'Controlla con Excel'}</button>`;
  if (x?.stato === 'lettura') return '<div class="manc-excel"><span>⏳ Leggo il file Excel del mese…</span></div>';
  if (x?.stato === 'ok') return `<div class="manc-excel"><span>✓ Controllati anche i dati scritti in Excel: <b>${esc(x.file)}</b>${x.cartella ? ` (cartella ${esc(x.cartella)})` : ''}</span>${tasto}</div>`;
  return `<div class="manc-excel attenzione"><span>⚠ Excel non letto${x?.motivo ? ` (${esc(x.motivo)})` : ''}: i dati scritti a mano in Excel non sono considerati.</span>${tasto}</div>`;
}
// In fondo ai mancanti: chi non ha rapportino ma ha la riga già compilata in Excel (es. scritta a mano)
function elencoGiaInExcel(elenco) {
  const tutti = elenco.flatMap(x => (x.excel || []).map(e => ({ ...e, data: x.data })));
  if (!tutti.length) return '';
  return `<details class="manc-assenze"><summary><b>Già scritti in Excel (non dall'app): ${tutti.length}</b></summary>
    ${tutti.map(e => `<div class="manc-operaio"><span><b>${esc(giornoBreve(e.data))}</b> · ${esc(e.nome)} · ${esc(e.commessa || '(senza commessa)')} ${esc(oreExcelTesto(e.ore))}</span></div>`).join('')}
  </details>`;
}

function pannelloMancanti(mese, tuttiGiorni) {
  if (!mancantiAperti.has(mese)) return '';
  if (!stato.elenchi.operai?.length) return '<div class="mancanti"><div class="nessuno">L\'elenco degli operai non è ancora arrivato.</div></div>';
  const elenco = tuttiGiorni.filter(x => x.nomi.length);
  if (!elenco.length) return `<div class="mancanti">${statoExcelMancanti(mese)}<div class="ok-box">Nessun rapportino mancante in questo mese ✓</div>${elencoAssenze(mese)}${elencoGiaInExcel(tuttiGiorni)}</div>`;
  return `<div class="mancanti">
    ${statoExcelMancanti(mese)}
    <p class="aiuto">Giorni lavorativi fino a ieri: operai dell'elenco che non sono in nessun rapportino (arrivato o convalidato), senza un motivo indicato e senza niente scritto in Excel. Clic sul giorno per vedere i rapportini di quel giorno.</p>
    ${elenco.map(x => {
      const righe = x.nomi.map(n => {
        const s = stato.solleciti.get(chiaveSollecito(x.data, n));
        return `<div class="manc-operaio"><b>${esc(n)}</b>
          ${s ? `<span class="etichetta">Sollecitato${s.il ? ` il ${esc(dataOraIT(s.il))}` : ''}</span>` : ''}
          <button type="button" class="btn piccolo" data-motivo="${esc(x.data)}" data-nome="${esc(n)}">Indica motivo</button></div>`;
      }).join('');
      return `<div class="manc-giorno">
        <div class="manc-titolo"><button type="button" class="link" data-vai-giorno="${x.data}">${esc(giornoBreve(x.data))}</button>
          <span>${x.rapportini ? `${x.nomi.length} senza rapportino` : `<b>nessun rapportino in questo giorno</b> · ${x.nomi.length} operai`}</span></div>
        ${x.rapportini ? righe : `<details class="manc-tutti" data-giorno="${x.data}" ${giorniManc.has(x.data) ? 'open' : ''}><summary>Mostra gli operai</summary>${righe}</details>`}
      </div>`;
    }).join('')}
    ${elencoAssenze(mese)}
    ${elencoGiaInExcel(tuttiGiorni)}
  </div>`;
}

async function indicaMotivo(data, nome) {
  const voci = stato.assenze.length ? stato.assenze : ASSENZE_BASE;
  const delGiorno = [...stato.arrivati, ...convalidati].filter(r => r.data === data && !r.assenza);
  let azione = null;
  const prom = finestra('Rapportino mancante', `
    <p><b>${esc(nome)}</b> · ${esc(giornoLungo(data))}</p>
    <label class="campo"><span>Motivo</span><select id="mtVoce">
      ${voci.map((a, i) => `<option value="${i}">${esc(a.voce)}</option>`).join('')}
      <option value="dim">Dimenticanza del caposquadra</option>
    </select></label>
    <div id="mtOre" class="mt-ore"></div>
    <div id="mtDim" hidden>
      ${delGiorno.length ? `<p>Se il caposquadra ha dimenticato di segnarlo, aggiungilo al rapportino della sua squadra:</p>
        ${delGiorno.map(r => `<div class="manc-rapp"><span><b>${esc(r.commessa)}</b> · Caposquadra ${esc(r.caposquadraNome)} · ${operaiDelRapportino(r).length} operai
          <span class="tenue">(${r.stato === 'convalidato' ? 'convalidato' : 'da convalidare'})</span></span>
          <button type="button" class="btn piccolo" data-az="aggiungi" data-id="${esc(r.id)}">Aggiungi qui</button></div>`).join('')}`
        : '<p>In questo giorno non è arrivato nessun rapportino.</p>'}
      <p>Se manca proprio il rapportino, lo deve mandare il caposquadra:</p>
      <button type="button" class="btn" data-az="sollecita">Sollecita il caposquadra (WhatsApp)</button>
    </div>`,
    [{ testo: 'Annulla', valore: false }, { testo: 'Salva e scrivi su Excel', valore: 'salva', primario: true }]);
  const btnSalva = $('finestraBottoni').lastElementChild;
  const aggiorna = () => {
    const scelta = $('mtVoce').value;
    $('mtDim').hidden = scelta !== 'dim';
    btnSalva.hidden = scelta === 'dim';
    if (scelta === 'dim') { $('mtOre').innerHTML = ''; return; }
    const a = voci[Number(scelta)];
    $('mtOre').innerHTML = a.colonne.length
      ? `${a.colonne.map(k => `<label class="campo"><span>Ore in ${esc(etichettaColonna(k))}</span>
          <input class="ore" inputmode="decimal" data-col="${k}" value="${a.ore ?? ''}" placeholder="scrivi le ore"></label>`).join('')}
        <p class="aiuto">In Excel: <b>${esc(a.voce)}</b> nella colonna C e le ore nella colonna indicata.</p>`
      : `<p class="aiuto">In Excel: solo <b>${esc(a.voce)}</b> nella colonna C, senza ore.</p>`;
  };
  $('mtVoce').onchange = aggiorna;
  aggiorna();
  $('mtDim').onclick = e => {
    const b = e.target.closest('[data-az]');
    if (!b) return;
    azione = { tipo: b.dataset.az, id: b.dataset.id };
    $('finestraBottoni').firstElementChild.click(); // chiude la finestra
  };
  // le ore si leggono prima che la finestra si chiuda (il contenuto resta, ma meglio averle subito)
  let ore = null, voce = null;
  btnSalva.addEventListener('click', () => {
    const a = voci[Number($('mtVoce').value)];
    voce = a?.voce;
    ore = Object.fromEntries([...document.querySelectorAll('#mtOre [data-col]')].map(i => [i.dataset.col, i.value.trim().replace('.', ',')]));
  }, { capture: true });
  const esito = await prom;

  if (azione?.tipo === 'aggiungi') {
    aggiungiOperaioA(delGiorno.find(r => r.id === azione.id), nome);
  } else if (azione?.tipo === 'sollecita') {
    const testo = `Ciao, manca il rapportino di ${giornoLungo(data)} per ${nome}. Per favore mandalo dall'app Rapportino di Cantiere. Grazie`;
    window.open('https://wa.me/?text=' + encodeURIComponent(testo), '_blank');
    try {
      await setDoc(doc(db, 'solleciti', chiaveSollecito(data, nome)),
        { data, mese: data.slice(0, 7), nome, il: serverTimestamp(), daNome: stato.utente.nome });
    } catch (err) { avviso(messaggioErrore(err), 'errore'); }
  } else if (esito === 'salva' && voce) {
    const sbagliate = Object.values(ore).filter(v => v && (num(v) <= 0 || num(v) > 24));
    if (sbagliate.length) { avviso('Ore non valide: scrivi un numero da 0,5 a 24', 'errore'); return indicaMotivo(data, nome); }
    if (Object.keys(ore).length && !Object.values(ore).some(v => num(v) > 0)) { avviso(`Scrivi le ore per ${voce}`, 'errore'); return indicaMotivo(data, nome); }
    await salvaAssenza(nome, data, voce, ore);
  }
}

// L'assenza (9.0, scelta di Gianni): scrive SOLO in Excel, senza aprire nessun rapportino, senza archivio e senza PDF.
// Nel database resta un appunto (un documento "rapportini" con assenza: true, così le regole non cambiano) che serve
// a ricordare che l'operaio è giustificato; non compare tra Arrivati e Convalidati, ma nell'elenco "Assenze segnate".
// Se in quel momento Excel non è raggiungibile (telefono, cartella non collegata) resta "da scrivere" e la si scrive dopo.
async function salvaAssenza(nome, data, voce, ore) {
  const vuote = () => Object.fromEntries(VOCI_ORE_EXCEL.map(([k]) => [k, '']));
  const blocco = {
    righe: [{ commessa: voce, entrata: '', uscita: '', pausa: '' }, { commessa: '', entrata: '', uscita: '', pausa: '' }],
    ore: { t1: { ...vuote(), ...ore }, t2: vuote() },
    operai: [nome]
  };
  const ref = doc(collection(db, 'rapportini'));
  const dati = {
    stato: 'arrivato', assenza: true,
    data, mese: data.slice(0, 7), commessa: voce, localita: '', responsabileCommessa: '',
    caposquadraUid: stato.utente.uid, caposquadraNome: CAPO_ASSENZE,
    compilatoDaUfficio: true, compilatoDaNome: stato.utente.nome,
    operai: [{ nome }], automezzi: [], autistiMezzi: [],
    intestazione: Object.fromEntries(Object.keys(INTESTAZIONE_BASE).map(k => [k, intestazione[k] ?? INTESTAZIONE_BASE[k]])),
    mensaDalle: '', mensaAlle: '', lavorazioni: '', altreNotizie: '', controlli: '',
    blocchi: [blocco],
    compilatoIl: new Date().toISOString(),
    inviatoIl: serverTimestamp(),
    versioneApp: self.APP_VERSION
  };
  const conv = { stato: 'convalidato', convalidatoIl: serverTimestamp(), convalidatoDaUid: stato.utente.uid, convalidatoDaNome: stato.utente.nome, daScrivereExcel: true };
  try {
    await setDoc(ref, dati);  // le regole vogliono la creazione come "arrivato"…
    await updateDoc(ref, conv); // …e subito dopo diventa un'assenza convalidata, in attesa di Excel
  } catch (err) { await finestra('Assenza non salvata', `<p>${esc(messaggioErrore(err))}</p>`); return; }
  await scriviAssenzaExcel({ ...dati, ...conv, id: ref.id }, true);
}

// Testo breve dell'assenza: "ASTUCCIA G. · 02/11/2026 · MALATTIA 8 ore"
function oreAssenza(r) {
  const ore = Object.entries(r.blocchi?.[0]?.ore?.t1 || {}).filter(([, v]) => num(v) > 0);
  return ore.map(([k, v]) => `${fmtOre(num(v))} ore${ore.length > 1 ? ` in ${etichettaColonna(k)}` : ''}`).join(', ');
}
function testoAssenza(r) {
  const ore = oreAssenza(r);
  return `${operaiDelRapportino(r)[0] || ''} · ${dataIT(r.data)} · ${r.commessa}${ore ? ' ' + ore : ''}`;
}

// La cartella Excel è pronta su questo PC? (sul telefono mai: lì si scrive dopo dal PC)
async function cartellaExcelPronta() {
  if (dispositivoMobile()) return false;
  if (stato.handleFintoExcel) return !!stato.cartellaPronta;
  const s = await CartellaExcel.restore(true);
  aggiornaBarraPonte();
  if (s === 'pronta' || (s === 'da-confermare' && await CartellaExcel.confirmAccess().catch(() => false))) { cartellaPronta(); return true; }
  mostraAvvisoCartella(s);
  return false;
}

// Scrive in Excel la riga dell'assenza (voce in C, ore nelle colonne scelte). nuova = appena segnata:
// se la riga in Excel è già piena e si annulla, l'assenza appena creata si toglie (niente cambia da nessuna parte).
async function scriviAssenzaExcel(r, nuova = false) {
  const testo = testoAssenza(r);
  if (!await cartellaExcelPronta()) {
    avviso(`${testo}: segnata. In Excel la scrivi dal PC dell'ufficio ("Scrivi tutti su Excel" o "Riscrivi in Excel")`, 'ok');
    return false;
  }
  const nome = operaiDelRapportino(r)[0];
  try {
    const { records, errori } = calcolaRecordDi(r, r.blocchi, [nome]);
    if (errori.length) throw new Error(errori.join('; '));
    const [anno, mese, giorno] = String(r.data).split('-').map(Number);
    const fileName = await fileDelMese(anno, mese);
    if (!fileName) return false;
    if (await CartellaExcel.isOpenInExcel(fileName)) throw new Error(`il file ${fileName} è aperto in Excel: chiudilo e riprova`);
    const bytes = await CartellaExcel.readBytes(fileName);
    const indice = new Map((await ExcelXlsm.readWorkers(bytes)).map(w => [w.name.trim().toUpperCase(), w.index]));
    if (!indice.has(nome.trim().toUpperCase())) throw new Error(`${nome} non è nel file ${fileName}`);
    const daScrivere = records.map(x => ({ ...x, workerIndex: indice.get(x.workerName.trim().toUpperCase()) }));
    const conflitti = await ExcelXlsm.findConflicts(bytes, giorno, daScrivere);
    if (conflitti.length) {
      const c = conflitti[0];
      const ok = await finestra('Dati già presenti in Excel', `
        <p>In <b>${esc(fileName)}</b>, giorno ${giorno}, la riga di <b>${esc(nome)}</b> contiene già:</p>
        <p class="ok-box">${esc(etichettaTurno(c.existing))}</p>
        <p>Al suo posto andrebbe: <b>${esc(etichettaTurno(c.nuovo))}</b></p>`,
        [{ testo: nuova ? 'Annulla (non segnare l\'assenza)' : 'Annulla', valore: false }, { testo: 'Sovrascrivi', valore: true, primario: true }]);
      if (!ok) {
        if (nuova) { await deleteDoc(doc(db, 'rapportini', r.id)).catch(() => {}); avviso('Assenza non segnata: Excel non è stato toccato'); }
        else avviso('Excel non è stato toccato');
        return false;
      }
    }
    if (!await CartellaExcel.hasBackupToday(fileName)) {
      try { await CartellaExcel.datedBackup(fileName, bytes); }
      catch (e) { throw new Error(`copia di sicurezza non riuscita (${e.message}): Excel non è stato modificato`); }
    }
    const risultato = await ExcelXlsm.writePresenze(bytes, giorno, daScrivere);
    await CartellaExcel.writeBytes(fileName, risultato.bytes);
    const righe = daScrivere.map(x => `${x.workerName}|${x.turno}|${2 + (giorno - 1) * 69 + (x.workerIndex - 1) * 2 + (x.turno - 1)}`);
    await updateDoc(doc(db, 'rapportini', r.id), {
      daScrivereExcel: false, fileExcel: fileName, cartellaExcel: CartellaExcel.name(), giornoExcel: giorno, righeExcel: righe,
      scrittoExcelIl: serverTimestamp(), scrittoExcelDaNome: stato.utente.nome
    });
    avviso(`✓ ${testo}: scritto in Excel (${fileName}, riga ${righe[0].split('|')[2]})`, 'ok');
    return true;
  } catch (err) {
    const msg = /NoModificationAllowed|InvalidState|being used|in uso/i.test(`${err.name} ${err.message}`)
      ? 'il file è in uso (forse aperto in Excel): chiudilo e riprova' : messaggioErrore(err);
    await finestra('Scrittura in Excel non riuscita', `<p>${esc(testo)}</p><p>${esc(msg)}</p>
      <p>L'assenza resta segnata: la scrivi dopo con "Riscrivi in Excel" nell'elenco "Assenze segnate".</p>`);
    return false;
  }
}

// Togli un'assenza segnata per sbaglio: dall'app e, se si vuole, anche dalla riga di Excel (solo se è ancora quella)
async function togliAssenza(r) {
  const testo = testoAssenza(r);
  const bottoni = [{ testo: 'Annulla', valore: false }, { testo: 'Togli solo dall\'app', valore: 'app', pericolo: !r.fileExcel }];
  if (r.fileExcel) bottoni.push({ testo: 'Togli anche da Excel', valore: 'excel', pericolo: true });
  const scelta = await finestra('Togliere l\'assenza?', `<p><b>${esc(testo)}</b></p>
    ${r.fileExcel ? `<p>È scritta in Excel nel file <b>${esc(r.fileExcel)}</b> (cartella ${esc(r.cartellaExcel || '')}). Puoi togliere anche la riga da Excel: l'app la svuota solo se contiene ancora questa assenza.</p>` : ''}
    <p>L'operaio tornerà tra i rapportini mancanti di quel giorno.</p>`, bottoni);
  if (!scelta) return;
  if (scelta === 'excel') {
    if (!await cartellaExcelPronta()) { avviso('Collega prima la cartella dei file Excel (o il Ponte PC)', 'errore'); return; }
    try {
      const nome = operaiDelRapportino(r)[0];
      const { records } = calcolaRecordDi(r, r.blocchi, [nome]);
      const [, , giorno] = String(r.data).split('-').map(Number);
      const fileName = r.fileExcel;
      if (await CartellaExcel.isOpenInExcel(fileName)) throw new Error(`il file ${fileName} è aperto in Excel: chiudilo e riprova`);
      const bytes = await CartellaExcel.readBytes(fileName);
      const indice = new Map((await ExcelXlsm.readWorkers(bytes)).map(w => [w.name.trim().toUpperCase(), w.index]));
      const recs = records.map(x => ({ ...x, workerIndex: indice.get(x.workerName.trim().toUpperCase()) }));
      // nessun "conflitto" = la riga contiene ancora proprio questa assenza (o è già vuota): allora si può svuotare
      if ((await ExcelXlsm.findConflicts(bytes, giorno, recs)).length) throw new Error('in Excel quella riga è stata cambiata: controllala a mano, non la tocco');
      const vuoti = recs.map(x => ({ ...x, cantiere: '', commessa: '', ...Object.fromEntries(VOCI_ORE_EXCEL.map(([k]) => [k, 0])) }));
      if (!await CartellaExcel.hasBackupToday(fileName)) await CartellaExcel.datedBackup(fileName, bytes);
      await CartellaExcel.writeBytes(fileName, (await ExcelXlsm.writePresenze(bytes, giorno, vuoti)).bytes);
    } catch (err) { await finestra('Riga di Excel non svuotata', `<p>${esc(messaggioErrore(err))}</p><p>L'assenza non è stata tolta.</p>`); return; }
  }
  try { await deleteDoc(doc(db, 'rapportini', r.id)); avviso(`Assenza tolta: ${testo}`, 'ok'); }
  catch (err) { avviso(messaggioErrore(err), 'errore'); }
  // la riga di Excel è cambiata: se il file del mese era già stato letto per i mancanti, si rilegge
  const mese = String(r.data).slice(0, 7);
  if (scelta === 'excel' && excelDelMese.get(mese)?.stato === 'ok') leggiExcelDelMese(mese);
}

// Elenco "Assenze segnate" del mese, in fondo al riquadro dei rapportini mancanti
function elencoAssenze(mese) {
  const assenze = [...convalidati, ...stato.arrivati].filter(r => r.assenza && String(r.data).startsWith(mese))
    .sort((a, b) => a.data.localeCompare(b.data) || testoAssenza(a).localeCompare(testoAssenza(b)));
  if (!assenze.length) return '';
  return `<div class="manc-assenze"><div class="manc-titolo"><b>Assenze segnate (${assenze.length})</b></div>
    ${assenze.map(r => `<div class="manc-operaio">
      <span><b>${esc(giornoBreve(r.data))}</b> · ${esc(operaiDelRapportino(r)[0] || '')} · <span class="etichetta-assenza">${esc(r.commessa)}</span> ${esc(oreAssenza(r))}</span>
      <span class="tenue">${r.fileExcel && !r.daScrivereExcel ? `✓ in Excel (${esc(r.cartellaExcel || '')})` : '⏳ da scrivere in Excel'}</span>
      <button type="button" class="btn piccolo" data-ass-riscrivi="${esc(r.id)}">${r.fileExcel && !r.daScrivereExcel ? 'Riscrivi in Excel' : 'Scrivi in Excel'}</button>
      <button type="button" class="btn piccolo pericolo" data-ass-togli="${esc(r.id)}">Togli</button>
    </div>`).join('')}
  </div>`;
}

// Operaio dimenticato dal caposquadra: si apre il rapportino della squadra con l'operaio già aggiunto nella pagina 2
function aggiungiOperaioA(r, nome) {
  if (!r) return;
  apriRapportino(r);
  const ap = stato.aperto;
  if (ap.tolti.includes(nome)) ap.tolti = ap.tolti.filter(n => n !== nome);
  else if (!ap.aggiunti.includes(nome) && !(ap.dati.operai || []).some(o => o.nome === nome)) ap.aggiunti.push(nome);
  const b0 = ap.blocchi[0];
  if (b0 && !b0.operai.includes(nome)) b0.operai.push(nome);
  ridisegnaRapportino();
  avviso(`${nome} aggiunto: controlla i suoi orari (clic sui "…") e le ore, poi salva o convalida`, 'ok');
}

// ---- area sviluppatore: voci di assenza (colonne Excel delle ore e ore proposte)
function disegnaGestioneAssenze() {
  if (!$('listaAssenze')) return;
  const commesse = stato.elenchi.commesse || [];
  $('listaAssenze').innerHTML = stato.assenze.length ? stato.assenze.map((a, i) => `<div class="voce-assenza" data-i="${i}">
      <div class="voce-titolo">${esc(a.voce)}${commesse.length && !commesse.includes(a.voce) ? ' <span class="tenue">(non è nell\'elenco del file Excel)</span>' : ''}</div>
      <div class="assenza-colonne">${COLONNE_ASSENZA.map(([k, et]) => `<label class="chip ${a.colonne.includes(k) ? 'si' : ''}">
        <input type="checkbox" data-col="${k}" ${a.colonne.includes(k) ? 'checked' : ''}>${esc(et)}</label>`).join('')}</div>
      <label class="assenza-ore"><span>Ore proposte</span><input class="ore" inputmode="decimal" data-ore value="${esc(a.ore ?? '')}" placeholder="da scrivere"></label>
      <button class="btn piccolo pericolo" type="button" data-togli-assenza>Togli</button>
    </div>`).join('')
    : '<div class="nessuno">Nessuna voce di assenza.</div>';
  const libere = commesse.filter(c => !stato.assenze.some(a => a.voce === c));
  $('assenzaVoce').innerHTML = '<option value="">— Scegli dall\'elenco del file Excel —</option>' + libere.map(c => `<option>${esc(c)}</option>`).join('');
}
async function salvaAssenze(voci, testoOk) {
  try {
    await setDoc(doc(db, 'elenchi', 'assenze'), { voci, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome });
    if (testoOk) avviso(testoOk, 'ok');
  } catch (err) { avviso(messaggioErrore(err), 'errore'); disegnaGestioneAssenze(); }
}
$('listaAssenze').addEventListener('change', e => {
  const riga = e.target.closest('.voce-assenza');
  if (!riga) return;
  const voci = stato.assenze.map(a => ({ ...a, colonne: [...a.colonne] }));
  const a = voci[Number(riga.dataset.i)];
  if (e.target.dataset.col) {
    const k = e.target.dataset.col;
    a.colonne = e.target.checked ? COLONNE_ASSENZA.map(([c]) => c).filter(c => c === k || a.colonne.includes(c)) : a.colonne.filter(c => c !== k);
  } else if (e.target.dataset.ore !== undefined) {
    const v = e.target.value.trim();
    a.ore = v === '' ? null : num(v);
  } else return;
  salvaAssenze(voci, `${a.voce}: salvato`);
});
$('listaAssenze').addEventListener('click', async e => {
  if (!e.target.closest('[data-togli-assenza]')) return;
  const i = Number(e.target.closest('.voce-assenza').dataset.i);
  const a = stato.assenze[i];
  if (!await conferma('Togliere la voce?', `<p><b>${esc(a.voce)}</b> non comparirà più tra i motivi dei rapportini mancanti.</p>`, 'Togli')) return;
  salvaAssenze(stato.assenze.filter((_, x) => x !== i), 'Voce tolta');
});
$('formAssenza').addEventListener('submit', e => {
  e.preventDefault();
  const voce = $('assenzaVoce').value;
  if (!voce) return;
  salvaAssenze([...stato.assenze, { voce, colonne: [], ore: null }], `Aggiunta: ${voce}. Ora scegli la colonna delle ore`);
});

// ---------------------------------------------------------------- dettaglio
function orarioInOre(hhmm) {
  const m = String(hhmm || '').match(/^(\d{1,2}):(\d{2})/);
  return m ? parseInt(m[1]) + parseInt(m[2]) / 60 : null;
}
function differenzaOre(da, a) {
  const x = orarioInOre(da), y = orarioInOre(a);
  if (x === null || y === null) return 0;
  return y >= x ? y - x : y + 24 - x; // turno a cavallo della mezzanotte
}
const oreVuote = () => Object.fromEntries(VOCI_ORE.map(([k]) => [k, '']));

// Orario uguale per tutti gli operai del rapportino ('' se diversi o mancanti)
const orarioComune = (r, k) => { const s = new Set((r.operai || []).map(o => o[k]).filter(Boolean)); return s.size === 1 ? [...s][0] : ''; };

// Ore proposte per un turno del blocco (l'ufficio le può sempre cambiare). Regola decisa da Gianni (7.7):
// - LAVORO = da inizio a fine lavori, meno la pausa: Ord. D fino a 8 ore, il resto Straord. D;
// - VIAGGIO = da arrivo in deposito a inizio lavori + da fine lavori a rientro in deposito, ognuno solo se c'è
//   (con solo inizio e fine lavori niente viaggio; con solo l'arrivo in deposito solo il viaggio di andata, e viceversa).
// Per ogni commessa l'area sviluppatore sceglie (elenchi/correnti, campo viaggi):
// - "Viaggio vero" (valore 'vero'): il viaggio si conta tutto, senza massimo;
// - "Nessuno" (valore 0): il tempo di viaggio non conta, si pagano solo le ore da inizio a fine lavori.
// Se non è stato scelto niente vale Viaggio vero, per tutte le commesse compresa COMM.0. I vecchi valori 1 e 0,5 valgono Viaggio vero.
// es. arrivo 06:00, lavori 08:00-16:00, rientro 18:00, pausa 1 → Ord. D 7 + Viaggio 4.
const VIAGGIO_VERO = 'vero';
const viaggioDi = c => {
  const scelto = stato.elenchi.viaggi?.[c];
  return scelto !== undefined && scelto !== VIAGGIO_VERO && Number(scelto) === 0 ? 0 : VIAGGIO_VERO;
};
// SABATO, DOMENICA E FESTIVI (8.1, regola di Gianni): tutte le ore di lavoro sono straordinario, il viaggio resta viaggio.
// I festivi nazionali (con Pasqua e Pasquetta) si calcolano da soli; gli altri giorni (santo patrono, chiusure)
// li aggiunge lo sviluppatore in elenchi/festivi, voci { giorno: 'MM-GG' ogni anno oppure 'AAAA-MM-GG', nome }.
const FESTIVI_NAZIONALI = { '01-01': 'Capodanno', '01-06': 'Epifania', '04-25': 'Festa della Liberazione', '05-01': 'Festa del Lavoro',
  '06-02': 'Festa della Repubblica', '08-15': 'Ferragosto', '11-01': 'Ognissanti', '12-08': 'Immacolata', '12-25': 'Natale', '12-26': 'Santo Stefano' };
// Domenica di Pasqua (calendario gregoriano, metodo di Gauss "anonimo"); restituisce 'MM-GG'
function pasqua(anno) {
  const a = anno % 19, b = Math.floor(anno / 100), c = anno % 100, d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25);
  const g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451);
  const mese = Math.floor((h + l - 7 * m + 114) / 31), giorno = ((h + l - 7 * m + 114) % 31) + 1;
  return `${String(mese).padStart(2, '0')}-${String(giorno).padStart(2, '0')}`;
}
// Perché un giorno ('AAAA-MM-GG') è da straordinario: 'Sabato', 'Domenica', il nome del festivo, oppure '' se è feriale
function giornoSpeciale(dataISO) {
  const m = String(dataISO || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  const anno = Number(m[1]), mg = `${m[2]}-${m[3]}`;
  const p = pasqua(anno), dp = new Date(Date.UTC(anno, Number(p.slice(0, 2)) - 1, Number(p.slice(3)) + 1));
  const pasquetta = `${String(dp.getUTCMonth() + 1).padStart(2, '0')}-${String(dp.getUTCDate()).padStart(2, '0')}`;
  const mio = (stato.festivi || []).find(f => f.giorno === dataISO || f.giorno === mg);
  if (mio) return mio.nome || 'Festivo';
  if (FESTIVI_NAZIONALI[mg]) return FESTIVI_NAZIONALI[mg];
  if (mg === p) return 'Pasqua';
  if (mg === pasquetta) return 'Lunedì dell\'Angelo';
  const dow = new Date(Date.UTC(anno, Number(m[2]) - 1, Number(m[3]))).getUTCDay();
  return dow === 6 ? 'Sabato' : dow === 0 ? 'Domenica' : '';
}

// Ore NOTTURNE (7.9, regola di Gianni): le ore di lavoro tra le 22:00 e le 06:00.
// - le prime 8 ore lavorate, in ordine di orario, sono ordinarie: Ord. D se cadono di giorno, Ord. N se di notte;
// - in un turno con anche solo un minuto di notte, tutto quello che va oltre le 8 ore è Straord. N;
// - un turno con ore notturne va TUTTO nel 2° turno (ore di giorno, di notte e viaggio): il 1° turno resta vuoto.
// es. 22:00-06:00 → Ord. N 8; 18:00-02:00 → Ord. D 4 + Ord. N 4; 22:00-08:00 → Ord. N 8 + Straord. N 2.
const NOTTE_DA = 22 * 60, NOTTE_A = 6 * 60;
const minuti = hhmm => { const h = orarioInOre(hhmm); return h === null ? null : Math.round(h * 60); };
const rigaVuota = rg => !rg.entrata && !rg.uscita;
// Minuti di una fascia (es. la pausa, da ps a pe) che cadono nel lavoro (da inizio, per lungo minuti), anche a cavallo
// della mezzanotte: restituisce la posizione di ognuno dall'inizio del lavoro
function dentroFascia(ps, pe, inizio, lungo) {
  const fuori = [], lungP = (pe - ps + 1440) % 1440;
  for (let i = 0; i < lungP; i++) { const off = ((ps + i) % 1440 - inizio + 1440) % 1440; if (off < lungo) fuori.push(off); }
  return fuori;
}
// Parte della pausa (da-a) che cade tra inizio e fine lavori; null se manca un orario
function fasciaInLavoro(pDa, pA, lDa, lA) {
  const [ps, pe, ld, la] = [pDa, pA, lDa, lA].map(minuti);
  if ([ps, pe, ld, la].includes(null)) return null;
  return dentroFascia(ps, pe, ld, (la - ld + 1440) % 1440);
}
// Divide le ore di una riga (entrata, uscita, pausa) in viaggio, ordinarie e straordinarie di giorno e di notte.
// inizio e fine lavori sono quelli della pagina 1; contano solo se cadono tra entrata e uscita della riga
// (così una riga scritta a mano, es. un 2° turno del pomeriggio, non prende un viaggio che non c'entra).
function dividiOre(riga, r, d, a) {
  const e = minuti(riga.entrata), u = minuti(riga.uscita);
  if (e === null || u === null) return null;
  const durata = (u - e + 1440) % 1440;
  if (!durata) return null;
  const dentro = x => x !== null && (x - e + 1440) % 1440 <= durata;
  const md = minuti(d), ma = minuti(a);
  let andata = dentro(md) ? (md - e + 1440) % 1440 : 0;
  let ritorno = dentro(ma) ? (u - ma + 1440) % 1440 : 0;
  if (andata + ritorno >= durata) andata = ritorno = 0;
  const inizio = e + andata, lavoro = durata - andata - ritorno;
  // pausa: si toglie dove cade davvero, solo la parte dentro il lavoro (es. 02:00-03:00 toglie un'ora di notte);
  // se il numero della riga è stato cambiato a mano e non si sa quando cade, si toglie dall'inizio del lavoro
  const pausa = Math.round(num(riga.pausa) * 60);
  let tolti = new Set();
  if (pausa) {
    const ps = minuti(r.mensaDalle), pe = minuti(r.mensaAlle);
    const dentro = ps !== null && pe !== null ? dentroFascia(ps, pe, inizio % 1440, lavoro) : [];
    tolti = new Set(dentro.length === pausa ? dentro : Array.from({ length: pausa }, (_, i) => i));
  }
  // sabato, domenica e festivi: tutto il lavoro è straordinario (di giorno Straord. D, di notte Straord. N)
  const festivo = !!giornoSpeciale(r.data);
  let orD = 0, orN = 0, stD = 0, stN = 0, oltre = 0, notte = false;
  for (let i = 0; i < lavoro; i++) {
    if (tolti.has(i)) continue;
    const ora = (inizio + i) % 1440;
    const diNotte = ora >= NOTTE_DA || ora < NOTTE_A;
    if (diNotte) notte = true;
    if (festivo) { if (diNotte) stN++; else stD++; }
    else if (orD + orN < 480) { if (diNotte) orN++; else orD++; } else oltre++;
  }
  // nei giorni normali lo straordinario oltre le 8 ore è Straord. N se nel turno c'è notte, altrimenti Straord. D
  if (notte) stN += oltre; else stD += oltre;
  return { orD: orD / 60, orN: orN / 60, stD: stD / 60, stN: stN / 60, notte, viaggio: (andata + ritorno) / 60 };
}
function proponiOreTurno(b, t, r) {
  const riga = b.righe[t];
  const ore = oreVuote();
  // inizio e fine lavori degli operai di questo blocco (un blocco senza operai del caposquadra guarda tutto il rapportino);
  // il viaggio si misura dall'entrata e dall'uscita della riga, così si ricalcola anche se l'ufficio le cambia
  const delBlocco = (r.operai || []).filter(o => b.operai.includes(o.nome));
  const gruppo = delBlocco.length ? { operai: delBlocco } : r;
  const x = dividiOre(riga, r, orarioComune(gruppo, 'dalle'), orarioComune(gruppo, 'alle'));
  // turno con ore notturne scritto nel 1° turno: passa tutto nel 2° turno (se è libero)
  if (x?.notte && t === 0 && rigaVuota(b.righe[1])) {
    b.righe[1] = { ...riga };
    b.righe[0] = { commessa: '', entrata: '', uscita: '', pausa: '' };
    b.ore.t1 = oreVuote();
    proponiOreTurno(b, 1, r);
    return;
  }
  if (x) {
    if (x.orD) ore.or = fmtOre(x.orD);
    if (x.orN) ore.on = fmtOre(x.orN);
    if (x.stD) ore.sd = fmtOre(x.stD);
    if (x.stN) ore.sn = fmtOre(x.stN);
    if (x.viaggio > 0 && viaggioDi(riga.commessa || r.commessa) === VIAGGIO_VERO) ore.v = fmtOre(x.viaggio);
  }
  b.ore[`t${t + 1}`] = ore;
}

function bloccoIniziale(r) {
  const tutti = (r.operai || []).map(o => o.nome);
  const comune = k => orarioComune(r, k);
  // della pausa conta solo la parte dentro l'orario di lavoro (es. lavori 07:30-12:30 con pausa 12:00-13:00 → mezz'ora;
  // la 12:00-13:00 rimasta scritta in un turno di notte → niente)
  let pausa = differenzaOre(r.mensaDalle, r.mensaAlle);
  const parte = fasciaInLavoro(r.mensaDalle, r.mensaAlle, comune('dalle'), comune('alle'));
  if (pausa && parte) pausa = parte.length / 60;
  // con la commessa su "Nessuno" il viaggio non conta: entrata e uscita sono gli orari in cantiere, così i totali tornano
  const conViaggio = viaggioDi(r.commessa) === VIAGGIO_VERO;
  const b = {
    righe: [
      // come sul cartaceo: entrata = partenza dal deposito, uscita = rientro in deposito (se mancano, gli orari in cantiere)
      { commessa: r.commessa || '', entrata: (conViaggio && comune('partenza')) || comune('dalle'), uscita: (conViaggio && comune('rientro')) || comune('alle'), pausa: pausa ? fmtOre(pausa) : '' },
      { commessa: '', entrata: '', uscita: '', pausa: '' }
    ],
    ore: { t1: oreVuote(), t2: oreVuote() },
    operai: tutti
  };
  proponiOreTurno(b, 0, r);
  return b;
}

// Operai con orari diversi: un blocco per ogni orario, così ognuno ha le ore giuste.
// Un orario vuoto non è un orario diverso: se nessuna colonna ha due valori in contrasto, il blocco resta uno solo.
const CAMPI_ORARI = ['partenza', 'dalle', 'alle', 'rientro'];
const chiaveOrari = o => CAMPI_ORARI.map(k => o?.[k] || '').join('|');
function blocchiIniziali(r) {
  const inContrasto = CAMPI_ORARI.some(k => new Set((r.operai || []).map(o => o[k]).filter(Boolean)).size > 1);
  if (!inContrasto) return [bloccoIniziale(r)];
  const gruppi = new Map();
  (r.operai || []).forEach(o => {
    const chiave = chiaveOrari(o);
    if (!gruppi.has(chiave)) gruppi.set(chiave, []);
    gruppi.get(chiave).push(o);
  });
  return [...gruppi.values()].map(operai => bloccoIniziale({ ...r, operai }));
}
// Il blocco in cui rimettere un operaio tolto: quello di chi ha il suo stesso orario
function bloccoDellOrario(blocchi, r, nome) {
  const orariDi = n => (r.operai || []).find(o => o.nome === n);
  const o = orariDi(nome);
  if (!o) return blocchi[0];
  return blocchi.find(b => b.operai.some(n => orariDi(n) && chiaveOrari(orariDi(n)) === chiaveOrari(o)))
    || blocchi.find(b => b.righe[0].entrata === (o.partenza || o.dalle) && b.righe[0].uscita === (o.rientro || o.alle))
    || blocchi[0];
}

function apriRapportino(r) {
  if (!r) return;
  // copia degli orari: l'ufficio li può correggere senza toccare il rapportino dell'elenco finché non salva
  // (anche gli orari degli operai aggiunti dall'ufficio, in orariAggiunti: nome → { partenza, dalle, alle, rientro })
  r = { ...r, operai: (r.operai || []).map(o => ({ ...o })),
    orariAggiunti: Object.fromEntries(Object.entries(r.orariAggiunti || {}).map(([n, o]) => [n, { ...o }])) };
  stato.aperto = {
    id: r.id, dati: r,
    orariSalvati: impronteOrari(r),
    blocchi: (r.blocchi?.length ? structuredClone(r.blocchi) : blocchiIniziali(r)),
    aggiunti: [...(r.operaiAggiunti || [])], // operai non segnati dal caposquadra, aggiunti dall'ufficio
    tolti: [...(r.operaiTolti || [])]        // operai segnati per sbaglio dal caposquadra, tolti dall'ufficio
  };
  // nota del blocco (promemoria dell'ufficio): una nota rimasta vuota torna ad essere il tasto "+ Aggiungi nota"
  stato.aperto.blocchi.forEach(b => { if (typeof b.nota === 'string' && !b.nota.trim()) delete b.nota; });
  disegnaFronte(r);
  disegnaBlocchi();
  aggiornaInfoScrittura();
  const conv = r.stato === 'convalidato';
  const mob = dispositivoMobile();
  $('btnConvalida').textContent = !conv
    ? (mob ? 'Convalida (poi su Excel dal PC)' : 'Convalida e scrivi su Excel')
    : (!r.fileExcel ? (mob ? 'Salva modifiche' : 'Scrivi su Excel') : 'Riscrivi su Excel');
  $('btnSalvaOre').hidden = conv;
  $('btnArchivia').hidden = !conv || mob;
  $('infoArchivioRapportino').innerHTML = !conv ? '' : r.archivioFile
    ? `✓ In archivio: <b>${esc(r.archivioPercorso || '')}/${esc(r.archivioFile)}</b>${r.archivioPdf ? ' · anche in PDF' : ''}`
    : '<b>Non ancora nell\'archivio.</b>';
  $('infoFileExcel').innerHTML = !conv ? '' : r.fileExcel
    ? `Convalidato da ${esc(r.convalidatoDaNome || '')} il ${esc(dataOraIT(r.convalidatoIl))}.
       ${percorsoHTML(r.cartellaExcel, r.fileExcel, r.giornoExcel || Number(String(r.data).slice(8, 10)),
         (r.righeExcel || []).map(x => { const [nome, turno, riga] = x.split('|'); return { nome, turno: Number(turno), riga: Number(riga) }; }))}`
    : `Convalidato da ${esc(r.convalidatoDaNome || '')} il ${esc(dataOraIT(r.convalidatoIl))}. <b>In attesa di essere scritto su Excel dal PC dell'ufficio.</b>`;
  mostraVista('dettaglio');
}
$('btnTornaElenco').onclick = () => mostraVista(stato.aperto?.dati?.stato === 'convalidato' ? 'convalidati' : 'arrivati');

// Tabella operai della pagina 1 vista dal responsabile.
// "Solo i presenti": chi ha la X più chi è stato aggiunto dall'ufficio.
// "Tutti": l'elenco completo del file Excel come sul modulo cartaceo; chi non ha la X ha la casella vuota e "aggiungi".
let mostraTuttiOperai = ls.get('rapp_mostra_tutti') === true;

function tabellaOperaiFronte(r) {
  const { tolti, aggiunti } = stato.aperto;
  const segnati = r.operai || [];
  const rigaSegnato = (o, num) => {
    const tolto = tolti.includes(o.nome);
    // un clic sugli orari apre la finestra per correggerli
    const clic = tolto ? '' : ` data-orari-operaio="${esc(o.nome)}" title="Clicca per correggere gli orari"`;
    return `<div class="operaio presente ${tolto ? 'tolto' : ''}">
      <div class="o-nome"><span class="o-num">${num}.</span><span class="o-testo">${esc(o.nome)}</span>
        ${tolto ? '<span class="nota-corr">tolto dall\'ufficio</span>' : ''}
        <button type="button" class="corr" data-${tolto ? 'rimetti' : 'togli-p1'}="${esc(o.nome)}">${tolto ? 'rimetti' : 'togli'}</button></div>
      <div class="o-p casella-p"></div>
      <div class="o-ora o-partenza ${tolto ? '' : 'cliccabile'}"${clic}><span class="o-et">Partenza deposito</span><b>${esc(o.partenza) || '…'}</b></div>
      <div class="o-ora o-cantiere ${tolto ? '' : 'cliccabile'}"${clic}><span class="o-et">Dalle</span><b>${esc(o.dalle) || '…'}</b><span class="o-et">Alle</span><b>${esc(o.alle) || '…'}</b></div>
      <div class="o-ora o-rientro ${tolto ? '' : 'cliccabile'}"${clic}><span class="o-et">Rientro deposito</span><b>${esc(o.rientro) || '…'}</b></div>
    </div>`;
  };
  // operaio aggiunto dall'ufficio: i suoi orari si scrivono con un clic, come quelli degli altri
  const rigaAggiunto = (n, num) => {
    const o = stato.aperto.dati.orariAggiunti?.[n] || {};
    const clic = ` data-orari-operaio="${esc(n)}" title="Clicca per scrivere gli orari"`;
    return `<div class="operaio presente aggiunto">
      <div class="o-nome"><span class="o-num">${num}.</span><span class="o-testo">${esc(n)}</span>
        <span class="nota-corr">aggiunto dall'ufficio</span>
        <button type="button" class="corr" data-togli-operaio="${esc(n)}">togli</button></div>
      <div class="o-p casella-p"></div>
      <div class="o-ora o-partenza cliccabile"${clic}><span class="o-et">Partenza deposito</span><b>${esc(o.partenza) || '…'}</b></div>
      <div class="o-ora o-cantiere cliccabile"${clic}><span class="o-et">Dalle</span><b>${esc(o.dalle) || '…'}</b><span class="o-et">Alle</span><b>${esc(o.alle) || '…'}</b></div>
      <div class="o-ora o-rientro cliccabile"${clic}><span class="o-et">Rientro deposito</span><b>${esc(o.rientro) || '…'}</b></div>
    </div>`;
  };
  const rigaVuota = (n, num) => `<div class="operaio assente">
      <div class="o-nome"><span class="o-num">${num}.</span><span class="o-testo">${esc(n)}</span>
        <button type="button" class="corr" data-aggiungi-riga="${esc(n)}">aggiungi</button></div>
      <div class="o-p casella-p"></div>
      <div class="o-ora o-partenza"><b>…</b></div><div class="o-ora o-cantiere"><span class="tenue">Dalle … Alle …</span></div><div class="o-ora o-rientro"><b>…</b></div>
    </div>`;

  let righe;
  if (mostraTuttiOperai && stato.elenchi.operai.length) {
    // ordine del file Excel; in fondo eventuali nomi del rapportino che non sono più nell'elenco
    const nomi = [...stato.elenchi.operai, ...segnati.map(o => o.nome).filter(n => !stato.elenchi.operai.includes(n))];
    righe = nomi.map((n, i) => {
      const o = segnati.find(x => x.nome === n);
      return o ? rigaSegnato(o, i + 1) : aggiunti.includes(n) ? rigaAggiunto(n, i + 1) : rigaVuota(n, i + 1);
    }).join('');
  } else {
    righe = segnati.map((o, i) => rigaSegnato(o, i + 1)).join('') +
      aggiunti.map((n, i) => rigaAggiunto(n, segnati.length + i + 1)).join('');
  }

  const presenti = tuttiGliOperai();
  const liberi = stato.elenchi.operai.filter(n => !presenti.includes(n) && !segnati.some(o => o.nome === n));
  return `<div class="vista-operai">
      <button type="button" class="btn piccolo" data-mostra-tutti>${mostraTuttiOperai
        ? 'Mostra solo i presenti'
        : `Mostra tutti gli operai (${stato.elenchi.operai.length})`}</button>
      <span class="tenue">${presenti.length} presenti</span>
    </div>
    <div class="tab-operai sola-lettura">
      <div class="operaio testa">
        <div class="o-nome">COGNOME E NOME</div><div class="o-p">P</div>
        <div class="o-ora o-partenza">${esc(titoloColonna(intestazioneDi(r), 'colPartenza'))}</div>
        <div class="o-ora o-cantiere">${esc(titoloColonna(intestazioneDi(r), 'colCantiere'))}</div>
        <div class="o-ora o-rientro">${esc(titoloColonna(intestazioneDi(r), 'colRientro'))}</div>
      </div>
      ${righe}
    </div>
    ${!mostraTuttiOperai && liberi.length ? `<div class="correggi-operai">
      <select data-aggiungi-p1 aria-label="Aggiungi operaio dimenticato dal caposquadra">
        <option value="">+ Aggiungi operaio dimenticato dal caposquadra</option>
        ${liberi.map(n => `<option>${esc(n)}</option>`).join('')}
      </select></div>` : ''}`;
}

// Pagina 1 in sola lettura, con la stessa grafica del modulo
function disegnaFronte(r) {
  const val = v => esc(v) || '&nbsp;';
  const testo = v => `<div class="r-valore testo">${val(v)}</div>`;
  $('dettaglioFronte').innerHTML = `
    ${testataModulo(1, intestazioneDi(r))}
    <div class="riquadro">
      <div class="r-riga">
        <div class="r-cella largo"><span class="r-et">COMMESSA:</span><div class="r-valore cliccabile" data-correggi-commessa title="Clicca per correggere la commessa">${val(r.commessa)}</div></div>
        <div class="r-cella"><span class="r-et">DATA:</span><div class="r-valore">${val(dataIT(r.data))}</div></div>
      </div>
      <div class="r-riga"><div class="r-cella"><span class="r-et grande">LOCALIZZAZIONE DEL SITO:</span><div class="r-valore">${val(r.localita)}</div></div></div>
      <div class="r-riga">
        <div class="r-cella largo"><span class="r-et">Caposquadra:</span><div class="r-valore">${val(r.caposquadraNome)}</div></div>
        <div class="r-cella"><span class="r-et">Responsabile di Commessa:</span><div class="r-valore">${val(r.responsabileCommessa)}</div></div>
      </div>
    </div>
    ${tabellaOperaiFronte(r)}
    <div class="riquadro">
      <div class="r-riga">
        <div class="r-cella largo"><span class="r-et">AUTOMEZZI UTILIZZATI:</span>${testo(Array.isArray(r.automezzi)
          // i rapportini inviati prima della versione 6.6 non hanno l'autista
          ? r.automezzi.map(m => { const a = (r.autistiMezzi || []).find(x => x.mezzo === m)?.autista; return a ? `${m} – Autista: ${a}` : m; }).join('\n')
          : r.automezzi)}</div>
        <div class="r-cella"><span class="r-et normale">ORARIO DI PAUSA MENSA:</span>
          <div class="dalle-alle cliccabile" data-orari-mensa title="Clicca per correggere la pausa"><span>Dalle</span><b>${esc(r.mensaDalle) || '…'}</b><span>Alle</span><b>${esc(r.mensaAlle) || '…'}</b></div></div>
      </div>
    </div>
    <div class="riquadro">
      <div class="r-riga">
        <div class="r-cella largo"><span class="r-et fascia">LAVORAZIONI ESEGUITE:</span>${testo(r.lavorazioni)}</div>
        <div class="r-cella"><span class="r-et fascia">ALTRE NOTIZIE</span>${testo(r.altreNotizie)}</div>
      </div>
      <div class="r-riga"><div class="r-cella"><span class="r-et fascia sinistra">CONTROLLI EFFETTUATI:</span>${testo(r.controlli)}</div></div>
    </div>
    <div class="riquadro">
      <div class="r-riga">
        <div class="r-cella largo"><span class="r-et">Firma Caposquadra:</span><span class="firma">${esc(r.caposquadraNome)} · inviato il ${esc(dataOraIT(r.inviatoIl))}</span>${r.compilatoDaUfficio
          ? `<span class="tenue">compilato dall'ufficio (${esc(r.compilatoDaNome || '')})</span>` : ''}</div>
        <div class="r-cella"><span class="r-et">Firma RC:</span><span class="firma">${r.convalidatoDaNome ? `${esc(r.convalidatoDaNome)} · ${esc(dataOraIT(r.convalidatoIl))}` : '<span class="tenue">alla convalida</span>'}</span></div>
      </div>
      ${correzioniOperai() ? `<div class="r-riga"><div class="r-cella"><span class="r-et">Correzioni operai:</span>
        <span class="firma">${r.correttoDaNome && !correzioniDaSalvare() ? `${esc(r.correttoDaNome)} · ${esc(dataOraIT(r.correttoIl))}` : `${esc(stato.utente.nome)} <span class="tenue">(da salvare)</span>`}</span>
        <span class="tenue">${correzioniOperai()}</span></div></div>` : ''}
    </div>`;
}

// Correzioni dell'ufficio agli operai segnati dal caposquadra (testo breve per la riga delle firme)
function correzioniOperai() {
  const { tolti, aggiunti } = stato.aperto;
  return [tolti.length ? `tolti: ${tolti.join(', ')}` : '', aggiunti.length ? `aggiunti: ${aggiunti.join(', ')}` : ''].filter(Boolean).join(' · ');
}
// Le correzioni a schermo sono diverse da quelle salvate nel rapportino?
function correzioniDaSalvare() {
  const r = stato.aperto.dati, uguali = (a, b) => JSON.stringify([...a].sort()) === JSON.stringify([...(b || [])].sort());
  return !uguali(stato.aperto.tolti, r.operaiTolti) || !uguali(stato.aperto.aggiunti, r.operaiAggiunti);
}
// Campi da salvare nel rapportino insieme alle ore
function campiCorrezioni() {
  const c = { operaiAggiunti: stato.aperto.aggiunti, operaiTolti: stato.aperto.tolti };
  if (correzioniDaSalvare()) { c.correttoDaNome = stato.utente.nome; c.correttoDaUid = stato.utente.uid; c.correttoIl = serverTimestamp(); }
  return c;
}
// ---- Orari della pagina 1 corretti dall'ufficio: sostituiscono quelli del caposquadra (non resta traccia di quelli vecchi)
function impronteOrari(r) {
  // (9.5) anche la commessa: corretta dall'ufficio si salva insieme agli orari, negli stessi momenti
  return JSON.stringify({ commessa: r.commessa || '', operai: (r.operai || []).map(o => [o.nome, ...CAMPI_ORARI.map(k => o[k] || '')]), mensa: [r.mensaDalle || '', r.mensaAlle || ''],
    aggiunti: Object.entries(r.orariAggiunti || {}).sort(([a], [b]) => a.localeCompare(b)).map(([n, o]) => [n, ...CAMPI_ORARI.map(k => o[k] || '')]) });
}
const orariDaSalvare = () => impronteOrari(stato.aperto.dati) !== stato.aperto.orariSalvati;
// Campi da salvare nel rapportino quando gli orari sono cambiati (degli aggiunti solo quelli ancora nel rapportino)
function campiOrari() {
  const r = stato.aperto.dati;
  const orariAggiunti = Object.fromEntries(Object.entries(r.orariAggiunti || {}).filter(([n]) => stato.aperto.aggiunti.includes(n)));
  return orariDaSalvare() ? { commessa: r.commessa, operai: r.operai, orariAggiunti, mensaDalle: r.mensaDalle || '', mensaAlle: r.mensaAlle || '' } : {};
}

// ---- Commessa della pagina 1 corretta dall'ufficio (9.5, scelta di Gianni: solo la commessa, senza traccia).
// Caso reale: il caposquadra sbaglia la commessa. La nuova prende il posto della vecchia in alto e in tutte le righe
// della pagina 2 che avevano la vecchia (le righe con un'altra commessa, es. un altro cantiere, non si toccano).
async function correggiCommessa() {
  const r = stato.aperto.dati;
  const vecchia = r.commessa || '';
  const voci = [...stato.elenchi.commesse];
  if (vecchia && !voci.includes(vecchia)) voci.unshift(vecchia);
  const ok = await conferma('Correggi la commessa', `
    <p>Commessa scritta dal caposquadra: <b>${esc(vecchia) || '—'}</b></p>
    <label class="campo"><span>Commessa giusta</span><select id="commessaNuova">
      ${voci.map(c => `<option ${c === vecchia ? 'selected' : ''}>${esc(c)}</option>`).join('')}
    </select></label>
    <p class="aiuto">Cambia anche nelle righe della pagina 2 che hanno la commessa vecchia. Poi salva, convalida o "Riscrivi su Excel".</p>`, 'Cambia commessa');
  if (!ok) return;
  const nuova = $('commessaNuova').value;
  if (!nuova || nuova === vecchia) return;
  r.commessa = nuova;
  stato.aperto.blocchi.forEach(b => b.righe.forEach(rg => { if (rg.commessa === vecchia) rg.commessa = nuova; }));
  ridisegnaRapportino();
  aggiornaRiepilogo();
  avviso(r.stato === 'convalidato'
    ? `Commessa cambiata in ${nuova}: premi "Riscrivi su Excel" per salvarla (e scriverla in Excel)`
    : `Commessa cambiata in ${nuova}: premi "Salva senza convalidare" o convalida per salvarla`, 'ok');
}
// Operai presenti con i loro orari: quelli del caposquadra (non tolti) e quelli aggiunti dall'ufficio
function operaiConOrari() {
  const { dati, tolti, aggiunti } = stato.aperto;
  const segnati = (dati.operai || []).filter(o => !tolti.includes(o.nome));
  return [...segnati, ...aggiunti.filter(n => !segnati.some(o => o.nome === n)).map(n => ({ nome: n, ...(dati.orariAggiunti?.[n] || {}) }))];
}
function campoOrario(et, k, v) {
  return `<label class="campo"><span>${esc(et)}</span><input type="time" data-orario-nuovo="${k}" value="${esc(v || '')}"></label>`;
}
async function correggiOrariOperaio(nome) {
  const r = stato.aperto.dati;
  const segnato = r.operai.find(x => x.nome === nome);
  if (!segnato && !stato.aperto.aggiunti.includes(nome)) return;
  r.orariAggiunti ||= {};
  // operaio aggiunto senza orari: la finestra propone gli orari comuni della squadra, così basta confermare
  const comuni = Object.fromEntries(CAMPI_ORARI.map(k => [k, orarioComune({ operai: r.operai.filter(x => !stato.aperto.tolti.includes(x.nome)) }, k)]));
  const o = segnato || (CAMPI_ORARI.some(k => r.orariAggiunti[nome]?.[k]) ? r.orariAggiunti[nome] : comuni);
  const presenti = operaiConOrari();
  const altri = presenti.length - 1;
  const ok = await conferma(`Orari di ${nome}`, `
    <div class="griglia-orari">
      ${campoOrario('Orario arrivo in deposito', 'partenza', o.partenza)}
      ${campoOrario('Orario inizio lavori', 'dalle', o.dalle)}
      ${campoOrario('Orario fine lavori', 'alle', o.alle)}
      ${campoOrario('Orario rientro in deposito', 'rientro', o.rientro)}
    </div>
    ${altri ? `<label class="spunta-orari"><input type="checkbox" id="orariPerTutti"> Stessi orari per tutti i presenti (${altri + 1})</label>` : ''}
    <p class="aiuto">${segnato ? 'Gli orari nuovi prendono il posto di quelli scritti dal caposquadra.' : 'Operaio aggiunto dall\'ufficio: scrivi i suoi orari (sono proposti quelli della squadra).'}</p>`, 'Cambia orari');
  if (!ok) return;
  const nuovi = Object.fromEntries([...$('finestraCorpo').querySelectorAll('[data-orario-nuovo]')].map(i => [i.dataset.orarioNuovo, i.value]));
  const perTutti = $('orariPerTutti')?.checked;
  (perTutti ? presenti.map(x => x.nome) : [nome]).forEach(n => {
    const s = r.operai.find(x => x.nome === n);
    if (s) Object.assign(s, nuovi);
    else r.orariAggiunti[n] = { ...(r.orariAggiunti[n] || {}), ...nuovi };
  });
  await dopoCambioOrari();
}
async function correggiPausaMensa() {
  const r = stato.aperto.dati;
  const ok = await conferma('Orario di pausa mensa', `
    <div class="griglia-orari">${campoOrario('Dalle', 'mensaDalle', r.mensaDalle)}${campoOrario('Alle', 'mensaAlle', r.mensaAlle)}</div>
    <p class="aiuto">Lascia vuoti i due orari se non c'è stata pausa.</p>`, 'Cambia pausa');
  if (!ok) return;
  $('finestraCorpo').querySelectorAll('[data-orario-nuovo]').forEach(i => { r[i.dataset.orarioNuovo] = i.value; });
  await dopoCambioOrari();
}
// Dopo una correzione: la pagina 2 si può ricalcolare con gli orari nuovi (le ore scritte a mano andrebbero perse)
async function dopoCambioOrari() {
  ridisegnaRapportino();
  if (!orariDaSalvare()) return;
  const ricalcola = await finestra('Ricalcolare le ore?', `
    <p>Vuoi ricalcolare le ore della pagina 2 con gli orari nuovi?</p>
    <p class="aiuto">Le ore e i riquadri della pagina 2 vengono rifatti da capo: le modifiche scritte a mano lì si perdono.</p>`,
    [{ testo: 'No, lascia le ore', valore: false }, { testo: 'Sì, ricalcola', valore: true, primario: true }]);
  if (ricalcola) {
    // riquadri per orario con tutti i presenti che hanno orari (anche gli aggiunti dall'ufficio);
    // chi non ha nessun orario va nel primo riquadro
    const presenti = operaiConOrari();
    const conOrari = presenti.filter(o => CAMPI_ORARI.some(k => o[k]));
    const blocchi = blocchiIniziali({ ...stato.aperto.dati, operai: conOrari });
    presenti.forEach(o => { if (!blocchi.some(b => b.operai.includes(o.nome))) blocchi[0].operai.push(o.nome); });
    // le note dei riquadri vecchi non si perdono: vanno tutte nel primo riquadro
    const note = stato.aperto.blocchi.map(b => (b.nota || '').trim()).filter(Boolean);
    if (note.length) blocchi[0].nota = note.join('\n\n');
    stato.aperto.blocchi = blocchi;
    ridisegnaRapportino();
    aggiornaRiepilogo();
  }
  avviso(stato.aperto.dati.stato === 'convalidato' ? 'Orari cambiati: premi "Riscrivi su Excel" per salvarli' : 'Orari cambiati: premi "Salva senza convalidare" o convalida per salvarli', 'ok');
}

function ridisegnaRapportino() {
  disegnaFronte(stato.aperto.dati);
  disegnaBlocchi();
}

// Pagina 1: togli / rimetti un operaio segnato dal caposquadra, aggiungi un operaio dimenticato
$('dettaglioFronte').addEventListener('click', e => {
  const { tolti, aggiunti, blocchi } = stato.aperto;
  const d = e.target.dataset;
  if (d.mostraTutti !== undefined) {
    // un clic: tutti gli operai dell'elenco <-> solo i presenti (la scelta resta per i prossimi rapportini)
    mostraTuttiOperai = !mostraTuttiOperai;
    ls.set('rapp_mostra_tutti', mostraTuttiOperai);
    disegnaFronte(stato.aperto.dati);
    return;
  }
  // clic direttamente sugli orari (anche sul numero in grassetto)
  const suOrari = e.target.closest('[data-orari-operaio]');
  if (suOrari) { correggiOrariOperaio(suOrari.dataset.orariOperaio); return; }
  if (e.target.closest('[data-orari-mensa]')) { correggiPausaMensa(); return; }
  if (e.target.closest('[data-correggi-commessa]')) { correggiCommessa(); return; }
  if (d.aggiungiRiga !== undefined) {
    // operaio senza X trovato nell'elenco completo: aggiunto dall'ufficio e messo nel primo blocco ore
    if (!aggiunti.includes(d.aggiungiRiga)) aggiunti.push(d.aggiungiRiga);
    if (blocchi[0] && !blocchi[0].operai.includes(d.aggiungiRiga)) blocchi[0].operai.push(d.aggiungiRiga);
  } else if (d.togliP1 !== undefined) {
    if (!tolti.includes(d.togliP1)) tolti.push(d.togliP1);
    blocchi.forEach(b => { b.operai = b.operai.filter(n => n !== d.togliP1); });
  } else if (d.rimetti !== undefined) {
    stato.aperto.tolti = tolti.filter(n => n !== d.rimetti);
    const casa = bloccoDellOrario(blocchi, stato.aperto.dati, d.rimetti);
    if (casa && !casa.operai.includes(d.rimetti)) casa.operai.push(d.rimetti);
  } else if (d.togliOperaio !== undefined) {
    stato.aperto.aggiunti = aggiunti.filter(n => n !== d.togliOperaio);
    blocchi.forEach(b => { b.operai = b.operai.filter(n => n !== d.togliOperaio); });
  } else return;
  ridisegnaRapportino();
});
$('dettaglioFronte').addEventListener('change', e => {
  if (e.target.dataset.aggiungiP1 === undefined || !e.target.value) return;
  const n = e.target.value;
  if (!stato.aperto.aggiunti.includes(n)) stato.aperto.aggiunti.push(n);
  const b0 = stato.aperto.blocchi[0];
  if (b0 && !b0.operai.includes(n)) b0.operai.push(n);
  ridisegnaRapportino();
});

function opzioniCommessa(scelta) {
  const voci = [...stato.elenchi.commesse];
  if (scelta && !voci.includes(scelta)) voci.unshift(scelta);
  return '<option value=""></option>' + voci.map(c => `<option ${c === scelta ? 'selected' : ''}>${esc(c)}</option>`).join('');
}

// Operai del rapportino: quelli segnati dal caposquadra più quelli aggiunti dall'ufficio
function tuttiGliOperai() {
  const segnati = (stato.aperto.dati.operai || []).map(o => o.nome).filter(n => !stato.aperto.tolti.includes(n));
  return [...segnati, ...stato.aperto.aggiunti.filter(n => !segnati.includes(n))];
}

function disegnaBlocchi() {
  const { blocchi, aggiunti } = stato.aperto;
  const presenti = tuttiGliOperai();
  // per il menu "+ Aggiungi operaio": chi è nell'elenco del file Excel ma non ancora nel rapportino
  // (chi è stato segnato dal caposquadra e poi tolto non compare: si rimette con "rimetti" nella pagina 1)
  const segnatiCapo = (stato.aperto.dati.operai || []).map(o => o.nome);
  const liberi = stato.elenchi.operai.filter(n => !presenti.includes(n) && !segnatiCapo.includes(n));
  $('blocchi').innerHTML = blocchi.map((b, i) => `
    <div class="blocco" data-b="${i}">
      <div class="blocco-testa">
        <span>TURNO DI LAVORO ${blocchi.length > 1 ? i + 1 : ''}</span>
        <button class="btn piccolo" data-azione="proponi" title="Ricalcola Ord. D, Straord. D e Viaggio da entrata, uscita e pausa">Proponi ore</button>
        <button class="btn piccolo" data-azione="soloviaggio" title="Giornata di solo viaggio: tutte le ore da entrata a uscita, meno la pausa, vanno in Viaggio">Solo viaggio</button>
        ${blocchi.length > 1 ? `<button class="btn piccolo pericolo" data-azione="togli">Togli blocco</button>` : ''}
      </div>
      <div class="blocco-corpo">
        <div class="tabella-scorri"><table class="tab">
          <thead><tr><th></th><th>Commessa</th><th>Entrata</th><th>Uscita</th><th>Sub-ore</th><th>A detrarre pausa</th><th>Parziali</th><th>Totale</th></tr></thead>
          <tbody>${b.righe.map((r, t) => `<tr>
            <th>${t + 1}° turno</th>
            <td><select data-riga="${t}" data-k="commessa">${opzioniCommessa(r.commessa)}</select></td>
            <td><input type="time" data-riga="${t}" data-k="entrata" value="${esc(r.entrata)}"></td>
            <td><input type="time" data-riga="${t}" data-k="uscita" value="${esc(r.uscita)}"></td>
            <td class="calc" data-calc="sub${t}"></td>
            <td><input class="ore" inputmode="decimal" data-riga="${t}" data-k="pausa" value="${esc(r.pausa)}"></td>
            <td class="calc" data-calc="parz${t}"></td>
            ${t === 0 ? `<td class="calc totale-turni" rowspan="${b.righe.length}" data-calc="totTurni"></td>` : ''}
          </tr>`).join('')}
          </tbody>
        </table></div>
        <div class="blocco-sotto">
          <div class="box-operai">
            <div class="box-operai-titolo">OPERAI DI QUESTO BLOCCO</div>
            <div class="aiuto">Spunta:
              <button class="link" data-azione="tutti">tutti</button> ·
              <button class="link" data-azione="nessuno">nessuno</button></div>
            <div class="blocco-operai">${presenti.map(n => {
              const extra = aggiunti.includes(n);
              return `<label class="chip ${b.operai.includes(n) ? 'si' : ''} ${extra ? 'aggiunto' : ''}" ${extra ? 'title="Aggiunto dall\'ufficio"' : ''}>
                <input type="checkbox" data-operaio="${esc(n)}" ${b.operai.includes(n) ? 'checked' : ''}>${esc(n)}${extra
                  ? ` <button type="button" class="togli-mezzo" data-togli-operaio="${esc(n)}" aria-label="Togli ${esc(n)} dal rapportino">✕</button>` : ''}</label>`;
            }).join('')}</div>
            ${liberi.length ? `<select data-aggiungi-operaio aria-label="Aggiungi operaio">
              <option value="">+ Aggiungi operaio</option>
              ${liberi.map(n => `<option>${esc(n)}</option>`).join('')}
            </select>` : ''}
            ${aggiunti.length ? '<div class="aiuto">Con il bordo tratteggiato: aggiunti dall\'ufficio.</div>' : ''}
            ${typeof b.nota === 'string'
              ? `<label class="nota-blocco"><span class="box-operai-titolo">NOTA</span>
                  <textarea data-nota rows="3" maxlength="2000" placeholder="Promemoria per l'ufficio (non va su Excel)">${esc(b.nota)}</textarea></label>`
              : `<button type="button" class="btn piccolo aggiungi-nota" data-azione="nota">+ Aggiungi nota</button>`}
          </div>
          <div class="tabella-scorri tab-ore"><table class="tab">
            <thead><tr><th></th><th>1° turno</th><th>2° turno</th></tr></thead>
            <tbody>${vociVisibili().map(([k, et]) => `<tr><th>${et}</th>
              <td><input class="ore" inputmode="decimal" data-t="t1" data-k="${k}" value="${esc(b.ore.t1[k])}"></td>
              <td><input class="ore" inputmode="decimal" data-t="t2" data-k="${k}" value="${esc(b.ore.t2[k])}"></td></tr>`).join('')}
              <tr><th>Totale ore</th><td class="calc" data-calc="ore1"></td><td class="calc" data-calc="ore2"></td></tr>
            </tbody>
          </table></div>
        </div>
      </div>
    </div>`).join('');
  blocchi.forEach((_, i) => calcolaBlocco(i));
  aggiornaRiepilogo();
}

function calcolaBlocco(i) {
  const b = stato.aperto.blocchi[i];
  const box = document.querySelector(`.blocco[data-b="${i}"]`);
  if (!box) return;
  const set = (k, v) => { box.querySelector(`[data-calc="${k}"]`).textContent = v ? fmtOre(v) : ''; };
  let tot = 0;
  b.righe.forEach((r, t) => {
    const sub = differenzaOre(r.entrata, r.uscita);
    const parz = sub ? Math.max(0, sub - num(r.pausa)) : 0;
    set(`sub${t}`, sub); set(`parz${t}`, parz);
    tot += parz;
  });
  set('totTurni', tot);
  ['t1', 't2'].forEach((t, x) => set(`ore${x + 1}`, vociVisibili().reduce((s, [k]) => s + num(b.ore[t][k]), 0)));
}

$('blocchi').addEventListener('input', e => {
  const box = e.target.closest('.blocco');
  if (!box) return;
  const i = parseInt(box.dataset.b);
  const b = stato.aperto.blocchi[i];
  const el = e.target;
  if (el.dataset.riga !== undefined) b.righe[parseInt(el.dataset.riga)][el.dataset.k] = el.value;
  else if (el.dataset.t) b.ore[el.dataset.t][el.dataset.k] = el.value;
  else if (el.dataset.nota !== undefined) { b.nota = el.value; return; }
  else if (el.dataset.operaio !== undefined) {
    const n = el.dataset.operaio;
    b.operai = el.checked ? [...new Set([...b.operai, n])] : b.operai.filter(x => x !== n);
    el.parentElement.classList.toggle('si', el.checked);
  }
  calcolaBlocco(i);
  aggiornaRiepilogo();
});
$('blocchi').addEventListener('change', e => {
  // operaio non segnato dal caposquadra: entra nel rapportino e in questo blocco
  if (e.target.dataset.aggiungiOperaio !== undefined) {
    const n = e.target.value;
    if (!n) return;
    const b = stato.aperto.blocchi[parseInt(e.target.closest('.blocco').dataset.b)];
    if (!stato.aperto.aggiunti.includes(n)) stato.aperto.aggiunti.push(n);
    if (!b.operai.includes(n)) b.operai.push(n);
    ridisegnaRapportino();
    return;
  }
  if (e.target.tagName === 'SELECT') e.target.dispatchEvent(new Event('input', { bubbles: true }));
});
$('blocchi').addEventListener('click', e => {
  const togli = e.target.dataset.togliOperaio;
  if (togli !== undefined) {
    // toglie dal rapportino un operaio aggiunto dall'ufficio (da tutti i blocchi)
    e.preventDefault();
    stato.aperto.aggiunti = stato.aperto.aggiunti.filter(n => n !== togli);
    stato.aperto.blocchi.forEach(b => { b.operai = b.operai.filter(n => n !== togli); });
    ridisegnaRapportino();
    return;
  }
  const az = e.target.dataset.azione;
  if (!az) return;
  const i = parseInt(e.target.closest('.blocco').dataset.b);
  const bl = stato.aperto.blocchi;
  if (az === 'togli') bl.splice(i, 1);
  if (az === 'tutti') bl[i].operai = tuttiGliOperai();
  if (az === 'nessuno') bl[i].operai = [];
  if (az === 'nota') {
    // apre la casella della nota del blocco e ci mette subito il cursore
    bl[i].nota = '';
    disegnaBlocchi();
    document.querySelector(`.blocco[data-b="${i}"] textarea[data-nota]`)?.focus();
    return;
  }
  if (az === 'soloviaggio') {
    // giornata di solo viaggio (es. trasferta a Milano): uscita - entrata - pausa, tutto in Viaggio; la pausa si toglie solo se c'è
    const ore = bl[i].righe.map(r => { const sub = differenzaOre(r.entrata, r.uscita); return sub ? Math.max(0, sub - num(r.pausa)) : 0; });
    if (!ore.some(v => v > 0)) { avviso('Per il solo viaggio servono entrata e uscita nel riquadro', 'errore'); return; }
    ore.forEach((v, t) => { bl[i].ore[`t${t + 1}`] = { ...oreVuote(), ...(v > 0 ? { v: fmtOre(v) } : {}) }; });
    avviso('Ore di solo viaggio: controllale prima di convalidare', 'ok');
  }
  if (az === 'proponi') {
    // ricalcola le ore dei due turni da entrata, uscita e pausa (sovrascrive quelle scritte)
    [0, 1].forEach(t => proponiOreTurno(bl[i], t, { ...stato.aperto.dati, operai: operaiConOrari() }));
    avviso('Ore proposte: controllale prima di convalidare', 'ok');
  }
  disegnaBlocchi();
  aggiornaRiepilogo();
});
$('btnAggiungiBlocco').onclick = () => {
  const r = stato.aperto.dati;
  stato.aperto.blocchi.push({
    righe: [{ commessa: r.commessa || '', entrata: '', uscita: '', pausa: '' }, { commessa: '', entrata: '', uscita: '', pausa: '' }],
    ore: { t1: oreVuote(), t2: oreVuote() },
    operai: []
  });
  disegnaBlocchi();
};

// Dai blocchi alle righe da scrivere in Excel (una per operaio e turno) + controlli
function calcolaRecordDi(dati, blocchi, listaOperai) {
  const records = [], errori = [], avvisi = [];
  const visti = new Map();
  (blocchi || []).forEach((b, i) => {
    const nomeB = blocchi.length > 1 ? `Blocco ${i + 1}` : 'Il blocco';
    let qualcosa = false;
    ['t1', 't2'].forEach((t, x) => {
      const ore = Object.fromEntries(VOCI_ORE_EXCEL.map(([k]) => [k, num(b.ore[t][k])]));
      const somma = Object.values(ore).reduce((s, v) => s + v, 0);
      // un'assenza (8.7) si scrive anche senza ore (es. ASSENTE: solo la voce in colonna C), ma solo nel 1° turno
      if (somma <= 0 && !(dati.assenza && x === 0)) return;
      qualcosa = true;
      if (Object.values(ore).some(v => v < 0 || v > 24)) errori.push(`${nomeB}, ${x + 1}° turno: ore non valide`);
      const commessa = b.righe[x].commessa || (x === 1 ? b.righe[0].commessa : '') || dati.commessa;
      if (stato.elenchi.commesse.length && !stato.elenchi.commesse.includes(commessa)) {
        avvisi.push(`${nomeB}, ${x + 1}° turno: la commessa "${commessa}" non è nell'elenco del file Excel`);
      }
      b.operai.forEach(nome => {
        const chiave = `${nome}|${x + 1}`;
        if (visti.has(chiave)) errori.push(`${nome}: ${x + 1}° turno presente in due blocchi`);
        visti.set(chiave, true);
        records.push({ workerName: nome, turno: x + 1, cantiere: commessa, commessa, ...ore });
      });
    });
    if (qualcosa && b.operai.length === 0) errori.push(`${nomeB}: spunta gli operai a cui vale, oppure togli il blocco`);
    if (!qualcosa && b.operai.length > 0) errori.push(`${nomeB}: scrivi le ore nel riquadro 1°/2° turno`);
  });
  const conOre = new Set(records.map(r => r.workerName));
  const senza = (listaOperai || []).filter(n => !conOre.has(n));
  if (senza.length) avvisi.push(`Senza ore: ${senza.join(', ')}`);
  if (records.length === 0 && errori.length === 0) errori.push('Nessuna ora da scrivere');
  return { records, errori, avvisi };
}
function calcolaRecord() {
  const { dati, blocchi } = stato.aperto;
  return calcolaRecordDi(dati, blocchi, tuttiGliOperai());
}

function aggiornaRiepilogo() {
  const { records, errori, avvisi } = calcolaRecord();
  const totale = records.reduce((s, r) => s + VOCI_ORE_EXCEL.reduce((x, [k]) => x + r[k], 0), 0);
  const speciale = giornoSpeciale(stato.aperto?.dati?.data);
  $('riepilogoOre').innerHTML =
    (speciale ? `<p class="aiuto"><b>${esc(speciale)}</b>: le ore di lavoro proposte sono tutte straordinario.</p>` : '') +
    errori.map(e => `<div class="errore">${esc(e)}</div>`).join('') +
    avvisi.map(a => `<div class="errore" style="background:var(--attenzione-sfondo);color:var(--testo)">${esc(a)}</div>`).join('') +
    (records.length && !errori.length ? `<div class="ok-box">${new Set(records.map(r => r.workerName)).size} operai · ${records.length} turni · ${fmtOre(totale)} ore in tutto</div>` : '');
}

$('btnSalvaOre').onclick = async () => {
  try {
    const campi = { blocchi: stato.aperto.blocchi, ...campiCorrezioni(), ...campiOrari() };
    await updateDoc(doc(db, 'rapportini', stato.aperto.id), campi);
    Object.assign(stato.aperto.dati, campi, campi.correttoIl ? { correttoIl: new Date() } : {});
    stato.aperto.orariSalvati = impronteOrari(stato.aperto.dati);
    disegnaFronte(stato.aperto.dati);
    avviso('Ore salvate (il rapportino resta tra gli arrivati)', 'ok');
  } catch (err) { avviso(messaggioErrore(err), 'errore'); }
};

$('btnElimina').onclick = async () => {
  const r = stato.aperto.dati;
  const ok = await conferma('Eliminare il rapportino?',
    `<p>${esc(dataIT(r.data))} · ${esc(r.commessa)} · caposquadra ${esc(r.caposquadraNome)}</p>
     <p>Il rapportino verrà cancellato definitivamente. Il file Excel non viene toccato.</p>`, 'Elimina');
  if (!ok) return;
  try {
    await deleteDoc(doc(db, 'rapportini', r.id));
    avviso('Rapportino eliminato', 'ok');
    mostraVista(r.stato === 'convalidato' ? 'convalidati' : 'arrivati');
  } catch (err) { avviso(messaggioErrore(err), 'errore'); }
};

// ---------------------------------------------------------------- stampa (fronte e retro come il modulo)
// Fronte: la pagina 1 com'è a schermo (presenti o tutti gli operai, con le correzioni).
// Retro: per ogni blocco la tabella TURNO DI LAVORO, il riquadro ore 1°/2° turno, gli operai e Firma RC / Convalida.
function stampaRetro(r) {
  const vuoto = v => (v ? fmtOre(v) : '');
  const blocchi = stato.aperto.blocchi.map(b => {
    let tot = 0;
    const righe = b.righe.map(rg => {
      const sub = differenzaOre(rg.entrata, rg.uscita);
      const parz = sub ? Math.max(0, sub - num(rg.pausa)) : 0;
      tot += parz;
      return { ...rg, sub, parz };
    });
    const totOre = t => (r.assenza ? VOCI_ORE_EXCEL : VOCI_ORE).reduce((s, [k]) => s + num(b.ore[t][k]), 0);
    return `<div class="retro-blocco">
      <table class="retro-tab retro-turno">
        <caption>TURNO DI LAVORO</caption>
        <thead><tr><th>Commessa</th><th>Entrata</th><th>Uscita</th><th>Sub-ore</th><th>A detrarre PAUSA</th><th>Parziali</th><th>Totale</th></tr></thead>
        <tbody>${righe.map((rg, t) => `<tr>
          <td>${esc(rg.commessa)}</td><td>${esc(rg.entrata)}</td><td>${esc(rg.uscita)}</td>
          <td>${vuoto(rg.sub)}</td><td>${esc(rg.pausa)}</td><td>${vuoto(rg.parz)}</td>
          ${t === 0 ? `<td rowspan="${righe.length}" class="retro-tot">${vuoto(tot)}</td>` : ''}</tr>`).join('')}</tbody>
      </table>
      <div class="retro-sotto">
        <div class="retro-operai"><b>Operai:</b> ${b.operai.map(esc).join(', ') || '—'}
          ${b.nota?.trim() ? `<div class="retro-nota"><b>Nota:</b> ${esc(b.nota.trim())}</div>` : ''}</div>
        <table class="retro-tab retro-ore">
          <thead><tr><th></th><th>1° TURNO</th><th>2° TURNO</th></tr></thead>
          <tbody>${(r.assenza ? VOCI_ORE_EXCEL : VOCI_ORE).map(([k, et]) => `<tr><th>${et}</th><td>${vuoto(num(b.ore.t1[k]))}</td><td>${vuoto(num(b.ore.t2[k]))}</td></tr>`).join('')}
            <tr class="retro-totale"><th>TOTALE ORE</th><td colspan="2">${vuoto(totOre('t1') + totOre('t2'))}</td></tr></tbody>
        </table>
      </div>
      <table class="retro-tab retro-firma">
        <tr><th>Firma RC</th><td class="firma">${esc(r.convalidatoDaNome || '')}</td></tr>
        <tr><th>Convalida</th><td>${esc(r.convalidatoIl ? dataOraIT(r.convalidatoIl) : '')}</td></tr>
      </table>
    </div>`;
  }).join('');
  return `<section class="stampa-pagina modulo stampa-retro">${testataModulo(2, intestazioneDi(r))}${blocchi}</section>`;
}

$('btnStampa').onclick = () => {
  const r = stato.aperto.dati;
  $('stampa').innerHTML = `<section class="stampa-pagina modulo">${$('dettaglioFronte').innerHTML}</section>${stampaRetro(r)}`;
  const titolo = document.title;
  document.title = `Rapportino ${dataIT(r.data).replace(/\//g, '-')} ${r.commessa}`; // nome proposto per il PDF
  window.print();
  document.title = titolo;
};

// ---------------------------------------------------------------- scrittura su Excel
// Telefono o tablet: su Excel si scrive solo dal PC dell'ufficio
function dispositivoMobile() {
  return navigator.userAgentData?.mobile === true
    || /Android|iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent)
    || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1); // iPad che si presenta come Mac
}
function mostraAvvisoCartella(s) {
  stato.cartellaPronta = false;
  // la barra è solo per il responsabile sul PC (anche se il controllo finisce dopo un cambio di utente)
  if (stato.utente?.ruolo !== 'responsabile' || dispositivoMobile()) {
    $('avvisoCartella').hidden = true;
    aggiornaInfoScrittura();
    return;
  }
  $('avvisoCartella').hidden = false;
  if (!CartellaExcel.supported()) {
    $('avvisoCartellaTesto').textContent = 'Per scrivere su Excel apri l\'app sul PC dell\'ufficio con Microsoft Edge o Google Chrome.';
    $('btnCartella').hidden = true;
  } else if (s === 'da-confermare') {
    $('avvisoCartellaTesto').textContent = `Conferma l'accesso alla cartella "${CartellaExcel.name()}" dei file Excel.`;
    $('btnCartella').textContent = 'Consenti accesso';
    $('btnCartella').dataset.azione = 'conferma';
  } else {
    $('avvisoCartellaTesto').textContent = 'Collega la cartella dei file Excel (serve una volta sola).';
    $('btnCartella').textContent = 'Collega cartella Excel';
    $('btnCartella').dataset.azione = 'scegli';
  }
  $('infoCartella').textContent = 'Cartella non collegata.';
  aggiornaInfoScrittura();
}
function cartellaPronta() {
  stato.cartellaPronta = true;
  $('avvisoCartella').hidden = true;
  mostraCartellaCollegata('infoCartella', 'Cartella collegata', 'excel', CartellaExcel.name(), CartellaExcel.viaPonte(),
    () => CartellaExcel.listExcelFiles());
  aggiornaInfoScrittura();
}

// Dove si trova la cartella collegata (9.3). Con il Ponte PC 1.2 si vede il percorso completo (es. \\NAS\Ufficio\PRESENZE);
// con il collegamento di Chrome no: Chrome, per sicurezza, dice solo il nome. Allora si mostrano i file che contiene.
const percorsoPonte = tipo => (typeof PonteLocale !== 'undefined' && PonteLocale.ultimoStato()?.[`${tipo}Percorso`]) || '';
async function mostraCartellaCollegata(idInfo, titolo, tipo, nome, viaPonte, elencoFile) {
  const el = $(idInfo);
  if (!el) return;
  if (viaPonte) {
    const percorso = percorsoPonte(tipo);
    el.innerHTML = `${titolo} (tramite Ponte PC): <b class="percorso-cartella">${esc(percorso || nome)}</b>${percorso ? ''
      : '<br><span class="aiuto">Per vedere il percorso completo aggiorna il Ponte PC alla versione 1.2 (sezione Ponte PC → Scarica).</span>'}`;
    return;
  }
  el.innerHTML = `${titolo}: <b class="percorso-cartella">${esc(nome)}</b>
    <br><span class="aiuto">Chrome non mostra il percorso completo della cartella (lo fa per sicurezza, con tutti i siti): per vederlo usa il Ponte PC.</span>`;
  try {
    const file = (await elencoFile()).slice().sort();
    if (el.isConnected) el.innerHTML += `<br><span class="aiuto">Contiene: ${file.length ? esc(file.slice(0, 8).join(', ')) + (file.length > 8 ? ` e altri ${file.length - 8}` : '') : 'nessun file'}</span>`;
  } catch (_) { /* senza permesso di lettura in questo momento: si vede solo il nome */ }
}

// Sotto "Convalida": dove scriverà l'app (nome della cartella e file Excel che contiene, per riconoscerla)
async function aggiornaInfoScrittura() {
  const el = $('infoScrittura');
  if (!el) return;
  if (dispositivoMobile()) { el.textContent = 'Dal telefono puoi convalidare le ore: poi dal PC dell\'ufficio le scrivi su Excel con un clic.'; return; }
  if (!stato.cartellaPronta) { el.innerHTML = `<b>Cartella Excel non collegata</b> (${stato.utente?.sviluppatore ? 'Elenchi e utenti → Cartella dei file Excel' : 'barra gialla in alto'}).`; return; }
  const via = CartellaExcel.viaPonte() ? ' (tramite Ponte PC)' : '';
  try {
    const files = await CartellaExcel.listExcelFiles();
    el.innerHTML = `Scrive nella cartella <b>${esc(CartellaExcel.name())}</b>${via}, che contiene: ${files.length ? files.map(esc).join(', ') : 'nessun file Excel'}.`;
  } catch (_) { el.textContent = `Scrive nella cartella ${CartellaExcel.name()}${via}.`; }
}
$('btnCartella').onclick = async () => {
  try {
    if ($('btnCartella').dataset.azione === 'conferma' && await CartellaExcel.confirmAccess()) return cartellaPronta();
    await CartellaExcel.choose();
    cartellaPronta();
  } catch (err) { if (err.name !== 'AbortError') avviso(`Cartella non collegata: ${err.message}`, 'errore'); }
};
$('btnCambiaCartella').onclick = async () => {
  if (dispositivoMobile()) { avviso('La cartella Excel si collega dal PC dell\'ufficio', 'errore'); return; }
  if (CartellaExcel.viaPonte()) {
    await finestra('Cartella gestita dal Ponte PC', '<p>Su questo PC è attivo il <b>Ponte PC</b>.</p><p>Per cambiare la cartella Excel lancia <b>Scegli_Cartelle_Ponte.bat</b>, oppure chiudi la finestra del Ponte con la X per tornare al collegamento di Chrome.</p>');
    return;
  }
  try { await CartellaExcel.choose(); cartellaPronta(); avviso(`Cartella collegata: ${CartellaExcel.name()}`, 'ok'); }
  catch (err) { if (err.name !== 'AbortError') avviso(err.message, 'errore'); }
};
async function richiediCartella(perConvalida = false) {
  if (dispositivoMobile()) {
    await finestra('Serve il PC dell\'ufficio', perConvalida
      ? '<p>Per scrivere su Excel usa il PC dell\'ufficio. Le ore le puoi salvare con "Salva senza convalidare".</p>'
      : '<p>I file Excel si usano solo dal PC dell\'ufficio.</p>');
    return false;
  }
  if (!stato.handleFintoExcel) {
    const s = await CartellaExcel.restore(true);
    aggiornaBarraPonte();
    if (!CartellaExcel.supported()) {
      await finestra('Excel non raggiungibile', '<p>Per scrivere su Excel usa il PC dell\'ufficio con Microsoft Edge o Google Chrome (oppure avvia il Ponte PC).</p>');
      return false;
    }
    if (s === 'pronta' || (s === 'da-confermare' && await CartellaExcel.confirmAccess().catch(() => false))) {
      cartellaPronta();
      return true;
    }
    mostraAvvisoCartella(s);
  } else if (stato.cartellaPronta) return true;
  avviso('Collega prima la cartella dei file Excel (barra gialla in alto)', 'errore');
  return false;
}

// File del mese del rapportino (es. Presenze_11-Novembre_2026.xlsm). Se non c'è, propone di crearlo dal Master.
async function fileDelMese(anno, mese) {
  const files = await CartellaExcel.listExcelFiles();
  const master = CartellaExcel.masterName(files);
  const trovato = files.find(f => f !== master && /presenze/i.test(f) && f.includes(String(anno)) &&
    (() => { const p = ExcelXlsm.parseMonthAndYear(f); return p.month === mese && p.year === anno; })());
  if (trovato) return trovato;
  const nuovo = `Presenze_${String(mese).padStart(2, '0')}-${MESI[mese - 1]}_${anno}.xlsm`;
  if (!master) throw new Error('nella cartella non trovo né il file del mese né il Master_Operai da copiare');
  const ok = await conferma('Manca il file del mese',
    `<p>Nella cartella non c'è il file presenze di <b>${MESI[mese - 1]} ${anno}</b>.</p>
     <p>Lo creo adesso copiando <b>${esc(master)}</b> con il nome <b>${esc(nuovo)}</b>?</p>`, 'Crea il file');
  if (!ok) return null;
  const bytes = await ExcelXlsm.prepareNewMonth(await CartellaExcel.readBytes(master), mese, anno);
  await CartellaExcel.writeBytes(nuovo, bytes, true);
  avviso(`Creato ${nuovo}`, 'ok');
  return nuovo;
}

// Dove sono stati scritti i dati: cartella collegata, file, foglio, giorno e riga di ogni operaio.
// Il browser non rivela il percorso completo (es. \\NAS\...), solo il nome della cartella collegata.
function percorsoHTML(cartella, file, giorno, righe = []) {
  const inizio = 2 + (giorno - 1) * 69;
  return `<div class="percorso">
    <div><span>Cartella</span><b>${esc(cartella || '(cartella collegata)')}</b></div>
    <div><span>File</span><b>${esc(file || '')}</b></div>
    <div><span>Foglio</span><b>Presenze Master- OPERAI</b></div>
    <div><span>Giorno</span><b>${giorno} (righe da ${inizio} a ${inizio + 68})</b></div>
    ${righe.length ? `<details><summary>Riga di ogni operaio</summary>
      <table class="tab"><thead><tr><th>Riga</th><th>Operaio</th><th>Turno</th></tr></thead>
      <tbody>${righe.map(x => `<tr><td>${x.riga}</td><td>${esc(x.nome)}</td><td>${x.turno}°</td></tr>`).join('')}</tbody></table>
    </details>` : ''}
  </div>`;
}

const etichettaTurno =v => [v.commessa || '(senza commessa)', ...VOCI_ORE_EXCEL.filter(([k]) => v[k]).map(([k, et]) => `${et} ${fmtOre(v[k])}`)].join(' · ');

async function convalidaSenzaExcel(dati, blocchi) {
  const campi = {
    stato: 'convalidato',
    blocchi,
    ...campiCorrezioni(),
    ...campiOrari(),
    daScrivereExcel: true,
    ...(dati.stato === 'convalidato' ? {} : {
      convalidatoIl: serverTimestamp(),
      convalidatoDaUid: stato.utente.uid,
      convalidatoDaNome: stato.utente.nome
    })
  };
  await updateDoc(doc(db, 'rapportini', dati.id), campi);
  const eraConv = dati.stato === 'convalidato';
  await finestra(eraConv ? 'Modifiche salvate' : 'Convalidato (in attesa di Excel)',
    `<p>${eraConv ? 'Le ore aggiornate sono state salvate.' : 'Il rapportino è stato convalidato e spostato tra i <b>Convalidati</b>.'}</p>
     <p>Quando apri l'app sul <b>PC dell'ufficio</b>, premi il tasto in alto <b>"Scrivi tutti su Excel"</b> per scriverlo nei file Excel e nell'archivio.</p>`);
  mostraVista(eraConv || dati.assenza ? 'convalidati' : 'arrivati');
}

$('btnConvalida').onclick = async () => {
  const { dati } = stato.aperto;
  const { records, errori, avvisi } = calcolaRecord();
  if (errori.length) { await finestra('Da sistemare prima di procedere', `<ul>${errori.map(e => `<li>${esc(e)}</li>`).join('')}</ul>`); return; }
  if (avvisi.length && !await conferma('Controlla', `<ul>${avvisi.map(a => `<li>${esc(a)}</li>`).join('')}</ul><p>Vuoi procedere lo stesso?</p>`, 'Procedi lo stesso')) return;

  // Sul telefono o tablet: convalida e salva online; la scrittura su Excel si fa poi dal PC in ufficio con un clic
  if (dispositivoMobile()) {
    if (dati.stato === 'convalidato' && dati.fileExcel) {
      await finestra('Serve il PC dell\'ufficio', '<p>Questo rapportino è già stato scritto su Excel. Per riscriverlo usa il PC dell\'ufficio.</p>');
      return;
    }
    const btn = $('btnConvalida');
    btn.disabled = true;
    const testoBtn = btn.textContent;
    btn.textContent = 'Salvataggio in corso…';
    try { await convalidaSenzaExcel(dati, stato.aperto.blocchi); }
    catch (err) { await finestra('Salvataggio non riuscito', `<p>${esc(messaggioErrore(err))}</p>`); }
    finally { btn.disabled = false; btn.textContent = testoBtn; }
    return;
  }

  // Sul PC: se la cartella Excel non è collegata (es. da casa), propone di convalidare comunque e scrivere su Excel in ufficio
  let cartellaOk = false;
  if (stato.handleFintoExcel) {
    cartellaOk = !!stato.cartellaPronta;
  } else {
    const s = await CartellaExcel.restore(true);
    aggiornaBarraPonte();
    if (s === 'pronta' || (s === 'da-confermare' && await CartellaExcel.confirmAccess().catch(() => false))) {
      cartellaPronta();
      cartellaOk = true;
    } else {
      mostraAvvisoCartella(s);
    }
  }
  if (!cartellaOk) {
    if (!dati.fileExcel) {
      const scelta = await finestra('Cartella Excel non collegata',
        '<p>Su questo PC la cartella dei file Excel non è collegata.</p><p>Puoi <b>convalidare lo stesso</b> adesso e scrivere su Excel più tardi dal PC dell\'ufficio con un clic, oppure annullare e collegare prima la cartella.</p>',
        [{ testo: 'Annulla', valore: false }, { testo: 'Convalida (scrivo su Excel in ufficio)', valore: true, primario: true }]);
      if (scelta) {
        const btn = $('btnConvalida');
        btn.disabled = true;
        const testoBtn = btn.textContent;
        btn.textContent = 'Salvataggio in corso…';
        try { await convalidaSenzaExcel(dati, stato.aperto.blocchi); }
        catch (err) { await finestra('Salvataggio non riuscito', `<p>${esc(messaggioErrore(err))}</p>`); }
        finally { btn.disabled = false; btn.textContent = testoBtn; }
      }
    } else {
      avviso('Collega prima la cartella dei file Excel (barra gialla in alto o Ponte PC)', 'errore');
    }
    return;
  }

  const btn = $('btnConvalida');
  btn.disabled = true;
  const testoBtn = btn.textContent;
  btn.textContent = 'Scrittura su Excel in corso…';
  try {
    const [anno, mese, giorno] = dati.data.split('-').map(Number);
    const fileName = await fileDelMese(anno, mese);
    if (!fileName) return;
    if (await CartellaExcel.isOpenInExcel(fileName)) throw new Error(`il file ${fileName} è aperto in Excel: chiudilo e riprova`);

    let bytes = await CartellaExcel.readBytes(fileName);
    // posizione di ogni operaio nel file del mese (si cerca per nome: l'ordine nel file è quello che conta)
    const operaiFile = await ExcelXlsm.readWorkers(bytes);
    const indice = new Map(operaiFile.map(w => [w.name.trim().toUpperCase(), w.index]));
    const mancanti = [...new Set(records.map(r => r.workerName).filter(n => !indice.has(n.trim().toUpperCase())))];
    if (mancanti.length) throw new Error(`questi operai non sono nel file ${fileName}: ${mancanti.join(', ')}`);
    let daScrivere = records.map(r => ({ ...r, workerIndex: indice.get(r.workerName.trim().toUpperCase()) }));

    const conflitti = await ExcelXlsm.findConflicts(bytes, giorno, daScrivere);
    let saltati = 0;
    if (conflitti.length) {
      const scelta = await finestra('Dati già presenti in Excel', `
        <p>In <b>${esc(fileName)}</b>, giorno ${giorno}, questi turni contengono già dati diversi (forse da un altro rapportino):</p>
        <ul>${conflitti.map(c => `<li><b>${esc(c.workerName)} – ${c.turno}° turno</b><br>In Excel: ${esc(etichettaTurno(c.existing))}<br>Nuovo: ${esc(etichettaTurno(c.nuovo))}</li>`).join('')}</ul>`,
        [{ testo: 'Annulla', valore: 'annulla' }, { testo: 'Lascia quelli già scritti', valore: 'salta' }, { testo: 'Sovrascrivi', valore: 'sovrascrivi', primario: true }]);
      if (scelta === 'annulla' || !scelta) { avviso('Scrittura annullata: Excel non è stato modificato'); return; }
      if (scelta === 'salta') {
        const inConflitto = new Set(conflitti.map(c => `${c.workerIndex}-${c.turno}`));
        const prima = daScrivere.length;
        daScrivere = daScrivere.filter(r => !inConflitto.has(`${r.workerIndex}-${r.turno}`));
        saltati = prima - daScrivere.length;
      }
    }

    if (daScrivere.length) {
      // copia di sicurezza alla prima scrittura del giorno per ogni file
      if (!await CartellaExcel.hasBackupToday(fileName)) {
        try { await CartellaExcel.datedBackup(fileName, bytes); }
        catch (e) { throw new Error(`copia di sicurezza non riuscita (${e.message}): Excel non è stato modificato`); }
      }
      const risultato = await ExcelXlsm.writePresenze(bytes, giorno, daScrivere);
      await CartellaExcel.writeBytes(fileName, risultato.bytes);
    }
    // riga Excel di ogni turno scritto (stessa formula di excel.js: 69 righe per giorno, 2 per operaio)
    const righe = daScrivere.map(r => ({ nome: r.workerName, turno: r.turno, riga: 2 + (giorno - 1) * 69 + (r.workerIndex - 1) * 2 + (r.turno - 1) }))
      .sort((a, b) => a.riga - b.riga);

    const campiConv = dati.stato === 'convalidato'
      ? { scrittoExcelIl: serverTimestamp(), scrittoExcelDaNome: stato.utente.nome }
      : { convalidatoIl: serverTimestamp(), convalidatoDaUid: stato.utente.uid, convalidatoDaNome: stato.utente.nome };
    await updateDoc(doc(db, 'rapportini', dati.id), {
      stato: 'convalidato',
      blocchi: stato.aperto.blocchi,
      ...campiCorrezioni(),
      ...campiOrari(),
      ...campiConv,
      daScrivereExcel: false,
      fileExcel: fileName,
      cartellaExcel: CartellaExcel.name(),
      giornoExcel: giorno,
      righeExcel: righe.map(x => `${x.nome}|${x.turno}|${x.riga}`)
    });
    // Copia nell'archivio: Excel è già scritto, quindi un errore qui non ferma niente e si può rifare dal rapportino aperto
    const finale = {
      ...dati, stato: 'convalidato', blocchi: stato.aperto.blocchi,
      operaiAggiunti: stato.aperto.aggiunti, operaiTolti: stato.aperto.tolti,
      convalidatoIl: dati.convalidatoIl || new Date(),
      convalidatoDaUid: dati.convalidatoDaUid || stato.utente.uid,
      convalidatoDaNome: dati.convalidatoDaNome || stato.utente.nome,
      fileExcel: fileName, cartellaExcel: CartellaExcel.name(), giornoExcel: giorno
    };
    const esitoArchivio = await archiviaRapportino(finale).then(
      p => `<p class="ok-box">✓ Copia salvata nell'archivio: <b>${esc(p)}</b></p>`,
      e => `<p class="errore">⚠ Copia NON salvata nell'archivio (${esc(e.message)}). Excel è a posto: collega la cartella, riapri il rapportino dai Convalidati e premi "Salva nell'archivio".</p>`);
    await finestra('Convalidato', `<p>Scritti <b>${daScrivere.length}</b> turni.${saltati ? ` ${saltati} lasciati com'erano perché già presenti.` : ''}</p>
      ${percorsoHTML(CartellaExcel.name(), fileName, giorno, righe)}
      ${esitoArchivio}
      <p>Il rapportino è tra i convalidati.</p>`);
    mostraVista(dati.stato === 'convalidato' || dati.assenza ? 'convalidati' : 'arrivati');
  } catch (err) {
    const msg = /NoModificationAllowed|InvalidState|being used|in uso/i.test(`${err.name} ${err.message}`)
      ? 'il file è in uso (forse aperto in Excel): chiudilo e riprova' : messaggioErrore(err);
    await finestra('Scrittura non riuscita', `<p>${esc(msg)}</p>`);
  } finally {
    btn.disabled = false;
    btn.textContent = testoBtn;
  }
};

// ---------------------------------------------------------------- scrittura in blocco dei rapportini convalidati da remoto
function aggiornaBarraDaScrivere() {
  const barra = $('avvisoDaScrivere');
  if (!barra || stato.utente?.ruolo !== 'responsabile') { if (barra) barra.hidden = true; return; }
  const n = (stato.daScrivere || []).length;
  if (!n) { barra.hidden = true; return; }
  const mob = dispositivoMobile();
  $('avvisoDaScrivereTesto').textContent = mob
    ? `📋 ${n} rapportin${n === 1 ? 'o convalidato' : 'i convalidati'} in attesa di essere scritt${n === 1 ? 'o' : 'i'} su Excel dal PC dell'ufficio.`
    : `📋 ${n} rapportin${n === 1 ? 'o convalidato' : 'i convalidati'} da scrivere su Excel.`;
  $('btnScriviTuttiExcel').hidden = mob;
  $('btnScriviTuttiExcel').textContent = n === 1 ? 'Scrivi su Excel' : `Scrivi tutti (${n}) su Excel`;
  barra.hidden = false;
}

async function scriviTuttiSuExcel() {
  const lista = [...(stato.daScrivere || [])];
  if (!lista.length) { avviso('Nessun rapportino in attesa di Excel'); return; }
  if (!await richiediCartella(true)) return;
  const ok = await conferma('Scrivere su Excel i rapportini convalidati?',
    `<p>Verranno scritti nella cartella <b>${esc(CartellaExcel.name())}</b>${CartellaExcel.viaPonte() ? ' (tramite Ponte PC)' : ''} questi <b>${lista.length}</b> rapportin${lista.length === 1 ? 'o' : 'i'}:</p>
     <ul>${lista.map(r => `<li><b>${esc(dataIT(r.data))}</b> · ${esc(r.commessa)} · Caposquadra ${esc(r.caposquadraNome)}</li>`).join('')}</ul>`,
    `Scrivi ${lista.length === 1 ? 'su Excel' : `tutti (${lista.length})`}`);
  if (!ok) return;

  const btn = $('btnScriviTuttiExcel');
  btn.disabled = true;
  const testoOrig = btn.textContent;
  const esiti = [];
  let okCount = 0;

  try {
    for (let idx = 0; idx < lista.length; idx++) {
      const r = lista[idx];
      btn.textContent = `Scrittura ${idx + 1}/${lista.length}…`;
      const et = `${dataIT(r.data)} · ${r.commessa}`;
      try {
        const blocchi = r.blocchi?.length ? r.blocchi : blocchiIniziali(r);
        const listaOp = [
          ...(r.operai || []).map(o => o.nome).filter(n => !(r.operaiTolti || []).includes(n)),
          ...(r.operaiAggiunti || [])
        ];
        const { records, errori } = calcolaRecordDi(r, blocchi, listaOp);
        if (errori.length) throw new Error(errori.join('; '));

        const [anno, mese, giorno] = String(r.data).split('-').map(Number);
        const fileName = await fileDelMese(anno, mese);
        if (!fileName) { esiti.push(`⚠ <b>${esc(et)}</b>: saltato (manca il file del mese)`); continue; }
        if (await CartellaExcel.isOpenInExcel(fileName)) {
          throw new Error(`il file ${fileName} è aperto in Excel: chiudilo e ripremi "Scrivi tutti su Excel"`);
        }

        const bytes = await CartellaExcel.readBytes(fileName);
        const operaiFile = await ExcelXlsm.readWorkers(bytes);
        const indice = new Map(operaiFile.map(w => [w.name.trim().toUpperCase(), w.index]));
        const mancanti = [...new Set(records.map(x => x.workerName).filter(n => !indice.has(n.trim().toUpperCase())))];
        if (mancanti.length) throw new Error(`operai non trovati in ${fileName}: ${mancanti.join(', ')}`);
        let daScrivere = records.map(x => ({ ...x, workerIndex: indice.get(x.workerName.trim().toUpperCase()) }));

        const conflitti = await ExcelXlsm.findConflicts(bytes, giorno, daScrivere);
        let saltati = 0;
        if (conflitti.length) {
          const scelta = await finestra(`Dati già presenti (${et})`, `
            <p>In <b>${esc(fileName)}</b>, giorno ${giorno}, questi turni contengono già dati diversi:</p>
            <ul>${conflitti.map(c => `<li><b>${esc(c.workerName)} – ${c.turno}° turno</b><br>In Excel: ${esc(etichettaTurno(c.existing))}<br>Nuovo: ${esc(etichettaTurno(c.nuovo))}</li>`).join('')}</ul>`,
            [{ testo: 'Salta questo rapportino', valore: 'annulla' }, { testo: 'Lascia quelli già scritti', valore: 'salta' }, { testo: 'Sovrascrivi', valore: 'sovrascrivi', primario: true }]);
          if (scelta === 'annulla' || !scelta) { esiti.push(`⚠ <b>${esc(et)}</b>: saltato per dati già presenti`); continue; }
          if (scelta === 'salta') {
            const inConflitto = new Set(conflitti.map(c => `${c.workerIndex}-${c.turno}`));
            const prima = daScrivere.length;
            daScrivere = daScrivere.filter(x => !inConflitto.has(`${x.workerIndex}-${x.turno}`));
            saltati = prima - daScrivere.length;
          }
        }

        if (daScrivere.length) {
          if (!await CartellaExcel.hasBackupToday(fileName)) {
            await CartellaExcel.datedBackup(fileName, bytes);
          }
          const risultato = await ExcelXlsm.writePresenze(bytes, giorno, daScrivere);
          await CartellaExcel.writeBytes(fileName, risultato.bytes);
        }

        const righe = daScrivere.map(x => ({ nome: x.workerName, turno: x.turno, riga: 2 + (giorno - 1) * 69 + (x.workerIndex - 1) * 2 + (x.turno - 1) }))
          .sort((a, b) => a.riga - b.riga);

        await updateDoc(doc(db, 'rapportini', r.id), {
          daScrivereExcel: false,
          scrittoExcelIl: serverTimestamp(),
          scrittoExcelDaNome: stato.utente.nome,
          fileExcel: fileName,
          cartellaExcel: CartellaExcel.name(),
          giornoExcel: giorno,
          righeExcel: righe.map(x => `${x.nome}|${x.turno}|${x.riga}`)
        });

        const finale = { ...r, blocchi, fileExcel: fileName, cartellaExcel: CartellaExcel.name(), giornoExcel: giorno };
        const notaArch = r.assenza ? '' : await archiviaRapportino(finale).then(
          () => ' · archiviato',
          () => ' · ⚠ non archiviato (collega l\'archivio)');
        okCount++;
        esiti.push(`✓ <b>${esc(et)}</b>: scritti ${daScrivere.length} turni in ${esc(fileName)}${saltati ? ` (${saltati} saltati)` : ''}${notaArch}`);
      } catch (err) {
        const msg = /NoModificationAllowed|InvalidState|being used|in uso/i.test(`${err.name} ${err.message}`)
          ? 'file aperto in Excel: chiudilo e riprova' : messaggioErrore(err);
        esiti.push(`✗ <b>${esc(et)}</b>: ${esc(msg)}`);
        if (/aperto in Excel|in uso/i.test(msg)) break;
      }
    }
    await finestra('Scrittura su Excel terminata',
      `<p>Scritti <b>${okCount}</b> rapportin${okCount === 1 ? 'o' : 'i'} su ${lista.length}.</p><ul>${esiti.map(x => `<li>${x}</li>`).join('')}</ul>`);
  } finally {
    btn.disabled = false;
    btn.textContent = testoOrig;
    aggiornaBarraDaScrivere();
  }
}
$('btnScriviTuttiExcel').onclick = scriviTuttiSuExcel;

// ---------------------------------------------------------------- archivio dei rapportini
function mostraAvvisoArchivio(s) {
  stato.archivioPronto = false;
  $('infoArchivio').textContent = 'Cartella dell\'archivio non collegata.';
  if (stato.utente?.ruolo !== 'responsabile' || dispositivoMobile() || !CartellaExcel.supported()) { $('avvisoArchivio').hidden = true; return; }
  $('avvisoArchivio').hidden = false;
  if (s === 'da-confermare') {
    $('avvisoArchivioTesto').textContent = `Conferma l'accesso alla cartella "${CartellaArchivio.name()}" dell'archivio rapportini.`;
    $('btnArchivioBarra').textContent = 'Consenti accesso';
    $('btnArchivioBarra').dataset.azione = 'conferma';
  } else {
    $('avvisoArchivioTesto').textContent = 'Scegli la cartella dell\'archivio rapportini: lì l\'app salva una copia di ogni rapportino convalidato.';
    $('btnArchivioBarra').textContent = 'Scegli cartella archivio';
    $('btnArchivioBarra').dataset.azione = 'scegli';
  }
}
function archivioPronto() {
  stato.archivioPronto = true;
  $('avvisoArchivio').hidden = true;
  mostraCartellaCollegata('infoArchivio', 'Cartella dell\'archivio', 'archivio', CartellaArchivio.name(), CartellaArchivio.viaPonte(),
    () => CartellaArchivio.elenco());
}
async function scegliArchivio() {
  try {
    if ($('btnArchivioBarra').dataset.azione === 'conferma' && await CartellaArchivio.confirmAccess()) return archivioPronto();
    await CartellaArchivio.choose();
    archivioPronto();
    avviso(`Cartella dell'archivio: ${CartellaArchivio.name()}`, 'ok');
  } catch (err) { if (err.name !== 'AbortError') avviso(`Archivio non collegato: ${err.message}`, 'errore'); }
}
$('btnArchivioBarra').onclick = scegliArchivio;
$('btnCambiaArchivio').onclick = async () => {
  if (dispositivoMobile()) { avviso('La cartella dell\'archivio si sceglie dal PC dell\'ufficio', 'errore'); return; }
  if (CartellaArchivio.viaPonte()) {
    await finestra('Archivio gestito dal Ponte PC', '<p>Su questo PC è attivo il <b>Ponte PC</b>.</p><p>Per cambiare la cartella dell\'archivio lancia <b>Scegli_Cartelle_Ponte.bat</b>, oppure chiudi la finestra del Ponte con la X per tornare al collegamento di Chrome.</p>');
    return;
  }
  $('btnArchivioBarra').dataset.azione = 'scegli';
  scegliArchivio();
};
// Accesso alla cartella: la rilegge ogni volta e, se serve, chiede la conferma
async function archivioAccessibile() {
  if (stato.handleFintoArchivio) return !!stato.archivioPronto;
  const s = await CartellaArchivio.restore(true);
  aggiornaBarraPonte();
  if (s === 'pronta') { archivioPronto(); return true; }
  if (s === 'da-confermare' && await CartellaArchivio.confirmAccess().catch(() => false)) { archivioPronto(); return true; }
  mostraAvvisoArchivio(s);
  return false;
}

// ---------------------------------------------------------------- Ponte PC (opzionale)
function aggiornaBarraPonte() {
  const barra = $('avvisoPonte');
  const info = $('infoPonte');
  if (!barra || stato.utente?.ruolo !== 'responsabile' || dispositivoMobile()) {
    if (barra) barra.hidden = true;
    return;
  }
  const p = typeof PonteLocale !== 'undefined' ? PonteLocale.ultimoStato() : null;
  if (!p || !p.ok) {
    barra.hidden = true;
    if (info) info.textContent = 'Ponte PC spento su questo computer: l\'app usa il collegamento cartella normale di Chrome.';
    return;
  }
  const parti = [];
  // percorso completo se il Ponte è 1.2 o più nuovo, altrimenti solo il nome della cartella
  if (p.excelPronta) parti.push(`Excel: ${p.excelPercorso || p.excelNome}`);
  if (p.archivioPronta) parti.push(`Archivio: ${p.archivioPercorso || p.archivioNome}`);
  const testo = parti.length
    ? `✓ Ponte PC attivo · ${parti.join(' · ')}`
    : '✓ Ponte PC attivo, ma nessuna cartella impostata: lancia Scegli_Cartelle_Ponte.bat';
  $('avvisoPonteTesto').textContent = testo;
  barra.hidden = false;
  if (info) info.textContent = testo;
}
async function aggiornaStatoCartelle(forzaPonte = false) {
  if (stato.utente?.ruolo !== 'responsabile' || dispositivoMobile()) return;
  if (typeof PonteLocale !== 'undefined') await PonteLocale.controlla(forzaPonte);
  if (!stato.handleFintoExcel) {
    const se = await CartellaExcel.restore(false);
    if (se === 'pronta') cartellaPronta(); else mostraAvvisoCartella(se);
  }
  if (!stato.handleFintoArchivio) {
    const sa = await CartellaArchivio.restore(false);
    if (sa === 'pronta') archivioPronto(); else mostraAvvisoArchivio(sa);
  }
  aggiornaBarraPonte();
}
$('btnRicontrollaPonte').onclick = async () => {
  await aggiornaStatoCartelle(true);
  avviso(PonteLocale.attivo() ? 'Ponte PC attivo' : 'Ponte PC spento: tornato al metodo di Chrome', PonteLocale.attivo() ? 'ok' : '');
};
$('btnControllaPonte').onclick = $('btnRicontrollaPonte').onclick;
$('btnAvviaPonteBarra').onclick = async () => {
  const btn = $('btnAvviaPonteBarra');
  const testoOrig = btn.textContent;
  btn.disabled = true;
  btn.textContent = 'Avvio Ponte PC…';
  try {
    // Prova prima se è già acceso; altrimenti apre il protocollo locale ponte-rapportino://
    let st = await PonteLocale.controlla(true);
    if (!st || !st.ok) {
      const a = document.createElement('a');
      a.href = 'ponte-rapportino://avvia';
      document.body.appendChild(a);
      a.click();
      a.remove();
      for (let i = 0; i < 10; i++) {
        await new Promise(r => setTimeout(r, 600));
        st = await PonteLocale.controlla(true);
        if (st && st.ok) break;
      }
    }
    await aggiornaStatoCartelle(true);
    if (st && st.ok) {
      avviso('Ponte PC avviato', 'ok');
    } else {
      avviso('Il Ponte PC non ha risposto: avvialo dal PC (oppure usa "Collega cartella Excel")', 'errore');
    }
  } finally {
    btn.disabled = false;
    btn.textContent = testoOrig;
  }
};
window.addEventListener('focus', () => {
  if (stato.utente?.ruolo === 'responsabile' && !dispositivoMobile()) aggiornaStatoCartelle(true);
});

const FILE_PONTE = [
  { sorgente: 'avvia.txt', nome: 'Avvia_Ponte_Rapportino.bat', crlf: true, bom: false },
  { sorgente: 'scegli.txt', nome: 'Scegli_Cartelle_Ponte.bat', crlf: true, bom: false },
  { sorgente: 'script.txt', nome: 'ponte.ps1', crlf: true, bom: true },
  { sorgente: 'leggimi.txt', nome: 'LEGGIMI.txt', crlf: true, bom: false }
];
$('btnScaricaPonte').onclick = async () => {
  const btn = $('btnScaricaPonte');
  btn.disabled = true;
  try {
    const zip = new JSZip();
    const cartella = zip.folder('Ponte_Rapportino');
    for (const f of FILE_PONTE) {
      const res = await fetch(`ponte/${f.sorgente}`, { cache: 'no-store' });
      if (!res.ok) throw new Error(`impossibile scaricare ${f.nome}`);
      let testo = await res.text();
      if (f.crlf) testo = testo.replace(/^\uFEFF/, '').replace(/\r?\n/g, '\r\n');
      cartella.file(f.nome, (f.bom ? '\uFEFF' : '') + testo);
    }
    const blob = await zip.generateAsync({ type: 'blob' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'Ponte_Rapportino.zip';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    avviso('Scaricato Ponte_Rapportino.zip', 'ok');
  } catch (err) {
    avviso(`Download non riuscito: ${err.message}`, 'errore');
  } finally {
    btn.disabled = false;
  }
};

// Dove va il file: Anno/MM-Mese/AAAA-MM-GG_commessa_caposquadra_codice.html
const nomeSicuro = t => String(t || '').replace(/[\\/:*?"<>|]+/g, '-').replace(/\s+/g, ' ').trim();
function posizioneArchivio(r) {
  const [anno, mese] = String(r.data).split('-');
  const percorso = [anno, `${mese}-${MESI[Number(mese) - 1]}`];
  return { percorso, testo: percorso.join('/'), file: `${r.data}_${nomeSicuro(r.commessa)}_${nomeSicuro(r.caposquadraNome)}_${String(r.id).slice(0, 5)}.html` };
}
// Una pagina completa e autonoma: stessi stili della stampa e logo dentro il file, si apre con un doppio clic anche senza internet
const inBase64 = async url => {
  const b = await (await fetch(url)).blob();
  return new Promise((ok, no) => { const f = new FileReader(); f.onload = () => ok(f.result); f.onerror = () => no(f.error); f.readAsDataURL(b); });
};
async function paginaArchivio(r) {
  const prec = stato.aperto;
  const cambia = !prec || prec.id !== r.id;
  if (cambia) {
    stato.aperto = {
      id: r.id, dati: r,
      blocchi: r.blocchi?.length ? r.blocchi : blocchiIniziali(r),
      aggiunti: [...(r.operaiAggiunti || [])],
      tolti: [...(r.operaiTolti || [])]
    };
  }
  let corpo;
  try {
    disegnaFronte(r);
    corpo = `<section class="stampa-pagina modulo">${$('dettaglioFronte').innerHTML}</section>${stampaRetro(r)}`;
  } finally {
    if (cambia) {
      stato.aperto = prec;
      if (prec) disegnaFronte(prec.dati);
    }
  }
  const stili = (await (await fetch('style.css')).text()).replaceAll('@media print', '@media all');
  const logo = await inBase64(LOGO_BASE);
  return `<!doctype html>
<html lang="it" data-tema="chiaro"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Rapportino ${esc(dataIT(r.data))} ${esc(r.commessa)} - ${esc(r.caposquadraNome)}</title>
<style>${stili}
#stampa { max-width: 760px; margin: 0 auto; }
@media screen { #stampa { padding: 12px; } .stampa-pagina { margin-bottom: 24px; } }
</style></head><body><div id="stampa" class="stampa">${corpo.split(`src="${LOGO_BASE}"`).join(`src="${logo}"`)}</div></body></html>`;
}
// Salva il rapportino nell'archivio (pagina HTML e, dalla 8.8, anche il PDF) e lo segna nel database.
// Il PDF lo crea il Ponte PC con Edge dalla pagina appena salvata: uguale alla stampa, con il testo vero.
// Restituisce il percorso; se l'HTML non si salva lancia l'errore. Se solo il PDF non riesce, l'HTML resta valido e lo si dice.
async function archiviaRapportino(r) {
  if (!await archivioAccessibile()) throw new Error('cartella dell\'archivio non collegata');
  const pos = posizioneArchivio(r);
  await CartellaArchivio.salva(pos.percorso, pos.file, await paginaArchivio(r));
  const campi = { archivioFile: pos.file, archivioPercorso: pos.testo, archivioCartella: CartellaArchivio.name(), archiviatoIl: serverTimestamp() };
  let notaPdf = '';
  try {
    campi.archivioPdf = await CartellaArchivio.creaPdf(pos.percorso, pos.file);
    notaPdf = ' (+ PDF)';
  } catch (err) {
    notaPdf = ` — PDF non creato: ${err.message}`;
  }
  await updateDoc(doc(db, 'rapportini', r.id), campi);
  Object.assign(r, campi);
  return `${CartellaArchivio.name()}/${pos.testo}/${pos.file}${notaPdf}`;
}
$('btnArchivia').onclick = async () => {
  const r = stato.aperto?.dati;
  if (!r) return;
  if (orariDaSalvare()) { avviso('Hai cambiato orari o commessa: prima premi "Riscrivi su Excel"', 'errore'); return; }
  try {
    const p = await archiviaRapportino(r);
    $('infoArchivioRapportino').innerHTML = `✓ In archivio: <b>${esc(r.archivioPercorso)}/${esc(r.archivioFile)}</b>${r.archivioPdf ? ' · anche in PDF' : ''}`;
    avviso(`Salvato nell'archivio: ${p}`, 'ok');
  } catch (err) { avviso(`Non salvato nell'archivio: ${err.message}`, 'errore'); }
};

// Cancellazione dei mesi vecchi: nell'app restano il mese in corso e i 4 precedenti (a giugno si può cancellare gennaio)
const MESI_DA_TENERE = 5;
function mesiCancellabili() {
  const [a, m] = (window.__prova?.oggi || oggiISO()).split('-').map(Number);
  const primoDaTenere = a * 12 + (m - 1) - (MESI_DA_TENERE - 1);
  const elenco = [];
  for (let x = 2026 * 12; x < primoDaTenere; x++) elenco.push(`${Math.floor(x / 12)}-${String(x % 12 + 1).padStart(2, '0')}`);
  return elenco;
}
const nomeMese = m => `${MESI[Number(m.slice(5, 7)) - 1]} ${m.slice(0, 4)}`;
async function controllaMesiVecchi() {
  const box = $('mesiVecchi');
  const mesi = mesiCancellabili();
  box.innerHTML = '<div class="nessuno">Controllo in corso…</div>';
  try {
    const trovati = [];
    for (let i = 0; i < mesi.length; i += 30) {
      const snap = await getDocs(query(collection(db, 'rapportini'), where('stato', '==', 'convalidato'), where('mese', 'in', mesi.slice(i, i + 30))));
      snap.docs.forEach(d => trovati.push({ id: d.id, ...d.data() }));
    }
    const fermi = (stato.arrivati || []).filter(r => mesi.includes(r.mese)).length;
    const avvisoFermi = fermi ? `<div class="errore">${fermi} rapportini di quei mesi sono ancora da convalidare: non vengono cancellati.</div>` : '';
    if (!trovati.length) { box.innerHTML = `${avvisoFermi}<div class="nessuno">Nessun mese da cancellare: nell'app ci sono solo gli ultimi ${MESI_DA_TENERE} mesi.</div>`; return; }
    if (!await archivioAccessibile()) { box.innerHTML = '<div class="errore">Prima scegli la cartella dell\'archivio: senza non si può controllare cosa è stato salvato.</div>'; return; }
    const perMese = new Map();
    for (const r of trovati) {
      const salvato = !!r.archivioFile && await CartellaArchivio.esiste(String(r.archivioPercorso).split('/'), r.archivioFile);
      if (!perMese.has(r.mese)) perMese.set(r.mese, { ids: [], mancanti: [] });
      perMese.get(r.mese).ids.push(r.id);
      if (!salvato) perMese.get(r.mese).mancanti.push(r);
    }
    stato.mesiVecchi = perMese;
    box.innerHTML = avvisoFermi + [...perMese.keys()].sort().map(m => {
      const { ids, mancanti } = perMese.get(m);
      return `<div class="voce">
        <div class="voce-princ"><div class="voce-titolo">${nomeMese(m)}: ${ids.length} rapportini</div>
          <div class="voce-sotto">${mancanti.length
            ? `<b>${mancanti.length} non sono nell'archivio</b>: ${mancanti.slice(0, 8).map(r => `${esc(dataIT(r.data))} ${esc(r.commessa)}`).join(', ')}${mancanti.length > 8 ? '…' : ''}. Aprili dai Convalidati e premi "Salva nell'archivio".`
            : 'Tutti presenti nell\'archivio.'}</div></div>
        ${mancanti.length ? '' : `<button class="btn piccolo pericolo" data-cancella-mese="${esc(m)}">Cancella dal database</button>`}
      </div>`;
    }).join('');
  } catch (err) { box.innerHTML = `<div class="errore">${esc(messaggioErrore(err))}</div>`; }
}
$('btnControllaVecchi').onclick = controllaMesiVecchi;
$('mesiVecchi').addEventListener('click', async e => {
  const m = e.target.closest('[data-cancella-mese]')?.dataset.cancellaMese;
  if (!m) return;
  const { ids } = stato.mesiVecchi.get(m);
  if (!await conferma(`Cancellare ${nomeMese(m)}?`, `<p>Verranno cancellati dal database <b>${ids.length}</b> rapportini di ${nomeMese(m)}.</p>
    <p>Sono tutti nell'archivio, ma dall'app <b>non si potranno più vedere né riscrivere su Excel</b>. L'operazione non si può annullare.</p>`, 'Cancella')) return;
  try {
    for (let i = 0; i < ids.length; i += 400) {
      const lotto = writeBatch(db);
      ids.slice(i, i + 400).forEach(id => lotto.delete(doc(db, 'rapportini', id)));
      await lotto.commit();
    }
    avviso(`${nomeMese(m)}: cancellati ${ids.length} rapportini`, 'ok');
    controllaMesiVecchi();
  } catch (err) { avviso(messaggioErrore(err), 'errore'); }
});

// ---------------------------------------------------------------- promemoria dello sviluppatore
// Il testo sta nel database (config/promemoria, solo lo sviluppatore), mai nel codice pubblicato.
// Si scrive in modo semplice: "## titolo", "- punto", "1. passo", "| cella | cella |" per le tabelle, **grassetto**.
function promemoriaInHtml(testo) {
  const riga = t => esc(t).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>');
  const fuori = [];
  let blocco = null, righe = [];
  const chiudi = () => {
    if (blocco === 'ul' || blocco === 'ol') fuori.push(`<${blocco}>${righe.map(x => `<li>${x}</li>`).join('')}</${blocco}>`);
    if (blocco === 'tab') fuori.push(`<div class="tabella-scorri"><table class="tab">${righe.map((c, i) => `<tr>${c.map(x => `<${i ? 'td' : 'th'}>${x}</${i ? 'td' : 'th'}>`).join('')}</tr>`).join('')}</table></div>`);
    blocco = null; righe = [];
  };
  const inBlocco = (tipo, valore) => { if (blocco !== tipo) chiudi(); blocco = tipo; righe.push(valore); };
  for (const l of String(testo || '').split(/\r?\n/)) {
    const t = l.trim();
    if (!t) chiudi();
    else if (t.startsWith('## ')) { chiudi(); fuori.push(`<h3>${riga(t.slice(3))}</h3>`); }
    else if (t.startsWith('- ')) inBlocco('ul', riga(t.slice(2)));
    else if (/^\d+\. /.test(t)) inBlocco('ol', riga(t.replace(/^\d+\. /, '')));
    else if (t.startsWith('|')) inBlocco('tab', t.replace(/^\||\|$/g, '').split('|').map(c => riga(c.trim())));
    else { chiudi(); fuori.push(`<p>${riga(t)}</p>`); }
  }
  chiudi();
  return fuori.join('');
}
let testoPromemoria = '';
async function caricaPromemoria() {
  try {
    const snap = await getDoc(doc(db, 'config', 'promemoria'));
    testoPromemoria = snap.exists() ? (snap.data().testo || '') : '';
    $('testoPromemoria').innerHTML = testoPromemoria ? promemoriaInHtml(testoPromemoria) : '<div class="nessuno">Il promemoria è vuoto: premi Modifica per scriverlo.</div>';
  } catch (err) { $('testoPromemoria').innerHTML = `<div class="errore">${esc(messaggioErrore(err))}</div>`; }
}
$('promemoria').addEventListener('toggle', () => { if ($('promemoria').open) caricaPromemoria(); });
$('btnModificaPromemoria').onclick = async () => {
  const scelta = finestra('Modifica il promemoria', `<textarea id="campoPromemoria" class="campo-promemoria" rows="18">${esc(testoPromemoria)}</textarea>
    <p class="aiuto">Non scrivere PIN o password. Titoli: ## titolo · Punti: - testo · Passi: 1. testo · Tabelle: | cella | cella | · Grassetto: **testo**</p>`,
    [{ testo: 'Annulla', valore: false }, { testo: 'Salva', valore: true, primario: true }]);
  const campo = $('campoPromemoria');
  if (!await scelta) return;
  try {
    await setDoc(doc(db, 'config', 'promemoria'), { testo: campo.value, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome });
    avviso('Promemoria salvato', 'ok');
    caricaPromemoria();
  } catch (err) { avviso(messaggioErrore(err), 'errore'); }
};

// ---------------------------------------------------------------- messaggi per i capisquadra
// Testi pronti da mandare con WhatsApp (un solo messaggio, il destinatario lo sceglie lo sviluppatore).
// Stanno in elenchi/messaggi (scrive solo lo sviluppatore); finché non si salva vale il messaggio di partenza.
const MESSAGGI_BASE = [{
  titolo: 'Rapportino nei giorni di solo viaggio',
  testo: [
    '*Rapportino nei giorni di solo viaggio*',
    '',
    'Quando la squadra fa solo il viaggio e non lavora in cantiere (per esempio il trasferimento a Milano), compilate il rapportino così:',
    '',
    '1. Scegliete la *commessa* e segnate con la *X* gli operai presenti.',
    '2. In *Arrivo in deposito* scrivete l\'ora in cui vi trovate in deposito per partire.',
    '3. In *Rientro in deposito* scrivete l\'ora di arrivo a destinazione, oppure l\'ora di rientro se tornate in giornata.',
    '4. Lasciate *vuoti* "Inizio lavori in cantiere" e "Fine lavori in cantiere".',
    '5. Premete *Applica a tutti i presenti*. *Non* usate il pulsante "Smart time entry".',
    '6. *Pausa:* se vi siete fermati a mangiare, scrivete l\'orario della sosta. Se non vi siete fermati, premete *Nessuna pausa*.',
    '7. In *Lavorazioni eseguite* scrivete: *Solo viaggio – trasferimento a …* (per esempio Milano).',
    '8. Premete *Invia*. Comparirà l\'avviso *"Mancano gli orari"*: è normale, premete *Continua lo stesso*.',
    '',
    'Le ore di viaggio le calcola l\'ufficio.',
    'Per dubbi contattate l\'ufficio.'
  ].join('\n')
}];
let messaggi = [];
function disegnaMessaggi() {
  $('listaMessaggi').innerHTML = messaggi.length ? messaggi.map((m, i) => `<div class="voce messaggio">
      <div class="voce-princ"><div class="voce-titolo">${esc(m.titolo)}</div>
        <details><summary class="voce-sotto">Mostra il testo</summary><div class="testo-messaggio">${esc(m.testo)}</div></details></div>
      <div class="azioni-messaggio">
        <button class="btn piccolo primario" type="button" data-msg-wa="${i}">WhatsApp</button>
        <button class="btn piccolo" type="button" data-msg-modifica="${i}">Modifica</button>
        <button class="btn piccolo pericolo" type="button" data-msg-elimina="${i}">Elimina</button>
      </div></div>`).join('')
    : '<div class="nessuno">Nessun messaggio: premi "+ Nuovo messaggio".</div>';
}
async function caricaMessaggi() {
  try {
    const snap = await getDoc(doc(db, 'elenchi', 'messaggi'));
    messaggi = snap.exists() ? (snap.data().voci || []) : MESSAGGI_BASE.map(m => ({ ...m }));
    disegnaMessaggi();
  } catch (err) { $('listaMessaggi').innerHTML = `<div class="errore">${esc(messaggioErrore(err))}</div>`; }
}
async function salvaMessaggi(nuovi, testoOk) {
  try {
    await setDoc(doc(db, 'elenchi', 'messaggi'), { voci: nuovi, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome });
    messaggi = nuovi;
    disegnaMessaggi();
    avviso(testoOk, 'ok');
  } catch (err) { avviso(messaggioErrore(err), 'errore'); }
}
async function modificaMessaggio(i) {
  const m = i === null ? { titolo: '', testo: '' } : messaggi[i];
  const scelta = finestra(i === null ? 'Nuovo messaggio' : 'Modifica il messaggio', `
    <label class="campo"><span>Titolo (lo vedi solo tu)</span><input id="campoTitoloMsg" maxlength="80" autocomplete="off" value="${esc(m.titolo)}"></label>
    <label class="campo"><span>Testo del messaggio</span><textarea id="campoTestoMsg" class="campo-promemoria" rows="16">${esc(m.testo)}</textarea></label>
    <p class="aiuto">Su WhatsApp le parole tra asterischi si vedono in grassetto: *così*. Non scrivere PIN o password.</p>`,
    [{ testo: 'Annulla', valore: false }, { testo: 'Salva', valore: true, primario: true }]);
  const titolo = $('campoTitoloMsg'), testo = $('campoTestoMsg');
  if (!await scelta) return;
  const voce = { titolo: titolo.value.trim() || 'Messaggio senza titolo', testo: testo.value.trim() };
  if (!voce.testo) { avviso('Il messaggio è vuoto: non è stato salvato', 'errore'); return; }
  const nuovi = [...messaggi];
  if (i === null) nuovi.push(voce); else nuovi[i] = voce;
  salvaMessaggi(nuovi, 'Messaggio salvato');
}
// ---------------------------------------------------------------- giorni festivi in più (oltre ai nazionali)
const MESI_BREVI = ['gen', 'feb', 'mar', 'apr', 'mag', 'giu', 'lug', 'ago', 'set', 'ott', 'nov', 'dic'];
const giornoLeggibile = g => { const p = g.split('-').map(Number); const [a, m, d] = p.length === 3 ? p : [null, ...p];
  return `${d} ${MESI_BREVI[m - 1]}${a ? ` ${a}` : ' · ogni anno'}`; };
function disegnaFestivi() {
  if (!$('listaFestivi')) return;
  const voci = [...stato.festivi].sort((x, y) => x.giorno.slice(-5).localeCompare(y.giorno.slice(-5)));
  $('listaFestivi').innerHTML = voci.length ? voci.map(f => `<div class="voce">
      <div class="voce-princ"><div class="voce-titolo">${esc(f.nome)}</div><div class="voce-sotto">${esc(giornoLeggibile(f.giorno))}</div></div>
      <button class="btn piccolo pericolo" type="button" data-togli-festivo="${esc(f.giorno)}">Togli</button></div>`).join('')
    : '<div class="nessuno">Nessun giorno in più: valgono solo sabato, domenica e i festivi nazionali.</div>';
}
// Si aggiunge o si toglie UNA voce (arrayUnion / arrayRemove): gli altri giorni non si toccano mai,
// anche se l'elenco sullo schermo non è ancora arrivato dal database
async function salvaFestivi(cambio, testoOk) {
  try {
    await setDoc(doc(db, 'elenchi', 'festivi'), { voci: cambio, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome }, { merge: true });
    avviso(testoOk, 'ok');
  } catch (err) { avviso(messaggioErrore(err), 'errore'); }
}
$('formFestivo').addEventListener('submit', e => {
  e.preventDefault();
  const data = $('festivoData').value, nome = $('festivoNome').value.trim().replace(/\s+/g, ' ');
  if (!data || !nome) return;
  const giorno = $('festivoOgniAnno').checked ? data.slice(5) : data;
  if (stato.festivi.some(f => f.giorno === giorno)) { avviso('Questo giorno è già nell\'elenco', 'errore'); return; }
  salvaFestivi(arrayUnion({ giorno, nome }), `Aggiunto: ${nome}`);
  $('festivoData').value = ''; $('festivoNome').value = '';
});
$('listaFestivi').addEventListener('click', async e => {
  const g = e.target.dataset.togliFestivo;
  if (g === undefined) return;
  const f = stato.festivi.find(x => x.giorno === g);
  if (!await conferma('Togliere il giorno festivo?', `<p><b>${esc(f?.nome || '')}</b> (${esc(giornoLeggibile(g))}) tornerà un giorno normale.</p>`, 'Togli')) return;
  if (f) salvaFestivi(arrayRemove(f), 'Giorno tolto');
});

$('messaggi').addEventListener('toggle', () => { if ($('messaggi').open) caricaMessaggi(); });
$('btnNuovoMessaggio').onclick = () => modificaMessaggio(null);
$('listaMessaggi').addEventListener('click', async e => {
  const d = e.target.dataset;
  if (d.msgWa !== undefined) window.open('https://wa.me/?text=' + encodeURIComponent(messaggi[Number(d.msgWa)].testo), '_blank');
  else if (d.msgModifica !== undefined) modificaMessaggio(Number(d.msgModifica));
  else if (d.msgElimina !== undefined) {
    const i = Number(d.msgElimina);
    if (!await conferma('Eliminare il messaggio?', `<p>Il messaggio <b>${esc(messaggi[i].titolo)}</b> verrà eliminato.</p>`, 'Elimina')) return;
    salvaMessaggi(messaggi.filter((_, x) => x !== i), 'Messaggio eliminato');
  }
});

// ---------------------------------------------------------------- elenchi dal file Excel
function mostraInfoElenchi() {
  const e = stato.elenchi;
  $('infoElenchi').textContent = e.operai.length
    ? `Ora sui telefoni: ${e.operai.length} operai e ${e.commesse.length} commesse${e.file ? ` (da ${e.file})` : ''}${e.aggiornatoIl ? `, aggiornati il ${dataOraIT(e.aggiornatoIl)}` : ''}.`
    : 'Elenchi non ancora caricati.';
  $('listaVisibili').innerHTML = e.commesse.map(c => {
    const si = !e.nascoste.includes(c);
    return `<label class="chip ${si ? 'si' : ''}"><input type="checkbox" data-voce="${esc(c)}" ${si ? 'checked' : ''}>${esc(c)}</label>`;
  }).join('');
  // Viaggio per commessa: assenze, ferie e altre voci nascoste non servono
  const scelte = [[VIAGGIO_VERO, 'Viaggio vero'], [0, 'Nessuno']];
  disegnaGestioneOrarioDeposito();
  $('listaViaggi').innerHTML = e.commesse.filter(c => !e.nascoste.includes(c)).map(c => {
    const max = viaggioDi(c);
    return `<label class="riga-viaggio"><span>${esc(c)}</span><select data-viaggio-voce="${esc(c)}">${scelte.map(([v, t]) => `<option value="${v}" ${v === max ? 'selected' : ''}>${t}</option>`).join('')}</select></label>`;
  }).join('');
}

$('listaViaggi').addEventListener('change', async e => {
  const voce = e.target.dataset.viaggioVoce;
  if (voce === undefined) return;
  try { await updateDoc(doc(db, 'elenchi', 'correnti'), { viaggi: { ...stato.elenchi.viaggi, [voce]: e.target.value === VIAGGIO_VERO ? VIAGGIO_VERO : Number(e.target.value) } }); }
  catch (err) { avviso(messaggioErrore(err), 'errore'); mostraInfoElenchi(); }
});

// Voci che non sono commesse di lavoro: nascoste in automatico sui telefoni
const VOCE_NON_COMMESSA = /^(ASSENTE|FERIE|MALATTIA|SMONTO|CORSO|VISITA|PERMESSO|ROL\b|INFORTUNIO)/i;

$('listaVisibili').addEventListener('change', async e => {
  const voce = e.target.dataset.voce;
  if (voce === undefined) return;
  const nascoste = e.target.checked ? stato.elenchi.nascoste.filter(c => c !== voce) : [...new Set([...stato.elenchi.nascoste, voce])];
  try { await updateDoc(doc(db, 'elenchi', 'correnti'), { nascoste }); }
  catch (err) { avviso(messaggioErrore(err), 'errore'); mostraInfoElenchi(); }
});

$('btnAggiornaElenchi').onclick = async () => {
  if (!await richiediCartella()) return;
  try {
    const files = await CartellaExcel.listExcelFiles();
    const master = CartellaExcel.masterName(files);
    if (!master) throw new Error('nella cartella non trovo il file Master_Operai');
    const bytes = await CartellaExcel.readBytes(master);
    const operai = (await ExcelXlsm.readWorkers(bytes)).map(w => w.name);
    const commesse = await ExcelXlsm.readCommesse(bytes);
    const ok = await conferma('Aggiornare gli elenchi?', `
      <p>Dal file <b>${esc(master)}</b>: <b>${operai.length}</b> operai e <b>${commesse.length}</b> commesse.</p>
      <p>I telefoni dei capisquadra li riceveranno alla prossima connessione.</p>`, 'Aggiorna');
    if (!ok) return;
    // le scelte già fatte dal responsabile restano; le voci nuove seguono la regola automatica
    const giaViste = new Set(stato.elenchi.commesse);
    const nascoste = commesse.filter(c => giaViste.has(c) ? stato.elenchi.nascoste.includes(c) : VOCE_NON_COMMESSA.test(c));
    // merge: le scelte sul viaggio per commessa non si toccano
    await setDoc(doc(db, 'elenchi', 'correnti'), { operai, commesse, nascoste, file: master, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome }, { merge: true });
    avviso('Elenchi aggiornati', 'ok');
  } catch (err) { await finestra('Elenchi non aggiornati', `<p>${esc(messaggioErrore(err))}</p>`); }
};

// ---------------------------------------------------------------- intestazione del modulo
const ETICHETTE_INTESTAZIONE = {
  ragioneSociale: 'Ragione sociale', sedeLegale: 'Sede legale', sedeAmministrativa: 'Sede amministrativa',
  datiFiscali: 'P.IVA / C.C.I.A.A. / R.E.A.', telefono: 'Telefono e fax', contatti: 'E-mail, web e PEC',
  titolo: 'Titolo', sottotitolo: 'Sottotitolo', identificazione: 'Identificazione (es. Mod. 22.03)', edizione: 'Edizione',
  revisione: 'Revisione', dataRevisione: 'Data', norma1: 'Norma 1', norma2: 'Norma 2', norma3: 'Norma 3',
  colPartenza: 'Titolo colonna partenza', colCantiere: 'Titolo colonna cantiere', colRientro: 'Titolo colonna rientro'
};
let logoInModifica = null;      // logo scelto ma non ancora salvato ('' = logo originale)
let intestazioneToccata = false; // il responsabile sta scrivendo: non sovrascrivere i suoi campi

function valoriFormIntestazione() {
  const v = {};
  document.querySelectorAll('#campiIntestazione [data-campo]').forEach(inp => { v[inp.dataset.campo] = inp.value.trim(); });
  v.logo = logoInModifica !== null ? logoInModifica : intestazione.logo;
  return v;
}
function anteprimaIntestazione() {
  $('anteprimaIntestazione').innerHTML = testataModulo(1, valoriFormIntestazione());
}
function disegnaGestioneIntestazione() {
  if (stato.utente?.ruolo !== 'responsabile' || intestazioneToccata) return;
  $('campiIntestazione').innerHTML = Object.entries(ETICHETTE_INTESTAZIONE).map(([k, et]) => `
    <label class="campo"><span>${et}</span><input data-campo="${k}" maxlength="120" value="${esc(intestazione[k])}"></label>`).join('');
  logoInModifica = null;
  anteprimaIntestazione();
}
$('campiIntestazione').addEventListener('input', () => { intestazioneToccata = true; anteprimaIntestazione(); });

// Logo caricato dal PC: rimpicciolito (max 800 pixel di larghezza) perché stia nel database
$('fileLogo').addEventListener('change', async e => {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  try {
    const img = await createImageBitmap(file);
    const scala = Math.min(1, 800 / img.width);
    const c = document.createElement('canvas');
    c.width = Math.round(img.width * scala); c.height = Math.round(img.height * scala);
    c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
    let dato = c.toDataURL('image/png');
    if (dato.length > 700000) { // troppo pesante: JPEG su fondo bianco
      const ctx = c.getContext('2d');
      ctx.globalCompositeOperation = 'destination-over'; ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
      dato = c.toDataURL('image/jpeg', 0.85);
    }
    if (dato.length > 900000) throw new Error('immagine troppo grande anche dopo averla rimpicciolita');
    logoInModifica = dato;
    intestazioneToccata = true;
    anteprimaIntestazione();
    avviso('Logo pronto: premi "Salva intestazione" per confermarlo');
  } catch (err) { avviso(`Logo non caricato: ${err.message}`, 'errore'); }
});
$('btnLogoOriginale').onclick = () => { logoInModifica = ''; intestazioneToccata = true; anteprimaIntestazione(); };
$('btnIntestazioneBase').onclick = () => {
  document.querySelectorAll('#campiIntestazione [data-campo]').forEach(inp => { inp.value = INTESTAZIONE_BASE[inp.dataset.campo]; });
  intestazioneToccata = true;
  anteprimaIntestazione();
};
$('formIntestazione').addEventListener('submit', async e => {
  e.preventDefault();
  const v = valoriFormIntestazione();
  if (!await conferma('Salvare l\'intestazione?', `<p>La nuova intestazione comparirà sui rapportini compilati da adesso in poi.</p>
    <div class="modulo">${testataModulo(1, v)}</div>`, 'Salva')) return;
  try {
    await setDoc(doc(db, 'elenchi', 'intestazione'), { ...v, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome });
    intestazioneToccata = false;
    avviso('Intestazione salvata', 'ok');
  } catch (err) { avviso(messaggioErrore(err), 'errore'); }
});

// ---------------------------------------------------------------- automezzi
function disegnaGestioneMezzi() {
  if (stato.utente?.ruolo !== 'responsabile') return;
  $('listaMezzi').innerHTML = stato.automezzi.length
    ? stato.automezzi.map((m, i) => `<div class="voce">
        <span class="voce-num">${i + 1}.</span>
        <div class="voce-princ"><div class="voce-titolo">${esc(m)}</div></div>
        <button class="btn piccolo" data-modifica-mezzo="${i}" title="Modifica" aria-label="Modifica ${esc(m)}">✏️</button>
        <button class="btn piccolo pericolo" data-togli-mezzo="${i}">Togli</button></div>`).join('')
    : '<div class="nessuno">Nessun automezzo: aggiungili qui sotto</div>';
  const n = stato.automezzi.length;
  $('contaMezzi').textContent = n ? `(${n})` : '';
}
const salvaMezzi = voci => setDoc(doc(db, 'elenchi', 'automezzi'), { voci, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome });

$('formMezzo').addEventListener('submit', async e => {
  e.preventDefault();
  const nuovo = $('nuovoMezzo').value.trim().replace(/\s+/g, ' ');
  if (!nuovo) return;
  if (stato.automezzi.some(m => m.toUpperCase() === nuovo.toUpperCase())) { avviso('Questo automezzo è già in elenco', 'errore'); return; }
  // il campo si svuota subito: se si sta già scrivendo il mezzo successivo, la conferma del salvataggio non lo cancella
  $('nuovoMezzo').value = '';
  try {
    await salvaMezzi([...stato.automezzi, nuovo]);
    avviso(`Aggiunto: ${nuovo}`, 'ok');
  } catch (err) {
    if (!$('nuovoMezzo').value) $('nuovoMezzo').value = nuovo;
    avviso(messaggioErrore(err), 'errore');
  }
});
$('listaMezzi').addEventListener('click', async e => {
  const matita = e.target.closest('[data-modifica-mezzo]');
  if (matita) {
    const vecchio = stato.automezzi[Number(matita.dataset.modificaMezzo)];
    if (vecchio === undefined) return;
    const scelta = finestra('Modifica automezzo', `<input id="campoMezzo" class="campo-mezzo" maxlength="80" autocomplete="off" value="${esc(vecchio)}">
      <p class="aiuto">I rapportini già inviati non cambiano. Chi lo ha già scelto in un rapportino non ancora inviato dovrà sceglierlo di nuovo.</p>`,
      [{ testo: 'Annulla', valore: false }, { testo: 'Salva', valore: true, primario: true }]);
    const campo = $('campoMezzo');
    campo.focus();
    campo.select();
    campo.onkeydown = ev => { if (ev.key === 'Enter') { ev.preventDefault(); $('finestraBottoni').lastChild.click(); } };
    if (!await scelta) return;
    const nuovo = campo.value.trim().replace(/\s+/g, ' ');
    if (!nuovo || nuovo === vecchio) return;
    // la posizione si ricalcola adesso: nel frattempo l'elenco può essere cambiato
    const pos = stato.automezzi.indexOf(vecchio);
    if (pos < 0) { avviso('Questo automezzo non è più in elenco', 'errore'); return; }
    if (stato.automezzi.some((m, x) => x !== pos && m.toUpperCase() === nuovo.toUpperCase())) { avviso('Questo automezzo è già in elenco', 'errore'); return; }
    try {
      await salvaMezzi(stato.automezzi.map((m, x) => (x === pos ? nuovo : m)));
      avviso(`Modificato: ${nuovo}`, 'ok');
    } catch (err) { avviso(messaggioErrore(err), 'errore'); }
    return;
  }
  const i = e.target.dataset.togliMezzo;
  if (i === undefined) return;
  const m = stato.automezzi[Number(i)];
  if (!await conferma('Togliere l\'automezzo?', `<p><b>${esc(m)}</b> non comparirà più sui telefoni. I rapportini già inviati non cambiano.</p>`, 'Togli')) return;
  try { await salvaMezzi(stato.automezzi.filter(x => x !== m)); }
  catch (err) { avviso(messaggioErrore(err), 'errore'); }
});

// ---------------------------------------------------------------- responsabili di commessa
// Elenco in elenchi/responsabili (i nomi stanno solo nel database): uno può essere spuntato come predefinito.
function disegnaGestioneResponsabili() {
  if (stato.utente?.ruolo !== 'responsabile') return;
  const { voci, predefinito } = stato.responsabili;
  $('listaResponsabili').innerHTML = voci.length
    ? voci.map((n, i) => `<div class="voce">
        <span class="voce-num">${i + 1}.</span>
        <div class="voce-princ"><div class="voce-titolo">${esc(n)}</div></div>
        <label class="spunta-predefinito"><input type="checkbox" data-predefinito="${i}" ${n === predefinito ? 'checked' : ''}> Predefinito</label>
        <button class="btn piccolo pericolo" data-togli-responsabile="${i}">Togli</button></div>`).join('')
    : '<div class="nessuno">Nessun responsabile: aggiungili qui sotto</div>';
  $('contaResponsabili').textContent = voci.length ? `(${voci.length})` : '';
}
const salvaResponsabili = (voci, predefinito) => setDoc(doc(db, 'elenchi', 'responsabili'), { voci, predefinito, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome });

$('formResponsabile').addEventListener('submit', async e => {
  e.preventDefault();
  const nuovo = $('nuovoResponsabile').value.trim().replace(/\s+/g, ' ');
  if (!nuovo) return;
  const { voci, predefinito } = stato.responsabili;
  if (voci.some(n => n.toUpperCase() === nuovo.toUpperCase())) { avviso('Questo nome è già in elenco', 'errore'); return; }
  $('nuovoResponsabile').value = '';
  try {
    await salvaResponsabili([...voci, nuovo], predefinito);
    avviso(`Aggiunto: ${nuovo}`, 'ok');
  } catch (err) {
    if (!$('nuovoResponsabile').value) $('nuovoResponsabile').value = nuovo;
    avviso(messaggioErrore(err), 'errore');
  }
});
$('listaResponsabili').addEventListener('change', async e => {
  const i = e.target.dataset.predefinito;
  if (i === undefined) return;
  const { voci } = stato.responsabili;
  // la spunta è una sola: mettendola su un nome si toglie dagli altri; togliendola non c'è più un predefinito
  try { await salvaResponsabili(voci, e.target.checked ? voci[Number(i)] : ''); }
  catch (err) { avviso(messaggioErrore(err), 'errore'); disegnaGestioneResponsabili(); }
});
$('listaResponsabili').addEventListener('click', async e => {
  const i = e.target.dataset.togliResponsabile;
  if (i === undefined) return;
  const { voci, predefinito } = stato.responsabili;
  const n = voci[Number(i)];
  if (!await conferma('Togliere il responsabile?', `<p><b>${esc(n)}</b> non comparirà più nell'elenco. I rapportini già inviati non cambiano.</p>`, 'Togli')) return;
  try { await salvaResponsabili(voci.filter(x => x !== n), predefinito === n ? '' : predefinito); }
  catch (err) { avviso(messaggioErrore(err), 'errore'); }
});

// ---------------------------------------------------------------- utenti
function disegnaUtenti(utenti) {
  stato.utentiLista = utenti;
  utenti.sort((a, b) => (a.ruolo || '').localeCompare(b.ruolo || '') || (a.nome || '').localeCompare(b.nome || ''));
  $('listaUtenti').innerHTML = utenti.map(u => `
    <div class="voce">
      <div class="voce-princ">
        <div class="voce-titolo">${esc(u.nome)}</div>
        <div class="voce-sotto">Accesso: ${esc(u.codice)} · ${u.ruolo === 'responsabile' ? (u.sviluppatore ? 'Responsabile · Sviluppatore' : 'Responsabile') : 'Caposquadra'}</div>
      </div>
      <span class="etichetta ${u.attivo ? 'ok' : 'no'}">${u.attivo ? 'Attivo' : 'Disattivato'}</span>
      ${u.uid === stato.utente.uid ? '' : `<button class="btn piccolo" data-uid="${esc(u.uid)}" data-attivo="${u.attivo ? 1 : 0}">${u.attivo ? 'Disattiva' : 'Riattiva'}</button>
      <button class="btn piccolo pericolo" data-elimina="${esc(u.uid)}" data-nome="${esc(u.nome)}" data-codice="${esc(u.codice)}">Elimina</button>`}
      ${rigaPin(u)}
    </div>`).join('');
}
// Riga PIN: PIN nascosto con occhio, invio con WhatsApp, nuovo PIN (scritto o generato) e Cambia
function rigaPin(u) {
  const pin = (stato.pinUtenti || {})[u.uid];
  const id = esc(u.uid);
  return `<div class="voce-pin">
    <span class="pin-attuale" data-pin-di="${id}">${pin ? '••••••' : '<i>PIN non registrato</i>'}</span>
    ${pin ? `<button class="btn piccolo" data-occhio="${id}" title="Mostra / nascondi il PIN">👁</button>` : ''}
    <button class="btn piccolo whatsapp" data-whatsapp="${id}">WhatsApp</button>
    <input class="pin-nuovo" data-pin-campo="${id}" inputmode="numeric" maxlength="6" placeholder="6 cifre" autocomplete="off">
    <button class="btn piccolo" data-genera="${id}">🎲 Genera</button>
    <button class="btn piccolo" data-cambia="${id}">Cambia</button>
  </div>`;
}
// Messaggio WhatsApp: link per installare l'app, istruzioni e dati di accesso (si sceglie il contatto in WhatsApp)
// Data da cui si accettano solo rapportini digitali (scritta nel messaggio di benvenuto)
const INIZIO_DIGITALE = 'lunedì 9 novembre 2026 (09/11/2026)';
function messaggioInstallazione(nome, pin) {
  // il link è sempre quello ufficiale (anche se il messaggio parte dal vecchio indirizzo); nel simulatore quello locale
  const link = EMULATORE ? location.origin + location.pathname : 'https://rapportino.gccodelab.it/';
  return [
    `📋 *BENVENUTO NEL RAPPORTINO DI CANTIERE DIGITALE*`,
    `Vi.Cla. Future S.r.L.`,
    ``,
    `Ciao *${nome}*,`,
    ``,
    `📢 *AVVISO IMPORTANTE*`,
    `Da *${INIZIO_DIGITALE}* i rapportini si consegnano *SOLO IN DIGITALE*, con questa applicazione.`,
    `*Non saranno più accettati rapportini cartacei.*`,
    ``,
    `📝 *COM'È FATTO*`,
    `Il rapportino è *uguale a quello di carta*: commessa, data, operai con la X, orari, automezzi, pausa mensa, lavorazioni.`,
    `Solo che è *più semplice e veloce* da compilare.`,
    ``,
    `📲 *COME INSTALLARLA*`,
    `Apri questo link:`,
    link,
    ``,
    `▪️ *Android* (Chrome): tocca i tre puntini ⋮ in alto a destra e scegli *"Installa app"* (oppure "Aggiungi a schermata Home").`,
    `▪️ *iPhone* (Safari): tocca il tasto *Condividi* (il quadrato con la freccia) e scegli *"Aggiungi a Home"*.`,
    ``,
    `Sul telefono comparirà l'icona *Rapportino*.`,
    ``,
    `🔑 *I TUOI DATI PER ENTRARE*`,
    `Nome e cognome: *${nome}*`,
    `PIN: *${pin}*`,
    `_Non dare il PIN a nessuno._`,
    ``,
    `✏️ *PRIMA DI TUTTO: FAI PRATICA*`,
    `Dopo l'installazione entra nell'app e *prova a compilare i campi*: scegli la commessa, metti le X agli operai, scrivi gli orari, gli automezzi e le lavorazioni.`,
    ``,
    `⏱️ *ORARI UGUALI PER TUTTA LA SQUADRA*`,
    `Se avete fatto tutti gli stessi orari non serve scriverli operaio per operaio:`,
    `1️⃣ metti la X a tutti gli operai presenti (il riquadro compare quando ne hai segnati almeno 2);`,
    `2️⃣ nel riquadro *"Stessi orari per tutti i presenti"* scrivi partenza dal deposito, Dalle, Alle e rientro in deposito;`,
    `3️⃣ premi *"Applica a tutti i presenti"*: gli orari compaiono nella riga di ogni operaio con la X.`,
    `Se un operaio ha fatto un orario diverso, correggilo poi nella sua riga.`,
    ``,
    `⚠️ *ATTENZIONE: MENTRE FAI PRATICA NON PREMERE "INVIA AL RESPONSABILE"*`,
    `Quando hai finito di provare, premi *"Svuota"* per cancellare tutto.`,
    ``,
    `✅ *DAL 09/11/2026*`,
    `Compila il rapportino del giorno e premi *"Invia al responsabile"*: arriva subito in ufficio.`,
    `Controllalo bene prima di inviarlo: *dopo l'invio non si può più vedere né modificare.*`,
    ``,
    `❓ Per dubbi o problemi rivolgiti all'ufficio.`,
    ``,
    `_GC-CodeLab • Software Engineered & Designed by Giovanni Cavallo_`
  ].join('\n');
}
// Cambio PIN di un utente: ci si collega come lui con una connessione "usa e getta" (serve il PIN attuale)
// e si imposta quello nuovo. Per sé stessi si usa la sessione aperta.
async function cambiaPin(u, nuovo) {
  let attuale = (stato.pinUtenti || {})[u.uid];
  if (!attuale) {
    attuale = await chiediPin(`PIN attuale di ${u.nome}`, 'Il PIN attuale di questo utente non è registrato nell\'app. Scrivilo una volta (per i vecchi accessi: la vecchia password), poi l\'app lo ricorderà.');
    if (attuale === null) return false;
  }
  if (u.uid === stato.utente.uid) {
    await reauthenticateWithCredential(auth.currentUser, EmailAuthProvider.credential(emailDi(u.codice), attuale));
    await updatePassword(auth.currentUser, nuovo);
  } else {
    let app2;
    try {
      app2 = initializeApp(config, `cambio-pin-${Date.now()}`);
      const auth2 = initializeAuth(app2, { persistence: inMemoryPersistence });
      if (EMULATORE) connectAuthEmulator(auth2, 'http://127.0.0.1:9099', { disableWarnings: true });
      const cred = await signInWithEmailAndPassword(auth2, emailDi(u.codice), attuale);
      await updatePassword(cred.user, nuovo);
      await signOut(auth2);
    } finally {
      if (app2) deleteApp(app2).catch(() => {});
    }
  }
  await setDoc(doc(db, 'accessi', u.uid), { pin: nuovo, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome });
  stato.pinUtenti = { ...(stato.pinUtenti || {}), [u.uid]: nuovo };
  return true;
}
$('listaUtenti').addEventListener('click', async e => {
  const t = e.target.closest('[data-occhio],[data-whatsapp],[data-genera],[data-cambia]');
  if (!t) return;
  const uid = t.dataset.occhio || t.dataset.whatsapp || t.dataset.genera || t.dataset.cambia;
  const u = (stato.utentiLista || []).find(x => x.uid === uid);
  if (!u) return;
  const pin = (stato.pinUtenti || {})[uid];
  const campo = $('listaUtenti').querySelector(`[data-pin-campo="${CSS.escape(uid)}"]`);
  if (t.dataset.occhio) {
    const el = $('listaUtenti').querySelector(`[data-pin-di="${CSS.escape(uid)}"]`);
    el.textContent = el.textContent === pin ? '••••••' : pin;
  } else if (t.dataset.whatsapp) {
    if (!pin) { avviso('Prima imposta un PIN con "Genera" e "Cambia": poi lo puoi inviare', 'errore'); return; }
    window.open('https://wa.me/?text=' + encodeURIComponent(messaggioInstallazione(u.nome, pin)), '_blank');
  } else if (t.dataset.genera) {
    campo.value = String(crypto.getRandomValues(new Uint32Array(1))[0] % 1000000).padStart(6, '0');
  } else if (t.dataset.cambia) {
    const nuovo = campo.value.trim();
    if (!/^\d{6}$/.test(nuovo)) { avviso('Il nuovo PIN deve essere di 6 cifre (scrivilo o premi Genera)', 'errore'); return; }
    if (!await conferma('Cambiare il PIN?', `<p>Nuovo PIN di <b>${esc(u.nome)}</b>: <b>${nuovo}</b></p><p>Il vecchio PIN non funzionerà più. Ricordati di comunicarglielo (anche con il tasto WhatsApp).</p>`, 'Cambia')) return;
    t.disabled = true;
    try {
      if (await cambiaPin(u, nuovo)) { avviso(`PIN di ${u.nome} cambiato`, 'ok'); disegnaUtenti(stato.utentiLista); }
    } catch (err) {
      avviso(/invalid-credential|wrong-password/.test(err?.code || '') ? 'PIN attuale sbagliato: il PIN non è stato cambiato' : messaggioErrore(err), 'errore');
    } finally { t.disabled = false; }
  }
});
$('listaUtenti').addEventListener('click', async e => {
  const el = e.target.closest('[data-elimina]');
  if (el) {
    const ok = await conferma('Eliminare l\'utente?',
      `<p><b>${esc(el.dataset.nome)}</b> sparirà dall'elenco e non potrà più entrare nell'app.</p>
       <p>I rapportini che ha già inviato restano, con il suo nome.</p>
       <p>Lo stesso nome non si potrà riusare per un utente nuovo (aggiungi la seconda iniziale o un numero): se serve solo bloccarlo per un periodo, usa "Disattiva".</p>`, 'Elimina');
    if (!ok) return;
    try {
      await deleteDoc(doc(db, 'utenti', el.dataset.elimina));
      await deleteDoc(doc(db, 'accessi', el.dataset.elimina)).catch(() => {});
      // l'elenco si aggiorna subito, senza aspettare il database (con più schede aperte a volte tarda)
      disegnaUtenti((stato.utentiLista || []).filter(u => u.uid !== el.dataset.elimina));
      avviso('Utente eliminato', 'ok');
    } catch (err) { avviso(messaggioErrore(err), 'errore'); }
    return;
  }
  const b = e.target.closest('[data-uid]');
  if (!b) return;
  const attiva = b.dataset.attivo !== '1';
  try {
    await updateDoc(doc(db, 'utenti', b.dataset.uid), { attivo: attiva });
    disegnaUtenti((stato.utentiLista || []).map(u => (u.uid === b.dataset.uid ? { ...u, attivo: attiva } : u)));
  } catch (err) { avviso(messaggioErrore(err), 'errore'); }
});

// Un utente eliminato tiene occupato il suo nome: l'app cancella solo la scheda, la "chiave di accesso" resta in
// Firebase Authentication e (nel piano gratuito) si cancella solo dalla console. Guida passo passo per lo sviluppatore.
// Maiuscole e minuscole non contano: "MARIO ROSSI" e "Mario Rossi" sono lo stesso codice mario.rossi.
function guidaNomeOccupato(codice) {
  const c = esc(codice || 'nome.cognome');
  return `<ol class="passi">
      <li>Apri <b>console.firebase.google.com</b> con l'account Google con cui gestisci Firebase.</li>
      <li>Entra nel progetto <b>Rapportino Cantiere</b>.</li>
      <li>Nel menu a sinistra: <b>Authentication</b> → scheda <b>Utenti</b>.</li>
      <li>Nella ricerca scrivi <b>${c}</b>: trovi la riga <b>${c}@rapportino.invalid</b>.</li>
      <li>Clicca i <b>tre puntini ⋮</b> a destra di quella riga → <b>Elimina account</b> → conferma.</li>
      <li>Torna qui e crea di nuovo l'utente con il nome giusto (maiuscole o minuscole non contano).</li>
      <li>Manda il <b>nuovo PIN</b> all'operaio con il tasto WhatsApp.</li>
    </ol>
    <p class="aiuto">Perché: quando elimini un utente l'app cancella solo la sua scheda; la sua "chiave di accesso" resta in Firebase e tiene occupato il nome
      finché non la cancelli dalla console. Se avevi creato un nome di ripiego (es. con una lettera in meno), eliminalo qui e poi anche dalla console, allo stesso modo.</p>`;
}
// Esempio completo (nome inventato: nel codice pubblico non vanno nomi veri di dipendenti)
const ESEMPIO_NOME_OCCUPATO = `<h4>Esempio completo</h4>
  <p><b>Cosa è successo:</b> hai creato l'utente <b>Mario Rosi</b> (cognome sbagliato) e l'hai eliminato. Poi hai creato <b>MARIO ROSSI</b> in stampatello
    e hai eliminato anche questo. Ora, creando <b>Mario Rossi</b>, l'app dice che il nome esiste già, e per farlo entrare hai creato <b>Mario Ross</b> come ripiego.</p>
  <p><b>Chiavi rimaste occupate:</b> <b>mario.rosi</b> (il primo) e <b>mario.rossi</b> (quello in stampatello: maiuscole e minuscole danno lo stesso codice).</p>
  <ol class="passi">
    <li>Apri <b>console.firebase.google.com</b> → progetto <b>Rapportino Cantiere</b> → <b>Authentication</b> → <b>Utenti</b>.</li>
    <li>Cerca <b>mario.rosi</b> → tre puntini ⋮ → <b>Elimina account</b> → conferma.</li>
    <li>Cerca <b>mario.rossi</b> → tre puntini ⋮ → <b>Elimina account</b> → conferma.</li>
    <li>Torna nell'app, area sviluppatore → <b>Utenti</b>: <b>elimina</b> "Mario Ross".</li>
    <li>Crea di nuovo l'utente <b>Mario Rossi</b> con un PIN di 6 cifre e il ruolo giusto: ora l'app lo accetta.</li>
    <li>Con il tasto <b>WhatsApp</b> della sua riga mandagli nome e nuovo PIN.</li>
    <li>Torna nella console e cancella anche <b>mario.ross</b> (il ripiego), come al passo 2.</li>
  </ol>`;
$('guidaNomeOccupatoTesto').innerHTML = guidaNomeOccupato() + ESEMPIO_NOME_OCCUPATO;

// Il nuovo account si crea con una seconda connessione "usa e getta", così il responsabile resta collegato
$('formUtente').addEventListener('submit', async e => {
  e.preventDefault();
  const nome = $('nuNome').value.trim();
  const codice = normCodice(nome);
  const password = $('nuPassword').value.trim();
  const ruolo = $('nuRuolo').value;
  if (!codiceValido(codice)) { avviso('Scrivi nome e cognome (almeno 2 lettere)', 'errore'); return; }
  if (!/^\d{6}$/.test(password)) { avviso('Il PIN deve essere di 6 cifre', 'errore'); return; }
  $('btnCreaUtente').disabled = true;
  let app2;
  try {
    app2 = initializeApp(config, `nuovo-utente-${Date.now()}`);
    const auth2 = initializeAuth(app2, { persistence: inMemoryPersistence });
    if (EMULATORE) connectAuthEmulator(auth2, 'http://127.0.0.1:9099', { disableWarnings: true });
    const cred = await createUserWithEmailAndPassword(auth2, emailDi(codice), password);
    await setDoc(doc(db, 'utenti', cred.user.uid), { nome, codice, ruolo, attivo: true, creatoIl: serverTimestamp(), creatoDa: stato.utente.nome });
    await setDoc(doc(db, 'accessi', cred.user.uid), { pin: password, aggiornatoIl: serverTimestamp(), aggiornatoDa: stato.utente.nome });
    await signOut(auth2);
    $('formUtente').reset();
    await finestra('Utente creato', `<p><b>${esc(nome)}</b> può entrare con:</p><p>Nome e cognome: <b>${esc(nome)}</b><br>PIN: <b>${esc(password)}</b></p><p>Comunicaglieli di persona.</p>`);
  } catch (err) {
    // nome già usato (anche da un utente eliminato): i passaggi per liberarlo, con il codice giusto già scritto
    if (/email-already-in-use/.test(err?.code || '')) {
      await finestra('Questo nome è già occupato', `<p>Esiste già una chiave di accesso per <b>${esc(nome)}</b> (codice <b>${esc(codice)}</b>), anche se l'utente è stato eliminato.</p>
        <p>Per riusare questo nome:</p>${guidaNomeOccupato(codice)}`);
      return;
    }
    avviso(messaggioErrore(err), 'errore');
  } finally {
    if (app2) deleteApp(app2).catch(() => {});
    $('btnCreaUtente').disabled = false;
  }
});

// ---------------------------------------------------------------- area sviluppatore (ingresso nascosto)
// 5 tocchi sul simbolo GC in fondo alla pagina + PIN. Per tutti gli altri il simbolo non fa nulla.
// Il PIN è salvato come impronta (SHA-256 con sale) in config/sviluppatore, leggibile solo dallo sviluppatore.
// La vera protezione resta nelle regole del database (solo il profilo sviluppatore può modificare elenchi e utenti).
let tocchiMarchio = [], pinSbagliati = 0, pinBloccatoFino = 0, ingressoSviluppatore = false;
async function impronta(pin, sale) {
  const b = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(`${sale}:${pin}`));
  return [...new Uint8Array(b)].map(x => x.toString(16).padStart(2, '0')).join('');
}
async function chiediPin(titolo, testo) {
  const scelta = finestra(titolo, `<p>${testo}</p><input id="campoPin" class="campo-pin" type="password" inputmode="numeric" autocomplete="off" maxlength="12">`,
    [{ testo: 'Annulla', valore: false }, { testo: 'Conferma', valore: true, primario: true }]);
  const campo = $('campoPin');
  campo.focus();
  campo.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); $('finestraBottoni').lastChild.click(); } };
  return (await scelta) ? campo.value.trim() : null;
}
async function nuovoPin(primaVolta) {
  const p1 = await chiediPin(primaVolta ? 'Crea il PIN' : 'Nuovo PIN',
    `${primaVolta ? 'Primo ingresso nell\'area sviluppatore. ' : ''}Scegli un PIN da 4 a 12 cifre.`);
  if (p1 === null) return false;
  if (!/^\d{4,12}$/.test(p1)) { avviso('Il PIN deve avere da 4 a 12 cifre', 'errore'); return false; }
  const p2 = await chiediPin('Ripeti il PIN', 'Scrivi di nuovo lo stesso PIN.');
  if (p2 === null) return false;
  if (p1 !== p2) { avviso('I due PIN non sono uguali: riprova', 'errore'); return false; }
  const sale = [...crypto.getRandomValues(new Uint8Array(16))].map(x => x.toString(16).padStart(2, '0')).join('');
  await setDoc(doc(db, 'config', 'sviluppatore'), { pinImpronta: await impronta(p1, sale), sale, impostatoIl: serverTimestamp() });
  avviso('PIN salvato', 'ok');
  return true;
}
async function apriAreaSviluppatore() {
  if (!stato.utente?.sviluppatore) return;
  if (stato.areaAperta) { mostraVista('gestione'); return; }
  if (Date.now() < pinBloccatoFino) { avviso('Troppi PIN errati: riprova tra qualche minuto', 'errore'); return; }
  try {
    const snap = await getDoc(doc(db, 'config', 'sviluppatore'));
    const cfg = snap.exists() ? snap.data() : null;
    if (!cfg?.pinImpronta) {
      if (!await nuovoPin(true)) return;
    } else {
      const pin = await chiediPin('Area sviluppatore', 'Inserisci il PIN.');
      if (pin === null) return;
      if (await impronta(pin, cfg.sale) !== cfg.pinImpronta) {
        if (++pinSbagliati >= 5) { pinSbagliati = 0; pinBloccatoFino = Date.now() + 5 * 60 * 1000; avviso('PIN errato 5 volte: riprova tra 5 minuti', 'errore'); }
        else avviso('PIN errato', 'errore');
        return;
      }
    }
  } catch (err) { avviso(messaggioErrore(err), 'errore'); return; }
  pinSbagliati = 0;
  stato.areaAperta = true;
  document.querySelector('.scheda-btn[data-vista="gestione"]').hidden = false;
  mostraVista('gestione');
}
const cinqueTocchi = azione => () => {
  const ora = Date.now();
  tocchiMarchio = tocchiMarchio.filter(t => ora - t < 4000).concat(ora);
  if (tocchiMarchio.length >= 5) { tocchiMarchio = []; azione(); }
};
$('marchioGC').addEventListener('click', cinqueTocchi(apriAreaSviluppatore));
// Schermata di accesso: 5 tocchi segnano "accesso sviluppatore" (si vede nel sottotitolo); altri 5 lo annullano.
// Si entra con codice e password, poi l'app chiede il PIN (solo se il profilo è quello dello sviluppatore).
$('marchioAccesso').addEventListener('click', cinqueTocchi(() => {
  ingressoSviluppatore = !ingressoSviluppatore;
  $('sottotitoloAccesso').textContent = ingressoSviluppatore ? 'Accesso sviluppatore' : 'Mod. 22.03 digitale';
  if (ingressoSviluppatore) $('loginCodice').focus();
}));
$('btnCambiaPin').onclick = () => nuovoPin(false).catch(err => avviso(messaggioErrore(err), 'errore'));
$('btnChiudiArea').onclick = () => {
  stato.areaAperta = false;
  document.querySelector('.scheda-btn[data-vista="gestione"]').hidden = true;
  mostraVista('arrivati');
};

// Solo per le prove automatiche con il simulatore: cartella finta e lettura diretta (per verificare le regole)
if (EMULATORE) {
  window.__prova = {
    usaCartella: async handle => { stato.handleFintoExcel = true; await CartellaExcel.useHandle(handle); cartellaPronta(); },
    leggiPromemoria: async () => getDoc(doc(db, 'config', 'promemoria')).then(() => 'letto', e => e.code),
    usaArchivio: async handle => { stato.handleFintoArchivio = true; await CartellaArchivio.useHandle(handle); archivioPronto(); },
    leggiRapportini: async () => (await getDocs(collection(db, 'rapportini'))).size,
    modificaRapportino: async (id, campi) => updateDoc(doc(db, 'rapportini', id), campi),
    scriviElenchi: async () => setDoc(doc(db, 'elenchi', 'automezzi'), { voci: ['PROVA'] }).then(() => 'scritto', e => e.code),
    modificaUtente: async uid => updateDoc(doc(db, 'utenti', uid), { attivo: false }).then(() => 'scritto', e => e.code),
    leggiPin: async () => getDocs(collection(db, 'accessi')).then(s => 'letti ' + s.size, e => e.code),
    testata: (pagina, t) => testataModulo(pagina, t),
    oreProposte: r => bloccoIniziale(r).ore.t1,
    blocchiProposti: r => blocchiIniziali(r)
  };
}
