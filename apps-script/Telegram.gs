// ============================================================
//  TELEGRAM: manda il programma dei viaggi di un giorno a una
//  persona, tramite un bot Telegram.
//
//  Come parte l'invio:
//    - in automatico: ogni 5 minuti il foglio guarda la cella
//      "Invia programma Telegram del" nel foglio PARAMETRI.
//      Se c'è una data, manda il programma di quel giorno e
//      svuota la cella. La data la scrive chi crea i viaggi.
//    - a mano: menu 🚛 Priamus > 📨 Telegram > Invia il programma…
//
//  Il messaggio ha lo stesso formato dei programmi scritti a mano:
//    Viaggi lunedì 21 dicembre
//
//    Di Muzio Davide · Volvo 540
//    7 Pozzilli
//    7 Ostia
//
//  Token del bot e destinatario NON stanno nel codice (il
//  repository GitHub è pubblico): si inseriscono dal menu e
//  finiscono nelle Proprietà script (TELEGRAM_TOKEN, TELEGRAM_CHAT_ID).
//
//  Menu: 🚛 Priamus > 📨 Telegram
// ============================================================

const TG_TZ = "Europe/Rome";
const TG_FUNZIONE = "TELEGRAM_CONTROLLA";
const TG_MINUTI = 5;                                   // ogni quanti minuti guarda la cella segnale
const TG_PARAMETRO = "Invia programma Telegram del";   // nome della riga in PARAMETRI (colonna A)
const TG_RIGHE = 3000;                                 // righe recenti di REGISTRO_VIAGGI da leggere
const TG_MAX = 3800;                                   // un messaggio Telegram tiene 4096 caratteri

// ------------------------------------------------------------
//  MENU
// ------------------------------------------------------------

/** Menu: salva il token del bot nelle Proprietà script e lo prova. */
function TELEGRAM_BOT() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt("Telegram · bot",
    "Incolla il token che ti ha dato @BotFather (es. 123456789:AA…):", ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK || !r.getResponseText().trim()) return;
  PropertiesService.getScriptProperties().setProperty("TELEGRAM_TOKEN", r.getResponseText().trim());
  try {
    const io = tgChiama_("getMe", {});
    ui.alert("Bot collegato ✅  (@" + io.username + ")\n\n" +
      "Ora la persona che deve ricevere il programma apre il bot su Telegram e preme \"Avvia\".\n" +
      "Poi usa il menu \"2. Scegli chi lo riceve\".");
  } catch (e) {
    ui.alert("Token salvato, ma Telegram non lo riconosce:\n\n" + e.message +
      "\n\nControlla di averlo copiato tutto e reinseriscilo.");
  }
}

/** Menu: trova chi ha scritto al bot e lo salva come destinatario. */
function TELEGRAM_DESTINATARIO() {
  const ui = SpreadsheetApp.getUi();
  let agg;
  try {
    agg = tgChiama_("getUpdates", { limit: 100 });
  } catch (e) {
    ui.alert("Non riesco a leggere i messaggi del bot:\n\n" + e.message);
    return;
  }
  // chat da cui è arrivato un messaggio, la più recente per prima
  const chat = [], viste = {};
  for (let i = agg.length - 1; i >= 0; i--) {
    const m = agg[i].message || agg[i].edited_message || agg[i].my_chat_member;
    if (!m || !m.chat || viste[m.chat.id]) continue;
    viste[m.chat.id] = true;
    chat.push({ id: m.chat.id, nome: tgNomeChat_(m.chat) });
  }
  if (!chat.length) {
    ui.alert("Nessuno ha ancora scritto al bot.\n\n" +
      "Chi deve ricevere il programma deve aprire il bot su Telegram, premere \"Avvia\" " +
      "e scrivere un messaggio qualsiasi. Poi riprova.");
    return;
  }
  let scelta = chat[0];
  if (chat.length > 1) {
    const elenco = chat.map((c, i) => (i + 1) + ") " + c.nome).join("\n");
    const r = ui.prompt("Telegram · chi lo riceve",
      "Hanno scritto al bot:\n\n" + elenco + "\n\nScrivi il numero della persona giusta:", ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    const n = parseInt(r.getResponseText(), 10);
    if (!(n >= 1 && n <= chat.length)) { ui.alert("Numero non valido."); return; }
    scelta = chat[n - 1];
  } else {
    const ok = ui.alert("Telegram · chi lo riceve",
      "Il programma verrà mandato a:\n\n" + scelta.nome + "\n\nVa bene?", ui.ButtonSet.YES_NO);
    if (ok !== ui.Button.YES) return;
  }
  const props = PropertiesService.getScriptProperties();
  props.setProperty("TELEGRAM_CHAT_ID", String(scelta.id));
  props.setProperty("TELEGRAM_CHAT_NOME", scelta.nome);
  try {
    tgManda_("✅ Collegamento riuscito: da adesso il programma dei viaggi Priamus arriva qui.");
    ui.alert("Destinatario salvato ✅\n\nA " + scelta.nome + " è arrivato un messaggio di prova.\n" +
      "Ora usa \"3. Attiva l'invio automatico\".");
  } catch (e) {
    ui.alert("Destinatario salvato, ma il messaggio di prova non è partito:\n\n" + e.message);
  }
}

/** Menu: accende il controllo ogni 5 minuti della cella segnale. */
function TELEGRAM_ATTIVA() {
  tgTogliTrigger_();
  const riga = tgRigaSegnale_(true);
  ScriptApp.newTrigger(TG_FUNZIONE).timeBased().everyMinutes(TG_MINUTI).create();
  SpreadsheetApp.getUi().alert("Invio automatico attivato ✅\n\n" +
    "Quando nella cella PARAMETRI!B" + riga + " (\"" + TG_PARAMETRO + "\") compare una data, " +
    "entro " + TG_MINUTI + " minuti il programma di quel giorno parte su Telegram e la cella si svuota.");
}

/** Menu: spegne l'invio automatico. */
function TELEGRAM_DISATTIVA() {
  const n = tgTogliTrigger_();
  SpreadsheetApp.getUi().alert(n ? "Invio automatico disattivato." : "L'invio automatico non era attivo.");
}

/** Menu: manda subito il programma di un giorno scelto. */
function TELEGRAM_INVIA() {
  const ui = SpreadsheetApp.getUi();
  const domani = Utilities.formatDate(new Date(Date.now() + 24 * 3600 * 1000), TG_TZ, "dd/MM/yyyy");
  const r = ui.prompt("Telegram · invia il programma",
    "Di quale giorno? (gg/mm/aaaa)\nLascia vuoto per domani, " + domani + ".", ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const giorno = tgGiorno_(r.getResponseText().trim() || domani);
  if (!giorno) { ui.alert("Data non valida: scrivila come 21/12/2026."); return; }
  try {
    const n = tgInviaProgramma_(giorno);
    ui.alert(n ? "Programma mandato ✅  (" + n + " viaggi)" : "Nessun viaggio trovato per quel giorno: non ho mandato niente.");
  } catch (e) {
    ui.alert("Invio non riuscito:\n\n" + e.message);
  }
}

// ------------------------------------------------------------
//  AUTOMATICO
// ------------------------------------------------------------

/** Lanciata dal trigger: se la cella segnale ha una data, manda il programma. */
function TELEGRAM_CONTROLLA() {
  const riga = tgRigaSegnale_(false);
  if (!riga) return;
  const cella = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("PARAMETRI").getRange(riga, 2);
  const giorno = tgGiorno_(cella.getValue());
  if (!giorno) return;                                   // vuota, o un vecchio messaggio di errore

  const blocco = LockService.getScriptLock();
  if (!blocco.tryLock(1000)) return;                     // un altro giro lo sta già mandando
  try {
    if (!tgGiorno_(cella.getValue())) return;
    const n = tgInviaProgramma_(giorno);
    cella.setNumberFormat("@").setValue(n ? "" : "Nessun viaggio il " + tgLeggibile_(giorno));
  } catch (e) {
    cella.setNumberFormat("@").setValue("ERRORE: " + e.message);   // testo: non viene riprovato all'infinito
  } finally {
    blocco.releaseLock();
  }
}

// ------------------------------------------------------------
//  COSTRUZIONE DEL MESSAGGIO
// ------------------------------------------------------------

/** Manda il programma del giorno (yyyy-MM-dd). Restituisce il numero di viaggi mandati. */
function tgInviaProgramma_(giorno) {
  const p = tgProgramma_(giorno);
  if (!p.viaggi) return 0;
  tgSpezza_(p.testo).forEach(pezzo => tgManda_(pezzo));
  return p.viaggi;
}

/** Legge REGISTRO_VIAGGI e prepara il testo del giorno. */
function tgProgramma_(giorno) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const camion = {};                                     // targa -> modello
  const an = ss.getSheetByName("ANAGRAFICA_MEZZI");
  if (an && an.getLastRow() > 1) {
    an.getRange(2, 1, an.getLastRow() - 1, 4).getValues().forEach(r => {
      const t = String(r[1] || "").trim();
      if (t) camion[t] = String(r[3] || "").trim() || t;
    });
  }
  const rimorchi = {};                                   // targa rimorchio -> nome (7, V.10, P.2)
  const ar = ss.getSheetByName("ANAGRAFICA_RIMORCHI");
  if (ar && ar.getLastRow() > 1) {
    ar.getRange(2, 1, ar.getLastRow() - 1, 2).getValues().forEach(r => {
      const t = String(r[0] || "").trim();
      if (t) rimorchi[t] = String(r[1] || "").trim() || t;
    });
  }

  const sh = ss.getSheetByName("REGISTRO_VIAGGI");
  const ultima = tgUltimaRiga_(sh);
  const da = Math.max(2, ultima - TG_RIGHE + 1);
  const righe = ultima >= 2 ? sh.getRange(da, 1, ultima - da + 1, 19).getValues() : [];
  return tgTesto_(giorno, righe, camion, rimorchi);
}

/** Dal contenuto delle righe (colonne A:S) al testo del messaggio. Non tocca il foglio. */
function tgTesto_(giorno, righe, camion, rimorchi) {
  const gruppi = [], indice = {};
  let viaggi = 0;
  righe.forEach(r => {
    if (tgGiorno_(r[1]) !== giorno) return;
    if (String(r[0] || "").indexOf("extra-") === 0) return;        // i carichi extra non sono viaggi del programma
    const autista = String(r[2] || "").trim() || "(senza autista)";
    const targa = String(r[4] || "").trim();
    const chiave = autista + "|" + targa;
    if (!(chiave in indice)) {
      indice[chiave] = gruppi.length;
      gruppi.push({ titolo: tgNome_(autista) + (targa ? " · " + (camion[targa] || targa) : ""), righe: [] });
    }
    const rim = String(r[10] || "").trim();
    const tratta = String(r[18] || "").trim() || (String(r[8] || "") + " → " + String(r[9] || ""));
    const nota = String(r[17] || "").trim();
    gruppi[indice[chiave]].righe.push(
      [rim ? (rimorchi[rim] || rim) : "", tratta, nota ? "(" + nota + ")" : ""].filter(x => x).join(" "));
    viaggi++;
  });

  const blocchi = gruppi.map(g => g.titolo + "\n" + g.righe.join("\n"));
  const testo = "Viaggi " + tgLeggibile_(giorno) + "\n\n" + blocchi.join("\n\n");
  return { viaggi: viaggi, testo: testo };
}

/** "DI MUZIO DAVIDE" -> "Di Muzio Davide", "D'ONOFRIO GIAMPIERO" -> "D'Onofrio Giampiero". */
function tgNome_(nome) {
  return String(nome).toLowerCase().replace(/(^|[\s'’-])([a-zà-ú])/g, (m, a, b) => a + b.toUpperCase());
}

/** "2026-12-21" -> "lunedì 21 dicembre". */
function tgLeggibile_(giorno) {
  const p = giorno.split("-").map(Number);
  const d = new Date(p[0], p[1] - 1, p[2], 12);
  const giorni = ["domenica", "lunedì", "martedì", "mercoledì", "giovedì", "venerdì", "sabato"];
  const mesi = ["gennaio", "febbraio", "marzo", "aprile", "maggio", "giugno", "luglio", "agosto",
                "settembre", "ottobre", "novembre", "dicembre"];
  return giorni[d.getDay()] + " " + p[2] + " " + mesi[p[1] - 1];
}

/** Data del foglio (Date, "21/12/2026" o numero seriale) -> "yyyy-MM-dd". Altro -> "". */
function tgGiorno_(v) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, TG_TZ, "yyyy-MM-dd");
  if (typeof v === "number" && v > 40000 && v < 80000) {            // seriale di Sheets (giorni dal 30/12/1899)
    const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
    return d.toISOString().slice(0, 10);
  }
  const m = String(v || "").trim().match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if (!m) return "";
  const g = Number(m[1]), me = Number(m[2]);
  if (g < 1 || g > 31 || me < 1 || me > 12) return "";
  return m[3] + "-" + ("0" + me).slice(-2) + "-" + ("0" + g).slice(-2);
}

/** Divide un testo lungo in più messaggi, senza spezzare il blocco di un autista. */
function tgSpezza_(testo) {
  if (testo.length <= TG_MAX) return [testo];
  const pezzi = [];
  let corrente = "";
  testo.split("\n\n").forEach(b => {
    if (corrente && (corrente + "\n\n" + b).length > TG_MAX) { pezzi.push(corrente); corrente = b; }
    else corrente = corrente ? corrente + "\n\n" + b : b;
  });
  if (corrente) pezzi.push(corrente);
  return pezzi;
}

// ------------------------------------------------------------
//  TELEGRAM
// ------------------------------------------------------------

/** Manda un messaggio di testo al destinatario salvato. */
function tgManda_(testo) {
  const chat = PropertiesService.getScriptProperties().getProperty("TELEGRAM_CHAT_ID");
  if (!chat) throw new Error("Manca il destinatario: menu 📨 Telegram > 2. Scegli chi lo riceve.");
  tgChiama_("sendMessage", { chat_id: chat, text: testo, disable_web_page_preview: true });
}

/** Chiamata all'API del bot. Il token non finisce mai nei messaggi di errore. */
function tgChiama_(metodo, dati) {
  const token = PropertiesService.getScriptProperties().getProperty("TELEGRAM_TOKEN");
  if (!token) throw new Error("Manca il token del bot: menu 📨 Telegram > 1. Inserisci il token del bot.");
  let risposta;
  try {
    risposta = UrlFetchApp.fetch("https://api.telegram.org/bot" + token + "/" + metodo, {
      method: "post", contentType: "application/json", payload: JSON.stringify(dati), muteHttpExceptions: true
    });
  } catch (e) {
    throw new Error("Telegram non risponde. Riprova tra poco.");
  }
  let j = null;
  try { j = JSON.parse(risposta.getContentText()); } catch (e) { /* risposta non leggibile */ }
  if (!j || !j.ok) {
    throw new Error("Telegram ha risposto: " + (j && j.description ? j.description : "errore " + risposta.getResponseCode()));
  }
  return j.result;
}

function tgNomeChat_(chat) {
  const nome = [chat.first_name, chat.last_name].filter(x => x).join(" ") || chat.title || "";
  return (nome || "chat " + chat.id) + (chat.username ? " (@" + chat.username + ")" : "") +
         (chat.type && chat.type !== "private" ? " [gruppo]" : "");
}

// ------------------------------------------------------------
//  SUPPORTO
// ------------------------------------------------------------

/** Riga di PARAMETRI con la cella segnale. Con crea=true la aggiunge in fondo se manca. */
function tgRigaSegnale_(crea) {
  const p = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("PARAMETRI");
  if (!p) { if (crea) throw new Error("Manca il foglio PARAMETRI."); return 0; }
  const ultima = p.getLastRow();
  const nomi = ultima ? p.getRange(1, 1, ultima, 1).getValues() : [];
  for (let i = 0; i < nomi.length; i++) {
    if (String(nomi[i][0]).trim() === TG_PARAMETRO) return i + 1;
  }
  if (!crea) return 0;
  const riga = ultima + 1;
  p.getRange(riga, 1, 1, 3).setValues([[TG_PARAMETRO, "",
    "scrivi qui una data (es. 21/12/2026): entro " + TG_MINUTI +
    " minuti il programma di quel giorno parte su Telegram e la cella si svuota"]]);
  p.getRange(riga, 2).setNumberFormat("@");
  return riga;
}

/**
 * Ultima riga con un viaggio (colonna A piena). getLastRow() non va bene: le colonne
 * dei ricavi hanno formule ARRAYFORMULA che arrivano fino in fondo al foglio, e
 * getLastRow() conta anche quelle righe vuote.
 */
function tgUltimaRiga_(sh) {
  const n = sh.getLastRow();
  if (n < 2) return n;
  const id = sh.getRange(1, 1, n, 1).getValues();
  for (let i = id.length - 1; i >= 0; i--) {
    if (String(id[i][0]).trim() !== "") return i + 1;
  }
  return 0;
}

function tgTogliTrigger_() {
  let n = 0;
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === TG_FUNZIONE) { ScriptApp.deleteTrigger(t); n++; }
  });
  return n;
}
