# Prenotazione Quiz Privatisti: analisi, interventi realizzati e piano di miglioramento

**File:** `PRENOTAZIONE_QUIZ_PRIVATI.xlsm` (all'inizio `PRENOTAZIONE_QUIZ_PRIVATI_26_04_21.xlsm`, ≈ 900 KB; ≈ 700 KB dopo gli interventi)
**Data dell'analisi:** 26/11/2026 · **Ultimo aggiornamento:** 29/11/2026
**Ambito:** struttura del file, dati, macro VBA, interfaccia (UI/UX), prestazioni, sicurezza e privacy

> Il report contiene solo dati aggregati: nomi, telefoni, email e marche operative dei candidati non sono riportati.

---

## Indice

**Parte A — Interventi realizzati (26–28/11/2026)**
- [A.1 Riepilogo degli interventi](#a1-riepilogo-degli-interventi)
- [A.2 Decisioni dell'ufficio](#a2-decisioni-dellufficio)
- [A.3 Com'è fatto ora il file](#a3-comè-fatto-ora-il-file)
- [A.4 Guida operativa](#a4-guida-operativa)
- [A.5 Controlli automatici](#a5-controlli-automatici)
- [A.6 Il file prima e dopo](#a6-il-file-prima-e-dopo)
- [A.7 Correzioni all'analisi iniziale](#a7-correzioni-allanalisi-iniziale)
- [A.8 Punti aperti](#a8-punti-aperti)
- [A.9 Reinstallare o ripristinare le macro](#a9-reinstallare-o-ripristinare-le-macro)
- [A.10 Diario delle modifiche](#a10-diario-delle-modifiche)
- [A.11 Evoluzione futura: documenti e mockup](#a11-evoluzione-futura-documenti-e-mockup)

**Parte B — Analisi iniziale e piano**
1. [Sintesi](#1-sintesi)
2. [Com'era fatto il file](#2-comera-fatto-il-file)
3. [Problemi critici sui dati (con prove)](#3-problemi-critici-sui-dati-con-prove)
4. [Analisi delle macro VBA](#4-analisi-delle-macro-vba)
5. [Struttura e modello dei dati](#5-struttura-e-modello-dei-dati)
6. [Analisi UI/UX](#6-analisi-uiux)
7. [Prestazioni e manutenibilità](#7-prestazioni-e-manutenibilità)
8. [Sicurezza, privacy e GDPR](#8-sicurezza-privacy-e-gdpr)
9. [Statistiche d'uso](#9-statistiche-duso)
10. [Tabella delle criticità](#10-tabella-delle-criticità)
11. [Piano di miglioramento per fasi](#11-piano-di-miglioramento-per-fasi)
12. [Riprogettazione dell'interfaccia (wireframe)](#12-riprogettazione-dellinterfaccia-wireframe)
13. [Codice VBA di riferimento](#13-codice-vba-di-riferimento)
14. [Test di collaudo](#14-test-di-collaudo)
15. [Indicatori di successo](#15-indicatori-di-successo)
16. [Evoluzione a lungo termine](#16-evoluzione-a-lungo-termine)
17. [Appendici](#17-appendici)

---

# PARTE A — Interventi realizzati dal 26 al 28/11/2026

Questa parte descrive **com'è il file adesso** e come si usa. Gli interventi 1–15 sono del 26/11, i 16–27 del 27/11, i 28–34 del 28/11, i 35–41 del 29/11 (dettaglio in A.10). Le valutazioni per una futura migrazione sono in A.11. La Parte B, più sotto, è l'analisi iniziale del 26/11 mattina: descrive il file com'era prima degli interventi e resta come documentazione.

## A.1 Riepilogo degli interventi

| # | Intervento | Esito | File |
|---|---|---|---|
| 1 | Date esame di gennaio 2027: colonna D del Calendario rimessa a formula e 43 prenotazioni dell'elenco corrette | ✅ Verificato sul file | `CorreggiDateGennaio2027.bas` (usato, rimosso) |
| 2 | Data di prenotazione scritta dalla macro al momento dell'archiviazione (prima era ferma al 07/08/2026) | ✅ | `ArchiviaPrenotazione.bas` |
| 3 | Archiviazione con controlli: marca, campi obbligatori, telefono, email, data, doppioni; solo valori; operatore e ora di inserimento (colonne I–J) | ✅ | `ArchiviaPrenotazione.bas` |
| 4 | Conservazione a 18 mesi: 4.800 prenotazioni eliminate (tutte le 515 con `=OGGI()` comprese), 443 cognomi tolti dal Calendario, foglio *Registro pulizie* | ✅ Verificato | `PulisciStorico18Mesi.bas` (ogni mese) |
| 5 | Telefoni salvati come testo, senza avviso "numero come testo" | ✅ | `ConvertiTelefoniInTesto.bas` (usato, rimosso) |
| 6 | Eliminata la funzione autoscuole, mai usata: 3 fogli, 2 macro, pulsante, menu a tendina, nomi e collegamenti a file esterni | ✅ Verificato | `RimuoviAutoscuole.bas` (usato, rimosso) |
| 7 | Rimosse le 12 macro inutilizzate (Modulo1–Modulo5) | ✅ Verificato | — |
| 8 | "Prenota Candidato" resa sicura | ✅ poi superata dal punto 9 e rimossa | `PrenotaCandidato.bas` (non più usato) |
| 9 | **Modulo "Nuova prenotazione"**: ricerca dei candidati già presenti, sole sedute e turni con posti liberi, postazione assegnata in automatico | ✅ | `frmPrenotazione_codice.txt`, `GestionePrenotazioni.bas` |
| 10 | **Finestra "Cerca / Sposta / Annulla"** con *Registro operazioni* | ✅ Verificato | `frmRicerca_codice.txt`, `GestionePrenotazioni.bas` |
| 11 | **Foglio Impostazioni**: prefisso della marca, posti, regole sulle prove, conservazione | ✅ Verificato | `Impostazioni.bas` |
| 12 | **Controllo prove di teoria**: almeno 1 mese e 1 giorno tra due prove, avviso oltre 2 prove per pratica (reso esatto dal punto 17) | ✅ | `GestionePrenotazioni.bas`, `ArchiviaPrenotazione.bas` |
| 13 | **Postazioni ridotte a 4** (le 5–10 non erano mai state usate) e colonna **Posti** (3 o 4 per seduta) | ✅ Verificato | `RiorganizzaPostazioni.bas` (usato, rimosso) |
| 14 | Pulsanti **Nuova seduta** e **Posti seduta**, macro **EliminaSeduta** | ✅ | `GestionePrenotazioni.bas` |
| 15 | Tolto il pulsante "Prenota Candidato", **Maschera nascosta** (resta come appoggio del modulo guidato) | ✅ | `NascondiMaschera.bas` (usato, rimosso) |
| 16 | **Email seduta**: indirizzi dei candidati di una seduta pronti per il Ccn, scelta delle fasce orarie, avviso per chi non ha email, oggetto e testo dalle Impostazioni, registrazione dell'invio | ✅ Fatto | `EmailSeduta.bas`, `frmEmail_codice.txt`, `Impostazioni.bas` |
| 17 | **Validità della pratica**: nuovo campo "Registrazione pratica" nel modulo (colonna K dell'elenco); le prove devono cadere entro registrazione + 6 mesi, al massimo 2 per pratica | ✅ Fatto | `GestionePrenotazioni.bas`, `ArchiviaPrenotazione.bas`, `frmPrenotazione_codice.txt` |
| 18 | Liste delle finestre con intestazioni di colonna allineate e colonna "Reg. pratica"; "Mostra nel Calendario/nell'elenco" apre il foglio dalla colonna A con la cella selezionata | ✅ Fatto | `frmPrenotazione_codice.txt`, `frmRicerca_codice.txt` |
| 19 | **Foglio Home**: prossime sedute con posti, prenotati, liberi, riempimento, stato dell'email e link al Calendario; indicatori e avvisi (email da inviare, calendario da estendere, pulizia mensile); il file si apre su Home | ✅ Fatto | `Home.bas`, `QuestaCartellaDiLavoro_codice.txt` |
| 20 | **Modifica dati** di una prenotazione dalla finestra Cerca (cognome, nome, telefono, email, marca, registrazione pratica), con controlli, aggiornamento del Calendario e Registro operazioni | ✅ Fatto | `ModificaPrenotazione.bas`, `frmModifica_codice.txt`, `frmRicerca_codice.txt` |
| 21 | **Backup automatico**: una copia al giorno all'apertura del file, nella cartella Backup (o quella delle Impostazioni), si tengono le ultime 15; `BackupOra` per una copia immediata | ✅ Fatto | `Backup.bas`, `QuestaCartellaDiLavoro_codice.txt` |
| 22 | Intestazioni "Elenco postazioni" del Calendario unite e centrate su G–J in tutte le sedute (le nuove le copiano) | ✅ Fatto | `UnisciIntestazioni.bas` (usato, rimosso) |
| 23 | Correzione: date del Registro operazioni scritte come testo (Excel scambiava giorno e mese con giorni ≤ 12); Calendario letto dalla riga 7 | ✅ Fatto | `GestionePrenotazioni.bas` |
| 24 | **Verifica dati**: confronto automatico Calendario/elenco sulle sedute future (cognomi senza prenotazione, prenotazioni non nel Calendario, nomi scritti in modo diverso), foglio "Verifica" con i link e avviso sulla Home | ✅ Fatto | `Verifica.bas`, `Home.bas` |
| 25 | **Protezione dei fogli** senza password: si modificano solo da pulsanti e finestre; nelle Impostazioni resta libera la colonna B; `SbloccaFogli` per correzioni a mano | ✅ Fatto | `Protezione.bas`, `QuestaCartellaDiLavoro_codice.txt` |
| 26 | **Foglio Istruzioni**: guida rapida nel file, con voce "Istruzioni" nella barra laterale della Home e "Torna alla Home" (aggiornata il 28/11 con Settimana, Sedute aperte e nuove finestre) | ✅ Fatto | `Istruzioni.bas` |
| 27 | **Prima data utile** nel modulo di prenotazione: prima seduta con posto libero che rispetta intervallo tra prove e scadenza della pratica, con pulsante "Usa questa data" | ✅ Fatto | `PrimaData.bas`, `frmPrenotazione_codice.txt` |
| 28 | **Numero di versione** delle macro sulla Home ("Versione macro: 28/11/2026"); Alt+F8 › InfoVersione per le note | ✅ Fatto | `Versione.bas`, `Home.bas` |
| 29 | **Nuova Home in stile app** (dal mockup): barra laterale blu con navigazione, 4 riquadri, tabella a scheda con badge e barre, pannelli Avvisi e Azioni rapide, pulsante "Nuova prenotazione". Ritocchi: barra laterale più larga, % leggibile sulla barra, stato email accorciato, "Apri" allineato | ✅ Fatto | `Home.bas` |
| 30 | **Foglio Settimana** (si ridisegna ogni volta che lo si apre): le sedute di una settimana a schede (turni × postazioni), posti liberi tratteggiati in verde, frecce settimana precedente/successiva, "Oggi", stampa; clic su un posto libero apre "Nuova prenotazione" con seduta, turno e postazione già scelti; clic su un nome porta alla cella del Calendario. Il pulsante "Calendario" della Home apre questo foglio | ✅ Fatto | `Settimana.bas`, `QuestaCartellaDiLavoro_codice.txt` |
| 31 | **Finestra "Nuova prenotazione" ridisegnata**: due pannelli bianchi (1. Candidato, 2. Dati della prenotazione), riquadro azzurro con la prima data utile, turni come pulsanti con i posti liberi (blu quando scelti, disattivati se completi), pulsante "+ Nuovo candidato", "Prenota" in evidenza. Stessi controlli di prima | ✅ Fatto | `frmPrenotazione_codice.txt` |
| 32 | **Foglio Sedute aperte**: in un'unica tabella tutte le sedute future con almeno un posto libero (data, posti liberi su totale, turni con i posti liberi, stato email); clic su un turno con posti liberi per prenotare, "Settimana >" per vedere la settimana. Si aggiorna ogni volta che lo si apre. Pulsante "Sedute aperte" nella Home e nel foglio Settimana; pulsante **"Cerca"** nei fogli Settimana e Sedute aperte (dopo la finestra il foglio si ridisegna) | ✅ Fatto | `SeduteAperte.bas`, `Settimana.bas`, `Home.bas`, `QuestaCartellaDiLavoro_codice.txt` |
| 33 | **Data pratica proposta**: in "Nuova prenotazione" il campo Registrazione pratica parte con la data di oggi (anche dopo "+ Nuovo candidato"); scegliendo un candidato dalla lista prende la sua data | ✅ Fatto | `frmPrenotazione_codice.txt` |
| 34 | **Finestre Cerca, Modifica ed Email ridisegnate** nello stile di "Nuova prenotazione": sfondo grigio chiaro, pannelli bianchi, titoli blu, campi piatti, pulsante principale blu, "Annulla prenotazione" in rosso; stessa logica di prima | ✅ Fatto | `frmRicerca_codice.txt`, `frmModifica_codice.txt`, `frmEmail_codice.txt` |
| 35 | **Più sedute insieme**: "Nuove sedute" (Home) apre una seduta sola oppure tutti i martedì e venerdì fino a una data, saltando da solo le festività nazionali (Pasquetta compresa) e i giorni di chiusura scritti nelle Impostazioni; riepilogo e conferma prima di aprire. Anche "Nuova seduta" salta i festivi nella data proposta e avvisa se la data scelta è festiva | ✅ Fatto | `Sedute.bas`, `GestionePrenotazioni.bas`, `Impostazioni.bas`, `Home.bas` |
| 36 | **Correzioni dal foglio Verifica**: accanto a ogni incongruenza due correzioni con un clic (nome diverso: correggi Calendario o elenco; senza prenotazione: completa la prenotazione o libera il posto; non nel Calendario: mettilo nel primo posto libero o annulla la prenotazione). Chiedono conferma, controllano che i dati non siano cambiati, scrivono nel Registro operazioni e ripetono la verifica | ✅ Fatto | `Verifica.bas`, `GestionePrenotazioni.bas`, `QuestaCartellaDiLavoro_codice.txt` |
| 37 | **Promemoria email**: se mancano 3 giorni o meno a una seduta con candidati e l'email non è partita, la Home lo scrive in rosso in cima agli Avvisi (giorni regolabili nelle Impostazioni); "Email" dalla Home apre già la prossima seduta da avvisare | ✅ Fatto | `Home.bas`, `EmailSeduta.bas`, `Impostazioni.bas` |
| 38 | **Pratiche in scadenza**: foglio *Scadenze* con i candidati la cui pratica scade entro 45 giorni (regolabile), con prove ancora disponibili e nessuna prova prenotata: recapiti, scadenza, giorni rimasti, prove usate, prima data utile e link "Prenota"; avviso sulla Home, pulsante in Azioni rapide e voce *Scadenze* nella barra laterale | ✅ Verificato | `Scadenze.bas`, `Impostazioni.bas`, `Home.bas`, `QuestaCartellaDiLavoro_codice.txt` |
| 39 | **Pulizia mensile proposta all'apertura**: se è da fare, il file la propone (Sì = subito, No = il giorno dopo), al massimo una volta al giorno; si spegne nelle Impostazioni | ✅ Verificato | `Avvio.bas`, `Impostazioni.bas`, `PulisciStorico18Mesi.bas`, `QuestaCartellaDiLavoro_codice.txt` |
| 40 | **File aperto da un collega**: all'apertura in sola lettura compare un avviso con il nome di chi ha il file; la Home lo ripete in rosso; prenotazioni, spostamenti, annullamenti, modifiche, sedute, email "inviata", correzioni e pulizia si fermano con un messaggio invece di fallire al salvataggio | 🔄 Installato, da provare con due PC | `Avvio.bas`, `GestionePrenotazioni.bas`, `Sedute.bas`, `ModificaPrenotazione.bas`, `EmailSeduta.bas`, `Verifica.bas`, `PulisciStorico18Mesi.bas`, `Home.bas` |
| 41 | **Elimina più sedute insieme** (Alt+F8 › `EliminaSeduteDal`): toglie tutte le sedute da una data fino in fondo al Calendario, solo se sono tutte vuote | ✅ Verificato | `Sedute.bas` |
| 42 | **Giorni di chiusura locali**: nelle Impostazioni (es. `01/12`, patrono S. Ansano) le sedute non vengono proposte; aprendo a mano una seduta in quel giorno compare un avviso "(indicato nelle Impostazioni)" | ✅ Verificato | `Sedute.bas`, `Impostazioni.bas` |
| 43 | **Modalità app**: all'apertura il file nasconde barra multifunzione e barra della formula (più spazio sul monitor 1600×900); tornano visibili passando a un altro file o chiudendo; Ctrl+Maiusc+B le mostra o le nasconde; si spegne nelle Impostazioni; all'apertura non si vede più il riquadro della cella selezionata | ✅ Verificato | `ModalitaApp.bas`, `Impostazioni.bas`, `QuestaCartellaDiLavoro_codice.txt`, `Avvio.bas` |
| 44 | **Dettaglio delle sedute aperte**: sotto la tabella del foglio *Sedute aperte* compare, per ogni seduta con posti liberi, la stessa scheda del foglio *Settimana* (cognomi per turno e postazione, posti liberi per turno); clic su "libero" = prenota quel posto, clic su un cognome = la prenotazione nel Calendario | ✅ Verificato | `SeduteAperte.bas` |
| 45 | **Verifica sempre aggiornata**: il foglio *Verifica* ripete il controllo ogni volta che lo apri (prima restava la foto del momento in cui era stato creato) | ✅ Verificato | `Verifica.bas`, `QuestaCartellaDiLavoro_codice.txt` |
| 46 | **Avviso posti in esaurimento**: se i posti liberi di tutte le sedute aperte scendono sotto la soglia delle Impostazioni (predefinita 10), la Home avvisa in rosso di aprire nuove sedute | ✅ Verificato | `Home.bas`, `Impostazioni.bas` |
| 47 | **Cognomi solo nel Calendario trovati da Cerca**: la ricerca mostra anche i cognomi delle sedute future scritti nel Calendario senza prenotazione in elenco, con nome "(solo nel Calendario)"; Sposta / Modifica / Mostra nell'elenco propongono di completare la prenotazione, Annulla libera il posto (con conferma e registro). Correzione dopo la prova: "Completa la prenotazione" ora preseleziona seduta e turno anche se la seduta è piena (il posto è già occupato da quel cognome) | ✅ Verificato (anche la correzione, installata con l'aggiornamento automatico alla versione 01/12/2026 (2)) | `GestionePrenotazioni.bas`, `frmRicerca_codice.txt`, `frmPrenotazione_codice.txt` |
| 48 | **Aggiornamento automatico delle macro da GitHub**: all'apertura (o con Alt+F8 › `AggiornaMacro`) il file controlla se c'è una versione nuova, chiede conferma, fa un backup e aggiorna moduli, finestre e *Questa_cartella_di_lavoro*; si spegne nelle Impostazioni. Prima prova (01/12): Excel si bloccava perché il codice veniva sostituito mentre le macro del file erano in esecuzione → ora la sostituzione la fa una finestra temporanea *Aggiornamento macro* che mostra tutti i passaggi e salva un registro nella cartella dei backup; il modulo si aggiorna anche da solo | ✅ Verificato (01/12: 25 file aggiornati in 15 secondi) | `Aggiornamento.bas`, `AGGIORNAMENTO.txt`, `Avvio.bas`, `Impostazioni.bas` |
| 49 | **Verifica in stile app e Istruzioni aggiornate**: il foglio *Verifica* ha intestazione, pulsanti (« Home », « Verifica di nuovo ») e tabella come gli altri fogli, senza griglia; le *Istruzioni* descrivono Scadenze, modalità app, avviso posti, dettaglio delle sedute aperte, cognomi solo nel Calendario e aggiornamento automatico, e si riscrivono da sole quando cambia la versione delle macro | ✅ Verificato (versione 01/12/2026 (3)) | `Verifica.bas`, `Istruzioni.bas`, `QuestaCartellaDiLavoro_codice.txt` |
| 50 | **Finestra di aggiornamento**: al posto della cartella di lavoro con l'elenco dei passaggi, una finestra *Aggiornamento macro* (da una cartella temporanea nascosta) con passaggi, barra di avanzamento e pulsante « Riapri il file », che salva, chiude e riapre il file con le macro nuove; se qualcosa va storto non salva e riaprendo torna la versione di prima. Alt+F8 › `ReinstallaMacro` reinstalla la versione pubblicata | ✅ Verificato (01/12: ReinstallaMacro, 25 file in 2 secondi) | `Aggiornamento.bas`, `Istruzioni.bas` |
| 51 | **Interfaccia più da app** (proposte U1, U3, U4, F5 del 01/12): linguette di Registro pulizie, Registro operazioni, Impostazioni e Verifica nascoste (si aprono dalla Home; Alt+F8 › `MostraFogliTecnici`; parametro nelle Impostazioni); tasti Ctrl+Maiusc+N / F / H; riquadri della Home cliccabili; nella Nuova prenotazione i candidati si cercano anche con 4+ cifre del telefono Dopo la prova: voce *Impostazioni* anche nella barra laterale, nota della Home con i tasti per intero (versione 01/12/2026 (6)) | ✅ Verificato | `ModalitaApp.bas`, `Home.bas`, `Impostazioni.bas`, `Verifica.bas`, `GestionePrenotazioni.bas`, `frmPrenotazione_codice.txt`, `Istruzioni.bas`, `QuestaCartellaDiLavoro_codice.txt` |
| 52 | **Email in un clic e conferme non bloccanti** (proposte F1, U2): nella finestra Email il pulsante « Apri email » apre il nuovo messaggio già compilato (Ccn, oggetto, testo) in Outlook sul web, oppure in Outlook del PC o nel programma predefinito (parametro *Email seduta: apri con*); se il link è troppo lungo restano i pulsanti Copia. Dopo prenotazione, spostamento, annullamento, modifica e posto liberato compare una fascia verde di conferma che sparisce da sola. Dopo la prova: Outlook sul web (indirizzo https://outlook.cloud.microsoft) si apre in Edge anche se il browser predefinito è Firefox (parametro *Email seduta: browser per Outlook sul web*), versione 01/12/2026 (8) Seconda prova (01/12): Edge si apre, oggetto e testo compilati ma Ccn vuoto → versione (9): indirizzi separati da virgola e copiati comunque negli appunti (Ctrl+V nel Ccn). La scheda nuova non si può evitare: decide il browser Terza prova: Outlook sul web ignora il Ccn del link anche con la virgola → versione (10): gli indirizzi non vanno più nel link (non restano nella cronologia del browser), si incollano nel Ccn con Ctrl+V. Versione (11): il messaggio si apre nella casella condivisa dell'ufficio (campo Da), parametro *Email seduta: casella mittente (condivisa)*; link provato a mano con esito positivo | ✅ Verificato (Edge, oggetto, testo, Ccn con Ctrl+V, fascia verde) | `frmEmail_codice.txt`, `Notifiche.bas`, `Impostazioni.bas`, `ArchiviaPrenotazione.bas`, `GestionePrenotazioni.bas`, `ModificaPrenotazione.bas`, `Avvio.bas`, `Istruzioni.bas` |
| 53 | **Marca della pratica in corso**: regola dell'ufficio — un'altra prova entro i 6 mesi di validità della pratica (rispetto alla seduta scelta) usa la stessa marca; pratica scaduta = si ripaga e si ripresenta, marca nuova. Nella Nuova prenotazione, scegliendo il candidato dalla lista, la marca dell'ultima prenotazione si compila da sola se la pratica è la stessa e la seduta è entro la scadenza ("stessa pratica: stessa marca"); altrimenti il campo resta vuoto e sopra compare "Ultima marca usata: …". All'archiviazione l'avviso compare solo se la marca è di un'altra persona o di una pratica precedente della stessa persona Prova: caso entro i 6 mesi corretto; il promemoria andava a capo sopra il campo → promemoria spostato nel riquadro azzurro "Prima data utile", seconda riga (versione 02/12/2026 (3)) | ✅ Verificato (02/12: stessa pratica e pratica mancante) | `frmPrenotazione_codice.txt`, `GestionePrenotazioni.bas`, `ArchiviaPrenotazione.bas` |
| 54 | **Posti liberi a ridosso della seduta** (proposta F3): se una seduta dei prossimi 7 giorni (parametro *Posti liberi a ridosso: giorni prima della seduta*) ha ancora posti liberi, la Home lo avvisa con date e posti e dice quanti candidati in scadenza possono prenderli; nel foglio Scadenze una fascia arancione in alto elenca quelle sedute e i candidati con la prima data utile entro quei giorni sono in verde, da chiamare per primi (versione 02/12/2026 (4)) | ⏳ In parte (02/12: senza posti vicini nessun avviso e nessuna fascia, corretto; da provare con posti liberi) | `Scadenze.bas`, `Home.bas`, `Impostazioni.bas`, `Istruzioni.bas` |
| 55 | **Seduta di oggi evidenziata nel foglio Settimana** (proposta U6): la scheda di oggi ha il bordo blu spesso, il titolo su fondo azzurro e l'etichetta « OGGI »; le altre schede dicono « Domani », « Tra N giorni » o « Passata » sotto lo stato dell'email (versione 02/12/2026 (4)) | ⏳ In parte (02/12: « Tra 2 giorni » corretto; « OGGI » da vedere il giorno di una seduta) | `Settimana.bas`, `Istruzioni.bas` |
| — | Stampa dell'elenco convocati per seduta | ❌ Non serve: in sala ci sono anche i candidati delle autoscuole, gestiti altrove | — |

"Verificato" = controllato da me sul file Excel che mi hai rimandato dopo l'intervento. Gli altri punti li hai provati tu in Excel.

## A.2 Decisioni dell'ufficio

| Tema | Decisione |
|---|---|
| Sedute delle autoscuole | Non si gestiscono in questo file: funzione eliminata |
| Conservazione dei dati | 18 mesi dalla data dell'esame (da formalizzare con il DPO); pulizia mensile |
| Dove sta il file | Cartella condivisa sul PC di un collega dello stesso ufficio (verificare permessi e backup) |
| Marca operativa | Serie in uso `01SI`; accettate anche le `02SI`; 6 cifre |
| Posti per i privatisti | 3 per turno, raramente 4, deciso seduta per seduta |
| Prove di teoria | Pratica valida 6 mesi dalla registrazione; 2 prove entro la scadenza; tra una prova e l'altra almeno 1 mese e 1 giorno |
| Email | Non serve più il `;` finale: lo aggiunge "Email seduta" quando copia gli indirizzi (impostazione su NO dal 27/11) |
| Email ai candidati | In Ccn, qualche giorno prima della seduta, con oggetto e testo dalle Impostazioni; l'invio si registra |
| Esito delle prove | Non viene gestito nel file (troppo laborioso) |
| Backup | Una copia al giorno, ultime 15, nella sottocartella Backup |
| Protezione dei fogli | Attiva, senza password: i dati si modificano solo da pulsanti e finestre; `SbloccaFogli` per le correzioni a mano |
| Stampa convocati | Non serve |
| Report e macro | Restano in locale, non pubblicati |

## A.3 Com'è fatto ora il file

### Fogli

| Foglio | Visibile | Contenuto |
|---|---|---|
| **Home** | sì (si apre all'avvio) | Pagina in stile app: barra laterale blu, 4 riquadri (prossima seduta, prenotazioni future, posti liberi, verifica), tabella delle prossime sedute, Avvisi, Azioni rapide |
| **Settimana** | sì (dopo la Home) | Calendario di una settimana a schede (turni × postazioni); clic sul posto libero per prenotare, sul nome per vederlo nel Calendario; si ridisegna ogni volta che lo si apre |
| **Scadenze** | sì (creato da "Pratiche in scadenza") | Candidati con la pratica in scadenza e nessuna prova prenotata, con prima data utile e "Prenota"; si ridisegna ogni volta che lo si apre |
| **Sedute aperte** | sì (dopo Settimana) | Tutte le sedute future con almeno un posto libero: posti liberi, turni con i posti liberi, stato email; clic sul turno per prenotare, "Settimana >" per la settimana; si ridisegna ogni volta che lo si apre |
| **Istruzioni** | sì (dopo Sedute aperte) | Guida rapida all'uso del file; voce "Istruzioni" nella barra laterale della Home |
| **Calendario** | sì | Sedute (martedì e venerdì), 5 turni da 08:30 a 12:30, postazioni 1–4 (G–J), colonna **Posti** (K); postazione 4 grigia quando non attiva |
| **Elenco Candidati** | sì | Una riga per prenotazione: marca, data prenotazione, cognome, nome, telefono, email, data e ora esame, **operatore**, **inserito il**, **registrazione pratica** |
| **Registro operazioni** | sì | Annullamenti, spostamenti, modifiche dei dati, email inviate: data/ora, operatore, operazione, marca, esame prima/dopo (niente nomi) |
| **Registro pulizie** | sì | Una riga per ogni pulizia mensile: soglia e conteggi |
| **Impostazioni** | sì | Parametri modificabili (celle gialle in colonna B, l'unica non protetta) |
| **Verifica** | sì (creato da "Verifica dati") | Incongruenze tra Calendario ed elenco nelle sedute future, con link "Vai" |
| Maschera | **nascosto** | Appoggio interno del modulo di prenotazione: non va eliminato |

### Home

| Elemento | Cosa fa |
|---|---|
| Barra laterale: **Home**, **Prenota**, **Cerca**, **Calendario**, **Sedute aperte**, **Email**, **Nuove sedute**, **Verifica**, **Istruzioni** | Navigazione. "Calendario" apre il foglio Settimana sulla prossima seduta; "Verifica" lancia la verifica dei dati |
| **+ Nuova prenotazione** (in alto a destra) | Apre la finestra di prenotazione |
| 4 riquadri | Prossima seduta e posti liberi, prenotazioni future, posti liberi totali (fino all'ultima seduta), incongruenze da controllare |
| Tabella **Prossime sedute** | Posti, liberi (colorati), barra di riempimento, stato dell'email; **Apri** porta alla seduta nel Calendario |
| **Avvisi** | Promemoria email in rosso (seduta entro 3 giorni senza email), email da inviare, calendario da estendere, pulizia mensile, incongruenze |
| **Azioni rapide** | Cerca prenotazione, Email seduta, Nuove sedute, Impostazioni, Pratiche in scadenza |

La Home si aggiorna da sola all'apertura del file e ogni volta che ci si torna; in alto mostra data e ora dell'aggiornamento e la versione delle macro.

### Settimana e Sedute aperte

| Foglio | Pulsanti in alto |
|---|---|
| **Settimana** | `< Home`, `<` / `>` (settimana precedente/successiva), **Oggi**, **Cerca**, **Sedute aperte**, **Calendario** (Calendario completo), **Stampa** (anteprima orizzontale) |
| **Sedute aperte** | `< Home`, **Cerca**, **Settimana**, **Stampa** |

"Cerca" apre *Cerca / Sposta / Annulla*; chiusa la finestra il foglio si ridisegna (se dalla finestra si va al Calendario o all'elenco, si resta lì). In entrambi i fogli, come nella Home e nelle Istruzioni, il bordo della cella selezionata è nascosto (la selezione va su una cella fuori vista).

### Pulsanti nel Calendario

| Pulsante | Cosa fa |
|---|---|
| **Nuova prenotazione** | Apre il modulo guidato |
| **Cerca / Sposta / Annulla** | Apre la finestra di gestione delle prenotazioni |
| **Nuova seduta** | Aggiunge in fondo al Calendario la seduta successiva |
| **Posti seduta** | Cambia i posti (3 o 4) della seduta selezionata |
| **Email seduta** | Prepara indirizzi, oggetto e testo dell'email ai candidati della seduta |

Senza pulsante (Alt+F8): `EliminaSeduta`, `PulisciStorico`, `BackupOra`, `SbloccaFogli`, `ProteggiFogliOra`, `ConfiguraProtezione`, `CreaFoglioIstruzioni`, `CreaFoglioImpostazioni`, `CreaPulsantiGestione`, `CreaPulsanteEmail`, `CreaFoglioHome`, `ApriSettimana`, `ApriSeduteAperte`, `ConfiguraBackup`.

### Progetto VBA

| Componente | Contenuto |
|---|---|
| `modGestionePrenotazioni` | Lettura di Calendario ed elenco, posti liberi, ricerca, sposta, annulla, sedute, controllo prove, registro operazioni, pulsanti |
| `modArchiviaPrenotazione` | Archiviazione con tutti i controlli (`ArchiviaDaMaschera`); `Macro4` resta come nome storico |
| `modImpostazioni` | Lettura del foglio Impostazioni e regole sulla marca |
| `modPuliziaStorico` | Pulizia mensile a 18 mesi |
| `modModifica` | Modifica dei dati di una prenotazione (finestra frmModifica) |
| `modBackup` | Backup giornaliero automatico e manuale |
| `modVerifica` | Verifica di coerenza Calendario/elenco, foglio Verifica con le correzioni a un clic |
| `modSedute` | Apertura e eliminazione di più sedute insieme, festività nazionali e giorni di chiusura |
| `modScadenze` | Foglio Scadenze (pratiche in scadenza) |
| `modAvvio` | Controlli all'apertura: sola lettura con il nome del collega, proposta della pulizia mensile |
| `modProtezione` | Protezione dei fogli, SbloccaFogli / ProteggiFogliOra |
| `modIstruzioni` | Crea il foglio Istruzioni e il link dalla Home |
| `modPrimaData` | Prima data utile per un candidato |
| `modVersione` | Numero di versione delle macro (mostrato sulla Home) |
| `modHome` | Foglio Home in stile app: creazione (`CreaFoglioHome`), aggiornamento, navigazione, `NascondiSelezione` |
| `modSettimana` | Foglio Settimana: schede della settimana, navigazione, stampa, clic sul posto libero, pulsante Cerca |
| `modSeduteAperte` | Foglio Sedute aperte: elenco delle sedute con posti liberi, clic sul turno, stampa |
| `modEmailSeduta` | Candidati e indirizzi di una seduta, registrazione degli invii, pulsante "Email seduta" |
| `frmPrenotazione` | Finestra "Nuova prenotazione": due pannelli (Candidato, Dati), prima data utile, turni come pulsanti |
| `frmRicerca` | Finestra "Cerca / Sposta / Annulla" |
| `frmEmail` | Finestra "Email ai candidati della seduta" |
| `frmModifica` | Finestra "Modifica dati della prenotazione" |

Le quattro finestre hanno lo stesso aspetto "app" (sfondo grigio chiaro, pannelli bianchi, titoli blu, pulsante principale blu): i controlli vengono creati dal codice all'apertura, quindi le UserForm restano vuote nell'editor.
| `Questa_cartella_di_lavoro` | All'apertura: backup del giorno, protezione dei fogli, apertura su Home; aggiornamento di Home, Settimana e Sedute aperte quando ci si torna; link "Apri" (Home), "Vai" (Verifica), posti (Settimana), turni e "Settimana >" (Sedute aperte) |

## A.4 Guida operativa

**Per i colleghi**: il foglio **Istruzioni** (voce "Istruzioni" nella barra laterale della Home) riassume questa guida.

**Ogni giorno**: aprendo il file si fa il backup e compare la **Home** con le prossime sedute, i posti liberi e gli avvisi (email da inviare, calendario da estendere, pulizia mensile).


**Prenotare un candidato**
1. Apri la finestra in uno di questi modi:
   - **+ Nuova prenotazione** o **Prenota** nella Home: scegli tu seduta e turno;
   - clic su un posto **libero** nel foglio **Settimana**, o su un turno con posti liberi in **Sedute aperte**: seduta, turno e postazione sono già scelti;
   - nel Calendario, clic su una postazione libera e poi **Nuova prenotazione**.
2. Pannello **1. Candidato**: se il candidato è già presente, scrivi le prime lettere del cognome e sceglilo dalla lista (nome, telefono, email e data della pratica si compilano da soli). Per uno nuovo premi **+ Nuovo candidato** e scrivi i dati nel pannello a destra.
3. Pannello **2. Dati della prenotazione**: scrivi le 6 cifre della marca (il prefisso `01SI` è già impostato) e controlla la **Registrazione pratica**: è proposta la **data di oggi** (per un candidato già presente, la data della sua pratica); cambiala se serve. Accanto compare la scadenza.
4. Il riquadro azzurro mostra la **Prima data utile** (prima seduta con posto libero che rispetta intervallo tra prove e scadenza della pratica): premi **Usa questa data** oppure scegli la seduta.
5. Scegli il **turno** con i pulsanti (ognuno mostra ora e posti liberi; quelli completi sono disattivati): il turno scelto diventa blu e compare la postazione assegnata.
6. Premi **Prenota**, controlla il riepilogo e conferma.

**Vedere la settimana**: **Calendario** nella barra laterale della Home apre il foglio **Settimana** sulla prossima seduta. Ogni seduta è una scheda con turni e postazioni: nome in azzurro = prenotato (clic: lo mostra nel Calendario), "libero" tratteggiato in verde = posto libero (clic: prenota), grigio = postazione non attiva. Frecce e **Oggi** cambiano settimana; **Stampa** ne fa l'anteprima.

**Vedere tutte le sedute con posti liberi**: **Sedute aperte** (barra laterale della Home o foglio Settimana) elenca le sedute future con almeno un posto libero: posti liberi sul totale, turni con i posti liberi (i completi in grigio), stato dell'email. Clic su un turno libero per prenotare, su **Settimana >** per vedere la settimana di quella seduta.

**Cercare, spostare o annullare**
1. Premi **Cerca** (Home, barra laterale o Azioni rapide; anche nei fogli Settimana e Sedute aperte) o **Cerca / Sposta / Annulla** nel Calendario: compaiono le prenotazioni future, in ordine di data.
2. Filtra per cognome, nome, marca o telefono (spunta "Includi gli esami già passati" per lo storico).
3. Seleziona la prenotazione e: **Modifica dati** (cognome, nome, telefono, email, marca, registrazione pratica), **Sposta** (dopo aver scelto nuova seduta e turno), **Annulla prenotazione**, **Mostra nel Calendario** (anche doppio clic) o **Mostra nell'elenco**.

**Aprire le sedute**: premi **Nuove sedute** nella Home. **Sì** = tutti i martedì e venerdì fino alla data che scegli (proposta: fine del mese successivo); **No** = una seduta sola. Festività nazionali e giorni di chiusura (foglio Impostazioni, "Altri giorni di chiusura", es. `24/06;02/01/2027`) sono saltati da soli; prima di aprire compare l'elenco delle sedute e di quelle saltate. Il pulsante **Nuova seduta** del Calendario apre sempre una seduta sola.

**Cambiare i posti di una seduta**: clicca su un turno della seduta e premi **Posti seduta**. Non scende da 4 a 3 se la postazione 4 è già prenotata.

**Eliminare una seduta creata per errore**: clicca su un turno della seduta, Alt+F8 › `EliminaSeduta`. Funziona solo se la seduta non ha prenotazioni. Per toglierne **più insieme** (per esempio dopo "Nuove sedute"): Alt+F8 › `EliminaSeduteDal`, scrivi la data della prima da togliere; elimina tutte quelle fino in fondo, solo se sono vuote.

**Pratiche in scadenza**: Home › Azioni rapide › **Pratiche in scadenza**. Elenca chi ha la pratica che scade entro 45 giorni, prove ancora disponibili e nessuna prova prenotata, con telefono, email e prima data utile; "Prenota >" apre la finestra su quel turno (scegli il candidato dalla lista).

**File già aperto da un collega**: se all'apertura compare "SOLA LETTURA", il file lo sta usando la persona indicata. Si può consultare ma non modificare; chiudere e riaprire quando l'ha chiuso.

**Email ai candidati di una seduta** (qualche giorno prima; a 3 giorni dalla seduta la Home lo ricorda in rosso): premi **Email** nella Home, che apre già la prossima seduta da avvisare, oppure clicca su un turno della seduta e premi **Email seduta**. Controlla l'elenco (chi non ha l'email va chiamato), premi **Copia indirizzi** e in Outlook incolla nel campo **Ccn**; poi **Copia oggetto** e **Copia testo**. Dopo l'invio, **Segna come inviata**: l'invio resta nel Registro operazioni e la finestra mostra "Inviata il … da …".

**Verificare i dati**: se la Home segnala incongruenze, premi **Verifica**: il foglio Verifica elenca cosa non coincide tra Calendario ed elenco, con il link "Vai" alla cella e **due correzioni a un clic** per riga (chiedono conferma; dopo ogni correzione la verifica si ripete).

**Correggere a mano un foglio**: i fogli sono protetti. Alt+F8 › `SbloccaFogli`, correggi, poi `ProteggiFogliOra` (o riapri il file). Anche per **ordinare** l'elenco serve sbloccare; il filtro funziona sempre.

**Backup**: automatico, una copia al giorno all'apertura del file (sottocartella `Backup`, ultime 15 copie). Per una copia subito: Alt+F8 › `BackupOra`.

**Ogni mese**: quando è il momento, il file propone la pulizia all'apertura (Sì = subito, No = domani); a mano: Alt+F8 › `PulisciStorico`. Mostra cosa eliminerà e chiede conferma; propone una copia di sicurezza, che va cancellata dopo il controllo.

**Quando cambia la serie delle marche** (es. `03SI`): nel foglio Impostazioni scrivi `03SI` come prefisso in uso e aggiungilo ai prefissi accettati (`01SI;02SI;03SI`).

## A.5 Controlli automatici

| Controllo | Quando | Tipo |
|---|---|---|
| Marca: prefisso accettato + 6 cifre | Prenotazione | Blocca |
| Cognome, nome, telefono obbligatori; telefono 9–11 cifre (due numeri separati da `/`); email valida | Prenotazione | Blocca |
| Data esame non passata | Prenotazione, spostamento | Blocca |
| Stessa persona già prenotata lo stesso giorno | Prenotazione, spostamento | Blocca |
| Meno di 1 mese e 1 giorno da un'altra prova della stessa persona | Prenotazione, spostamento | Blocca (si prosegue solo per un omonimo) |
| Seduta prima della registrazione della pratica o oltre la scadenza (registrazione + 6 mesi) | Prenotazione, spostamento | Blocca |
| 2 prove già fatte o prenotate con la stessa pratica | Prenotazione, spostamento | Blocca (avviso se la data della pratica non è nota) |
| Marca già usata in un'altra prenotazione | Prenotazione | Avviso |
| Altra prenotazione futura della stessa persona | Prenotazione | Avviso |
| Cognome non presente nel Calendario per quel turno | Prenotazione (Maschera) | Avviso |
| Turno pieno o postazione non attiva | Prenotazione, spostamento | Blocca |
| Ridurre i posti con la postazione 4 occupata | Posti seduta | Blocca |
| Eliminare una seduta con prenotazioni | EliminaSeduta | Blocca |
| Data della nuova seduta non successiva all'ultima | Nuova seduta | Blocca |
| Data della nuova seduta festiva o di chiusura | Nuova seduta | Avviso con conferma; "più sedute" le salta da sola |
| Dati cambiati dopo la verifica | Correzioni del foglio Verifica | Non corregge, ripete la verifica |
| Seduta entro 3 giorni senza email inviata | Home | Avviso in rosso |
| Data di registrazione della pratica mancante, non valida o nel futuro | Prenotazione | Blocca |
| Modifica dati: stessi controlli della prenotazione (campi, marca, telefono, email, pratica, doppioni) | Modifica dati | Blocca |
| Backup non riuscito | Apertura del file | Messaggio con il motivo |
| Cognomi nel Calendario senza prenotazione, prenotazioni non nel Calendario, nomi scritti in modo diverso | Home (avviso), Verifica dati | Avviso con elenco e link |
| Modifica a mano di fogli protetti | Sempre | Blocca (finché non si usa SbloccaFogli) |

## A.6 Il file prima e dopo

| Indicatore | Prima (26/11 mattina) | Dopo (28/11 sera) |
|---|---|---|
| Fogli | 6 (3 per le autoscuole, mai usati) | 11: Home, Settimana, Sedute aperte, Istruzioni, Calendario, Elenco, 2 registri, Impostazioni, Verifica, Maschera nascosta |
| Prenotazioni in elenco | 6.832 (dal 2021) | 2.032 (ultimi 18 mesi) |
| Righe con `=OGGI()` come data di prenotazione | 515 | 0 |
| Prenotazioni con data di prenotazione bloccata al 07/08/2026 | 544 (e crescevano) | Nessuna nuova: le 544 restano (vedi A.8) |
| Date esame sbagliate a gennaio 2027 | 43 | 0 |
| Postazioni per turno nel Calendario | 10 | 4 + colonna Posti |
| Macro | 16, di cui 12 inutilizzate | 16 moduli + 4 finestre + codice di apertura, tutte usate |
| Collegamenti a file esterni | 2 (rotti) | 0 |
| Dimensione del file | ≈ 900 KB | ≈ 700 KB (con Home e nuove funzioni) |
| Chi ha inserito/modificato una prenotazione | Non registrato | Colonne Operatore/Inserito il + Registro operazioni |
| Data di registrazione della pratica | Non registrata | Colonna K, obbligatoria nelle nuove prenotazioni |
| Backup | Nessuno | Automatico, giornaliero (ultime 15 copie) |
| Pagina iniziale | Maschera | Home in stile app con barra laterale, riquadri, sedute, avvisi e azioni rapide |
| Vista del calendario | Foglio unico di centinaia di righe | Foglio Settimana a schede e foglio Sedute aperte, con clic sul posto libero per prenotare |
| Finestre | Nessuna (si scriveva nella Maschera) | 4 finestre guidate con lo stesso aspetto: prenotazione, ricerca, modifica, email |
| Guida per i colleghi | Nessuna | Foglio Istruzioni nel file |
| Scelta della data | A occhio sul Calendario | "Prima data utile" calcolata sulle regole delle prove |
| Coerenza Calendario/elenco | Controllata a mano (da me) | Verifica automatica con avviso sulla Home |
| Modifiche a mano ai fogli | Libere (origine delle incongruenze) | Fogli protetti, modifiche solo da pulsanti e finestre |

## A.7 Correzioni all'analisi iniziale

Durante il lavoro ho trovato alcuni errori miei nella Parte B. Sono stati corretti nel testo; li riassumo qui.

| Punto | Prima versione | Dato corretto |
|---|---|---|
| Sedute in giorni festivi / di lunedì | Una seduta il 01/05/2026 e sedute di lunedì | Tutte di martedì e venerdì, nessuna festiva (avevo ricostruito le date seguendo le formule invece di leggere i valori calcolati da Excel) |
| Marche fuori formato | 436 | 21 (le marche `01SI` sono valide quanto le `02SI`) |
| Fissi che hanno perso lo zero | 49 | 2 (i numeri a 9 cifre erano quasi tutti vecchi cellulari) |
| Occupazione dei posti | 26,6% su 10 postazioni | ≈ 88% sui 3 posti riservati ai privatisti |

## A.8 Punti aperti

> Le prenotazioni di prova sono state annullate. Le incongruenze residue tra Calendario ed elenco, gli invii di prova nel Registro operazioni e il completamento del testo dell'email sono lasciati alla gestione dell'ufficio.

| Priorità | Punto | Cosa fare |
|---|---|---|
| Media | 544 prenotazioni con data di prenotazione 07/08/2026 | Correggerle se si trova la data vera, altrimenti considerarle non attendibili (usciranno con la pulizia entro 18 mesi) |
| Media | Conservazione a 18 mesi | Formalizzarla con il DPO; cancellare le copie di sicurezza create dalla pulizia |
| Media | Cartella condivisa | Verificare che sia aperta solo agli operatori dell'ufficio; i backup automatici vanno nella sottocartella Backup (stessi permessi) |
| Bassa | 4 sedute passate del 2026 con un turno senza orario | Nessun effetto sulle macro; eventualmente completare l'orario |
| Bassa | Sedute fino al 26/01/2027 con data "a catena" (+3/+4) | Funzionano; le nuove sedute hanno la data scritta come valore |
| Bassa | Ordinamento dell'elenco con i fogli protetti | Serve `SbloccaFogli`; in alternativa si può escludere l'Elenco dalla protezione |
| Bassa | Prenotazioni già in elenco senza data di registrazione della pratica | Aggiungerla con **Modifica dati** quando serve, o alla prossima prenotazione del candidato |
| In corso | Migrazione ad Access: fasi 1 e 2 verificate; fase 3: Home e Nuova prenotazione provate in Access | Prossimo: Cerca / Sposta / Annulla / Modifica, poi Sedute, Calendario, Email, Scadenze, pulizia e backup |

**Lista dei miglioramenti proposti il 29/11/2026** (numeri originali). Le voci 4, 5, 7 e 8, la correzione della finestra Email in sola lettura e le macro senza avviso di sicurezza (Percorso attendibile) sono state **tolte perché non servono**.

| N. | Miglioramento | Stato |
|---|---|---|
| 1 | Aprire più sedute insieme, saltando festività e giorni di chiusura | ✅ Fatto (intervento 35) |
| 2 | Correggere le incongruenze della Verifica con un clic | ✅ Fatto (intervento 36) |
| 3 | Promemoria per l'email ai candidati | ✅ Fatto (intervento 37) |
| 6 | Candidati con la pratica vicina alla scadenza | ✅ Verificato (intervento 38) |
| 9 | Pulizia mensile proposta all'apertura | ✅ Verificato (intervento 39) |
| 10 | Avviso se il file è aperto da un collega | 🔄 Da provare con due PC (intervento 40) |

**Piano di miglioramenti del 01/12/2026**. Le voci M1 (foglio firme), M2 (esito dopo la seduta), M4 (lista d'attesa), B1 (statistiche) e B2 (PDF allegato all'email) sono state **tolte su richiesta**. Gli interventi più grossi andranno valutati direttamente nella versione Access.

| N. | Miglioramento | Priorità | Stato |
|---|---|---|---|
| A1 | Cognomi presenti solo nel Calendario: la ricerca li trova e propone "Completa la prenotazione" | Alta | ✅ Verificato (intervento 47) |
| A2 | Foglio Verifica aggiornato da solo ogni volta che lo apri | Alta | ✅ Verificato (intervento 45) |
| A3 | Avviso "posti in esaurimento" sulla Home, con soglia nelle Impostazioni | Alta | ✅ Verificato (intervento 46) |
| M3 | Ricerca anche per telefono o marca operativa | Media | ✅ Già presente: *Cerca* trova per cognome, nome, marca e telefono (almeno 4 cifre) |

## A.9 Reinstallare o ripristinare le macro

Conserva i file `.bas` e `.txt` insieme al report.

| File | Uso |
|---|---|
| `GestionePrenotazioni.bas`, `ArchiviaPrenotazione.bas`, `Impostazioni.bas`, `PulisciStorico18Mesi.bas`, `EmailSeduta.bas`, `Home.bas`, `ModificaPrenotazione.bas`, `Backup.bas`, `Verifica.bas`, `Protezione.bas`, `PrimaData.bas`, `Istruzioni.bas`, `Versione.bas`, `Settimana.bas`, `SeduteAperte.bas`, `Sedute.bas`, `Scadenze.bas`, `Avvio.bas`, `ModalitaApp.bas`, `Aggiornamento.bas`, `Notifiche.bas` | Moduli attivi: *File › Importa file…* nell'editor VBA |
| `frmPrenotazione_codice.txt`, `frmRicerca_codice.txt`, `frmEmail_codice.txt`, `frmModifica_codice.txt` | Codice delle quattro finestre: *Inserisci › UserForm*, nome `frmPrenotazione` / `frmRicerca` / `frmEmail` / `frmModifica`, incollare il codice (meglio copiandolo dal Blocco note di Windows) |
| `CorreggiDateGennaio2027.bas`, `ConvertiTelefoniInTesto.bas`, `RimuoviAutoscuole.bas`, `RiorganizzaPostazioni.bas`, `NascondiMaschera.bas`, `UnisciIntestazioni.bas` | Interventi una tantum già eseguiti: non vanno rilanciati |
| `PrenotaCandidato.bas` | Vecchio pulsante, non più usato |
| `ProvaAggiornamento.bas` | Prova dei requisiti dell'aggiornamento automatico (solo controlli) |
| `AGGIORNAMENTO.txt` | Elenco letto dall'aggiornamento automatico: versione pubblicata e file da installare |

`QuestaCartellaDiLavoro_codice.txt` va incollato in *Questa_cartella_di_lavoro* (apertura su Home, aggiornamento della Home, link "Apri" della Home, "Vai" della Verifica e posti dei fogli Settimana e Sedute aperte).

Dopo ogni modifica al codice: aggiornare `VERSIONE_MACRO` in `Versione.bas` e *Debug › Compila VBAProject*. L'errore "Sub o Function non definita" quasi sempre significa che manca un modulo (o che il codice di una finestra è stato incollato al posto di un modulo).

**Aggiornamento automatico (intervento 48).** Con `Aggiornamento.bas` installato, all'apertura il file legge `AGGIORNAMENTO.txt` su GitHub (repository pubblico, branch di lavoro); se la versione è diversa da quella installata chiede se aggiornare, scarica e controlla tutti i file, fa una copia `..._PRIMA_AGGIORNAMENTO_...` nella cartella dei backup e sostituisce il codice di moduli, finestre e *Questa_cartella_di_lavoro*. A mano: Alt+F8 › `AggiornaMacro`. Requisito: *Considera attendibile l'accesso al modello a oggetti dei progetti VBA*. I passaggi compaiono nella finestra *Aggiornamento macro* (con « Riapri il file » alla fine) e restano in `Registro_aggiornamento_<data>.txt` nella cartella dei backup; anche `Aggiornamento.bas` si aggiorna da solo; Alt+F8 › `ReinstallaMacro` reinstalla la versione pubblicata. **Pubblicare una versione** = cambiare `versione=` in `AGGIORNAMENTO.txt` (uguale a `VERSIONE_MACRO`) e fare push: va fatto solo dopo aver provato le modifiche.

## A.10 Diario delle modifiche

**26/11/2026**
- Analisi iniziale del file e report (Parte B).
- Correzione delle date di gennaio 2027 e della data di prenotazione bloccata.
- Nuova archiviazione con controlli, operatore e ora di inserimento.
- Conservazione a 18 mesi (pulizia mensile) e telefoni come testo.
- Eliminazione della funzione autoscuole e delle macro inutilizzate.
- Foglio Impostazioni; modulo "Nuova prenotazione"; finestra "Cerca / Sposta / Annulla" con Registro operazioni.
- Controllo dell'intervallo minimo tra due prove.
- Postazioni ridotte a 4 con colonna Posti; "Nuova seduta", "Posti seduta", EliminaSeduta.
- Marca operativa con prefisso fisso dalle Impostazioni; Maschera nascosta e vecchio pulsante rimosso.

**27/11/2026**
- **Email seduta**: finestra con indirizzi in Ccn, fasce orarie, avviso per chi non ha email, oggetto e testo dalle Impostazioni, registrazione dell'invio; il `;` dopo l'email non serve più.
- **Validità della pratica**: campo "Registrazione pratica" (colonna K), scadenza a 6 mesi e massimo 2 prove per pratica in prenotazione e spostamento.
- **Liste delle finestre**: intestazioni di colonna allineate, colonna "Reg. pratica"; "Mostra nel Calendario/nell'elenco" apre dalla colonna A con la cella selezionata.
- **Foglio Home**: prossime sedute, posti liberi, riempimento, stato dell'email, indicatori, avvisi; il file si apre su Home; link "Apri" alla seduta.
- **Modifica dati** di una prenotazione dalla finestra Cerca, con controlli e aggiornamento del Calendario.
- **Backup automatico** giornaliero (ultime 15 copie) e `BackupOra`.
- Intestazioni "Elenco postazioni" unite e centrate in tutto il Calendario.
- Correzione delle date nel Registro operazioni (giorno e mese scambiati) e lettura del Calendario dalla riga 7.
- **Verifica dati** (foglio Verifica e avviso sulla Home) e **protezione dei fogli** senza password, riattivata a ogni apertura.
- **Foglio Istruzioni** con link dalla Home e **Prima data utile** nel modulo di prenotazione.

**28/11/2026**
- **Numero di versione** delle macro sulla Home e `InfoVersione` (Alt+F8).
- Documento **`MIGRAZIONE_ACCESS.md`**: valutazione della migrazione a Microsoft Access (cap. 1–14) e a Microsoft Lists + Power Apps (cap. 15), con requisiti, modello dei dati, confronto e piano a fasi; **mockup** dell'app Power Apps (Home, Nuova prenotazione, Calendario, vista da telefono).
- **Home in stile app** (dal mockup): barra laterale, riquadri, tabella a scheda, Avvisi, Azioni rapide. Dopo la prova: barra laterale più larga ("Calendario" andava a capo), percentuale leggibile sulla barra, stato email accorciato, "Apri" allineato; poi la voce "Sedute aperte".
- **Foglio Settimana** con clic sul posto libero per prenotare; il pulsante "Calendario" della Home apre la settimana. *Correzione*: dopo un annullamento da "Cerca" il nome restava visibile; ora il foglio si ridisegna ogni volta che lo si apre. Aggiunti i pulsanti **Cerca** e **Sedute aperte**.
- **Foglio Sedute aperte**: tutte le sedute future con posti liberi, con i posti per turno; clic sul turno per prenotare. Dopo la prova: turni completi e legenda più visibili.
- **Finestra "Nuova prenotazione" ridisegnata** (pannelli, colori, turni come pulsanti) e **data di oggi proposta** nel campo Registrazione pratica.
- Finestre **Cerca**, **Modifica dati** ed **Email** ridisegnate nello stesso stile. Dopo la prova: Cerca ed Email allargate (il bordo destro era tagliato) e liste ad altezza esatta (non lasciano più un vuoto sotto).
- Home, Settimana e Sedute aperte: **nascosto il bordo verde** della cella selezionata.
- **Foglio Istruzioni aggiornato**: nuova Home, fogli Settimana e Sedute aperte, nuova finestra di prenotazione (data pratica proposta, turni come pulsanti), pulsanti Cerca; stesso stile grafico della Home; tolto il vecchio link "Istruzioni »" in H3 della Home. Dopo la prova: altezze di riga ricalcolate (restavano quelle della versione precedente), frasi troppo vicine al bordo accorciate e colonna del testo un po' più larga, bordo della cella selezionata nascosto anche qui.
- Versioni delle macro della giornata: da "28/11/2026" a "28/11/2026 g".

**29/11/2026**
- `MIGRAZIONE_ACCESS.md`: nuovo **capitolo 16, Excel diviso** (file dati condiviso + file applicazione sui PC), con confronto fra le tre strade e criteri di scelta.
- **Più sedute insieme** con festività e giorni di chiusura, **correzioni a un clic** dal foglio Verifica, **promemoria email** in rosso sulla Home e "Email" che apre la seduta giusta. Istruzioni aggiornate. Versione macro "29/11/2026".
- Correzione: "CreaFoglioImpostazioni" si fermava con il foglio protetto (convalida dei dati); ora sblocca e riprotegge da sola. Miglioramenti 35–37 provati in Excel: funzionano.
- **Pratiche in scadenza** (foglio Scadenze), **pulizia mensile proposta all'apertura**, **avviso di sola lettura** con il nome del collega e blocco delle modifiche, **EliminaSeduteDal**. Versione macro "29/11/2026 b".
- **Mockup dell'app Access** (pagina privata): Home, Nuova prenotazione, Calendario della settimana, Cerca/Sposta/Annulla.
- **Migrazione ad Access, fasi 1 e 2** (cartella `access/`, istruzioni in `access/LEGGIMI_ACCESS.md`): creazione del database dei dati con tabelle, regole e relazioni (`modCreaDatabase.bas`), import dal file Excel in una transazione con tabella delle anomalie (`modImportaExcel.bas`), collegamento del programma ai dati, impostazioni e query di controllo (`modCollegaTabelle.bas`, `modImpostazioni.bas`, `modQueryBase.bas`). Provato in Access il 29/11 sera: dopo due correzioni (righe di intestazione del Calendario, cognomi scritti in modo diverso) 2.017 prenotazioni importate su 2.018, nessuna anomalia sulle sedute future; prenotazioni future (132) e posti liberi seduta per seduta identici alla Home di Excel.
- **Access, fase 3**: maschera **Home** (`modHome.bas`: riquadri, prossime sedute, avvisi, azioni rapide; numeri identici alla Home di Excel) e finestra **Nuova prenotazione** (`modRegole.bas`, `modPrenotazione.bas`: ricerca del candidato con omonimi separati, pratica, serie della marca da menu e sole cifre, prima data utile, turni come pulsanti, postazione bloccata al salvataggio). Provate in Access: una prenotazione salvata e conteggi aggiornati.

## A.11 Evoluzione futura: documenti e mockup

Il file Excel resta lo strumento in uso. Se in futuro più operatori dovranno lavorare **contemporaneamente**, le valutazioni sono pronte:

| Documento / materiale | Contenuto |
|---|---|
| `MIGRAZIONE_ACCESS.md`, capitoli 1–14 | Migrazione a **Microsoft Access** diviso (dati su cartella di server, programma sui PC): requisiti, modello dei dati, cosa diventa cosa, vantaggi e svantaggi, alternative, piano in 6 fasi (4–6 settimane), rischi, privacy, criteri di decisione |
| `MIGRAZIONE_ACCESS.md`, capitolo 15 | Migrazione a **Microsoft Lists + Power Apps** (app da browser, Teams e telefono, dati nel Microsoft 365 dell'ente): requisiti da verificare con l'IT (licenze, Power Apps abilitato, sito SharePoint), elenchi, confronto con Access, piano in 8 fasi (5–8 settimane), rischi |
| `MIGRAZIONE_ACCESS.md`, capitolo 16 | **Excel diviso**: file dati in cartella condivisa + file applicazione su ogni PC, con "lucchetto" per i salvataggi contemporanei; requisiti, confronto con Access e Lists, piano in 6 fasi (1–2 settimane), rischi. È la strada più breve se gli operatori sono 2–3 e i conflitti rari |
| Mockup "Prenotazione quiz – app Power Apps" (pagina privata) | 4 schermate: Home, Nuova prenotazione con prima data utile, Calendario della settimana, vista da telefono |
| Mockup "Email convocazione seduta" (pagina privata) | La finestra Email seduta prima della realizzazione in Excel |
| Mockup "Prenotazione quiz – app Access" (pagina privata) | 4 schermate dell'app Access con dati condivisi: Home, Nuova prenotazione (candidato da tabella unica, storico prove, turni come sottomaschera), Calendario della settimana, Cerca con foglio dati filtrato |

L'aspetto del mockup Power Apps è stato in buona parte **portato già nel file Excel** (interventi 29–34): Home con barra laterale e riquadri, Calendario della settimana (foglio Settimana), finestra Nuova prenotazione con pannelli e turni come pulsanti, stesso stile per le altre finestre, più il foglio Sedute aperte. Resta escluso ciò che Excel non può dare: l'uso contemporaneo da più PC e la vista da telefono.

**Prossimo passo consigliato**: per 2–3 settimane annotare quante volte serve lavorare in due contemporaneamente (o il file risulta aperto da un collega) e chiedere all'assistenza informatica la risposta ai requisiti (R1–R7 per Access, P1–P7 per Lists + Power Apps, X1–X5 per Excel diviso). Con questi dati si decide se migrare e verso quale soluzione; la migrazione si può fare passo passo, con le stesse modalità usate per il file Excel.

---

# PARTE B — Analisi iniziale e piano (26/11/2026, mattina)

> Questa parte descrive il file **prima** degli interventi della Parte A. Numeri, problemi e proposte si riferiscono a quella versione; molte proposte sono state realizzate (vedi A.1), alcune in forma diversa (per esempio il modulo di prenotazione).

## 1. Sintesi

Il file fa il suo lavoro da 5 anni (dal febbraio 2021): **6.832 prenotazioni** registrate, un calendario di **186 sedute** (gennaio 2025 – gennaio 2027) con 10 postazioni × 5 turni. Però è cresciuto per aggiunte successive, con macro registrate e mai riscritte, e oggi **produce dati sbagliati senza che nessuno se ne accorga**.

### I 5 problemi più gravi

| # | Problema | Effetto concreto |
|---|---|---|
| 1 | **La "Data Prenotazione" della maschera è ferma al 07/08/2026** (valore fisso in `Maschera!B5`) | Tutte le **544 prenotazioni più recenti** hanno una data di prenotazione falsa |
| 2 | **515 prenotazioni storiche (2021–2024) hanno `=OGGI()` come data di prenotazione** | Ogni giorno mostrano la data del giorno: **la data reale è persa** |
| 3 | ✅ **Risolto (26/11/2026)** — La colonna "Data" del Calendario era un valore fisso (08/01/2027) dalla riga 1449 in poi | Le 57 prenotazioni di gennaio 2027 finivano in elenco tutte con data esame 08/01/2027. Corretto dall'ufficio dopo l'analisi |
| 4 | **Le macro non controllano niente**: dove si clicca, campi obbligatori, formato della marca, doppioni, posti già occupati | Dati incompleti (182 telefoni mancanti, 26 marche mancanti), 104 doppie prenotazioni stessa persona/stesso giorno, possibili sovrascritture nel calendario |
| 5 | **Dati personali di ~5.000 persone dal 2021, senza regole di conservazione** | Rischio GDPR (minimizzazione, limitazione della conservazione). Decisione dell'ufficio: **conservare solo gli ultimi 18 mesi** (vedi §8) |

### Cosa propongo, in breve

1. **Subito (1–2 giorni):** fare un backup, far scrivere alla macro la data di prenotazione (B5), applicare la conservazione a 18 mesi (che elimina anche le 515 righe con `=OGGI()`). Le date di gennaio 2027 sono già state corrette.
2. **Breve periodo (2–3 settimane):** trasformare gli elenchi in *Tabelle Excel*, riscrivere le macro con controlli, aggiungere un modulo di inserimento guidato (UserForm), riorganizzare il calendario.
3. **Medio periodo:** cruscotto, stampe, ricerca, spostamento e annullamento prenotazioni, archiviazione annuale, regole privacy.
4. **Lungo periodo:** valutare il passaggio a uno strumento multiutente (Microsoft Lists + Power Apps, oppure Access) se il carico o il numero di operatori cresce.

---

## 2. Com'era fatto il file

### 2.1 Fogli

| Foglio | Ruolo | Dimensione | Note |
|---|---|---|---|
| **Calendario** | Griglia delle sedute: data, giorno, ora, 10 postazioni | 1.493 righe, 186 blocchi | 565 celle unite, 559 regole di formattazione condizionale |
| **MascheraAutoscuole** | Maschera per le sedute riservate alle autoscuole | 1 riga | `A5 = OGGI()` |
| **Maschera** | Maschera per i dati del candidato privatista | 1 riga (A5:H5) | Foglio attivo all'apertura |
| **Elenco Candidati** | Archivio storico delle prenotazioni | 6.835 righe × 8 colonne | Filtro automatico, 6.724 link `mailto:` |
| **Esami Autoscuole** | Archivio delle sedute per autoscuola | **2 righe** (2022 e 2023) | Funzione praticamente non usata |
| **Autoscuole** | Elenco delle 19 autoscuole (per il menu a tendina) | 19 righe | Nome definito `Autoscuole` = `A3:A65515` |

### 2.2 Come si lavora oggi

```mermaid
flowchart LR
    A[Operatore apre il Calendario] --> B[Scrive il COGNOME in una postazione libera]
    B --> C[Clicca sulla cella e preme 'Prenota Candidato']
    C --> D[La macro copia cognome, data, ora nella Maschera]
    D --> E[L'operatore scrive marca, nome, telefono, email]
    E --> F[Preme 'Archivia prenotazione esame']
    F --> G[La riga viene inserita in cima a Elenco Candidati]
    G --> H[La Maschera si svuota, il file si salva, torna al Calendario]
```

Per le autoscuole il flusso è simile: si sceglie l'autoscuola dal menu nella prima postazione, si preme **Prenota Autoscuola**, si scrive il numero di candidati, si preme **Archivia seduta**: la macro copia il nome dell'autoscuola nelle N−1 postazioni successive e archivia la riga in *Esami Autoscuole*.

### 2.3 Struttura di un blocco del Calendario

```
Riga h     │ Data │ N° Sett. │ Data │ Giorno │ Ora esame │ Elenco postazioni
Riga h+1   │      │          │      │        │           │ 1 │ 2 │ … │ 10
Riga h+2   │ =B(h-6)+3 │ =NUM.SETTIMANA │ =B │ =TESTO(B;"gggg") │ 08:30 │ G … P
Riga h+3…6 │      │          │ =B   │        │ 09:30 … 12:30 │ G … P
Riga h+7   │ (vuota)
```

- Le date sono **a catena**: ogni seduta = seduta precedente **+3 o +4 giorni** (due sedute a settimana); per saltare festività e chiusure qualcuno ha cambiato a mano l'incremento (+7, +10, +14, +18, +21, +25 in 11 punti).
- Le colonne B, C, E sono **celle unite** in verticale per ogni blocco.

---

## 3. Problemi critici sui dati (con prove)

### 3.1 Data Prenotazione bloccata al 07/08/2026 — **CRITICO**

- `Maschera!B5` contiene il **valore fisso** `07/08/2026`, non una formula e non viene aggiornato dalla macro.
- La macro *Archivia* (`Macro4`) cancella `A5` e `C5:H5` ma **non tocca B5**.
- **Effetto:** le righe 2–545 di *Elenco Candidati* (544 prenotazioni, tutte quelle fatte da agosto a oggi) hanno data prenotazione 07/08/2026.
- **Probabile causa:** B5 conteneva `=OGGI()` (come la maschera autoscuole), poi qualcuno ha fatto "Incolla valori" su di essa.

### 3.2 515 prenotazioni con `=OGGI()` nell'archivio — **CRITICO (dato perso)**

- La macro copia la riga della maschera con **Copia + Inserisci celle copiate**: si copiano anche le **formule**, non solo i valori.
- Quando B5 conteneva `=OGGI()`, la formula è finita in archivio: **515 righe** (prenotazioni con esame tra 03/2021 e 09/2024) mostrano sempre la data di oggi.
- **La data di prenotazione originale di quelle righe non è più recuperabile** dal file (si può solo cercare in vecchi backup).
- Stesso problema in *Esami Autoscuole*, colonna A (`=OGGI()` in entrambe le righe).

### 3.3 Date degli esami di gennaio 2027 sbagliate — **CRITICO**

- Nel Calendario la colonna **D** (data della riga, quella che la macro copia nella maschera) è una formula `=B…` fino alla riga 1448. **Dalla riga 1449 alla 1493 (30 celle)** contiene invece il valore fisso **08/01/2027**: probabilmente un blocco copiato e incollato come valori.
- Anche `B1449` (data del blocco dell’8 gennaio) è scritta a mano e spezza la catena delle formule.
- **Effetto verificato:** in *Elenco Candidati* ci sono **57 prenotazioni con esame 08/01/2027**, che corrispondono esattamente ai 57 posti occupati in tutte le sedute di gennaio 2027 (14 + 15 + 15 + 12 + 0 + 1). In realtà solo 14 sono dell'8 gennaio: **43 candidati risultano convocati nel giorno sbagliato**.
- **Va corretto prima delle convocazioni di gennaio.**

### 3.4 Altri problemi di qualità dei dati

| Controllo | Risultato | Causa probabile |
|---|---|---|
| Marca operativa mancante | 26 righe | Nessun campo obbligatorio |
| Marca non nel formato `01SI`/`02SI` + 6 cifre | 21 righe (6.785 su 6.806 sono corrette; 415 iniziano con `01SI`) | Nessuna validazione in maschera; la vecchia convalida della colonna A accetta solo `02SI` |
| Marca trasformata in data (es. anno 7061) | 4 righe | `Maschera!A5` è formattata come **ora (h:mm)**: Excel converte il testo digitato |
| Marca usata più volte | 628 codici | Da verificare: rinvio della stessa pratica o errore di battitura |
| Stessa persona, stessa data esame | 104 doppioni | Nessun controllo duplicati |
| Telefono mancante | 182 righe | — |
| Telefono salvato come **numero** | 6.585 righe | Un fisso perderebbe lo zero iniziale: nei dati solo 2 casi (i 49 numeri a 9 cifre sono quasi tutti vecchi cellulari). Colonna di tipi misti (numeri e testo) |
| Due telefoni nello stesso campo | 57 righe (20 cifre) | Manca un campo "Telefono 2" |
| Email terminate con `;` | 6.695 | Probabilmente voluto (per incollare in Outlook), ma sporca il dato |
| Email non valide | 46 | Nessuna validazione |
| Data esame precedente alla prenotazione | 6 righe | Errore di inserimento |
| Ora esame non valida (es. `,`) | 24 righe | Nessuna validazione |
| Cognomi in minuscolo o con spazi in più | 90 / 15 | Nessuna normalizzazione |
| Autoscuola con spazio finale (`"Galuppo "`) | 1 | Rompe confronti e conteggi |
| Orario `00:00` o spazio nel Calendario | 5 righe (329, 772, 824, 1210, 1379) | Modifiche manuali |
| Cognome diverso tra Calendario ed Elenco (es. una lettera finale) | 1 caso nelle sedute future | Il cognome si scrive due volte, a mano |
| Cognomi nel Calendario senza prenotazione archiviata | 4 casi nelle sedute future | Prenotazione segnata nel Calendario ma mai archiviata |

---

## 4. Analisi delle macro VBA

### 4.1 Elenco delle macro

| Modulo | Macro | Usata da | Stato |
|---|---|---|---|
| Modulo3 | `inserisciCandidato` | Pulsante **Prenota Candidato** (Calendario) | In uso |
| Modulo1 | `Macro4` | Pulsante **Archivia prenotazione esame** (Maschera) | In uso |
| Modulo5 | `Seduta_Autoscuola` | Pulsante **Prenota Autoscuola** (Calendario) | In uso |
| Modulo5 | `ArchiviaSeduta` | Pulsante **Archivia seduta** (MascheraAutoscuole) | In uso |
| Modulo1 | `Macro1`, `Macro2`, `Macro3`, `Macro5` | — | **Codice morto** (Macro2 cita un foglio `candidati` che non esiste; Macro5 salva su un percorso `D:\…` di un altro PC) |
| Modulo2 | `Macro6` (solo `Save`) | — | Codice morto |
| Modulo3 | `Macro8`, `Macro9` | — | Codice morto, celle fisse |
| Modulo4 | `Macro7`, `Macro10`, `Macro11` | — | Codice morto, celle fisse (D84, F84) |

**12 macro su 16 non servono** e confondono chi deve fare manutenzione.

### 4.2 Problemi di `inserisciCandidato` e `Seduta_Autoscuola`

1. **10 blocchi `If` identici** (uno per postazione), ~220 righe, quando basterebbero 10 righe: la data è sempre nella colonna D e l'ora nella colonna F della stessa riga, qualunque sia la postazione.
2. **Funziona per caso:** dopo il primo `If` vero la macro attiva un altro foglio, quindi gli `If` successivi leggono `ActiveCell` sulla maschera (colonna A o C) e non scattano più. Se si modifica l'ordine delle istruzioni il comportamento cambia.
3. **Nessun controllo su dove si è cliccato:** se la cella attiva è fuori dalle colonne G–P, la macro copia comunque il suo contenuto in `C5` (cognome) e non imposta data e ora, senza avvisare.
4. **Nessun controllo che la cella non sia vuota** o che contenga un'autoscuola invece di un cognome.
5. **Incoerenza:** la postazione 1 incolla "valori e formati numerici", le postazioni 2–10 solo "valori".
6. Usa `Select`/`Copy`/`PasteSpecial`: lento, sporca gli appunti, fa sfarfallare lo schermo.

### 4.3 Problemi di `Macro4` (Archivia candidato)

1. **Nessuna validazione**: si possono archiviare righe vuote o incomplete.
2. **Copia formule** (vedi §3.2) e **non aggiorna la data prenotazione** (vedi §3.1).
3. **Inserisce in cima** (riga 2) spostando 6.800 righe a ogni salvataggio: lento, sposta la validazione dati (che oggi copre righe vecchie a caso, A5755:A6…), rompe riferimenti.
4. **Nessun controllo duplicati** (stessa marca, stessa persona/data).
5. `ActiveWorkbook.Save` senza gestione errori: se il file è aperto da un altro collega in sola lettura, la macro si ferma a metà.
6. Nessun legame tra la riga in archivio e la cella del Calendario (si collegano solo tramite il cognome: problema con gli omonimi).

### 4.4 Problemi di `ArchiviaSeduta` (autoscuole)

1. Legge il numero di candidati da `ActiveCell`: funziona **solo se l'operatore ha lasciato il cursore sulla cella C5**. Se clicca altrove, `i` assume un valore qualsiasi.
2. Copia il nome dell'autoscuola nelle N−1 celle a destra **senza controllare se sono già occupate** (può sovrascrivere candidati privatisti) **né se si esce dalla colonna P** (postazione 10).
3. `Dim i, j As Integer`: solo `j` è Integer, `i` è Variant.
4. Copia `=OGGI()` in archivio (vedi §3.2).

### 4.5 Problemi generali del progetto VBA

- Manca `Option Explicit` in tutti i moduli.
- Nessuna gestione errori (`On Error`), nessun messaggio all'operatore.
- Nomi non descrittivi (`Macro4`, `Modulo3`).
- Riferimenti a celle fissi nel codice (`"A5:H5"`, `"c5"`): se si aggiunge una colonna, tutto si rompe.
- Nessun commento utile, nessuna documentazione.

---

## 5. Struttura e modello dei dati

| Problema | Dettaglio | Best practice |
|---|---|---|
| **Calendario = dati + presentazione insieme** | Le prenotazioni esistono solo come cognomi dentro una griglia formattata | Separare i dati (tabella "Postazioni") dalla vista (calendario generato) |
| **Nessun identificativo** | Calendario ↔ Elenco collegati solo dal cognome | Un *ID Prenotazione* univoco in ogni riga |
| **Intervalli, non Tabelle** | Elenco, Autoscuole, Esami Autoscuole sono intervalli normali | *Tabelle Excel* (ListObject): si espandono da sole, riferimenti strutturati, filtri, stili |
| **Nome `Autoscuole` = A3:A65515** | Intervallo fisso enorme | `=tblAutoscuole[Nome]` |
| **Date a catena** | Un errore si propaga a tutte le sedute successive (com'è successo dalla riga 1449) | Date scritte (o generate da macro) una per riga, con foglio festività/chiusure |
| **Celle unite** | 565 unioni nel Calendario | Usare "Allinea al centro nelle colonne" o niente unioni: le unioni bloccano ordinamento, filtri, copia |
| **Formattazione condizionale frammentata** | 559 regole (3 per blocco), 735 stili differenziali | 2–3 regole su tutta l'area |
| **Validazione incoerente** | Postazioni G–P con elenco "Autoscuole" in modalità *Interrompi*: un cognome digitato viene rifiutato e si aggira con l'incolla | Validazione coerente con l'uso (vedi §11) |
| **Formati data americani** | `mm-dd-yy` in maschera ed elenco | `gg/mm/aaaa` |
| **Colonna Telefono numerica** | Zeri iniziali persi | Formato *Testo* |
| **Intestazioni incoerenti** | "Marca Operativa" vs "Marchetta Operativa", "Nome " con spazio, "N°Candidati" vs "N°posti" | Un dizionario dei campi unico |
| **Collegamenti esterni rotti** | 2 collegamenti a file su altri PC (`…\TS_GENNAIO_18_23.xls`, `C:\Users\…\OLD\PRENOTAZIONE QUIZ PRIVATI.xlsm`) e nome `Esami` che punta a un file esterno | Rimuoverli (*Dati › Modifica collegamenti › Interrompi*) |

---

## 6. Analisi UI/UX

Valutazione secondo le 10 euristiche di Nielsen, applicate a uno strumento di sportello usato tutti i giorni.

| Euristica | Situazione attuale | Valutazione |
|---|---|---|
| **1. Visibilità dello stato** | Nessuna conferma dopo l'archiviazione, nessuna indicazione dei posti liberi per seduta, non si vede subito quale seduta è "oggi" | 🔴 |
| **2. Linguaggio dell'utente** | Termini misti ("Marchetta"/"Marca"), pulsanti con verbi diversi ("Prenota", "Archivia") per azioni collegate | 🟡 |
| **3. Controllo e libertà** | Non si può annullare, spostare o cancellare una prenotazione in modo guidato; si interviene a mano in due fogli | 🔴 |
| **4. Coerenza** | Due maschere con disposizioni diverse; formati data diversi; font Tahoma nel calendario e Calibri altrove | 🟡 |
| **5. Prevenzione errori** | Nessuna validazione, nessun controllo doppioni, la macro accetta qualsiasi cella attiva | 🔴 |
| **6. Riconoscere piuttosto che ricordare** | L'operatore deve ricordare il flusso (scrivi il cognome → seleziona la cella → premi → completa → archivia); niente istruzioni a schermo | 🔴 |
| **7. Efficienza** | Per un candidato già presente (1.207 persone hanno più di una prenotazione) si riscrive tutto da capo; il calendario si scorre per 1.500 righe | 🔴 |
| **8. Design essenziale** | Il calendario mostra 2 anni di sedute passate; intestazioni ripetute ogni 8 righe | 🟡 |
| **9. Aiuto a capire gli errori** | Nessun messaggio; quando qualcosa va storto non se ne accorge nessuno (vedi le date sbagliate) | 🔴 |
| **10. Guida e documentazione** | Solo la scritta "inserire solo gli spazi bianchi" | 🟡 |

### Altri aspetti UX

- **Accessibilità:** il verde chiaro `#CCFFCC` usato per le celle occupate ha poco contrasto; lo stato è indicato **solo dal colore** (problema per chi ha difficoltà a distinguere i colori, WCAG 1.4.1). Font a 11 pt nelle maschere: piccolo per uso intensivo.
- **Navigazione:** 6 fogli tutti visibili, compresi quelli tecnici (Autoscuole); il file si apre sulla *Maschera* invece che su una pagina iniziale.
- **Privatisti e autoscuole hanno lo stesso aspetto** nel calendario: non si distinguono a colpo d'occhio.
- **Stampa:** il Calendario è impostato al 54% (illeggibile); manca una stampa "elenco convocati della seduta" pronta per la sala esami.
- **Mancano:** ricerca candidato, filtro "sedute future", contatore posti liberi, avvisi per sedute quasi piene.

---

## 7. Prestazioni e manutenibilità

| Aspetto | Situazione | Impatto |
|---|---|---|
| Inserimento in testa all'elenco | Sposta 6.800 righe e 6.724 link a ogni archiviazione | Rallentamenti crescenti |
| Link `mailto:` | 6.724 link (≈ 1,2 MB di XML, più di metà del file) | File pesante; i link si possono creare al bisogno con `=COLLEG.IPERTESTUALE` o una macro |
| Formattazione condizionale | 559 regole, 735 stili | Ricalcolo lento, file fragile |
| Formule volatili | `OGGI()` in archivio, `NUM.SETTIMANA`, `TESTO` × 186 | Ricalcoli inutili |
| Codice VBA | ~750 righe, di cui ~80% duplicate o inutilizzate | Difficile da modificare |
| Collegamenti esterni rotti | 2 | Avvisi all'apertura, errori di aggiornamento |

---

## 8. Sicurezza, privacy e GDPR

Il file contiene **dati personali** (nome, cognome, telefono, email, data esame) di circa **5.000 persone** dal 2021, trattati da un ufficio pubblico.

| Principio (art. 5 GDPR) | Situazione | Azione |
|---|---|---|
| **Limitazione della conservazione** | Dati dal febbraio 2021 tutti nello stesso file, nessuna regola di cancellazione | **Decisione: 18 mesi** dalla data esame (da formalizzare con il DPO). Al 26/11/2026 la soglia è il 26/05/2025: restano **2.028 prenotazioni** (≈ 1.780 persone), si eliminano **4.790** righe più 14 senza data esame. Tra quelle eliminate ci sono **tutte le 515 righe con `=OGGI()`** |
| **Minimizzazione** | Il dato è necessario per convocare il candidato, ma dopo l'esame telefono ed email non servono più | Anonimizzare i contatti dopo l'esame o dopo X mesi |
| **Integrità e riservatezza** | Il file sta in una cartella condivisa (`PUBBLICA`) sul PC di un collega dello stesso ufficio | Verificare che la condivisione sia limitata agli operatori dell'ufficio (non "Everyone"/tutti gli utenti di rete); prevedere un backup, perché se quel PC si guasta o è spento il file non è raggiungibile. In prospettiva, una cartella del server o di SharePoint dell'ente |
| **Esattezza** | Date di prenotazione ed esame sbagliate (vedi §3) | Correzione dati + validazioni |
| **Responsabilizzazione** | Non si sa chi ha inserito o modificato una prenotazione | Registrare operatore e data/ora di ogni operazione (`Application.UserName`, `Now`) |

Altri punti:
- Le macro sono necessarie: firmare il progetto VBA con un certificato dell'ente oppure mettere il file in un *Percorso attendibile*, così non si chiede agli utenti di abilitare macro a caso.
- La protezione dei fogli con password in Excel **non è una misura di sicurezza** (si aggira facilmente): serve a evitare errori, non a proteggere i dati. La riservatezza va garantita con i permessi sulla cartella.
- Se il file viene inviato per email (es. a un collega), contiene l'intero archivio: preferire esportazioni filtrate.

---

## 9. Statistiche d'uso

Ricavate dai dati del file; utili per dimensionare e per monitorare i miglioramenti.

| Indicatore | Valore |
|---|---|
| Prenotazioni in archivio | 6.832 (esami da 03/2021 a 01/2027) |
| Persone distinte (cognome + nome) | ≈ 5.054 |
| Persone con più di una prenotazione | ≈ 1.207 (fino a 10 prenotazioni a testa) |
| Prenotazioni per anno di esame | 2021: 1.111 · 2022: 1.017 · 2023: 937 · 2024: 763 · 2025: 1.136 · 2026: 1.278 |
| Sedute in calendario | 186 (due a settimana, martedì e venerdì; nessuna in giorni festivi) |
| Posti per i privatisti | di norma 3 per turno (raramente 4) × 5 turni = 15 per seduta; le postazioni 5–10 del file non sono mai state usate, la 4ª solo 21 volte |
| Occupazione dei 3 posti per turno (gen 2025 – gen 2027, file originale) | ≈ 88% |
| Anticipo mediano prenotazione → esame | ≈ 167 giorni (90° percentile ≈ 560) — **dato inaffidabile** per i problemi del §3 |
| Sedute future al 26/11/2026 | 13, con 162 posti prenotati |
| Uso della funzione "Esami Autoscuole" | 2 righe in 5 anni |

> Correzione del 26/11/2026: la prima versione calcolava l'occupazione su 10 postazioni (26,6%). In realtà ai privatisti sono riservati 3 posti per turno (a volte 4); il resto della sala è per i candidati delle autoscuole, gestiti fuori da questo file.

---

## 10. Tabella delle criticità

Gravità: 🔴 alta · 🟠 media · 🟡 bassa — Sforzo: S (ore) · M (giorni) · L (settimane)

| ID | Area | Criticità | Gravità | Sforzo | Fase |
|---|---|---|---|---|---|
| C01 | Dati | Data prenotazione fissa al 07/08/2026 (544 righe) | 🔴 | S | 0 |
| C02 | Dati | `=OGGI()` in 515 righe di archivio + Esami Autoscuole | 🔴 | S | 0 |
| C03 | Dati | Colonna D del Calendario fissa dalla riga 1449 → 43 date esame sbagliate | ✅ risolto | — | — |
| C04 | VBA | Archiviazione senza validazioni | 🔴 | M | 2 |
| C05 | VBA | `ArchiviaSeduta` può sovrascrivere postazioni occupate | 🔴 | S | 0/2 |
| C06 | Privacy | Nessuna regola di conservazione (decisione: 18 mesi), permessi della cartella condivisa da verificare | 🔴 | M | 0/5 |
| C07 | Dati | Marca in formato ora → convertita in data | 🟠 | S | 0 |
| C08 | Dati | Telefono numerico, zeri persi | 🟠 | S | 1 |
| C09 | Modello | Nessun ID, legame solo per cognome | 🟠 | M | 1 |
| C10 | Modello | Date a catena, festività gestite a mano | 🟠 | M | 1 |
| C11 | UX | Flusso da ricordare, nessuna conferma o messaggio | 🟠 | M | 3 |
| C12 | UX | Nessuna ricerca, spostamento o annullamento | 🟠 | M | 4 |
| C13 | VBA | 12 macro inutilizzate, codice duplicato | 🟡 | S | 2 |
| C14 | Prestazioni | Inserimento in testa, 6.724 link, 559 regole FC | 🟡 | M | 1 |
| C15 | Manutenzione | Collegamenti esterni rotti | 🟡 | S | 0 |
| C16 | UX | Accessibilità (contrasto, solo colore, font piccoli) | 🟡 | S | 3 |
| C17 | Dati | Doppioni (104 persona/data, 628 marche) | 🟡 | M | 1 |

---

## 11. Piano di miglioramento per fasi

### Fase 0 — Messa in sicurezza (1–2 giorni, **da fare subito**)

| # | Attività | Come |
|---|---|---|
| 0.1 | **Backup** | Copia datata del file prima di ogni intervento (`PRENOTAZIONE_QUIZ_PRIVATI_BACKUP_2026-11-26.xlsm`) |
| 0.2 | ✅ **Date di gennaio 2027** | Già corrette dall'ufficio il 26/11/2026. Resta da controllare che in *Elenco Candidati* le righe di gennaio 2027 abbiano la data giusta e, se erano già partite convocazioni, avvisare i candidati. Per evitare che ricapiti, usare il controllo del §13.5. |
| 0.3 | **Data prenotazione** | Non usare né formule né valori fissi in `Maschera!B5`: la macro deve scriverci `Date` al momento dell'archiviazione. **Correzione rapida** nella `Macro4` attuale: aggiungere come prima riga `Range("B5").Value = Date`. Soluzione completa al §13.3. Per le 544 righe con 07/08/2026 (rientrano tutte nei 18 mesi): se possibile ricostruire la data da altre fonti (email, ricevute); altrimenti segnarle come "data non attendibile" in una colonna note. |
| 0.4 | **Conservazione a 18 mesi** | Copia di backup, poi filtro su *data esame* < oggi − 18 mesi (al 26/11/2026: prima del 26/05/2025) ed eliminazione delle righe filtrate (4.790 + 14 senza data esame). Così spariscono anche le **515 righe con `=OGGI()`**, tutte con esame tra il 2021 e il 2024. Il backup con lo storico va conservato solo se il DPO lo ritiene necessario, in cartella riservata, e cancellato alla scadenza. Da ripetere ogni mese (o con la macro `PulisciStorico`, Fase 5). |
| 0.5 | **Esami Autoscuole** | Stessa correzione su colonna A; in `MascheraAutoscuole!A5` togliere `=OGGI()`. |
| 0.6 | **Formato della marca** | `Maschera!A5` e colonna A dell'elenco in formato *Testo*. |
| 0.7 | **Protezione minima in `ArchiviaSeduta`** | Controllo celle libere e limite colonna P (codice al §13.4). |
| 0.8 | **Collegamenti esterni** | Interrompere i 2 collegamenti e cancellare il nome `Esami`. |
| 0.9 | **Cartella condivisa** | Verificare che la condivisione sul PC del collega sia aperta solo agli operatori dell'ufficio e che esista un backup del file. |

### Fase 1 — Bonifica dei dati e nuovo modello (1 settimana)

**Obiettivo:** dati puliti, in tabelle, con un identificativo.

1. **Convertire in Tabelle Excel** (Ctrl+T) con nomi chiari:

   | Tabella | Foglio | Colonne principali |
   |---|---|---|
   | `tblPrenotazioni` | Prenotazioni (ex Elenco Candidati) | **ID**, MarcaOperativa, DataPrenotazione, Cognome, Nome, Telefono, Telefono2, Email, DataEsame, OraEsame, Postazione, **Stato** (Prenotato / Annullato / Spostato / Presente / Assente), Operatore, DataOraInserimento, Note |
   | `tblSedute` | Sedute (nuovo) | IDSeduta, Data, Ora, Postazione (1–10), Tipo (Privatista / Autoscuola / Bloccata), Autoscuola, IDPrenotazione |
   | `tblAutoscuole` | Configurazione | Nome, Attiva (Sì/No), Telefono, Email |
   | `tblChiusure` | Configurazione | Data, Motivo (festività nazionale, patrono, chiusura ufficio) |
   | `tblParametri` | Configurazione | Postazioni per turno, orari dei turni, giorni di seduta, mesi di conservazione (18) |

2. **Pulizia dei dati** (con Power Query o macro una tantum):
   - cognome/nome: `MAIUSC(ANNULLA.SPAZI(…))`;
   - email: togliere `;` finale, minuscolo, segnalare quelle non valide;
   - telefono: testo; separare i 57 doppi numeri in Telefono2; ripristinare lo `0` iniziale dei fissi a 9 cifre (2 casi; macro `ConvertiTelefoniInTesto.bas`);
   - marca: segnalare quelle fuori formato e le 4 convertite in data;
   - doppioni: elenco da verificare a mano (104 persona/data; 628 marche ripetute);
   - "Galuppo " → "Galuppo".
3. **ID prenotazione** progressivo (es. `P-2026-00545`), generato dalla macro.
4. **Inserimento in coda** alla tabella invece che in testa; ordinamento con filtro quando serve.
5. **Telefono ed email senza link `mailto:` fissi**: il file passa da ~900 KB a ~400 KB.
6. **Conservazione a 18 mesi:** le prenotazioni con esame più vecchio di 18 mesi si eliminano (non si archiviano in un altro file, salvo diversa indicazione del DPO).

### Fase 2 — Riscrittura delle macro (1–2 settimane)

**Principi:**
- `Option Explicit` in ogni modulo, nomi in italiano chiaro (`modPrenotazioni`, `PrenotaCandidato`, `ArchiviaPrenotazione`).
- Niente `Select`/`Copy`/`PasteSpecial`: assegnazione diretta di `.Value`.
- Costanti per colonne e fogli, oppure riferimenti a Tabelle (`ListObject`): se si aggiunge una colonna il codice non si rompe.
- Gestione errori con messaggio chiaro e ripristino di `ScreenUpdating`/`EnableEvents`.
- **Validazioni prima di scrivere** (§13.3): campi obbligatori, formato marca `01SI######` o `02SI######`, email, telefono, data esame futura, posto libero, doppioni.
- **Conferma riepilogativa** prima di archiviare ("Prenotare ROSSI MARIO per martedì 12/01/2027 ore 09:30, postazione 3?").
- **Registro operazioni** (foglio nascosto `Log`): data/ora, operatore, azione, ID.
- Nuove funzioni: `AnnullaPrenotazione`, `SpostaPrenotazione`, `CercaCandidato`, `GeneraSedute` (crea le sedute di un periodo saltando `tblChiusure`), `StampaConvocati`.
- Eliminare le 12 macro inutilizzate; esportare i moduli `.bas` in una cartella sotto controllo versione (anche solo una cartella datata).

### Fase 3 — Nuova interfaccia (1–2 settimane)

Dettaglio nei wireframe del §12.

1. **Foglio "Home"** che si apre all'avvio: pulsanti grandi per le azioni principali, contatori (sedute della settimana, posti liberi, prenotazioni di oggi), avvisi (sedute piene, dati da completare).
2. **UserForm "Nuova prenotazione"** al posto della Maschera:
   - campo ricerca: digitando il cognome compaiono le persone già presenti → compila nome, telefono, email in un clic (utile per i 1.207 ripetenti);
   - scelta seduta da menu con **solo le sedute future con posti liberi** e il numero di posti rimasti;
   - validazione mentre si scrive (bordo rosso + messaggio sotto il campo, non solo un popup alla fine);
   - ordine di tabulazione logico; Invio = Conferma, Esc = Annulla;
   - riepilogo e conferma.
3. **Calendario come vista**, non come archivio:
   - mostra per default **solo dalla settimana corrente in avanti** (le sedute passate su richiesta);
   - riga della seduta di oggi evidenziata;
   - colori + **icone/testo** per lo stato: libero (bianco), privatista (azzurro, "P"), autoscuola (arancio + nome), bloccato (grigio). Legenda sempre visibile;
   - contatore "posti liberi" per ogni turno e seduta;
   - doppio clic su un posto libero → apre la UserForm con data, ora e postazione già impostate; doppio clic su un posto occupato → scheda del candidato (sposta / annulla / modifica).
4. **Coerenza visiva:**
   - un solo font (Calibri o Aptos), 12 pt per i dati e 14 pt per le intestazioni;
   - palette ridotta con contrasto almeno 4,5:1 (WCAG AA);
   - formati `gg/mm/aaaa` e `hh:mm` ovunque;
   - intestazioni bloccate, righe alternate tenui nelle tabelle.
5. **Fogli tecnici nascosti** (Configurazione, Log, Sedute) e struttura cartella protetta (per evitare spostamenti o cancellazioni accidentali di fogli).
6. **Guida rapida** in un foglio "Istruzioni" + suggerimenti (messaggi di input della convalida dati) sui campi.

### Fase 4 — Funzioni aggiuntive (1–2 settimane, a priorità)

| Priorità | Funzione | Valore |
|---|---|---|
| Alta | **Stampa elenco convocati** per seduta (A4 verticale, ordinato per ora e postazione, con colonna firma/presenza) | Pronta per la sala esami |
| Alta | **Annulla / sposta prenotazione** con aggiornamento automatico di calendario ed elenco | Oggi è manuale su 2 fogli |
| Alta | **Ricerca** per cognome, marca, telefono | Risposte rapide allo sportello e al telefono |
| Media | **Esito/presenza** (Presente, Assente, Promosso, Respinto) | Statistiche, gestione ripetenti |
| Media | **Esporta email della seduta** (lista separata da `;` negli appunti) | Sostituisce i `;` salvati nel dato |
| Media | **Generazione sedute** da parametri e chiusure | Fine delle date a catena |
| Media | **Cruscotto** con occupazione per mese, prenotazioni per settimana, anticipo medio | Programmazione delle sedute |
| Bassa | Modello email/SMS di convocazione precompilato | Meno errori nelle comunicazioni |

### Fase 5 — Regole, privacy e manutenzione (continua)

1. Formalizzare con il DPO il periodo di conservazione deciso (**18 mesi dalla data esame**) e la base giuridica; inserirlo in `tblParametri`.
2. Macro `PulisciStorico`: elimina le prenotazioni con esame più vecchio di 18 mesi (con conferma e conteggio delle righe); facoltativo: tenere un conteggio anonimo per mese per le statistiche.
3. Accesso alla cartella solo per gli operatori; backup automatico giornaliero (copia datata, conservata 30 giorni).
4. Progetto VBA firmato o file in *Percorso attendibile*.
5. Un **responsabile del file** e un **registro delle modifiche** (foglio "Versioni": data, versione, cosa è cambiato).
6. Breve formazione (30 minuti) per gli operatori sul nuovo flusso.

### Calendario indicativo

| Settimana | Attività | Risultato |
|---|---|---|
| 1 | Fase 0 + inizio Fase 1 | Date corrette, file al sicuro |
| 2 | Fase 1 | Dati puliti in tabelle |
| 3–4 | Fase 2 | Macro nuove e testate |
| 4–5 | Fase 3 | Home, UserForm, calendario nuovo |
| 6–7 | Fase 4 (priorità alta) + collaudo con gli operatori | Messa in produzione |
| Continuo | Fase 5 | Manutenzione e privacy |

> **Consiglio di metodo:** sviluppare la nuova versione su una **copia**, usare per 1–2 settimane i due file in parallelo su sedute di prova, poi migrare i dati e passare al nuovo file in una data stabilita (es. inizio mese).

---

## 12. Riprogettazione dell'interfaccia (wireframe)

### 12.1 Home

```
┌──────────────────────────────────────────────────────────────────────────┐
│  PRENOTAZIONE QUIZ — CANDIDATI PRIVATISTI                 Operatore: ___ │
├──────────────────────────────────────────────────────────────────────────┤
│                                                                          │
│   ┌────────────────────┐  ┌────────────────────┐  ┌────────────────────┐ │
│   │  ➕ NUOVA           │  │  🔍 CERCA          │  │  📅 CALENDARIO     │ │
│   │     PRENOTAZIONE   │  │     CANDIDATO      │  │                    │ │
│   └────────────────────┘  └────────────────────┘  └────────────────────┘ │
│   ┌────────────────────┐  ┌────────────────────┐  ┌────────────────────┐ │
│   │  🏫 SEDUTA          │  │  🖨 STAMPA          │  │  📊 STATISTICHE    │ │
│   │     AUTOSCUOLA     │  │     CONVOCATI      │  │                    │ │
│   └────────────────────┘  └────────────────────┘  └────────────────────┘ │
│                                                                          │
│   PROSSIME SEDUTE                                 posti liberi           │
│   Ven 27/11/2026  ████████████░░░░░░░░             18 / 50               │
│   Mar 01/12/2026  ██████░░░░░░░░░░░░░░             35 / 50               │
│   Ven 04/12/2026  ██░░░░░░░░░░░░░░░░░░             46 / 50               │
│                                                                          │
│   ⚠ 3 prenotazioni senza telefono  ·  ⚠ 1 cognome diverso dal Calendario  │
└──────────────────────────────────────────────────────────────────────────┘
```

### 12.2 UserForm "Nuova prenotazione"

```
┌─ Nuova prenotazione ───────────────────────────────────────────┐
│                                                                │
│  Cerca candidato già presente:  [ ROSS_______________ ] 🔍     │
│     ▸ ROSSI MARIO      · ultima prenotazione 12/05/2026        │
│     ▸ ROSSINI ANNA     · ultima prenotazione 03/02/2025        │
│                                                                │
│  DATI CANDIDATO                                                │
│  Cognome *   [ ROSSI              ]  Nome *  [ MARIO         ] │
│  Telefono *  [ 3331234567         ]  Tel. 2  [               ] │
│  Email       [ mario.rossi@…      ]                            │
│                                                                │
│  PRATICA                                                       │
│  Marca operativa *  [ 02SI______ ]  ✖ formato: 01SI/02SI+6 cifre│
│                                                                │
│  ESAME                                                         │
│  Seduta *  [ Mar 01/12/2026 — 35 posti liberi        ▼ ]       │
│  Turno *   ( ) 08:30 (7)  (•) 09:30 (6)  ( ) 10:30 (8) …       │
│  Postazione: 4 (assegnata automaticamente, modificabile)       │
│                                                                │
│  * obbligatorio                                                │
│                                   [ Annulla ]  [ ✔ Prenota ]   │
└────────────────────────────────────────────────────────────────┘
```

### 12.3 Calendario (vista)

```
 SEDUTE DAL 23/11/2026   [◀ settimana]  [Oggi]  [settimana ▶]   [ ] mostra passate
 Legenda:  ░ libero   P privatista   A autoscuola   ▓ bloccato

 ┌──────────────┬───────┬─────┬─────┬─────┬─────┬─────┬─────┬─────┬─────┬─────┬─────┬────────┐
 │ Seduta       │ Ora   │  1  │  2  │  3  │  4  │  5  │  6  │  7  │  8  │  9  │ 10  │ Liberi │
 ├──────────────┼───────┼─────┼─────┼─────┼─────┼─────┼─────┼─────┼─────┼─────┼─────┼────────┤
 │ Ven 27/11/26 │ 08:30 │P ROS│P BIA│A Elsa────────────│  ░  │  ░  │  ░  │  ░  │  ░  │   5    │
 │  ▶ OGGI      │ 09:30 │P VER│  ░  │  ░  │  ░  │  ░  │  ░  │  ░  │  ░  │  ░  │  ░  │   9    │
 │              │ …     │     │     │     │     │     │     │     │     │     │     │        │
 └──────────────┴───────┴─────┴─────┴─────┴─────┴─────┴─────┴─────┴─────┴─────┴─────┴────────┘
   Doppio clic su ░ = prenota  ·  doppio clic su P/A = dettagli, sposta, annulla
```

### 12.4 Palette consigliata (contrasto AA con testo scuro `#1F2937`)

| Stato | Sfondo | Testo / simbolo |
|---|---|---|
| Libero | `#FFFFFF` | — |
| Privatista | `#DBEAFE` (azzurro) | "P" + cognome |
| Autoscuola | `#FFEDD5` (arancio) | "A" + nome autoscuola |
| Bloccato / chiuso | `#E5E7EB` (grigio) | "—" |
| Seduta di oggi | bordo `#2563EB` spesso | "▶ OGGI" |
| Errore campo | bordo `#DC2626` | messaggio sotto il campo |

---

## 13. Codice VBA di riferimento

> Esempi pronti da adattare. Tengono la struttura attuale del Calendario (data in colonna D, ora in colonna F, postazioni G–P), così si possono usare **già nella Fase 0–2** senza aspettare il nuovo modello.

### 13.1 Costanti comuni (`modCostanti`)

```vba
Option Explicit

Public Const FOGLIO_CALENDARIO As String = "Calendario"
Public Const FOGLIO_MASCHERA As String = "Maschera"
Public Const FOGLIO_MASCHERA_AUTOSCUOLE As String = "MascheraAutoscuole"
Public Const FOGLIO_ELENCO As String = "Elenco Candidati"
Public Const FOGLIO_ESAMI_AUTOSCUOLE As String = "Esami Autoscuole"

Public Const COL_DATA_RIGA As Long = 4          ' D
Public Const COL_ORA As Long = 6                ' F
Public Const COL_PRIMA_POSTAZIONE As Long = 7   ' G
Public Const COL_ULTIMA_POSTAZIONE As Long = 16 ' P
```

### 13.2 Prenota candidato (sostituisce `inserisciCandidato`: da ~220 a ~40 righe)

```vba
Option Explicit

Public Sub PrenotaCandidato()
    Dim cella As Range, wsCal As Worksheet
    Dim dataEsame As Variant, oraEsame As Variant

    Set cella = ActiveCell
    Set wsCal = ThisWorkbook.Worksheets(FOGLIO_CALENDARIO)

    If Not cella.Worksheet Is wsCal Then
        MsgBox "Vai al Calendario e seleziona la postazione del candidato.", vbExclamation, "Prenotazione"
        Exit Sub
    End If
    If cella.Column < COL_PRIMA_POSTAZIONE Or cella.Column > COL_ULTIMA_POSTAZIONE Then
        MsgBox "Seleziona una postazione (colonne da G a P) nella riga dell'orario.", vbExclamation, "Prenotazione"
        Exit Sub
    End If
    If Len(Trim$(CStr(cella.Value))) = 0 Then
        MsgBox "Scrivi prima il COGNOME del candidato nella postazione.", vbExclamation, "Prenotazione"
        Exit Sub
    End If

    dataEsame = wsCal.Cells(cella.Row, COL_DATA_RIGA).Value
    oraEsame = wsCal.Cells(cella.Row, COL_ORA).Value
    If Not IsDate(dataEsame) Or Not IsNumeric(oraEsame) Or Len(CStr(oraEsame)) = 0 Then
        MsgBox "Nella riga selezionata mancano data o ora dell'esame.", vbCritical, "Prenotazione"
        Exit Sub
    End If

    With ThisWorkbook.Worksheets(FOGLIO_MASCHERA)
        .Range("C5").Value = UCase$(Trim$(CStr(cella.Value)))
        .Range("G5").Value = CDate(dataEsame)
        .Range("H5").Value = oraEsame
        .Range("B5").Value = Date              ' data prenotazione = oggi, come VALORE
        .Activate
        .Range("A5").Select                    ' il cursore va sulla marca operativa
    End With
End Sub
```

### 13.3 Archivia prenotazione (sostituisce `Macro4`)

```vba
Option Explicit

Public Sub ArchiviaPrenotazione()
    Dim m As Worksheet, wsEl As Worksheet
    Dim errori As String, marca As String, email As String, tel As String
    Dim dest As Long

    Set m = ThisWorkbook.Worksheets(FOGLIO_MASCHERA)
    Set wsEl = ThisWorkbook.Worksheets(FOGLIO_ELENCO)

    marca = UCase$(Trim$(CStr(m.Range("A5").Value)))
    email = LCase$(Trim$(Replace(CStr(m.Range("F5").Value), ";", "")))
    tel = Trim$(CStr(m.Range("E5").Value))

    ' --- Validazioni ---
    If Not marca Like "0[12]SI######" Then errori = errori & "• Marca operativa: formato 01SI o 02SI seguito da 6 cifre" & vbLf
    If Len(Trim$(CStr(m.Range("C5").Value))) = 0 Then errori = errori & "• Cognome obbligatorio" & vbLf
    If Len(Trim$(CStr(m.Range("D5").Value))) = 0 Then errori = errori & "• Nome obbligatorio" & vbLf
    If Len(tel) < 9 Then errori = errori & "• Telefono obbligatorio (almeno 9 cifre)" & vbLf
    If Len(email) > 0 And Not email Like "?*@?*.?*" Then errori = errori & "• Email non valida" & vbLf
    If Not IsDate(m.Range("G5").Value) Then
        errori = errori & "• Data esame mancante: usa 'Prenota candidato' dal Calendario" & vbLf
    ElseIf CDate(m.Range("G5").Value) < Date Then
        errori = errori & "• La data esame è già passata" & vbLf
    End If

    If Len(errori) > 0 Then
        MsgBox "Correggi questi dati prima di archiviare:" & vbLf & vbLf & errori, vbExclamation, "Dati incompleti"
        Exit Sub
    End If

    ' --- Doppioni ---
    If Application.WorksheetFunction.CountIf(wsEl.Columns(1), marca) > 0 Then
        If MsgBox("La marca " & marca & " è già presente in archivio." & vbLf & _
                  "Si tratta di un rinvio della stessa pratica?", vbQuestion + vbYesNo, "Marca già usata") = vbNo Then Exit Sub
    End If

    ' --- Conferma ---
    If MsgBox("Confermi la prenotazione di " & UCase$(m.Range("C5").Value) & " " & UCase$(m.Range("D5").Value) & vbLf & _
              "per " & Format$(m.Range("G5").Value, "dddd dd/mm/yyyy") & " alle " & Format$(m.Range("H5").Value, "hh:mm") & "?", _
              vbQuestion + vbYesNo, "Conferma prenotazione") = vbNo Then Exit Sub

    On Error GoTo Errore
    Application.ScreenUpdating = False

    ' --- Scrittura in CODA, solo valori ---
    dest = wsEl.Cells(wsEl.Rows.Count, 3).End(xlUp).Row + 1
    wsEl.Cells(dest, 1).NumberFormat = "@"
    wsEl.Cells(dest, 5).NumberFormat = "@"
    wsEl.Cells(dest, 1).Value = marca
    wsEl.Cells(dest, 2).Value = Date
    wsEl.Cells(dest, 3).Value = UCase$(Trim$(m.Range("C5").Value))
    wsEl.Cells(dest, 4).Value = UCase$(Trim$(m.Range("D5").Value))
    wsEl.Cells(dest, 5).Value = tel
    wsEl.Cells(dest, 6).Value = email
    wsEl.Cells(dest, 7).Value = CDate(m.Range("G5").Value)
    wsEl.Cells(dest, 8).Value = m.Range("H5").Value
    wsEl.Cells(dest, 9).Value = Application.UserName     ' operatore
    wsEl.Cells(dest, 10).Value = Now                      ' data/ora inserimento

    m.Range("A5:H5").ClearContents
    ThisWorkbook.Save
    Application.ScreenUpdating = True

    MsgBox "Prenotazione archiviata.", vbInformation, "Fatto"
    ThisWorkbook.Worksheets(FOGLIO_CALENDARIO).Activate
    Exit Sub

Errore:
    Application.ScreenUpdating = True
    MsgBox "Errore durante l'archiviazione: " & Err.Description & vbLf & _
           "La prenotazione potrebbe non essere stata salvata: controlla l'elenco.", vbCritical, "Errore"
End Sub
```

> La versione completa e aggiornata di questa macro è nel file `ArchiviaPrenotazione.bas`.
> Note: aggiungere le intestazioni "Operatore" e "Inserito il" nelle colonne I e J dell'elenco. Dopo la Fase 1 `dest` diventa `tblPrenotazioni.ListRows.Add`.

### 13.4 Archivia seduta autoscuola sicura (sostituisce `ArchiviaSeduta`)

```vba
Option Explicit

' Da usare con la cella della PRIMA postazione dell'autoscuola selezionata nel Calendario
Public Sub ArchiviaSedutaAutoscuola()
    Dim wsCal As Worksheet, ma As Worksheet, wsEA As Worksheet
    Dim prima As Range, n As Long, k As Long, dest As Long

    Set wsCal = ThisWorkbook.Worksheets(FOGLIO_CALENDARIO)
    Set ma = ThisWorkbook.Worksheets(FOGLIO_MASCHERA_AUTOSCUOLE)
    Set wsEA = ThisWorkbook.Worksheets(FOGLIO_ESAMI_AUTOSCUOLE)

    If Not ActiveCell.Worksheet Is wsCal Then
        MsgBox "Seleziona nel Calendario la prima postazione dell'autoscuola.", vbExclamation: Exit Sub
    End If
    Set prima = ActiveCell
    If prima.Column < COL_PRIMA_POSTAZIONE Or prima.Column > COL_ULTIMA_POSTAZIONE Then
        MsgBox "Seleziona una postazione (colonne da G a P).", vbExclamation: Exit Sub
    End If

    n = Val(ma.Range("C5").Value)                 ' numero candidati letto dalla cella, non da ActiveCell
    If n < 1 Then MsgBox "Indica il numero di candidati in C5.", vbExclamation: Exit Sub
    If prima.Column + n - 1 > COL_ULTIMA_POSTAZIONE Then
        MsgBox "Posti insufficienti nel turno: da questa postazione ne restano " & _
               COL_ULTIMA_POSTAZIONE - prima.Column + 1 & ".", vbExclamation: Exit Sub
    End If
    For k = 1 To n - 1
        If Len(Trim$(CStr(prima.Offset(0, k).Value))) > 0 Then
            MsgBox "La postazione " & prima.Column - COL_PRIMA_POSTAZIONE + 1 + k & " è già occupata.", vbExclamation
            Exit Sub
        End If
    Next k

    For k = 1 To n - 1
        prima.Offset(0, k).Value = prima.Value
    Next k

    dest = wsEA.Cells(wsEA.Rows.Count, 2).End(xlUp).Row + 1
    wsEA.Cells(dest, 1).Value = Date                                   ' valore, non OGGI()
    wsEA.Cells(dest, 2).Value = prima.Value
    wsEA.Cells(dest, 3).Value = n
    wsEA.Cells(dest, 4).Value = wsCal.Cells(prima.Row, COL_DATA_RIGA).Value
    wsEA.Cells(dest, 5).Value = wsCal.Cells(prima.Row, COL_ORA).Value

    ma.Range("B5:E5").ClearContents
    ThisWorkbook.Save
    MsgBox "Seduta archiviata: " & prima.Value & ", " & n & " posti.", vbInformation
End Sub
```

### 13.5 Controllo integrità del Calendario (da lanciare all'apertura o a richiesta)

```vba
' Segnala le righe in cui la colonna D non è una formula o non coincide con la data del blocco
Public Sub ControllaCalendario()
    Dim ws As Worksheet, r As Long, ultima As Long, problemi As String, dataBlocco As Variant
    Set ws = ThisWorkbook.Worksheets(FOGLIO_CALENDARIO)
    ultima = ws.Cells(ws.Rows.Count, COL_ORA).End(xlUp).Row
    For r = 8 To ultima
        If IsDate(ws.Cells(r, 2).Value) Then dataBlocco = ws.Cells(r, 2).Value
        If IsNumeric(ws.Cells(r, COL_ORA).Value) And Len(CStr(ws.Cells(r, COL_ORA).Value)) > 0 Then
            If ws.Cells(r, COL_DATA_RIGA).Value <> dataBlocco Then
                problemi = problemi & "Riga " & r & ": data " & Format$(ws.Cells(r, COL_DATA_RIGA).Value, "dd/mm/yyyy") & _
                           " invece di " & Format$(dataBlocco, "dd/mm/yyyy") & vbLf
            End If
        End If
    Next r
    If Len(problemi) = 0 Then
        MsgBox "Calendario coerente.", vbInformation
    Else
        MsgBox "Date incoerenti nel Calendario:" & vbLf & Left$(problemi, 900), vbCritical
    End If
End Sub
```

> Lanciato sul file attuale, questo controllo segnala proprio le righe da 1457 in poi (gennaio 2027).

---

## 14. Test di collaudo

| # | Caso | Risultato atteso |
|---|---|---|
| T01 | Prenota con cursore fuori dalle colonne G–P | Messaggio, nessuna modifica |
| T02 | Prenota su postazione vuota | Messaggio "scrivi prima il cognome" (o, con la UserForm, apertura del modulo con posto già impostato) |
| T03 | Archivia con marca `02SI12345` (5 cifre) | Bloccato, messaggio sul formato |
| T04 | Archivia senza telefono | Bloccato |
| T05 | Archivia con email `mario@` | Bloccato |
| T06 | Archivia con marca già presente | Domanda di conferma |
| T07 | Archivia normale | Riga in fondo all'elenco, data prenotazione = oggi come **valore**, maschera vuota, file salvato |
| T08 | Riaprire il file il giorno dopo | La data prenotazione della riga T07 **non cambia** |
| T09 | Prenotazione su una seduta di gennaio 2027 | Data esame corretta (non 08/01/2027) |
| T10 | Seduta autoscuola di 4 posti partendo dalla postazione 8 | Bloccata: posti insufficienti |
| T11 | Seduta autoscuola su posti in parte occupati | Bloccata, indicata la postazione occupata |
| T12 | File aperto da un collega (sola lettura) | Messaggio chiaro, nessun dato perso |
| T13 | Generazione sedute su un periodo con il 25/12 e l'08/12 | Nessuna seduta nei giorni di chiusura |
| T14 | Stampa convocati | Una pagina A4 leggibile, ordinata per ora e postazione |
| T15 | Controllo calendario (§13.5) | Nessuna incoerenza dopo la correzione della Fase 0 |

---

## 15. Indicatori di successo

| Indicatore | Oggi | Obiettivo |
|---|---|---|
| Prenotazioni con data prenotazione affidabile | ≈ 84% | 100% delle nuove |
| Date esame incoerenti con il calendario | 43 (già corrette) | 0 |
| Righe con campi obbligatori mancanti | > 200 | 0 nelle nuove |
| Marche fuori formato | 21 | 0 nelle nuove |
| Tempo medio per una prenotazione (stima) | 2–3 minuti | < 1 minuto (< 30 s per i ripetenti) |
| Passaggi per prenotare | 6 su 2 fogli | 3 in un solo modulo |
| Dimensione del file | ≈ 900 KB | < 500 KB |
| Macro inutilizzate | 12 | 0 |
| Dati personali oltre il periodo di conservazione (18 mesi) | 4.804 righe | 0 |

---

## 16. Evoluzione a lungo termine

Excel con macro va bene finché **gli operatori sono pochi e non lavorano in contemporanea**. Un file `.xlsm` in una cartella di rete non permette la modifica simultanea (la co-modifica di Microsoft 365 non supporta le macro VBA).

| Opzione | Pro | Contro | Quando sceglierla |
|---|---|---|---|
| **Excel migliorato** (questo piano) | Nessun costo, nessun cambio di abitudini | Un utente per volta, VBA da mantenere | 1–2 operatori, volumi attuali |
| **Microsoft Lists + Power Apps** (se l'ente ha Microsoft 365) | Multiutente, accesso da browser, permessi, storico versioni, dati nel tenant dell'ente | Serve configurazione e un minimo di competenze Power Platform | Più operatori o più sedi |
| **Microsoft Access** (back-end su rete) | Database vero, maschere e report, multiutente | Tecnologia datata, competenze specifiche | Se Access è già in uso nell'ufficio |
| **Integrazione con i sistemi del Portale dell'Automobilista** | Nessuna doppia digitazione | Dipende dal Ministero | Da verificare se esistono servizi o esportazioni utilizzabili |

Il modello dati della Fase 1 (tabelle Prenotazioni, Sedute, Autoscuole, Chiusure, Parametri) è pensato per essere **trasferibile così com'è** in Lists o Access: il lavoro fatto in Excel non va perso.

---

## 17. Appendici

### A. Mappa delle celle attuali

| Foglio | Cella | Contenuto | Problema |
|---|---|---|---|
| Maschera | B2:H2 (unite) | Titolo "MASCHERA INSERIMENTO DATI CANDIDATO" | — |
| Maschera | A4:H4 | Marca Operativa, Data Prenotazione, COGNOME, NOME, Telefono, E-MAIL, data esame, ora esame | — |
| Maschera | A5 | Marca operativa | Formato `h:mm` (ora) |
| Maschera | B5 | Data prenotazione | Valore fisso 07/08/2026 |
| Maschera | G5 / H5 | Data / ora esame (da macro) | Formato data `mm-dd-yy` |
| MascheraAutoscuole | A5 | `=OGGI()` | Finisce come formula in archivio |
| MascheraAutoscuole | B5:E5 | Autoscuola, N° candidati, data, ora | — |
| Calendario | B (blocco) | Data seduta, formula a catena `=B(prec.)+3/+4` | B1449 fisso |
| Calendario | D | `=B` del blocco | Fisso 08/01/2027 da D1449 |
| Calendario | E | `=TESTO(B;"gggg")` | Dipende dalla lingua di Excel |
| Calendario | C | `=NUM.SETTIMANA(B)` | Numerazione USA; per l'Italia usare `=NUM.SETTIMANA.ISO(B)` |
| Calendario | G:P | Postazioni 1–10 | Convalida "Autoscuole" in modalità Interrompi |

### B. Glossario

- **Tabella Excel (ListObject):** intervallo con nome, intestazioni e stile che si espande da solo quando si aggiungono righe (*Inserisci › Tabella*, Ctrl+T).
- **UserForm:** finestra di inserimento dati creata in VBA, con caselle, menu e pulsanti.
- **Funzione volatile:** formula ricalcolata a ogni modifica o apertura (es. `OGGI()`, `ADESSO()`): **non** va usata per registrare quando è successo un evento.
- **Percorso attendibile:** cartella in cui Excel esegue le macro senza chiedere conferma (*File › Opzioni › Centro protezione*).
- **DPO:** Responsabile della protezione dei dati dell'ente.

### C. Metodo di analisi

Il file è stato letto senza Excel: struttura del pacchetto `.xlsm`, fogli, formule, formattazioni, convalide, pulsanti e codice VBA estratti e analizzati con script; i controlli sui dati sono stati fatti su tutte le righe. Le cifre del report sono quindi verificabili sul file. I punti segnati come "da verificare" (es. marche ripetute) dipendono da regole d’ufficio che dal file non si vedono. Correzione del 26/11/2026: la prima versione segnalava una seduta il 01/05/2026 e sedute di lunedì; ricalcolando le date con i valori salvati da Excel, le sedute sono tutte di martedì e venerdì e nessuna cade in un giorno festivo.
