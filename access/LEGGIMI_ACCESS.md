# Migrazione ad Access: fasi 1 e 2 (struttura e import dei dati)

**Data:** 29/11/2026 · **Stato:** provato e verificato in Access (import di prova del 29/11)
**Riferimento:** `MIGRAZIONE_ACCESS.md`, capitoli 3–6, 10 e 14

Queste istruzioni creano il **database dei dati** (`QUIZ_DATI.accdb`), ci importano il contenuto del file Excel e preparano il **programma** (`QUIZ_APP.accdb`) collegato ai dati, con alcune query per controllare l'import.
Le maschere (Home, Nuova prenotazione, Cerca, Calendario…) sono la fase 3 e arriveranno dopo.

> Il file Excel non viene modificato: l'import lo apre in sola lettura e con le macro disattivate. Fino al passaggio definitivo si continua a lavorare in Excel.

---

## Cosa c'è nella cartella

| File | Dove va | A cosa serve |
|---|---|---|
| `modCreaDatabase.bas` | `QUIZ_DATI.accdb` | `CreaDatabase`: tabelle, indici, regole, relazioni, impostazioni. `EliminaTabelleQuiz`: ricomincia da capo (solo in prova) |
| `modImportaExcel.bas` | `QUIZ_DATI.accdb` | `ImportaDaExcel`: porta i dati dal file Excel. `SvuotaAnomalie`: svuota la tabella delle anomalie dopo i controlli |
| `modCollegaTabelle.bas` | `QUIZ_APP.accdb` | `CollegaTabelle`: collega il programma al file dei dati. `ControllaCollegamenti`: controllo all'apertura |
| `modImpostazioni.bas` | `QUIZ_APP.accdb` | Lettura dei parametri dalla tabella IMPOSTAZIONI (stesse funzioni del file Excel) |
| `modQueryBase.bas` | `QUIZ_APP.accdb` | `CreaQueryBase`: query di occupazione, calendario, dettaglio prenotazioni e controlli |

---

## Prima di iniziare

1. **Access**: serve Access completo sul PC dove fai la prova (requisito R1 del capitolo 4). Per gli operatori, più avanti, basterà Access Runtime.
2. **Copia del file Excel**: chiudi il file delle prenotazioni e copiane una versione in una cartella di prova (per esempio `Documenti\Prova Access`). L'import si fa sempre su una copia.
3. **Verifica dati in Excel**: nella copia (o meglio nel file vero, prima di copiarlo) premi **Verifica** sulla Home e correggi le incongruenze. Ciò che non torna tra Calendario ed elenco finisce tra le anomalie dell'import.
4. **Cartella attendibile**: in Access, *File › Opzioni › Centro protezione › Impostazioni Centro protezione › Percorsi attendibili*, aggiungi la cartella di prova. Così le macro partono senza la barra gialla di avviso.

---

## Passo 1 — Il database dei dati

1. Apri Access › **Database vuoto** › nome `QUIZ_DATI.accdb` nella cartella di prova › **Crea**. Chiudi la tabella vuota "Tabella1" che Access apre da solo, senza salvarla.
2. **Alt+F11** (editor VBA) › *File › Importa file…* › `modCreaDatabase.bas`. Ripeti con `modImportaExcel.bas`.
3. *Debug › Compila* (non deve comparire nessun errore).
4. **Ctrl+G** (finestra Immediata), scrivi `CreaDatabase` e premi Invio. Conferma.
5. Torna ad Access: a sinistra compaiono 10 tabelle. In *Strumenti database › Relazioni* (pulsante **Tutte le relazioni**) vedi i collegamenti tra le tabelle.

| Tabella | Contenuto |
|---|---|
| CANDIDATI | Cognome, nome, telefoni, email: una riga per persona |
| PRATICHE | Data di registrazione della pratica: una riga per pratica |
| SEDUTE | Data e posti per turno (3 o 4) |
| TURNI | Gli orari di ogni seduta |
| PRENOTAZIONI | Pratica, turno, postazione, marca, data prenotazione, operatore |
| INVII_EMAIL | Email "Segna come inviata" |
| REGISTRO | Annullamenti, spostamenti, modifiche (nessun nome) |
| REGISTRO_PULIZIE | Pulizie mensili (solo conteggi) |
| IMPOSTAZIONI | Gli stessi parametri del foglio Impostazioni |
| IMPORT_ANOMALIE | Ciò che l'import non è riuscito a portare così com'era |

## Passo 2 — L'import dal file Excel

1. Sempre in `QUIZ_DATI.accdb`, **Ctrl+G**, scrivi `ImportaDaExcel` e premi Invio.
2. Scegli la **copia** del file Excel. Ci vuole qualche decina di secondi; in basso a sinistra Access dice a che punto è.
3. Alla fine compare il riepilogo: sedute, turni, candidati, pratiche, prenotazioni importate, cognomi del Calendario abbinati, righe di registro, anomalie.
4. Se qualcosa va storto a metà, **non resta niente a metà**: il database torna vuoto e il messaggio dice dove si è fermato.

### Come vengono trasformati i dati

| Excel | Access |
|---|---|
| Ogni seduta del Calendario (data, orari, colonna Posti) | Una riga in SEDUTE e una per orario in TURNI |
| Persone dell'elenco con lo **stesso cognome e nome** | Un solo candidato (come fanno oggi le macro di Excel); recapiti presi dalla prenotazione più recente |
| Colonna K "Registrazione pratica" | Una pratica per ogni data diversa |
| Prenotazioni senza data della pratica | Nella pratica del candidato che copre la data dell'esame (registrazione + 6 mesi); se non c'è, in una pratica **senza data** |
| Cognome nella postazione del Calendario | La postazione della prenotazione (1–4). Se il cognome non è nel Calendario: la prima postazione libera del turno |
| Registro operazioni | REGISTRO; le righe "Email seduta" vanno in INVII_EMAIL |
| Registro pulizie | REGISTRO_PULIZIE |
| Colonna B del foglio Impostazioni | Valore in IMPOSTAZIONI |

### Le anomalie

Apri la tabella **IMPORT_ANOMALIE**: la prima colonna dice il tipo, la seconda dove (riga dell'elenco o seduta e ora), la terza i dettagli. L'ultima riga è il riepilogo.

| Tipo | Cosa significa | Cosa fare |
|---|---|---|
| Cognome nel Calendario senza prenotazione in elenco | Nel Calendario c'è un cognome ma nell'elenco manca la prenotazione: **non viene importato** | Correggere in Excel con Verifica (completa la prenotazione o libera il posto) e ripetere l'import |
| Cognome scritto in modo diverso nel Calendario: abbinato | Nello stesso turno il Calendario ha un cognome simile a quello dell'elenco (spazi, apostrofi, troncato…): presa quella postazione | Controllare che sia la stessa persona |
| Prenotazione non scritta nel Calendario | La prenotazione c'è, il cognome nel Calendario no: importata nella prima postazione libera | Di solito nessuna azione; controllare che sia giusta |
| Turno completo nel Calendario: prenotazione NON importata | Tutte e 4 le postazioni erano occupate da altri cognomi | Correggere in Excel e ripetere |
| Prenotazione senza data o ora dell'esame | Riga dell'elenco senza data/ora: non importata | Correggere in Excel se serve, altrimenti ignorare |
| Stesso cognome e nome con telefoni diversi | Potrebbero essere due persone diverse (omonimi) | Controllare; se sono due persone, si separeranno nel programma (fase 3) |
| Marca operativa mancante / fuori formato | Dati vecchi: importati così come sono | Nessuna azione obbligatoria |
| Seduta / turno non presente nel Calendario: creato | Una prenotazione aveva una data od ora che nel Calendario non c'è | Controllare la data in Excel |
| Posti diversi tra i turni della stessa seduta | Nella colonna Posti i turni non avevano lo stesso numero | In Access i posti sono per seduta: vale il numero più alto |

> **Privacy:** IMPORT_ANOMALIE contiene nomi e recapiti. Finiti i controlli, **Ctrl+G** › `SvuotaAnomalie`.

### Ripetere l'import

Nella fase di prova si può ripetere quante volte serve (per esempio dopo aver corretto qualcosa in Excel):

1. **Ctrl+G** › `EliminaTabelleQuiz` (chiede di scrivere ELIMINA);
2. *File › Informazioni › Compatta e ripristina database*;
3. `CreaDatabase`, poi `ImportaDaExcel`.

---

## Passo 3 — Il programma (front-end) collegato ai dati

1. Crea un secondo database vuoto: `QUIZ_APP.accdb` (nella stessa cartella di prova, per ora). Chiudi "Tabella1" senza salvare.
2. **Alt+F11** › importa `modCollegaTabelle.bas`, `modImpostazioni.bas`, `modQueryBase.bas`. *Debug › Compila*.
3. **Ctrl+G** › `CollegaTabelle` › scegli `QUIZ_DATI.accdb`. A sinistra compaiono le 10 tabelle con la freccia azzurra (sono collegate: i dati stanno nell'altro file).
4. **Ctrl+G** › `CreaQueryBase`. Compaiono le query.

| Query | Cosa mostra |
|---|---|
| qControlloConteggi | Una riga con i totali: sedute, turni, candidati, pratiche, prenotazioni (tutte e future), registro, anomalie |
| qSeduteFuture | Le sedute da oggi: turni, posti totali, prenotati, liberi |
| qCalendario | La griglia come il foglio Calendario: data, giorno, ora, posti, postazioni P1–P4 |
| qPrenotazioniDettaglio | Una riga per prenotazione con candidato, recapiti, marca, pratica e scadenza |
| qOccupazioneTurni | Ogni turno con prenotati e liberi |
| qControlloPostazioni | Prenotazioni in una postazione oltre i posti della seduta (dovrebbe essere vuota) |

## Passo 4 — Controlli (confronto con Excel)

Apri il file Excel (la stessa copia) accanto ad Access e controlla:

| # | Controllo | In Excel | In Access | Deve risultare |
|---|---|---|---|---|
| 1 | Prenotazioni future | Home, riquadro "Prenotazioni future" | qControlloConteggi › PrenotazioniFuture | Uguale |
| 2 | Posti liberi delle prossime sedute | Home, tabella Prossime sedute | qSeduteFuture › Liberi | Uguale seduta per seduta |
| 3 | Una settimana a scelta | Foglio Settimana | qCalendario, stesse date | Stessi cognomi nelle stesse postazioni |
| 4 | Un candidato con due prove | Cerca, con "Includi gli esami già passati" | qPrenotazioniDettaglio, filtro sul cognome | Stesse date, stessa data di pratica |
| 5 | Ultimi invii email | Registro operazioni | Tabella INVII_EMAIL | Stesse sedute e date |
| 6 | Parametri | Foglio Impostazioni | Tabella IMPOSTAZIONI | Stessi valori |
| 7 | Anomalie | — | Tabella IMPORT_ANOMALIE | Ognuna spiegata |

Se un controllo non torna, mandami il riepilogo dell'import e le righe di IMPORT_ANOMALIE **senza nomi** (bastano tipo e riferimento), o descrivimi la differenza.

---

## Regole già garantite dal database

- una seduta per data; in una seduta, un turno per orario;
- **una postazione, una prenotazione**: due operatori non possono occupare lo stesso posto (il secondo salvataggio viene rifiutato);
- posti per seduta e postazione da 1 a 4;
- cognome, nome, seduta, turno, pratica, postazione obbligatori;
- nessuna prenotazione senza pratica o senza turno;
- non si può eliminare un turno (o una seduta) con prenotazioni;
- eliminando un candidato si eliminano anche le sue pratiche e prenotazioni (servirà alla pulizia a 18 mesi).

Marca operativa e telefono **non** hanno una regola nella tabella, perché nei dati vecchi ci sono valori fuori formato: i controlli resteranno nelle maschere di prenotazione e modifica, come in Excel.

## Dopo la prova

- Quando l'import è giusto, in `QUIZ_DATI.accdb` puoi **rimuovere i due moduli** (Alt+F11, tasto destro › Rimuovi): il file dei dati deve contenere solo tabelle.
- Al passaggio definitivo il file dei dati andrà nella **cartella di rete** stabile (requisito R4) e si rifarà l'ultimo import dal file Excel del giorno; poi `CollegaTabelle` su ogni copia del programma.

## Fase 3, passo 1 — La Home

File: `modHome.bas` (nello ZIP). Va in **QUIZ_APP.accdb**.

1. Apri `QUIZ_APP.accdb`. Alt+F11 › *File › Importa file…* › `modHome.bas` (dalla cartella su C:). Controlla che il nome sia `modHome`, senza "1".
2. *Debug › Compila*, poi Ctrl+S.
3. **Ctrl+G** › `CreaMascheraHome` › Invio. Compare la maschera **frmHome** e da ora si apre da sola all'apertura del file.

| Parte | Cosa mostra |
|---|---|
| Barra laterale | Home, Prenota, Cerca, Calendario, Sedute aperte, Scadenze, Email, Nuove sedute, Impostazioni |
| Riquadri | Prossima seduta e posti liberi, prenotazioni future, posti liberi fino all'ultima seduta, pratiche in scadenza (al posto di "Verifica dati", che in Access non serve più) |
| Prossime sedute | Le prossime 15 sedute: posti, prenotati, liberi, riempimento, stato dell'email ("DA INVIARE!" quando mancano 3 giorni o meno) |
| Avvisi | Promemoria email in rosso, email da inviare entro 7 giorni, calendario da estendere, pulizia mensile, pratiche in scadenza |
| Azioni rapide | Cerca, Email seduta, Nuove sedute, Impostazioni (apre la tabella dei parametri), Pratiche in scadenza, Aggiorna |

Le voci delle finestre non ancora pronte mostrano "arriva nei prossimi passi". La maschera non contiene codice: se serve, `CreaMascheraHome` la ricrea da capo.

**Controllo:** i numeri dei riquadri e della tabella devono essere uguali alla Home di Excel (stessa copia del file usata per l'import).

## Fase 3, passo 2 — Nuova prenotazione

File: `modRegole.bas`, `modPrenotazione.bas` e il nuovo `modHome.bas` (nello ZIP). Vanno in **QUIZ_APP.accdb**.

1. Chiudi la Home. Nel riquadro a sinistra: tasto destro su **modHome** › **Elimina**.
2. Alt+F11 › *File › Importa file…* › `modHome.bas`, `modRegole.bas`, `modPrenotazione.bas` (dalla cartella su C:). Controlla i nomi: niente "1" in fondo.
3. *Debug › Compila*, poi Ctrl+S.
4. **Ctrl+G** › `CreaMascheraHome` (la Home ricreata: "Prenota" e "+ Nuova prenotazione" ora aprono la finestra), poi `CreaMascheraPrenotazione`.

| Parte | Come funziona |
|---|---|
| 1. Candidato | Scrivi le prime lettere del cognome: compare l'elenco dei candidati già presenti con nome, telefono, ultima prova e data della pratica. Un clic lo sceglie. **+ Nuovo candidato** per una persona nuova, anche se ha lo stesso nome di un'altra (omonimo) |
| Recapiti | Per un candidato già presente cognome e nome sono bloccati; telefono, telefono 2 ed email si possono aggiornare |
| Registrazione pratica | Oggi per un nuovo candidato, l'ultima data per uno già presente. Accanto: scadenza e prove usate (rosso se scaduta o prove esaurite). Con una data nuova si apre una nuova pratica |
| Marca operativa | La serie (01SI, 02SI… dalle Impostazioni) si sceglie dal menu, già impostata su quella in uso; nella casella accanto si scrivono solo cifre, al massimo quelle previste (6) |
| Prima data utile | Prima seduta da domani con un posto libero che rispetta intervallo, scadenza e numero di prove. **Usa questa data** sceglie seduta e turno |
| Seduta e turno | Le sedute con posti liberi; i turni come pulsanti con ora e posti liberi (i completi disattivati); sotto, la postazione assegnata |
| Prenota | Controlli come in Excel, riepilogo, conferma. La postazione viene bloccata al salvataggio: se un collega l'ha appena presa si passa alla successiva |

**Prova consigliata** (sul database di prova, non serve tenerla): una prenotazione per un candidato già presente e una per un nuovo candidato; poi controlla che la Home mostri un posto libero in meno nella seduta scelta. Prova anche un errore voluto (marca sbagliata, data troppo vicina a un'altra prova) per vedere i messaggi.

## Prossimo passo: fase 3 (maschere principali)

Home, Nuova prenotazione (con prima data utile e controlli), Cerca / Sposta / Annulla / Modifica, Sedute. Come per Excel: io scrivo il codice e le istruzioni, tu importi e provi.
