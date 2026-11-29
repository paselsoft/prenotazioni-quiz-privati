# Prenotazione Quiz Privatisti: valutazione della migrazione (Access, Microsoft Lists + Power Apps o Excel diviso)

**Data:** 28/11/2026 (capitolo 15 su Lists + Power Apps aggiunto lo stesso giorno; capitolo 16 su Excel diviso aggiunto il 29/11/2026)
**Oggetto:** passare dal file Excel con macro (`PRENOTAZIONE_QUIZ_PRIVATI.xlsm`) a un database Microsoft Access, perché più operatori possano lavorare **contemporaneamente**.
**Stato attuale:** il file Excel funziona e contiene tutte le funzioni richieste (34 interventi del 26–28/11/2026, vedi `REPORT_ANALISI_E_PIANO_MIGLIORAMENTO.md`).

> Il documento non contiene dati personali dei candidati.

---

## Indice

1. [In sintesi](#1-in-sintesi)
2. [Il limite di Excel che Access risolve](#2-il-limite-di-excel-che-access-risolve)
3. [Come funzionerebbe con Access](#3-come-funzionerebbe-con-access)
4. [Requisiti da verificare prima di decidere](#4-requisiti-da-verificare-prima-di-decidere)
5. [Il modello dei dati](#5-il-modello-dei-dati)
6. [Dal file Excel ad Access: cosa diventa cosa](#6-dal-file-excel-ad-access-cosa-diventa-cosa)
7. [Le funzioni nel nuovo sistema](#7-le-funzioni-nel-nuovo-sistema)
8. [Vantaggi e svantaggi](#8-vantaggi-e-svantaggi)
9. [Alternative a confronto](#9-alternative-a-confronto)
10. [Piano di migrazione](#10-piano-di-migrazione)
11. [Rischi e come ridurli](#11-rischi-e-come-ridurli)
12. [Privacy e sicurezza](#12-privacy-e-sicurezza)
13. [Come decidere](#13-come-decidere)
14. [Appendice: struttura delle tabelle](#14-appendice-struttura-delle-tabelle)
15. [Alternativa: Microsoft Lists + Power Apps](#15-alternativa-microsoft-lists--power-apps)
16. [Alternativa: Excel diviso (file dati + file applicazione)](#16-alternativa-excel-diviso-file-dati--file-applicazione)

---

## 1. In sintesi

| Domanda | Risposta breve |
|---|---|
| Conviene passare ad Access? | **Solo se** due o più operatori devono prenotare **nello stesso momento** con una certa frequenza. Se il file lo usa una persona per volta, Excel basta. |
| Cosa si guadagna | Lavoro contemporaneo, dati in un unico posto (niente più Calendario ed elenco da tenere allineati), controlli garantiti dal database, nessuna copia del file "in sola lettura". |
| Cosa si perde | Il Calendario come foglio "a griglia" liberamente sfogliabile (diventa una maschera o un report), la semplicità di un file unico, l'uso su Mac. |
| Cosa serve | Access sui PC di chi modifica il programma, **Access Runtime** (gratuito) o Access sui PC degli operatori, una **cartella di rete stabile** in ufficio. |
| Quanto lavoro | Circa **4–6 settimane** di calendario: 3–4 settimane di realizzazione (lavoro in più passaggi, come fatto per Excel) e 2 settimane di uso in parallelo. |
| Raccomandazione | Prima verificare i requisiti del capitolo 4 e misurare per 2–3 settimane quante volte capita che servano due operatori insieme. Se capita spesso, migrare; altrimenti restare su Excel. Come passo intermedio, **Excel diviso** (capitolo 16) toglie il "sola lettura" in 1–2 settimane senza cambiare strumento. |

---

## 2. Il limite di Excel che Access risolve

Un file Excel con macro (`.xlsm`) in una cartella di rete **può essere modificato da una sola persona per volta**:

- il primo che lo apre lo "blocca"; gli altri lo aprono **in sola lettura** e non possono salvare;
- la **co-modifica** di Microsoft 365 (più persone sullo stesso file) **non funziona con le macro VBA** né con file su cartelle di rete tradizionali;
- se due persone lavorano su due copie, le prenotazioni dell'una non si vedono nell'altra e i posti possono essere assegnati due volte.

Oggi questo è gestito con l'abitudine (si lavora uno alla volta). Diventa un problema quando:

- due operatori allo sportello devono prenotare insieme;
- un collega dimentica il file aperto e blocca gli altri;
- si vuole consultare il calendario mentre un altro prenota.

**Access è un database multiutente**: più persone leggono e scrivono gli stessi dati nello stesso momento, e il database impedisce che due prenotazioni occupino la stessa postazione.

---

## 3. Come funzionerebbe con Access

### Architettura consigliata: database "diviso" (front-end / back-end)

```mermaid
flowchart LR
    subgraph Rete["Cartella di rete dell'ufficio"]
        BE[("Back-end<br/>QUIZ_DATI.accdb<br/>solo tabelle")]
        BK[("Backup<br/>giornalieri")]
    end
    subgraph PC1["PC operatore 1"]
        FE1["Front-end<br/>QUIZ_APP.accdb<br/>maschere, report, macro"]
    end
    subgraph PC2["PC operatore 2"]
        FE2["Front-end<br/>(stessa copia)"]
    end
    subgraph PC3["PC operatore 3"]
        FE3["Front-end<br/>(stessa copia)"]
    end
    FE1 -- tabelle collegate --> BE
    FE2 -- tabelle collegate --> BE
    FE3 -- tabelle collegate --> BE
    BE -. copia notturna o all'apertura .-> BK
```

- **Back-end** (`QUIZ_DATI.accdb`): contiene **solo i dati** (candidati, pratiche, sedute, prenotazioni, registri, impostazioni). Sta nella cartella di rete, una sola copia.
- **Front-end** (`QUIZ_APP.accdb`): contiene **maschere, report, query e codice VBA**. **Ogni operatore ne ha una copia sul proprio PC**, collegata alle tabelle del back-end.
- Quando si aggiorna il programma (nuova funzione, correzione) si sostituisce solo il front-end; i dati restano dove sono.

È la configurazione standard e raccomandata per Access in rete: riduce il traffico, limita i rischi di danneggiamento e permette di aggiornare il programma senza toccare i dati.

### Quanti operatori

Access gestisce bene **5–10 utenti contemporanei** su una rete locale cablata (il limite teorico è molto più alto). Per un ufficio di sportello è ampiamente sufficiente.

### Cosa vede l'operatore

L'operatore apre `QUIZ_APP.accdb` (o un collegamento sul desktop) e trova una **maschera Home** con gli stessi elementi di oggi: prossime sedute, posti liberi, avvisi e pulsanti. Le tabelle non si vedono e non si modificano direttamente.

---

## 4. Requisiti da verificare prima di decidere

| # | Requisito | Perché | Come verificarlo |
|---|---|---|---|
| R1 | **Licenze**: Access installato sul PC di chi realizza e modifica il programma | Per creare maschere, query e report serve Access completo | Su quel PC: Start › cercare "Access". Access è incluso in Microsoft 365 Apps for business/enterprise, Business Standard/Premium, E3/E5 e in Office Professional Plus; **non** è incluso in Office Standard né in Office per Mac |
| R2 | **Operatori**: Access completo **oppure Access Runtime** (gratuito, di Microsoft) | Il Runtime permette di usare un programma Access già fatto, senza poterlo modificare | Chiedere all'assistenza informatica se si può installare il Runtime |
| R3 | **PC Windows** | Access esiste solo per Windows | Chi usa un Mac (come oggi con la macchina virtuale) deve usare Windows anche per Access |
| R4 | **Cartella di rete stabile**, su un server o un PC sempre acceso, raggiungibile via cavo | Il back-end non deve stare su OneDrive, SharePoint o cartelle sincronizzate, né essere usato via Wi-Fi instabile: è la causa principale di danneggiamento dei database Access | Chiedere all'assistenza informatica una cartella su un server dell'ente con permessi solo per gli operatori. **La cartella sul PC di un collega non è adatta**: se il PC è spento o si riavvia, nessuno lavora |
| R5 | **Backup** della cartella del back-end | I dati sono in un unico file | Verificare se il server ha già backup automatici; in ogni caso il programma può fare una copia giornaliera |
| R6 | **Politiche dell'ente** su database e macro | Alcuni enti limitano l'uso di Access o delle macro | Chiedere all'assistenza informatica / al responsabile dei sistemi |
| R7 | **Chi mantiene il programma** | Access richiede qualche competenza in più di Excel per piccole modifiche | Individuare una persona di riferimento in ufficio |

**Se R1, R2, R4 non sono soddisfatti, la migrazione non è consigliabile.**

---

## 5. Il modello dei dati

In Excel le stesse informazioni stanno in due posti (il cognome nel **Calendario** e la prenotazione nell'**Elenco**), e servono macro per tenerle allineate (da qui le incongruenze e il foglio Verifica). In Access ogni informazione sta **in un solo posto**: il calendario diventa una **vista** calcolata dalle prenotazioni.

```mermaid
erDiagram
    CANDIDATI ||--o{ PRATICHE : "ha"
    PRATICHE ||--o{ PRENOTAZIONI : "comprende (max 2 prove)"
    SEDUTE ||--|{ TURNI : "ha 5"
    TURNI ||--o{ PRENOTAZIONI : "ospita (max posti)"
    SEDUTE ||--o{ INVII_EMAIL : "avvisata con"
    PRENOTAZIONI ||--o{ REGISTRO : "tracciata in"

    CANDIDATI {
        long IDCandidato PK
        text Cognome
        text Nome
        text Telefono
        text Telefono2
        text Email
    }
    PRATICHE {
        long IDPratica PK
        long IDCandidato FK
        date DataRegistrazione
        date Scadenza "calcolata: +6 mesi"
    }
    SEDUTE {
        long IDSeduta PK
        date Data "unica"
        int Posti "3 o 4"
    }
    TURNI {
        long IDTurno PK
        long IDSeduta FK
        time Ora
    }
    PRENOTAZIONI {
        long IDPrenotazione PK
        long IDPratica FK
        long IDTurno FK
        int Postazione "1-4"
        text MarcaOperativa
        date DataPrenotazione
        text Operatore
        datetime InseritoIl
    }
    INVII_EMAIL {
        long IDInvio PK
        long IDSeduta FK
        datetime InviataIl
        text Operatore
        int Destinatari
    }
    REGISTRO {
        long IDRegistro PK
        datetime DataOra
        text Operatore
        text Operazione
        text MarcaOperativa
        text Prima
        text Dopo
    }
```

**Cosa garantisce il database da solo** (senza bisogno di macro):

| Regola | Come |
|---|---|
| Una postazione non può avere due candidati | Indice univoco su (Turno, Postazione) |
| Una seduta per data | Indice univoco su Data |
| Campi obbligatori (cognome, nome, telefono, marca, data pratica) | Proprietà "Richiesto" dei campi |
| Formato della marca operativa | Regola di convalida sul campo |
| Nessuna prenotazione orfana | Integrità referenziale tra tabelle |
| Due operatori che prenotano lo stesso posto nello stesso istante | Il secondo riceve un errore e il programma gli propone un'altra postazione |

Le regole sulle prove (1 mese e 1 giorno, 2 prove per pratica, scadenza a 6 mesi) restano nel codice VBA, come oggi, ma diventano **più semplici e precise** perché la pratica è un dato esplicito: non serve più riconoscere la persona da cognome e nome.

Un vantaggio in più: con la tabella **CANDIDATI** separata, un candidato che ripete l'esame non si riscrive da capo e gli omonimi non si confondono.

---

## 6. Dal file Excel ad Access: cosa diventa cosa

| Excel oggi | Access | Note |
|---|---|---|
| Foglio **Elenco Candidati** | Tabelle **CANDIDATI**, **PRATICHE**, **PRENOTAZIONI** | L'import separa i dati: un candidato compare una volta, con le sue pratiche e prenotazioni |
| Foglio **Calendario** (griglia) | Tabelle **SEDUTE**, **TURNI** + maschera/report "Calendario" | I cognomi non si scrivono più nel calendario: la griglia mostra le prenotazioni |
| Colonna **Posti** (3 o 4) | Campo **Posti** in SEDUTE | |
| Foglio **Registro operazioni** | Tabella **REGISTRO** | |
| Invii email (nel registro) | Tabella **INVII_EMAIL** | |
| Foglio **Registro pulizie** | Tabella **REGISTRO_PULIZIE** | |
| Foglio **Impostazioni** | Tabella **IMPOSTAZIONI** (parametro, valore) | Stessi parametri |
| Foglio **Home** | Maschera **Home** | |
| Foglio **Istruzioni** | Maschera o documento di aiuto | |
| Foglio **Verifica** | **Non serve più** | I dati non sono duplicati, quindi non possono disallinearsi |
| Foglio **Maschera** (nascosto) | Non serve più | |
| Finestre (UserForm) | Maschere Access | Stesso aspetto e stesse funzioni |
| Macro VBA | Codice VBA di Access | Buona parte della logica (controlli, regole, email) si riusa adattandola |
| Backup giornaliero | Copia giornaliera del back-end (+ "Compatta e ripristina" periodico) | |
| Protezione dei fogli | Non serve: gli operatori usano solo le maschere | |

### Import dei dati esistenti

1. Pulizia finale in Excel (le incongruenze segnalate da "Verifica dati").
2. Import con query di accodamento: candidati unici (cognome + nome + telefono), pratiche (dove la data di registrazione c'è; altrimenti una pratica "storica" senza data), sedute e turni dal Calendario, prenotazioni dall'Elenco.
3. Controllo dei conteggi: stesso numero di prenotazioni, sedute e posti occupati in Excel e in Access.

---

## 7. Le funzioni nel nuovo sistema

| Funzione Excel | In Access | Cambia qualcosa? |
|---|---|---|
| Home (sedute, posti, avvisi) | Maschera Home | Uguale; si aggiorna da sola |
| Nuova prenotazione | Maschera Prenotazione | Uguale, con ricerca candidato e prima data utile; il posto viene "bloccato" al momento del salvataggio |
| Cerca / Sposta / Annulla / Modifica | Maschera Ricerca | Uguale |
| Nuova seduta / Posti seduta / Elimina seduta | Maschera Sedute | Più semplice: una seduta è una riga, i turni si creano da soli |
| Calendario a griglia | Maschera o report "Calendario" per periodo | **Diverso**: non è un foglio da scorrere liberamente ma una vista filtrabile per settimana o mese; stampabile |
| Email seduta (Ccn) | Maschera Email | Uguale (copia indirizzi negli appunti); con Outlook installato si può anche aprire direttamente il messaggio |
| Validità pratica, 2 prove, 1 mese e 1 giorno | Codice VBA + dati della pratica | Più precisi |
| Pulizia a 18 mesi | Query di eliminazione mensile, con conferma | Uguale |
| Backup | Copia giornaliera del back-end | Uguale |
| Verifica dati | Non serve | |
| Registro operazioni | Tabella REGISTRO, compilata in automatico | Uguale |
| Chi ha fatto cosa | Nome utente di Windows | Uguale |
| Lavoro contemporaneo | **Sì** | **È il motivo della migrazione** |

---

## 8. Vantaggi e svantaggi

### Vantaggi

- **Più operatori insieme**, senza file "in sola lettura" e senza rischio di prenotare due volte lo stesso posto.
- **Dati in un solo posto**: niente doppio inserimento Calendario/Elenco, niente incongruenze.
- **Regole garantite dal database** (postazioni univoche, campi obbligatori, collegamenti tra dati).
- **Candidati e pratiche come dati veri**: storico delle prove per candidato, omonimi distinti.
- **Più robusto nel tempo**: il file dati non contiene maschere e codice; un errore nel programma non tocca i dati.
- **Aggiornamenti più semplici**: si distribuisce un nuovo front-end, i dati restano.
- **Volume**: nessun problema di prestazioni anche con molti anni di dati (anche se la conservazione resta a 18 mesi).

### Svantaggi

- **Serve Access** (o il Runtime) e **un PC Windows** per ogni operatore.
- **Serve una cartella di rete affidabile** (server); quella sul PC di un collega non va bene.
- **Il Calendario "a griglia"** di Excel, comodo da scorrere e da guardare a colpo d'occhio, diventa una vista meno libera.
- **Manutenzione**: piccole modifiche richiedono più competenza rispetto a Excel (per esempio cambiare una maschera).
- **Sviluppo**: maschere e report di Access vanno costruiti nell'editor di Access; posso scrivere tabelle, query e codice VBA, ma le maschere vanno disegnate o importate da chi ha Access, con i miei file e istruzioni (come fatto per Excel), e le prove le fa l'ufficio.
- **Nessuna versione web**: Access funziona solo sui PC; non si usa da browser o da telefono.

---

## 9. Alternative a confronto

| Soluzione | Lavoro contemporaneo | Costo / requisiti | Sviluppo | Adatta se... |
|---|---|---|---|---|
| **Excel attuale** | No (uno per volta) | Nessuno | Fatto | Il file lo usa una persona per volta |
| **Excel + regole d'uso** (chiudere sempre il file, un referente per le prenotazioni) | No | Nessuno | Nessuno | I conflitti sono rari |
| **Excel diviso** (file dati condiviso + file applicazione sui PC, capitolo 16) | Sì, con brevi attese se due salvano insieme | Nessuno | 1–2 settimane | 2–3 operatori in ufficio, conflitti rari |
| **Access diviso** (questo documento) | Sì, in rete locale | Access/Runtime, server | 3–4 settimane | 2–10 operatori in ufficio, solo PC Windows |
| **Access + SQL Server Express** (dati su SQL Server, maschere in Access) | Sì, più robusto | SQL Server Express (gratuito) su un server gestito dall'IT | 4–6 settimane | L'IT dell'ente gestisce già SQL Server |
| **Microsoft Lists + Power Apps** | Sì, anche da browser e telefono | Licenze Microsoft 365 adatte; dati nel tenant dell'ente | 4–8 settimane, competenze Power Platform | L'ente usa già Microsoft 365 e serve accesso da fuori ufficio |
| **Applicazione web su misura** | Sì | Server, sviluppo e manutenzione professionale | Mesi | Esigenza grande e stabile, budget dedicato |

Per un ufficio con pochi operatori, tutti in sede e su PC Windows, **Access diviso** è il passo più naturale dopo Excel. Se l'ente ha già Microsoft 365 con Power Apps e serve usare il sistema anche fuori ufficio, conviene valutare Lists + Power Apps.

---

## 10. Piano di migrazione

| Fase | Attività | Durata indicativa | Chi |
|---|---|---|---|
| **0. Decisione** | Verifica dei requisiti (cap. 4), conteggio dei conflitti per 2–3 settimane, scelta della cartella sul server | 2–3 settimane (in parallelo al lavoro normale) | Ufficio + assistenza informatica |
| **1. Struttura** | Creazione delle tabelle del back-end (script SQL e istruzioni), relazioni, indici, regole di convalida; tabella IMPOSTAZIONI | 2–3 giorni | Io scrivo script e istruzioni; l'ufficio li esegue in Access |
| **2. Import dati** | Pulizia finale in Excel, import e controllo dei conteggi | 1–2 giorni | Io preparo query e controlli; l'ufficio esegue e verifica |
| **3. Maschere principali** | Home, Prenotazione (con prima data utile e controlli), Ricerca/Sposta/Annulla/Modifica, Sedute | 1–2 settimane | Io scrivo codice e istruzioni passo passo; l'ufficio costruisce/importa e prova |
| **4. Funzioni accessorie** | Calendario (vista e stampa), Email seduta, pulizia a 18 mesi, backup, registro, istruzioni | 1 settimana | Come sopra |
| **5. Prova in parallelo** | Per 2 settimane si prenota in Access e, per controllo, anche in Excel (o si confrontano i risultati ogni giorno) | 2 settimane | Ufficio |
| **6. Passaggio** | Ultimo import dei dati da Excel, Excel in sola lettura come archivio, distribuzione del front-end ai PC, breve formazione | 1 giorno | Ufficio + IT |

**Totale**: circa 4–6 settimane di calendario, con l'Excel attuale sempre funzionante fino al passaggio.

**Stato al 29/11/2026**: fasi 1 e 2 **realizzate e verificate** in Access (import di prova: 2.017 prenotazioni su 2.018, nessuna anomalia sulle sedute future, prenotazioni future e posti liberi identici alla Home di Excel). Codice e istruzioni nella cartella `access/` (`LEGGIMI_ACCESS.md`): creazione del database dei dati, import dal file Excel con tabella delle anomalie, collegamento del programma ai dati e query di controllo.

---

## 11. Rischi e come ridurli

| Rischio | Probabilità | Come ridurlo |
|---|---|---|
| Danneggiamento del back-end (rete instabile, PC spento durante il salvataggio) | Media se la cartella è su un PC, bassa su server cablato | Back-end su server, niente Wi-Fi né cartelle sincronizzate; backup giornaliero; "Compatta e ripristina" periodico |
| Access non disponibile su qualche PC | Dipende dalle licenze | Access Runtime gratuito; verifica R1–R2 prima di iniziare |
| Operatori abituati al Calendario a griglia | Alta | Vista Calendario per settimana simile al foglio attuale; periodo in parallelo |
| Dati importati male | Bassa | Controllo dei conteggi; Excel conservato come archivio |
| Nessuno in ufficio sa modificare il programma | Media | Documentazione, codice commentato in italiano, persona di riferimento |
| Tempi più lunghi del previsto | Media | Migrazione a fasi; Excel resta in uso fino alla fine |
| Front-end vecchio su qualche PC dopo un aggiornamento | Media | Controllo di versione all'avvio: il front-end avvisa se non è l'ultimo |

---

## 12. Privacy e sicurezza

- **Permessi**: Access non ha un vero sistema di utenti e password per i dati; la protezione si fa con i **permessi della cartella** sul server (solo gli operatori dell'ufficio).
- **Conservazione**: la pulizia a 18 mesi resta, come query mensile con conferma e registro.
- **Backup**: le copie del back-end contengono dati personali; vanno nella stessa area protetta e cancellate dopo il periodo stabilito (oggi 15 copie).
- **Tracciabilità**: ogni inserimento, modifica, spostamento, annullamento e invio email viene registrato con utente Windows, data e ora.
- **Minimizzazione**: con la tabella CANDIDATI separata, alla scadenza dei 18 mesi si possono eliminare insieme candidato, pratiche e prenotazioni non più necessari.
- **DPO**: utile informarlo del cambio di strumento (stessi dati e stesse finalità, diversa conservazione tecnica).

---

## 13. Come decidere

Rispondi a queste domande, una volta raccolti i dati del periodo di prova:

| Domanda | Se sì | Se no |
|---|---|---|
| Più operatori devono prenotare **contemporaneamente** almeno qualche volta a settimana? | Punto a favore di Access | Excel basta |
| Capita che il file sia "in sola lettura" perché aperto da un collega? | Punto a favore | — |
| C'è **Access o il Runtime** sui PC degli operatori (o si può installare)? | Si può procedere | Valutare Lists + Power Apps o restare su Excel |
| C'è una **cartella sul server** dell'ente, con backup? | Si può procedere | Prima ottenerla: senza, Access non è affidabile |
| Tutti gli operatori usano **PC Windows**? | Si può procedere | Access non è adatto |
| C'è una persona disposta a fare da riferimento per il programma? | Si può procedere | Rischio di dipendenza da chi l'ha realizzato |

**Regola pratica**: se le prime due risposte sono "no", **restare su Excel**. Se sono "sì" e i requisiti tecnici ci sono, **migrare ad Access** seguendo il piano del capitolo 10.

### Cosa fare nel frattempo

Per misurare il bisogno, nelle prossime 2–3 settimane annotate (anche su un foglio a parte) ogni volta che:

- il file era aperto da un collega e non si poteva prenotare;
- due persone avrebbero dovuto prenotare insieme.

Con questi numeri la decisione diventa semplice.

---

## 14. Appendice: struttura delle tabelle

| Tabella | Campo | Tipo | Regole |
|---|---|---|---|
| **CANDIDATI** | IDCandidato | Numerazione automatica | Chiave |
| | Cognome, Nome | Testo breve | Richiesti, maiuscolo |
| | Telefono, Telefono2 | Testo breve | Telefono richiesto, 9–11 cifre |
| | Email | Testo breve | Formato email |
| **PRATICHE** | IDPratica | Numerazione automatica | Chiave |
| | IDCandidato | Numerico | Collegato a CANDIDATI |
| | DataRegistrazione | Data | Non nel futuro |
| | (Scadenza) | Calcolata in query | DataRegistrazione + 6 mesi (da IMPOSTAZIONI) |
| **SEDUTE** | IDSeduta | Numerazione automatica | Chiave |
| | Data | Data | Univoca |
| | Posti | Numerico | Da 1 a 4 |
| **TURNI** | IDTurno | Numerazione automatica | Chiave |
| | IDSeduta | Numerico | Collegato a SEDUTE |
| | Ora | Data/ora | 08:30 … 12:30 |
| **PRENOTAZIONI** | IDPrenotazione | Numerazione automatica | Chiave |
| | IDPratica | Numerico | Collegato a PRATICHE |
| | IDTurno | Numerico | Collegato a TURNI |
| | Postazione | Numerico | Da 1 a Posti della seduta; univoco con IDTurno |
| | MarcaOperativa | Testo breve | Prefisso accettato + 6 cifre |
| | DataPrenotazione | Data | Predefinita: oggi |
| | Operatore | Testo breve | Utente Windows |
| | InseritoIl | Data/ora | Predefinita: adesso |
| **INVII_EMAIL** | IDInvio, IDSeduta, InviataIl, Operatore, Destinatari | — | |
| **REGISTRO** | IDRegistro, DataOra, Operatore, Operazione, MarcaOperativa, Prima, Dopo | — | Nessun nome di candidato |
| **REGISTRO_PULIZIE** | IDPulizia, DataOra, Operatore, Soglia, Eliminate | — | |
| **IMPOSTAZIONI** | Parametro, Valore, Descrizione | — | Stessi parametri del foglio Excel |
| **CHIUSURE** (facoltativa) | Data, Motivo | — | Festività, per aprire più sedute insieme |

**Differenze nella versione realizzata** (`access/modCreaDatabase.bas`, 29/11/2026): in SEDUTE il campo si chiama `DataSeduta` (`Data` è una parola riservata di Access); CHIUSURE non c'è, perché i giorni di chiusura restano nel parametro di IMPOSTAZIONI come in Excel; REGISTRO_PULIZIE ha i conteggi separati (prenotazioni, candidati, cognomi, righe da verificare); c'è in più IMPORT_ANOMALIE per i controlli dell'import. Marca operativa e telefono non hanno una regola di convalida nella tabella, perché nei dati vecchi ci sono valori fuori formato: il controllo resta nelle maschere.

---

## 15. Alternativa: Microsoft Lists + Power Apps

*Capitolo aggiunto il 28/11/2026. Mockup delle schermate: artifact "Prenotazione quiz – app Power Apps".*

### 15.1 In sintesi

| Domanda | Risposta breve |
|---|---|
| Cos'è | Un'**app** creata con Power Apps (strumento di Microsoft 365) che lavora su **elenchi** di Microsoft Lists, conservati in un sito SharePoint dell'ente |
| Lavoro contemporaneo | **Sì**, senza limiti pratici per un ufficio |
| Da dove si usa | Da **browser** (anche su Mac), dall'app Power Apps su **telefono e tablet**, dentro **Teams** |
| Cosa serve | Licenze Microsoft 365 dell'ente che includano Power Apps (con i connettori "standard"), un sito SharePoint, permessi |
| Server o cartelle di rete | **Non servono**: i dati sono nel cloud Microsoft 365 dell'ente |
| Lavoro | Circa **5–8 settimane** di calendario, inclusa la prova in parallelo |
| Raccomandazione | Se l'ente ha già Microsoft 365 con Power Apps, è **più adatta di Access**: niente server, niente installazioni, uso anche da Mac e telefono, email inviate direttamente dall'app |

### 15.2 Come funzionerebbe

```mermaid
flowchart LR
    subgraph M365["Microsoft 365 dell'ente"]
        subgraph SP["Sito SharePoint 'Prenotazione quiz'"]
            L1[("Elenco Candidati")]
            L2[("Elenco Pratiche")]
            L3[("Elenco Sedute / Turni")]
            L4[("Elenco Prenotazioni")]
            L5[("Registro, Invii email, Impostazioni")]
        end
        APP["App Power Apps<br/>'Prenotazione quiz'"]
        FLOW["Flussi Power Automate<br/>pulizia 18 mesi, backup, promemoria"]
        MAIL["Outlook / casella dell'ufficio"]
    end
    U1["PC (browser o Teams)"] --> APP
    U2["Mac (browser)"] --> APP
    U3["Telefono / tablet"] --> APP
    APP <--> SP
    FLOW <--> SP
    APP -- email in Ccn --> MAIL
```

- **Microsoft Lists** (elenchi di SharePoint): sono le "tabelle" con i dati. Ogni elenco ha colonne con tipi e regole (obbligatorio, valori unici, scelta da un elenco).
- **Power Apps** (app "canvas"): le schermate dei mockup (Home, Prenota, Calendario, Cerca/Sposta/Annulla, Email, Sedute). Si costruisce nel browser, con formule simili a quelle di Excel (linguaggio **Power Fx**), non con VBA.
- **Power Automate**: i lavori automatici, cioè pulizia mensile a 18 mesi, copia di backup, eventuali promemoria.
- **Outlook**: l'email della seduta può partire **direttamente dall'app** (dalla casella dell'operatore o da una casella condivisa dell'ufficio), senza copia e incolla.

### 15.3 Requisiti da verificare con l'assistenza informatica

| # | Requisito | Perché | Cosa chiedere |
|---|---|---|---|
| P1 | **Licenze Microsoft 365 con Power Apps** per tutti gli operatori | Molti piani (es. Business Basic/Standard/Premium, E3, E5, e diversi piani per la PA) includono l'uso di Power Apps e Power Automate con i connettori **standard** (SharePoint, Outlook) | "I nostri utenti possono creare e usare app Power Apps su elenchi SharePoint?" |
| P2 | **Power Apps abilitato** nel tenant dell'ente | Alcuni enti lo disattivano o lo limitano con criteri (DLP) | "Power Apps e Power Automate sono abilitati? Ci sono criteri che bloccano SharePoint o Outlook?" |
| P3 | Un **sito SharePoint** (o un team di Teams) per l'ufficio | Ospita gli elenchi; i permessi del sito decidono chi vede i dati | "Possiamo avere un sito/team riservato agli operatori dell'ufficio?" |
| P4 | Una **persona che crea l'app** con permessi di "maker" | Chi costruisce l'app nel browser | Di solito basta la licenza P1 |
| P5 | Eventuale **casella email condivisa** dell'ufficio | Per inviare le convocazioni a nome dell'ufficio | "Possiamo avere una casella condivisa con permesso 'Invia come'?" |
| P6 | **Conservazione e backup** | SharePoint ha cestino e cronologia delle versioni, ma non è un backup completo | "Il tenant ha criteri di conservazione o backup per SharePoint?" |
| P7 | **Privacy** | Dati personali nel cloud dell'ente | Verifica con il DPO (in genere già coperta dal contratto Microsoft 365 dell'ente) |

**Senza P1 e P2 questa strada non è percorribile** (resterebbe Access, o Excel).

Un'altra possibilità da chiedere all'IT è **Dataverse for Teams**: un database vero (con relazioni tra tabelle) incluso in alcune licenze Microsoft 365, usabile da un'app Power Apps dentro Teams. È più robusto di Lists per i dati collegati, ma lega l'app a un team di Teams. Se è disponibile, vale la pena valutarlo insieme all'IT.

### 15.4 Gli elenchi (modello dei dati)

Lo stesso modello del capitolo 5, con le colonne di Lists:

| Elenco | Colonne principali | Regole |
|---|---|---|
| **Candidati** | Cognome, Nome, Telefono, Telefono2, Email | Cognome, Nome, Telefono obbligatori |
| **Pratiche** | Candidato (ricerca su Candidati), DataRegistrazione | Data obbligatoria |
| **Sedute** | Data, Posti (1–4) | Data con **valori univoci** |
| **Turni** | Seduta (ricerca), Ora | |
| **Prenotazioni** | Pratica (ricerca), Turno (ricerca), Postazione, MarcaOperativa, DataPrenotazione, Operatore, **ChiavePosto** | ChiavePosto = "IDTurno-Postazione" con **valori univoci**: due operatori non possono salvare lo stesso posto |
| **InviiEmail** | Seduta (ricerca), InviataIl, Operatore, Destinatari | |
| **Registro** | DataOra, Operatore, Operazione, Marca, Prima, Dopo | Nessun nome di candidato |
| **Impostazioni** | Parametro, Valore, Descrizione | |
| **Chiusure** (facoltativo) | Data, Motivo | |

Note tecniche da rispettare nella progettazione:

- **Ricerche "delegabili"**: Power Apps lavora bene su elenchi grandi solo se filtri e ricerche usano operazioni che SharePoint sa eseguire da sé (per esempio "il cognome inizia con…", "data maggiore o uguale a oggi"). Le altre ricerche funzionano solo sui primi 500–2.000 elementi. Con la conservazione a 18 mesi (circa 2.000 prenotazioni) è gestibile, ma le schermate vanno progettate con questo vincolo.
- **Soglia di visualizzazione di SharePoint** (5.000 elementi per vista): con la pulizia a 18 mesi non si raggiunge.
- **Contemporaneità**: la colonna ChiavePosto univoca garantisce che, se due operatori scelgono lo stesso posto nello stesso istante, il secondo salvataggio venga rifiutato e l'app proponga la postazione successiva.

### 15.5 Cosa diventa cosa (rispetto all'Excel attuale)

| Excel oggi | Lists + Power Apps |
|---|---|
| Elenco Candidati | Elenchi Candidati, Pratiche, Prenotazioni |
| Calendario a griglia | Elenchi Sedute e Turni + schermata Calendario (settimana) |
| Home | Schermata Home |
| Nuova prenotazione, Cerca/Sposta/Annulla, Modifica | Schermate dell'app |
| Email seduta (copia indirizzi) | Schermata Email: **invio diretto** in Ccn da Outlook (oppure copia, come oggi) |
| Registro operazioni / pulizie | Elenchi Registro e RegistroPulizie, compilati dall'app e dai flussi |
| Pulizia a 18 mesi (Alt+F8) | **Flusso pianificato** ogni mese, con riepilogo via email |
| Backup giornaliero | Cronologia versioni e cestino di SharePoint + **flusso** che esporta una copia (es. ogni settimana in un file Excel nella stessa area riservata) |
| Impostazioni | Elenco Impostazioni (modificabile solo dai responsabili) |
| Verifica dati, protezione fogli | **Non servono**: dati non duplicati, gli operatori usano solo l'app |
| Istruzioni | Schermata di aiuto nell'app |
| Versione | Le versioni dell'app sono gestite da Power Apps (si può tornare a una versione precedente) |

### 15.6 Access e Lists + Power Apps a confronto

| Aspetto | Access diviso | Lists + Power Apps |
|---|---|---|
| Lavoro contemporaneo | Sì (rete locale) | Sì |
| Dove si usa | Solo PC Windows in ufficio | Browser (anche Mac), Teams, telefono, tablet |
| Infrastruttura | Cartella su server, Access/Runtime sui PC | Nessuna: Microsoft 365 dell'ente |
| Installazioni sui PC | Sì (front-end su ogni PC) | No |
| Aggiornamenti dell'app | Distribuire il nuovo front-end | Pubblicazione immediata per tutti |
| Email ai candidati | Copia indirizzi (o Outlook installato) | Invio diretto da Outlook / casella dell'ufficio |
| Calendario a griglia | Maschera/report | Schermata (galleria per settimana) |
| Robustezza dei dati | Buona su server cablato; rischio danneggiamento su reti instabili | Alta (SharePoint) |
| Backup | Da organizzare (copia del file) | Versioni e cestino + flusso di export |
| Licenze | Access per chi sviluppa, Runtime gratuito per gli altri | Incluse in molti piani Microsoft 365 (da verificare) |
| Riuso del lavoro fatto in Excel | Logica VBA in buona parte riusabile | Regole e modello sì; il codice si riscrive in Power Fx |
| Competenze per la manutenzione | Access/VBA | Power Apps/Power Fx (più diffuse negli enti con Microsoft 365) |
| Dipendenza da Internet | No (rete locale) | Sì |
| Lavoro di realizzazione | 4–6 settimane | 5–8 settimane |

**In breve**: con Microsoft 365 e Power Apps disponibili, **Lists + Power Apps** è la scelta più moderna e con meno infrastruttura. **Access** resta preferibile se Power Apps non è abilitato, se serve lavorare senza Internet o se l'ente preferisce soluzioni installate in sede.

### 15.7 Piano di migrazione a fasi

| Fase | Attività | Durata indicativa | Chi |
|---|---|---|---|
| **0. Verifiche** | Requisiti P1–P7 con l'IT e il DPO; conteggio dei conflitti in Excel per 2–3 settimane | 2–3 settimane (in parallelo) | Ufficio + IT |
| **1. Sito ed elenchi** | Creare il sito/team riservato, gli elenchi con colonne, regole e valori univoci, l'elenco Impostazioni | 1–2 giorni | Io: schema esatto colonna per colonna e istruzioni; ufficio: crea nel browser |
| **2. Import dei dati** | Pulizia finale in Excel, preparazione di file di import (uno per elenco), import e controllo dei conteggi | 1–2 giorni | Io: preparo i file e le istruzioni; ufficio: importa e verifica |
| **3. App: schermate principali** | Home, Nuova prenotazione (con prima data utile e controlli), Cerca/Sposta/Annulla/Modifica | 2–3 settimane | Io: formule Power Fx e istruzioni per ogni controllo; ufficio: costruisce nel browser e prova |
| **4. App: funzioni accessorie** | Calendario, Sedute (nuova, posti, elimina), Email con invio diretto, aiuto | 1 settimana | Come sopra |
| **5. Flussi automatici** | Pulizia mensile a 18 mesi, export di backup, eventuali promemoria | 2–3 giorni | Io: passaggi del flusso; ufficio: crea in Power Automate |
| **6. Prova in parallelo** | 2 settimane di uso dell'app con Excel come controllo | 2 settimane | Ufficio |
| **7. Passaggio** | Ultimo import, Excel archiviato in sola lettura, condivisione dell'app con gli operatori, breve formazione | 1 giorno | Ufficio + IT |

### 15.8 Rischi specifici

| Rischio | Come ridurlo |
|---|---|
| Power Apps non abilitato o licenze insufficienti | Verifica P1–P2 prima di iniziare |
| Ricerche lente o incomplete su elenchi grandi (delegazione) | Ricerche progettate delegabili; conservazione a 18 mesi |
| Mancanza di Internet | Raro in ufficio; tenere Excel in sola lettura come consultazione di emergenza nei primi mesi |
| Formule Power Fx da correggere durante la costruzione | Costruzione a passi piccoli con prova dopo ogni schermata (come fatto per Excel) |
| Dipendenza da chi ha creato l'app | App di proprietà di un account dell'ufficio o condivisa con un secondo responsabile; documentazione |
| Permessi troppo larghi sul sito | Sito riservato, gruppi SharePoint con i soli operatori, Impostazioni modificabili solo dai responsabili |

---

## 16. Alternativa: Excel diviso (file dati + file applicazione)

Aggiunto il 29/11/2026. È la soluzione più vicina al file di oggi: si resta in Excel, ma i dati vanno in un file a parte, come nell'Access "diviso" del capitolo 3.

### 16.1 In sintesi

| Domanda | Risposta breve |
|---|---|
| Cos'è | Un **file dati** in cartella condivisa (solo Calendario, elenco, registri, impostazioni) e un **file applicazione** su ogni PC (Home, Settimana, Sedute aperte, finestre e macro) |
| Cosa risolve | Più operatori tengono aperta l'applicazione insieme: niente più "file aperto da un altro utente / sola lettura" |
| Cosa non risolve del tutto | Due salvataggi **nello stesso istante**: Excel non li gestisce da solo, serve un "lucchetto" fatto con le macro |
| Cosa serve | Solo Excel sui PC e la cartella condivisa che si usa già. Nessuna licenza o installazione nuova |
| Quanto lavoro | Circa **1–2 settimane**: pochi giorni di realizzazione (si riusa quasi tutto) e una settimana di prova in parallelo |
| Adatta se | **2–3 operatori**, che solo di rado prenotano nello stesso momento, tutti in ufficio sulla stessa rete |

### 16.2 Come funzionerebbe

```
 PC operatore 1                 Cartella condivisa                 PC operatore 2
┌──────────────────────┐      ┌──────────────────────────┐      ┌──────────────────────┐
│ Prenotazioni.xlsm    │      │ PRENOTAZIONI_DATI.xlsx   │      │ Prenotazioni.xlsm    │
│ (applicazione)       │◄────►│  Calendario, Elenco,     │◄────►│ (applicazione)       │
│ Home, Settimana,     │      │  Registri, Impostazioni  │      │ stessa copia         │
│ Sedute aperte,       │      │ PRENOTAZIONI_DATI.lock   │      │                      │
│ finestre, macro      │      │  (lucchetto, solo mentre │      │                      │
└──────────────────────┘      │   qualcuno scrive)       │      └──────────────────────┘
                              │ Backup\                  │
                              └──────────────────────────┘
```

**Per leggere** (Home, Settimana, Sedute aperte, Cerca, prima data utile): la macro apre il file dati **in sola lettura**, copia in memoria ciò che serve e lo richiude subito. Con le dimensioni di oggi (≈ 2.000 prenotazioni) ci vogliono uno o due secondi. Chi legge non blocca nessuno.

**Per scrivere** (prenota, sposta, annulla, modifica, nuova seduta, posti, email inviata, pulizia):
1. la macro crea il **lucchetto**, un piccolo file `PRENOTAZIONI_DATI.lock` con nome dell'operatore e ora. Se c'è già, aspetta e riprova per qualche secondo; poi avvisa: "Sta salvando Mario, riprova tra un momento";
2. apre il file dati in scrittura e **ricontrolla** che il posto sia ancora libero (un collega potrebbe averlo appena preso);
3. scrive, salva, chiude;
4. cancella il lucchetto e aggiorna lo schermo.

Tutto dura pochi secondi, quindi due operatori si incrociano solo se premono "Prenota" quasi nello stesso istante, e in quel caso il secondo aspetta.

**Lucchetto rimasto appeso** (PC bloccato o rete caduta a metà salvataggio): se il lucchetto ha più di 2 minuti, la macro lo considera abbandonato, avvisa e chiede se toglierlo.

### 16.3 Cosa diventa cosa

| Oggi (file unico) | Con Excel diviso |
|---|---|
| Fogli Calendario, Elenco Candidati, Registro operazioni, Registro pulizie, Impostazioni | Nel **file dati** (`.xlsx`, senza macro), in cartella condivisa |
| Home, Settimana, Sedute aperte, Istruzioni, Verifica | Nel **file applicazione**, ridisegnati dai dati letti |
| Finestre e moduli VBA | Nel file applicazione. Cambia solo il punto in cui leggono e scrivono: un nuovo modulo "accesso ai dati" con `LeggiDati`, `ApriPerScrivere`, `SalvaEChiudi`, lucchetto |
| Maschera nascosta | Non serve più: l'archiviazione scrive direttamente nel file dati |
| Backup giornaliero | Resta, ma copia il **file dati** (il file applicazione non contiene dati) |
| Protezione dei fogli | Il file dati si protegge con password di modifica nota alle sole macro; gli operatori non lo aprono a mano |
| Versione delle macro | All'apertura il file applicazione confronta la propria versione con quella pubblicata nella cartella condivisa e avvisa se è vecchia |

### 16.4 Requisiti da verificare

| # | Requisito | Perché |
|---|---|---|
| X1 | Cartella condivisa raggiungibile da tutti i PC con permesso di **lettura e scrittura** (anche per creare e cancellare il lucchetto) | Senza scrittura non si salva né si crea il lucchetto |
| X2 | Rete **cablata e stabile** in ufficio | Un salvataggio interrotto può danneggiare il file dati |
| X3 | La cartella **non** sincronizzata con OneDrive/SharePoint in modo automatico | La sincronizzazione crea copie in conflitto e confonde il lucchetto |
| X4 | Macro abilitate sui PC (percorso attendibile per il file applicazione) | Come oggi |
| X5 | Stessa versione di Excel (o compatibile) su tutti i PC | Le finestre sono create dal codice: versioni molto diverse possono disegnarle in modo diverso |

### 16.5 Le tre strade a confronto

| Aspetto | Excel diviso | Access diviso | Lists + Power Apps |
|---|---|---|---|
| Più operatori con il programma aperto | Sì | Sì | Sì |
| Due salvataggi nello stesso istante | Il secondo aspetta qualche secondo (lucchetto fatto a mano) | Gestiti dal database, riga per riga | Gestiti dal servizio |
| Velocità con più persone | Buona con 2–3 operatori; ogni lettura apre un file intero | Buona | Buona (dipende da Internet) |
| Rischio di danneggiare i dati | Medio su rete instabile | Medio su rete instabile, basso con SQL Server | Basso |
| Installazioni nuove | Nessuna | Access o Runtime sui PC | Nessuna (browser) |
| Riuso del lavoro fatto | **Quasi tutto** (schermate, finestre, controlli) | La logica VBA in buona parte; maschere da rifare | Regole e modello; tutto il resto da rifare |
| Aspetto e abitudini | Identici a oggi | Nuove maschere | Nuova app |
| Uso fuori ufficio o da telefono | No | No | Sì |
| Lavoro di realizzazione | **1–2 settimane** | 4–6 settimane | 5–8 settimane |
| Quando smette di bastare | Molti operatori, conflitti frequenti, rete instabile | Uso da fuori ufficio o da Mac | — |

### 16.6 Piano a fasi

| Fase | Attività | Durata indicativa | Chi |
|---|---|---|---|
| **0. Verifiche** | Requisiti X1–X5; conteggio per 2–3 settimane di quante volte il file risulta aperto da un collega | 2–3 settimane (in parallelo) | Ufficio |
| **1. Modulo di accesso ai dati** | Nuovo modulo con lettura in sola lettura, apertura per scrivere, lucchetto, salvataggio sicuro (prima su una copia temporanea, poi sostituzione) | 1–2 giorni | Io: codice; ufficio: importa |
| **2. Separazione dei file** | Macro una tantum che crea `PRENOTAZIONI_DATI.xlsx` con i fogli dei dati e alleggerisce il file applicazione | 1 giorno | Io: macro; ufficio: lancia e controlla i conteggi |
| **3. Adeguamento delle funzioni** | Home, Settimana, Sedute aperte, finestre e controlli leggono e scrivono tramite il nuovo modulo; backup sul file dati; avviso di versione | 2–3 giorni | Io: codice; ufficio: importa e prova |
| **4. Prova a due** | Due PC insieme: prenotazioni contemporanee sullo stesso turno, lucchetto, PC spento a metà salvataggio (su una copia) | 1–2 giorni | Ufficio |
| **5. Uso in parallelo** | Una settimana di uso reale con il vecchio file in sola lettura come controllo | 1 settimana | Ufficio |
| **6. Passaggio** | File applicazione copiato su ogni PC, vecchio file archiviato, breve spiegazione ai colleghi | Mezza giornata | Ufficio |

### 16.7 Rischi e come ridurli

| Rischio | Come ridurlo |
|---|---|
| Due operatori prenotano lo stesso posto insieme | Lucchetto + nuovo controllo del posto subito prima di scrivere: il secondo riceve "posto appena occupato, scegline un altro" |
| Lucchetto rimasto dopo un blocco del PC | Scadenza dopo 2 minuti con richiesta di conferma; macro `SbloccaDati` per l'emergenza |
| File dati danneggiato da un salvataggio interrotto | Salvataggio su copia temporanea e sostituzione solo a salvataggio riuscito; backup giornaliero (ultime 15 copie); su rete instabile valutare Access + SQL Server |
| Qualcuno apre e modifica il file dati a mano | Password di modifica sul file dati, cartella con permessi ai soli operatori, istruzioni chiare |
| Colleghi con versioni diverse del file applicazione | Controllo di versione all'apertura con avviso e percorso della copia aggiornata |
| Lentezza su rete lenta | Lettura di un'unica volta per schermata, dati tenuti in memoria finché non si salva; conservazione a 18 mesi già attiva |
| Sincronizzazione OneDrive che crea copie in conflitto | Requisito X3: cartella di rete normale, non sincronizzata |

### 16.8 Come scegliere tra le tre strade

1. **Prima misurare** (fase 0, uguale per tutte): quante volte in 2–3 settimane il file risulta aperto da un collega.
2. **Conflitti rari, 2–3 operatori, tutti in ufficio** → **Excel diviso**: il passo più piccolo, si tiene tutto il lavoro fatto e sparisce il "sola lettura".
3. **Conflitti frequenti o più operatori, solo in ufficio** → **Access diviso** (capitoli 3–14), eventualmente con SQL Server se l'IT lo gestisce.
4. **Serve usarlo anche fuori ufficio, da Mac o da telefono, e l'ente ha Power Apps** → **Lists + Power Apps** (capitolo 15).

Excel diviso non chiude le altre strade: il file dati, già separato e pulito, è anche il punto di partenza ideale per l'import in Access o in Lists.
