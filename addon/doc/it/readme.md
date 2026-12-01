# BOA: Better Office Accessibility

BOA è una potente suite di miglioramenti dell’accessibilità per Microsoft Office, nata da uno sviluppo assistito dall’IA e progettata per migliorare notevolmente l’esperienza d’uso dello screen reader per gli utenti di NVDA. L’intero codice sorgente è stato generato utilizzando Anti Gravity 2.0. BOA interviene direttamente sui componenti dell’interfaccia utente non accessibili e introduce strumenti di navigazione rapida per Excel, Word e PowerPoint.

---

## ⌨️ Riferimento dei tasti di scelta rapida
* Per impostazione predefinita, il prefisso corrisponde a NVDA più E. È possibile modificarlo nella finestra di dialogo Gesti di immissione.

| Funzione | Combinazione di tasti | Contesto / Note |
| :--- | :--- | :--- |
| **Attiva la modalità Comando** | `[Prefix]` (predefinito: `NVDA+E`) | Attiva la modalità Comando con prefisso (emette un segnale acustico acuto) |
| **Annulla la modalità Comando** | `Escape` | Esce dalla modalità Comando con prefisso |
| **MIGLIORAMENTI DI EXCEL** | | |
| **Analizza la disposizione del foglio** | `[Prefix]`, poi `L` | Eseguire in Excel prima di navigare tra i blocchi di dati |
| **Vai al blocco di dati più vicino** | `[Prefix]`, poi `J` | Richiede prima l’analisi della disposizione |
| **Apri l’organizzatore di più fogli** | `[Prefix]`, poi `X` | Apre la finestra di dialogo accessibile per riordinare i fogli |
| **Annunciatore della formula grezza** | `[Prefix]`, poi `F2` | Una singola pressione legge la stringa della formula grezza |
| **Editor avanzato delle formule** | `[Prefix]`, poi `F2` due volte | Una doppia pressione apre l’editor di formule multilinea accessibile |
| **Traccia precedenti** | `[Prefix]`, poi `Shift+P` | Consente di tracciare i precedenti con la stessa funzionalità, in modo accessibile. |
| **Traccia dipendenti** | `[Prefix]`, poi `Shift+D` | Consente di tracciare i dipendenti in modo accessibile; premendo Invio su una cella si viene trasferiti direttamente a quella cella. |
| **Dettagli della formattazione condizionale** | `[Prefix]`, poi `F` | Annuncia tutti i dettagli di formattazione della cella con il focus |
| **Sposta il foglio attivo a sinistra** | `NVDA+Shift+LeftArrow` | Sposta il foglio attivo di una posizione verso sinistra |
| **Sposta il foglio attivo a destra** | `NVDA+Shift+RightArrow` | Sposta il foglio attivo di una posizione verso destra |
| **Sposta il foglio all’inizio/alla fine** | `NVDA+Shift+Home` / `End` | Porta il foglio ai limiti assoluti della cartella di lavoro |
| **Nascondi / visualizza riga** | `Ctrl+9` / `Ctrl+Shift+9` | Scelta rapida nativa; BOA annuncia esplicitamente la modifica della visibilità |
| **Nascondi / visualizza colonna** | `Ctrl+0` / `Ctrl+Shift+0` | Scelta rapida nativa; BOA annuncia esplicitamente la modifica della visibilità |
| **Visualizza colonna (alternativa)** | `NVDA+Ctrl+Shift+0` | Evita i conflitti con i tasti di scelta rapida di Windows per la lingua di immissione |
| **Associa una cella a uno slot di memoria** | `[Prefix]`, poi `Shift+1` fino a `Shift+9` | Assegna la cella corrente a uno slot di monitoraggio in background |
| **Leggi lo slot della cella monitorata** | `[Prefix]`, poi da `1` a `9` | Richiama e legge il valore dello slot assegnato |
| **Vai direttamente a uno slot** | `Alt` + da `1` a `9` | Sposta immediatamente il cursore su uno slot monitorato |
| **Torna alla cella precedente** | `[Prefix]`, poi `\` | Dopo aver controllato uno slot, torna immediatamente alla cella precedente |
| **Finestra di dialogo Gestione slot** | `[Prefix]`, poi `Alt+M` | Apre una finestra di dialogo per visualizzare e gestire tutti i monitor attivi |
| **Attiva/disattiva il monitoraggio in background** | `[Prefix]`, poi `M` | Attiva o disattiva manualmente il monitoraggio dei calcoli in background |
| **Cancella tutti gli slot di memoria** | `[Prefix]`, poi `Backspace` | Elimina tutti i monitor delle celle salvati in background |
| **MIGLIORAMENTI DI POWERPOINT** | | |
| **Analizzatore della disposizione delle diapositive** | `[Prefix]`, poi `L` | Analizza e annuncia la disposizione spaziale della diapositiva corrente |
| **Analizzatore del documento** | `[Prefix]`, poi `D` | Genera un indice completo e un rapporto sullo stato del documento |
| **Organizzatore di più diapositive** | `[Prefix]`, poi `X` | Apre la finestra di dialogo accessibile per riordinare più diapositive |
| **MIGLIORAMENTI DI WORD** | | |
| **Verificatore della formattazione** | `[Prefix]`, poi `F` | Verifica la presenza di incongruenze di formattazione nel documento corrente |
| **Analizzatore del documento** | `[Prefix]`, poi `D` | Analizza la disposizione e la struttura del documento Word corrente |
| **Analizzatore degli elementi del documento** | `[Prefix]`, poi `E` | Apre la finestra di dialogo dell’analizzatore degli elementi per esaminare, esplorare e modificare 20 tipi di elementi dei documenti Word |
| **Leggi la nota a piè di pagina in corrispondenza del cursore** | `[Prefix]`, poi `N` | Una singola pressione legge la nota a piè di pagina in corrispondenza del cursore, con la relativa formattazione e gli oggetti incorporati |
| **Visualizzatore / editor delle note a piè di pagina** | `[Prefix]`, poi `N` due volte | Una rapida doppia pressione apre il browser di note avanzate formattate (per le note complesse) oppure l’editor delle note |
| **Leggi la nota di chiusura in corrispondenza del cursore** | `[Prefix]`, poi `Shift+N` | Una singola pressione legge la nota di chiusura in corrispondenza del cursore, con la relativa formattazione e gli oggetti incorporati |
| **Visualizzatore / editor delle note di chiusura** | `[Prefix]`, poi `Shift+N` due volte | Una rapida doppia pressione apre il browser di note avanzate formattate (per le note complesse) oppure l’editor delle note |
| **Leggi il commento e le risposte** | `[Prefix]`, poi `C` | Una singola pressione legge il commento in corrispondenza del cursore, l’autore, lo stato di risoluzione, il numero di risposte e la risposta più recente |
| **Editor dei commenti e risposte** | `[Prefix]`, poi `C` due volte | Una rapida doppia pressione apre l’editor dei commenti e il visualizzatore delle risposte della discussione |
| **Torna indietro dal riquadro delle note** | `[Prefix]`, poi `\` | Dopo la modifica nel riquadro delle note a piè di pagina o delle note di chiusura di Word, ripristina la posizione del cursore salvata nel documento principale |

*(A tutti questi comandi è inoltre possibile assegnare tasti di scelta rapida diretti e autonomi nella finestra di dialogo Gesti di immissione di NVDA, sotto `BOA (Better Office Accessibility)`.)*

---

## 🚀 Funzionalità

### Miglioramenti di Excel

#### 1. Analizzatore della disposizione dei fogli e memorizzazione nella cache
Analizza istantaneamente qualsiasi foglio di lavoro Excel per comprenderne la struttura, gli elementi nascosti e i blocchi di dati.

* **Come funziona:** BOA analizza rapidamente il foglio e annuncia i blocchi di dati attivi. Inoltre, segnala la presenza di **schede dei fogli di lavoro nascoste**, **filtri** attivi, **modalità protette** e **limiti esterni nascosti** (ad esempio, se sono nascoste colonne vicino al bordo destro del foglio, in modo da non rischiare di perdere dati fuori schermo).
* **Navigazione dei dati:** Dopo l’analisi, è possibile utilizzare i tasti di scelta rapida per passare da un blocco di dati all’altro e spostare immediatamente il cursore tra i blocchi individuati, evitando facilmente migliaia di celle vuote.

#### 2. Organizzatore di più fogli
Riordina e organizza istantaneamente più fogli contemporaneamente tramite una finestra di dialogo completamente accessibile.

* **Come funziona:** Apre una finestra di dialogo in cui è possibile selezionare un foglio e assegnargli una nuova posizione. Gli spostamenti pianificati vengono elencati in una tabella di dati (premere `Del` per rimuovere un errore). Fare clic su `OK` per riordinare immediatamente la cartella di lavoro.

#### 3. Spostamento rapido dei fogli
Sposta immediatamente il foglio attivo a sinistra, a destra, all’inizio assoluto o alla fine assoluta utilizzando i tasti di scelta rapida.

#### 4. Ridenominazione accessibile dei fogli
* Quando si rinomina un foglio, NVDA, nel comportamento nativo, ha difficoltà a leggere i caratteri digitati.
* BOA inserisce una classe personalizzata `ExcelSheetRenameEdit` che utilizza il motore `SafeRichEdit`; in questo modo, durante la ridenominazione è possibile leggere con precisione carattere per carattere, parola per parola o riga per riga. Questa funzione migliora il comportamento di ridenominazione predefinito già esistente.

#### 5. Monitoraggio delle righe e delle colonne nascoste
* Tiene traccia in modo proattivo degli spostamenti nella griglia per evitare che vengano persi dati nascosti o filtrati.
* **Attraversamento di celle frammentate:** Se si attraversa una sezione della griglia molto frammentata o nascosta (ad esempio, passando dalla riga 3 alla riga 10 perché le righe da 4 a 9 sono nascoste), BOA annuncia esplicitamente «Righe da 4 a 9 nascoste». In questo modo si è sempre consapevoli dei dati saltati nella struttura.

#### 6. Annunciatore della formattazione condizionale
* Legge automaticamente il colore, lo stile del carattere e la tonalità dello sfondo delle celle che sono state modificate dinamicamente dalle regole di formattazione condizionale di Excel.
* Comunica lo stato visivo effettivo della cella, anziché soltanto il valore grezzo sottostante. Inizialmente, quando il focus si sposta sulla cella, annuncia «ha una formattazione condizionale e alcuni altri dettagli minori». Per informazioni complete, utilizzare la combinazione di tasti di scelta rapida dettagliata, ovvero NVDA E e F.

#### 7. Annuncio migliorato della selezione
Annuncia se una cella o un intervallo di celle è selezionato o deselezionato.

#### 8. Monitoraggio delle celle
* **Monitoraggio delle celle:** Utilizzare le sequenze di comandi per associare celle specifiche a slot di memoria. È possibile tornare a tali celle e leggerle in qualsiasi momento usando lo slot numerico assegnato.
* **Monitoraggio continuo:** Le celle assegnate agli slot vengono monitorate automaticamente in background. Se Excel avvia un ricalcolo o una modifica della cella, BOA annuncia immediatamente il nuovo valore. È possibile attivare o disattivare manualmente il monitoraggio oppure cancellare tutti gli slot tramite i comandi.
* **Excel: miglioramenti di Monitoraggio celle Pro:**
    - **Finestra di dialogo Gestione slot (`NVDA+E`, poi `Alt+M`):** Apre una finestra di dialogo che elenca tutte le celle attualmente monitorate. Premere `Enter` per passare immediatamente a una di esse.
    - **Torna indietro (`NVDA+E`, poi `\`):** Dopo aver controllato uno slot, torna immediatamente alla cella su cui si stava lavorando in precedenza.
    - **Accesso diretto allo slot (`Prefix + Alt` + `Slot Number`):** Consente di raggiungere direttamente uno slot di cella assegnato.

#### 9. Editor avanzato
* **Excel: editor avanzato (editor di formule accessibile):** Una soluzione rivoluzionaria per modificare formule molto lunghe.
    - **Una singola pressione di `NVDA+E`, poi `F2`:** Annuncia immediatamente la stringa della formula grezza della cella attiva (oppure annuncia «Nessuna formula»).
    - **Doppia pressione di `NVDA+E`, poi `F2`:** Apre un editor multilinea completamente accessibile per modificare in sicurezza formule molto lunghe e annidate. Il tasto nativo `Enter` aggiunge interruzioni di riga per facilitare la lettura, mentre `Ctrl+Enter` salva la formula in Excel.
    - *Controlli di sicurezza:* Intercetta in sicurezza gli errori di sintassi prima che danneggino il foglio e rileva gli errori successivi al calcolo (come `#NAME?` o `#DIV/0!`) per avvisare immediatamente in caso di errore in una formula.

#### 10. Miglioramenti alla verifica e alla valutazione delle formule
* **Excel: verifica e valutazione delle formule:** Sono stati aggiunti tasti di scelta rapida personalizzati (`NVDA+E`, poi `Shift+P`, e `NVDA+E`, poi `Shift+D`) per tracciare in modo affidabile i precedenti e i dipendenti. Inoltre, la finestra di dialogo nativa «Valuta formula» di Excel è ora completamente accessibile; NVDA legge automaticamente i risultati della valutazione mentre si procede attraverso i passaggi del calcolo!

### Miglioramenti di PowerPoint

#### 1. Selettori di colore accessibili
* Sblocca la finestra di dialogo Colore personalizzato in PowerPoint.
* Identifica e legge correttamente e in modo esplicito le caselle di modifica «Rosso», «Verde» e «Blu» (tramite la sostituzione di `PowerPointRGBEdit`).
* Rende accessibile il campo di immissione Hex, precedentemente invisibile, in modo che NVDA possa leggere chiaramente l’intero valore del colore in formato Hex.

#### 2. Supporto della griglia dei colori standard
* Quando si naviga nella griglia esagonale dei colori «Standard» di PowerPoint, normalmente viene annunciato «Grafica» oppure non viene pronunciato nulla.
* BOA tiene traccia dei tasti freccia mentre ci si sposta nell’esagono e recupera in background il valore del colore nascosto, annunciandolo in tempo reale (ad esempio, «Colore #FF0000»).

#### 3. Organizzatore di più diapositive
* **PowerPoint: organizzatore di più diapositive (sperimentale) (`NVDA+E`, poi `X`):** Come per la funzionalità di Excel, ora è possibile riordinare, spostare e organizzare immediatamente più diapositive PowerPoint contemporaneamente tramite una finestra di dialogo completamente accessibile.

#### 4. Analizzatore della disposizione delle diapositive
* **PowerPoint: analizzatore della disposizione delle diapositive (sperimentale) (`NVDA+E`, poi `L`):** Analizza immediatamente la diapositiva attualmente attiva per comprenderne la disposizione spaziale e i vincoli di accessibilità, garantendo un’esperienza con lo screen reader completamente fluida e reattiva. Ciò significa che qui si ottengono dettagli sulla diapositiva corrente, analoghi a quelli forniti dall’analizzatore della disposizione dei fogli di Excel.

#### 5. Analizzatore completo del documento [PPT]
* **PowerPoint: analizzatore completo del documento (sperimentale) (`NVDA+E`, poi `D`):** Uno strumento di accessibilità altamente avanzato, elaborato in background, che mappa un’intera presentazione senza bloccare il motore vocale di NVDA. Fornisce un indice virtuale altamente navigabile, rileva le discrepanze nell’ordine di lettura (ordine visivo rispetto all’ordine Z), segnala le diapositive che contengono un «muro di testo» e mappa oggetti complessi come SmartArt e tabelle di dati.

#### 6. Miglioramenti allo spostamento [regolazione] delle forme
* **PowerPoint: modalità audio per lo spostamento delle forme (sperimentale):** Introduce indicazioni audio spaziali 3D nell’area di lavoro di PowerPoint. Fornisce un riscontro uditivo che indica la direzione e i limiti di un oggetto mentre lo si sposta, migliorando notevolmente la consapevolezza spaziale.

### Miglioramenti di Word

#### 1. Analizzatore del documento ispirato e derivato dal componente aggiuntivo Word Access di Paul
* **Word: analizzatore del documento (`NVDA+E`, poi `D`):** Visualizza immediatamente una panoramica strutturale del documento Word. *(Un particolare ringraziamento a Paul: questa funzionalità è stata ispirata direttamente dal suo brillante componente aggiuntivo «Word Access». Gli siamo profondamente riconoscenti per il lavoro fondamentale svolto in questo ambito!)*

#### 2. Verificatore della formattazione
* **Word: verificatore della formattazione (`NVDA+E`, poi `F`):** Analizza il documento Word per individuare incongruenze di formattazione e garantire il rispetto degli standard visivi.

#### 3. Motore per note a piè di pagina, note di chiusura e commenti
Un sistema unificato di lettura, esplorazione e modifica delle annotazioni di Word, compatibile sia con Microsoft 365 moderno (UIA) sia con Word classico.

* **Modalità di navigazione per carattere e parola:** Configurare separatamente **note a piè di pagina**, **note di chiusura** e **commenti** nelle impostazioni di BOA (`Comportamento predefinito di NVDA`, `Annuncia il contenuto (solo sintesi vocale)` oppure `Annuncia il contenuto con segnali acustici (bip)`). Per impostazione predefinita, le note a piè di pagina vengono lette nel flusso del testo; le tonalità discrete facoltative (**600 Hz** in apertura / **400 Hz** in chiusura) separano il contenuto delle annotazioni dal corpo del testo e lo spostamento all’interno di una frase commentata evita annunci ripetitivi.
* **Lettura continua e modalità Leggi tutto:** È possibile annunciare facoltativamente note a piè di pagina, note di chiusura e commenti nel flusso del testo durante **Leggi tutto**, la lettura per riga, per paragrafo e per blocchi (`Disattivato` per impostazione predefinita; in alternativa, selezionare `Solo sintesi vocale` oppure `Sintesi vocale con segnali acustici`, con caselle di controllo separate per note a piè di pagina, note di chiusura, commenti attivi e ignorare i commenti risolti). Le note avanzate leggono in modo fluido e nell’ordine corretto elenchi annidati, collegamenti ipertestuali, tabelle, immagini, grafici, oggetti incorporati ed equazioni.
* **Esame su richiesta e instradamento intelligente (`NVDA+E`, poi `N`, `Shift+N`, `C`):**
    - **Singola pressione:** Legge la nota a piè di pagina (`N`), la nota di chiusura (`Shift+N`) o il commento (`C`) in corrispondenza del cursore, inclusi autore, stato di risoluzione, numero di risposte e, per i commenti, risposta più recente.
    - **Doppia pressione (`< 0.5 s`):**
        * **Note in testo semplice:** Apre l’**Editor delle note** con una panoramica a 4 colonne (`Contrassegno / Indice`, `Contenuto`, `Pagina`, `Anteprima`) oppure una **visualizzazione ad albero delle cartelle `Pagina X`** (`Alt+V`), che consente di modificare e salvare il testo semplice (`Alt+S` / `Ctrl+S`).
        * **Note complesse (browser di note avanzate):** Le note contenenti tabelle, immagini, grafici, equazioni, elenchi, collegamenti o campi si aprono in un visualizzatore navigabile in **Modalità navigazione** (a partire da NVDA 2026.3+, con passaggio automatico all’Editor delle note nelle versioni precedenti), che conserva i collegamenti selezionabili e le tabelle strutturate. Utilizzare **`Alt+W`** (*Modifica in Word*), **`Alt+P` / `Alt+N`** (*Nota precedente / successiva*, quando sono presenti almeno 2 note), **`Alt+L`** (*Elenco di tutte le note*), **`Alt+E`** (*Modifica testo semplice*, solo per le note in testo semplice), **`Alt+C`** (*Copia*) oppure **`Escape`** (*Chiudi*).
        * **Commenti:** Apre l’**Editor dei commenti e visualizzatore delle discussioni** con un elenco a 3 colonne (`Autore`, `Stato`, `Anteprima del commento`) oppure una **visualizzazione ad albero dei commenti e delle risposte** (`Alt+V`), una casella di commento modificabile (`Alt+S` / `Ctrl+S`) e un riquadro delle risposte di sola lettura.
* **Segnalazione delle pagine e dei contenuti che superano i limiti + protezione di sicurezza:** Mostra sia la pagina di riferimento del testo principale sia se una nota a piè di pagina continua in un’altra pagina oppure dove compare il corpo di una nota di chiusura. La modifica in testo semplice viene bloccata in sicurezza per le note avanzate, in modo da evitare la cancellazione accidentale di tabelle, immagini, collegamenti o equazioni incorporati; l’utente viene invece indirizzato a **Modifica in Word (`Alt+W`)**.
* **Modifica in Word e punto di ritorno (`NVDA+E`, poi `\`):** Selezionando **Modifica in Word (`Alt+W`)** nel Browser delle note o nell’Editor delle note, si passa direttamente al riquadro delle note a piè di pagina o delle note di chiusura di Word e la riga viene letta chiaramente. Al termine della modifica, premere **`NVDA+E`, poi `\`** per tornare direttamente al punto esatto salvato nel documento principale e ascoltare nuovamente la riga ripristinata.
* **Tasti di scelta rapida delle finestre di dialogo:** Negli editor delle note e dei commenti, premere **`Alt+V`** per passare alla visualizzazione di presentazione (`Visualizzazione elenco` / `Visualizzazione ad albero`), **`Ctrl+Tab` oppure `F6`** per spostarsi tra l’elenco o la struttura ad albero di note/commenti e l’editor di testo, **`Alt+B`** per aprire Esplora formattazione, **`Alt+S` oppure `Ctrl+S`** per salvare e **`Escape`** per annullare/chiudere.
* **Gesti personalizzabili:** Tutti gli script su richiesta possono anche essere associati direttamente nella finestra di dialogo Gesti di immissione di NVDA, sotto `BOA (Better Office Accessibility)`.

#### 4. Analizzatore degli elementi del documento (`NVDA+E`, poi `E`)
Una postazione di lavoro Word non bloccante per analizzare, esplorare, navigare e modificare gli elementi del documento senza bloccare NVDA.

* **20 tipi di elementi (`Alt+E`):** Consente di esaminare **commenti**, **revisioni (Revisioni)**, **note a piè di pagina**, **note di chiusura**, **segnalibri**, **titoli / intestazioni**, **tabelle**, **collegamenti ipertestuali**, **campi**, **campi modulo**, **controlli contenuto**, **forme disegnate (fluttuanti)**, **forme in linea (livello del testo)**, **riquadri**, **sezioni**, **errori ortografici**, **errori grammaticali**, **equazioni matematiche**, **citazioni e riferimenti** e **didascalie (figure e tabelle)**.
* **5 ambiti di ricerca (`Alt+S`) e caricamento incrementale:** Analizza **selezione / area del cursore** (oppure il paragrafo che la contiene), **intero documento**, **pagina corrente**, **dal cursore alla fine del documento** oppure **dall’inizio del documento al cursore**. I documenti di grandi dimensioni vengono analizzati in gruppi reattivi, con un pulsante **Carica altro (`Alt+L`)** per recuperare altri elementi su richiesta.
* **Visualizzazione elenco e visualizzazione ad albero intelligente (`Alt+V`):** Consente di passare istantaneamente tra una **visualizzazione elenco** semplice e una **visualizzazione ad albero** basata sul tipo, senza ripetere l’analisi di Word. Include i livelli di struttura annidati da H1 a H9 per i titoli, le cartelle di ancoraggio `Pagina X` con indicatori di contenuto eccedente per le note a piè di pagina e le note di chiusura, le cartelle Attivi e Risolti con risposte espandibili per i commenti, lo stato bibliografico Verificato o Non risolto per le citazioni, gli stati Testo alternativo mancante oppure Testo alternativo presente / Caselle di testo per le forme, la struttura Uniforme o Irregolare per le tabelle e categorie raggruppate per revisioni, collegamenti ipertestuali, segnalibri, didascalie, campi, controlli contenuto ed equazioni.
* **Anteprima dei metadati avanzati (`Alt+P`):** Consente di leggere a colpo d’occhio i dettagli specifici degli elementi, ad esempio le equazioni matematiche lineari e il contesto circostante, la verifica delle fonti bibliografiche e il contesto della frase per le citazioni, i controlli delle figure/tabelle adiacenti per le didascalie, l’impostazione della pagina della sezione (margini in cm, formato della carta, orientamento, tipo di interruzione), lo stato dei campi modulo e i messaggi di aiuto, i tipi di controlli contenuto e i relativi stati selezionati, le dimensioni di forme/riquadri, i suggerimenti ortografici e le indicazioni di revisione di Microsoft Editor per gli errori grammaticali.
* **Azioni e tasti di scelta rapida sul posto:**
    - **Navigazione e lettura:** **`Enter`** oppure **`Alt+G`** (*Vai a* un elemento in Word oppure espandi/comprimi una cartella nella visualizzazione ad albero), **`Ctrl+Tab` / `F6`** (passa dai filtri ai risultati), **`Space`** (legge il testo completo/stato della cartella), **`Ctrl+Space`** (annuncia la risposta più recente al commento), **`Alt+C`** (*Copia tutto* nel riepilogo), **`Escape`** (*Chiudi*).
    - **Modifica e azioni:** **`Alt+O` / `Ctrl+O`** (*Apri collegamento*), **`Alt+N` / `F2`** (*Rinomina segnalibro*), **`Alt+A`** (*Applica* la correzione ortografica oppure *Accetta* la revisione), **`Alt+J`** (*Rifiuta* la revisione), **`Alt+T` / `Ctrl+T`** (*Modifica testo alternativo* delle forme), **`Alt+R`** (*Rispondi* al commento), **`Alt+M` / `Ctrl+M`** (*Modifica testo* nei commenti o nelle note a piè di pagina/di chiusura in testo semplice), **`Alt+U` / `Ctrl+U`** (*Modifica autore* nei commenti) e **`Alt+D` / `Delete`** (*Elimina* gli elementi supportati oppure rifiuta la conferma per le revisioni).

### Infrastruttura e meccanismi tecnici

#### Modalità Comando con prefisso
Per evitare conflitti tra tasti premuti e altri componenti aggiuntivi di NVDA, BOA utilizza una **Modalità Comando con prefisso**:

1. Premere il tasto di scelta rapida di attivazione per entrare nella Modalità Comando. Si sentirà un segnale acustico acuto. Per impostazione predefinita, il comando è NVDA più E.
2. Premere un tasto secondario per attivare una funzione specifica.
3. Se si preme un tasto non valido, si sentirà un segnale acustico di errore.

#### Personalizzazione e pannello delle impostazioni
* Le funzionalità di BOA sono completamente modulari e possono essere attivate o disattivate in qualsiasi momento. Accedere a `Menu NVDA -> Preferenze -> Impostazioni -> Miglioramenti Office di BOA` per attivare o disattivare singolarmente le diverse funzionalità.
* **Tasti di scelta rapida acceleratori intelligenti:** Ogni singola impostazione dispone nel pannello di un tasto acceleratore `Alt+Key` matematicamente univoco. Ad esempio, premere `Alt+E` per passare immediatamente al gruppo Excel, `Alt+P` per PowerPoint e `Alt+W` per Word.
* Le impostazioni vengono salvate in modo sicuro in un file JSON autonomo (`boa_settings.json`), garantendo che la configurazione principale di NVDA non venga mai danneggiata.
* Se in futuro Microsoft Office correggerà ufficialmente un problema di accessibilità, sarà possibile disattivare in sicurezza l’hook di override specifico di BOA senza perdere le altre funzionalità del componente aggiuntivo.
* **Personalizzazione dei gesti di immissione:** Tutte le funzionalità delle applicazioni Office sono state esposte esplicitamente nella finestra di dialogo nativa Gesti di immissione di NVDA, offrendo la massima libertà di personalizzare ogni tasto di scelta rapida.

#### Sicurezza e limiti di integrazione
* Le operazioni di inserimento negli appunti verificano rigorosamente gli ID dei processi della finestra in primo piano per impedire la fuoriuscita di dati verso altre applicazioni.
* I tasti di scelta rapida personalizzati di Excel, Word e PowerPoint sono esposti nella finestra di dialogo Gesti di immissione di NVDA, nella categoria `"BOA (Better Office Accessibility)"`.

---

## 📋 Requisiti

* **NVDA:** versione 2026.1.0 o successiva (testata fino alla versione 2026.3.1).
* **Applicazioni:** Microsoft Excel, Microsoft Word e Microsoft PowerPoint.

---

## 💾 Installazione

1. Scaricare la versione più recente del file `.nvda-addon` oppure individuarla nel Negozio componenti aggiuntivi nativo di NVDA.
2. Se si installa da un file, aprire il file oppure utilizzare `Negozio componenti aggiuntivi di NVDA -> Installa da file esterno`.
3. Riavviare NVDA.

---

## 🛠️ Registro delle modifiche
### Versione 3.0.0
#### Nuove funzionalità
* **Word: analizzatore degli elementi del documento (`NVDA+E`, poi `E`):** Una postazione di lavoro rapida e reattiva per analizzare, esplorare e modificare **20 tipi di elementi dei documenti Word**, tra cui commenti, revisioni registrate, note a piè di pagina, note di chiusura, segnalibri, titoli, tabelle, collegamenti ipertestuali, campi, campi modulo, controlli contenuto, forme mobili e in linea, riquadri, sezioni, errori ortografici, errori grammaticali, equazioni matematiche, citazioni e riferimenti e didascalie. Include 5 ambiti di ricerca, caricamento in batch (**Carica altro**, `Alt+L`), anteprime avanzate e azioni sul posto (passaggio all’elemento, apertura dei collegamenti, ridenominazione dei segnalibri, applicazione di correzioni ortografiche, modifica del testo alternativo, risposta/modifica dei commenti e accettazione/rifiuto delle revisioni).
* **Word: motore per note a piè di pagina, note di chiusura e commenti (`NVDA+E`, poi `N`, `Shift+N`, `C`, `\`):**
    - **Lettura separata per carattere e lettura continua:** Scegliere se leggere note a piè di pagina, note di chiusura e commenti durante la navigazione per carattere/parola, durante Leggi tutto / la lettura per riga / paragrafo oppure in entrambe le modalità, con eventuali tonalità di delimitazione delicate (**600 Hz** all’inizio / **400 Hz** alla fine) e controlli per ignorare i commenti risolti.
    - **Lettura su richiesta e visualizzatori intelligenti:** Una singola pressione di `N` (nota a piè di pagina), `Shift+N` (nota di chiusura) oppure `C` (commento) consente di ascoltare tutti i dettagli nel punto in cui si trova il cursore; una doppia pressione permette di modificare note semplici, gestire le discussioni dei commenti oppure esplorare note avanzate (con tabelle, immagini, equazioni, elenchi e collegamenti) in un visualizzatore accessibile in **Modalità navigazione** su NVDA 2026.3+.
    - **Contenuto che supera i limiti della pagina e modifica sicura:** Mostra dove si trovano le note a piè di pagina e le note di chiusura o se si estendono su più pagine, protegge le note complesse da sovrascritture accidentali in testo semplice e consente di passare a Word (**Modifica in Word**, `Alt+W`) e tornare esattamente al punto di lettura precedente con `NVDA+E`, poi `\`.
    - **Gesti personalizzabili:** A tutti i comandi è possibile assegnare tasti di scelta rapida personalizzati nella finestra di dialogo Gesti di immissione di NVDA, sotto `BOA (Better Office Accessibility)`.
* **Visualizzazioni elenco e struttura ad albero (`Alt+V`):** È stata aggiunta un’opzione memorizzata per alternare **Visualizzazione elenco / Visualizzazione struttura ad albero** nell’Analizzatore degli elementi, nell’Editor delle note (cartelle `Pagina X`) e nell’Editor dei commenti (discussioni delle risposte ai commenti), con passaggio tra i riquadri tramite `Ctrl+Tab` / `F6` e senza alcuno spostamento del focus quando le visualizzazioni vengono aggiornate.

#### Miglioramenti dell’esperienza utente, dell’interfaccia e della compatibilità
* **Scheda delle impostazioni di Word ampliata:** Il precedente unico menu a discesa per le note a piè di pagina è stato sostituito con impostazioni separate per l’Analizzatore degli elementi, la navigazione per carattere/parola per ciascun tipo, la lettura continua con Leggi tutto, il filtraggio dei commenti e i tasti di scelta rapida su richiesta; le impostazioni BOA precedenti vengono conservate automaticamente.
* **Maggiore affidabilità con Word 365 e Word classico:** È stato rafforzato l’accesso ai documenti Word nell’**Analizzatore del documento** e nella lettura delle annotazioni, affinché le funzionalità operino in modo coerente sia in Microsoft 365 moderno sia in Word classico.
* **Supporto per NVDA 2026.3.1:** Compatibilità con NVDA 2026.3.1 verificata e aggiornata.

### Versione 2.0.1
#### Miglioramenti dell’esperienza utente e dell’interfaccia
* **Finestra di dialogo delle impostazioni a schede: [ispirata a Vision Assistant Pro]** Il pannello delle impostazioni di BOA è stato riorganizzato in schede accessibili (&Excel, &Word e &PowerPoint) utilizzando `wx.Notebook`, migliorando notevolmente la navigazione con lo screen reader ed eliminando i lunghi elenchi a scorrimento.
* **Compatibilità con NVDA 2026.2:** Compatibilità con NVDA 2026.2 verificata e garantita.

### Versione 2.0.0
#### Nuove funzionalità
* **PowerPoint: analizzatore completo del documento (sperimentale) (`NVDA+E`, poi `D`):** Uno strumento di accessibilità altamente avanzato, elaborato in background, che mappa un’intera presentazione senza bloccare il motore vocale di NVDA. Fornisce un indice virtuale altamente navigabile, rileva le discrepanze nell’ordine di lettura (ordine visivo rispetto all’ordine Z), segnala le diapositive che contengono un «muro di testo» e mappa oggetti complessi come SmartArt e tabelle di dati.
* **PowerPoint: analizzatore della disposizione delle diapositive (sperimentale) (`NVDA+E`, poi `L`):** Analizza immediatamente la diapositiva attualmente attiva per comprenderne la disposizione spaziale e i vincoli di accessibilità, garantendo un’esperienza con lo screen reader completamente fluida e reattiva. Ciò significa che qui si ottengono dettagli sulla diapositiva corrente, analoghi a quelli forniti dall’analizzatore della disposizione dei fogli di Excel.
* **PowerPoint: organizzatore di più diapositive (sperimentale) (`NVDA+E`, poi `X`):** Come per la funzionalità di Excel, ora è possibile riordinare, spostare e organizzare immediatamente più diapositive PowerPoint contemporaneamente tramite una finestra di dialogo completamente accessibile.
* **PowerPoint: modalità audio per lo spostamento delle forme (sperimentale):** Introduce indicazioni audio spaziali 3D nell’area di lavoro di PowerPoint. Fornisce un riscontro uditivo che indica la direzione e i limiti di un oggetto mentre lo si sposta, migliorando notevolmente la consapevolezza spaziale. Come già indicato, questa funzionalità è sperimentale e si attendono commenti per migliorarla.
* **Word: verificatore della formattazione (`NVDA+E`, poi `F`):** Analizza il documento Word per individuare incongruenze di formattazione e garantire il rispetto degli standard visivi.
* **Word: analizzatore del documento (`NVDA+E`, poi `D`):** Visualizza immediatamente una panoramica strutturale del documento Word. *(Un particolare ringraziamento a Paul: questa funzionalità è stata ispirata direttamente dal suo brillante componente aggiuntivo «Word Access». Gli siamo profondamente riconoscenti per il lavoro fondamentale svolto in questo ambito!)*
* **Word: annunciatore automatico delle note a piè di pagina:** Le note a piè di pagina vengono ora annunciate automaticamente nel flusso del testo durante la lettura, in base alle impostazioni personalizzate di BOA. *(Nota: il supporto per le note di chiusura e i commenti è previsto per una versione futura.)*
* **Excel: editor avanzato (editor di formule accessibile):** Una soluzione rivoluzionaria per modificare formule molto lunghe.
    - **Una singola pressione di `NVDA+E`, poi `F2`:** Annuncia immediatamente la stringa della formula grezza della cella attiva (oppure annuncia «Nessuna formula»).
    - **Doppia pressione di `NVDA+E`, poi `F2`:** Apre un editor multilinea completamente accessibile per modificare in sicurezza formule molto lunghe e annidate. Il tasto nativo `Enter` aggiunge interruzioni di riga per facilitare la lettura, mentre `Ctrl+Enter` salva la formula in Excel.
    - *Controlli di sicurezza:* Intercetta in sicurezza gli errori di sintassi prima che danneggino il foglio e rileva gli errori successivi al calcolo (come `#NAME?` o `#DIV/0!`) per avvisare immediatamente in caso di errore in una formula.
* **Excel: verifica e valutazione delle formule:** Sono stati aggiunti tasti di scelta rapida personalizzati (`NVDA+E`, poi `Shift+P`, e `NVDA+E`, poi `Shift+D`) per tracciare in modo affidabile i precedenti e i dipendenti. Inoltre, la finestra di dialogo nativa «Valuta formula» di Excel è ora completamente accessibile; NVDA legge automaticamente i risultati della valutazione mentre si procede attraverso i passaggi del calcolo!
* **Excel: miglioramenti di Monitoraggio celle Pro:**
    - **Finestra di dialogo Gestione slot (`NVDA+E`, poi `Alt+M`):** Apre una finestra di dialogo che elenca tutte le celle attualmente monitorate. Premere `Enter` per passare immediatamente a una di esse.
    - **Torna indietro (`NVDA+E`, poi `\`):** Dopo aver controllato uno slot, torna immediatamente alla cella su cui si stava lavorando in precedenza.
    - **Accesso diretto allo slot (`Alt` + `Slot Number`):** Ignora completamente il prefisso e passa immediatamente allo slot di cella assegnato.
* **Personalizzazione dei gesti di immissione:** Tutte le funzionalità delle applicazioni Office sono state esposte esplicitamente nella finestra di dialogo nativa Gesti di immissione di NVDA, offrendo la massima libertà di personalizzare ogni tasto di scelta rapida.

#### Miglioramenti dell’esperienza utente e dell’interfaccia
* **Rapporti unificati consultabili:** È stato adottato un sistema unificato di report HTML in tutto il componente aggiuntivo. Funzionalità come l’Annunciatore della formattazione condizionale di Excel, gli Analizzatori della disposizione e gli Analizzatori del documento non si limitano più a pronunciare grandi blocchi di testo: i risultati vengono ora aperti in una finestra HTML nativa e navigabile, che consente di esaminare i dati con i propri tempi.
* **Excel: monitoraggio migliorato di dipendenti e precedenti:** È stata notevolmente migliorata la riproduzione vocale dei tasti di scelta rapida nativi di Excel per il tracciamento delle formule (`Ctrl+[` per i precedenti diretti e `Ctrl+]` per i dipendenti diretti). NVDA annuncia ora esplicitamente quali celle sono state selezionate.
* **Excel: supporto per le celle unite:** Le celle unite vengono ora rilevate correttamente e annunciate esplicitamente dal monitoraggio delle celle che salta gli spazi vuoti.

#### Correzioni di bug
* **Word: doppia lettura degli elementi degli elenchi:** È stata implementata una patch temporanea per correggere il bug per cui NVDA legge due volte gli elementi degli elenchi dei paragrafi in alcune visualizzazioni di Word.
* **Excel: bug di localizzazione del monitoraggio delle celle:** Sono stati risolti i bug di tracciamento sottostanti causati dai recenti aggiornamenti di localizzazione delle traduzioni.

### Novità della versione v1.6.1
* **Localizzazione approfondita dei file:** Sono state corrette le stringhe di traduzione mancanti all’interno dei moduli di miglioramento di Excel (come l’Analizzatore della disposizione dei fogli e lo Spostamento rapido dei fogli) per garantire una copertura della localizzazione del 100%.
* **Supporto ampliato alle traduzioni:** Sono state aggiunte al sistema 7 nuove lingue (turco, polacco, coreano, ucraino, ceco, urdu e punjabi).
  *(Nota: queste traduzioni sono state generate dall’IA, pertanto potrebbero contenere alcuni piccoli errori o imprecisioni.)*

### v1.6.0
* **Supporto completo alle traduzioni:** Il componente aggiuntivo è ora completamente localizzato e supporta 17 lingue internazionali.
  *(Nota: queste traduzioni sono state generate dall’IA, pertanto potrebbero contenere alcuni piccoli errori o imprecisioni.)*
* **Gestione rigorosa del codice:** Sono state applicate intestazioni di copyright GPL-2.0 all’intero codice sorgente.

### Versione 1.5.0
#### Nuove funzionalità
##### Radar di fine dei dati
Quando si naviga in fogli di calcolo di grandi dimensioni, può essere difficile capire se una cella vuota indica che si è raggiunta la fine di un elenco oppure se si tratta semplicemente di un’interruzione nei dati. Il **Radar di fine dei dati** funziona come un controllo intelligente dei limiti, per evitare di spostarsi alla cieca con i tasti freccia attraverso spazi vuoti.
Ogni volta che si raggiunge una cella vuota, BOA analizza immediatamente le celle rimanenti nella direzione di spostamento. Se non sono assolutamente presenti altri dati, lo annuncia in modo proattivo:

* *«Nessun altro dato sotto»*
* *«Nessun altro dato sopra»*
* *«Nessun altro dato a destra»*
* *«Nessun altro dato a sinistra»*

**Opzioni di configurazione:**
È possibile configurare questa funzionalità tramite `Preferenze di NVDA -> Impostazioni -> Miglioramenti Office di BOA`. Poiché i fogli di calcolo possono contenere complessità nascoste (come formule invisibili o righe compresse), il radar offre tre modalità operative:

1. **Disattivato:** Disattiva completamente il radar.
2. **Controllo rigoroso della memoria (CountA) [predefinito]:** L’approccio più sicuro e veloce. Controlla la memoria grezza del foglio di calcolo. Se rileva *qualsiasi elemento* al di sotto della posizione corrente (incluse righe nascoste, testo, numeri o formule invisibili), rimane completamente silenzioso per evitare falsi allarmi. Annuncia «Nessun altro dato» soltanto quando il resto del foglio è matematicamente vuoto al 100%.
3. **Solo dati visibili (motore matematico):** Un motore altamente avanzato progettato per fogli complessi. Filtra in modo intelligente le righe nascoste e le formule invisibili (ad esempio, `=""`). Rimane silenzioso soltanto se nel percorso sono effettivamente presenti numeri o testo visibili.

### Versione 1.4 - 2026-06-12
#### Nuove funzionalità
* **Monitoraggio delle celle:** Utilizzare le sequenze di comandi per associare celle specifiche a slot di memoria. È possibile tornare a tali celle e leggerle in qualsiasi momento usando lo slot numerico assegnato.
* **Monitoraggio continuo:** Le celle assegnate agli slot vengono monitorate automaticamente in background. Se Excel avvia un ricalcolo o una modifica della cella, BOA annuncia immediatamente il nuovo valore. È possibile attivare o disattivare manualmente il monitoraggio oppure cancellare tutti gli slot tramite i comandi.

#### Correzioni di bug

### Versione 1.3.0 — 2026-06-05
*Versione finale.*

#### Nuove funzionalità
* **Analizzatore della disposizione dei fogli:** È stata aggiunta una potente infrastruttura per l’analisi della disposizione. Rileva istantaneamente la protezione del foglio di lavoro, i filtri di colonna attivi, le schede dei fogli di lavoro nascoste e i bordi assoluti nascosti, memorizzando nella cache i blocchi di dati individuati.
* **Navigazione guidata dei blocchi di dati:** Dopo l’analisi, la navigazione consente di spostare immediatamente il cursore tra i principali gruppi di dati, evitando senza difficoltà le celle vuote.
* **Annunciatore della formattazione condizionale:** Rileva e legge automaticamente il colore dinamico, lo stile del carattere e la tonalità dello sfondo delle celle modificate dalle regole di formattazione condizionale di Excel.
* **Acceleratori espliciti delle impostazioni:** L’interfaccia grafica delle impostazioni di BOA è stata completamente rinnovata per rispettare rigorosamente l’architettura di NVDA. Ogni casella di controllo delle funzionalità dispone ora di un tasto di scelta rapida `Alt+Letter` univoco a livello globale, evitando la navigazione ciclica della tastiera ed eliminando i problemi di navigazione tramite la prima lettera.

#### Correzioni di bug
* **Rilevamento dei limiti dei bordi assoluti:** I controlli nativi dei limiti `UsedRange` di COM sono stati sostituiti con controlli matematici assoluti unidimensionali dei limiti (`Row 1048576` e `Column 16384`) per garantire il rilevamento di righe/colonne nascoste anche quando si trovano molto al di fuori del blocco di dati attivo.
* **Interruzioni di sicurezza per le proprietà COM a caricamento differito:** I cicli delle proprietà COM sono stati resi più robusti per impedire il blocco dei thread di NVDA durante la valutazione di milioni di strutture nascoste contigue.

### Versione 1.2.0 — 2026-06-03
*Versione finale.*

#### Nuove funzionalità
* **Memorizzazione nella cache all’avvio dell’applicazione:** Importante revisione architetturale. I moduli principali vengono ora caricati in modo differito esattamente quando si porta il focus sulle applicazioni Office. Ciò elimina il ritardo all’avvio, risolve completamente il problema del focus dell’oggetto «sconosciuto» nelle finestre di dialogo di ridenominazione e conserva la struttura del codice sorgente distribuito su più file.
* **Monitoraggio celle migliorato (calcolo COM 1D):** È stata riscritta la logica di rilevamento degli spazi tra le celle nascoste in modo da valutare soltanto sezioni trasversali unidimensionali (`current_col` oppure `current_row`). Ciò riduce di oltre 16 milioni di celle il carico di calcolo COM, eliminando immediatamente i blocchi della navigazione quando si attraversano intervalli nascosti.
* **Cancellazione della memoria del processo:** È stato implementato il monitoraggio dell’handle della finestra di Excel (`Hwnd`) per rilevare quando l’utente chiude e riapre Excel. Questa funzione cancella attivamente gli stati globali obsoleti della memoria e risolve completamente il falso annuncio «Foglio nascosto» quando si apre un nuovo «Book1».

#### Correzioni di bug
* **Annuncio doppio della selezione:** È stato abbandonato l’uso asincrono e inaffidabile di `winUser.getKeyState` ed è stato implementato `api.getLastInputGesture()` per sopprimere perfettamente gli annunci doppi quando si utilizzano i tasti Shift+Freccia.
* **Disattivazione del rilevatore dei limiti:** Il rilevatore proattivo dei limiti è stato disattivato per proteggere la stabilità della navigazione nativa di NVDA; si utilizza interamente il monitoraggio che salta gli spazi.

### Versione 1.1.0 — 2026-05-30
*Versione finale.*

#### Nuove funzionalità
* **Interfaccia grafica delle impostazioni:** È stato aggiunto un pannello nativo BOA Office Enhancements in `NVDA -> Preferenze -> Impostazioni` per attivare o disattivare facilmente le funzionalità.
* **Hook SafeRichEdit:** Impedisce gli arresti anomali silenziosi di NVDA durante l’interazione con i controlli RichEdit in Office 2024.
* **Tasti di scelta rapida personalizzabili:** Tutti i tasti di scelta rapida di BOA sono ora completamente disponibili nella finestra di dialogo Gesti di immissione di NVDA, nella categoria «Better Office Accessibility».
* **Excel: rilevamento del salto di righe/colonne nascoste:** Annuncia in modo proattivo quando, durante la navigazione, si oltrepassano righe o colonne nascoste, assicurando che non vengano persi dati filtrati. La funzione può essere attivata o disattivata nelle impostazioni.

#### Correzioni di bug
* **Sicurezza dei thread:** Tutti i ritardi bloccanti (`time.sleep`) sono stati rimossi e sostituiti con callback asincroni non bloccanti di NVDA, per garantire che lo screen reader non abbia mai interruzioni durante le operazioni in background.

### Versione 1.0.0 — 2026-05-24
*Prima versione pubblica.*

#### Nuove funzionalità
* **Excel: organizzatore di più fogli:** Riordina immediatamente più fogli contemporaneamente tramite una finestra di dialogo completamente accessibile.
* **Excel: spostamento rapido dei fogli:** Sposta il foglio attivo a sinistra, a destra, all’inizio o alla fine tramite comandi da tastiera.
* **Excel: ridenominazione accessibile dei fogli:** Intercetta il campo nativo di ridenominazione non accessibile e lo sostituisce con una finestra di dialogo accessibile e affidabile.
* **Excel: monitoraggio intelligente della selezione:** Annuncia con precisione la selezione e la deselezione di intervalli composti da più celle.
* **PowerPoint: selettori di colore accessibili:** Consente a NVDA di leggere con precisione i valori RGB e Hex nella finestra di dialogo Colore personalizzato.
* **PowerPoint: supporto della griglia dei colori standard:** Intercetta la navigazione tramite i tasti freccia per leggere i codici Hex nascosti nella griglia esagonale dei colori non accessibile.

---

## 🙏 Crediti e ringraziamenti

* **Paul (`paulber19`) — *Word Access* (`wordAccessEnhancement`, GPL-2.0):** Un ringraziamento speciale per i concetti fondamentali relativi alle proprietà degli oggetti Word e alla loro enumerazione, che hanno ispirato l’**Analizzatore dei documenti Word** e l’**Analizzatore degli elementi dei documenti Word** di BOA.
* **Vision Assistant Pro:** Si riconosce il contributo di ispirazione per la disposizione accessibile a schede di tipo Notebook nel pannello delle impostazioni di BOA (`&Excel`, `&Word`, `&PowerPoint`).
* **Tester e collaboratori che hanno fornito commenti:** Un sentito ringraziamento agli utenti di NVDA e ai tester della comunità i cui riscontri reali, rapporti sui bug e suggerimenti contribuiscono a dare forma e a perfezionare BOA.
