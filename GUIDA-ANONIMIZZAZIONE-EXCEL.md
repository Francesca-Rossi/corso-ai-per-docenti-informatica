# Guida passo passo: anonimizzare un file Excel con il *Data Anonymization Toolkit*

**Strumento:** [Data Anonymization Toolkit – Anonimizzatore Fogli Excel](https://francesca-rossi.github.io/data-anonymization-toolkit/sheets.html)
**Durata:** circa 10 minuti
**Difficoltà:** base (non serve saper programmare)

---

## Che cos'è l'anonimizzazione e perché farla

Immagina di dover condividere un foglio Excel con un collega, un fornitore o un ente, ma **senza che si capisca di chi si tratta**. L'*anonimizzazione* serve proprio a questo: si sostituiscono i dati "pericolosi" con altri valori, in modo che la persona **non sia più riconoscibile**.

In questa guida usiamo uno strumento gratuito che funziona **interamente dentro il browser**:

> 🔒 Nessun file viene caricato su internet. Nessuna intelligenza artificiale, nessun server: i dati restano sul tuo computer. Lo strumento lo dichiara nella schermata iniziale e puoi verificarlo tu stesso guardando il codice della pagina.

### Due parole su "dati personali" e "quasi-identificatori"

| Tipo | Esempi | Perché sono un problema |
|---|---|---|
| **Dati personali** (diretti) | Nome, cognome, codice fiscale, email, telefono, indirizzo | Identificano la persona **da soli** |
| **Quasi-identificatori** | Data di nascita, comune di nascita, sesso, CAP, città, professione, reddito | Da soli sembrano innocui, ma **messi insieme** identificano quasi sempre la persona |

Esempio pratico: "Ingegnere che abita a Roma con reddito 40.000 €" potrebbe essere una sola persona. Per questo **non basta cancellare il nome**: bisogna ragionare anche sulle colonne che restano.

---

## Passo 0 — Preparare un file Excel di prova

Prima di tutto ho creato un file Excel fittizio con **13 colonne** e **10 righe** (persone inventate). Serve per fare esercizio senza rischiare dati veri.

![File Excel originale con dati personali e quasi-identificatori](screenshots/00-dati-originali.png)

**Come sono state suddivise le colonne:**

- 🔴 **Dati personali:** Nome, Cognome, Codice Fiscale, Telefono, Email, Via e Numero Civico
- 🟠 **Quasi-identificatori:** Data di Nascita, Comune di Nascita, Sesso, CAP, Città, Professione, Reddito Annuale
- 🟢 **Da lasciare in pace (per ora):** Sesso e Professione resteranno invariati per farvi vedere la differenza

> 💡 **Vuoi rifare il file di prova?** Nella cartella della guida c'è lo script `crea_excel.py`: eseguendolo (con Python installato) ricrea `dati_anagrafica.xlsx`. Se preferisci, puoi creare a mano un qualsiasi foglio Excel: basta che abbia l'intestazione nella prima riga.

---

## Passo 1 — Aprire lo strumento

1. Apri il tuo browser (Chrome, Edge, Firefox… va bene qualsiasi).
2. Incolla questo indirizzo nella barra in alto:
   `https://francesca-rossi.github.io/data-anonymization-toolkit/sheets.html`
3. Premi invio.

Comparirà questa pagina:

![Pagina iniziale dello strumento Anonimizzatore Dati Excel](screenshots/01-pagina-iniziale.png)

Cosa notare:

- In alto c'è la scritta **"Anonimizzatore Dati Excel"** e la rassicurazione *"Nessuna AI. Nessun server. I dati rimangono nel tuo browser."*
- La barra colorata elenca i **6 passi** del lavoro: *1. Carica → 2. Ispeziona → 3. Colonne → 4. Configura → 5. Anteprima → 6. Esporta*. Quel passo che stai facendo si illumina in blu.
- I due pulsanti in alto **Anonimizza** / **De-anonimizza** scelgono la direzione del lavoro: si parte quasi sempre da **Anonimizza**.
- In alto a destra c'è **IT | EN** per la lingua (di default è già in italiano).

---

## Passo 2 — Caricare il file Excel

Clicca sul riquadro tratteggiato **"Clicca per caricare"** e scegli `dati_anagrafica.xlsx`, oppure **trascina** il file con il mouse dentro il riquadro.

Appena carichi il file, lo strumento fa una prima "fotografia" del documento:

![File caricato: riquadro di ispezione con formato, fogli, righe e colonne](screenshots/02-file-caricato.png)

Controlla che i numeri tornino:

| Cosa vedi | Nel nostro file |
|---|---|
| Formato | XLSX |
| Fogli | 1 |
| Righe dati | 10 |
| Colonne | 13 |

Sotto c'è la lista dei fogli con la casella già spuntata (**Anagrafica**). Se il tuo file ha più fogli, **spunta solo quelli che vuoi trattare**: i fogli non spuntati restano esattamente come sono.

> ⚠️ **Nota importante** (la vedi nella fascia gialla): il file di output viene **ricostruito da zero**. Vengono conservati valori, nomi e ordine dei fogli, celle unite, larghezze e formati numerici, ma **NON** i grafici, le tabelle pivot, i colori delle celle e le macro. Se il tuo file è pieno di grafici, tienine una copia di backup.

---

## Passo 3 — Scegliere le colonne e il metodo colonna per colonna

Scorri verso il basso fino alla sezione **"3. Seleziona le colonne da anonimizzare"**. Per ogni colonna ci sono due cose da fare:

1. **La casella di spunta** a sinistra: spuntandola dici allo strumento *"questa colonna la trasformi"*. Se **non** la spunti, la colonna **resta identica**.
2. **Il menu a tendina** a destra: scegli **come** trasformarla.

![Sezione 3: elenco delle colonne con caselle e menu per il metodo - prime colonne](screenshots/03-selezione-colonne.png)

![Sezione 3: elenco delle colonne - colonne finali](screenshots/03b-selezione-colonne-fine.png)

### I 5 metodi disponibili (spiegati con parole semplici)

| Metodo | Cosa fa | Esempio | Reversibile? |
|---|---|---|---|
| **Oscuramento Totale** | Sostituisce tutto con degli asterischi | `Rossi` → `***` | ❌ No |
| **Oscuramento Parziale** | Tieni i primi e gli ultimi caratteri, nascondi il resto | `Marco` → `M***o` | ❌ No |
| **Pseudonimo (ID costante)** | Sostituisce con un codice: uguali → stesso codice | `Roma` → `ID_000001` | ❌ No (ma i dati restano collegabili tra loro) |
| **Generalizzazione numerica** | Trasforma i numeri esatti in intervalli | `42000` → `40000-49999` | ❌ No |
| **Cifratura reversibile (AES-GCM)** | "Chiude a chiave" con una password | `RSSMRC80A...` → `ENCv1.IMdBz...` | ✅ **Sì** (serve la password) |

### La scelta fatta in questa guida

| Colonna | Metodo scelto | Risultato ottenuto |
|---|---|---|
| Nome | Oscuramento Parziale | `Marco` → `M***o` |
| Cognome | Oscuramento Totale | `Rossi` → `***` |
| Codice Fiscale | Pseudonimo | `RSSMRC80A01H501Z` → `ID_000001` |
| Data di Nascita | Oscuramento Totale | `1980-01-01` → `***` |
| Comune di Nascita | Pseudonimo | `Roma` → `ID_000001` (chi è di Roma resta collegato a Roma) |
| **Sesso** | *nessuna spunta* | `M` → `M` (invariato) |
| Via e Numero Civico | Oscuramento Totale | `Via Roma 12` → `***` |
| CAP | Oscuramento Parziale | `00100` → `0***0` |
| Città | Pseudonimo | `Roma` → `ID_000001` |
| Telefono | Oscuramento Parziale | `333 1234567` → `3***7` |
| Email | Oscuramento Totale | `marco.rossi@example.it` → `***` |
| **Professione** | *nessuna spunta* | `Ingegnere` → `Ingegnere` (invariato) |
| Reddito Annuale (€) | Generalizzazione numerica | `42000` → `40000-49999` |

> 💡 **Consiglio:** non serve anonimizzare tutto. Scegli in base a cosa devi **ancora usare** del file: se ti serve fare statistiche per fascia di reddito, generalizza; se non ti serve affatto la professione, oscurala del tutto.

---

## Passo 4 — Le opzioni di trasformazione

Subito sotto c'è la sezione **"4. Metodo predefinito per le colonne selezionate"**: quei **cinque pallini radio** servono a dare *lo stesso metodo a tutte le colonne spuntate in blocco*. Se però hai già scelto il metodo colonna per colonna (come abbiamo fatto noi), **i pallini si possono ignorare**.

A destra ci sono le **opzioni** che regolano i risultati:

![Sezione 4: metodi, opzioni di trasformazione, avviso e riepilogo della selezione](screenshots/04-opzioni-metodo.png)

| Opzione | Cosa controlla | Valore usato qui |
|---|---|---|
| **Stringa di mascheratura** | Con cosa si copre il testo | `***` |
| **Parziale: mantieni inizio / fine** | Quanti caratteri tenere all'inizio e alla fine | `1` e `1` (da cui `M***o`) |
| **Formato pseudonimo** | Aspetto del codice sostitutivo | `Sequenziale: ID_000001` |
| **Generalizza: larghezza intervallo** | Quanto è largo l'intervallo dei numeri | `10000` (da cui `40000-49999`) |
| **Generalizza: formato output** | Intervallo testuale o solo il numero inferiore | `Intervallo testuale (30-39)` |

Poi guarda il riquadro **"RIEPILOGO DELLA SELEZIONE"**: è il tuo "controllo di qualità" prima di andare avanti. Deve elencare esattamente le colonne che volevi toccare (nel nostro caso 11 colonne, non 13).

> ⚠️ **Attenzione:** la fascia gialla avverte che oscuramento, pseudonimo e generalizzazione sono **irreversibili**. Senza il file originale non potrai più tornare indietro. **Conserva sempre una copia del file di partenza!**

---

## Passo 5 — Generare l'anteprima

Clicca il pulsante blu **"Genera Anteprima"**.

A compare una finestra di conferma che ti avverte che stai per applicare trasformazioni **irreversibili**: clicca **OK** per continuare (è normale).

![Anteprima dei dati trasformati con i pulsanti per scaricare](screenshots/05-anteprima.png)

Cosa leggere in questa schermata:

- La tabella **"Anteprima Dati (Prime righe)"** mostra il risultato *prima* di scaricare: puoi controllare con i tuoi occhi che tutto sia come te lo aspettavi.
- Nel riquadro **"DETTAGLIO ELABORAZIONE"** c'è il conteggio: **110 valori trasformati** (11 colonne × 10 righe).
- La scritta *"L'anteprima viene generata esclusivamente in memoria nel browser"* significa che i dati non hanno lasciato il computer.
- In basso i due pulsanti finali: **"Scarica File Anonimizzato"** (verde) e **"Azzera file e sessione"**.

Se qualcosa non ti convince (una colonna dimenticata, un metodo sbagliato), **non scaricare**: torna su, cambia le impostazioni e premi di nuovo "Genera Anteprima".

---

## Passo 6 — Scaricare il file anonimizzato

Clicca il pulsante verde **"Scarica File Anonimizzato"**. Il file finisce nella **cartella Download** del browser, con nome `dati_anagrafica_anonymized.xlsx` (cambia: non sovrascrive l'originale ✅).

Ecco il risultato finale, confrontalo con l'immagine del file originale del Passo 0:

![File anonimizzato: confronto con l'originale](screenshots/07-risultato-anonimizzato.png)

**Confronto diretto (prima → dopo):**

| Colonna | Prima | Dopo |
|---|---|---|
| Nome | Marco | `M***o` |
| Cognome | Rossi | `***` |
| Codice Fiscale | RSSMRC80A01H501Z | `ID_000001` |
| Data di Nascita | 1980-01-01 | `***` |
| Comune di Nascita | Roma | `ID_000001` |
| Sesso | M | `M` *(invariato)* |
| Via e Numero Civico | Via Roma 12 | `***` |
| CAP | 00100 | `0***0` |
| Telefono | 333 1234567 | `3***7` |
| Email | marco.rossi@example.it | `***` |
| Professione | Ingegnere | `Ingegnere` *(invariato)* |
| Reddito Annuale | 42000 | `40000-49999` |

La prima riga (le intestazioni delle colonne) **non viene mai toccata**: così il file resta leggibile.

---

## Variante A — La cifratura reversibile (quando il dato ti serve ancora)

A volte non vuoi *distruggere* il dato, ma solo **metterlo sotto chiave**: pensa a un codice fiscale che deve restare collegabile tra vari file, ma che non deve essere leggibile a occhio nudo. Per questo serve **"Cifratura reversibile (AES-GCM)"**.

1. Scegli questo metodo sul menu a tendina della colonna (qui: **Codice Fiscale**) e spunta la casella:

![Colonna Codice Fiscale impostata su Cifratura reversibile AES-GCM](screenshots/08-cifratura-impostazioni.png)

2. Comparirà il riquadro **"Password di Sicurezza"**: scrivi una password e **annotala da qualche parte sicuro**. Non viene salvata da nessuna parte, resta solo nella memoria del browser per il tempo dell'operazione.

![Riquadro password di sicurezza compilato con il riepilogo della selezione](screenshots/09-password-cifratura.png)

3. Premi **"Genera Anteprima"** e guarda il risultato: il codice fiscale diventa una lunga sequenza che inizia con `ENCv1.`

![Anteprima con codice fiscale cifrato](screenshots/10-anteprima-cifratura.png)

> ⚠️ **Chiarezza:** la cifratura **NON è anonimizzazione**. È una *pseudonimizzazione*: chi ha la password riconverte tutto. Se il file deve diventare davvero anonimo, usa piuttosto l'oscuramento o la generalizzazione.

---

## Variante B — Rimettere i dati a posto (De-anonimizza)

Se hai cifrato dei dati, puoi riaverli in chiaro in qualsiasi momento:

1. Clicca il pulsante **"De-anonimizza"** in alto. La pagina cambia: ora dice *"1. Carica il file anonimizzato da decifrare"*.

![Modalità De-anonimizza](screenshots/11-de-anonimizza.png)

2. Carica il file cifrato, spunta la colonna **Codice Fiscale**, inserisci la **stessa password** di prima.
3. Clicca **"De-anonimizza e Genera Anteprima"**.

![Anteprima con i codici fiscali ripristinati](screenshots/12-de-anonimizza-anteprima.png)

I codici fiscali tornano originali (`RSSMRC80A01H501Z`) e il riquadro conferma **"10 valori decifrati"**. Il pulsante verde ora si chiama **"Scarica file con dati in chiaro"**.

> Se sbagli la password lo strumento non "indovina": ti dà errore e il restauro non parte. Questo è un buon segno: significa che il sistema è sicuro.

---

## Quale metodo scegliere? Sintesi in parole chiare

| Situazione | Metodo consigliato |
|---|---|
| Il dato **non serve più** e non deve essere recuperabile | **Oscuramento Totale** |
| Vuoi **nascondere quasi tutto** ma capire di chi si tratta (es. iniziare per M) | **Oscuramento Parziale** |
| Vuoi tenere i **legami** tra i dati (stesso comune = stesso codice) senza vedere il valore | **Pseudonimo** |
| Vuoi fare **statistiche** (conteggi, medie, fasce) | **Generalizzazione numerica** |
| Il dato deve **tornare leggibile** e hai una password da custodire | **Cifratura reversibile** |

---

## 8 consigli da non dimenticare

1. **Tieni sempre il file originale** in una cartella chiusa: senza non puoi più tornare indietro.
2. **Controlla sempre l'anteprima** prima di scaricare.
3. **Non basta cancellare il nome**: la combinazione data di nascita + città + professione può bastare per riconoscere qualcuno.
4. **Le colonne non spuntate restano di testo pieno**: se non ti servono, spuntale e oscurale.
5. **La password della cifratura** va annotata e custodita come una password vera: persa, i dati cifrati sono irrecuperabili.
6. **Anonimizzato ≠ conforme al GDPR.** Lo strumento aiuta, ma la valutazione del rischio resta tua (lo dice chiaramente nella pagina, sezione "Differenze tra le trasformazioni").
7. **Il file di output perde grafici, pivot e colori**: per quei casi, rifai la formattazione dopo oppure usa un file di lavoro "pulito".
8. **File .xls vecchi:** vengono letti, ma il risultato viene salvato in formato **.xlsx**.

---

## Risoluzione dei piccoli problemi

| Problema | Cosa fare |
|---|---|
| Non parte il download | Controlla che il browser non stia bloccando i popup/Download, e guarda la barra blu in alto con la scritta *"File salvato nella cartella di download del browser"* |
| La finestra di conferma non compare | Forse non hai spuntato nessuna colonna: controlla il riepilogo |
| Il file è troppo grande e va piano | Lo strumento lavora nel browser: attendi, non ricaricare la pagina |
| Devo partire da capo | Clicca **"Azzera file e sessione"** e ricarica il file |

---

*Guida realizzata il 15 dicembre 2026 usando la versione online del Data Anonymization Toolkit. Tutti i dati usati sono fittizi.*