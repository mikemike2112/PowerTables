# Funzionalità

Metodo dell'inventario: script `tools/inventory-ribbon.ps1` apre Excel (istanza privata, finestra visibile) su una cartella di lavoro vuota creata dallo script,
legge il ribbon con UI Automation (`System.Windows.Automation`: schede, comandi) e scrive un JSON in `tests/work/` (non committato). Schede rilevate:
Home (55 comandi), Inserisci (33), Disegno, Layout di pagina (27), Formule (27), Dati (29), Revisione (19), Visualizza (33), Automatizza, Guida.
Le voci sono raggruppate per scheda del ribbon con priorità. **Si spunta solo ciò che è implementato e coperto da un test automatico** (`dotnet test`).
Non è stato possibile pilotare la UI con mouse/tastiera in modo automatico (niente computer use): la UI è stata avviata e osservata con screenshot (`docs/`), i comportamenti sono provati sul Core e sull'xlsx riaperto in Excel.

## Home
- [x] P0 Copia/Taglia/Incolla con adattamento dei riferimenti relativi (`OpsTests`)
- [x] P0 Annulla/Ripeti (anche unioni, larghezze, riquadri: `FeatureRoundTripTests`)
- [x] P0 Grassetto, corsivo, sottolineato, barrato, tipo e dimensione carattere, colore carattere e riempimento (verificato in Excel)
- [x] P0 Bordi (sottile/medio, lati), allineamento orizzontale/verticale, testo a capo, rientro (verificato in Excel)
- [x] P0 Unisci/dividi celle (verificato in Excel)
- [x] P0 Formati numerici (generale, numero, migliaia, percentuale, scientifico, data, ora, testo, codici personalizzati), +/− decimali
- [x] P0 Larghezza colonne e altezza righe (menu e trascinamento sulle intestazioni; adatta colonna con doppio clic)
- [x] P0 Riempimento automatico (maniglia, Ctrl+D/Ctrl+R): serie numeriche, testo+numero, formule adattate, date
- [x] P0 Ordinamento (A→Z, Z→A, più chiavi nel Core, formule adattate)
- [x] P0 Filtro automatico con elenco valori (salvato come `autoFilter` + righe nascoste)
- [x] P0 Somma automatica
- [x] P1 Copia formato (pulsante, poi clic/selezione di destinazione), Formattazione condizionale (maggiore/minore/tra/uguale/testo contiene, cancella regole), Formatta come tabella e Tabella (`TablesTests`), Stili cella (preimpostazioni), Formato celle (Ctrl+1) (`DataToolsTests`, `SheetFeaturesTests`)
- [x] P1 Incolla ▾ (Incolla, valori, formati), Trova e seleziona ▾ (Trova, Sostituisci, Vai a), Somma automatica (selezione, colonna sopra, riga a sinistra), Riempi giù/Ctrl+D e Ctrl+R con una sola cella, menu contestuale della griglia e delle schede foglio
- [x] P1 Inserisci/elimina righe e colonne (Home > Celle; aggiorna formule di tutti i fogli, unioni, larghezze, filtro; riferimenti eliminati → `#REF!`; annullabile; `LinesFindTests`)
- [x] P1 Trova e sostituisci (Ctrl+F, Ctrl+H, Home > Trova e seleziona; maiuscole, cella intera, formule incluse, sostituisci tutto in un solo Annulla; `LinesFindTests`)
- [x] P1 Inserisci/Elimina celle singole (sposta in basso/in alto/a destra/a sinistra, Home > Inserisci/Elimina; annullabile): seguono formule di tutti i fogli, nomi, aree di stampa, grafici, commenti, unioni; rifiutato su tabelle, filtri, unioni attraversate dal bordo, formule matriciali; formattazioni condizionali, convalide e collegamenti seguono (regole x14 no); gli intervalli che attraversano il bordo non si estendono (`BugfixTests`)
- [x] P1 Incolla speciale (Incolla > Incolla speciale...: tutto/formule/valori/formati, somma/sottrai/moltiplica/dividi, trasponi; dagli appunti interni; Trasponi mantiene le formule spostandone i riferimenti relativi come una copia; Operazione su una formula di destinazione la compone `=(formula)+valore`; le matriciali diventano valori) (`BugfixTests`)
- [ ] P2 Orientamento testo, riduci per adattare

## Formule
- [x] P0 Parser e valutatore con riferimenti relativi/assoluti/misti, intervalli, intere colonne/righe, altri fogli, nomi definiti, costanti matrice
- [x] P0 Grafo delle dipendenze, ricalcolo incrementale, rilevamento dei cicli, volatili (`TODAY`, `NOW`, `RAND`, `OFFSET`, `INDIRECT`)
- [x] P0 Errori Excel (`#DIV/0!`, `#N/A`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#NULL!`)
- [x] P0 173 funzioni (matematica, statistica, logica, testo, ricerca, data/ora, finanza di base), 149 confrontate con Excel vero (`COMPAT.md`)
- [x] P0 Formule salvate in forma invariante con prefissi `_xlfn.` corretti; formule matriciali/dinamiche e funzioni sconosciute conservate con valore in cache
- [x] P0 Elenco funzioni scrivendo `=` (filtro mentre si digita, Tab completa), selezione dinamica dei riferimenti (clic, trascinamento, frecce, Maiusc+frecce; mai assoluti da soli; il clic in un punto non valido non conferma)
- [x] P0 Scheda Formule: Inserisci funzione (ricerca per nome inglese/italiano) e categorie Finanziarie, Logiche, Testo, Data e ora, Ricerca e riferimento, Matematiche, Statistiche
- [x] P0 Nomi di funzione italiani e separatore `;` con virgola decimale digitati a mano (`=SOMMA(A1;A2;0,5)`): nel file restano nomi inglesi e virgola
- [ ] P1 Riferimenti 3D, intersezione, calcolo iterativo, funzioni mancanti (statistiche avanzate, `IRR`, `RATE`, `FILTER`/`SORT`/`UNIQUE` come array dinamici, `LET`/`LAMBDA`)
- [x] P1 Definisci nome e Gestione nomi (`NamesTests`)
- [ ] P1 Controllo errori, Valuta formula, precedenti/dipendenti

## Dati
- [x] P0 Import ed export CSV (RFC 4180, separatore rilevato, UTF-8, niente formule da dati importati)
- [x] P0 Ordina e filtra
- [x] P1 Convalida dati (intero, decimale, lunghezza, elenco), Rimuovi duplicati, Testo in colonne, Cancella filtro (solo criteri) (`SheetFeaturesTests`, `DataToolsTests`, `SheetOpsTests`)
- [ ] P1 Subtotali/struttura, Avanzate (filtro)

## Visualizza
- [x] P0 Blocca riquadri (riga, colonna, fino alla selezione, sblocca; verificato in Excel)
- [x] P0 Più fogli (nuovo foglio, rinomina con aggiornamento delle formule), griglia on/off, tema scuro/chiaro
- [x] P1 Nuovo/elimina/sposta/rinomina foglio annullabili (`SheetOpsTests`), Normale (unica vista)
- [x] P1 Intestazioni on/off (nasconde le etichette, il margine resta; salvato nel file), Nuova finestra (altro processo; sullo stesso file solo se salvato) (`ViewUiTests`)
- [x] P1 Nascondi/Scopri righe e colonne (Home > Formato, annullabile, salvato; le righe nascoste da un filtro non si scoprono a mano) (`BugfixTests`)
- [x] P1 Nascondi/Scopri foglio (menu del tasto destro sulla scheda; annullabile; salvato come `state="hidden"`, `veryHidden` conservato; l'ultimo foglio visibile non si nasconde) (`BugfixTests`)
- [ ] P1 Divisione finestra
- [x] P1 Margini, orientamento, dimensioni carta, area di stampa, griglia in stampa, Esporta PDF e Stampa (via PDF) (`PdfExportTests`)
- [x] P1 Layout di pagina e Anteprima interruzioni di pagina (linee tratteggiate fra le pagine, numero di pagina, area fuori stampa in grigio; non si trascinano le interruzioni) (`ViewCoreTests`, `ViewUiTests`)
- [x] P1 Scala di stampa, Adatta a pagine (larghezza / tutto / scala %), intestazione e piè di pagina a tre sezioni con &P &N &D &T &F &A (Layout di pagina; salvati in `pageSetup`/`sheetPr`/`headerFooter`; applicati al PDF) (`PdfExportTests`)
- [x] P1 Interruzioni di pagina manuali (Layout di pagina > Interruzioni: sopra la riga / a sinistra della colonna attiva, rimuovi, rimuovi tutte; `rowBreaks`/`colBreaks` salvati, rispettati nel PDF, seguono inserimenti/eliminazioni di righe e colonne, annullabili; ignorate con Adatta a pagine come in Excel) (`PdfExportTests`; test UI `FixesUiTests.PageBreaks_InsertAndRemove_FromLayoutTab`)
- [x] P2 Intestazioni e piè di pagina diversi per prima pagina e pagine pari/dispari (finestra con varianti; `differentFirst`/`differentOddEven` salvati; scelti per pagina nel PDF) (`PdfExportTests`; test UI `FixesUiTests.HeaderFooterDialog_FirstPageDifferent_Applies`)

## Griglia e prestazioni
- [x] P0 Griglia virtualizzata con `FrameworkElement` + `DrawingContext`, store di celle sparso, test a 1.000.000 di righe popolate (`COMPAT.md`)
- [x] P0 Tipi di cella: numero, testo, data (formati), booleano, errore
- [x] P0 Selezione, tastiera (frecce, Ctrl+frecce, Maiusc, Pag, Home/Fine, Tab/Invio, F2, Canc, digitazione), mouse (selezione, trascinamento, intestazioni, ridimensionamento), formula bar, casella nome

## Inserisci / Layout / Revisione / Disegno
- [x] P1 Collegamento (esterno http/https/ftp/mailto o interno; Ctrl+clic)
- [x] P1 Immagini (PNG/JPEG/GIF), Forme (5), Casella di testo, Istogramma e Linee (anche da Grafici consigliati), Commento (nota con triangolo rosso e suggerimento), Tabella pivot minima: disegnati nella griglia, scritti nel file, riletti, annullabili (`ObjectsTests`, `PivotTests`, `ObjectsUiTests`)
- [x] P1 Avanzate (filtro avanzato con criteri E/O, sul posto o con copia, univoci), Ricerca obiettivo, Foglio previsione lineare con grafico (`AdvFilterTests`, `AnalysisTests`)
- [x] P1 Temi: scelta Interfaccia scura/chiara (tema dell'applicazione, non il tema di colori del file)
- [ ] P1 Altri grafici (barre, torta, dispersione), spostare/ridimensionare oggetti col mouse, oggetti del file non creati qui (restano intatti, non disegnati), pivot con colonne/filtri/più campi, stili di tema del file, Nuovo script/Visualizza script (tolti dall'interfaccia: eseguirebbero contenuto attivo)
- [ ] P2 Pivot, Power Query, macro (nessuna esecuzione di contenuto attivo), revisione, input penna

## Stato round-trip (aggiornamento)
- [x] Testo ricco delle celle conservato al salvataggio anche nelle righe riscritte (test su Excel vero).
- I test UI con input reale (UiTests) sono ora con finestra Topmost e ripetizioni su condizione: 3 esecuzioni consecutive isolate 3/3; nella suite completa ne è fallito uno su una singola esecuzione (vedi report).

## Aggiornamento giro "todo"
- [x] Schede Disegno e Revisione e comando Dati > Da Web tolti dall'interfaccia (il contenuto già presente nei file resta conservato al salvataggio).
- [x] Pulsante ingrandisci: un quadrato a finestra, due quadrati a schermo intero, aggiornato a ogni cambio di stato (test UI Automation). Tooltip "Ingrandisci" / "Ripristina giù".
- [x] Ridimensionamento: barra del titolo (ricerca e titolo si stringono), schede in più nel menu «⋯», gruppi del ribbon compattati a sole icone e poi nel menu «»»; larghezza minima 640 (screenshot a massimizzata, 1100, 800 e minima).
- [x] Powers > Scudo privacy: analizza il file salvato (autore, ultimo autore, società, responsabile, proprietà personalizzate, autori di commenti/persone/revisioni, percorsi con nome utente, miniatura), crea una copia `nome (pulito).xlsx` (anonimizza o rimuove commenti), ricontrolla la copia ed elenca le riserve. Non tocca mai il file aperto.

## Aggiornamento giro "controllo comandi e bug"
- [x] Nessun comando grigio/inerte rimasto in ribbon, menu, menu contestuali, backstage (verificato nel codice: ogni voce ha un'azione).
- [x] Corretti: AltGr (@ [ ] { } # su tastiera italiana) ignorato in digitazione; "Diminuisci decimali" da Generale aggiungeva un decimale; Blocca riga superiore / prima colonna conservavano l'altro blocco; caselle Griglia/Intestazioni/Griglia in stampa non seguivano il foglio attivo; CSV con apostrofo iniziale perdeva il carattere; salvataggio con `<sheetViews/>` vuoto andava in errore; errori di salvataggio imprevisti ora mostrano il messaggio invece di chiudere l'app (`BugfixTests`).
- [x] Secondo giro: Sostituisci non trasforma più numeri in testo (se il risultato non è un valore valido la cella resta); CSV: BOM rispettato, senza BOM UTF-8 stretto poi Windows-1252; Ordina usa la selezione se è un blocco; Backspace svuota la cella attiva ed entra in modifica (Canc svuota la selezione); Taglia/Incolla nello stesso foglio: le formule spostate non cambiano riferimenti e quelle che puntano alle celle spostate le seguono (da un foglio all'altro no); convalide di tipo `custom` o con origine elenco vuota/non calcolabile non rifiutano mai l'input; riga con `r=` illeggibile non blocca il salvataggio.
- [x] Terzo giro: Taglia/Incolla tra fogli diversi: le formule che puntano al blocco tagliato lo seguono con prefisso foglio, le formule spostate mantengono i riferimenti (prefisso del foglio d'origine dove serve). Eliminando la riga di intestazione (o tutte le righe di dati) di una tabella, la tabella viene tolta e i dati restano come intervallo (annullabile).
- [x] Quarto giro: Taglia/Incolla aggiorna anche nomi definiti, aree di stampa, formattazione condizionale, convalide, collegamenti e grafici che puntano interamente al blocco (le regole spostate non riscrivono le proprie formule; le regole solo in parte nel blocco non si dividono). Inserisci/Elimina righe e colonne: aggiornano anche convalide/formattazioni di altri fogli che puntano al foglio modificato (es. elenco da altro foglio), riferimenti delle serie dei grafici (#RIF! se l'intervallo è eliminato, il file resta valido) e ancoraggio degli oggetti. Nomi foglio tipo `R1C1`, `R`, `TRUE` ora quotati nelle formule come in Excel.
- [x] Quarto giro (2): i commenti seguono inserimenti/eliminazioni di righe e colonne; PDF con area di stampa enorme (oltre 2000 pagine) rifiutato con messaggio invece di bloccarsi; numeri non finiti (NaN/Infinity) scritti come #NUM! nel file; bordi su selezioni enormi limitati all'area usata.
- [x] Quinto giro: operatore di intersezione (spazio) tra riferimenti/nomi (`SUM(A1:A9 B2:C2)`, #NULL! se vuota, #VALUE! tra fogli diversi); Da testo/CSV importa in un foglio nuovo (nome del file) invece di sovrascrivere il corrente.
- [x] Quinto giro (2): Rinomina foglio aggiorna anche convalide/formattazioni condizionali e collegamenti interni che nominano il foglio. Nuove funzioni (verificate su valori noti di Excel, non confrontate con Excel vero): SUMSQ, COMBIN, PERMUT, SQRTPI, QUARTILE(.INC), SLOPE, INTERCEPT, RSQ, FORECAST(.LINEAR), COVAR/COVARIANCE.P/.S, GEOMEAN, HARMEAN, AVEDEV, DEVSQ, SLN, EFFECT, NOMINAL, DAYS360, IRR, RATE (con nomi italiani).
- [x] Quinto giro (3): file con date 1904 (nati su Mac) mostravano e producevano date sfasate di 4 anni: ora visualizzazione, date digitate e funzioni data seguono il sistema del file. Rinomina foglio riscrive anche le formule matriciali/dinamiche.
- [x] Quinto giro (4): riferimenti strutturati di tabella (`Vendite[Q1]`, `[@Q1]`, `Vendite[[#This Row],[Q1]]`, `[#All]`, `[#Headers]`, `[#Data]`, `[#Totals]`, `[[A]:[B]]`) calcolati e seguiti nelle dipendenze, anche digitati con i nomi italiani (`#Questa riga`, `;`); prima restavano al valore in cache e copia/incolla non spostava i riferimenti A1 nella stessa formula.
- [x] Quinto giro (5): la cella attiva resta l'ancora quando si seleziona trascinando o con Maiusc (prima diventava l'angolo mobile: Backspace/digitazione/Ordina agivano sulla cella sbagliata); Invio/Tab dentro una selezione ora non ne alterano più l'area.
- [x] Quinto giro (6): riferimenti strutturati che seguono la rinomina di una colonna (intestazione modificata a mano) e della tabella (menu contestuale > Rinomina tabella..., nome scritto nel file), e che diventano riferimenti A1 con Converti in intervallo; unione con la virgola `(A1:A3,C1:C3)` negli argomenti di funzioni variadiche; Incolla speciale (`Incolla speciale...`).
- [x] Quinto giro (7): Inserisci/Elimina righe, colonne e celle rifiutano con messaggio (senza modificare nulla) se sposterebbero una formula matriciale/dinamica (il suo `ref=` diventerebbe incoerente); Inserisci/Elimina celle spostano anche formattazioni condizionali, convalide e collegamenti. `System.Security.Cryptography.Pkcs` transitiva aggiornata (vulnerabilità).
- [x] Quinto giro (8): salvataggio che non tocca selezione, riquadri divisi e posizione di scorrimento dei fogli se il blocco riquadri non cambia (prima la selezione tornava ad A1 e un riquadro `split` veniva tolto quando il foglio era toccato); test `CorpusEditKeepsPartsTests` su tutti i 42 file Excel del corpus (una modifica = nessun'altra parte cambia, nel foglio solo la riga nuova e la dimensione); intestazioni diverse per prima pagina e pari/dispari; confronto Incolla speciale con Excel vero (`PasteSpecialExcelTests`, OfficeCom).
- [x] Quinto giro (9): Incolla speciale come Excel (verificato con Excel vero): con Trasponi i riferimenti dentro l'area copiata, relativi e assoluti, passano alla posizione trasposta; con un'operazione e origine formula la destinazione diventa `=(<dest>)+(<formula d'origine spostata>)` (0 se vuota).
- [x] Quinto giro (10): le pivot già nel file seguono inserimenti/eliminazioni di righe e colonne e la rinomina del foglio (sorgente e posizione riscritte nel file; prima restavano ai vecchi indirizzi e dopo la rinomina Excel non riusciva ad aggiornarle) (`PivotTests`).
- [x] Quinto giro (11): le regole estese x14 (extLst: barre dati, elenchi da altri fogli) seguono Taglia/Incolla e Rinomina foglio, con Annulla (`BugfixTests.ExtendedX14RulesFollowCutPasteAndSheetRename`).
