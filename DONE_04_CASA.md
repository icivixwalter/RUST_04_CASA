# DONE - CASA

- 2026-12-25 - **Finestra unica con menu dei servizi** (richiesta dell'utente, regola 5.2.13). Servizi: scadenze e movimenti, IMU e TARI, bolli e assicurazioni, totali, beni e categorie. Sotto si vedono solo le pagine del servizio scelto; *Stampa* ha solo le stampe del servizio, *Excel* esporta la pagina aperta (prima solo i movimenti), *Anno* si spegne dove non serve. Collaudo su copia: 62 prove OK; il pulsante *Excel* non è nel collaudo. Dati non cambiati; gestore di prima in `MDB\..._BAK_20261225_*.mdb`, sorgenti di prima in `SALVATAGGI\04_CASA_ACCESS_SRC_Backup`. `02_CREA_GE.ps1` e `03_COLLAUDO.ps1` accettano `-Mdb <cartella>` per provare su una copia.
- 2026-12-24 - Proprietario e gestore convertiti in `.mdb` (regola 5.2.3), sorgenti compresi; dati identici, collaudo 56 prove OK. Dettaglio in `DONE.md` della radice, ACCESS E SQLITE.
- 2026-12-23 - Nuovo micro `04_BANC` (conti bancari in Access: Poste, Fineco, Intesa): `04_BANC\DONE_04_BANC.md`.
- 2026-12-23 - **Gestore delle spese di casa in Access rifatto** (richiesta dell'utente): `04_CASA\MDB\04_CASA_DATI.accdb` (proprietario, 8 tabelle divise per micro) e `04_CASA_GE.accdb` (gestore). Struttura e uso: `04_CASA\README_CASA.MD`.
  - Storico: 7716 movimenti dal 2002 al 15/07/2023 da `GE_CASA_TB90_SALVATAGGI_ARCHIVI.mdb` (il `GE_CASA_SORG.MDB` indicato si ferma al 15/07/2017); 505 gruppi anno+codice identici all'origine. Le 40 righe presenti solo nel `SORG` sono entrate non attive e da verificare.
  - Scelte: 49 movimenti attivi da verificare: 3 con anno 0, messi nel 2017 (anno della data), 25 con anno diverso dalla data e 21 con descrizione di bollo o assicurazione ma codice diverso). Non importati i campi `CASSA`, `BANCA_b`, `BLOCC_b`, `PathFileAtto_s`.
  - Le 8 query di totali e le 8 visualizzazioni gemelle, con le 8 sottomaschere, sono sostituite da una query (Confronto anni); 53 oggetti invece di circa 150.
  - Collaudo: 56 prove OK su una copia; scanner: 61 oggetti conformi su 61. Catalogo: `DatabaseAccess` di `CASA`, tolto quello di `SPES` (file non più presente).
- 2026-12-12 - creato dal modello `02_BASE\TEMPLATE_MICRO` (`BAT\NUOVO_MICRO.ps1`) - crate `casa`
