# TODO - CASA

Aggiornato: 2026-12-31

## ATTIVE
- **Prova a video di `MDB\04_CASA_GE.mdb`** (dal 2026-12-25 con il menu dei servizi): inserire un movimento del 2026, una rata per IMU, TARI, bolli e assicurazioni, Registra pagamento, Prepara anno, ricerca, stampe, Excel. **In corso dal 2026-12-31:** si prova sulla copia `MDB\PROVA_VIDEO_2026_12_31\04_CASA_GE.mdb` (dati veri non toccati); collaudo automatico rifatto, 62 prove OK.
- **Recuperare i movimenti dal 16/07/2023 in poi**: erano in `GE_CASA_SPESE_TUTTE.zip` (7740 movimenti fino all'11/01/2026, `DONE.md` della radice, 2026-12-15), che non si trova più in `C:\CASA` (cercato di nuovo il 2026-12-31, anche dentro `GESTIONE_SPESE`: non c'è). Se si ritrova: `01_CREA_DATI.ps1 -Storico <mdb> -Ricrea`, poi `04_REGISTRA_IMU.ps1`: `-Ricrea` toglie ciò che è stato scritto dopo, e le rate IMU 2026 ci sono già.

## TODO (in ordine)
1. Pagina "Da verificare": 89 movimenti, di cui 40 non attivi (solo nel `SORG`, quasi tutti doppioni).
2. Salvataggio di `04_CASA\MDB` (navigatore `S`): non è compreso nei salvataggi dei crate.
3. Dopo il collaudo dell'utente: `SQLITE_COPIA.csv` dei micro e copia in `50_SQLI\DATI\04_CASA.sqlite` (regola 6.7). La tabella `04_TARI_TB01_RATE` di Rust non ha l'immobile (`ID_BENE`): va aggiunto, oggi accetta una sola rata per anno e numero.
4. Help dinamico `?` del gestore (regola 5.2.14): non c'è ancora; deve comprendere *Apri documenti*.
5. *Prepara anno* non copia le note: con più rate per lo stesso immobile l'anno nuovo non dice di chi sono.
6. Voci del navigatore per aprire e rigenerare il gestore.