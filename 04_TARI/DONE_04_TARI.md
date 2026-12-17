# DONE - TARI

- 2026-12-17 - **F7 micro pilota** (scelte dell'utente: rate come tabella, SQLite di `egui_custom`, dipendenza diretta, libreria + eseguibile): tabella `RataTari` (`04_TARI_TB01_RATE`, anno + rata unici, data di pagamento obbligatoria se pagata, cestino), database `50_SQLI\DATI\04_TARI.sqlite` trovato risalendo alla radice, finestra `FinestraTari` con `CustomTable`, testi in italiano, eseguibile `tari`, `README_TARI.MD`. Collaudo: `fmt`, `clippy -D warnings` e `test` del workspace verdi (2 test del micro); eseguibile avviato: finestra aperta, database creato, riga nel log. Prova a video con dati veri da fare (`TODO_04_TARI.md`).
- 2026-12-12 - creato dal modello `02_BASE\TEMPLATE_MICRO` (`BAT\NUOVO_MICRO.ps1`) - crate `casa_tari`
