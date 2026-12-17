# TARI - Gestione spese TARI

**Scopo:** tenere le rate annuali della TARI (tassa rifiuti) di casa: scadenze, importi, pagamenti. È il **micro pilota** della fase F7: il primo micro fatto dall'inizio alla fine (dati, finestra, test), da usare come modello per gli altri.

## Com'è fatto
| Parte | Dove | Cosa |
|---|---|---|
| tabella delle rate | `src\rata.rs` | `RataTari`: anno, rata, scadenza, importo (euro, in centesimi), data pagamento, pagata, note. Anno + rata unici; se pagata, la data di pagamento è obbligatoria |
| database | `src\database.rs` | SQLite `50_SQLI\DATI\04_TARI.sqlite`, tabella `04_TARI_TB01_RATE`, creata e allineata all'avvio (`97_REGOLE\SQLITE.md`) |
| finestra | `src\finestra.rs` | `FinestraTari`: tabella di `egui_custom` con inserimento, modifica, cestino, filtri, esportazione; pronta per il master (F8) |
| lingua | `src\lingua.rs` | testi della libreria in italiano |
| eseguibile | `src\main.rs` | `tari.exe`: apre la finestra da sola; log in `Logs` accanto all'eseguibile |
| collaudo | `tests\rate_test.rs` | percorso, tabella e colonne, scritture, chiave unica, riapertura, errore senza radice (in una cartella temporanea, mai sui dati veri) |

## Come si avvia
`cargo run -p casa_tari --bin tari` dalla radice (oppure `98_TARGET\debug\tari.exe` dopo la compilazione). Il database si trova risalendo dalla cartella dell'eseguibile fino alla radice del progetto.

## Librerie
`egui_custom` (sola lettura, `96_LIB\EGUI_CUSTOM.md`) con la feature `sea_orm`; `sea-orm` 2 con SQLite; `tokio`.
