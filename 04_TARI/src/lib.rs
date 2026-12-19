//! Gestione spese TARI (`TARI`, livello `04`): micro pilota della fase F7.
//!
//! Una sola tabella, le **rate** della TARI ([`RataTari`]): anno, numero della rata, scadenza, importo,
//! data di pagamento, pagata sì/no, note. La finestra ([`finestra::FinestraTari`]) mostra la tabella con
//! inserimento, modifica, cestino, filtri ed esportazione, presi dalla libreria `egui_custom`
//! (scheda `96_LIB\EGUI_CUSTOM.md`).
//!
//! I dati stanno in SQLite, un file per macro: `50_SQLI\DATI\04_CASA.sqlite` ([`database`],
//! regola `97_REGOLE\REGOLE.md`, capitolo 6 SQLITE). La finestra sta nella libreria perché il programma generale (`99_PROG`, fase F8) la
//! possa aprire; l'eseguibile `tari` (`src\main.rs`) serve a provarla da sola. Le stesse rate, nella griglia comune
//! con il navigatore dei record (`lib_egui::griglia`), sono in [`griglia::GrigliaRate`]: le mostra il programma generale.

pub mod database;
pub mod finestra;
pub mod griglia;
pub mod lingua;
// privato: la derive FieldValues genera accanto alla struct il modulo SeaORM `tari_rate`, senza commenti `///`;
// fuori dal crate si espone solo la riga, così il controllo dei commenti resta acceso su tutto il resto
mod rata;

pub use rata::{RataTari, anno_corrente};
