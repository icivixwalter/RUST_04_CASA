//! Gestione spese TARI (`TARI`, livello `04`): micro pilota della fase F7.
//!
//! Una sola tabella, le **rate** della TARI ([`RataTari`]): anno, numero della rata, scadenza, importo,
//! data di pagamento, pagata sì/no, note. La finestra ([`finestra::FinestraTari`]) mostra la tabella con
//! inserimento, modifica, cestino, filtri ed esportazione, presi dalla libreria `egui_custom`
//! (scheda `96_LIB\EGUI_CUSTOM.md`).
//!
//! I dati stanno in SQLite, un file per micro: `50_SQLI\DATI\04_TARI.sqlite` ([`database`],
//! regola `97_REGOLE\SQLITE.md`). La finestra sta nella libreria perché il master (`99_MASTER`, fase F8) la
//! possa aprire; l'eseguibile `tari` (`src\main.rs`) serve a provarla da sola.

pub mod database;
pub mod finestra;
pub mod lingua;
// privato: la derive FieldValues genera accanto alla struct il modulo SeaORM `tari_rate`, senza commenti `///`;
// fuori dal crate si espone solo la riga, così il controllo dei commenti resta acceso su tutto il resto
mod rata;

pub use rata::{RataTari, anno_corrente};
