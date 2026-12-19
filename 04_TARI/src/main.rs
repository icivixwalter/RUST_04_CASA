//! Eseguibile `tari`: apre da sola la finestra del micro TARI, per provarla senza il programma generale.
//!
//! Passi: lingua italiana, database `50_SQLI\DATI\04_CASA.sqlite` (cercato risalendo dalla cartella
//! dell'eseguibile), collegamento a `egui_custom`, finestra. Un errore prima della finestra va nel log
//! `Logs` accanto all'eseguibile (`base_log`) e a video, e il programma esce con codice 1.
#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use base_err::{Errore, Risultato};
use base_log::Log;
use casa_tari::{database, finestra, lingua};
use egui_custom::util::egui_starter::EguiStarter;
use std::path::PathBuf;
use std::process::ExitCode;

/// Cartella dell'eseguibile: da lì si cercano il database e si scrive il log.
fn cartella_programma() -> Risultato<PathBuf> {
    let exe = std::env::current_exe().map_err(|e| {
        Errore::nuovo(
            "tari::cartella_programma #01#",
            format!("percorso dell'eseguibile non letto: {e}"),
        )
    })?;
    exe.parent().map(PathBuf::from).ok_or_else(|| {
        Errore::nuovo(
            "tari::cartella_programma #02#",
            "l'eseguibile non ha una cartella",
        )
    })
}

/// Prepara il database e apre la finestra; restituisce l'errore che ha impedito l'avvio.
async fn avvia(log: &Log, cartella: &std::path::Path) -> Risultato<()> {
    lingua::imposta_italiano();
    let file = database::percorso_database(cartella)?;
    let db = database::apri(&file).await?;
    database::collega(db);
    // il log è solo una traccia: se non si scrive, il programma prosegue
    let _ = log.info("tari::avvia #01#", &format!("database {}", file.display()));
    EguiStarter::new(finestra::TITOLO, finestra::FinestraTari::default())
        .size([1000.0, 600.0])
        .min_size([700.0, 400.0])
        .resizable()
        .centered()
        .start()
        .map_err(|e| Errore::nuovo("tari::avvia #02#", format!("finestra non aperta: {e}")))
}

/// Avvio: trova la cartella, prepara il log, apre il database e la finestra; codice 1 se qualcosa fallisce.
///
/// Il runtime `tokio` serve a SeaORM e ai lavori in sottofondo della tabella di `egui_custom`.
#[tokio::main]
async fn main() -> ExitCode {
    let cartella = match cartella_programma() {
        Ok(c) => c,
        Err(e) => {
            eprintln!("{e}");
            return ExitCode::FAILURE;
        }
    };
    let log = Log::nuovo(cartella.join("Logs")).con_avvisi_a_video(true);
    match avvia(&log, &cartella).await {
        Ok(()) => ExitCode::SUCCESS,
        Err(e) => {
            // con avvisi a video l'errore compare anche nella console; se il log non si scrive, almeno quello
            if log.errore(&e).is_err() {
                eprintln!("{e}");
            }
            ExitCode::FAILURE
        }
    }
}
