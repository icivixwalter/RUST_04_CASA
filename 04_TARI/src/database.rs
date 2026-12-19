//! Il database SQLite del macro `04_CASA`, in cui il micro TARI tiene la sua tabella: dove sta, come si apre, come si crea la tabella.
//!
//! Regola `97_REGOLE\REGOLE.md`, capitolo 6 SQLITE: un file per macro (dal 2026-12-19), `50_SQLI\DATI\04_CASA.sqlite`;
//! TARI ci scrive solo la sua tabella. La cartella `DATI` sta nella repository privata `RUST_50_SQLI` (dati personali).
//! Il file si trova risalendo dalla cartella del programma fino a quella che contiene `50_SQLI` (la radice
//! del progetto): così funziona sia con l'eseguibile in `98_TARGET\debug` sia con quello di release.
//!
//! [`apri`] apre il file (lo crea se manca) e allinea la tabella alla struct [`crate::RataTari`]:
//! crea la tabella o aggiunge le colonne nuove, senza cancellare i dati. [`collega`] passa poi la connessione
//! a `egui_custom`, che la usa per leggere e scrivere le righe.

use crate::rata::tari_rate;
use base_err::{Errore, Risultato};
use egui_custom::prelude::set_database_connections;
use sea_orm::{ConnectOptions, Database, DatabaseConnection};
use std::path::{Path, PathBuf};

/// Cartella del livello 50 che raccoglie i database dei micro.
const CARTELLA_SQLI: &str = "50_SQLI";
/// Sottocartella con i file dei dati, nella repository privata `RUST_50_SQLI`.
const CARTELLA_DATI: &str = "DATI";
/// Nome del file del macro `04_CASA`: identità livello + codice del macro (un database per macro, regola 6.1).
pub const FILE_DATABASE: &str = "04_CASA.sqlite";

/// Radice del progetto: la prima cartella, risalendo da `partenza`, che contiene `50_SQLI`.
///
/// Restituisce `None` se nessuna cartella sopra `partenza` (compresa) la contiene.
#[must_use]
pub fn trova_radice(partenza: &Path) -> Option<PathBuf> {
    partenza
        .ancestors()
        .find(|cartella| cartella.join(CARTELLA_SQLI).is_dir())
        .map(Path::to_path_buf)
}

/// Percorso del file `50_SQLI\DATI\04_CASA.sqlite` a partire da una cartella dentro il progetto.
///
/// Crea la cartella `DATI` se manca. Errore se la radice del progetto non si trova o se la cartella non si
/// può creare.
pub fn percorso_database(partenza: &Path) -> Risultato<PathBuf> {
    let radice = trova_radice(partenza).ok_or_else(|| {
        Errore::nuovo(
            "casa_tari::database::percorso_database #01#",
            format!(
                "cartella {CARTELLA_SQLI} non trovata sopra {}",
                partenza.display()
            ),
        )
    })?;
    let dati = radice.join(CARTELLA_SQLI).join(CARTELLA_DATI);
    std::fs::create_dir_all(&dati).map_err(|e| {
        Errore::nuovo(
            "casa_tari::database::percorso_database #02#",
            format!("cartella {} non creata: {e}", dati.display()),
        )
    })?;
    Ok(dati.join(FILE_DATABASE))
}

/// Indirizzo SQLite del file per SeaORM: barre in avanti e `mode=rwc` (il file si crea se manca).
#[must_use]
pub fn url_sqlite(file: &Path) -> String {
    format!(
        "sqlite://{}?mode=rwc",
        file.to_string_lossy().replace('\\', "/")
    )
}

/// Apre il database `file` (lo crea se manca) e allinea la tabella delle rate.
///
/// L'allineamento (`sync` di SeaORM) crea la tabella o aggiunge le colonne nuove; non toglie colonne e non
/// cancella righe. Errore se il file non si apre o la tabella non si può creare.
pub async fn apri(file: &Path) -> Risultato<DatabaseConnection> {
    let mut opzioni = ConnectOptions::new(url_sqlite(file));
    // le query non vanno nel log: sarebbero una riga per ogni lettura della tabella
    opzioni.sqlx_logging(false);
    let db = Database::connect(opzioni).await.map_err(|e| {
        Errore::nuovo(
            "casa_tari::database::apri #01#",
            format!("database {} non aperto: {e}", file.display()),
        )
    })?;
    db.get_schema_builder()
        .register(tari_rate::Entity)
        .sync(&db)
        .await
        .map_err(|e| {
            Errore::nuovo(
                "casa_tari::database::apri #02#",
                format!("tabella delle rate non creata in {}: {e}", file.display()),
            )
        })?;
    Ok(db)
}

/// Passa la connessione a `egui_custom`: da qui in poi tabella e form leggono e scrivono in questo database.
///
/// Nessun database remoto: il micro lavora solo in locale.
pub fn collega(db: DatabaseConnection) {
    set_database_connections(db, None);
}
