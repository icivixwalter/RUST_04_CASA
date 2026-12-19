//! Collaudo del micro TARI: database, tabella delle rate, scritture tramite `egui_custom`.
//!
//! Lavora in una cartella temporanea che imita la radice del progetto (con `50_SQLI`): mai sui dati veri
//! (`97_REGOLE\REGOLE.md`, regola 3.7 Organizzazione del codice). Un solo test, perché la connessione di `egui_custom` è
//! globale: più test in parallelo si scambierebbero il database.
// nei test unwrap ed expect sono ammessi (97_REGOLE\REGOLE.md, regola 3.3 Lint del workspace)
#![allow(clippy::unwrap_used, clippy::expect_used)]

use casa_tari::{RataTari, database};
use chrono::NaiveDate;
use egui_custom::prelude::{Backend, CurrencyFormat, Money};
use sea_orm::{ConnectionTrait, DatabaseConnection, DbBackend, Statement};
use std::path::PathBuf;

/// Nome della tabella nel database, come lo genera `#[backend_sea_orm(.., table = ..)]`.
const TABELLA: &str = "04_TARI_TB01_RATE";

/// Cartella temporanea vuota con dentro `50_SQLI`, come la radice del progetto.
fn radice_di_prova() -> PathBuf {
    let radice = std::env::temp_dir().join(format!("casa_tari_test_{}", std::process::id()));
    // una prova interrotta prima può aver lasciato la cartella: si riparte da vuota
    let _ = std::fs::remove_dir_all(&radice);
    std::fs::create_dir_all(radice.join("50_SQLI")).unwrap();
    radice
}

/// Nomi delle colonne della tabella delle rate.
async fn colonne(db: &DatabaseConnection) -> Vec<String> {
    let righe = db
        .query_all_raw(Statement::from_string(
            DbBackend::Sqlite,
            format!("SELECT name FROM pragma_table_info('{TABELLA}')"),
        ))
        .await
        .unwrap();
    righe
        .iter()
        .map(|r| r.try_get::<String>("", "name").unwrap())
        .collect()
}

/// Righe attive (non nel cestino) come `(anno, rata, importo in centesimi)`, in ordine.
async fn righe(db: &DatabaseConnection) -> Vec<(i32, i32, i64)> {
    let righe = db
        .query_all_raw(Statement::from_string(
            DbBackend::Sqlite,
            format!(
                "SELECT anno, rata, importo FROM \"{TABELLA}\" WHERE deleted_at IS NULL ORDER BY anno, rata"
            ),
        ))
        .await
        .unwrap();
    righe
        .iter()
        .map(|r| {
            (
                r.try_get::<i32>("", "anno").unwrap(),
                r.try_get::<i32>("", "rata").unwrap(),
                r.try_get::<i64>("", "importo").unwrap(),
            )
        })
        .collect()
}

/// Una rata dell'anno 2026 con l'importo in centesimi.
fn rata(numero: i32, centesimi: i64) -> RataTari {
    RataTari {
        anno: 2026,
        rata: numero,
        scadenza: NaiveDate::from_ymd_opt(2026, 4, 16).unwrap(),
        importo: Money::new(centesimi, CurrencyFormat::default()),
        ..Default::default()
    }
}

/// Percorso, apertura, colonne, scritture, chiave unica anno + rata, riapertura, errore senza radice.
#[tokio::test(flavor = "multi_thread")]
async fn database_e_tabella_delle_rate() {
    // percorso: 50_SQLI\DATI\04_CASA.sqlite, con la cartella DATI creata, anche partendo da una sottocartella
    let radice = radice_di_prova();
    let sotto = radice.join("98_TARGET").join("debug");
    std::fs::create_dir_all(&sotto).unwrap();
    let file = database::percorso_database(&sotto).unwrap();
    assert_eq!(
        file,
        radice.join("50_SQLI").join("DATI").join("04_CASA.sqlite")
    );
    assert!(file.parent().unwrap().is_dir());

    // apertura: crea il file e la tabella con i campi, le colonne di controllo e quelle del cestino
    let db = database::apri(&file).await.unwrap();
    assert!(file.is_file());
    let nomi = colonne(&db).await;
    for attesa in [
        "id",
        "anno",
        "rata",
        "scadenza",
        "importo",
        "data_pagamento",
        "pagata",
        "note",
        "created_at",
        "deleted_at",
    ] {
        assert!(
            nomi.iter().any(|n| n == attesa),
            "manca la colonna {attesa}: {nomi:?}"
        );
    }
    assert!(
        !nomi.iter().any(|n| n == "sync_status"),
        "no_sync: {nomi:?}"
    );

    // scritture tramite egui_custom, come fa la tabella della finestra
    database::collega(db.clone());
    let rate = Backend::<RataTari>::empty_from_type(true);
    rate.insert_one(rata(1, 12_345));
    let esito = rate.wait_for_event().await.unwrap();
    assert!(esito.is_ok(), "{esito:?}");
    rate.insert_one(rata(2, 12_300));
    assert!(rate.wait_for_event().await.unwrap().is_ok());

    // la stessa rata dello stesso anno non entra due volte (chiave unica anno + rata)
    rate.insert_one(rata(1, 99));
    assert!(rate.wait_for_event().await.unwrap().is_err());
    assert_eq!(righe(&db).await, [(2026, 1, 12_345), (2026, 2, 12_300)]);

    // una seconda apertura riallinea la tabella senza perdere le righe
    let db2 = database::apri(&file).await.unwrap();
    assert_eq!(righe(&db2).await.len(), 2);

    // senza 50_SQLI sopra la cartella di partenza: errore con il punto di chiamata, nessun panic
    let fuori = std::env::temp_dir().join(format!("casa_tari_fuori_{}", std::process::id()));
    std::fs::create_dir_all(&fuori).unwrap();
    if database::trova_radice(&fuori).is_none() {
        let errore = database::percorso_database(&fuori).unwrap_err();
        assert!(errore.punto.contains("percorso_database #01#"), "{errore}");
    }
}

/// L'indirizzo per SeaORM usa le barre in avanti anche con un percorso di Windows.
#[test]
fn url_sqlite_con_barre_in_avanti() {
    let url = database::url_sqlite(std::path::Path::new(r"C:\CASA\50_SQLI\DATI\04_CASA.sqlite"));
    assert_eq!(url, "sqlite://C:/CASA/50_SQLI/DATI/04_CASA.sqlite?mode=rwc");
}
