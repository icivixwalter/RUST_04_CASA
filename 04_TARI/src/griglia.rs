//! Le rate TARI nella **griglia comune** (`lib_egui::griglia`, la stessa per tutti i progetti).
//!
//! [`GrigliaRate`] implementa `DatiGriglia` sulla tabella `04_TARI_TB01_RATE` del database del micro
//! (`50_SQLI\DATI\04_CASA.sqlite`), con la connessione SeaORM di [`crate::database::apri`]
//! (`97_REGOLE\REGOLE.md`, regola 6.6 Accesso dai micro): il programma generale la mostra nella sua scheda "Rate TARI".
//!
//! - Si vedono le rate non eliminate, in ordine di anno e rata.
//! - `+` aggiunge la rata successiva dell'anno corrente (scadenza oggi, importo 0, non pagata): i valori veri si
//!   scrivono poi nella finestra TARI (`tari`), con il form e le sue validazioni.
//! - `-` manda la rata nel cestino (`deleted_at`): non si cancella, si recupera dal cestino della finestra TARI
//!   (regola d'oro 7).
//!
//! SeaORM è asincrono e la griglia no: ogni lavoro sul database gira su un filo a parte con un suo motore
//! `tokio` (`lib_egui::sqlite::esegui`), così funziona sia nel programma generale (senza `tokio`) sia dentro un programma con `tokio`.

use crate::database;
use base_err::{Errore, Risultato};
use chrono::{Datelike, Local, NaiveDate};
use lib_egui::griglia::{Colonna, DatiGriglia};
// lavori asincroni sul database da codice non asincrono: la funzione comune, non una copia (regola d'oro 4)
use lib_egui::sqlite::esegui;
use sea_orm::{
    ConnectionTrait, DatabaseConnection, DbBackend, DbErr, QueryResult, Statement, Value,
};
use std::path::Path;
use tokio::runtime::Runtime;

/// La tabella delle rate, tra virgolette perché il nome comincia con una cifra.
const TABELLA: &str = "\"04_TARI_TB01_RATE\"";
/// Numero massimo di rate in un anno (lo stesso limite del form, `#[max(12)]` in `rata.rs`).
const MAX_RATE: i32 = 12;

/// Una rata come la mostra la griglia.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RigaRata {
    /// Chiave della riga.
    pub id: i64,
    /// Anno.
    pub anno: i32,
    /// Numero della rata nell'anno.
    pub rata: i32,
    /// Scadenza.
    pub scadenza: NaiveDate,
    /// Importo in centesimi (come lo salva `Money`).
    pub importo_centesimi: i64,
    /// Giorno del pagamento.
    pub data_pagamento: Option<NaiveDate>,
    /// Pagata.
    pub pagata: bool,
    /// Note.
    pub note: Option<String>,
}

/// Le rate TARI per la griglia comune: connessione al database e righe lette.
pub struct GrigliaRate {
    /// Motore `tokio` dei lavori sul database.
    motore: Runtime,
    /// Connessione SeaORM al file del micro.
    db: DatabaseConnection,
    /// Le rate non eliminate, in ordine di anno e rata.
    righe: Vec<RigaRata>,
}

impl GrigliaRate {
    /// Apre il database del macro (`50_SQLI\DATI\04_CASA.sqlite`, cercato risalendo da `partenza`) e legge
    /// le rate.
    pub fn apri(partenza: &Path) -> Risultato<Self> {
        Self::apri_file(&database::percorso_database(partenza)?)
    }

    /// Apre il database `file` (lo crea se manca, allinea la tabella) e legge le rate.
    pub fn apri_file(file: &Path) -> Risultato<Self> {
        let motore = tokio::runtime::Builder::new_current_thread()
            .enable_all()
            .build()
            .map_err(|e| {
                Errore::nuovo(
                    "casa_tari::griglia::apri_file #01#",
                    format!("motore tokio non avviato: {e}"),
                )
            })?;
        let db = esegui(&motore, database::apri(file))??;
        let mut griglia = Self {
            motore,
            db,
            righe: Vec::new(),
        };
        griglia.ricarica()?;
        Ok(griglia)
    }

    /// Rilegge dal database le rate non eliminate.
    pub fn ricarica(&mut self) -> Risultato<()> {
        let sql = format!(
            "SELECT id, anno, rata, scadenza, importo, data_pagamento, pagata, note FROM {TABELLA} \
             WHERE deleted_at IS NULL ORDER BY anno, rata"
        );
        let risultati = esegui(
            &self.motore,
            self.db
                .query_all_raw(Statement::from_string(DbBackend::Sqlite, sql)),
        )?
        .map_err(|e| errore_db("casa_tari::griglia::ricarica #01#", &e))?;
        self.righe = risultati
            .iter()
            .map(riga_da)
            .collect::<Result<_, _>>()
            .map_err(|e| errore_db("casa_tari::griglia::ricarica #02#", &e))?;
        Ok(())
    }

    /// Le rate lette (per i test e per chi vuole i valori, non i testi).
    pub fn righe_lette(&self) -> &[RigaRata] {
        &self.righe
    }

    /// Esegue un comando SQL con i suoi valori.
    fn comando(&self, qui: &str, sql: String, valori: Vec<Value>) -> Risultato<()> {
        esegui(
            &self.motore,
            self.db.execute_raw(Statement::from_sql_and_values(
                DbBackend::Sqlite,
                sql,
                valori,
            )),
        )?
        .map(|_| ())
        .map_err(|e| errore_db(qui, &e))
    }

    /// Numero della prossima rata dell'anno `anno`: la più alta già usata più uno, contando anche le rate nel
    /// cestino (la coppia anno + rata è unica nella tabella).
    fn prossima_rata(&self, anno: i32) -> Risultato<i32> {
        const QUI: &str = "casa_tari::griglia::prossima_rata #01#";
        let sql =
            format!("SELECT COALESCE(MAX(rata), 0) + 1 AS prossima FROM {TABELLA} WHERE anno = ?");
        let risultati = esegui(
            &self.motore,
            self.db.query_all_raw(Statement::from_sql_and_values(
                DbBackend::Sqlite,
                sql,
                [Value::from(anno)],
            )),
        )?
        .map_err(|e| errore_db(QUI, &e))?;
        let prima = risultati
            .first()
            .ok_or_else(|| Errore::nuovo(QUI, "nessuna risposta dal database"))?;
        prima
            .try_get::<i32>("", "prossima")
            .map_err(|e| errore_db(QUI, &e))
    }
}

impl DatiGriglia for GrigliaRate {
    fn colonne(&self) -> Vec<Colonna> {
        vec![
            Colonna::nuova("Anno", 60.0),
            Colonna::nuova("Rata", 50.0),
            Colonna::nuova("Scadenza", 100.0),
            Colonna::nuova("Importo", 100.0),
            Colonna::nuova("Data pagamento", 120.0),
            Colonna::nuova("Pagata", 70.0),
            Colonna::nuova("Note", 260.0),
        ]
    }

    fn righe(&self) -> usize {
        self.righe.len()
    }

    fn cella(&self, riga: usize, colonna: usize) -> String {
        let Some(r) = self.righe.get(riga) else {
            return String::new();
        };
        match colonna {
            0 => r.anno.to_string(),
            1 => r.rata.to_string(),
            2 => data_italiana(r.scadenza),
            3 => euro(r.importo_centesimi),
            4 => r.data_pagamento.map(data_italiana).unwrap_or_default(),
            5 => if r.pagata { "sì" } else { "no" }.to_owned(),
            6 => r.note.clone().unwrap_or_default(),
            _ => String::new(),
        }
    }

    fn aggiungi(&mut self) -> Risultato<usize> {
        const QUI: &str = "casa_tari::griglia::aggiungi #01#";
        let oggi = Local::now().date_naive();
        let anno = oggi.year();
        let rata = self.prossima_rata(anno)?;
        if rata > MAX_RATE {
            return Err(Errore::nuovo(
                QUI,
                format!("l'anno {anno} ha già {MAX_RATE} rate (anche nel cestino)"),
            ));
        }
        self.comando(
            QUI,
            format!(
                "INSERT INTO {TABELLA} (anno, rata, scadenza, importo, pagata) VALUES (?, ?, ?, 0, ?)"
            ),
            vec![
                Value::from(anno),
                Value::from(rata),
                Value::from(oggi),
                Value::from(false),
            ],
        )?;
        self.ricarica()?;
        // la rata nuova diventa la corrente: la sua posizione nell'elenco ordinato
        Ok(self
            .righe
            .iter()
            .position(|r| r.anno == anno && r.rata == rata)
            .unwrap_or(0))
    }

    fn elimina(&mut self, riga: usize) -> Risultato<()> {
        const QUI: &str = "casa_tari::griglia::elimina #01#";
        let id = self
            .righe
            .get(riga)
            .map(|r| r.id)
            .ok_or_else(|| Errore::nuovo(QUI, format!("record {} non esiste", riga + 1)))?;
        // nel cestino, come fa la finestra TARI: si recupera da lì (regola d'oro 7)
        let adesso = Local::now().fixed_offset();
        self.comando(
            QUI,
            format!("UPDATE {TABELLA} SET deleted_at = ?, updated_at = ? WHERE id = ?"),
            vec![Value::from(adesso), Value::from(adesso), Value::from(id)],
        )?;
        self.ricarica()
    }
}

/// Una riga della query delle rate.
fn riga_da(r: &QueryResult) -> Result<RigaRata, DbErr> {
    Ok(RigaRata {
        id: r.try_get("", "id")?,
        anno: r.try_get("", "anno")?,
        rata: r.try_get("", "rata")?,
        scadenza: r.try_get("", "scadenza")?,
        importo_centesimi: r.try_get("", "importo")?,
        data_pagamento: r.try_get("", "data_pagamento")?,
        pagata: r.try_get("", "pagata")?,
        note: r.try_get("", "note")?,
    })
}

/// Errore del database con il punto di chiamata.
fn errore_db(qui: &str, e: &DbErr) -> Errore {
    Errore::nuovo(qui, format!("database TARI: {e}"))
}

/// Data come si scrive in Italia: `31/12/2026`.
fn data_italiana(data: NaiveDate) -> String {
    data.format("%d/%m/%Y").to_string()
}

/// Importo in euro dai centesimi: `1234` -> `12,34 €`, `-5` -> `-0,05 €`.
fn euro(centesimi: i64) -> String {
    let segno = if centesimi < 0 { "-" } else { "" };
    let assoluto = centesimi.unsigned_abs();
    format!("{segno}{},{:02} €", assoluto / 100, assoluto % 100)
}

#[cfg(test)]
mod test {
    use super::*;

    #[test]
    fn testi_delle_celle() {
        assert_eq!(euro(1234), "12,34 €");
        assert_eq!(euro(-5), "-0,05 €");
        assert_eq!(euro(0), "0,00 €");
        let d = NaiveDate::from_ymd_opt(2026, 1, 31).unwrap_or_default();
        assert_eq!(data_italiana(d), "31/01/2026");
    }

    #[test]
    fn piu_aggiunge_e_meno_manda_nel_cestino() {
        let cartella = std::env::temp_dir().join(format!("tari_griglia_{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&cartella);
        std::fs::create_dir_all(&cartella).unwrap();
        let file = cartella.join("04_CASA.sqlite");
        let mut g = GrigliaRate::apri_file(&file).unwrap();
        assert_eq!(g.righe(), 0);
        assert_eq!(g.aggiungi().unwrap(), 0);
        assert_eq!(g.aggiungi().unwrap(), 1);
        assert_eq!(g.righe(), 2);
        assert_eq!(g.cella(1, 1), "2", "la seconda è la rata 2");
        assert_eq!(g.cella(0, 3), "0,00 €");
        assert_eq!(g.cella(0, 5), "no");
        g.elimina(0).unwrap();
        assert_eq!(g.righe(), 1, "la rata eliminata non si vede più");
        // la rata nel cestino tiene il suo numero: la prossima è la 3
        assert_eq!(g.aggiungi().unwrap(), 1);
        assert_eq!(g.cella(1, 1), "3");
        drop(g);
        let _ = std::fs::remove_dir_all(&cartella);
    }
}
