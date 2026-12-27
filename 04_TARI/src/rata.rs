//! La tabella delle rate TARI: una riga per ogni rata di un anno.
//!
//! La `struct` [`RataTari`] descrive insieme la riga, il form e la tabella SQLite: la derive `FieldValues` di
//! `egui_custom` ne ricava tabella e form, `#[backend_sea_orm(.., generate)]` genera il modulo SeaORM
//! [`tari_rate`] con la tabella `04_TARI_TB01_RATE` (nome secondo `97_REGOLE\REGOLE.md`, regola 6.4 Nomi).
//! Oltre ai campi, la libreria aggiunge le colonne di controllo (`created_at`, `updated_at`...) e del cestino
//! (`deleted_at`, `deleted_by`): una riga eliminata va nel cestino e si può recuperare (regola d'oro 7).
//! Senza sincronizzazione (`no_sync`): il database è solo locale.

use chrono::{Datelike, Local, NaiveDate};
use egui_custom::prelude::Money;
use egui_custom::prelude::reflect::*;

/// Una rata della TARI.
///
/// La coppia anno + rata è unica nel database (`#[unique(key = "anno_rata")]`): la stessa rata dello stesso anno
/// non si può inserire due volte. Se la rata è segnata come pagata, la data di pagamento è obbligatoria.
#[derive(Default, Clone, Debug, PartialEq, FieldValues)]
#[backend_sea_orm(module = tari_rate, generate, table = "04_TARI_TB01_RATE", no_sync)]
#[form_name("Rate TARI")]
#[display_row(name = "Rata", feminine)]
#[group_validation(mandatory_when("pagata", true, "data_pagamento"))]
pub struct RataTari {
    /// Chiave della riga, assegnata dal database.
    pub id: i64,
    /// Anno della TARI a cui si riferisce la rata.
    #[label("Anno")]
    #[min(2000)]
    #[max(2100)]
    #[initial_value(anno_corrente())]
    #[unique(key = "anno_rata")]
    pub anno: i32,
    /// Numero della rata dentro l'anno (di solito da 1 a 4).
    #[label("Rata")]
    #[min(1)]
    #[max(12)]
    #[initial_value(1)]
    #[unique(key = "anno_rata")]
    pub rata: i32,
    /// Data entro cui la rata va pagata.
    #[label("Scadenza")]
    pub scadenza: NaiveDate,
    /// Importo della rata in euro, salvato in centesimi.
    #[label("Importo")]
    pub importo: Money,
    /// Giorno del pagamento; vuoto finché la rata non è pagata.
    #[label("Data pagamento")]
    pub data_pagamento: Option<NaiveDate>,
    /// Vero quando la rata è pagata.
    #[label("Pagata")]
    pub pagata: bool,
    /// Note libere (per esempio il codice dell'avviso o il modo di pagamento).
    #[label("Note")]
    pub note: Option<String>,
}

/// Anno di oggi (ora locale del PC), valore iniziale del campo `anno` nel form di inserimento.
#[must_use]
pub fn anno_corrente() -> i32 {
    Local::now().year()
}
