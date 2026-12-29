//! La tabella `04_TARI_TB01_RATE` come la vede `SeaORM`: una colonna per ogni campo di [`crate::RataTari`], più le
//! colonne di controllo e del cestino che `egui_custom` riconosce dal nome.
//!
//! È scritta a mano perché dal 2026-12-29 la libreria la genera solo se il nome della tabella può essere anche un nome
//! Rust, e i nostri cominciano con una cifra (`97_REGOLE\REGOLE.md`, regola 6.4). Un campo nuovo di `RataTari` si
//! aggiunge anche qui: se manca o ha un altro tipo il micro non compila.

use sea_orm::entity::prelude::*;

/// Una riga della tabella nel database.
#[derive(Clone, Debug, PartialEq, Eq, DeriveEntityModel)]
#[sea_orm(table_name = "04_TARI_TB01_RATE")]
pub struct Model {
    /// Chiave, assegnata dal database.
    #[sea_orm(primary_key)]
    pub id: i64,
    /// Anno della TARI; con `rata` è unico.
    #[sea_orm(unique_key = "anno_rata")]
    pub anno: i32,
    /// Numero della rata dentro l'anno.
    #[sea_orm(unique_key = "anno_rata")]
    pub rata: i32,
    /// Data entro cui pagare.
    pub scadenza: Date,
    /// Importo in centesimi di euro.
    pub importo: i64,
    /// Giorno del pagamento, vuoto se non pagata.
    pub data_pagamento: Option<Date>,
    /// Vero quando la rata è pagata.
    #[sea_orm(default_value = false)]
    pub pagata: bool,
    /// Note libere.
    pub note: Option<String>,
    /// Quando la riga è stata inserita.
    #[sea_orm(default_expr = "Expr::current_timestamp()")]
    pub created_at: DateTimeWithTimeZone,
    /// Quando la riga è stata cambiata l'ultima volta.
    #[sea_orm(default_expr = "Expr::current_timestamp()")]
    pub updated_at: DateTimeWithTimeZone,
    /// Utente che ha inserito la riga.
    pub created_by: Option<i64>,
    /// Utente che ha cambiato la riga.
    pub updated_by: Option<i64>,
    /// Quando la riga è finita nel cestino; vuoto se non è eliminata.
    pub deleted_at: Option<DateTimeWithTimeZone>,
    /// Utente che ha eliminato la riga.
    pub deleted_by: Option<i64>,
}

/// Nessun legame con altre tabelle.
#[derive(Copy, Clone, Debug, EnumIter, DeriveRelation)]
pub enum Relation {}

impl ActiveModelBehavior for ActiveModel {}
