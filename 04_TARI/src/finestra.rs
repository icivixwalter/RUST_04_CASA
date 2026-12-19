//! La finestra del micro TARI: la tabella delle rate.
//!
//! [`FinestraTari::mostra`] disegna la tabella dentro un'area qualsiasi: l'eseguibile `tari` la mette a tutta
//! finestra, il programma generale (fase F8) la potrà mettere nella sua pagina. Inserimento, modifica, cestino, filtri,
//! ordinamento ed esportazione sono quelli di `CustomTable` di `egui_custom` (`docs\table.md` della libreria).
//! Prima di mostrarla il database deve essere collegato ([`crate::database::collega`]).

use crate::RataTari;
use egui_custom::egui::Ui;
use egui_custom::prelude::CustomTable;

/// Titolo della finestra dell'eseguibile `tari`.
pub const TITOLO: &str = "TARI - rate e pagamenti";

/// Stato della finestra: la tabella delle rate, con le righe lette dal database.
#[derive(Default)]
pub struct FinestraTari {
    /// Tabella delle rate (legge e scrive tramite la connessione collegata).
    tabella: CustomTable<RataTari>,
    /// Vero dopo il primo disegno (il tema comune si applica una volta sola).
    pronta: bool,
}

impl FinestraTari {
    /// Disegna la tabella delle rate nell'area `ui`.
    pub fn mostra(&mut self, ui: &mut Ui) {
        self.tabella.show_ui(ui);
    }
}

impl eframe::App for FinestraTari {
    fn ui(&mut self, ui: &mut Ui, _frame: &mut eframe::Frame) {
        // tema chiaro o scuro scelto nel programma generale, uguale per tutti i micro (regola 3.8.12)
        if !self.pronta {
            lib_egui::colori::applica_tema_salvato(ui.ctx());
            self.pronta = true;
        }
        egui_custom::egui::CentralPanel::default().show(ui, |ui| {
            self.mostra(ui);
        });
    }
}
