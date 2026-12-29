//! Lingua italiana per i testi della libreria `egui_custom` (pulsanti, messaggi, nomi dei mesi).
//!
//! La libreria parte in inglese: [`imposta_italiano`] va chiamata all'avvio. Le etichette dei campi della
//! tabella sono già in italiano (`#[label("...")]` in `rata.rs`), quindi il micro ha una sola
//! chiave di traduzione propria ([`NomiTari`]): gli altri testi della libreria vengono dalla traduzione italiana che la libreria stessa fornisce.

use egui_custom::prelude::italiano::EguiCustomItaliano;
use egui_custom::prelude::{AnyKey, Language, set_language, supported_language, translation_keys};
use pure_rust_locales::Locale;
use std::borrow::Cow;

translation_keys! {
    /// Nomi delle cose del micro, con il genere: serve al titolo del form ("Nuova rata").
    pub enum NomiTari, languages(it_IT => ItalianoTari required);

    /// Una rata della TARI.
    Rata: it_IT feminine "Rata";
}

/// L'italiano del micro: rimanda tutti i testi alla traduzione italiana di `egui_custom`.
pub struct ItalianoTari;

impl Language for ItalianoTari {
    fn name(&self) -> &'static str {
        "Italiano"
    }

    fn locale(&self) -> Locale {
        Locale::it_IT
    }

    fn translate_lib_key(&self, lib_key: &dyn AnyKey) -> Cow<'static, str> {
        EguiCustomItaliano.translate_lib_key(lib_key)
    }
}

/// Le lingue del micro: per ora solo l'italiano.
#[supported_language(NomiTari)]
pub enum LinguaTari {
    /// Italiano ([`ItalianoTari`]).
    #[language(ItalianoTari)]
    Italiano,
}

/// Mette in italiano i testi di `egui_custom`; va chiamata prima di aprire la finestra.
pub fn imposta_italiano() {
    set_language(LinguaTari::Italiano);
}
