//! Lingua italiana per i testi della libreria `egui_custom` (pulsanti, messaggi, nomi dei mesi).
//!
//! La libreria parte in inglese: [`imposta_italiano`] va chiamata all'avvio. Le etichette dei campi della
//! tabella sono già in italiano (`#[label("...")]` in `rata.rs`), quindi il micro non ha chiavi di
//! traduzione proprie: i testi della libreria vengono dalla traduzione italiana che la libreria stessa fornisce.

use egui_custom::prelude::italiano::EguiCustomItaliano;
use egui_custom::prelude::{
    EguiCustomKey, Language, LocalizationKey, SupportedLanguage, set_language,
};
use pure_rust_locales::Locale;
use std::borrow::Cow;

/// L'italiano del micro: rimanda tutti i testi alla traduzione italiana di `egui_custom`.
pub struct ItalianoTari;

impl Language for ItalianoTari {
    fn name(&self) -> &'static str {
        "Italiano"
    }

    fn locale(&self) -> Locale {
        Locale::it_IT
    }

    fn namespace(&self) -> u32 {
        // nessuna chiave propria: lo spazio dei nomi non viene mai usato
        0
    }

    fn translate_app_key(&self, app_key: LocalizationKey) -> Cow<'static, str> {
        // il micro non ha chiavi di traduzione: un testo mancante si vede subito con il suo numero
        Cow::Owned(format!("#:LOC:{}", app_key.key))
    }

    fn translate_lib_key(&self, lib_key: EguiCustomKey) -> Cow<'static, str> {
        EguiCustomItaliano.translate_lib_key(lib_key)
    }
}

/// Le lingue del micro: per ora solo l'italiano.
#[derive(Clone, Copy, PartialEq, Eq, strum::EnumIter)]
pub enum LinguaTari {
    /// Italiano ([`ItalianoTari`]).
    Italiano,
}

impl SupportedLanguage for LinguaTari {
    fn language(&self) -> &'static (dyn Language + Send + Sync) {
        match self {
            Self::Italiano => &ItalianoTari,
        }
    }
}

/// Mette in italiano i testi di `egui_custom`; va chiamata prima di aprire la finestra.
pub fn imposta_italiano() {
    set_language(LinguaTari::Italiano);
}
