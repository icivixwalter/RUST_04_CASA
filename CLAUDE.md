# CASA - Spese di casa

Regole generali: vedi la radice (`CLAUDE.md` e `97_REGOLE\`). Qui solo le differenze.
Salvataggi, bat e log: vedi `CLAUDE.md` della radice (cartelle libere `SALVATAGGI`, `BAT`, `LOG`).

## Scopo
(2 righe)

## Crate
- nome: `casa` (livello `04`, cartella `04_CASA`, padre: nessuno (progetto))
- dipende solo da: `base_err` e dalle librerie di `02_BASE` (regola R2: mai da un altro progetto)
- tabelle possedute: nessuna per ora (prefisso oggetti Access `P04_CASA_`)

## Comandi
- `cargo test -p casa`
- `cargo clippy -p casa -- -D warnings`

## Eccezioni alle regole generali
(nessuna)
