@echo off
REM GIT_LIBR_2_SALVA.BAT - RUST_04_CASA (micro LIBR) (04_CASA\04_AUTO\04_LIBR): commit dei soli file del micro (chiede il messaggio) e push con SI della repository del macro.
REM Generato da BAT\GENERA_BAT_GIT.ps1: non modificare a mano. La logica e' in BAT\GIT_REPOSITORY.ps1 (97_REGOLE\REGOLE.md, regola 2.1 Git).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\..\..\BAT\GIT_REPOSITORY.ps1" -Azione Salva -Chiedi -Cartella "04_CASA\04_AUTO\04_LIBR"
if not defined NAVIGATORE_RUST pause
