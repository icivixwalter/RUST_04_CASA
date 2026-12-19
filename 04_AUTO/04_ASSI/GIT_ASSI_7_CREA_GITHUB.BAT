@echo off
REM GIT_ASSI_7_CREA_GITHUB.BAT - RUST_04_CASA (micro ASSI) (04_CASA\04_AUTO\04_ASSI): crea su GitHub la repository del macro (se manca): git init, .gitignore, origin e pagina del sito.
REM Generato da BAT\GENERA_BAT_GIT.ps1: non modificare a mano. La logica e' in BAT\GIT_REPOSITORY.ps1 (97_REGOLE\REGOLE.md, regola 2.1 Git).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\..\..\BAT\GIT_REPOSITORY.ps1" -Azione Crea -Cartella "04_CASA\04_AUTO\04_ASSI"
if not defined NAVIGATORE_RUST pause
