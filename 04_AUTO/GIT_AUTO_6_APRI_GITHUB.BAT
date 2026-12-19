@echo off
REM GIT_AUTO_6_APRI_GITHUB.BAT - RUST_04_CASA (micro AUTO) (04_CASA\04_AUTO): apre nel browser la cartella del micro nella repository GitHub del macro.
REM Generato da BAT\GENERA_BAT_GIT.ps1: non modificare a mano. La logica e' in BAT\GIT_REPOSITORY.ps1 (97_REGOLE\REGOLE.md, regola 2.1 Git).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\..\BAT\GIT_REPOSITORY.ps1" -Azione GitHub -Cartella "04_CASA\04_AUTO"
if not defined NAVIGATORE_RUST pause
