@echo off
REM GIT_CASA_1_STATO.BAT - RUST_04_CASA (04_CASA): stato git della repository, micro compresi (sola lettura).
REM Generato da BAT\GENERA_BAT_GIT.ps1: non modificare a mano. La logica e' in BAT\GIT_REPOSITORY.ps1 (97_REGOLE\REGOLE.md, regola 2.1 Git).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\BAT\GIT_REPOSITORY.ps1" -Azione Stato -Cartella "04_CASA"
if not defined NAVIGATORE_RUST pause
