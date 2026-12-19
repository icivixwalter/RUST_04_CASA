@echo off
REM GIT_TARI_5_REPORT_PUSH.BAT - RUST_04_CASA (micro TARI) (04_CASA\04_TARI): report dei push della repository del macro.
REM Generato da BAT\GENERA_BAT_GIT.ps1: non modificare a mano. La logica e' in BAT\GIT_REPOSITORY.ps1 (97_REGOLE\REGOLE.md, regola 2.1 Git).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\..\BAT\GIT_REPOSITORY.ps1" -Azione ReportPush -Cartella "04_CASA\04_TARI"
if not defined NAVIGATORE_RUST pause
