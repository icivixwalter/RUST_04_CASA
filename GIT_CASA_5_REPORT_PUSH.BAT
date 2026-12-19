@echo off
REM GIT_CASA_5_REPORT_PUSH.BAT - RUST_04_CASA (04_CASA): report dei push, collettivi e singoli.
REM Generato da BAT\GENERA_BAT_GIT.ps1: non modificare a mano. La logica e' in BAT\GIT_REPOSITORY.ps1 (97_REGOLE\REGOLE.md, regola 2.1 Git).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\BAT\GIT_REPOSITORY.ps1" -Azione ReportPush -Cartella "04_CASA"
if not defined NAVIGATORE_RUST pause
