@echo off
REM GIT_SPES_3_PULL.BAT - RUST_04_CASA (micro SPES) (04_CASA\04_SPES): pull da GitHub di tutta la repository del macro (solo --ff-only).
REM Generato da BAT\GENERA_BAT_GIT.ps1: non modificare a mano. La logica e' in BAT\GIT_REPOSITORY.ps1 (97_REGOLE\REGOLE.md, regola 2.1 Git).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\..\BAT\GIT_REPOSITORY.ps1" -Azione Pull -Cartella "04_CASA\04_SPES"
if not defined NAVIGATORE_RUST pause
