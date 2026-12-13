@echo off
REM GIT_CASA_3_PULL.BAT - RUST_04_CASA (04_CASA): pull da GitHub (solo --ff-only, solo se non ci sono commit da inviare), anche dei micro.
REM Generato da BAT\GENERA_BAT_GIT.ps1: non modificare a mano. La logica e' in BAT\GIT_REPOSITORY.ps1 (97_REGOLE\PROCESSO.md, sezione Git).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\BAT\GIT_REPOSITORY.ps1" -Azione Pull -Cartella "04_CASA"
if not defined NAVIGATORE_RUST pause
