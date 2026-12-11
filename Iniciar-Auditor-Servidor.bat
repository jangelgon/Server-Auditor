@echo off
title Auditor Redfish Multi-Servidor (1 a 5)
pushd "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0Auditar-Servidor-GUI.ps1"
popd
