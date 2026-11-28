@echo off
setlocal EnableExtensions DisableDelayedExpansion
if /i "%~1"=="/quiet" (
  "%~dp0install.cmd" /uninstall /quiet
) else (
  "%~dp0install.cmd" /uninstall
)
