@echo off
setlocal
cd /d "%~dp0"
call "%~dp0Start XB Workbench.cmd" --data "%CD%\harbor-demo" %*
