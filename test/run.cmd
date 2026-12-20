@echo off
rem Run the BMS script tests on Windows. Nothing touches the BMS.
rem   test\run.cmd                      test the scripts in this repo
rem   test\run.cmd C:\path\general.txt   test another copy of general
setlocal
set "GEN=%~dp0..\general.vbs"
if not "%~1"=="" set "GEN=%~1"
set "OUT=%TEMP%\bms-test.vbs"
set "NL=%TEMP%\bms-test-nl.txt"
echo.>"%NL%"
copy /b "%~dp0page.vbs"+"%NL%"+"%GEN%"+"%NL%"+"%~dp0..\outsideTemp_OnLoad.vbs"+"%NL%"+"%~dp0..\outsideTemp_OnUpdate.vbs"+"%NL%"+"%~dp0cases.vbs" "%OUT%" >nul
cscript //nologo "%OUT%"
set "RC=%ERRORLEVEL%"
del "%OUT%" "%NL%"
exit /b %RC%
