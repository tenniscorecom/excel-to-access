@echo off
rem Excel を Excel ごとの CSV にするだけ
rem 起動の本体は launch.bat（終了コードをそのまま返すので、pause は入れない）
call "%~dp0launch.bat" csv
exit /b %ERRORLEVEL%
