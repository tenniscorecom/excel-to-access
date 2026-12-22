@echo off
rem Excel を SQLite に入れるだけ（集計はしない）
rem 起動の本体は launch.bat（終了コードをそのまま返すので、pause は入れない）
call "%~dp0launch.bat" load
exit /b %ERRORLEVEL%
