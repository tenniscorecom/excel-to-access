@echo off
rem Excel ごとの CSV を SQLite に入れるだけ（CSV が無い・古い Excel があれば止まる）
rem 起動の本体は launch.bat（終了コードをそのまま返すので、pause は入れない）
call "%~dp0launch.bat" load
exit /b %ERRORLEVEL%
