@echo off
rem 集計の SQL を実行して、集計の Excel を作るだけ
rem 起動の本体は launch.bat（終了コードをそのまま返すので、pause は入れない）
call "%~dp0launch.bat" report
exit /b %ERRORLEVEL%
