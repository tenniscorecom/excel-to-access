@echo off
rem このツールの起動用。全部（Excel → SQLite → 集計）を動かす。RPA 基盤から呼ばれる入口でもある
rem 起動の本体は launch.bat（終了コードをそのまま返すので、pause は入れない）
call "%~dp0launch.bat" %*
exit /b %ERRORLEVEL%
