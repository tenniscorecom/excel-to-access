@echo off
rem このツールの起動の本体。引数で工程を選べる（load / report）。無ければ全部
rem 実行.bat・SQLiteに入れる.bat・集計する.bat は、どれもこのファイルを呼ぶだけ
rem 終了コードをそのまま返す（RPA から呼んでも止まらないよう pause は入れない）
pushd "%~dp0"
python main.py %*
set "EXIT_CODE=%ERRORLEVEL%"
popd
exit /b %EXIT_CODE%
