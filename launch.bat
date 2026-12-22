@echo off
setlocal
rem このツールの起動の本体。引数で工程を選べる（load / report）。無ければ全部
rem 実行.bat・SQLiteに入れる.bat・集計する.bat は、どれもこのファイルを呼ぶだけ。
rem 名前を英数字にしているのは、日本語以外のコードページの cmd でも呼べるようにするため
rem (終了コードをそのまま返すので、pause は入れない)
rem comken の場所を変えたら、.vscode\settings.json も合わせて直す
set "PYTHON_LIBRARY=F:\dev\comken"
set "PYTHONPATH=%PYTHON_LIBRARY%;%PYTHONPATH%"
pushd "%~dp0" || exit /b 1
python main.py %*
set "EXIT_CODE=%ERRORLEVEL%"
popd
endlocal & exit /b %EXIT_CODE%
