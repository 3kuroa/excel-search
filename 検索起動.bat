@echo off
cd /d "%~dp0"

set "PYTHON_CMD="

py -3 -c "import sys" >nul 2>&1
if not errorlevel 1 set "PYTHON_CMD=py -3"

if not defined PYTHON_CMD (
    python -c "import sys" >nul 2>&1
    if not errorlevel 1 set "PYTHON_CMD=python"
)

if not defined PYTHON_CMD (
    echo.
    echo Python がインストールされていません。
    echo.
    echo このアプリを使用するには、Python のインストールが必要です。
    echo これから開く公式ページで Python install manager を
    echo インストールしてください。
    echo.
    echo インストール後、この画面を閉じてから
    echo 「検索起動.bat」をもう一度ダブルクリックしてください。
    echo.
    pause
    start "" "https://www.python.org/downloads/"
    exit /b 1
)

%PYTHON_CMD% -c "import openpyxl, prompt_toolkit" >nul 2>&1
if errorlevel 1 (
    echo.
    echo 初回セットアップを行っています。
    echo 必要なライブラリをインストールするため、数分かかることがあります。
    echo この画面を閉じずにお待ちください。
    echo.

    %PYTHON_CMD% -m pip --version >nul 2>&1
    if errorlevel 1 (
        %PYTHON_CMD% -m ensurepip --upgrade
    )

    %PYTHON_CMD% -m pip install --disable-pip-version-check openpyxl prompt_toolkit
    if errorlevel 1 (
        echo.
        echo 必要なライブラリをインストールできませんでした。
        echo インターネット接続を確認して、もう一度お試しください。
        echo.
        pause
        exit /b 1
    )
)

echo.
echo Excel検索を起動します。
echo.
%PYTHON_CMD% -B excel_search.py
set "EXIT_CODE=%ERRORLEVEL%"

echo.
pause
exit /b %EXIT_CODE%
