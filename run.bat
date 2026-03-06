@echo off
setlocal
cd /d %~dp0

echo ========================================================
echo   Lancement de l'Automate 3G NOKIA
echo ========================================================

:: Verifier si python est installe
python --version >nul 2>&1
IF %ERRORLEVEL% NEQ 0 (
    echo [ERREUR] Python n'est pas installe ou n'est pas dans le PATH.
    pause
    exit /b
)

IF NOT EXIST venv (
    echo [INFO] Creation de l'environnement virtuel local...
    python -m venv venv
    
    echo [INFO] Installation des dependances locales...
    call venv\Scripts\activate.bat
    pip install -r requirements.txt
) ELSE (
    echo [INFO] Environnement virtuel trouve. Activation locale...
    call venv\Scripts\activate.bat
)

echo [INFO] Demarrage de l'interface graphique...
python generate_3g_report_gui.py

echo.
echo [INFO] Le script Python a termine son execution ou a rencontre une erreur.
:: Ce pause empeche la fenetre de se fermer brusquement
pause
deactivate