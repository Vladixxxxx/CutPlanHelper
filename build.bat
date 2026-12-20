@echo off
chcp 65001 >nul
setlocal EnableExtensions
pushd "%~dp0"
set "PYINSTALLER_CONFIG_DIR=%CD%\build\pyinstaller_cache"

if not defined CUTPLAN_PYTHON set "CUTPLAN_PYTHON=python"
"%CUTPLAN_PYTHON%" --version >nul 2>&1
if errorlevel 1 (
    echo ОШИБКА: Python не найден. Нужен Python 3.8.10 x64.
    echo Можно указать полный путь через переменную CUTPLAN_PYTHON.
    goto failed
)
"%CUTPLAN_PYTHON%" --version
"%CUTPLAN_PYTHON%" -c "import sys,struct; sys.exit(0 if sys.version_info[:3] == (3,8,10) and struct.calcsize('P') == 8 else 1)"
if errorlevel 1 (
    echo ОШИБКА: сборка для Windows 7 требует строго Python 3.8.10, 64-бит.
    goto failed
)

"%CUTPLAN_PYTHON%" -m pip install -r requirements.txt
if errorlevel 1 (
    echo ОШИБКА установки библиотек.
    goto failed
)
"%CUTPLAN_PYTHON%" tools\prepare_ucrt.py
if errorlevel 1 (
    echo ОШИБКА подготовки официального UCRT. DLL из System32 использовать нельзя.
    goto failed
)

rem Один рецепт: сборка обязательно использует проверенный spec.
"%CUTPLAN_PYTHON%" -m PyInstaller --noconfirm --clean CutPlanHelper.spec
if errorlevel 1 (
    echo ОШИБКА сборки.
    goto failed
)
"%CUTPLAN_PYTHON%" tools\check_build.py dist\CutPlanHelper.exe --deploy --report build\windows7_binary_audit.json
if errorlevel 1 (
    echo ОШИБКА проверки совместимости. Не распространяйте эту сборку.
    goto failed
)

echo.
echo ГОТОВО: dist\CutPlanHelper.exe
echo Копируйте папку dist целиком: DLL рядом с EXE нужны для Windows 7.
echo Пользовательские data и Templates не изменяются при сборке.
popd
pause
exit /b 0

:failed
popd
pause
exit /b 1
