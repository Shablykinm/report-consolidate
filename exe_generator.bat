@echo off
chcp 65001 >nul
title Сборка Excel консолидатора
color 0A

echo ========================================
echo    СБОРКА EXCEL КОНСОЛИДАТОРА
echo ========================================
echo.

:: Проверка Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [❌] Python не найден!
    pause
    exit /b
)

echo [✅] Python найден

:: Проверка наличия spec файла
if exist "Consolidate.spec" (
    echo [✅] Найден оптимизированный spec файл
    set USE_SPEC=1
) else (
    echo [⚠️] Spec файл не найден, будет использована стандартная сборка
    set USE_SPEC=0
)

:: Проверка/установка PyInstaller
pip show pyinstaller >nul 2>&1
if errorlevel 1 (
    echo [⏳] Установка PyInstaller...
    pip install pyinstaller
) else (
    echo [✅] PyInstaller уже установлен
)

:: Очистка предыдущих сборок (НО НЕ УДАЛЯЕМ SPEC!)
echo [⏳] Очистка предыдущих сборок...
rmdir /s /q build 2>nul
rmdir /s /q dist 2>nul
:: НЕ удаляем spec файл!

:: Проверка наличия README.txt
if not exist "README.txt" (
    echo [⚠️] README.txt не найден, создаю...
    (
        echo Excel Консолидатор по месяцам
        echo =============================
        echo.
        echo Инструкция по использованию:
        echo 1. Запустите программу
        echo 2. Выберите папку с Excel файлами
        echo 3. Нажмите "Создать консолидированный отчет"
        echo.
        echo Файлы должны содержать в названии месяц ^(январь, февраль и т.д.^)
        echo В каждом файле:
        echo - Колонка A: номера карт
        echo - Колонка B: количество поездок
    ) > README.txt
    echo [✅] README.txt создан
)

:: Сборка
echo.
echo [⏳] Начало сборки (это может занять 3-5 минут)...
echo ========================================
echo.

if "%USE_SPEC%"=="1" (
    echo Используется оптимизированный spec файл...
    echo.
    pyinstaller Consolidate.spec
) else (
    echo Используется стандартная сборка...
    echo.
    pyinstaller --onefile --windowed ^
        --name="Consolidate" ^
        --clean ^
        --noconfirm ^
        --add-data="README.txt;." ^
        --hidden-import="pandas" ^
        --hidden-import="openpyxl" ^
        --hidden-import="tkinter" ^
        --hidden-import="pandas._libs.tslibs.timedeltas" ^
        --hidden-import="pandas._libs.tslibs.nattype" ^
        --hidden-import="pandas._libs.tslibs.np_datetime" ^
        --hidden-import="pandas._libs.tslibs.offsets" ^
        --exclude-module="matplotlib" ^
        --exclude-module="scipy" ^
        --exclude-module="PyQt5" ^
        --exclude-module="IPython" ^
        --exclude-module="jinja2" ^
        main.py
)

if errorlevel 1 (
    echo.
    echo [❌] Ошибка при сборке!
    pause
    exit /b
)

:: Проверка результата
echo.
echo ========================================
if exist "dist\Consolidate.exe" (
    echo [✅] СБОРКА УСПЕШНО ЗАВЕРШЕНА!
    echo.
    echo Файл создан: dist\Consolidate.exe
    
    :: Показываем размер файла
    for %%I in ("dist\Consolidate.exe") do (
        set size=%%~zI
        set /a sizeMB=!size! / 1048576
        echo Размер: !sizeMB! МБ
    )
    
    :: Копируем README в папку с exe для удобства
    copy README.txt dist\ >nul
    echo README.txt скопирован в папку dist
) else (
    echo [❌] Файл не найден!
)

echo ========================================
echo.
echo Нажмите любую клавишу для выхода...
pause >nul