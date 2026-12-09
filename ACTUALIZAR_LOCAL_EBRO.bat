@echo off
chcp 65001 >nul
title ACTUALIZADOR DEL SISTEMA PLUVIOMETRICO DEL EBRO (SAD Ebro)
cd /d "%~dp0"

echo ============================================================================
echo   SINCRONIZANDO DESDE GITHUB (sad2che/sist-pluvio-ebro) -^> CARPETA LOCAL
echo ============================================================================
echo.

set "PY_EXE="
for /f "delims=" %%i in ('dir /b /s "WPy64\python.exe" 2^>nul') do (
    echo %%i | findstr /i "python-" >nul && set "PY_EXE=%%i"
)
if "%PY_EXE%"=="" (
    for /f "delims=" %%i in ('dir /b /s "WPy64\python.exe" 2^>nul') do set "PY_EXE=%%i"
)

if "%PY_EXE%"=="" (
    echo [ERROR] No se encuentra WPy64\python.exe dentro de %~dp0
    pause
    exit /b 1
)

"%PY_EXE%" -c "import urllib.request, zipfile, shutil, os, datetime; s=chr(47); url='https:'+s+s+'codeload.'+'github.'+'com'+s+'sad2che'+s+'sist-pluvio-ebro'+s+'zip'+s+'refs'+s+'heads'+s+'main'; tmp='_tmp_sync'; os.makedirs(tmp, exist_ok=True); zip_path=os.path.join(tmp,'repo.zip'); print('1. Descargando ultima version desde GitHub...'); req=urllib.request.Request(url, headers={'User-Agent':'Mozilla/5.0'}); resp=urllib.request.urlopen(req, timeout=30); open(zip_path,'wb').write(resp.read()); os.makedirs('_Backup_Auto', exist_ok=True); ts=datetime.datetime.now().strftime('%%Y%%m%%d_%%H%%M%%S'); bkp=os.path.join('_Backup_Auto', f'backup_{ts}.zip'); print('2. Creando copia de seguridad previa en', bkp); zf=zipfile.ZipFile(bkp,'w',zipfile.ZIP_DEFLATED); [zf.write(f) for f in ['app_ebro.py','requirements.txt'] if os.path.exists(f)]; [zf.write(os.path.join(r,fn)) for r,_,fns in os.walk('modulos') for fn in fns]; zf.close(); print('3. Extrayendo y verificando archivos nuevos...'); z=zipfile.ZipFile(zip_path); z.extractall(tmp); z.close(); src=os.path.join(tmp,'sist-pluvio-ebro-main'); assert os.path.exists(os.path.join(src,'app_ebro.py')), 'Descarga incompleta'; print('4. Actualizando app_ebro.py, requirements.txt y modulos...'); [shutil.copy2(os.path.join(src,f), f) for f in ['app_ebro.py','requirements.txt'] if os.path.exists(os.path.join(src,f))]; shutil.rmtree('modulos', ignore_errors=True); shutil.copytree(os.path.join(src,'modulos'), 'modulos'); shutil.rmtree(tmp, ignore_errors=True); print('\n[OK] SISTEMA LOCAL ACTUALIZADO CORRECTAMENTE AL 100%%!')"

if errorlevel 1 (
    echo.
    echo [AVISO] No se pudo completar la descarga. Tu carpeta local NO ha sido modificada.
    rmdir /s /q "_tmp_sync" 2>nul
)

echo.
pause
