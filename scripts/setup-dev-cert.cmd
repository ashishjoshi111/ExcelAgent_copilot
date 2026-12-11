@echo off
setlocal

for %%I in ("%~dp0..") do set "REPO_ROOT=%%~fI"
set "CERT_DIR=%REPO_ROOT%\.certs"
set "OPENSSL=C:\Program Files\Git\usr\bin\openssl.exe"
if not exist "%OPENSSL%" (
    where openssl >nul 2>nul
    if errorlevel 1 (
        echo OpenSSL was not found. Install Git for Windows or make openssl available on PATH.
        exit /b 1
    )
    set "OPENSSL=openssl"
)

if not exist "%CERT_DIR%" mkdir "%CERT_DIR%"

if exist "%CERT_DIR%\dev-ca-key.pem" goto verify_existing
if exist "%CERT_DIR%\dev-ca.pem" goto incomplete
if exist "%CERT_DIR%\localhost-key.pem" goto incomplete
if exist "%CERT_DIR%\localhost-cert.pem" goto incomplete
goto generate

:verify_existing
if not exist "%CERT_DIR%\dev-ca.pem" goto incomplete
if not exist "%CERT_DIR%\localhost-key.pem" goto incomplete
if not exist "%CERT_DIR%\localhost-cert.pem" goto incomplete
goto trust

:generate
"%OPENSSL%" req -x509 -newkey rsa:2048 -sha256 -nodes -days 3650 -keyout "%CERT_DIR%\dev-ca-key.pem" -out "%CERT_DIR%\dev-ca.pem" -subj "/CN=ExcelAgent Local Development CA" -addext "basicConstraints=critical,CA:TRUE" -addext "keyUsage=critical,keyCertSign,cRLSign"
if errorlevel 1 exit /b 1

"%OPENSSL%" req -newkey rsa:2048 -sha256 -nodes -keyout "%CERT_DIR%\localhost-key.pem" -out "%CERT_DIR%\localhost.csr" -subj "/CN=localhost"
if errorlevel 1 exit /b 1

(
    echo basicConstraints=critical,CA:FALSE
    echo keyUsage=critical,digitalSignature,keyEncipherment
    echo extendedKeyUsage=serverAuth
    echo subjectAltName=DNS:localhost,IP:127.0.0.1
) > "%CERT_DIR%\localhost.ext"

"%OPENSSL%" x509 -req -in "%CERT_DIR%\localhost.csr" -CA "%CERT_DIR%\dev-ca.pem" -CAkey "%CERT_DIR%\dev-ca-key.pem" -CAcreateserial -out "%CERT_DIR%\localhost-cert.pem" -days 825 -sha256 -extfile "%CERT_DIR%\localhost.ext"
if errorlevel 1 exit /b 1

:trust
"%OPENSSL%" x509 -in "%CERT_DIR%\dev-ca.pem" -outform DER -out "%CERT_DIR%\dev-ca.cer"
if errorlevel 1 exit /b 1

certutil -user -addstore Root "%CERT_DIR%\dev-ca.cer"
if errorlevel 1 exit /b 1

echo Local development CA is trusted for the current Windows user.
echo Keep the .certs folder private. Its contents are excluded from Git.
exit /b 0

:incomplete
echo The .certs folder contains an incomplete certificate set.
echo Remove only the generated files in .certs, then run this script again.
exit /b 1
