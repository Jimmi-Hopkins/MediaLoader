' createbat.vbs - скрипт инициализации MultiLoader (работает в HTA)
Option Explicit

Dim fso, shell, appPath, binPath, basePath

Sub InitializeBatFiles()
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set shell = CreateObject("WScript.Shell")
    
    ' Определяем пути ОТ HTA ФАЙЛА
    appPath = Left(document.location.pathname, InStrRev(document.location.pathname, "\"))
    binPath = appPath & "bin\"
    basePath = fso.GetParentFolderName(appPath)
    
    ' 1. Проверяем и создаем BAT-файлы
    Dim needUpdate
    needUpdate = CheckAndCreateBats()
    
    ' 2. Если создавали батники ИЛИ нет EXE файлов - запускаем update.bat
    If needUpdate Or Not AllExeFilesExist() Then
        DownloadExeFiles
    End If
End Sub

Function CheckAndCreateBats()
    Dim createdAny
    createdAny = False
    
    ' 1. auth_check.bat
    If Not fso.FileExists(binPath & "auth_check.bat") Then
        CreateAuthCheckBat
        createdAny = True
    End If
    
    ' 2. cookies-from-browser.bat
    If Not fso.FileExists(binPath & "cookies-from-browser.bat") Then
        CreateCookiesBat
        createdAny = True
    End If
    
    ' 3. update.bat (на уровень выше app)
    If Not fso.FileExists(basePath & "\update.bat") Then
        CreateUpdateBat
        createdAny = True
    End If
    
    CheckAndCreateBats = createdAny
End Function

Function AllExeFilesExist()
    Dim exeFiles, exeFile
    exeFiles = Array("ffmpeg.exe", "ffplay.exe", "ffprobe.exe", "yt-dlp.exe", "deno.exe")
    
    For Each exeFile in exeFiles
        If Not fso.FileExists(binPath & exeFile) Then
            AllExeFilesExist = False
            Exit Function
        End If
    Next
    
    AllExeFilesExist = True
End Function

Sub DownloadExeFiles()
    ' Запускаем update.bat для скачивания недостающих EXE файлов
    shell.Run "cmd /c """ & basePath & "\update.bat""", 1, True
    
    ' После завершения update.bat проверяем скачались ли файлы
    CheckExeFilesAfterUpdate
End Sub

Sub CheckExeFilesAfterUpdate()
    Dim exeFiles, missingExes, exeFile
    exeFiles = Array("ffmpeg.exe", "ffplay.exe", "ffprobe.exe", "yt-dlp.exe")
    missingExes = ""
    
    For Each exeFile in exeFiles
        If Not fso.FileExists(binPath & exeFile) Then
            If missingExes <> "" Then missingExes = missingExes & ", "
            missingExes = missingExes & exeFile
        End If
    Next
    
    If missingExes <> "" Then
        MsgBox "Не удалось скачать: " & missingExes & "." & vbCrLf & _
               "Запустите update.bat вручную для повторной попытки.", _
               vbExclamation, "Ошибка скачивания"
    Else
    ShowTempMessage "✅ Все компоненты установлены. Комфортной работы!"
    End If
End Sub

' ==================== СОЗДАНИЕ BAT-ФАЙЛОВ ====================
Sub CreateAuthCheckBat()
    Dim content
    content = "@echo off" & vbCrLf & _
              "chcp 65001 >nul" & vbCrLf & _
              "" & vbCrLf & _
              "set " & Chr(34) & "URL=%~1" & Chr(34) & vbCrLf & _
              "" & vbCrLf & _
              "rem === Настройка путей ===" & vbCrLf & _
              "for %%I in (" & Chr(34) & "%~dp0.." & Chr(34) & ") do set " & Chr(34) & "BASE=%%~fI" & Chr(34) & vbCrLf & _
              "set " & Chr(34) & "RESULT=%BASE%\temp\auth_result.txt" & Chr(34) & vbCrLf & _
              "set " & Chr(34) & "PROFILES=%BASE%\config\browser_profiles.txt" & Chr(34) & vbCrLf & _
              "set " & Chr(34) & "YT=%~dp0yt-dlp.exe" & Chr(34) & vbCrLf & _
              "echo." & vbCrLf & _
              "" & vbCrLf & _
              "rem === Удаляем старый результат ===" & vbCrLf & _
              "" & vbCrLf & _
              "if exist " & Chr(34) & "%RESULT%" & Chr(34) & " (" & vbCrLf & _
              "     del " & Chr(34) & "%RESULT%" & Chr(34) & vbCrLf & _
              ")" & vbCrLf & _
              "rem === Основной цикл ===" & vbCrLf & _
              "echo Ищем подходящий профиль...." & vbCrLf & _
              "setlocal enabledelayedexpansion" & vbCrLf & _
              "for /f " & Chr(34) & "usebackq tokens=* delims=" & Chr(34) & " %%P in (" & Chr(34) & "%PROFILES%" & Chr(34) & ") do (" & vbCrLf & _
              "    set " & Chr(34) & "PROFILE=%%P" & Chr(34) & vbCrLf & _
              "    if not " & Chr(34) & "!PROFILE!" & Chr(34) & "==" & Chr(34) & Chr(34) & " (" & vbCrLf & _
              "        echo Проверяем: !PROFILE!" & vbCrLf & _
              "        " & Chr(34) & "%YT%" & Chr(34) & " --js-runtimes " & Chr(34) & "deno:%~dp0deno.exe" & Chr(34) & " --cookies-from-browser " & Chr(34) & "!PROFILE!" & Chr(34) & " --get-title " & Chr(34) & "%URL%" & Chr(34) & " 2>nul" & vbCrLf & _
              "        if !ERRORLEVEL! EQU 0 (" & vbCrLf & _
              "            echo SUCCESS: Writing to result file" & vbCrLf & _
              "            echo !PROFILE! > " & Chr(34) & "%RESULT%" & Chr(34) & vbCrLf & _
              "            exit /b 0" & vbCrLf & _
              "        ) else (" & vbCrLf & _
              "            echo Не удалось: !PROFILE!" & vbCrLf & _
              "        )" & vbCrLf & _
              "    )" & vbCrLf & _
              ")" & vbCrLf & _
              "" & vbCrLf & _
              "echo 0 > " & Chr(34) & "%RESULT%" & Chr(34) & vbCrLf & _
              "echo." & vbCrLf & _
              "echo ===============================================" & vbCrLf & _
              "echo           АВТОРИЗАЦИЯ НЕ НАЙДЕНА" & vbCrLf & _
              "echo ===============================================" & vbCrLf & _
              "echo." & vbCrLf & _
              "echo ВОЗМОЖНЫЕ ПРИЧИНЫ:" & vbCrLf & _
              "echo 1. Браузер с авторизацией не полностью закрыт" & vbCrLf & _
              "echo 2. Браузер работает в фоновом режиме" & vbCrLf & _
              "echo 3. Вы не авторизовались в YouTube" & vbCrLf & _
              "echo." & vbCrLf & _
              "echo ВАЖНО:" & vbCrLf & _
              "echo - Закройте браузер ПOЛНОСТЬЮ (даже из системного трея)" & vbCrLf & _
              "echo - Для копирования ссылок используйте ЛЮБОЙ другой браузер" & vbCrLf & _
              "echo - Авторизуйтесь в YouTube в одном из поддерживаемых браузеров" & vbCrLf & _
              "echo - Проверьте правильность ввода ссылки" & vbCrLf & _
              "echo - Ссылка без ограничений на скачивание может дать ложный результат!" & vbCrLf & _
              "echo." & vbCrLf & _
              "echo После закрытия браузера повторите проверку авторизации." & vbCrLf & _
              "echo ===============================================" & vbCrLf & _
              "echo." & vbCrLf & _
              "echo Нажмите любую клавишу для выхода..." & vbCrLf & _
              "pause >nul"
    
    CreateTextFile binPath & "auth_check.bat", content
End Sub

Sub CreateCookiesBat()
    Dim content
    content = "@echo off" & vbCrLf & _
              "chcp 65001 >nul" & vbCrLf & _
              "title Тест cookies из edge" & vbCrLf & _
              "" & vbCrLf & _
              "echo Пк поддерживаемых браузеров yt-dlp с cookies из edge..." & vbCrLf & _
              "echo ----------------------------------------------" & vbCrLf & _
              "" & vbCrLf & _
              "yt-dlp.exe --cookies-from-browser help" & vbCrLf & _
              "" & vbCrLf & _
              "echo." & vbCrLf & _
              "echo ----------------------------------------------" & vbCrLf & _
              "echo Завершено. Нажмите любую клавишу для выхода." & vbCrLf & _
              "pause >nul"
    
    CreateTextFile binPath & "cookies-from-browser.bat", content
End Sub

Sub CreateUpdateBat()
    Dim content
    content = "@echo off" & vbCrLf & _
              "chcp 65001 >nul" & vbCrLf & _
              "cd /d " & Chr(34) & "%~dp0app" & Chr(34) & vbCrLf & _
              vbCrLf & _
              "echo =========================================" & vbCrLf & _
              "echo        MULTILOADER UPDATE" & vbCrLf & _
              "echo =========================================" & vbCrLf & _
              "echo." & vbCrLf & _
              vbCrLf & _
              "REM === 1. YT-DLP ===" & vbCrLf & _
              "echo [1/4] Проверка/обновление yt-dlp..." & vbCrLf & _
              "if not exist " & Chr(34) & "bin\yt-dlp.exe" & Chr(34) & " (" & vbCrLf & _
              "    echo ❌ yt-dlp отсутствует - скачиваем..." & vbCrLf & _
              "    powershell -c " & Chr(34) & "iwr -outf bin\yt-dlp.exe 'https://github.com/yt-dlp/yt-dlp/releases/latest/download/yt-dlp.exe' -UseBasicParsing" & Chr(34) & vbCrLf & _
              "    if exist " & Chr(34) & "bin\yt-dlp.exe" & Chr(34) & " (" & vbCrLf & _
              "        echo ✅ yt-dlp скачан" & vbCrLf & _
              "    ) else (" & vbCrLf & _
              "        echo ❌ Ошибка! Скачайте вручную по ссылке https://github.com/yt-dlp/yt-dlp/releases и поместите в app\bin\" & vbCrLf & _
              "        pause >nul" & vbCrLf & _
              "        exit /b" & vbCrLf & _
              "    )" & vbCrLf & _
              ") else (" & vbCrLf & _
              "    echo ✅ yt-dlp найден" & vbCrLf & _
              "    echo Очистка кеша..." & vbCrLf & _
              "    bin\yt-dlp.exe --rm-cache-dir >nul 2>&1" & vbCrLf & _
              "    echo Проверка обновлений..." & vbCrLf & _
              "    bin\yt-dlp.exe -U" & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              "echo." & vbCrLf & _
              vbCrLf & _
              "REM === 2. DENO (JS Runtime для YouTube) ===" & vbCrLf & _
              "echo [2/4] Проверка/обновление Deno..." & vbCrLf & _
              vbCrLf & _
              "set " & Chr(34) & "DENO_MIN_MAJOR=2" & Chr(34) & vbCrLf & _
              "set " & Chr(34) & "DENO_MIN_MINOR=3" & Chr(34) & vbCrLf & _
              vbCrLf & _
              "if not exist " & Chr(34) & "bin\deno.exe" & Chr(34) & " (" & vbCrLf & _
              "    echo ❌ Deno отсутствует - скачиваем..." & vbCrLf & _
              "    goto :download_deno" & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              "for /f " & Chr(34) & "tokens=2" & Chr(34) & " %%V in ('bin\deno.exe --version 2^>nul') do set " & Chr(34) & "DENO_VER=%%V" & Chr(34) & vbCrLf & _
              "if " & Chr(34) & "%DENO_VER%" & Chr(34) & "==" & Chr(34) & Chr(34) & " (" & vbCrLf & _
              "    echo ⚠️ Не удалось определить версию Deno, скачиваем заново..." & vbCrLf & _
              "    goto :download_deno" & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              "for /f " & Chr(34) & "tokens=1,2 delims=." & Chr(34) & " %%A in (" & Chr(34) & "%DENO_VER%" & Chr(34) & ") do (" & vbCrLf & _
              "    set " & Chr(34) & "DENO_MAJOR=%%A" & Chr(34) & vbCrLf & _
              "    set " & Chr(34) & "DENO_MINOR=%%B" & Chr(34) & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              "echo Найдена версия Deno: %DENO_VER%" & vbCrLf & _
              vbCrLf & _
              "if %DENO_MAJOR% LSS %DENO_MIN_MAJOR% (" & vbCrLf & _
              "    echo ⚠️ Версия ниже минимальной (%DENO_MIN_MAJOR%.%DENO_MIN_MINOR%.0^), обновляем..." & vbCrLf & _
              "    goto :download_deno" & vbCrLf & _
              ")" & vbCrLf & _
              "if %DENO_MAJOR% EQU %DENO_MIN_MAJOR% if %DENO_MINOR% LSS %DENO_MIN_MINOR% (" & vbCrLf & _
              "    echo ⚠️ Версия ниже минимальной (%DENO_MIN_MAJOR%.%DENO_MIN_MINOR%.0^), обновляем..." & vbCrLf & _
              "    goto :download_deno" & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              "echo ✅ Deno актуален (^>= %DENO_MIN_MAJOR%.%DENO_MIN_MINOR%.0^)" & vbCrLf & _
              "goto :deno_end" & vbCrLf & _
              vbCrLf & _
              ":download_deno" & vbCrLf & _
              "echo Скачиваем Deno..." & vbCrLf & _
              "powershell -c " & Chr(34) & "iwr -outf bin\deno.zip 'https://github.com/denoland/deno/releases/latest/download/deno-x86_64-pc-windows-msvc.zip' -UseBasicParsing" & Chr(34) & vbCrLf & _
              "if exist " & Chr(34) & "bin\deno.zip" & Chr(34) & " (" & vbCrLf & _
              "    powershell -c " & Chr(34) & "Expand-Archive -Path 'bin\deno.zip' -DestinationPath 'bin' -Force" & Chr(34) & vbCrLf & _
              "    del " & Chr(34) & "bin\deno.zip" & Chr(34) & " >nul 2>&1" & vbCrLf & _
              "    echo ✅ Deno скачан и распакован" & vbCrLf & _
              ") else (" & vbCrLf & _
              "    echo ❌ Ошибка скачивания Deno! Проверьте интернет или скачайте вручную:" & vbCrLf & _
              "    echo 🔗 https://github.com/denoland/deno/releases/latest" & vbCrLf & _
              "    echo 📁 Поместите deno.exe в app\bin\" & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              ":deno_end" & vbCrLf & _
              "echo." & vbCrLf & _
              vbCrLf & _
              "REM === 3. FFMPEG (проверка по SHA256 digest) ===" & vbCrLf & _
              "echo [3/4] Проверка/обновление пакета FFmpeg..." & vbCrLf & _
              vbCrLf & _
              "set " & Chr(34) & "DIGEST_FILE=bin\ffmpeg_digest.txt" & Chr(34) & vbCrLf & _
              "set " & Chr(34) & "FFMPEG_URL=https://github.com/yt-dlp/FFmpeg-Builds/releases/latest/download/ffmpeg-master-latest-win64-gpl.zip" & Chr(34) & vbCrLf & _
              "set " & Chr(34) & "API_URL=https://api.github.com/repos/yt-dlp/FFmpeg-Builds/releases/latest" & Chr(34) & vbCrLf & _
              vbCrLf & _
              "echo Получение информации о последней версии FFmpeg..." & vbCrLf & _
              "for /f " & Chr(34) & "tokens=3 delims=:" & Chr(34) & " %%D in ('curl -s " & Chr(34) & "%API_URL%" & Chr(34) & " ^| findstr /C:" & Chr(34) & Chr(34) & Chr(34) & "digest" & Chr(34) & Chr(34) & Chr(34) & " ^| findstr /C:" & Chr(34) & "sha256" & Chr(34) & "') do (" & vbCrLf & _
              "    set " & Chr(34) & "REMOTE_DIGEST=%%D" & Chr(34) & vbCrLf & _
              ")" & vbCrLf & _
              "set " & Chr(34) & "REMOTE_DIGEST=%REMOTE_DIGEST: =%" & Chr(34) & vbCrLf & _
              "set REMOTE_DIGEST=%REMOTE_DIGEST:" & Chr(34) & "=%" & vbCrLf & _
              vbCrLf & _
              "if " & Chr(34) & "%REMOTE_DIGEST%" & Chr(34) & "==" & Chr(34) & Chr(34) & " (" & vbCrLf & _
              "    echo ⚠️ Не удалось получить digest с GitHub. Пропускаем проверку." & vbCrLf & _
              "    goto :ffmpeg_end" & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              "if exist " & Chr(34) & "%DIGEST_FILE%" & Chr(34) & " (" & vbCrLf & _
              "    set /p OLD_DIGEST=<" & Chr(34) & "%DIGEST_FILE%" & Chr(34) & vbCrLf & _
              "    if " & Chr(34) & "%OLD_DIGEST%" & Chr(34) & "==" & Chr(34) & "%REMOTE_DIGEST%" & Chr(34) & " (" & vbCrLf & _
              "        echo ✅ FFmpeg актуален (digest совпадает)" & vbCrLf & _
              "        goto :ffmpeg_end" & vbCrLf & _
              "    )" & vbCrLf & _
              "    echo 🔄 Обнаружено обновление FFmpeg" & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              ":download_ffmpeg_digest" & vbCrLf & _
              "echo Скачиваем FFmpeg..." & vbCrLf & _
              "curl -L -o " & Chr(34) & "ffmpeg-temp.zip" & Chr(34) & " " & Chr(34) & "%FFMPEG_URL%" & Chr(34) & vbCrLf & _
              vbCrLf & _
              "if not exist " & Chr(34) & "ffmpeg-temp.zip" & Chr(34) & " (" & vbCrLf & _
              "    echo ❌ Ошибка скачивания" & vbCrLf & _
              "    goto :ffmpeg_end" & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              "if exist " & Chr(34) & "temp_ffmpeg" & Chr(34) & " rmdir /s /q " & Chr(34) & "temp_ffmpeg" & Chr(34) & vbCrLf & _
              "mkdir " & Chr(34) & "temp_ffmpeg" & Chr(34) & vbCrLf & _
              "powershell -c " & Chr(34) & "Expand-Archive -Path 'ffmpeg-temp.zip' -DestinationPath 'temp_ffmpeg' -Force" & Chr(34) & vbCrLf & _
              "for /d %%I in (" & Chr(34) & "temp_ffmpeg\*" & Chr(34) & ") do (" & vbCrLf & _
              "    if exist " & Chr(34) & "%%I\bin\*.exe" & Chr(34) & " copy " & Chr(34) & "%%I\bin\*.exe" & Chr(34) & " " & Chr(34) & "bin\" & Chr(34) & vbCrLf & _
              ")" & vbCrLf & _
              "rmdir /s /q " & Chr(34) & "temp_ffmpeg" & Chr(34) & vbCrLf & _
              "del " & Chr(34) & "ffmpeg-temp.zip" & Chr(34) & " >nul 2>&1" & vbCrLf & _
              vbCrLf & _
              "> " & Chr(34) & "%DIGEST_FILE%" & Chr(34) & " echo %REMOTE_DIGEST%" & vbCrLf & _
              "echo ✅ FFmpeg обновлён" & vbCrLf & _
              vbCrLf & _
              ":ffmpeg_end" & vbCrLf & _
              vbCrLf & _
              "REM === 4. SUPPORTEDSITES ===" & vbCrLf & _
              "cd /d " & Chr(34) & "%~dp0" & Chr(34) & vbCrLf & _
              "echo [4/4] Обновление списка поддерживаемых сайтов..." & vbCrLf & _
              vbCrLf & _
              "setlocal" & vbCrLf & _
              vbCrLf & _
              "set " & Chr(34) & "APP_DIR=app" & Chr(34) & vbCrLf & _
              "set " & Chr(34) & "FILE=%APP_DIR%\supportedsites.md" & Chr(34) & vbCrLf & _
              "set " & Chr(34) & "OLD_FILE=%APP_DIR%\old_supportedsites.md" & Chr(34) & vbCrLf & _
              "set " & Chr(34) & "TEMP_USERLIST=temp_userlist.txt" & Chr(34) & vbCrLf & _
              "set " & Chr(34) & "URL=https://raw.githubusercontent.com/yt-dlp/yt-dlp/master/supportedsites.md" & Chr(34) & vbCrLf & _
              vbCrLf & _
              "if not exist " & Chr(34) & "%APP_DIR%" & Chr(34) & " mkdir " & Chr(34) & "%APP_DIR%" & Chr(34) & vbCrLf & _
              vbCrLf & _
              "if exist " & Chr(34) & "%FILE%" & Chr(34) & " (" & vbCrLf & _
              "   copy /Y " & Chr(34) & "%FILE%" & Chr(34) & " " & Chr(34) & "%OLD_FILE%" & Chr(34) & " >nul" & vbCrLf & _
              ") else (curl -L -o " & Chr(34) & "%FILE%" & Chr(34) & " " & Chr(34) & "%URL%" & Chr(34) & vbCrLf & _
              "  echo 📋 Добавлен список поддерживаемых сайтов" & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              "curl -L -o " & Chr(34) & "%FILE%" & Chr(34) & " " & Chr(34) & "%URL%" & Chr(34) & vbCrLf & _
              vbCrLf & _
              "if not exist " & Chr(34) & "%FILE%" & Chr(34) & " (" & vbCrLf & _
              "    echo ❌ Ошибка: не удалось скачать supportedsites.md" & vbCrLf & _
              "    echo 🔗 Найти файл вручную: %URL%" & vbCrLf & _
              "    echo 📁 Поместите его в папку app\" & vbCrLf & _
              "    goto :end_section" & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              "if exist " & Chr(34) & "%OLD_FILE%" & Chr(34) & " (" & vbCrLf & _
              "    echo 🔍 Поиск пользовательского списка..." & vbCrLf & _
              "    powershell -NoProfile -Command ^" & vbCrLf & _
              "      " & Chr(34) & "$lines = Get-Content -Raw -Encoding UTF8 '%OLD_FILE%';" & Chr(34) & " ^" & vbCrLf & _
              "      " & Chr(34) & "$idx = $lines.IndexOf('===user list===');" & Chr(34) & " ^" & vbCrLf & _
              "      " & Chr(34) & "if ($idx -ge 0) {" & Chr(34) & " ^" & vbCrLf & _
              "      " & Chr(34) & "  $tail = $lines.Substring($idx);" & Chr(34) & " ^" & vbCrLf & _
              "      " & Chr(34) & "  $tail | Out-File -Encoding UTF8 '%TEMP_USERLIST%';" & Chr(34) & " ^" & vbCrLf & _
              "      " & Chr(34) & "  Write-Host '✔️ Пользовательский список найден и сохранён.';" & Chr(34) & " ^" & vbCrLf & _
              "      " & Chr(34) & "} else { Write-Host '💡 У вас еще нет своего списка.' }" & Chr(34) & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              "if exist " & Chr(34) & "%TEMP_USERLIST%" & Chr(34) & " (" & vbCrLf & _
              "    echo.>>" & Chr(34) & "%FILE%" & Chr(34) & vbCrLf & _
              "    type " & Chr(34) & "%TEMP_USERLIST%" & Chr(34) & " >>" & Chr(34) & "%FILE%" & Chr(34) & vbCrLf & _
              "    del " & Chr(34) & "%TEMP_USERLIST%" & Chr(34) & " >nul 2>&1" & vbCrLf & _
              ")" & vbCrLf & _
              vbCrLf & _
              "if exist " & Chr(34) & "%OLD_FILE%" & Chr(34) & " (" & vbCrLf & _
              "    del " & Chr(34) & "%OLD_FILE%" & Chr(34) & " >nul 2>&1" & vbCrLf & _
              ")" & vbCrLf & _
              ":end_section" & vbCrLf & _
              "echo ✅ Обновление завершено." & vbCrLf & _
              "echo." & vbCrLf & _
              vbCrLf & _
              "endlocal" & vbCrLf & _
              "echo 🚀 Нажмите любую клавишу для запуска приложения..." & vbCrLf & _
              "pause >nul" & vbCrLf & _
              vbCrLf & _
              "cd /d " & Chr(34) & "%~dp0" & Chr(34) & vbCrLf & _
              "start " & Chr(34) & Chr(34) & " /D " & Chr(34) & "%~dp0app" & Chr(34) & " " & Chr(34) & "app\MultiLoader.hta" & Chr(34) & vbCrLf & _
              vbCrLf & _
              "exit /b"
    
    CreateTextFile basePath & "\update.bat", content
End Sub

Sub CreateTextFile(filePath, content)
    On Error Resume Next
    Dim stream, bytes
    Set stream = CreateObject("ADODB.Stream")
    
    ' Создаем файл в UTF-8 БЕЗ BOM
    stream.Type = 2 ' text
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText content
    ' Переключаем в binary режим и убираем BOM
    stream.Position = 0
    stream.Type = 1 ' binary
    stream.Position = 3 ' пропускаем BOM
    bytes = stream.Read
    stream.Position = 0
    stream.Write bytes
    stream.SetEOS
    stream.SaveToFile filePath, 2 ' overwrite
    stream.Close
End Sub