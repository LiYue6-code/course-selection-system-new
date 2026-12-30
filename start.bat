@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion
cd /d "%~dp0"

set "PORT=8080"
set "JAR=target\employment-system-0.0.1-SNAPSHOT.jar"

echo ============================================
echo   就业管理系统 - 一键启动
echo ============================================

rem 1. 端口占用检查：若服务已在运行，直接打开浏览器
netstat -ano | findstr ":%PORT% " | findstr "LISTENING" >nul 2>nul
if not errorlevel 1 (
    echo [提示] 端口 %PORT% 已在监听，服务应该已经在运行。
    echo        直接为你打开浏览器。
    start "" http://localhost:%PORT%/
    goto :eof
)

rem 2. 没有可执行 jar 时，先打包（首次或源码改动后需要）
if not exist "%JAR%" (
    echo [1/2] 首次运行，正在打包（第一次较慢，请耐心等待）...
    call mvn -q -DskipTests package
    if errorlevel 1 (
        echo.
        echo [错误] 打包失败，请查看上方报错信息。
        echo        常见原因：未安装 Maven、依赖下载失败、代码编译错误。
        pause
        exit /b 1
    )
) else (
    echo [1/2] 使用已构建的 jar（源码有改动时请删除 target 目录后重新启动）。
)

if not exist "%JAR%" (
    echo [错误] 未找到 %JAR%，打包可能没有成功。
    pause
    exit /b 1
)

rem 3. 在新窗口启动服务
echo [2/2] 正在启动服务，请勿关闭新弹出的窗口...
start "employment-system" cmd /k "java -jar target\employment-system-0.0.1-SNAPSHOT.jar"

rem 4. 等待服务启动完成后自动打开浏览器
echo        等待服务启动（约 8 秒）...
timeout /t 8 /nobreak >nul
start "" http://localhost:%PORT%/

echo.
echo 已完成：服务在后台窗口运行，浏览器已打开 http://localhost:%PORT%/
echo 停止服务：直接关闭后台那个命令行窗口即可。
echo.
endlocal