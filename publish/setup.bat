@echo off
chcp 65001 >nul
title Excel 格式化工具 - 安装程序

:: 检查管理员权限
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo 请求管理员权限...
    powershell -Command "Start-Process '%~f0' -Verb RunAs"
    exit /b
)

echo.
echo   ╔══════════════════════════════════════╗
echo   ║     Excel 格式化工具 v1.0 安装向导    ║
echo   ╚══════════════════════════════════════╝
echo.

set "DEFAULT_DIR=%ProgramFiles%\ExcelFormatter"
set "INSTALL_DIR=%DEFAULT_DIR%"

echo   默认安装路径: %DEFAULT_DIR%
echo.
set /p "custom=输入自定义路径或直接按 Enter 使用默认路径: "
if not "%custom%"=="" set "INSTALL_DIR=%custom%"

echo.
echo   安装路径: %INSTALL_DIR%
echo.

:: 关闭正在运行的程序
taskkill /f /im ExcelFormatter.exe >nul 2>&1

:: 创建安装目录
if exist "%INSTALL_DIR%" (
    echo   正在覆盖旧版本...
) else (
    mkdir "%INSTALL_DIR%" >nul 2>&1
)

:: 复制文件
echo   正在安装文件...
xcopy /Y /Q "%~dp0output\*" "%INSTALL_DIR%\" >nul 2>&1

:: 创建桌面快捷方式
echo   正在创建快捷方式...
powershell -Command ^
"$ws = New-Object -ComObject WScript.Shell; ^
$desktop = [Environment]::GetFolderPath('Desktop'); ^
$s = $ws.CreateShortcut($desktop + '\Excel格式化工具.lnk'); ^
$s.TargetPath = '%INSTALL_DIR%\ExcelFormatter.exe'; ^
$s.WorkingDirectory = '%INSTALL_DIR%'; ^
$s.Description = 'Excel 表格批量格式化工具'; ^
$s.Save()"

:: 创建开始菜单
powershell -Command ^
"$ws = New-Object -ComObject WScript.Shell; ^
$startMenu = $ws.SpecialFolders('Programs') + '\Excel格式化工具'; ^
if (!(Test-Path $startMenu)) { New-Item -ItemType Directory -Path $startMenu -Force }; ^
$s = $ws.CreateShortcut($startMenu + '\Excel格式化工具.lnk'); ^
$s.TargetPath = '%INSTALL_DIR%\ExcelFormatter.exe'; ^
$s.WorkingDirectory = '%INSTALL_DIR%'; ^
$s.Save(); ^
$u = $ws.CreateShortcut($startMenu + '\卸载.lnk'); ^
$u.TargetPath = '%INSTALL_DIR%\uninstall.bat'; ^
$u.WorkingDirectory = '%INSTALL_DIR%'; ^
$u.Save()"

:: 创建卸载脚本
echo @echo off > "%INSTALL_DIR%\uninstall.bat"
echo chcp 65001 ^>nul >> "%INSTALL_DIR%\uninstall.bat"
echo echo 正在卸载 Excel 格式化工具... >> "%INSTALL_DIR%\uninstall.bat"
echo taskkill /f /im ExcelFormatter.exe ^>nul 2^>^&1 >> "%INSTALL_DIR%\uninstall.bat"
echo del /q "%%USERPROFILE%%\Desktop\Excel格式化工具.lnk" ^>nul 2^>^&1 >> "%INSTALL_DIR%\uninstall.bat"
echo rmdir /s /q "%%ProgramData%%\Microsoft\Windows\Start Menu\Programs\Excel格式化工具" ^>nul 2^>^&1 >> "%INSTALL_DIR%\uninstall.bat"
echo rmdir /s /q "%INSTALL_DIR%" ^>nul 2^>^&1 >> "%INSTALL_DIR%\uninstall.bat"
echo echo 卸载完成，按任意键退出... >> "%INSTALL_DIR%\uninstall.bat"
echo pause ^>nul >> "%INSTALL_DIR%\uninstall.bat"

echo.
echo   ✅ 安装完成！
echo.
echo   📂 安装位置: %INSTALL_DIR%
echo   🖥️  桌面和开始菜单已创建快捷方式
echo   🗑️  卸载请运行开始菜单中的"卸载"
echo.
echo   按任意键退出...
pause >nul
