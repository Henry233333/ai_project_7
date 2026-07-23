@echo off
chcp 65001 >nul
title Excel 格式化工具 - 安装程序

echo.
echo   ╔══════════════════════════════════════╗
echo   ║     📊 Excel 格式化工具 安装向导      ║
echo   ╚══════════════════════════════════════╝
echo.
echo   即将安装到: %USERPROFILE%\ExcelFormatter
echo.

set "INSTALL_DIR=%USERPROFILE%\ExcelFormatter"

:: 询问用户
set /p "confirm=按 Enter 继续安装，或输入其他路径后按 Enter: "
if not "%confirm%"=="" set "INSTALL_DIR=%confirm%"

echo.
echo   正在安装到: %INSTALL_DIR%
echo.

:: 创建目录
if not exist "%INSTALL_DIR%" mkdir "%INSTALL_DIR%"

:: 复制文件
echo   正在复制文件...
xcopy /Y /Q "%~dp0*" "%INSTALL_DIR%\" >nul 2>&1

:: 创建桌面快捷方式
echo   正在创建桌面快捷方式...
powershell -Command "$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut([Environment]::GetFolderPath('Desktop') + '\Excel格式化工具.lnk'); $s.TargetPath = '%INSTALL_DIR%\ExcelFormatter.exe'; $s.WorkingDirectory = '%INSTALL_DIR%'; $s.Description = 'Excel 格式化工具'; $s.Save()"

echo.
echo   ✅ 安装完成！
echo.
echo   📂 安装位置: %INSTALL_DIR%
echo   🖥️  桌面已创建快捷方式: Excel格式化工具
echo.
echo   按任意键退出...
pause >nul
