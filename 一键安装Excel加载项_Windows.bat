@echo off
chcp 65001 >nul
echo ====================================================
echo   WPS 兼容转换 - Windows Excel 加载项一键配置工具
echo ====================================================
echo.

:: 检查管理员权限（用于创建共享文件夹）
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo [提示] 正在请求管理员权限以创建共享文件夹...
    powershell -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

set "ADDIN_DIR=C:\OfficeAddins"
set "SHARE_NAME=OfficeAddins"
set "SHARE_URL=\\%COMPUTERNAME%\%SHARE_NAME%"
set "CATALOG_GUID={c9e7a418-6d3b-4c2f-9a81-3b7e5f2014c9}"
set "REG_KEY=HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\%CATALOG_GUID%"

:: 1. 创建目录并放入 manifest.xml
if not exist "%ADDIN_DIR%" mkdir "%ADDIN_DIR%"

if exist "%~dp0WPS兼容转换_manifest.xml" (
    copy /y "%~dp0WPS兼容转换_manifest.xml" "%ADDIN_DIR%\manifest.xml" >nul
    echo [1/3] 已从当前目录复制 manifest.xml 到 %ADDIN_DIR%
) else if exist "%~dp0manifest.xml" (
    copy /y "%~dp0manifest.xml" "%ADDIN_DIR%\manifest.xml" >nul
    echo [1/3] 已从当前目录复制 manifest.xml 到 %ADDIN_DIR%
) else (
    echo [1/3] 正在从 GitHub 下载最新版 manifest.xml ...
    curl -sL "https://beishell.github.io/wps-to-excel-web/manifest.xml" -o "%ADDIN_DIR%\manifest.xml"
)

if not exist "%ADDIN_DIR%\manifest.xml" (
    echo [失败] 未能获取 manifest.xml，请检查网络或文件位置。
    pause
    exit /b 1
)

:: 2. 共享该目录
net share %SHARE_NAME% /delete /y >nul 2>&1
net share %SHARE_NAME%="%ADDIN_DIR%" /GRANT:Everyone,READ >nul
if %errorlevel% neq 0 (
    echo [警告] 共享文件夹创建返回非零状态，尝试使用 PowerShell 创建...
    powershell -Command "New-SmbShare -Name '%SHARE_NAME%' -Path '%ADDIN_DIR%' -ReadAccess 'Everyone' -Force" >nul 2>&1
)
echo [2/3] 已创建网络共享目录：%SHARE_URL%

:: 3. 写入 Excel 受信任的加载项目录（并勾选“在菜单中显示”）
reg add "%REG_KEY%" /v "Id" /t REG_SZ /d "%CATALOG_GUID%" /f >nul
reg add "%REG_KEY%" /v "Url" /t REG_SZ /d "%SHARE_URL%" /f >nul
reg add "%REG_KEY%" /v "Flags" /t REG_DWORD /d 1 /f >nul
echo [3/3] 已自动配置 Excel 受信任的加载项目录！

echo.
echo ====================================================
echo   配置完成！最后只需在 Excel 里点一下启用：
echo   1. 重启 Microsoft Excel
echo   2. 点顶部「开始」-^>「加载项」-^>「更多加载项」
echo   3. 切到「共享文件夹」标签页，选中「WPS 兼容转换」点添加
echo ====================================================
echo.
pause
