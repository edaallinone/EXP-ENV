@echo off
:: EXP环境恢复脚本（管理员权限运行）
:: 功能：1. 删除新增的环境变量 2. 恢复原scripts.ini文件

setlocal enabledelayedexpansion

:: 恢复配置参数（与安装时一致）
set "VAR_NAME=EXP_SHORTCUTS_ROOT"
set "SOFTWARE_DIR=%SDD_HOME%\standard"
set "BACKUP_FILE=%SOFTWARE_DIR%\scripts.ini.bak"

echo.
echo ========== 开始恢复环境 ==========

:: 1. 删除环境变量
echo [1/2] 正在移除环境变量 %VAR_NAME%...
reg delete "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Session Manager\Environment" /v %VAR_NAME% /f >nul 2>&1

if %errorlevel% equ 0 (
    echo 成功移除环境变量
) else (
    echo 警告: 环境变量可能不存在或删除失败
)

:: 2. 恢复原配置文件
echo.
echo [2/2] 正在恢复scripts.ini文件...
if exist "%BACKUP_FILE%" (
    echo 发现备份文件，正在恢复...
    copy /y "%BACKUP_FILE%" "%SOFTWARE_DIR%\scripts.ini" >nul
    
    if %errorlevel% equ 0 (
        echo 成功恢复文件: %SOFTWARE_DIR%\scripts.ini
        del /q "%BACKUP_FILE%" >nul 2>&1
    ) else (
        echo 错误: 文件恢复失败，请手动操作
        echo 备份文件位置: %BACKUP_FILE%
        echo 目标位置: %SOFTWARE_DIR%\scripts.ini
    )
) else (
    echo 警告: 未找到备份文件 %BACKUP_FILE%
    echo 请检查是否已备份或需要手动恢复
)

:: 刷新环境变量
echo.
echo 正在刷新系统环境...
call :RefreshEnv

echo.
echo ====== 恢复操作已完成 ======
echo 注意: 部分变更可能需要重启生效
pause
exit /b 0

:: 刷新环境子程序
:RefreshEnv
    set "HWND_BROADCAST=0xFFFF"
    set "WM_SETTINGCHANGE=0x001A"
    rundll32.exe user32.dll,PostMessage %HWND_BROADCAST% %WM_SETTINGCHANGE% 0,"Environment"
    timeout /t 2 >nul
goto :eof