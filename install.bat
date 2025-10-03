@echo off
:: 自动配置EXP环境变量和替换scripts.ini文件（优化版）
:: 脚本需要以管理员权限运行

setlocal enabledelayedexpansion

:: 1. 添加系统环境变量（使用脚本所在目录）
set "VAR_NAME=EXP_SHORTCUTS_ROOT"
:: 使用%~dp0获取脚本所在目录，并去除末尾的反斜杠
setlocal enabledelayedexpansion
setx EXP_SHORTCUTS_ROOT %~dp0 /M
echo %EXP_SHORTCUTS_ROOT%
set "SOFTWARE_DIR=%SDD_HOME%\standard"

:: 2. 替换scripts.ini文件（完全重写备份逻辑）
echo.
echo [2/2] 正在处理scripts.ini配置文件...

:: 检查当前目录下的scripts.ini
set "SOURCE_FILE=%~dp0scripts.ini"
if not exist "%SOURCE_FILE%" (
    echo 错误: 在当前目录未找到scripts.ini
    echo 当前目录: %~dp0
    dir /b "%~dp0" | find /i "scripts.ini" || echo （未找到匹配文件）
    pause
    exit /b 1
)

:: 检查目标目录
if not exist "%SOFTWARE_DIR%\" (
    echo 错误: 目标目录不存在: %SOFTWARE_DIR%
    pause
    exit /b 1
)

:: 增强型备份逻辑
set "TARGET_FILE=%SOFTWARE_DIR%\scripts.ini"
set "BACKUP_FILE=%SOFTWARE_DIR%\scripts.ini.bak"

if exist "%TARGET_FILE%" (
    echo 正在备份原文件...
    copy "%TARGET_FILE%" "%BACKUP_FILE%" >nul
    if %errorlevel% neq 0 (
        echo 严重错误: 备份失败！原文件可能被锁定或无权限
        echo 尝试备份到临时位置...
        copy "%TARGET_FILE%" "%TEMP%\scripts.ini.bak" >nul
        if %errorlevel% equ 0 (
            echo 已将备份保存到临时目录: %TEMP%\scripts.ini.bak
        ) else (
            echo 备份完全失败！建议手动备份后再运行脚本
            pause
            exit /b 1
        )
    ) else (
        echo 成功创建备份: %BACKUP_FILE%
    )
)

:: 安全复制文件（使用xcopy增强可靠性）
echo 正在复制新配置文件...
xcopy "%SOURCE_FILE%" "%TARGET_FILE%" /Y /R /K >nul
if %errorlevel% neq 0 (
    echo 错误: 文件复制失败！可能原因：
    echo 1. 目标文件被占用
    echo 2. 无写入权限
    echo 3. 路径包含特殊字符
    echo 请手动复制: "%SOURCE_FILE%" → "%TARGET_FILE%"
    pause
    exit /b 1
)

echo 操作成功完成！
echo.
echo 摘要:
echo 源文件: %SOURCE_FILE%
echo 目标位置: %TARGET_FILE%
if exist "%BACKUP_FILE%" echo 备份位置: %BACKUP_FILE%
if exist "%TEMP%\scripts.ini.bak" echo 临时备份: %TEMP%\scripts.ini.bak
pause