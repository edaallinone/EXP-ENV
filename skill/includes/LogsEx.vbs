Class LogsEx
    ' 私有成员变量（类内部使用，外部不可见）
    Private m_logRootPath   ' 日志根路径
    Private m_logPrefix     ' 日志文件名前缀
    Private m_maxLogSize    ' 最大日志文件大小（字节）
    Private m_logLevel      ' 日志级别（1=Debug, 2=Info, 3=Warning, 4=Error）
    
    ' ================ 类初始化：设置默认值 ================
    Private Sub Class_Initialize()
        m_logRootPath = ""          ' 初始化为空（必须显式设置，避免未初始化错误）
        m_logPrefix = "app_"        ' 默认日志前缀
        m_maxLogSize = 1048576      ' 默认最大日志大小：1MB（1024*1024）
        m_logLevel = 2              ' 默认日志级别：Info（只记录Info及以上级别）
    End Sub
    
    ' ================ 公开属性（外部通过属性访问，而非直接访问私有变量） ================
    
    ' 1. 日志根路径：支持读取和设置
    Public Property Let LogRootPath(path)
        m_logRootPath = path
        ' 确保路径以反斜杠结尾（避免路径拼接错误）
        If Right(m_logRootPath, 1) <> "\" Then m_logRootPath = m_logRootPath & "\"
    End Property
    Public Property Get LogRootPath()
        LogRootPath = m_logRootPath  ' 返回私有变量的值（外部通过 logger.LogRootPath 读取）
    End Property
    
    ' 2. 日志文件前缀：支持读取和设置
    Public Property Let LogPrefix(prefix)
        m_logPrefix = prefix
    End Property
    Public Property Get LogPrefix()
        LogPrefix = m_logPrefix
    End Property
    
    ' 3. 最大日志文件大小：支持读取和设置
    Public Property Let MaxLogSize(size)
        m_maxLogSize = size
    End Property
    Public Property Get MaxLogSize()
        MaxLogSize = m_maxLogSize
    End Property
    
    ' 4. 日志级别：支持读取和设置
    Public Property Let LogLevel(level)
        m_logLevel = level
    End Property
    Public Property Get LogLevel()
        LogLevel = m_logLevel
    End Property
    
    ' ================ 公开日志方法（外部通过这些方法写入日志） ================
    
    ' 调试日志（仅日志级别 <=1 时记录）
    Public Sub Debug(message)
        If m_logLevel <= 1 Then WriteLog "[DEBUG] " & message
    End Sub
    
    ' 信息日志（仅日志级别 <=2 时记录）
    Public Sub Info(message)
        If m_logLevel <= 2 Then WriteLog "[INFO] " & message
    End Sub
    
    ' 警告日志（仅日志级别 <=3 时记录）
    Public Sub Warning(message)
        If m_logLevel <= 3 Then WriteLog "[WARNING] " & message
    End Sub
    
    ' 错误日志（仅日志级别 <=4 时记录）
    Public Sub [Error](message)
        If m_logLevel <= 4 Then WriteLog "[ERROR] " & message
    End Sub
    
    ' ================ 私有核心方法（类内部使用，外部不可见） ================
    
    ' 写入日志到文件（主逻辑）
    Private Sub WriteLog(message)
        Dim fso, logFile
        On Error Resume Next  ' 启用错误处理
        
        ' 1. 检查日志路径是否已设置（必须先通过 LogRootPath 属性设置路径）
        If m_logRootPath = "" Then
            Err.Raise 1001, "LogsEx.WriteLog", "日志路径未设置，请先调用 LogRootPath 属性"
            Exit Sub
        End If
        
        ' 2. 创建文件系统对象
        Set fso = CreateObject("Scripting.FileSystemObject")
        
        ' 3. 获取日志文件名（含路径和日期，如 "C:\Logs\app_20250915.log"）
        logFile = GetLogFileName()
        
        ' 4. 确保日志目录存在（不存在则创建）
        If Not fso.FolderExists(m_logRootPath) Then
            fso.CreateFolder m_logRootPath  ' 创建目录
            If Err.Number <> 0 Then
                Err.Raise Err.Number, "LogsEx.WriteLog", "无法创建日志目录: " & m_logRootPath
                Exit Sub
            End If
        End If
        
        ' 5. 当日志文件超过最大限制时，归档旧日志
        If fso.FileExists(logFile) And fso.GetFile(logFile).Size >= m_maxLogSize Then
            ArchiveLogFile logFile
        End If
        
        ' 6. 写入日志内容（追加到文件末尾）
        WriteLogToFile logFile, Now & " - " & message
        
        ' 7. 检查是否有错误
        If Err.Number <> 0 Then
            Err.Raise Err.Number, "LogsEx.WriteLog", "写入日志失败: " & Err.Description
        End If
        
        On Error GoTo 0  ' 关闭错误处理
    End Sub
    
    ' 生成日志文件名（格式：前缀+日期.log，如 "app_20250915.log"）
    Private Function GetLogFileName()
        Dim fileName
        fileName = m_logPrefix & Year(Now) & Right("0" & Month(Now), 2) & Right("0" & Day(Now), 2) & ".log"
        GetLogFileName = m_logRootPath & fileName  ' 拼接完整路径（私有变量 m_logRootPath 在这里使用）
    End Function
    
    ' 实际写入日志到文件
    Private Sub WriteLogToFile(filePath, message)
        Dim fso, file
        Set fso = CreateObject("Scripting.FileSystemObject")
        ' 打开文件：如果存在则追加（8=ForAppending），不存在则创建
        If fso.FileExists(filePath) Then
            Set file = fso.OpenTextFile(filePath, 8)
        Else
            Set file = fso.CreateTextFile(filePath)
        End If
        file.WriteLine message  ' 写入日志内容（带时间戳）
        file.Close
    End Sub
    
    ' 归档日志文件（当日志过大时，重命名为 .bak 备份）
    Private Sub ArchiveLogFile(filePath)
        Dim fso, archivePath
        Set fso = CreateObject("Scripting.FileSystemObject")
        ' 归档文件名：原文件名+时间戳.bak（例如 "app_20250915.log.15:30:45.bak"）
        archivePath = filePath & "." & FormatDateTime(Now, 4) & ".bak"
        fso.MoveFile filePath, archivePath  ' 重命名文件为归档文件
    End Sub
End Class