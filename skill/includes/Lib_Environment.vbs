' 设置环境变量函数
' 参数:
'   varName - 环境变量名
'   varValue - 环境变量值
'   scope - 作用域 ("User"=用户级永久, "System"=系统级永久, 默认=进程级临时)
Function SetEnvironmentVariable(varName, varValue, scope)
    On Error Resume Next
    Dim shell
    Set shell = CreateObject("WScript.Shell")
    
    If IsEmpty(scope) Or scope = "" Then
        ' 设置进程级临时环境变量 (仅当前会话有效)
        shell.Environment("Process")(varName) = varValue
    Else
        ' 设置永久环境变量 (需要管理员权限)
        shell.Environment(scope)(varName) = varValue
    End If
    
    If Err.Number <> 0 Then
       ' SetEnvironmentVariable = "错误: " & Err.Description
        Err.Clear
    Else
       ' SetEnvironmentVariable = "设置成功"
    End If
End Function

' 获取环境变量函数
' 参数:
'   varName - 环境变量名
'   scope - 作用域 ("User","System","Process", 默认=Process)
Function GetEnvironmentVariable(varName, scope)
    On Error Resume Next
    Dim shell, value
    Set shell = CreateObject("WScript.Shell")
    
    If IsEmpty(scope) Or scope = "" Then scope = "Process"
    
    value = shell.Environment(scope)(varName)
    
    If Err.Number <> 0 Then
        'GetEnvironmentVariable = "错误: " & Err.Description
        Err.Clear
    ElseIf value = "" Then
       ' GetEnvironmentVariable = "变量不存在"
    Else
        GetEnvironmentVariable = value
    End If
End Function


' 设置注册表值函数
' 参数:
'   rootKey - 注册表根键 (如 "HKCU", "HKLM")
'   keyPath - 键路径 (如 "Software\MyApp")
'   valueName - 值名称
'   valueData - 要设置的值
'   valueType - 值类型 (默认为字符串, 可选: "REG_SZ", "REG_DWORD", "REG_BINARY")
Function SetRegistryValue(rootKey, keyPath, valueName, valueData, valueType)
    On Error Resume Next
    Dim shell, fullPath, regValue
    
    Set shell = CreateObject("WScript.Shell")
    
    ' 验证并转换根键
    Select Case UCase(rootKey)
        Case "HKCU": fullPath = "HKEY_CURRENT_USER\" & keyPath
        Case "HKLM": fullPath = "HKEY_LOCAL_MACHINE\" & keyPath
        Case "HKCR": fullPath = "HKEY_CLASSES_ROOT\" & keyPath
        Case "HKU":  fullPath = "HKEY_USERS\" & keyPath
        Case Else
            'SetRegistryValue = "错误: 无效的根键"
            Exit Function
    End Select
    
    ' 设置默认值类型
    If IsEmpty(valueType) Or valueType = "" Then valueType = "REG_SZ"
    
    ' 创建键路径 (如果不存在)
    shell.RegWrite fullPath & "\", "", "REG_SZ"
    
    ' 写入值
    shell.RegWrite fullPath & "\" & valueName, valueData, valueType
    
    If Err.Number <> 0 Then
        'SetRegistryValue = "错误: " & Err.Description
        Err.Clear
    Else
        'SetRegistryValue = "写入成功"
    End If
End Function

' 获取注册表值函数
' 参数:
'   rootKey - 注册表根键
'   keyPath - 键路径
'   valueName - 值名称
'   defaultValue - 可选，当值不存在时返回的默认值
Function GetRegistryValue(rootKey, keyPath, valueName, defaultValue)
    On Error Resume Next
    Dim shell, fullPath, regValue
    
    Set shell = CreateObject("WScript.Shell")
    
    ' 验证并转换根键
    Select Case UCase(rootKey)
        Case "HKCU": fullPath = "HKEY_CURRENT_USER\" & keyPath
        Case "HKLM": fullPath = "HKEY_LOCAL_MACHINE\" & keyPath
        Case "HKCR": fullPath = "HKEY_CLASSES_ROOT\" & keyPath
        Case "HKU":  fullPath = "HKEY_USERS\" & keyPath
        Case Else
            'GetRegistryValue = "错误: 无效的根键"
            Exit Function
    End Select
    
    ' 尝试读取值
    regValue = shell.RegRead(fullPath & "\" & valueName)
    
    If Err.Number <> 0 Then
        ' 值不存在时返回默认值
        If Not IsEmpty(defaultValue) Then
            GetRegistryValue = defaultValue
        Else
            'GetRegistryValue = "错误: 值不存在"
        End If
        Err.Clear
    Else
        GetRegistryValue = regValue
    End If
End Function