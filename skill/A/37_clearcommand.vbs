call SetRegistryValue("HKCU", "Software\MyApp", "EXP_Command", "", "REG_SZ")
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
