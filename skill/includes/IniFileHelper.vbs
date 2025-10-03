Class IniFileHelper
	Private filePath
	Private fso

	' 类初始化
	Private Sub Class_Initialize()
		Set fso = CreateObject("Scripting.FileSystemObject")
		filePath = ""
	End Sub

	' 类销毁
	Private Sub Class_Terminate()
		Set fso = Nothing
	End Sub

	' ================ 基本操作 ================

	' 设置INI文件路径
	Public Property Let SetPath(path)
		filePath = path
	End Property

	' 获取INI文件路径
	Public Property Get GetPath()
		GetPath = filePath
	End Property

	' 检查INI文件是否存在
	Public Function Exists()
		Exists = fso.FileExists(filePath)
	End Function

	' 创建空的INI文件
	Public Sub Create()
		If Not Exists() Then
		fso.CreateTextFile(filePath).Close
		End If
	End Sub

	' ================ 读取操作 ================

	' 读取INI值
	Public Function ReadValue(section, key, defaultValue)
		On Error Resume Next
		Dim objShell
		Set objShell = CreateObject("WScript.Shell")

		ReadValue = objShell.RegRead("HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & _
		fso.GetBaseName(filePath) & "\" & section & "\" & key)

		If Err.Number <> 0 Then
		ReadValue = defaultValue
		Err.Clear
		End If

		Set objShell = Nothing
		On Error GoTo 0
	End Function

	' 读取整个节
	Public Function ReadSection(section)
		Dim objShell, values, keys, key, i
		Set objShell = CreateObject("WScript.Shell")
		Set values = CreateObject("Scripting.Dictionary")

		On Error Resume Next
		keys = objShell.RegRead("HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & _
		fso.GetBaseName(filePath) & "\" & section & "\")

		If Err.Number = 0 Then
		For i = 0 To UBound(keys)
		key = keys(i)
		values.Add key, ReadValue(section, key, "")
		Next
		End If

		Set ReadSection = values
		Set objShell = Nothing
		On Error GoTo 0
	End Function

	' 读取所有节名
	Public Function ReadSections()
		Dim objShell, sections, i
		Set objShell = CreateObject("WScript.Shell")
		Set sections = CreateObject("Scripting.Dictionary")

		On Error Resume Next
		sectionsArray = objShell.RegRead("HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & _
		fso.GetBaseName(filePath) & "\")

		If Err.Number = 0 Then
		For i = 0 To UBound(sectionsArray)
		sections.Add sectionsArray(i), sectionsArray(i)
		Next
		End If

		Set ReadSections = sections
		Set objShell = Nothing
		On Error GoTo 0
	End Function

	' ================ 写入操作 ================

	' 写入INI值
	Public Sub WriteValue(section, key, value)
		Dim objShell
		Set objShell = CreateObject("WScript.Shell")

		objShell.RegWrite "HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & _
		fso.GetBaseName(filePath) & "\" & section & "\" & key, value, "REG_SZ"

		Set objShell = Nothing
	End Sub

	' 删除INI值
	Public Sub DeleteValue(section, skey)
		Dim objShell
		Set objShell = CreateObject("WScript.Shell")

		On Error Resume Next
		objShell.RegDelete "HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & _
		fso.GetBaseName(filePath) & "\" & section & "\" & skey
		On Error GoTo 0

		Set objShell = Nothing
	End Sub

	' 删除整个节
	Public Sub DeleteSection(section)
		Dim objShell
		Set objShell = CreateObject("WScript.Shell")

		On Error Resume Next
		objShell.RegDelete "HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & _
		fso.GetBaseName(filePath) & "\" & section
		On Error GoTo 0

		Set objShell = Nothing
	End Sub

	' ================ 文件操作 ================

	' 从文件加载INI
	Public Sub LoadFromFile()
		If Not Exists() Then Exit Sub

		Dim objShell, file, line, currentSection, pos, key, value
		Set objShell = CreateObject("WScript.Shell")
		Set file = fso.OpenTextFile(filePath, 1)

		While Not file.AtEndOfStream
		line = Trim(file.ReadLine)

		' 处理节
		If Left(line, 1) = "[" And Right(line, 1) = "]" Then
		currentSection = Mid(line, 2, Len(line) - 2)
		' 处理键值对
		ElseIf InStr(line, "=") > 0 And currentSection <> "" Then
		pos = InStr(line, "=")
		key = Trim(Left(line, pos - 1))
		value = Trim(Mid(line, pos + 1))

		' 写入注册表
		objShell.RegWrite "HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & _
		fso.GetBaseName(filePath) & "\" & currentSection & "\" & key, value, "REG_SZ"
		End If
		Wend

		file.Close
		Set file = Nothing
		Set objShell = Nothing
	End Sub

	' 保存INI到文件
	Public Sub SaveToFile()
		Dim objShell, file, sections, section, keys, key, value
		Set objShell = CreateObject("WScript.Shell")
		Set file = fso.CreateTextFile(filePath, True)

		' 获取所有节
		On Error Resume Next
		sections = objShell.RegRead("HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & _
		fso.GetBaseName(filePath) & "\")

		If Err.Number = 0 Then
		For Each section In sections
		file.WriteLine "[" & section & "]"

		' 获取节下所有键
		keys = objShell.RegRead("HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & _
		fso.GetBaseName(filePath) & "\" & section & "\")

		For Each key In keys
		value = ReadValue(section, key, "")
		file.WriteLine key & "=" & value
		Next

		file.WriteLine ""
		Next
		End If

		file.Close
		Set file = Nothing
		Set objShell = Nothing
		On Error GoTo 0
	End Sub

	' ================ 实用方法 ================

	' 获取所有键值对
	Public Function GetAllValues()
		Dim sections, section, keys, key, allValues
		Set allValues = CreateObject("Scripting.Dictionary")
		Set sections = ReadSections()

		For Each section In sections.Keys
		Set keys = ReadSection(section)
		allValues.Add section, keys
		Next

		Set GetAllValues = allValues
	End Function

	' 检查节是否存在
	Public Function SectionExists(section)
		Dim objShell
		Set objShell = CreateObject("WScript.Shell")

		On Error Resume Next
		objShell.RegRead "HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & _
		fso.GetBaseName(filePath) & "\" & section & "\"
		SectionExists = (Err.Number = 0)
		On Error GoTo 0

		Set objShell = Nothing
	End Function

	' 检查键是否存在
	Public Function KeyExists(section, key)
		Dim objShell
		Set objShell = CreateObject("WScript.Shell")

		On Error Resume Next
		objShell.RegRead "HKEY_CURRENT_USER\Software\VB and VBA Program Settings\" & _
		fso.GetBaseName(filePath) & "\" & section & "\" & key
		KeyExists = (Err.Number = 0)
		On Error GoTo 0

		Set objShell = Nothing
	End Function
End Class