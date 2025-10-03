Class JSONHelper
	Private sc
	Private xmlDoc

	' 类初始化
	Private Sub Class_Initialize()
		On Error Resume Next
		' 尝试使用ScriptControl（需要管理员权限）
		Set sc = CreateObject("ScriptControl")
		sc.Language = "JScript"

		If Err.Number <> 0 Then
		' 如果ScriptControl不可用，使用XML DOM作为备用方案
		Set xmlDoc = CreateObject("MSXML2.DOMDocument")
		xmlDoc.async = False
		Set sc = Nothing
		Err.Clear
		End If
		On Error GoTo 0
	End Sub

	' 类销毁
	Private Sub Class_Terminate()
		Set sc = Nothing
		Set xmlDoc = Nothing
	End Sub

	' ================ JSON解析 ================

	' 解析JSON字符串为对象
	Public Function Parse(jsonString)
		If Not sc Is Nothing Then
			' 使用JScript解析
			'msgbox "使用JScript解析"
			sc.AddCode "function parseJson(json) { return eval('(' + json + ')'); }"
			Set Parse = sc.Run("parseJson", jsonString)
		Else
			' 使用XML DOM解析（简化版，仅支持简单JSON）
			'msgbox "xml"
			Set Parse = ParseJsonWithXml(jsonString)
		End If
	End Function

	' 使用XML DOM解析JSON（备用方法）
	Private Function ParseJsonWithXml(jsonString)
		Dim result, key, value, pairs, pair
		Set result = CreateObject("Scripting.Dictionary")

		' 移除花括号
		jsonString = Trim(jsonString)
		If Left(jsonString, 1) = "{" Then jsonString = Mid(jsonString, 2)
		If Right(jsonString, 1) = "}" Then jsonString = Left(jsonString, Len(jsonString) - 1)

		' 分割键值对
		pairs = Split(jsonString, ",")

		For Each pair In pairs
			' 分割键和值
			skey = Split(pair, ":")(0)
			value = Split(pair, ":")(1)
			
			'msgbox skey & "," & value
			' 清理键和值
			skey = Replace(skey, """", "")
			skey = Trim(skey)

			value = Trim(value)
			If Left(value, 1) = """" And Right(value, 1) = """" Then
				value = Mid(value, 2, Len(value) - 2)
			End If

			' 添加到字典
			result.Add skey, value
		Next

		Set ParseJsonWithXml = result
	End Function

	' ================ JSON生成 ================

	' 将对象转换为JSON字符串
	Public Function Stringify(obj)
		If Not sc Is Nothing Then
		' 使用JScript生成JSON
		sc.AddCode "function stringifyJson(obj) { var res = []; for(var k in obj) { res.push('""' + k + '"":' + (typeof obj[k] === 'object' ? stringifyJson(obj[k]) : (typeof obj[k] === 'string' ? '""' + obj[k] + '""' : obj[k]))); } return '{' + res.join(',') + '}'; }"
		Stringify = sc.Run("stringifyJson", obj)
		Else
		' 使用VBScript生成JSON（简化版）
		Stringify = StringifyWithVbs(obj)
		End If
	End Function

	' 使用VBScript生成JSON（备用方法）
	Private Function StringifyWithVbs(obj)
		Dim json, key, value
		json = "{"

		If TypeName(obj) = "Dictionary" Then
		For Each key In obj.Keys
		If Len(json) > 1 Then json = json & ","

		value = obj(key)
		Select Case VarType(value)
		Case vbString
		json = json & """" & key & """:""" & EscapeJsonString(value) & """"
		Case vbObject
		If TypeName(value) = "Dictionary" Then
		json = json & """" & key & """:" & StringifyWithVbs(value)
		Else
		json = json & """" & key & """:null"
		End If
		Case vbBoolean
		json = json & """" & key & """:" & LCase(value)
		Case vbNull
		json = json & """" & key & """:null"
		Case Else ' 数字
		json = json & """" & key & """:" & value
		End Select
		Next
		End If

		StringifyWithVbs = json & "}"
	End Function

	' 转义JSON字符串中的特殊字符
	Private Function EscapeJsonString(str)
		str = Replace(str, "\", "\\")
		str = Replace(str, """", "\""")
		str = Replace(str, vbCr, "\r")
		str = Replace(str, vbLf, "\n")
		str = Replace(str, vbTab, "\t")
		EscapeJsonString = str
	End Function

	' ================ JSON查询 ================

	' 获取JSON值（支持点表示法）
	Public Function GetValue(jsonObj, path)
		Dim keys, current, i
		keys = Split(path, ".")
		Set current = jsonObj

		For i = 0 To UBound(keys)
		If TypeName(current) = "Dictionary" Then
		If current.Exists(keys(i)) Then
		Set current = current(keys(i))
		Else
		GetValue = Null
		Exit Function
		End If
		Else
		GetValue = Null
		Exit Function
		End If
		Next

		If IsObject(current) Then
		Set GetValue = current
		Else
		GetValue = current
		End If
	End Function

	' 设置JSON值（支持点表示法）
	Public Sub SetValue(jsonObj, path, value)
		Dim keys, current, i, key
		keys = Split(path, ".")
		Set current = jsonObj

		For i = 0 To UBound(keys) - 1
		key = keys(i)
		If Not current.Exists(key) Then
		current.Add key, CreateObject("Scripting.Dictionary")
		End If
		Set current = current(key)
		Next

		key = keys(UBound(keys))
		If current.Exists(key) Then
		current(key) = value
		Else
		current.Add key, value
		End If
	End Sub

	' ================ 实用方法 ================


	' 创建JSON数组
	Public Function CreateArray()
		Dim arr
		Set arr = CreateObject("Scripting.Dictionary")
		arr.CompareMode = 1 ' 文本比较
		arr.Add "_isArray", True
		Set CreateArray = arr
	End Function

	' 添加元素到JSON数组
	Public Sub AddToArray(jsonArray, value)
		If Not jsonArray.Exists("_isArray") Then
		Err.Raise vbObjectError + 1, "JSONHelper", "参数不是JSON数组"
		End If

		Dim index
		index = jsonArray.Count - 1 ' 减去_isArray项
		jsonArray.Add CStr(index), value
	End Sub

	' 获取JSON数组长度
	Public Function GetArrayLength(jsonArray)
		If Not jsonArray.Exists("_isArray") Then
		Err.Raise vbObjectError + 1, "JSONHelper", "参数不是JSON数组"
		End If

		GetArrayLength = jsonArray.Count - 1 ' 减去_isArray项
	End Function

	' 验证JSON字符串是否有效
	Public Function IsValidJson(jsonString)
		On Error Resume Next
		Dim testObj
		Set testObj = Parse(jsonString)
		IsValidJson = (Err.Number = 0) And Not IsEmpty(testObj)
		On Error GoTo 0
	End Function
End Class