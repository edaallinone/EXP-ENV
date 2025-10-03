Class StringEx
Private value

' 类初始化
Private Sub Class_Initialize()
value = ""
End Sub

' 类销毁
Private Sub Class_Terminate()
value = ""
End Sub

' ================ 基本属性 ================

' 设置/获取字符串值
Public Property Let SetValue(str)
value = CStr(str)
End Property

Public Property Get GetValue()
GetValue = value
End Property

' 获取字符串长度
Public Property Get Length()
Length = Len(value)
End Property

' ================ 基本操作 ================

' 转换为大写
Public Function ToUpper()
ToUpper = UCase(value)
End Function

' 转换为小写
Public Function ToLower()
ToLower = LCase(value)
End Function

' 转换为首字母大写
Public Function ToTitleCase()
	If Len(value) = 0 Then
		ToTitleCase = ""
	Else
		ToTitleCase = UCase(left(TrimStr(),1)) & LCase(right(TrimStr(),len(TrimStr())-1))		
	End If
	
End Function

' 去除两端空格
Public Function TrimStr()
TrimStr = Trim(value)
End Function

' 去除左端空格
Public Function TrimLeft()
TrimLeft = LTrim(value)
End Function

' 去除右端空格
Public Function TrimRight()
TrimRight = RTrim(value)
End Function

' 反转字符串
Public Function ReverseStr()
	Dim i, result
	result = ""
	For i = Len(value) To 1 Step -1
		result = result & Mid(value, i, 1)
	Next
	ReverseStr = result
End Function

' ================ 查找与替换 ================

' 查找子字符串位置
Public Function IndexOf(substr, start)
If IsNull(start) Then start = 1
IndexOf = InStr(start, value, substr)
End Function

' 查找最后出现的位置
Public Function LastIndexOf(substr)
Dim i, pos
pos = 0
i = 1
Do While True
found = InStr(i, value, substr)
If found = 0 Then Exit Do
pos = found
i = found + 1
Loop
LastIndexOf = pos
End Function

' 是否包含子字符串
Public Function Contains(substr)
Contains = (InStr(value, substr) > 0)
End Function

' 是否以指定字符串开头
Public Function StartsWith(substr)
StartsWith = (left(value,Len(substr)) = substr)
End Function

' 是否以指定字符串结尾
Public Function EndsWith(substr)
EndsWith = (Right(value, Len(substr)) = substr)
End Function

' 替换字符串
Public Function ReplaceStr(substr, replacement)
	ReplaceStr = replace(value, substr, replacement)
End Function

' ================ 分割与连接 ================

' 分割字符串
Public Function Split(delimiter, limit, compare)
If IsNull(delimiter) Then delimiter = " "
If IsNull(limit) Then limit = -1
If IsNull(compare) Then compare = 0

Split = Split(value, delimiter, limit, compare)
End Function

' 连接字符串数组
Public Function Join(array, delimiter)
If IsNull(delimiter) Then delimiter = " "
Join = Join(array, delimiter)
End Function

' ================ 子字符串操作 ================

' 获取子字符串
Public Function Substring(start, length)
If IsNull(length) Then
Substring = Mid(value, start)
Else
Substring = Mid(value, start, length)
End If
End Function

' ================ 类型转换与验证 ================

' 转换为布尔值
Public Function ToBoolean()
Dim lowerVal
lowerVal = LCase(value)
If lowerVal = "true" Or lowerVal = "1" Or lowerVal = "yes" Then
ToBoolean = True
ElseIf lowerVal = "false" Or lowerVal = "0" Or lowerVal = "no" Then
ToBoolean = False
Else
Err.Raise 13, "StringEx.ToBoolean", "类型不匹配"
End If
End Function

' 转换为整数
Public Function ToInteger()
If IsNumeric(value) Then
ToInteger = CInt(value)
Else
Err.Raise 13, "StringEx.ToInteger", "类型不匹配"
End If
End Function

' 转换为长整数
Public Function ToLong()
If IsNumeric(value) Then
ToLong = CLng(value)
Else
Err.Raise 13, "StringEx.ToLong", "类型不匹配"
End If
End Function

' 转换为双精度浮点数
Public Function ToDouble()
If IsNumeric(value) Then
ToDouble = CDbl(value)
Else
Err.Raise 13, "StringEx.ToDouble", "类型不匹配"
End If
End Function

' 转换为日期
Public Function ToDate()
If IsDate(value) Then
ToDate = CDate(value)
Else
Err.Raise 13, "StringEx.ToDate", "类型不匹配"
End If
End Function

' 是否为数字
Public Function IsNumeric()
IsNumeric = IsNumeric(value)
End Function

' 是否为日期
Public Function IsDate()
IsDate = IsDate(value)
End Function

' 是否为空或空白
Public Function IsNullOrEmpty()
IsNullOrEmpty = (Len(value) = 0)
End Function

' 是否为空或仅包含空白
Public Function IsNullOrWhitespace()
IsNullOrWhitespace = (Len(Trim(value)) = 0)
End Function

' ================ 格式化与编码 ================

' 格式化字符串(简单实现)
Public Function Format(params)
Dim result, i
result = value

If IsArray(params) Then
For i = LBound(params) To UBound(params)
result = Replace(result, "{" & i & "}", params(i))
Next
ElseIf TypeName(params) = "Dictionary" Then
Dim key
For Each key In params.Keys
result = Replace(result, "{" & key & "}", params.Item(key))
Next
Else
result = Replace(result, "{0}", params)
End If

Format = result
End Function

' HTML编码
Public Function HtmlEncode()
Dim result
result = Replace(value, "&", "&amp;")
result = Replace(result, "<", "&lt;")
result = Replace(result, ">", "&gt;")
result = Replace(result, """", "&quot;")
result = Replace(result, "'", "&#39;")
HtmlEncode = result
End Function

' HTML解码
Public Function HtmlDecode()
Dim result
result = Replace(value, "&lt;", "<")
result = Replace(result, "&gt;", ">")
result = Replace(result, "&quot;", """")
result = Replace(result, "&#39;", "'")
result = Replace(result, "&amp;", "&")
HtmlDecode = result
End Function

' Base64编码
Public Function Base64Encode()
Dim xmlDoc, node
Set xmlDoc = CreateObject("MSXML2.DOMDocument")
Set node = xmlDoc.createElement("b64")

node.DataType = "bin.base64"
node.nodeTypedValue = StringToBinary(value)
Base64Encode = node.Text
End Function

' Base64解码
Public Function Base64Decode()
Dim xmlDoc, node
Set xmlDoc = CreateObject("MSXML2.DOMDocument")
Set node = xmlDoc.createElement("b64")

node.DataType = "bin.base64"
node.Text = value
Base64Decode = BinaryToString(node.nodeTypedValue)
End Function

' ================ 正则表达式 ================

' 是否匹配正则表达式
Public Function IsMatch(pattern, ignoreCase, globalMatch)
Dim regex, matches
Set regex = New RegExp

regex.Pattern = pattern
If Not IsNull(ignoreCase) Then regex.IgnoreCase = ignoreCase
If Not IsNull(globalMatch) Then regex.Global = globalMatch

IsMatch = regex.Test(value)
End Function

' 正则表达式匹配
Public Function Match(pattern, ignoreCase, globalMatch)
Dim regex, matches, result, i
Set regex = New RegExp

regex.Pattern = pattern
If Not IsNull(ignoreCase) Then regex.IgnoreCase = ignoreCase
If Not IsNull(globalMatch) Then regex.Global = globalMatch

Set matches = regex.Execute(value)
Set result = CreateObject("Scripting.Dictionary")

For i = 0 To matches.Count - 1
result.Add i, matches(i).Value
Next

Set Match = result
End Function

' 正则表达式替换
Public Function RegexReplace(pattern, replacement, ignoreCase, globalMatch)
Dim regex
Set regex = New RegExp

regex.Pattern = pattern
If Not IsNull(ignoreCase) Then regex.IgnoreCase = ignoreCase
If Not IsNull(globalMatch) Then regex.Global = globalMatch

RegexReplace = regex.Replace(value, replacement)
End Function

' ================ 私有方法 ================

Private Function StringToBinary(str)
Dim stream
Set stream = CreateObject("ADODB.Stream")

stream.Type = 2 ' adTypeText
stream.Charset = "utf-8"
stream.Open
stream.WriteText str
stream.Position = 0

stream.Type = 1 ' adTypeBinary
stream.Position = 0

StringToBinary = stream.Read

stream.Close
End Function

Private Function BinaryToString(bin)
Dim stream
Set stream = CreateObject("ADODB.Stream")

stream.Type = 1 ' adTypeBinary
stream.Open
stream.Write bin
stream.Position = 0

stream.Type = 2 ' adTypeText
stream.Charset = "utf-8"

BinaryToString = stream.ReadText

stream.Close
End Function
End Class