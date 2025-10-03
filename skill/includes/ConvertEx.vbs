Class ConvertEx
    Private localeId
    Private dateFormat
    Private numberFormat
    Private boolValues
    
    ' 类初始化
    Private Sub Class_Initialize()
        ' 默认使用系统区域设置
        localeId = GetLocale()
        dateFormat = "yyyy-mm-dd"
        numberFormat = "0.00"
        
        ' 布尔值识别设置
        Set boolValues = CreateObject("Scripting.Dictionary")
        boolValues.Add "true", True
        boolValues.Add "false", False
        boolValues.Add "yes", True
        boolValues.Add "no", False
        boolValues.Add "on", True
        boolValues.Add "off", False
        boolValues.Add "1", True
        boolValues.Add "0", False
        boolValues.Add "t", True
        boolValues.Add "f", False
        boolValues.Add "y", True
        boolValues.Add "n", False
    End Sub
    
    ' ================ 配置方法 ================
    
    ' 设置区域ID (LCID)
    Public Sub SetLocale(newLocaleId)
        localeId = newLocaleId
    End Sub
    
    ' 设置日期格式
    Public Sub SetDateFormat(format)
        dateFormat = format
    End Sub
    
    ' 设置数字格式
    Public Sub SetNumberFormat(format)
        numberFormat = format
    End Sub
    
    ' 添加自定义布尔值识别
    Public Sub AddBoolValue(value, boolResult)
        boolValues.Add LCase(value), boolResult
    End Sub
    
    ' ================ 转换方法 ================
    
    ' 转换为字符串
    Public Function ToString(value, format)
        On Error Resume Next
        
        If IsNull(value) Then
            ToString = ""
            Exit Function
        End If
        
        If IsEmpty(value) Then
            ToString = ""
            Exit Function
        End If
        
        If IsObject(value) Then
            If TypeName(value) = "Dictionary" Then
                ToString = DictionaryToString(value)
            ElseIf TypeName(value) = "Variant()" Then				
                ToString = ArrayToString(value)
            Else
                ToString = "[对象: " & TypeName(value) & "]"
            End If
            Exit Function
        End If
        
        If IsArray(value) Then
            ToString = ArrayToString(value)
            Exit Function
        End If
        
        If IsDate(value) Then
            Select Case dateFormat
				Case "yyyy-mm-dd"					
					ToString = Year(value) & "-" & Right("0" & Month(value), 2) & "-" & Right("0" & Day(value), 2)
				Case "mm/dd/yyyy"
					ToString = Month(value) & "/" & Day(value) & "/" & Year(value)
				Case Else
					ToString = CStr(value)
			End Select
			Exit Function
        End If
        
        If IsNumeric(value) Then
            If Not IsNull(format) Then
                ToString = FormatNumber(value, -1, -2, -2, -2) ' 使用系统默认格式
            Else
                Select Case numberFormat
                    Case "0.00"
                        ToString = FormatNumber(value, 2)
                    Case "0"
                        ToString = CLng(value)
                    Case Else
                        ToString = CStr(value)
                End Select
            End If
            Exit Function
        End If
        
        If VarType(value) = vbBoolean Then
            If value Then ToString = "True" Else ToString = "False"
            Exit Function
        End If
        
        ToString = CStr(value)
        
        On Error GoTo 0
    End Function
    
    ' 转换为整数
    Public Function ToInteger(value, defaultValue)
        On Error Resume Next
        
        If IsNull(value) Or IsEmpty(value) Then
            If Not IsNull(defaultValue) Then
                ToInteger = CInt(defaultValue)
            Else
                Err.Raise 13, "ConvertEx.ToInteger", "无法转换Null值为整数"
            End If
            Exit Function
        End If
        
        If IsNumeric(value) Then
            ToInteger = CInt(value)
        ElseIf IsBoolString(value) Then
            If ToBoolean(value) Then ToInteger = 1 Else ToInteger = 0
        Else
            If Not IsNull(defaultValue) Then
                ToInteger = CInt(defaultValue)
            Else
                Err.Raise 13, "ConvertEx.ToInteger", "类型不匹配: 无法转换为整数"
            End If
        End If
        
        On Error GoTo 0
    End Function
    
    ' 转换为长整数
    Public Function ToLong(value, defaultValue)
        On Error Resume Next
        
        If IsNull(value) Or IsEmpty(value) Then
            If Not IsNull(defaultValue) Then
                ToLong = CLng(defaultValue)
            Else
                Err.Raise 13, "ConvertEx.ToLong", "无法转换Null值为长整数"
            End If
            Exit Function
        End If
        
        If IsNumeric(value) Then
            ToLong = CLng(value)
        ElseIf IsBoolString(value) Then
            If ToBoolean(value) Then ToLong = 1 Else ToLong = 0
        Else
            If Not IsNull(defaultValue) Then
                ToLong = CLng(defaultValue)
            Else
                Err.Raise 13, "ConvertEx.ToLong", "类型不匹配: 无法转换为长整数"
            End If
        End If
        
        On Error GoTo 0
    End Function
    
    ' 转换为双精度浮点数
    Public Function ToDouble(value, defaultValue)
        On Error Resume Next
        
        If IsNull(value) Or IsEmpty(value) Then
            If Not IsNull(defaultValue) Then
                ToDouble = CDbl(defaultValue)
            Else
                Err.Raise 13, "ConvertEx.ToDouble", "无法转换Null值为双精度数"
            End If
            Exit Function
        End If
        
        If IsNumeric(value) Then
            ToDouble = CDbl(value)
        ElseIf IsBoolString(value) Then
            If ToBoolean(value) Then ToDouble = 1 Else ToDouble = 0
        Else
            If Not IsNull(defaultValue) Then
                ToDouble = CDbl(defaultValue)
            Else
                Err.Raise 13, "ConvertEx.ToDouble", "类型不匹配: 无法转换为双精度数"
            End If
        End If
        
        On Error GoTo 0
    End Function
    
    ' 转换为货币类型
    Public Function ToCurrency(value, defaultValue)
        On Error Resume Next
        
        If IsNull(value) Or IsEmpty(value) Then
            If Not IsNull(defaultValue) Then
                ToCurrency = CCur(defaultValue)
            Else
                Err.Raise 13, "ConvertEx.ToCurrency", "无法转换Null值为货币值"
            End If
            Exit Function
        End If
        
        If IsNumeric(value) Then
            ToCurrency = CCur(value)
        ElseIf IsBoolString(value) Then
            If ToBoolean(value) Then ToCurrency = 1 Else ToCurrency = 0
        Else
            If Not IsNull(defaultValue) Then
                ToCurrency = CCur(defaultValue)
            Else
                Err.Raise 13, "ConvertEx.ToCurrency", "类型不匹配: 无法转换为货币值"
            End If
        End If
        
        On Error GoTo 0
    End Function
    
    ' 转换为日期
    Public Function ToDate(value, defaultValue)
        On Error Resume Next
        
        If IsNull(value) Or IsEmpty(value) Then
            If Not IsNull(defaultValue) Then
                ToDate = CDate(defaultValue)
            Else
                'Err.Raise 13, "ConvertEx.ToDate", "无法转换Null值为日期"
				if dateFormat<>"" then
					defaultValue = dateFormat
					ToDate = CDate(defaultValue)
				end if
            End If
            Exit Function
        End If
        
        If IsDate(value) Then
            ToDate = CDate(value)
        ElseIf IsNumeric(value) Then
            ' 处理Excel日期序列号
            If value > 0 And value < 2958466 Then ' Excel日期范围
                ToDate = CDate(value - 2) ' 调整Excel到VBScript的日期基数差异
            Else
                If Not IsNull(defaultValue) Then
                    ToDate = CDate(defaultValue)
                Else
                    Err.Raise 13, "ConvertEx.ToDate", "类型不匹配: 无法转换为日期"
                End If
            End If
        Else
            Dim tempDate
            tempDate = ParseDateString(value)
            If IsDate(tempDate) Then
                ToDate = CDate(tempDate)
            Else
                If Not IsNull(defaultValue) Then
                    ToDate = CDate(defaultValue)
                Else
                    Err.Raise 13, "ConvertEx.ToDate", "类型不匹配: 无法转换为日期"
                End If
            End If
        End If
        
        On Error GoTo 0
    End Function
    
    ' 转换为布尔值
    Public Function ToBoolean(value, defaultValue)
        On Error Resume Next
        
        If IsNull(value) Or IsEmpty(value) Then
            If Not IsNull(defaultValue) Then
                ToBoolean = CBool(defaultValue)
            Else
                Err.Raise 13, "ConvertEx.ToBoolean", "无法转换Null值为布尔值"
            End If
            Exit Function
        End If
        
        If VarType(value) = vbBoolean Then
            ToBoolean = CBool(value)
            Exit Function
        End If
        
        If IsNumeric(value) Then
            ToBoolean = (value <> 0)
            Exit Function
        End If
        
        Dim strValue
        strValue = LCase(Trim(CStr(value)))
        
        If boolValues.Exists(strValue) Then
            ToBoolean = boolValues(strValue)
        Else
            If Not IsNull(defaultValue) Then
                ToBoolean = CBool(defaultValue)
            Else
                Err.Raise 13, "ConvertEx.ToBoolean", "类型不匹配: 无法转换为布尔值"
            End If
        End If
        
        On Error GoTo 0
    End Function
    
    ' 转换为字节数组
    Public Function ToByteArray(value, encoding)
        On Error Resume Next
        
        If IsNull(encoding) Then encoding = "utf-8"
        
        Dim stream
        Set stream = CreateObject("ADODB.Stream")
        stream.Type = 2 ' adTypeText
        stream.Charset = encoding
        stream.Open
        stream.WriteText value
        stream.Position = 0
        
        stream.Type = 1 ' adTypeBinary
        stream.Position = 0
        
        ToByteArray = stream.Read
        
        stream.Close
        Set stream = Nothing
        
        On Error GoTo 0
    End Function
    
    ' 从字节数组转换为字符串
    Public Function FromByteArray(byteArray, encoding)
        On Error Resume Next
        
        If IsNull(encoding) Then encoding = "utf-8"
        
        Dim stream
        Set stream = CreateObject("ADODB.Stream")
        stream.Type = 1 ' adTypeBinary
        stream.Open
        stream.Write byteArray
        stream.Position = 0
        
        stream.Type = 2 ' adTypeText
        stream.Charset = encoding
        
        FromByteArray = stream.ReadText
        
        stream.Close
        Set stream = Nothing
        
        On Error GoTo 0
    End Function
    
    ' ================ 私有方法 ================
    
    ' 检查是否为布尔字符串
    Private Function IsBoolString(value)
        If VarType(value) = vbBoolean Then
            IsBoolString = True
            Exit Function
        End If
        
        Dim strValue
        strValue = LCase(Trim(CStr(value)))
        IsBoolString = boolValues.Exists(strValue)
    End Function
    
    ' 解析日期字符串
    Private Function ParseDateString(dateStr)
        Dim regex, matches, year, month, day
        Set regex = New RegExp
        
        ' 尝试匹配 yyyy-mm-dd
        regex.Pattern = "^\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})\s*$"
        Set matches = regex.Execute(dateStr)
        If matches.Count > 0 Then
            year = matches(0).SubMatches(0)
            month = matches(0).SubMatches(1)
            day = matches(0).SubMatches(2)
            ParseDateString = year & "-" & month & "-" & day
            Exit Function
        End If
        
        ' 尝试匹配 mm/dd/yyyy
        regex.Pattern = "^\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})\s*$"
        Set matches = regex.Execute(dateStr)
        If matches.Count > 0 Then
            month = matches(0).SubMatches(0)
            day = matches(0).SubMatches(1)
            year = matches(0).SubMatches(2)
            ParseDateString = year & "-" & month & "-" & day
            Exit Function
        End If
        
        ' 尝试匹配 dd-mm-yyyy
        regex.Pattern = "^\s*(\d{1,2})[-/](\d{1,2})[-/](\d{4})\s*$"
        Set matches = regex.Execute(dateStr)
        If matches.Count > 0 Then
            day = matches(0).SubMatches(0)
            month = matches(0).SubMatches(1)
            year = matches(0).SubMatches(2)
            ParseDateString = year & "-" & month & "-" & day
            Exit Function
        End If
        
        ' 默认尝试系统解析
        ParseDateString = dateStr
    End Function
    
    ' 字典转字符串
    Private Function DictionaryToString(dict)
        Dim skey, result
        result = "{"
        
        For Each skey In dict.Keys
            If Len(result) > 1 Then result = result & ", "
            result = result & """" & skey & """: """ & dict.item(skey) & """"
        Next
        
        DictionaryToString = result & "}"
    End Function
    
    ' 数组转字符串
    Private Function ArrayToString(arr)
        Dim i, result
        result = "["
        
        For i = LBound(arr) To UBound(arr)
            If i > LBound(arr) Then result = result & ", "
            result = result & """" & arr(i) & """"
        Next
        
        ArrayToString = result & "]"
    End Function
End Class