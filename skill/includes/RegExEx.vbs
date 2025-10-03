Class RegExEx
    Private oRegex
    Private oLastMatch
    Private oLastMatches
    
    ' 类初始化
    Private Sub Class_Initialize()
        Set oRegex = New RegExp
        oRegex.Global = True  ' 默认全局匹配
        oRegex.IgnoreCase = True  ' 默认忽略大小写
        Set oLastMatch = Nothing
        Set oLastMatches = Nothing
    End Sub
    
    ' 类销毁
    Private Sub Class_Terminate()
        Set oRegex = Nothing
        Set oLastMatch = Nothing
        Set oLastMatches = Nothing
    End Sub
    
    ' ================ 基本属性 ================
    
    ' 设置/获取正则表达式模式
    Public Property Let Pattern(strPattern)
        oRegex.Pattern = strPattern
    End Property
    
    Public Property Get Pattern()
        Pattern = oRegex.Pattern
    End Property
    
    ' 设置/获取是否全局匹配
    Public Property Let GlobalMatch(boolGlobal)
        oRegex.Global = boolGlobal
    End Property
    
    Public Property Get GlobalMatch()
        GlobalMatch = oRegex.Global
    End Property
    
    ' 设置/获取是否忽略大小写
    Public Property Let IgnoreCase(boolIgnore)
        oRegex.IgnoreCase = boolIgnore
    End Property
    
    Public Property Get IgnoreCase()
        IgnoreCase = oRegex.IgnoreCase
    End Property
    
    ' 获取最后一次匹配结果
    Public Property Get LastMatch()
        Set LastMatch = oLastMatch
    End Property
    
    ' 获取所有匹配结果
    Public Property Get LastMatches()
        Set LastMatches = oLastMatches
    End Property
    
    ' ================ 匹配方法 ================
    
    ' 测试字符串是否匹配
    Public Function Test(strText)
        Test = oRegex.Test(strText)
    End Function
    
    ' 执行匹配并返回是否成功
    Public Function Execute(strText)
        Set oLastMatches = oRegex.Execute(strText)
        If oLastMatches.Count > 0 Then
            Set oLastMatch = oLastMatches(0)
            Execute = True
        Else
            Set oLastMatch = Nothing
            Execute = False
        End If
    End Function
    
    ' 获取第一个匹配值
    Public Function Match(strText)
        If Execute(strText) Then
            Match = oLastMatch.Value
        Else
            Match = ""
        End If
    End Function
    
    ' 获取所有匹配值数组
    Public Function Matches(strText)
        Dim smatches, arrMatches(), i
        Set smatches = oRegex.Execute(strText)
        
        ReDim arrMatches(smatches.Count - 1)
        For i = 0 To smatches.Count - 1
            arrMatches(i) = smatches(i).Value
        Next
        
        Matches = arrMatches
    End Function
    
    ' ================ 替换方法 ================

    
    ' 使用回调函数替换
    Public Function ReplaceCallback(strText, callbackFunction)
        Dim matches, result, i
        Set matches = oRegex.Execute(strText)
        result = strText
        
        ' 从后往前替换，避免位置变化影响
        For i = matches.Count - 1 To 0 Step -1
            Dim match, replacement
            Set match = matches(i)
            replacement = GetRef(callbackFunction)(match.Value, match.SubMatches, match.FirstIndex, match.Length)
            
            result = Left(result, match.FirstIndex) & replacement & Mid(result, match.FirstIndex + match.Length + 1)
        Next
        
        ReplaceCallback = result
    End Function
    
    ' ================ 提取方法 ================
    
    ' 提取匹配组
    Public Function ExtractGroups(strText)
        Dim dict, match, i
        Set dict = CreateObject("Scripting.Dictionary")
        
        If Execute(strText) Then
            For i = 0 To oLastMatch.SubMatches.Count - 1
                dict.Add "$" & (i + 1), oLastMatch.SubMatches(i)
            Next
            dict.Add "$0", oLastMatch.Value
        End If
        
        Set ExtractGroups = dict
    End Function
    
    ' 提取命名组(需要模式中包含命名捕获组)
    Public Function ExtractNamedGroups(strText)
        Dim dict, match, subMatch
        Set dict = CreateObject("Scripting.Dictionary")
        
        If Execute(strText) Then
            For Each subMatch In oLastMatch.SubMatches
                If TypeName(subMatch) = "IMatch2" Then
                    dict.Add subMatch.Name, subMatch.Value
                End If
            Next
            dict.Add "FullMatch", oLastMatch.Value
        End If
        
        Set ExtractNamedGroups = dict
    End Function
    
    ' ================ 验证方法 ================
    
    ' 验证字符串是否符合模式
    Public Function Validate(strText)
        Validate = (Match(strText) = strText)
    End Function
    
    ' 验证是否为有效正则表达式
    Public Function IsValidPattern()
        On Error Resume Next
        Dim testRegex
        Set testRegex = New RegExp
        testRegex.Pattern = oRegex.Pattern
        IsValidPattern = (Err.Number = 0)
        On Error GoTo 0
    End Function
    
    ' ================ 实用方法 ================
    
    ' 转义正则特殊字符
    Public Function Escape(strText)
        Dim specialChars, i, char, result
        specialChars = Array("\", ".", "^", "$", "*", "+", "?", "(", ")", "[", "]", "{", "}", "|")
        result = strText

        For i = LBound(specialChars) To UBound(specialChars)
			on error resume next
            result = Replace(result, specialChars(i), "\" & specialChars(i))
        Next
        
        Escape = result
    End Function
    
    ' 获取匹配统计信息
    Public Function GetMatchStats(strText)
        Dim stats, matches
        Set stats = CreateObject("Scripting.Dictionary")
        Set matches = oRegex.Execute(strText)
        
        stats.Add "MatchCount", matches.Count
        If matches.Count > 0 Then
            stats.Add "FirstMatchPosition", matches(0).FirstIndex
            stats.Add "FirstMatchLength", matches(0).Length
        End If
        
        Set GetMatchStats = stats
    End Function
End Class