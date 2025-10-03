Class DictionaryEx
    Private dict
    Private skeyCaseSensitive
    
    ' 类初始化
    Private Sub Class_Initialize()
        Set dict = CreateObject("Scripting.Dictionary")
        skeyCaseSensitive = False ' 默认不区分大小写
    End Sub
    
    ' 类销毁
    Private Sub Class_Terminate()
        Set dict = Nothing
    End Sub
    
    ' ================ 基本操作 ================
    
    ' 添加键值对
    Public Sub Add(skey, value)
        If Not skeyCaseSensitive Then skey = LCase(skey)
        If dict.Exists(skey) Then
            Err.Raise 457, "DictionaryEx.Add", "该键已存在"
        Else
            dict.Add skey, value
        End If
    End Sub
    
    ' 获取值
    Public Property Get Item(skey)
        If Not skeyCaseSensitive Then skey = LCase(skey)
        If dict.Exists(skey) Then
            Item = dict.Item(skey)
        Else
            Err.Raise 5, "DictionaryEx.Item", "无效的键"
        End If
    End Property
    
    ' 设置值
    Public Property Let Item(skey, value)
        If Not skeyCaseSensitive Then skey = LCase(skey)
        dict.Item(skey) = value
    End Property
    
    ' 删除键值对
    Public Sub Remove(skey)
        If Not skeyCaseSensitive Then skey = LCase(skey)
        If dict.Exists(skey) Then
            dict.Remove skey
        Else
            Err.Raise 5, "DictionaryEx.Remove", "无效的键"
        End If
    End Sub
    
    ' 检查键是否存在
    Public Function Exists(skey)
        If Not skeyCaseSensitive Then skey = LCase(skey)
        Exists = dict.Exists(skey)
    End Function
    
    ' 清空字典
    Public Sub RemoveAll()
        dict.RemoveAll
    End Sub
    
    ' 获取键数量
    Public Property Get Count()
        Count = dict.Count
    End Property
    
    ' ================ 扩展功能 ================
    
    ' 设置键是否区分大小写(必须在添加元素前设置)
    Public Property Let CaseSensitive(value)
        If dict.Count > 0 Then
            Err.Raise 5, "DictionaryEx.CaseSensitive", "只能在字典为空时修改此属性"
        End If
        skeyCaseSensitive = value
    End Property
    
    ' 获取键是否区分大小写
    Public Property Get CaseSensitive()
        CaseSensitive = skeyCaseSensitive
    End Property
    
    ' 获取所有键
    Public Function keys()
        keys = dict.keys
    End Function
    
    ' 获取所有值
    Public Function Items()
        Items = dict.Items
    End Function
    
    ' 合并另一个字典
    Public Sub Merge(otherDict, overwrite)
        Dim skey
        For Each skey In otherDict.keys
            If overwrite Or Not dict.Exists(skey) Then
                dict.Item(skey) = otherDict.Item(skey)
            End If
        Next
    End Sub
    
    ' 克隆字典
    Public Function Clone()
        Dim newDict
        Set newDict = New DictionaryEx
        newDict.CaseSensitive = skeyCaseSensitive
        
        Dim skey
        For Each skey In dict.keys
            newDict.Add skey, dict.Item(skey)
        Next
        
        Set Clone = newDict
    End Function
    
    ' 转换为数组
    Public Function ToArray()
        Dim skeysArray, itemsArray, result()
        skeysArray = dict.keys
        itemsArray = dict.Items
        
        ReDim result(dict.Count - 1, 1)
        Dim i
        For i = 0 To dict.Count - 1
            result(i, 0) = skeysArray(i)
            result(i, 1) = itemsArray(i)
        Next
        
        ToArray = result
    End Function
    
    ' 从数组加载(二维数组，第一列为键，第二列为值)
    Public Sub FromArray(arr)
        Dim i
        For i = LBound(arr, 1) To UBound(arr, 1)
            dict.Item(arr(i, 0)) = arr(i, 1)
        Next
    End Sub

    ' 转换为JSON字符串
    Public Function ToJSON()
        Dim json, skey, first
        json = "{"
        first = True
        
        For Each skey In dict.keys
            If Not first Then json = json & ","
            first = False
            
            json = json & """" & EscapeJSON(skey) & """:"
            
            If IsObject(dict.Item(skey)) Then
                If TypeName(dict.Item(skey)) = "DictionaryEx" Then
                    json = json & dict.Item(skey).ToJSON()
                Else
                    json = json & """[object]"""
                End If
            ElseIf IsArray(dict.Item(skey)) Then
                json = json & ArrayToJSON(dict.Item(skey))
            ElseIf IsNull(dict.Item(skey)) Then
                json = json & "null"
            ElseIf IsNumeric(dict.Item(skey)) Then
                json = json & dict.Item(skey)
            Else
                json = json & """" & EscapeJSON(dict.Item(skey)) & """"
            End If
        Next
        
        json = json & "}"
        ToJSON = json
    End Function
    
    ' 从JSON字符串加载(简单实现)
    Public Sub FromJSON(jsonStr)
        ' 简单实现，仅处理基本JSON格式
        jsonStr = Trim(jsonStr)
        If Left(jsonStr, 1) <> "{" Or Right(jsonStr, 1) <> "}" Then
            Err.Raise 5, "DictionaryEx.FromJSON", "无效的JSON格式"
        End If
        
        ' 移除外层大括号
        jsonStr = Mid(jsonStr, 2, Len(jsonStr) - 2)
        
        ' 分割键值对
        Dim pairs, pair, skey, value
        pairs = Split(jsonStr, ",")
        
        For Each pair In pairs
            pair = Trim(pair)
            If pair <> "" Then
                ' 分割键和值
                Dim kv
                kv = Split(pair, ":")
                If UBound(kv) >= 1 Then
                    skey = Trim(kv(0))
                    value = Trim(kv(1))
                    
                    ' 移除键的引号
                    If Left(skey, 1) = """" And Right(skey, 1) = """" Then
                        skey = Mid(skey, 2, Len(skey) - 2)
                    End If
                    
                    ' 处理值
                    If Left(value, 1) = """" And Right(value, 1) = """" Then
                        value = Mid(value, 2, Len(value) - 2)
                    ElseIf LCase(value) = "null" Then
                        value = Null
                    ElseIf IsNumeric(value) Then
                        If InStr(value, ".") > 0 Then
                            value = CDbl(value)
                        Else
                            value = CLng(value)
                        End If
                    ElseIf Left(value, 1) = "{" And Right(value, 1) = "}" Then
                        Dim subDict
                        Set subDict = New DictionaryEx
                        subDict.FromJSON value
                        Set value = subDict
                    End If
                    
                    ' 添加到字典
                    dict.Item(skey) = value
                End If
            End If
        Next
    End Sub
    
    ' ================ 私有方法 ================
    
    Private Function EscapeJSON(str)
        Dim result
        result = Replace(str, "\", "\\")
        result = Replace(result, """", "\""")
        result = Replace(result, vbCr, "\r")
        result = Replace(result, vbLf, "\n")
        result = Replace(result, vbTab, "\t")
        EscapeJSON = result
    End Function
    
    Private Function ArrayToJSON(arr)
        Dim json, i, first
        json = "["
        first = True
        
        For i = LBound(arr) To UBound(arr)
            If Not first Then json = json & ","
            first = False
            
            If IsObject(arr(i)) Then
                If TypeName(arr(i)) = "DictionaryEx" Then
                    json = json & arr(i).ToJSON()
                Else
                    json = json & """[object]"""
                End If
            ElseIf IsArray(arr(i)) Then
                json = json & ArrayToJSON(arr(i))
            ElseIf IsNull(arr(i)) Then
                json = json & "null"
            ElseIf IsNumeric(arr(i)) Then
                json = json & arr(i)
            Else
                json = json & """" & EscapeJSON(arr(i)) & """"
            End If
        Next
        
        json = json & "]"
        ArrayToJSON = json
    End Function
End Class