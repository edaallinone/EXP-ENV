Class ClipboardHelper
    Private fso
    Private shell
    Private useFM20
    
    ' 类初始化
    Private Sub Class_Initialize()
        Set fso = CreateObject("Scripting.FileSystemObject")
        Set shell = CreateObject("WScript.Shell")
        useFM20 = CheckFM20Available()
    End Sub
    
    ' 类销毁
    Private Sub Class_Terminate()
        Set fso = Nothing
        Set shell = Nothing
    End Sub
    
    ' ================ 私有方法 ================
    
    ' 检查FM20(Forms.Form)是否可用
    Private Function CheckFM20Available()
        On Error Resume Next
        Dim testForm
        Set testForm = CreateObject("Forms.Form.1")
        CheckFM20Available = (Err.Number = 0)
        On Error GoTo 0
    End Function
    
    ' ================ 剪贴板写入 ================
    
    ' 设置剪贴板文本(FM20方案)
    Public Sub SetText_FM20(text)
        If Not useFM20 Then
            Err.Raise vbObjectError + 1, "ClipboardHelper", "Forms.Form.1不可用，请使用其他方案"
            Exit Sub
        End If
        
        On Error Resume Next
        Dim Form, TextBox
        Set Form = CreateObject("Forms.Form.1") 
        Set TextBox = Form.Controls.Add("Forms.TextBox.1").Object 
        TextBox.MultiLine = True 
        TextBox.Text = text
        TextBox.SelStart = 0 
        TextBox.SelLength = Len(text)
        TextBox.Copy
        If Err.Number <> 0 Then
            Err.Raise vbObjectError + 2, "ClipboardHelper", "设置剪贴板失败: " & Err.Description
        End If
        On Error GoTo 0
    End Sub
    
    ' 设置剪贴板文本(MSHTA方案)
    Public Sub SetText_MSHTA(text)
        On Error Resume Next
        ' 转义特殊字符
        text = Replace(text, """", """""")
        text = Replace(text, "&", "&amp;")
        text = Replace(text, "<", "&lt;")
        text = Replace(text, ">", "&gt;")
        
        shell.Run "mshta vbscript:ClipboardData.SetData(""text"",""" & text & """)(close)", 0, True
        If Err.Number <> 0 Then
            Err.Raise vbObjectError + 3, "ClipboardHelper", "MSHTA方案设置剪贴板失败: " & Err.Description
        End If
        On Error GoTo 0
    End Sub
    
    ' 自动选择最佳方案设置剪贴板
    Public Sub SetText(text)
        If useFM20 Then
            SetText_FM20 text
        Else
            SetText_MSHTA text
        End If
    End Sub
    
    ' ================ 剪贴板读取 ================
    
    ' 获取剪贴板文本(FM20方案)
    Public Function GetText_FM20()
        If Not useFM20 Then
            Err.Raise vbObjectError + 1, "ClipboardHelper", "Forms.Form.1不可用，请使用其他方案"
            Exit Function
        End If
        
        On Error Resume Next
        Dim Form, TextBox, result
        Set Form = CreateObject("Forms.Form.1")
        Set TextBox = Form.Controls.Add("Forms.TextBox.1").Object
        TextBox.MultiLine = True
        result = ""
        
        If TextBox.CanPaste Then
            TextBox.Paste
            result = TextBox.Text
        End If
        
        If Err.Number <> 0 Then
            Err.Raise vbObjectError + 4, "ClipboardHelper", "获取剪贴板失败: " & Err.Description
        End If
        
        GetText_FM20 = result
        On Error GoTo 0
    End Function
    
    ' 获取剪贴板文本(HTML方案)
    Public Function GetText_HTML()
        On Error Resume Next
        Dim objHTML, result
        Set objHTML = CreateObject("htmlfile")
        result = ""
        
        ' 尝试访问剪贴板
        result = objHTML.ParentWindow.ClipboardData.GetData("text")
        
        If Err.Number <> 0 Then
            Err.Raise vbObjectError + 5, "ClipboardHelper", "HTML方案获取剪贴板失败: " & Err.Description
        End If
        
        GetText_HTML = result
        On Error GoTo 0
    End Function
    
    ' 自动选择最佳方案获取剪贴板内容
    Public Function GetText()
        If useFM20 Then
            GetText = GetText_FM20()
        Else
            GetText = GetText_HTML()
        End If
    End Function
    
    ' ================ 实用方法 ================
    
    ' 清空剪贴板
    Public Sub Clear()
        If useFM20 Then
            SetText_FM20 ""
        Else
            SetText_MSHTA ""
        End If
    End Sub
    
    ' 检查剪贴板中是否有文本
    Public Function HasText()
        On Error Resume Next
        Dim content
        content = GetText()
        HasText = (Len(content) > 0) And (Err.Number = 0)
        On Error GoTo 0
    End Function
    
    ' 获取剪贴板内容长度
    Public Function GetTextLength()
        On Error Resume Next
        Dim content
        content = GetText()
        If Err.Number = 0 Then
            GetTextLength = Len(content)
        Else
            GetTextLength = 0
        End If
        On Error GoTo 0
    End Function
    
    ' 检查FM20是否可用
    Public Property Get FM20Available()
        FM20Available = useFM20
    End Property
End Class