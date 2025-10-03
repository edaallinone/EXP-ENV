args=inputbox("value=?",args,"40")
Dim inputValue, resultMil
inputValue = trim(args)
If IsNumeric(inputValue) Then
	If CDbl(inputValue) > 0 Then
		resultMil = CDbl(inputValue) / 39.37007874  ' 精确转换系数[[24][27][29]]
		MsgBox FormatNumber(inputValue, 4) & " 密耳(mil) = " & vbCrLf & _
			   FormatNumber(resultMil, 4) & " 毫米(mm)" & vbCrLf & vbCrLf & _
			   "换算公式：mm = mil / 39.37007874", _
			   vbInformation, "转换结果"
	Else
		MsgBox "错误：请输入正数！", vbCritical, "输入非法"
	End If
ElseIf inputValue <> "" Then
	MsgBox "错误：非数字输入！", vbCritical, "输入非法"
End If