Class ExcelHelper
	Private xlApp
	Private xlBook
	Private xlSheet

	' 类初始化
	Private Sub Class_Initialize()
		Set xlApp = CreateObject("Excel.Application")
		xlApp.Visible = False ' 默认不显示Excel界面
		Set xlBook = Nothing
		Set xlSheet = Nothing
	End Sub

	' 类销毁
	Private Sub Class_Terminate()
		CloseWorkbook
		If Not xlApp Is Nothing Then
		xlApp.Quit
		Set xlApp = Nothing
		End If
	End Sub

' ================ 工作簿操作 ================

	' 创建新工作簿
	Public Sub CreateNewWorkbook()
		Set xlBook = xlApp.Workbooks.Add
		Set xlSheet = xlBook.ActiveSheet
	End Sub

	' 打开现有工作簿
	Public Sub OpenWorkbook(filePath)
		Set xlBook = xlApp.Workbooks.Open(filePath)
		Set xlSheet = xlBook.ActiveSheet
	End Sub

	' 保存工作簿
	Public Sub SaveWorkbook(filePath)
		If IsMissing(filePath) Then
		If xlBook.Path = "" Then
		Err.Raise vbObjectError + 1, "ExcelHelper", "未指定保存路径且工作簿未保存过"
		Else
		xlBook.Save
		End If
		Else
		xlBook.SaveAs filePath
		End If
	End Sub

	' 关闭工作簿
	Public Sub CloseWorkbook()
		If Not xlBook Is Nothing Then
		xlBook.Close False
		Set xlBook = Nothing
		Set xlSheet = Nothing
		End If
	End Sub

	' ================ 工作表操作 ================

	' 获取工作表数量
	Public Function GetSheetCount()
		GetSheetCount = xlBook.Worksheets.Count
	End Function

	' 获取所有工作表名称
	Public Function GetAllSheetNames()
		Dim names(), i
		ReDim names(GetSheetCount() - 1)

		For i = 1 To GetSheetCount()
		names(i - 1) = xlBook.Worksheets(i).Name
		Next

		GetAllSheetNames = names
	End Function

	' 选择工作表
	Public Sub SelectSheet(sheetNameOrIndex)
		If VarType(sheetNameOrIndex) = vbString Then
		Set xlSheet = xlBook.Worksheets(sheetNameOrIndex)
		Else
		Set xlSheet = xlBook.Worksheets(sheetNameOrIndex)
		End If
	End Sub

	' 添加新工作表
	Public Sub AddSheet(sheetName)
		Set xlSheet = xlBook.Worksheets.Add(, xlBook.Worksheets(xlBook.Worksheets.Count))
		xlSheet.Name = sheetName
	End Sub

	' 删除工作表
	Public Sub DeleteSheet(sheetNameOrIndex)
		If VarType(sheetNameOrIndex) = vbString Then
		xlBook.Worksheets(sheetNameOrIndex).Delete
		Else
		xlBook.Worksheets(sheetNameOrIndex).Delete
		End If
	End Sub

	' ================ 单元格操作 ================

	' 获取单元格值
	Public Function GetCellValue(row, col)
		If VarType(col) = vbString Then
		GetCellValue = xlSheet.Range(col & row).Value
		Else
		GetCellValue = xlSheet.Cells(row, col).Value
		End If
	End Function

	' 设置单元格值
	Public Sub SetCellValue(row, col, value)
		If VarType(col) = vbString Then
		xlSheet.Range(col & row).Value = value
		Else
		xlSheet.Cells(row, col).Value = value
		End If
	End Sub

	' 获取区域值
	Public Function GetRangeValues(startRow, startCol, endRow, endCol)
		Dim rangeObj, values(), i, j
		If VarType(startCol) = vbString And VarType(endCol) = vbString Then
		Set rangeObj = xlSheet.Range(startCol & startRow & ":" & endCol & endRow)
		Else
		Set rangeObj = xlSheet.Range(xlSheet.Cells(startRow, startCol), xlSheet.Cells(endRow, endCol))
		End If

		ReDim values(rangeObj.Rows.Count - 1, rangeObj.Columns.Count - 1)

		For i = 1 To rangeObj.Rows.Count
		For j = 1 To rangeObj.Columns.Count
		values(i - 1, j - 1) = rangeObj.Cells(i, j).Value
		Next
		Next

		GetRangeValues = values
	End Function

	' 设置区域值
	Public Sub SetRangeValues(startRow, startCol, values)
		Dim i, j, rangeObj
		If VarType(startCol) = vbString Then
		Set rangeObj = xlSheet.Range(startCol & startRow)
		Else
		Set rangeObj = xlSheet.Cells(startRow, startCol)
		End If

		rangeObj.Resize(UBound(values, 1) + 1, UBound(values, 2) + 1).Value = values
		End Sub

		' 获取使用的区域
		Public Function GetUsedRange()
		Dim usedRange, result(), i, j
		Set usedRange = xlSheet.UsedRange

		ReDim result(usedRange.Rows.Count - 1, usedRange.Columns.Count - 1)

		For i = 1 To usedRange.Rows.Count
		For j = 1 To usedRange.Columns.Count
		result(i - 1, j - 1) = usedRange.Cells(i, j).Value
		Next
		Next

		GetUsedRange = result
	End Function

	' ================ 格式设置 ================

	' 设置单元格字体
	'bold : boolen
	'italic: boolen
	Public Sub SetFont(row, col, fontName, size, bold,italic)
		Dim cell
		If VarType(col) = vbString Then
		Set cell = xlSheet.Range(col & row)
		Else
		Set cell = xlSheet.Cells(row, col)
		End If

		With cell.Font
		.Name = fontName
		.Size = size
		.Bold = bold
		.Italic = italic
		End With
	End Sub

	' 设置单元格颜色
	Public Sub SetCellColor(row, col, colorIndex)
		Dim cell
		If VarType(col) = vbString Then
		Set cell = xlSheet.Range(col & row)
		Else
		Set cell = xlSheet.Cells(row, col)
		End If

		cell.Interior.ColorIndex = colorIndex
	End Sub

	' 设置列宽
	Public Sub SetColumnWidth(col, width)
		If VarType(col) = vbString Then
		xlSheet.Columns(col & ":" & col).ColumnWidth = width
		Else
		xlSheet.Columns(col).ColumnWidth = width
		End If
	End Sub

	' 设置行高
	Public Sub SetRowHeight(row, height)
		xlSheet.Rows(row & ":" & row).RowHeight = height
	End Sub

	' ================ 其他功能 ================

	' 显示/隐藏Excel
	Public Sub SetVisible(visible)
		xlApp.Visible = visible
	End Sub

	' 运行Excel宏
	Public Sub RunMacro(macroName)
		xlApp.Run macroName
	End Sub

	' 保护工作表
	Public Sub ProtectSheet(password)
		xlSheet.Protect password
	End Sub

	' 取消保护工作表
	Public Sub UnprotectSheet(password)
		xlSheet.Unprotect password
	End Sub

	' 获取最后使用的行号
	Public Function GetLastUsedRow()
		GetLastUsedRow = xlSheet.UsedRange.Rows(xlSheet.UsedRange.Rows.Count).Row
	End Function

	' 获取最后使用的列号
	Public Function GetLastUsedColumn()
		GetLastUsedColumn = xlSheet.UsedRange.Columns(xlSheet.UsedRange.Columns.Count).Column
	End Function
End Class