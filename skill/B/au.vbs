'##################################################
'###  Top Level (Get root Path from system env)
'##################################################
function GetEnv(envVarName)
	On Error Resume Next
	' 创建Shell对象并获取值
	Set WshShell = CreateObject("WScript.Shell")
	envValue = WshShell.Environment("PROCESS")(envVarName) ' 优先查找进程级变量

	' 如果未找到则尝试系统级变量
	If Err.Number <> 0 Or envValue = "" Then
		Err.Clear
		envValue = WshShell.Environment("SYSTEM")(envVarName)
	End If

	' 如果仍未找到则尝试用户级变量
	If Err.Number <> 0 Or envValue = "" Then
		Err.Clear
		envValue = WshShell.Environment("USER")(envVarName)
	End If

	' 检查结果并输出
	If Err.Number = 0 And envValue <> "" Then
		GetEnv=envValue
	Else
		GetEnv=""
	End If
end function

'##################################################
'##################################################
'##################################################
sub IncludeVbs(filepath)
	Dim fso, file, content
	Set fso = CreateObject("Scripting.FileSystemObject")
	' 读取functions.vbs的内容
	Set file = fso.OpenTextFile(filepath, 1) ' 1表示只读
	content = file.ReadAll
	file.Close
	' 将functions.vbs的内容载入全局作用域
	ExecuteGlobal content
end sub

'##################################################
'##################################################
'##################################################
dim root,tmpfile
Dim doc
Set doc = application.ActiveDocument
main
set doc = nothing
sub main()	
	'// REUSE
	envVarName ="EXP_SHORTCUTS_ROOT"
	root = GetEnv(envVarName)'"C:\MentorGraphics\2005EXP\SDD_HOME\pvtk\env\"
	if root ="" then 
		msgbox "please set env value (EXP_SHORTCUTS_ROOT = ?)"
		exit sub
	end if
	
	call IncludeVbs(root & "\skill_lib.vbs")
	
	If ValidateServer(doc) = 0 Then
	    msgbox "Server validation failed."
	    exit sub
	End If	
	
	'// TODO	
	args = trim(ucase(args))
	if args ="" then 
		args= inputbox("userlayer name =?",args,"DXF_TOP")
	end if
	ulyr = trim(ucase(args))
	
	Dim usrLyrObj
	Set usrLyrObj = doc.FindUserLayer(ulyr)
	If usrLyrObj Is Nothing Then
		Set usrLyrObj = doc.SetupParameter.PutUserLayer(ulyr)
	Else
		'doc.UserLayerGfxs(, ulyr).Delete
	End If
	doc.currentunit=2 'th	
	' TOP level
	Dim displCtrlObj
	Set displCtrlObj = doc.ActiveView.DisplayControl
	Dim dispCtrlGlobalObj
	Set dispCtrlGlobalObj = displCtrlObj.Global
	if dispCtrlGlobalObj.UserLayerDisplayLevel(ulyr) =0 then
		dispCtrlGlobalObj.UserLayerDisplayLevel(ulyr) =1
		dispCtrlGlobalObj.UserLayerDisplayLevel(ulyr) =1
		displCtrlObj.UserLayer(ulyr)=True
	else
		dispCtrlGlobalObj.UserLayerDisplayLevel(ulyr) =0
		dispCtrlGlobalObj.UserLayerDisplayLevel(ulyr) =0
		displCtrlObj.UserLayer(ulyr)=false
	end if	
	dispCtrlGlobalObj.RaiseUserLayerDisplayLevel(ulyr)
	'red color
	dim NColorObject
	set NColorObject = application.utility.NewColorPattern 
	With NColorObject
			.red = 255
			.green =255
			.blue =255
			.blue =255
			.index =0
			.outline=false
			.Transparent=false
	end With
	set doc.activeView.DisplayControl.Global.UserLayerColor(ulyr)=NColorObject

end sub