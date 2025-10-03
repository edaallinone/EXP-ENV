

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
dim userLayerName:userLayerName="temp"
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
	select case args
		case "0" : args ="016-8VIA"  
		case "1" : args ="014-8VIA"  
		case "2" : args ="022-014VIA" 
		case "3" : args ="088-04VIA" 
		case "else":args = trim(args)
	end select

	if args="" then args ="088-04VIA" 
	dim slyr,elyr
	Dim pcbVias,pcbVia,pcbViaName
	dim ViaPadstack
	set pcbVias=doc.Vias(1)
	for each pcbVia In pcbVias	
		pcbViaName = args  
        slyr = pcbVia.StartLayer
        elyr = pcbVia.EndLayer
 		If pcbVia.Selected = True Then		
          	Set ViaPadstack = doc.PutPadstack(slyr, elyr, pcbViaName, False, True)
			doc.TransactionStart(epcbDRCModeResolve)
         	pcbVia.CurrentPadstack = ViaPadstack      
			doc.TransactionEnd (True)
        end if 
	next	
end sub






