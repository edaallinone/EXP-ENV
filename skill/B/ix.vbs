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
	dim cmp,cmps
	set cmps = doc.components(1)
	if cmps.count>0 then 
		for each cmp in cmps
			if cmp.Anchor = 3 then
				dim ret :ret = msgbox("Exits Locked Component, continue to move?",4,"warning")
				if ret = 6 then
					exit for
				else
					exit sub
				end if
			end if
		next
	end if
	
	Dim anything
	args = inputbox("ix iy",args,"10 0")
	args = lcase(cstr(trim(args)))
	select case args
		case "r" :args=args
		case "l" :args=args
		case "u" :args=args
		case "d" :args=args
		case else
			args = replace(args," ",",")
			anything = "ms dx=" & args	
			application.gui.processkeyin(anything)
			exit sub
	end select
		
	if doc.currentunit=2 then
		select case args
			case "r" :args="10000"
			case "l" :args="-10000"
			case "u" :args="0,10000"
			case "d" :args="0,-10000"				
		end select
	else
		select case args
			case "r" :args="100"
			case "l" :args="-100"
			case "u" :args="0,100"
			case "d" :args="0,-100"				
		end select
	end if
	
	anything = "ms dx=" & args	
	application.gui.processkeyin(anything)
end sub
