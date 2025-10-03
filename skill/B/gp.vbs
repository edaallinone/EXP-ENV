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
dim clipboard
main
set clipboard = nothing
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
	call IncludeVbs(root & "skill\includes\ClipboardHelper.vbs")
	Set clipboard = New ClipboardHelper

	tmpfile = doc.path & "output\tmp.vbs"
	'// TODO	
	'U36 --- exports all pins with net name 
	'U36.GND  --- export all pins which net name equals to GND
	'U36.GND. --- export select pins
	if args="" then args = inputbox("① lpin u36  ②lpin u36.gnd ③ lpin u36.gnd.1",args,"U36")
	args = ucase(trim(args))	
	dim s,ls,i
	s = split(args,".")
	ls = ubound(s)-lbound(s)+1
	dim oref: oref = trim(s(0))
	if oref = "" then exit sub
	if isnumeric(oref)=true then exit sub
	dim compobj
	set compobj = doc.findcomponent(oref)
	if compobj is nothing then msgbox "wrong input": exit sub	
	dim pins,pin
	set pins = compobj.pins("*")	
	dim ostr:ostr =""
	dim ncount:ncount=0
	select case ls
		case 1
			for each pin in pins
				if ostr<>"" then ostr = ostr & vbCrlf
				ostr = ostr & pin.name & chr(9) & pin.net.name
				ncount = ncount+1
			next
		case 2
			for each pin in pins
				if pin.net.name = trim(ucase(s(1))) then
					if ostr<>"" then ostr = ostr & ","
					ostr = ostr & pin.name
					ncount = ncount+1
				end if				
			next
		case else	
			for each pin in pins
				if pin.net.name = trim(ucase(s(1))) then
					if pin.selected = true then	
						if ostr<>"" then ostr = ostr & ","
						ostr = ostr & pin.name
						ncount = ncount+1
					end if	
				end if
			next
	end select
	
	clipboard.settext ncount & vbcrlf & ostr
	msgbox "done!"
end sub
