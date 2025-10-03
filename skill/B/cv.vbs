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
	dim pcbVias
	set pcbVias=doc.Vias(epcbSelectSelected)
	if pcbVias.count=0 then msgbox "nothing selected!":exit sub
	
	if args ="" then args = inputbox("start end",args,"1 2")
	args =lcase(trim(args))	
	dim s,ls,i
	s = split(args," ")
	ls = ubound(s)-lbound(s)+1
	if ls<>2 then msgbox "wrong input!":exit sub
	
	Dim ReplaceViaSpanStart,ReplaceViaSpanEnd
	ReplaceViaSpanStart = s(0)
	ReplaceViaSpanEnd =s(1)
	if isnumeric(ReplaceViaSpanStart)=false or isnumeric(ReplaceViaSpanEnd)=false then msgbox "wrong input!":exit sub
	ReplaceViaSpanStart = cint(ReplaceViaSpanStart)
	ReplaceViaSpanEnd =cint(ReplaceViaSpanEnd)
	
	if ReplaceViaSpanStart<0 then msgbox "wrong input!":exit sub
	if ReplaceViaSpanEnd>doc.layercount then msgbox "wrong input!":exit sub
	if ReplaceViaSpanEnd<ReplaceViaSpanStart then msgbox "wrong input!":exit sub
	if ReplaceViaSpanEnd=ReplaceViaSpanStart then msgbox "wrong input!":exit sub
	
	dim pcbVia
	dim pcbViaName
	for each pcbVia In pcbVias	
		doc.TransactionStart(0)
		If pcbVia.Selected = True Then		
          	Set ViaPadstack = doc.PutPadstack(ReplaceViaSpanStart, ReplaceViaSpanEnd, pcbVia.Name, False, True)
         	pcbVia.CurrentPadstack = ViaPadstack          
        end if 
		doc.TransactionEnd (1)
	next	
	
end sub


