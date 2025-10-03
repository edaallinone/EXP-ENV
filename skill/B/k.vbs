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
	
	tmpfile = doc.path & "output\tmp.vbs"
	'// TODO
	selfolder = root & "Skill\C"	
	
	Dim selfile
    selfile = inputbox ("请输入要执行的vbs文件名（支持相对路径）" & vbCrLf & _
                      "搜索目录: " & selfolder, "脚本执行", "0")
    selfile = trim(selfile)
    if selfile = "" then exit sub
	
    dim filepath,filepath1,filepath2
	filepath = GetFilepath(selfolder,selfile)
	filepath1 = GetFilepath_efm(selfolder,selfile)
	filepath2 = GetFilepath_exe(selfolder,selfile)
	
	
	'==== exe
	if filepath2<>"" then
		createobject("wscript.shell").run filepath2	
		exit sub
	end if
	'==== efm
	if filepath1<>"" then
		dim ocmd : ocmd = "run " & chr(34) & filepath1 & chr(34)
		application.gui.processkeyin(ocmd)
		exit sub
	end if
	
	'msgbox filepath
	'==== vbs
	if filepath="" then
		' 如果所有查找都失败
		'msgbox "找不到可执行脚本: " & selfile & vbCrLf & "搜索目录: " & selfolder
		'msgbox "error"
		call run_command(selfile)
	else
		'msgbox "found"
		executeScript filepath
	end if    
end sub

sub run_command(ocmd)
	on error resume next
	selfolder = root & "Skill\C"
	'number --> cl number
	if isNumeric(ocmd) = true then
		'switch layer
		ocmd = "cl " & cint(ocmd)
		application.gui.processkeyin(ocmd)
	else
		ocmd = lcase(ocmd)
		if len(ocmd)>2 and instr(ocmd," ")>0 then
			dim s,ls,i
			s = split(ocmd," ")
			ls = ubound(s)-lbound(s)+1
			'msgbox "ls = " & ls
			if ls=1 then 
				application.gui.processkeyin(ocmd)
			else
				dim l,r
				l = s(0)
				for i =1 to ls-1
					if r<>"" then r = r & " "
					r = r & s(i)
				next
				
				'find file
				dim filepath
				'msgbox selfolder
				filepath = GetFilepath(selfolder,l)
				msgobx filepath
				if filepath<>"" then					
					'combine
					dim fso
					set fso = createObject("scripting.filesystemobject")
					
					dim fo,freadall
					set fo = fso.opentextfile(filepath)
					freadall = fo.readall
					fo.close
					set fo = nothing
					'msgbox "freadall = " & freadall
					dim ostr
					ostr = "dim args:args = " & chr(34) & r & chr(34) & chr(13) & chr(10) & freadall						
					'msgbox tmpfile
					call WriteOstrToFile(tmpfile,ostr)
					'call openFile(tmpfile)				
					call executeScript(tmpfile)
					fso.deletefile(tmpfile)
				else
					'REBUILD COMMAND
					' select case l
						' case "ss"
							' doc.unselectall()
							' l = "fr"
						' case "sn"
							' doc.unselectall()
							' l = "fn"							
					' end select
					'run
					ocmd = l & " " & r
					application.gui.processkeyin(ocmd)
				end if	
			end if			
		else
			application.gui.processkeyin(ocmd)
		end if
	end if
end sub
function GetFilepath(selfolder,selfile)
	GetFilepath =""
	dim fso:Set fso = CreateObject("Scripting.FileSystemObject")
    dim filepath
    selfolder = selfolder '& "\"
	' 尝试直接查找
	'msgbox "1"
    filepath = selfolder & "\" & selfile & ".vbs"
	'msgbox filepath
	
    if fso.fileExists(filepath) then
		'msgbox "found" & vbcrlf & filepath
        GetFilepath = filepath
		set fso = nothing
		exit function
    end if
    
    ' 尝试相对路径查找
	'msgbox "2"
    filepath = selfolder & "\" & selfile
    if fso.fileExists(filepath) then
        GetFilepath = filepath
		set fso = nothing
		exit function
    end if
    ' 递归搜索子目录
	'msgbox "3"
    filepath = findScriptInSubfolders(fso, selfolder, selfile & ".vbs")
    if filepath <> "" then
        GetFilepath = filepath
		set fso = nothing
		exit function
    end if
	'msgbox filepath
	set fso = nothing
end function
function GetFilepath_efm(selfolder,selfile)
	GetFilepath_efm =""
	dim fso:Set fso = CreateObject("Scripting.FileSystemObject")
    dim filepath
	'msgbox selfolder
    selfolder = selfolder '& "\"
	' 尝试直接查找
	'msgbox "1"
    filepath = selfolder & "\" & selfile & ".efm"
	'msgbox filepath
	
    if fso.fileExists(filepath) then
        GetFilepath_efm = filepath
		set fso = nothing
		exit function
    end if
    
    ' 尝试相对路径查找
	'msgbox "2"
    filepath = selfolder & selfile
    if fso.fileExists(filepath) then
        GetFilepath_efm = filepath
		set fso = nothing
		exit function
    end if
    ' 递归搜索子目录
	'msgbox "3"
    filepath = findScriptInSubfolders(fso, selfolder, selfile & ".efm")
    if filepath <> "" then
        GetFilepath_efm = filepath
		set fso = nothing
		exit function
    end if
	
	set fso = nothing
end function

function GetFilepath_exe(selfolder,selfile)
	GetFilepath_exe =""
	dim fso:Set fso = CreateObject("Scripting.FileSystemObject")
    dim filepath
    selfolder = selfolder '& "\"
	' 尝试直接查找
	'msgbox "1"
    filepath = selfolder & selfile & ".exe"
	'msgbox filepath
	
    if fso.fileExists(filepath) then
        GetFilepath_exe = filepath
		set fso = nothing
		exit function
    end if
    
    ' 尝试相对路径查找
	'msgbox "2"
    filepath = selfolder & selfile
    if fso.fileExists(filepath) then
        GetFilepath_exe = filepath
		set fso = nothing
		exit function
    end if
    ' 递归搜索子目录
	'msgbox "3"
    filepath = findScriptInSubfolders(fso, selfolder, selfile & ".exe")
    if filepath <> "" then
        GetFilepath_exe = filepath
		set fso = nothing
		exit function
    end if
	
	set fso = nothing
end function

' 递归搜索子目录中的脚本文件
function findScriptInSubfolders(fso, folderPath, fileName)
    dim folder, file, subfolder
    set folder = fso.GetFolder(folderPath)
    'msgbox folderPath
    ' 在当前目录查找
    for each file in folder.Files
        if LCase(file.Name) = LCase(fileName) then
            findScriptInSubfolders = file.Path
            exit function
        end if
    next
    
    ' 在子目录中递归查找
    for each subfolder in folder.SubFolders
        dim foundPath:foundPath = findScriptInSubfolders(fso, subfolder.Path, fileName)
        if foundPath <> "" then
            findScriptInSubfolders = foundPath
            exit function
        end if
    next
    
    ' 未找到
    findScriptInSubfolders = ""
end function
