'dim args:args=2
Dim doc
Set doc = application.ActiveDocument
GetUserLicence(doc)
main

' 主调用脚本
Sub Main()
	on error resume next
	if args ="" then args = inputbox("new width",args,"12")	
	args = cdbl(trim(args))
	doc.currentunit=2
	Dim PasteTraceAObj,PasteTraceBObj
	If application.LockServer Then

	        Set pcbTraces = doc.Traces(epcbSelectSelected)
	        if pcbTraces.count=0 then 
				msgbox "请选择要修改的对象!"
		        exit sub
		    end if
	        for each pcbTrace In pcbTraces	
				doc.TransactionStart (0)
				 pcbTrace.Geometry.LineWidth=args
				doc.TransactionEnd (True)
		       
	        next 
	 		application.UnlockServer
	end if
	
    'dim ocmd:ocmd = "cw " & filepath
    'application.gui.processkeyin(ocmd)
End Sub


'#################################################################
'#################################################################
'#################################################################
'#################################################################
' Function to validate document
Private Function ValidateServer(docObj)
    Dim key, licenseServer, licenseToken
    key = docObj.Validate(0)
    Set licenseServer = CreateObject("MGCPCBAutomationLicensing.Application")
    licenseToken = licenseServer.GetToken(key)
    Set licenseServer = nothing
    'On Error Resume Next
    Err.Clear
    docObj.Validate(licenseToken)
    If Err Then
        ValidateServer = 0    
    Else 
        ValidateServer = 1
    End If
End Function

sub GetUserLicence(docObj)

	If ValidateServer(docObj) = 0 Then
	    msgbox "Server validation failed."
	    exit sub
	End If
	
end sub