Dim doc
Set doc = application.ActiveDocument
GetUserLicence(doc)	
main
sub main()
	on error resume next
	if args="" then args = inputbox("grid=?",args,"2")
	args = cdbl(args)
	'msgbox args	
	doc.currentunit = 2
    'Dim CustomGrid
    'CustomGrid = inputbox ("请输入新格点:",CustomGrid,"3")
    doc.EditorControl.Grid (0,0)=args
    doc.EditorControl.Grid (1,0)=args
    doc.EditorControl.Grid (2,0)=args
    doc.EditorControl.Grid (3,0)=args
    doc.EditorControl.Grid (4,0)=args
    doc.EditorControl.Grid (5,0)=args
    doc.EditorControl.Grid (6,0)=args
end sub
'====================================================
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
































