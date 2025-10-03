Option Explicit
dim swiftGrid:swiftGrid = 16

Dim doc
Set doc = application.ActiveDocument
main
sub main()
	If ValidateServer(doc) = 0 Then
	    msgbox "Server validation failed."
	    exit sub
	End If
	doc.EditorControl.Grid (0,0)=swiftGrid
    doc.EditorControl.Grid (1,0)=swiftGrid
    doc.EditorControl.Grid (2,0)=swiftGrid
    doc.EditorControl.Grid (3,0)=swiftGrid
    doc.EditorControl.Grid (4,0)=swiftGrid
    'doc.EditorControl.Grid (5,0)=swiftGrid
    doc.EditorControl.Grid (6,0)=swiftGrid
	
end sub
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
