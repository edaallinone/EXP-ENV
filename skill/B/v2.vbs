Option Explicit
Dim doc
Set doc = application.ActiveDocument
main
sub main()
	If ValidateServer(doc) = 0 Then
	    msgbox "Server validation failed."
	    exit sub
	End If
	Dim ischeck
	ischeck = doc.ActiveView.DisplayControl.PartItems (13,epcbSideBottom )
	ischeck = not ischeck
	doc.ActiveView.DisplayControl.PartItems (epcbDCSilkscreenOutlines,epcbSideBottom) = ischeck
	doc.ActiveView.DisplayControl.PartItems (13,epcbSideBottom) = ischeck 
	'doc.ActiveView.DisplayControl.PartItems (0,epcbSideBottom) = ischeck 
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
