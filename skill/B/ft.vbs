'Option Explicit

Dim doc
Set doc = application.ActiveDocument
GetUserLicence(doc)
main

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
'---------------------------------------------------------------------

sub main()
	dim ischeck
	ischeck = doc.activeview.displaycontrol.GeneralItems(6)
	ischeck = not ischeck
	doc.activeview.displaycontrol.GeneralItems(6) = ischeck	
end sub


