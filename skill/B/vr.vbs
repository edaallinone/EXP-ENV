Option Explicit

Dim doc
Set doc = application.ActiveDocument
main
sub main()
	If ValidateServer(doc) = 0 Then
	    msgbox "Server validation failed."
	    exit sub
	End If
	Dim LayerCountNum,isTpads,isBpads,isTsd,isBsd,activeLayer
	LayerCountNum=doc.LayerCount
	'application.Gui.display LayerCountNum
	'isTpads = doc.ActiveView.DisplayControl.ConductorLayer(1,EpcbDCPads)
	isTsd = doc.ActiveView.DisplayControl.GeneralItems (epcbDCSoldermaskTop)
	activeLayer= application.gui.ActiveRouteLayer
	dim ischeck
	ischeck = doc.ActiveView.DisplayControl.MiscItems(12)
	ischeck = not ischeck
	doc.ActiveView.DisplayControl.EnableSection(16) = ischeck
	doc.ActiveView.DisplayControl.GeneralItems(9)= ischeck
	doc.ActiveView.DisplayControl.MiscItems(12)= ischeck
	doc.ActiveView.DisplayControl.MiscItems(13)= ischeck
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

