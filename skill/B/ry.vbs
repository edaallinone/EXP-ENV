'Acceptable Usage Policy
'
'  This software is NOT officially supported by Mentor Graphics.
'
'  ####################################################################
'  ####################################################################
'  ## The following  software  is  "freeware" which  Mentor Graphics ##
'  ## Corporation  provides as a courtesy  to our users.  "freeware" ##
'  ## is provided  "as is" and  Mentor  Graphics makes no warranties ##
'  ## with  respect  to "freeware",  either  expressed  or  implied, ##
'  ## including any implied warranties of merchantability or fitness ##
'  ## for a particular purpose.                                      ##
'  ####################################################################
'  ####################################################################
'
'Option Explicit

'
' The example below demonstrates the element manipulations
' on a fabrication layer text.
' It moves all the assembly text to the origin and changes the height and orientation
' ====================================================================
'
' Testing code for the sample
'
main
'MsgBox "Under construction open with VB6.0"

Sub main()
    ' On Error Resume Next

    Dim app 'As MGCPCB.Application
    Set app = Application
    'Set app = GetObject(, "MGCPCB.Application")
    
    Dim docObj 'As MGCPCB.Document

    Dim fabtxts 'As FabricationLayerTexts
    Dim fabtxt 'As FabricationLayerText
    Dim cnt, ori, dx, dy, pa, x, y, z, sorted, TheArray, Temp
    Dim place 'As PlacementOutline
    Dim places 'As PlacementOutlines
    
    ' collect document object
    Set docObj = GetLicensedDoc(app)

    If (docObj Is Nothing) Then Exit Sub

    'Dim size
'
'    size = app.Gui.InputBox("What size text", size, 0.3)
   
    Set fabtxts = docObj.FabricationLayerTexts(epcbFabSilkscreen, epcbSelectSelected, epcbSideTopOrBottom, True)  'get a selection of all the fab layer texts
    cnt = fabtxts.Count

    Call app.Gui.ProgressBarInitialize(True, "Progess", cnt, 0) 'initialize the progress bar from o to cnt
    cnt = 0

    docObj.TransactionStart (epcbDRCModeDRC) ' make all the moves one single undable action
    app.LockServer 'speed up the process by locking the server

    For Each fabtxt In fabtxts 'walk through all the fabrication layer texts

	dx = fabtxt.PositionX 

    Next
    
    For Each fabtxt In fabtxts 'walk through all the fabrication layer texts
    
	dy = fabtxt.PositionY
	call fabtxt.Move(dx,dy)  

    Next

    app.UnlockServer 'unlock the server

    docObj.TransactionEnd (True) 'end the make it all one undo
    app.Gui.ProgressBarInitialize (False)
End Sub

'
' This function retrieves an automation license for a document
'
' Returns:
'   - 'Nothing' if licensing failed .
'   - A reference to the active document of the application if
'     licensing succeeded.
'
Public Function GetLicensedDoc(app)
    On Error Resume Next
    Dim key, licenseServer, licenseToken, docObj

    Set GetLicensedDoc = Nothing

    ' collect the active document
    Set docObj = app.ActiveDocument

    If (Err) Then
        Call app.Gui.StatusBarText("No active document: " + Err.Description, epcbStatusFieldError)
        Exit Function
    End If

    ' Ask Expedition’s document for the key
    key = docObj.Validate(0)

    ' Get token from license server
    Set licenseServer = CreateObject("MGCPCBAutomationLicensing.Application")
    licenseToken = licenseServer.GetToken(key)
    Set licenseServer = Nothing

    ' Ask the document to validate the license token
    Err.Clear

    docObj.Validate (licenseToken)

    If (Err) Then
        Call app.Gui.StatusBarText("No active document license: " + Err.Description, epcbStatusFieldError)
        Exit Function
    End If

    ' everything is OK, return document
    Set GetLicensedDoc = docObj

End Function


