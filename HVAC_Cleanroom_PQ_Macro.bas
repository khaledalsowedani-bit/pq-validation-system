'============================================================
' PROJECT  : HVAC CLEANROOM PQ – SOLIDWORKS VBA MACRO
' VERSION  : 1.0.0
' AUTHOR   : Validation HVAC Project
' PURPOSE  : Automatic creation of HVAC components and assembly
'            for Cleanroom / Operating Room PQ validation
' UNITS    : meters
' PLATFORM : SolidWorks VBA Macro
'============================================================

Option Explicit

Dim swApp As Object
Dim swModel As Object
Dim swAsm As Object
Dim boolstatus As Boolean
Dim longstatus As Long

'===============================
' MAIN ENTRY POINT
'===============================
Sub main()

    On Error GoTo ErrorHandler

    Set swApp = Application.SldWorks
    swApp.SetUserPreferenceToggle swUserPreferenceToggle_e.swInputDimValOnCreate, False

    Dim basePath As String
    basePath = "C:\HVAC\"

    '===============================
    ' CREATE WORKING DIRECTORY
    '===============================
    If Dir(basePath, vbDirectory) = "" Then
        MkDir basePath
    End If

    '===============================
    ' CREATE HEPA FILTER (H13)
    '===============================
    Set swModel = swApp.NewPart
    swModel.SketchManager.InsertSketch True
    swModel.SketchManager.CreateCenterRectangle 0, 0, 0, 0.305, 0.305, 0
    swModel.FeatureManager.FeatureExtrusion2 True, False, False, 0, 0, 0.292, 0, _
        False, False, False, False, 0, 0, False, False, False, False, _
        True, True, True, 0, 0, False
    swModel.SaveAs3 basePath & "HEPA_H13_610x610.SLDPRT", 0, 2
    swApp.CloseDoc swModel.GetTitle

    '===============================
    ' CREATE LAMINAR FLOW TERMINAL
    '===============================
    Set swModel = swApp.NewPart
    swModel.SketchManager.InsertSketch True
    swModel.SketchManager.CreateCenterRectangle 0, 0, 0, 1.15, 1.15, 0
    swModel.FeatureManager.FeatureExtrusion2 True, False, False, 0, 0, 0.4, 0, _
        False, False, False, False, 0, 0, False, False, False, False, _
        True, True, True, 0, 0, False
    swModel.SaveAs3 basePath & "LTF_2300x2300.SLDPRT", 0, 2
    swApp.CloseDoc swModel.GetTitle

    '===============================
    ' CREATE SUPPLY AIR DUCT
    '===============================
    Set swModel = swApp.NewPart
    swModel.SketchManager.InsertSketch True
    swModel.SketchManager.CreateCornerRectangle 0, 0, 0, 0.4, 0.25, 0
    swModel.FeatureManager.FeatureExtrusion2 True, False, False, 0, 0, 1, 0, _
        False, False, False, False, 0, 0, False, False, False, False, _
        True, True, True, 0, 0, False
    swModel.SaveAs3 basePath & "Duct_Supply_400x250.SLDPRT", 0, 2
    swApp.CloseDoc swModel.GetTitle

    '===============================
    ' CREATE RETURN AIR DUCT
    '===============================
    Set swModel = swApp.NewPart
    swModel.SketchManager.InsertSketch True
    swModel.SketchManager.CreateCornerRectangle 0, 0, 0, 0.35, 0.2, 0
    swModel.FeatureManager.FeatureExtrusion2 True, False, False, 0, 0, 1, 0, _
        False, False, False, False, 0, 0, False, False, False, False, _
        True, True, True, 0, 0, False
    swModel.SaveAs3 basePath & "Duct_Return_350x200.SLDPRT", 0, 2
    swApp.CloseDoc swModel.GetTitle

    '===============================
    ' CREATE HVAC ASSEMBLY
    '===============================
    Set swAsm = swApp.NewAssembly
    swAsm.SaveAs3 basePath & "HVAC_OR_1B.SLDASM", 0, 2

    swAsm.AddComponent5 basePath & "LTF_2300x2300.SLDPRT", 0, "", False, "", 0, 0, 2.8
    swAsm.AddComponent5 basePath & "HEPA_H13_610x610.SLDPRT", 0, "", False, "", 0, 0, 2.4
    swAsm.AddComponent5 basePath & "Duct_Supply_400x250.SLDPRT", 0, "", False, "", -1, 0, 3.2
    swAsm.AddComponent5 basePath & "Duct_Return_350x200.SLDPRT", 0, "", False, "", 1, 0, 0.3

    swAsm.ForceRebuild3 False

    MsgBox "HVAC Cleanroom PQ Assembly Created Successfully", vbInformation
    Exit Sub

'===============================
' ERROR HANDLER
'===============================
ErrorHandler:
    MsgBox "Error occurred during macro execution." & vbCrLf & _
           "Description: " & Err.Description, vbCritical

End Sub
