Attribute VB_Name = "modMain"
Option Explicit

' RUN THIS ONE: validates, reconciles, builds the variance table, refreshes the dashboard.
Public Sub RunAll()
    Dim t0 As Double
    t0 = Timer
    On Error GoTo EH
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    If Not RunValidation() Then GoTo Done
    BuildReconciliation
    BuildVariance

    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    ThisWorkbook.Worksheets("Dashboard").Activate

    MsgBox "Run completed in " & Format(Timer - t0, "0.0") & " seconds." & vbCrLf & vbCrLf & _
           "Ledger rows read:  " & gTotalRows & vbCrLf & _
           "Rows with errors:  " & gErrorRows & vbCrLf & _
           "Clean rows:        " & gCleanRows & vbCrLf & _
           "Reconciliation breaks: " & gBreaks & vbCrLf & _
           "Variance lines flagged REVIEW: " & gFlags, _
           vbInformation, "Finance Close Suite"

Done:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub
EH:
    MsgBox "The run stopped because of an error:" & vbCrLf & Err.Description, vbCritical, "Finance Close Suite"
    Resume Done
End Sub

' Saves one PDF of the dashboard per entity in a "Reports" folder next to this file.
Public Sub ExportEntityReports()
    Dim wsD As Worksheet, wsCfg As Worksheet
    Dim folder As String, origEnt As String, f As String
    Dim r As Long, lr As Long

    If Len(ThisWorkbook.Path) = 0 Then
        MsgBox "Please save the workbook first.", vbExclamation, "Finance Close Suite"
        Exit Sub
    End If
    On Error GoTo EH
    Set wsD = ThisWorkbook.Worksheets("Dashboard")
    Set wsCfg = ThisWorkbook.Worksheets("Config")
    folder = ThisWorkbook.Path & Application.PathSeparator & "Reports"
    If Len(Dir(folder, vbDirectory)) = 0 Then MkDir folder

    origEnt = CStr(wsD.Range("C3").Value)
    Application.ScreenUpdating = False
    lr = LastRowOf(wsCfg, 5)
    For r = 2 To lr
        wsD.Range("C3").Value = wsCfg.Cells(r, 5).Value
        Application.Calculate
        f = folder & Application.PathSeparator & "Report_" & wsCfg.Cells(r, 5).Value & "_" & wsD.Range("C4").Value & ".pdf"
        wsD.ExportAsFixedFormat Type:=xlTypePDF, Filename:=f, Quality:=xlQualityStandard, _
                                IgnorePrintAreas:=False, OpenAfterPublish:=False
    Next r
    wsD.Range("C3").Value = origEnt
    Application.Calculate
    Application.ScreenUpdating = True
    MsgBox "PDF reports saved in:" & vbCrLf & folder, vbInformation, "Finance Close Suite"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "Export failed: " & Err.Description, vbCritical, "Finance Close Suite"
End Sub
