Attribute VB_Name = "modValidation"
Option Explicit

' STEP 1 - Data validation
' Checks every ledger row in Data_Actuals, logs problems in Validation_Log
' and copies only good rows to Clean_Data.
' Returns False if the error rate is above the limit on the Config sheet.
Public Function RunValidation() As Boolean
    Dim wsA As Worksheet, wsC As Worksheet, wsL As Worksheet
    Dim wsR As Worksheet, wsCfg As Worksheet
    Dim accts As Object, ents As Object, seen As Object
    Dim data As Variant, outC() As Variant, outL() As Variant
    Dim i As Long, n As Long, kC As Long, kL As Long, r As Long
    Dim v As Variant, rule As String, sev As String, detail As String

    Set wsA = ThisWorkbook.Worksheets("Data_Actuals")
    Set wsC = ThisWorkbook.Worksheets("Clean_Data")
    Set wsL = ThisWorkbook.Worksheets("Validation_Log")
    Set wsR = ThisWorkbook.Worksheets("Ref_Accounts")
    Set wsCfg = ThisWorkbook.Worksheets("Config")

    Set accts = CreateObject("Scripting.Dictionary")
    Set ents = CreateObject("Scripting.Dictionary")
    Set seen = CreateObject("Scripting.Dictionary")

    ' Reference lists: valid accounts and valid entities
    For r = 2 To LastRowOf(wsR, 1)
        accts(CStr(wsR.Cells(r, 1).Value)) = True
    Next r
    For r = 2 To LastRowOf(wsCfg, 5)
        If Len(CStr(wsCfg.Cells(r, 5).Value)) > 0 Then ents(CStr(wsCfg.Cells(r, 5).Value)) = True
    Next r

    n = LastRowOf(wsA, 1) - 1
    If n < 1 Then
        MsgBox "Data_Actuals is empty.", vbExclamation, "Finance Close Suite"
        RunValidation = False
        Exit Function
    End If

    ' Read the whole table into memory (much faster than cell by cell)
    data = wsA.Range("A2").Resize(n, 6).Value2
    ReDim outC(1 To n, 1 To 6)
    ReDim outL(1 To n, 1 To 5)

    For i = 1 To n
        rule = "": sev = "": detail = ""
        v = data(i, 6)
        If IsEmpty(v) Then
            rule = "Missing amount": sev = "Critical": detail = "Amount cell is empty"
        ElseIf VarType(v) = vbString Then
            rule = "Amount stored as text": sev = "Critical": detail = "Value: " & CStr(v)
        ElseIf Not accts.Exists(CStr(data(i, 5))) Then
            rule = "Unknown account": sev = "Critical"
            detail = "Account " & CStr(data(i, 5)) & " not in Ref_Accounts"
        ElseIf Not ents.Exists(CStr(data(i, 3))) Then
            rule = "Unknown entity": sev = "Critical"
            detail = "Entity " & CStr(data(i, 3)) & " not in Config"
        ElseIf seen.Exists(CStr(data(i, 1))) Then
            rule = "Duplicate document": sev = "Warning"
            detail = "DocNo already loaded - row excluded"
        End If
        seen(CStr(data(i, 1))) = True

        If Len(rule) > 0 Then
            kL = kL + 1
            outL(kL, 1) = i + 1          ' row number in Data_Actuals
            outL(kL, 2) = data(i, 1)
            outL(kL, 3) = rule
            outL(kL, 4) = sev
            outL(kL, 5) = detail
        Else
            kC = kC + 1
            For r = 1 To 6
                outC(kC, r) = data(i, r)
            Next r
        End If
    Next i

    ' Write results (Period column is formatted as text so "2025-01" stays text)
    ClearBody wsC, 6
    ClearBody wsL, 5
    wsC.Columns(2).NumberFormat = "@"
    If kC > 0 Then wsC.Range("A2").Resize(n, 6).Value2 = outC
    If kL > 0 Then wsL.Range("A2").Resize(n, 5).Value2 = outL

    gTotalRows = n
    gErrorRows = kL
    gCleanRows = kC

    ' Stop the run if too many rows are bad
    If kL / n > CfgValue("B5") Then
        MsgBox "Run stopped: " & Format(kL / n, "0.0%") & " of rows failed validation (limit " & _
               Format(CfgValue("B5"), "0.0%") & "). See Validation_Log.", vbCritical, "Finance Close Suite"
        RunValidation = False
        Exit Function
    End If
    RunValidation = True
End Function
