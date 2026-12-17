Attribute VB_Name = "modRecon"
Option Explicit

' STEP 2 - Reconciliation
' Compares the clean ledger with the sub-ledger for every Entity / Period / Account.
' Differences above the tolerance (Config!B2) are marked BREAK.
Public Sub BuildReconciliation()
    Dim wsC As Worksheet, wsS As Worksheet, wsO As Worksheet
    Dim dGL As Object, dSub As Object, dAll As Object
    Dim cData As Variant, sData As Variant, outR() As Variant
    Dim i As Long, k As Long, n As Long
    Dim key As Variant, parts() As String
    Dim tol As Double, gv As Double, sv As Double, diff As Double

    Set wsC = ThisWorkbook.Worksheets("Clean_Data")
    Set wsS = ThisWorkbook.Worksheets("Data_Subledger")
    Set wsO = ThisWorkbook.Worksheets("Recon")
    tol = CfgValue("B2")

    Set dGL = CreateObject("Scripting.Dictionary")
    Set dSub = CreateObject("Scripting.Dictionary")
    Set dAll = CreateObject("Scripting.Dictionary")

    ' Total the clean ledger by Entity|Period|Account
    n = LastRowOf(wsC, 1) - 1
    If n >= 1 Then
        cData = wsC.Range("A2").Resize(n, 6).Value2
        For i = 1 To n
            key = CStr(cData(i, 3)) & "|" & CStr(cData(i, 2)) & "|" & CStr(cData(i, 5))
            dGL(key) = dGL(key) + cData(i, 6)
        Next i
    End If

    ' Total the sub-ledger by the same key
    n = LastRowOf(wsS, 1) - 1
    If n >= 1 Then
        sData = wsS.Range("A2").Resize(n, 4).Value2
        For i = 1 To n
            key = CStr(sData(i, 2)) & "|" & CStr(sData(i, 1)) & "|" & CStr(sData(i, 3))
            dSub(key) = dSub(key) + sData(i, 4)
            dAll(key) = True
        Next i
    End If
    For Each key In dGL.Keys
        dAll(key) = True            ' ledger-only combinations
    Next key

    If dAll.Count = 0 Then Exit Sub
    ReDim outR(1 To dAll.Count, 1 To 7)
    gBreaks = 0
    k = 0
    For Each key In dAll.Keys
        k = k + 1
        parts = Split(CStr(key), "|")
        gv = 0: sv = 0
        If dGL.Exists(key) Then gv = dGL(key)
        If dSub.Exists(key) Then sv = dSub(key)
        diff = Round(gv - sv, 2)
        outR(k, 1) = parts(0)
        outR(k, 2) = parts(1)
        outR(k, 3) = CLng(parts(2))
        outR(k, 4) = Round(gv, 2)
        outR(k, 5) = Round(sv, 2)
        outR(k, 6) = diff
        If Abs(diff) > tol Then
            outR(k, 7) = "BREAK"
            gBreaks = gBreaks + 1
        Else
            outR(k, 7) = "OK"
        End If
    Next key

    ClearBody wsO, 7
    wsO.Columns(2).NumberFormat = "@"
    wsO.Range("A2").Resize(dAll.Count, 7).Value2 = outR
End Sub
