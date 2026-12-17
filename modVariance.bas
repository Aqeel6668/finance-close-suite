Attribute VB_Name = "modVariance"
Option Explicit

' STEP 3 - Variance analysis
' Actual (clean ledger) vs Budget vs Prior Year for every Entity / Period / Account.
' Favorable variance is positive: revenue above plan, costs below plan.
' A line is flagged REVIEW when |var %| > Config!B3 AND |var| > Config!B4.
Public Sub BuildVariance()
    Dim wsC As Worksheet, wsB As Worksheet, wsR As Worksheet, wsO As Worksheet
    Dim dAct As Object, dName As Object, dType As Object
    Dim cData As Variant, bData As Variant, rData As Variant, outV() As Variant
    Dim i As Long, k As Long, n As Long, nB As Long
    Dim pct As Double, minAmt As Double
    Dim ent As String, per As String, acc As String, typ As String
    Dim key As String, pyKey As String
    Dim act As Double, bud As Double, py As Double, signFactor As Double
    Dim vb As Double, vp As Double, pv As Double

    Set wsC = ThisWorkbook.Worksheets("Clean_Data")
    Set wsB = ThisWorkbook.Worksheets("Data_Budget")
    Set wsR = ThisWorkbook.Worksheets("Ref_Accounts")
    Set wsO = ThisWorkbook.Worksheets("Variance")
    pct = CfgValue("B3")
    minAmt = CfgValue("B4")

    Set dAct = CreateObject("Scripting.Dictionary")
    Set dName = CreateObject("Scripting.Dictionary")
    Set dType = CreateObject("Scripting.Dictionary")

    ' Account names and types
    rData = wsR.Range("A2").Resize(LastRowOf(wsR, 1) - 1, 3).Value2
    For i = 1 To UBound(rData, 1)
        dName(CStr(rData(i, 1))) = CStr(rData(i, 2))
        dType(CStr(rData(i, 1))) = CStr(rData(i, 3))
    Next i

    ' Actuals by Entity|Period|Account
    n = LastRowOf(wsC, 1) - 1
    If n >= 1 Then
        cData = wsC.Range("A2").Resize(n, 6).Value2
        For i = 1 To n
            key = CStr(cData(i, 3)) & "|" & CStr(cData(i, 2)) & "|" & CStr(cData(i, 5))
            dAct(key) = dAct(key) + cData(i, 6)
        Next i
    End If

    ' One output line per budget line
    nB = LastRowOf(wsB, 1) - 1
    If nB < 1 Then Exit Sub
    bData = wsB.Range("A2").Resize(nB, 4).Value2
    ReDim outV(1 To nB, 1 To 14)
    gFlags = 0
    For i = 1 To nB
        per = CStr(bData(i, 1)): ent = CStr(bData(i, 2)): acc = CStr(bData(i, 3))
        bud = bData(i, 4)
        If dType.Exists(acc) Then
            k = k + 1
            typ = dType(acc)
            key = ent & "|" & per & "|" & acc
            act = 0
            If dAct.Exists(key) Then act = dAct(key)
            If typ = "Revenue" Then signFactor = 1 Else signFactor = -1

            vb = (act - bud) * signFactor
            pv = 0
            If bud <> 0 Then pv = vb / bud

            outV(k, 1) = ent
            outV(k, 2) = per
            outV(k, 3) = CLng(acc)
            outV(k, 4) = dName(acc)
            outV(k, 5) = typ
            outV(k, 6) = Round(act, 2)
            outV(k, 7) = Round(bud, 2)
            outV(k, 9) = Round(vb, 2)
            outV(k, 10) = pv

            ' Prior year = same entity/account, same month one year earlier
            pyKey = ent & "|" & CStr(CLng(Left(per, 4)) - 1) & Mid(per, 5) & "|" & acc
            If dAct.Exists(pyKey) Then
                py = dAct(pyKey)
                vp = (act - py) * signFactor
                outV(k, 8) = Round(py, 2)
                outV(k, 11) = Round(vp, 2)
                If py <> 0 Then outV(k, 12) = vp / py
            End If

            If Abs(pv) > pct And Abs(vb) > minAmt Then
                outV(k, 13) = "REVIEW"
                gFlags = gFlags + 1
            End If
            If vb >= 0 Then outV(k, 14) = "Favorable" Else outV(k, 14) = "Unfavorable"
        End If
    Next i

    ClearBody wsO, 14
    wsO.Columns(2).NumberFormat = "@"
    If k > 0 Then wsO.Range("A2").Resize(nB, 14).Value2 = outV
End Sub
