Attribute VB_Name = "modUtils"
Option Explicit

' Shared helpers and run statistics (filled by the other modules)
Public gTotalRows As Long
Public gErrorRows As Long
Public gCleanRows As Long
Public gBreaks As Long
Public gFlags As Long

Public Function LastRowOf(ws As Worksheet, Optional ByVal col As Long = 1) As Long
    LastRowOf = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

' Clears everything below the header row (columns 1..numCols)
Public Sub ClearBody(ws As Worksheet, ByVal numCols As Long)
    Dim lr As Long
    lr = LastRowOf(ws, 1)
    If lr >= 2 Then ws.Range(ws.Cells(2, 1), ws.Cells(lr, numCols)).ClearContents
End Sub

' Reads a number from the Config sheet, e.g. CfgValue("B2")
Public Function CfgValue(ByVal addr As String) As Double
    CfgValue = CDbl(ThisWorkbook.Worksheets("Config").Range(addr).Value)
End Function
