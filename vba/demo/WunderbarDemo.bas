Attribute VB_Name = "WunderbarDemo"
Option Explicit

' Portfolio demonstration, 2026 (AI-assisted adaptation).
' This module is NOT part of the original pre-generative-AI code.
' It reads the synthetic workbook and writes a local HTML file.
' It does not access any network or internal system.

Public Sub ExportDemoReport()
    Dim ws As Worksheet
    Dim destination As Variant
    Dim handle As Integer, opened As Boolean
    Dim row As Long, previous As Double, latest As Double
    Dim changeText As String, share As String

    On Error GoTo ExportError
    Set ws = ThisWorkbook.Worksheets("Summary")
    ws.Calculate

    destination = Application.GetSaveAsFilename( _
        InitialFileName:="wunderbar-demo.html", _
        FileFilter:="HTML (*.html), *.html")
    If VarType(destination) = vbBoolean Then Exit Sub

    handle = FreeFile
    Open CStr(destination) For Output As #handle
    opened = True
    Print #handle, "<!doctype html><html lang=""en""><head><meta charset=""utf-8""><meta name=""viewport"" content=""width=device-width, initial-scale=1""><title>Wunderbar | Daily service report</title>"
    Print #handle, "<style>body{font:16px Arial,sans-serif;color:#233b50;background:#f3f6f8;margin:0}main{max-width:850px;margin:35px auto;background:white;padding:30px;border:1px solid #dce8ed}h1{margin:0}h2{font-size:20px;margin-top:30px}p{line-height:1.5}table{width:100%;border-collapse:collapse}th,td{padding:10px;text-align:right;border-bottom:1px solid #dce8ed}th:first-child,td:first-child{text-align:left}th{background:#f2f2f2}.note{color:#634b18;background:#fff2cc;padding:10px}</style></head><body><main>"
    Print #handle, "<h1>Wunderbar</h1><p>Daily service activity report</p><p class=""note"">Synthetic demonstration. No official data.</p>"
    Print #handle, "<h2>Comparison with the previous reporting day</h2><table><thead><tr><th>Channel</th><th>Previous</th><th>Latest</th><th>Change</th></tr></thead><tbody>"
    For row = 9 To 14
        previous = CDbl(ws.Cells(row, 3).Value)
        latest = CDbl(ws.Cells(row, 4).Value)
        If previous = 0 Then
            changeText = "n.a."
        Else
            changeText = Format$(latest / previous - 1, "+0.0%;-0.0%;0.0%")
        End If
        Print #handle, "<tr><td>" & EscapeHtml(CStr(ws.Cells(row, 2).Value)) & _
            "</td><td>" & Format$(previous, "#,##0") & "</td><td>" & _
            Format$(latest, "#,##0") & "</td><td>" & changeText & "</td></tr>"
    Next row
    Print #handle, "</tbody></table>"
    Print #handle, "<h2>In-person service categories</h2><table><thead><tr><th>Category</th><th>Latest</th><th>Share</th></tr></thead><tbody>"
    For row = 18 To 21
        If ws.Cells(9, 4).Value = 0 Then
            share = "n.a."
        Else
            share = Format$(ws.Cells(row, 3).Value / ws.Cells(9, 4).Value, "0.0%")
        End If
        Print #handle, "<tr><td>" & EscapeHtml(CStr(ws.Cells(row, 2).Value)) & _
            "</td><td>" & Format$(ws.Cells(row, 3).Value, "#,##0") & _
            "</td><td>" & share & "</td></tr>"
    Next row
    Print #handle, "</tbody></table>"
    Print #handle, "<p>Category reconciliation: " & EscapeHtml(CStr(ws.Range("C23").Value)) & ".</p>"
    Print #handle, "</main></body></html>"
    Close #handle
    opened = False
    MsgBox "Report saved to " & CStr(destination), vbInformation
    Exit Sub

ExportError:
    If opened Then Close #handle
    MsgBox "Could not export the report: " & Err.Description, vbExclamation
End Sub

Private Function EscapeHtml(ByVal value As String) As String
    value = Replace(value, "&", "&amp;")
    value = Replace(value, "<", "&lt;")
    value = Replace(value, ">", "&gt;")
    value = Replace(value, Chr$(34), "&quot;")
    EscapeHtml = value
End Function
