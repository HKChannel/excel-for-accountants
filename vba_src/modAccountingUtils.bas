Attribute VB_Name = "modAccountingUtils"
Option Explicit

Public Sub AutoFitAccountingSheet(Optional ByVal pad As Long = 3)
    Dim ws As Worksheet
    Dim col As Range

    If ActiveWorkbook Is Nothing Then Exit Sub
    Set ws = ActiveSheet
    ws.Columns.AutoFit
    For Each col In ws.UsedRange.Columns
        col.ColumnWidth = col.ColumnWidth + pad
    Next col
End Sub

Public Sub StampAuditTickmarks(ByVal mark As String)
    Dim rng As Range
    Dim c As Range

    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Selection
    For Each c In rng.Cells
        c.Value = Trim$(CStr(c.Value)) & " " & mark
    Next c
End Sub

Public Sub ExportCleanAuditCopy(ByVal outPath As String)
    Dim wbNew As Workbook
    ActiveSheet.Copy
    Set wbNew = ActiveWorkbook
    With wbNew.ActiveSheet.UsedRange
        .Copy
        .PasteSpecial Paste:=-4163
    End With
    Application.CutCopyMode = False
    wbNew.SaveAs Filename:=outPath, FileFormat:=51
    wbNew.Close SaveChanges:=False
End Sub
