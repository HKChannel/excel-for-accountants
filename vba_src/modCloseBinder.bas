Attribute VB_Name = "modCloseBinder"
Option Explicit

Public Sub ExportEntityClosePDFs(ByVal outFolder As String)
    Dim ws As Worksheet
    Dim entities As Variant
    Dim i As Long
    Dim ent As String
    Dim pdfPath As String

    Set ws = ThisWorkbook.Worksheets("Entity_Summary")
    entities = Array("US", "CA", "UK")

    If Right$(outFolder, 1) <> "\" Then
        outFolder = outFolder & "\"
    End If

    For i = LBound(entities) To UBound(entities)
        ent = CStr(entities(i))
        ws.Range("B3").Value = ent
        Application.Calculate
        pdfPath = outFolder & "Northstar_" & ent & "_Close.pdf"
        ws.ExportAsFixedFormat Type:=0, _
            Filename:=pdfPath, Quality:=0, _
            IgnorePrintAreas:=False
    Next i
End Sub

Public Sub BreakLinksAndSaveClean(ByVal outPath As String)
    Dim wbCopy As Workbook
    Dim links As Variant
    Dim i As Long

    ThisWorkbook.SaveCopyAs outPath
    Set wbCopy = Application.Workbooks.Open(outPath)
    links = wbCopy.LinkSources(1)
    If Not IsEmpty(links) Then
        For i = LBound(links) To UBound(links)
            wbCopy.BreakLink Name:=CStr(links(i)), Type:=1
        Next i
    End If
    wbCopy.Save
    wbCopy.Close SaveChanges:=False
End Sub
