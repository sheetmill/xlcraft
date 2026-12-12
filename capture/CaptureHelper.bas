Attribute VB_Name = "CaptureHelper"
Option Explicit

' Page setup and sorts that Excel for Mac's AppleScript cannot do, for capture code in the
' macOS VM. Called with AppleScript's run VB macro, e.g.
'   run VB macro "CaptureHelper.xlsm!SetPaperSize" arg1 "Sheet1" arg2 5
' Each acts on a sheet of the active workbook (the capture activates the workbook under test
' first) and returns what Excel kept. This workbook holds no data and is never captured.

Public Function SetPaperSize(sheet As String, size As Long) As Long
    ' size: an XlPaperSize value (1 Letter, 5 Legal, 9 A4, ...)
    With ActiveWorkbook.Worksheets(sheet).PageSetup
        .PaperSize = size
        SetPaperSize = .PaperSize
    End With
End Function

Public Function FitAutomatic(sheet As String) As Boolean
    ' Fit to pages with "Automatic" pages tall: Zoom off, then FitToPagesTall = False
    With ActiveWorkbook.Worksheets(sheet).PageSetup
        .Zoom = False
        .FitToPagesTall = False
        FitAutomatic = (.Zoom = False)
    End With
End Function

Public Function SortByColor(sheet As String, rng As String, key As String, sortOn As Long, _
        color As Long, order As Long) As Long
    ' rng includes its header row. sortOn: 1 cell color, 2 font color (XlSortOn).
    ' color: r + 256 g + 65536 b. order: 1 on top, 2 on bottom (XlSortOrder).
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets(sheet)
    With ws.Sort
        .SortFields.Clear
        .SortFields.Add(Key:=ws.Range(key), SortOn:=sortOn, Order:=order).SortOnValue.Color = color
        .SetRange ws.Range(rng)
        .Header = xlYes
        .Apply
        SortByColor = .SortFields.Count
    End With
End Function

Public Function SortByIcon(sheet As String, rng As String, key As String, iconSet As Long, _
        index As Long, order As Long) As Long
    ' rng includes its header row. iconSet: an XlIconSet value (1 3Arrows, ...); index: the
    ' set's icon counted from 1 (1 is the icon for the lowest values). order: 1 on top, 2 bottom.
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets(sheet)
    With ws.Sort
        .SortFields.Clear
        .SortFields.Add(Key:=ws.Range(key), SortOn:=xlSortOnIcon, Order:=order).SetIcon _
            Icon:=ActiveWorkbook.IconSets(iconSet).Item(index)
        .SetRange ws.Range(rng)
        .Header = xlYes
        .Apply
        SortByIcon = .SortFields.Count
    End With
End Function
