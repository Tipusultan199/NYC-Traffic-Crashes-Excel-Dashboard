Attribute VB_Name = "modExport"
'==============================================================================
' modExport: save the dashboard as PDF reports and its charts as images
'
'   ExportDashboardPDF    the dashboard as it is filtered now
'   ExportBoroughReports  one PDF for the whole city and one per borough
'   ExportChartImages     every dashboard chart as a PNG, e.g. for slides
'==============================================================================
Option Explicit

' Dashboard button: saves the dashboard, as currently filtered, as a PDF in the reports folder
Public Sub ExportDashboardPDF()
    Dim target As String
    On Error GoTo Failed
    target = ProjectFolder("reports") & ReportFileName(BoroughSelection())
    SaveSheetAsPdf ThisWorkbook.Worksheets(SH_DASHBOARD), target
    MsgBox "Saved the dashboard as:" & vbNewLine & target, vbInformation, "Export PDF"
    Exit Sub
Failed:
    MsgBox "The PDF was not saved." & vbNewLine & vbNewLine & Err.Description, vbCritical, "Export PDF"
End Sub

' Dashboard button: one PDF for the whole city and one for each borough (other filters are cleared first)
Public Sub ExportBoroughReports()
    Dim item As SlicerItem, folder As String, saved As Long, started As Single

    On Error GoTo Failed
    folder = ProjectFolder("reports")
    started = Timer
    Application.ScreenUpdating = False
    Application.Cursor = xlWait

    ResetFilters
    SaveSheetAsPdf ThisWorkbook.Worksheets(SH_DASHBOARD), folder & ReportFileName("All boroughs")
    saved = 1

    For Each item In ThisWorkbook.SlicerCaches(BOROUGH_SLICER).SlicerItems
        If item.HasData And item.Name <> "Unknown" Then
            Application.StatusBar = "Saving the " & item.Name & " report..."
            ShowOnly BOROUGH_SLICER, item.Name
            SaveSheetAsPdf ThisWorkbook.Worksheets(SH_DASHBOARD), folder & ReportFileName(item.Name)
            saved = saved + 1
        End If
    Next item

    ResetFilters
    Application.Cursor = xlDefault
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox saved & " PDF reports saved in " & Format$(Timer - started, "0") & " seconds to:" & vbNewLine & folder, _
           vbInformation, "Borough reports"
    Exit Sub

Failed:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox "The reports were not all saved." & vbNewLine & vbNewLine & Err.Description, vbCritical, "Borough reports"
End Sub

' Saves every dashboard chart as a PNG in reports\charts
Public Sub ExportChartImages()
    Dim folder As String, chartObj As ChartObject, saved As Long
    On Error GoTo Failed
    ProjectFolder "reports"      ' make sure reports exists before reports\charts
    folder = ProjectFolder("reports" & Application.PathSeparator & "charts")
    For Each chartObj In ThisWorkbook.Worksheets(SH_DASHBOARD).ChartObjects
        chartObj.Chart.Export folder & chartObj.Name & ".png", "PNG"
        saved = saved + 1
    Next chartObj
    MsgBox saved & " chart images saved to:" & vbNewLine & folder, vbInformation, "Chart images"
    Exit Sub
Failed:
    MsgBox "The chart images were not saved." & vbNewLine & vbNewLine & Err.Description, vbCritical, "Chart images"
End Sub

' e.g. NYC_Crashes_2025_Queens.pdf
Private Function ReportFileName(ByVal selectionName As String) As String
    ReportFileName = "NYC_Crashes_" & FileSafe(CStr(SettingValue("Setting_PeriodLabel"))) & "_" & FileSafe(selectionName) & ".pdf"
End Function

' The page setup (landscape, one page) is stored with the sheet
Private Sub SaveSheetAsPdf(ByVal ws As Worksheet, ByVal target As String)
    ws.ExportAsFixedFormat Type:=xlTypePDF, fileName:=target, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
End Sub
