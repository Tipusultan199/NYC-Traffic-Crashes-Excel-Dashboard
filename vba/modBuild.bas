Attribute VB_Name = "modBuild"
'==============================================================================
' modBuild: one-time builder for NYC_Traffic_Crashes_Dashboard.xlsm.
' The build script runs each Step function in order, then removes this module.
' Every Step returns "OK..." or "ERROR in <step> [<part>]: <message>".
'==============================================================================
Option Explicit

Private mStep As String
Private cInk As Long, cInk2 As Long, cGrid As Long, cAxis As Long, cPlane As Long, cWhite As Long
Private cBorder As Long, cBlue As Long, cOrange As Long, cAqua As Long
Private cInputFill As Long, cInputInk As Long, cHeaderFill As Long

Private Declare PtrSafe Function UnregisterApplicationRestart Lib "kernel32" () As Long

'------------------------------------------------------------------------------
' Step 0: if this hidden build instance of Excel crashes, Windows should not reopen it on screen
'------------------------------------------------------------------------------
Public Function Step0_NoRestart() As String
    If UnregisterApplicationRestart() = 0 Then
        Step0_NoRestart = "OK: automatic restart switched off for this Excel process"
    Else
        Step0_NoRestart = "OK: automatic restart could not be switched off (continuing)"
    End If
End Function

'------------------------------------------------------------------------------
' Step 1: theme, fonts and sheets
'------------------------------------------------------------------------------
Public Function Step1_Setup() As String
    Dim wb As Workbook, ws As Worksheet, sheetNames As Variant, i As Long
    On Error GoTo Failed
    InitPalette
    Set wb = ThisWorkbook
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    mStep = "theme fonts"
    wb.Theme.ThemeFontScheme.MajorFont.Item(msoThemeLatin).Name = "Arial"
    wb.Theme.ThemeFontScheme.MinorFont.Item(msoThemeLatin).Name = "Arial"

    mStep = "theme colors"
    With wb.Theme.ThemeColorScheme
        .Colors(msoThemeDark1).RGB = cInk
        .Colors(msoThemeLight1).RGB = cWhite
        .Colors(msoThemeDark2).RGB = Hx("0E3D7E")
        .Colors(msoThemeLight2).RGB = cPlane
        .Colors(msoThemeAccent1).RGB = cBlue
        .Colors(msoThemeAccent2).RGB = cOrange
        .Colors(msoThemeAccent3).RGB = cAqua
        .Colors(msoThemeAccent4).RGB = Hx("F2A600")
        .Colors(msoThemeAccent5).RGB = Hx("EE7FAC")
        .Colors(msoThemeAccent6).RGB = Hx("008A17")
    End With

    mStep = "normal style"
    wb.Styles("Normal").Font.Name = "Arial"
    wb.Styles("Normal").Font.Size = 10

    mStep = "sheets"
    Do While wb.Worksheets.Count > 1
        wb.Worksheets(wb.Worksheets.Count).Delete
    Loop
    sheetNames = Array("Dashboard", "Heatmap", "ZIP Explorer", "Map", "Data Quality", "Pivots", "Mappings", _
                       "Data", "Settings", "About", "Lists")
    wb.Worksheets(1).Name = sheetNames(0)
    For i = 1 To UBound(sheetNames)
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetNames(i)
    Next i

    mStep = "sheet views"
    For Each ws In wb.Worksheets
        ws.Activate
        ActiveWindow.DisplayGridlines = (ws.Name = "Data" Or ws.Name = "Lists")
        ActiveWindow.Zoom = 100
    Next ws
    For i = 0 To 3
        wb.Worksheets(sheetNames(i)).Tab.Color = cBlue
    Next i
    wb.Worksheets("Data Quality").Tab.Color = cOrange

    Step1_Setup = "OK"
    Exit Function
Failed:
    Step1_Setup = Fail("Step1_Setup")
End Function

'------------------------------------------------------------------------------
' Step 2: Power Query query, loaded to the table tblCrashes on the Data sheet
'------------------------------------------------------------------------------
Public Function Step2_Data(ByVal mCode As String, ByVal csvPath As String) As String
    Dim ws As Worksheet, lo As ListObject, started As Single
    On Error GoTo Failed
    InitPalette
    Set ws = ThisWorkbook.Worksheets("Data")
    started = Timer

    mStep = "add query"
    ThisWorkbook.Queries.Add Name:="qCrashes", Formula:=Replace(mCode, "{{DATA_PATH}}", csvPath), _
        Description:="Loads and cleans NYC police-reported crashes from the CSV in the data folder."

    mStep = "create query table"
    Set lo = ws.ListObjects.Add(SourceType:=xlSrcExternal, _
        Source:="OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=qCrashes;Extended Properties=""""", _
        Destination:=ws.Range("A1"))
    lo.Name = "tblCrashes"

    mStep = "refresh query"
    With lo.QueryTable
        .CommandType = xlCmdSql
        .CommandText = Array("SELECT * FROM [qCrashes]")
        .RowNumbers = False
        .FillAdjacentFormulas = False
        .PreserveFormatting = True
        .RefreshOnFileOpen = False
        .BackgroundQuery = False
        .RefreshStyle = xlInsertDeleteCells
        .SavePassword = False
        .SaveData = True
        .AdjustColumnWidth = False
        .RefreshPeriod = 0
        .PreserveColumnInfo = True
        .Refresh BackgroundQuery:=False
    End With

    mStep = "connection settings"
    With lo.QueryTable.WorkbookConnection
        .RefreshWithRefreshAll = False
        .Description = "Power Query qCrashes. The RefreshData macro points it at the CSV next to the workbook, then refreshes it."
    End With

    mStep = "data formats"
    lo.TableStyle = "TableStyleLight1"
    lo.ListColumns("CrashDate").DataBodyRange.NumberFormat = "yyyy-mm-dd"
    lo.ListColumns("ZIP").DataBodyRange.NumberFormat = "0"
    lo.ListColumns("Latitude").DataBodyRange.NumberFormat = "0.000000"
    lo.ListColumns("Longitude").DataBodyRange.NumberFormat = "0.000000"
    lo.HeaderRowRange.Font.Bold = True
    ws.Range(ws.Columns(1), ws.Columns(lo.ListColumns.Count)).ColumnWidth = 13
    lo.ListColumns("CollisionID").Range.ColumnWidth = 35
    lo.ListColumns("OnStreet").Range.ColumnWidth = 30
    lo.ListColumns("Factor1").Range.ColumnWidth = 34
    lo.ListColumns("FactorGroup").Range.ColumnWidth = 28
    lo.ListColumns("Vehicle1").Range.ColumnWidth = 24
    lo.ListColumns("VehicleCategory").Range.ColumnWidth = 18
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True

    Step2_Data = "OK: " & lo.ListRows.Count & " rows, " & lo.ListColumns.Count & " columns in " & Format$(Timer - started, "0") & " s"
    Exit Function
Failed:
    Step2_Data = Fail("Step2_Data")
End Function

'------------------------------------------------------------------------------
' Step 3: Settings sheet and its named cells
'------------------------------------------------------------------------------
Public Function Step3_Settings(ByVal csvPath As String) As String
    Dim ws As Worksheet, fileName As String
    On Error GoTo Failed
    InitPalette
    Set ws = ThisWorkbook.Worksheets("Settings")
    fileName = Mid$(csvPath, InStrRev(csvPath, "\") + 1)

    mStep = "settings layout"
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 28
    ws.Columns("C").ColumnWidth = 52
    ws.Columns("D").ColumnWidth = 72
    SheetTitle ws, "Settings", "Yellow cells are inputs. To load another period, change the dates and click Download latest data. The macros fill in the other values."
    HeaderRow ws.Range("B5:D5"), Array("Setting", "Value", "Notes")

    mStep = "settings rows"
    AddSetting ws, 6, "Data file", fileName, "@", True, "Setting_FileName", "The CSV in the data folder that Refresh data loads."
    AddSetting ws, 7, "Download start date", DateSerial(2025, 1, 1), "yyyy-mm-dd", True, "Setting_StartDate", "First crash date to download from NYC Open Data."
    AddSetting ws, 8, "Download end date", DateSerial(2025, 12, 31), "yyyy-mm-dd", True, "Setting_EndDate", "Last crash date to download."
    AddSetting ws, 9, "NYC Open Data API", "https://data.cityofnewyork.us/resource/h9gi-nx95.csv", "@", True, "Setting_ApiEndpoint", _
        "Motor Vehicle Collisions - Crashes (dataset h9gi-nx95), published by the NYPD."
    AddSetting ws, 10, "Valid latitude, minimum", 40.45, "0.00", True, "Setting_LatMin", "A box around New York City. The data audit flags coordinates outside it."
    AddSetting ws, 11, "Valid latitude, maximum", 40.95, "0.00", True, "Setting_LatMax", ""
    AddSetting ws, 12, "Valid longitude, minimum", -74.3, "0.00", True, "Setting_LonMin", ""
    AddSetting ws, 13, "Valid longitude, maximum", -73.65, "0.00", True, "Setting_LonMax", ""
    AddSetting ws, 14, "Major issue threshold", 0.05, "0%", True, "Setting_MajorShare", "Audit checks that flag this share of records or more are marked Major."
    AddSetting ws, 16, "Data period", _
        "=LET(first,MIN(tblCrashes[CrashDate]),last,MAX(tblCrashes[CrashDate]),IF(YEAR(first)=YEAR(last),TEXT(first,""yyyy""),TEXT(first,""yyyy"")&""-""&TEXT(last,""yyyy"")))", _
        "General", False, "Setting_PeriodLabel", "Years in the loaded data. Used in titles and report file names."
    AddSetting ws, 17, "Records loaded", "=ROWS(tblCrashes)", "#,##0", False, "Setting_RowCount", "Rows in tblCrashes."
    AddSetting ws, 18, "Last download", FileDateTime(csvPath), "mmm d, yyyy h:mm AM/PM", False, "Setting_LastDownload", "Stamped by DownloadLatestData."
    AddSetting ws, 19, "Last data refresh", Now, "mmm d, yyyy h:mm AM/PM", False, "Setting_LastRefresh", "Stamped by RefreshData."
    AddSetting ws, 20, "Last data audit", "Not run yet", "mmm d, yyyy h:mm AM/PM", False, "Setting_LastAudit", "Stamped by RunDataAudit."

    mStep = "settings buttons"
    AddButton ws, "Download latest data", "DownloadLatestData", ws.Range("B22").Left, ws.Range("B22").Top, 150, 24, True
    AddButton ws, "Refresh data", "RefreshData", ws.Range("B22").Left + 160, ws.Range("B22").Top, 110, 24, False

    Step3_Settings = "OK"
    Exit Function
Failed:
    Step3_Settings = Fail("Step3_Settings")
End Function

'------------------------------------------------------------------------------
' Step 4: hidden Lists sheet (drop-down lists, map data) and the TOPN LAMBDA
'------------------------------------------------------------------------------
Public Function Step4_Lists() As String
    Dim ws As Worksheet, nm As Name
    On Error GoTo Failed
    InitPalette
    Set ws = ThisWorkbook.Worksheets("Lists")

    mStep = "zip list"
    ws.Range("A1").Value = "ZIP codes (ZIP Explorer drop-down)"
    ws.Range("A2").Formula2 = "=SORT(UNIQUE(FILTER(tblCrashes[ZIP],tblCrashes[ZIP]<>"""")))"
    AddName "ZipList", "=Lists!$A$2#"

    mStep = "borough list"
    ws.Range("C1").Value = "Boroughs (Heatmap and Map drop-downs)"
    ws.Range("C2").Formula2 = "=VSTACK(""All boroughs"",SORT(UNIQUE(tblCrashes[Borough])))"
    AddName "BoroughList", "=Lists!$C$2#"

    mStep = "measure list"
    ws.Range("E1").Value = "Heatmap measures"
    ws.Range("E2").Value = "Crashes"
    ws.Range("E3").Value = "People injured"
    ws.Range("E4").Value = "Pedestrians and cyclists injured"
    ws.Range("E5").Value = "People killed"
    AddName "MeasureList", "=Lists!$E$2:$E$5"

    mStep = "map lists"
    ws.Range("G1").Value = "Map: pedestrian or cyclist injured, longitude"
    ws.Range("H1").Value = "latitude"
    ws.Range("I1").Value = "Map: someone died, longitude"
    ws.Range("J1").Value = "latitude"
    ws.Range("G2").Formula2 = "=FILTER(tblCrashes[Longitude]," & MapKeep("(tblCrashes[VulnerableInjured]>0)") & ","""")"
    ws.Range("H2").Formula2 = "=FILTER(tblCrashes[Latitude]," & MapKeep("(tblCrashes[VulnerableInjured]>0)") & ","""")"
    ws.Range("I2").Formula2 = "=FILTER(tblCrashes[Longitude]," & MapKeep("(tblCrashes[FatalCrash]=1)") & ","""")"
    ws.Range("J2").Formula2 = "=FILTER(tblCrashes[Latitude]," & MapKeep("(tblCrashes[FatalCrash]=1)") & ","""")"
    AddName "MapInjuredLon", "=Lists!$G$2#"
    AddName "MapInjuredLat", "=Lists!$H$2#"
    AddName "MapFatalLon", "=Lists!$I$2#"
    AddName "MapFatalLat", "=Lists!$J$2#"

    mStep = "TOPN lambda"
    Set nm = ThisWorkbook.Names.Add(Name:="TOPN", RefersTo:= _
        "=LAMBDA(items,top_n,LET(uniq,UNIQUE(items),counts,BYROW(uniq,LAMBDA(val,SUM(--(items=val)))),TAKE(SORTBY(HSTACK(uniq,counts),counts,-1),MIN(top_n,ROWS(uniq)))))")
    nm.Comment = "TOPN(items, top_n): the top_n most frequent values in a list and how often each appears, most frequent first."

    ws.Columns("A:J").ColumnWidth = 16
    Step4_Lists = "OK"
    Exit Function
Failed:
    Step4_Lists = Fail("Step4_Lists")
End Function

'------------------------------------------------------------------------------
' Step 5: one pivot cache on tblCrashes and the seven pivot tables
'------------------------------------------------------------------------------
Public Function Step5_Pivots() As String
    Dim ws As Worksheet, pc As PivotCache, pt As PivotTable
    On Error GoTo Failed
    InitPalette
    Set ws = ThisWorkbook.Worksheets("Pivots")
    SheetTitle ws, "Pivot tables behind the dashboard", _
        "All seven pivot tables share one pivot cache on tblCrashes, so the dashboard slicers and timeline filter every one. Each table is also the table view of a dashboard chart."
    SetWidths ws, Array("A", 2, "B", 30, "C", 12, "D", 3, "E", 12, "F", 10, "G", 14, "H", 3, "I", 10, "J", 10, "K", 3, _
        "L", 10, "M", 10, "N", 3, "O", 44, "P", 10, "Q", 3, "R", 16, "S", 12, "T", 10, "U", 10, "V", 3, "W", 20, "X", 10)

    mStep = "pivot cache"
    Set pc = ThisWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:="tblCrashes", Version:=xlPivotTableVersion15)

    mStep = "ptKPI"
    Set pt = NewPivot(pc, ws, "B12", "ptKPI", "KPI cards", "Read by GETPIVOTDATA.")
    pc.MissingItemsLimit = xlMissingItemsNone
    AddValue pt, "CollisionID", "Crashes", xlCount, "#,##0"
    AddValue pt, "PersonsInjured", "People injured", xlSum, "#,##0"
    AddValue pt, "PersonsKilled", "People killed", xlSum, "#,##0"
    AddValue pt, "PedKilled", "Pedestrians killed", xlSum, "#,##0"
    AddValue pt, "CyclistKilled", "Cyclists killed", xlSum, "#,##0"
    AddValue pt, "MotoristKilled", "Motorists killed", xlSum, "#,##0"
    AddValue pt, "VulnerableInjured", "Pedestrians and cyclists injured", xlSum, "#,##0"
    AddValue pt, "InjuryCrash", "Injury crashes", xlSum, "#,##0"
    AddValue pt, "FatalCrash", "Fatal crashes", xlSum, "#,##0"
    AddValue pt, "CrashDate", "First crash date", xlMin, "mmm d, yyyy"
    AddValue pt, "CrashDate", "Last crash date", xlMax, "mmm d, yyyy"
    pt.DataPivotField.Orientation = xlRowField
    SetPage pt, "Borough"
    pt.ManualUpdate = False

    mStep = "ptMonth"
    Set pt = NewPivot(pc, ws, "E12", "ptMonth", "By month", "Line chart.")
    SetRow pt, "Month"
    AddValue pt, "CollisionID", "Crashes", xlCount, "#,##0"
    AddValue pt, "PersonsInjured", "People injured", xlSum, "#,##0"
    pt.ManualUpdate = False
    pt.PivotFields("Month").AutoSort xlAscending, "Month"

    mStep = "ptHour"
    Set pt = NewPivot(pc, ws, "I12", "ptHour", "By hour", "Column chart.")
    SetRow pt, "Hour"
    AddValue pt, "CollisionID", "Crashes", xlCount, "#,##0"
    pt.ManualUpdate = False
    pt.PivotFields("Hour").AutoSort xlAscending, "Hour"

    mStep = "ptWeekday"
    Set pt = NewPivot(pc, ws, "L12", "ptWeekday", "By day of week", "Column chart.")
    SetRow pt, "Weekday"
    AddValue pt, "CollisionID", "Crashes", xlCount, "#,##0"
    pt.ManualUpdate = False
    pt.PivotFields("Weekday").AutoSort xlAscending, "Weekday"

    mStep = "ptFactor"
    Set pt = NewPivot(pc, ws, "O12", "ptFactor", "Top 10 contributing factors", "Not specified is filtered out.")
    SetRow pt, "Factor1"
    AddValue pt, "CollisionID", "Crashes", xlCount, "#,##0"
    SetPage pt, "FactorGroup"
    pt.ManualUpdate = False
    With pt.PivotFields("FactorGroup")
        .EnableMultiplePageItems = True
        .PivotItems("Not specified").Visible = False
    End With
    With pt.PivotFields("Factor1")
        .AutoSort xlDescending, "Crashes"
        .PivotFilters.Add2 Type:=xlTopCount, DataField:=pt.DataFields("Crashes"), Value1:=10
    End With

    mStep = "ptBorough"
    Set pt = NewPivot(pc, ws, "R12", "ptBorough", "People injured by borough", "Stacked bar chart.")
    SetRow pt, "Borough"
    AddValue pt, "PedInjured", "Pedestrians", xlSum, "#,##0"
    AddValue pt, "CyclistInjured", "Cyclists", xlSum, "#,##0"
    AddValue pt, "MotoristInjured", "Motorists", xlSum, "#,##0"
    pt.ManualUpdate = False
    OrderBoroughs pt

    mStep = "ptVehicle"
    Set pt = NewPivot(pc, ws, "W12", "ptVehicle", "By vehicle type", "Bar chart.")
    SetRow pt, "VehicleCategory"
    AddValue pt, "CollisionID", "Crashes", xlCount, "#,##0"
    pt.ManualUpdate = False
    pt.PivotFields("VehicleCategory").AutoSort xlDescending, "Crashes"

    Step5_Pivots = "OK: " & ws.PivotTables.Count & " pivot tables"
    Exit Function
Failed:
    Step5_Pivots = Fail("Step5_Pivots")
End Function

'------------------------------------------------------------------------------
' Step 6: Dashboard (KPI cards, pivot charts, slicers, timeline, buttons)
'------------------------------------------------------------------------------
Public Function Step6_Dashboard() As String
    Dim ws As Worksheet, wsP As Worksheet, pivots As Collection, pt As PivotTable, ptKPI As PivotTable
    Dim kpi As String, pageCell As String, hourTable As String, sep As String
    Dim ch As Chart, sc As SlicerCache, sl As Slicer, cell As Range, i As Long
    Dim x0 As Double, xRight As Double, gap As Double, bandTop As Double, bandH As Double, x As Double
    Dim navSheets As Variant, navCols As Variant, captions As Variant, macros As Variant
    Dim btnW As Double, btnH As Double, btnGap As Double, y As Double
    On Error GoTo Failed
    InitPalette
    Set ws = ThisWorkbook.Worksheets("Dashboard")
    Set wsP = ThisWorkbook.Worksheets("Pivots")
    Set ptKPI = wsP.PivotTables("ptKPI")
    sep = "   " & ChrW(183) & "   "
    Application.ScreenUpdating = False

    mStep = "grid"
    ws.Cells.Interior.Color = cPlane
    ws.Columns("A").ColumnWidth = 1.7
    For i = 0 To 5
        ws.Columns(2 + i * 4).Resize(, 3).ColumnWidth = 10.3
        If i < 5 Then ws.Columns(5 + i * 4).ColumnWidth = 1.3
    Next i
    ws.Columns("Y").ColumnWidth = 1.7
    SetHeights ws, Array(1, 8, 2, 30, 3, 18, 4, 20, 5, 8, 6, 110, 7, 22, 8, 18, 9, 30, 10, 18, 11, 10, _
        12, 215, 13, 10, 14, 215, 15, 8, 16, 30, 17, 8)

    mStep = "header"
    With ws.Range("B2")
        .Formula2 = "=""NYC Traffic Crashes ""&Setting_PeriodLabel"
        .Font.Size = 20
        .Font.Bold = True
        .Font.Color = cInk
        .VerticalAlignment = xlCenter
    End With
    With ws.Range("B3")
        .Formula2 = "=""Police-reported motor vehicle collisions in New York City" & sep & _
            """&TEXT(Setting_RowCount,""#,##0"")&"" crash records" & sep & "Source: NYC Open Data (NYPD)" & sep & _
            "Data refreshed ""&TEXT(Setting_LastRefresh,""mmm d, yyyy"")"
        .Font.Size = 9
        .Font.Color = cInk2
    End With

    mStep = "navigation"
    navSheets = Array("Dashboard", "Heatmap", "ZIP Explorer", "Map", "Data Quality", "Pivots", "Mappings", "Data", "Settings", "About")
    navCols = Array(2, 3, 4, 6, 7, 8, 10, 11, 12, 14)
    For i = 0 To 9
        Set cell = ws.Cells(4, navCols(i))
        If i = 0 Then
            cell.Value = navSheets(i)
            cell.Font.Bold = True
            cell.Font.Size = 9
            cell.Font.Color = cInk
        Else
            AddLink cell, CStr(navSheets(i)), CStr(navSheets(i))
        End If
        cell.VerticalAlignment = xlCenter
    Next i

    mStep = "buttons"
    btnW = 92
    btnH = 22
    btnGap = 6
    x0 = ws.Range("B1").Left
    xRight = ws.Range("X1").Left + ws.Range("X1").Width
    captions = Array("Reset filters", "Refresh data", "Run data audit", "Export PDF", "Borough reports")
    macros = Array("ResetFilters", "RefreshData", "RunDataAudit", "ExportDashboardPDF", "ExportBoroughReports")
    x = xRight - (5 * btnW + 4 * btnGap)
    y = ws.Rows(2).Top + (ws.Rows(2).Height - btnH) / 2
    For i = 0 To 4
        AddButton ws, CStr(captions(i)), CStr(macros(i)), x + i * (btnW + btnGap), y, btnW, btnH, (i = 0)
    Next i

    mStep = "collect pivots"
    Set pivots = New Collection
    For Each pt In wsP.PivotTables
        pivots.Add pt
    Next pt

    mStep = "timeline"
    bandTop = ws.Rows(6).Top
    bandH = ws.Rows(6).Height
    gap = 8
    Set sc = ThisWorkbook.SlicerCaches.Add2(ptKPI, "CrashDate", "Timeline_CrashDate", xlTimeline)
    ConnectAll sc, pivots, ptKPI.Name
    Set sl = sc.Slicers.Add(ws, , "tlCrashDate", "Crash date", bandTop, x0, 360, bandH)
    With sl.TimelineViewState
        .ShowHeader = True
        .ShowSelectionLabel = True
        .ShowTimeLevel = True
        .ShowHorizontalScrollbar = False
        .Level = xlTimelineLevelMonths
    End With

    mStep = "slicers"
    x = x0 + 360 + gap
    AddSlicer ws, ptKPI, pivots, "Borough", "Slicer_Borough", "slcBorough", "Borough", bandTop, x, 180, bandH, 2
    x = x + 180 + gap
    AddSlicer ws, ptKPI, pivots, "Severity", "Slicer_Severity", "slcSeverity", "Severity", bandTop, x, 92, bandH, 1
    x = x + 92 + gap
    AddSlicer ws, ptKPI, pivots, "DayType", "Slicer_DayType", "slcDayType", "Day type", bandTop, x, 92, bandH, 1
    x = x + 92 + gap
    AddSlicer ws, ptKPI, pivots, "VehicleCategory", "Slicer_VehicleCategory", "slcVehicle", "Vehicle type", bandTop, x, xRight - x, bandH, 3

    mStep = "selection line"
    kpi = "Pivots!" & ptKPI.TableRange1.Cells(1, 1).Address
    pageCell = "Pivots!" & ptKPI.PageRange.Cells(1, 2).Address
    With ws.Range("B7")
        .Formula2 = "=IFERROR(""Showing: ""&IF(" & pageCell & "=""(All)"",""all boroughs"",IF(" & pageCell & _
            "=""(Multiple Items)"",""several boroughs""," & pageCell & "))&""" & sep & """&TEXT(" & GPD("First crash date", kpi) & _
            ",""mmm d, yyyy"")&"" to ""&TEXT(" & GPD("Last crash date", kpi) & ",""mmm d, yyyy""),""Showing: no crashes match the filters"")"
        .Font.Size = 9
        .Font.Color = cInk2
        .VerticalAlignment = xlCenter
    End With

    mStep = "kpi cards"
    MakeCard ws, 2, "Crashes", GPD("Crashes", kpi), "#,##0", _
        "TEXT(" & GPD("First crash date", kpi) & ",""mmm d"")&"" to ""&TEXT(" & GPD("Last crash date", kpi) & ",""mmm d, yyyy"")"
    MakeCard ws, 6, "People injured", GPD("People injured", kpi), "#,##0", _
        "TEXT(" & GPD("People injured", kpi) & "/" & GPD("Crashes", kpi) & "*100,""0"")&"" per 100 crashes"""
    MakeCard ws, 10, "People killed", GPD("People killed", kpi), "#,##0", _
        "TEXT(" & GPD("Pedestrians killed", kpi) & ",""#,##0"")&"" pedestrians, ""&TEXT(" & GPD("Cyclists killed", kpi) & ",""#,##0"")&"" cyclists"""
    MakeCard ws, 14, "Pedestrians and cyclists injured", GPD("Pedestrians and cyclists injured", kpi), "#,##0", _
        "TEXT(" & GPD("Pedestrians and cyclists injured", kpi) & "/" & GPD("People injured", kpi) & ",""0%"")&"" of everyone injured"""
    MakeCard ws, 18, "Crashes with an injury", GPD("Injury crashes", kpi) & "/" & GPD("Crashes", kpi), "0.0%", _
        "TEXT(" & GPD("Injury crashes", kpi) & ",""#,##0"")&"" crashes hurt someone"""
    hourTable = "Pivots!" & wsP.PivotTables("ptHour").TableRange1.Cells(2, 1).Resize(30, 2).Address
    MakeCard ws, 22, "Busiest hour", _
        "LET(tbl," & hourTable & ",hrs,INDEX(tbl,,1),cnt,INDEX(tbl,,2),keep,ISNUMBER(hrs)*ISNUMBER(cnt)," & _
        "peak,XLOOKUP(MAX(FILTER(cnt,keep)),FILTER(cnt,keep),FILTER(hrs,keep))," & _
        "TEXT(peak/24,""h AM/PM"")&"" to ""&TEXT(MOD(peak+1,24)/24,""h AM/PM""))", "General", _
        "LET(tbl," & hourTable & ",hrs,INDEX(tbl,,1),cnt,INDEX(tbl,,2)," & _
        "TEXT(MAX(FILTER(cnt,ISNUMBER(hrs)*ISNUMBER(cnt))),""#,##0"")&"" crashes in that hour"")"

    mStep = "chart: month"
    Set ch = AddPivotChart(ws, wsP.PivotTables("ptMonth"), xlLineMarkers, ChartBox(ws, 12, 2, 8), "chtMonthly", _
        "Crashes and injuries by month", "Number of crashes and of people injured")
    StyleLines ch, Array(cBlue, cOrange)
    ch.Axes(xlValue).MinimumScale = 0

    mStep = "chart: hour"
    Set ch = AddPivotChart(ws, wsP.PivotTables("ptHour"), xlColumnClustered, ChartBox(ws, 12, 10, 16), "chtHour", _
        "Crashes by hour of day", "0 = midnight to 1 AM, 17 = 5 to 6 PM")
    ColorBars ch, Array(cBlue), 40, False
    ch.Axes(xlCategory).TickLabelSpacing = 3

    mStep = "chart: weekday"
    Set ch = AddPivotChart(ws, wsP.PivotTables("ptWeekday"), xlColumnClustered, ChartBox(ws, 12, 18, 24), "chtWeekday", _
        "Crashes by day of week", "")
    ColorBars ch, Array(cBlue), 60, False

    mStep = "chart: factors"
    Set ch = AddPivotChart(ws, wsP.PivotTables("ptFactor"), xlBarClustered, ChartBox(ws, 14, 2, 8), "chtFactors", _
        "Top 10 contributing factors", "First vehicle; crashes with no factor given are left out")
    ColorBars ch, Array(cBlue), 50, False
    TopDownBars ch

    mStep = "chart: borough"
    Set ch = AddPivotChart(ws, wsP.PivotTables("ptBorough"), xlBarStacked, ChartBox(ws, 14, 10, 16), "chtBorough", _
        "People injured by borough", "By road user")
    ColorBars ch, Array(cBlue, cOrange, cAqua), 50, True
    TopDownBars ch

    mStep = "chart: vehicle"
    Set ch = AddPivotChart(ws, wsP.PivotTables("ptVehicle"), xlBarClustered, ChartBox(ws, 14, 18, 24), "chtVehicle", _
        "Crashes by vehicle type", "First vehicle; free-text types grouped into categories")
    ColorBars ch, Array(cBlue), 40, False
    TopDownBars ch

    mStep = "footer"
    With ws.Range("B16:X16")
        .Merge
        .WrapText = True
        .VerticalAlignment = xlTop
        .Font.Size = 8
        .Font.Color = cInk2
    End With
    ws.Range("B16").Value = "Source: NYC Open Data, Motor Vehicle Collisions - Crashes (dataset h9gi-nx95), from NYPD crash reports. " & _
        "Police file a report when someone is injured or killed, or when damage is at least $1,000. Counts by road user do not " & _
        "always add up to the totals (see Data Quality). Contributing factor and vehicle type are for the first vehicle listed."

    mStep = "page setup"
    Application.PrintCommunication = False
    With ws.PageSetup
        .PrintArea = "$A$1:$Y$17"
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .LeftMargin = Application.InchesToPoints(0.25)
        .RightMargin = Application.InchesToPoints(0.25)
        .TopMargin = Application.InchesToPoints(0.3)
        .BottomMargin = Application.InchesToPoints(0.3)
        .HeaderMargin = 0
        .FooterMargin = 0
        .CenterHorizontally = True
        .CenterVertically = True
    End With
    Application.PrintCommunication = True

    mStep = "window"
    ws.Activate
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 90
    ws.Range("A1").Select

    Step6_Dashboard = "OK: " & ws.ChartObjects.Count & " charts, " & ThisWorkbook.SlicerCaches.Count & " slicer caches"
    Exit Function
Failed:
    Step6_Dashboard = Fail("Step6_Dashboard")
End Function

'------------------------------------------------------------------------------
' Step 7: Heatmap (hour x weekday, one dynamic array formula)
'------------------------------------------------------------------------------
Public Function Step7_Heatmap() As String
    Dim ws As Worksheet, grid As Range, cs As ColorScale, fc As FormatCondition, steps As Variant, i As Long
    On Error GoTo Failed
    InitPalette
    Set ws = ThisWorkbook.Worksheets("Heatmap")
    SetWidths ws, Array("A", 2, "B", 10, "C", 9, "D", 9, "E", 9, "F", 9, "G", 9, "H", 9, "I", 9, "J", 10, "K", 3, "L", 80)
    SheetTitle ws, "When do crashes happen?", _
        "Crashes by hour and day of the week. Choose a borough and a measure: the whole grid is one dynamic array formula (LET, SEQUENCE and COUNTIFS or SUMIFS)."

    mStep = "inputs"
    InputCell ws, 5, "Borough", "C5:E5", "All boroughs", "=BoroughList"
    InputCell ws, 6, "Measure", "C6:F6", "Crashes", "=MeasureList"

    mStep = "grid formulas"
    ws.Range("B8").Value = "Hour"
    ws.Range("C8").Formula2 = "=TEXT(SEQUENCE(1,7,2),""ddd"")"
    ws.Range("J8").Value = "Total"
    ws.Range("B9").Formula2 = "=TEXT(SEQUENCE(24,1,0)/24,""h AM/PM"")"
    ws.Range("C9").Formula2 = "=LET(boro,$C$5,measure_name,$C$6,hour_list,SEQUENCE(24,1,0),day_list,SEQUENCE(1,7)," & _
        "boro_rule,IF(boro=""All boroughs"",""<>"",boro)," & _
        "IF(measure_name=""Crashes""," & _
        "COUNTIFS(tblCrashes[Hour],hour_list,tblCrashes[WeekdayNum],day_list,tblCrashes[Borough],boro_rule)," & _
        "SUMIFS(CHOOSE(XMATCH(measure_name,{""People injured"",""Pedestrians and cyclists injured"",""People killed""})," & _
        "tblCrashes[PersonsInjured],tblCrashes[VulnerableInjured],tblCrashes[PersonsKilled])," & _
        "tblCrashes[Hour],hour_list,tblCrashes[WeekdayNum],day_list,tblCrashes[Borough],boro_rule)))"
    ws.Range("J9").Formula2 = "=BYROW(C9#,LAMBDA(hour_row,SUM(hour_row)))"
    ws.Range("B33").Value = "Total"
    ws.Range("C33").Formula2 = "=BYCOL(C9#,LAMBDA(day_col,SUM(day_col)))"
    ws.Range("J33").Formula2 = "=SUM(C9#)"

    mStep = "grid format"
    Set grid = ws.Range("C9:I32")
    With ws.Range("B8:J8")
        .Font.Bold = True
        .Font.Color = cInk2
        .HorizontalAlignment = xlCenter
    End With
    ws.Range("B8").HorizontalAlignment = xlLeft
    With ws.Range("B9:J33")
        .NumberFormat = "#,##0"
        .HorizontalAlignment = xlCenter
        .Font.Size = 9
    End With
    ws.Range("B9:B33").HorizontalAlignment = xlLeft
    ws.Range("B9:B32").Font.Color = cInk2
    ws.Range("J9:J33").Font.Bold = True
    ws.Range("B33:I33").Font.Bold = True
    ws.Range("B33:J33").Borders(xlEdgeTop).Color = cAxis
    With grid.Borders
        .LineStyle = xlContinuous
        .Color = cWhite
        .Weight = xlMedium
    End With
    ws.Rows("9:32").RowHeight = 16

    mStep = "color scale"
    ws.Activate
    ws.Range("C9").Select
    Set cs = grid.FormatConditions.AddColorScale(ColorScaleType:=3)
    cs.ColorScaleCriteria(1).Type = xlConditionValueLowestValue
    cs.ColorScaleCriteria(1).FormatColor.Color = Hx("F7FBFF")
    cs.ColorScaleCriteria(2).Type = xlConditionValuePercentile
    cs.ColorScaleCriteria(2).Value = 50
    cs.ColorScaleCriteria(2).FormatColor.Color = Hx("84B9F3")
    cs.ColorScaleCriteria(3).Type = xlConditionValueHighestValue
    cs.ColorScaleCriteria(3).FormatColor.Color = Hx("0E3D7E")
    Set fc = grid.FormatConditions.Add(Type:=xlExpression, Formula1:="=C9>=PERCENTILE($C$9:$I$32,0.75)")
    fc.Font.Color = cWhite

    mStep = "scale legend"
    ws.Range("B35").Value = "Scale"
    steps = Array("F7FBFF", "D6E8FB", "B0D2F7", "84B9F3", "5A97DE", "3468B3", "0E3D7E")
    For i = 0 To 6
        ws.Cells(35, 3 + i).Interior.Color = Hx(CStr(steps(i)))
    Next i
    ws.Range("C36").Value = "Fewer"
    ws.Range("I36").Value = "More"
    ws.Range("I36").HorizontalAlignment = xlRight
    ws.Range("B35:I36").Font.Size = 9
    ws.Range("B35:I36").Font.Color = cInk2

    mStep = "insights"
    SectionHeader ws.Range("L8"), "What stands out"
    ws.Range("L9").Formula2 = "=LET(grid,C9#,top,MAX(grid),pos,XMATCH(top,TOCOL(grid)),""Busiest: ""&INDEX(C8#,1,MOD(pos-1,7)+1)&"" at ""&INDEX(B9#,INT((pos-1)/7)+1,1)&"" (""&TEXT(top,""#,##0"")&"")"")"
    ws.Range("L10").Formula2 = "=LET(grid,C9#,low,MIN(grid),pos,XMATCH(low,TOCOL(grid)),""Quietest: ""&INDEX(C8#,1,MOD(pos-1,7)+1)&"" at ""&INDEX(B9#,INT((pos-1)/7)+1,1)&"" (""&TEXT(low,""#,##0"")&"")"")"
    ws.Range("L11").Formula2 = "=LET(grid,C9#,IFERROR(""Monday to Friday: ""&TEXT(SUM(TAKE(grid,,5))/SUM(grid),""0%"")&"" of the total, on 5 of the 7 days (71%)"",""""))"
    ws.Range("L12").Formula2 = "=""Across the city, ""&TEXT(COUNTIFS(tblCrashes[CrashTime],""00:00""),""#,##0"")&"" crashes were logged at exactly 00:00, which can mean the time was not known, so the 12 AM row may be inflated."""
    With ws.Range("L9:L12")
        .WrapText = True
        .VerticalAlignment = xlTop
        .Font.Color = cInk
    End With
    ws.Rows(12).RowHeight = 28

    SetupPage ws, xlLandscape
    Step7_Heatmap = "OK"
    Exit Function
Failed:
    Step7_Heatmap = Fail("Step7_Heatmap")
End Function

'------------------------------------------------------------------------------
' Step 8: ZIP Explorer (dynamic arrays and the TOPN LAMBDA)
'------------------------------------------------------------------------------
Public Function Step8_ZipExplorer() As String
    Dim ws As Worksheet, topZip As Variant, sg As SparklineGroup, bar As Databar
    On Error GoTo Failed
    InitPalette
    Set ws = ThisWorkbook.Worksheets("ZIP Explorer")
    SetWidths ws, Array("A", 2, "B", 18, "C", 9, "D", 32, "E", 10, "F", 10, "G", 36, "H", 18)
    SheetTitle ws, "ZIP code explorer", _
        "Pick a ZIP code. Everything below is built with dynamic array formulas (FILTER, SORTBY, UNIQUE, XLOOKUP, LET) and TOPN, a custom LAMBDA function."

    mStep = "default zip"
    ws.Range("Z1").Formula2 = "=INDEX(SORTBY(ZipList,COUNTIFS(tblCrashes[ZIP],ZipList),-1),1)"
    topZip = ws.Range("Z1").Value
    ws.Range("Z1").ClearContents
    InputCell ws, 5, "ZIP code", "C5", topZip, "=ZipList"

    mStep = "profile"
    SectionHeader ws.Range("D7"), "Profile"
    ProfileRow ws, 8, "Borough", "=IFERROR(XLOOKUP(1,(tblCrashes[ZIP]=$C$5)*(tblCrashes[Borough]<>""Unknown""),tblCrashes[Borough]),""Unknown"")", "General"
    ProfileRow ws, 9, "Crashes", "=COUNTIFS(tblCrashes[ZIP],$C$5)", "#,##0"
    ProfileRow ws, 10, "People injured", "=SUMIFS(tblCrashes[PersonsInjured],tblCrashes[ZIP],$C$5)", "#,##0"
    ProfileRow ws, 11, "People killed", "=SUMIFS(tblCrashes[PersonsKilled],tblCrashes[ZIP],$C$5)", "#,##0"
    ProfileRow ws, 12, "Pedestrians and cyclists injured", "=SUMIFS(tblCrashes[VulnerableInjured],tblCrashes[ZIP],$C$5)", "#,##0"
    ProfileRow ws, 13, "Rank by crashes", "=LET(zips,ZipList,counts,COUNTIFS(tblCrashes[ZIP],zips),""#""&XMATCH($C$5,SORTBY(zips,counts,-1))&"" of ""&ROWS(zips))", "General"
    ProfileRow ws, 14, "Share of city crashes", "=E9/ROWS(tblCrashes)", "0.0%"
    ProfileRow ws, 15, "Monthly trend", "", "General"

    mStep = "months"
    SectionHeader ws.Range("G7"), "Crashes by month"
    ws.Range("G8").Formula2 = "=TEXT(DATE(2000,SEQUENCE(12),1),""mmmm"")"
    ws.Range("H8").Formula2 = "=COUNTIFS(tblCrashes[ZIP],$C$5,tblCrashes[MonthNum],SEQUENCE(12))"
    ws.Range("H8:H19").NumberFormat = "#,##0"
    Set bar = ws.Range("H8:H19").FormatConditions.AddDatabar
    bar.MinPoint.Modify newtype:=xlConditionValueNumber, newvalue:=0
    bar.BarColor.Color = cBlue
    bar.BarFillType = xlDataBarFillSolid
    bar.BarBorder.Type = xlDataBarBorderNone

    mStep = "sparkline"
    ws.Range("E15:F15").Merge
    ws.Rows(15).RowHeight = 28
    Set sg = ws.Range("E15").SparklineGroups.Add(Type:=xlSparkLine, SourceData:="'ZIP Explorer'!H8:H19")
    sg.SeriesColor.Color = cBlue
    sg.LineWeight = 1.5
    sg.Points.Highpoint.Visible = True
    sg.Points.Highpoint.Color.Color = cOrange

    mStep = "top lists"
    SectionHeader ws.Range("B7"), "Vehicle types involved"
    ws.Range("B8").Formula2 = "=TOPN(FILTER(tblCrashes[VehicleCategory],tblCrashes[ZIP]=$C$5,""None""),5)"
    SectionHeader ws.Range("B21"), "Severity"
    ws.Range("B22").Formula2 = "=LET(levels,{""Fatal"";""Injury"";""No injury""},HSTACK(levels,COUNTIFS(tblCrashes[ZIP],$C$5,tblCrashes[Severity],levels)))"
    SectionHeader ws.Range("D21"), "Top streets"
    ws.Range("D22").Formula2 = "=TOPN(FILTER(tblCrashes[OnStreet],(tblCrashes[ZIP]=$C$5)*(tblCrashes[OnStreet]<>""Unknown""),""None""),5)"
    SectionHeader ws.Range("G21"), "Top contributing factors"
    ws.Range("G22").Formula2 = "=TOPN(FILTER(tblCrashes[Factor1],(tblCrashes[ZIP]=$C$5)*(tblCrashes[FactorGroup]<>""Not specified""),""None""),5)"
    ws.Range("C8:C12").NumberFormat = "#,##0"
    ws.Range("C22:C24").NumberFormat = "#,##0"
    ws.Range("E22:E26").NumberFormat = "#,##0"
    ws.Range("H22:H26").NumberFormat = "#,##0"

    mStep = "recent crashes"
    SectionHeader ws.Range("B28"), "Most recent crashes with injuries or deaths"
    HeaderRow ws.Range("B29:H29"), Array("Date", "Time", "Street", "Injured", "Killed", "Contributing factor", "Vehicle type")
    ws.Range("B30").Formula2 = "=IFERROR(LET(zipcode,$C$5,hits,FILTER(HSTACK(tblCrashes[CrashDate],tblCrashes[CrashTime]," & _
        "tblCrashes[OnStreet],tblCrashes[PersonsInjured],tblCrashes[PersonsKilled],tblCrashes[Factor1],tblCrashes[VehicleCategory])," & _
        "(tblCrashes[ZIP]=zipcode)*((tblCrashes[PersonsInjured]+tblCrashes[PersonsKilled])>0))," & _
        "TAKE(SORTBY(hits,CHOOSECOLS(hits,1),-1,CHOOSECOLS(hits,2),-1),10)),""No crashes with injuries"")"
    ws.Range("B30:B39").NumberFormat = "mmm d, yyyy"
    ws.Range("B30:B39").HorizontalAlignment = xlLeft
    ws.Range("E30:F39").NumberFormat = "0"
    ws.Range("E30:F39").HorizontalAlignment = xlCenter

    SetupPage ws, xlLandscape
    Step8_ZipExplorer = "OK: default ZIP " & topZip
    Exit Function
Failed:
    Step8_ZipExplorer = Fail("Step8_ZipExplorer")
End Function

'------------------------------------------------------------------------------
' Step 9: Map (XY scatter of crash coordinates, fed by spill ranges)
'------------------------------------------------------------------------------
Public Function Step9_Map() As String
    Dim ws As Worksheet, shp As Shape, ch As Chart, s As Series, wbRef As String
    On Error GoTo Failed
    InitPalette
    Set ws = ThisWorkbook.Worksheets("Map")
    wbRef = "='" & ThisWorkbook.Name & "'!"
    SetWidths ws, Array("A", 2, "B", 9.5, "C", 9.5, "D", 9.5, "E", 9.5, "F", 9.5, "G", 9.5, "H", 9.5, "I", 9.5, "J", 9.5, _
        "K", 3, "L", 16, "M", 13, "N", 15, "O", 13, "P", 17)
    SheetTitle ws, "Where pedestrians and cyclists get hurt", _
        "Each dot is one crash with a usable location. Blue: a pedestrian or cyclist was injured. Orange: someone died. Choose a borough to show only its crashes."

    mStep = "inputs"
    InputCell ws, 5, "Borough", "C5:D5", "All boroughs", "=BoroughList"
    With ws.Range("F5")
        .Formula2 = "=""Showing ""&TEXT(COUNT(MapInjuredLon),""#,##0"")&"" crashes that injured a pedestrian or cyclist and ""&TEXT(COUNT(MapFatalLon),""#,##0"")&"" fatal crashes"""
        .Font.Color = cInk2
        .VerticalAlignment = xlCenter
    End With

    mStep = "scatter chart"
    Set shp = ws.Shapes.AddChart2(-1, xlXYScatter, ws.Range("B7").Left, ws.Range("B7").Top, 490, 480)
    shp.Name = "chtMap"
    shp.Placement = xlFreeFloating
    Set ch = shp.Chart
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop

    mStep = "injury series"
    Set s = ch.SeriesCollection.NewSeries
    s.Name = "Pedestrian or cyclist injured"
    s.XValues = wbRef & "MapInjuredLon"
    s.Values = wbRef & "MapInjuredLat"
    s.ChartType = xlXYScatter
    s.MarkerStyle = xlMarkerStyleCircle
    s.MarkerSize = 2
    s.Format.Line.Visible = msoFalse
    s.Format.Fill.Visible = msoTrue
    s.Format.Fill.Solid
    s.Format.Fill.ForeColor.RGB = cBlue
    s.Format.Fill.Transparency = 0.45

    mStep = "fatal series"
    Set s = ch.SeriesCollection.NewSeries
    s.Name = "Someone died"
    s.XValues = wbRef & "MapFatalLon"
    s.Values = wbRef & "MapFatalLat"
    s.ChartType = xlXYScatter
    s.MarkerStyle = xlMarkerStyleCircle
    s.MarkerSize = 6
    s.MarkerBackgroundColor = cOrange
    s.MarkerForegroundColor = cWhite

    mStep = "map axes"
    With ch.Axes(xlCategory)
        .MinimumScale = -74.27
        .MaximumScale = -73.69
        .TickLabelPosition = xlTickLabelPositionNone
        .MajorTickMark = xlNone
        .HasMajorGridlines = False
        .Format.Line.Visible = msoFalse
    End With
    With ch.Axes(xlValue)
        .MinimumScale = 40.49
        .MaximumScale = 40.92
        .TickLabelPosition = xlTickLabelPositionNone
        .MajorTickMark = xlNone
        .HasMajorGridlines = False
        .Format.Line.Visible = msoFalse
    End With

    mStep = "map layout"
    ch.HasTitle = False
    ch.HasLegend = True
    ch.Legend.Position = xlLegendPositionTop
    ch.Legend.Font.Size = 9
    ch.Legend.Font.Color = cInk2
    ch.ChartArea.Format.Line.Visible = msoFalse
    ch.ChartArea.Format.Fill.ForeColor.RGB = cWhite
    ' Let Excel lay out the plot area inside the fixed 490 x 480 chart.  Setting
    ' InsideWidth/InsideHeight fails in some hidden automation instances before
    ' the chart has rendered, even though the same values work interactively.

    mStep = "borough table"
    SectionHeader ws.Range("L7"), "By borough (the table view of the map)"
    HeaderRow ws.Range("L8:P8"), Array("Borough", "Crashes", "Pedestrians and cyclists injured", "People killed", _
        "Pedestrians and cyclists injured per 100 crashes")
    ws.Range("L8:P8").WrapText = True
    ws.Rows(8).RowHeight = 42
    ws.Range("L9").Formula2 = "=LET(boro,SORT(UNIQUE(FILTER(tblCrashes[Borough],tblCrashes[Borough]<>""Unknown"")))," & _
        "crashes,COUNTIFS(tblCrashes[Borough],boro),hurt,SUMIFS(tblCrashes[VulnerableInjured],tblCrashes[Borough],boro)," & _
        "dead,SUMIFS(tblCrashes[PersonsKilled],tblCrashes[Borough],boro),HSTACK(boro,crashes,hurt,dead,hurt/crashes*100))"
    ws.Range("M9:O13").NumberFormat = "#,##0"
    ws.Range("P9:P13").NumberFormat = "0.0"
    With ws.Range("L16")
        .Formula2 = "=TEXT(COUNTIFS(tblCrashes[HasLocation],""No"")/ROWS(tblCrashes),""0.0%"")&"" of crashes have no usable coordinates and are not on the map."""
        .Font.Color = cInk2
        .Font.Size = 9
    End With

    SetupPage ws, xlLandscape
    Step9_Map = "OK"
    Exit Function
Failed:
    Step9_Map = Fail("Step9_Map")
End Function

'------------------------------------------------------------------------------
' Step 10: Mappings (cleaning rules, as live formulas and a rules table)
'------------------------------------------------------------------------------
Public Function Step10_Mappings() As String
    Dim ws As Worksheet, rules As Variant, i As Long
    On Error GoTo Failed
    InitPalette
    Set ws = ThisWorkbook.Worksheets("Mappings")
    SetWidths ws, Array("A", 2, "B", 30, "C", 20, "D", 10, "E", 3, "F", 30, "G", 46, "H", 10, "I", 3, "J", 7, "K", 20, "L", 80)
    SheetTitle ws, "Cleaning rules", _
        "How Power Query (query qCrashes) turns raw police codes and free-text vehicle types into the groups on the dashboard. The two left tables are live formulas on tblCrashes."

    mStep = "vehicle mapping"
    SectionHeader ws.Range("B5"), "Vehicle type: raw spelling to category"
    ws.Range("B6").Formula2 = "=COUNTA(UNIQUE(tblCrashes[Vehicle1]&""""))&"" spellings (ignoring case) in ""&COUNTA(UNIQUE(tblCrashes[VehicleCategory]))&"" categories"""
    HeaderRow ws.Range("B8:D8"), Array("Raw vehicle_type_code1", "Category", "Crashes")
    ws.Range("B9").Formula2 = "=LET(raw,tblCrashes[Vehicle1]&"""",uniq,UNIQUE(raw),cat,XLOOKUP(uniq,raw,tblCrashes[VehicleCategory])," & _
        "cnt,COUNTIFS(tblCrashes[Vehicle1],uniq),SORTBY(HSTACK(IF(uniq="""",""(blank)"",uniq),cat,cnt),cat,1,cnt,-1))"
    ws.Range("D9:D800").NumberFormat = "#,##0"

    mStep = "factor mapping"
    SectionHeader ws.Range("F5"), "Contributing factor: police code to group"
    ws.Range("F6").Formula2 = "=COUNTA(UNIQUE(tblCrashes[Factor1]))&"" codes in ""&COUNTA(UNIQUE(tblCrashes[FactorGroup]))&"" groups"""
    HeaderRow ws.Range("F8:H8"), Array("Group", "Police code (first vehicle)", "Crashes")
    ws.Range("F9").Formula2 = "=LET(code,tblCrashes[Factor1],uniq,UNIQUE(code),grp,XLOOKUP(uniq,code,tblCrashes[FactorGroup])," & _
        "cnt,COUNTIFS(code,uniq),SORTBY(HSTACK(grp,uniq,cnt),grp,1,cnt,-1))"
    ws.Range("H9:H200").NumberFormat = "#,##0"

    mStep = "rules table"
    SectionHeader ws.Range("J5"), "Vehicle category rules in Power Query (first match wins)"
    HeaderRow ws.Range("J8:L8"), Array("Order", "Category", "Raw text, in lowercase, contains")
    rules = Array( _
        Array(1, "Unknown/other", "nothing (blank), or is exactly unk, unknown, unkn, unkown, n/a, na, other or oth"), _
        Array(2, "Emergency vehicle", "ambul, ambu, ems, fdny, fire, police or nypd, or is exactly amb"), _
        Array(3, "E-bike", "e-bike, ebike, e bike, electric bike or e-bik"), _
        Array(4, "Moped/scooter", "scooter, moped, mopd or vespa"), _
        Array(5, "Motorcycle", "motorcycle, motorbike, motor bike, dirt bike or minibike"), _
        Array(6, "Bicycle", "bike, bicycle or pedicab"), _
        Array(7, "Bus", "bus"), _
        Array(8, "SUV/station wagon", "sport utility, suv, station wagon, subn or burban"), _
        Array(9, "Pickup truck", "pick-up, pick up or pickup, or is exactly pk"), _
        Array(10, "Truck/commercial", "truck, tractor, dump, box, flat, tanker, garbage, refuse, sanitation, mixer, towtruck, wrecker, " & _
            "chassis, carry all, stake, lift, beverage, armored, trailer, commercial, util, forklift, pallet, plow, open body, " & _
            "multi-wheel, bulk, delivery, semi, usps or postal, or is exactly com, trk or trlr"), _
        Array(11, "Taxi/for-hire", "taxi, limo, livery or town car"), _
        Array(12, "Car", "sedan, convertible, coupe, 3-door, 4 dr, 2 dr, 4dr, 2dr, hatchback or passenger, or is exactly pas, car or auto"), _
        Array(13, "Van", "van or sprinter"), _
        Array(14, "Unknown/other", "anything else"))
    For i = 0 To UBound(rules)
        ws.Cells(9 + i, 10).Value = rules(i)(0)
        ws.Cells(9 + i, 11).Value = rules(i)(1)
        ws.Cells(9 + i, 12).Value = rules(i)(2)
    Next i
    With ws.Range(ws.Cells(9, 10), ws.Cells(9 + UBound(rules), 12))
        .WrapText = True
        .VerticalAlignment = xlTop
        .Borders(xlInsideHorizontal).Color = cGrid
    End With
    ws.Range(ws.Cells(9, 10), ws.Cells(9 + UBound(rules), 10)).HorizontalAlignment = xlCenter
    ws.Range("B6,F6").Font.Color = cInk2

    SetupPage ws, xlLandscape
    Step10_Mappings = "OK"
    Exit Function
Failed:
    Step10_Mappings = Fail("Step10_Mappings")
End Function

'------------------------------------------------------------------------------
' Step 11: Data Quality sheet, filled by the audit macro
'------------------------------------------------------------------------------
Public Function Step11_Quality() As String
    Dim ws As Worksheet, sep As String
    On Error GoTo Failed
    InitPalette
    Set ws = ThisWorkbook.Worksheets("Data Quality")
    sep = "   " & ChrW(183) & "   "
    SetWidths ws, Array("A", 2, "B", 5, "C", 34, "D", 44, "E", 12, "F", 12, "G", 10, "H", 62)
    SheetTitle ws, "Data quality audit", _
        "Written by the RunDataAudit macro (module modAudit). It reads tblCrashes into memory and runs 14 checks in one pass. Click Run data audit on the Dashboard after loading new data."
    With ws.Range("B4")
        .Formula2 = "=""Status: Pass = nothing flagged" & sep & "Minor = under ""&TEXT(Setting_MajorShare,""0%"")&"" of records" & sep & _
            "Major = ""&TEXT(Setting_MajorShare,""0%"")&"" or more (threshold on Settings)" & sep & "Info = for information only"""
        .Font.Size = 9
        .Font.Color = cInk2
    End With

    mStep = "run audit"
    RunAudit False

    SetupPage ws, xlLandscape
    Step11_Quality = "OK: " & ws.Range("B5").Value
    Exit Function
Failed:
    Step11_Quality = Fail("Step11_Quality")
End Function

'------------------------------------------------------------------------------
' Step 12: About sheet
'------------------------------------------------------------------------------
Public Function Step12_About() As String
    Dim ws As Worksheet, r As Long, bullet As String
    On Error GoTo Failed
    InitPalette
    Set ws = ThisWorkbook.Worksheets("About")
    bullet = ChrW(8226) & "  "
    SetWidths ws, Array("A", 2, "B", 120)
    SheetTitle ws, "About this workbook", "NYC Traffic Crashes dashboard: Excel, Power Query, pivot tables, dynamic arrays and VBA"

    mStep = "about text"
    r = 5
    AboutLine ws, r, "h", "What it does"
    AboutLine ws, r, "f", "=""An interactive dashboard of ""&TEXT(Setting_RowCount,""#,##0"")&"" police-reported motor vehicle crashes in New York City (""&Setting_PeriodLabel&""), from NYC Open Data. It shows when and where crashes happen, who gets hurt, the contributing factors police record and the vehicles involved. A data quality audit checks the data before the numbers are used."""
    AboutLine ws, r, "h", "Data source"
    AboutLine ws, r, "p", "NYC Open Data, Motor Vehicle Collisions - Crashes (dataset h9gi-nx95), published by the NYPD: https://data.cityofnewyork.us/Public-Safety/Motor-Vehicle-Collisions-Crashes/h9gi-nx95"
    AboutLine ws, r, "p", "Police complete a crash report (New York State form MV-104AN) when someone is injured or killed, or when there is at least $1,000 of damage. NYC Open Data notes that the data is preliminary and can change as reports are amended. For official traffic fatality statistics, see the NYPD Motor Vehicle Collisions page or Vision Zero View."
    AboutLine ws, r, "h", "How to use it"
    AboutLine ws, r, "p", bullet & "Dashboard: click the slicers (borough, severity, day type, vehicle type) and the timeline. Every chart and KPI card updates together."
    AboutLine ws, r, "p", bullet & "Heatmap, ZIP Explorer and Map: choose from the yellow drop-down cells."
    AboutLine ws, r, "p", bullet & "Buttons run the macros, so enable macros first. If Windows blocked the downloaded file, right-click it, choose Properties and tick Unblock. No macro runs when the file opens."
    AboutLine ws, r, "h", "Macros (VBA modules)"
    AboutLine ws, r, "p", bullet & "modData: RefreshData points the Power Query query at the CSV next to the workbook, reloads it and refreshes the pivot tables. DownloadLatestData gets the dates on the Settings sheet from the NYC Open Data API, then reloads."
    AboutLine ws, r, "p", bullet & "modAudit: RunDataAudit runs 14 data quality checks in one pass over the data and writes the Data Quality sheet."
    AboutLine ws, r, "p", bullet & "modExport: ExportDashboardPDF saves the dashboard as a PDF; ExportBoroughReports saves one PDF for the city and one per borough; ExportChartImages saves each chart as a PNG."
    AboutLine ws, r, "p", bullet & "modDashboard: ResetFilters clears every slicer and the timeline. modUtil holds shared helpers."
    AboutLine ws, r, "h", "Excel features used"
    AboutLine ws, r, "p", bullet & "Power Query (M): typed columns, derived fields, a lookup record for police cause codes and a rule-based function that standardizes free-text vehicle types."
    AboutLine ws, r, "p", bullet & "Pivot tables: one pivot cache feeding seven pivot tables and six pivot charts, with four slicers and a timeline connected to all of them."
    AboutLine ws, r, "p", bullet & "Formulas: GETPIVOTDATA for the KPI cards; dynamic arrays (FILTER, SORT, SORTBY, UNIQUE, XLOOKUP, XMATCH, SEQUENCE, LET, TAKE, HSTACK, VSTACK, CHOOSECOLS, TOCOL, BYROW, BYCOL); a named LAMBDA function, TOPN."
    AboutLine ws, r, "p", bullet & "Formatting: a color-scale heatmap, data bars, a sparkline, data validation drop-downs and named ranges."
    AboutLine ws, r, "h", "Requirements"
    AboutLine ws, r, "p", "Microsoft 365 or Excel 2024 for Windows. The dynamic array and LAMBDA formulas need it, and the download macro uses Windows components (WinHTTP and ADODB)."
    AboutLine ws, r, "h", "Notes on the data"
    AboutLine ws, r, "p", bullet & "Counts by road user (pedestrians, cyclists, motorists) do not always add up to the totals; the totals are used. See Data Quality."
    AboutLine ws, r, "p", bullet & "Contributing factor and vehicle type are for the first vehicle listed in each crash."
    AboutLine ws, r, "f", "=""" & bullet & """&TEXT(COUNTIFS(tblCrashes[FactorGroup],""Not specified"")/ROWS(tblCrashes),""0%"")&"" of crashes have no contributing factor given (Unspecified or Does Not Apply). They are left out of the top-factors chart."""
    AboutLine ws, r, "h", "Author"
    AboutLine ws, r, "p", "Tipu Sultan" & "   " & ChrW(183) & "   " & "github.com/Tipusultan199"

    Step12_About = "OK"
    Exit Function
Failed:
    Step12_About = Fail("Step12_About")
End Function

'------------------------------------------------------------------------------
' Step 13: links back to the dashboard, page setup, tidy views, properties
'------------------------------------------------------------------------------
Public Function Step13_Finish() As String
    Dim ws As Worksheet
    On Error GoTo Failed
    InitPalette

    mStep = "back links"
    For Each ws In ThisWorkbook.Worksheets
        Select Case ws.Name
            Case "Dashboard", "Data", "Lists"
            Case Else
                AddLink ws.Range("B1"), ChrW(8592) & " Dashboard", "Dashboard"
        End Select
    Next ws

    mStep = "page setup"
    SetupPage ThisWorkbook.Worksheets("Pivots"), xlLandscape
    SetupPage ThisWorkbook.Worksheets("Settings"), xlLandscape
    SetupPage ThisWorkbook.Worksheets("About"), xlPortrait

    mStep = "hide lists"
    ThisWorkbook.Worksheets("Lists").Visible = xlSheetHidden

    mStep = "tidy views"
    For Each ws In ThisWorkbook.Worksheets
        If ws.Visible = xlSheetVisible Then
            ws.Activate
            ActiveWindow.ScrollRow = 1
            ActiveWindow.ScrollColumn = 1
            ws.Range("A1").Select
        End If
    Next ws
    ThisWorkbook.Worksheets("Dashboard").Activate

    mStep = "properties"
    With ThisWorkbook.BuiltinDocumentProperties
        .Item("Title").Value = "NYC Traffic Crashes Dashboard"
        .Item("Subject").Value = "Police-reported motor vehicle crashes in New York City, from NYC Open Data"
        .Item("Author").Value = "Tipu Sultan"
        .Item("Keywords").Value = "Excel; Power Query; pivot tables; slicers; dynamic arrays; LAMBDA; VBA; NYC Open Data"
        .Item("Comments").Value = "Built with Power Query, pivot tables, slicers, dynamic array formulas and VBA."
        .Item("Company").Value = ""
    End With

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Step13_Finish = "OK"
    Exit Function
Failed:
    Step13_Finish = Fail("Step13_Finish")
End Function

'------------------------------------------------------------------------------
' Checks used by the build script
'------------------------------------------------------------------------------
Public Function CheckErrors() As String
    Dim ws As Worksheet, found As Range, cell As Range, spillCell As Range, report As String, total As Long
    On Error GoTo Failed
    Application.CalculateFull
    For Each ws In ThisWorkbook.Worksheets
        Set found = Nothing
        On Error Resume Next
        Set found = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
        On Error GoTo Failed
        If Not found Is Nothing Then
            For Each cell In found.Cells
                If IsError(cell.Value) Then
                    total = total + 1
                    If total <= 40 Then report = report & ws.Name & "!" & cell.Address(False, False) & " " & cell.Text & vbLf
                ElseIf cell.HasSpill Then
                    For Each spillCell In cell.SpillingToRange.Cells
                        If IsError(spillCell.Value) Then
                            total = total + 1
                            If total <= 40 Then report = report & ws.Name & "!" & spillCell.Address(False, False) & " " & spillCell.Text & " (spill)" & vbLf
                        End If
                    Next spillCell
                End If
            Next cell
        End If
    Next ws
    CheckErrors = total & " error cells" & vbLf & report
    Exit Function
Failed:
    CheckErrors = "ERROR in CheckErrors: " & Err.Description
End Function

' Returns the displayed text of cells, e.g. Inspect("Dashboard!B9:D9|Pivots!E13:E24")
Public Function Inspect(ByVal addresses As String) As String
    Dim part As Variant, rng As Range, cell As Range, result As String, sheetName As String, addr As String
    On Error GoTo Failed
    For Each part In Split(addresses, "|")
        sheetName = Replace(Left$(part, InStrRev(part, "!") - 1), "'", "")
        addr = Mid$(part, InStrRev(part, "!") + 1)
        Set rng = ThisWorkbook.Worksheets(sheetName).Range(addr)
        result = result & part & ":"
        For Each cell In rng.Cells
            result = result & " [" & cell.Text & "]"
        Next cell
        result = result & vbLf
    Next part
    Inspect = result
    Exit Function
Failed:
    Inspect = result & "ERROR in Inspect: " & Err.Description
End Function

' Lists pivot tables, slicer connections and chart series
Public Function Describe() As String
    Dim result As String, pt As PivotTable, sc As SlicerCache, co As ChartObject, ws As Worksheet, s As Series
    On Error GoTo Failed
    For Each pt In ThisWorkbook.Worksheets("Pivots").PivotTables
        result = result & "PT " & pt.Name & " " & pt.TableRange1.Address(False, False) & vbLf
    Next pt
    For Each sc In ThisWorkbook.SlicerCaches
        result = result & "SC " & sc.Name & " pivots=" & sc.PivotTables.Count & vbLf
    Next sc
    For Each ws In ThisWorkbook.Worksheets
        For Each co In ws.ChartObjects
            result = result & "CH " & ws.Name & "!" & co.Name & " series=" & co.Chart.SeriesCollection.Count
            For Each s In co.Chart.SeriesCollection
                result = result & " [" & s.Name & ": " & s.Points.Count & " points]"
            Next s
            result = result & vbLf
        Next co
    Next ws
    result = result & "Names: " & ThisWorkbook.Names.Count & vbLf
    Describe = result
    Exit Function
Failed:
    Describe = result & "ERROR in Describe: " & Err.Description
End Function

'------------------------------------------------------------------------------
' Helpers
'------------------------------------------------------------------------------
Private Sub InitPalette()
    cInk = Hx("191919")
    cInk2 = Hx("666666")
    cGrid = Hx("E7E7E7")
    cAxis = Hx("C2C2C2")
    cPlane = Hx("F9F9F9")
    cWhite = Hx("FFFFFF")
    cBorder = Hx("E1E1E1")
    cBlue = Hx("257DE0")
    cOrange = Hx("F47230")
    cAqua = Hx("00B894")
    cInputFill = Hx("FFF4CC")
    cInputInk = Hx("1757AC")
    cHeaderFill = Hx("EFEFEF")
End Sub

' "257DE0" -> an RGB color number
Private Function Hx(ByVal hexColor As String) As Long
    Hx = RGB(CLng("&H" & Mid$(hexColor, 1, 2)), CLng("&H" & Mid$(hexColor, 3, 2)), CLng("&H" & Mid$(hexColor, 5, 2)))
End Function

Private Function Fail(ByVal stepName As String) As String
    Fail = "ERROR in " & stepName & " [" & mStep & "]: " & Err.Number & " " & Err.Description
End Function

Private Sub SetWidths(ByVal ws As Worksheet, ByVal pairs As Variant)
    Dim i As Long
    For i = 0 To UBound(pairs) Step 2
        ws.Columns(CStr(pairs(i))).ColumnWidth = pairs(i + 1)
    Next i
End Sub

Private Sub SetHeights(ByVal ws As Worksheet, ByVal pairs As Variant)
    Dim i As Long
    For i = 0 To UBound(pairs) Step 2
        ws.Rows(CLng(pairs(i))).RowHeight = pairs(i + 1)
    Next i
End Sub

Private Sub SheetTitle(ByVal ws As Worksheet, ByVal heading As String, ByVal subtitle As String)
    With ws.Range("B2")
        .Value = heading
        .Font.Size = 18
        .Font.Bold = True
        .Font.Color = cInk
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(2).RowHeight = 30
    With ws.Range("B3")
        .Value = subtitle
        .Font.Size = 10
        .Font.Color = cInk2
    End With
End Sub

Private Sub SectionHeader(ByVal cell As Range, ByVal caption As String)
    With cell
        .Value = caption
        .Font.Bold = True
        .Font.Size = 11
        .Font.Color = cInk
    End With
End Sub

Private Sub HeaderRow(ByVal target As Range, ByVal labels As Variant)
    target.Value = labels
    With target
        .Font.Bold = True
        .Font.Color = cInk
        .Interior.Color = cHeaderFill
        .Borders(xlEdgeBottom).Color = cAxis
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub AddSetting(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal label As String, ByVal newValue As Variant, _
                       ByVal fmt As String, ByVal isInput As Boolean, ByVal rangeName As String, ByVal note As String)
    Dim cell As Range
    ws.Cells(rowNum, 2).Value = label
    Set cell = ws.Cells(rowNum, 3)
    cell.NumberFormat = fmt
    If VarType(newValue) = vbString Then
        If Left$(newValue, 1) = "=" Then
            cell.Formula2 = newValue
        Else
            cell.Value = newValue
        End If
    Else
        cell.Value = newValue
    End If
    cell.HorizontalAlignment = xlLeft
    If isInput Then
        cell.Interior.Color = cInputFill
        cell.Font.Color = cInputInk
    End If
    ws.Cells(rowNum, 4).Value = note
    ws.Cells(rowNum, 4).Font.Color = cInk2
    ws.Range(ws.Cells(rowNum, 2), ws.Cells(rowNum, 4)).Borders(xlEdgeBottom).Color = cGrid
    ThisWorkbook.Names.Add Name:=rangeName, RefersTo:="='" & ws.Name & "'!" & cell.Address
End Sub

Private Sub AddName(ByVal nameText As String, ByVal formulaText As String)
    ThisWorkbook.Names.Add Name:=nameText, RefersTo:=formulaText
End Sub

' Rows for the map: usable coordinates, the given condition, and the borough chosen on the Map sheet
Private Function MapKeep(ByVal condition As String) As String
    MapKeep = "(tblCrashes[HasLocation]=""Yes"")*" & condition & _
              "*((Map!$C$5=""All boroughs"")+(tblCrashes[Borough]=Map!$C$5))"
End Function

Private Function NewPivot(ByVal pc As PivotCache, ByVal ws As Worksheet, ByVal topLeft As String, ByVal ptName As String, _
                          ByVal heading As String, ByVal note As String) As PivotTable
    Dim pt As PivotTable, anchor As Range
    Set anchor = ws.Range(topLeft)
    With anchor.Offset(-4, 0)
        .Value = heading
        .Font.Bold = True
        .Font.Size = 11
        .Font.Color = cInk
    End With
    With anchor.Offset(-3, 0)
        .Value = note
        .Font.Size = 9
        .Font.Color = cInk2
    End With
    Set pt = pc.CreatePivotTable(TableDestination:=anchor, TableName:=ptName, DefaultVersion:=xlPivotTableVersion15)
    pt.ManualUpdate = True
    pt.RowAxisLayout xlTabularRow
    pt.HasAutoFormat = False
    pt.ShowDrillIndicators = False
    pt.TableStyle2 = "PivotStyleLight16"
    pt.GrandTotalName = "Total"
    Set NewPivot = pt
End Function

Private Sub AddValue(ByVal pt As PivotTable, ByVal sourceField As String, ByVal caption As String, _
                     ByVal summary As Long, ByVal fmt As String)
    Dim valueField As PivotField
    Set valueField = pt.AddDataField(pt.PivotFields(sourceField), caption, summary)
    valueField.NumberFormat = fmt
End Sub

Private Sub SetRow(ByVal pt As PivotTable, ByVal fieldName As String)
    With pt.PivotFields(fieldName)
        .Orientation = xlRowField
        .Position = 1
    End With
End Sub

Private Sub SetPage(ByVal pt As PivotTable, ByVal fieldName As String)
    With pt.PivotFields(fieldName)
        .Orientation = xlPageField
        .Position = 1
    End With
End Sub

' Orders boroughs by people injured (largest first) with Unknown last
Private Sub OrderBoroughs(ByVal pt As PivotTable)
    Dim boroughs As Variant, totals(0 To 4) As Double, i As Long, j As Long, tmpName As Variant, tmpTotal As Double
    boroughs = Array("Bronx", "Brooklyn", "Manhattan", "Queens", "Staten Island")
    For i = 0 To 4
        totals(i) = Application.WorksheetFunction.SumIfs(TableColumn("PersonsInjured"), TableColumn("Borough"), boroughs(i))
    Next i
    For i = 0 To 3
        For j = i + 1 To 4
            If totals(j) > totals(i) Then
                tmpTotal = totals(i)
                totals(i) = totals(j)
                totals(j) = tmpTotal
                tmpName = boroughs(i)
                boroughs(i) = boroughs(j)
                boroughs(j) = tmpName
            End If
        Next j
    Next i
    With pt.PivotFields("Borough")
        .AutoSort xlManual, "Borough"
        For i = 0 To 4
            .PivotItems(CStr(boroughs(i))).Position = i + 1
        Next i
        .PivotItems("Unknown").Position = 6
    End With
End Sub

Private Function TableColumn(ByVal columnName As String) As Range
    Set TableColumn = ThisWorkbook.Worksheets("Data").ListObjects("tblCrashes").ListColumns(columnName).DataBodyRange
End Function

Private Function GPD(ByVal caption As String, ByVal anchor As String) As String
    GPD = "GETPIVOTDATA(""" & caption & """," & anchor & ")"
End Function

Private Sub AddSlicer(ByVal ws As Worksheet, ByVal sourcePt As PivotTable, ByVal pivots As Collection, ByVal fieldName As String, _
                      ByVal cacheName As String, ByVal slicerName As String, ByVal caption As String, _
                      ByVal topPos As Double, ByVal leftPos As Double, ByVal w As Double, ByVal h As Double, ByVal cols As Long)
    ' Excel 16.0.20625 can hang when a hidden automation instance sets NumberOfColumns or RowHeight.
    ' Create each slicer at its final outer size here. build.ps1 patches the two view attributes in
    ' the saved Open XML package after Excel closes, then validates all four slicers.
    Dim sc As SlicerCache, sl As Slicer
    Set sc = ThisWorkbook.SlicerCaches.Add2(sourcePt, fieldName, cacheName)
    Set sl = sc.Slicers.Add(ws, , slicerName, caption, topPos, leftPos, w, h)
    DoEvents
    ConnectAll sc, pivots, sourcePt.Name
End Sub

Private Sub ConnectAll(ByVal sc As SlicerCache, ByVal pivots As Collection, ByVal sourceName As String)
    Dim pt As PivotTable
    For Each pt In pivots
        If pt.Name <> sourceName Then sc.PivotTables.AddPivotTable pt
    Next pt
End Sub

Private Sub MakeCard(ByVal ws As Worksheet, ByVal firstCol As Long, ByVal label As String, ByVal valueExpr As String, _
                     ByVal fmt As String, ByVal noteExpr As String)
    Dim card As Range, labelRow As Range, valueRow As Range, noteRow As Range
    Set card = ws.Range(ws.Cells(8, firstCol), ws.Cells(10, firstCol + 2))
    Set labelRow = ws.Range(ws.Cells(8, firstCol), ws.Cells(8, firstCol + 2))
    Set valueRow = ws.Range(ws.Cells(9, firstCol), ws.Cells(9, firstCol + 2))
    Set noteRow = ws.Range(ws.Cells(10, firstCol), ws.Cells(10, firstCol + 2))
    labelRow.Merge
    valueRow.Merge
    noteRow.Merge
    card.Interior.Color = cWhite
    card.BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=cBorder

    ws.Cells(8, firstCol).Value = label
    With labelRow
        .Font.Size = 9
        .Font.Color = cInk2
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .VerticalAlignment = xlBottom
    End With

    ws.Cells(9, firstCol).Formula2 = "=IFERROR(" & valueExpr & ",0)"
    With valueRow
        .NumberFormat = fmt
        .Font.Size = 20
        .Font.Bold = True
        .Font.Color = cInk
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .VerticalAlignment = xlCenter
    End With

    ws.Cells(10, firstCol).Formula2 = "=IFERROR(" & noteExpr & ","""")"
    With noteRow
        .Font.Size = 8.5
        .Font.Color = cInk2
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .VerticalAlignment = xlTop
    End With
End Sub

' Position of a chart that fills one dashboard row across the given columns
Private Function ChartBox(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal firstCol As Long, ByVal lastCol As Long) As Variant
    Dim area As Range
    Set area = ws.Range(ws.Cells(rowNum, firstCol), ws.Cells(rowNum, lastCol))
    ChartBox = Array(area.Left, area.Top, area.Width, area.Height)
End Function

Private Function AddPivotChart(ByVal ws As Worksheet, ByVal pt As PivotTable, ByVal chartType As Long, ByVal box As Variant, _
                               ByVal chartName As String, ByVal heading As String, ByVal subtitle As String) As Chart
    Dim shp As Shape
    Set shp = ws.Shapes.AddChart2(-1, chartType, box(0), box(1), box(2), box(3))
    shp.Name = chartName
    shp.Placement = xlFreeFloating
    shp.Chart.SetSourceData Source:=pt.TableRange1
    shp.Chart.ChartType = chartType
    shp.Chart.ShowAllFieldButtons = False
    StyleChart shp.Chart, heading, subtitle
    Set AddPivotChart = shp.Chart
End Function

Private Sub StyleChart(ByVal ch As Chart, ByVal heading As String, ByVal subtitle As String)
    Dim fullText As String
    With ch
        .ChartArea.Format.Fill.Visible = msoTrue
        .ChartArea.Format.Fill.ForeColor.RGB = cWhite
        .ChartArea.Format.Line.Visible = msoFalse
        .PlotArea.Format.Fill.Visible = msoFalse

        fullText = heading
        If Len(subtitle) > 0 Then fullText = heading & vbLf & subtitle
        .HasTitle = True
        .ChartTitle.Text = fullText
        With .ChartTitle.Format.TextFrame2.TextRange
            .Font.Size = 11
            .Font.Bold = msoTrue
            .Font.Fill.ForeColor.RGB = cInk
            .ParagraphFormat.Alignment = msoAlignLeft
        End With
        If Len(subtitle) > 0 Then
            With .ChartTitle.Format.TextFrame2.TextRange.Characters(Len(heading) + 2, Len(subtitle))
                .Font.Size = 9
                .Font.Bold = msoFalse
                .Font.Fill.ForeColor.RGB = cInk2
            End With
        End If
        .ChartTitle.Left = 6
        .ChartTitle.Top = 4

        With .Axes(xlValue)
            .HasMajorGridlines = True
            .MajorGridlines.Format.Line.ForeColor.RGB = cGrid
            .MajorGridlines.Format.Line.Weight = 0.75
            .Format.Line.Visible = msoFalse
            .MajorTickMark = xlNone
            .TickLabels.NumberFormat = "#,##0"
            .TickLabels.Font.Size = 9
            .TickLabels.Font.Color = cInk2
        End With
        With .Axes(xlCategory)
            .Format.Line.Visible = msoTrue
            .Format.Line.ForeColor.RGB = cAxis
            .Format.Line.Weight = 0.75
            .MajorTickMark = xlNone
            .TickLabels.Font.Size = 9
            .TickLabels.Font.Color = cInk2
        End With

        If .SeriesCollection.Count > 1 Then
            .HasLegend = True
            .Legend.Position = xlLegendPositionTop
            .Legend.Font.Size = 9
            .Legend.Font.Color = cInk2
        Else
            .HasLegend = False
        End If
    End With
End Sub

' Bars and columns: one color per series, optional 1.5 pt surface-colored gaps between stacked segments
Private Sub ColorBars(ByVal ch As Chart, ByVal colors As Variant, ByVal gapWidth As Long, ByVal withGaps As Boolean)
    Dim i As Long
    For i = 1 To ch.SeriesCollection.Count
        With ch.SeriesCollection(i).Format
            .Fill.Visible = msoTrue
            .Fill.Solid
            .Fill.ForeColor.RGB = colors(i - 1)
            If withGaps Then
                .Line.Visible = msoTrue
                .Line.ForeColor.RGB = cWhite
                .Line.Weight = 1.5
            Else
                .Line.Visible = msoFalse
            End If
        End With
    Next i
    ch.ChartGroups(1).GapWidth = gapWidth
End Sub

Private Sub StyleLines(ByVal ch As Chart, ByVal colors As Variant)
    Dim i As Long
    For i = 1 To ch.SeriesCollection.Count
        With ch.SeriesCollection(i)
            .Format.Line.Visible = msoTrue
            .Format.Line.ForeColor.RGB = colors(i - 1)
            .Format.Line.Weight = 2.25
            .MarkerStyle = xlMarkerStyleCircle
            .MarkerSize = 6
            .MarkerBackgroundColor = colors(i - 1)
            .MarkerForegroundColor = cWhite
        End With
    Next i
End Sub

' Horizontal bars read top-down: first category at the top, value axis kept at the bottom
Private Sub TopDownBars(ByVal ch As Chart)
    With ch.Axes(xlCategory)
        .ReversePlotOrder = True
        .Crosses = xlMaximum
    End With
End Sub

Private Sub AddButton(ByVal ws As Worksheet, ByVal caption As String, ByVal macroName As String, _
                      ByVal leftPos As Double, ByVal topPos As Double, ByVal w As Double, ByVal h As Double, ByVal primary As Boolean)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, topPos, w, h)
    shp.Name = "btn" & Replace(caption, " ", "")
    shp.Placement = xlFreeFloating
    shp.Adjustments.Item(1) = 0.2
    shp.Shadow.Visible = msoFalse
    shp.Fill.Visible = msoTrue
    shp.Fill.Solid
    shp.Line.Weight = 0.75
    If primary Then
        shp.Fill.ForeColor.RGB = cBlue
        shp.Line.ForeColor.RGB = cBlue
    Else
        shp.Fill.ForeColor.RGB = cWhite
        shp.Line.ForeColor.RGB = cAxis
    End If
    With shp.TextFrame2
        .TextRange.Text = caption
        .TextRange.Font.Size = 9
        .TextRange.Font.Bold = msoTrue
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .VerticalAnchor = msoAnchorMiddle
        .WordWrap = msoFalse
        .MarginLeft = 2
        .MarginRight = 2
        .MarginTop = 0
        .MarginBottom = 0
        If primary Then
            .TextRange.Font.Fill.ForeColor.RGB = cWhite
        Else
            .TextRange.Font.Fill.ForeColor.RGB = cInk
        End If
    End With
    shp.OnAction = macroName
    On Error Resume Next
    shp.OLEFormat.Object.PrintObject = False
    On Error GoTo 0
End Sub

Private Sub AddLink(ByVal cell As Range, ByVal caption As String, ByVal sheetName As String)
    cell.Worksheet.Hyperlinks.Add Anchor:=cell, Address:="", SubAddress:="'" & sheetName & "'!A1", TextToDisplay:=caption
    cell.Font.Underline = xlUnderlineStyleNone
    cell.Font.Color = cBlue
    cell.Font.Size = 9
End Sub

Private Sub InputCell(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal label As String, ByVal address As String, _
                      ByVal initial As Variant, ByVal listSource As String)
    Dim target As Range
    With ws.Cells(rowNum, 2)
        .Value = label
        .Font.Bold = True
        .VerticalAlignment = xlCenter
    End With
    Set target = ws.Range(address)
    If target.Cells.Count > 1 Then target.Merge
    target.Interior.Color = cInputFill
    target.Font.Color = cInputInk
    target.Font.Bold = True
    target.HorizontalAlignment = xlLeft
    target.VerticalAlignment = xlCenter
    target.BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=cAxis
    target.Cells(1, 1).Value = initial
    With target.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=listSource
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowError = True
        .ErrorTitle = label
        .ErrorMessage = "Pick a value from the list."
    End With
    ws.Rows(rowNum).RowHeight = 20
End Sub

Private Sub ProfileRow(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal label As String, ByVal formulaText As String, ByVal fmt As String)
    ws.Cells(rowNum, 4).Value = label
    ws.Cells(rowNum, 4).Font.Color = cInk2
    If Len(formulaText) > 0 Then ws.Cells(rowNum, 5).Formula2 = formulaText
    With ws.Cells(rowNum, 5)
        .NumberFormat = fmt
        .Font.Bold = True
        .HorizontalAlignment = xlRight
    End With
    ws.Range(ws.Cells(rowNum, 4), ws.Cells(rowNum, 5)).Borders(xlEdgeBottom).Color = cGrid
End Sub

' kind: "h" heading, "p" paragraph, "f" paragraph from a formula. Advances rowNum.
Private Sub AboutLine(ByVal ws As Worksheet, ByRef rowNum As Long, ByVal kind As String, ByVal content As String)
    With ws.Cells(rowNum, 2)
        If kind = "f" Then
            .Formula2 = content
        Else
            .Value = content
        End If
        .WrapText = True
        .VerticalAlignment = xlTop
        If kind = "h" Then
            .Font.Bold = True
            .Font.Size = 12
            .Font.Color = cInk
            If rowNum > 5 Then ws.Rows(rowNum).RowHeight = 26
            .VerticalAlignment = xlBottom
        Else
            .Font.Size = 10
            .Font.Color = cInk
            ws.Rows(rowNum).AutoFit
        End If
    End With
    rowNum = rowNum + 1
End Sub

Private Sub SetupPage(ByVal ws As Worksheet, ByVal pageOrientation As Long)
    Application.PrintCommunication = False
    With ws.PageSetup
        .Orientation = pageOrientation
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .LeftMargin = Application.InchesToPoints(0.4)
        .RightMargin = Application.InchesToPoints(0.4)
        .TopMargin = Application.InchesToPoints(0.5)
        .BottomMargin = Application.InchesToPoints(0.5)
        .CenterHorizontally = True
    End With
    Application.PrintCommunication = True
End Sub
