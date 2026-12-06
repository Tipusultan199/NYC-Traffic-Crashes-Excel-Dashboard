Attribute VB_Name = "modAudit"
'==============================================================================
' modAudit: data quality checks on tblCrashes, written to the Data Quality sheet
'
'   RunDataAudit reads each column of the table into memory once, runs 14
'   checks in a single pass over the rows and writes one row per check:
'   records flagged, share of all records, a status and how it is handled.
'==============================================================================
Option Explicit

Private Const HEADER_ROW As Long = 7      ' results start on the row below this one
Private Const CHECK_COUNT As Long = 14

' Dashboard button
Public Sub RunDataAudit()
    RunAudit True
End Sub

' Runs every check. With showResults = False it shows no message and stays on the current sheet.
Public Sub RunAudit(ByVal showResults As Boolean)
    Dim tbl As ListObject, ws As Worksheet, n As Long, r As Long, i As Long
    Dim ids As Variant, crashDate As Variant, crashTime As Variant, borough As Variant, zipCode As Variant
    Dim lat As Variant, lon As Variant, street As Variant, factorGroup As Variant
    Dim vehicle As Variant, category As Variant
    Dim injured As Variant, pedInjured As Variant, cycInjured As Variant, motInjured As Variant
    Dim killed As Variant, pedKilled As Variant, cycKilled As Variant, motKilled As Variant
    Dim seenIds As Object, spellings As Object, categories As Object
    Dim flagged(1 To CHECK_COUNT) As Long
    Dim periodStart As Double, periodEnd As Double, today As Double
    Dim latMin As Double, latMax As Double, lonMin As Double, lonMax As Double
    Dim hasCoordinates As Boolean
    Dim results() As Variant, checkNames As Variant, rules As Variant, handling As Variant
    Dim majorShare As Double, share As Double, majors As Long, minors As Long, passes As Long

    On Error GoTo Failed
    Set tbl = CrashTable()
    n = tbl.ListRows.Count
    If n < 2 Then Err.Raise vbObjectError + 1100, "RunAudit", "tblCrashes has fewer than 2 rows. Refresh the data first."
    Application.StatusBar = "Auditing " & Format$(n, "#,##0") & " crash records..."

    ' Read each column once: looping over arrays in memory is far faster than reading cells
    ids = ColumnValues(tbl, "CollisionID")
    crashDate = ColumnValues(tbl, "CrashDate")
    crashTime = ColumnValues(tbl, "CrashTime")
    borough = ColumnValues(tbl, "Borough")
    zipCode = ColumnValues(tbl, "ZIP")
    lat = ColumnValues(tbl, "Latitude")
    lon = ColumnValues(tbl, "Longitude")
    street = ColumnValues(tbl, "OnStreet")
    injured = ColumnValues(tbl, "PersonsInjured")
    pedInjured = ColumnValues(tbl, "PedInjured")
    cycInjured = ColumnValues(tbl, "CyclistInjured")
    motInjured = ColumnValues(tbl, "MotoristInjured")
    killed = ColumnValues(tbl, "PersonsKilled")
    pedKilled = ColumnValues(tbl, "PedKilled")
    cycKilled = ColumnValues(tbl, "CyclistKilled")
    motKilled = ColumnValues(tbl, "MotoristKilled")
    factorGroup = ColumnValues(tbl, "FactorGroup")
    vehicle = ColumnValues(tbl, "Vehicle1")
    category = ColumnValues(tbl, "VehicleCategory")

    periodStart = CDbl(CDate(SettingValue("Setting_StartDate")))
    periodEnd = CDbl(CDate(SettingValue("Setting_EndDate")))
    today = CDbl(Date)
    latMin = SettingValue("Setting_LatMin")
    latMax = SettingValue("Setting_LatMax")
    lonMin = SettingValue("Setting_LonMin")
    lonMax = SettingValue("Setting_LonMax")
    majorShare = SettingValue("Setting_MajorShare")

    Set seenIds = CreateObject("Scripting.Dictionary")
    Set spellings = CreateObject("Scripting.Dictionary")     ' case-sensitive: "Sedan" and "SEDAN" are two spellings
    Set categories = CreateObject("Scripting.Dictionary")

    For r = 1 To n
        ' 1. each collision ID should appear once
        If seenIds.Exists(ids(r, 1)) Then
            flagged(1) = flagged(1) + 1
        Else
            seenIds.Add ids(r, 1), Empty
        End If
        ' 2-3. dates outside the download period, or in the future
        If crashDate(r, 1) < periodStart Or crashDate(r, 1) > periodEnd Then flagged(2) = flagged(2) + 1
        If crashDate(r, 1) > today Then flagged(3) = flagged(3) + 1
        ' 4-5. blank location fields
        If borough(r, 1) = "Unknown" Then flagged(4) = flagged(4) + 1
        If IsEmpty(zipCode(r, 1)) Then flagged(5) = flagged(5) + 1
        ' 6-7. coordinates missing or zero, or outside the box around New York City
        hasCoordinates = Not (IsEmpty(lat(r, 1)) Or IsEmpty(lon(r, 1)))
        If hasCoordinates Then hasCoordinates = (lat(r, 1) <> 0 And lon(r, 1) <> 0)
        If Not hasCoordinates Then
            flagged(6) = flagged(6) + 1
        ElseIf lat(r, 1) < latMin Or lat(r, 1) > latMax Or lon(r, 1) < lonMin Or lon(r, 1) > lonMax Then
            flagged(7) = flagged(7) + 1
        End If
        ' 8. street name
        If street(r, 1) = "Unknown" Then flagged(8) = flagged(8) + 1
        ' 9. a time of exactly 00:00 can stand for "time not known"
        If crashTime(r, 1) = "00:00" Then flagged(9) = flagged(9) + 1
        ' 10-11. totals should equal pedestrians + cyclists + motorists
        If injured(r, 1) <> pedInjured(r, 1) + cycInjured(r, 1) + motInjured(r, 1) Then flagged(10) = flagged(10) + 1
        If killed(r, 1) <> pedKilled(r, 1) + cycKilled(r, 1) + motKilled(r, 1) Then flagged(11) = flagged(11) + 1
        ' 12. no contributing factor given
        If factorGroup(r, 1) = "Not specified" Then flagged(12) = flagged(12) + 1
        ' 13. vehicle type blank; 14. count the distinct raw spellings (information only)
        If Len(vehicle(r, 1)) = 0 Then
            flagged(13) = flagged(13) + 1
        Else
            spellings(CStr(vehicle(r, 1))) = Empty
        End If
        categories(CStr(category(r, 1))) = Empty
    Next r
    flagged(14) = spellings.Count

    checkNames = Array("Duplicate collision IDs", "Crash date outside the download period", "Crash date in the future", _
        "Missing borough", "Missing ZIP code", "Missing or zero coordinates", "Coordinates outside New York City", _
        "Missing street name", "Time recorded as exactly midnight", "Injury total does not match its parts", _
        "Death total does not match its parts", "No contributing factor given", "Missing vehicle type", _
        "Vehicle type spellings")
    rules = Array("collision_id appears more than once", _
        "crash_date is before the start date or after the end date on Settings", _
        "crash_date is later than today", _
        "borough is blank", _
        "zip_code is blank", _
        "latitude or longitude is blank or 0", _
        "latitude or longitude is outside the box on Settings", _
        "on_street_name is blank", _
        "crash_time is 00:00", _
        "persons injured is not pedestrians + cyclists + motorists injured", _
        "persons killed is not pedestrians + cyclists + motorists killed", _
        "factor is Unspecified, Does Not Apply or blank", _
        "vehicle_type_code1 is blank", _
        "distinct raw spellings (a count of spellings, not of records)")
    handling = Array("Reported only. A duplicate would double-count a crash, so investigate any found.", _
        "Reported only. Check that the Settings dates match the data file.", _
        "Reported only. A future date is a data entry error.", _
        "Shown as Unknown in the slicers and charts.", _
        "Left blank. These crashes are not in the ZIP Explorer.", _
        "HasLocation = No. These crashes are not on the map.", _
        "Reported only. Review these points before mapping them.", _
        "Shown as Unknown and left out of the top-streets lists.", _
        "Kept. Can stand for an unknown time, so the 12 AM hour may be inflated.", _
        "Totals use persons injured, so the road-user split may not add up.", _
        "Totals use persons killed, so the road-user split may not add up.", _
        "Grouped as Not specified and left out of the top-factors chart.", _
        "Grouped as Unknown/other.", _
        "Standardized into " & categories.Count & " vehicle categories by Power Query (see Mappings).")

    ReDim results(1 To CHECK_COUNT, 1 To 7)
    For i = 1 To CHECK_COUNT
        results(i, 1) = i
        results(i, 2) = checkNames(i - 1)
        results(i, 3) = rules(i - 1)
        results(i, 4) = flagged(i)
        If i = CHECK_COUNT Then
            results(i, 5) = Empty
            results(i, 6) = "Info"
        Else
            share = flagged(i) / n
            results(i, 5) = share
            If flagged(i) = 0 Then
                results(i, 6) = "Pass"
                passes = passes + 1
            ElseIf share < majorShare Then
                results(i, 6) = "Minor"
                minors = minors + 1
            Else
                results(i, 6) = "Major"
                majors = majors + 1
            End If
        End If
        results(i, 7) = handling(i - 1)
    Next i

    Set ws = ThisWorkbook.Worksheets(SH_QUALITY)
    WriteResults ws, results, n, majors, minors, passes
    SetSettingValue "Setting_LastAudit", Now
    Application.StatusBar = False

    If showResults Then
        ws.Activate
        ws.Range("B" & HEADER_ROW).Select
        MsgBox "Checked " & Format$(n, "#,##0") & " crash records with " & CHECK_COUNT & " checks." & vbNewLine & vbNewLine & _
               majors & " major issues, " & minors & " minor issues, " & passes & " checks passed." & vbNewLine & _
               "The results are on the Data Quality sheet.", vbInformation, "Data audit"
    End If
    Exit Sub

Failed:
    Application.StatusBar = False
    If showResults Then
        MsgBox "The audit did not finish." & vbNewLine & vbNewLine & Err.Description, vbCritical, "Data audit"
    Else
        Err.Raise Err.Number, "RunAudit", Err.Description
    End If
End Sub

' Writes the summary line and the results table, with status colors and data bars
Private Sub WriteResults(ByVal ws As Worksheet, ByRef results() As Variant, ByVal n As Long, _
                         ByVal majors As Long, ByVal minors As Long, ByVal passes As Long)
    Dim headerCells As Range, body As Range, statusCell As Range, bar As Databar
    Dim separator As String

    separator = "   " & ChrW(183) & "   "
    ws.Range(ws.Cells(HEADER_ROW, 2), ws.Cells(HEADER_ROW + 40, 8)).Clear
    With ws.Range("B5")
        .Value = "Records checked: " & Format$(n, "#,##0") & separator & "Major issues: " & majors & separator & _
                 "Minor issues: " & minors & separator & "Passed: " & passes & separator & _
                 "Last run: " & Format$(Now, "mmm d, yyyy h:mm AM/PM")
        .Font.Bold = True
    End With

    Set headerCells = ws.Range(ws.Cells(HEADER_ROW, 2), ws.Cells(HEADER_ROW, 8))
    headerCells.Value = Array("#", "Check", "Rule", "Records flagged", "Share of records", "Status", "How the workbook handles it")
    With headerCells
        .Font.Bold = True
        .Interior.Color = RGB(239, 239, 239)
        .Borders(xlEdgeBottom).Color = RGB(194, 194, 194)
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    ws.Rows(HEADER_ROW).RowHeight = 30

    Set body = ws.Range(ws.Cells(HEADER_ROW + 1, 2), ws.Cells(HEADER_ROW + CHECK_COUNT, 8))
    body.Value = results
    With body
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Borders(xlInsideHorizontal).Color = RGB(231, 231, 231)
        .Borders(xlEdgeBottom).Color = RGB(194, 194, 194)
        .Rows.RowHeight = 30
    End With
    body.Columns(1).HorizontalAlignment = xlCenter
    body.Columns(4).NumberFormat = "#,##0"
    body.Columns(5).NumberFormat = "0.0%"
    body.Columns(6).HorizontalAlignment = xlCenter

    ' The status word carries the meaning; the fill only supports it
    For Each statusCell In body.Columns(6).Cells
        Select Case statusCell.Value
            Case "Pass"
                statusCell.Interior.Color = RGB(222, 245, 226)
            Case "Minor"
                statusCell.Interior.Color = RGB(255, 241, 204)
            Case "Major"
                statusCell.Interior.Color = RGB(252, 225, 212)
            Case Else
                statusCell.Interior.Color = RGB(239, 239, 239)
        End Select
    Next statusCell

    ' Data bars show the share of records flagged on a 0-100% scale (the last check is a count, so it has none)
    Set bar = body.Columns(5).Resize(CHECK_COUNT - 1).FormatConditions.AddDatabar
    bar.MinPoint.Modify newtype:=xlConditionValueNumber, newValue:=0
    bar.MaxPoint.Modify newtype:=xlConditionValueNumber, newValue:=1
    bar.BarColor.Color = RGB(37, 125, 224)
    bar.BarFillType = xlDataBarFillSolid
    bar.BarBorder.Type = xlDataBarBorderNone
End Sub

' Reads one table column into a 2-D array (rows x 1) in a single operation
Private Function ColumnValues(ByVal tbl As ListObject, ByVal columnName As String) As Variant
    ColumnValues = tbl.ListColumns(columnName).DataBodyRange.Value2
End Function
