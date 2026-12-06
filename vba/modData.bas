Attribute VB_Name = "modData"
'==============================================================================
' modData: download crash records from NYC Open Data and reload them
'
'   DownloadLatestData  asks the NYC Open Data API for the dates on the Settings
'                       sheet, saves the CSV in the data folder, then reloads it
'   RefreshData         points the Power Query query at the CSV next to this
'                       workbook, reloads tblCrashes and refreshes the pivots
'==============================================================================
Option Explicit

' Columns requested from the API (dataset h9gi-nx95, "Motor Vehicle Collisions - Crashes")
Private Const API_COLUMNS As String = "collision_id,crash_date,crash_time,borough,zip_code," & _
    "latitude,longitude,on_street_name,cross_street_name," & _
    "number_of_persons_injured,number_of_persons_killed," & _
    "number_of_pedestrians_injured,number_of_pedestrians_killed," & _
    "number_of_cyclist_injured,number_of_cyclist_killed," & _
    "number_of_motorist_injured,number_of_motorist_killed," & _
    "contributing_factor_vehicle_1,contributing_factor_vehicle_2," & _
    "vehicle_type_code1,vehicle_type_code2"
Private Const API_ROW_LIMIT As Long = 1000000

' Settings sheet button: download the period on the Settings sheet, then reload it
Public Sub DownloadLatestData()
    Dim startDate As Date, endDate As Date
    Dim fileName As String, target As String

    On Error GoTo Failed
    startDate = SettingValue("Setting_StartDate")
    endDate = SettingValue("Setting_EndDate")
    If endDate < startDate Then
        MsgBox "The end date on the Settings sheet is before the start date.", vbExclamation, "Download data"
        Exit Sub
    End If
    fileName = DataFileName(startDate, endDate)
    target = ProjectFolder("data") & fileName

    If MsgBox("Download NYC crash records from " & Format$(startDate, "mmm d, yyyy") & " to " & _
              Format$(endDate, "mmm d, yyyy") & "?" & vbNewLine & vbNewLine & _
              "The file is saved as data\" & fileName & ". A full year is about 20 MB.", _
              vbQuestion + vbOKCancel, "Download data") <> vbOK Then Exit Sub

    Application.Cursor = xlWait
    Application.StatusBar = "Downloading crash records from NYC Open Data..."
    DownloadToFile BuildApiUrl(startDate, endDate), target
    Application.Cursor = xlDefault
    Application.StatusBar = False

    SetSettingValue "Setting_FileName", fileName
    SetSettingValue "Setting_LastDownload", Now
    RefreshData
    Exit Sub

Failed:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    MsgBox "The download did not finish." & vbNewLine & vbNewLine & Err.Description, vbCritical, "Download data"
End Sub

' Dashboard button: reload the CSV named on the Settings sheet and refresh every pivot table
Public Sub RefreshData()
    Dim csvPath As String, started As Single, rowCount As Long

    On Error GoTo Failed
    csvPath = ProjectFolder("data") & SettingValue("Setting_FileName")
    If Len(Dir(csvPath)) = 0 Then
        MsgBox "The data file was not found:" & vbNewLine & csvPath & vbNewLine & vbNewLine & _
               "Use Download latest data on the Settings sheet, or copy the CSV into the data folder.", _
               vbExclamation, "Refresh data"
        Exit Sub
    End If

    started = Timer
    SpeedOn
    Application.StatusBar = "Loading " & SettingValue("Setting_FileName") & " with Power Query..."
    PointQueryAt csvPath
    CrashTable.QueryTable.Refresh BackgroundQuery:=False

    Application.StatusBar = "Refreshing the pivot tables..."
    RefreshPivots
    SetSettingValue "Setting_LastRefresh", Now
    rowCount = CrashTable.ListRows.Count
    SpeedOff

    MsgBox Format$(rowCount, "#,##0") & " crash records loaded in " & Format$(Timer - started, "0") & _
           " seconds." & vbNewLine & "Run the data audit to check the new data.", vbInformation, "Refresh data"
    Exit Sub

Failed:
    SpeedOff
    MsgBox "The refresh did not finish." & vbNewLine & vbNewLine & Err.Description, vbCritical, "Refresh data"
End Sub

' All dashboard pivot tables share one pivot cache, so this refreshes them all
Public Sub RefreshPivots()
    Dim cache As PivotCache
    For Each cache In ThisWorkbook.PivotCaches
        cache.Refresh
    Next cache
End Sub

' Rewrites the path inside File.Contents("...") in the qCrashes M code,
' so the query reads the CSV in this workbook's data folder on any computer
Private Sub PointQueryAt(ByVal csvPath As String)
    Const MARKER As String = "File.Contents("""
    Dim query As Object, m As String, pathStart As Long, pathEnd As Long

    Set query = ThisWorkbook.Queries(QUERY_CRASHES)
    m = query.Formula
    pathStart = InStr(1, m, MARKER, vbTextCompare)
    If pathStart = 0 Then
        Err.Raise vbObjectError + 1003, "PointQueryAt", "File.Contents was not found in the " & QUERY_CRASHES & " query."
    End If
    pathStart = pathStart + Len(MARKER)
    pathEnd = InStr(pathStart, m, """")
    If Mid$(m, pathStart, pathEnd - pathStart) <> csvPath Then
        query.Formula = Left$(m, pathStart - 1) & csvPath & Mid$(m, pathEnd)
    End If
End Sub

' nyc_crashes_2025.csv for a calendar year, otherwise nyc_crashes_20250101_20250630.csv
Private Function DataFileName(ByVal startDate As Date, ByVal endDate As Date) As String
    If Year(startDate) = Year(endDate) And Format$(startDate, "mmdd") = "0101" And Format$(endDate, "mmdd") = "1231" Then
        DataFileName = "nyc_crashes_" & Year(startDate) & ".csv"
    Else
        DataFileName = "nyc_crashes_" & Format$(startDate, "yyyymmdd") & "_" & Format$(endDate, "yyyymmdd") & ".csv"
    End If
End Function

' Builds the API request (SoQL), e.g. ...h9gi-nx95.csv?$select=...&$where=crash_date between '...' and '...'
Private Function BuildApiUrl(ByVal startDate As Date, ByVal endDate As Date) As String
    Dim whereClause As String
    whereClause = "crash_date between '" & Format$(startDate, "yyyy-mm-dd") & "T00:00:00' and '" & _
                  Format$(endDate, "yyyy-mm-dd") & "T23:59:59'"
    BuildApiUrl = SettingValue("Setting_ApiEndpoint") & _
        "?$select=" & API_COLUMNS & _
        "&$where=" & UrlEncode(whereClause) & _
        "&$order=crash_date,collision_id" & _
        "&$limit=" & API_ROW_LIMIT
End Function

' Percent-encodes text for a URL query string (letters, digits and - _ . ~ stay as they are)
Private Function UrlEncode(ByVal rawText As String) As String
    Dim i As Long, ch As String, result As String
    For i = 1 To Len(rawText)
        ch = Mid$(rawText, i, 1)
        If ch Like "[A-Za-z0-9]" Or ch = "-" Or ch = "_" Or ch = "." Or ch = "~" Then
            result = result & ch
        Else
            result = result & "%" & Right$("0" & Hex$(AscW(ch)), 2)
        End If
    Next i
    UrlEncode = result
End Function

' Downloads a URL to a file. The old file is replaced only after a complete, valid download.
Private Sub DownloadToFile(ByVal url As String, ByVal target As String)
    Dim http As Object, stream As Object, body() As Byte, firstBytes As String, i As Long
    Dim tempFile As String

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 30000, 30000, 60000, 900000      ' resolve, connect, send, receive (milliseconds)
    http.Open "GET", url, False
    http.SetRequestHeader "Accept", "text/csv"
    http.Send
    If http.Status <> 200 Then
        Err.Raise vbObjectError + 1001, "DownloadToFile", "NYC Open Data answered " & http.Status & " " & http.StatusText & "."
    End If

    ' The CSV must start with the header row, e.g. "collision_id","crash_date",...
    body = http.ResponseBody
    For i = 0 To 40
        If i > UBound(body) Then Exit For
        firstBytes = firstBytes & Chr$(body(i))
    Next i
    If InStr(1, firstBytes, "collision_id", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 1002, "DownloadToFile", "The response was not the expected CSV file."
    End If

    tempFile = target & ".part"
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1                   ' binary
    stream.Open
    stream.Write body
    stream.SaveToFile tempFile, 2     ' overwrite
    stream.Close

    If Len(Dir(target)) > 0 Then Kill target
    Name tempFile As target
End Sub
