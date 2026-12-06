Attribute VB_Name = "modUtil"
'==============================================================================
' modUtil: names and small helpers shared by the other modules
'==============================================================================
Option Explicit

' Sheet, table, query and slicer names used by the macros
Public Const SH_DASHBOARD As String = "Dashboard"
Public Const SH_QUALITY As String = "Data Quality"
Public Const SH_DATA As String = "Data"
Public Const TABLE_CRASHES As String = "tblCrashes"
Public Const QUERY_CRASHES As String = "qCrashes"
Public Const BOROUGH_SLICER As String = "Slicer_Borough"

' Returns the value of a named cell on the Settings sheet, such as "Setting_FileName"
Public Function SettingValue(ByVal settingName As String) As Variant
    SettingValue = ThisWorkbook.Names(settingName).RefersToRange.Value
End Function

' Writes a value into a named cell on the Settings sheet
Public Sub SetSettingValue(ByVal settingName As String, ByVal newValue As Variant)
    ThisWorkbook.Names(settingName).RefersToRange.Value = newValue
End Sub

' The Power Query output table: one row per crash
Public Function CrashTable() As ListObject
    Set CrashTable = ThisWorkbook.Worksheets(SH_DATA).ListObjects(TABLE_CRASHES)
End Function

' Pauses screen redraws, events and recalculation while a macro works
Public Sub SpeedOn()
    With Application
        .ScreenUpdating = False
        .EnableEvents = False
        .Calculation = xlCalculationManual
    End With
End Sub

' Restores normal Excel behavior; safe to call more than once
Public Sub SpeedOff()
    With Application
        .Calculation = xlCalculationAutomatic
        .EnableEvents = True
        .ScreenUpdating = True
        .Cursor = xlDefault
        .StatusBar = False
    End With
End Sub

' Returns a folder next to the workbook, such as "data" or "reports", creating it if needed.
' The result ends with a path separator.
Public Function ProjectFolder(ByVal subfolder As String) As String
    Dim folderPath As String
    If Len(ThisWorkbook.Path) = 0 Then
        Err.Raise vbObjectError + 1000, "ProjectFolder", _
            "Save the workbook first, so the data and reports folders next to it can be found."
    End If
    folderPath = ThisWorkbook.Path & Application.PathSeparator & subfolder
    If Len(Dir(folderPath, vbDirectory)) = 0 Then MkDir folderPath
    ProjectFolder = folderPath & Application.PathSeparator
End Function

' Makes text safe for a file name, e.g. "Staten Island" becomes "Staten_Island"
Public Function FileSafe(ByVal rawText As String) As String
    Dim badChar As Variant
    For Each badChar In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        rawText = Replace(rawText, badChar, "")
    Next badChar
    FileSafe = Replace(Trim$(rawText), " ", "_")
End Function
