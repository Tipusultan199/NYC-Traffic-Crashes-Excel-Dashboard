Attribute VB_Name = "modDashboard"
'==============================================================================
' modDashboard: slicer helpers used by the dashboard buttons and the reports
'==============================================================================
Option Explicit

' Dashboard button: clears every slicer and the timeline, so all crashes show
Public Sub ResetFilters()
    Dim cache As SlicerCache
    For Each cache In ThisWorkbook.SlicerCaches
        If cache.SlicerCacheType = xlTimeline Then
            cache.ClearDateFilter
        Else
            cache.ClearManualFilter
        End If
    Next cache
End Sub

' Selects a single slicer item, e.g. ShowOnly "Slicer_Borough", "Queens"
Public Sub ShowOnly(ByVal slicerCacheName As String, ByVal itemName As String)
    Dim cache As SlicerCache, item As SlicerItem
    Set cache = ThisWorkbook.SlicerCaches(slicerCacheName)
    cache.SlicerItems(itemName).Selected = True     ' select it first: a slicer must keep one item selected
    For Each item In cache.SlicerItems
        If item.Name <> itemName Then item.Selected = False
    Next item
End Sub

' Describes the borough slicer, e.g. "All boroughs", "Queens" or "2 boroughs"
Public Function BoroughSelection() As String
    Dim item As SlicerItem, picked As Long, total As Long, lastPicked As String
    For Each item In ThisWorkbook.SlicerCaches(BOROUGH_SLICER).SlicerItems
        total = total + 1
        If item.Selected Then
            picked = picked + 1
            lastPicked = item.Name
        End If
    Next item
    If picked = total Then
        BoroughSelection = "All boroughs"
    ElseIf picked = 1 Then
        BoroughSelection = lastPicked
    Else
        BoroughSelection = picked & " boroughs"
    End If
End Function
