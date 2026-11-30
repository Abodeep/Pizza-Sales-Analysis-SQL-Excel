Sub ClearAllFilters()
    Dim sc As SlicerCache
    On Error Resume Next
    For Each sc In ThisWorkbook.SlicerCaches
        If sc.SlicerCacheType = xlTimeline Then
            sc.TimelineState.SetFilterDateRange "", ""
            sc.ClearDateFilter
        Else
            sc.ClearManualFilter
        End If
    Next sc
End Sub
