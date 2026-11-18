Attribute VB_Name = "Sheet2"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
'==============================================================================
' Code for the "kalkulace" sheet
'==============================================================================
Option Explicit

' Clicking an empty product cell (C33:C82) opens the search on top of it.
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    If Not AUTO_POPUP Or gBusy Then Exit Sub
    If Target.CountLarge <> 1 Then Exit Sub
    If Not InEntryRange(Target) Then Exit Sub
    If Len(SafeStr(Target.Value)) = 0 Then SchedulePicker Target
End Sub

' Double-click a filled product cell to choose a different product.
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    If Target.CountLarge <> 1 Then Exit Sub
    If Not InEntryRange(Target) Then Exit Sub
    Cancel = True
    SchedulePicker Target
End Sub

' Typing straight into a product cell opens the search pre-filled with the text.
' Clearing product cells (Delete) also clears their codes in column B.
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim hit As Range, c As Range
    If gBusy Then Exit Sub
    Set hit = EntryCellsIn(Target)
    If hit Is Nothing Then Exit Sub

    If Target.CountLarge = 1 Then
        If Len(SafeStr(hit.Value)) = 0 Then
            ClearRow hit
        Else
            SchedulePicker hit, True
        End If
    Else
        For Each c In hit.Cells
            If Len(SafeStr(c.Value)) = 0 Then ClearRow c
        Next c
    End If
End Sub

' Leaving the sheet (e.g. to paste a new price list into produkty)
' makes the search re-read the catalog next time it opens.
Private Sub Worksheet_Deactivate()
    gStale = True
End Sub

