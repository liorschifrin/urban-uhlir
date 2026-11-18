Attribute VB_Name = "modProductPicker"
'==============================================================================
' Type-ahead product search for the "kalkulace" sheet
'
'   - Click an empty cell in kalkulace!C33:C82 (named range ProductEntry), or
'     just start typing in it: a search box opens on top of the cell.
'   - Every keystroke searches ALL rows of the "produkty" sheet (no 32,767
'     limit): keywords in any order, accents ignored, name or product code.
'   - If column A of that row holds a category other than "Vse", only that
'     category is searched (same rule as the old dropdown).
'   - Up/Down choose, Enter or Tab confirm, Esc cancel.
'   - Confirming writes the product code to column B and the name to
'     column C. The existing formulas (AI, D, E, K..AH) do the rest.
'
' All non-ASCII text is written as \uXXXX and decoded by CZ(), so this file
' works on any Windows or Mac language setting.
'==============================================================================
Option Explicit

' ---- catalog sheet layout ----------------------------------------------------
Public Const CATALOG_SHEET As String = "produkty"
Public Const CAT_FIRST_ROW As Long = 2           ' first data row
Public Const CAT_COL_CATEGORY As Long = 1        ' A  Kategorie
Public Const CAT_COL_CODE As Long = 4            ' D  Cislo_zbozi2
Public Const CAT_COL_NAME As Long = 5            ' E  Nazev_sortimentu
Public Const CAT_COL_PRICE As Long = 9           ' I  Cena_mj
Public Const CAT_COL_UNIT As Long = 10           ' J  Mj

' ---- entry cells on kalkulace --------------------------------------------------
Public Const ENTRY_NAME As String = "ProductEntry"   ' kalkulace!$C$33:$C$82
Public Const ENTRY_OFFSET_CATEGORY As Long = -2      ' column A, relative to C
Public Const ENTRY_OFFSET_CODE As Long = -1          ' column B, relative to C
Public Const ALL_CATEGORIES As String = "V\u0161e"   ' "Vse" with hacek = no filter

' ---- behaviour ---------------------------------------------------------------
Public Const MAX_SHOW As Long = 200              ' rows listed (the search covers all)
Public Const AUTO_POPUP As Boolean = True        ' open on clicking an empty C cell
Public Const MOVE_AFTER_PICK_ROWS As Long = 1    ' after a pick, go to the next row

' ---- catalog cache (rebuilt when produkty changes) ---------------------------
Public gName() As String
Public gCode() As Variant
Public gPrice() As String
Public gUnit() As String
Public gCat() As String          ' normalized category
Public gKeys() As String         ' normalized search text: name + code
Public gCount As Long
Public gBusy As Boolean          ' suppresses sheet events while we work
Public gStale As Boolean         ' set when the user leaves kalkulace

Private gLoadedLastRow As Long
Private gPending As Range
Private gPendingTyped As Boolean
Private gFoldFrom() As String, gFoldTo() As String, gFoldReady As Boolean

#If Not Mac Then
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
#End If

'==============================================================================
' Called from the kalkulace sheet's code
'==============================================================================
Public Function EntryRange() As Range
    On Error Resume Next
    Set EntryRange = ThisWorkbook.Names(ENTRY_NAME).RefersToRange
End Function

Public Function InEntryRange(ByVal Target As Range) As Boolean
    Dim r As Range
    Set r = EntryRange()
    If r Is Nothing Then Exit Function
    If r.Worksheet.Name <> Target.Worksheet.Name Then Exit Function
    InEntryRange = Not (Intersect(r, Target) Is Nothing)
End Function

Public Function EntryCellsIn(ByVal Target As Range) As Range
    Dim r As Range
    Set r = EntryRange()
    If r Is Nothing Then Exit Function
    If r.Worksheet.Name <> Target.Worksheet.Name Then Exit Function
    Set EntryCellsIn = Intersect(r, Target)
End Function

' Open the picker as soon as Excel is idle (keeps event handlers short).
' A request caused by typing wins over the SelectionChange that follows it.
Public Sub SchedulePicker(ByVal Target As Range, Optional ByVal fromTyping As Boolean = False)
    If gBusy Then Exit Sub
    If Not gPending Is Nothing Then
        If gPendingTyped And Not fromTyping Then Exit Sub
    End If
    Set gPending = Target
    gPendingTyped = fromTyping
    Application.OnTime Now, "'" & ThisWorkbook.Name & "'!RunPendingPicker"
End Sub

Public Sub RunPendingPicker()
    Dim t As Range, typed As Boolean
    If gPending Is Nothing Then Exit Sub
    Set t = gPending: typed = gPendingTyped
    Set gPending = Nothing: gPendingTyped = False
    If TypeName(Selection) <> "Range" Then Exit Sub
    If ActiveSheet.Name <> t.Worksheet.Name Then Exit Sub
    ShowPicker t, typed
End Sub

' Optional: assign a shortcut (Tools > Macro > Macros > Options) to open the search on demand.
Public Sub OpenPickerOnActiveCell()
    If TypeName(Selection) <> "Range" Then Exit Sub
    If InEntryRange(ActiveCell) Then ShowPicker ActiveCell
End Sub

Public Sub ShowPicker(ByVal Target As Range, Optional ByVal fromTyping As Boolean = False)
    Dim f As frmProductPicker, dR As Long, dC As Long, doMove As Boolean
    Dim initialText As String
    If gBusy Then Exit Sub
    gBusy = True
    On Error GoTo CleanUp

    EnsureCatalogLoaded
    If gCount = 0 Then GoTo CleanUp

    If fromTyping Then initialText = SafeStr(Target.Value)
    Set f = New frmProductPicker
    f.Prepare Target, initialText, SafeStr(Target.Offset(0, ENTRY_OFFSET_CATEGORY).Value)
    f.Show vbModal

    If f.SelectedIndex > 0 Then
        FillRow Target, f.SelectedIndex
        Application.EnableEvents = False: SafeSelect Target, MOVE_AFTER_PICK_ROWS, 0: Application.EnableEvents = True
    Else
        If fromTyping Then RestoreRow Target
        If f.MoveRows <> 0 Or f.MoveCols <> 0 Then
            dR = f.MoveRows: dC = f.MoveCols: doMove = True
        End If
    End If

CleanUp:
    If Err.Number <> 0 Then MsgBox CZ("Vyhled\u00e1v\u00e1n\u00ed produkt\u016f: ") & Err.Description, vbExclamation
    If Not f Is Nothing Then Unload f
    Application.EnableEvents = True
    gBusy = False
    ' Move only after gBusy is cleared, so landing on the next empty row
    ' opens the search there (continuous keyboard entry).
    If doMove Then SafeSelect Target, dR, dC
End Sub

' Run after editing the produkty sheet if the search seems out of date.
Public Sub ReloadProducts()
    EnsureCatalogLoaded True
    MsgBox Format(gCount, "#,##0") & CZ(" produkt\u016f na\u010dteno."), vbInformation
End Sub

'==============================================================================
' Catalog cache
'==============================================================================
Public Sub EnsureCatalogLoaded(Optional ByVal force As Boolean = False)
    Dim ws As Worksheet, data As Variant, lastRow As Long, r As Long, n As Long, k As Long
    Dim nm As String, cd As Variant, lastCol As Long

    Set ws = ThisWorkbook.Worksheets(CATALOG_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, CAT_COL_NAME).End(xlUp).Row
    r = ws.Cells(ws.Rows.Count, CAT_COL_CODE).End(xlUp).Row
    If r > lastRow Then lastRow = r
    If lastRow < CAT_FIRST_ROW Then gCount = 0: Exit Sub
    If Not force And Not gStale And gCount > 0 And lastRow = gLoadedLastRow Then Exit Sub

    Application.StatusBar = CZ("Na\u010d\u00edt\u00e1m cen\u00edk...")
    lastCol = CAT_COL_UNIT
    If CAT_COL_PRICE > lastCol Then lastCol = CAT_COL_PRICE
    data = ws.Range(ws.Cells(CAT_FIRST_ROW, 1), ws.Cells(lastRow, lastCol)).Value
    n = UBound(data, 1)

    ReDim gName(1 To n): ReDim gCode(1 To n): ReDim gPrice(1 To n)
    ReDim gUnit(1 To n): ReDim gCat(1 To n): ReDim gKeys(1 To n)
    For r = 1 To n
        nm = Trim$(SafeStr(data(r, CAT_COL_NAME)))
        cd = data(r, CAT_COL_CODE)
        If IsError(cd) Then cd = Empty
        If Len(nm) > 0 Or Len(SafeStr(cd)) > 0 Then
            k = k + 1
            gName(k) = nm
            gCode(k) = cd
            gPrice(k) = PriceText(data(r, CAT_COL_PRICE))
            gUnit(k) = Trim$(SafeStr(data(r, CAT_COL_UNIT)))
            gCat(k) = NormalizeText(Trim$(SafeStr(data(r, CAT_COL_CATEGORY))))
            gKeys(k) = NormalizeText(nm & " " & SafeStr(cd))
        End If
    Next r
    gCount = k
    gLoadedLastRow = lastRow
    gStale = False
    Application.StatusBar = False
End Sub

Private Function PriceText(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbCurrency, vbDecimal, vbInteger, vbLong
            PriceText = Format(v, "#,##0.00")
        Case Else
            PriceText = Trim$(CStr(v))
    End Select
End Function

' "" or "Vse" = whole catalog; otherwise the normalized category name.
Public Function CategoryKey(ByVal category As String) As String
    Dim k As String
    k = NormalizeText(Trim$(category))
    If k = NormalizeText(CZ(ALL_CATEGORIES)) Then k = ""
    CategoryKey = k
End Function

'==============================================================================
' Writing to the kalkulace row
'==============================================================================
Public Sub FillRow(ByVal Target As Range, ByVal idx As Long)
    Application.EnableEvents = False
    If VarType(gCode(idx)) = vbString And IsNumeric(gCode(idx)) Then
        ' text code that looks like a number: keep it text so MATCH still finds it
        Target.Offset(0, ENTRY_OFFSET_CODE).Value = "'" & gCode(idx)
    Else
        Target.Offset(0, ENTRY_OFFSET_CODE).Value = gCode(idx)
    End If
    Target.Value = gName(idx)
    Application.EnableEvents = True
End Sub

' Name cell emptied: empty the code cell too.
Public Sub ClearRow(ByVal Target As Range)
    Application.EnableEvents = False
    Target.Offset(0, ENTRY_OFFSET_CODE).ClearContents
    Application.EnableEvents = True
End Sub

' The user typed over a product and then cancelled: put the product name back.
' If the row had no product, the typed text stays (and shows red).
Public Sub RestoreRow(ByVal Target As Range)
    Dim code As String, i As Long
    code = SafeStr(Target.Offset(0, ENTRY_OFFSET_CODE).Value)
    If Len(code) = 0 Then Exit Sub
    For i = 1 To gCount
        If SafeStr(gCode(i)) = code Then
            Application.EnableEvents = False
            Target.Value = gName(i)
            Application.EnableEvents = True
            Exit Sub
        End If
    Next i
End Sub

Private Sub SafeSelect(ByVal Target As Range, ByVal dRows As Long, ByVal dCols As Long)
    Dim r As Long, c As Long
    r = Target.Row + dRows: c = Target.Column + dCols
    If r < 1 Or c < 1 Or r > Target.Worksheet.Rows.Count Or c > Target.Worksheet.Columns.Count Then Exit Sub
    Target.Worksheet.Cells(r, c).Select
End Sub

'==============================================================================
' Text helpers
'==============================================================================
Public Function SafeStr(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    SafeStr = CStr(v)
End Function

' Decodes \uXXXX escapes (keeps this source pure ASCII).
Public Function CZ(ByVal s As String) As String
    Dim p As Long
    p = InStr(1, s, "\u", vbBinaryCompare)
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & Mid$(s, p + 2, 4))) & Mid$(s, p + 6)
        p = InStr(p + 1, s, "\u", vbBinaryCompare)
    Loop
    CZ = s
End Function

' Lower-case and strip Latin accents, so "zidle" finds the accented spelling.
Public Function NormalizeText(ByVal s As String) As String
    Dim i As Long, k As Long, hasHigh As Boolean, w As Long
    s = LCase$(s)
    For i = 1 To Len(s)
        w = AscW(Mid$(s, i, 1))
        If w > 127 Or w < 0 Then hasHigh = True: Exit For
    Next i
    If hasHigh Then
        If Not gFoldReady Then BuildFoldMap
        For k = 1 To UBound(gFoldFrom)
            If InStr(1, s, gFoldFrom(k), vbBinaryCompare) > 0 Then s = Replace(s, gFoldFrom(k), gFoldTo(k))
        Next k
    End If
    NormalizeText = s
End Function

Private Sub BuildFoldMap()
    ' letter=hex code points of lower-case accented forms. Extend as needed.
    Const MAP As String = "a=E1,E0,E2,E4,E3,E5,103,105;c=E7,107,10D;d=10F;" & _
        "e=E9,E8,EA,EB,11B,119;i=ED,EC,EE,EF;l=13A,13E,142;n=F1,144,148;" & _
        "o=F3,F2,F4,F6,F5,151,F8;r=155,159;s=15B,161;t=165;u=FA,F9,FB,FC,16F,171;" & _
        "y=FD,FF;z=17A,17C,17E;ss=DF"
    Dim groups As Variant, parts As Variant, codes As Variant
    Dim g As Variant, c As Variant, n As Long
    ReDim gFoldFrom(1 To 100): ReDim gFoldTo(1 To 100)
    groups = Split(MAP, ";")
    For Each g In groups
        parts = Split(g, "=")
        codes = Split(parts(1), ",")
        For Each c In codes
            n = n + 1
            gFoldFrom(n) = ChrW(CLng("&H" & c))
            gFoldTo(n) = parts(0)
        Next c
    Next g
    ReDim Preserve gFoldFrom(1 To n): ReDim Preserve gFoldTo(1 To n)
    gFoldReady = True
End Sub

'==============================================================================
' Placing the form over the cell
'==============================================================================
Public Sub PositionFormOverCell(ByVal frm As Object, ByVal cell As Range)
    Dim pn As Pane, i As Long, ppp As Double, borderX As Double, captionY As Double
    On Error GoTo Fallback
    For i = 1 To ActiveWindow.Panes.Count
        If Not Intersect(ActiveWindow.Panes(i).VisibleRange, cell) Is Nothing Then
            Set pn = ActiveWindow.Panes(i): Exit For
        End If
    Next i
    If pn Is Nothing Then GoTo Fallback

    ppp = PointsPerPixel()
    borderX = (frm.Width - frm.InsideWidth) / 2
    captionY = frm.Height - frm.InsideHeight - borderX
    frm.Left = pn.PointsToScreenPixelsX(cell.Left) * ppp - borderX
    frm.Top = pn.PointsToScreenPixelsY(cell.Top) * ppp - captionY
    Exit Sub
Fallback:
    frm.Left = Application.Left + (Application.Width - frm.Width) / 2
    frm.Top = Application.Top + (Application.Height - frm.Height) / 3
End Sub

Private Function PointsPerPixel() As Double
#If Mac Then
    PointsPerPixel = 1
#Else
    Dim hdc As LongPtr, dpi As Long
    hdc = GetDC(0)
    dpi = GetDeviceCaps(hdc, 88)   ' LOGPIXELSX
    ReleaseDC 0, hdc
    If dpi <= 0 Then dpi = 96
    PointsPerPixel = 72 / dpi
#End If
End Function


