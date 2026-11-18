Attribute VB_Name = "frmProductPicker"
Attribute VB_Base = "0{9D8279A6-4723-CD46-96FE-133CBAFD4293}{6820F922-796D-C747-8078-E8E4DEDBC682}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
'==============================================================================
' Code for the UserForm frmProductPicker (search popup for kalkulace).
' The controls are created here at run time; the form itself stays empty.
'==============================================================================
Option Explicit

Private WithEvents txt As MSForms.TextBox
Attribute txt.VB_VarHelpID = -1
Private WithEvents lst As MSForms.ListBox
Attribute lst.VB_VarHelpID = -1
Private lbl As MSForms.Label

Public SelectedIndex As Long   ' row in the catalog cache, 0 = nothing chosen
Public MoveRows As Long        ' set when the user arrows away from an empty box
Public MoveCols As Long

Private hits() As Long         ' ALL matches for lastQuery (not only those shown)
Private hitCount As Long
Private lastQuery As String
Private catKey As String       ' "" = whole catalog
Private catLabel As String

Private Sub UserForm_Initialize()
    Me.StartUpPosition = 0
    Me.Caption = "Vyhledat produkt"            ' title bar: ASCII only
    Me.Width = 560
    Me.Height = 262

    Set txt = Me.Controls.Add("Forms.TextBox.1", "txtSearch")
    With txt
        .Left = 0: .Top = 0: .Width = Me.InsideWidth: .Height = 18
        .Font.Name = "Segoe UI": .Font.Size = 10
        .TabKeyBehavior = True
        .EnterKeyBehavior = False
    End With

    Set lst = Me.Controls.Add("Forms.ListBox.1", "lstResults")
    With lst
        .Left = 0: .Top = 20: .Width = Me.InsideWidth: .Height = Me.InsideHeight - 48
        .Font.Name = "Segoe UI": .Font.Size = 9
        .ColumnCount = 5
        .ColumnWidths = "350;70;70;30;0"       ' name; code; price; unit; hidden index
        .TabStop = False
    End With

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblStatus")
    With lbl
        .Left = 4: .Top = Me.InsideHeight - 26: .Width = Me.InsideWidth - 8: .Height = 24
        .Font.Name = "Segoe UI": .Font.Size = 8
        .ForeColor = RGB(96, 96, 96)
        .WordWrap = True
    End With

    ReDim hits(1 To 1)
End Sub

' Called by ShowPicker before .Show
Public Sub Prepare(ByVal Target As Range, ByVal initialText As String, ByVal category As String)
    catKey = CategoryKey(category)
    If Len(catKey) > 0 Then catLabel = Trim$(category)
    PositionFormOverCell Me, Target
    If Len(initialText) > 0 Then
        txt.Text = initialText                 ' fires txt_Change -> search
    Else
        RunSearch
    End If
End Sub

Private Sub UserForm_Activate()
    txt.SetFocus
    txt.SelStart = Len(txt.Text)
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        CancelPick
    End If
End Sub

'------------------------------------------------------------------------------
' Search
'------------------------------------------------------------------------------
Private Sub txt_Change()
    RunSearch
End Sub

Private Sub RunSearch()
    Dim q As String, tokens() As String, newHits() As Long
    Dim i As Long, k As Long, n As Long

    q = Trim$(NormalizeText(txt.Text))
    Do While InStr(q, "  ") > 0: q = Replace(q, "  ", " "): Loop

    If Len(q) = 0 Then
        lst.Clear: hitCount = 0: lastQuery = ""
        lbl.Caption = CZ("Pi\u0161te kl\u00ed\u010dov\u00e1 slova v libovoln\u00e9m po\u0159ad\u00ed (n\u00e1zev nebo k\u00f3d)") & _
            ScopeText() & vbLf & KeysText()
        Exit Sub
    End If

    tokens = Split(q, " ")

    If Len(lastQuery) > 0 And Left$(q, Len(lastQuery)) = lastQuery Then
        ' Characters were only added: refine the previous result.
        ReDim newHits(1 To IIf(hitCount > 0, hitCount, 1))
        For k = 1 To hitCount
            i = hits(k)
            If AllTokensIn(gKeys(i), tokens) Then n = n + 1: newHits(n) = i
        Next k
    Else
        ReDim newHits(1 To gCount)
        For i = 1 To gCount
            If Len(catKey) > 0 Then
                If gCat(i) <> catKey Then GoTo NextRow
            End If
            If AllTokensIn(gKeys(i), tokens) Then n = n + 1: newHits(n) = i
NextRow:
        Next i
    End If

    hits = newHits: hitCount = n: lastQuery = q
    ShowHits tokens(0)
End Sub

Private Function AllTokensIn(ByRef s As String, ByRef tokens() As String) As Boolean
    Dim t As Long
    For t = LBound(tokens) To UBound(tokens)
        If InStr(1, s, tokens(t), vbBinaryCompare) = 0 Then Exit Function
    Next t
    AllTokensIn = True
End Function

' Names that START with the first keyword are listed first.
Private Sub ShowHits(ByVal firstTok As String)
    Dim cap As Long, shown As Long, k As Long, i As Long, pass As Long
    Dim isPrefix As Boolean, out() As Variant

    cap = hitCount: If cap > MAX_SHOW Then cap = MAX_SHOW
    If cap = 0 Then
        lst.Clear
        lbl.Caption = CZ("Nic nenalezeno") & ScopeText() & vbLf & KeysText()
        Exit Sub
    End If

    ReDim out(0 To cap - 1, 0 To 4)
    For pass = 1 To 2
        For k = 1 To hitCount
            If shown >= cap Then Exit For
            i = hits(k)
            isPrefix = (Left$(gKeys(i), Len(firstTok)) = firstTok)
            If isPrefix = (pass = 1) Then
                out(shown, 0) = gName(i)
                out(shown, 1) = SafeStr(gCode(i))
                out(shown, 2) = gPrice(i)
                out(shown, 3) = gUnit(i)
                out(shown, 4) = CStr(i)
                shown = shown + 1
            End If
        Next k
    Next pass

    lst.List = out
    lst.ListIndex = 0
    If hitCount > cap Then
        lbl.Caption = Format(hitCount, "#,##0") & CZ(" nalezeno, zobrazeno prvn\u00edch ") & cap & _
            CZ(" \u2013 pi\u0161te d\u00e1l pro zp\u0159esn\u011bn\u00ed") & ScopeText() & vbLf & KeysText()
    Else
        lbl.Caption = Format(hitCount, "#,##0") & CZ(" nalezeno") & ScopeText() & vbLf & KeysText()
    End If
End Sub

Private Function ScopeText() As String
    If Len(catKey) > 0 Then
        ScopeText = CZ("  \u00b7  kategorie: ") & catLabel
    Else
        ScopeText = CZ("  \u00b7  ") & Format(gCount, "#,##0") & CZ(" produkt\u016f")
    End If
End Function

Private Function KeysText() As String
    KeysText = CZ("\u2191 \u2193 v\u00fdb\u011br   \u00b7   Enter potvrdit   \u00b7   Esc zru\u0161it")
End Function

'------------------------------------------------------------------------------
' Keyboard: focus stays in the text box, arrows drive the list
'------------------------------------------------------------------------------
Private Sub txt_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Dim boxEmpty As Boolean
    boxEmpty = (Len(txt.Text) = 0)

    Select Case KeyCode
        Case vbKeyDown
            If boxEmpty Then LeaveCell 1, 0 Else MoveSel 1
            KeyCode = 0
        Case vbKeyUp
            If boxEmpty Then LeaveCell -1, 0 Else MoveSel -1
            KeyCode = 0
        Case vbKeyPageDown
            MoveSel 10: KeyCode = 0
        Case vbKeyPageUp
            MoveSel -10: KeyCode = 0
        Case vbKeyLeft, vbKeyRight
            If boxEmpty Then
                LeaveCell 0, IIf(KeyCode = vbKeyRight, 1, -1)
                KeyCode = 0
            End If
        Case vbKeyReturn, vbKeyTab
            If lst.ListIndex >= 0 Then
                AcceptPick
            ElseIf boxEmpty Then
                If KeyCode = vbKeyTab Then LeaveCell 0, 1 Else LeaveCell 1, 0
            End If
            KeyCode = 0
        Case vbKeyEscape
            CancelPick
            KeyCode = 0
    End Select
End Sub

Private Sub lst_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Select Case KeyCode
        Case vbKeyReturn, vbKeyTab: AcceptPick: KeyCode = 0
        Case vbKeyEscape: CancelPick: KeyCode = 0
    End Select
End Sub

Private Sub lst_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    AcceptPick
End Sub

Private Sub MoveSel(ByVal delta As Long)
    Dim n As Long
    If lst.ListCount = 0 Then Exit Sub
    n = lst.ListIndex + delta
    If n < 0 Then n = 0
    If n > lst.ListCount - 1 Then n = lst.ListCount - 1
    lst.ListIndex = n
End Sub

Private Sub AcceptPick()
    If lst.ListIndex < 0 Then Exit Sub
    SelectedIndex = CLng(lst.List(lst.ListIndex, 4))
    MoveRows = 0: MoveCols = 0
    Me.Hide
End Sub

Private Sub LeaveCell(ByVal dRows As Long, ByVal dCols As Long)
    SelectedIndex = 0
    MoveRows = dRows: MoveCols = dCols
    Me.Hide
End Sub

Private Sub CancelPick()
    SelectedIndex = 0
    MoveRows = 0: MoveCols = 0
    Me.Hide
End Sub


