VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "WfcPropertyGrid"
Option Explicit

' A list of properties in two columns, as in Visual Basic's Properties window.
' It draws itself in a PictureBox; the row that is selected has an editor: a
' text box, a list to choose from, or a button for a dialog. The owner gives
' the controls (`Attach`), the rows (`Clear`, `AddRow`, `Finish`) and does what
' the events ask for.

' The user gave the row another value: the text, or for a row with choices the
' text of the choice, which is number `Index`.
Public Event Changed(ByVal Key As String, ByVal Value As String, ByVal Index As Long)
' The "..." button, or a double click on a row that has one.
Public Event MoreClick(ByVal Key As String)
' The Delete key: the row back to its default.
Public Event ResetRow(ByVal Key As String)
Public Event Selected(ByVal Key As String)

Private Type GridRect
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type GridRow
    Key As String
    Title As String
    Value As String
    Kind As String          ' text, list, more, textmore, readonly
    Bold As Boolean
    Choices As String       ' with vbLf between them
    Swatch As Long          ' a color to show before the value; -1 for none
End Type

Private Declare Function DrawText Lib "user32" Alias "DrawTextA" ( _
    ByVal dc As Long, ByVal text As String, ByVal length As Long, _
    area As GridRect, ByVal flags As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" ( _
    ByVal window As Long, ByVal message As Long, ByVal first As Long, _
    ByVal second As Long) As Long
Private Declare Function GetObjectBytes Lib "gdi32" Alias "GetObjectA" ( _
    ByVal thing As Long, ByVal size As Long, result As Byte) As Long
Private Declare Function CreateFontIndirect Lib "gdi32" Alias "CreateFontIndirectA" ( _
    request As Byte) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal thing As Long) As Long
Private Declare Function GetStockObject Lib "gdi32" (ByVal index As Long) As Long
Private Declare Function SelectObject Lib "gdi32" ( _
    ByVal dc As Long, ByVal thing As Long) As Long
Private Declare Function SetBkMode Lib "gdi32" ( _
    ByVal dc As Long, ByVal mode As Long) As Long
Private Declare Function SetTextColor Lib "gdi32" ( _
    ByVal dc As Long, ByVal color As Long) As Long
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" ( _
    ByVal window As Long, ByVal index As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" ( _
    ByVal window As Long, ByVal index As Long, ByVal value As Long) As Long
Private Declare Function SetWindowPos Lib "user32" ( _
    ByVal window As Long, ByVal after As Long, ByVal x As Long, ByVal y As Long, _
    ByVal width As Long, ByVal height As Long, ByVal flags As Long) As Long
Private Declare Function GetSysColor Lib "user32" (ByVal index As Long) As Long

Private WithEvents surface As PictureBox
Private WithEvents bar As VScrollBar
Private WithEvents box As TextBox
Private WithEvents list As ComboBox
Private WithEvents button As CommandButton
Private rows() As GridRow
Private count As Long
Private chosen As Long          ' the selected row, or -1
Private wantedKey As String     ' the row to select again after `Clear`
Private first As Long           ' the first row in view
Private rowHeight As Long       ' in pixels
Private share As Double         ' of the width that the names have
Private boldFont As Long
Private filling As Boolean
Private sending As Boolean
Private dragging As Boolean
Private search As String
Private searchTime As Double
Private searchFrom As Long

Private Sub Class_Initialize()
    chosen = -1
    share = 0.45
End Sub

Private Sub Class_Terminate()
    If boldFont <> 0 Then Call DeleteObject(boldFont)
End Sub

' The controls are on the PictureBox, except the scroll bar beside it. The
' ComboBox has Style 2.
Public Sub Attach(ByVal picture As PictureBox, ByVal scroll As VScrollBar, _
                  ByVal text As TextBox, ByVal choice As ComboBox, _
                  ByVal more As CommandButton)
    Dim area As GridRect, before As Long, unit As Long
    Set surface = picture
    Set bar = scroll
    Set box = text
    Set list = choice
    Set button = more
    surface.ScaleMode = 3
    before = SelectObject(surface.hDC, PlainFont())
    Call DrawText(surface.hDC, "Xg", -1, area, &HC20)
    Call SelectObject(surface.hDC, before)
    unit = OnePixel()
    rowHeight = area.Bottom + 5 * unit
    ' (The list box part of a row is as high as the row.)
    Call SendMessage(list.hWnd, &H153, -1, rowHeight - 6 * unit)
    ' (WFC gives a TextBox an edge whatever its BorderStyle is.)
    Call SetWindowLong(box.hWnd, -20, GetWindowLong(box.hWnd, -20) And Not &H200&)
    Call SetWindowPos(box.hWnd, 0, 0, 0, 0, 0, &H37)
    HideEditors
End Sub

Private Function OnePixel() As Long
    OnePixel = CLng(15 / Screen.TwipsPerPixelX)
    If OnePixel < 1 Then OnePixel = 1
End Function

Private Function PlainFont() As Long
    PlainFont = SendMessage(surface.hWnd, &H31, 0, 0)
    If PlainFont = 0 Then PlainFont = GetStockObject(17)
End Function

Private Function HeavyFont() As Long
    Dim request(0 To 59) As Byte
    If boldFont = 0 Then
        If GetObjectBytes(PlainFont(), 60, request(0)) > 0 Then
            request(16) = 700 And 255
            request(17) = 700 \ 256
            boldFont = CreateFontIndirect(request(0))
        End If
    End If
    HeavyFont = boldFont
    If HeavyFont = 0 Then HeavyFont = PlainFont()
End Function

' ---- Rows

' Takes the rows away. The row that is selected will be again when `Finish`
' finds one of its key.
Public Sub Clear()
    If chosen >= 0 Then wantedKey = rows(chosen).Key
    filling = True
    count = 0
    chosen = -1
End Sub

' Kinds: "text"; "list", with `choices`; "more", for a value that only a dialog
' changes; "textmore", for one that can also be typed; "readonly".
Public Sub AddRow(ByVal key As String, ByVal title As String, ByVal value As String, _
                  ByVal kind As String, Optional ByVal bold As Boolean = False, _
                  Optional ByVal choices As String = "", _
                  Optional ByVal swatch As Long = -1)
    If count = 0 Then
        ReDim rows(0 To 63)
    ElseIf count > UBound(rows) Then
        ReDim Preserve rows(0 To count * 2)
    End If
    rows(count).Key = key
    rows(count).Title = title
    rows(count).Value = value
    rows(count).Kind = kind
    rows(count).Bold = bold
    rows(count).Choices = choices
    rows(count).Swatch = swatch
    count = count + 1
End Sub

Public Sub Finish()
    Dim i As Long, index As Long
    filling = False
    index = -1
    For i = 0 To count - 1
        If rows(i).Key = wantedKey Then index = i
    Next i
    If index < 0 And count > 0 Then index = 0
    chosen = index
    SyncBar
    Reveal
    Draw
End Sub

Public Property Get RowCount() As Long
    RowCount = count
End Property

Public Property Get SelectedKey() As String
    If chosen >= 0 Then SelectedKey = rows(chosen).Key
End Property

Private Function IndexOf(ByVal key As String) As Long
    Dim i As Long
    IndexOf = -1
    For i = 0 To count - 1
        If StrComp(rows(i).Key, key, vbTextCompare) = 0 Then IndexOf = i
    Next i
End Function

Public Property Get ValueOf(ByVal key As String) As String
    If IndexOf(key) >= 0 Then ValueOf = rows(IndexOf(key)).Value
End Property

Public Property Get IsBold(ByVal key As String) As Boolean
    If IndexOf(key) >= 0 Then IsBold = rows(IndexOf(key)).Bold
End Property

Public Property Get KindOf(ByVal key As String) As String
    If IndexOf(key) >= 0 Then KindOf = rows(IndexOf(key)).Kind
End Property

' The rows as text, one to a line; `*` marks a bold one.
Public Property Get AsText() As String
    Dim i As Long, lines() As String
    If count = 0 Then Exit Property
    ReDim lines(0 To count - 1)
    For i = 0 To count - 1
        lines(i) = IIf(rows(i).Bold, "*", "") & rows(i).Title & "=" & rows(i).Value & _
            " [" & rows(i).Kind & "]"
    Next i
    AsText = Join(lines, vbLf)
End Property

Public Sub SelectKey(ByVal key As String)
    If IndexOf(key) >= 0 Then Choose IndexOf(key)
End Sub

Private Sub Choose(ByVal index As Long)
    If index < 0 Then index = 0
    If index >= count Then index = count - 1
    If index < 0 Then Exit Sub
    If index <> chosen Then
        ' What was typed in the row before counts; it may change the rows.
        Commit
        If index >= count Then Exit Sub
        chosen = index
        wantedKey = rows(chosen).Key
        Reveal
        Draw
        RaiseEvent Selected(rows(chosen).Key)
    Else
        Reveal
        Draw
    End If
End Sub

' ---- Layout

' The grid gets the area of its container, in twips.
Public Sub Place(ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long)
    Dim room As Long
    If surface Is Nothing Then Exit Sub
    If width < 600 Or height < 300 Then Exit Sub
    room = height \ (rowHeight * Screen.TwipsPerPixelY)
    bar.Visible = count > room
    If bar.Visible Then
        bar.Move x + width - bar.Width, y, bar.Width, height
        width = width - bar.Width
    End If
    surface.Move x, y, width, height
    SyncBar
    Draw
End Sub

Private Function RowsInView() As Long
    RowsInView = surface.ScaleHeight \ rowHeight
    If RowsInView < 1 Then RowsInView = 1
End Function

Private Sub SyncBar()
    Dim last As Long, was As Boolean, area As Long, full As Long
    last = count - RowsInView()
    If last < 0 Then last = 0
    was = bar.Visible
    full = surface.Width + IIf(was, bar.Width, 0)
    filling = True
    If first > last Then first = last
    bar.Max = last
    bar.LargeChange = RowsInView()
    bar.Value = first
    filling = False
    If was <> (last > 0) Then
        ' The bar comes or goes with the number of rows.
        bar.Visible = last > 0
        area = full - IIf(last > 0, bar.Width, 0)
        If last > 0 Then bar.Move surface.Left + area, surface.Top, bar.Width, surface.Height
        surface.Move surface.Left, surface.Top, area, surface.Height
    End If
End Sub

Private Sub Reveal()
    If chosen < 0 Then Exit Sub
    If chosen < first Then first = chosen
    If chosen >= first + RowsInView() Then first = chosen - RowsInView() + 1
    If bar.Value <> first Then
        filling = True
        bar.Value = first
        filling = False
    End If
End Sub

Private Sub bar_Change()
    If filling Then Exit Sub
    first = bar.Value
    Draw
End Sub

Private Sub bar_Scroll()
    bar_Change
End Sub

Private Function Middle() As Long
    Middle = CLng(surface.ScaleWidth * share)
End Function

' ---- Drawing

Private Sub Cell(ByVal dc As Long, ByVal text As String, ByVal x As Long, ByVal y As Long, _
                 ByVal right As Long, ByVal color As Long, ByVal bold As Boolean)
    Dim area As GridRect, before As Long, unit As Long
    unit = OnePixel()
    area.Left = x + 4 * unit
    area.Top = y
    area.Right = right - 2 * unit
    area.Bottom = y + rowHeight - unit
    If area.Right <= area.Left Then Exit Sub
    before = SelectObject(dc, IIf(bold, HeavyFont(), PlainFont()))
    Call SetBkMode(dc, 1)
    Call SetTextColor(dc, color)
    Call DrawText(dc, text, -1, area, &H8824&)
    Call SelectObject(dc, before)
End Sub

Public Sub Draw()
    Dim i As Long, y As Long, split As Long, width As Long, lines As Long, ink As Long
    Dim x As Long, size As Long, unit As Long, shown As String
    If surface Is Nothing Or filling Then Exit Sub
    unit = OnePixel()
    surface.Cls
    width = surface.ScaleWidth
    split = Middle()
    lines = GetSysColor(15)
    For i = first To count - 1
        y = (i - first) * rowHeight
        If y >= surface.ScaleHeight Then Exit For
        If i = chosen Then
            surface.Line (0, y)-(split - 1, y + rowHeight - unit - 1), GetSysColor(13), BF
        End If
        Cell surface.hDC, rows(i).Title, 0, y, split, _
            GetSysColor(IIf(i = chosen, 14, 8)), rows(i).Bold
        ink = GetSysColor(IIf(rows(i).Kind = "readonly", 17, 8))
        x = split + unit
        If rows(i).Swatch >= 0 Then
            size = rowHeight - 7 * unit
            surface.Line (x + 3 * unit, y + 3 * unit)- _
                (x + 3 * unit + size, y + 3 * unit + size), rows(i).Swatch, BF
            surface.Line (x + 3 * unit, y + 3 * unit)- _
                (x + 3 * unit + size, y + 3 * unit + size), GetSysColor(16), B
            x = x + size + 4 * unit
        End If
        shown = Replace(Replace(rows(i).Value, vbCr, " "), vbLf, " ")
        Cell surface.hDC, shown, x, y, width, ink, rows(i).Bold
        surface.Line (0, y + rowHeight - unit)-(width, y + rowHeight - unit), lines
    Next i
    y = (i - first) * rowHeight
    surface.Line (split, 0)-(split, y), lines
    surface.Refresh
    PlaceEditor
    Describe
End Sub

' For tests, and for programs that read the screen.
Private Sub Describe()
    Dim text As String
    If chosen >= 0 Then
        text = IIf(rows(chosen).Bold, "*", "") & rows(chosen).Title & "=" & _
            rows(chosen).Value & " [" & rows(chosen).Kind & "]"
    End If
    If surface.Tag <> text Then surface.Tag = text
End Sub

' ---- The editor of the selected row

Private Sub HideEditors()
    If box.Visible Then box.Visible = False
    If list.Visible Then list.Visible = False
    If button.Visible Then button.Visible = False
End Sub

Private Sub PlaceEditor()
    Dim y As Long, x As Long, right As Long, kind As String, i As Long, unit As Long
    Dim items() As String, focus As Boolean, size As Long
    If chosen < 0 Then HideEditors: Exit Sub
    y = (chosen - first) * rowHeight
    If chosen < first Or y >= surface.ScaleHeight Then HideEditors: Exit Sub
    unit = OnePixel()
    kind = rows(chosen).Kind
    x = Middle() + unit
    right = surface.ScaleWidth
    size = rowHeight - unit
    filling = True
    If kind = "more" Or kind = "textmore" Then
        right = right - rowHeight
        button.Move right, y, rowHeight, size
        If Not button.Visible Then button.Visible = True
    ElseIf button.Visible Then
        button.Visible = False
    End If
    If kind = "text" Or kind = "textmore" Then
        If rows(chosen).Swatch >= 0 Then x = x + rowHeight - 3 * unit
        box.Move x + 4 * unit, y + 2 * unit, right - x - 4 * unit, rowHeight - 4 * unit
        If box.Text <> rows(chosen).Value Or box.Tag <> rows(chosen).Key Then
            box.Text = rows(chosen).Value
            box.Tag = rows(chosen).Key
        End If
        If box.FontBold <> rows(chosen).Bold Then box.FontBold = rows(chosen).Bold
        If Not box.Visible Then box.Visible = True
    ElseIf box.Visible Then
        box.Visible = False
    End If
    If kind = "list" Then
        list.Move x, y, right - x
        If list.Tag <> rows(chosen).Key & vbLf & rows(chosen).Choices Then
            list.Clear
            items = Split(rows(chosen).Choices, vbLf)
            For i = 0 To UBound(items)
                list.AddItem items(i)
            Next i
            list.Tag = rows(chosen).Key & vbLf & rows(chosen).Choices
        End If
        If list.Text <> rows(chosen).Value Then
            list.ListIndex = -1
            For i = 0 To list.ListCount - 1
                If list.List(i) = rows(chosen).Value Then list.ListIndex = i: Exit For
            Next i
        End If
        If Not list.Visible Then list.Visible = True
    ElseIf list.Visible Then
        list.Visible = False
    End If
    filling = False
End Sub

' Hands on what was typed. The owner answers with other rows, or leaves these.
Public Sub Commit()
    Dim key As String, text As String
    If chosen < 0 Or filling Or sending Then Exit Sub
    If Not box.Visible Or box.Tag <> rows(chosen).Key Then Exit Sub
    If box.Text = rows(chosen).Value Then Exit Sub
    key = rows(chosen).Key
    text = box.Text
    sending = True
    RaiseEvent Changed(key, text, -1)
    sending = False
    ' A value that was not taken goes back to what it was.
    If chosen >= 0 And box.Visible Then
        If box.Tag = rows(chosen).Key And box.Text <> rows(chosen).Value Then
            filling = True
            box.Text = rows(chosen).Value
            filling = False
        End If
    End If
End Sub

Private Sub list_Click()
    Dim index As Long
    If filling Or sending Or chosen < 0 Then Exit Sub
    index = list.ListIndex
    If index < 0 Then Exit Sub
    If list.List(index) = rows(chosen).Value Then Exit Sub
    sending = True
    RaiseEvent Changed(rows(chosen).Key, list.List(index), index)
    sending = False
    Draw
End Sub

Private Sub button_Click()
    If chosen < 0 Then Exit Sub
    Commit
    If chosen >= 0 Then RaiseEvent MoreClick(rows(chosen).Key)
End Sub

Private Sub box_LostFocus()
    Commit
End Sub

Private Sub box_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        Commit
    ElseIf KeyAscii = 27 Then
        KeyAscii = 0
        If chosen >= 0 Then box.Text = rows(chosen).Value
    End If
End Sub

Private Sub box_KeyDown(KeyCode As Integer, Shift As Integer)
    If Shift <> 0 Then Exit Sub
    If KeyCode = 38 Or KeyCode = 40 Then
        Choose chosen + KeyCode - 39
        KeyCode = 0
        FocusEditor
    End If
End Sub

Public Sub FocusEditor()
    On Error Resume Next
    If box.Visible Then
        box.SetFocus
        box.SelStart = 0
        box.SelLength = Len(box.Text)
    ElseIf list.Visible Then
        list.SetFocus
    ElseIf button.Visible Then
        button.SetFocus
    Else
        surface.SetFocus
    End If
End Sub

' ---- The mouse and the keys

Private Sub surface_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim index As Long
    If Button <> 1 Then Exit Sub
    If Abs(X - Middle()) <= 3 * OnePixel() Then
        dragging = True
        Exit Sub
    End If
    index = first + Int(Y / rowHeight)
    If index < 0 Or index >= count Then Commit: Exit Sub
    Choose index
    ' A click on the name leaves the keys with the list.
    If X > Middle() Then FocusEditor
End Sub

Private Sub surface_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim index As Long, pointer As Long, tip As String
    If dragging Then
        If (Button And 1) = 0 Then dragging = False: Exit Sub
        share = X / surface.ScaleWidth
        If share < 0.2 Then share = 0.2
        If share > 0.8 Then share = 0.8
        Draw
        Exit Sub
    End If
    If Abs(X - Middle()) <= 3 * OnePixel() Then pointer = 9
    If surface.MousePointer <> pointer Then surface.MousePointer = pointer
    index = first + Int(Y / rowHeight)
    If index >= 0 And index < count Then
        tip = rows(index).Title
        If Len(rows(index).Value) > 0 Then tip = tip & ": " & Left$(rows(index).Value, 200)
    End If
    If surface.ToolTipText <> tip Then surface.ToolTipText = tip
End Sub

Private Sub surface_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    dragging = False
End Sub

' As in Visual Basic, a double click takes the next choice of a list and opens
' the dialog of a row that has one.
Private Sub surface_DblClick()
    If chosen < 0 Or dragging Then Exit Sub
    Select Case rows(chosen).Kind
    Case "list"
        If list.ListCount > 0 Then list.ListIndex = (list.ListIndex + 1) Mod list.ListCount
    Case "more", "textmore": button_Click
    Case Else: FocusEditor
    End Select
End Sub

Private Sub surface_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
    Case 38: Choose chosen - 1
    Case 40: Choose chosen + 1
    Case 33: Choose chosen - RowsInView()
    Case 34: Choose chosen + RowsInView()
    Case 36: Choose 0
    Case 35: Choose count - 1
    Case 46: If chosen >= 0 Then RaiseEvent ResetRow(rows(chosen).Key)
    Case Else: Exit Sub
    End Select
    search = ""
End Sub

' Letters go to the row whose name starts with them.
Private Sub surface_KeyPress(KeyAscii As Integer)
    Dim i As Long, index As Long, pass As Long
    If KeyAscii = 13 Then FocusEditor: Exit Sub
    If KeyAscii = 27 Then search = "": Exit Sub
    If KeyAscii < 33 Or count = 0 Then Exit Sub
    If Abs(Timer - searchTime) > 2 Then search = ""
    searchTime = Timer
    If Len(search) = 0 Then searchFrom = chosen + 1
    search = search & LCase$(Chr$(KeyAscii))
    For pass = 1 To 2
        For i = 0 To count - 1
            index = (searchFrom + i) Mod count
            If LCase$(Left$(Replace(rows(index).Title, "(", ""), Len(search))) = search Then
                Choose index
                Exit Sub
            End If
        Next i
        ' No name goes on like that: the letter starts another one.
        search = LCase$(Chr$(KeyAscii))
        searchFrom = chosen + 1
    Next pass
End Sub

Public Sub Shutdown()
    Set surface = Nothing
    Set bar = Nothing
    Set box = Nothing
    Set list = Nothing
    Set button = Nothing
End Sub
