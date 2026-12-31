VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "WfcToolPalette"
Option Explicit

' Buttons with icons in rows that follow the width of the window, in groups
' with a title, as in Visual Basic's toolbox. One button stays down until
' another one is chosen. It draws itself in a PictureBox; the project supplies
' `DrawCommandIcon`, as for a WfcCommandBar.

' The user chose a button.
Public Event Chosen(ByVal Key As String)
Public Event DoubleClicked(ByVal Key As String)
Public Event ContextMenu()

Private Type PaletteRect
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type PaletteItem
    Key As String
    Tip As String           ' for a group, its title
    Icon As String
    Group As Boolean
    Closed As Boolean
    Command As Boolean      ' does something, does not stay down
    Enabled As Boolean
    X As Long               ' in pixels, from the top of everything
    Y As Long
    Shown As Boolean
End Type

Private Declare Function DrawText Lib "user32" Alias "DrawTextA" ( _
    ByVal dc As Long, ByVal text As String, ByVal length As Long, _
    area As PaletteRect, ByVal flags As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" ( _
    ByVal window As Long, ByVal message As Long, ByVal first As Long, _
    ByVal second As Long) As Long
Private Declare Function GetStockObject Lib "gdi32" (ByVal index As Long) As Long
Private Declare Function SelectObject Lib "gdi32" ( _
    ByVal dc As Long, ByVal thing As Long) As Long
Private Declare Function SetBkMode Lib "gdi32" ( _
    ByVal dc As Long, ByVal mode As Long) As Long
Private Declare Function SetTextColor Lib "gdi32" ( _
    ByVal dc As Long, ByVal color As Long) As Long
Private Declare Function GetSysColor Lib "user32" (ByVal index As Long) As Long

Private Const ButtonTwips As Long = 390
Private Const TitleTwips As Long = 270

Private WithEvents surface As PictureBox
Private WithEvents bar As VScrollBar
Private items() As PaletteItem
Private count As Long
Private down As Long            ' the button that stays down, or -1
Private hot As Long
Private pressed As Long
Private high As Long            ' of everything, in pixels
Private offset As Long
Private closedGroups As String  ' titles, each between vbLf
Private filling As Boolean

Private Sub Class_Initialize()
    down = -1
    hot = -1
    pressed = -1
    closedGroups = vbLf
End Sub

Public Sub Attach(ByVal picture As PictureBox, ByVal scroll As VScrollBar)
    Set surface = picture
    Set bar = scroll
    surface.ScaleMode = 3
End Sub

Public Sub Clear()
    count = 0
    down = -1
    hot = -1
    pressed = -1
End Sub

Private Sub AddItem(ByVal key As String, ByVal tip As String, ByVal icon As String)
    If count = 0 Then
        ReDim items(0 To 63)
    ElseIf count > UBound(items) Then
        ReDim Preserve items(0 To count * 2)
    End If
    items(count).Key = key
    items(count).Tip = tip
    items(count).Icon = icon
    items(count).Group = False
    items(count).Closed = False
    items(count).Command = False
    items(count).Enabled = True
    count = count + 1
End Sub

' The buttons after it, up to the next one, belong to the group. A click on
' its title closes and opens it.
Public Sub AddGroup(ByVal title As String)
    AddItem "", title, ""
    items(count - 1).Group = True
    items(count - 1).Closed = InStr(closedGroups, vbLf & title & vbLf) > 0
End Sub

Public Sub AddButton(ByVal key As String, ByVal tip As String, ByVal icon As String)
    AddItem key, tip, icon
End Sub

' A button that only raises `Chosen`.
Public Sub AddCommand(ByVal key As String, ByVal tip As String, ByVal icon As String)
    AddItem key, tip, icon
    items(count - 1).Command = True
End Sub

Public Sub SetEnabled(ByVal key As String, ByVal value As Boolean)
    Dim i As Long
    i = IndexOf(key)
    If i < 0 Then Exit Sub
    If items(i).Enabled = value Then Exit Sub
    items(i).Enabled = value
    Draw
End Sub

Private Function IndexOf(ByVal key As String) As Long
    Dim i As Long
    IndexOf = -1
    For i = 0 To count - 1
        If items(i).Key = key And Not items(i).Group Then IndexOf = i
    Next i
End Function

Public Property Get Selected() As String
    If down >= 0 Then Selected = items(down).Key
End Property

Public Property Let Selected(ByVal key As String)
    If IndexOf(key) = down Then Exit Property
    down = IndexOf(key)
    Draw
End Property

Public Property Get ButtonCount() As Long
    Dim i As Long
    For i = 0 To count - 1
        If Not items(i).Group And Not items(i).Command Then ButtonCount = ButtonCount + 1
    Next i
End Property

' The groups and buttons as text, one to a line.
Public Property Get AsText() As String
    Dim i As Long
    For i = 0 To count - 1
        If i > 0 Then AsText = AsText & vbLf
        If items(i).Group Then
            AsText = AsText & "[" & items(i).Tip & "]"
        Else
            AsText = AsText & items(i).Key
        End If
    Next i
End Property

' ---- Layout

Private Function Pixels(ByVal twips As Long) As Long
    Pixels = CLng(twips / Screen.TwipsPerPixelX)
End Function

' The palette gets an area of its container, in twips.
Public Sub Place(ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long)
    If surface Is Nothing Then Exit Sub
    If width < 450 Or height < 300 Then Exit Sub
    Flow Pixels(width)
    bar.Visible = high > Pixels(height)
    If bar.Visible Then
        bar.Move x + width - bar.Width, y, bar.Width, height
        width = width - bar.Width
        Flow Pixels(width)
    End If
    surface.Move x, y, width, height
    filling = True
    If bar.Visible Then
        If offset > high - Pixels(height) Then offset = high - Pixels(height)
        bar.Max = high - Pixels(height)
        bar.SmallChange = Pixels(ButtonTwips)
        bar.LargeChange = Pixels(height)
    Else
        offset = 0
        bar.Max = 0
    End If
    bar.Value = offset
    filling = False
    Draw
End Sub

Private Sub Flow(ByVal width As Long)
    Dim i As Long, x As Long, y As Long, size As Long, closed As Boolean
    size = Pixels(ButtonTwips)
    For i = 0 To count - 1
        items(i).Shown = items(i).Group Or items(i).Command Or Not closed
        If items(i).Group Then
            If x > 0 Then y = y + size
            closed = items(i).Closed
            items(i).X = 0
            items(i).Y = y
            y = y + Pixels(TitleTwips)
            x = 0
        ElseIf items(i).Shown Then
            If x > 0 And x + size > width Then x = 0: y = y + size
            items(i).X = x
            items(i).Y = y
            x = x + size
        End If
    Next i
    high = y + IIf(x > 0, size, 0)
End Sub

Private Sub Again()
    Dim width As Long
    width = surface.Width
    If bar.Visible Then width = width + bar.Width
    Place surface.Left, surface.Top, width, surface.Height
End Sub

Private Sub bar_Change()
    If filling Then Exit Sub
    offset = bar.Value
    Draw
End Sub

Private Sub bar_Scroll()
    bar_Change
End Sub

' ---- Drawing

Private Function Mix(ByVal a As Long, ByVal b As Long, ByVal part As Double) As Long
    Mix = RGB(Between(a And 255, b And 255, part), _
        Between((a \ 256) And 255, (b \ 256) And 255, part), _
        Between((a \ 65536) And 255, (b \ 65536) And 255, part))
End Function

Private Function Between(ByVal a As Long, ByVal b As Long, ByVal part As Double) As Long
    Between = a + (b - a) * part
End Function

Public Sub Draw()
    Dim i As Long, x As Long, y As Long, size As Long, side As Long, unit As Long
    Dim mark As Long, area As PaletteRect, font As Long, before As Long, k As Long
    If surface Is Nothing Then Exit Sub
    surface.Cls
    unit = Pixels(15)
    If unit < 1 Then unit = 1
    size = Pixels(ButtonTwips)
    side = Pixels(240)
    mark = GetSysColor(13)
    font = SendMessage(surface.hWnd, &H31, 0, 0)
    If font = 0 Then font = GetStockObject(17)
    For i = 0 To count - 1
        x = items(i).X
        y = items(i).Y - offset
        If items(i).Shown And y + size > 0 And y < surface.ScaleHeight Then
            If items(i).Group Then
                surface.Line (0, y)-(surface.ScaleWidth, y + Pixels(TitleTwips) - 2 * unit), _
                    Mix(GetSysColor(15), GetSysColor(16), 0.25), BF
                ' A small triangle: right when closed, down when open.
                For k = 0 To 3 * unit
                    If items(i).Closed Then
                        surface.Line (4 * unit + k, y + 5 * unit + k)- _
                            (4 * unit + k, y + 12 * unit - k), GetSysColor(8)
                    Else
                        surface.Line (3 * unit + k, y + 7 * unit + k)- _
                            (10 * unit - k, y + 7 * unit + k), GetSysColor(8)
                    End If
                Next k
                area.Left = 13 * unit
                area.Top = y
                area.Right = surface.ScaleWidth
                area.Bottom = y + Pixels(TitleTwips) - unit
                before = SelectObject(surface.hDC, font)
                Call SetBkMode(surface.hDC, 1)
                Call SetTextColor(surface.hDC, GetSysColor(8))
                Call DrawText(surface.hDC, items(i).Tip, -1, area, &H8824&)
                Call SelectObject(surface.hDC, before)
            Else
                If i = down Or (items(i).Enabled And (i = hot Or i = pressed)) Then
                    surface.Line (x + unit, y + unit)-(x + size - 2 * unit, y + size - 2 * unit), _
                        Mix(vbWhite, mark, IIf(i = down Or i = pressed, 0.4, 0.2)), BF
                    surface.Line (x + unit, y + unit)-(x + size - 2 * unit, y + size - 2 * unit), _
                        mark, B
                End If
                DrawCommandIcon surface, items(i).Icon, x + (size - side) \ 2, _
                    y + (size - side) \ 2, side, items(i).Enabled
            End If
        End If
    Next i
    surface.Refresh
    If surface.Tag <> Selected Then surface.Tag = Selected
End Sub

' ---- The mouse and the keys

Private Function HitTest(ByVal x As Long, ByVal y As Long) As Long
    Dim i As Long, size As Long
    HitTest = -1
    If x < 0 Or y < 0 Or x >= surface.ScaleWidth Or y >= surface.ScaleHeight Then Exit Function
    size = Pixels(ButtonTwips)
    y = y + offset
    For i = 0 To count - 1
        If items(i).Shown Then
            If items(i).Group Then
                If y >= items(i).Y And y < items(i).Y + Pixels(TitleTwips) Then HitTest = i
            ElseIf x >= items(i).X And x < items(i).X + size And _
                   y >= items(i).Y And y < items(i).Y + size Then
                HitTest = i
            End If
        End If
    Next i
End Function

Private Sub surface_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim at As Long
    If Button <> 1 Then Exit Sub
    at = HitTest(CLng(X), CLng(Y))
    If at < 0 Then Exit Sub
    If items(at).Group Then
        items(at).Closed = Not items(at).Closed
        closedGroups = Replace(closedGroups, vbLf & items(at).Tip & vbLf, vbLf)
        If items(at).Closed Then closedGroups = closedGroups & items(at).Tip & vbLf
        Again
    ElseIf items(at).Command Then
        pressed = at
        Draw
    ElseIf items(at).Enabled Then
        Take at
    End If
End Sub

Private Sub Take(ByVal index As Long)
    down = index
    Draw
    RaiseEvent Chosen(items(index).Key)
End Sub

Private Sub surface_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim at As Long, tip As String
    at = HitTest(CLng(X), CLng(Y))
    If at = hot Then Exit Sub
    hot = at
    If hot >= 0 Then tip = items(hot).Tip
    If surface.ToolTipText <> tip Then surface.ToolTipText = tip
    Draw
End Sub

' The light under the pointer goes out when the owner knows the pointer is
' elsewhere.
Public Sub Leave()
    If hot < 0 Then Exit Sub
    hot = -1
    Draw
End Sub

Private Sub surface_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim was As Long
    If Button = 2 Then RaiseEvent ContextMenu: Exit Sub
    was = pressed
    pressed = -1
    If was < 0 Then Exit Sub
    Draw
    If HitTest(CLng(X), CLng(Y)) = was And items(was).Enabled Then
        RaiseEvent Chosen(items(was).Key)
    End If
End Sub

Private Sub surface_DblClick()
    If hot >= 0 Then
        If items(hot).Group Or items(hot).Command Then Exit Sub
    End If
    If down >= 0 Then RaiseEvent DoubleClicked(items(down).Key)
End Sub

Private Sub surface_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim i As Long, move As Long
    Select Case KeyCode
    Case 37, 38: move = -1
    Case 39, 40: move = 1
    Case Else: Exit Sub
    End Select
    i = down + move
    Do While i >= 0 And i < count
        If items(i).Shown And items(i).Enabled And Not items(i).Group And _
           Not items(i).Command Then
            Take i
            Exit Sub
        End If
        i = i + move
    Loop
End Sub

Private Sub surface_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And down >= 0 Then RaiseEvent DoubleClicked(items(down).Key)
End Sub

Public Sub Shutdown()
    Set surface = Nothing
    Set bar = Nothing
End Sub
