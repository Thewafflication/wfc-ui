VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "WfcCodeView"
Option Explicit

' Visual Basic source in colors, for a multiline TextBox. The TextBox stays the
' one that is typed in: it keeps the caret, the selection, undo, the clipboard
' and what a screen reader says. A window over its text, which lets the mouse
' through, draws the same text again in colors. Call `Refresh` when the text
' changes and from a timer: it draws only when there is something new to show.

Private Type ViewPoint
    X As Long
    Y As Long
End Type

Private Type ViewArea
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type FontMeasures
    Height As Long
    Ascent As Long
    Descent As Long
    InternalLeading As Long
    ExternalLeading As Long
    AverageWidth As Long
    MaximumWidth As Long
    Weight As Long
    Overhang As Long
    AspectX As Long
    AspectY As Long
    FirstChar As Byte
    LastChar As Byte
    DefaultChar As Byte
    BreakChar As Byte
    Italic As Byte
    Underlined As Byte
    StruckOut As Byte
    PitchAndFamily As Byte
    CharSet As Byte
    Reserved1 As Long
    Reserved2 As Long
End Type

' Something to mark in the text: columns `First` to `Last` of a line get a wavy
' line below them.
Private Type ViewMark
    Line As Long
    First As Long
    Last As Long
    Color As Long
End Type

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" ( _
    ByVal window As Long, ByVal message As Long, _
    ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function SendForSelection Lib "user32" Alias "SendMessageA" ( _
    ByVal window As Long, ByVal message As Long, first As Long, last As Long) As Long
Private Declare Function SendForText Lib "user32" Alias "SendMessageA" ( _
    ByVal window As Long, ByVal message As Long, _
    ByVal wParam As Long, ByVal text As String) As Long
Private Declare Function CreateWindow Lib "user32" Alias "CreateWindowExA" ( _
    ByVal exStyle As Long, ByVal className As String, ByVal caption As String, _
    ByVal style As Long, ByVal x As Long, ByVal y As Long, ByVal width As Long, _
    ByVal height As Long, ByVal parent As Long, ByVal menu As Long, _
    ByVal instance As Long, ByVal createData As Long) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal window As Long) As Long
Private Declare Function IsWindow Lib "user32" (ByVal window As Long) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal window As Long) As Long
Private Declare Function ShowWindow Lib "user32" ( _
    ByVal window As Long, ByVal how As Long) As Long
Private Declare Function SetWindowPos Lib "user32" ( _
    ByVal window As Long, ByVal after As Long, ByVal x As Long, ByVal y As Long, _
    ByVal width As Long, ByVal height As Long, ByVal flags As Long) As Long
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" ( _
    ByVal window As Long, ByVal index As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" ( _
    ByVal window As Long, ByVal index As Long, ByVal value As Long) As Long
Private Declare Function GetParent Lib "user32" (ByVal window As Long) As Long
Private Declare Function GetFocus Lib "user32" () As Long
Private Declare Function GetCaretPos Lib "user32" (at As ViewPoint) As Long
Private Declare Function GetCaretBlinkTime Lib "user32" () As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function GetClientRect Lib "user32" ( _
    ByVal window As Long, area As ViewArea) As Long
Private Declare Function ClientToScreen Lib "user32" ( _
    ByVal window As Long, at As ViewPoint) As Long
Private Declare Function GetSysColor Lib "user32" (ByVal index As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal window As Long) As Long
Private Declare Function ReleaseDC Lib "user32" ( _
    ByVal window As Long, ByVal dc As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal dc As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal dc As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" ( _
    ByVal dc As Long, ByVal width As Long, ByVal height As Long) As Long
Private Declare Function SelectObject Lib "gdi32" ( _
    ByVal dc As Long, ByVal item As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal item As Long) As Long
Private Declare Function SetTextColor Lib "gdi32" ( _
    ByVal dc As Long, ByVal color As Long) As Long
Private Declare Function SetBkColor Lib "gdi32" ( _
    ByVal dc As Long, ByVal color As Long) As Long
Private Declare Function SetPixel Lib "gdi32" Alias "SetPixelV" ( _
    ByVal dc As Long, ByVal x As Long, ByVal y As Long, ByVal color As Long) As Long
Private Declare Function GetTextMetrics Lib "gdi32" Alias "GetTextMetricsA" ( _
    ByVal dc As Long, measures As FontMeasures) As Long
Private Declare Function GetTextExtentPoint32 Lib "gdi32" _
    Alias "GetTextExtentPoint32A" ( _
    ByVal dc As Long, ByVal text As String, ByVal length As Long, _
    size As ViewPoint) As Long
Private Declare Function ExtTextOut Lib "gdi32" Alias "ExtTextOutA" ( _
    ByVal dc As Long, ByVal x As Long, ByVal y As Long, ByVal options As Long, _
    area As ViewArea, ByVal text As String, ByVal count As Long, _
    ByVal steps As Long) As Long
Private Declare Function BitBlt Lib "gdi32" ( _
    ByVal dc As Long, ByVal x As Long, ByVal y As Long, ByVal width As Long, _
    ByVal height As Long, ByVal source As Long, ByVal sourceX As Long, _
    ByVal sourceY As Long, ByVal how As Long) As Long

' The kinds of text a line has.
Private Const PlainText As Long = 0
Private Const KeywordText As Long = 1
Private Const CommentText As Long = 2
Private Const StringText As Long = 3
Private Const NumberText As Long = 4

Private Const Words1 As String = _
    " addressof alias and any append as attribute base begin beginproperty binary " & _
    "boolean byref byte byval call case class close compare const currency date " & _
    "debug decimal declare defbool defbyte defcur defdate defdbl defint deflng " & _
    "defobj defsng defstr defvar dim do double each else elseif empty end " & _
    "endproperty enum eqv erase error event exit explicit "
Private Const Words2 As String = _
    " false for friend function get global gosub goto if imp implements in input " & _
    "integer is let lib like line lock long loop lset me mod module name new next " & _
    "not nothing null object on open option optional or output "
Private Const Words3 As String = _
    " paramarray preserve print private property public put raiseevent random read " & _
    "redim resume return rset seek select set single static step stop string sub " & _
    "text then to true type typeof unlock until variant version wend while width " & _
    "with withevents write xor "

Private box As TextBox
Private shut As Boolean             ' the colors are off
Private overlay As Long
Private picture As Long
Private pictureW As Long
Private pictureH As Long
Private font As Long
Private lineHeight As Long
Private cell As Long                ' of a font with one width, else 0
Private known As String
Private edits As Long
Private marks() As ViewMark
Private markCount As Long
Private standing As Long
Private caretKnown As Long
Private caretSince As Long
Private drawings As Long

' The colors of a line's text: `runFrom(i)` is where one starts.
Private runFrom() As Long
Private runKind() As Long
Private runs As Long
Private inComment As Boolean        ' the next line goes on with a comment

Public Sub Attach(ByVal source As TextBox)
    Shutdown
    Set box = source
    Refresh True
End Sub

' Call this before the TextBox goes away.
Public Sub Shutdown()
    If overlay <> 0 Then
        If IsWindow(overlay) <> 0 Then DestroyWindow overlay
    End If
    If picture <> 0 Then DeleteObject picture
    overlay = 0
    picture = 0
    known = ""
    Set box = Nothing
End Sub

Private Sub Class_Terminate()
    Shutdown
End Sub

Public Property Get Colored() As Boolean
    Colored = Not shut
End Property

' Without colors the TextBox shows itself, as it always was.
Public Property Let Colored(ByVal value As Boolean)
    If shut <> value Then Exit Property
    shut = Not value
    known = ""
    If shut And overlay <> 0 Then ShowWindow overlay, 0
    Refresh True
End Property

' The line where a program stands; 0 for none. It has a yellow background.
Public Property Get StandingLine() As Long
    StandingLine = standing
End Property

Public Property Let StandingLine(ByVal line As Long)
    standing = line
End Property

' How often it has drawn: the tests ask.
Public Property Get DrawCount() As Long
    DrawCount = drawings
End Property

Public Sub ClearMarks()
    If markCount > 0 Then edits = edits + 1
    markCount = 0
End Sub

' A wavy line below `length` characters from `column` (from 1) of a line.
Public Sub AddMark(ByVal line As Long, ByVal column As Long, ByVal length As Long, _
                   ByVal color As Long)
    If length < 1 Then length = 1
    If markCount = 0 Then ReDim marks(0 To 15)
    If markCount > UBound(marks) Then ReDim Preserve marks(0 To 2 * markCount - 1)
    marks(markCount).Line = line
    marks(markCount).First = column
    marks(markCount).Last = column + length - 1
    marks(markCount).Color = color
    markCount = markCount + 1
    edits = edits + 1
End Sub

' Tells the view that the text is another one, and draws it.
Public Sub TextChanged()
    edits = edits + 1
    Refresh False
End Sub

Public Sub Refresh(ByVal always As Boolean)
    Dim window As Long, area As ViewArea, at As ViewPoint, origin As ViewPoint
    Dim first As Long, count As Long, x As Long, y As Long, state As String
    Dim selFrom As Long, selTo As Long, focused As Boolean, caret As ViewPoint
    Dim blink As Long, shown As Boolean
    If shut Or box Is Nothing Then Exit Sub
    window = box.hwnd
    If window = 0 Then Exit Sub
    If IsWindowVisible(window) = 0 Then
        If overlay <> 0 Then ShowWindow overlay, 0
        known = ""
        Exit Sub
    End If
    GetClientRect window, area
    If area.Right < 1 Or area.Bottom < 1 Then Exit Sub
    If overlay = 0 Then
        If Not MakeOverlay(window) Then Exit Sub
    End If
    If font <> SendMessage(window, &H31, 0, 0) Then MeasureFont window
    If lineHeight < 1 Then Exit Sub
    first = SendMessage(window, &HCE, 0, 0)
    count = SendMessage(window, &HBA, 0, 0)
    FindText window, first, count, x, y
    SendForSelection window, &HB0, selFrom, selTo
    focused = GetFocus() = window
    If Not focused Then
        selTo = selFrom
    ElseIf selFrom = selTo Then
        ' A caret shows from the moment it moves.
        GetCaretPos caret
        If caret.X * 65536 + caret.Y <> caretKnown Then
            caretKnown = caret.X * 65536 + caret.Y
            caretSince = GetTickCount()
        End If
        blink = GetCaretBlinkTime()
        shown = True
        If blink > 0 Then shown = ((GetTickCount() - caretSince) \ blink) Mod 2 = 0
    End If
    ClientToScreen window, at
    ClientToScreen GetParent(window), origin
    state = first & "|" & count & "|" & x & "|" & y & "|" & selFrom & "|" & selTo & _
            "|" & area.Right & "|" & area.Bottom & "|" & at.X - origin.X & "|" & _
            at.Y - origin.Y & "|" & edits & "|" & standing & "|" & shown & "|" & _
            caret.X & "|" & caret.Y & "|" & GetSysColor(5)
    If state = known And Not always Then Exit Sub
    known = state
    If area.Right <> pictureW Or area.Bottom <> pictureH Or picture = 0 Then
        MakePicture window, area.Right, area.Bottom
    End If
    ' (Above the TextBox, without the focus.)
    SetWindowPos overlay, 0, at.X - origin.X, at.Y - origin.Y, area.Right, _
                 area.Bottom, &H50
    Paint window, area, first, count, x, y, selFrom, selTo, shown, caret
End Sub

' A STATIC lets the mouse through to the window behind it: that is the
' TextBox, so clicks, drags, the wheel and the menu work as they did.
Private Function MakeOverlay(ByVal window As Long) As Boolean
    overlay = CreateWindow(0, "STATIC", "", &H4400020E, 0, 0, 1, 1, _
                           GetParent(window), 0, 0, 0)
    ' The TextBox does not draw where another window covers it.
    If overlay <> 0 Then
        SetWindowLong window, -16, GetWindowLong(window, -16) Or &H4000000
    End If
    MakeOverlay = overlay <> 0
End Function

Private Sub MakePicture(ByVal window As Long, ByVal width As Long, ByVal height As Long)
    Dim screenDc As Long, old As Long
    old = picture
    screenDc = GetDC(window)
    picture = CreateCompatibleBitmap(screenDc, width, height)
    ReleaseDC window, screenDc
    pictureW = width
    pictureH = height
    ' The STATIC draws it when a part of the window comes into view again.
    SendMessage overlay, &H172, 0, picture
    If old <> 0 Then DeleteObject old
End Sub

Private Sub MeasureFont(ByVal window As Long)
    Dim dc As Long, before As Long, measures As FontMeasures
    font = SendMessage(window, &H31, 0, 0)
    dc = GetDC(window)
    before = SelectObject(dc, font)
    GetTextMetrics dc, measures
    SelectObject dc, before
    ReleaseDC window, dc
    lineHeight = measures.Height
    ' (The bit says that the widths differ.)
    cell = 0
    If (measures.PitchAndFamily And 1) = 0 Then cell = measures.AverageWidth
End Sub

' Where the first line in view starts, scrolled as it is.
Private Sub FindText(ByVal window As Long, ByVal first As Long, ByVal count As Long, _
                     x As Long, y As Long)
    Dim place As Long, row As Long
    Dim best As Long
    best = -1
    ' An empty last line has no character to ask for.
    For row = first To count - 1
        place = SendMessage(window, &HD6, SendMessage(window, &HBB, row, 0), 0)
        If place <> -1 Then
            best = row
            Exit For
        End If
    Next row
    If best < 0 Then
        x = (SendMessage(window, &HD4, 0, 0) And &HFFFF&) + 1
        y = 1
        Exit Sub
    End If
    x = place And &HFFFF&
    If x > 32767 Then x = x - 65536
    y = (place And &HFFFF0000) \ 65536 - (best - first) * lineHeight
End Sub

' A line of the TextBox (from 0), without its end.
Private Function LineText(ByVal window As Long, ByVal row As Long) As String
    Dim length As Long, text As String
    length = SendMessage(window, &HC1, SendMessage(window, &HBB, row, 0), 0)
    If length < 1 Then Exit Function
    ' The first two bytes say how much fits.
    text = Space$(IIf(length < 4, 4, length) + 2)
    Mid$(text, 1, 1) = Chr$((length + 2) And 255)
    Mid$(text, 2, 1) = Chr$(((length + 2) \ 256) And 255)
    length = SendForText(window, &HC4, row, text)
    LineText = Left$(text, length)
End Function

Private Function GoesOn(ByVal text As String) As Boolean
    text = RTrim$(text)
    GoesOn = Right$(text, 2) = " _" Or text = "_"
End Function

Private Sub Paint(ByVal window As Long, area As ViewArea, ByVal first As Long, _
    ByVal count As Long, ByVal x As Long, ByVal y As Long, _
    ByVal selFrom As Long, ByVal selTo As Long, ByVal showCaret As Boolean, _
    caret As ViewPoint)
    Dim screenDc As Long, dc As Long, oldPicture As Long, oldFont As Long
    Dim row As Long, from As Long, text As String, start As Long, paper As Long
    Dim strip As ViewArea
    drawings = drawings + 1
    screenDc = GetDC(overlay)
    dc = CreateCompatibleDC(screenDc)
    oldPicture = SelectObject(dc, picture)
    oldFont = SelectObject(dc, font)
    paper = GetSysColor(5)
    FillStrip dc, area, paper
    ' A comment that goes on over lines colors those after it too.
    from = first
    Do While from > 0
        If Not GoesOn(LineText(window, from - 1)) Then Exit Do
        from = from - 1
    Loop
    inComment = False
    For row = from To count - 1
        If y >= area.Bottom Then Exit For
        text = LineText(window, row)
        ReadRuns text
        If row >= first Then
            start = SendMessage(window, &HBB, row, 0)
            strip.Left = 0
            strip.Right = area.Right
            strip.Top = y
            strip.Bottom = y + lineHeight
            If row + 1 = standing Then FillStrip dc, strip, StandingColor()
            PaintLine dc, text, x, y, area.Right, selFrom - start, selTo - start, _
                      IIf(row + 1 = standing, StandingColor(), paper)
            PaintMarks dc, text, row + 1, x, y
            y = y + lineHeight
        End If
    Next row
    If showCaret Then
        strip.Left = caret.X
        strip.Right = caret.X + 1
        strip.Top = caret.Y
        strip.Bottom = caret.Y + lineHeight
        FillStrip dc, strip, GetSysColor(8)
    End If
    BitBlt screenDc, 0, 0, area.Right, area.Bottom, dc, 0, 0, &HCC0020
    SelectObject dc, oldFont
    SelectObject dc, oldPicture
    DeleteDC dc
    ReleaseDC overlay, screenDc
End Sub

Private Sub FillStrip(ByVal dc As Long, area As ViewArea, ByVal color As Long)
    SetBkColor dc, color
    ExtTextOut dc, 0, 0, 2, area, "", 0, 0
End Sub

Private Function DarkPaper() As Boolean
    Dim color As Long
    color = GetSysColor(5)
    DarkPaper = (color And 255) + ((color \ 256) And 255) + _
                ((color \ 65536) And 255) < 384
End Function

Private Function StandingColor() As Long
    StandingColor = IIf(DarkPaper(), &H305058, &H80F0FF)
End Function

Private Function InkOf(ByVal kind As Long) As Long
    If DarkPaper() Then
        InkOf = Choose(kind + 1, GetSysColor(8), &HD69C56, &H55996A, &H7891CE, &HA8CEB5)
    Else
        InkOf = Choose(kind + 1, GetSysColor(8), &HC00000, &H8000&, &H1515A3, &H586809)
    End If
End Function

' How far into the line the first `length` characters reach.
Private Function Reach(ByVal dc As Long, ByVal text As String, ByVal length As Long) As Long
    Dim i As Long, column As Long, size As ViewPoint
    If cell = 0 Then
        If length > 0 Then GetTextExtentPoint32 dc, text, length, size
        Reach = size.X
        Exit Function
    End If
    If InStr(text, vbTab) = 0 Then
        Reach = length * cell
        Exit Function
    End If
    For i = 1 To length
        If Mid$(text, i, 1) = vbTab Then
            column = (column \ 8 + 1) * 8
        Else
            column = column + 1
        End If
    Next i
    Reach = column * cell
End Function

Private Sub PaintLine(ByVal dc As Long, ByVal text As String, ByVal x As Long, _
    ByVal y As Long, ByVal right As Long, ByVal selFrom As Long, _
    ByVal selTo As Long, ByVal paper As Long)
    Dim i As Long, first As Long, last As Long, cut As Long, chosen As Boolean
    Dim part As String, strip As ViewArea
    strip.Top = y
    strip.Bottom = y + lineHeight
    For i = 0 To runs - 1
        first = runFrom(i)
        Do While first < runFrom(i + 1)
            last = runFrom(i + 1)
            ' The ends of the selection cut a run.
            chosen = selTo > selFrom And first >= selFrom And first < selTo
            cut = IIf(chosen, selTo, selFrom)
            If selTo > selFrom And cut > first And cut < last Then last = cut
            strip.Left = x + Reach(dc, text, first)
            strip.Right = x + Reach(dc, text, last)
            If strip.Right > 0 And strip.Left < right Then
                If chosen Then
                    SetTextColor dc, GetSysColor(14)
                    SetBkColor dc, GetSysColor(13)
                Else
                    SetTextColor dc, InkOf(runKind(i))
                    SetBkColor dc, paper
                End If
                part = Mid$(text, first + 1, last - first)
                If InStr(part, vbTab) > 0 Then
                    PaintTabbed dc, text, first, last, x, y, strip
                Else
                    ExtTextOut dc, strip.Left, y, 2, strip, part, Len(part), 0
                End If
            End If
            first = last
        Loop
    Next i
    ' A selection that takes the end of the line shows a little beyond it.
    If selTo > selFrom And Len(text) >= selFrom And Len(text) < selTo Then
        strip.Left = x + Reach(dc, text, Len(text))
        strip.Right = strip.Left + lineHeight \ 2
        FillStrip dc, strip, GetSysColor(13)
    End If
End Sub

' Text between tabs, each part at its own place.
Private Sub PaintTabbed(ByVal dc As Long, ByVal text As String, ByVal first As Long, _
    ByVal last As Long, ByVal x As Long, ByVal y As Long, strip As ViewArea)
    Dim i As Long, start As Long, part As String
    ExtTextOut dc, 0, 0, 2, strip, "", 0, 0
    start = first
    For i = first To last
        If i = last Or Mid$(text, i + 1, 1) = vbTab Then
            part = Mid$(text, start + 1, i - start)
            If Len(part) > 0 Then
                ExtTextOut dc, x + Reach(dc, text, start), y, 0, strip, part, Len(part), 0
            End If
            start = i + 1
        End If
    Next i
End Sub

Private Sub PaintMarks(ByVal dc As Long, ByVal text As String, ByVal line As Long, _
                       ByVal x As Long, ByVal y As Long)
    Dim i As Long, at As Long, last As Long, first As Long
    For i = 0 To markCount - 1
        If marks(i).Line = line Then
            first = marks(i).First - 1
            last = marks(i).Last
            If first > Len(text) Then first = Len(text)
            If last > Len(text) Then last = Len(text)
            at = x + Reach(dc, text, first)
            last = x + Reach(dc, text, last)
            If last < at + 6 Then last = at + 6
            If at < -8 Then at = -8
            If last > pictureW Then last = pictureW
            Do While at < last
                SetPixel dc, at, y + lineHeight - 1 - Abs((at And 3) - 2), marks(i).Color
                at = at + 1
            Loop
        End If
    Next i
End Sub

' ---- Which parts of a line are what.

Private Sub AddRun(ByVal from As Long, ByVal kind As Long)
    If runs > 0 Then
        If runKind(runs - 1) = kind Then Exit Sub
    End If
    If runs + 1 > UBound(runFrom) Then
        ReDim Preserve runFrom(0 To 2 * runs + 2)
        ReDim Preserve runKind(0 To 2 * runs + 2)
    End If
    runFrom(runs) = from
    runKind(runs) = kind
    runs = runs + 1
End Sub

Private Function IsWordChar(ByVal letter As String) As Boolean
    Dim code As Long
    If Len(letter) = 0 Then Exit Function
    code = Asc(letter)
    Select Case code
    Case 48 To 57, 65 To 90, 95, 97 To 122: IsWordChar = True
    Case Else: IsWordChar = code > 127
    End Select
End Function

Private Function IsKeyword(ByVal word As String) As Boolean
    word = LCase$(word)
    Select Case Left$(word, 1)
    Case "a" To "e": IsKeyword = InStr(Words1, " " & word & " ") > 0
    Case "f" To "o": IsKeyword = InStr(Words2, " " & word & " ") > 0
    Case "p" To "z": IsKeyword = InStr(Words3, " " & word & " ") > 0
    End Select
End Function

' The line in words, for the tests: each run as its kind and its text.
Public Function Describe(ByVal text As String) As String
    Dim i As Long
    inComment = False
    ReadRuns text
    For i = 0 To runs - 1
        Describe = Describe & Mid$("-KCSN", runKind(i) + 1, 1) & "[" & _
            Mid$(text, runFrom(i) + 1, runFrom(i + 1) - runFrom(i)) & "]"
    Next i
End Function

Private Sub ReadRuns(ByVal text As String)
    Dim at As Long, last As Long, letter As String, word As String
    Dim opening As Boolean, whole As Boolean
    ReDim runFrom(0 To 15)
    ReDim runKind(0 To 15)
    runs = 0
    whole = GoesOn(text)
    If inComment Then
        AddRun 0, CommentText
        inComment = whole
        runFrom(runs) = Len(text)
        Exit Sub
    End If
    opening = True                  ' a statement may start here
    at = 1
    Do While at <= Len(text)
        letter = Mid$(text, at, 1)
        If letter = "'" Then
            AddRun at - 1, CommentText
            inComment = whole
            Exit Do
        ElseIf letter = """" Then
            AddRun at - 1, StringText
            last = InStr(at + 1, text, """")
            If last = 0 Then last = Len(text)
            at = last + 1
            opening = False
        ElseIf letter Like "[A-Za-z]" Then
            last = at
            Do While IsWordChar(Mid$(text, last + 1, 1))
                last = last + 1
            Loop
            word = Mid$(text, at, last - at + 1)
            If opening And LCase$(word) = "rem" Then
                AddRun at - 1, CommentText
                inComment = whole
                Exit Do
            End If
            ' What follows a dot or a bang is a member's name.
            If IsKeyword(word) And Not AfterDot(text, at) Then
                AddRun at - 1, KeywordText
            Else
                AddRun at - 1, PlainText
            End If
            opening = LCase$(word) = "then" Or LCase$(word) = "else"
            at = last + 1
        ElseIf letter Like "#" Or (letter = "&" And Mid$(text, at + 1, 1) Like "[HhOo]") Then
            AddRun at - 1, NumberText
            last = at
            If letter = "&" Then last = at + 1
            Do While IsWordChar(Mid$(text, last + 1, 1)) Or _
                     (Mid$(text, last + 1, 1) = "." And letter <> "&")
                last = last + 1
            Loop
            If InStr("&%!@", Mid$(text & " ", last + 1, 1)) > 0 Then last = last + 1
            at = last + 1
            opening = False
        ElseIf letter = "#" Then
            last = 0
            If Mid$(text, at + 1, 1) Like "#" Then last = InStr(at + 1, text, "#")
            If last > 0 Then
                If Not Mid$(text, at, last - at + 1) Like "*[/:-]*" Then last = 0
            End If
            If last > 0 Then
                AddRun at - 1, NumberText       ' a date
                at = last + 1
            ElseIf Len(Trim$(Left$(text, at - 1))) = 0 Then
                AddRun at - 1, KeywordText      ' #If
                at = at + 1
            Else
                AddRun at - 1, PlainText
                at = at + 1
            End If
        ElseIf letter = "[" And InStr(at, text, "]") > 0 Then
            AddRun at - 1, PlainText
            at = InStr(at, text, "]") + 1
            opening = False
        Else
            AddRun at - 1, PlainText
            If letter = ":" Then
                opening = True
            ElseIf letter <> " " And letter <> vbTab Then
                opening = False
            End If
            at = at + 1
        End If
    Loop
    If runs = 0 Then AddRun 0, PlainText
    runFrom(runs) = Len(text)
End Sub

Private Function AfterDot(ByVal text As String, ByVal at As Long) As Boolean
    If at < 2 Then Exit Function
    AfterDot = Mid$(text, at - 1, 1) = "." Or Mid$(text, at - 1, 1) = "!"
End Function
