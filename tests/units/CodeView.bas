Attribute VB_Name = "CodeViewTest"
Option Explicit

' WfcCodeView: which text gets which color, that the mouse and the keyboard
' reach the TextBox below the colors, and that it draws only for a change.

Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" ( _
    ByVal parent As Long, ByVal after As Long, ByVal className As String, _
    ByVal caption As String) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" ( _
    ByVal window As Long, ByVal message As Long, _
    ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function SetWindowPos Lib "user32" ( _
    ByVal window As Long, ByVal after As Long, ByVal x As Long, ByVal y As Long, _
    ByVal width As Long, ByVal height As Long, ByVal flags As Long) As Long

Private view As WfcCodeView

Public Sub Main()
    Dim before As Long, i As Long, text As String, colors As Long
    Set view = New WfcCodeView
    Print view.Describe("Private Sub Go(ByVal n As Long) ' starts")
    Print view.Describe("    a = ""it's """"so"""""" & 12.5 & &HFF& ' x")
    Print view.Describe("Rem all of it")
    Print view.Describe("    b.Next = [If] + remark")
    Print view.Describe("    d = #1/2/2003#")
    Print view.Describe("    Print #number, 1: Close #1")
    Print view.Describe("#If Win32 Then")
    Load CodeForm
    text = "Sub A()" & vbCrLf & "    Beep" & vbCrLf & "End Sub"
    For i = 1 To 40
        text = text & vbCrLf & "' line " & i
    Next i
    CodeForm.Source.Text = text
    CodeForm.Show
    Call SetWindowPos(CodeForm.hWnd, -1, 100, 100, 0, 0, 1)
    DoEvents
    view.Attach CodeForm.Source
    Print "drawn"; view.DrawCount > 0
    before = view.DrawCount
    view.Refresh False
    Print "again without a change"; view.DrawCount - before
    ' The window with the colors tells Windows to look behind it (-1).
    colors = FindWindowEx(CodeForm.hWnd, 0, "Static", "")
    Print "mouse"; colors <> 0; SendMessage(colors, &H84, 0, 110 * 65536 + 110)
    ' Writing, scrolling, selecting and marks each draw.
    CodeForm.Source.SelStart = 0
    CodeForm.Source.SelText = "'"
    Print "written "; Left$(CodeForm.Source.Text, 8); Changed()
    Call SendMessage(CodeForm.Source.hWnd, &HB6, 0, 5)
    Print "scrolled"; Changed()
    CodeForm.Source.SetFocus
    CodeForm.Source.SelLength = 3
    Print "selected"; Changed()
    view.StandingLine = 7
    Print "standing"; Changed()
    view.AddMark 8, 3, 4, vbRed
    Print "marked"; Changed()
    view.ClearMarks
    Print "cleared"; Changed()
    Print "nothing"; Changed()
    view.Colored = False
    view.Shutdown
    Unload CodeForm
End Sub

' True when the view draws now, and not a second time.
Private Function Changed() As Boolean
    Dim before As Long
    before = view.DrawCount
    view.Refresh False
    Changed = view.DrawCount = before + 1
End Function
