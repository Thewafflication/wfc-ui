VERSION 5.00
Begin VB.Form frmWfcColors
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Color"
   ClientHeight    =   3330
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5610
   ControlBox      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3330
   ScaleWidth      =   5610
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label lblPalette
      Caption         =   "&Palette"
      Height          =   240
      Left            =   120
      TabIndex        =   0
      Top             =   105
      Width           =   2400
   End
   Begin VB.PictureBox picPalette
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1800
      Left            =   120
      ScaleMode       =   3  'Pixel
      TabIndex        =   1
      Top             =   360
      Width           =   2400
   End
   Begin VB.Label lblSystem
      Caption         =   "&System colors"
      Height          =   240
      Left            =   2700
      TabIndex        =   2
      Top             =   105
      Width           =   2700
   End
   Begin VB.ListBox lstSystem
      Height          =   1815
      Left            =   2700
      TabIndex        =   3
      Top             =   360
      Width           =   2790
   End
   Begin VB.PictureBox picChosen
      BackColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   120
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   2295
      Width           =   900
   End
   Begin VB.Label lblChosen
      Height          =   240
      Left            =   1140
      TabIndex        =   5
      Top             =   2355
      Width           =   4350
   End
   Begin VB.CommandButton cmdMore
      Caption         =   "&More..."
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   2835
      Width           =   1200
   End
   Begin VB.CommandButton cmdOK
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3000
      TabIndex        =   7
      Top             =   2835
      Width           =   1200
   End
   Begin VB.CommandButton cmdCancel
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4290
      TabIndex        =   8
      Top             =   2835
      Width           =   1200
   End
End
Attribute VB_Name = "frmWfcColors"
Attribute VB_PredeclaredId = True
Option Explicit

' Chooses a color as Visual Basic's Properties window does: one of a palette,
' or one of Windows' own, which follows the user's settings. "More..." opens
' Windows' color dialog when the owner has a CommonDialog.

Private Declare Function GetSysColor Lib "user32" (ByVal index As Long) As Long

Private chosen As Long
Private accepted As Boolean
Private filling As Boolean
Private dialog As Object

' The color the user chose, in `color`; False when they cancelled.
Public Function Pick(color As Long, ByVal title As String, ByVal owner As Object, _
                     Optional ByVal commonDialog As Object = Nothing) As Boolean
    Dim name As Variant
    Set dialog = commonDialog
    cmdMore.Visible = Not dialog Is Nothing
    Caption = title
    chosen = color
    accepted = False
    lstSystem.Clear
    For Each name In Array("Scroll Bars", "Desktop", "Active Title Bar", _
                           "Inactive Title Bar", "Menu Bar", "Window Background", _
                           "Window Frame", "Menu Text", "Window Text", "Title Bar Text", _
                           "Active Border", "Inactive Border", "Application Workspace", _
                           "Highlight", "Highlight Text", "Button Face", "Button Shadow", _
                           "Disabled Text", "Button Text", "Inactive Title Bar Text", _
                           "Button Highlight", "Button Dark Shadow", "Button Light Shadow", _
                           "ToolTip Text", "ToolTip")
        lstSystem.AddItem name
    Next name
    ShowChosen
    Show vbModal, owner
    If accepted Then color = chosen
    Pick = accepted
    Set dialog = Nothing
    Unload Me
End Function

Private Function PaletteColor(ByVal index As Long) As Long
    Dim rows As Variant
    rows = Array("FFFFFF C0C0FF C0E0FF C0FFFF C0FFC0 FFFFC0 FFC0C0 FFC0FF", _
                 "E0E0E0 8080FF 80C0FF 80FFFF 80FF80 FFFF80 FF8080 FF80FF", _
                 "C0C0C0 0000FF 0080FF 00FFFF 00FF00 FFFF00 FF0000 FF00FF", _
                 "808080 0000C0 0040C0 00C0C0 00C000 C0C000 C00000 C000C0", _
                 "404040 000080 004080 008080 008000 808000 800000 800080", _
                 "000000 000040 002040 004040 004000 404000 400000 400040")
    PaletteColor = CLng(Val("&H" & Split(rows(index \ 8), " ")(index Mod 8) & "&"))
End Function

Private Sub ShowChosen()
    Dim i As Long, side As Long, x As Long, y As Long, tall As Long
    filling = True
    lstSystem.ListIndex = -1
    If (chosen And &H80000000) <> 0 Then
        If (chosen And 255) < lstSystem.ListCount Then lstSystem.ListIndex = chosen And 255
        picChosen.BackColor = GetSysColor(chosen And 255)
    Else
        picChosen.BackColor = chosen And &HFFFFFF
    End If
    filling = False
    lblChosen.Caption = "&&H" & Right$("00000000" & Hex$(chosen), 8) & "&&"
    If lstSystem.ListIndex >= 0 Then
        lblChosen.Caption = lblChosen.Caption & "  " & lstSystem.Text
    End If
    picPalette.Cls
    side = picPalette.ScaleWidth \ 8
    tall = picPalette.ScaleHeight \ 6
    For i = 0 To 47
        x = (i Mod 8) * side
        y = (i \ 8) * tall
        picPalette.Line (x + 2, y + 2)-(x + side - 4, y + tall - 4), PaletteColor(i), BF
        picPalette.Line (x + 2, y + 2)-(x + side - 4, y + tall - 4), &H808080, B
        If PaletteColor(i) = chosen Then
            picPalette.Line (x, y)-(x + side - 2, y + tall - 2), GetSysColor(13), B
            picPalette.Line (x + 1, y + 1)-(x + side - 3, y + tall - 3), GetSysColor(13), B
        End If
    Next i
End Sub

Private Sub picPalette_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim column As Long, row As Long
    column = Int(X / (picPalette.ScaleWidth \ 8))
    row = Int(Y / (picPalette.ScaleHeight \ 6))
    If column < 0 Or column > 7 Or row < 0 Or row > 5 Then Exit Sub
    chosen = PaletteColor(row * 8 + column)
    ShowChosen
End Sub

Private Sub picPalette_DblClick()
    cmdOK_Click
End Sub

Private Sub lstSystem_Click()
    If filling Or lstSystem.ListIndex < 0 Then Exit Sub
    chosen = &H80000000 Or lstSystem.ListIndex
    ShowChosen
End Sub

Private Sub lstSystem_DblClick()
    cmdOK_Click
End Sub

Private Sub cmdMore_Click()
    On Error GoTo Cancelled
    dialog.CancelError = True
    dialog.Flags = 3
    dialog.Color = picChosen.BackColor
    dialog.ShowColor
    chosen = dialog.Color
    ShowChosen
Cancelled:
End Sub

Private Sub cmdOK_Click()
    accepted = True
    Hide
End Sub

Private Sub cmdCancel_Click()
    Hide
End Sub
