VERSION 5.00
Begin VB.Form GridForm
   Caption         =   "GridForm"
   ClientHeight    =   3600
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6000
   ScaleHeight     =   3600
   ScaleWidth      =   6000
   Begin VB.PictureBox Surface
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      Height          =   2400
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3000
      Begin VB.TextBox Box
         BorderStyle     =   0  'None
         Height          =   300
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Visible         =   0   'False
         Width           =   900
      End
      Begin VB.ComboBox Choice
         Height          =   315
         Left            =   0
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   0
         Visible         =   0   'False
         Width           =   900
      End
      Begin VB.CommandButton More
         Caption         =   "..."
         Height          =   300
         Left            =   0
         TabIndex        =   3
         Top             =   0
         Visible         =   0   'False
         Width           =   300
      End
   End
   Begin VB.VScrollBar Bar
      Height          =   2400
      Left            =   3120
      TabIndex        =   4
      Top             =   120
      Width           =   255
   End
   Begin VB.CommandButton Other
      Caption         =   "Other"
      Height          =   330
      Left            =   3600
      TabIndex        =   5
      Top             =   120
      Width           =   900
   End
   Begin VB.CommandButton Few
      Caption         =   "Few"
      Height          =   330
      Left            =   3600
      TabIndex        =   6
      Top             =   600
      Width           =   900
   End
   Begin VB.CommandButton Rows
      Caption         =   "Rows"
      Height          =   330
      Left            =   3600
      TabIndex        =   7
      Top             =   1080
      Width           =   900
   End
   Begin VB.Label Last
      Height          =   900
      Left            =   120
      TabIndex        =   8
      Top             =   2640
      Width           =   5700
   End
End
Attribute VB_Name = "GridForm"
Option Explicit

' WfcPropertyGrid: each kind of row, what it tells its owner, the keys, the
' mouse and the scroll bar. PropertyGrid.ui uses it.

Private WithEvents grid As WfcPropertyGrid
Private caption_ As String
Private style_ As String

Private Sub Form_Load()
    caption_ = "Hello"
    style_ = "0 - Flat"
    Set grid = New WfcPropertyGrid
    grid.Attach Surface, Bar, Box, Choice, More
    Show_ 12
    grid.Place 120, 120, 3255, 2400
End Sub

Private Sub Show_(ByVal extra As Long)
    Dim i As Long
    grid.Clear
    grid.AddRow "name", "(Name)", "Text1", "text"
    grid.AddRow "back", "BackColor", "&H00FF0000&", "textmore", True, "", vbBlue
    grid.AddRow "caption", "Caption", caption_, "text", caption_ <> "Text1"
    grid.AddRow "font", "Font", "Tahoma", "more"
    grid.AddRow "fixed", "Kind", "TextBox", "readonly"
    grid.AddRow "style", "Style", style_, "list", style_ <> "0 - Flat", _
        "0 - Flat" & vbLf & "1 - Raised" & vbLf & "2 - Sunken"
    For i = 1 To extra
        grid.AddRow "x" & i, "Extra" & i, CStr(i * i), "text"
    Next i
    grid.Finish
End Sub

Private Sub Form_Unload(Cancel As Integer)
    grid.Shutdown
End Sub

Private Sub grid_Changed(ByVal Key As String, ByVal Value As String, ByVal Index As Long)
    Last.Caption = Key & " -> " & Value & " (" & Index & ")"
    ' Every change of the name is refused.
    If Key = "caption" Then caption_ = Value
    If Key = "style" Then style_ = Value
    Show_ 12
End Sub

Private Sub grid_MoreClick(ByVal Key As String)
    Last.Caption = "dialog for " & Key
End Sub

Private Sub grid_ResetRow(ByVal Key As String)
    Last.Caption = "reset " & Key
End Sub

Private Sub grid_Selected(ByVal Key As String)
    Last.Caption = "selected " & Key
End Sub

Private Sub Other_Click()
    grid.SelectKey "style"
End Sub

Private Sub Few_Click()
    Show_ 0
    Last.Caption = grid.RowCount & " rows, selected " & grid.SelectedKey
End Sub

Private Sub Rows_Click()
    Last.Caption = Replace(grid.AsText, vbLf, "; ")
End Sub
