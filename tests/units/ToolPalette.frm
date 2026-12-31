VERSION 5.00
Begin VB.Form PaletteForm
   Caption         =   "PaletteForm"
   ClientHeight    =   3600
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6000
   ScaleHeight     =   3600
   ScaleWidth      =   6000
   Begin VB.PictureBox Surface
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   2400
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1200
   End
   Begin VB.VScrollBar Bar
      Height          =   2400
      Left            =   1320
      TabIndex        =   1
      Top             =   120
      Width           =   255
   End
   Begin VB.CommandButton Wide
      Caption         =   "Wide"
      Height          =   330
      Left            =   3600
      TabIndex        =   2
      Top             =   120
      Width           =   900
   End
   Begin VB.CommandButton Rows
      Caption         =   "Rows"
      Height          =   330
      Left            =   3600
      TabIndex        =   3
      Top             =   600
      Width           =   900
   End
   Begin VB.CommandButton Small
      Caption         =   "Small"
      Height          =   330
      Left            =   3600
      TabIndex        =   4
      Top             =   1080
      Width           =   900
   End
   Begin VB.Label Last
      Height          =   600
      Left            =   120
      TabIndex        =   5
      Top             =   2880
      Width           =   5700
   End
End
Attribute VB_Name = "PaletteForm"
Option Explicit

' WfcToolPalette: buttons and groups, what they tell their owner, and how they
' follow the width. ToolPalette.ui uses it.

Private WithEvents tools As WfcToolPalette

Private Sub Form_Load()
    Dim i As Long
    Set tools = New WfcToolPalette
    tools.Attach Surface, Bar
    tools.AddGroup "General"
    tools.AddButton "", "Pointer", "P"
    For i = 1 To 5
        tools.AddButton "g" & i, "Tool " & i, "g"
    Next i
    tools.AddGroup "Library"
    tools.AddButton "a", "A tool", "a"
    tools.AddButton "b", "Another tool", "b"
    tools.SetEnabled "b", False
    tools.AddGroup "More"
    tools.AddCommand "more", "More tools...", "+"
    tools.Selected = ""
    tools.Place 120, 120, 1200, 2400
End Sub

Private Sub Form_Unload(Cancel As Integer)
    tools.Shutdown
End Sub

Private Sub tools_Chosen(ByVal Key As String)
    Last.Caption = "chosen '" & Key & "', down '" & tools.Selected & "'"
End Sub

Private Sub tools_DoubleClicked(ByVal Key As String)
    Last.Caption = "double click '" & Key & "'"
End Sub

Private Sub Rows_Click()
    Last.Caption = tools.ButtonCount & ": " & Replace(tools.AsText, vbLf, ",")
End Sub

Private Sub Wide_Click()
    tools.Place 120, 120, 3000, 2400
End Sub

Private Sub Small_Click()
    tools.Place 120, 120, 1200, 900
End Sub
