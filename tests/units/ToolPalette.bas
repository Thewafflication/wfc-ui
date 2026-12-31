Attribute VB_Name = "PaletteIcons"
Option Explicit

' What the project of a WfcToolPalette supplies.
Public Sub DrawCommandIcon(ByVal surface As Object, ByVal name As String, _
    ByVal x As Long, ByVal y As Long, ByVal size As Long, ByVal enabled As Boolean)
    surface.Line (x, y)-(x + size - 1, y + size - 1), IIf(enabled, vbBlue, &HC0C0C0), B
    surface.CurrentX = x + 4
    surface.CurrentY = y
    surface.Print name;
End Sub
