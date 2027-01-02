# WFC UI

Visual Basic 6 classes and forms for the frame of a program: panels, tabbed
documents and toolbars that dock, a console, and a terminal. You add the source
files to your project, and [WFC](https://github.com/Thewafflication/wfc)
compiles them with it. [WFC
Editor](https://github.com/Thewafflication/wfc-editor) is built on them.

- **WfcDockHost** docks the panels, documents and toolbars of a form: splitters,
  tabs, dragging with a drop mark, floating windows, collapsed sides, and the whole
  layout as one line of text. **WfcDockTree** computes the places,
  **WfcDockPane** is one panel, **WfcDockSplitter** the strip between two, and
  **WfcDockFloat** the window of a floating panel.
- **WfcCommandBar** draws a toolbar as in Word 2003 in a PictureBox: flat
  buttons that light up, a gripper, docking at the four edges of the window,
  and a chevron for the buttons that do not fit.
- **WfcBarFloat** is the tool window of a floating WfcCommandBar.
- **WfcCodeView** draws the Visual Basic source of a multiline TextBox in
  colors. The TextBox stays the one that is typed in. `Attach` it, call
  `TextChanged` when the text changes and `Refresh` from a timer. `AddMark` puts
  a wavy line under some text, and `StandingLine` a yellow background behind a
  line.
- **WfcPropertyGrid** is a list of properties in two columns, as in Visual
  Basic's Properties window: text, lists of values, buttons for dialogs, color
  samples, and bold rows.
- **WfcToolPalette** shows icon buttons in groups that open and close, as a
  toolbox does.
- **WfcColorPicker** is a dialog for a color: a palette, the system colors, or
  Windows' own dialog.
- **WfcConsole** attaches to a multiline TextBox. Use `WriteLine` for a
  message, `Append` for a text chunk, or `Clear` to empty the output.
  It bounds the history to 30,000 characters and follows the tail when
  the caret is there.
- **WfcTerminal** runs a shell in a Windows pseudo console and draws its
  screen in a PictureBox. `Start` needs a `wfc.exe`, whose `console-host`
  holds the console. Hand on the PictureBox's keys and mouse, call `Poll` from
  a timer, and call `Shutdown` to end the shell with all it started.

## Install

Each release is a signed [WPM](https://github.com/Thewafflication/wpm) repository:

```powershell
curl.exe -LO https://github.com/Thewafflication/wfc-ui/releases/latest/download/wfc-release.public
wpm trust add wfc-release.public
wpm repo add https://github.com/Thewafflication/wfc-ui/releases/latest/download
wpm update
wpm install wfc-ui
```

The files are in `lib\wfcui\<version>` of WFC then (`%WFC_HOME%`, else
`%ProgramFiles%\WFC`), or in `%LOCALAPPDATA%\Programs\WFC` if you may not write
there; WPM says which. Add them to your project. A newer version gets a folder
beside it. Removing WFC removes these files too.

## Docking in another project

[`example/DockExample.vbp`](example/DockExample.vbp) is a complete small
project. Add these files to yours: `WfcDockHost.cls`, `WfcDockTree.cls`,
`WfcDockPane.cls`, `WfcDockSplitter.cls`, `WfcDockFloat.frm`,
`WfcCommandBar.cls` and `WfcBarFloat.frm`. Each panel is a borderless
PictureBox on the form with the panel's controls and, first, an `AutoRedraw`
PictureBox for its header, whose `BackColor` is the header's color.

```vb
Private WithEvents docks As WfcDockHost

Private Sub Form_Load()
    Set docks = New WfcDockHost
    docks.Attach Me
    docks.AddPanel "notes", "Notes", paneNotes, headNotes
    docks.AddPanel "log", "Log", paneLog, headLog
    docks.Places.DockSide "notes", "left", 2400
    docks.Places.DockSide "log", "bottom", 1500
    docks.KeepDefault
    Call docks.Restore(keptLayout)
    docks_Arrange
End Sub

Private Sub Form_Resize()
    docks_Arrange
End Sub

Private Sub docks_Arrange()
    Dim x As Long, y As Long, w As Long, h As Long
    If docks Is Nothing Then Exit Sub
    w = Me.ScaleWidth
    h = Me.ScaleHeight
    docks.ArrangeBars x, y, w, h
    docks.ArrangePanels x, y, w, h
    docks.CentreBounds x, y, w, h
    txtPage.Move x, y, w, h
End Sub

Private Sub docks_PanelSized(ByVal key As String)
    ' Place the controls of the panel, below `docks.HeaderHeight`.
End Sub

Private Sub docks_Placed()
    keptLayout = docks.State        ' keep it where your settings are
End Sub

Private Sub Form_Unload(Cancel As Integer)
    docks.Shutdown
End Sub
```

- `Places` has the first layout: `DockSide`, `DockBeside` (another panel, or
  `""` for the form's own area) and `DockWith` for tabs.
- `SetOpen`, `IsShown`, `SetCollapsed`, `HasSide`, `Toggle` and `Reset` are for
  a View menu. `SetAvailable` takes a panel away while it makes no sense.
- `Restore` gives False for a damaged text and changes nothing.
- Keys are words without spaces or the marks `+ * ( ) : / |`.
- While a splitter is dragged only a line moves; `Arrange` comes when the button
  is let go.
- Sizes are in twips. The form's `ScaleMode` stays at twips.
- `Tag` of a header says, while it is dragged, where the panel would go; `Tag`
  of a splitter, its place in twips.

## Documents

A document is a panel that shares tabs only with other documents. Documents
start as tabs in the centre, where the form's own controls would be. The user
can drag a tab to put a document beside the others, or out of the window to
float it. When the last one in the centre closes, those beside it move in.

```vb
' A PictureBox and its header, as for a panel; one pair for each open file.
docks.AddDocument "document1", "Letter.txt", paneLetter, headLetter
docks.OpenDocument "document1"

Private Sub docks_Activated(ByVal key As String)
    ' The user chose this document (or panel) by its header or tab.
End Sub

Private Sub docks_Closing(ByVal key As String, Cancel As Boolean)
    ' The close box, or the middle button on a tab. Ask to save here;
    ' Cancel = True keeps it open.
End Sub
```

- `SetTitle` changes the text on the tab, for example to mark unsaved changes.
  `SetTip` gives the tab a tooltip, such as the file's full path.
- `SetOpen key, False` closes a document. Its controls stay, so give them the
  next file and call `SetTitle` and `OpenDocument` again.
- `State` leaves documents out. `Restore` and `Reset` keep the open ones and
  bring them back to the centre.

## Toolbars

Declare the toolbar `WithEvents`, call `Attach` with the form and an
`AutoRedraw` PictureBox, then `AddButton` and `AddSeparator`. The project
supplies `DrawCommandIcon`, which draws a named icon (`EditorIcons.bas` in WFC
Editor, `example/ExampleIcons.bas` in the example). Pass the toolbar to
`docks.AddBar`, which places it, moves it between rows and edges, and keeps it
in the layout's text.

Without a WfcDockHost, call `Poll` from a timer while `NeedsPoll` is true. On
`Moved`, lay the form out again: keep `Thickness` free at `DockEdge` and call
`Place` there. Keep `State` on `Placed` and give it to `Restore` at the next
start. Call `Shutdown` before unloading the form.

## Property grid

Put an `AutoRedraw` PictureBox on the form with a borderless TextBox, a ComboBox
of `Style` 2 and a CommandButton in it, and a VScrollBar beside it.

```vb
Private WithEvents grid As WfcPropertyGrid

Private Sub Form_Load()
    Set grid = New WfcPropertyGrid
    grid.Attach picGrid, vsbGrid, txtGrid, cboGrid, cmdGrid
    grid.AddRow "name", "Name", "Letter", "text"
    grid.AddRow "side", "Side", "0 - Left", "list", True, "0 - Left" & vbLf & "1 - Right"
    grid.AddRow "font", "Font", "Arial", "more"
    grid.Finish
    grid.Place 0, 0, 3000, 4000
End Sub

Private Sub grid_Changed(ByVal Key As String, ByVal Value As String, ByVal Index As Long)
    ' Take the value, then fill the grid again: Clear, AddRow, Finish.
End Sub

Private Sub grid_MoreClick(ByVal Key As String)
    ' Show the dialog of this row.
End Sub
```

- The kinds of a row are `text`, `list`, `more` (a button), `textmore` (both)
  and `readonly`. `Bold` marks a row, and `Swatch` shows a color.
- `Clear` and `Finish` keep the selected row and the place of the list.
- `ResetRow` comes for the Delete key. Call `Shutdown` before unloading the form.

## Tool palette

```vb
Private WithEvents tools As WfcToolPalette

    tools.Attach picTools, vsbTools
    tools.AddGroup "Shapes"
    tools.AddButton "circle", "Circle", "circle"
    tools.AddCommand "+", "More shapes", "more"
    tools.Place 0, 0, 1350, 4000
```

`Chosen` says which button is down (`AddCommand` makes one that does not stay
down), and `DoubleClicked` which one was clicked twice. `Selected` sets it. The
icons come from the project's `DrawCommandIcon`, as for toolbars.

## Tests

WFC's build runs the tests in `tests`: this repository is its submodule
`tools/wfc-ui`. `tests/units` checks the classes one by one, and
`tests/library` drives the example with a UI script. From a WFC build folder:

```powershell
ctest -C Debug -R "TC-EDITOR-dock"
```

A release: raise `VERSION`, write `docs/releases/<version>.md`, and push a tag with
the version. The workflow Release tests, signs, publishes, and installs from the
public address. Started by hand it publishes nothing.

## License

GPL-3.0, as WFC itself: see [LICENSE](LICENSE).
