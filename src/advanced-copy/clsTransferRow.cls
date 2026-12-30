VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTransferRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' clsTransferRow - one row of frmTransfer: a table column, the source column it takes,
' what a filled cell does, and the button that removes the row. The controls are made
' while the form is open, so their events can only arrive in a class; the form decides.
'==============================================================================
Option Explicit

Private Const ROW_HEIGHT As Single = 19

Public WithEvents ColumnList As MSForms.ComboBox
Public WithEvents SourceList As MSForms.ComboBox
Public WithEvents RuleList As MSForms.ComboBox
Private WithEvents removeButton As MSForms.CommandButton

' the table column (0-based), -1 for none: the list holds only the free ones
Public TableColumn As Long

' True when the source was filled in by its name, not chosen by the user
Public SourceGuessed As Boolean

' True for a row the form added by itself, until the user changes it
Public AddedByName As Boolean

Private form As frmTransfer
Private rowNumber As Long

' Makes the controls of row <number> (1 is the first) in the frame.
Public Sub Create(ByVal owner As frmTransfer, ByVal area As MSForms.Frame, ByVal number As Long)

    Set form = owner
    rowNumber = number

    Set ColumnList = area.Controls.Add("Forms.ComboBox.1", "cboColumn" & number)
    Set SourceList = area.Controls.Add("Forms.ComboBox.1", "cboFrom" & number)
    Set RuleList = area.Controls.Add("Forms.ComboBox.1", "cboRule" & number)
    Set removeButton = area.Controls.Add("Forms.CommandButton.1", "btnRemove" & number)

    Place ColumnList, 0, 130, "The table column to fill"
    Place SourceList, 133, 130, "The source column it takes"
    Place RuleList, 266, 56, "What a cell that already holds something does. An empty cell always takes the value"
    Place removeButton, 325, 14, "Remove this row"

    ColumnList.Style = fmStyleDropDownList
    SourceList.Style = fmStyleDropDownList
    RuleList.Style = fmStyleDropDownList

    removeButton.Caption = "x"
    removeButton.TabStop = False
    removeButton.TakeFocusOnClick = False

End Sub

Private Sub Place(ByVal anyControl As Object, ByVal left As Single, ByVal width As Single, ByVal tip As String)

    anyControl.Left = left
    anyControl.Top = (rowNumber - 1) * ROW_HEIGHT
    anyControl.Width = width
    anyControl.Height = ROW_HEIGHT - 2
    anyControl.ControlTipText = tip
    anyControl.Font.Name = form.cboSheet.Font.Name
    anyControl.Font.Size = form.cboSheet.Font.Size

End Sub

Public Sub Display(ByVal shown As Boolean)

    ColumnList.Visible = shown
    SourceList.Visible = shown
    RuleList.Visible = shown
    removeButton.Visible = shown

End Sub

Public Sub Clear()

    TableColumn = -1
    SourceGuessed = False
    AddedByName = False
    SourceList.ListIndex = -1
    RuleList.ListIndex = svcTransfer.WHEN_KEEP

End Sub

Public Sub TakeFrom(ByVal other As clsTransferRow)

    TableColumn = other.TableColumn
    SourceGuessed = other.SourceGuessed
    AddedByName = other.AddedByName
    SourceList.ListIndex = other.SourceList.ListIndex
    RuleList.ListIndex = other.RuleList.ListIndex

End Sub

' The form and its rows hold each other: without this the form stays in memory. The lists
' go too: they can still send a Change while the form closes.
Public Sub Detach()

    Set ColumnList = Nothing
    Set SourceList = Nothing
    Set RuleList = Nothing
    Set removeButton = Nothing
    Set form = Nothing

End Sub

'------------------------------------------------------------------------------
' Events
'------------------------------------------------------------------------------

Private Sub ColumnList_Change()

    form.ColumnChosen rowNumber

End Sub

Private Sub SourceList_Change()

    form.SourceChosen rowNumber

End Sub

Private Sub RuleList_Change()

    form.RuleChosen rowNumber

End Sub

Private Sub removeButton_Click()

    form.RemoveRow rowNumber

    ' when the frame scrolled under it, the button is not drawn again by itself
    If removeButton.Visible Then
        removeButton.Visible = False
        removeButton.Visible = True
    End If

End Sub

' Tab arrives here with its KeyUp, and the frame does not scroll by itself.
Private Sub ColumnList_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    form.ScrollToRow rowNumber

End Sub

Private Sub SourceList_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    form.ScrollToRow rowNumber

End Sub

Private Sub RuleList_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    form.ScrollToRow rowNumber

End Sub
