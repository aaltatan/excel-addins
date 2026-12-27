"""Put the similar names options into build/Advanced Copy.xlam, from addins/: similar_names.py [--publish]"""

import re
import shutil
import sys
import tempfile
from pathlib import Path

from build import ROOT, excel

PUBLISHED = ROOT / "addins" / "Advanced Copy.xlam"
SEARCH = ROOT / "addins" / "Search.xlam"
TARGET = ROOT / "build" / PUBLISHED.name

# (module, text it holds exactly once, what comes in its place)
CHANGES = [
    # ---- the search algorithms and the text of a result ----
    (
        "svcLookup",
        "' KNOWN ISSUES\n",
        "' CHANGED 2026-12-27 (asked by the user)\n"
        "'   * FuzzyMatch: the search palette's algorithms (svcSearch) can pick the names; the\n"
        "'     score then only orders them. The score comes after a separator, or not at all.\n"
        "'     The names can go into one cell with a dropdown. The list is kept in the cell: no\n"
        "'     sheet is added to the workbook, so a list that is too long loses its last names.\n"
        "'\n"
        "' KNOWN ISSUES\n",
    ),
    (
        "svcLookup",
        "Private Const TINY As Double = 0.000001\n",
        "Private Const TINY As Double = 0.000001\n"
        "\n"
        "' FuzzyMatch by the score alone; the other algorithms are svcSearch's ALGO_ constants.\n"
        "Public Const ALGO_SIMILARITY As Long = -1\n"
        "\n"
        "' Excel takes a longer list, but then can't open the saved .xlsx. A quote counts twice.\n"
        "Private Const LIST_CAPACITY As Long = 253\n",
    ),
    (
        "svcLookup",
        "    DisplayText As String\n",
        "    DisplayText As String\n"
        "    ReplacedText As String      ' after the replacements, for svcSearch\n",
    ),
    (
        "svcLookup",
        "    entry.DisplayText = fullName\n",
        "    entry.DisplayText = fullName\n"
        "    entry.ReplacedText = nameText\n",
    ),
    (
        "svcLookup",
        "' (score >= threshold, 0..1) as \"name (score%)\", one per column. The score is Compare\n",
        "' (score >= threshold, 0..1) as \"name;score%\", one per column. The score is Compare\n",
    ),
    (
        "svcLookup",
        "' scores 100%. Returns \"\" or why it stopped.\n",
        "' scores 100%. With an algorithm of svcSearch, that picks the names and the score only\n"
        "' orders them (threshold and everyLetter don't count). Without showScore only the name\n"
        "' is written. inOneCell: the best name in the cell and all of them in its dropdown.\n"
        "' Returns \"\", how many names a dropdown could not take, or why it stopped.\n",
    ),
    (
        "svcLookup",
        "ByVal bestCount As Long, ByVal useSettingsList As Boolean, ByVal everyLetter As Boolean) As String\n",
        "ByVal bestCount As Long, ByVal useSettingsList As Boolean, ByVal everyLetter As Boolean, _\n"
        "                           Optional ByVal algorithmIndex As Long = ALGO_SIMILARITY, _\n"
        "                           Optional ByVal showScore As Boolean = True, _\n"
        "                           Optional ByVal separator As String = \";\", _\n"
        "                           Optional ByVal inOneCell As Boolean = False) As String\n",
    ),
    (
        "svcLookup",
        "    Dim bestScores() As Double\n    Dim rowIndex As Long\n    Dim columnIndex As Long\n\n    On Error GoTo Failed\n",
        "    Dim bestScores() As Double\n"
        "    Dim foldedNames() As String\n"
        "    Dim lists() As String\n"
        "    Dim resultText As String\n"
        "    Dim columnTotal As Long\n"
        "    Dim leftOut As Long\n"
        "    Dim shortLists As Long\n"
        "    Dim lastShortRow As Long\n"
        "    Dim rowIndex As Long\n"
        "    Dim columnIndex As Long\n"
        "\n"
        "    On Error GoTo Failed\n",
    ),
    (
        "svcLookup",
        "        FuzzyMatch = \"Ask for at least one name.\"\n\n        Exit Function\n    End If\n",
        "        FuzzyMatch = \"Ask for at least one name.\"\n"
        "\n"
        "        Exit Function\n"
        "    End If\n"
        "\n"
        "    If showScore And separator = \"\" Then\n"
        "        FuzzyMatch = \"Type a separator.\"\n"
        "\n"
        "        Exit Function\n"
        "    End If\n"
        "\n"
        "    If inOneCell And showScore And BreaksList(separator) Then\n"
        "        FuzzyMatch = \"The separator of a dropdown can't hold a comma or Excel's list separator (\" & _\n"
        "                     Application.International(xlListSeparator) & \").\"\n"
        "\n"
        "        Exit Function\n"
        "    End If\n"
        "\n"
        "    If inOneCell And selected.Worksheet.ProtectContents And Not selected.Worksheet.ProtectionMode Then\n"
        "        FuzzyMatch = \"Stopped: the sheet is protected, so it can't take dropdowns.\"\n"
        "\n"
        "        Exit Function\n"
        "    End If\n",
    ),
    (
        "svcLookup",
        "    ReDim touched(1 To entryCount)\n",
        "    ReDim touched(1 To entryCount)\n"
        "\n"
        "    If algorithmIndex <> ALGO_SIMILARITY Then\n"
        "        ReDim foldedNames(1 To entryCount)\n"
        "\n"
        "        For rowIndex = 1 To entryCount\n"
        "            foldedNames(rowIndex) = svcSearch.Folded(entries(rowIndex).ReplacedText)\n"
        "        Next rowIndex\n"
        "\n"
        "    End If\n",
    ),
    (
        "svcLookup",
        "                If bestCount = 1 And exactKeys.Exists(query.SpacelessKey) Then\n",
        "                If algorithmIndex <> ALGO_SIMILARITY Then\n"
        "                    ScoreFound query, entries, foldedNames, algorithmIndex, bestIndexes, bestScores\n"
        "                ElseIf bestCount = 1 And exactKeys.Exists(query.SpacelessKey) Then\n",
    ),
    (
        "svcLookup",
        "newValues(rowIndex, columnIndex) = entries(bestIndexes(columnIndex)).DisplayText & _\n"
        "                                                           \" (\" & Int(bestScores(columnIndex) * 100 + TINY) & \"%)\"\n",
        "resultText = entries(bestIndexes(columnIndex)).DisplayText\n"
        "\n"
        "                        If showScore Then\n"
        "                            resultText = resultText & separator & Int(bestScores(columnIndex) * 100 + TINY) & \"%\"\n"
        "                        End If\n"
        "\n"
        "                        If columnIndex <= columnTotal Then newValues(rowIndex, columnIndex) = resultText\n"
        "\n"
        "                        If inOneCell Then\n"
        "\n"
        "                            If Not AddToList(lists(rowIndex), resultText) Then\n"
        "                                leftOut = leftOut + 1\n"
        "\n"
        "                                If rowIndex <> lastShortRow Then shortLists = shortLists + 1\n"
        "\n"
        "                                lastShortRow = rowIndex\n"
        "                            End If\n"
        "\n"
        "                        End If\n"
        "\n",
    ),
    (
        "svcLookup",
        "' True when every letter of sought is in fullText, in the same order.\n",
        "' The names the search algorithm finds, best score first.\n"
        "Private Sub ScoreFound(ByRef query As NameEntry, ByRef entries() As NameEntry, ByRef foldedNames() As String, _\n"
        "                       ByVal algorithmIndex As Long, ByRef bestIndexes() As Long, ByRef bestScores() As Double)\n"
        "\n"
        "    Dim sought As String\n"
        "    Dim found() As Long\n"
        "    Dim foundCount As Long\n"
        "    Dim position As Long\n"
        "    Dim score As Double\n"
        "    Dim letterScore As Double\n"
        "\n"
        "    sought = svcSearch.Folded(query.ReplacedText)\n"
        "\n"
        "    ' svcSearch leaves the names with !word out; here the text is a name, not a typed search\n"
        "    If algorithmIndex <> svcSearch.ALGO_STRAIGHT And algorithmIndex <> svcSearch.ALGO_EXACT Then\n"
        "        sought = \" \" & sought\n"
        "\n"
        "        Do While InStr(sought, \" !\") > 0\n"
        "            sought = Replace(sought, \" !\", \" \")\n"
        "        Loop\n"
        "\n"
        "    End If\n"
        "\n"
        "    ' an empty search finds every name\n"
        "    If Trim$(sought) = \"\" Then Exit Sub\n"
        "\n"
        "    found = svcSearch.MatchingRows(foldedNames, sought, algorithmIndex, UBound(foldedNames), foundCount)\n"
        "\n"
        "    For position = 1 To foundCount\n"
        "        score = 2 * SharedWords(query, entries(found(position))) / (query.WordTotal + entries(found(position)).WordTotal)\n"
        "        letterScore = coreText.LetterSimilarity(query.KeyBytes, entries(found(position)).KeyBytes, 0)\n"
        "\n"
        "        If letterScore > score Then score = letterScore\n"
        "\n"
        "        KeepBest found(position), score, bestIndexes, bestScores\n"
        "    Next position\n"
        "\n"
        "End Sub\n"
        "\n"
        "' Text that can't be part of a dropdown item: Excel splits the list at its own list separator,\n"
        "' and the file keeps it with commas.\n"
        "Private Function BreaksList(ByVal anyText As String) As Boolean\n"
        "\n"
        "    BreaksList = InStr(anyText, \",\") > 0 Or InStr(anyText, Application.International(xlListSeparator)) > 0 _\n"
        "                 Or InStr(anyText, vbLf) > 0 Or InStr(anyText, vbCr) > 0\n"
        "\n"
        "End Function\n"
        "\n"
        "' Adds the item to the list of a dropdown; False when it can't be there.\n"
        "Private Function AddToList(ByRef list As String, ByVal item As String) As Boolean\n"
        "\n"
        "    Dim longerList As String\n"
        "\n"
        "    If BreaksList(item) Or Left$(LTrim$(item), 1) = \"=\" Then Exit Function\n"
        "\n"
        "    longerList = list & IIf(list = \"\", \"\", Application.International(xlListSeparator)) & item\n"
        "\n"
        "    If 2 * Len(longerList) - Len(Replace(longerList, \"\"\"\", \"\")) > LIST_CAPACITY Then Exit Function\n"
        "\n"
        "    list = longerList\n"
        "    AddToList = True\n"
        "\n"
        "End Function\n"
        "\n"
        "' One dropdown per cell; a cell without a list loses the one it had.\n"
        "Private Sub WriteDropdowns(ByVal block As Range, ByRef lists() As String)\n"
        "\n"
        "    Dim rowIndex As Long\n"
        "\n"
        "    coreUndo.KeepDropdowns block\n"
        "    block.Validation.Delete\n"
        "\n"
        "    For rowIndex = 1 To UBound(lists)\n"
        "\n"
        "        If lists(rowIndex) <> \"\" Then\n"
        "\n"
        "            With block.Cells(rowIndex, 1).Validation\n"
        "                .Add xlValidateList, xlValidAlertStop, xlBetween, lists(rowIndex)\n"
        "                .ShowError = False\n"
        "            End With\n"
        "\n"
        "        End If\n"
        "\n"
        "    Next rowIndex\n"
        "\n"
        "End Sub\n"
        "\n"
        "Private Function LeftOutMessage(ByVal leftOut As Long, ByVal shortLists As Long) As String\n"
        "\n"
        "    Dim listSeparator As String\n"
        "\n"
        "    listSeparator = Application.International(xlListSeparator)\n"
        "    LeftOutMessage = leftOut & IIf(leftOut = 1, \" match\", \" matches\") & \" did not fit in \" & _\n"
        "                     shortLists & IIf(shortLists = 1, \" dropdown\", \" dropdowns\") & \". A list holds \" & _\n"
        "                     LIST_CAPACITY & \" characters, and no name with a comma\" & _\n"
        "                     IIf(listSeparator = \",\", \"\", \", \"\"\" & listSeparator & \"\"\"\") & _\n"
        "                     \" or a line break, or with = first.\"\n"
        "\n"
        "End Function\n"
        "\n"
        "' How many words two names share, one that comes twice only as often as both hold it.\n"
        "Private Function SharedWords(ByRef query As NameEntry, ByRef entry As NameEntry) As Long\n"
        "\n"
        "    Dim entryWords As String\n"
        "    Dim word As Variant\n"
        "\n"
        "    entryWords = \" \" & Replace(entry.NormalWords, \" \", \"  \") & \" \"\n"
        "\n"
        "    For Each word In Split(query.NormalWords, \" \")\n"
        "\n"
        "        If InStr(1, entryWords, \" \" & word & \" \", vbBinaryCompare) > 0 Then\n"
        "            SharedWords = SharedWords + 1\n"
        "            entryWords = Replace(entryWords, \" \" & word & \" \", \"\", 1, 1, vbBinaryCompare)\n"
        "        End If\n"
        "\n"
        "    Next word\n"
        "\n"
        "End Function\n"
        "\n"
        "' True when every letter of sought is in fullText, in the same order.\n",
    ),
    # DoEvents can wait without end when another program runs the tool; Esc works without it
    (
        "svcLookup",
        " (Esc stops)\"\n            DoEvents\n",
        " (Esc stops)\"\n",
    ),
    # ---- the dropdown ----
    (
        "svcLookup",
        "Resize(UBound(queries, 1), bestCount)\n"
        "    ReDim newValues(1 To UBound(queries, 1), 1 To bestCount)\n"
        "    ReDim changed(1 To UBound(queries, 1), 1 To bestCount)\n",
        "Resize(UBound(queries, 1), columnTotal)\n"
        "    ReDim newValues(1 To UBound(queries, 1), 1 To columnTotal)\n"
        "    ReDim changed(1 To UBound(queries, 1), 1 To columnTotal)\n"
        "    ReDim lists(1 To UBound(queries, 1))\n",
    ),
    (
        "svcLookup",
        "    queries = coreRange.ValuesOf(usedSelection.Columns(1))\n    Set block = ",
        "    queries = coreRange.ValuesOf(usedSelection.Columns(1))\n"
        "    columnTotal = IIf(inOneCell, 1, bestCount)\n"
        "    Set block = ",
    ),
    (
        "svcLookup",
        "        For columnIndex = 1 To bestCount\n            changed(rowIndex, columnIndex) = True\n",
        "        For columnIndex = 1 To columnTotal\n            changed(rowIndex, columnIndex) = True\n",
    ),
    (
        "svcLookup",
        "    coreRange.WriteChanged block, newValues, changed, \"Find similar names\"\n",
        "    ' from here on Esc would leave the cells half written\n"
        "    Application.EnableCancelKey = xlDisabled\n"
        "    coreRange.WriteChanged block, newValues, changed, \"Find similar names\"\n"
        "\n"
        "    If inOneCell Then WriteDropdowns block, lists\n"
        "\n"
        "    If leftOut > 0 Then FuzzyMatch = LeftOutMessage(leftOut, shortLists)\n",
    ),
    # ---- Ctrl+Z of the dropdowns ----
    (
        "coreUndo",
        "'==============================================================================\nOption Explicit\n",
        "'\n"
        "' CHANGED 2026-12-27\n"
        "'   * KeepDropdowns: the validation of the cells, for a tool that writes dropdowns.\n"
        "'==============================================================================\n"
        "Option Explicit\n",
    ),
    (
        "coreUndo",
        "Private hasKept As Boolean\n",
        "Private hasKept As Boolean\n"
        "Private keptRules As Collection         ' Nothing: the tool changed no validation\n",
    ),
    (
        "coreUndo",
        "    keptTool = \"\"\n    hasKept = False\n",
        "    keptTool = \"\"\n    hasKept = False\n    Set keptRules = Nothing\n",
    ),
    (
        "coreUndo",
        "    coreAppState.ResumeScreen\n\n    Forget\n",
        "    If Not keptRules Is Nothing Then PutRulesBack block\n"
        "\n"
        "    coreAppState.ResumeScreen\n"
        "\n"
        "    Forget\n",
    ),
    (
        "coreUndo",
        "Public Function HasSnapshot() As Boolean\n",
        "' The validation of the block's cells. Call it after Keep (coreRange.WriteChanged), which\n"
        "' forgets the last tool, and before changing them.\n"
        "Public Sub KeepDropdowns(ByVal block As Range)\n"
        "\n"
        "    Dim ruled As Range\n"
        "    Dim cell As Range\n"
        "\n"
        "    If Not hasKept Then Exit Sub\n"
        "\n"
        "    Set keptRules = New Collection\n"
        "\n"
        "    ' SpecialCells fails when the sheet has none\n"
        "    On Error Resume Next\n"
        "    Set ruled = block.Worksheet.Cells.SpecialCells(xlCellTypeAllValidation)\n"
        "    On Error GoTo 0\n"
        "\n"
        "    If ruled Is Nothing Then Exit Sub\n"
        "\n"
        "    Set ruled = Application.Intersect(ruled, block)\n"
        "\n"
        "    If ruled Is Nothing Then Exit Sub\n"
        "\n"
        "    For Each cell In ruled.Cells\n"
        "\n"
        "        With cell.Validation\n"
        "            keptRules.Add Array(cell.Address, .Type, .AlertStyle, .Operator, .Formula1, .Formula2, .IgnoreBlank, _\n"
        "                                .InCellDropdown, .ShowInput, .ShowError, .InputTitle, .InputMessage, _\n"
        "                                .ErrorTitle, .ErrorMessage)\n"
        "        End With\n"
        "\n"
        "    Next cell\n"
        "\n"
        "End Sub\n"
        "\n"
        "Private Sub PutRulesBack(ByVal block As Range)\n"
        "\n"
        "    Dim rule As Variant\n"
        "\n"
        "    block.Validation.Delete\n"
        "\n"
        "    For Each rule In keptRules\n"
        "\n"
        "        With block.Worksheet.Range(rule(0)).Validation\n"
        "            .Add rule(1), rule(2), rule(3), rule(4), rule(5)\n"
        "            .IgnoreBlank = rule(6)\n"
        "            .InCellDropdown = rule(7)\n"
        "            .ShowInput = rule(8)\n"
        "            .ShowError = rule(9)\n"
        "            .InputTitle = rule(10)\n"
        "            .InputMessage = rule(11)\n"
        "            .ErrorTitle = rule(12)\n"
        "            .ErrorMessage = rule(13)\n"
        "        End With\n"
        "\n"
        "    Next rule\n"
        "\n"
        "End Sub\n"
        "\n"
        "Public Function HasSnapshot() As Boolean\n",
    ),
    # ---- the form ----
    (
        "frmAdvancedCopy",
        "'==============================================================================\nOption Explicit\n",
        "'\n"
        "' CHANGED 2026-12-27 (asked by the user)\n"
        "'   * Similar names: the algorithm, the score and its separator, and a dropdown in one cell.\n"
        "'==============================================================================\n"
        "Option Explicit\n",
    ),
    (
        "frmAdvancedCopy",
        "    Dim savedTab As Long\n\n    On Error GoTo Failed\n\n    HookKeys\n",
        "    Dim savedTab As Long\n"
        "    Dim algorithmIndex As Long\n"
        "\n"
        "    On Error GoTo Failed\n"
        "\n"
        "    HookKeys\n"
        "\n"
        "    cboFuzzyAlgorithm.AddItem \"Similarity\"\n"
        "\n"
        "    For algorithmIndex = 0 To svcSearch.ALGORITHM_COUNT - 1\n"
        "        cboFuzzyAlgorithm.AddItem svcSearch.AlgorithmName(algorithmIndex)\n"
        "    Next algorithmIndex\n"
        "\n"
        "    cboFuzzyAlgorithm.ListIndex = 0\n",
    ),
    (
        "frmAdvancedCopy",
        "Public Sub btnFuzzy_Click()\n",
        "' The list begins with Similarity (svcLookup.ALGO_SIMILARITY, -1), then svcSearch's algorithms.\n"
        "Private Sub cboFuzzyAlgorithm_Change()\n"
        "\n"
        "    Dim bySimilarity As Boolean\n"
        "\n"
        "    bySimilarity = (cboFuzzyAlgorithm.ListIndex <= 0)\n"
        "    lblFuzzyScore.Enabled = bySimilarity\n"
        "    txtFuzzyScore.Enabled = bySimilarity\n"
        "    chkFuzzyEveryLetter.Enabled = bySimilarity\n"
        "\n"
        "    If bySimilarity Then\n"
        "        cboFuzzyAlgorithm.ControlTipText = \"Every name that is alike enough: the minimum score.\"\n"
        "    Else\n"
        "        cboFuzzyAlgorithm.ControlTipText = Replace(svcSearch.AlgorithmHelp(cboFuzzyAlgorithm.ListIndex - 1), _\n"
        "                                                   \" !word leaves a word out.\", \"\") & \" The score only orders the names.\"\n"
        "    End If\n"
        "\n"
        "End Sub\n"
        "\n"
        "Private Sub chkFuzzyShowScore_Change()\n"
        "\n"
        "    lblFuzzySeparator.Enabled = chkFuzzyShowScore.Value\n"
        "    txtFuzzySeparator.Enabled = chkFuzzyShowScore.Value\n"
        "\n"
        "End Sub\n"
        "\n"
        "' Excel can split the items of a dropdown at \";\", and a dropdown of one name is of no use.\n"
        "Private Sub chkFuzzyDropdown_Change()\n"
        "\n"
        "    If chkFuzzyDropdown.Value Then\n"
        "\n"
        "        If txtFuzzySeparator.Text = \";\" Then txtFuzzySeparator.Text = \"|\"\n"
        "\n"
        "        If txtFuzzyBest.Text = \"1\" Then txtFuzzyBest.Text = \"5\"\n"
        "\n"
        "    ElseIf txtFuzzySeparator.Text = \"|\" Then\n"
        "        txtFuzzySeparator.Text = \";\"\n"
        "    End If\n"
        "\n"
        "End Sub\n"
        "\n"
        "Public Sub btnFuzzy_Click()\n",
    ),
    (
        "frmAdvancedCopy",
        "    Dim everyLetter As Boolean\n\n    On Error GoTo Failed\n\n    If Not StartTool(True) Then Exit Sub\n\n"
        "    If Not IsNumeric(txtFuzzyScore.Text) Or Not IsWholeNumber(txtFuzzyBest.Text) Then\n",
        "    Dim everyLetter As Boolean\n"
        "    Dim algorithmIndex As Long\n"
        "    Dim showScore As Boolean\n"
        "    Dim separator As String\n"
        "    Dim inOneCell As Boolean\n"
        "\n"
        "    On Error GoTo Failed\n"
        "\n"
        "    If Not StartTool(True) Then Exit Sub\n"
        "\n"
        "    algorithmIndex = cboFuzzyAlgorithm.ListIndex - 1\n"
        "    showScore = chkFuzzyShowScore.Value\n"
        "    separator = txtFuzzySeparator.Text\n"
        "    inOneCell = chkFuzzyDropdown.Value\n"
        "\n"
        "    ' the other algorithms don't use the minimum score\n"
        "    If (txtFuzzyScore.Enabled And Not IsNumeric(txtFuzzyScore.Text)) Or Not IsWholeNumber(txtFuzzyBest.Text) Then\n",
    ),
    (
        "frmAdvancedCopy",
        "    threshold = CDbl(txtFuzzyScore.Text) / 100\n",
        "    If txtFuzzyScore.Enabled Then threshold = CDbl(txtFuzzyScore.Text) / 100\n\n",
    ),
    (
        "frmAdvancedCopy",
        "svcLookup.FuzzyMatch(toolRange, names, threshold, bestCount, useSettings, everyLetter)\n",
        "svcLookup.FuzzyMatch(toolRange, names, threshold, bestCount, useSettings, everyLetter, _\n"
        "                                               algorithmIndex, showScore, separator, inOneCell)\n",
    ),
]

# (kind, name, row under the button's, left, width, height, caption or text, tip)
ROW = 17
CONTROLS = [
    ("Label", "lblFuzzyAlgorithm", 1, 232, 50, 13, "Algorithm", ""),
    ("ComboBox", "cboFuzzyAlgorithm", 1, 283, 143, 17, "", ""),
    ("CheckBox", "chkFuzzyShowScore", 2, 140, 83, 16, "Show %", "Write the score after the name"),
    ("Label", "lblFuzzySeparator", 2, 232, 50, 13, "Separator", ""),
    ("TextBox", "txtFuzzySeparator", 2, 283, 40, 17, ";", "Between the name and the score"),
    ("CheckBox", "chkFuzzyDropdown", 2, 330, 96, 16, "Dropdown in cell", "All the names in one cell, as a dropdown"),
]
ADDED_HEIGHT = 19


def add_controls(project):
    """One more row under the similar names tool; everything below moves down by the same amount."""
    page = project.VBComponents("frmAdvancedCopy").Designer.Controls("mpTabs").Pages("pgLookups")
    controls = {control.Name: control for control in page.Controls}
    first_row, below = controls["btnFuzzy"].Top, controls["sepIndex"].Top
    like = controls["chkFuzzyEveryLetter"]
    tab_index = like.TabIndex

    for control in controls.values():
        if control.Top >= below - 1:
            control.Top += ADDED_HEIGHT

    for kind, name, row, left, width, height, text, tip in CONTROLS:
        control = page.Controls.Add(f"Forms.{kind}.1", name, True)
        control.Left, control.Width, control.Height = left, width, height
        control.Top = first_row + row * ROW + (3 if kind == "Label" else 0)
        control.Font.Name, control.Font.Size = like.Font.Name, like.Font.Size
        control.ControlTipText = tip
        tab_index += 1
        control.TabIndex = tab_index

        if kind == "ComboBox":
            control.Style = 2  # a list to choose from, no typing

        elif kind == "TextBox":
            control.Value = text

        else:
            control.Caption = text

    page.Controls("chkFuzzyShowScore").Value = True


def apply_changes(project):
    """Only pieces of text are replaced, so that other changes to the add-in stay."""
    codes = {}

    for module, old, new in CHANGES:
        if module not in codes:
            code = project.VBComponents(module).CodeModule
            codes[module] = code.Lines(1, code.CountOfLines).replace("\r\n", "\n")

        # the editor gives one name the same letter case everywhere, so the case can differ
        found = list(re.finditer(re.escape(old), codes[module], re.IGNORECASE))

        if len(found) != 1:
            sys.exit(f"{module}: found {len(found)} times, expected 1:\n{old}")

        codes[module] = codes[module][: found[0].start()] + new + codes[module][found[0].end() :]

    for module, text in codes.items():
        code = project.VBComponents(module).CodeModule
        code.DeleteLines(1, code.CountOfLines)
        code.AddFromString(text.replace("\n", "\r\n"))


def import_search(app, project, folder):
    book = app.Workbooks.Open(str(SEARCH), ReadOnly=True)
    file = Path(folder) / "svcSearch.bas"
    book.VBProject.VBComponents("svcSearch").Export(str(file))
    book.Close(False)

    if project.VBComponents.Import(str(file)).Name != "svcSearch":
        sys.exit(f"{PUBLISHED.name} already holds svcSearch")


def main():
    TARGET.parent.mkdir(exist_ok=True)

    # so that a failed run leaves no older one for check.py to pass
    TARGET.unlink(missing_ok=True)

    with excel() as app, tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / PUBLISHED.name
        shutil.copyfile(PUBLISHED, work)
        book = app.Workbooks.Open(str(work))

        try:
            apply_changes(book.VBProject)
            add_controls(book.VBProject)
            import_search(app, book.VBProject, tmp)
            book.Save()

        finally:
            book.Close(False)

        shutil.copyfile(work, TARGET)

    if "--publish" in sys.argv[1:]:
        shutil.copyfile(TARGET, PUBLISHED)

    print(f"Built {TARGET}")


if __name__ == "__main__":
    main()
