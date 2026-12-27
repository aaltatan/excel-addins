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
        "'\n"
        "' KNOWN ISSUES\n",
    ),
    (
        "svcLookup",
        "Private Const TINY As Double = 0.000001\n",
        "Private Const TINY As Double = 0.000001\n"
        "\n"
        "' FuzzyMatch by the score alone; the other algorithms are svcSearch's ALGO_ constants.\n"
        "Public Const ALGO_SIMILARITY As Long = -1\n",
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
        "' is written. Returns \"\" or why it stopped.\n",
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
        "newValues(rowIndex, columnIndex) = entries(bestIndexes(columnIndex)).DisplayText\n"
        "\n"
        "                        If showScore Then\n"
        "                            newValues(rowIndex, columnIndex) = newValues(rowIndex, columnIndex) & separator & _\n"
        "                                                               Int(bestScores(columnIndex) * 100 + TINY) & \"%\"\n"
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
]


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

        apply_changes(book.VBProject)
        import_search(app, book.VBProject, tmp)

        book.Save()
        book.Close(False)
        shutil.copyfile(work, TARGET)

    if "--publish" in sys.argv[1:]:
        shutil.copyfile(TARGET, PUBLISHED)

    print(f"Built {TARGET}")


if __name__ == "__main__":
    main()
