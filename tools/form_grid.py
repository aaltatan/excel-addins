"""Put every tool of Advanced Copy on one grid, with its key and a short note under its button.

form_grid.py             builds build/Advanced Copy.xlam from addins/, for check.py advanced-copy
form_grid.py --publish   moves the built (and checked) file to addins/

It can run again on its own result: run it after another script that adds a tool, with the tool in
TOOLS and PAGES.
"""

import re
import shutil
import sys
import tempfile
from pathlib import Path

from build import excel
from similar_names import PUBLISHED, TARGET, apply_changes, publish

# three tracks of 142 with gaps of 6; the options sit in the last two, each cut in two halves
TRACKS = (6, 154, 302)
TRACK = 142
HALVES = (154, 228, 302, 376)
HALF = 74
FIELD = 54  # from a label to its box
RIGHT = TRACKS[2] + TRACK

ROW = 19
BUTTON = 20
NOTE = 11
NOTED = BUTTON + 1 + NOTE  # a button and its note
GAP = 5  # above and below a line, and between two rows of buttons

GREY = 0x5A5A5A
NOTE_SIZE = 8

# button: (key, the note under it)
TOOLS = {
    "btnCopy": ("C", "As Excel copies"),
    "btnUnique": ("Shift+C", "Each row once"),
    "btnPasteVisible": ("V", "Skips the hidden rows"),
    "btnPasteEmpty": ("Shift+V", "Keeps filled cells"),
    "btnUnpivot": ("U", "A cross table as lines"),
    "btnPivot": ("Q", "Rows and columns"),
    "btnCopyAs": ("J", "JSON, SQL, WhatsApp ..."),
    "btnClean": ("L", "Spaces, case and digits"),
    "btnRemove": ("X", "Only the ticked kinds"),
    "btnWords": ("W", "In the next column"),
    "btnFind": ("H", "One text per line"),
    "btnRegexMatches": ("M", "Lists what matches"),
    "btnRegexTest": ("Y", "TRUE or FALSE"),
    "btnRegexReplace": ("P", "Puts With in its place"),
    "btnStep": ("1", "In steps of any size"),
    "btnGroupSerial": ("2", "Same number in a group"),
    "btnCountInGroup": ("3", "Restarts in each group"),
    "btnLetters": ("4", "A, B ... Z, AA"),
    "btnPairs": ("O", "Each with each"),
    "btnMissing": ("5", "Gaps in column 1"),
    "btnSumTo": ("6", "Finds the rows of a total"),
    "btnRunning": ("7", "Row after row"),
    "btnRound": ("8", "In the next column"),
    "btnParseDates": ("Shift+D", "Text to real dates"),
    "btnDateParts": ("Shift+P", "One column each"),
    "btnPeriodEdge": ("Shift+E", "First or last day"),
    "btnAge": ("Shift+G", "From column 1"),
    "btnHijri": ("Shift+H", "Either way"),
    "btnInsertBlanks": ("N", "Or shades them"),
    "btnDeleteBlanks": ("Shift+X", "Only fully empty"),
    "btnFillBlanks": ("E", "From the cell beside"),
    "btnMark": ("K", "Colours the cells"),
    "btnFillFromLong": ("Shift+U", "Into a wide table"),
    "btnIsMatch": ("I", "TRUE or FALSE"),
    "btnCompare": ("D", "Opens a report"),
    "btnFuzzy": ("T", "The most alike"),
    "btnIndex": ("G", "By its first column"),
    "btnBand": ("Shift+B", "Between two limits"),
    "btnFromTo": ("Shift+F", "One column by name"),
    "btnTransfer": ("Shift+T", "Many columns by key"),
}


def tick(name, half, halves=1):
    """A check box or an option button."""
    left = HALVES[half]

    return [(name, left, min(HALF * halves - 2, RIGHT - left), 16, 0)]


def label(name, half):
    return [(name, HALVES[half], HALF - 2, 13, 3)]


def field(label_name, box, track, width=TRACK - FIELD, height=17):
    left = TRACKS[track]

    return [(label_name, left, FIELD - 2, 13, 3), (box, left + FIELD, width, height, 0)]


def ticks(*names):
    return [cell for half, name in enumerate(names) for cell in tick(name, half)]


# A page is a list of bands with a line between them; a band is a list of parts, one under the other:
#   "btnA btnB btnC"         buttons side by side
#   ("btnA", row, row ...)   a button with its options beside it
#   [row, row ...]           options alone
PAGES = {
    "pgCopy": [
        ["btnCopy btnUnique", "btnPasteVisible btnPasteEmpty"],
        [("btnUnpivot",
          field("lblUnpivotRows", "txtUnpivotRows", 1, 34) + field("lblUnpivotColumns", "txtUnpivotColumns", 2, 34),
          field("lblUnpivotSeparator", "txtUnpivotSeparator", 1, 34))],
        [("btnPivot",
          tick("optPivotCells", 0) + tick("optPivotClipboard", 1) + tick("chkPivotTitles", 2, 2),
          tick("optPivotSum", 0) + tick("optPivotJoin", 1) + field("lblPivotSeparator", "txtPivotSeparator", 2, 34))],
        [("btnCopyAs",
          [("cboCopyAs", TRACKS[1], RIGHT - TRACKS[1], 17, 0)],
          label("lblCopyAsNames", 0) + label("lblCopyAsValues", 2),
          ticks("chkNamesBold", "chkNamesItalic", "chkValuesBold", "chkValuesItalic"),
          ticks("chkNamesStrike", "chkNamesUnderline", "chkValuesStrike", "chkValuesUnderline"))],
    ],
    "pgText": [
        [("btnClean",
          tick("chkCleanSpaces", 0) + tick("chkCleanTrim", 1) + tick("chkCleanHidden", 2, 2),
          ticks("optCaseKeep", "optCaseUpper", "optCaseLower", "optCaseTitle"),
          tick("chkCleanDigits", 0) + tick("chkCleanNumbers", 1, 2) + tick("chkCleanZeros", 3))],
        [("btnRemove",
          ticks("chkRemoveDigits", "chkRemoveLetters", "chkRemoveSymbols", "chkRemoveSpaces"),
          tick("chkRemoveHarakat", 0) + field("lblRemoveAlso", "txtRemoveAlso", 2))],
        [("btnWords",
          tick("optWordsArabic", 0) + tick("optWordsEnglish", 1) + field("lblWordsCurrency", "txtWordsCurrency", 2),
          tick("chkWordsOnly", 0, 2) + field("lblWordsPart", "txtWordsPart", 2))],
        [("btnFind",
          field("lblFind", "txtFind", 1, height=ROW + 17) + field("lblFindWith", "txtFindWith", 2),
          tick("optFindReplace", 2) + tick("optFindHighlight", 3))],
        # the pattern and its switches are for the three buttons; With is for the last one only
        [[[("lblRegexPattern", TRACKS[0], FIELD - 2, 13, 3), ("txtRegexPattern", TRACKS[0] + FIELD, 236, 17, 0),
           ("chkRegexG", TRACKS[2], 46, 16, 0), ("chkRegexM", TRACKS[2] + 48, 46, 16, 0),
           ("chkRegexI", TRACKS[2] + 96, 46, 16, 0)]],
         "btnRegexMatches btnRegexTest btnRegexReplace",
         [field("lblRegexWith", "txtRegexWith", 2)]],
    ],
    "pgNumbers": [
        [("btnStep", field("lblStep", "txtStep", 1, 34))],
        ["btnGroupSerial btnCountInGroup btnLetters", "btnPairs btnMissing"],
        [("btnSumTo", field("lblSumTarget", "txtSumTarget", 1) + field("lblSumMax", "txtSumMax", 2, 34))],
        [("btnRunning",
          ticks("optRunSum", "optRunCount", "optRunRank", "optRunPrevious"),
          tick("chkRunPerGroup", 0, 2))],
        [("btnRound",
          ticks("optRoundRegular", "optRoundCeil", "optRoundFloor"),
          field("lblRoundDecimals", "txtRoundDecimals", 1, 34))],
    ],
    "pgDates": [
        [("btnParseDates", ticks("optDayFirst", "optMonthFirst"))],
        [("btnDateParts",
          ticks("chkPartYear", "chkPartMonth", "chkPartDay", "chkPartWeekday"),
          ticks("chkPartWeek", "chkPartQuarter"))],
        [("btnPeriodEdge",
          ticks("optEdgeStart", "optEdgeEnd") + field("lblEdgePeriod", "cboEdgePeriod", 2),
          field("lblWeekStart", "cboWeekStart", 2))],
        [("btnAge", ticks("optAgeToday", "optAgeNext") + field("lblAgeUnit", "cboAgeUnit", 2))],
        [("btnHijri", ticks("optToHijri", "optToGregorian"))],
    ],
    "pgLayout": [
        [("btnInsertBlanks",
          tick("optEveryRows", 0) + tick("optEveryColumns", 1) + tick("optAtChange", 2, 2),
          field("lblEveryN", "txtEveryN", 1, 34) + tick("chkShade", 2) + tick("chkFillRow", 3))],
        [("btnDeleteBlanks", ticks("optDeleteRows", "optDeleteColumns", "chkZeroBlank"))],
        [("btnFillBlanks", ticks("optFillDown", "optFillUp", "optFillRight", "optFillLeft"))],
        [("btnMark", ticks("optMarkWrapped", "optMarkMerged"))],
        ["btnFillFromLong"],
    ],
    "pgLookups": [
        ["btnIsMatch btnCompare"],
        [("btnFuzzy",
          field("lblFuzzyAlgorithm", "cboFuzzyAlgorithm", 1),
          field("lblFuzzyScore", "txtFuzzyScore", 1, 34) + field("lblFuzzyBest", "txtFuzzyBest", 2, 34),
          tick("chkFuzzySettings", 0) + tick("chkFuzzyEveryLetter", 1) + tick("chkFuzzyDropdown", 2, 2),
          tick("chkFuzzyShowScore", 0) + field("lblFuzzySeparator", "txtFuzzySeparator", 2, 34))],
        ["btnIndex btnBand"],
        [("btnFromTo",
          field("lblTableSheet", "cboTableSheet", 1) + field("lblTable", "cboTable", 2),
          field("lblNameColumn", "cboNameColumn", 1) + field("lblDataColumn", "cboDataColumn", 2),
          label("lblDirection", 0) + tick("optFromTable", 1) + tick("optToTable", 2),
          label("lblToMode", 0) + tick("optToReplace", 1) + tick("optToAdd", 2) + tick("optToSkip", 3),
          label("lblTextMode", 0) + tick("optTextJoin", 1) + tick("optTextReplace", 2),
          field("lblTextSeparator", "txtTextSeparator", 2, 34))],
        # a row of its own, so that it does not look like a part of From / to a table
        ["btnTransfer"],
    ],
}

# (module, text it holds exactly once, what comes in its place)
CHANGES = [
    (
        "frmAdvancedCopy",
        "' Numbers, Dates, Layout, Lookups), one button per tool with a grey note under\n"
        "' it, a full tooltip, and the tool's options beside it. The design is made by\n"
        "' build_form.py from form_layout.py; this is the code only.\n",
        "' Numbers, Dates, Layout, Lookups), one button per tool with its key and a short\n"
        "' grey note under it, a full tooltip, and the tool's options beside it. The places\n"
        "' on the grid, the keys and the notes come from tools/form_grid.py.\n",
    ),
    (
        "frmAdvancedCopy",
        "' C copy, U long list, V paste visible, Shift+V paste empty, 1 / 2 / 3 serials, O pairs, I is it in\n"
        "' the list, T similar names, D compare lists, S region, Shift+S column down,\n",
        "' every tool has the key shown under its button; S region, Shift+S column down,\n",
    ),
    (
        "frmAdvancedCopy",
        "'   * Copy into a table: several columns at once, by a key (frmTransfer, svcTransfer).\n",
        "'   * Copy into a table: several columns at once, by a key (frmTransfer, svcTransfer).\n"
        "'\n"
        "' CHANGED 2026-12-28 (asked by the user): one grid (form_grid.py)\n"
        "'   * The options of all the tools line up, and tools without options share a row.\n"
        "'   * Every button has a key, shown under it with a short note.\n"
        "'   * The size is remembered as GridWidth / GridHeight, so the window opens at the new size once.\n",
    ),
    ("frmAdvancedCopy", 'SavedNumber("CompactWidth"', 'SavedNumber("GridWidth"'),
    ("frmAdvancedCopy", 'SavedNumber("CompactHeight"', 'SavedNumber("GridHeight"'),
    ("frmAdvancedCopy", 'RememberNumber "CompactWidth"', 'RememberNumber "GridWidth"'),
    ("frmAdvancedCopy", 'RememberNumber "CompactHeight"', 'RememberNumber "GridHeight"'),
]


def key_line(button, key):
    """The line of HandleKey for a tool."""
    character = key[-1]
    pressed = f"pressed = vbKey{character}"

    if character.isdigit():
        pressed = f"({pressed} Or pressed = vbKeyNumpad{character})"

    return f"        Case {pressed} And Shift = {int(key.startswith('Shift+'))}: {button}_Click\n"


def set_keys(project):
    """All the tool lines of HandleKey, written anew from TOOLS."""
    code = project.VBComponents("frmAdvancedCopy").CodeModule
    text = code.Lines(1, code.CountOfLines).replace("\r\n", "\n")
    text = re.sub(r"(?mi)^ +Case .*pressed = vbKey.*: btn\w+_Click\n", "", text)
    start = "    Select Case True\n"

    if text.count(start) != 1:
        sys.exit("frmAdvancedCopy: the list of keys (Select Case True) was not found once")

    text = text.replace(start, start + "".join(key_line(button, key) for button, (key, _) in TOOLS.items()))
    code.DeleteLines(1, code.CountOfLines)
    code.AddFromString(text.replace("\n", "\r\n"))


class PageGrid:
    def __init__(self, page):
        self.page = page
        self.controls = {control.Name: control for control in page.Controls}
        self.order = []

        # written anew: an earlier run, or another script, can have left some
        for name in [name for name in self.controls if name.startswith(("sep", "note"))]:
            page.Controls.Remove(name)
            del self.controls[name]

    def place(self, name, left, top, width, height):
        if name not in self.controls:
            sys.exit(f"{self.page.Name} has no {name}")

        control = self.controls.pop(name)
        control.Left, control.Top, control.Width, control.Height = left, top, width, height
        self.order.append(control)

        return control

    def add_label(self, name, left, top, width, height):
        control = self.page.Controls.Add("Forms.Label.1", name, True)
        control.Left, control.Top, control.Width, control.Height = left, top, width, height
        self.order.append(control)

        return control

    def line(self, top, button):
        line = self.add_label("sep" + button[3:], TRACKS[0], top, RIGHT - TRACKS[0], 0.75)
        line.BackColor = 0xD8D8D8

    def tool(self, name, left, top):
        key, note_text = TOOLS[name]
        button = self.place(name, left, top, TRACK, BUTTON)

        # the key was in some captions; it is under the button now
        button.Caption = re.sub(r"\s*\[[^\]]*\]$", "", button.Caption)
        button.ControlTipText = re.sub(r"\s*Key [\w+]+\.$", "", button.ControlTipText) + f" Key {key}."

        note = self.add_label("note" + name[3:], left, top + BUTTON + 1, TRACK, NOTE)
        note.Caption = f"[{key}]  {note_text}"
        note.Font.Name, note.Font.Size = button.Font.Name, NOTE_SIZE
        note.ForeColor = GREY
        note.TextAlign = 2  # centred, as the button's caption
        note.WordWrap = False
        note.ControlTipText = button.ControlTipText

    def rows(self, rows, top):
        for index, row in enumerate(rows):
            for name, left, width, height, down in row:
                self.place(name, left, top + index * ROW + down, width, height)

        return top + len(rows) * ROW - 2

    def part(self, part, top):
        """Places one part of a band and gives its bottom."""
        if isinstance(part, str):
            for left, name in zip(TRACKS, part.split(), strict=False):
                self.tool(name, left, top)

            return top + NOTED

        if isinstance(part, tuple):
            self.tool(part[0], TRACKS[0], top)

            return max(top + NOTED, self.rows(part[1:], top))

        return self.rows(part, top)

    def band(self, parts, top):
        for index, part in enumerate(parts):
            top = self.part(part, top + (GAP if index else 0))

        return top

    def fill(self, bands):
        bottom = 0

        for index, parts in enumerate(bands):
            if index:
                self.line(bottom + GAP, first_button(parts))

            bottom = self.band(parts, bottom + (2 * GAP + 1 if index else 6))

        if self.controls:
            sys.exit(f"{self.page.Name}: no place in PAGES for {', '.join(self.controls)}")

        # Tab goes in reading order
        for index, control in enumerate(self.order):
            control.TabIndex = index

        return bottom


def first_button(parts):
    part = next(part for part in parts if not isinstance(part, list))

    return part[0] if isinstance(part, tuple) else part.split()[0]


def arrange(project):
    form = project.VBComponents("frmAdvancedCopy")
    designer = form.Designer
    tabs = designer.Controls("mpTabs")
    bottom = max(PageGrid(tabs.Pages(name)).fill(bands) for name, bands in PAGES.items())

    # 18 and 27: the borders and the tab strip, and the 6 that MeasureDesign adds
    wider = RIGHT + 18 - tabs.Width
    taller = bottom + 27 - tabs.Height

    for name in ("optArrowResize", "optArrowOffset", "lblKeys"):
        designer.Controls(name).Top += taller

    tabs.Width += wider
    tabs.Height += taller
    designer.Controls("lblKeys").Width += wider
    form.Properties("Width").Value += wider
    form.Properties("Height").Value += taller


def main():
    if "--publish" in sys.argv[1:]:
        return publish()

    TARGET.parent.mkdir(exist_ok=True)

    # so that a failed run leaves no older one for check.py to pass
    TARGET.unlink(missing_ok=True)

    with excel() as app, tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / PUBLISHED.name
        shutil.copyfile(PUBLISHED, work)
        book = app.Workbooks.Open(str(work))

        try:
            code = book.VBProject.VBComponents("frmAdvancedCopy").CodeModule

            if "GridWidth" not in code.Lines(1, code.CountOfLines):
                apply_changes(book.VBProject, CHANGES)

            set_keys(book.VBProject)
            arrange(book.VBProject)
            book.Save()

        finally:
            book.Close(False)

        shutil.copyfile(work, TARGET)

    print(f"Built {TARGET}")


if __name__ == "__main__":
    main()
