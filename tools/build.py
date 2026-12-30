"""Build build/<Title>.xlam from src/<name>/ and the shared modules: build.py <name> [--publish]"""

import json
import re
import shutil
import sys
import tempfile
from contextlib import contextmanager
from pathlib import Path

import pywintypes
import win32com.client

ROOT = Path(__file__).resolve().parent.parent
SHARED_SOURCE = ROOT / "addins" / "Advanced Copy.xlam"

# references: (GUID, major, minor)
ADDINS = {
    "path-picker": {
        "title": "Path Picker",
        "section": "PathPicker",
        "shared": ["coreAppState", "coreErrors", "coreMemory", "coreRange", "coreUndo"],
        "references": [],
    },
    "reconciler": {
        "title": "Reconciler",
        "section": "Reconciler",
        "shared": ["coreAppState", "coreErrors", "coreMemory", "coreRange", "coreText", "coreUndo"],
        "references": [],
    },
    "recipes": {
        "title": "Recipes",
        "section": "Recipes",
        "shared": [
            "coreAppState", "coreErrors", "coreMemory", "coreRange", "coreText", "coreUndo",
            "svcTextTools", "svcWords", "svcDates", "svcLayout",
        ],
        "references": [("{3F4DACA7-160D-11D2-A8E9-00104B365C9F}", 5, 5)],
    },
}

# the keys of a control in frmX.json; "default" depends on the control (see add_form)
PROPERTIES = {
    "caption": "Caption",
    "left": "Left",
    "top": "Top",
    "width": "Width",
    "height": "Height",
    "tip": "ControlTipText",
    "group": "GroupName",
}

STANDARD_MODULE, CLASS_MODULE, USER_FORM = 1, 2, 3
OPEN_XML_ADDIN = 55


@contextmanager
def excel():
    """An Excel of our own, with events off, quit at the end."""
    app = win32com.client.DispatchEx("Excel.Application")

    try:
        app.DisplayAlerts = False
        app.EnableEvents = False

        yield app

    finally:
        try:
            app.Quit()

        except (pywintypes.com_error, AttributeError):
            pass  # already ended (check.py's time limit)


def system_text(path):
    """The UTF-8 source file in the system code page, which is all the VBA editor holds."""
    text = path.read_text(encoding="utf-8-sig")

    # one character at a time: the mbcs codec does not say which one it could not encode
    for number, line in enumerate(text.split("\n"), 1):
        for character in line:
            try:
                character.encode("mbcs")

            except UnicodeEncodeError:
                sys.exit(f"{path}, line {number}: {character!r} is not in the system code page (use ChrW)")

    return text.replace("\n", "\r\n")


def export_shared(app, names, folder):
    copy = ROOT / "build" / "shared-source.xlam"
    shutil.copyfile(SHARED_SOURCE, copy)
    book = app.Workbooks.Open(str(copy), ReadOnly=True)
    files = []

    for name in names:
        component = book.VBProject.VBComponents(name)
        file = folder / (name + {STANDARD_MODULE: ".bas", CLASS_MODULE: ".cls"}[component.Type])
        component.Export(str(file))
        files.append(file)

    book.Close(False)
    copy.unlink()

    return files


def set_section(file, section):
    text = file.read_bytes().decode("mbcs")
    text, count = re.subn(r'(?m)^(Private Const SECTION_NAME As String = )"[^"]*"', rf'\1"{section}"', text)

    if count != 1:
        sys.exit(f"{file.name}: found {count} SECTION_NAME lines, expected 1")

    file.write_bytes(text.encode("mbcs"))


def set_code(component, path):
    module = component.CodeModule

    if module.CountOfLines:
        module.DeleteLines(1, module.CountOfLines)

    module.AddFromString(system_text(path))


def add_form(project, path):
    form = json.loads(path.read_text(encoding="utf-8-sig"))
    component = project.VBComponents.Add(USER_FORM)
    component.Name = path.stem

    for key in ("caption", "width", "height"):
        component.Properties(PROPERTIES[key]).Value = form[key]

    for spec in form["controls"]:
        kind = spec.pop("type")
        control = component.Designer.Controls.Add(f"Forms.{kind}.1", spec.pop("name"), True)

        for key, value in spec.items():
            if key == "default":
                setattr(control, "Default" if kind.lower() == "commandbutton" else "Value", value)

            else:
                setattr(control, PROPERTIES[key], value)

    set_code(component, path.with_suffix(".vba"))


def build(name):
    addin = ADDINS[name]
    source = ROOT / "src" / name
    target = ROOT / "build" / f"{addin['title']}.xlam"
    target.parent.mkdir(exist_ok=True)

    # so that a failed build leaves no older one for check.py to pass
    target.unlink(missing_ok=True)

    with excel() as app, tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        modules = export_shared(app, addin["shared"], tmp)

        for file in modules:
            if file.stem == "coreMemory":
                set_section(file, addin["section"])

        for path in sorted([*source.glob("*.bas"), *source.glob("*.cls")]):
            file = tmp / path.name
            file.write_bytes(system_text(path).encode("mbcs"))
            modules.append(file)

        book = app.Workbooks.Add()
        project = book.VBProject

        for file in modules:
            component = project.VBComponents.Import(str(file))

            if component.Name != file.stem:
                sys.exit(f"{file.name} was imported as {component.Name}: check its Attribute VB_Name line")

        for path in sorted(source.glob("frm*.json")):
            add_form(project, path)

        for reference in addin["references"]:
            project.References.AddFromGuid(*reference)

        set_code(project.VBComponents(book.CodeName or "ThisWorkbook"), source / "ThisWorkbook.vba")

        book.BuiltinDocumentProperties("Title").Value = addin["title"]

        # keeps the builder's user name out of the file's properties
        book.RemovePersonalInformation = True
        book.SaveAs(str(target), FileFormat=OPEN_XML_ADDIN)
        book.Close(False)

    return target


def main():
    args = sys.argv[1:]
    publish = "--publish" in args
    names = [arg for arg in args if arg != "--publish"]

    if len(names) != 1 or names[0] not in ADDINS:
        sys.exit(f"{__doc__}\nNames: {', '.join(ADDINS)}")

    target = build(names[0])

    if publish:
        target = shutil.copy(target, ROOT / "addins" / target.name)

    print(f"Built {target}")


if __name__ == "__main__":
    main()
