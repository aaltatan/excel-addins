"""Put the window of "Copy into a table" into build/Advanced Copy.xlam, from addins/ and src/advanced-copy/.

Its button on the Lookups tab is already in addins/, where form_grid.py gives it its place and key.

copy_into_table.py             builds it, for check.py advanced-copy
copy_into_table.py --publish   moves the built (and checked) file to addins/
"""

import shutil
import sys
import tempfile
from pathlib import Path

from build import ROOT, add_form, excel, system_text
from similar_names import PUBLISHED, TARGET, publish

SOURCE = ROOT / "src" / "advanced-copy"

MODULES = ("svcTransfer.bas", "clsTransferRow.cls")
FORM = "frmTransfer.json"


def import_module(project, path, folder):
    file = Path(folder) / path.name
    file.write_bytes(system_text(path).encode("mbcs"))

    if project.VBComponents.Import(str(file)).Name != path.stem:
        sys.exit(f"{PUBLISHED.name} already holds {path.stem}")


def remove_older(project, names=(*MODULES, FORM)):
    """The parts of an earlier build of this tool; it can have been without some of them."""
    ours = [Path(name).stem for name in names]

    for component in list(project.VBComponents):
        if component.Name in ours:
            # the name stays taken until the file is saved
            component.Name += "Old"
            project.VBComponents.Remove(component)


def add_window(project):
    add_form(project, SOURCE / FORM)
    like = project.VBComponents("frmAdvancedCopy").Designer.Controls("mpTabs").Pages("pgLookups").Controls("btnFromTo")

    for control in project.VBComponents("frmTransfer").Designer.Controls:
        control.Font.Name, control.Font.Size = like.Font.Name, like.Font.Size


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
            remove_older(book.VBProject)

            for name in MODULES:
                import_module(book.VBProject, SOURCE / name, tmp)

            add_window(book.VBProject)
            book.Save()

        finally:
            book.Close(False)

        shutil.copyfile(work, TARGET)

    print(f"Built {TARGET}")


if __name__ == "__main__":
    main()
