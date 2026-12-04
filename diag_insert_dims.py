"""
Find which way of calling InsertModelAnnotations3 imports dimensions on this
SolidWorks install. Builds a test cube, then for each variant makes a fresh
3-view drawing, tries the call, counts the dimensions that appear, and closes
the drawing without saving.

Run from the repo folder with SolidWorks open (save your work first):
    .venv\\Scripts\\python.exe scripts\\diag_insert_dims.py
"""

import json
import os
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import pythoncom  # noqa: E402
import win32com.client  # noqa: E402

pythoncom.CoInitialize()

from solidworks.com_utils import com_prop  # noqa: E402
from test import create_mcp_server, mcp_build_and_save_box  # noqa: E402

MARKED = 32768        # swInsertDimensionsMarkedForDrawing (confirmed from swconst.tlb)
ALL_DIMS = 8          # swInsertDimensions
NOTHING = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)


def view_names(drw_tools, doc):
    return [str(com_prop(v, "Name")) for v in drw_tools._iter_views(doc)]


def count_report(drw_tools, doc):
    """Count dimensions per view two ways, so a broken counter can't hide a success."""
    per_view, total = [], 0
    for v in drw_tools._iter_views(doc):
        name = str(com_prop(v, "Name"))
        try:
            n_count = int(com_prop(v, "GetDisplayDimensionCount"))
        except Exception as e:  # noqa: BLE001
            n_count = f"err: {type(e).__name__}"
        walked = 0
        try:
            dd = com_prop(v, "GetFirstDisplayDimension5")
            while dd is not None and walked < 1000:
                walked += 1
                dd = com_prop(dd, "GetNext5")
        except Exception as e:  # noqa: BLE001
            walked = f"err: {type(e).__name__}"
        per_view.append(f"{name}: count={n_count} walk={walked}")
        total += max([x for x in (walked, n_count) if isinstance(x, int)] or [0])
    return total, per_view


def select_view(doc, name, append=False):
    return doc.Extension.SelectByID2(name, "DRAWINGVIEW", 0, 0, 0, append, 0, NOTHING, 0)


def call(doc, option, mask, all_views, dup=False, hidden=False, placement=False):
    r = doc.InsertModelAnnotations3(option, mask, all_views, dup, hidden, placement)
    try:
        return len(r or [])
    except TypeError:
        return repr(r)


# Each variant: (label, function(doc, names) -> what the call returned)
VARIANTS = [
    ("A  all views, marked dims (current code)",
     lambda doc, names: call(doc, 0, MARKED, True)),
    ("B  all views, swInsertDimensions (8)",
     lambda doc, names: call(doc, 0, ALL_DIMS, True)),
    ("C  all views, marked | 8",
     lambda doc, names: call(doc, 0, MARKED | ALL_DIMS, True)),
    ("D  all views, marked, after ForceRebuild3",
     lambda doc, names: (doc.ForceRebuild3(False), call(doc, 0, MARKED, True))[1]),
    ("E  all views selected first, AllViews=True",
     lambda doc, names: ([select_view(doc, n, i > 0) for i, n in enumerate(names)],
                         call(doc, 0, MARKED, True))[1]),
    ("F  each view selected, AllViews=False",
     lambda doc, names: [(doc.ClearSelection2(True), select_view(doc, n),
                          call(doc, 0, MARKED, False))[2] for n in names]),
    ("G  each view activated + selected, AllViews=False",
     lambda doc, names: [(doc.ClearSelection2(True), doc.ActivateView(n), select_view(doc, n),
                          call(doc, 0, MARKED, False))[3] for n in names]),
    ("H  all views, marked, duplicates+hidden allowed",
     lambda doc, names: call(doc, 0, MARKED, True, dup=True, hidden=True)),
    ("I  all views, marked, use sketch placement",
     lambda doc, names: call(doc, 0, MARKED, True, placement=True)),
]


def open_docs(app):
    out = []
    for d in com_prop(app, "GetDocuments") or []:
        try:
            out.append(f"{com_prop(d, 'GetTitle')} [{os.path.basename(str(com_prop(d, 'GetPathName') or '')) or 'unsaved'}]")
        except Exception:  # noqa: BLE001
            out.append("?")
    return out


def is_open(app, title):
    for d in com_prop(app, "GetDocuments") or []:
        try:
            if str(com_prop(d, "GetTitle")) == title:
                return True
        except Exception:  # noqa: BLE001
            pass
    return False


def close_doc(app, doc_or_title):
    """Close a document by object or title; report what CloseDoc did."""
    if isinstance(doc_or_title, str):
        title = doc_or_title
    else:
        try:
            title = str(com_prop(doc_or_title, "GetTitle"))
        except Exception as e:  # noqa: BLE001
            return f"document object no longer usable ({type(e).__name__})"
    if not is_open(app, title):
        return f"{title!r} was already closed"
    try:
        app.CloseDoc(title)
    except Exception as e:  # noqa: BLE001
        return f"CloseDoc({title!r}) raised {e}"
    still_open = is_open(app, title)
    return f"CloseDoc({title!r}) -> {'STILL OPEN' if still_open else 'closed'}"


def new_cube(server, tag):
    path = os.path.join(tempfile.gettempdir(), f"swmcp_diag_{tag}")
    saved = mcp_build_and_save_box(server, path, 50)
    return saved, server.connection.get_active_doc()


def main():
    server = create_mcp_server()
    server.connection.ensure_connection()
    app = server.connection.app
    drw = server.drawing
    print(f"SolidWorks {com_prop(app, 'RevisionNumber')}\n")
    made_files = []

    # ---- Part 1: dimension-import variants, each on its own fresh cube ----
    working = []
    for i, (label, fn) in enumerate(VARIANTS):
        drawing_title, part_title = None, None
        try:
            cube, part_doc = new_cube(server, f"v{i}")
            part_title = str(com_prop(part_doc, "GetTitle"))
            made_files.append(cube)
            r = json.loads(drw.execute("solidworks_new_drawing",
                                       {"model": cube, "layout": "THREE_VIEW", "sheetSize": "B"}))
            drawing_doc = server.connection.get_active_doc()
            drawing_title = str(com_prop(drawing_doc, "GetTitle"))
            names = view_names(drw, drawing_doc)
            returned = fn(drawing_doc, names)
            drawing_doc.ClearSelection2(True)
            try:
                com_prop(drawing_doc, "EditRebuild3")
            except Exception:  # noqa: BLE001
                pass
            total, per_view = count_report(drw, drawing_doc)
            print(f"{label}\n   -> {'INSERTED' if total else 'nothing'}: {total} dims; call returned {returned}"
                  f"; views via {r.get('standardViewsMethod')}")
            print("      " + " | ".join(per_view))
            if total:
                working.append(label)
        except Exception as e:  # noqa: BLE001
            print(f"{label}\n   -> ERROR {type(e).__name__}: {e}")
        finally:
            if drawing_title:
                result = close_doc(app, drawing_title)
                if i == 0:
                    print(f"   (close drawing: {result}; part {part_title!r} still open afterwards: "
                          f"{is_open(app, part_title) if part_title else '?'})")
            if part_title:
                close_doc(app, part_title)
    print("\nVariants that imported dimensions:", working or "none")

    # ---- Part 2: why does a second drawing of the same model fail? ----
    print("\n---- Second drawing of the same model ----")
    cube, part_doc = new_cube(server, "redraw")
    part_title = str(com_prop(part_doc, "GetTitle"))
    made_files.append(cube)
    for attempt in (1, 2, 3):
        try:
            print(f"Attempt {attempt}: open docs before = {open_docs(app)}")
            drawing_doc = app.NewDocument(server.connection.find_drawing_template(), 2, 0, 0)
            drawing_title = str(com_prop(drawing_doc, "GetTitle"))
            ok3 = drawing_doc.Create3rdAngleViews2(cube)
            view = drawing_doc.CreateDrawViewFromModelView3(cube, "*Front", 0.1, 0.1, 0)
            print(f"   Create3rdAngleViews2 -> {ok3}; CreateDrawViewFromModelView3 -> "
                  f"{'view' if view is not None else 'None'}")
            print(f"   {close_doc(app, drawing_title)}; open docs after = {open_docs(app)}")
            if attempt == 2:
                print(f"   closing the part too: {close_doc(app, part_title)}")
        except Exception as e:  # noqa: BLE001
            print(f"   ERROR {type(e).__name__}: {e}")

    for f in made_files:
        try:
            for d in com_prop(app, "GetDocuments") or []:
                if str(com_prop(d, "GetPathName")).lower() == f.lower():
                    app.CloseDoc(str(com_prop(d, "GetTitle")))
            os.remove(f)
        except Exception:  # noqa: BLE001
            pass
    print("\nDone. Paste everything above into the chat.")


if __name__ == "__main__":
    main()
