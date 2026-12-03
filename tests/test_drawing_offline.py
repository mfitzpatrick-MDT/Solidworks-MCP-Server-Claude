"""
Offline checks for solidworks/drawing.py against a fake SolidWorks object model.

These cover the logic AROUND the COM calls — model-path resolution, layout
choice, sheet/view read-back, projected-view placement, layout warnings,
argument validation — and run anywhere, without SolidWorks:

    python tests/test_drawing_offline.py      (or: pytest tests/test_drawing_offline.py)

They do NOT prove the COM calls themselves work; the "Drawing" category in
test.py does that against a live SolidWorks.
"""

import json
import sys
import tempfile
import types
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

# pywin32 is Windows-only; stub the two names drawing.py touches elsewhere.
try:
    import pythoncom  # noqa: F401
    import win32com.client  # noqa: F401
except ImportError:
    pc = types.ModuleType("pythoncom")
    pc.VT_BYREF, pc.VT_I4, pc.VT_DISPATCH, pc.VT_R8, pc.VT_ARRAY, pc.VT_BOOL = 0x4000, 3, 9, 5, 0x2000, 11
    w32 = types.ModuleType("win32com")
    w32c = types.ModuleType("win32com.client")

    class VARIANT:
        def __init__(self, vt, value):
            self.varianttype, self.value = vt, value

    w32c.VARIANT = VARIANT
    w32.client = w32c
    sys.modules.update({"pythoncom": pc, "win32com": w32, "win32com.client": w32c})

from solidworks import drawing as D  # noqa: E402
from solidworks.state_tracker import StateTracker  # noqa: E402


# --------------------------------------------------------------------------- #
# Fake SolidWorks object model (zero-arg members are plain attributes, as
# win32com late binding presents most of them)
# --------------------------------------------------------------------------- #
class FakeView:
    def __init__(self, name, orient, model, center_mm, size_mm=(80, 60), scale=0.5):
        self.Name = name
        self.GetOrientationName = orient
        self.GetReferencedModelName = model
        self.ScaleDecimal = scale
        self._c, self._s = center_mm, size_mm
        self.GetNextView = None

    @property
    def Position(self):
        return (self._c[0] / 1000, self._c[1] / 1000)

    @Position.setter
    def Position(self, value):
        vals = getattr(value, "value", value)
        self._c = (vals[0] * 1000, vals[1] * 1000)

    @property
    def GetOutline(self):
        (cx, cy), (w, h) = self._c, self._s
        return ((cx - w / 2) / 1000, (cy - h / 2) / 1000, (cx + w / 2) / 1000, (cy + h / 2) / 1000)


class FakeSheet:
    GetName = "Sheet1"

    def __init__(self, size_code, w_mm, h_mm):
        self.GetProperties2 = (size_code, 12, 1, 2, 0, w_mm / 1000, h_mm / 1000, 1)


class FakeExtension:
    def __init__(self, doc):
        self.doc = doc

    def SelectByID2(self, name, kind, *rest):
        self.doc.selected = (name, kind)
        return any(v.Name == name for v in self.doc.views)


class FakeDrawing:
    GetType = D.DOC_DRAWING

    def __init__(self, title, size_code, w_mm, h_mm):
        self.GetTitle = title
        self.GetCurrentSheet = FakeSheet(size_code, w_mm, h_mm)
        self.Extension = FakeExtension(self)
        self.views, self.selected, self.calls = [], None, []
        self.EditRebuild3 = True

    def _relink(self):
        for a, b in zip(self.views, self.views[1:] + [None]):
            a.GetNextView = b

    @property
    def GetFirstView(self):
        sheet_view = FakeView("Sheet1", "", "", (0, 0))
        sheet_view.GetNextView = self.views[0] if self.views else None
        return sheet_view

    def _add(self, orient, model, center, size=(80, 60)):
        v = FakeView(f"Drawing View{len(self.views) + 1}", orient, model, center, size)
        self.views.append(v)
        self._relink()
        return v

    def Create3rdAngleViews2(self, path):
        self.calls.append(("3rd", path))
        self._add("*Front", path, (100, 80))
        self._add("*Top", path, (100, 170))
        self._add("*Right", path, (210, 80))
        return True

    def Create1stAngleViews2(self, path):
        self.calls.append(("1st", path))
        return self.Create3rdAngleViews2(path)

    def CreateDrawViewFromModelView3(self, path, orient, x, y, z):
        self.calls.append(("view", orient, round(x * 1000, 3), round(y * 1000, 3)))
        return self._add(orient, path, (x * 1000, y * 1000))

    def CreateUnfoldedViewAt3(self, x, y, z, not_aligned):
        self.calls.append(("unfold", self.selected, round(x * 1000, 3), round(y * 1000, 3)))
        return self._add("", self.views[0].GetReferencedModelName, (x * 1000, y * 1000))

    def InsertModelAnnotations3(self, source, types_, all_views, *rest):
        self.calls.append(("dims", types_, all_views))
        return ("a1", "a2", "a3")

    def ClearSelection2(self, _):
        self.selected = None

    def ActivateView(self, name):
        self.calls.append(("activate", name))
        return True


class FakePart:
    GetType = D.DOC_PART

    def __init__(self, title, path):
        self.GetTitle, self.GetPathName = title, path


class FakeApp:
    def __init__(self):
        self.ActiveDoc, self.docs, self.new_calls = None, [], []

    @property
    def GetDocuments(self):
        return tuple(self.docs)

    def NewDocument(self, template, paper, w, h):
        self.new_calls.append((template, paper))
        sizes = {2: (431.8, 279.4), 8: (420, 297)}
        dw, dh = sizes.get(paper, (279.4, 215.9))
        doc = FakeDrawing(f"Draw{len(self.new_calls)}", paper, dw, dh)
        self.docs.append(doc)
        self.ActiveDoc = doc
        return doc


class FakeConnection:
    def __init__(self, app):
        self.app = app

    def ensure_connection(self):
        pass

    def get_active_doc(self):
        return self.app.ActiveDoc

    def find_drawing_template(self):
        return r"C:\templates\Drawing.drwdot"


def _setup():
    tmp = Path(tempfile.mkdtemp())
    part_file = tmp / "plate.SLDPRT"
    part_file.write_text("x")
    app = FakeApp()
    part = FakePart("plate", str(part_file))
    app.docs.append(part)
    app.ActiveDoc = part
    tools = D.DrawingTools(FakeConnection(app), StateTracker())
    return app, tools, part_file


def _call(tools, name, args=None):
    return json.loads(tools.execute(name, args or {}))


# --------------------------------------------------------------------------- #
# Tests
# --------------------------------------------------------------------------- #
def test_new_drawing_uses_active_part_and_default_layout():
    app, tools, part_file = _setup()
    r = _call(tools, "solidworks_new_drawing", {"sheetSize": "B", "insertDimensions": True})
    doc = app.ActiveDoc
    assert r["model"] == str(part_file)
    assert r["layout"] == "THREE_VIEW_ISO"
    assert app.new_calls == [(r"C:\templates\Drawing.drwdot", D.PAPER_SIZES["B"])]
    assert ("3rd", str(part_file)) in doc.calls
    iso = [c for c in doc.calls if c[0] == "view"][0]
    assert iso[1] == "*Isometric" and iso[2] == round(431.8 * 0.75, 3)
    assert r["sheet"]["size"] == "B" and r["sheet"]["widthMm"] == 431.8 and r["sheet"]["scale"] == "1:2"
    assert len(r["views"]) == 4 and r["dimensionsInserted"] == 3
    assert ("dims", D.INSERT_DIMENSIONS_MARKED_FOR_DRAWING, True) in doc.calls


def test_new_drawing_empty_sheet_without_model():
    app, tools, _ = _setup()
    app.ActiveDoc = None
    r = _call(tools, "solidworks_new_drawing", {"sheetSize": "A3"})
    assert r["layout"] == "NONE" and r["views"] == [] and r["sheet"]["size"] == "A3"


def test_layout_without_model_is_rejected():
    app, tools, _ = _setup()
    app.ActiveDoc = None
    try:
        tools.execute("solidworks_new_drawing", {"layout": "THREE_VIEW"})
    except Exception as e:
        assert "saved model" in str(e)
    else:
        raise AssertionError("expected an error")


def test_model_resolved_by_open_title_and_unsaved_rejected():
    app, tools, part_file = _setup()
    assert tools._resolve_model_path("plate") == str(part_file)
    app.docs.append(FakePart("Part7", ""))
    try:
        tools._resolve_model_path("Part7")
    except Exception as e:
        assert "never been saved" in str(e)
    else:
        raise AssertionError("expected an error")


def test_projected_view_placed_beside_parent():
    app, tools, _ = _setup()
    _call(tools, "solidworks_new_drawing", {"layout": "THREE_VIEW"})
    doc = app.ActiveDoc
    _call(tools, "solidworks_drawing_projected_view",
          {"parentView": "Drawing View1", "direction": "LEFT", "gap": 20})
    unfold = [c for c in doc.calls if c[0] == "unfold"][0]
    # parent centre (100, 80), 80 wide: xmin 60 -> 60 - 20 - 40 = 0
    assert unfold == ("unfold", ("Drawing View1", "DRAWINGVIEW"), 0.0, 80.0)


def test_layout_warnings_flag_overlap_and_off_sheet():
    app, tools, _ = _setup()
    _call(tools, "solidworks_new_drawing", {"layout": "NONE", "model": "plate"})
    r = _call(tools, "solidworks_drawing_add_view", {"view": "FRONT", "x": 20, "y": 100})
    assert any("extends past" in w for w in r["layoutWarnings"])
    r = _call(tools, "solidworks_drawing_add_view", {"view": "TOP", "x": 40, "y": 110})
    assert any("overlaps" in w for w in r["layoutWarnings"])


def test_edit_view_moves_and_scales():
    app, tools, _ = _setup()
    _call(tools, "solidworks_new_drawing", {"layout": "THREE_VIEW"})
    r = _call(tools, "solidworks_drawing_edit_view", {"view": "drawing view2", "x": 150, "y": 200, "scale": "1:4"})
    v = [v for v in r["views"] if v["name"] == "Drawing View2"][0]
    assert v["centerMm"] == {"x": 150.0, "y": 200.0} and v["scale"] == 0.25


def test_bad_inputs_give_clear_errors():
    app, tools, _ = _setup()
    _call(tools, "solidworks_new_drawing", {"layout": "THREE_VIEW"})
    for name, args, text in [
        ("solidworks_drawing_edit_view", {"view": "Nope", "x": 1, "y": 1}, "No view named"),
        ("solidworks_drawing_edit_view", {"view": "Drawing View1", "x": 1}, "both x and y"),
        ("solidworks_drawing_add_view", {"view": "SIDEWAYS", "x": 1, "y": 1}, "Unknown view"),
        ("solidworks_new_drawing", {"sheetSize": "Z9"}, "Unknown sheetSize"),
    ]:
        try:
            tools.execute(name, args)
        except Exception as e:
            assert text in str(e), (name, str(e))
        else:
            raise AssertionError(f"{name} should fail")


def test_parse_scale():
    assert D._parse_scale("1:2") == 0.5 and D._parse_scale(2) == 2.0 and D._parse_scale("0.25") == 0.25


if __name__ == "__main__":
    failures = 0
    for name, fn in list(globals().items()):
        if name.startswith("test_") and callable(fn):
            try:
                fn()
                print(f"  ✓ {name}")
            except Exception as e:  # noqa: BLE001
                failures += 1
                print(f"  ✗ {name}: {e!r}")
    sys.exit(1 if failures else 0)
