"""
SolidWorks Drawing Tools
Create 2D drawings from saved parts and assemblies: sheets, standard and
named model views, projected views, imported model dimensions, and notes.
Export to PDF/DXF/DWG goes through solidworks_save_document.

COM notes (NOT yet verified by live probe — written against the API help;
mark each item verified once test.py's "Drawing" category passes):
  - New drawing: ISldWorks::NewDocument(template, swDwgPaperSizes_e, 0, 0).
    A template that carries its own sheet format may ignore the paper size,
    so the tool reads the real size back from ISheet::GetProperties2, whose
    return is [paperSize, templateIn, scale1, scale2, firstAngle, width_m,
    height_m, sameCustomProp].
  - Views need the model SAVED to disk: Create3rdAngleViews2 /
    Create1stAngleViews2(path) -> bool, CreateDrawViewFromModelView3(path,
    "*Front", x_m, y_m, 0) -> IView. Positions are sheet coordinates in
    metres from the bottom-left corner.
  - View walk: IDrawingDoc::GetFirstView returns the SHEET itself; drawing
    views follow via IView::GetNextView. IView::GetOutline -> [xmin, ymin,
    xmax, ymax] in metres on the sheet. IView::Position is get/set.
  - Projected views: select the parent ("DRAWINGVIEW"), then
    IDrawingDoc::CreateUnfoldedViewAt3(x, y, 0, notAligned).
  - Model dimensions: IDrawingDoc::InsertModelAnnotations3(source, types,
    allViews, duplicateDims, hiddenFeatureDims, usePlacementInSketch).
    swInsertDimensionsMarkedForDrawing = 32768 (exposed as an override in
    case the bitmask needs adjusting).
  - Zero-argument members bind as properties under late binding: read them
    with com_prop(), never with obj.Member().
"""

import json
import logging
from pathlib import Path

import pythoncom
import win32com.client
from mcp.types import Tool

from .com_utils import com_prop
from .state_tracker import normalize_doc_key

logger = logging.getLogger(__name__)

# swDocumentTypes_e
DOC_PART, DOC_ASSEMBLY, DOC_DRAWING = 1, 2, 3

# swDwgPaperSizes_e
PAPER_SIZES = {
    "A": 0, "A_PORTRAIT": 1, "B": 2, "C": 3, "D": 4, "E": 5,
    "A4": 6, "A4_PORTRAIT": 7, "A3": 8, "A2": 9, "A1": 10, "A0": 11,
}
PAPER_SIZE_NAMES = {v: k for k, v in PAPER_SIZES.items()}
PAPER_SIZE_NAMES[12] = "USER_DEFINED"

# Named model views accepted by CreateDrawViewFromModelView3
MODEL_VIEWS = {
    "FRONT": "*Front", "BACK": "*Back", "LEFT": "*Left", "RIGHT": "*Right",
    "TOP": "*Top", "BOTTOM": "*Bottom",
    "ISOMETRIC": "*Isometric", "TRIMETRIC": "*Trimetric", "DIMETRIC": "*Dimetric",
}

# swImportModelItemsSource_e / swInsertAnnotation_e
IMPORT_FROM_ENTIRE_MODEL = 0
INSERT_DIMENSIONS_MARKED_FOR_DRAWING = 32768

LAYOUTS = ("NONE", "THREE_VIEW", "THREE_VIEW_ISO")

# Gap between a parent view's outline and a projected view, mm
DEFAULT_VIEW_GAP_MM = 25.0


def _m(mm_value) -> float:
    return float(mm_value) / 1000.0


def _mm(m_value) -> float:
    return round(float(m_value) * 1000.0, 3)


def _doc_type(doc) -> int:
    return int(com_prop(doc, "GetType"))


def _parse_scale(scale) -> float:
    """Accept 0.5, "0.5", "1:2" or "2:1"; return the decimal scale."""
    if isinstance(scale, (int, float)):
        value = float(scale)
    else:
        text = str(scale).strip()
        if ":" in text:
            num, den = text.split(":", 1)
            value = float(num) / float(den)
        else:
            value = float(text)
    if value <= 0:
        raise Exception(f"Scale must be positive, got {scale!r}")
    return value


class DrawingTools:
    """Drawing creation tools: sheets, views, dimensions and notes."""

    def __init__(self, connection, tracker=None):
        self.connection = connection
        self.tracker = tracker
        # The part/assembly that was active when the last drawing was created,
        # so "make a drawing of this part" works without restating the path.
        self._default_model_path = None

    def _json_result(self, result, **extra):
        d = {"result": result}
        d.update(extra)
        return json.dumps(d)

    # ------------------------------------------------------------------ #
    # Tool definitions
    # ------------------------------------------------------------------ #
    def get_tool_definitions(self) -> list[Tool]:
        model_prop = {
            "type": "string",
            "description": (
                "The SAVED part or assembly to show: an absolute path, a bare "
                "filename saved in the workspace (e.g. 'bracket'), or the title "
                "of an open document. Default: the part/assembly that was active "
                "when the drawing was created."
            ),
        }
        view_names = sorted(MODEL_VIEWS)
        return [
            Tool(
                name="solidworks_new_drawing",
                description=(
                    "Create a new drawing. Give `model` (or call this while the "
                    "saved part/assembly is the active document) and a `layout` to "
                    "place views in the same call: THREE_VIEW = front/top/right "
                    "standard views, THREE_VIEW_ISO adds an isometric (default when "
                    "a model is available), NONE = empty sheet. Set "
                    "insertDimensions=true to import the model's dimensions. Returns "
                    "the sheet size in mm and every view's name and outline, for "
                    "laying out further views. Export with solidworks_save_document "
                    "(.PDF/.DXF/.DWG), or save as .SLDDRW."
                ),
                inputSchema={
                    "type": "object",
                    "properties": {
                        "model": model_prop,
                        "layout": {
                            "type": "string", "enum": list(LAYOUTS),
                            "description": "Views to place (default THREE_VIEW_ISO when a model is available, else NONE)",
                        },
                        "sheetSize": {
                            "type": "string", "enum": list(PAPER_SIZES),
                            "description": "Paper size (default B). Ignored by templates that fix their own sheet format.",
                        },
                        "projection": {
                            "type": "string", "enum": ["THIRD_ANGLE", "FIRST_ANGLE"],
                            "description": "Projection for the standard views (default THIRD_ANGLE)",
                        },
                        "insertDimensions": {
                            "type": "boolean",
                            "description": "Import the model's dimensions into the views (default false)",
                        },
                        "template": {
                            "type": "string",
                            "description": "Drawing template (.drwdot) path. Default: SOLIDWORKS_DRAWING_TEMPLATE env var, then the SolidWorks default drawing template.",
                        },
                    },
                },
            ),
            Tool(
                name="solidworks_drawing_standard_views",
                description="Place the three standard orthographic views (front, top, right for third angle) of a saved model on the active drawing sheet. SolidWorks picks the positions and scale.",
                inputSchema={
                    "type": "object",
                    "properties": {
                        "model": model_prop,
                        "projection": {
                            "type": "string", "enum": ["THIRD_ANGLE", "FIRST_ANGLE"],
                            "description": "Default THIRD_ANGLE",
                        },
                    },
                },
            ),
            Tool(
                name="solidworks_drawing_add_view",
                description="Place one named model view (e.g. ISOMETRIC, FRONT) of a saved model at a position on the active sheet. Position is the view centre in mm from the sheet's bottom-left corner; use the sheet size from new_drawing / list_views to keep it on the sheet.",
                inputSchema={
                    "type": "object",
                    "properties": {
                        "model": model_prop,
                        "view": {"type": "string", "enum": view_names,
                                 "description": "Model view orientation (default ISOMETRIC)"},
                        "x": {"type": "number", "description": "View centre X on the sheet, mm"},
                        "y": {"type": "number", "description": "View centre Y on the sheet, mm"},
                        "scale": {"type": ["number", "string"],
                                  "description": "Optional view scale, e.g. 0.5 or '1:2' (default: sheet scale)"},
                    },
                    "required": ["x", "y"],
                },
            ),
            Tool(
                name="solidworks_drawing_projected_view",
                description="Project a new orthographic view from an existing view (e.g. a left view from the front view). It is placed beside the parent with a gap and stays aligned to it.",
                inputSchema={
                    "type": "object",
                    "properties": {
                        "parentView": {"type": "string", "description": "Name of the parent view, e.g. 'Drawing View1' (see list_views)"},
                        "direction": {"type": "string", "enum": ["LEFT", "RIGHT", "ABOVE", "BELOW"],
                                      "description": "Side of the parent to project to"},
                        "gap": {"type": "number", "description": f"Gap between the views, mm (default {DEFAULT_VIEW_GAP_MM:g})"},
                    },
                    "required": ["parentView", "direction"],
                },
            ),
            Tool(
                name="solidworks_drawing_list_views",
                description="List the active sheet's size and scale, and every drawing view with its name, orientation, model, scale, centre and outline (mm on the sheet). Use it to check the layout for overlaps or views running off the sheet.",
                inputSchema={"type": "object", "properties": {}},
            ),
            Tool(
                name="solidworks_drawing_edit_view",
                description="Move a drawing view and/or change its scale. Views aligned to a parent can only move along their alignment direction.",
                inputSchema={
                    "type": "object",
                    "properties": {
                        "view": {"type": "string", "description": "View name, e.g. 'Drawing View1'"},
                        "x": {"type": "number", "description": "New centre X, mm (give with y)"},
                        "y": {"type": "number", "description": "New centre Y, mm (give with x)"},
                        "scale": {"type": ["number", "string"], "description": "New scale, e.g. 0.5 or '1:2'"},
                    },
                    "required": ["view"],
                },
            ),
            Tool(
                name="solidworks_drawing_insert_dimensions",
                description="Import the model's dimensions (those marked for drawing, which includes sketch and feature dimensions by default) into the drawing views. Dimensions only exist if the model has them: add sketch dimensions with sketch_dimension when building parts you intend to detail.",
                inputSchema={
                    "type": "object",
                    "properties": {
                        "view": {"type": "string", "description": "Insert into this view only (default: all views)"},
                        "annotationTypes": {"type": "integer",
                                            "description": f"Advanced: swInsertAnnotation_e bitmask (default {INSERT_DIMENSIONS_MARKED_FOR_DRAWING} = dimensions marked for drawing)"},
                    },
                },
            ),
            Tool(
                name="solidworks_drawing_add_note",
                description="Add a text note to the active sheet at a position (mm from the bottom-left corner), e.g. general notes, finish or tolerance callouts.",
                inputSchema={
                    "type": "object",
                    "properties": {
                        "text": {"type": "string", "description": "Note text; use \\n for new lines"},
                        "x": {"type": "number", "description": "Note X on the sheet, mm"},
                        "y": {"type": "number", "description": "Note Y on the sheet, mm"},
                        "view": {"type": "string", "description": "Attach to this view instead of the sheet (optional)"},
                    },
                    "required": ["text", "x", "y"],
                },
            ),
        ]

    def execute(self, tool_name: str, args: dict) -> str:
        self.connection.ensure_connection()
        dispatch = {
            "solidworks_new_drawing": self.new_drawing,
            "solidworks_drawing_standard_views": self.standard_views,
            "solidworks_drawing_add_view": self.add_view,
            "solidworks_drawing_projected_view": self.projected_view,
            "solidworks_drawing_list_views": self.list_views,
            "solidworks_drawing_edit_view": self.edit_view,
            "solidworks_drawing_insert_dimensions": self.insert_dimensions,
            "solidworks_drawing_add_note": self.add_note,
        }
        handler = dispatch.get(tool_name)
        if not handler:
            raise Exception(f"Unknown drawing tool: {tool_name}")
        return handler(args or {})

    # ------------------------------------------------------------------ #
    # Helpers
    # ------------------------------------------------------------------ #
    def _drawing_doc(self):
        doc = self.connection.get_active_doc()
        if not doc:
            raise Exception("No active document. Create one with solidworks_new_drawing.")
        if _doc_type(doc) != DOC_DRAWING:
            raise Exception(
                f"The active document '{com_prop(doc, 'GetTitle')}' is not a drawing. "
                f"Create one with solidworks_new_drawing or activate an open drawing."
            )
        return doc

    def _resolve_model_path(self, model) -> str:
        """Find the saved .SLDPRT/.SLDASM file a view should show."""
        if not model:
            if self._default_model_path:
                return self._default_model_path
            raise Exception(
                "No model given. Pass `model` (path, workspace filename, or open "
                "document title), or create the drawing while the saved part is active."
            )
        raw = str(model).strip()
        path = Path(raw)
        if path.is_absolute() and path.exists():
            return str(path)

        from .document_manager import WORKSPACE_DIR
        candidates = [WORKSPACE_DIR / path] if path.suffix else [
            WORKSPACE_DIR / (raw + ".SLDPRT"), WORKSPACE_DIR / (raw + ".SLDASM")]
        for c in candidates:
            if c.exists():
                return str(c)

        # An open document's title
        target = normalize_doc_key(raw).lower()
        try:
            for d in com_prop(self.connection.app, "GetDocuments") or []:
                if normalize_doc_key(str(com_prop(d, "GetTitle"))).lower() == target:
                    doc_path = com_prop(d, "GetPathName")
                    if not doc_path:
                        raise Exception(
                            f"'{raw}' is open but has never been saved. Save it "
                            f"with solidworks_save_document first; drawings reference files on disk.")
                    return str(doc_path)
        except Exception as e:
            if "never been saved" in str(e):
                raise
            logger.warning(f"GetDocuments failed while resolving model '{raw}': {e}")

        raise Exception(f"Model not found: '{raw}'. Give an absolute path to a saved .SLDPRT/.SLDASM.")

    def _sheet_info(self, doc) -> dict:
        info = {}
        try:
            sheet = com_prop(doc, "GetCurrentSheet")
            info["name"] = str(com_prop(sheet, "GetName"))
            props = list(com_prop(sheet, "GetProperties2"))
            info.update({
                "size": PAPER_SIZE_NAMES.get(int(props[0]), str(int(props[0]))),
                "scale": f"{props[2]:g}:{props[3]:g}",
                "firstAngle": bool(props[4]),
                "widthMm": _mm(props[5]),
                "heightMm": _mm(props[6]),
            })
        except Exception as e:
            logger.warning(f"Could not read sheet properties: {e}")
        return info

    def _iter_views(self, doc):
        """Drawing views on the current sheet (skips the sheet pseudo-view)."""
        sheet_view = com_prop(doc, "GetFirstView")
        view = com_prop(sheet_view, "GetNextView") if sheet_view is not None else None
        guard = 0
        while view is not None and guard < 500:
            guard += 1
            yield view
            view = com_prop(view, "GetNextView")

    def _view_info(self, view) -> dict:
        info = {"name": str(com_prop(view, "Name"))}
        for key, member in (("orientation", "GetOrientationName"),
                            ("model", "GetReferencedModelName")):
            try:
                info[key] = str(com_prop(view, member) or "") or None
            except Exception:
                info[key] = None
        try:
            info["scale"] = round(float(com_prop(view, "ScaleDecimal")), 6)
        except Exception:
            pass
        try:
            pos = list(com_prop(view, "Position"))
            info["centerMm"] = {"x": _mm(pos[0]), "y": _mm(pos[1])}
        except Exception:
            pass
        try:
            ol = list(com_prop(view, "GetOutline"))
            info["outlineMm"] = {"xmin": _mm(ol[0]), "ymin": _mm(ol[1]),
                                 "xmax": _mm(ol[2]), "ymax": _mm(ol[3])}
        except Exception:
            pass
        return info

    def _find_view(self, doc, name: str):
        wanted = str(name).strip().lower()
        names = []
        for view in self._iter_views(doc):
            view_name = str(com_prop(view, "Name"))
            names.append(view_name)
            if view_name.lower() == wanted:
                return view
        raise Exception(f"No view named '{name}' on the active sheet. Views: {names or 'none'}")

    def _views_summary(self, doc) -> list:
        out = []
        for view in self._iter_views(doc):
            try:
                out.append(self._view_info(view))
            except Exception as e:
                logger.warning(f"Could not read a drawing view: {e}")
        return out

    def _layout_warnings(self, sheet: dict, views: list) -> list:
        """Flag views that run off the sheet or overlap — the commonest layout faults."""
        warnings = []
        w, h = sheet.get("widthMm"), sheet.get("heightMm")
        boxes = [(v["name"], v["outlineMm"]) for v in views if "outlineMm" in v]
        if w and h:
            for name, b in boxes:
                if b["xmin"] < 0 or b["ymin"] < 0 or b["xmax"] > w or b["ymax"] > h:
                    warnings.append(f"{name} extends past the {w:g} x {h:g} mm sheet")
        for i, (n1, a) in enumerate(boxes):
            for n2, b in boxes[i + 1:]:
                if a["xmin"] < b["xmax"] and b["xmin"] < a["xmax"] and \
                   a["ymin"] < b["ymax"] and b["ymin"] < a["ymax"]:
                    warnings.append(f"{n1} overlaps {n2}")
        return warnings

    def _select_view(self, doc, name: str):
        ok = doc.Extension.SelectByID2(
            name, "DRAWINGVIEW", 0, 0, 0, False, 0,
            win32com.client.VARIANT(pythoncom.VT_DISPATCH, None), 0)
        if not ok:
            raise Exception(f"Could not select view '{name}'")

    def _set_view_scale(self, view, scale) -> float:
        value = _parse_scale(scale)
        view.ScaleDecimal = value
        return value

    def _layout_result(self, doc, message: str, **extra) -> str:
        sheet = self._sheet_info(doc)
        views = self._views_summary(doc)
        payload = {"sheet": sheet, "views": views}
        warnings = self._layout_warnings(sheet, views)
        if warnings:
            payload["layoutWarnings"] = warnings
        payload.update(extra)
        return self._json_result(message, **payload)

    def _place_standard_views(self, doc, model_path: str, projection: str) -> None:
        method = "Create1stAngleViews2" if projection == "FIRST_ANGLE" else "Create3rdAngleViews2"
        if not getattr(doc, method)(model_path):
            raise Exception(
                f"{method} failed for {model_path}. Check the file opens in "
                f"SolidWorks and is a part or assembly.")

    def _insert_model_dimensions(self, doc, view_name=None, types=None) -> int:
        types = int(types) if types is not None else INSERT_DIMENSIONS_MARKED_FOR_DRAWING
        all_views = not view_name
        doc.ClearSelection2(True)
        if view_name:
            self._select_view(doc, view_name)
            try:
                doc.ActivateView(view_name)
            except Exception as e:
                logger.warning(f"ActivateView({view_name}) failed: {e}")
        annotations = doc.InsertModelAnnotations3(
            IMPORT_FROM_ENTIRE_MODEL, types, all_views, False, False, False)
        doc.ClearSelection2(True)
        try:
            com_prop(doc, "EditRebuild3")
        except Exception:
            pass
        try:
            return len(annotations or [])
        except TypeError:
            return 0

    # ------------------------------------------------------------------ #
    # Tool implementations
    # ------------------------------------------------------------------ #
    def new_drawing(self, args: dict) -> str:
        app = self.connection.app

        # Remember the active saved part/assembly as the default model.
        previous = self.connection.get_active_doc()
        if previous is not None and _doc_type(previous) in (DOC_PART, DOC_ASSEMBLY):
            prev_path = com_prop(previous, "GetPathName")
            if prev_path:
                self._default_model_path = str(prev_path)

        model_path = self._resolve_model_path(args["model"]) if args.get("model") else self._default_model_path
        if args.get("model"):
            self._default_model_path = model_path

        layout = (args.get("layout") or ("THREE_VIEW_ISO" if model_path else "NONE")).upper()
        if layout not in LAYOUTS:
            raise Exception(f"Unknown layout '{layout}'. Use one of {', '.join(LAYOUTS)}.")
        if layout != "NONE" and not model_path:
            raise Exception(
                "A view layout needs a saved model. Pass `model`, or use layout=NONE "
                "for an empty sheet.")

        size_name = (args.get("sheetSize") or "B").upper()
        if size_name not in PAPER_SIZES:
            raise Exception(f"Unknown sheetSize '{size_name}'. Use one of {', '.join(PAPER_SIZES)}.")

        template = args.get("template") or self.connection.find_drawing_template()
        if not template:
            raise Exception(
                "No drawing template found. Pass `template`, set the "
                "SOLIDWORKS_DRAWING_TEMPLATE environment variable, or set a default "
                "drawing template in SolidWorks (Tools > Options > Default Templates).")

        doc = app.NewDocument(template, PAPER_SIZES[size_name], 0, 0)
        if not doc:
            raise Exception(f"Failed to create a drawing from template {template}")
        title = str(com_prop(doc, "GetTitle"))
        if self.tracker:
            self.tracker.new_document(title, "drawing")
        logger.info(f"New drawing {title} from {template} ({size_name})")

        dims_inserted = None
        if layout != "NONE":
            projection = (args.get("projection") or "THIRD_ANGLE").upper()
            self._place_standard_views(doc, model_path, projection)
            if layout == "THREE_VIEW_ISO":
                self._add_iso_in_free_corner(doc, model_path)
            if args.get("insertDimensions"):
                dims_inserted = self._insert_model_dimensions(doc)

        extra = {"title": title, "type": "drawing", "template": template,
                 "layout": layout, "model": model_path}
        if dims_inserted is not None:
            extra["dimensionsInserted"] = dims_inserted
        return self._layout_result(doc, f"✓ New drawing created: {title}", **extra)

    def _add_iso_in_free_corner(self, doc, model_path: str):
        """Put an isometric view in the upper-right quadrant, which third-angle
        layouts leave empty (front bottom-left, top above, right beside)."""
        sheet = self._sheet_info(doc)
        w, h = sheet.get("widthMm"), sheet.get("heightMm")
        if not (w and h):
            logger.warning("Sheet size unknown; skipping isometric view")
            return
        view = doc.CreateDrawViewFromModelView3(model_path, MODEL_VIEWS["ISOMETRIC"], _m(w * 0.75), _m(h * 0.68), 0)
        if view is None:
            logger.warning("Isometric view creation returned None")

    def standard_views(self, args: dict) -> str:
        doc = self._drawing_doc()
        model_path = self._resolve_model_path(args.get("model"))
        projection = (args.get("projection") or "THIRD_ANGLE").upper()
        self._place_standard_views(doc, model_path, projection)
        return self._layout_result(doc, f"✓ Standard {projection.lower().replace('_', ' ')} views placed",
                                   model=model_path)

    def add_view(self, args: dict) -> str:
        doc = self._drawing_doc()
        model_path = self._resolve_model_path(args.get("model"))
        orient = (args.get("view") or "ISOMETRIC").upper()
        if orient not in MODEL_VIEWS:
            raise Exception(f"Unknown view '{orient}'. Use one of {', '.join(sorted(MODEL_VIEWS))}.")
        view = doc.CreateDrawViewFromModelView3(model_path, MODEL_VIEWS[orient], _m(args["x"]), _m(args["y"]), 0)
        if view is None:
            raise Exception(f"Could not create the {orient} view of {model_path}")
        if args.get("scale") is not None:
            self._set_view_scale(view, args["scale"])
            com_prop(doc, "EditRebuild3")
        name = str(com_prop(view, "Name"))
        return self._layout_result(doc, f"✓ Added {orient.lower()} view '{name}'", id=name, type="drawing_view")

    def projected_view(self, args: dict) -> str:
        doc = self._drawing_doc()
        parent = self._find_view(doc, args["parentView"])
        info = self._view_info(parent)
        box = info.get("outlineMm")
        if not box:
            raise Exception(f"Could not read the outline of view '{info['name']}'")
        gap = float(args.get("gap", DEFAULT_VIEW_GAP_MM))
        cx, cy = (box["xmin"] + box["xmax"]) / 2, (box["ymin"] + box["ymax"]) / 2
        half_w, half_h = (box["xmax"] - box["xmin"]) / 2, (box["ymax"] - box["ymin"]) / 2
        direction = args["direction"].upper()
        # The projected view's own size is unknown until it exists; use the
        # parent's size as the estimate and let list_views report the result.
        target = {
            "LEFT": (box["xmin"] - gap - half_w, cy),
            "RIGHT": (box["xmax"] + gap + half_w, cy),
            "ABOVE": (cx, box["ymax"] + gap + half_h),
            "BELOW": (cx, box["ymin"] - gap - half_h),
        }.get(direction)
        if target is None:
            raise Exception("direction must be LEFT, RIGHT, ABOVE or BELOW")

        doc.ClearSelection2(True)
        self._select_view(doc, info["name"])
        view = doc.CreateUnfoldedViewAt3(_m(target[0]), _m(target[1]), 0, False)
        doc.ClearSelection2(True)
        if view is None:
            raise Exception(f"Projected view from '{info['name']}' failed")
        name = str(com_prop(view, "Name"))
        return self._layout_result(doc, f"✓ Projected view '{name}' {direction.lower()} of '{info['name']}'",
                                   id=name, type="drawing_view")

    def list_views(self, args: dict) -> str:
        doc = self._drawing_doc()
        return self._layout_result(doc, f"✓ Sheet layout of {com_prop(doc, 'GetTitle')}")

    def edit_view(self, args: dict) -> str:
        doc = self._drawing_doc()
        view = self._find_view(doc, args["view"])
        changed = []
        if args.get("scale") is not None:
            value = self._set_view_scale(view, args["scale"])
            changed.append(f"scale {value:g}")
        if args.get("x") is not None or args.get("y") is not None:
            if args.get("x") is None or args.get("y") is None:
                raise Exception("Give both x and y to move a view")
            pos = (_m(args["x"]), _m(args["y"]))
            try:
                view.Position = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, pos)
            except Exception:
                view.Position = pos
            changed.append(f"moved to ({args['x']:g}, {args['y']:g}) mm")
        if not changed:
            raise Exception("Nothing to change: give x and y, and/or scale")
        com_prop(doc, "EditRebuild3")
        return self._layout_result(doc, f"✓ View '{args['view']}': {', '.join(changed)}")

    def insert_dimensions(self, args: dict) -> str:
        doc = self._drawing_doc()
        count = self._insert_model_dimensions(doc, args.get("view"), args.get("annotationTypes"))
        message = f"✓ Inserted {count} model dimension(s)"
        hint = None
        if count == 0:
            hint = ("No dimensions came across. The model may have none marked for "
                    "drawing (sketches drawn without sketch_dimension carry no "
                    "dimensions), or they are already in the drawing.")
        result = self._layout_result(doc, message, dimensionsInserted=count)
        if hint:
            data = json.loads(result)
            data["hint"] = hint
            result = json.dumps(data)
        return result

    def add_note(self, args: dict) -> str:
        doc = self._drawing_doc()
        doc.ClearSelection2(True)
        if args.get("view"):
            view = self._find_view(doc, args["view"])
            doc.ActivateView(str(com_prop(view, "Name")))
        else:
            try:
                com_prop(doc, "EditSheet")
            except Exception as e:
                logger.warning(f"EditSheet failed: {e}")
        text = str(args["text"]).replace("\\n", "\n")
        note = doc.InsertNote(text)
        if note is None:
            raise Exception("InsertNote returned None")
        ann = com_prop(note, "GetAnnotation")
        x, y = _m(args["x"]), _m(args["y"])
        try:
            ok = ann.SetPosition2(x, y, 0)
        except Exception:
            ok = ann.SetPosition(x, y, 0)
        doc.ClearSelection2(True)
        com_prop(doc, "GraphicsRedraw2")
        name = str(com_prop(note, "GetName"))
        result = {"result": f"✓ Note '{name}' added", "id": name, "type": "note",
                  "positionMm": {"x": args["x"], "y": args["y"]}}
        if not ok:
            result["warning"] = "SolidWorks did not confirm the note position; check it with a screenshot or PDF export."
        return json.dumps(result)
