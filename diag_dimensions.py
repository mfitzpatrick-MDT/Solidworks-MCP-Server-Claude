"""
Diagnose why model dimensions don't import into drawings.

Run from the repo folder with SolidWorks open (it creates and closes a test cube):
    .venv\\Scripts\\python.exe scripts\\diag_dimensions.py

Prints:
  1. Every swInsertAnnotation_e value from the installed swconst.tlb
  2. Whether each dimension of a freshly built cube is "marked for drawing"
"""

import os
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import pythoncom  # noqa: E402

pythoncom.CoInitialize()

from solidworks.com_utils import com_prop, sw_enum_members  # noqa: E402
from test import create_mcp_server, mcp_build_and_save_box  # noqa: E402


def main():
    server = create_mcp_server()
    server.connection.ensure_connection()
    app = server.connection.app
    print(f"SolidWorks {com_prop(app, 'RevisionNumber')}")
    print(f"Install folder: {com_prop(app, 'GetExecutablePath')}")

    print("\n1) swInsertAnnotation_e (from swconst.tlb):")
    members = sw_enum_members(app, "swInsertAnnotation_e")
    if not members:
        print("   could not read the type library")
    for name, value in sorted(members.items(), key=lambda kv: kv[1]):
        print(f"   {name:45s} {value}")

    print("\n2) Dimensions of a test cube built with the part template:")
    print(f"   part template: {server.connection.find_template()}")
    path = os.path.join(tempfile.gettempdir(), "swmcp_diag_cube")
    saved = mcp_build_and_save_box(server, path, 50)
    doc = server.connection.get_active_doc()
    found = 0
    feat = com_prop(doc, "FirstFeature")
    while feat is not None:
        dd = com_prop(feat, "GetFirstDisplayDimension")
        while dd is not None:
            found += 1
            try:
                name = com_prop(dd.GetDimension2(0), "FullName")
            except Exception:
                name = "?"
            try:
                marked = com_prop(dd, "MarkedForDrawing")
            except Exception as e:
                marked = f"could not read ({e})"
            print(f"   {name:30s} marked for drawing: {marked}")
            dd = feat.GetNextDisplayDimension(dd)
        feat = com_prop(feat, "GetNextFeature")
    if not found:
        print("   (no dimensions found on any feature)")

    try:
        app.CloseDoc(com_prop(doc, "GetTitle"))
        os.remove(saved)
    except Exception:
        pass
    print("\nDone. Paste everything above into the chat.")


if __name__ == "__main__":
    main()
