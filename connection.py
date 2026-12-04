"""
SolidWorks Connection Management
Handles connection to SolidWorks application and template management
"""

import win32com.client
import pythoncom
import glob
import logging
import time
from typing import Optional

logger = logging.getLogger(__name__)


class SolidWorksConnection:
    """Manages connection to SolidWorks application"""
    
    def __init__(self):
        self.app = None
        self.template_path = None
        self.assembly_template_path = None
        self.drawing_template_path = None
        
    def connect(self) -> bool:
        """Connect to SolidWorks application"""
        try:
            # Try to connect to existing instance
            try:
                self.app = win32com.client.GetActiveObject("SldWorks.Application")
                logger.info("Connected to existing SolidWorks instance")
            except Exception:
                # Launch new instance and wait for it to be ready
                logger.info("SolidWorks not running, launching new instance...")
                self.app = win32com.client.Dispatch("SldWorks.Application")
                self.app.Visible = True
                for i in range(30):
                    try:
                        _ = self.app.RevisionNumber
                        logger.info("SolidWorks instance is ready")
                        break
                    except Exception:
                        logger.info(f"Waiting for SolidWorks to start ({i+1}/30)...")
                        time.sleep(1)
                else:
                    raise Exception("SolidWorks failed to start within 30 seconds")

            version = self.app.RevisionNumber
            logger.info(f"SolidWorks version: {version}")
            return True

        except Exception as e:
            logger.error(f"Failed to connect to SolidWorks: {e}")
            self.app = None
            return False
    
    def _sw_year(self) -> Optional[int]:
        """Derive the SolidWorks release year from the COM revision number.
        Revision major 33 = SW2025 (year = 1992 + major)."""
        try:
            major = int(str(self.app.RevisionNumber).split(".")[0])
            return 1992 + major
        except Exception:
            return None

    def _pick_template(self, patterns) -> Optional[str]:
        """Glob for a template, preferring the one matching the running SW version.
        Machines with multiple SW versions installed have templates for each year."""
        hits = []
        for pattern in patterns:
            hits.extend(glob.glob(pattern))
        if not hits:
            return None
        year = self._sw_year()
        if year:
            for hit in hits:
                if str(year) in hit:
                    return hit
        return hits[0]

    # Template lookup: env var -> SolidWorks' installed templates folder ->
    # the default template set in SolidWorks (Tools > Options > Default
    # Templates, read via GetUserPreferenceStringValue). The last step covers
    # company templates kept outside C:\ProgramData, e.g. on a network drive.
    _TEMPLATE_KINDS = {
        # kind: (env var, file name, swUserPreferenceStringValue_e, cache attr)
        "part": ("SOLIDWORKS_PART_TEMPLATE", "Part.prtdot", 8, "template_path"),
        "assembly": ("SOLIDWORKS_ASSEMBLY_TEMPLATE", "Assembly.asmdot", 9, "assembly_template_path"),
        "drawing": ("SOLIDWORKS_DRAWING_TEMPLATE", "Drawing.drwdot", 10, "drawing_template_path"),
    }

    def _find_template_of_kind(self, kind: str) -> Optional[str]:
        import os
        env_var, file_name, pref_id, cache_attr = self._TEMPLATE_KINDS[kind]

        override = os.environ.get(env_var)
        if override:
            if os.path.exists(override):
                return override
            logger.warning(f"{env_var} is set but the file does not exist: {override}")

        cached = getattr(self, cache_attr, None)
        if cached:
            return cached

        path = self._pick_template([
            rf"C:\ProgramData\SOLIDWORKS\SOLIDWORKS *\templates\{file_name}",
            rf"C:\ProgramData\SOLIDWORKS\SOLIDWORKS *\templates\{file_name.upper()}",
        ])
        source = "installed templates folder"
        if not path:
            try:
                pref = self.app.GetUserPreferenceStringValue(pref_id)
            except Exception as e:
                pref = None
                logger.warning(f"Could not read SolidWorks' default {kind} template: {e}")
            if pref and os.path.exists(pref):
                path, source = pref, "SolidWorks default-template setting"
            else:
                if pref:
                    logger.warning(f"SolidWorks' default {kind} template does not exist as given: {pref}")
                path = self._search_template_folders(kind, pref, file_name)
                source = "SolidWorks template folders"

        if path:
            logger.info(f"Found {kind} template ({source}): {path}")
            setattr(self, cache_attr, path)
        else:
            logger.error(
                f"No {kind} template found. Set {env_var} to the template's full path, "
                f"or set a default {kind} template in SolidWorks (Tools > Options > "
                f"System Options > Default Templates)."
            )
        return path

    def _template_folders(self) -> list:
        """Folders SolidWorks searches for templates: File Locations > Document
        Templates (swFileLocationsDocumentTemplates = 0, ';'-separated), the
        folders of any template already found, and the installed folder."""
        import os
        folders = []
        try:
            listed = self.app.GetUserPreferenceStringValue(0) or ""
            folders += [f.strip() for f in listed.split(";") if f.strip()]
        except Exception as e:
            logger.warning(f"Could not read the Document Templates file locations: {e}")
        for attr in ("template_path", "assembly_template_path", "drawing_template_path"):
            found = getattr(self, attr, None)
            if found:
                folders.append(os.path.dirname(found))
        folders += glob.glob(r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS *\templates")
        unique, seen = [], set()
        for f in folders:
            key = os.path.normcase(os.path.normpath(f))
            if key not in seen and os.path.isdir(f):
                seen.add(key)
                unique.append(f)
        return unique

    def _search_template_folders(self, kind: str, pref: Optional[str], file_name: str) -> Optional[str]:
        """Resolve a default-template setting that is only a file name (e.g.
        '\\draw.drwdot') the way SolidWorks does: look for that name in the
        template folders, recursively. Failing that, use the standard name, then
        the only template of this kind if there is exactly one."""
        import os
        ext = os.path.splitext(file_name)[1].lower()
        import ntpath  # Windows path rules, so '\\draw.drwdot' splits correctly
        wanted = [n for n in (ntpath.basename((pref or "").rstrip("\\/")), file_name) if n]
        candidates = []
        for folder in self._template_folders():
            for root, _dirs, files in os.walk(folder):
                for f in files:
                    if f.lower().endswith(ext):
                        candidates.append(os.path.join(root, f))
        for name in wanted:
            for c in candidates:
                if os.path.basename(c).lower() == name.lower():
                    return c
        if len(candidates) == 1:
            logger.info(f"Using the only {kind} template found: {candidates[0]}")
            return candidates[0]
        if candidates:
            logger.warning(f"Several {kind} templates found and none matches the default setting; "
                           f"set the environment variable to choose one: {candidates[:10]}")
        return None

    def find_template(self) -> Optional[str]:
        """Find the Part template (see _find_template_of_kind for the search order)."""
        return self._find_template_of_kind("part")

    def find_assembly_template(self) -> Optional[str]:
        """Find the Assembly template."""
        return self._find_template_of_kind("assembly")

    def find_drawing_template(self) -> Optional[str]:
        """Find the Drawing template."""
        return self._find_template_of_kind("drawing")

    def create_new_assembly(self):
        """Create a brand new assembly document"""
        template = self.find_assembly_template()
        if not template:
            raise Exception("No Assembly template found")

        logger.info("Creating new assembly document")
        doc = self.app.NewDocument(template, 0, 0, 0)

        if not doc:
            raise Exception("Failed to create assembly document")

        logger.info("✓ New assembly document created")
        return doc

    def open_document(self, file_path: str, doc_type: int):
        """Silently open a document from disk. doc_type: 1=part, 2=assembly, 3=drawing.
        Note: OpenDoc6 activates the opened document."""
        errs = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        warns = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        doc = self.app.OpenDoc6(file_path, doc_type, 1, "", errs, warns)  # option 1 = silent
        if not doc:
            raise Exception(
                f"Failed to open document: {file_path} "
                f"(errors={errs.value}, warnings={warns.value})"
            )
        return doc

    def activate_document(self, title: str):
        """Activate an already-open document by title. Tries the title as given,
        then with document extensions appended (titles may include extensions
        depending on Windows Explorer settings)."""
        err = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        candidates = [title]
        if "." not in title:
            candidates += [f"{title}.SLDPRT", f"{title}.SLDASM", f"{title}.SLDDRW"]
        for name in candidates:
            doc = self.app.ActivateDoc3(name, False, 2, err)  # 2 = rebuild on activation
            if doc:
                return doc
        raise Exception(f"Could not activate document: {title}")
    
    def create_new_part(self):
        """Create a brand new part document"""
        template = self.find_template()
        if not template:
            raise Exception("No Part template found")
        
        logger.info("Creating new part document")
        doc = self.app.NewDocument(template, 0, 0, 0)
        
        if not doc:
            raise Exception("Failed to create part document")
        
        logger.info("✓ New part document created")
        return doc
    
    def get_active_doc(self):
        """Get the currently active document"""
        return self.app.ActiveDoc if self.app else None

    def is_alive(self) -> bool:
        """Check if the COM connection to SolidWorks is still alive."""
        if not self.app:
            return False
        try:
            _ = self.app.RevisionNumber
            return True
        except Exception:
            return False

    def reconnect(self) -> bool:
        """Drop the current COM handle and establish a fresh connection."""
        logger.warning("Attempting to reconnect to SolidWorks...")
        self.app = None
        self.template_path = None
        # Brief pause to let SolidWorks stabilize if it just restarted
        time.sleep(2)
        return self.connect()

    def close_all_docs(self):
        """Close all open documents without saving.

        Bounded loop: QuitDoc can decline to close a document (e.g. a modal
        dialog is up), in which case ActiveDoc keeps returning the same doc —
        an unbounded `while True` here would spin forever.
        """
        if not self.is_alive():
            return
        closed = 0
        last_title = None
        for _ in range(50):
            doc = self.app.ActiveDoc
            if not doc:
                break
            title = doc.GetTitle
            if title == last_title:
                logger.warning(
                    f"QuitDoc did not close '{title}'; aborting close_all_docs"
                )
                break
            self.app.QuitDoc(title)
            last_title = title
            closed += 1
        else:
            logger.warning("close_all_docs hit the 50-iteration bound")
        if closed:
            logger.info(f"Closed {closed} document(s)")

    def get_sw_version(self) -> str:
        """Return the SolidWorks revision string, or 'unknown'."""
        if not self.is_alive():
            return "unknown"
        try:
            return str(self.app.RevisionNumber)
        except Exception:
            return "unknown"

    def ensure_connection(self):
        """Ensure we have a live connection, reconnecting if needed."""
        if self.is_alive():
            return
        logger.warning("SolidWorks COM connection is dead, reconnecting...")
        if not self.reconnect():
            raise Exception(
                "Failed to connect to SolidWorks. "
                "Ensure SolidWorks is running and responsive."
            )