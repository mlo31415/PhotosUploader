"""
PhotosUploader.py
A GUI application for photo processing workflows.
Requires: pip install Pillow tkinterdnd2 piexif pymupdf==1.28.2 opencv-python
(PyMuPDF only for photos from PDF slide shows; 2.x pulls in onnxruntime.
 OpenCV only to find faces in them, for "L-R: ??")
"""

import sys
import os
import re
import copy
import json
import shutil
import tempfile
import threading
import logging
import subprocess
import tkinter as tk
from typing import Any
from datetime import datetime
from tkinter import ttk, filedialog, messagebox
from pathlib import Path


try:
    from PIL import Image, ImageTk, ExifTags, IptcImagePlugin
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False
    print("WARNING: Pillow not installed. Run: pip install Pillow")


try:
    import piexif
    PIEXIF_AVAILABLE = True
except ImportError:
    piexif = None  # type: ignore[assignment]
    PIEXIF_AVAILABLE = False
    print("WARNING: piexif not installed. Run: pip install piexif")

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except ImportError:
    DND_AVAILABLE = False
    print("WARNING: tkinterdnd2 not installed. Run: pip install tkinterdnd2")

try:
    import PdfPhotos
    PDF_AVAILABLE = True
except ImportError:
    PdfPhotos = None  # type: ignore[assignment]
    PDF_AVAILABLE = False
    print("WARNING: PyMuPDF not installed, so no photos from PDFs. Run: pip install pymupdf==1.28.2")

# ---------------------------------------------------------------------------
# Locate and import the shared AlbumHierarchy module
# ---------------------------------------------------------------------------
if getattr(sys, "frozen", False):
    _SCRIPT_DIR = Path(sys.executable).resolve().parent
else:
    _SCRIPT_DIR = Path(__file__).resolve().parent

_PIWIGO_HELPERS = _SCRIPT_DIR.parent / "PiwigoHelpers"
if str(_PIWIGO_HELPERS) not in sys.path:
    sys.path.insert(0, str(_PIWIGO_HELPERS))

try:
    import AlbumHierarchy
    import TagHandler
    import DateUtils
    import PhotoRestoration
    from CredentialStore import CredentialStore, CredentialError
    AlbumHierarchy.PARAMS_FILE = _SCRIPT_DIR / "PhotosUploader Params.json"
    _store = CredentialStore(_SCRIPT_DIR, "PhotosUploader Params.json")
except Exception as _e:
    # In a windowed exe sys.exit() is silent; show a dialog before giving up.
    try:
        import tkinter as _tk
        import tkinter.messagebox as _mb
        _tk.Tk().withdraw()
        if getattr(sys, "frozen", False):
            _msg = (
                f"AlbumHierarchy could not be loaded.\n\n{_e}\n\n"
                "This is likely a PyInstaller packaging problem — rebuild the exe "
                "with the updated .spec file that includes AlbumHierarchy "
                "in hiddenimports."
            )
        else:
            _msg = (
                f"Cannot import AlbumHierarchy from:\n  {_PIWIGO_HELPERS}\n\n{_e}"
            )
        _mb.showerror("Startup Error", _msg)
    except Exception:
        pass
    sys.exit(1)

# ---------------------------------------------------------------------------
# Logging configuration
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.WARNING,
    format='%(asctime)s [%(levelname)s] %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)
logging.getLogger('urllib3').setLevel(logging.WARNING)
logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# State persistence
# ---------------------------------------------------------------------------
def _state_file() -> Path:
    return AlbumHierarchy.get_data_dir() / "PhotosUploader state.json"


def _window_is_on_a_monitor(hwnd: int) -> bool:
    """Return True if any part of the window is on a connected monitor."""
    try:
        import ctypes
        MONITOR_DEFAULTTONULL = 0
        return bool(ctypes.windll.user32.MonitorFromWindow(hwnd, MONITOR_DEFAULTTONULL))
    except Exception:
        return True  # assume visible if the API fails


def load_state() -> dict[str, Any]:
    sf = _state_file()
    if sf.exists():
        try:
            with open(sf, encoding='utf-8') as f:
                return json.load(f)
        except Exception as e:
            logger.warning(f"Could not load state file {sf}: {e} — starting with defaults.")
    return {}


# Test Mode (see PhotosUploader._set_test_mode): while it is on, the state file
# is not written.  Here, so that no caller can get round it.
_test_mode = False


def save_state(state: dict[str, Any]) -> None:
    if _test_mode:
        return
    dest = _state_file()
    with tempfile.NamedTemporaryFile(
        mode="w", encoding="utf-8", dir=dest.parent, suffix=".tmp", delete=False
    ) as tmp:
        json.dump(state, tmp, indent=2)
        tmp_path = tmp.name
    os.replace(tmp_path, dest)


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
IMAGE_EXTENSIONS = {'.jpg', '.jpeg', '.png', '.gif', '.bmp', '.tiff',
                    '.tif', '.webp', '.heic', '.heif'}

EXIF_TAG_NAMES = {
    'DateTime': 'Date/Time',
    'DateTimeOriginal': 'Date Created',
    'Make': 'Camera Make',
    'Model': 'Camera Model',
    'ImageWidth': 'Width',
    'ImageLength': 'Height',
    'GPSInfo': 'GPS Info',
    'Software': 'Software',
    'Artist': 'Artist',
    'Copyright': 'Copyright',
    'ImageDescription': 'Description',
    'XResolution': 'X Resolution',
    'YResolution': 'Y Resolution',
    'Orientation': 'Orientation',
    'ExposureTime': 'Exposure Time',
    'FNumber': 'F-Number',
    'ISOSpeedRatings': 'ISO Speed',
    'FocalLength': 'Focal Length',
}

CUSTOM_FIELDS = [
    ('output_filename', 'Output Filename'),
    ('photo_source', 'Photographer/Source'),
    ('date_of_photo', 'Date of Photo'),
    ('comments', 'Caption'),
    ('tags', 'Tags'),
]


def _is_sensible_date(date_str: str) -> bool:
    """True if date_str has a 4-digit year between 1927 and the current year inclusive.
    Handles both EXIF format (YYYY:MM:DD ...) and IPTC format (YYYYMMDD).
    """
    import datetime as _dt
    try:
        return 1926 < int(date_str[:4]) <= _dt.date.today().year
    except (ValueError, IndexError, TypeError):
        return False


class TestModeRefusal(RuntimeError):
    """A request Test Mode did not let through to Piwigo."""


def _read_only_client(client_cls):
    """client_cls, refusing every request that would change the Piwigo site.
    Reading -- logging in, listing albums and tags, fetching photos -- still
    works.  Every Piwigo method that only reads is pwg.session.* or *.get*."""
    class ReadOnlyPiwigoClient(client_cls):
        def _call(self, method: str, params: dict = None) -> dict:
            if not (method.startswith("pwg.session.")
                    or method.rsplit(".", 1)[-1].startswith("get")):
                raise TestModeRefusal(f"Test Mode is on: {method} was not sent to Piwigo.")
            return super()._call(method, params)

        def upload_image(self, *a, **k):
            # Posts the file itself, not through _call
            raise TestModeRefusal("Test Mode is on: the upload was not sent to Piwigo.")
    return ReadOnlyPiwigoClient


def is_image(path: str) -> bool:
    return Path(path).suffix.lower() in IMAGE_EXTENSIONS


def is_pdf(path: str) -> bool:
    return Path(path).suffix.lower() == ".pdf"


def parse_dnd_paths(data: str) -> list[str]:
    """Parse drag-and-drop path string into a list of file paths."""
    paths = []
    # tkinterdnd2 wraps paths with spaces in braces
    raw = data.strip()
    i = 0
    while i < len(raw):
        if raw[i] == '{':
            end = raw.find('}', i)
            if end == -1:
                break  # malformed — unclosed brace, stop parsing
            paths.append(raw[i+1:end])
            i = end + 1
        else:
            # Space-separated
            end = raw.find(' ', i)
            if end == -1:
                paths.append(raw[i:])
                break
            paths.append(raw[i:end])
            i = end + 1
    return [p for p in paths if p]


# ---------------------------------------------------------------------------
# Field tooltip — shows a message when the cursor hovers over an invalid field
# ---------------------------------------------------------------------------
class _FieldTooltip:
    """Displays a small tooltip window when the cursor rests over a widget.

    Call enable(msg) to arm it and disable() to suppress it.  The tooltip
    only appears while armed, so validators control visibility by calling
    enable/disable each time validity changes.
    """
    _DELAY_MS = 600  # pause before tooltip appears

    def __init__(self, widget: tk.Widget):
        self._widget = widget
        self._msg: str | None = None
        self._after_id = None
        self._tip_win: tk.Toplevel | None = None
        widget.bind('<Enter>', self._on_enter, add='+')
        widget.bind('<Leave>', self._on_leave, add='+')

    def enable(self, msg: str):
        self._msg = msg

    def disable(self):
        self._msg = None
        self._hide()

    def _on_enter(self, _event=None):
        if not self._msg:
            return
        self._cancel_pending()
        self._after_id = self._widget.after(self._DELAY_MS, self._show)

    def _on_leave(self, _event=None):
        self._cancel_pending()
        self._hide()

    def _cancel_pending(self):
        if self._after_id is not None:
            self._widget.after_cancel(self._after_id)
            self._after_id = None

    def _show(self):
        if not self._msg or not self._widget.winfo_exists():
            return
        self._hide()
        x = self._widget.winfo_rootx() + 10
        y = self._widget.winfo_rooty() + self._widget.winfo_height() + 4
        win = tk.Toplevel(self._widget)
        win.wm_overrideredirect(True)
        win.wm_geometry(f"+{x}+{y}")
        tk.Label(win, text=self._msg, justify="left",
                 background="#ffffe0", relief="solid", borderwidth=1,
                 font=('TkDefaultFont', 9), padx=6, pady=3).pack()
        self._tip_win = win

    def _hide(self):
        if self._tip_win is not None:
            try:
                self._tip_win.destroy()
            except Exception:
                pass
            self._tip_win = None


# ---------------------------------------------------------------------------
# Main Application
# ---------------------------------------------------------------------------
class PhotosUploader:
    def __init__(self, root):
        self.root = root
        self.root.title("FANAC.org Photos Uploader")
        self.root.geometry("1400x820")
        self.root.minsize(1000, 600)

        # Title-bar/taskbar icon (bundled into the exe via the .spec); harmless no-op if missing or bad
        try:
            self.root.iconbitmap(str(Path(getattr(sys, "_MEIPASS", _SCRIPT_DIR)) / "PhotosUploader.ico"))
        except Exception:
            pass

        # State
        self.input_paths = []       # list of str
        self.current_photo = None   # str path
        self.photo_image = None     # ImageTk reference
        self._cached_image = None           # PIL Image (full-size, not thumbnailed)
        self._cached_image_path = None      # path matching _cached_image
        self._cached_image_mtime = None     # mtime of file when cached
        self._crop_start:         tuple | None = None
        self._crop_rect_id:       int   | None = None
        self._photo_display_rect: tuple | None = None  # (x0,y0,x1,y1) on canvas
        self._edit_history:       list        = []     # stack of PIL Images for undo
        self.custom_data = {}       # path -> dict of custom field values
        self._field_links = []      # list of link descriptors; see _register_field_link
        self.persist_vars = {}      # {field_key: BooleanVar} for persist checkboxes
        self._exif_data   = {}      # display-name -> value for the current photo
        self._field_validity = {'date': False, 'caption': False, 'filename': False}
        self._auto_rename_confirmed   = False  # user has ack'd the rename warning for current value
        self._auto_rename_field_was_empty = True  # tracks empty→non-empty transition
        self._tag_cache: list = [None]              # in-memory tag list cache for this session
        self.uploaded_info: dict[str, dict] = {}    # path → {image_id, album_id, output_filename}
        self._dirty_paths: set[str]       = set()  # unuploaded (or re-modified) — remove warnings
        self._user_edited_paths: set[str] = set()  # user manually changed fields/image — nav warnings
        self._loading_fields: bool  = False         # True while _load_photo is populating fields
        self._nav_guard:     bool   = False         # True while _nav_prev/next already checked ok
        self._resetting_sliders: bool = False       # True while _set_restoration_base resets sliders
        # Photos from PDF slide shows: queue path → {"pdf": file name, "key": "p037-2",
        # "photo": PdfPhotos.PdfPhoto}.  The files are in _pdf_temp_root, which goes on close.
        self._pdf_items: dict[str, dict] = {}
        self._pdf_temp_root: str | None  = None
        self._con_list_cache: list       = []       # [ConList], once loaded
        self._people_cache: list         = []       # [PeopleNames], once loaded
        # Test Mode: see _set_test_mode
        self._test_mode: bool            = False
        self._test_dir: str | None       = None     # its temp folder
        self._test_uploads: dict         = {}       # path it "uploaded" → (record before, was dirty)
        self._pre_test_state: dict       = {}       # state_data as it was before
        self._real_piwigo: tuple         = ()       # what it put aside, to put back

        # ── photo restoration state ──────────────────────────────────────────
        self._restoration_base:    "Image.Image | None" = None
        self._restore_after_id:    "str | None"         = None
        self._restore_generation:  int                  = 0
        self._restore_exposure_var = tk.DoubleVar(value=0.0)
        self._restore_contrast_var = tk.DoubleVar(value=0.0)
        self._restore_red_var      = tk.DoubleVar(value=0.0)
        self._restore_sharpen_var  = tk.DoubleVar(value=0.0)
        self._restore_val_vars:    dict = {}

        self.status_var = tk.StringVar(value="Ready.")
        self.upload_album_var = tk.StringVar(value="(none)")
        self.upload_album_id  = 0
        self.state_data = load_state()
        if self.state_data.get("upload_album"):
            self.upload_album_var.set(self.state_data["upload_album"])
        if self.state_data.get("upload_album_id"):
            self.upload_album_id = int(self.state_data["upload_album_id"])

        self._build_ui()
        # Restore photo_source persist state and value from previous session.
        # Deferred so all init traces have fired before we write the value.
        def _restore_photo_source():
            if self.state_data.get("photo_source_persist"):
                self.persist_vars['photo_source'].set(True)
                saved_source = self.state_data.get("photo_source_value", "")
                if saved_source:
                    self.custom_vars['photo_source'].set(saved_source)
            if self.state_data.get("copy_filename_to_caption"):
                self.auto_rename_caption_var.set(True)
        self.root.after(0, _restore_photo_source)
        # Attach tooltips to the three validated fields (widgets exist after _build_ui)
        self._tt_filename = _FieldTooltip(self.output_filename_entry)
        self._tt_date     = _FieldTooltip(self.date_entry)
        self._tt_caption  = _FieldTooltip(self.custom_vars['comments'])
        # ...and to the Keep boxes a photo from a PDF takes no notice of
        self._tt_pdf_keep = {key: _FieldTooltip(self._persist_checks[key])
                             for key in self._PDF_IGNORES_KEEP}
        # Trigger the album label to render with the restored album name.
        # The trace is only wired up inside _build_ui, so a write before that
        # call would be silently ignored — fire it explicitly now.
        self.upload_album_var.set(self.upload_album_var.get())
        self._validate_caption_field()         # start pink since caption is empty
        self._validate_date_field()            # start pink since date is empty
        self._validate_output_filename_field() # start pink since filename is empty
        self._bind_shortcuts()
        self.root.update_idletasks()
        self._restore_geometry()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(100, self._set_initial_sash_positions)

    # -----------------------------------------------------------------------
    # UI Construction
    # -----------------------------------------------------------------------
    def _build_ui(self):
        # ── Top toolbar ──────────────────────────────────────────────────
        toolbar = ttk.Frame(self.root, padding=4)
        toolbar.pack(side="top", fill="x")

        ttk.Button(toolbar, text="Add New Album", command=self._add_new_album).pack(side="left", padx=2)
        ttk.Separator(toolbar, orient="vertical").pack(side="left", fill="y", padx=6)
        ttk.Button(toolbar, text="Download Album Hierarchy", command=self._download_album_hierarchy).pack(side="left", padx=2)
        ttk.Button(toolbar, text="Download File List", command=self._download_file_list).pack(side="left", padx=2)
        ttk.Button(toolbar, text="Exit", command=self._on_close).pack(side="right", padx=2)
        # A tk.Button, not ttk: ttk buttons on Windows will not take a colour
        self.test_mode_btn = tk.Button(toolbar, text="Test Mode", command=self._toggle_test_mode,
                                       relief="raised", padx=8)
        self.test_mode_btn.pack(side="right", padx=(2, 10))
        self._test_btn_colours = (self.test_mode_btn.cget("bg"),
                                  self.test_mode_btn.cget("activebackground"),
                                  self.test_mode_btn.cget("fg"))

        # ── Main three-panel area ─────────────────────────────────────────
        main_pane = ttk.PanedWindow(self.root, orient="horizontal")
        main_pane.pack(side="top", fill="both", expand=True, padx=4, pady=4)

        # LEFT: Input queue
        left_frame = self._build_queue_panel(main_pane, "Input Queue")
        main_pane.add(left_frame, weight=1)

        # CENTER: Photo viewer + fields
        center_frame = self._build_center_panel(main_pane)
        main_pane.add(center_frame, weight=3)

        # ── Status bar ───────────────────────────────────────────────────
        status_bar = ttk.Frame(self.root, relief="sunken")
        status_bar.pack(side="bottom", fill="x")
        ttk.Label(status_bar, textvariable=self.status_var, anchor="w").pack(
            side="left", padx=6, pady=2)

    def _build_queue_panel(self, parent, title: str) -> ttk.Frame:
        frame = ttk.LabelFrame(parent, text=title, padding=4)

        # Buttons
        btn_row = ttk.Frame(frame)
        btn_row.pack(fill="x", pady=(0, 4))

        ttk.Button(btn_row, text="Add…", command=self.add_photos_dialog).pack(side="left", padx=2)
        self.input_remove_btn = ttk.Button(btn_row, text="Remove",
                                           command=self.remove_selected_input,
                                           state="disabled")
        self.input_remove_btn.pack(side="left", padx=2)
        ttk.Button(btn_row, text="Remove All",
                   command=self.remove_all_input).pack(side="left", padx=2)
        ttk.Button(btn_row, text="↑", width=2, command=lambda: self._move_item(self.input_list, -1)).pack(side="left")
        ttk.Button(btn_row, text="↓", width=2, command=lambda: self._move_item(self.input_list, 1)).pack(side="left")
        ttk.Separator(btn_row, orient="vertical").pack(side="left", fill="y", padx=4)
        ttk.Button(btn_row, text="▲", width=2, command=self._nav_prev).pack(side="left")
        ttk.Button(btn_row, text="▼", width=2, command=self._nav_next).pack(side="left")
        ttk.Button(btn_row, text="Sort", command=self.sort_input).pack(side="left", padx=2)

        # Count label
        self.input_count_var = tk.StringVar(value="0 items")  # kept in sync by _update_counts
        ttk.Label(btn_row, textvariable=self.input_count_var).pack(side="right", padx=4)

        # Listbox with scrollbars
        list_frame = ttk.Frame(frame)
        list_frame.pack(fill="both", expand=True)

        yscroll = ttk.Scrollbar(list_frame, orient="vertical")
        xscroll = ttk.Scrollbar(list_frame, orient="horizontal")

        lb = tk.Listbox(list_frame, selectmode="extended",
                        yscrollcommand=yscroll.set,
                        xscrollcommand=xscroll.set,
                        activestyle='dotbox',
                        exportselection=False,
                        font=('Consolas', 9))
        yscroll.config(command=lb.yview)
        xscroll.config(command=lb.xview)

        yscroll.pack(side="right", fill="y")
        xscroll.pack(side="bottom", fill="x")
        lb.pack(side="left", fill="both", expand=True)

        self.input_list = lb
        lb.bind('<<ListboxSelect>>', self._on_input_select)
        lb.bind('<Up>',   lambda e: (self._nav_prev(), "break")[1])
        lb.bind('<Down>', lambda e: (self._nav_next(), "break")[1])
        if DND_AVAILABLE:
            lb.drop_target_register(DND_FILES)
            lb.dnd_bind('<<Drop>>', self._on_drop)

        return frame

    def _build_center_panel(self, parent) -> ttk.Frame:
        frame = ttk.Frame(parent)

        # Vertical paned window: viewer (top, larger) / fields row (bottom)
        vpane = ttk.PanedWindow(frame, orient="vertical")
        vpane.pack(fill="both", expand=True)
        self._center_vpane = vpane

        # ── Photo display (top pane) ──────────────────────────────────────
        viewer_frame = ttk.LabelFrame(vpane, text="Photo Viewer", padding=4)
        vpane.add(viewer_frame, weight=13)

        # ── Top bar: Album selection ───────────────────────────────────────
        top_bar = ttk.Frame(viewer_frame)
        top_bar.pack(fill="x", pady=(0, 2))

        ttk.Button(top_bar, text="Change",
                   command=self.open_output_folder).pack(side="left", padx=(2, 6))

        from tkinter.font import nametofont, Font as _Font
        _df             = nametofont("TkDefaultFont")
        _family         = _df.actual("family")
        _size           = _df.actual("size")
        _larger_font    = _Font(family=_family, size=_size + 2)
        _larger_bold    = _Font(family=_family, size=_size + 2, weight="bold")

        upload_to_label = ttk.Label(top_bar, text="Upload to:", font=_larger_font)
        upload_to_label.pack(side="left", padx=(0, 4))

        # Two labels in a container: path prefix (normal) + last album name (bold)
        album_frame = ttk.Frame(top_bar)
        album_frame.pack(side="left", fill="x", expand=True, padx=(0, 4))

        album_prefix_var = tk.StringVar(value="")
        album_name_var   = tk.StringVar(value="(none)")

        album_prefix_lbl = ttk.Label(album_frame, textvariable=album_prefix_var,
                                     anchor="w", font=_larger_font)
        album_prefix_lbl.pack(side="left")

        album_name_lbl = ttk.Label(album_frame, textvariable=album_name_var,
                                   anchor="w", font=_larger_bold)
        album_name_lbl.pack(side="left", fill="x", expand=True)

        def _refresh_album_display(*_):
            full  = self.upload_album_var.get()
            color = 'blue' if full and full != '(none)' else 'gray'
            album_prefix_lbl.configure(foreground=color)
            album_name_lbl.configure(foreground=color)

            if not full or full == '(none)':
                album_prefix_var.set("")
                album_name_var.set(full or "(none)")
                return

            # Split on last " / " to isolate the leaf album name
            parts = full.rsplit(" / ", 1)
            if len(parts) == 1:
                prefix, name = "", parts[0]
            else:
                prefix, name = parts[0] + " / ", parts[1]

            avail = album_frame.winfo_width() - 4
            if avail < 20:
                album_prefix_var.set(prefix)
                album_name_var.set(name)
                return

            name_w   = _larger_bold.measure(name)
            prefix_w = _larger_font.measure(prefix) if prefix else 0

            if prefix_w + name_w <= avail:
                album_prefix_var.set(prefix)
                album_name_var.set(name)
                return

            # Truncate the prefix from the left so the bold name always shows in full
            prefix_avail = max(0, avail - name_w)
            if prefix and prefix_avail > 0:
                for i in range(len(prefix)):
                    candidate = "\u2026" + prefix[i:]
                    if _larger_font.measure(candidate) <= prefix_avail:
                        album_prefix_var.set(candidate)
                        album_name_var.set(name)
                        return
            album_prefix_var.set("")
            album_name_var.set(name)

        album_frame.bind("<Configure>", _refresh_album_display)
        self.upload_album_var.trace_add("write", _refresh_album_display)

        # ── Content area: left column (exactly 50%) + canvas (exactly 50%) ─
        content_frame = ttk.Frame(viewer_frame)
        content_frame.pack(fill="both", expand=True)
        content_frame.columnconfigure(0, weight=1, uniform="half")
        content_frame.columnconfigure(1, weight=1, uniform="half")
        content_frame.rowconfigure(0, weight=1)

        # ── Left column: nav buttons, filename, dims, path ───────────────
        left_col = ttk.Frame(content_frame)
        left_col.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        self.upload_photo_btn = tk.Button(left_col, text="⬆ Upload to Piwigo",
                                          command=self._upload_current_photo,
                                          background="#add8e6",
                                          font=("TkDefaultFont", 10, "bold"),
                                          state="disabled")
        self.upload_photo_btn.pack(fill="x", pady=(0, 4))

        nav = ttk.Frame(left_col)
        nav.pack(fill="x", pady=(0, 6))
        self.skip_btn = ttk.Button(nav, text="⊘ Skip",
                                   command=self._skip_photo,
                                   state="disabled")
        self.skip_btn.pack(side="left", padx=2)
        self.revert_btn = ttk.Button(nav, text="↺ Revert",
                                     command=self._revert_photo,
                                     state="disabled")
        self.revert_btn.pack(side="left", padx=2)

        self.photo_label_var = tk.StringVar(value="No photo selected")
        ttk.Label(left_col, textvariable=self.photo_label_var,
                  font=('TkDefaultFont', 9, 'italic'),
                  anchor="w").pack(fill="x", pady=(0, 2))

        self.photo_dim_var = tk.StringVar(value="")
        ttk.Label(left_col, textvariable=self.photo_dim_var,
                  anchor="w").pack(fill="x", pady=(0, 6))

        # Path display — wraps to the actual column width
        self.path_var = tk.StringVar(value="")
        path_label = ttk.Label(left_col, textvariable=self.path_var,
                               font=('TkDefaultFont', 9),
                               anchor="nw", justify="left", wraplength=220)
        path_label.pack(fill="x")

        def _update_wraplength(event):
            path_label.configure(wraplength=max(event.width - 4, 50))
        path_label.bind('<Configure>', _update_wraplength)

        # ── Auto Rename row ───────────────────────────────────────────────
        copy_caption_row = ttk.Frame(left_col)
        copy_caption_row.pack(side="bottom", fill="x")
        self.auto_rename_caption_var = tk.BooleanVar(value=False)
        self.auto_rename_caption_var.trace_add('write', lambda *_: self._on_copy_caption_toggled())
        ttk.Checkbutton(copy_caption_row, text="Copy filename to caption",
                        variable=self.auto_rename_caption_var).pack(side="left")

        auto_rename_row = ttk.Frame(left_col)
        auto_rename_row.pack(side="bottom", fill="x", pady=(6, 0))
        ttk.Label(auto_rename_row, text="Auto Rename:").pack(side="left", padx=(0, 4))
        self.auto_rename_var = tk.StringVar()
        self.auto_rename_var.trace_add('write', lambda *_: self._on_auto_rename_changed())
        ttk.Entry(auto_rename_row, textvariable=self.auto_rename_var).pack(
            side="left", fill="x", expand=True)

        # ── Canvas — right half, always at least 50% ─────────────────────
        self.canvas = tk.Canvas(content_frame, bg='#1a1a1a', cursor='crosshair',
                                height=200)
        self.canvas.grid(row=0, column=1, sticky="nsew")
        self.canvas.bind('<Configure>',        self._on_canvas_resize)
        self.canvas.bind('<Control-Button-1>', self._open_caption_editor)
        self.canvas.bind('<Double-Button-1>',  self._open_caption_editor)
        self.canvas.bind('<Button-1>',         self._on_crop_start)
        self.canvas.bind('<B1-Motion>',        self._on_crop_drag)
        self.canvas.bind('<ButtonRelease-1>',  self._on_crop_release)
        self.canvas.bind('<Escape>',           self._clear_crop_rect)

        # ── Bottom pane: Rotate section + Custom Fields / EXIF ───────────
        bottom_container = ttk.Frame(vpane)
        vpane.add(bottom_container, weight=17)

        rotate_frame = ttk.LabelFrame(bottom_container, text="Edit Photo", padding=4)
        rotate_frame.pack(fill="x", pady=(0, 4))
        ttk.Label(rotate_frame, text="Rotate:").pack(side="left", padx=(0, 6))
        self.rotate_right_btn = ttk.Button(rotate_frame, text="↻ 90° Right",
                   command=lambda: self._rotate_photo_viewer(90), state="disabled")
        self.rotate_right_btn.pack(side="left", padx=2)
        self.rotate_left_btn = ttk.Button(rotate_frame, text="↺ 90° Left",
                   command=lambda: self._rotate_photo_viewer(-90), state="disabled")
        self.rotate_left_btn.pack(side="left", padx=2)
        self.rotate_180_btn = ttk.Button(rotate_frame, text="↷ 180°",
                   command=lambda: self._rotate_photo_viewer(180), state="disabled")
        self.rotate_180_btn.pack(side="left", padx=2)
        ttk.Label(rotate_frame, text="      ").pack(side="left")   # gap
        self.crop_btn = ttk.Button(rotate_frame, text="Crop",
                   command=self._crop_photo_viewer, state="disabled")
        self.crop_btn.pack(side="left", padx=2)
        self.undo_btn = ttk.Button(rotate_frame, text="Undo",
                   command=self._undo_edit_viewer, state="disabled")
        self.undo_btn.pack(side="left", padx=2)

        # ── Restoration sliders (shown when EXIF panel is hidden) ─────────────
        restore_frame = ttk.LabelFrame(bottom_container, text="Photo Restoration", padding=4)
        restore_frame.pack(fill="x", pady=(0, 4))
        self._restore_frame = restore_frame

        sliders_col = ttk.Frame(restore_frame)
        sliders_col.pack(side="left", fill="x", expand=True)
        btns_col = ttk.Frame(restore_frame)
        btns_col.pack(side="left", fill="y", padx=(8, 0))

        _restore_sliders = [
            ("Exposure",  self._restore_exposure_var, -100, 100),
            ("Contrast",  self._restore_contrast_var, -100, 100),
            ("Red cast",  self._restore_red_var,         0, 100),
            ("Sharpen",   self._restore_sharpen_var,     0, 100),
        ]
        self._restore_val_vars = {}
        for label, dvar, lo, hi in _restore_sliders:
            row = ttk.Frame(sliders_col)
            row.pack(fill="x", pady=1)
            ttk.Label(row, text=f"{label}:", width=9, anchor="e").pack(side="left", padx=(0, 4))
            val_var = tk.StringVar(value="0")
            self._restore_val_vars[label] = val_var
            ttk.Label(row, textvariable=val_var, width=5, anchor="e").pack(side="left")
            def _cmd(v, vv=val_var, dv=dvar):
                vv.set(str(int(float(v))))
                self._on_restoration_change()
            ttk.Scale(row, from_=lo, to=hi, orient="horizontal",
                      variable=dvar, command=_cmd).pack(side="left", fill="x", expand=True)

        if not PhotoRestoration.CV2_AVAILABLE:
            ttk.Label(btns_col, text="(requires\nopencv-python)",
                      foreground="red", justify="center").pack(pady=(0, 4))
        ttk.Button(btns_col, text="Revert\nRestoration",
                   command=self._reset_restoration).pack()

        hpane = ttk.PanedWindow(bottom_container, orient="vertical")
        hpane.pack(fill="both", expand=True)
        self._center_hpane = hpane

        # ── Custom Fields ─────────────────────────────────────────────────
        custom_frame = ttk.LabelFrame(hpane, text="Custom Fields", padding=6)
        hpane.add(custom_frame, weight=9)

        # "Persist" label above the checkbox column
        ttk.Label(custom_frame, text="Persist", anchor="center").grid(
            row=0, column=1, sticky="ew", pady=2)

        self.custom_vars = {}
        self.persist_vars = {}  # Track which fields should persist across photos
        self._persist_checks: dict[str, ttk.Checkbutton] = {}   # the boxes themselves
        for i, (key, label) in enumerate(CUSTOM_FIELDS):
            row = i + 1  # Offset by 1 to account for header row
            ttk.Label(custom_frame, text=label + ":", width=22, anchor="e").grid(
                row=row, column=0, sticky="e", pady=2, padx=(0, 4))

            # Checkbox for persist (output_filename has no persist option)
            if key != 'output_filename':
                persist_var = tk.BooleanVar(value=False)
                persist_check = ttk.Checkbutton(custom_frame, variable=persist_var)
                persist_check.grid(row=row, column=1, sticky="w", padx=4, pady=2)
                self.persist_vars[key] = persist_var
                self._persist_checks[key] = persist_check

            if key == 'comments':
                txt = tk.Text(custom_frame, height=3, width=40, wrap="word",
                              font=('TkDefaultFont', 9))
                txt.grid(row=row, column=2, sticky="ew", pady=2)
                self.custom_vars[key] = txt
            else:
                var = tk.StringVar()
                if key == 'date_of_photo':
                    entry = tk.Entry(custom_frame, textvariable=var, width=40)
                    self.date_entry = entry
                    entry.grid(row=row, column=2, sticky="ew", pady=2)
                elif key == 'output_filename':
                    entry = tk.Entry(custom_frame, textvariable=var, width=40)
                    self.output_filename_entry = entry
                    entry.grid(row=row, column=2, sticky="ew", pady=2)
                elif key == 'tags':
                    tag_frame = ttk.Frame(custom_frame)
                    tag_frame.grid(row=row, column=2, sticky="ew", pady=2)
                    ttk.Entry(tag_frame, textvariable=var,
                              state='readonly').pack(side='left', fill='x', expand=True)
                    ttk.Button(tag_frame, text="…", width=3,
                               command=self._open_tag_picker).pack(side='left', padx=(2, 0))
                else:
                    entry = ttk.Entry(custom_frame, textvariable=var, width=40)
                    entry.grid(row=row, column=2, sticky="ew", pady=2)
                self.custom_vars[key] = var

        # Toggle button directly below the Tags row (last field), spanning all columns
        btn_row = len(CUSTOM_FIELDS) + 1
        self._exif_toggle_btn = ttk.Button(custom_frame, text="Show EXIF/Metadata",
                                           command=self._toggle_exif_panel)
        self._exif_toggle_btn.grid(row=btn_row, column=0, columnspan=3,
                                   sticky="w", pady=(4, 2), padx=(0, 4))

        custom_frame.columnconfigure(2, weight=1)

        # ── Bidirectional field links (custom field ↔ EXIF ↔ IPTC) ──────────
        self._register_field_link(
            custom_key  = 'photo_source',
            exif_key    = 'Artist',
            iptc_tag    = (2, 80),   # By-line
            validate_fn = None,      # any string is valid
        )
        self._register_field_link(
            custom_key  = 'date_of_photo',
            exif_key    = 'Date Created',
            iptc_tag    = (2, 55),   # Date Created
            validate_fn = self._parse_date,
        )
        self.custom_vars['date_of_photo'].trace_add(
            'write', lambda *_: self._validate_date_field()
        )
        self.custom_vars['output_filename'].trace_add(
            'write', lambda *_: self._validate_output_filename_field()
        )
        self.output_filename_entry.bind(
            "<FocusOut>", lambda _e: self._autocomplete_filename_ext()
        )
        self._register_field_link(
            custom_key  = 'tags',
            exif_key    = None,      # no EXIF tag for keywords
            iptc_tag    = (2, 25),   # Keywords (multi-valued)
            validate_fn = None,      # any string is valid
        )

        # comments uses tk.Text (not StringVar) so it cannot use _register_field_link
        def _on_comments_changed(_event=None):
            self._validate_caption_field()
            widget = self.custom_vars['comments']
            value = widget.get('1.0', "end").strip()
            self._exif_data['Description'] = value
            self._refresh_exif_tree()
            widget.edit_modified(False)

        self.custom_vars['comments'].bind('<<Modified>>', _on_comments_changed)

        # Mark current photo dirty whenever the user edits any custom field
        def _on_comments_user_edit(_event=None):
            self._mark_current_dirty()
        self.custom_vars['comments'].bind('<<Modified>>', _on_comments_user_edit, add='+')

        for _key, _widget in self.custom_vars.items():
            if isinstance(_widget, tk.StringVar):
                _widget.trace_add('write', lambda *_: self._mark_current_dirty())

        # ── EXIF / Metadata — pane added/removed from hpane to achieve true zero height
        exif_outer = ttk.LabelFrame(hpane, text="EXIF / Metadata", padding=6)
        self._exif_outer = exif_outer
        self._exif_shown = False   # State 2 (hidden) is the initial state
        # Do NOT call hpane.add() here — pane starts hidden

        exif_frame = exif_outer   # alias so the rest of the code below is unchanged

        # Edit row packed first (side=BOTTOM) so the tree fills remaining space
        edit_row = ttk.Frame(exif_frame)
        edit_row.pack(side="bottom", fill="x", pady=(4, 0))
        ttk.Label(edit_row, text="Edit selected value:").pack(side="left", padx=(0, 4))
        self.exif_edit_var = tk.StringVar()
        ttk.Entry(edit_row, textvariable=self.exif_edit_var, width=30).pack(
            side="left", padx=2)
        ttk.Button(edit_row, text="Apply", command=self._apply_exif_edit).pack(
            side="left", padx=2)

        tree_frame = ttk.Frame(exif_frame)
        tree_frame.pack(side="top", fill="both", expand=True)

        exif_scroll = ttk.Scrollbar(tree_frame, orient="vertical")
        self.exif_tree = ttk.Treeview(tree_frame, columns=('key', 'value'),
                                      show='headings',
                                      yscrollcommand=exif_scroll.set)
        exif_scroll.config(command=self.exif_tree.yview)
        self.exif_tree.heading('key', text='Field')
        self.exif_tree.heading('value', text='Value')
        self.exif_tree.column('key',   width=160, minwidth=80,  stretch=False)
        self.exif_tree.column('value', width=260, minwidth=100, stretch=True)
        self.exif_tree.pack(side="left", fill="both", expand=True)
        exif_scroll.pack(side="left", fill="y")
        self.exif_tree.bind('<<TreeviewSelect>>', self._on_exif_select)

        return frame

    # -----------------------------------------------------------------------
    # Drop-and-drop handler
    # -----------------------------------------------------------------------
    def _on_drop(self, event):
        paths = parse_dnd_paths(event.data)
        batch_state = {}
        added = 0
        for p in paths:
            p = p.strip()
            if os.path.isdir(p):
                added += self._add_folder(p, batch_state)
            elif is_pdf(p):
                added += self._add_pdf(p, batch_state)
            elif is_image(p):
                if self._add_single_image(p, batch_state):
                    added += 1
        self._update_counts()
        if not any(is_pdf(p) for p in paths):           # _add_pdf has said what it did
            self.set_status(f"Dropped {added} image(s) into input queue.")

    # -----------------------------------------------------------------------
    # Add photos / folders
    # -----------------------------------------------------------------------
    def add_photos_dialog(self):
        filetypes = [
            ("Images and PDF slide shows",
             " ".join(f"*{e}" for e in IMAGE_EXTENSIONS) + " *.pdf"),
            ("Image files", " ".join(f"*{e}" for e in IMAGE_EXTENSIONS)),
            ("PDF slide shows", "*.pdf"),
            ("All files", "*.*"),
        ]
        initialdir = self.state_data.get("input_path") or None
        paths = filedialog.askopenfilenames(title="Select Images", filetypes=filetypes,
                                            initialdir=initialdir)
        if paths:
            self.state_data["input_path"] = os.path.dirname(paths[-1])
        batch_state = {}
        added = 0
        for p in paths:
            if is_pdf(p):
                added += self._add_pdf(p, batch_state)
            elif self._add_single_image(p, batch_state):
                added += 1
        self._update_counts()
        if not any(is_pdf(p) for p in paths):           # _add_pdf has said what it did
            self.set_status(f"Added {added} image(s) to input queue.")

    # -----------------------------------------------------------------------
    # Photos from a PDF slide show
    # -----------------------------------------------------------------------
    # In the state file: PDF file name → keys ("p006", "p037-2") of the photos
    # in it already uploaded or skipped, which opening it again leaves out.
    # By name, so that moving the PDF, or a corrected copy of it, carries on.
    _PDF_PROGRESS_KEY = "pdf_progress"

    def _add_pdf(self, pdf_path: str, batch_state: dict[str, str]) -> int:
        """Queue the photos of a slide-show PDF, less those already uploaded or
        skipped.  Returns how many were added."""
        name = os.path.basename(pdf_path)
        if not PDF_AVAILABLE:
            messagebox.showerror(
                "PDFs Not Available",
                f"Cannot read {name}: PyMuPDF is not installed.\n\n"
                "pip install pymupdf==1.28.2", parent=self.root)
            return 0
        cons = self._con_list()
        if cons is None and not messagebox.askokcancel(
                "Convention List Not Found",
                "The list of conventions was not found at:\n\n"
                f"  {self._con_list_path()}\n\n"
                "Without it, photos from the PDF will not be matched to cons: "
                "no con in the caption or tags, and no con dates.\n\n"
                "(FancyAnalyzer writes the list.  To use one somewhere else, set "
                "con_timeline_file in PhotosUploader Params.json.)\n\n"
                f"Open {name} anyway?",
                icon="warning", parent=self.root):
            self.set_status(f"{name} not opened.")
            return 0
        people = self._people_names()
        if people is None and not messagebox.askokcancel(
                "People's Names Not Found",
                "The list of people's names was not found at:\n\n"
                f"  {self._people_names_path()}\n\n"
                f"Without it, no caption will get “{PdfPhotos.LR_PROMPT}”, which marks "
                "a photo of people whose caption names none of them.\n\n"
                "(FancyAnalyzer writes the list, beside the list of conventions.)\n\n"
                f"Open {name} anyway?",
                icon="warning", parent=self.root):
            self.set_status(f"{name} not opened.")
            return 0
        self.set_status(f"Reading {name}…")
        self.root.config(cursor="watch")
        self.root.update_idletasks()
        report, close = self._pdf_progress(pdf_path)
        try:
            photos = PdfPhotos.read_pdf(pdf_path, cons, people,
                                        progress=lambda n, of: report("Reading slides", n, of))
        except Exception as e:
            close()
            logger.exception(f"Could not read {pdf_path}")
            messagebox.showerror("Cannot Read PDF", f"Could not read {name}:\n\n{e}",
                                 parent=self.root)
            self.set_status(f"Could not read {name}.")
            return 0
        finally:
            self.root.config(cursor="")
        if not photos:
            close()
            messagebox.showinfo("No Photos", f"No photos were found in {name}.",
                                parent=self.root)
            self.set_status(f"No photos in {name}.")
            return 0

        done = set(self.state_data.get(self._PDF_PROGRESS_KEY, {}).get(name, []))
        todo = [p for p in photos if p.key not in done]
        if not todo:
            close()
            if not messagebox.askyesno(
                    "All Photos Done",
                    f"All {len(photos)} photos in “{name}” have been uploaded or skipped.\n\n"
                    "Start over from the first?", parent=self.root):
                self.set_status(f"All {len(photos)} photos in {name} are done.")
                return 0
            self.state_data.get(self._PDF_PROGRESS_KEY, {}).pop(name, None)
            self._save_state_quietly()
            todo = photos
            report, close = self._pdf_progress(pdf_path)

        if self._pdf_temp_root is None:
            self._pdf_temp_root = tempfile.mkdtemp(prefix="PhotosUploader PDF ")
        folder = os.path.join(self._pdf_temp_root, Path(name).stem)
        os.makedirs(folder, exist_ok=True)
        self.root.config(cursor="watch")
        self.root.update_idletasks()
        try:
            paths = PdfPhotos.save_photos(pdf_path, todo, folder,
                                          progress=lambda n, of: report("Taking out photos", n, of))
        except Exception as e:
            close()
            logger.exception(f"Could not extract photos from {pdf_path}")
            messagebox.showerror("Cannot Read PDF",
                                 f"Could not take the photos out of {name}:\n\n{e}",
                                 parent=self.root)
            return 0
        finally:
            close()
            self.root.config(cursor="")

        added = 0
        for photo, path in zip(todo, paths):
            self._pdf_items[path] = {"pdf": name, "key": photo.key, "photo": photo}
            if self._add_single_image(path, batch_state):
                added += 1
        left_out = len(photos) - len(todo)
        self.set_status(f"Added {added} photo(s) from {name}"
                        + (f"; {left_out} already uploaded or skipped." if left_out else "."))
        return added

    # A PDF bigger than this shows its progress while it is read: the 70 MB
    # LAcon V slide show takes some five seconds
    _PDF_PROGRESS_BYTES = 10 * 1024 * 1024

    def _pdf_progress(self, pdf_path: str):
        """A progress dialog for opening a big PDF: (report, close).
        report(stage, done, total) moves it on; close() takes it down, and may
        be called more than once.  For a small PDF neither does anything."""
        try:
            big = os.path.getsize(pdf_path) > self._PDF_PROGRESS_BYTES
        except OSError:
            big = False
        if not big:
            return (lambda *_a: None), (lambda: None)

        dlg = tk.Toplevel(self.root)
        dlg.title("Opening PDF…")
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.protocol("WM_DELETE_WINDOW", lambda: None)
        dlg.config(cursor="watch")
        alive = [True]
        dlg.bind("<Destroy>", lambda _e: alive.__setitem__(0, False))
        ttk.Label(dlg, text=f"Opening  {os.path.basename(pdf_path)}",
                  padding=(16, 12, 16, 8)).pack()
        pbar = ttk.Progressbar(dlg, mode='determinate', length=320)
        pbar.pack(padx=16, pady=(0, 8))
        stage_var = tk.StringVar(value="Reading slides…")
        ttk.Label(dlg, textvariable=stage_var, foreground="gray",
                  padding=(16, 0, 16, 12)).pack()
        self._center_dialog(dlg)
        dlg.grab_set()
        dlg.update()

        def report(stage: str, done: int, total: int):
            if not alive[0]:
                return
            stage_var.set(f"{stage}: {done} of {total}")
            pbar.config(maximum=max(total, 1), value=done)
            # The work is on this thread: let the dialog draw, and keep
            # Windows from calling the program not responding
            dlg.update()

        def close():
            if alive[0]:
                dlg.grab_release()
                dlg.destroy()
        return report, close

    def _con_list(self):
        """The cons and their dates, from FancyAnalyzer's convention timeline;
        None if it cannot be found, in which case no con is looked for.  The
        "con_timeline_file" parameter overrides where it is looked for.  Not
        finding it is not remembered: the next PDF looks again, so that
        setting the parameter takes effect without a restart."""
        if not self._con_list_cache:
            path = self._con_list_path()
            try:
                self._con_list_cache.append(PdfPhotos.ConList.load(path))
            except Exception as e:
                logger.warning(f"No convention list, so no cons for PDF photos: {path}: {e}")
                return None
        return self._con_list_cache[0]

    @staticmethod
    def _con_list_path() -> Path:
        try:
            where = _store.load_op_params().get("con_timeline_file") or ""
        except Exception:
            where = ""
        return Path(where) if where else (_SCRIPT_DIR.parent / "FancyAnalyzer" / "Reports"
                                          / "Convention timeline (Fancy).txt")

    def _people_names(self):
        """The first names of fans, from FancyAnalyzer's list of people's
        names, to tell whether a caption names anyone; None if it cannot be
        found.  As with the con list, not finding it is not remembered."""
        if not self._people_cache:
            path = self._people_names_path()
            try:
                self._people_cache.append(PdfPhotos.PeopleNames.load(path))
            except Exception as e:
                logger.warning(f"No list of people's names, so no \"L-R: ??\" for PDF photos: {path}: {e}")
                return None
        return self._people_cache[0]

    def _people_names_path(self) -> Path:
        """Beside the con list: FancyAnalyzer writes both."""
        return self._con_list_path().parent / "Peoples names.txt"

    # SlideShow's face detector, bundled beside the program
    _FACE_MODEL = "face_detection_yunet_2023mar.onnx"

    def _has_faces(self, path: str) -> bool:
        item = self._pdf_items.get(path, {})
        if "faces" not in item:
            model = Path(getattr(sys, "_MEIPASS", _SCRIPT_DIR)) / self._FACE_MODEL
            item["faces"] = bool(PdfPhotos.has_faces(path, model))
        return item["faces"]

    def _mark_pdf_done(self, path: str | None):
        """A photo from a PDF has been uploaded or skipped: opening the PDF
        again will leave it out."""
        item = self._pdf_items.get(path or "")
        if not item:
            return
        done = self.state_data.setdefault(self._PDF_PROGRESS_KEY, {}).setdefault(item["pdf"], [])
        if item["key"] not in done:
            done.append(item["key"])
            self._save_state_quietly()

    def _save_state_quietly(self):
        try:
            save_state(self.state_data)
        except Exception as e:
            logger.warning(f"Could not save state: {e}")

    # -----------------------------------------------------------------------
    # Test Mode
    # -----------------------------------------------------------------------
    _TEST_ORANGE = "#ff8c00"

    def _toggle_test_mode(self):
        self._set_test_mode(not self._test_mode)

    def _set_test_mode(self, on: bool):
        """Test Mode: nothing is changed on the Piwigo site or in any lasting
        file here, and the program can otherwise be used as usual.

          Piwigo     every client the program or the shared helpers make
                     refuses whatever would change the site -- uploads, and
                     adding, renaming, moving or deleting albums -- and reads
                     as usual.  Upload goes through all its steps but the
                     sending, and the photo counts as uploaded until Test
                     Mode ends.
          This computer  the state file is not written; the shared album and
                     file caches are copies in a temp folder; auto-rename names
                     the upload but leaves the file alone; Revert's copy goes
                     in the temp folder; an uploaded photo is not overwritten
                     with Piwigo's.

        Ending it puts back what it set aside and undoes what was done in it:
        the "uploads", the PDF progress, the auto-rename numbers.  It is never
        on when the program starts."""
        global _test_mode
        if on == self._test_mode:
            return
        if on:
            self._pre_test_state = copy.deepcopy(self.state_data)
            self._test_dir = tempfile.mkdtemp(prefix="PhotosUploader Test Mode ")
            self._real_piwigo = (AlbumHierarchy.PiwigoClient,
                                 AlbumHierarchy._album_hierarchy_file,
                                 AlbumHierarchy._file_index_file)
            # The caches as they are now, under whichever name they have: looking
            # one up the usual way would rename an old-named one, which is a change
            data_dir = AlbumHierarchy._data_dir()
            copies = []
            for name in (AlbumHierarchy._ALBUM_HIERARCHY_NAME, AlbumHierarchy._FILE_INDEX_NAME):
                for existing in (data_dir / name, data_dir / AlbumHierarchy._OLD_NAMES[name]):
                    if existing.exists():
                        shutil.copy2(existing, Path(self._test_dir) / name)
                        break
                copies.append(Path(self._test_dir) / name)
            AlbumHierarchy._album_hierarchy_file = lambda: copies[0]
            AlbumHierarchy._file_index_file = lambda: copies[1]
            AlbumHierarchy.PiwigoClient = _read_only_client(self._real_piwigo[0])
            _test_mode = True
            self.test_mode_btn.config(bg=self._TEST_ORANGE, activebackground=self._TEST_ORANGE,
                                      fg="black", relief="sunken")
            self.set_status("TEST MODE: nothing will be changed on Piwigo or saved on "
                            "this computer.")
        else:
            (AlbumHierarchy.PiwigoClient, AlbumHierarchy._album_hierarchy_file,
             AlbumHierarchy._file_index_file) = self._real_piwigo
            _test_mode = False
            self.state_data = self._pre_test_state
            # A photo "uploaded" in Test Mode is as it was before: not uploaded,
            # or, if it really had been, uploaded as it really was
            for path, (before, was_dirty) in self._test_uploads.items():
                if path not in self.input_paths:
                    continue                    # gone from the queue since
                if before is None:
                    self.uploaded_info.pop(path, None)
                else:
                    self.uploaded_info[path] = before
                if was_dirty:
                    self._dirty_paths.add(path)
                idx = self.input_paths.index(path)
                selected = idx in self.input_list.curselection()
                self.input_list.delete(idx)
                self.input_list.insert(idx, self._listbox_label(path))
                if selected:
                    self.input_list.selection_set(idx)
            self._test_uploads.clear()
            shutil.rmtree(self._test_dir, ignore_errors=True)
            self._test_dir = None
            bg, active, fg = self._test_btn_colours
            self.test_mode_btn.config(bg=bg, activebackground=active, fg=fg, relief="raised")
            self.set_status("Test Mode off: what was done in it has been undone.")
        self._test_mode = on
        self._update_counts()

    # The Keep boxes a photo from a PDF ignores: its slide decides these two
    _PDF_IGNORES_KEEP = ('photo_source', 'date_of_photo')

    def _show_keep_boxes_for(self, path: str | None):
        """Grey out the Keep boxes the photo shown takes no notice of, and say
        why; ordinary photos have them back.  Whether each is ticked is not
        touched."""
        if not getattr(self, '_tt_pdf_keep', None):
            return                      # still being built
        from_pdf = bool(path) and path in self._pdf_items
        for key in self._PDF_IGNORES_KEEP:
            self._persist_checks[key].state(["disabled"] if from_pdf else ["!disabled"])
            tip = self._tt_pdf_keep[key]
            if from_pdf:
                tip.enable("Not used for photos from a PDF: the slide gives the "
                           + ("source." if key == 'photo_source' else "date."))
            else:
                tip.disable()

    def _apply_pdf_fields(self, path: str):
        """A photo from a PDF, shown for the first time: fill its fields from
        the slide.  Once the user has been on it, what they left is kept
        (in custom_data) and this does nothing."""
        item = self._pdf_items.get(path)
        if not item or path in self.custom_data:
            return
        p = item["photo"]
        # The slide's source and date, or none -- even with Keep on: a kept
        # value is whatever the field holds, so after one slide it would be
        # that slide's, carried on to the next slide that gives none.  And
        # never the file's own date, which is today's
        self.custom_vars['photo_source'].set(p.source)
        self.custom_vars['date_of_photo'].set(p.date)
        text = p.caption
        # A photo of people whose caption names none of them: ask who they are
        if p.named is False and self._has_faces(path):
            text = f"{text} {PdfPhotos.LR_PROMPT}".strip()
        caption = self.custom_vars['comments']
        caption.delete('1.0', "end")
        caption.insert('1.0', text)
        tags = [t.strip() for t in self.custom_vars['tags'].get().split(',') if t.strip()] \
            if self.persist_vars['tags'].get() else []
        if p.tags and p.tags not in tags:
            tags.append(p.tags)
        # A photo of people: who is who is for someone to say, even where the
        # slide names them -- it does not say who is where
        if self._has_faces(path) and 'Needs-ID' not in tags:
            tags.append('Needs-ID')
        self.custom_vars['tags'].set(', '.join(tags))
        self._validate_caption_field()
        self._validate_date_field()
        if p.notes:
            self.set_status(f"Slide {p.page}: " + "  ".join(p.notes))


    def _add_folder(self, folder: str, batch_state: dict[str, str] | None = None) -> int:
        if batch_state is None:
            batch_state = {}
        added = 0
        for root_dir, _, files in os.walk(folder):
            for f in sorted(files):
                if Path(f).suffix.lower() in IMAGE_EXTENSIONS:
                    full = os.path.join(root_dir, f)
                    if self._add_single_image(full, batch_state):
                        added += 1
        return added

    def _listbox_label(self, path: str) -> str:
        """Return the label to display for a queue entry."""
        label = os.path.basename(path)
        if path in self.uploaded_info and path not in self._dirty_paths:
            label += "  (uploaded)"
        return label

    def _find_name_conflict(self, path: str):
        """Return the existing input path whose basename matches path, or None."""
        name = os.path.basename(path)
        for existing in self.input_paths:
            if os.path.basename(existing) == name:
                return existing
        return None

    def _show_conflict_dialog(self, new_path: str, existing_path: str,
                              batch_state: dict[str, str]) -> str:
        """Ask the user how to resolve a filename conflict.

        Returns 'skip' or 'replace'.  Sets batch_state['all'] to the chosen
        base action when the user picks Skip All or Replace All.
        """
        if batch_state.get('all'):
            return batch_state['all']

        name = os.path.basename(new_path)
        dlg = tk.Toplevel(self.root)
        dlg.title("Filename Conflict")
        dlg.resizable(False, False)
        dlg.grab_set()

        dlg.geometry("500x150")
        self._center_dialog(dlg)

        msg = (f'A file named "{name}" is already in the input queue.\n\n'
               f'Existing:  {existing_path}\n'
               f'New:         {new_path}')
        ttk.Label(dlg, text=msg, padding=(12, 10, 12, 6),
                  wraplength=476, justify="left").pack()

        result = tk.StringVar(value='skip')

        btn_frame = ttk.Frame(dlg, padding=(12, 0, 12, 12))
        btn_frame.pack()

        def choose(action):
            result.set(action)
            if action in ('skip_all', 'replace_all'):
                batch_state['all'] = action.replace('_all', '')
            dlg.destroy()

        ttk.Button(btn_frame, text="Skip",
                   command=lambda: choose('skip')).pack(side="left", padx=4)
        ttk.Button(btn_frame, text="Skip All",
                   command=lambda: choose('skip_all')).pack(side="left", padx=4)
        ttk.Button(btn_frame, text="Replace",
                   command=lambda: choose('replace')).pack(side="left", padx=4)
        ttk.Button(btn_frame, text="Replace All",
                   command=lambda: choose('replace_all')).pack(side="left", padx=4)

        dlg.wait_window()
        action = result.get()
        return 'skip' if action in ('skip', 'skip_all') else 'replace'

    def _add_single_image(self, path: str, batch_state: dict[str, str]) -> bool:
        """Add one image to the input queue, handling name conflicts.

        Returns True if the image was added.
        """
        if path in self.input_paths:
            return False  # exact duplicate — skip silently

        existing = self._find_name_conflict(path)
        if existing:
            action = self._show_conflict_dialog(path, existing, batch_state)
            if action == 'skip':
                return False
            # replace: remove the existing entry
            idx = self.input_paths.index(existing)
            self.input_paths.pop(idx)
            self.input_list.delete(idx)

        self.input_paths.append(path)
        self._dirty_paths.add(path)
        self.input_list.insert("end", self._listbox_label(path))
        return True

    # -----------------------------------------------------------------------
    # Queue management
    # -----------------------------------------------------------------------
    def remove_selected_input(self):
        sel = list(self.input_list.curselection())
        if not sel:
            return
        unuploaded = [self.input_paths[i] for i in sel
                      if self.input_paths[i] in self._dirty_paths]
        if unuploaded:
            names = "\n  • ".join(os.path.basename(p) for p in unuploaded[:10])
            if len(unuploaded) > 10:
                names += f"\n  … and {len(unuploaded) - 10} more"
            if not messagebox.askyesno(
                "Remove Unuploaded Photo(s)?",
                f"The following photo(s) have not been uploaded:\n  • {names}\n\n"
                "Remove them anyway?",
                default=messagebox.NO, parent=self.root,
            ):
                return
        first_removed = sel[0]
        for i in reversed(sel):
            removed = self.input_paths.pop(i)
            self.uploaded_info.pop(removed, None)
            self._dirty_paths.discard(removed)
            self._user_edited_paths.discard(removed)
            self.input_list.delete(i)
        self._update_counts()
        if self.input_paths:
            next_idx = min(first_removed, len(self.input_paths) - 1)
            self.input_list.selection_clear(0, "end")
            self.input_list.selection_set(next_idx)
            self.input_list.see(next_idx)
            self._save_current_custom_fields()
            self.current_photo = self.input_paths[next_idx]
            self._load_photo(self.current_photo)
        else:
            self._clear_viewer()

    def remove_all_input(self):
        unuploaded = [p for p in self.input_paths if p in self._dirty_paths]
        if unuploaded:
            if not messagebox.askyesno(
                "Remove All — Unuploaded Photos?",
                f"{len(unuploaded)} photo(s) have not been uploaded. Remove all anyway?",
                default=messagebox.NO, parent=self.root,
            ):
                return
        self.input_paths.clear()
        self.uploaded_info.clear()
        self._dirty_paths.clear()
        self._user_edited_paths.clear()
        self.input_list.delete(0, "end")
        self._clear_viewer()
        self._update_counts()

    def sort_input(self):
        if not self.input_paths:
            return
        self.input_paths.sort(key=lambda p: os.path.basename(p).lower())
        self.input_list.delete(0, "end")
        for p in self.input_paths:
            self.input_list.insert("end", self._listbox_label(p))
        # Re-select the current photo if there is one
        if self.current_photo and self.current_photo in self.input_paths:
            idx = self.input_paths.index(self.current_photo)
            self.input_list.selection_set(idx)
            self.input_list.see(idx)

    def _move_item(self, listbox, direction):
        sel = listbox.curselection()
        if not sel:
            return
        i = sel[0]
        j = i + direction
        if j < 0 or j >= listbox.size():
            return
        self.input_paths[i], self.input_paths[j] = self.input_paths[j], self.input_paths[i]
        for pos in (min(i, j), max(i, j)):
            listbox.delete(pos)
            listbox.insert(pos, self._listbox_label(self.input_paths[pos]))
        listbox.selection_clear(0, "end")
        listbox.selection_set(j)

    def open_output_folder(self):
        def on_select(album_id, fullname):
            self.upload_album_id = album_id
            self.upload_album_var.set(fullname)
            self.set_status(f"Upload album set to: {fullname}")
        AlbumHierarchy.pick_album(self.root, self.set_status, on_select,
                                  title="Select Upload Album",
                                  selected_id=self.upload_album_id)

    # -----------------------------------------------------------------------
    # Photo selection & display
    # -----------------------------------------------------------------------
    def _on_input_select(self, event):
        sel = self.input_list.curselection()
        if sel:
            selected_path = self.input_paths[sel[0]]
            if selected_path == self.current_photo:
                # Programmatic selection_set (e.g. after auto-rename updates the list
                # entry) re-fires <<ListboxSelect>>.  The file is already loaded; skip.
                return
            if not self._nav_guard and not self._ok_to_leave_current():
                # Restore selection to the currently-loaded photo
                self.input_list.selection_clear(0, "end")
                if self.current_photo in self.input_paths:
                    self.input_list.selection_set(
                        self.input_paths.index(self.current_photo))
                return
            if 'comments' in self.persist_vars:
                self.persist_vars['comments'].set(False)
            self._save_current_custom_fields()
            self.current_photo = selected_path
            if selected_path in self.uploaded_info:
                self._download_and_load_uploaded(selected_path)
            else:
                self._load_photo(self.current_photo)
                self._copy_filename_to_caption(self.current_photo)
                self._apply_auto_rename_preview(self.current_photo)
        else:
            self._update_button_states()

    def _download_and_load_uploaded(self, path: str):
        """Download a previously-uploaded photo from Piwigo and display it."""
        info = self.uploaded_info.get(path, {})
        image_id = info.get('image_id', 0)
        if not image_id or self._test_mode:
            # The local file: in Test Mode it must not be overwritten with Piwigo's
            self._load_photo(path)
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("Downloading…")
        dlg.resizable(False, False)
        dlg.grab_set()
        dlg.protocol("WM_DELETE_WINDOW", lambda: None)
        dlg_alive = [True]
        dlg.bind("<Destroy>", lambda _e: dlg_alive.__setitem__(0, False))
        ttk.Label(dlg, text=f"Downloading from Piwigo…",
                  padding=(16, 12, 16, 8)).pack()
        pbar = ttk.Progressbar(dlg, mode='indeterminate', length=260)
        pbar.pack(padx=16, pady=(0, 12))
        pbar.start(12)
        self._center_dialog(dlg)

        target_path = path  # local path to overwrite with downloaded content

        def worker():
            try:
                creds = _store.load_credentials()
                client = AlbumHierarchy.PiwigoClient(
                    creds['url'], creds['username'], creds['password'],
                    verify_ssl=creds.get('verify_ssl', True),
                )
                client.login(creds['username'], creds['password'])
                content, _ = client.download_image(image_id)
                client.logout()
                with open(target_path, 'wb') as f:
                    f.write(content)
                self.root.after(0, lambda: finish_ok())
            except Exception as exc:
                self.root.after(0, lambda: finish_err(str(exc)))

        def finish_ok():
            if dlg_alive[0]:
                pbar.stop(); dlg.grab_release(); dlg.destroy()
            self._load_photo(target_path)

        def finish_err(err):
            if dlg_alive[0]:
                pbar.stop(); dlg.grab_release(); dlg.destroy()
            # Fall back to local file if it still exists, otherwise warn
            if os.path.exists(path):
                self._load_photo(path)
            else:
                messagebox.showwarning("Download Failed",
                                       f"Could not download from Piwigo:\n{err}\n\n"
                                       "The local file may have been moved or deleted.",
                                       parent=self.root)

        threading.Thread(target=worker, daemon=True).start()

    def _skip_photo(self):
        """Move to the next photo without uploading the current one (leaves it in queue)."""
        if not self.current_photo or not self.input_paths:
            return
        try:
            idx = self.input_paths.index(self.current_photo)
        except ValueError:
            return
        self._mark_pdf_done(self.current_photo)

        next_idx = idx + 1
        if next_idx >= len(self.input_paths):
            self._end_of_queue()
            return

        self._save_current_custom_fields()
        self.input_list.selection_clear(0, "end")
        self._select_queue_index(next_idx)
        self.current_photo = self.input_paths[next_idx]
        self._load_photo(self.current_photo)
        self._copy_filename_to_caption(self.current_photo)
        self._apply_auto_rename_preview(self.current_photo)

    # -----------------------------------------------------------------------
    # Queue navigation
    # -----------------------------------------------------------------------
    def _select_queue_index(self, idx: int):
        """Select the item at idx in the input queue with smart scrolling."""
        n = len(self.input_paths)
        if n == 0 or idx < 0 or idx >= n:
            return
        lb = self.input_list
        lb.selection_clear(0, "end")
        lb.selection_set(idx)

        # Smart scrolling: cursor moves down first half, then list scrolls, then cursor moves last
        top_frac, bot_frac = lb.yview()
        visible_count = max(1, round((bot_frac - top_frac) * n))
        first_visible = round(top_frac * n)
        mid_abs = first_visible + visible_count // 2
        last_item = n - 1
        last_visible = first_visible + visible_count - 1

        if idx <= mid_abs or last_visible >= last_item:
            lb.see(idx)
        else:
            target_top = idx - visible_count // 2
            target_top = max(0, min(target_top, last_item - visible_count + 1))
            lb.yview_moveto(target_top / n)

    def _nav_prev(self, _event=None):
        """Move selection to the previous item in the input queue."""
        if not self._ok_to_leave_current():
            return
        sel = self.input_list.curselection()
        idx = sel[0] - 1 if sel else len(self.input_paths) - 1
        if 0 <= idx < len(self.input_paths):
            self._go_to_queue_index(idx)

    def _go_to_queue_index(self, idx: int):
        """Select idx in the queue and load its photo.  A selection made in
        code raises no <<ListboxSelect>>, so _on_input_select is called here;
        the leave-check has been done by the caller, hence the guard."""
        self._nav_guard = True
        try:
            self._select_queue_index(idx)
            self._on_input_select(None)
        finally:
            self._nav_guard = False

    def _nav_next(self, _event=None):
        """Move selection to the next item in the input queue.  Moving past the
        last one is the end of the queue: see _end_of_queue."""
        if not self._ok_to_leave_current():
            return
        sel = self.input_list.curselection()
        idx = sel[0] + 1 if sel else 0
        if sel and idx == len(self.input_paths):
            self._end_of_queue()
            return
        if 0 <= idx < len(self.input_paths):
            self._go_to_queue_index(idx)

    def _end_of_queue(self):
        """The user has moved past the last photo.  If every photo is uploaded,
        the queue is cleared, as after the last upload.  If not, offer to go to
        the first one that isn't -- and declining clears the queue anyway."""
        not_uploaded = [p for p in self.input_paths if p in self._dirty_paths]
        if not not_uploaded:
            self._clear_queue(f"All {len(self.input_paths)} photo(s) uploaded — queue cleared.")
            return
        names = "\n  • ".join(os.path.basename(p) for p in not_uploaded[:10])
        if len(not_uploaded) > 10:
            names += f"\n  … and {len(not_uploaded) - 10} more"
        first = os.path.basename(not_uploaded[0])
        answer = messagebox.askyesnocancel(
            "End of Queue",
            f"This is the end of the queue, but {len(not_uploaded)} photo(s) "
            f"have not been uploaded:\n  • {names}\n\n"
            f"Yes — go to the first of them ({first})\n"
            "No — clear the queue anyway (the files themselves are not touched)\n"
            "Cancel — stay where you are",
            parent=self.root,
        )
        if answer is None:
            return
        if answer:
            self._go_to_queue_index(self.input_paths.index(not_uploaded[0]))
            return
        self._clear_queue(f"Queue cleared — {len(not_uploaded)} photo(s) were not uploaded.")

    def _clear_queue(self, status: str):
        """Empty the input queue and the viewer, and say why in the status bar."""
        self.input_paths.clear()
        self.uploaded_info.clear()
        self._dirty_paths.clear()
        self._user_edited_paths.clear()
        self.input_list.delete(0, "end")
        self._update_counts()
        self._clear_viewer()
        self.set_status(status)

    def _revert_photo(self):
        """Create a new, unchanged copy of the photo (prefer original from input queue).

        Finds a matching filename in the input queue and copies that file; if none
        is found, duplicates the currently displayed file. The new file is added
        to the input queue and selected for viewing.
        """
        if not self.current_photo:
            self.set_status("No photo selected to revert.")
            return

        base_name = os.path.basename(self.current_photo)

        # Prefer original from input queue (left column)
        source = None
        for p in self.input_paths:
            if os.path.basename(p) == base_name:
                source = p
                break

        # If not found, warn that the copy may not be clean and ask to proceed
        if not source:
            if not messagebox.askyesno(
                "Revert",
                "No unmodified original was found in the input queue.\n\n"
                "The current file may already have had metadata written to it.\n\n"
                "Copy it anyway?",
                parent=self.root,
            ):
                return
            source = self.current_photo

        src_dir = os.path.dirname(source) or '.'
        if self._test_mode:
            src_dir = self._test_dir    # not a lasting file beside the original
        name, ext = os.path.splitext(base_name)
        # Generate a unique filename in the same directory
        i = 1
        while True:
            candidate = f"{name} (revert){'' if i == 1 else f' {i}'}{ext}"
            dest = os.path.join(src_dir, candidate)
            if not os.path.exists(dest):
                break
            i += 1

        try:
            shutil.copy2(source, dest)
        except Exception as e:
            messagebox.showerror("Revert Failed",
                                 f"Failed to create revert copy:\n{e}")
            self.set_status("Revert failed.")
            return

        # Add to input queue and select
        if dest not in self.input_paths:
            self.input_paths.append(dest)
            self.input_list.insert("end", os.path.basename(dest))
        new_idx = self.input_paths.index(dest)
        self.input_list.selection_clear(0, "end")
        self.input_list.selection_set(new_idx)
        self.input_list.see(new_idx)
        self._update_counts()
        self.set_status(f"Revert: added {os.path.basename(dest)} to input queue.")
        self._save_current_custom_fields()
        self.current_photo = dest
        self._load_photo(self.current_photo)

    # -----------------------------------------------------------------------
    # Auto Rename
    # -----------------------------------------------------------------------
    def _on_auto_rename_changed(self):
        """Text box changed — reset confirmation so the warning shows on next load.

        If the field transitions from empty to non-empty while a photo is already
        loaded in the viewer, deselect it so the next click re-runs _load_photo
        (and therefore _handle_auto_rename) on that same photo.
        """
        self._auto_rename_confirmed = False
        now_non_empty = bool(self.auto_rename_var.get().strip())
        if now_non_empty and self._auto_rename_field_was_empty and self.current_photo:
            # Save any edits the user may have made, then put the photo back
            # in the queue unselected so clicking it triggers the rename.
            self._save_current_custom_fields()
            self.input_list.selection_clear(0, "end")
            self._clear_viewer()   # sets current_photo = None
        self._auto_rename_field_was_empty = not now_non_empty

    def _auto_rename_prefix(self) -> str:
        """Return the current prefix: the auto-rename box value with any trailing digits stripped."""
        text = self.auto_rename_var.get().strip()
        i = len(text)
        while i > 0 and text[i - 1].isdigit():
            i -= 1
        return text[:i]

    def _auto_rename_next_counter(self, prefix: str) -> int:
        """Return the next counter value for prefix.
        Does NOT persist — caller must call save_state() after a successful rename."""
        counts: dict = self.state_data.setdefault("auto_rename_counts", {})
        return counts.get(prefix, 99) + 1

    def _handle_auto_rename(self, path: str) -> str | None:
        """Load-time check: requests first-use confirmation only.
        All rename work is deferred to upload time — nothing is touched here."""
        if not self.auto_rename_var.get().strip():
            return path
        if self._auto_rename_confirmed or path in self.uploaded_info:
            return path
        if path in self._pdf_items:
            return path                 # named for its PDF and slide, not auto-renamed
        if not messagebox.askyesno(
                "Auto Rename Active",
                "Auto Renaming is in effect. File names will be changed at upload time.\n\n"
                "Please confirm you want this.",
                parent=self.root):
            self.input_list.selection_clear(0, "end")
            self._clear_viewer()
            return None
        self._auto_rename_confirmed = True
        return path

    def _load_photo(self, path: str):
        # Snapshot dirty state before loading so we can undo spurious marks.
        was_dirty       = path in self._dirty_paths
        was_user_edited = path in self._user_edited_paths
        self._loading_fields = True
        try:
            path = self._handle_auto_rename(path)
            if path is None:
                return
            self.photo_label_var.set(os.path.basename(path))
            self._display_photo(path)
            self._set_restoration_base()
            self._load_exif(path)
            self._load_iptc(path)
            self._apply_file_date_fallback(path)
            self._refresh_exif_tree()
            self._load_custom_fields(path)
            self._apply_pdf_fields(path)
            self._show_keep_boxes_for(path)
            self.path_var.set(path)
            self._validate_caption_field()
            self.rotate_right_btn.config(state="normal")
            self.rotate_left_btn.config(state="normal")
            self.rotate_180_btn.config(state="normal")
        finally:
            self._loading_fields = False
        # _load_custom_fields and _load_iptc write to tk.Text widgets, which
        # queues <<Modified>> events that fire *after* _loading_fields is False.
        # _mark_current_dirty then sees them as genuine user edits.  Schedule a
        # one-tick cleanup to discard those spurious marks.
        def _post_load_cleanup(p=path):
            if self.current_photo == p:
                if not was_dirty:
                    self._dirty_paths.discard(p)
                if not was_user_edited:
                    self._user_edited_paths.discard(p)
        self.root.after(0, _post_load_cleanup)

    def _display_photo(self, path: str):
        if not PIL_AVAILABLE:
            self.canvas.delete('all')
            self.canvas.create_text(200, 150, text="Pillow not installed", fill='white')
            return
        try:
            try:
                current_mtime = os.path.getmtime(path)
            except OSError:
                current_mtime = None
            # Compare mtimes as integer milliseconds to avoid floating-point
            # rounding differences on NTFS (which has 100ns resolution but
            # Python's os.path.getmtime() returns a float).
            def _mtime_ms(t):
                return None if t is None else int(t * 1000)
            if path != self._cached_image_path or _mtime_ms(current_mtime) != _mtime_ms(self._cached_image_mtime):
                if self._cached_image is not None:
                    self._cached_image.close()
                self._cached_image = Image.open(path)  # type: ignore[possibly-undefined]
                self._cached_image_path = path
                self._cached_image_mtime = current_mtime
                self.photo_dim_var.set(
                    f"{self._cached_image.width} × {self._cached_image.height} px"
                    f"  |  {self._cached_image.mode}")
            img = self._cached_image
            cw = max(self.canvas.winfo_width(), 100)
            ch = max(self.canvas.winfo_height(), 100)
            # Compute scaled size preserving aspect ratio, then resize into a new
            # image — avoids copying the full-resolution buffer just to thumbnail it.
            iw, ih = img.size  # type: ignore[possibly-undefined]
            scale = min(cw / iw, ch / ih, 1.0)
            tw, th = max(1, int(iw * scale)), max(1, int(ih * scale))
            thumb = img.resize((tw, th), Image.Resampling.LANCZOS)  # type: ignore[possibly-undefined]
            self.photo_image = ImageTk.PhotoImage(thumb)
            ix = cw // 2 - tw // 2
            iy = ch // 2 - th // 2
            self._photo_display_rect = (ix, iy, ix + tw, iy + th)
            self._crop_rect_id = None   # canvas.delete('all') below removes it
            self.canvas.delete('all')
            self.canvas.create_image(cw // 2, ch // 2,
                                     anchor="center",
                                     image=self.photo_image)
        except Exception as e:
            if self._cached_image is not None:
                self._cached_image.close()
            self._cached_image = None
            self._cached_image_path = None
            self._cached_image_mtime = None
            self._photo_display_rect = None
            self._crop_rect_id = None
            self.canvas.delete('all')
            self.canvas.create_text(10, 10, anchor="nw",
                                    text=f"Cannot display image:\n{e}",
                                    fill='red', font=('TkDefaultFont', 10))

    def _on_canvas_resize(self, event):
        if self.current_photo:
            self._display_photo(self.current_photo)

    def _rotate_photo_viewer(self, degrees: int):
        """Rotate the displayed photo clockwise by degrees (90, -90, or 180)."""
        if self._cached_image is None or not self.current_photo:
            return
        self._mark_current_dirty()
        self._clear_crop_rect()
        self._edit_history.append(self._cached_image.copy())
        self.undo_btn.config(state="normal")
        img = self._cached_image
        if img.mode not in ("RGB", "RGBA"):
            img = img.convert("RGB")
        # PIL rotates counter-clockwise, so negate for clockwise behaviour
        self._cached_image = img.rotate(-degrees, expand=True)
        self.photo_dim_var.set(
            f"{self._cached_image.width} \u00d7 {self._cached_image.height} px"
            f"  |  {self._cached_image.mode}")
        self._set_restoration_base()
        # Keep path/mtime so _display_photo uses the modified in-memory image
        self._display_photo(self.current_photo)
        direction = "right" if degrees == 90 else ("left" if degrees == -90 else "180°")
        self.set_status(f"Rotated {direction}")

    # ── Crop drag / apply ────────────────────────────────────────────────────

    def _on_crop_start(self, event):
        r = self._photo_display_rect
        if r is None:
            self._crop_start = None
            return
        px0, py0, px1, py1 = r
        self._clear_crop_rect()
        self._crop_start = (max(px0, min(event.x, px1)),
                            max(py0, min(event.y, py1)))

    def _on_crop_drag(self, event):
        if self._crop_start is None:
            return
        r = self._photo_display_rect
        if r is None:
            return
        px0, py0, px1, py1 = r
        cx = max(px0, min(event.x, px1))
        cy = max(py0, min(event.y, py1))
        if self._crop_rect_id is not None:
            self.canvas.delete(self._crop_rect_id)
        sx, sy = self._crop_start
        self._crop_rect_id = self.canvas.create_rectangle(
            sx, sy, cx, cy, outline="red", width=2)

    def _on_crop_release(self, event):
        if self._crop_start is None:
            return
        r = self._photo_display_rect
        if r is None:
            return
        px0, py0, px1, py1 = r
        cx = max(px0, min(event.x, px1))
        cy = max(py0, min(event.y, py1))
        sx, sy = self._crop_start
        self._crop_start = None
        if abs(cx - sx) < 4 or abs(cy - sy) < 4:
            self._clear_crop_rect()
            return
        if self._crop_rect_id is not None:
            self.canvas.delete(self._crop_rect_id)
        self._crop_rect_id = self.canvas.create_rectangle(
            min(sx, cx), min(sy, cy), max(sx, cx), max(sy, cy),
            outline="red", width=2)
        self.crop_btn.config(state="normal")
        self.set_status("Crop region selected — click Crop to apply, Esc to cancel.")

    def _clear_crop_rect(self, _event=None):
        if self._crop_rect_id is not None:
            self.canvas.delete(self._crop_rect_id)
            self._crop_rect_id = None
        self._crop_start = None
        self.crop_btn.config(state="disabled")

    def _crop_photo_viewer(self):
        if self._cached_image is None or self._crop_rect_id is None:
            return
        r = self._photo_display_rect
        if r is None:
            return
        coords = self.canvas.coords(self._crop_rect_id)
        if not coords or len(coords) < 4:
            return
        cx0, cy0, cx1, cy1 = [int(v) for v in coords]
        cx0, cx1 = min(cx0, cx1), max(cx0, cx1)
        cy0, cy1 = min(cy0, cy1), max(cy0, cy1)
        px0, py0, px1, py1 = r
        pw, ph = px1 - px0, py1 - py0
        iw, ih = self._cached_image.size
        ix0 = max(0, int((cx0 - px0) / pw * iw))
        iy0 = max(0, int((cy0 - py0) / ph * ih))
        ix1 = min(iw, int((cx1 - px0) / pw * iw))
        iy1 = min(ih, int((cy1 - py0) / ph * ih))
        if ix1 <= ix0 or iy1 <= iy0:
            self.set_status("Crop region too small.")
            return
        self._mark_current_dirty()
        self._edit_history.append(self._cached_image.copy())
        self.undo_btn.config(state="normal")
        self._cached_image = self._cached_image.crop((ix0, iy0, ix1, iy1))
        self._set_restoration_base()
        self._clear_crop_rect()
        self._display_photo(self.current_photo)
        self.set_status(f"Cropped to {ix1 - ix0}\u00d7{iy1 - iy0} px")

    def _undo_edit_viewer(self):
        """Revert the last rotate or crop operation."""
        if not self._edit_history:
            return
        self._cached_image = self._edit_history.pop()
        self._clear_crop_rect()
        self._set_restoration_base()
        self._display_photo(self.current_photo)
        if not self._edit_history:
            self.undo_btn.config(state="disabled")
        self.set_status("Undo applied.")

    # -----------------------------------------------------------------------
    # Photo restoration  (OpenCV)
    # -----------------------------------------------------------------------
    def _on_restoration_change(self, *_):
        """Debounce: wait 120 ms after last slider move before processing."""
        if self._resetting_sliders:
            return
        if self._restore_after_id is not None:
            self.root.after_cancel(self._restore_after_id)
        self._restore_after_id = self.root.after(120, self._apply_restoration_bg)

    def _apply_restoration_bg(self):
        """Kick off restoration in a background thread."""
        self._restore_after_id = None
        if not PhotoRestoration.CV2_AVAILABLE or self._restoration_base is None:
            if not PhotoRestoration.CV2_AVAILABLE:
                self.set_status("opencv-python not installed — pip install opencv-python")
            return
        self._restore_generation += 1
        gen      = self._restore_generation
        exposure = self._restore_exposure_var.get()
        contrast = self._restore_contrast_var.get()
        red_cast = self._restore_red_var.get()
        sharpen  = self._restore_sharpen_var.get()
        base     = self._restoration_base.copy()

        def worker():
            try:
                result = PhotoRestoration.opencv_restore(base, exposure, contrast, red_cast, sharpen)
                self.root.after(0, lambda: self._apply_restoration_result(result, gen))
            except Exception as exc:
                self.root.after(0, lambda e=exc: self.set_status(f"Restoration error: {e}"))

        threading.Thread(target=worker, daemon=True).start()

    def _apply_restoration_result(self, result: "Image.Image", gen: int):
        """Called on main thread when the background worker finishes."""
        if gen != self._restore_generation:
            return
        self._cached_image = result
        if self.current_photo:
            self._display_photo(self.current_photo)

    def _reset_restoration(self):
        """Reset all restoration sliders and restore the base image."""
        if self._restore_after_id is not None:
            self.root.after_cancel(self._restore_after_id)
            self._restore_after_id = None
        self._restore_generation += 1
        self._resetting_sliders = True
        try:
            self._restore_exposure_var.set(0.0)
            self._restore_contrast_var.set(0.0)
            self._restore_red_var.set(0.0)
            self._restore_sharpen_var.set(0.0)
            for vv in self._restore_val_vars.values():
                vv.set("0")
        finally:
            self._resetting_sliders = False
        if self._restoration_base is not None:
            self._cached_image = self._restoration_base.copy()
            if self.current_photo:
                self._display_photo(self.current_photo)
        self.set_status("Restoration reverted.")

    def _set_restoration_base(self):
        """Snapshot the current image as the restoration baseline and reset sliders.
        Call after any geometric edit or on photo load."""
        if self._restore_after_id is not None:
            self.root.after_cancel(self._restore_after_id)
            self._restore_after_id = None
        self._restore_generation += 1
        self._resetting_sliders = True
        try:
            self._restore_exposure_var.set(0.0)
            self._restore_contrast_var.set(0.0)
            self._restore_red_var.set(0.0)
            self._restore_sharpen_var.set(0.0)
            for vv in self._restore_val_vars.values():
                vv.set("0")
        finally:
            self._resetting_sliders = False
        if self._cached_image is not None:
            self._restoration_base = self._cached_image.copy()
        else:
            self._restoration_base = None

    def _open_caption_editor(self, _event=None):
        """Open a popup showing the photo at a larger size with an editable caption.

        Ctrl+click on the canvas triggers this.  Clicking anywhere on the photo
        inside the popup closes it and writes the caption back to Custom Fields.
        """
        if not self.current_photo or not PIL_AVAILABLE:
            return

        # Only one caption editor at a time
        if getattr(self, '_caption_editor_open', False):
            return
        self._caption_editor_open = True

        win = tk.Toplevel(self.root)
        win.title("Caption Editor")
        win.resizable(True, True)
        win.lift()
        win.attributes("-topmost", True)
        win.after(100, lambda: win.attributes("-topmost", False))

        # ── Selectable filename heading ──────────────────────────────────────
        heading_var = tk.StringVar(value=os.path.basename(self.current_photo))
        heading_entry = tk.Entry(win, textvariable=heading_var, state="readonly",
                                 readonlybackground=win.cget("bg"),
                                 relief="flat", font=('TkDefaultFont', 10, 'bold'),
                                 justify="center")
        heading_entry.pack(fill="x", padx=8, pady=(8, 2))

        # ── Photo canvas ────────────────────────────────────────────────────
        photo_canvas = tk.Canvas(win, bg='#1a1a1a', cursor='hand2')
        photo_canvas.pack(fill="both", expand=True, padx=8, pady=(2, 4))

        # Keep a reference so GC doesn't collect the PhotoImage
        _popup_image_ref = [None]

        def _render_popup(event=None):
            if self._cached_image is None:
                return
            cw = max(photo_canvas.winfo_width(), 100)
            ch = max(photo_canvas.winfo_height(), 100)
            iw, ih = self._cached_image.size
            scale = min(cw / iw, ch / ih, 1.0)
            tw = max(1, int(iw * scale))
            th = max(1, int(ih * scale))
            thumb = self._cached_image.resize(  # type: ignore[possibly-undefined]
                (tw, th), Image.Resampling.LANCZOS)
            _popup_image_ref[0] = ImageTk.PhotoImage(thumb)
            photo_canvas.delete('all')
            photo_canvas.create_image(cw // 2, ch // 2, anchor="center",
                                      image=_popup_image_ref[0])

        photo_canvas.bind('<Configure>', _render_popup)

        # ── Caption text box ─────────────────────────────────────────────────
        cap_frame = ttk.Frame(win, padding=(8, 0, 8, 8))
        cap_frame.pack(fill="x")
        ttk.Label(cap_frame, text="Caption:").pack(side="left", padx=(0, 6))
        cap_text = tk.Text(cap_frame, height=3, wrap="word",
                           font=('TkDefaultFont', 10))
        cap_text.pack(side="left", fill="x", expand=True)

        # Initialise with current caption
        current_caption = self.custom_vars['comments'].get('1.0', "end").strip()
        cap_text.insert('1.0', current_caption)
        cap_text.focus_set()

        def _commit_and_close(_event=None):
            new_caption = cap_text.get('1.0', "end").strip()
            comments_widget = self.custom_vars['comments']
            comments_widget.delete('1.0', "end")
            if new_caption:
                comments_widget.insert('1.0', new_caption)
            # Trigger validation / EXIF sync via the <<Modified>> binding
            comments_widget.edit_modified(True)
            self._caption_editor_open = False
            win.destroy()

        photo_canvas.bind('<Button-1>', _commit_and_close)

        win.protocol("WM_DELETE_WINDOW", _commit_and_close)

        # Size the window to 75% of the main window and centre it over the main window.
        # Using the main window's position ensures the popup appears on the same monitor.
        self.root.update_idletasks()
        rw = self.root.winfo_width()
        rh = self.root.winfo_height()
        rx = self.root.winfo_rootx()
        ry = self.root.winfo_rooty()
        pw = max(500, int(rw * 0.75))
        ph = max(400, int(rh * 0.75))
        px = rx + (rw - pw) // 2
        py = ry + (rh - ph) // 2
        win.geometry(f"{pw}x{ph}+{px}+{py}")

    # -----------------------------------------------------------------------
    # EXIF
    # -----------------------------------------------------------------------
    def _register_field_link(self, custom_key: str, exif_key: str | None,
                             iptc_tag: tuple, validate_fn=None):
        """Register a link between a custom StringVar field, an EXIF
        display-name key, and an IPTC tag tuple (e.g. (2, 80)).

        Changes to the custom field propagate into _exif_data and refresh
        the metadata tree.  validate_fn(value: str) -> truthy is called on
        non-empty values; falsy result suppresses the update.

        Must be called after self.custom_vars has been built.
        Descriptor is also used by _load_iptc for initial population.
        """
        link = {
            'custom_key':  custom_key,
            'exif_key':    exif_key,
            'iptc_tag':    iptc_tag,
            'validate_fn': validate_fn,
            'syncing':     False,
        }
        self._field_links.append(link)

        def _on_custom_changed(*_):
            if link['syncing']:
                return
            value = self.custom_vars[custom_key].get().strip()
            # Empty value always clears the EXIF field; non-empty must pass validation
            if value and validate_fn is not None and not validate_fn(value):
                return
            link['syncing'] = True
            try:
                if exif_key is not None:
                    self._exif_data[exif_key] = value
                self._refresh_exif_tree()
            finally:
                link['syncing'] = False

        self.custom_vars[custom_key].trace_add('write', _on_custom_changed)

    def _load_exif(self, path: str):
        self.exif_tree.delete(*self.exif_tree.get_children())
        self._exif_data = {}
        if not PIL_AVAILABLE:
            return
        owned = self._cached_image_path != path
        try:
            img = Image.open(path) if owned else self._cached_image  # type: ignore[possibly-undefined]
            if img is None:
                return
            raw = img._getexif() if hasattr(img, '_getexif') else None
            if raw:
                for tag_id, val in raw.items():
                    tag = ExifTags.TAGS.get(tag_id, str(tag_id))
                    if isinstance(val, bytes):
                        val = val.decode('utf-8', errors='replace')
                    elif isinstance(val, tuple) and len(val) == 2:
                        val = f"{val[0]}/{val[1]} ({val[0]/val[1]:.4f})"
                    display_tag = EXIF_TAG_NAMES.get(tag, tag)
                    self._exif_data[display_tag] = str(val)
                    s = str(val)
                    self.exif_tree.insert('', "end", values=(display_tag, s[:120] + '…' if len(s) > 120 else s))
            else:
                self.exif_tree.insert('', "end", values=('(No EXIF data)', ''))
        except Exception as e:
            self.exif_tree.insert('', "end", values=('Error reading EXIF', str(e)))
        finally:
            if owned and img is not None:
                img.close()

    _MONTH_MAP      = DateUtils.MONTH_MAP
    _2DY_CUTOFF     = DateUtils.TWO_DIGIT_CUTOFF
    _DATE_MIN_YEAR  = DateUtils.DATE_MIN_YEAR
    _DATE_MAX_YEAR  = DateUtils.DATE_MAX_YEAR

    @staticmethod
    def _expand_year(yy: int) -> int:
        return DateUtils.expand_year(yy)

    def _parse_date(self, text: str) -> "datetime | None":
        return DateUtils.parse_date(text)

    def _load_iptc(self, path: str):
        """Read IPTC Date Created (2#055) and populate the date_of_photo field.

        If the IPTC tag is missing but DateTimeOriginal is present in EXIF,
        the EXIF value is used to fill in the IPTC date (in memory).
        Ensures 'Date Created' appears in _exif_data so the tree always shows
        the row and bidirectional sync works.
        """
        if not PIL_AVAILABLE:
            return
        iptc = {}
        owned = self._cached_image_path != path
        img = None
        try:
            img = Image.open(path) if owned else self._cached_image  # type: ignore[possibly-undefined]
            if img is not None:
                iptc = IptcImagePlugin.getiptcinfo(img) or {}  # type: ignore[possibly-undefined]
        except Exception as e:
            logger.debug(f"Could not read IPTC data from {path}: {e}")
        finally:
            if owned and img is not None:
                img.close()

        for link in self._field_links:
            # Read IPTC tag — may be a single bytes value or a list (e.g. Keywords)
            raw = iptc.get(link['iptc_tag'], b'')
            if isinstance(raw, list):
                # Multi-valued: decode each entry and join with ", ".
                # Commas within a keyword are stripped because the field uses
                # commas as its delimiter (Piwigo tags are comma-separated).
                parts = [bytes(r).decode('utf-8', errors='replace').replace(',', '').strip()
                         for r in raw if r]
                value = ', '.join(p for p in parts if p)
            else:
                value = bytes(raw).decode('utf-8', errors='replace').strip() if raw else ''

            # Normalise IPTC DateCreated (YYYYMMDD → YYYY:MM:DD) so it is
            # consistent with EXIF format and parseable by _validate_date_field.
            if link['custom_key'] == 'date_of_photo' and re.fullmatch(r'\d{8}', value):
                value = f"{value[:4]}:{value[4:6]}:{value[6:8]}"

            # For the photo date: prefer DateTimeOriginal (camera standard for "when taken");
            # use IPTC only as a fallback when EXIF is absent and the year is plausible.
            # For all other fields: keep original IPTC-first, EXIF-fallback behaviour.
            if link['custom_key'] == 'date_of_photo':
                exif_date = (self._exif_data.get(link['exif_key'], '')
                             if link['exif_key'] else '')
                if exif_date:
                    value = exif_date
                elif not _is_sensible_date(value):
                    value = ''
            elif not value and link['exif_key'] is not None:
                value = self._exif_data.get(link['exif_key'], '')

            # Keep _exif_data in sync so the tree always shows the row
            if link['exif_key'] is not None:
                self._exif_data[link['exif_key']] = value

            auto_rename_active = bool(self.auto_rename_var.get().strip())

            # When auto-rename is active and the photo has no embedded Source,
            # leave the field as-is rather than clearing it.
            if auto_rename_active and not value and link['custom_key'] == 'photo_source':
                continue

            # Don't overwrite a persisted field — except when auto-rename is active
            # and the photo has an embedded date (always prefer the photo's own date).
            persist_var = self.persist_vars.get(link['custom_key'])
            if persist_var and persist_var.get():
                override = (auto_rename_active and value
                            and link['custom_key'] == 'date_of_photo')
                if not override:
                    continue

            # Populate the custom field under the reentrancy guard
            link['syncing'] = True
            try:
                self.custom_vars[link['custom_key']].set(value)
            finally:
                link['syncing'] = False

    def _on_exif_select(self, event):
        sel = self.exif_tree.selection()
        if sel:
            vals = self.exif_tree.item(sel[0], 'values')
            if vals:
                # Read the full (untruncated) value from _exif_data, not the display cell
                self.exif_edit_var.set(self._exif_data.get(vals[0], vals[1] if len(vals) > 1 else ''))

    def _refresh_exif_tree(self, reselect_key: str | None = None):
        """Rebuild the EXIF treeview from self._exif_data in place."""
        self.exif_tree.delete(*self.exif_tree.get_children())
        reselect_iid = None
        for key, val in self._exif_data.items():
            s = str(val)
            iid = self.exif_tree.insert('', "end", values=(key, s[:120] + '…' if len(s) > 120 else s))
            if key == reselect_key:
                reselect_iid = iid
        if reselect_iid:
            self.exif_tree.selection_set(reselect_iid)
            self.exif_tree.see(reselect_iid)

    def _apply_exif_edit(self):
        sel = self.exif_tree.selection()
        if not sel:
            self.set_status("Select an EXIF row to edit first.")
            return
        item = sel[0]
        vals = self.exif_tree.item(item, 'values')
        new_val = self.exif_edit_var.get()
        if vals:
            self._exif_data[vals[0]] = new_val
        self._refresh_exif_tree(reselect_key=vals[0] if vals else "")
        self.set_status(f"EXIF field '{vals[0]}' updated (pending save).")

    # -----------------------------------------------------------------------
    # Custom fields
    # -----------------------------------------------------------------------
    def _apply_file_date_fallback(self, path: str):
        """If date_of_photo is empty or pre-1980 after IPTC/EXIF loading,
        fill it from the file's filesystem timestamps.

        Uses the modification time; if the creation time is earlier and still
        newer than 1980, the creation time is used instead.
        """
        date_var = self.custom_vars.get('date_of_photo')
        if date_var is None:
            return

        # Don't overwrite a persisted field
        persist_var = self.persist_vars.get('date_of_photo')
        if persist_var and persist_var.get():
            return

        # Keep any embedded date that is historically plausible (1927–present).
        # The old ≥1980 threshold incorrectly discarded legitimate pre-1980 dates.
        existing = date_var.get().strip()
        if existing and _is_sensible_date(existing):
            return

        # Gather filesystem timestamps
        try:
            mtime = os.path.getmtime(path)
            ctime = os.path.getctime(path)   # creation time on Windows; inode-change on Unix
        except OSError:
            return

        cutoff   = datetime(1980, 1, 1)
        mtime_dt = datetime.fromtimestamp(mtime)
        ctime_dt = datetime.fromtimestamp(ctime)

        # Prefer whichever is earlier, but only if it's newer than 1980
        if ctime_dt < mtime_dt and ctime_dt > cutoff:
            chosen = ctime_dt
        elif mtime_dt > cutoff:
            chosen = mtime_dt
        elif ctime_dt > cutoff:
            chosen = ctime_dt
        else:
            return  # both timestamps are unusably old

        date_str = chosen.strftime('%Y:%m:%d %H:%M:%S')
        date_var.set(date_str)
        self._exif_data['Date Created'] = date_str

    def _load_custom_fields(self, path: str):
        # Keys populated from IPTC on every load — don't clear these when
        # there is no saved data, as _load_iptc has already set them.
        iptc_keys = {link['custom_key'] for link in self._field_links}

        data = self.custom_data.get(path)
        for key, widget in self.custom_vars.items():
            if key == 'output_filename':
                continue  # handled separately below
            # Never overwrite a persisted field
            if self.persist_vars[key].get():
                continue
            if data is None:
                # No saved data: clear fields that have no IPTC source so
                # they don't retain values from the previous photo.
                if key not in iptc_keys:
                    if isinstance(widget, tk.Text):
                        widget.delete('1.0', "end")
                    else:
                        widget.set('')
                continue

            val = data.get(key, '')
            if isinstance(widget, tk.Text):
                widget.delete('1.0', "end")
                widget.insert('1.0', val)
            else:
                widget.set(val)

        # Set output filename: use saved value if present, else default to basename.
        saved_fn = data.get('output_filename') if data else None
        self.custom_vars['output_filename'].set(saved_fn if saved_fn else os.path.basename(path))

    def _save_current_custom_fields(self):
        if not self.current_photo:
            return
        data = {}
        for key, widget in self.custom_vars.items():
            if isinstance(widget, tk.Text):
                data[key] = widget.get('1.0', "end").strip()
            else:
                data[key] = widget.get()
        self.custom_data[self.current_photo] = data

    # -----------------------------------------------------------------------
    # Processing
    # -----------------------------------------------------------------------
    # Characters forbidden in Windows filenames; also covers Linux/macOS
    _ILLEGAL_FILENAME_CHARS: re.Pattern[str] = re.compile(r'[\\/:*?"<>|]')
    # Windows reserved names (case-insensitive, with or without extension)
    _RESERVED_NAMES: re.Pattern[str] = re.compile(
        r'^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\.[^.]*)?$', re.IGNORECASE)

    def _load_file_dict(self) -> dict[str, list[dict[str, Any]]]:
        """Load Piwigo FileIndex.json and return it, or an empty dict if unavailable."""
        p = AlbumHierarchy._file_index_file()
        if not p.exists():
            return {}
        try:
            with open(p, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def _write_exif_fields(self, path: str):
        """Write custom field values into the file's EXIF block before upload.

        Fields written:
          Comments         → ImageDescription (0x010E)
          Photographer/Source → Artist        (0x013B)
          Output Filename  → DocumentName     (0x010D)
          Date of Photo    → DateTimeOriginal (0x9003) in YYYY:MM:DD HH:MM:SS format

        Only writes tags that have a non-empty value. Date must be parseable.
        Silently skips if piexif is unavailable or the write fails.
        """
        if not PIEXIF_AVAILABLE:
            return
        assert piexif is not None
        comments = self.custom_vars['comments'].get('1.0', 'end').strip()
        source   = self.custom_vars['photo_source'].get().strip()
        out_name = self.custom_vars['output_filename'].get().strip()
        raw_date = self.custom_vars['date_of_photo'].get().strip()
        parsed_date = self._parse_date(raw_date) if raw_date else None
        if not any([comments, source, out_name, parsed_date]):
            return
        try:
            exif_dict = piexif.load(path)
            ifd0 = exif_dict.setdefault('0th', {})
            exif = exif_dict.setdefault('Exif', {})
            if comments:
                ifd0[piexif.ImageIFD.ImageDescription] = comments.encode('utf-8')
            if source:
                ifd0[piexif.ImageIFD.Artist] = source.encode('utf-8')
            if out_name:
                ifd0[piexif.ImageIFD.DocumentName] = out_name.encode('utf-8')
            if parsed_date:
                # EXIF datetime format: "YYYY:MM:DD HH:MM:SS"
                exif_date = parsed_date.strftime('%Y:%m:%d %H:%M:%S').encode('utf-8')
                exif[piexif.ExifIFD.DateTimeOriginal] = exif_date
                exif[piexif.ExifIFD.DateTimeDigitized] = exif_date
            piexif.insert(piexif.dump(exif_dict), path)
        except Exception as e:
            self.set_status(f"Warning: could not write EXIF to {os.path.basename(path)}: {e}")

    def _toggle_exif_panel(self):
        """Toggle the EXIF/Metadata panel between shown (State 1) and hidden (State 2)."""
        if self._exif_shown:
            self._center_hpane.forget(self._exif_outer)
            self._exif_toggle_btn.configure(text="Show EXIF/Metadata")
            self._exif_shown = False
            self._restore_frame.pack(fill="x", pady=(0, 4), before=self._center_hpane)
        else:
            self._restore_frame.pack_forget()
            self._center_hpane.add(self._exif_outer, weight=8)
            self._exif_toggle_btn.configure(text="Hide EXIF/Metadata")
            self._exif_shown = True
            self.root.after(20, self._set_exif_sash)

    def _clear_viewer(self):
        """Reset the photo viewer, EXIF tree, and all custom fields to empty."""
        self.current_photo = None
        self.photo_image   = None
        if self._cached_image is not None:
            self._cached_image.close()
        self._cached_image = None
        self._cached_image_path = None
        self._cached_image_mtime = None
        self.rotate_right_btn.config(state="disabled")
        self.rotate_left_btn.config(state="disabled")
        self.rotate_180_btn.config(state="disabled")
        self.crop_btn.config(state="disabled")
        self.undo_btn.config(state="disabled")
        self._edit_history.clear()
        self._photo_display_rect = None
        self._crop_rect_id = None
        self._crop_start = None
        self.photo_label_var.set("No photo selected")
        self.photo_dim_var.set("")
        self.path_var.set("")
        self.canvas.delete('all')
        self._exif_data = {}
        self.exif_tree.delete(*self.exif_tree.get_children())
        source_persist = self.persist_vars.get('photo_source')
        for key, widget in self.custom_vars.items():
            if key == 'photo_source' and source_persist and source_persist.get():
                continue
            if isinstance(widget, tk.Text):
                widget.delete('1.0', "end")
            else:
                widget.set('')
        self._validate_caption_field()
        self._validate_date_field()
        self._validate_output_filename_field()
        self._set_restoration_base()
        self._show_keep_boxes_for(None)

    # -----------------------------------------------------------------------
    # Utilities
    # -----------------------------------------------------------------------
    def _autocomplete_filename_ext(self):
        """If the output filename has no extension when the user leaves the field, append .jpg."""
        name = self.custom_vars['output_filename'].get().strip()
        if name and not os.path.splitext(name)[1]:
            self.custom_vars['output_filename'].set(name + '.jpg')

    def _validate_output_filename_field(self):
        """Turn the field pink and block upload if the filename is illegal or has a non-image extension.
        No extension is accepted (FocusOut will append .jpg automatically)."""
        name = self.custom_vars['output_filename'].get().strip()
        _, dot_ext = os.path.splitext(name)
        ext_ok = (not dot_ext) or (dot_ext.lower() in IMAGE_EXTENSIONS)
        valid = (
            bool(name)
            and not self._ILLEGAL_FILENAME_CHARS.search(name)
            and not self._RESERVED_NAMES.match(name)
            and not name.endswith('.')
            and ext_ok
        )
        self._field_validity['filename'] = valid
        self.output_filename_entry.config(bg='pink' if not valid else 'white')
        if not valid:
            self._tt_filename.enable("Invalid filename or non-image file extension.")
        else:
            self._tt_filename.disable()
        self._update_button_states()

    def _on_copy_caption_toggled(self):
        self._validate_caption_field()
        if getattr(self, 'auto_rename_caption_var', None) and self.auto_rename_caption_var.get():
            self._copy_filename_to_caption(self.current_photo)

    def _apply_auto_rename_preview(self, path: str | None):
        """If AR is on, pre-fill the OF box with the expected auto-renamed filename."""
        if not path:
            return
        if not self.auto_rename_var.get().strip():
            return
        if path in self._pdf_items:
            return                      # named for its PDF and slide, not auto-renamed
        try:
            prefix = self._auto_rename_prefix()
            counter = self._auto_rename_next_counter(prefix)
            stem = f"{prefix}{counter:05d}"
            _orig_stem, orig_ext = os.path.splitext(os.path.basename(path))
            preview = stem + (orig_ext.lower() or '.jpg')
            self.custom_vars['output_filename'].set(preview)
        except Exception:
            pass

    def _copy_filename_to_caption(self, path: str | None):
        """If CF checkbox is on and caption is empty, populate caption from filename stem."""
        if not getattr(self, 'auto_rename_caption_var', None):
            return
        if not self.auto_rename_caption_var.get():
            return
        if not path:
            return
        caption = self.custom_vars['comments'].get('1.0', 'end').strip()
        if caption:
            return
        stem = os.path.splitext(os.path.basename(path))[0]
        self.custom_vars['comments'].delete('1.0', 'end')
        self.custom_vars['comments'].insert('1.0', stem)
        self._validate_caption_field()

    def _validate_caption_field(self):

        """Require at least one non-blank character in Caption; update bg and button state."""
        widget = self.custom_vars['comments']
        value = widget.get('1.0', "end").strip()
        copy_var = getattr(self, 'auto_rename_caption_var', None)
        will_copy = copy_var is not None and copy_var.get()
        valid = len(value) > 0 or will_copy
        self._field_validity['caption'] = valid
        widget.config(bg='pink' if not valid else 'white')
        if not valid:
            self._tt_caption.enable("Caption is required.")
        else:
            self._tt_caption.disable()
        self._update_button_states()

    def _validate_date_field(self):
        """Validate Date of Photo; color the entry pink and gray the upload button if invalid."""
        text = self.custom_vars['date_of_photo'].get()
        parsed = self._parse_date(text)
        valid = parsed is not None and self._DATE_MIN_YEAR <= parsed.year <= self._DATE_MAX_YEAR
        self._field_validity['date'] = valid
        self.date_entry.config(bg='pink' if not valid else 'white')
        if not valid:
            self._tt_date.enable("Missing date or date has invalid format.")
        else:
            self._tt_date.disable()
        self._update_button_states()

    def _update_button_states(self):
        self.skip_btn.config(state="normal" if self.current_photo and self.input_paths else "disabled")
        self.upload_photo_btn.config(
            state="normal" if self.current_photo and all(self._field_validity.values()) else "disabled")
        self.revert_btn.config(
            state="normal" if self.current_photo else "disabled")
        has_input_sel = bool(self.input_list.curselection())
        self.input_remove_btn.config(
            state="normal" if has_input_sel else "disabled")

    def _update_counts(self):
        self.input_count_var.set(f"{len(self.input_paths)} items")
        self._update_button_states()

    def _mark_current_dirty(self):
        """Mark the current photo as modified by the user (fields/image edited)."""
        if self._loading_fields or not self.current_photo:
            return
        path = self.current_photo
        was_clean = path not in self._dirty_paths
        self._dirty_paths.add(path)
        self._user_edited_paths.add(path)
        if was_clean and path in self.uploaded_info and path in self.input_paths:
            idx = self.input_paths.index(path)
            self.input_list.delete(idx)
            self.input_list.insert(idx, self._listbox_label(path))
            self.input_list.selection_set(idx)

    def _ok_to_leave_current(self) -> bool:
        """Return True if it's safe to navigate away from the current photo.

        Warns only when the user has manually edited fields or the image since
        the last upload.  Auto-rename alone does not trigger this warning.
        """
        if not self.current_photo or self.current_photo not in self._user_edited_paths:
            return True
        answer = messagebox.askyesno(
            "Photo Not Uploaded",
            f'"{os.path.basename(self.current_photo)}" has been modified but not uploaded.\n\n'
            "Leave without uploading?",
            default=messagebox.NO,
            parent=self.root,
        )
        return answer

    def _set_initial_sash_positions(self):
        """Set sash positions so viewer gets ~43%, custom fields ~62%, EXIF ~38%."""
        total = self._center_vpane.winfo_height()
        if total < 50:
            # Window not yet fully rendered — retry shortly
            self.root.after(50, self._set_initial_sash_positions)
            return
        viewer_h = round(total * 13 / 30)
        self._center_vpane.sashpos(0, viewer_h)
        # hpane sash is only meaningful when the EXIF pane is visible
        if self._exif_shown:
            hpane_h = self._center_hpane.winfo_height()
            self._center_hpane.sashpos(0, round(hpane_h * 0.62))

    def _set_exif_sash(self):
        """Position the hpane sash so EXIF gets ~38% of the available height."""
        hpane_h = self._center_hpane.winfo_height()
        if hpane_h < 20:
            self.root.after(50, self._set_exif_sash)
            return
        self._center_hpane.sashpos(0, round(hpane_h * 0.62))

    def _open_tag_picker(self):
        """Open a checklist dialog for selecting tags from the Piwigo site."""
        TagHandler.show_tag_picker(self.root, self.custom_vars['tags'], self._tag_cache)

    def _center_dialog(self, dlg: tk.Toplevel):
        """Centre dlg over the main window."""
        self.root.update_idletasks()
        dlg.update_idletasks()
        rx, ry = self.root.winfo_rootx(), self.root.winfo_rooty()
        rw, rh = self.root.winfo_width(), self.root.winfo_height()
        dw, dh = dlg.winfo_width(), dlg.winfo_height()
        dlg.geometry(f"+{rx + (rw - dw) // 2}+{ry + (rh - dh) // 2}")

    def set_status(self, msg: str):
        self.status_var.set(msg)


    def _add_new_album(self):
        def _on_created(album_id, fullname):
            self.upload_album_id = album_id
            self.upload_album_var.set(fullname)
            self.set_status(f"Upload album set to: {fullname}")
            self._persist_state()
        AlbumHierarchy.add_album(self.root, self.set_status,
                                         on_created_cb=_on_created)

    # -----------------------------------------------------------------------
    # Piwigo
    # -----------------------------------------------------------------------

    def _record_upload(self, path: str, album_fullname: str,
                       album_id: int = 0, file_id: int = 0):
        """Call after a file has been successfully uploaded to Piwigo."""
        filename = os.path.basename(path)
        AlbumHierarchy.record_uploaded_file(
            filename, album_fullname, album_id=album_id, file_id=file_id)

    # JPEG file extensions (used to decide whether format conversion is needed)
    _JPEG_EXTENSIONS: frozenset[str] = frozenset({'.jpg', '.jpeg', '.jpe', '.jfif'})

    def _prepare_upload_copy(self, path: str, params: dict,
                             source_image=None, upload_name: str = "") -> str | None:
        """Create a temp copy of the file for upload, optionally converted to JPEG,
        resized, and with EXIF stripped.

        Non-JPEG images are converted to JPEG so Piwigo always receives a format it
        handles well.  The original file is never modified.

        If 'max_upload_pixels' is set in params (e.g. 2000000 for 2 MP), the image is
        downsampled so that width*height does not exceed that value.  Aspect ratio is
        preserved.

        The copy is made in a temp directory of its own and named upload_name --
        Piwigo stores the name of the file it is sent, so a copy named by
        tempfile would land on the server as "tmp2qfmcfwp.jpg".  A directory to
        itself lets it carry the real name without having to be made unique.

        Returns the path to the temp file, or None if preparation fails (caller should
        fall back to the original file).  The caller deletes the directory.
        """
        if not PIL_AVAILABLE:
            return None

        try:
            _, ext = os.path.splitext(path)
            is_jpeg = ext.lower() in self._JPEG_EXTENSIONS
            out_ext = ext if is_jpeg else '.jpg'

            # The name Piwigo is told about is the name it should be sent under.
            # It has been through _validate_output_filename_field, but this runs
            # in a worker thread, so check it rather than trust it.
            name = (upload_name or "").strip() or os.path.basename(path)
            if self._ILLEGAL_FILENAME_CHARS.search(name) or name.endswith('.'):
                name = os.path.basename(path)
            if not os.path.splitext(name)[1]:
                name += out_ext
            temp_path = os.path.join(tempfile.mkdtemp(), name)

            save_kwargs = {} if is_jpeg else {'format': 'JPEG', 'quality': 92}

            max_pixels = params.get('max_upload_pixels')

            def _process(src):
                img = src
                if not is_jpeg and src.mode not in ('RGB', 'L'):
                    img = src.convert('RGB')  # type: ignore[possibly-undefined]
                try:
                    w, h = img.size
                    if max_pixels and w * h > max_pixels:
                        scale = (max_pixels / (w * h)) ** 0.5
                        new_w = max(1, int(w * scale))
                        new_h = max(1, int(h * scale))
                        resized = img.resize((new_w, new_h), Image.Resampling.LANCZOS)  # type: ignore[possibly-undefined]
                        try:
                            resized.save(temp_path, **save_kwargs)
                        finally:
                            resized.close()
                    else:
                        img.save(temp_path, **save_kwargs)
                finally:
                    if img is not src:
                        img.close()

            if source_image is not None:
                _process(source_image)
            else:
                with Image.open(path) as src:  # type: ignore[possibly-undefined]
                    _process(src)

            # Strip EXIF from temp copy (piexif only works on JPEG).  The copy's
            # own extension is what decides it, now that it carries the photo's
            # name rather than one derived from the source path.
            if PIEXIF_AVAILABLE and os.path.splitext(temp_path)[1].lower() in self._JPEG_EXTENSIONS:
                try:
                    piexif.insert(piexif.dump({}), temp_path)
                except Exception:
                    pass

            return temp_path
        except Exception as e:
            self.set_status(f"Warning: could not create upload copy: {e}")
            return None

    def _make_auto_rename_undo(self, old_path: str, new_path: str, prefix: str,
                               counter: int, old_output_filename: str):
        """Call just after the file is renamed for upload, before anything else
        is changed.  Notes how things stood, and returns a function that puts
        them back if the upload then fails: the file's name, the counter (so
        the retry gets the same number), the queue entry, its custom fields,
        whether it was dirty or edited, and the Output Filename box.

        The function returns None, or a sentence for the user if the file
        could not be renamed back -- in which case nothing else is undone
        either, since the queue must keep naming the file that is on disk."""
        old_count = self.state_data.get("auto_rename_counts", {}).get(prefix)
        was_dirty = old_path in self._dirty_paths
        was_user_edited = old_path in self._user_edited_paths

        def undo() -> str | None:
            try:
                os.rename(new_path, old_path)
            except OSError as e:
                return (f"The file is still named {os.path.basename(new_path)}, "
                        f"as it could not be renamed back:\n{e}")

            counts: dict = self.state_data.setdefault("auto_rename_counts", {})
            if counts.get(prefix) == counter:
                if old_count is None:
                    counts.pop(prefix, None)
                else:
                    counts[prefix] = old_count
                try:
                    save_state(self.state_data)
                except Exception as sv_err:
                    logger.warning(f"Could not persist auto-rename counter: {sv_err}")

            if new_path in self.custom_data:
                self.custom_data[old_path] = self.custom_data.pop(new_path)
            self._dirty_paths.discard(new_path)
            if was_dirty:
                self._dirty_paths.add(old_path)
            self._user_edited_paths.discard(new_path)
            if was_user_edited:
                self._user_edited_paths.add(old_path)

            is_current = self.current_photo == new_path
            if is_current:
                # Before the queue changes, so the re-selection is not taken
                # for a move to a different photo
                self.current_photo = old_path
                self.custom_vars['output_filename'].set(old_output_filename)
            if new_path in self.input_paths:
                r_idx = self.input_paths.index(new_path)
                self.input_paths[r_idx] = old_path
                self.input_list.delete(r_idx)
                self.input_list.insert(r_idx, self._listbox_label(old_path))
                if is_current:
                    self.input_list.selection_set(r_idx)
            return None

        return undo

    def _upload_current_photo(self):
        """Upload the currently displayed photo to the selected Piwigo album."""
        if not self.current_photo:
            self.set_status("No photo selected.")
            return

        album    = self.upload_album_var.get()
        album_id = self.upload_album_id
        if not album or album == "(none)" or album_id == 0:
            messagebox.showerror(
                "No Album Selected",
                "Please select an upload album before uploading.\n\n"
                "Use the 'Change Upload Album' button to choose an album.",
                parent=self.root,
            )
            return

        path = self.current_photo

        try:
            creds  = _store.load_credentials()
            params = _store.load_op_params()
        except CredentialError as exc:
            messagebox.showerror("Configuration error", str(exc), parent=self.root)
            return

        # Gather custom field values for this file (read from widgets, not saved data)
        original_filename = os.path.basename(path)
        output_filename = self.custom_vars['output_filename'].get().strip() or original_filename

        # Non-JPEG source files are converted to JPEG on upload; ensure the output
        # filename reflects that by replacing any non-JPEG extension with .jpg.
        _out_stem, _out_ext = os.path.splitext(output_filename)
        if _out_ext.lower() not in ('.jpg', '.jpeg'):
            output_filename = _out_stem + '.jpg'
            self.custom_vars['output_filename'].set(output_filename)
        author   = self.custom_vars['photo_source'].get().strip()
        comment  = self.custom_vars['comments'].get('1.0', "end").strip()
        # Normalise tags: split on commas, strip whitespace from each token, drop blanks,
        # then rejoin — ensures clean comma-separated input to the Piwigo API.
        raw_tags = self.custom_vars['tags'].get()
        tags = ', '.join(t for t in (t.strip() for t in raw_tags.split(',')) if t)

        # Parse and format date for Piwigo API (MySQL format: YYYY-MM-DD HH:MM:SS)
        raw_date = self.custom_vars['date_of_photo'].get().strip()
        date_creation = ''
        if raw_date:
            parsed_date = self._parse_date(raw_date)
            if parsed_date:
                date_creation = parsed_date.strftime('%Y-%m-%d %H:%M:%S')

        # Check against the Piwigo file dictionary — ask before overwriting.
        # Exception: if the target album already contains this file we are saving
        # an edited version back, so no warning is needed.
        file_dict = self._load_file_dict()
        if output_filename in file_dict:
            entries = file_dict[output_filename]
            already_in_target = any(
                e.get("album_id") == album_id for e in entries if isinstance(e, dict)
            )
            if not already_in_target:
                album_list = "\n  • ".join(
                    e.get("fullname", str(e)) if isinstance(e, dict) else str(e)
                    for e in entries
                )
                proceed = messagebox.askyesno(
                    "File Already on Piwigo",
                    f'"{output_filename}" already exists on Piwigo in:\n  • {album_list}\n\n'
                    "Do you want to overwrite it?",
                    parent=self.root,
                )
                if not proceed:
                    self.set_status(
                        f"Upload cancelled: {output_filename} already exists on Piwigo.")
                    return

        self.set_status(f"Uploading {output_filename}…")

        # Progress dialog
        progress_dlg = tk.Toplevel(self.root)
        progress_dlg.title("Uploading…")
        progress_dlg.resizable(False, False)
        progress_dlg.grab_set()
        progress_dlg.protocol("WM_DELETE_WINDOW", lambda: None)  # discourage close via title bar
        progress_dlg_alive = [True]  # mutable flag; set False if dialog is destroyed externally

        def _on_progress_destroyed(_event=None):
            progress_dlg_alive[0] = False
        progress_dlg.bind("<Destroy>", _on_progress_destroyed)
        ttk.Label(progress_dlg, text=f"Uploading  {output_filename}",
                  padding=(16, 12, 16, 4)).pack()
        ttk.Label(progress_dlg, text=f"to  '{album}'",
                  padding=(16, 0, 16, 8)).pack()
        pbar = ttk.Progressbar(progress_dlg, mode='indeterminate', length=320)
        pbar.pack(padx=16, pady=(0, 8))
        pbar.start(12)
        progress_stage_var = tk.StringVar(value="Preparing image…")
        ttk.Label(progress_dlg, textvariable=progress_stage_var,
                  foreground="gray", padding=(16, 0, 16, 12)).pack()
        self._center_dialog(progress_dlg)

        def set_stage(msg: str):
            def _apply():
                if progress_dlg_alive[0]:
                    progress_stage_var.set(msg)
            self.root.after(0, _apply)

        def close_progress():
            if progress_dlg_alive[0]:
                pbar.stop()
                progress_dlg.grab_release()
                progress_dlg.destroy()

        # Capture any in-memory edits (crop/rotate) on the main thread before
        # handing off to the worker — _cached_image is GUI state and must not
        # be read from a background thread.
        edited_image = self._cached_image.copy() if self._cached_image is not None else None
        # If this photo was already uploaded, pass its image_id so Piwigo replaces
        # the existing record rather than creating a duplicate.
        existing_image_id = self.uploaded_info.get(path, {}).get('image_id') or None

        # Auto-rename: calculate and execute at upload time (first upload only).
        # If the upload then fails, undo_rename puts everything back, so that
        # trying again renames the original file, not the renamed one.
        undo_rename = None
        auto_rename = (self.auto_rename_var.get().strip() and path not in self.uploaded_info
                       and path not in self._pdf_items)     # named for its PDF and slide
        test_mode = self._test_mode
        if auto_rename and test_mode:
            # The name it would go under, but the file keeps its own; and the
            # number is used up only until Test Mode ends
            prefix = self._auto_rename_prefix()
            counter = self._auto_rename_next_counter(prefix)
            output_filename = f"{prefix}{counter:05d}" + os.path.splitext(path)[1].lower()
            self.state_data.setdefault("auto_rename_counts", {})[prefix] = counter
            self.custom_vars['output_filename'].set(output_filename)
        elif auto_rename:
            orig_basename = os.path.basename(path)
            orig_stem, orig_ext = os.path.splitext(orig_basename)
            try:
                prefix   = self._auto_rename_prefix()
                counter  = self._auto_rename_next_counter(prefix)
                new_stem = f"{prefix}{counter:05d}"
                new_output_filename = new_stem + orig_ext.lower()
                _sep = " - "
                _max_orig = 255 - len(new_stem) - len(_sep) - len(orig_ext)
                if _max_orig <= 0:
                    new_basename = new_stem + orig_ext.lower()
                else:
                    new_basename = new_stem + _sep + orig_stem[:_max_orig] + orig_ext
                new_path = os.path.join(os.path.dirname(path) or '.', new_basename)
                os.rename(path, new_path)
                undo_rename = self._make_auto_rename_undo(
                    path, new_path, prefix, counter, output_filename)
                self.state_data.setdefault("auto_rename_counts", {})[prefix] = counter
                try:
                    save_state(self.state_data)
                except Exception as sv_err:
                    logger.warning(f"Could not persist auto-rename counter: {sv_err}")
                # Update queue and tracking
                try:
                    r_idx = self.input_paths.index(path)
                    self.input_paths[r_idx] = new_path
                    self.input_list.delete(r_idx)
                    self.input_list.insert(r_idx, self._listbox_label(new_path))
                    self.input_list.selection_set(r_idx)
                except ValueError:
                    pass
                if path in self.custom_data:
                    self.custom_data[new_path] = self.custom_data.pop(path)
                if path in self._dirty_paths:
                    self._dirty_paths.discard(path)
                    self._dirty_paths.add(new_path)
                self._user_edited_paths.discard(path)
                self.current_photo = new_path
                path = new_path
                output_filename = new_output_filename
                self.custom_vars['output_filename'].set(new_output_filename)
            except Exception as e:
                close_progress()
                # The rename may have happened before whatever failed
                not_undone = undo_rename() if undo_rename else None
                messagebox.showerror("Auto Rename Failed",
                                     f"Could not rename file before upload:\n{e}"
                                     + (f"\n\n{not_undone}" if not_undone else ""),
                                     parent=self.root)
                return

        def worker():
            temp_path = None
            client = None
            try:
                # Prepare upload copy (resize + EXIF strip) inside the thread so the
                # UI is never blocked and the progress dialog covers the full operation.
                temp_path = self._prepare_upload_copy(path, params,
                                                      source_image=edited_image,
                                                      upload_name=output_filename)
                upload_path = temp_path if temp_path else path
                if test_mode:
                    # Everything up to the sending
                    set_stage("Test Mode: nothing sent to Piwigo.")
                    self.root.after(0, lambda: finish_ok(0))
                    return

                client = AlbumHierarchy.PiwigoClient(
                    creds['url'], creds['username'], creds['password'],
                    verify_ssl=creds.get('verify_ssl', True),
                )
                set_stage("Logging in…")
                client.login(creds['username'], creds['password'])
                set_stage(f"Uploading {output_filename}…")
                result = client.upload_image(
                    upload_path, album_id,
                    name=output_filename, author=author, comment=comment,
                    tags=tags, date_creation=date_creation,
                    image_id=existing_image_id,
                )
                image_id = int(result.get('image_id', 0))
                if params.get('sync_metadata', True):
                    set_stage("Syncing metadata (pwg.images.syncMetadata)…")
                    try:
                        client.sync_metadata(image_id)
                    except Exception as e:
                        logger.warning(f"syncMetadata failed (non-fatal): {e}")
                if params.get('refresh_representative', True):
                    set_stage("Refreshing album thumbnail (pwg.categories.refreshRepresentative)…")
                    try:
                        client.refresh_representative(album_id)
                    except Exception as e:
                        logger.warning(f"refreshRepresentative failed (non-fatal): {e}")
                set_stage("Done.")
                self.root.after(0, lambda: finish_ok(image_id))
            except Exception as exc:
                err = str(exc)
                self.root.after(0, lambda: finish_err(err))
            finally:
                if client is not None:
                    client.logout()
                if temp_path:
                    # The copy has a directory to itself, so that goes too
                    shutil.rmtree(os.path.dirname(temp_path), ignore_errors=True)

        def finish_ok(image_id):
            close_progress()
            if test_mode and path not in self._test_uploads:
                self._test_uploads[path] = (self.uploaded_info.get(path), path in self._dirty_paths)
            done = (f"Test Mode: {output_filename} would have gone to '{album}'. Nothing was sent."
                    if test_mode else
                    f"Uploaded {output_filename} → '{album}' (image id {image_id}).")
            self._mark_pdf_done(path)
            if path not in self.input_paths:
                # Removed from queue while upload was in progress — just record it
                self._record_upload(path, album, album_id=album_id, file_id=image_id)
                self.set_status(done)
                return
            idx = self.input_paths.index(path)
            # Mark as uploaded (keep in queue, mark clean)
            self.uploaded_info[path] = {
                'image_id': image_id,
                'album_id': album_id,
                'output_filename': output_filename,
            }
            self._dirty_paths.discard(path)
            self._user_edited_paths.discard(path)
            self.input_list.delete(idx)
            self.input_list.insert(idx, self._listbox_label(path))
            self._record_upload(path, album, album_id=album_id, file_id=image_id)

            # All photos uploaded — clear queue and announce
            if not (self._dirty_paths & set(self.input_paths)):
                self._clear_queue(f"All {len(self.input_paths)} photo(s) uploaded — queue cleared."
                                  if not test_mode else
                                  f"Test Mode: all {len(self.input_paths)} photo(s) would have "
                                  "been uploaded — queue cleared.")
                return

            # Save the just-uploaded photo's custom fields before leaving it,
            # so they are available if the user navigates back to re-upload it.
            self._save_current_custom_fields()

            # Move selection to the next item (or stay on last)
            next_idx = min(idx + 1, len(self.input_paths) - 1)
            self.input_list.selection_clear(0, "end")
            self._select_queue_index(next_idx)
            if next_idx != idx:
                self.current_photo = self.input_paths[next_idx]
                self._load_photo(self.current_photo)
                self._copy_filename_to_caption(self.current_photo)
                self._apply_auto_rename_preview(self.current_photo)
            self.set_status(done)

        def finish_err(err):
            close_progress()
            not_undone = undo_rename() if undo_rename else None
            messagebox.showerror("Upload Failed",
                                 f"Could not upload {output_filename}:\n\n{err}"
                                 + (f"\n\n{not_undone}" if not_undone else ""),
                                 parent=self.root)
            self.set_status(f"Upload failed: {output_filename}")

        threading.Thread(target=worker, daemon=True).start()

    def _download_album_hierarchy(self):
        AlbumHierarchy.run(self.root, self.set_status)

    def _download_file_list(self):
        AlbumHierarchy.download_file_index(self.root, self.set_status)

    # -----------------------------------------------------------------------
    # Window geometry persistence
    # -----------------------------------------------------------------------

    def _resolve_startup_geometry(self):
        """Parse saved geometry and return (x, y, w, h), or defaults."""
        geom = self.state_data.get("geometry", "")
        normalised = geom.replace("+-", "-").replace("--", "+")
        m = re.fullmatch(r'(\d+)x(\d+)([+-]\d+)([+-]\d+)', normalised)
        if m:
            return int(m.group(3)), int(m.group(4)), int(m.group(1)), int(m.group(2))
        return 100, 100, 1400, 820  # defaults when no geometry is saved

    def _restore_geometry(self):
        """Apply saved position/size; snap to primary screen if off all monitors."""
        if not self.state_data.get("geometry"):
            return
        x, y, w, h = self._resolve_startup_geometry()
        self.root.geometry(f"{w}x{h}+{x}+{y}")
        self.root.update_idletasks()
        if not _window_is_on_a_monitor(self.root.winfo_id()):
            min_w, min_h = self.root.minsize()
            self.root.geometry(f"{max(w, min_w)}x{max(h, min_h)}+100+100")

    def _persist_state(self):
        """Update state_data with current runtime state and write to disk."""
        album = self.upload_album_var.get()
        self.state_data["upload_album"]    = album if album != "(none)" else ""
        self.state_data["upload_album_id"] = self.upload_album_id
        # input_path is updated in-place by add_photos_dialog; just ensure the key exists
        self.state_data.setdefault("input_path", "")
        # Persist the photo_source field: save both the checkbox state and the value.
        # If persist is off, save empty string so it starts blank next session.
        source_persist = self.persist_vars.get('photo_source')
        persist_on = source_persist.get() if source_persist else False
        self.state_data["photo_source_persist"] = persist_on
        self.state_data["photo_source_value"]   = (
            self.custom_vars['photo_source'].get().strip() if persist_on else "")
        self.state_data["copy_filename_to_caption"] = self.auto_rename_caption_var.get()
        save_state(self.state_data)

    def _on_close(self):
        self._save_current_custom_fields()
        self.root.update_idletasks()
        x, y = self.root.winfo_x(), self.root.winfo_y()
        w, h = self.root.winfo_width(), self.root.winfo_height()
        self.state_data["geometry"] = f"{w}x{h}+{x}+{y}"
        self._persist_state()               # (not written in Test Mode)
        # Nothing from Test Mode is kept either; the next start begins outside it
        if self._test_mode:
            self._set_test_mode(False)
        self.root.destroy()
        # Photos taken out of PDFs are not kept: the PDF still has them
        if self._pdf_temp_root:
            shutil.rmtree(self._pdf_temp_root, ignore_errors=True)

    _IRFANVIEW_PATHS = [
        r"C:\Program Files\IrfanView\i_view64.exe",
        r"C:\Program Files (x86)\IrfanView\i_view64.exe",
    ]

    def _open_in_irfanview(self):
        if not self.current_photo:
            return
        exe = next((p for p in self._IRFANVIEW_PATHS if os.path.isfile(p)), None)
        if exe is None:
            exe = shutil.which("i_view64.exe")
        if exe is None:
            try:
                os.startfile(self.current_photo)
            except Exception as e:
                self.set_status(f"Could not open image: {e}")
            return
        try:
            subprocess.Popen([exe, self.current_photo, '/fs'])
        except Exception as e:
            self.set_status(f"Could not open IrfanView: {e}")

    def _toggle_needs_id_tag(self):
        """Toggle 'Needs-ID' in the tags field."""
        var = self.custom_vars.get('tags')
        if var is None:
            return
        current = {t.strip() for t in var.get().split(',') if t.strip()}
        if 'Needs-ID' in current:
            current.discard('Needs-ID')
        else:
            current.add('Needs-ID')
        var.set(', '.join(sorted(current)))

    def _insert_lr_prefix(self, replace: bool = False):
        """Insert 'L-R: ' into the caption field, optionally clearing it first."""
        widget = self.custom_vars.get('comments')
        if widget is None:
            return
        if replace:
            widget.delete('1.0', 'end')
        widget.insert('1.0', 'L-R: ')
        widget.mark_set('insert', '1.5')
        widget.focus_set()

    _SHORTCUTS = [
        ("Ctrl+O",         "Open / add photos"),
        ("Ctrl+U / Ctrl+S","Upload current photo"),
        ("↑ / ▲ button",   "Select previous photo in queue"),
        ("↓ / ▼ button",   "Select next photo in queue"),
        ("Ctrl+Y",         "Crop photo"),
        ("Ctrl+Z",         "Undo last edit"),
        ("Ctrl+I",         "Open in IrfanView"),
        ("Ctrl+L",         'Prepend "L-R: " to caption'),
        ("Shift+Ctrl+L",   'Replace caption with "L-R: "'),
        ("Ctrl+N",         'Toggle "Needs-ID" tag'),
        ("Ctrl+H",         "Show this help"),
    ]

    def _show_shortcuts_help(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("Keyboard Shortcuts")
        dlg.resizable(False, False)
        dlg.grab_set()
        frame = ttk.Frame(dlg, padding=16)
        frame.pack(fill='both', expand=True)
        for row, (keys, desc) in enumerate(self._SHORTCUTS):
            ttk.Label(frame, text=keys, font=("TkFixedFont", 10, "bold"),
                      anchor='e').grid(row=row, column=0, sticky='e', padx=(0, 12), pady=2)
            ttk.Label(frame, text=desc, anchor='w').grid(
                row=row, column=1, sticky='w', pady=2)
        ttk.Button(frame, text="Close", command=dlg.destroy).grid(
            row=len(self._SHORTCUTS), column=0, columnspan=2, pady=(12, 0))
        dlg.bind('<Escape>', lambda e: dlg.destroy())
        dlg.bind('<Return>', lambda e: dlg.destroy())
        self._center_dialog(dlg)

    def _bind_shortcuts(self):
        self.root.bind('<Control-o>', lambda e: self.add_photos_dialog())
        self.root.bind('<Control-u>', lambda e: self._upload_current_photo())
        self.root.bind('<Control-s>', lambda e: self._upload_current_photo())
        self.root.bind('<Control-y>', lambda e: self._crop_photo_viewer())
        self.root.bind('<Control-i>', lambda e: self._open_in_irfanview())
        self.root.bind('<Control-z>', lambda e: self._undo_edit_viewer())
        self.root.bind('<Control-l>', lambda e: self._insert_lr_prefix(replace=False))
        self.root.bind('<Control-L>', lambda e: self._insert_lr_prefix(replace=True))
        self.root.bind('<Control-n>', lambda e: self._toggle_needs_id_tag())
        self.root.bind('<Control-h>', lambda e: self._show_shortcuts_help())

        def _maybe_nav(direction, event):
            fw = self.root.focus_get()
            if isinstance(fw, (tk.Entry, tk.Text)):
                return
            direction()
        self.root.bind('<Up>',   lambda e: _maybe_nav(self._nav_prev, e))
        self.root.bind('<Down>', lambda e: _maybe_nav(self._nav_next, e))


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
# For users upgrading from an older release: if this file is on disk only under an older name --
# one differing just in case (e.g. "...State.json"), or an explicit old name passed in (e.g.
# "...positions.json") -- rename it to the current name so their saved data carries over.  A
# no-op once a file with the current name exists.
def _UseCanonicalFilename(path: str, *oldNames: str) -> None:
    folder, want=os.path.split(str(path))
    folder=folder or "."
    try:
        here=os.listdir(folder)
    except OSError:
        return
    if want in here:
        return
    for old in [*oldNames, *(n for n in here if n.lower() == want.lower())]:
        old=os.path.basename(str(old))
        src=os.path.join(folder, old)
        if old != want and os.path.exists(src):
            try:
                os.rename(src, src+".tmp~")
                os.rename(src+".tmp~", os.path.join(folder, want))
            except OSError:
                pass
            return


def main():
    _UseCanonicalFilename(str(_state_file()))
    if DND_AVAILABLE:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
        print("NOTE: Drag-and-drop disabled. Install tkinterdnd2 to enable.")

    app = PhotosUploader(root)
    root.mainloop()


if __name__ == '__main__':
    try:
        main()
    except Exception as _exc:
        import traceback
        _crash_log = _SCRIPT_DIR / "PhotosUploader Crash.log"
        try:
            with open(_crash_log, "w", encoding="utf-8") as _f:
                traceback.print_exc(file=_f)
        except OSError:
            pass
        try:
            import tkinter as _tk
            import tkinter.messagebox as _mb
            _tk.Tk().withdraw()
            _mb.showerror(
                "Unexpected Error",
                f"PhotosUploader crashed:\n\n{_exc}\n\n"
                f"Details written to:\n{_crash_log}")
        except Exception:
            pass
        sys.exit(1)
