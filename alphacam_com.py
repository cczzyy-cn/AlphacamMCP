"""
AlphaCAM COM Wrapper — provides a Pythonic interface to AlphaCAM 2016 R1 via win32com.

This layer handles:
  - Connecting to a running AlphaCAM instance or launching a new one
  - All major COM objects: Application, Drawing, MillData, MillTool, Path, etc.
  - Error handling, type conversion, safe cleanup
  - Automatic reconnect with exponential backoff when the connection is lost
  - Connection state tracking with observer callbacks
"""

from __future__ import annotations

import atexit
import enum
import logging
import os
import time
from typing import Any, Callable, Optional

logger = logging.getLogger("alphacam-bridge.com")

# ---------------------------------------------------------------------------
# Lazy imports — these only work on Windows with pywin32 installed
# ---------------------------------------------------------------------------
_win32com = None
_alphaCAMMill = None


def _ensure_com():
    global _win32com, _alphaCAMMill
    if _win32com is not None:
        return
    try:
        import win32com.client as _win32com
    except ImportError:
        raise RuntimeError(
            "pywin32 is required. Install with: pip install pywin32"
        )
    # Try to import the AlphaCAM type library
    try:
        _alphaCAMMill = _win32com.GetModule(
            "{B5A0F5A0-1B5C-11D2-8F5A-006097C8E7B4}"  # AlphaCAM Mill LIBID
        )
    except Exception:
        _alphaCAMMill = None


# ---------------------------------------------------------------------------
# Constants (mirror the Acam* enums)
# ---------------------------------------------------------------------------
ACAM_LEVEL = {
    "BASIC": 1, "STANDARD": 2, "ADVANCED": 3,
    "ADVANCED3D_3AXIS": 4, "ADVANCED3D_5AXIS": 5,
    "VIEWPLUS": 6, "OEM_5AXIS": 8, "EXPRESS": 9,
}

ACAM_PROCESS = {
    "ROUGH_FINISH": 1, "CONTOUR_POCKET": 2, "MANUAL": 3,
    "SPIRAL_POCKET": 4, "LINEAR_POCKET": 5,
    "ENGRAVE": 10, "MACHINE_SURFACE": 11, "MACHINE_POLYLINE": 12,
    "DRILL": 21, "PECK": 22, "TAP": 23, "BORE": 24,
}

ACAM_DRILL_TYPE = {"DRILL": 0, "PECK": 1, "TAP": 2, "BORE": 3, "CHAMFER": 4}

ACAM_LEAD_TYPE = {
    "LINE": 0, "ARC": 1, "BOTH": 2, "NONE": 3, "NO_CHANGE": 4,
}

ACAM_LEAD_SIDE = {"LEFT": 0, "CENTER": 1, "RIGHT": 2}

ACAM_TOOL_TYPE = {
    "SQUARE": 0, "BULL": 1, "BALL": 2, "DRILL": 3, "TAP": 4,
    "USER": 5, "WHEEL": 6, "LOLLIPOP": 7,
}

ACAM_TOOL_SIDE = {"INSIDE": 0, "OUTSIDE": 1, "ON": 2}

ACAM_OUTPUT = {"FILE": 0, "SCREEN": 1, "PRINTER": 2}

ACAM_MENU = {
    "ADDINS": 1, "FILE": 2, "FILE_OPEN": 3, "FILE_SAVE": 4,
    "FILE_INPUT": 5, "FILE_OUTPUT": 6, "FILE_POST": 7,
    "FILE_CONFIGURE": 8, "EDIT": 9, "VIEW": 10, "GEO": 11,
    "3D": 12, "UTILS": 13, "CAD": 14, "MACHINE": 15,
    "HELP": 16, "NEW": 17, "SPECIALGEO": 18, "SPECIALFUN": 19,
    "MACHINE_SETUP": 20, "MACHINE_OPS": 21, "MACHINE_3D": 22,
    "MACHINE_EDIT": 23,
}


# ---------------------------------------------------------------------------
# COM wrapper exceptions
# ---------------------------------------------------------------------------
class AlphaCAMError(RuntimeError):
    """Generic AlphaCAM automation error."""


class AlphaCAMNotRunning(AlphaCAMError):
    """AlphaCAM is not running or could not be started."""


# ---------------------------------------------------------------------------
# Connection state
# ---------------------------------------------------------------------------
class ConnectionState(enum.Enum):
    """Tracks the lifecycle of the COM connection to AlphaCAM."""
    DISCONNECTED = "disconnected"
    CONNECTING = "connecting"
    CONNECTED = "connected"
    RECONNECTING = "reconnecting"
    FAILED = "failed"


# ---------------------------------------------------------------------------
# Main wrapper
# ---------------------------------------------------------------------------
class AlphaCAM:
    """Wraps the AlphaCAM Application COM object.

    Features:
    - Automatic reconnect with exponential backoff when AlphaCAM is restarted
    - Connection state tracking via observer callbacks
    - Heartbeat detection before each COM operation
    - Graceful degradation with clear error messages
    """

    def __init__(self, prog_id: str = "aroutaps.Application",
                 visible: bool = True,
                 max_reconnect_attempts: int = 5,
                 reconnect_base_delay: float = 1.0):
        _ensure_com()
        self._prog_id = prog_id
        self._app: Any = None
        self._visible = visible
        self._state = ConnectionState.DISCONNECTED
        self._state_callbacks: list[Callable[[ConnectionState, ConnectionState], None]] = []
        self._max_reconnect_attempts = max_reconnect_attempts
        self._reconnect_base_delay = reconnect_base_delay
        # ── 原始窗口状态快照（_connect 中填充）─────────────────────────
        # 用于确保我们不意外改变用户的主窗口布局。
        self._orig_visible: bool = True
        self._orig_window_state: Any = None
        # ──────────────────────────────────────────────────────────────
        self._connect()
        atexit.register(self._cleanup)

    # ---- connect / disconnect / reconnect ---------------------------------
    #
    # ═══════════════════════════════════════════════════════════════════════
    #  操作规范 — 窗口管理
    #
    #  1. 绝对不允许改变 AlphaCAM 主窗口的大小（Width/Height）和位置
    #     （Left/Top）。这是最高优先级的约束。
    #  2. 不允许改变主窗口的状态（WindowState — 最大化/最小化/还原）。
    #  3. Visible 属性仅在连接时按用户配置设置一次，_cleanup 中不再改
    #     变，避免释放 COM 时意外弹窗改变用户布局。
    #  4. 内部图形视图窗口（ViewWindow）的缩放、平移、视角切换不受此
    #     限制 — 这些操作应通过 view_zoom_* 和 view_set_direction 进行。
    # ═══════════════════════════════════════════════════════════════════════

    def _set_state(self, new_state: ConnectionState):
        """Update connection state and fire callbacks on change."""
        old_state = self._state
        if old_state == new_state:
            return
        self._state = new_state
        logger.info(
            "Connection state: %s -> %s",
            old_state.value, new_state.value,
        )
        for cb in self._state_callbacks:
            try:
                cb(new_state, old_state)
            except Exception:
                logger.exception("Connection state callback failed")

    def set_state_callback(
        self, callback: Callable[[ConnectionState, ConnectionState], None]
    ):
        """Register a callback invoked when connection state changes.

        The callback receives ``(new_state, old_state)`` as arguments.
        Multiple callbacks are supported; remove with ``clear_state_callbacks``.
        """
        self._state_callbacks.append(callback)

    def clear_state_callbacks(self):
        """Remove all registered state change callbacks."""
        self._state_callbacks.clear()

    def _check_alive(self) -> bool:
        """Probe whether the COM connection is truly alive.

        Performs a two-level check:
          1. Quick-name read (catches most disconnections)
          2. Read ``ActiveDrawing`` (forces a real COM round-trip to
             detect zombie handles from restarted AlphaCAM instances)

        Returns ``True`` only when both succeed.
        """
        if self._app is None:
            return False
        try:
            # Level 1: trivial property read (fast, most common case)
            _ = self._app.Name
            # Level 2: deeper probe — forces a real round-trip to the
            # server process and catches zombie/stale RPC handles.
            # ActiveDrawing may raise if the server is gone or the
            # connection handle points to a terminated process.
            _ = self._app.ActiveDrawing
            return True
        except Exception:
            return False

    def _connect(self):
        """
        Connect to AlphaCAM via COM automation.

        Must be called *after* the previous connection has been fully
        released (via ``_cleanup()``) so that a fresh ``Dispatch`` can
        create a new server instance.

        Strategy:
          1. Try GetActiveObject (attaches to an existing COM-launched instance)
          2. Fall back to CreateObject/Dispatch (starts AlphaCAM fresh via COM)
        """
        self._set_state(ConnectionState.CONNECTING)
        try:
            try:
                self._app = _win32com.GetActiveObject(self._prog_id)
            except Exception:
                self._app = _win32com.Dispatch(self._prog_id)

            # ── 保存原始窗口状态快照 ────────────────────────────────────
            # 保存 Visible and WindowState 以便后续操作不意外改变用户布局。
            # 绝不保存或修改 Width/Height/Left/Top。
            self._orig_visible = self._safe_get(
                self._app, "Visible", True
            )
            self._orig_window_state = self._safe_get(
                self._app, "WindowState", None
            )

            # ── 按用户配置设置可见性 ─────────────────────────────────────
            # 只在用户通过 ALPHACAM_VISIBLE 环境变量明确要求时才改变。
            # 绝不改变窗口大小、位置或 WindowState。
            if self._visible != self._orig_visible:
                self._app.Visible = self._visible

            # ── 实例可用性验证 + 窗口激活 ────────────────────────────────
            # 若 COM 附加到非前台/最小化/旧实例，VBE 访问可能失败。
            # 用户已授权：连接后若窗口不可见则激活并还原它（不动大小/位置）。
            if not self._validate_instance():
                logger.warning(
                    "Connected instance validation failed; attempting window activate"
                )
                self._activate_window()
                self._validate_instance()

            # ── 多实例交叉校验 ─────────────────────────────────────────
            # COM GetActiveObject 在多 Acam.exe 并存时可能附加到旧/无窗口实例；
            # 用 Frame.WindowHandle 与可见主窗口对比，不一致时告警。
            try:
                if not self.validate_instance_window():
                    logger.warning(
                        "Connected COM instance does not match the visible main window "
                        "(possible multi-instance); operations may target a stale instance"
                    )
            except Exception:
                pass

            self._set_state(ConnectionState.CONNECTED)
        except Exception as exc:
            self._app = None
            self._set_state(ConnectionState.FAILED)
            raise AlphaCAMNotRunning(
                f"Cannot connect to AlphaCAM ({self._prog_id}): {exc}"
            ) from exc

    def _validate_instance(self) -> bool:
        """Validate the connected instance is usable (name readable, VBE accessible)."""
        try:
            name = self._safe_get(self._app, "Name", "")
            if not name:
                return False
            # Probe VBE access (read-only, no modification)
            try:
                vbe = self._app.VBE
                proj = vbe.ActiveVBProject
                if proj is None:
                    _ = vbe.VBProjects.Count
            except Exception:
                logger.warning("VBE object model not accessible on connected instance")
            return True
        except Exception:
            return False

    def _activate_window(self) -> bool:
        """Bring the AlphaCAM main window to the foreground and restore it.

        User-authorized: only activates/restores the window; never changes
        its size or position (Width/Height/Left/Top untouched).
        Window identification: class ``AlphaCAM_3DMILL`` preferred (PID-verified),
        title-keyword fallback (multi-instance safe).
        """
        try:
            import ctypes
            user32 = ctypes.windll.user32
            main = self._find_main_window()
            if main is None:
                logger.warning("AlphaCAM main window not found for activation")
                return False
            hwnd = main["hwnd"]
            user32.ShowWindow(hwnd, 1)  # SW_NORMAL (restore)
            user32.SetForegroundWindow(hwnd)
            logger.info("AlphaCAM window activated (hwnd=%s)", hwnd)
            return True
        except Exception as exc:
            logger.warning("Window activation failed: %s", exc)
            return False

    # ---- window / process diagnostics & management ----------------------
    # (read-only unless explicitly calling close_acam_dialogs)

    def _enum_acam_windows(self) -> list[dict]:
        """Read-only: enumerate visible windows belonging to Acam.exe processes.

        Each item: ``{hwnd, pid, class, title}``. PID-verified so unrelated
        apps with similar titles are excluded.
        """
        import ctypes
        import subprocess
        user32 = ctypes.windll.user32

        pids = set()
        out = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq Acam.exe", "/FO", "CSV", "/NH"],
            capture_output=True, text=True,
        ).stdout
        for line in out.strip().splitlines():
            if "Acam.exe" in line:
                try:
                    pids.add(int(line.split(",")[1].strip('"')))
                except (IndexError, ValueError):
                    pass
        if not pids:
            return []

        found = []

        @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
        def enum_cb(hwnd, _lparam):
            pid = ctypes.c_ulong()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            if pid.value not in pids or not user32.IsWindowVisible(hwnd):
                return True
            cls = ctypes.create_unicode_buffer(256)
            user32.GetClassNameW(hwnd, cls, 256)
            length = user32.GetWindowTextLengthW(hwnd)
            title = ""
            if length > 0:
                buf = ctypes.create_unicode_buffer(length + 1)
                user32.GetWindowTextW(hwnd, buf, length + 1)
                title = buf.value
            found.append({"hwnd": hwnd, "pid": pid.value, "class": cls.value, "title": title})
            return True

        user32.EnumWindows(enum_cb, 0)
        return found

    def get_acam_windows(self) -> list[dict]:
        """Read-only: visible windows of Acam.exe processes (diagnostics)."""
        return self._enum_acam_windows()

    def get_acam_processes(self) -> list[dict]:
        """Read-only: Acam.exe processes (pid / session / memory)."""
        import subprocess
        procs = []
        out = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq Acam.exe", "/FO", "CSV", "/NH"],
            capture_output=True, text=True,
        ).stdout
        for line in out.strip().splitlines():
            if "Acam.exe" in line:
                parts = [p.strip('"') for p in line.split(",")]
                procs.append({"pid": int(parts[1]), "session": parts[2], "mem_kb": parts[4]})
        return procs

    def _find_main_window(self) -> dict | None:
        """Find the AlphaCAM main window among Acam.exe windows.

        Strategy: class ``AlphaCAM_3DMILL`` (strong signal) first, then
        title-keyword fallback. All candidates are PID-verified.
        """
        wins = self._enum_acam_windows()
        for w in wins:
            if w["class"] == "AlphaCAM_3DMILL":
                return w
        include = ("3d 5-", "alphacam", "alpha cam")
        exclude = (
            "visual studio code", "code -", "readme", "markdown", ".md",
            "chrome", "edge", "firefox", "explorer", "terminal",
            "cmd.exe", "powershell", "notepad", "visual basic", "宏",
        )
        for w in wins:
            low = w["title"].lower()
            if any(k in low for k in include) and not any(e in low for e in exclude):
                return w
        return None

    def validate_instance_window(self) -> bool:
        """Cross-check the connected COM instance against the visible main window.

        Reads ``App.Frame.WindowHandle`` and compares with the enumerated main
        window hwnd. Returns False when they mismatch (e.g. multi-instance,
        connected to a windowless/old instance) — callers should warn.
        """
        try:
            h = self._safe_get(self._app.Frame, "WindowHandle", None)
        except Exception:
            h = None
        main = self._find_main_window()
        ok = h is not None and main is not None and int(h) == main["hwnd"]
        if not ok and main is not None:
            logger.warning(
                "COM instance window mismatch: Frame.WindowHandle=%s, main hwnd=%s",
                h, main["hwnd"],
            )
        return ok

    def close_acam_dialogs(self, force: bool = False) -> list[dict]:
        """Close standard dialog windows (#32770) belonging to Acam.exe.

        Safe by default: only targets ``#32770`` (standard dialog class), never
        the main window (``AlphaCAM_3DMILL``) or the VBE editor. Returns the
        list of closed windows. ``force`` also closes non-standard dialog classes.
        """
        import ctypes
        user32 = ctypes.windll.user32
        closed = []
        for w in self._enum_acam_windows():
            cls = w["class"]
            if cls == "#32770" or (force and cls not in ("AlphaCAM_3DMILL", "wndclass_desked_gsk")):
                if user32.PostMessageW(w["hwnd"], 0x0010, 0, 0):  # WM_CLOSE
                    closed.append(w)
                    logger.info("Closed dialog: hwnd=%s class=%s title=%s", w["hwnd"], cls, w["title"])
        return closed

    def detect_error_dialogs(self) -> list[dict]:
        """Read-only: detect open dialog windows (#32770) of Acam.exe and read
        their full content (message text + button labels) via child controls.

        Useful to "listen" to AlphaCAM error/alert popups that COM calls
        cannot see. Returns ``[{hwnd, pid, title, texts}]``.
        """
        import ctypes
        user32 = ctypes.windll.user32
        result = []
        for w in self._enum_acam_windows():
            if w["class"] != "#32770":
                continue
            texts = []

            @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
            def child_cb(hwnd, _lparam):
                length = user32.GetWindowTextLengthW(hwnd)
                if length > 0:
                    buf = ctypes.create_unicode_buffer(length + 1)
                    user32.GetWindowTextW(hwnd, buf, length + 1)
                    t = buf.value.strip()
                    if t:
                        texts.append(t)
                return True

            user32.EnumChildWindows(w["hwnd"], child_cb, 0)
            result.append({
                "hwnd": w["hwnd"],
                "pid": w["pid"],
                "title": w["title"],
                "texts": texts,
            })
        return result

    def _reconnect(self) -> bool:
        """Attempt to reconnect with exponential backoff.

        Returns ``True`` on success.  Sets state to ``FAILED`` and
        returns ``False`` when all attempts are exhausted.
        """
        self._set_state(ConnectionState.RECONNECTING)
        self._cleanup()  # release the stale COM references

        for attempt in range(self._max_reconnect_attempts):
            if attempt > 0:
                delay = min(
                    self._reconnect_base_delay * (2 ** (attempt - 1)),
                    30.0,
                )
                logger.info(
                    "Reconnect attempt %d/%d, waiting %.1fs …",
                    attempt + 1, self._max_reconnect_attempts, delay,
                )
                time.sleep(delay)

            try:
                self._connect()
                logger.info(
                    "Reconnect succeeded after %d attempt(s)",
                    attempt + 1,
                )
                return True
            except AlphaCAMNotRunning:
                logger.warning(
                    "Reconnect attempt %d/%d failed",
                    attempt + 1, self._max_reconnect_attempts,
                )
                continue

        self._set_state(ConnectionState.FAILED)
        logger.error(
            "All %d reconnect attempts exhausted",
            self._max_reconnect_attempts,
        )
        return False

    def ensure_connection(self) -> None:
        """Verify the COM connection is alive; attempt reconnect if not.

        Call this before every COM operation that the MCP layer dispatches.
        Raises ``AlphaCAMNotRunning`` when reconnection fails.
        """
        if self._state is ConnectionState.FAILED:
            raise AlphaCAMNotRunning(
                "AlphaCAM connection is in FAILED state. "
                "Start AlphaCAM manually and call restart() to retry."
            )
        if self._check_alive():
            return
        # Connection is dead — attempt to revive it
        if not self._reconnect():
            raise AlphaCAMNotRunning(
                f"AlphaCAM is not running (reconnect failed after "
                f"{self._max_reconnect_attempts} attempts). "
                "Please start AlphaCAM and try again."
            )

    def _cleanup(self):
        """Release the COM object and force garbage collection.

        ⚠ Does NOT change ``Visible`` or any other window property.
          The user's window layout is preserved as-is.
        """
        if self._app is not None:
            # Do NOT set self._app.Visible here — that would change the
            # user's window layout on cleanup.  Just release the reference.
            self._app = None
        import gc
        gc.collect()
        # Don't set state here — caller (reconnect / restart) sets it

    def restart(self):
        """Disconnect and reconnect with a fresh COM session."""
        was_connected = self._check_alive()
        self._cleanup()
        self._state = ConnectionState.DISCONNECTED
        logger.info("Restarting COM connection …")
        if not self._reconnect():
            raise AlphaCAMNotRunning(
                f"Restart failed after {self._max_reconnect_attempts} attempts."
            )
        return {"status": "ok", "reconnected": was_connected}

    @property
    def app(self) -> Any:
        """The raw COM Application object."""
        return self._app

    @property
    def is_connected(self) -> bool:
        """Check if the COM transport is alive right now (no reconnect)."""
        return self._state is ConnectionState.CONNECTED and self._check_alive()

    @property
    def connection_state(self) -> ConnectionState:
        """Current connection state (DISCONNECTED / CONNECTING / CONNECTED / …)."""
        return self._state

    # ---- info / status ---------------------------------------------------

    def get_info(self) -> dict:
        """Return basic info about the AlphaCAM instance.

        ⚠  ``window_*`` fields are READ-ONLY observations.  The bridge
           never changes the main window's size, position, or state.
        """
        return {
            "name": self._safe_get(self._app, "Name", ""),
            "full_name": self._safe_get(self._app, "FullName", ""),
            "path": self._safe_get(self._app, "Path", ""),
            "version": str(self._safe_get(self._app, "AlphacamVersion", "")),
            "api_version": self._safe_get(self._app, "ApiVersion", 0),
            "program_letter": chr(self._safe_get(self._app, "ProgramLetter", 77)),
            "program_level": self._safe_get(self._app, "ProgramLevel", 0),
            "licomdat_path": self._safe_get(self._app, "LicomdatPath", ""),
            "licomdir_path": self._safe_get(self._app, "LicomdirPath", ""),
            "post_file_name": self._safe_get(self._app, "PostFileName", ""),
            "visible": self._safe_get(self._app, "Visible", False),
            "window_state": self._safe_get(self._app, "WindowState", None),
            "is_connected": self.is_connected,
            "connection_state": self._state.value,
        }

    # ---- drawing management ----------------------------------------------

    @property
    def active_drawing(self) -> Any:
        """Get the active Drawing object (or None)."""
        try:
            return self._app.ActiveDrawing
        except Exception:
            return None

    def new_drawing(self):
        """Clear everything and start a new drawing."""
        self._app.New()

    def open_drawing(self, file_path: str) -> dict:
        """Open an AlphaCAM drawing file (.amd etc.)."""
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"File not found: {file_path}")
        drw = self._app.OpenDrawing(file_path)
        return self._drawing_info(drw)

    def open_dxf(self, file_path: str, clear: bool = True) -> dict:
        """Open a DXF/DWG file."""
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"File not found: {file_path}")
        drw = self._app.OpenDxfFile(file_path, clear)
        return self._drawing_info(drw)

    def open_step(self, file_path: str, clear: bool = True) -> dict:
        """Open a STEP file."""
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"File not found: {file_path}")
        drw = self._app.OpenStepFile(file_path, clear)
        return self._drawing_info(drw)

    def open_stl(self, file_path: str, clear: bool = True) -> dict:
        """Open an STL file."""
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"File not found: {file_path}")
        drw = self._app.OpenStlFile(file_path, clear)
        return self._drawing_info(drw)

    def open_external(self, file_path: str, clear: bool = True) -> dict:
        """Open via external import add-in (Parasolid, Inventor, etc.)."""
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"File not found: {file_path}")
        drw = self._app.OpenExternalFile(file_path, clear)
        return self._drawing_info(drw)

    def save_drawing(self, file_path: Optional[str] = None):
        """Save the active drawing."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        if file_path:
            drw.SaveAs(file_path)
        else:
            drw.Save()

    def close_drawing(self):
        """Close without saving — starts new empty drawing."""
        self._app.New()

    # ---- drawing info ----------------------------------------------------

    def _drawing_info(self, drw: Any) -> dict:
        """Extract info from a Drawing object."""
        if drw is None:
            return {"error": "No active drawing"}
        try:
            self._safe_get(drw, "Geometries", None)
            self._safe_get(drw, "ToolPaths", None)
            ops = self._safe_get(drw, "Operations", None)
            self._safe_get(drw, "Layers", None)
            self._safe_get(drw, "Surfaces", None)
            return {
                "name": self._safe_get(drw, "Name", ""),
                "full_name": self._safe_get(drw, "FullName", ""),
                "modified": bool(self._safe_get(drw, "Modified", False)),
                "geo_count": self._safe_get(drw, "GetGeoCount", 0),
                "toolpath_count": self._safe_get(drw, "GetToolPathCount", 0),
                "layer_count": self._safe_get(drw, "GetLayerCount", 0),
                "operations_count": (
                    self._safe_get(ops, "Count", 0) if ops else 0
                ),
            }
        except Exception as exc:
            return {"error": str(exc)}

    def get_drawing_info(self) -> dict:
        """Info about the active drawing."""
        return self._drawing_info(self.active_drawing)

    def list_geometries(self) -> list[dict]:
        """List all geometries in the active drawing."""
        drw = self.active_drawing
        if drw is None:
            return []
        result = []
        try:
            count = drw.GetGeoCount()
            first = drw.GetFirstGeo()
            drw.GetLastGeo()
            if first is not None:
                result.append({
                    "index": 1,
                    "type": self._path_type_name(first),
                    "length": round(self._safe_get(first, "Length", 0.0), 3),
                    "closed": bool(self._safe_get(first, "Closed", False)),
                    "selected": bool(self._safe_get(first, "Selected", False)),
                })
            result.append({
                "total_count": count,
                "has_multiple": count > 1,
            })
        except Exception as exc:
            result.append({"error": str(exc)})
        return result

    def list_toolpaths(self) -> list[dict]:
        """List all toolpaths."""
        drw = self.active_drawing
        if drw is None:
            return []
        result = []
        try:
            count = drw.GetToolPathCount()
            first = drw.GetFirstToolPath()
            drw.GetLastToolPath()
            if first is not None:
                result.append({
                    "index": 1,
                    "length": round(self._safe_get(first, "Length", 0.0), 3),
                })
            result.append({
                "total_count": count,
                "has_multiple": count > 1,
            })
        except Exception as exc:
            result.append({"error": str(exc)})
        return result

    def list_operations(self) -> list[dict]:
        """List all operations."""
        drw = self.active_drawing
        if drw is None:
            return []
        result = []
        ops = self._safe_get(drw, "Operations", None)
        if ops is None:
            return []
        for i in range(1, ops.Count + 1):
            op = ops.Item(i)
            try:
                subs = self._safe_get(op, "SubOperations", None)
                sub_count = self._safe_get(subs, "Count", 0) if subs else 0
                result.append({
                    "number": self._safe_get(op, "Number", 0),
                    "visible": bool(self._safe_get(op, "Visible", True)),
                    "sub_operation_count": sub_count,
                })
            except Exception:
                result.append({"number": i})
        return result

    # ---- geometry creation -----------------------------------------------

    def create_rectangle(self, x1: float, y1: float,
                         x2: float, y2: float) -> dict:
        """Create a rectangle."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = drw.CreateRectangle(x1, y1, x2, y2)
        return {"path_type": self._path_type_name(p), "length": p.Length}

    def create_circle(self, diameter: float, xc: float, yc: float) -> dict:
        """Create a circle by diameter and center."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = drw.CreateCircle(diameter, xc, yc)
        return {"path_type": self._path_type_name(p), "length": p.Length}

    def create_circle_3pts(self, x1, y1, x2, y2, x3, y3) -> dict:
        """Create a circle by 3 points."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = drw.CreateCircle2(x1, y1, x2, y2, x3, y3)
        return {"path_type": self._path_type_name(p), "length": p.Length}

    def create_line(self, x1, y1, x2, y2) -> dict:
        """Create a 2D line."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = drw.Create2DLine(x1, y1, x2, y2)
        return {"path_type": self._path_type_name(p), "length": p.Length}

    def create_polygon(self, diameter: float, sides: int, xc: float = 0,
                       yc: float = 0, inside_circle: bool = True) -> dict:
        """Create a regular polygon.

        API note (verified against the tempacamapi reference): the real
        signature is ``CreatePolygon(Diameter, NumSides, InsideCircle, CenterX,
        CenterY)`` -- the base circle's *diameter*, not a radius, and there is
        no start angle. The previous wrapper passed (xc, yc, radius, sides,
        start_angle); the argument count happened to match, so instead of
        raising it silently produced nonsense geometry.
        """
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = drw.CreatePolygon(float(diameter), int(sides),
                              bool(inside_circle), float(xc), float(yc))
        return {"path_type": self._path_type_name(p), "length": p.Length}

    def create_ellipse(self, width: float, height: float, xc: float = 0,
                       yc: float = 0, num_quads: int = 4,
                       arcs_per_quad: int = 4) -> dict:
        """Create an ellipse.

        API note (verified against the tempacamapi reference): the real
        signature is ``CreateEllipse(Width, Height, NumQuads, NumArcsPerQuad,
        CenterX, CenterY)`` -- Width/Height are the **full** X/Y dimensions, and
        there is **no rotation argument** (use an ellipse with the long
        dimension on X, or build the shape from arcs). The previous wrapper
        passed 5 positional args and always failed with "无效的参数数目"
        (DISP_E_BADPARAMCOUNT).
        """
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = drw.CreateEllipse(float(width), float(height), int(num_quads),
                              int(arcs_per_quad), float(xc), float(yc))
        return {"path_type": self._path_type_name(p), "length": p.Length}

    def create_text(self, text: str, height: float, x: float, y: float,
                    font: str = "Arial", align: int = 0,
                    angle: float = 0) -> dict:
        """Create a text object.

        Note: Font must be set via the Drawing.Font property before
        calling CreateText, and font names may require a special prefix
        (e.g. "A" for Arial, "T" for TrueType).
        """
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        drw.Font = font
        drw.CreateText(text, x, y, height)
        return {"text": text, "height": height, "x": x, "y": y}

    # ---- workplane & layer -----------------------------------------------

    def create_workplane(self, name: str, x: float = 0, y: float = 0,
                         z: float = 0, i: float = 0, j: float = 0,
                         k: float = 1, x2: float = 1, y2: float = 0) -> dict:
        """Create a work plane."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        wp = drw.CreateWorkPlane(name, x, y, z, i, j, k, x2, y2)
        return {"name": wp.Name, "id": wp.Id}

    def set_workplane(self, name: str) -> bool:
        """Set the active work plane by name."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        wp = drw.GetWorkPlane(name)
        if wp is None:
            raise AlphaCAMError(f"Work plane '{name}' not found")
        drw.SetWorkPlane(wp)
        return True

    def create_layer(self, name: str, color: Optional[int] = None) -> dict:
        """Create or get a layer."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        lyr = drw.CreateLayer(name)
        if color is not None:
            lyr.ColorRGB = color
        return {"name": lyr.Name, "active": lyr.Active,
                "visible": lyr.Visible, "locked": lyr.Lock}

    def list_layers(self) -> list[dict]:
        """List all layers.

        API note (verified against the tempacamapi reference and on a live
        drawing): ``Drawing.GetLayer`` returns the **active user layer** and
        takes no argument, so ``GetLayer(i)`` fails with "GetLayer() takes 1
        positional argument but 2 were given". Enumeration is
        ``GetFirstLayer()`` followed by ``Layer.GetNext()`` until it yields
        ``None`` -- both are methods, not properties.
        """
        drw = self.active_drawing
        if drw is None:
            return []
        result = []
        try:
            count = drw.GetLayerCount()
            layer = drw.GetFirstLayer()
            for index in range(1, count + 1):
                if layer is None:
                    break
                result.append({
                    "index": index,
                    "name": self._safe_get(layer, "Name", ""),
                    "active": bool(self._safe_get(layer, "Active", False)),
                    "visible": bool(self._safe_get(layer, "Visible", False)),
                    "locked": bool(self._safe_get(layer, "Lock", False)),
                    "special": bool(self._safe_get(layer, "Special", 0)),
                })
                layer = layer.GetNext()
        except Exception as exc:
            result.append({"error": str(exc)})
        return result

    # ---- tool selection --------------------------------------------------

    def delete_selected(self):
        """Delete all selected geometries in the active drawing."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        count = 0
        p = drw.GetFirstGeo()
        while p is not None:
            try:
                if p.Selected:
                    p.Erase()
                    count += 1
            except Exception:
                pass
            try:
                p = drw.GetLastGeo()
            except Exception:
                break
        return {"deleted_count": count}

    def delete_all_geometries(self):
        """Delete all geometries (keeps toolpaths, layers, etc.)."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        drw.Clear(True, False, False, False, False, False, False, False)
        return {"status": "ok", "action": "all geometries cleared"}

    def trim_with_boundary(self, boundary_index: int = 0,
                           line_indices: Optional[list[int]] = None) -> dict:
        """
        Trim lines by a boundary (closed path). Uses TrimWithCuttingGeos to
        truncate lines at boundary edges and remove external portions.

        Args:
            boundary_index: 1-based index of the boundary geometry (0=use selected)
            line_indices: 1-based indices of lines to trim (None = all intersecting)
        """
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")

        first = drw.GetFirstGeo()
        if first is None:
            raise AlphaCAMError("No geometries in drawing")

        boundary = self._find_geo_by_index_or_selected(boundary_index)
        if boundary is None:
            raise AlphaCAMError("Boundary geometry not found or not selected")

        if not boundary.Closed:
            raise AlphaCAMError("Boundary geometry must be a closed path")

        # Collect lines to trim
        lines_to_trim = self._collect_lines_to_trim(boundary, line_indices)
        if not lines_to_trim:
            return {"boundary_found": True, "total_lines_trimmed": 0,
                    "message": "No intersecting lines found"}

        total_trims = 0
        processed = 0
        errors = []

        for line in lines_to_trim:
            try:
                if not line.TestIntersectPath(boundary, 0, 0):
                    processed += 1
                    continue

                # Select boundary as cutting tool
                drw.SetGeosSelected(False)
                boundary.Selected = True

                # Get both endpoint coordinates
                first_elem = line.GetFirstElem()
                last_elem = line.GetLastElem()
                sx, sy = first_elem.StartXG, first_elem.StartYG
                ex, ey = last_elem.EndXG, last_elem.EndYG

                # Trim each external endpoint (TrimWithCuttingGeos deletes
                # the portion containing the specified point)
                if not boundary.IsPointInside(sx, sy):
                    line.TrimWithCuttingGeos(sx, sy)
                    total_trims += 1
                    drw.SetGeosSelected(False)
                    boundary.Selected = True

                if not boundary.IsPointInside(ex, ey):
                    line.TrimWithCuttingGeos(ex, ey)
                    total_trims += 1

                processed += 1

            except Exception as exc:
                errors.append(str(exc))
                processed += 1

        drw.SetGeosSelected(False)
        drw.Redraw()

        return {
            "boundary_found": True,
            "total_lines_processed": processed,
            "total_trims_applied": total_trims,
            "errors": errors if errors else None,
        }

    def select_tool(self, name_or_path: str = "$USER") -> dict:
        """Select a tool. Use '$USER' for the tool selection dialog."""
        try:
            tool = self._app.SelectTool(name_or_path)
            if tool is None:
                return {"error": "No tool selected", "name": name_or_path}
            return {
                "name": self._safe_get(tool, "Name", ""),
                "diameter": self._safe_get(tool, "Diameter", 0.0),
                "type": self._safe_get(tool, "Type", -1),
                "number": self._safe_get(tool, "Number", 0),
                "corner_radius": self._safe_get(tool, "CornerRadius", 0.0),
                "length": self._safe_get(tool, "Length", 0.0),
                "spindle_speed": self._safe_get(tool, "SpindleSpeed", 0.0),
                "num_teeth": self._safe_get(tool, "NumberOfTeeth", 0),
            }
        except Exception as exc:
            raise AlphaCAMError(f"Tool selection failed: {exc}") from exc

    def get_current_tool(self) -> dict:
        """Get the currently selected tool."""
        tool = self._app.GetCurrentTool()
        if tool is None:
            return {"error": "No tool selected"}
        return {
            "name": self._safe_get(tool, "Name", ""),
            "diameter": self._safe_get(tool, "Diameter", 0.0),
            "number": self._safe_get(tool, "Number", 0),
        }

    # ---- machining -------------------------------------------------------

    def create_mill_data(self, params: dict) -> Any:
        """Create a MillData object and set properties from a dict."""
        md = self._app.CreateMillData()
        prop_map = {
            "safe_rapid_level": "SafeRapidLevel",
            "rapid_down_to": "RapidDownTo",
            "final_depth": "FinalDepth",
            "material_top": "MaterialTop",
            "depth_of_cut": "DepthOfCut",
            "max_depth_per_cut": "MaxDepthPerCut",
            "cut_feed": "CutFeed",
            "down_feed": "DownFeed",
            "spindle_speed": "SpindleSpeed",
            "stock": "Stock",
            "stock_xy": "StockXY",
            "stock_z": "StockZ",
            "number_of_cuts": "NumberOfCuts",
            "bidirectional": "Bidirectional",
            "width_of_cut": "WidthOfCut",
            "process_type": "ProcessType2",
            "drill_type": "DrillType",
            "bottom_of_hole": "BottomOfHole",
            "peck_distance": "PeckDistance",
            "dwell_time": "DwellTime",
            "thread_pitch": "ThreadPitch",
            "coolant": "Coolant",
            "mc_comp": "McComp",
            "chord_error": "ChordError",
            "tool_number": "ToolNumber",
            "offset_number": "OffsetNumber",
            "op_no": "OpNo",
            "sides": "Sides",
            "side_angle": "SideAngle",
            "pocket_type": "PocketType",
            "auto_z": "AutoZ",
            "auto_z_ramp_angle": "AutoZRampAngle",
            "auto_z_max_depth_per_cut": "AutoZMaxDepthOfCut",
            "auto_z_min_depth_per_cut": "AutoZMinDepthOfCut",
            "helical_interpolation": "HelicalInterpolation",
        }
        for py_name, acam_name in prop_map.items():
            if py_name in params:
                try:
                    setattr(md, acam_name, params[py_name])
                except Exception:
                    pass  # skip invalid properties
        return md

    def run_machining(self, mill_data_params: dict,
                      select_geo: bool = True) -> dict:
        """Run a machining operation with the given parameters."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")

        md = self.create_mill_data(mill_data_params)

        process = mill_data_params.get("process_type", 1)
        result = None

        try:
            if process in (1, 2, 3, 4, 5):  # RoughFinish, Pocket, etc.
                result = md.RoughFinish()
            elif process == 10:  # Engrave
                result = md.Engrave()
            elif process in (21, 22, 23, 24):  # Drill
                result = md.DrillTap()
            else:
                result = md.RoughFinish()
        except Exception as exc:
            raise AlphaCAMError(f"Machining failed: {exc}") from exc

        paths_created = 0
        if result is not None:
            try:
                paths_created = result.Count
            except Exception:
                paths_created = 1

        drw.ZoomAll()
        return {
            "paths_created": paths_created,
            "process_type": process,
            "parameters": mill_data_params,
        }

    def output_nc(self, file_path: str,
                  output_to: int = 0,
                  visible_only: bool = True) -> dict:
        """Output NC code to file."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        # Ensure directory exists
        os.makedirs(os.path.dirname(file_path), exist_ok=True)
        try:
            drw.OutputNC(file_path, output_to, visible_only)
        except Exception as exc:
            raise AlphaCAMError(f"NC output failed: {exc}") from exc
        return {
            "file_path": file_path,
            "output_type": output_to,
            "success": os.path.exists(file_path),
        }

    # ---- VBA / automation ------------------------------------------------

    def run_vba_macro(self, macro_name: str,
                      params: Optional[list] = None) -> Any:
        """Run a VBA macro by name with optional parameters."""
        args = [macro_name]
        if params:
            args.extend(params[:8])  # max 8 params
        try:
            result = self._app.Run(*args)
            return {"result": str(result) if result is not None else None}
        except Exception as exc:
            raise AlphaCAMError(f"VBA macro failed: {exc}") from exc

    # ---- VBA module management -----------------------------------------

    def _get_vba_project(self) -> Any:
        """Get the target VBA project: ActiveVBProject if available, else CDM project, else first project.

        Retries briefly to allow the VBE object model to become ready
        (e.g. right after AlphaCAM start or when the VBA IDE is busy).
        """
        import time as _time
        last_proj = None
        for _attempt in range(3):
            vbe = self._app.VBE
            proj = vbe.ActiveVBProject
            if proj is not None:
                return proj
            # Try to find CDM project by name
            try:
                for p in vbe.VBProjects:
                    if p.Name == "CDM":
                        return p
            except Exception:
                pass
            # Fall back to first project
            try:
                if vbe.VBProjects.Count > 0:
                    return vbe.VBProjects(1)
            except Exception:
                pass
            last_proj = proj
            _time.sleep(0.5)
        return last_proj

    def list_vba_modules(self) -> list[dict]:
        """List all VBA modules (standard modules, forms, classes) in the active project."""
        modules = []
        try:
            proj = self._get_vba_project()
            for comp in proj.VBComponents:
                modules.append({
                    "name": comp.Name,
                    "type": str(comp.Type),
                })
        except Exception as exc:
            raise AlphaCAMError(f"Failed to list VBA modules: {exc}. Please close any popup/dialog in AlphaCAM (e.g. an error MsgBox) and retry.") from exc
        return modules

    def get_vba_code(self, module_name: str) -> dict:
        """Get the source code of a VBA module by name."""
        try:
            proj = self._get_vba_project()
            found = None
            for comp in proj.VBComponents:
                if comp.Name == module_name:
                    found = comp
                    break
            if found is None:
                raise AlphaCAMError(f"VBA module '{module_name}' not found")
            code = found.CodeModule.Lines(1, found.CodeModule.CountOfLines)
            return {"name": module_name, "code": code, "lines": found.CodeModule.CountOfLines}
        except AlphaCAMError:
            raise
        except Exception as exc:
            raise AlphaCAMError(f"Failed to get VBA code: {exc}. Please close any popup/dialog in AlphaCAM (e.g. an error MsgBox) and retry.") from exc

    def delete_vba_module(self, module_name: str) -> dict:
        """Delete a VBA module by name. Returns deleted module name."""
        try:
            proj = self._get_vba_project()
            found = None
            for comp in list(proj.VBComponents):
                if comp.Name == module_name:
                    found = comp
                    break
            if found is None:
                raise AlphaCAMError(f"VBA module '{module_name}' not found")
            proj.VBComponents.Remove(found)
            return {"status": "deleted", "name": module_name}
        except AlphaCAMError:
            raise
        except Exception as exc:
            raise AlphaCAMError(f"Failed to delete VBA module: {exc}. Please close any popup/dialog in AlphaCAM (e.g. an error MsgBox) and retry.") from exc

    def install_vba_module(self, module_name: str, code: str) -> dict:
        """Install a VBA module by name with the given source code."""
        try:
            proj = self._get_vba_project()
            # Remove existing module with same name
            for comp in list(proj.VBComponents):
                if comp.Name == module_name:
                    proj.VBComponents.Remove(comp)
                    break
            # Add new module
            module = proj.VBComponents.Add(1)  # 1 = standard module
            module.Name = module_name
            module.CodeModule.AddFromString(code)
            return {"name": module_name, "status": "installed", "chars": len(code)}
        except Exception as exc:
            raise AlphaCAMError(f"Failed to install VBA module: {exc}. Please close any popup/dialog in AlphaCAM (e.g. an error MsgBox) and retry.") from exc

    def run_vba_line(self, code_line: str) -> dict:
        """Execute a single line of VBA code immediately.
        Creates a temp module, adds the code, runs it, then removes the module.
        """
        import uuid
        # 注意：VBA 模块名必须以字母开头，"_MCP_TEMP_..." 以下划线开头会
        # 导致 Name 赋值失败（模块保持默认名"模块N"），Run 找不到且清理残留
        temp_name = f"MCP_TEMP_{uuid.uuid4().hex[:8]}"
        try:
            proj = self._get_vba_project()
            module = proj.VBComponents.Add(1)
            module.Name = temp_name
            # 注意：VBA 模块名/过程名必须以字母开头。
            # 旧代码用 "_MCP_TEMP_..." 模块名（Name 赋值失败→残留"模块N"）
            # 和 "_MCP_Run" 过程名（编译错误"VBA 在编译时遇到错误"）。
            full_code = f"Public Sub MCPRun()\n{code_line}\nEnd Sub"
            module.CodeModule.AddFromString(full_code)
            # AlphaCAM App.Run 需要完整 "Project.Module.Procedure" 宏名，
            # 缺工程前缀会 E_FAIL
            self._app.Run(f"{proj.Name}.{temp_name}.MCPRun")
            # Cleanup
            proj.VBComponents.Remove(module)
            return {"status": "ok", "code": code_line}
        except Exception as exc:
            # Cleanup on error
            try:
                for comp in list(proj.VBComponents):
                    if comp.Name == temp_name:
                        proj.VBComponents.Remove(comp)
                        break
            except Exception:
                pass
            raise AlphaCAMError(f"VBA line execution failed: {exc}. Please close any popup/dialog in AlphaCAM (e.g. an error MsgBox) and retry.") from exc

    def run_vba_capture(self, code_line: str) -> dict:
        """Execute a VBA code line with structured error capture.

        Injects a temp module whose ``MCPCapRun`` wraps ``code_line`` in
        ``On Error`` handling, writing ``OK`` or ``ERR|<number>|<description>``
        to a temp file, then returns a structured dict. Handles both VBA
        runtime errors (captured) and VBA compile/launch failures (raised).
        """
        import os
        import tempfile
        import uuid

        temp_name = f"MCPCap_{uuid.uuid4().hex[:8]}"  # 必须以字母开头
        dump = os.path.join(tempfile.gettempdir(), f"mcpcap_{uuid.uuid4().hex[:8]}.txt")
        vba_dump = dump.replace("\\", "\\\\")

        code = (
            "Public Sub MCPCapRun()\n"
            "    Dim en As Long, ed As String\n"
            "    On Error GoTo EH\n"
            f"    {code_line}\n"
            f'    Open "{vba_dump}" For Output As #1\n'
            '    Print #1, "OK"\n'
            "    Close #1\n"
            "    Exit Sub\n"
            "EH:\n"
            "    ' \u5148\u4fdd\u5b58 Err\uff0c\u518d\u5904\u7406\uff08On Error Resume Next \u4f1a\u6e05\u7a7a Err\uff09\n"
            "    en = Err.Number: ed = Err.Description\n"
            "    On Error Resume Next\n"
            f'    Open "{vba_dump}" For Output As #1\n'
            '    Print #1, "ERR|" & en & "|" & ed\n'
            "    Close #1\n"
            "End Sub\n"
        )

        proj = self._get_vba_project()
        module = None
        try:
            module = proj.VBComponents.Add(1)
            module.Name = temp_name
            module.CodeModule.AddFromString(code)
            self._app.Run(f"{proj.Name}.{temp_name}.MCPCapRun")
        except Exception as exc:
            raise AlphaCAMError(f"VBA capture failed: {exc}") from exc
        finally:
            if module is not None:
                try:
                    proj.VBComponents.Remove(module)
                except Exception:
                    pass

        if os.path.exists(dump):
            try:
                content = open(dump, encoding="utf-8", errors="replace").read().strip()
            finally:
                try:
                    os.remove(dump)
                except OSError:
                    pass
            if content.startswith("OK"):
                result = content[len("OK"):].strip()
                return {"ok": True, "result": result or None}
            if content.startswith("ERR|"):
                parts = content.split("|", 2)
                return {
                    "ok": False,
                    "vba_err": {
                        "number": parts[1] if len(parts) > 1 else "",
                        "description": parts[2] if len(parts) > 2 else "",
                    },
                }
            return {"ok": False, "error": f"unexpected capture output: {content}"}
        return {"ok": False, "error": "no capture output file"}

    def load_addin(self, file_name: str) -> dict:
        """Load an add-in DLL or VBA project file."""
        try:
            self._app.LoadAddIn(file_name)
            return {"loaded": file_name}
        except Exception as exc:
            raise AlphaCAMError(f"Add-in load failed: {exc}") from exc

    def enable_addin(self, name: str, enable: bool = True) -> dict:
        """Enable or disable an add-in."""
        try:
            self._app.EnableAddin(name, enable)
            return {"addin": name, "enabled": enable}
        except Exception as exc:
            raise AlphaCAMError(f"EnableAddin failed: {exc}") from exc

    # ---- utilities -------------------------------------------------------

    def shell_and_wait(self, command: str) -> dict:
        """Run an external command and wait for it to finish."""
        self._app.ShellAndWait(command, True)
        return {"command": command}

    def set_undo_point(self, text: str = "AI Operation"):
        """Set an undo point with the given name."""
        # Note: SetUndoPoint COM method has a known parameter binding issue
        # in win32com. We use SetUndoCommandName + SetUndoPoint() instead.
        try:
            self._app.SetUndoCommandName(text)
            self._app.SetUndoPoint()
        except Exception:
            # Fallback: try direct call
            try:
                self._app.SetUndoPoint()
            except Exception:
                pass
        return {"undo_point": text}

    def zoom_all(self):
        """Zoom extents."""
        drw = self.active_drawing
        if drw:
            drw.ZoomAll()

    def select_post(self, post_name: str) -> dict:
        """Select a post-processor by name."""
        try:
            self._app.SelectPost(post_name)
            return {"post": post_name}
        except Exception as exc:
            raise AlphaCAMError(f"SelectPost failed: {exc}") from exc



    # ---- RevNest operations (screen locking, nesting, path ops) -------

    def list_addins(self) -> list:
        """List all loaded add-ins."""
        result = []
        try:
            for ai in self._app.AddIns:
                result.append({
                    "name": ai.Name,
                    "connected": bool(ai.Connect),
                    "description": ai.Description if hasattr(ai, 'Description') else "",
                })
        except Exception:
            pass
        return result

    def lock_acam(self) -> dict:
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        try:
            self._app.Frame.ProjectBarUpdating = False
            drw.ScreenUpdating = False
            return {"status": "locked"}
        except Exception as exc:
            raise AlphaCAMError(f"Lock failed: {exc}") from exc

    def unlock_acam(self, zoom_all: bool = False) -> dict:
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        try:
            self._app.Frame.ProjectBarUpdating = True
            if zoom_all:
                drw.ZoomAll()
            drw.ScreenUpdating = True
            return {"status": "unlocked", "zoom_all": zoom_all}
        except Exception as exc:
            raise AlphaCAMError(f"Unlock failed: {exc}") from exc

    def has_nesting(self) -> dict:
        drw = self.active_drawing
        if drw is None:
            return {"has_nesting": False, "error": "No active drawing"}
        try:
            ni = drw.GetNestInformation()
            if ni is None:
                return {"has_nesting": False}
            sheet_count = ni.Sheets.Count
            return {"has_nesting": sheet_count > 0, "sheet_count": sheet_count}
        except Exception:
            return {"has_nesting": False}

    def get_nesting_info(self) -> dict:
        drw = self.active_drawing
        if drw is None:
            return {"error": "No active drawing"}
        try:
            ni = drw.GetNestInformation()
            if ni is None:
                return {"has_nesting": False}
            sheets_info = []
            for sh in ni.Sheets:
                geo = sh.Geometry
                sheet_data = {
                    "name": self._safe_get(geo, "Name", ""),
                    "min_x": self._safe_get(geo, "MinXL", 0.0),
                    "min_y": self._safe_get(geo, "MinYL", 0.0),
                    "max_x": self._safe_get(geo, "MaxXL", 0.0),
                    "max_y": self._safe_get(geo, "MaxYL", 0.0),
                }
                parts_list = []
                for inst in sh.Parts:
                    pgeo = inst.Geometry
                    parts_list.append({
                        "name": self._safe_get(inst, "Name", ""),
                        "pos_x": self._safe_get(pgeo, "MinXL", 0.0),
                        "pos_y": self._safe_get(pgeo, "MinYL", 0.0),
                        "width": self._safe_get(pgeo, "MaxXL", 0.0) - self._safe_get(pgeo, "MinXL", 0.0),
                        "height": self._safe_get(pgeo, "MaxYL", 0.0) - self._safe_get(pgeo, "MinYL", 0.0),
                    })
                sheet_data["parts"] = parts_list
                sheet_data["part_count"] = len(parts_list)
                sheets_info.append(sheet_data)
            return {
                "has_nesting": True,
                "sheet_count": ni.Sheets.Count,
                "sheets": sheets_info,
            }
        except Exception as exc:
            return {"error": str(exc)}

    def get_sheet_extents(self) -> dict:
        drw = self.active_drawing
        if drw is None:
            return {"error": "No active drawing"}
        try:
            ni = drw.GetNestInformation()
            if ni is None or ni.Sheets.Count == 0:
                return {"has_sheets": False}
            min_x = min_y = 1e20
            max_x = max_y = -1e20
            for sh in ni.Sheets:
                geo = sh.Geometry
                mx1 = self._safe_get(geo, "MinXL", 1e20)
                my1 = self._safe_get(geo, "MinYL", 1e20)
                mx2 = self._safe_get(geo, "MaxXL", -1e20)
                my2 = self._safe_get(geo, "MaxYL", -1e20)
                if mx1 < min_x:
                    min_x = mx1
                if my1 < min_y:
                    min_y = my1
                if mx2 > max_x:
                    max_x = mx2
                if my2 > max_y:
                    max_y = my2
            return {
                "has_sheets": True,
                "sheet_count": ni.Sheets.Count,
                "min_x": min_x, "min_y": min_y,
                "max_x": max_x, "max_y": max_y,
                "width": max_x - min_x,
                "height": max_y - min_y,
            }
        except Exception as exc:
            return {"error": str(exc)}

    def order_operations_all(self) -> dict:
        """Order all tool paths to match nested sheet order (Order Toolpaths in Nested Sheets).

        Uses NestInformation to collect paths sheet-by-sheet, then calls
        Drawing.OrderManual to reorder them. This is the exact equivalent
        of the 'Order Toolpaths in Nested Sheets' button in the Operations panel.
        """
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        try:
            ni = drw.GetNestInformation()
            if ni is None or ni.Sheets.Count == 0:
                # No nesting — fallback to simple OrderAll
                drw.Operations.OrderAll
                return {"status": "ok", "method": "OrderAll", "message": "No nesting info, used OrderAll"}
            
            ordered = drw.CreatePathCollection()
            for s in range(1, ni.Sheets.Count + 1):
                sheet = ni.Sheets(s)
                sp = sheet.Paths
                for pi in range(1, sp.Count + 1):
                    ordered.Add(sp(pi))
            
            if ordered.Count > 0:
                drw.OrderManual(ordered)
                return {
                    "status": "ok",
                    "method": "OrderManual via NestInformation",
                    "sheets": ni.Sheets.Count,
                    "paths_ordered": ordered.Count,
                }
            return {"status": "ok", "method": "none", "message": "No paths found in nesting sheets"}
        except Exception as exc:
            raise AlphaCAMError(f"OrderAll failed: {exc}") from exc

    def order_manual(self, path_indices: list[int]) -> dict:
        """Reorder geometries or tool paths in a specified order.

        Calls Drawing.OrderManual with a Paths collection built from the
        given 1-based path indices.

        Args:
            path_indices: 1-based indices of paths in the desired order.
        """
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        try:
            paths_col = drw.CreatePathCollection()
            for idx in path_indices:
                p = drw.Path(idx)
                if p is None:
                    raise AlphaCAMError(f"Path at index {idx} not found")
                paths_col.Add(p)
            drw.OrderManual(paths_col)
            return {
                "status": "ok",
                "message": f"Paths reordered ({len(path_indices)} paths)",
            }
        except AlphaCAMError:
            raise
        except Exception as exc:
            raise AlphaCAMError(f"OrderManual failed: {exc}") from exc

    # ---- Path info / transform ------------------------------------------

    def _find_path_or_raise(self, path_index: int = 0) -> Any:
        """Find a path by index or selected. Returns the Path COM object."""
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = self._find_geo_by_index_or_selected(path_index)
        if p is None:
            raise AlphaCAMError("No path found")
        return p

    def get_path_info(self, path_index: int = 0) -> dict:
        """Get detailed info about a path (geometry or toolpath)."""
        p = self._find_path_or_raise(path_index)
        try:
            elems_info = []
            try:
                elems = p.Elements
                if elems is not None:
                    for i in range(1, min(elems.Count + 1, 10)):  # first 10
                        e = elems(i)
                        info = {
                            "index": i,
                            "start_x": round(e.StartXG, 4),
                            "start_y": round(e.StartYG, 4),
                            "end_x": round(e.EndXG, 4),
                            "end_y": round(e.EndYG, 4),
                        }
                        try:
                            info["is_line"] = bool(e.IsLine)
                            info["is_arc"] = bool(e.IsArc)
                            info["is_rapid"] = bool(e.IsRapid)
                        except Exception:
                            pass
                        elems_info.append(info)
                total_elems = elems.Count if elems else 0
            except Exception:
                elems_info = []
                total_elems = 0
            return {
                "name": str(p.Name) if hasattr(p, 'Name') else "",
                "min_x": round(p.MinXL, 4) if hasattr(p, 'MinXL') else 0,
                "max_x": round(p.MaxXL, 4) if hasattr(p, 'MaxXL') else 0,
                "min_y": round(p.MinYL, 4) if hasattr(p, 'MinYL') else 0,
                "max_y": round(p.MaxYL, 4) if hasattr(p, 'MaxYL') else 0,
                "length": round(p.Length, 4) if hasattr(p, 'Length') else 0,
                "selected": bool(p.Selected) if hasattr(p, 'Selected') else False,
                "is_toolpath": bool(p.IsToolPath) if hasattr(p, 'IsToolPath') else False,
                "is_sheet": bool(p.Sheet) if hasattr(p, 'Sheet') else False,
                "elements": elems_info,
                "element_count": total_elems,
            }
        except Exception as exc:
            raise AlphaCAMError(f"Failed to get path info: {exc}") from exc

    def move_path(self, dx: float, dy: float, path_index: int = 0, local: bool = True) -> dict:
        """Move a path by (dx, dy). local=True → MoveL, local=False → MoveG."""
        p = self._find_path_or_raise(path_index)
        try:
            if local:
                p.MoveL(dx, dy)
            else:
                p.MoveG(dx, dy, 0)
            return {"status": "moved", "dx": dx, "dy": dy, "mode": "local" if local else "global"}
        except Exception as exc:
            raise AlphaCAMError(f"Move failed: {exc}") from exc

    def rotate_path(self, angle: float, cx: float, cy: float, path_index: int = 0) -> dict:
        """Rotate a path by angle (degrees) around center (cx, cy)."""
        p = self._find_path_or_raise(path_index)
        try:
            p.RotateL(angle, cx, cy)
            return {"status": "rotated", "angle": angle, "center_x": cx, "center_y": cy}
        except Exception as exc:
            raise AlphaCAMError(f"Rotate failed: {exc}") from exc

    def mirror_path(self, x1: float, y1: float, x2: float, y2: float, path_index: int = 0) -> dict:
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = self._find_geo_by_index_or_selected(path_index)
        if p is None:
            raise AlphaCAMError("No path found")
        try:
            p.MirrorL(x1, y1, x2, y2)
            return {"status": "mirrored", "mirror_line": {"x1": x1, "y1": y1, "x2": x2, "y2": y2}}
        except Exception as exc:
            raise AlphaCAMError(f"MirrorL failed: {exc}") from exc

    def copy_temporary_store(self, path_index: int = 0, mirror: dict = None) -> dict:
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = self._find_geo_by_index_or_selected(path_index)
        if p is None:
            raise AlphaCAMError("No path found")
        try:
            pcopy = p.CopyTemporary()
            if mirror:
                pcopy.MirrorL(mirror.get("x1",0), mirror.get("y1",0), mirror.get("x2",0), mirror.get("y2",0))
            pcopy.StoreTemporary()
            return {
                "status": "stored",
                "original_length": round(self._safe_get(p, "Length", 0.0), 3),
                "copy_length": round(self._safe_get(pcopy, "Length", 0.0), 3),
                "applied_mirror": mirror is not None,
            }
        except Exception as exc:
            raise AlphaCAMError(f"CopyTemporary/StoreTemporary failed: {exc}") from exc

    def get_path_attributes(self, path_index: int = 0, name_filter: str = None) -> dict:
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = self._find_geo_by_index_or_selected(path_index)
        if p is None:
            raise AlphaCAMError("No path found")
        try:
            count = p.GetAttributeCount()
            attrs = {}
            for i in range(1, count + 1):
                aname = p.GetAttributeName(i)
                if name_filter and name_filter not in aname:
                    continue
                try:
                    attrs[aname] = str(p.Attribute(aname))
                except Exception:
                    attrs[aname] = "<error reading>"
            return {"path_index": path_index if path_index else "selected", "attribute_count": count, "returned_count": len(attrs), "attributes": attrs}
        except Exception as exc:
            raise AlphaCAMError(f"Get attributes failed: {exc}") from exc

    def set_path_attribute(self, attribute_name: str, attribute_value, path_index: int = 0) -> dict:
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = self._find_geo_by_index_or_selected(path_index)
        if p is None:
            raise AlphaCAMError("No path found")
        try:
            # COM property put with parameter - use Invoke with DISPATCH_PROPERTYPUT
            import pythoncom
            dispid = p._disp_.GetIDsOfNames("Attribute")[0]
            p._oleobj_.Invoke(dispid, pythoncom.IID_NULL, 0, pythoncom.DISPATCH_PROPERTYPUT, attribute_name, attribute_value)
            return {"status": "set", "attribute_name": attribute_name, "attribute_value": str(attribute_value)}
        except Exception as exc:
            raise AlphaCAMError(f"Set attribute failed: {exc}") from exc

    def offset_path(self, distance: float, side: int = 1, path_index: int = 0, delete_original: bool = False) -> dict:
        drw = self.active_drawing
        if drw is None:
            raise AlphaCAMError("No active drawing")
        p = self._find_geo_by_index_or_selected(path_index)
        if p is None:
            raise AlphaCAMError("No path found")
        try:
            pths_ret = p.Offset(distance, side)
            if pths_ret is None or pths_ret.Count == 0:
                raise AlphaCAMError("Offset returned no paths")
            first = pths_ret.Item(1)
            result = {"status": "offset", "original_length": round(self._safe_get(p, "Length", 0.0), 3), "offset_length": round(self._safe_get(first, "Length", 0.0), 3), "offset_count": pths_ret.Count}
            if delete_original:
                p.Delete()
                result["original_deleted"] = True
            return result
        except Exception as exc:
            raise AlphaCAMError(f"Offset failed: {exc}") from exc

    def get_all_geometries(self, include_attributes: bool = False) -> list:
        drw = self.active_drawing
        if drw is None:
            return []
        result = []
        try:
            idx = 1
            p = drw.GetFirstGeo()
            while p is not None:
                entry = {
                    "index": idx,
                    "type": "Closed" if self._safe_get(p, "Closed", False) else "Open",
                    "length": round(self._safe_get(p, "Length", 0.0), 3),
                    "min_x": self._safe_get(p, "MinXL", 0.0),
                    "min_y": self._safe_get(p, "MinYL", 0.0),
                    "max_x": self._safe_get(p, "MaxXL", 0.0),
                    "max_y": self._safe_get(p, "MaxYL", 0.0),
                    "selected": bool(self._safe_get(p, "Selected", False)),
                    "sheet": bool(self._safe_get(p, "Sheet", False)),
                    "dimension": bool(self._safe_get(p, "Dimension", False)),
                    "disabled": bool(self._safe_get(p, "Disabled", False)),
                    "visible": bool(self._safe_get(p, "Visible", True)),
                    "name": self._safe_get(p, "Name", ""),
                    "group": self._safe_get(p, "Group", 0),
                }
                if include_attributes:
                    try:
                        acount = p.GetAttributeCount()
                        attrs = {}
                        for ai in range(1, acount + 1):
                            aname = p.GetAttributeName(ai)
                            try:
                                attrs[aname] = str(p.Attribute(aname))
                            except Exception:
                                attrs[aname] = "<error>"
                        entry["attributes"] = attrs
                        entry["attribute_count"] = acount
                    except Exception:
                        entry["attributes"] = {}
                        entry["attribute_count"] = 0
                result.append(entry)
                idx += 1
                try:
                    p = p.GetNext()
                except Exception:
                    break
            result.append({"total_count": len(result)})
        except Exception as exc:
            result.append({"error": str(exc)})
        return result

    # ---- helpers ---------------------------------------------------------

    @staticmethod
    def _safe_get(obj: Any, attr: str, default: Any = None) -> Any:
        """Safely get an attribute/method from a COM object."""
        if obj is None:
            return default
        try:
            val = getattr(obj, attr)
            if callable(val):
                # COM dispatch objects (CDispatch) are callable but are
                # properties, not methods — calling them would fail.
                # Only call actual methods (functions/builtins).
                type_name = type(val).__name__
                if type_name not in ('CDispatch', 'Dispatch'):
                    return val()
            return val
        except Exception:
            return default

    @staticmethod
    def _path_type_name(p: Any) -> str:
        """Return a human-readable path type name."""
        try:
            if p.Closed:
                return "Closed"
            return "Open"
        except Exception:
            return "Unknown"

    def _find_geo_by_index_or_selected(self, index: int = 0):
        """Find a geometry by 1-based index (0 = use selected)."""
        drw = self.active_drawing
        if drw is None:
            return None
        if index == 0:
            p = drw.GetFirstGeo()
            while p is not None:
                try:
                    if p.Selected:
                        return p
                    p = p.GetNext()
                except Exception:
                    break
            return None
        idx = 1
        p = drw.GetFirstGeo()
        while p is not None:
            if idx == index:
                return p
            idx += 1
            try:
                p = p.GetNext()
            except Exception:
                break
        return None

    def _collect_lines_to_trim(self, boundary, line_indices=None):
        """Collect lines to trim. line_indices=None = all intersecting."""
        drw = self.active_drawing
        if drw is None:
            return []
        result = []
        # Get boundary identity marker
        boundary_len = boundary.Length
        boundary_closed = boundary.Closed
        self._safe_get(boundary, "Name", "")

        if line_indices:
            idx = 1
            p = drw.GetFirstGeo()
            while p is not None:
                if idx in line_indices:
                    # Check it's not the boundary
                    p_len = self._safe_get(p, "Length", -1)
                    if abs(p_len - boundary_len) > 0.001 or not p.Closed:
                        result.append(p)
                idx += 1
                try:
                    p = p.GetNext()
                except Exception:
                    break
        else:
            p = drw.GetFirstGeo()
            while p is not None:
                # Skip boundary by comparing Length + Closed status
                p_len = self._safe_get(p, "Length", -1)
                is_boundary = (abs(p_len - boundary_len) < 0.001
                               and p.Closed == boundary_closed)
                if not is_boundary:
                    try:
                        if p.TestIntersectPath(boundary, 0, 0):
                            result.append(p)
                    except Exception:
                        pass
                try:
                    p = p.GetNext()
                except Exception:
                    break
        return result

    # ---- View control ----------------------------------------------------

    #: View directions as (label, view vector). ``ViewWindow.SetViewDirection``
    #: takes an (X, Y, Z) *view vector*, not an index -- passing an int raises
    #: "无效的参数数目" (DISP_E_BADPARAMCOUNT).
    _VIEW_VECTORS = {
        0: ("Top", (0.0, 0.0, 1.0)),
        1: ("Front", (0.0, -1.0, 0.0)),
        2: ("Right", (1.0, 0.0, 0.0)),
        3: ("Back", (0.0, 1.0, 0.0)),
        4: ("Left", (-1.0, 0.0, 0.0)),
        5: ("Bottom", (0.0, 0.0, -1.0)),
        6: ("SW Isometric", (-1.0, -1.0, 1.0)),
        7: ("SE Isometric", (1.0, -1.0, 1.0)),
    }

    def view_zoom_extents(self) -> dict:
        """Zoom to extents (fit all geometry on screen).

        API note: the view property on Drawing is ``CurrentViewWindow`` (there
        is no ``Drawing.ViewWindow``), and ``ViewWindow`` has no ``ZoomExtents``
        method at all. The working call is ``Drawing.ZoomAll()``.
        """
        drw = self.active_drawing
        if drw is None:
            return {"status": "error", "message": "No active drawing"}
        try:
            drw.ZoomAll()
            return {"status": "ok", "action": "zoom_extents"}
        except Exception as e:
            return {"status": "error", "message": str(e)}

    def view_zoom_window(self, x1: float, y1: float,
                         x2: float, y2: float,
                         margin_percent: float = 5) -> dict:
        """Zoom to a rectangular window.

        API note: ``ViewWindow`` has no ``ZoomWindow``; the supported call is
        ``Drawing.ZoomToBox(X1, Y1, X2, Y2, MarginPerCent)``.
        """
        drw = self.active_drawing
        if drw is None:
            return {"status": "error", "message": "No active drawing"}
        try:
            drw.ZoomToBox(float(x1), float(y1), float(x2), float(y2),
                          float(margin_percent))
            return {"status": "ok", "action": "zoom_window"}
        except Exception as e:
            return {"status": "error", "message": str(e)}

    def view_set_direction(self, direction: int) -> dict:
        """Set view direction: 0=Top, 1=Front, 2=Right, 3=Back,
        4=Left, 5=Bottom, 6=SW Isometric, 7=SE Isometric."""
        entry = self._VIEW_VECTORS.get(int(direction))
        if entry is None:
            return {"status": "error",
                    "message": f"Unknown view direction: {direction}"}
        label, vector = entry
        drw = self.active_drawing
        if drw is None:
            return {"status": "error", "message": "No active drawing"}
        try:
            vw = self._safe_get(drw, "CurrentViewWindow", None)
            if vw is None:
                return {"status": "error",
                        "message": "CurrentViewWindow unavailable"}
            vw.SetViewDirection(*vector)
            return {"status": "ok", "action": "set_view_direction",
                    "direction": label}
        except Exception as e:
            return {"status": "error", "message": str(e)}

    # ---- Material --------------------------------------------------------

    def get_material(self) -> dict:
        """Get the current material info from the active drawing."""
        try:
            drawing = self._app.ActiveDrawing
            mat = self._safe_get(drawing, "Material")
            if mat is None:
                return {"status": "ok", "material": None,
                        "message": "No material set"}
            return {
                "status": "ok",
                "material": {
                    "name": self._safe_get(mat, "Name", ""),
                    "description": self._safe_get(mat, "Description", ""),
                    "density": self._safe_get(mat, "Density", 0.0),
                    "feed_rate": self._safe_get(mat, "FeedRate", 0),
                    "plunge_rate": self._safe_get(mat, "PlungeRate", 0),
                    "spindle_speed": self._safe_get(mat, "SpindleSpeed", 0),
                    "step_over": self._safe_get(mat, "StepOver", 0.0),
                    "depth_of_cut": self._safe_get(mat, "DepthOfCut", 0.0),
                },
            }
        except Exception as e:
            return {"status": "error", "message": str(e)}

    # ---- batch / convenience ---------------------------------------------

    def run_workflow(self, steps: list[dict]) -> list[dict]:
        """
        Run a batch of steps sequentially.
        Each step: {"action": "...", "params": {...}}
        """
        results = []
        for step in steps:
            action = step.get("action", "")
            params = step.get("params", {})
            try:
                handler = getattr(self, action, None)
                if handler is None:
                    results.append({"action": action,
                                    "error": f"Unknown action: {action}"})
                    continue
                self.set_undo_point(f"AI: {action}")
                result = handler(**params)
                results.append({"action": action, "result": result})
            except Exception as exc:
                results.append({"action": action, "error": str(exc)})
                break
        return results
