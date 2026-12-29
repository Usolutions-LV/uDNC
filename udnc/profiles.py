"""Machine profiles: one dataclass, stored as JSON, importable from CIMCO .mch files."""
import configparser
import json
import os
import re
import sys
from dataclasses import asdict, dataclass, fields
from pathlib import Path

FLOW = ("NONE", "SOFTWARE", "HARDWARE", "BOTH")
DEFAULT_PORT = "COM3" if sys.platform == "win32" else "/dev/ttyUSB0"
PARITY = ("NONE", "EVEN", "ODD", "MARK", "SPACE")
REMOVE = ("NONE", "ASCII0", "ASCII0TO31")


@dataclass
class Profile:
    """Defaults are the working settings of the HW-Matsuura CIMCO profile."""
    name: str = "HW-Matsuura"
    port: str = DEFAULT_PORT
    baudrate: int = 9600
    databits: int = 8
    parity: str = "NONE"
    stopbits: float = 1
    flow: str = "HARDWARE"
    dtr: bool = True
    rts: bool = True
    xon: int = 17
    xoff: int = 19
    adapter_xonxoff: bool = True     # the adapter chip stops on XOFF itself (DC1/DC3 only)
    # transmit
    eol: str = r"\13\10"
    wait_xon: bool = True            # only acts with SOFTWARE or BOTH flow control
    start_trigger: str = ""
    end_trigger: str = ""
    send_at_start: str = ""
    send_at_end: str = ""
    omit_lines: str = ""             # several values separated by |
    remove_chars: str = ""
    remove_whitespace: bool = True
    remove_nul: bool = True
    tabs_to_spaces: bool = False
    omit_empty: bool = False
    line_delay_ms: int = 0
    char_delay_ms: int = 0
    handshake_timeout_s: int = 0     # 0 = wait for the machine as long as it takes
    listen_after: bool = False       # keep the port open after sending, until STOP
    # receive
    recv_remove: str = "NONE"
    recv_omit_lines: str = ""
    recv_omit_empty: bool = False
    recv_start_trigger: str = ""
    recv_end_trigger: str = ""
    recv_end_percent: bool = True    # finish at the second %
    recv_timeout_s: int = 5
    recv_send_xon: bool = False
    recv_send_at_start: str = ""
    # folders
    send_dir: str = ""
    recv_dir: str = ""
    extension: str = ".nc"


def unescape(text):
    r"""CIMCO notation: \13\10 are ASCII codes, everything else is literal."""
    return re.sub(rb"\\(\d{1,3})", lambda m: bytes([int(m.group(1)) & 255]), text.encode("latin-1", "replace"))


def app_dir():
    if sys.platform == "win32":
        base = os.environ.get("APPDATA") or Path.home()
    else:
        base = os.environ.get("XDG_CONFIG_HOME") or Path.home() / ".config"
    path = Path(base) / "uDNC"
    path.mkdir(parents=True, exist_ok=True)
    return path


def store_path():
    return app_dir() / "profiles.json"


def load(path=None):
    path = Path(path or store_path())
    if not path.exists():
        return [Profile()]
    known = {f.name for f in fields(Profile)}
    data = json.loads(path.read_text(encoding="utf-8"))
    return [Profile(**{k: v for k, v in item.items() if k in known}) for item in data] or [Profile()]


def save(profiles, path=None):
    path = Path(path or store_path())
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps([asdict(p) for p in profiles], indent=2, ensure_ascii=False), encoding="utf-8")
    os.replace(temp, path)


def import_mch(path):
    """Read a CIMCO machine file. [STANDARDSERIAL] is the live section, [DEFAULT ...] is ignored."""
    ini = configparser.ConfigParser(interpolation=None, strict=False, default_section="__none__")
    ini.read_string(Path(path).read_text(encoding="latin-1"))
    if "STANDARDSERIAL" not in ini:
        raise ValueError("В файле нет секции [STANDARDSERIAL]")
    s = ini["STANDARDSERIAL"]

    def text(key, default=""):
        return s.get(key, default).strip()

    def flag(key, default=False):
        value = text(key)
        return default if not value else value.lower() in ("1", "yes", "true")

    def number(key, default=0):
        try:
            return int(float(text(key)))
        except ValueError:
            return default

    def codes(key, default):
        parts = [p for p in text(key).split(",") if p.strip()]
        return "".join(f"\\{int(p)}" for p in parts) if parts else default

    p = Profile()
    p.name = ini.get("INFO", "DESCRIPTION", fallback=Path(path).stem).strip()
    port = text("COMPORT", p.port)
    # a Windows port name means nothing elsewhere
    p.port = p.port if sys.platform != "win32" and port.upper().startswith("COM") else port
    p.baudrate = number("BAUDRATE", p.baudrate)
    p.databits = number("DATABITS", p.databits)
    p.stopbits = float(text("STOPBITS", "1") or 1)
    p.parity = text("PARITY", p.parity).upper()
    p.flow = text("FLOWCONTROL", p.flow).upper()
    p.dtr = flag("DTR_ENABLED", True)
    p.rts = flag("RTS_ENABLED", True)
    p.xon = number("XONCHAR", 17)
    p.xoff = number("XOFFCHAR", 19)
    p.eol = codes("TRAN_CRLF", p.eol)
    p.wait_xon = flag("TRAN_WAITFORXON")
    p.start_trigger = text("TRAN_STARTTRIG")
    p.end_trigger = text("TRAN_ENDTRIG")
    p.send_at_start = text("TRAN_FEEDSTART")
    p.send_at_end = text("TRAN_FEEDEND")
    p.omit_lines = text("TRAN_OMMITLINES")
    p.remove_chars = text("TRAN_REMCHAR")
    p.remove_whitespace = flag("TRAN_REMOVEWS")
    p.remove_nul = flag("TRAN_STRIP0")
    p.tabs_to_spaces = flag("TRAN_TABTOSPACE")
    p.omit_empty = flag("TRAN_OMITEMPTY")
    p.line_delay_ms = number("TRAN_DELAYLINES")
    p.handshake_timeout_s = number("TRAN_TIMEOUT")
    remove = text("RECV_REMOVECHAR", "NONE").upper()
    p.recv_remove = remove if remove in REMOVE else "NONE"
    p.recv_omit_lines = text("RECV_OMMITLINES")
    p.recv_omit_empty = flag("RECV_NOSAVEEMPTY")
    p.recv_start_trigger = text("RECV_STARTTRIG")
    p.recv_end_trigger = text("RECV_ENDTRIG")
    p.recv_timeout_s = number("RECV_TIMEOUT", 5)
    p.recv_send_xon = flag("RECV_SENDXON")
    p.recv_send_at_start = text("RECV_FEEDSTART")
    p.send_dir = ini.get("DIRECTORIES", "SENDPATH", fallback="").strip()
    p.recv_dir = ini.get("DIRECTORIES", "RECVPATH", fallback="").strip()
    return p
