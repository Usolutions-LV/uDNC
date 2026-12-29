"""What sending and receiving share: the port, the job status and the job thread."""
import collections
import contextlib
import ctypes
import errno
import logging
import shutil
import subprocess
import sys
import threading
import time

import serial

log = logging.getLogger("udnc")


class Stopped(Exception):
    pass


class LinkError(Exception):
    pass


def adapter_flow(p):
    """True when XON/XOFF is left to the driver and the adapter chip."""
    return p.flow in ("SOFTWARE", "BOTH") and p.adapter_xonxoff and (p.xon, p.xoff) == (17, 19)


def open_port(p):
    """Open the port of a profile. The sender turns adapter XON/XOFF on after the start XON."""
    port = serial.Serial()
    port.port = p.port
    port.baudrate = p.baudrate
    port.bytesize = p.databits
    port.parity = p.parity[0]
    port.stopbits = p.stopbits
    port.rtscts = p.flow in ("HARDWARE", "BOTH")
    port.xonxoff = False
    port.timeout = 0.05
    port.write_timeout = None
    port.dtr = p.dtr
    if sys.platform != "win32":
        port.exclusive = True        # Windows ports are exclusive anyway
    if not port.rtscts:
        port.rts = p.rts
    port.open()
    return port


@contextlib.contextmanager
def keep_awake():
    """Stop the computer from sleeping while a job runs."""
    helper = None
    if sys.platform == "win32":
        ES_CONTINUOUS, ES_SYSTEM_REQUIRED = 0x80000000, 0x00000001
        ctypes.windll.kernel32.SetThreadExecutionState(ES_CONTINUOUS | ES_SYSTEM_REQUIRED)
    elif shutil.which("systemd-inhibit"):
        # held as long as cat runs: until we close its input, or until we die
        helper = subprocess.Popen(["systemd-inhibit", "--what=sleep:idle", "--who=uDNC",
                                   "--why=transfer to the machine", "cat"],
                                  stdin=subprocess.PIPE, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        yield
    finally:
        if sys.platform == "win32":
            ctypes.windll.kernel32.SetThreadExecutionState(0x80000000)
        elif helper:
            try:
                helper.stdin.close()
                helper.wait(timeout=2)
            except (OSError, subprocess.TimeoutExpired):
                helper.kill()


def port_problem(error):
    text = f"Связь с портом потеряна или порт занят: {error}"
    if sys.platform != "win32" and getattr(error, "errno", None) == errno.EACCES:
        text += ". Нет прав на порт: sudo usermod -aG dialout $USER (или uucp), затем войдите заново."
    return text


class Job:
    """Base of a transfer. The UI only reads the attributes, from its own thread."""

    def __init__(self, profile, port_factory=open_port):
        self.p = profile
        self.port_factory = port_factory
        self.port = None
        self.state = "idle"            # opening, waiting_xon, running, paused, done, stopped, error
        self.message = ""
        self.line_no = 0
        self.bytes_done = 0            # bytes put on the wire or taken from it
        self.tail = collections.deque(maxlen=200)   # last lines, for the screen
        self.cts = None
        self.messages = collections.deque(maxlen=500)   # (time, text) the machine sent on its own
        self.heard = 0                 # messages so far, so the screen knows when to redraw
        self._partial = bytearray()
        self.started = None
        self._stop = threading.Event()
        self.thread = None

    def start(self):
        self.thread = threading.Thread(target=self.run, daemon=True)
        self.thread.start()

    def stop(self):
        self._stop.set()

    @property
    def active(self):
        return self.state not in ("idle", "done", "stopped", "error")

    def check_stop(self):
        if self._stop.is_set():
            raise Stopped()

    def run(self):
        self.state, self.started = "opening", time.monotonic()
        try:
            self.port = self.port_factory(self.p)
            log.info("%s opened: %s %s%s%g %s", self.p.port, self.p.baudrate, self.p.databits,
                     self.p.parity[0], self.p.stopbits, self.p.flow)
            with keep_awake():
                self.transfer()
            self.state = "done"
        except Stopped:
            self.state, self.message = "stopped", f"Остановлено на строке {self.line_no}"
            self.abort_output()
        except (serial.SerialException, OSError) as error:
            self.state, self.message = "error", port_problem(error)
        except Exception as error:      # anything else must still be shown, never swallowed
            self.state, self.message = "error", str(error)
            self.abort_output()
            log.exception("job failed")
        finally:
            self.end_message()
            if self.port is not None:
                try:
                    self.port.close()
                except Exception:
                    log.exception("close failed")
            log.info("%s: %s, line %s, %s bytes. %s", type(self).__name__, self.state,
                     self.line_no, self.bytes_done, self.message)

    def hear(self, data):
        """Collect text from the machine, such as DPRNT output of the program."""
        for byte in data:
            byte &= 0x7F
            if byte in (10, 13, 20):        # end of line, or DC4 closing the output
                self.end_message()
            elif 32 <= byte < 127:
                self._partial.append(byte)
                if len(self._partial) >= 200:
                    self.end_message()

    def end_message(self):
        text = self._partial.decode("ascii").strip()
        self._partial.clear()
        if text:
            self.messages.append((time.strftime("%H:%M:%S"), text))
            self.heard += 1
            log.info("machine: %s", text)

    def abort_output(self):
        try:
            if self.port is not None:
                self.port.reset_output_buffer()
        except Exception:
            log.exception("reset_output_buffer failed")

    def transfer(self):
        raise NotImplementedError
