"""Sending and drip feed.

The rule of this module: a byte leaves the queue only when it has been handed to the port.
While the machine holds the flow (XOFF or CTS low) nothing is read from the file and nothing
is dropped; sending resumes at the same byte.
"""
import os
import time

from .link import Job, LinkError
from .profiles import unescape


def prepared_lines(path, p, start_line=1):
    """Yield (line number in the file, bytes to send including end of block, file bytes consumed)."""
    eol = unescape(p.eol)
    omit = [unescape(x) for x in p.omit_lines.split("|") if x]
    remove = unescape(p.remove_chars)
    if p.remove_whitespace:
        remove += b" \t"
    if p.remove_nul:
        remove += b"\0"
    start, end = unescape(p.start_trigger), unescape(p.end_trigger)
    waiting_start = bool(start)
    consumed = 0
    with open(path, "rb") as file:
        for number, raw in enumerate(file, 1):
            consumed += len(raw)
            if number == 1:
                if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
                    raise LinkError("Файл в UTF-16. Сохраните программу как обычный текст (ANSI).")
                if raw.startswith(b"\xef\xbb\xbf"):
                    raw = raw[3:]
            if number < start_line:
                continue
            line = raw.rstrip(b"\r\n")
            if waiting_start:
                if start not in line:
                    continue
                waiting_start = False
            if end and end in line:
                break
            if any(x in line for x in omit):
                continue
            if p.tabs_to_spaces:
                line = line.replace(b"\t", b" ")
            if remove:
                line = line.translate(None, remove)
            if p.databits == 7 and not line.isascii():
                line = bytes(c if c < 128 else 63 for c in line)    # '?' instead of a mangled letter
            if not line and p.omit_empty:
                continue
            yield number, line + eol, consumed


class Sender(Job):
    CHUNK = 8          # bytes handed to the port at once
    WINDOW = 32        # how far ahead of the wire we may run

    def __init__(self, profile, path, start_line=1, preamble=b"", on_line=None, **kwargs):
        super().__init__(profile, **kwargs)
        self.path = path
        self.start_line = start_line
        self.preamble = preamble
        self.on_line = on_line
        self.size = os.path.getsize(path)
        self.consumed = 0
        self.paused_by_xoff = False
        self.paused_seconds = 0.0
        self.software = profile.flow in ("SOFTWARE", "BOTH")
        self.hardware = profile.flow in ("HARDWARE", "BOTH")
        # XON/XOFF has to take effect quickly, so keep less data in flight
        self.window = 16 if self.software else self.WINDOW
        bits = 1 + profile.databits + (profile.parity != "NONE") + profile.stopbits
        self.cps = profile.baudrate / bits
        self.credit = float(self.window)
        self.clock = time.monotonic()

    # ---- flow control -------------------------------------------------
    def read_flow(self):
        waiting = self.port.in_waiting
        if not waiting:
            return
        data = self.port.read(waiting)
        if not self.software:
            return
        for byte in data:       # the last of XON/XOFF wins
            if byte & 0x7F == self.p.xoff:
                self.paused_by_xoff = True
            elif byte & 0x7F == self.p.xon:
                self.paused_by_xoff = False

    def held(self):
        self.read_flow()
        if self.hardware:
            self.cts = self.port.cts
            if not self.cts:
                return True
        return self.paused_by_xoff

    def wait_for_flow(self):
        """Block while the machine holds us off."""
        if not self.held():
            return
        since = time.monotonic()
        self.state = "paused"
        while self.held():
            self.check_stop()
            if self.p.handshake_timeout_s and time.monotonic() - since > self.p.handshake_timeout_s:
                raise LinkError(f"Станок не разрешает передачу {self.p.handshake_timeout_s} с "
                                f"(строка {self.line_no}). Передача прервана.")
            time.sleep(0.002)
        self.paused_seconds += time.monotonic() - since
        self.state = "running"
        self.clock = time.monotonic()

    def allowance(self):
        now = time.monotonic()
        self.credit = min(self.window, self.credit + (now - self.clock) * self.cps)
        self.clock = now
        return int(self.credit)

    def put(self, data):
        sent = 0
        while sent < len(data):
            self.check_stop()
            self.wait_for_flow()
            size = 1 if self.p.char_delay_ms else min(self.CHUNK, len(data) - sent)
            if self.allowance() < size or self.port.out_waiting > self.window:
                time.sleep(0.001)
                continue
            written = self.port.write(data[sent:sent + size])
            written = size if written is None else written
            sent += written
            self.credit -= written
            self.bytes_done += written
            if self.p.char_delay_ms:
                time.sleep(self.p.char_delay_ms / 1000)

    # ---- the job ------------------------------------------------------
    def wait_for_start(self):
        if not (self.software and self.p.wait_xon):
            return
        self.state = "waiting_xon"
        while True:
            self.check_stop()
            waiting = self.port.in_waiting
            if waiting and any(b & 0x7F == self.p.xon for b in self.port.read(waiting)):
                return
            time.sleep(0.01)

    def drain(self):
        """Do not close the port while the last bytes are still waiting for the machine."""
        while self.port.out_waiting:
            self.check_stop()
            self.wait_for_flow()
            time.sleep(0.005)
        self.port.flush()
        time.sleep(self.window / self.cps)

    def transfer(self):
        self.wait_for_start()
        self.state, self.clock = "running", time.monotonic()
        if self.p.send_at_start:
            self.put(unescape(self.p.send_at_start))
        if self.preamble:
            self.put(self.preamble)
        for number, data, consumed in prepared_lines(self.path, self.p, self.start_line):
            self.check_stop()
            self.line_no = number
            if self.p.line_delay_ms:
                time.sleep(self.p.line_delay_ms / 1000)
            self.put(data)
            self.consumed = consumed
            text = data.rstrip(b"\r\n").decode("latin-1")
            self.tail.append((number, text))
            if self.on_line:
                self.on_line(number, text)
        if self.p.send_at_end:
            self.put(unescape(self.p.send_at_end))
        self.drain()
        self.consumed = self.size
        self.message = f"Передано строк до {self.line_no}, {self.bytes_done} байт"

    @property
    def progress(self):
        return self.consumed / self.size if self.size else 0.0
