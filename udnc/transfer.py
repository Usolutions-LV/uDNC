"""Sending and drip feed.

The rule of this module: a byte leaves the queue only when it has been handed to the port.
While the machine holds the flow (XOFF or CTS low) nothing is read from the file and nothing
is dropped; sending resumes at the same byte.
"""
import os
import time

from .link import Job, LinkError, adapter_flow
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
        self.stuck_since = None
        self.software = profile.flow in ("SOFTWARE", "BOTH")
        self.hardware = profile.flow in ("HARDWARE", "BOTH")
        self.adapter = adapter_flow(profile)
        bits = 1 + profile.databits + (profile.parity != "NONE") + profile.stopbits
        self.cps = profile.baudrate / bits
        # A sleep lasts about 2 ms, so the window has to cover that much of the line. A Fanuc takes
        # only about 10 characters after XOFF, so with XON/XOFF keep it as small as that allows.
        per_sleep = int(self.cps * 0.0025)
        if not self.software:
            self.chunk, self.window = self.CHUNK, max(self.WINDOW, per_sleep)
        else:
            self.window = max(8 if self.adapter else 2, per_sleep)
            self.chunk = max(1, self.window // 2) if self.window > 2 else 1
        self.credit = float(self.window)
        self.clock = time.perf_counter()

    # ---- flow control -------------------------------------------------
    def read_flow(self):
        waiting = self.port.in_waiting
        if not waiting:
            return
        data = self.port.read(waiting)
        self.hear(data)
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
        since = time.perf_counter()
        self.state = "paused"
        while self.held():
            self.check_stop()
            if self.p.handshake_timeout_s and time.perf_counter() - since > self.p.handshake_timeout_s:
                raise LinkError(f"Станок не разрешает передачу {self.p.handshake_timeout_s} с "
                                f"(строка {self.line_no}). Передача прервана.")
            time.sleep(0.002)
        self.paused_seconds += time.perf_counter() - since
        self.state = "running"
        self.clock = time.perf_counter()

    def allowance(self):
        now = time.perf_counter()
        self.credit = min(self.window, self.credit + (now - self.clock) * self.cps)
        self.clock = now
        return int(self.credit)

    def put(self, data):
        sent = 0
        while sent < len(data):
            self.check_stop()
            self.wait_for_flow()
            size = 1 if self.p.char_delay_ms else min(self.chunk, len(data) - sent)
            queued = self.port.out_waiting
            self.watch_adapter(queued)
            if self.allowance() < size or queued > self.window:
                time.sleep(0.001)
                continue
            written = self.port.write(data[sent:sent + size])
            written = size if written is None else written
            sent += written
            self.credit -= written
            self.bytes_done += written
            if self.p.char_delay_ms:
                time.sleep(self.p.char_delay_ms / 1000)

    def watch_adapter(self, queued):
        """With XON/XOFF in the adapter we never see XOFF, only a queue that stops moving."""
        if not self.adapter:
            return
        now = time.perf_counter()
        if queued <= self.window:
            self.stuck_since = None
            if self.state == "paused":
                self.state = "running"
            return
        self.stuck_since = self.stuck_since or now
        if now - self.stuck_since > 0.5:
            self.state = "paused"
        if self.p.handshake_timeout_s and now - self.stuck_since > self.p.handshake_timeout_s:
            raise LinkError(f"Станок не разрешает передачу {self.p.handshake_timeout_s} с "
                            f"(строка {self.line_no}). Передача прервана.")

    # ---- the job ------------------------------------------------------
    def wait_for_start(self):
        if not (self.software and self.p.wait_xon):
            return
        self.state = "waiting_xon"
        while True:
            self.check_stop()
            waiting = self.port.in_waiting
            if waiting:
                data = self.port.read(waiting)
                self.hear(data)
                if any(b & 0x7F == self.p.xon for b in data):
                    return
            time.sleep(0.01)

    def drain(self):
        """Do not close the port while the last bytes are still waiting for the machine."""
        settle = self.WINDOW / self.cps + 0.05
        quiet_since = time.perf_counter()
        while self.port.out_waiting or time.perf_counter() - quiet_since < settle:
            self.check_stop()
            if self.port.out_waiting or self.held():
                self.wait_for_flow()
                quiet_since = time.perf_counter()
            time.sleep(0.005)
        self.port.flush()

    def transfer(self):
        if self.adapter:
            self.port.xonxoff = False        # we must see the start XON ourselves
        self.wait_for_start()
        if self.adapter:
            self.port.xonxoff = True
        self.state, self.clock = "running", time.perf_counter()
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
        if self.adapter or self.p.listen_after:
            self.hold_open()

    def hold_open(self):
        """The adapter may still hold the end of the program while the machine says XOFF,
        and nobody can ask it. Closing the port would lose it, so the operator closes.
        The same wait serves to hear what the program prints after it has all been sent."""
        self.state = "holding"
        self.message = ("Всё отдано. Порт открыт, сообщения станка принимаются. Когда стойка "
                        "закончит, нажмите СТОП.")
        while not self._stop.wait(0.05):
            self.read_flow()                 # raises if the adapter was pulled out

    @property
    def progress(self):
        return self.consumed / self.size if self.size else 0.0
