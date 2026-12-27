"""Receiving a program punched out by the machine."""
import os
import re
import time
from pathlib import Path

from .link import Job, LinkError
from .profiles import unescape


def split_lines(data):
    """Machines end blocks with CR LF, LF CR CR, LF or CR. LF wins when present."""
    if b"\n" in data:
        lines = data.replace(b"\r", b"").split(b"\n")
    else:
        lines = data.split(b"\r")
    if lines and not lines[-1]:
        lines.pop()
    return lines


def clean(data, p):
    start, end = unescape(p.recv_start_trigger), unescape(p.recv_end_trigger)
    if start and start in data:
        data = data[data.index(start):]
    if end and end in data:
        data = data[:data.rindex(end) + len(end)]
    drop = bytearray([0, p.xon, p.xoff, 0x12, 0x14])     # leader and punch on/off codes
    if p.recv_remove == "ASCII0TO31":
        drop += bytes(c for c in range(32) if c not in (9, 10, 13))
    data = data.translate(None, bytes(drop))
    omit = [unescape(x) for x in p.recv_omit_lines.split("|") if x]
    lines = [x for x in split_lines(data) if not any(o in x for o in omit)]
    if p.recv_omit_empty:
        lines = [x for x in lines if x.strip()]
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()
    return b"".join(x + b"\r\n" for x in lines)


def free_name(folder, program, extension):
    """O-number as the name; an existing file is never overwritten."""
    match = re.search(rb"(?:^|\n)\s*[O:](\d{1,8})", program)
    stem = f"O{int(match.group(1)):04d}" if match else time.strftime("received-%Y%m%d-%H%M%S")
    path, n = Path(folder) / (stem + extension), 1
    while path.exists():
        n += 1
        path = Path(folder) / f"{stem}_{n}{extension}"
    return path


class Receiver(Job):
    def __init__(self, profile, folder, target=None, **kwargs):
        super().__init__(profile, **kwargs)
        self.folder = folder
        self.target = target
        self.path = None

    def transfer(self):
        p = self.p
        Path(self.folder).mkdir(parents=True, exist_ok=True)
        partial = Path(self.folder) / "receiving.part"
        buffer = bytearray()
        self.port.reset_input_buffer()
        if p.recv_send_xon:
            self.port.write(bytes([p.xon]))
        if p.recv_send_at_start:
            self.port.write(unescape(p.recv_send_at_start))
        self.state, self.message = "running", "Жду данные: запустите вывод на стойке"
        percent, scanned, last = 0, 0, None
        complete = False
        with open(partial, "wb") as raw:
            try:
                while not complete:
                    self.check_stop()
                    if p.flow in ("HARDWARE", "BOTH"):
                        self.cts = self.port.cts
                    waiting = self.port.in_waiting
                    if waiting:
                        data = self.port.read(waiting)
                        if p.databits == 7:
                            data = bytes(b & 0x7F for b in data)
                        raw.write(data)
                        raw.flush()
                        buffer += data
                        self.bytes_done += len(data)
                        last, self.message = time.monotonic(), ""
                        # look at complete lines only, a % may arrive split from its end of block
                        cut = max(buffer.rfind(b"\n"), buffer.rfind(b"\r"))
                        if cut >= scanned:
                            for line in re.split(rb"[\r\n]+", bytes(buffer[scanned:cut])):
                                text = line.translate(None, b"\0\x11\x12\x13\x14").strip()
                                if not text:
                                    continue
                                self.line_no += 1
                                self.tail.append((self.line_no, text.decode("latin-1")))
                                percent += text == b"%"
                            scanned = cut + 1
                        rest = bytes(buffer[scanned:]).translate(None, b"\0\x11\x12\x13\x14").strip()
                        complete = p.recv_end_percent and (percent >= 2 or (percent == 1 and rest == b"%"))
                        continue
                    if last and p.recv_timeout_s and time.monotonic() - last > p.recv_timeout_s:
                        break
                    time.sleep(0.01)
            except Exception:
                if buffer:
                    self.message = f"Неполные данные оставлены в {partial}"
                raise
        program = clean(bytes(buffer), p)
        if not program:
            raise LinkError("Ничего не принято")
        self.path = Path(self.target) if self.target else free_name(self.folder, program, p.extension)
        self.path.write_bytes(program)
        os.remove(partial)
        tail = "" if complete or not p.recv_end_percent else ". ВНИМАНИЕ: второй % не получен, проверьте конец файла"
        self.message = f"Сохранено: {self.path}{tail}"
