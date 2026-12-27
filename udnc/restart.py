"""Restart from the middle of a program: find the block and report the modal state before it."""
import re
from dataclasses import dataclass

COMMENT = re.compile(rb"\([^)]*\)|;.*")
WORD = re.compile(rb"([A-Z])\s*([-+]?(?:\d+\.?\d*|\.\d+))")

GROUPS = {
    "motion": (0, 1, 2, 3, 73, 81, 82, 83, 84, 85, 86, 89, 80),
    "plane": (17, 18, 19), "distance": (90, 91), "units": (20, 21),
    "feed_mode": (93, 94, 95), "offset": (54, 55, 56, 57, 58, 59, 54.1),
    "length": (43, 44, 49),
}
SPINDLE, COOLANT = (3, 4, 5), (7, 8, 9)


@dataclass
class Restart:
    line_no: int
    line: str
    header: list      # % and O-number lines of the file
    modal: dict       # group or letter -> word, e.g. {"offset": "G54", "S": "S7639"}


def find(path, line_no=None, block=None):
    """Locate by file line or by exact N number. Raises ValueError if it is not in the program."""
    wanted_n = None if block is None else int(block)
    n_word = re.compile(rb"^\s*/?\s*N\s*0*(\d+)")
    header, modal, percents = [], {}, 0
    with open(path, "rb") as file:
        for number, raw in enumerate(file, 1):
            line = raw.rstrip(b"\r\n")
            code = COMMENT.sub(b"", line.upper())
            if number <= 10 and (code.strip() == b"%" or re.match(rb"^\s*[O:]\d+", code)):
                header.append(line.decode("latin-1"))
            if code.strip() == b"%":
                percents += 1
                if percents == 2:
                    break
            match = n_word.match(code)
            if (line_no and number == line_no) or (wanted_n is not None and match and int(match.group(1)) == wanted_n):
                return Restart(number, line.decode("latin-1"), header, modal)
            _update(modal, code)
    what = f"N{block}" if block is not None else f"строка {line_no}"
    raise ValueError(f"В программе не найдено: {what}")


def _update(modal, code):
    words = WORD.findall(code)
    machine_coords = any(letter == b"G" and float(v) in (28, 53) for letter, v in words)
    for letter, value in words:
        letter, value = letter.decode(), value.decode()
        number = float(value)
        if letter == "G":
            for group, codes in GROUPS.items():
                if number in codes:
                    modal[group] = "G" + value.rstrip(".")
        elif letter == "M":
            if number == 6:
                modal.pop("Zsafe", None)     # another tool, other heights
                if "T" in modal:
                    modal["tool"] = modal["T"]
            elif number in SPINDLE:
                modal["spindle"] = f"M{int(number):02d}"
            elif number in COOLANT:
                modal["coolant"] = f"M{int(number):02d}"
        elif letter in "XYZAB" and not machine_coords:
            modal[letter] = letter + value
            if letter == "Z" and ("Zsafe" not in modal or number > float(modal["Zsafe"][1:])):
                modal["Zsafe"] = letter + value
        elif letter in "SFHTP":
            modal[letter] = letter + value


def suggested_blocks(modal):
    """A starting point for the operator to edit. Nothing is sent unless confirmed."""
    def join(*keys):
        return " ".join(modal[k] for k in keys if k in modal)

    offset = join("offset") + (" " + modal["P"] if modal.get("offset") == "G54.1" and "P" in modal else "")
    lines = [" ".join(x for x in ("G90", join("units", "plane"), offset) if x)]
    if "S" in modal:
        lines.append(f"{modal['S']} {modal.get('spindle', 'M03')}")
    if modal.get("coolant") in ("M07", "M08"):
        lines.append(modal["coolant"])
    if modal.get("distance") == "G91" or in_cycle(modal):
        return lines        # positions cannot be restored safely from here
    position = join("X", "Y", "A", "B")
    if position:
        lines.append("G00 " + position)
    if "Z" in modal and "H" in modal and modal.get("length") in ("G43", "G44"):
        # rapid only to the highest Z this tool has used, then go down at feed
        lines.append(f"G00 {modal['length']} {modal['Zsafe']} {modal['H']}")
        if modal["Z"] != modal["Zsafe"] and "F" in modal:
            lines.append(f"G01 {modal['Z']} {modal['F']}")
    motion = modal.get("motion")
    if motion in ("G1", "G01", "G2", "G02", "G3", "G03"):
        lines.append(" ".join(x for x in (motion, join("F")) if x))
    return lines


def in_cycle(modal):
    return modal.get("motion") in ("G73", "G81", "G82", "G83", "G84", "G85", "G86", "G89")
