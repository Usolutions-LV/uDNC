"""Run: python -m unittest discover -s tests"""
import os
import random
import select
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path

from udnc import restart
from udnc.profiles import Profile, import_mch, load, save
from udnc.receive import Receiver
from udnc.transfer import Sender

PROGRAM = (b"%\r\nO1001\r\n(TEST PART)\r\nN10 G90 G94 G17 G21\r\nN20 T11 M06\r\nN25 S7639 M03\r\n"
           b"N30 G54\r\nN35 M08\r\nN40 G00 X345. Y-135.549\r\nN45 G43 Z82. H11\r\n\r\n"
           b"N50 G01 Z70. F1000.\r\nN123 X-337.51\r\nN1234 G02 Y-91.827 J21.861\r\nN130 M30\r\n%\r\n")


def stripped(data):
    return b"".join(x.translate(None, b" \t\0") + b"\r\n" for x in data.splitlines())


class Machine:
    """A control that holds the sender off at random moments."""

    def __init__(self, seed=1, hold=0.02, incoming=b"", chunk=7):
        self.random = random.Random(seed)
        self.hold = hold
        self.got = bytearray()
        self.inbox = bytearray()
        self.outbox = incoming
        self.chunk = chunk
        self.cts_until = self.xoff_until = 0.0
        self.holds = 0
        self.violations = 0
        self.software = False
        self.closed = False
        self.cancelled = False

    # pyserial surface
    @property
    def cts(self):
        return time.perf_counter() >= self.cts_until

    @property
    def in_waiting(self):
        if self.software and self.xoff_until and time.perf_counter() >= self.xoff_until:
            self.inbox.append(17)
            self.xoff_until = 0.0
        if self.outbox:
            self.inbox += self.outbox[:self.chunk]
            self.outbox = self.outbox[self.chunk:]
        return len(self.inbox)

    out_waiting = 0

    def read(self, n):
        data, self.inbox = bytes(self.inbox[:n]), self.inbox[n:]
        if 17 in data:
            self.pending_xoff = False
        return data

    def write(self, data):
        if not self.cts:
            self.violations += 1
        self.got += data
        if self.random.random() < self.hold:
            self.holds += 1
            if self.software:
                if not self.xoff_until:
                    self.inbox.append(19)
                    self.xoff_until = time.perf_counter() + 0.004
            else:
                self.cts_until = time.perf_counter() + 0.004
        return len(data)

    def flush(self):
        pass

    def reset_output_buffer(self):
        self.cancelled = True

    def reset_input_buffer(self):
        pass

    def close(self):
        self.closed = True


class Wire(Machine):
    """Bytes leave at line speed, XOFF reaches the program only after the adapter's latency."""

    def __init__(self, cps, latency, every=60):
        super().__init__(hold=0)
        self.software = False
        self.cps, self.latency, self.every = cps, latency, every
        self.free_at = 0.0
        self.times = []            # moment each byte is complete on the wire
        self.events = []           # (arrives at the program, byte, emitted)
        self.overshoot = []
        self.next_hold = every

    @property
    def out_waiting(self):
        return 0                   # a USB adapter swallows everything at once

    def write(self, data):
        now = time.perf_counter()
        for byte in data:
            self.free_at = max(now, self.free_at) + 1 / self.cps
            self.times.append(self.free_at)
            self.got.append(byte)
        if len(self.got) >= self.next_hold:
            emitted = self.times[self.next_hold - 1]
            self.events.append((emitted + self.latency, 19, emitted))
            self.events.append((emitted + 0.05, 17, None))
            self.next_hold = len(self.got) + self.every
        return len(data)

    @property
    def in_waiting(self):
        now = time.perf_counter()
        while self.events and self.events[0][0] <= now:
            _, byte, emitted = self.events.pop(0)
            self.inbox.append(byte)
            if byte == 19:
                self.overshoot.append(sum(t > emitted for t in self.times))
        return len(self.inbox)


def quick(**kwargs):
    kwargs.setdefault("adapter_xonxoff", False)
    kwargs.setdefault("baudrate", 10 ** 8)     # no pacing in tests
    kwargs.setdefault("wait_xon", False)
    return Profile(**kwargs)


class Base(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.dir.cleanup)
        self.file = Path(self.dir.name) / "p.nc"
        self.file.write_bytes(PROGRAM)

    def send(self, profile, machine, **kwargs):
        machine.software = profile.flow in ("SOFTWARE", "BOTH")
        job = Sender(profile, str(self.file), port_factory=lambda p: machine, **kwargs)
        job.run()
        return job


class SendTests(Base):
    def test_nothing_lost_with_rts_cts(self):
        self.file.write_bytes(PROGRAM * 50)
        machine = Machine(hold=0.1)
        job = self.send(quick(flow="HARDWARE"), machine)
        self.assertEqual(job.state, "done", job.message)
        self.assertGreater(machine.holds, 50)
        self.assertEqual(bytes(machine.got), stripped(PROGRAM * 50))
        self.assertEqual(machine.violations, 0)
        self.assertEqual(job.progress, 1.0)

    def test_nothing_lost_with_xon_xoff(self):
        self.file.write_bytes(PROGRAM * 50)
        machine = Machine(hold=0.1)
        job = self.send(quick(flow="SOFTWARE"), machine)
        self.assertEqual(job.state, "done", job.message)
        self.assertGreater(machine.holds, 50)
        self.assertEqual(bytes(machine.got), stripped(PROGRAM * 50))

    def test_small_window_still_fills_the_line(self):
        self.file.write_bytes(b"X1.234\r\n" * 120)
        for baud, seconds in ((9600, 1.0), (38400, 0.25)):
            began = time.perf_counter()
            self.send(quick(baudrate=baud, flow="SOFTWARE"), Machine(hold=0))
            took = time.perf_counter() - began
            self.assertTrue(seconds * 0.85 < took < seconds * 1.35 + 0.1, (baud, took))

    def test_fanuc_xoff_overshoot(self):
        self.file.write_bytes(b"G01X1.234Y5.678\r\n" * 40)
        p = Profile(flow="SOFTWARE", baudrate=4800, databits=7, parity="EVEN", stopbits=2,
                    wait_xon=False, adapter_xonxoff=False)
        machine = Wire(cps=4800 / 11, latency=0.004)
        job = Sender(p, str(self.file), port_factory=lambda _: machine)
        job.run()
        self.assertEqual(job.state, "done", job.message)
        self.assertGreater(len(machine.overshoot), 5)
        self.assertLessEqual(max(machine.overshoot), 6)

    def test_adapter_flow_keeps_port_open_until_stop(self):
        machine = Machine(hold=0, incoming=b"\x11")
        machine.software = True
        job = Sender(quick(flow="SOFTWARE", wait_xon=True, adapter_xonxoff=True), str(self.file),
                     port_factory=lambda _: machine)
        job.start()
        time.sleep(0.4)
        self.assertEqual(job.state, "holding", job.message)
        self.assertTrue(machine.xonxoff)
        self.assertFalse(machine.closed)
        self.assertEqual(bytes(machine.got), stripped(PROGRAM))
        job.stop()
        job.thread.join(2)
        self.assertTrue(machine.closed)

    def test_waits_for_first_xon(self):
        machine = Machine(hold=0, incoming=b"\x11")
        job = self.send(quick(flow="SOFTWARE", wait_xon=True), machine)
        self.assertEqual(bytes(machine.got), stripped(PROGRAM))
        self.assertEqual(job.state, "done")

    def test_handshake_timeout(self):
        machine = Machine(hold=0)
        machine.cts_until = float("inf")
        job = self.send(quick(handshake_timeout_s=0.05), machine)
        self.assertEqual(job.state, "error")
        self.assertEqual(bytes(machine.got), b"")

    def test_stop_while_held(self):
        machine = Machine(hold=0)
        machine.cts_until = float("inf")
        job = Sender(quick(), str(self.file), port_factory=lambda p: machine)
        job.start()
        time.sleep(0.05)
        self.assertEqual(job.state, "paused")
        job.stop()
        job.thread.join(2)
        self.assertEqual(job.state, "stopped")
        self.assertTrue(machine.cancelled and machine.closed)

    def test_line_rules(self):
        machine = Machine(hold=0)
        p = quick(remove_whitespace=False, omit_lines="(", omit_empty=True, eol=r"\10",
                  start_trigger="O1001", end_trigger="M30", send_at_start=r"\18", send_at_end=r"\20")
        self.send(p, machine)
        lines = bytes(machine.got).split(b"\n")
        self.assertEqual(lines[0], b"\x12O1001")
        self.assertNotIn(b"(TEST PART)", lines)
        self.assertNotIn(b"", lines[:-1])
        self.assertEqual(lines[-2], b"N1234 G02 Y-91.827 J21.861")
        self.assertEqual(lines[-1], b"\x14")

    def test_pacing_follows_baud_rate(self):
        self.file.write_bytes(b"X1.234\r\n" * 120)      # 960 bytes is one second at 9600 8N1
        began = time.perf_counter()
        job = self.send(quick(baudrate=9600), Machine(hold=0))
        self.assertEqual(job.state, "done")
        self.assertTrue(0.85 < time.perf_counter() - began < 1.3, time.perf_counter() - began)


class MessageTest(Base):
    def test_text_from_machine_is_kept(self):
        machine = Machine(incoming=b"\x12UDNC TEST\r\nX 1.000\n\x13\x11END\x14", chunk=3)
        job = self.send(quick(), machine)
        self.assertEqual(job.state, "done", job.message)
        self.assertEqual(bytes(machine.got), stripped(PROGRAM))
        self.assertEqual([text for _, text in job.messages], ["UDNC TEST", "X 1.000", "END"])

    def test_listens_after_the_program_until_stop(self):
        machine = Machine(hold=0)
        job = Sender(quick(listen_after=True), str(self.file), port_factory=lambda p: machine)
        job.start()
        self.wait(lambda: job.state == "holding")
        self.assertFalse(machine.closed)
        machine.outbox = b"LATE MESSAGE\r\n"
        self.wait(lambda: job.heard == 1)
        job.stop()
        job.thread.join(3)
        self.assertEqual(job.state, "done", job.message)
        self.assertTrue(machine.closed)
        self.assertEqual(job.messages[0][1], "LATE MESSAGE")

    def wait(self, ready):
        limit = time.perf_counter() + 3
        while not ready():
            self.assertLess(time.perf_counter(), limit)
            time.sleep(0.01)


@unittest.skipIf(sys.platform == "win32", "needs a Linux pseudo terminal")
class LinuxPortTest(Base):
    """The real open_port and pyserial, with a pseudo terminal in place of the machine."""

    def test_send_through_pty_with_xoff(self):
        import tty
        master, slave = os.openpty()
        tty.setraw(slave)
        self.addCleanup(os.close, master)
        self.addCleanup(os.close, slave)
        self.file.write_bytes(PROGRAM * 40)
        expected = stripped(PROGRAM * 40)
        for adapter in (True, False):
            p = Profile(port=os.ttyname(slave), flow="SOFTWARE", baudrate=38400, wait_xon=True,
                        adapter_xonxoff=adapter)
            job = Sender(p, str(self.file))
            got = bytearray()
            job.start()
            time.sleep(0.2)
            os.write(master, b"\x11")
            held, deadline = False, time.time() + 30
            while len(got) < len(expected) and time.time() < deadline and job.state != "error":
                if select.select([master], [], [], 0.1)[0]:
                    got += os.read(master, 4096)
                if not held and len(got) > 1000:
                    held = True
                    os.write(master, b"\x13")
                    time.sleep(0.3)
                    while select.select([master], [], [], 0)[0]:
                        got += os.read(master, 4096)
                    stopped_at = len(got)
                    time.sleep(0.3)
                    self.assertFalse(select.select([master], [], [], 0)[0], "sent while XOFF")
                    self.assertLess(stopped_at, len(expected))
                    os.write(master, b"\x11")
            job.stop()
            job.thread.join(5)
            self.assertEqual(bytes(got), expected, (adapter, job.state, job.message))


class RestartTests(Base):
    def test_exact_block_number_and_modals(self):
        found = restart.find(str(self.file), block=123)
        self.assertEqual(found.line, "N123 X-337.51")
        self.assertEqual(found.header, ["%", "O1001"])
        self.assertEqual(restart.suggested_blocks(found.modal), [
            "G90 G21 G17 G54", "S7639 M03", "M08", "G00 X345. Y-135.549", "G00 G43 Z82. H11", "G01 Z70. F1000.", "G01 F1000."])

    def test_arc_mode_is_kept_and_cycle_gets_no_positions(self):
        self.file.write_bytes(b"N1 G90 G02 X1. Y1. R2. F50\nN2 X2.\n")
        self.assertIn("G02 F50", restart.suggested_blocks(restart.find(str(self.file), block=2).modal))
        self.file.write_bytes(b"N1 G81 X1. Z-5. R2. F50\nN2 X2.\n")
        self.assertEqual(restart.suggested_blocks(restart.find(str(self.file), block=2).modal), ["G90"])

    def test_unknown_block(self):
        with self.assertRaises(ValueError):
            restart.find(str(self.file), block=12)

    def test_send_from_line(self):
        found = restart.find(str(self.file), block=123)
        machine = Machine(hold=0)
        self.send(quick(), machine, start_line=found.line_no, preamble=b"%\r\nO1001\r\n")
        self.assertEqual(bytes(machine.got), b"%\r\nO1001\r\n" + stripped(PROGRAM[PROGRAM.index(b"N123 "):]))


class ReceiveTests(Base):
    def receive(self, incoming, **kwargs):
        machine = Machine(hold=0, incoming=incoming, chunk=3)
        job = Receiver(quick(**kwargs), self.dir.name, port_factory=lambda p: machine)
        job.run()
        return job

    def test_fanuc_punch(self):
        punched = b"\x12" + b"\0" * 20 + b"%\n\r\rO0042\n\r\rG0X1.\n\r\rM30\n\r\r%\n\r\r" + b"\x14"
        job = self.receive(punched)
        self.assertEqual(job.state, "done", job.message)
        self.assertEqual(job.path.name, "O0042.nc")
        self.assertEqual(job.path.read_bytes(), b"%\r\nO0042\r\nG0X1.\r\nM30\r\n%\r\n")
        self.assertNotIn("ВНИМАНИЕ", job.message)
        self.assertEqual(self.receive(punched).path.name, "O0042_2.nc")     # never overwrites

    def test_timeout_without_second_percent(self):
        job = self.receive(b"%\r\nO7\r\nM30\r\n", recv_timeout_s=0.1)
        self.assertIn("ВНИМАНИЕ", job.message)


class ProfileTests(Base):
    def test_round_trip(self):
        path = Path(self.dir.name) / "profiles.json"
        save([Profile(name="A", baudrate=4800)], path)
        self.assertEqual(load(path)[0].baudrate, 4800)

    def test_import_takes_live_section(self):
        mch = Path(self.dir.name) / "m.mch"
        mch.write_text("[DEFAULT STANDARDSERIAL]\nBAUDRATE = 300\n[INFO]\nDESCRIPTION = M\n"
                       "[STANDARDSERIAL]\nBAUDRATE = 4800\nDATABITS = 7\nSTOPBITS = 2\nPARITY = EVEN\n"
                       "FLOWCONTROL = SOFTWARE\nTRAN_DELAYLINES = 100\nTRAN_CRLF = 013,010\nTRAN_REMOVEWS = No\n")
        p = import_mch(mch)
        self.assertEqual((p.baudrate, p.databits, p.stopbits, p.parity, p.flow), (4800, 7, 2.0, "EVEN", "SOFTWARE"))
        self.assertEqual((p.line_delay_ms, p.eol, p.remove_whitespace), (100, r"\13\10", False))


@unittest.skipUnless(os.environ.get("UDNC_BIG"), "set UDNC_BIG to a large program")
class BigFileTest(unittest.TestCase):
    def test_whole_program(self):
        import hashlib
        import tracemalloc
        path = os.environ["UDNC_BIG"]

        class Hashing(Machine):
            def __init__(self):
                super().__init__(hold=0.0005)
                self.digest, self.count = hashlib.sha256(), 0

            def write(self, data):
                super().write(data)
                self.digest.update(self.got)
                self.count += len(self.got)
                self.got.clear()
                return len(data)

        expected = hashlib.sha256()
        with open(path, "rb") as file:
            for line in file:
                expected.update(line.rstrip(b"\r\n").translate(None, b" \t\0") + b"\r\n")
        machine = Hashing()
        job = Sender(quick(baudrate=10 ** 10), path, port_factory=lambda p: machine)
        job.chunk, job.window, job.credit = 4096, 8192, 8192.0
        tracemalloc.start()
        began = time.perf_counter()
        job.run()
        peak = tracemalloc.get_traced_memory()[1]
        print(f"\n{job.line_no} lines, {machine.count} bytes, {time.perf_counter() - began:.0f} s, "
              f"peak memory {peak / 1e6:.1f} MB, {machine.holds} holds")
        self.assertEqual(job.state, "done", job.message)
        self.assertEqual(machine.digest.hexdigest(), expected.hexdigest())


if __name__ == "__main__":
    unittest.main()
