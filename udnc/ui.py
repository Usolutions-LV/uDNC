"""The window. It starts jobs and polls them; it never touches the port itself."""
import logging
import logging.handlers
import sys
import time
from dataclasses import asdict, fields, replace
from pathlib import Path

from PySide6 import QtCore, QtGui, QtWidgets as W
from serial.tools import list_ports

from . import __version__, profiles, restart
from .receive import Receiver
from .transfer import Sender

STATES = {"idle": "Готов", "opening": "Открываю порт", "waiting_xon": "Жду XON от станка",
          "running": "Идёт передача", "paused": "Станок держит поток", "done": "Готово",
          "stopped": "Остановлено", "error": "ОШИБКА",
          "holding": "Передано, порт открыт"}

# field -> (tab, label, choices or None)
FORM = {
    "name": ("Порт", "Название станка", None), "port": ("Порт", "COM-порт", "ports"),
    "baudrate": ("Порт", "Скорость", [110, 300, 600, 1200, 2400, 4800, 9600, 19200, 38400, 57600, 115200]),
    "databits": ("Порт", "Биты данных", [5, 6, 7, 8]), "parity": ("Порт", "Чётность", list(profiles.PARITY)),
    "stopbits": ("Порт", "Стоп-биты", [1.0, 1.5, 2.0]),
    "flow": ("Порт", "Управление потоком", list(profiles.FLOW)),
    "dtr": ("Порт", "DTR включён", None), "rts": ("Порт", "RTS включён (без RTS/CTS)", None),
    "xon": ("Порт", "Код XON", None), "xoff": ("Порт", "Код XOFF", None),
    "adapter_xonxoff": ("Порт", "XON/XOFF обрабатывает адаптер (для Fanuc)", None),
    "eol": ("Передача", r"Конец блока (\13\10)", None),
    "wait_xon": ("Передача", "Ждать XON перед стартом (только XON/XOFF)", None),
    "start_trigger": ("Передача", "Начинать со строки, содержащей", None),
    "end_trigger": ("Передача", "Закончить перед строкой с", None),
    "send_at_start": ("Передача", "Послать в начале", None), "send_at_end": ("Передача", "Послать в конце", None),
    "omit_lines": ("Передача", "Пропускать строки с (через |)", None),
    "remove_chars": ("Передача", "Удалять символы", None),
    "remove_whitespace": ("Передача", "Удалять пробелы и табы", None),
    "remove_nul": ("Передача", "Удалять ASCII 0", None),
    "tabs_to_spaces": ("Передача", "Табы в пробелы", None),
    "omit_empty": ("Передача", "Не слать пустые строки", None),
    "line_delay_ms": ("Передача", "Пауза перед строкой, мс", None),
    "char_delay_ms": ("Передача", "Пауза между символами, мс", None),
    "handshake_timeout_s": ("Передача", "Тайм-аут станка, с (0 = ждать)", None),
    "listen_after": ("Передача", "Слушать станок после передачи (до СТОП)", None),
    "recv_remove": ("Приём", "Удалять символы", list(profiles.REMOVE)),
    "recv_omit_lines": ("Приём", "Пропускать строки с (через |)", None),
    "recv_omit_empty": ("Приём", "Не сохранять пустые строки", None),
    "recv_start_trigger": ("Приём", "Начать сохранять с", None),
    "recv_end_trigger": ("Приём", "Закончить на", None),
    "recv_end_percent": ("Приём", "Конец по второму %", None),
    "recv_timeout_s": ("Приём", "Тайм-аут после данных, с", None),
    "recv_send_xon": ("Приём", "Послать XON при готовности", None),
    "recv_send_at_start": ("Приём", "Послать в начале приёма", None),
    "send_dir": ("Папки", "Папка программ", None), "recv_dir": ("Папки", "Папка приёма", None),
    "extension": ("Папки", "Расширение", None),
}

ABOUT = """<b>uDNC {0}</b><br>Drip feed, DNC и передача программ по COM-порту.<br><br>
Бесплатно для личного использования. Коммерческое использование и доработки по договорённости с разработчиком.<br>
<a href="http://u-solutions.eu">u-solutions.eu</a><br>
<a href="https://www.practicalmachinist.com/forum/members/usolutions.242439/">Practical Machinist</a><br><br>
Программа поставляется как есть, без гарантий. Перед работой на станке проверьте передачу без резания."""


class SettingsDialog(W.QDialog):
    def __init__(self, profile, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Настройки станка")
        self.profile = profile
        self.widgets = {}
        tabs = W.QTabWidget()
        pages = {}
        values = asdict(profile)
        for key, (tab, label, choices) in FORM.items():
            if tab not in pages:
                page = W.QWidget()
                pages[tab] = W.QFormLayout(page)
                tabs.addTab(page, tab)
            value = values[key]
            if choices is not None:
                widget = W.QComboBox()
                if choices == "ports":
                    widget.setEditable(True)
                    widget.addItems([p.device for p in list_ports.comports()])
                    widget.setCurrentText(value)
                else:
                    if value not in choices:
                        choices = choices + [value]
                    for item in choices:
                        widget.addItem(f"{item:g}" if isinstance(item, float) else str(item), item)
                    widget.setCurrentIndex(choices.index(value))
            elif isinstance(value, bool):
                widget = W.QCheckBox()
                widget.setChecked(value)
            elif isinstance(value, int):
                widget = W.QSpinBox()
                widget.setRange(0, 1_000_000)
                widget.setValue(value)
            else:
                widget = W.QLineEdit(value)
            self.widgets[key] = widget
            pages[tab].addRow(label, widget)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Save | W.QDialogButtonBox.Cancel)
        buttons.button(W.QDialogButtonBox.Save).setText("Сохранить")
        buttons.button(W.QDialogButtonBox.Cancel).setText("Отмена")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout = W.QVBoxLayout(self)
        layout.addWidget(tabs)
        layout.addWidget(buttons)

    def result_profile(self):
        values = {}
        for key, widget in self.widgets.items():
            if isinstance(widget, W.QComboBox):
                values[key] = widget.currentText().strip() if widget.isEditable() else widget.currentData()
            elif isinstance(widget, W.QCheckBox):
                values[key] = widget.isChecked()
            elif isinstance(widget, W.QSpinBox):
                values[key] = widget.value()
            else:
                values[key] = widget.text()
        return replace(self.profile, **values)


class RestartDialog(W.QDialog):
    """Pick the block, see what was modal before it, decide what to send first."""

    def __init__(self, path, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Старт с середины программы")
        self.resize(560, 520)
        self.path = path
        self.found = None
        self.by = W.QComboBox()
        self.by.addItems(["Кадр N", "Строка файла"])
        self.number = W.QLineEdit()
        self.number.setValidator(QtGui.QIntValidator(0, 2_000_000_000))
        search = W.QPushButton("Найти")
        search.clicked.connect(self.search)
        search.setDefault(True)
        self.info = W.QLabel("Введите номер и нажмите «Найти».")
        self.info.setWordWrap(True)
        self.add = W.QCheckBox("Добавить восстановительные кадры (проверьте и поправьте их)")
        self.blocks = W.QPlainTextEdit()
        self.blocks.setFont(QtGui.QFontDatabase.systemFont(QtGui.QFontDatabase.FixedFont))
        self.blocks.setEnabled(False)
        self.add.toggled.connect(self.blocks.setEnabled)
        warning = W.QLabel("ВНИМАНИЕ: перед стартом отведите инструмент по Z. Кадр «G00 X Y» идёт на той высоте, "
                           "где инструмент стоит сейчас. Смену инструмента сделайте вручную.")
        warning.setWordWrap(True)
        warning.setStyleSheet("color:#c0392b")
        self.buttons = W.QDialogButtonBox(W.QDialogButtonBox.Ok | W.QDialogButtonBox.Cancel)
        self.buttons.button(W.QDialogButtonBox.Ok).setText("Передавать отсюда")
        self.buttons.button(W.QDialogButtonBox.Cancel).setText("Отмена")
        self.buttons.button(W.QDialogButtonBox.Ok).setEnabled(False)
        self.buttons.accepted.connect(self.accept)
        self.buttons.rejected.connect(self.reject)
        row = W.QHBoxLayout()
        for widget in (self.by, self.number, search):
            row.addWidget(widget)
        layout = W.QVBoxLayout(self)
        layout.addLayout(row)
        for widget in (self.info, self.add, self.blocks, warning, self.buttons):
            layout.addWidget(widget)

    def search(self):
        ok = self.buttons.button(W.QDialogButtonBox.Ok)
        ok.setEnabled(False)
        if not self.number.text():
            return
        number = int(self.number.text())
        W.QApplication.setOverrideCursor(QtCore.Qt.WaitCursor)
        try:
            args = {"block": number} if self.by.currentIndex() == 0 else {"line_no": number}
            self.found = restart.find(self.path, **args)
        except (ValueError, OSError) as error:
            self.info.setText(str(error))
            return
        finally:
            W.QApplication.restoreOverrideCursor()
        modal = ", ".join(sorted(set(self.found.modal.values()))) or "нет"
        self.info.setText(f"Строка {self.found.line_no}: {self.found.line}\nДо неё действовало: {modal}")
        if restart.in_cycle(self.found.modal) or self.found.modal.get("distance") == "G91":
            self.info.setText(self.info.text() + "\nОСТОРОЖНО: здесь постоянный цикл или G91. "
                              "Лучше начать с кадра до них.")
        self.blocks.setPlainText("\n".join(restart.suggested_blocks(self.found.modal)))
        ok.setEnabled(True)

    def preamble(self, profile):
        lines = list(self.found.header)
        if self.add.isChecked():
            lines += [x.strip() for x in self.blocks.toPlainText().splitlines() if x.strip()]
        eol = profiles.unescape(profile.eol)
        out = []
        for line in lines:
            data = line.encode("ascii", "replace")
            if profile.remove_whitespace:
                data = data.translate(None, b" \t")
            out.append(data + eol)
        return b"".join(out)


class Main(W.QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"U-Solutions uDNC {__version__}")
        self.resize(760, 560)
        self.profiles = profiles.load()
        self.job = None
        self.last = None            # (bytes, time) for the speed read-out
        self.speed = 0.0
        self.shown = None

        self.machine = W.QComboBox()
        self.machine.setMinimumWidth(220)
        self.summary = W.QLabel()
        settings = self.button("Настройки", self.edit)
        add = self.button("Новый", self.add_profile)
        imported = self.button("Импорт из CIMCO", self.import_cimco)
        delete = self.button("Удалить", self.delete_profile)
        top = W.QHBoxLayout()
        for widget in (self.machine, settings, add, imported, delete):
            top.addWidget(widget)
        top.addStretch()

        self.send_button = self.button("Передать / Drip feed", self.send)
        self.from_button = self.button("С середины…", self.send_from)
        self.receive_button = self.button("Принять", self.receive)
        self.stop_button = self.button("СТОП", self.stop)
        self.stop_button.setStyleSheet("font-weight:bold")
        actions = W.QHBoxLayout()
        for widget in (self.send_button, self.from_button, self.receive_button, self.stop_button):
            widget.setMinimumHeight(40)
            actions.addWidget(widget)

        self.state = W.QLabel()
        self.state.setStyleSheet("font-size:20px;font-weight:bold")
        self.details = W.QLabel()
        self.details.setWordWrap(True)
        self.details.setTextInteractionFlags(QtCore.Qt.TextSelectableByMouse)
        self.bar = W.QProgressBar()
        self.bar.setRange(0, 1000)
        self.view = W.QPlainTextEdit()
        self.view.setReadOnly(True)
        self.view.setFont(QtGui.QFontDatabase.systemFont(QtGui.QFontDatabase.FixedFont))

        self.inbox = W.QPlainTextEdit()
        self.inbox.setReadOnly(True)
        self.inbox.setFont(self.view.font())
        self.inbox.setMaximumHeight(140)
        self.inbox_title = W.QLabel("Сообщения станка")
        self.heard = 0

        central = W.QWidget()
        layout = W.QVBoxLayout(central)
        layout.addLayout(top)
        layout.addWidget(self.summary)
        layout.addLayout(actions)
        for widget in (self.state, self.bar, self.details, self.view, self.inbox_title, self.inbox):
            layout.addWidget(widget)
        self.inbox_title.hide()
        self.inbox.hide()
        self.setCentralWidget(central)
        self.menuBar().addAction("О программе", lambda: W.QMessageBox.about(self, "uDNC", ABOUT.format(__version__)))

        self.machine.currentIndexChanged.connect(self.refresh_summary)
        self.refill(0)
        self.timer = QtCore.QTimer(self)
        self.timer.timeout.connect(self.poll)
        self.timer.start(100)
        self.poll()

    def button(self, text, slot):
        widget = W.QPushButton(text)
        widget.clicked.connect(lambda: slot())
        return widget

    # ---- profiles -----------------------------------------------------
    @property
    def profile(self):
        return self.profiles[self.machine.currentIndex()]

    def refill(self, index):
        self.machine.blockSignals(True)
        self.machine.clear()
        self.machine.addItems([p.name for p in self.profiles])
        self.machine.setCurrentIndex(index)
        self.machine.blockSignals(False)
        self.refresh_summary()

    def refresh_summary(self):
        p = self.profile
        self.summary.setText(f"{p.port} · {p.baudrate} · {p.databits}{p.parity[0]}{p.stopbits:g} · {p.flow}")

    def store(self, index):
        profiles.save(self.profiles)
        self.refill(index)

    def edit(self):
        index = self.machine.currentIndex()
        dialog = SettingsDialog(self.profile, self)
        if dialog.exec():
            self.profiles[index] = dialog.result_profile()
            self.store(index)

    def add_profile(self):
        dialog = SettingsDialog(replace(self.profile, name="Новый станок"), self)
        if dialog.exec():
            self.profiles.append(dialog.result_profile())
            self.store(len(self.profiles) - 1)

    def import_cimco(self):
        start = Path.home() / "AppData/Roaming/CIMCO 2022/CIMCOEdit/Machines"
        if not start.is_dir():
            start = Path.home()
        path, _ = W.QFileDialog.getOpenFileName(self, "Профиль станка CIMCO", str(start), "CIMCO (*.mch)")
        if not path:
            return
        try:
            self.profiles.append(profiles.import_mch(path))
        except Exception as error:
            W.QMessageBox.warning(self, "Импорт", str(error))
            return
        self.store(len(self.profiles) - 1)

    def delete_profile(self):
        if len(self.profiles) < 2:
            return
        if W.QMessageBox.question(self, "Удалить", f"Удалить станок «{self.profile.name}»?") == W.QMessageBox.Yes:
            del self.profiles[self.machine.currentIndex()]
            self.store(0)

    # ---- jobs ---------------------------------------------------------
    def choose_program(self):
        path, _ = W.QFileDialog.getOpenFileName(self, "Программа", self.profile.send_dir,
                                                "Программы (*.nc *.NC *.tap *.TAP *.min *.MIN *.txt *.TXT *.ngc);;Все файлы (*)")
        return path

    def launch(self, job):
        self.job, self.last, self.speed, self.shown = job, None, 0.0, None
        self.view.clear()
        self.heard = 0
        self.inbox.clear()
        self.inbox.hide()
        self.inbox_title.hide()
        job.start()
        self.poll()

    def send(self):
        path = self.choose_program()
        if path:
            self.title_file = Path(path).name
            self.launch(Sender(self.profile, path))

    def send_from(self):
        path = self.choose_program()
        if not path:
            return
        dialog = RestartDialog(path, self)
        if dialog.exec():
            self.title_file = Path(path).name
            self.launch(Sender(self.profile, path, start_line=dialog.found.line_no,
                               preamble=dialog.preamble(self.profile)))

    def receive(self):
        folder = self.profile.recv_dir
        if not folder or not Path(folder).is_dir():
            folder = W.QFileDialog.getExistingDirectory(self, "Куда сохранить принятую программу")
        if folder:
            self.title_file = ""
            self.launch(Receiver(self.profile, folder))

    def stop(self):
        if self.job:
            self.job.stop()

    # ---- screen -------------------------------------------------------
    def poll(self):
        job = self.job
        busy = bool(job and (job.active or (job.thread and job.thread.is_alive())))
        for widget in (self.send_button, self.from_button, self.receive_button, self.machine):
            widget.setEnabled(not busy)
        self.stop_button.setEnabled(busy)
        if not job:
            self.state.setText(STATES["idle"])
            return
        now = time.monotonic()
        if self.last is None:
            self.last = (job.bytes_done, now)
        elif now - self.last[1] >= 1:
            self.speed = (job.bytes_done - self.last[0]) / (now - self.last[1])
            self.last = (job.bytes_done, now)
        self.state.setText(STATES.get(job.state, job.state))
        colour = {"error": "#c0392b", "paused": "#d68910", "done": "#1e8449"}.get(job.state, "")
        self.state.setStyleSheet(f"font-size:20px;font-weight:bold;color:{colour or 'palette(text)'}")
        parts = [self.title_file, f"строка {job.line_no}", f"{job.bytes_done} байт"]
        if busy:
            parts.append(f"{self.speed:.0f} байт/с")
        if job.cts is not None and busy:
            parts.append("CTS: станок готов" if job.cts else "CTS: станок не готов")
        if isinstance(job, Sender):
            self.bar.setRange(0, 1000)
            self.bar.setValue(int(job.progress * 1000))
            if busy and self.speed > 0 and job.consumed:
                left = (job.size - job.consumed) * (job.bytes_done / job.consumed) / self.speed
                parts.append(f"осталось около {int(left // 3600)} ч {int(left % 3600 // 60):02d} мин")
        else:
            self.bar.setRange(0, 0 if busy else 1000)
        self.details.setText(" · ".join(x for x in parts if x) + ("\n" + job.message if job.message else ""))
        if job.heard != self.heard:
            self.heard = job.heard
            self.inbox.setPlainText("\n".join(f"{when}  {text}" for when, text in list(job.messages)))
            self.inbox.verticalScrollBar().setValue(self.inbox.verticalScrollBar().maximum())
            self.inbox_title.show()
            self.inbox.show()
        tail = list(job.tail)
        newest = tail[-1] if tail else None
        if newest != self.shown:
            self.shown = newest
            self.view.setPlainText("\n".join(f"{n:>8}  {text}" for n, text in tail))
            self.view.verticalScrollBar().setValue(self.view.verticalScrollBar().maximum())

    def closeEvent(self, event):
        if self.job and self.job.active:
            answer = W.QMessageBox.question(self, "uDNC", "Идёт передача. Прервать её и выйти?")
            if answer != W.QMessageBox.Yes:
                event.ignore()
                return
            self.job.stop()
            self.job.thread.join(3)
        event.accept()


def setup_logging():
    handler = logging.handlers.RotatingFileHandler(profiles.app_dir() / "udnc.log", maxBytes=1_000_000,
                                                   backupCount=3, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    logging.getLogger("udnc").addHandler(handler)
    logging.getLogger("udnc").setLevel(logging.INFO)


def main():
    setup_logging()
    app = W.QApplication(sys.argv)
    window = Main()
    window.show()
    sys.exit(app.exec())
