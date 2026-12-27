# uDNC
uDNC is minimal .nc program transfer and drip feed utility
Free for private use, for commercial use or rework contact with developers

## Запуск
    pip install pyserial PySide6-Essentials
    pythonw uDNC.pyw

Сборка в exe:

    pyinstaller --noconfirm --windowed --onefile --name uDNC uDNC.pyw

## Что умеет
- Drip feed и передача в память: RTS/CTS, XON/XOFF, оба или без квитирования. При остановке потока станком
  ничего не пропускается, файл читается по строкам и может быть любого размера.
- Старт с кадра N или строки файла с предложенными восстановительными кадрами.
- Приём программы со стойки, имя по O-номеру, существующие файлы не перезаписываются.
- Несколько станков, импорт профилей `.mch` из CIMCO Edit.

Настройки лежат в `%APPDATA%\uDNC\profiles.json`, журнал в `%APPDATA%\uDNC\udnc.log`.

## Первый запуск на станке
1. Принять программу со стойки и сравнить с оригиналом.
2. Передать короткую программу в память и проверить на стойке.
3. Drip feed без резания: инструмент поднят по Z, подача снижена.

СТОП в программе прекращает передачу, но не останавливает станок: кадры из его буфера он доработает.
Останавливайте станок кнопками на стойке.

## Тесты
    python -m unittest discover -s tests -t .
