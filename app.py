import os
import sys
import traceback
import ctypes
from pathlib import Path
from datetime import date, datetime, time
from decimal import Decimal

from PySide6.QtCore import QThread, Signal, Qt
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPushButton, QListWidget, QFileDialog, QProgressBar, QPlainTextEdit,
    QMessageBox, QLineEdit, QGroupBox, QCheckBox
)
from dbfread import DBF
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_DATA_ROWS = EXCEL_MAX_ROWS - 1
EXCEL_MAX_COLS = 16_384
EXCEL_MAX_COL_WIDTH = 255
LIBRE_DATE_FORMAT = "mm/dd/yy hh:mm AM/PM"
LIBRE_TIME_FORMAT = "hh:mm:ss AM/PM"

# Shared styles reduce the number of unique styles in large workbooks.
DATA_FONT = Font(name="Arial", size=10)
HEADER_FONT = Font(name="Arial", size=10)


def clean_excel_text(value):
    """Remove XML 1.0 forbidden control characters without changing valid text."""
    text_value = str(value)
    return "".join(
        ch for ch in text_value
        if ord(ch) in (0x09, 0x0A, 0x0D)
        or 0x20 <= ord(ch) <= 0xD7FF
        or 0xE000 <= ord(ch) <= 0xFFFD
        or 0x10000 <= ord(ch) <= 0x10FFFF
    )


def excel_value(value):
    """Keep DBF values typed; preserve strings and numeric precision as far as XLSX allows."""
    if value is None or isinstance(value, (int, float, bool, date, datetime, time, Decimal)):
        return value
    if isinstance(value, (bytes, bytearray, memoryview)):
        raw = bytes(value)
        try:
            value = raw.decode("utf-8")
        except UnicodeDecodeError:
            value = raw.hex().upper()
    return clean_excel_text(value)


def display_text(value):
    """Text representation used only for the streaming width pre-scan."""
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%m/%d/%y %I:%M %p")
    if isinstance(value, date):
        return value.strftime("%m/%d/%y")
    if isinstance(value, time):
        return value.strftime("%I:%M:%S %p")
    if isinstance(value, Decimal):
        return format(value, "f")
    if isinstance(value, float):
        return format(value, ".15g")
    if isinstance(value, (bytes, bytearray, memoryview)):
        raw = bytes(value)
        try:
            value = raw.decode("utf-8")
        except UnicodeDecodeError:
            value = raw.hex().upper()
    return clean_excel_text(value)


def open_dbf(path):
    # load=False is essential: records are read incrementally, not loaded into RAM.
    return DBF(
        str(path),
        load=False,
        char_decode_errors="replace",
        ignore_missing_memofile=True
    )


def get_field_info(table):
    fields = list(table.fields)
    if len(fields) > EXCEL_MAX_COLS:
        raise ValueError(
            f"Jumlah kolom {len(fields)} melebihi batas Excel ({EXCEL_MAX_COLS})."
        )

    headers = []
    for index, field in enumerate(fields, start=1):
        name = clean_excel_text(getattr(field, "name", "") or "")
        if not name.strip():
            name = f"FIELD_{index:03d}"

        field_type = str(getattr(field, "type", "") or "").upper()
        field_length = int(getattr(field, "length", 0) or 0)

        # LibreOffice's DBF Save As header convention: only Character fields
        # include ",C,<length>". Other field types retain the field name.
        if field_type == "C":
            header = f"{name},C,{field_length}"
        else:
            header = name

        headers.append((header, field_type, field_length, name))

    return fields, headers


def value_for_field(record, field_info, include_memo):
    field, info = field_info
    header, field_type, field_length, field_name = info

    # Visual FoxPro's special null-flags field is exported by LibreOffice as 0.
    if field_type == "0" or field_name.upper() == "_NULLFLAGS":
        return 0

    if not include_memo and field_type in ("M", "G", "P", "W"):
        return ""

    return excel_value(record.get(field_name))


class ConvertWorker(QThread):
    progress = Signal(int)
    message = Signal(str)
    finished_file = Signal(str)
    failed = Signal(str)
    all_done = Signal()

    def __init__(self, files, output_dir, include_memo=True):
        super().__init__()
        self.files = files
        self.output_dir = output_dir
        self.include_memo = include_memo
        self._cancel = False
        self.success_count = 0
        self.error_count = 0

    def cancel(self):
        self._cancel = True

    def run(self):
        try:
            total = len(self.files)
            for file_index, source in enumerate(self.files):
                if self._cancel:
                    break
                try:
                    output = self.convert_one(source, file_index, total)
                    self.success_count += 1
                    self.finished_file.emit(output)
                except Exception as exc:
                    self.error_count += 1
                    self.failed.emit(
                        f"{source}\n{exc}\n{traceback.format_exc()}"
                    )
            self.all_done.emit()
        except Exception:
            self.failed.emit(traceback.format_exc())
            self.all_done.emit()

    def _scan_widths(self, source_path, field_info, record_count, file_index, total_files):
        """First streaming pass: find the longest displayed value in each column."""
        widths = []
        numeric_text_only = []
        for header, field_type, field_length, field_name in [x[1] for x in field_info]:
            widths.append(len(header))
            numeric_text_only.append(field_type == "C")

        table = open_dbf(source_path)
        scanned = 0
        for record in table:
            if self._cancel:
                raise InterruptedError("Proses dibatalkan oleh pengguna.")
            for col_index, pair in enumerate(field_info):
                value = value_for_field(record, pair, self.include_memo)
                text_value = display_text(value)
                if len(text_value) > widths[col_index]:
                    widths[col_index] = len(text_value)
                if numeric_text_only[col_index] and text_value.strip():
                    # LibreOffice marks character fields containing only digits
                    # as Text, preventing leading zeroes from being dropped.
                    if not text_value.strip().isdigit():
                        numeric_text_only[col_index] = False

            scanned += 1
            if scanned % 5000 == 0:
                # Width scan occupies the first 35% of this file's progress.
                local = int(scanned * 35 / max(record_count, 1))
                overall = int((file_index * 100 + local) / max(total_files, 1))
                self.progress.emit(min(overall, 99))

        # Approximate LibreOffice optimal width: content plus a small breathing margin.
        # Clamp to Excel's legal column width. No fixed DBF field-width sizing.
        return (
            [max(2.54, min(EXCEL_MAX_COL_WIDTH, width + 2.0)) for width in widths],
            numeric_text_only,
        )

    def convert_one(self, source, file_index, total_files):
        source_path = Path(source)
        output_path = Path(self.output_dir) / (source_path.stem + ".xlsx")
        temp_path = output_path.with_name(output_path.stem + ".__building__.xlsx")
        self.message.emit(f"Membaca struktur DBF: {source_path.name}")

        table = open_dbf(source_path)
        fields, headers_info = get_field_info(table)
        field_info = list(zip(fields, headers_info))
        record_count = len(table)

        self.message.emit(
            f"Analisis lebar kolom: {source_path.name} — {record_count:,} record"
        )
        widths, numeric_text_only = self._scan_widths(
            source_path, field_info, record_count, file_index, total_files
        )
        if self._cancel:
            raise InterruptedError("Proses dibatalkan oleh pengguna.")

        # Second streaming pass writes the workbook. Memory use remains low.
        table = open_dbf(source_path)
        wb = Workbook(write_only=True)
        sheet_number = 1
        ws = None
        rows_in_sheet = 0
        exported = 0

        def prepare_sheet(sheet, sheet_index):
            sheet.sheet_view.showGridLines = True
            sheet.sheet_format.defaultRowHeight = 12.8
            for col_index, width in enumerate(widths, start=1):
                letter = __import__("openpyxl").utils.get_column_letter(col_index)
                sheet.column_dimensions[letter].width = width

            header_cells = []
            for (header, field_type, field_length, field_name) in headers_info:
                cell = WriteOnlyCell(sheet, value=header)
                cell.font = HEADER_FONT
                header_cells.append(cell)
            sheet.append(header_cells)

        ws = wb.create_sheet("Sheet1")
        prepare_sheet(ws, sheet_number)

        self.message.emit(
            f"Konversi data: {source_path.name} — {record_count:,} record"
        )

        try:
            for record_number, record in enumerate(table, start=1):
                if self._cancel:
                    raise InterruptedError("Proses dibatalkan oleh pengguna.")

                if rows_in_sheet >= EXCEL_MAX_DATA_ROWS:
                    sheet_number += 1
                    ws = wb.create_sheet(f"Sheet{sheet_number}")
                    prepare_sheet(ws, sheet_number)
                    rows_in_sheet = 0

                row_cells = []
                for pair in field_info:
                    field, info = pair
                    header, field_type, field_length, field_name = info
                    value = value_for_field(record, pair, self.include_memo)
                    cell = WriteOnlyCell(ws, value=value)
                    cell.font = DATA_FONT

                    # Keep character columns as text, protecting leading zeroes
                    # when users edit or resave the workbook in Excel/Calc.
                    if field_type == "C":
                        # Match LibreOffice: every DBF Character field is Excel Text.
                        cell.number_format = "@"
                    elif field_type == "D":
                        cell.number_format = "mm/dd/yy"
                    elif field_type == "T":
                        cell.number_format = LIBRE_DATE_FORMAT
                    elif field_type in ("M", "G", "P", "W"):
                        cell.number_format = "@"

                    row_cells.append(cell)

                ws.append(row_cells)
                rows_in_sheet += 1
                exported += 1

                if record_number % 1000 == 0:
                    local = 35 + int(record_number * 65 / max(record_count, 1))
                    overall = int((file_index * 100 + min(local, 99)) / max(total_files, 1))
                    self.progress.emit(min(overall, 99))

            if self._cancel:
                raise InterruptedError("Proses dibatalkan oleh pengguna.")

            self.message.emit(f"Menyimpan Excel: {output_path.name}")
            wb.save(str(temp_path))
            os.replace(temp_path, output_path)
        except Exception:
            try:
                if temp_path.exists():
                    temp_path.unlink()
            except OSError:
                pass
            raise

        self.progress.emit(int((file_index + 1) * 100 / max(total_files, 1)))
        self.message.emit(
            f"Selesai: {output_path.name} — {exported:,} record, "
            f"{len(headers_info)} kolom"
        )
        return str(output_path)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("DBF to Excel Converter — Visual FoxPro")
        self.resize(900, 680)
        self.files = []
        self.worker = None

        root = QWidget()
        self.setCentralWidget(root)
        layout = QVBoxLayout(root)
        layout.setSpacing(12)

        header = QHBoxLayout()
        title = QLabel("DBF TO EXCEL CONVERTER")
        title.setStyleSheet("font-size: 23px; font-weight: 700; color: #176B3A;")
        powered = QLabel("Powered by IT2031")
        powered.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        powered.setStyleSheet(
            "color:#64748b; font-size:11px; font-weight:700; letter-spacing:1px;"
        )
        header.addWidget(title)
        header.addStretch()
        header.addWidget(powered)
        layout.addLayout(header)

        subtitle = QLabel(
            "Konversi DBF Visual FoxPro ke Excel • Offline • Mendukung File Besar"
        )
        subtitle.setStyleSheet("color: #64748b;")
        layout.addWidget(subtitle)

        group = QGroupBox("File DBF")
        gl = QVBoxLayout(group)
        self.file_list = QListWidget()
        self.file_list.setMinimumHeight(150)
        gl.addWidget(self.file_list)

        buttons = QHBoxLayout()
        self.add_btn = QPushButton("Tambah File DBF")
        self.folder_btn = QPushButton("Tambah Folder")
        self.remove_btn = QPushButton("Hapus Pilihan")
        self.clear_btn = QPushButton("Bersihkan")
        for button in (self.add_btn, self.folder_btn, self.remove_btn, self.clear_btn):
            buttons.addWidget(button)
        gl.addLayout(buttons)
        layout.addWidget(group)

        outrow = QHBoxLayout()
        outrow.addWidget(QLabel("Folder hasil:"))
        self.output_edit = QLineEdit(str(Path.home() / "Documents"))
        outrow.addWidget(self.output_edit, 1)
        self.output_btn = QPushButton("Pilih...")
        outrow.addWidget(self.output_btn)
        layout.addLayout(outrow)

        self.memo_check = QCheckBox("Sertakan field memo (FPT/DBT) jika tersedia")
        self.memo_check.setChecked(True)
        layout.addWidget(self.memo_check)

        self.progress = QProgressBar()
        self.progress.setValue(0)
        layout.addWidget(self.progress)

        self.status = QLabel("Siap. Pilih satu atau beberapa file DBF.")
        layout.addWidget(self.status)

        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setPlaceholderText("Log proses konversi akan tampil di sini...")
        layout.addWidget(self.log, 1)

        actions = QHBoxLayout()
        self.convert_btn = QPushButton("Konversi ke Excel")
        self.convert_btn.setStyleSheet(
            "background:#168044;color:white;font-weight:700;padding:10px 18px;"
        )
        self.cancel_btn = QPushButton("Batalkan")
        self.cancel_btn.setEnabled(False)
        self.exit_btn = QPushButton("Keluar")
        actions.addStretch()
        actions.addWidget(self.exit_btn)
        actions.addWidget(self.cancel_btn)
        actions.addWidget(self.convert_btn)
        layout.addLayout(actions)

        footer = QLabel("Suzuya Group")
        footer.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        footer.setStyleSheet(
            "color:#64748b; font-size:11px; font-weight:600; "
            "letter-spacing:1px; padding:4px 2px;"
        )
        layout.addWidget(footer)

        self.add_btn.clicked.connect(self.add_files)
        self.folder_btn.clicked.connect(self.add_folder)
        self.remove_btn.clicked.connect(self.remove_selected)
        self.clear_btn.clicked.connect(self.clear_files)
        self.output_btn.clicked.connect(self.choose_output)
        self.convert_btn.clicked.connect(self.start_conversion)
        self.cancel_btn.clicked.connect(self.cancel_conversion)
        self.exit_btn.clicked.connect(self.close)

        self.setStyleSheet("""
            QMainWindow, QWidget { background:#f8fafc; color:#172033; font-size:13px; }
            QGroupBox { border:1px solid #d7dee8; border-radius:8px; margin-top:8px; padding:10px; font-weight:600; }
            QGroupBox::title { subcontrol-origin: margin; left:10px; padding:0 4px; }
            QPushButton { padding:7px 12px; border:1px solid #cbd5e1; border-radius:6px; background:white; }
            QPushButton:hover { background:#eef6f0; }
            QListWidget, QPlainTextEdit, QLineEdit { background:white; border:1px solid #cbd5e1; border-radius:6px; padding:6px; }
            QProgressBar { border:1px solid #cbd5e1; border-radius:6px; text-align:center; background:white; height:18px; }
            QProgressBar::chunk { background:#16a34a; border-radius:5px; }
        """)

    def showEvent(self, event):
        super().showEvent(event)
        self.apply_windows_titlebar()

    def apply_windows_titlebar(self):
        """Set a navy Windows title bar on supported Windows 10/11 builds."""
        if sys.platform != "win32":
            return
        try:
            hwnd = int(self.winId())
            dwmapi = ctypes.windll.dwmapi
            # DWM attributes: border=34, caption=35, text=36.
            # COLORREF uses 0x00BBGGRR ordering.
            navy = ctypes.c_int(0x005D3617)  # #17365D
            white = ctypes.c_int(0x00FFFFFF)
            for attribute, color in ((34, navy), (35, navy), (36, white)):
                dwmapi.DwmSetWindowAttribute(
                    hwnd, attribute, ctypes.byref(color), ctypes.sizeof(color)
                )
        except Exception:
            # Keep the app usable if Windows does not support custom DWM colors.
            pass

    def add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "Pilih file DBF", "", "DBF Files (*.dbf);;All Files (*.*)"
        )
        self.add_paths(paths)

    def add_folder(self):
        folder = QFileDialog.getExistingDirectory(
            self, "Pilih folder yang berisi file DBF"
        )
        if folder:
            paths = [str(p) for p in Path(folder).rglob("*") if p.is_file() and p.suffix.lower() == ".dbf"]
            self.add_paths(paths)

    def add_paths(self, paths):
        for path in paths:
            if path not in self.files and Path(path).is_file():
                self.files.append(path)
                self.file_list.addItem(path)
        self.status.setText(f"{len(self.files)} file dipilih.")

    def remove_selected(self):
        selected = sorted(
            {self.file_list.row(item) for item in self.file_list.selectedItems()},
            reverse=True
        )
        for row in selected:
            self.file_list.takeItem(row)
            self.files.pop(row)

    def clear_files(self):
        self.files.clear()
        self.file_list.clear()
        self.status.setText("Daftar file dibersihkan.")

    def choose_output(self):
        folder = QFileDialog.getExistingDirectory(
            self, "Pilih folder hasil Excel", self.output_edit.text()
        )
        if folder:
            self.output_edit.setText(folder)

    def start_conversion(self):
        if not self.files:
            QMessageBox.warning(
                self, "Belum ada file", "Pilih minimal satu file DBF terlebih dahulu."
            )
            return

        output_dir = self.output_edit.text().strip()
        if not output_dir or not Path(output_dir).is_dir():
            QMessageBox.warning(
                self, "Folder tidak valid", "Pilih folder hasil yang sudah tersedia."
            )
            return

        self.progress.setValue(0)
        self.log.clear()
        self.set_busy(True)
        self.worker = ConvertWorker(
            list(self.files), output_dir, self.memo_check.isChecked()
        )
        self.worker.progress.connect(self.progress.setValue)
        self.worker.message.connect(self.append_log)
        self.worker.finished_file.connect(
            lambda path: self.append_log(f"FILE EXCEL: {path}")
        )
        self.worker.failed.connect(self.on_error)
        self.worker.all_done.connect(self.on_done)
        self.worker.start()

    def cancel_conversion(self):
        if self.worker:
            self.worker.cancel()
            self.append_log("Permintaan pembatalan diterima...")

    def set_busy(self, busy):
        for widget in (
            self.add_btn, self.folder_btn, self.remove_btn, self.clear_btn,
            self.output_btn, self.convert_btn, self.exit_btn
        ):
            widget.setEnabled(not busy)
        self.cancel_btn.setEnabled(busy)

    def append_log(self, message):
        self.log.appendPlainText(message)
        self.status.setText(message)

    def on_error(self, message):
        self.append_log("ERROR:\n" + message)

    def on_done(self):
        self.set_busy(False)
        if self.worker and self.worker.success_count:
            self.status.setText(
                f"Selesai: {self.worker.success_count} file berhasil, "
                f"{self.worker.error_count} gagal."
            )
        elif self.worker and self.worker.error_count:
            self.status.setText(f"Konversi gagal: {self.worker.error_count} file.")
        else:
            self.status.setText(
                "Proses dibatalkan atau tidak ada file yang diproses."
            )

        if self.worker and self.worker.success_count:
            QMessageBox.information(
                self,
                "Konversi selesai",
                f"Berhasil: {self.worker.success_count} file\n"
                f"Gagal: {self.worker.error_count} file\n\n"
                f"Folder hasil: {self.output_edit.text()}"
            )
        elif self.worker and self.worker.error_count:
            QMessageBox.warning(
                self,
                "Konversi tidak berhasil",
                f"Tidak ada file yang berhasil dikonversi.\n"
                f"Jumlah gagal: {self.worker.error_count}.\n"
                "Periksa pesan ERROR pada log."
            )
        else:
            cancelled = bool(self.worker and self.worker._cancel)
            if cancelled:
                QMessageBox.information(
                    self,
                    "Proses dibatalkan",
                    f"Konversi dihentikan. Berhasil: {self.worker.success_count} file; "
                    f"Gagal: {self.worker.error_count} file."
                )
            else:
                QMessageBox.warning(
                    self,
                    "Tidak ada hasil",
                    "Tidak ada file yang berhasil dikonversi. Periksa log untuk detail."
                )

    def closeEvent(self, event):
        if self.worker and self.worker.isRunning():
            QMessageBox.warning(
                self,
                "Konversi sedang berjalan",
                "Tunggu sampai proses konversi selesai sebelum keluar."
            )
            event.ignore()
            return
        event.accept()


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
