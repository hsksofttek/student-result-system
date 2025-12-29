#!/usr/bin/env python3
"""
GUI App for Student Result System
---------------------------------
- Tab 1: Template Builder (create Excel templates / student templates)
- Tab 2: Runner (choose input file and run main.py, stream logs)
- New: Button to launch gui_builder.py (CSV/Excel template generator) and stream its output.

Requires: PyQt6, openpyxl, pandas (for preview if needed)

Usage:
    python3 gui_app.py
"""

import sys
import os
import csv
import subprocess
import shlex
from pathlib import Path
from threading import Thread
from queue import Queue, Empty
from time import sleep

from PyQt6.QtWidgets import (
    QApplication, QWidget, QTabWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QTableWidget, QTableWidgetItem,
    QMessageBox, QHeaderView, QCheckBox, QSpinBox, QFileDialog,
    QTextEdit, QListWidget, QComboBox
)
from PyQt6.QtCore import Qt, QTimer

from openpyxl import Workbook

# -------------
# Helpers
# -------------
BASE = Path.cwd()
INPUT_DIR = BASE / "input"
TEMPLATES_DIR = BASE / "templates"
CONFIG_DIR = BASE / "config"
INPUT_DIR.mkdir(exist_ok=True)
TEMPLATES_DIR.mkdir(exist_ok=True)
CONFIG_DIR.mkdir(exist_ok=True)

def safe_mkdir(p: Path):
    p.mkdir(parents=True, exist_ok=True)

# -------------
# Template Builder Widget
# -------------
class TemplateBuilderWidget(QWidget):
    def __init__(self):
        super().__init__()
        self.init_ui()

    def init_ui(self):
        layout = QVBoxLayout()

        top = QHBoxLayout()
        top.addWidget(QLabel("Class:"))
        self.class_input = QLineEdit()
        top.addWidget(self.class_input)
        top.addWidget(QLabel("Section:"))
        self.section_input = QLineEdit()
        top.addWidget(self.section_input)

        top.addWidget(QLabel("Prefill rows:"))
        self.rows_spin = QSpinBox()
        self.rows_spin.setRange(1, 200)
        self.rows_spin.setValue(60)
        top.addWidget(self.rows_spin)

        layout.addLayout(top)

        # Table for subjects
        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["Subject Name", "Total Theory", "Total Oral", "Grade Only"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        layout.addWidget(self.table)

        btn_row = QHBoxLayout()
        self.btn_add = QPushButton("➕ Add Subject")
        self.btn_remove = QPushButton("🗑 Remove Selected")
        self.save_to_combo = QComboBox()
        self.save_to_combo.addItems(["input", "templates"])
        self.btn_generate = QPushButton("💾 Generate Excel Template")
        btn_row.addWidget(self.btn_add)
        btn_row.addWidget(self.btn_remove)
        btn_row.addWidget(QLabel("Save to:"))
        btn_row.addWidget(self.save_to_combo)
        btn_row.addWidget(self.btn_generate)
        layout.addLayout(btn_row)

        # Connect
        self.btn_add.clicked.connect(self.add_subject_row)
        self.btn_remove.clicked.connect(self.remove_selected_row)
        self.btn_generate.clicked.connect(self.generate_excel_template)

        self.setLayout(layout)

    def add_subject_row(self):
        row = self.table.rowCount()
        self.table.insertRow(row)
        self.table.setItem(row, 0, QTableWidgetItem(""))
        self.table.setItem(row, 1, QTableWidgetItem(""))
        self.table.setItem(row, 2, QTableWidgetItem(""))
        chk = QCheckBox()
        self.table.setCellWidget(row, 3, chk)

    def remove_selected_row(self):
        selected = self.table.selectionModel().selectedRows()
        for r in reversed(selected):
            self.table.removeRow(r.row())

    def generate_excel_template(self):
        class_name = self.class_input.text().strip()
        section_name = self.section_input.text().strip()
        rows = int(self.rows_spin.value())

        if not class_name or not section_name:
            QMessageBox.warning(self, "Missing Data", "Please enter Class and Section.")
            return
        # collect subjects
        subjects = []
        for r in range(self.table.rowCount()):
            item = self.table.item(r, 0)
            if not item or item.text().strip() == "":
                continue
            name = item.text().strip()
            th = self.table.item(r, 1).text().strip() if self.table.item(r, 1) else ""
            orl = self.table.item(r, 2).text().strip() if self.table.item(r, 2) else ""
            chk = self.table.cellWidget(r, 3)
            grade_only = chk.isChecked() if chk else False
            subjects.append((name, th, orl, grade_only))

        if not subjects:
            QMessageBox.warning(self, "No subjects", "Add at least one subject.")
            return

        # Build headers in the format main.py expects:
        headers = ["Name", "Roll", "Class", "Section"]
        for subj, th, orl, grade_only in subjects:
            if grade_only:
                headers.append(f"{subj}_Grade")
            else:
                headers.extend([
                    f"{subj}_TheoryTotal",
                    f"{subj}_OralTotal",
                    f"{subj}_TheoryObt",
                    f"{subj}_OralObt"
                ])
        headers.extend(["Total_Theory","Total_Oral","Obtained_Theory","Obtained_Oral","Total_Obtained","Max_Total","Percentage","Rank"])

        wb = Workbook()
        ws = wb.active
        ws.title = "Students"
        ws.append(headers)
        # Prefill rows
        for _ in range(rows):
            row_vals = ["", "", class_name, section_name]
            # pad with blanks for subject columns
            num_extra = len(headers) - 4
            row_vals.extend([""] * num_extra)
            ws.append(row_vals)
        # column widths
        from openpyxl.utils import get_column_letter
        for i in range(1, len(headers)+1):
            ws.column_dimensions[get_column_letter(i)].width = 14

        # Decide directory
        save_to = self.save_to_combo.currentText()
        if save_to == "input":
            dest_dir = INPUT_DIR
        else:
            dest_dir = TEMPLATES_DIR
        safe_mkdir(dest_dir)
        filename = f"students_TEMPLATE_{class_name}_{section_name}.xlsx"
        filepath = dest_dir / filename
        try:
            wb.save(filepath)
            QMessageBox.information(self, "Saved", f"Template saved to:\n{filepath}")
            # Refresh runner list if needed
            parent = self.parent()
            if parent and hasattr(parent, "runner_widget"):
                parent.runner_widget.refresh_input_list()
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to save file: {e}")

# -------------
# Runner Widget
# -------------
class RunnerWidget(QWidget):
    def __init__(self):
        super().__init__()
        self.proc = None            # for main.py
        self.builder_proc = None    # for gui_builder.py
        self.queue = None
        self.builder_queue = None
        self.poll_timer = None
        self.builder_poll_timer = None
        self.init_ui()
        # auto refresh input list periodically
        self.refresh_timer = QTimer()
        self.refresh_timer.timeout.connect(self.refresh_input_list)
        self.refresh_timer.start(2000)

    def init_ui(self):
        layout = QVBoxLayout()

        top = QHBoxLayout()
        top.addWidget(QLabel("Input file:"))
        self.input_combo = QComboBox()
        top.addWidget(self.input_combo)
        self.btn_browse = QPushButton("Browse...")
        self.btn_refresh = QPushButton("Refresh")
        top.addWidget(self.btn_browse)
        top.addWidget(self.btn_refresh)
        layout.addLayout(top)

        mid = QHBoxLayout()
        self.btn_run = QPushButton("▶ Run Generator (main.py)")
        self.btn_stop = QPushButton("⏹ Stop")
        self.btn_open_output = QPushButton("Open output folder")
        mid.addWidget(self.btn_run)
        mid.addWidget(self.btn_stop)
        mid.addWidget(self.btn_open_output)
        layout.addLayout(mid)

        # New row: launcher for gui_builder.py
        builder_row = QHBoxLayout()
        self.btn_launch_builder = QPushButton("Launch CSV Builder")
        self.btn_stop_builder = QPushButton("Stop Builder")
        builder_row.addWidget(self.btn_launch_builder)
        builder_row.addWidget(self.btn_stop_builder)
        layout.addLayout(builder_row)

        # log area
        layout.addWidget(QLabel("Log:"))
        self.log_area = QTextEdit()
        self.log_area.setReadOnly(True)
        layout.addWidget(self.log_area, stretch=1)

        # hook up
        self.btn_browse.clicked.connect(self.browse_input_file)
        self.btn_refresh.clicked.connect(self.refresh_input_list)
        self.btn_run.clicked.connect(self.run_main)
        self.btn_stop.clicked.connect(self.stop_main)
        self.btn_open_output.clicked.connect(self.open_output_folder)

        self.btn_launch_builder.clicked.connect(self.launch_builder)
        self.btn_stop_builder.clicked.connect(self.stop_builder)

        self.setLayout(layout)
        self.refresh_input_list()

    def append_log(self, text: str):
        self.log_area.append(text)
        # auto-scroll
        self.log_area.verticalScrollBar().setValue(self.log_area.verticalScrollBar().maximum())

    def refresh_input_list(self):
        # list files in input/
        files = sorted(list(INPUT_DIR.glob("students*.xlsx")) + list(INPUT_DIR.glob("students*.csv")) + list(INPUT_DIR.glob("students_TEMPLATE_*.xlsx")))
        names = [str(f.name) for f in files]
        current = self.input_combo.currentText()
        self.input_combo.clear()
        self.input_combo.addItems(names)
        # if previous selection still exists, keep it
        if current and current in names:
            self.input_combo.setCurrentText(current)

    def browse_input_file(self):
        fname, _ = QFileDialog.getOpenFileName(self, "Select input file", str(INPUT_DIR), "Excel Files (*.xlsx *.xls);;CSV Files (*.csv)")
        if fname:
            p = Path(fname)
            # copy to input folder if not there
            if p.parent != INPUT_DIR:
                dest = INPUT_DIR / p.name
                import shutil
                try:
                    shutil.copy(str(p), str(dest))
                except Exception as e:
                    QMessageBox.critical(self, "Error", f"Failed to copy file to input/: {e}")
                    return
                self.refresh_input_list()
                self.input_combo.setCurrentText(dest.name)
            else:
                self.refresh_input_list()
                self.input_combo.setCurrentText(p.name)

    def open_output_folder(self):
        outdir = BASE / "output"
        safe_mkdir(outdir)
        # open with system file manager
        if sys.platform == "win32":
            os.startfile(str(outdir))
        elif sys.platform == "darwin":
            subprocess.run(["open", str(outdir)])
        else:
            subprocess.run(["xdg-open", str(outdir)])

    # ------------------------
    # main.py runner
    # ------------------------
    def run_main(self):
        if self.proc:
            QMessageBox.information(self, "Already running", "Generator is already running.")
            return
        # ensure main.py exists
        main_py = BASE / "main.py"
        if not main_py.exists():
            QMessageBox.critical(self, "Missing main.py", f"main.py not found at: {main_py}")
            return
        cmd = f"{sys.executable} {shlex.quote(str(main_py))}"
        self.append_log(f"> {cmd}")
        try:
            self.proc = subprocess.Popen([sys.executable, str(main_py)], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, bufsize=1)
        except Exception as e:
            QMessageBox.critical(self, "Failed", f"Failed to start main.py: {e}")
            self.proc = None
            return

        # start threads to read stdout and stderr
        self.queue = Queue()
        def enqueue_output(pipe, source):
            try:
                for line in iter(pipe.readline, ''):
                    if not line:
                        break
                    self.queue.put((source, line.rstrip()))
            except Exception:
                pass
            finally:
                pipe.close()
        Thread(target=enqueue_output, args=(self.proc.stdout, "MAIN_OUT"), daemon=True).start()
        Thread(target=enqueue_output, args=(self.proc.stderr, "MAIN_ERR"), daemon=True).start()

        # polling timer to update GUI from queue
        self.poll_timer = QTimer()
        self.poll_timer.timeout.connect(self.poll_queue)
        self.poll_timer.start(200)
        self.append_log("main.py started...")

    def poll_queue(self):
        if not self.queue:
            return
        try:
            while True:
                src, line = self.queue.get_nowait()
                if src == "MAIN_OUT":
                    self.append_log(line)
                else:
                    self.append_log(f"[MAIN_ERR] {line}")
        except Empty:
            pass
        # check process end
        if self.proc and self.proc.poll() is not None:
            # drain remaining
            try:
                while True:
                    src, line = self.queue.get_nowait()
                    if src == "MAIN_OUT":
                        self.append_log(line)
                    else:
                        self.append_log(f"[MAIN_ERR] {line}")
            except Empty:
                pass
            self.append_log(f"main.py finished with exit code {self.proc.returncode}")
            self.proc = None
            if self.poll_timer:
                self.poll_timer.stop()

    def stop_main(self):
        if not self.proc:
            QMessageBox.information(self, "Not running", "Generator is not running.")
            return
        try:
            self.proc.terminate()
            self.append_log("Sent termination signal to main.py...")
        except Exception as e:
            QMessageBox.warning(self, "Error", f"Failed to terminate: {e}")

    # ------------------------
    # gui_builder.py launcher
    # ------------------------
    def launch_builder(self):
        if self.builder_proc:
            QMessageBox.information(self, "Builder running", "CSV Builder is already running.")
            return
        builder_py = BASE / "gui_builder.py"
        if not builder_py.exists():
            QMessageBox.critical(self, "Missing gui_builder.py", f"gui_builder.py not found at: {builder_py}")
            return
        cmd = f"{sys.executable} {shlex.quote(str(builder_py))}"
        self.append_log(f"> {cmd}  [LAUNCH BUILDER]")
        try:
            # Launch builder as subprocess
            self.builder_proc = subprocess.Popen([sys.executable, str(builder_py)], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, bufsize=1)
        except Exception as e:
            QMessageBox.critical(self, "Failed", f"Failed to start gui_builder.py: {e}")
            self.builder_proc = None
            return

        # start threads to read stdout and stderr for builder
        self.builder_queue = Queue()
        def enqueue_builder_output(pipe, source):
            try:
                for line in iter(pipe.readline, ''):
                    if not line:
                        break
                    self.builder_queue.put((source, line.rstrip()))
            except Exception:
                pass
            finally:
                pipe.close()
        Thread(target=enqueue_builder_output, args=(self.builder_proc.stdout, "BUILDER_OUT"), daemon=True).start()
        Thread(target=enqueue_builder_output, args=(self.builder_proc.stderr, "BUILDER_ERR"), daemon=True).start()

        # polling timer for builder
        self.builder_poll_timer = QTimer()
        self.builder_poll_timer.timeout.connect(self.poll_builder_queue)
        self.builder_poll_timer.start(200)
        self.append_log("gui_builder.py started...")

    def poll_builder_queue(self):
        if not self.builder_queue:
            return
        try:
            while True:
                src, line = self.builder_queue.get_nowait()
                if src == "BUILDER_OUT":
                    self.append_log(f"[BUILDER] {line}")
                else:
                    self.append_log(f"[BUILDER_ERR] {line}")
        except Empty:
            pass
        # check builder process end
        if self.builder_proc and self.builder_proc.poll() is not None:
            # drain remaining
            try:
                while True:
                    src, line = self.builder_queue.get_nowait()
                    if src == "BUILDER_OUT":
                        self.append_log(f"[BUILDER] {line}")
                    else:
                        self.append_log(f"[BUILDER_ERR] {line}")
            except Empty:
                pass
            self.append_log(f"gui_builder.py finished with exit code {self.builder_proc.returncode}")
            self.builder_proc = None
            if self.builder_poll_timer:
                self.builder_poll_timer.stop()
            # refresh the input list because builder may have created files
            self.refresh_input_list()

    def stop_builder(self):
        if not self.builder_proc:
            QMessageBox.information(self, "Not running", "CSV Builder is not running.")
            return
        try:
            self.builder_proc.terminate()
            self.append_log("Sent termination signal to gui_builder.py...")
        except Exception as e:
            QMessageBox.warning(self, "Error", f"Failed to terminate builder: {e}")

# -------------
# Main Window
# -------------
class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Student Result Manager")
        self.resize(1000, 700)
        self.init_ui()

    def init_ui(self):
        layout = QVBoxLayout()
        tabs = QTabWidget()
        self.template_widget = TemplateBuilderWidget()
        self.runner_widget = RunnerWidget()
        tabs.addTab(self.template_widget, "Template Builder")
        tabs.addTab(self.runner_widget, "Runner")
        # give runner access for refresh
        self.template_widget.parent_widget = self
        # set references
        layout.addWidget(tabs)
        self.setLayout(layout)

# -------------
# Entrypoint
# -------------
def main():
    app = QApplication(sys.argv)
    w = MainWindow()
    # attach runner ref on main window for template widget
    w.template_widget.parent().runner_widget = w.runner_widget
    w.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
