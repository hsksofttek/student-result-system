#!/usr/bin/env python3
"""
GUI Builder for Student Result Excel Templates (matches your original layout)

- Uses PyQt6 to accept Class, Section and subjects (with total marks or grade-only).
- Generates an Excel file in input/ with 60 prefilled rows.
- Columns match the original template: per-subject totals & obtained columns,
  then Total_Theory, Total_Oral, Obtained_Theory, Obtained_Oral, Total_Obtained,
  Max_Total, Percentage, Rank.
- For numeric subjects it fills subject total columns with provided totals (same for all students).
- For each student row it inserts formulas for totals and percentage.
"""

import sys
from pathlib import Path
from PyQt6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit,
    QPushButton, QTableWidget, QTableWidgetItem, QMessageBox, QHeaderView,
    QCheckBox, QAbstractItemView
)
from PyQt6.QtCore import Qt
from openpyxl import Workbook
from openpyxl.utils import get_column_letter


class ResultTemplateBuilder(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Result Template Builder")
        self.resize(900, 520)

        main_layout = QVBoxLayout()
        form_layout = QHBoxLayout()
        button_layout = QHBoxLayout()

        # Class and Section inputs
        self.class_input = QLineEdit()
        self.section_input = QLineEdit()
        form_layout.addWidget(QLabel("Class:"))
        form_layout.addWidget(self.class_input)
        form_layout.addWidget(QLabel("Section:"))
        form_layout.addWidget(self.section_input)

        # Table for subjects
        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["Subject Name", "Total Theory", "Total Oral", "Grade Only"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.verticalHeader().setVisible(False)

        # Buttons
        self.btn_add = QPushButton("➕ Add Subject")
        self.btn_remove = QPushButton("🗑 Remove Selected")
        self.btn_generate = QPushButton("💾 Generate Excel Template")
        self.btn_exit = QPushButton("🚪 Exit")

        self.btn_add.clicked.connect(self.add_subject_row)
        self.btn_remove.clicked.connect(self.remove_selected_row)
        self.btn_generate.clicked.connect(self.generate_excel)
        self.btn_exit.clicked.connect(self.close)

        button_layout.addWidget(self.btn_add)
        button_layout.addWidget(self.btn_remove)
        button_layout.addWidget(self.btn_generate)
        button_layout.addWidget(self.btn_exit)

        main_layout.addLayout(form_layout)
        main_layout.addWidget(self.table)
        main_layout.addLayout(button_layout)
        self.setLayout(main_layout)

    # ----------------------------
    # Table Management
    # ----------------------------
    def add_subject_row(self):
        row = self.table.rowCount()
        self.table.insertRow(row)
        self.table.setItem(row, 0, QTableWidgetItem(""))  # Subject name
        self.table.setItem(row, 1, QTableWidgetItem(""))  # Theory total
        self.table.setItem(row, 2, QTableWidgetItem(""))  # Oral total
        chk = QCheckBox()
        chk.setStyleSheet("margin-left:10px; margin-right:10px;")
        self.table.setCellWidget(row, 3, chk)

    def remove_selected_row(self):
        selected = self.table.selectionModel().selectedRows()
        for row in reversed(selected):
            self.table.removeRow(row.row())

    # ----------------------------
    # Excel Generation
    # ----------------------------
    def generate_excel(self):
        class_name = self.class_input.text().strip()
        section_name = self.section_input.text().strip()

        if not class_name:
            QMessageBox.warning(self, "Missing Data", "Please enter the Class name.")
            return
        if not section_name:
            QMessageBox.warning(self, "Missing Data", "Please enter the Section name.")
            return
        if self.table.rowCount() == 0:
            QMessageBox.warning(self, "No Subjects", "Please add at least one subject.")
            return

        # Collect subjects
        subjects = []
        for row in range(self.table.rowCount()):
            subj_item = self.table.item(row, 0)
            if not subj_item or subj_item.text().strip() == "":
                continue
            subj_name = subj_item.text().strip()
            th_total = self.table.item(row, 1).text().strip() if self.table.item(row, 1) else ""
            or_total = self.table.item(row, 2).text().strip() if self.table.item(row, 2) else ""
            chk = self.table.cellWidget(row, 3)
            grade_only = chk.isChecked() if chk else False
            # Try convert totals to int if possible, else keep blank string
            try:
                th_total_val = int(float(th_total)) if th_total != "" else ""
            except Exception:
                th_total_val = ""
            try:
                or_total_val = int(float(or_total)) if or_total != "" else ""
            except Exception:
                or_total_val = ""
            subjects.append((subj_name, th_total_val, or_total_val, grade_only))

        if not subjects:
            QMessageBox.warning(self, "Incomplete Data", "Please fill at least one subject name.")
            return

        # Build headers exactly like your original template, in same order:
        headers = ["Name", "Roll", "Class", "Section"]
        # Keep lists of column types to create formulas later
        theory_total_cols = []
        oral_total_cols = []
        theory_obt_cols = []
        oral_obt_cols = []
        # For grade-only subjects, we will add Subject_Grade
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

        # Add the final summary columns exactly
        # Order according to your supplied header: Total_Theory, Total_Oral, Obtained_Theory, Obtained_Oral, Total_Obtained, Max_Total, Percentage, Rank
        headers.extend([
            "Total_Theory",
            "Total_Oral",
            "Obtained_Theory",
            "Obtained_Oral",
            "Total_Obtained",
            "Max_Total",
            "Percentage",
            "Rank"
        ])

        # Create workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Students"

        # Write header row
        ws.append(headers)

        # Identify column indexes for the per-subject typed columns (will be used to build formulas).
        # We need to recompute the exact columns after appending header since openpyxl uses 1-based indexing.
        # Build arrays of column indices for theory_total, oral_total, theory_obt, oral_obt
        col_index = 1
        header_to_col = {}
        for h in headers:
            header_to_col[h] = col_index
            col_index += 1

        # For each subject record the column names we added (skip grade-only)
        # Recreate loop to find columns in order
        col_ptr = 1
        # Find starting position after Name,Roll,Class,Section
        col_ptr = 5  # 1-based column index where subjects start
        for subj, th, orl, grade_only in subjects:
            if grade_only:
                # one column
                col_ptr += 1
            else:
                # four columns
                theory_total_cols.append(col_ptr)      # subj_TheoryTotal
                oral_total_cols.append(col_ptr + 1)    # subj_OralTotal
                theory_obt_cols.append(col_ptr + 2)    # subj_TheoryObt
                oral_obt_cols.append(col_ptr + 3)      # subj_OralObt
                col_ptr += 4

        # Determine the column indices of final summary columns using header_to_col
        total_theory_col = header_to_col["Total_Theory"]
        total_oral_col = header_to_col["Total_Oral"]
        obtained_theory_col = header_to_col["Obtained_Theory"]
        obtained_oral_col = header_to_col["Obtained_Oral"]
        total_obt_col = header_to_col["Total_Obtained"]
        max_total_col = header_to_col["Max_Total"]
        percentage_col = header_to_col["Percentage"]
        rank_col = header_to_col["Rank"]

        # Now create 60 data rows (prefill class & section, and subject totals if provided)
        num_rows = 60
        start_data_row = 2  # header is row 1
        for r in range(start_data_row, start_data_row + num_rows):
            # Build empty row values for all headers (we will write formulas for summary later)
            row_vals = [""] * len(headers)
            # Set Class & Section in their columns
            row_vals[header_to_col["Class"] - 1] = class_name = self.class_input.text().strip()
            row_vals[header_to_col["Section"] - 1] = section_name = self.section_input.text().strip()

            # Fill per-subject totals (if provided) and leave obtained empty
            colpos = 5  # subject area starts at column 5 (1-based)
            for subj, th, orl, grade_only in subjects:
                if grade_only:
                    # leave grade cell blank
                    # row_vals[colpos - 1] = ""  # already blank
                    colpos += 1
                else:
                    # theory total
                    if th != "":
                        row_vals[colpos - 1] = th
                    # oral total
                    if orl != "":
                        row_vals[colpos] = orl
                    # theory obtained (leave blank)
                    # oral obtained (leave blank)
                    colpos += 4

            # Append row to sheet (values only; formulas will be set as cell formulas afterwards)
            ws.append(row_vals)

        # Now write formulas in the summary columns for each data row
        for r in range(start_data_row, start_data_row + num_rows):
            # build formula strings using column letters:
            # Total_Theory = SUM(theory_total columns for that row)
            if theory_total_cols:
                th_cells = [f"{get_column_letter(c)}{r}" for c in theory_total_cols]
                sum_th_expr = "=SUM(" + ",".join(th_cells) + ")"
                ws.cell(row=r, column=total_theory_col, value=sum_th_expr)
            else:
                ws.cell(row=r, column=total_theory_col, value=0)

            # Total_Oral
            if oral_total_cols:
                or_cells = [f"{get_column_letter(c)}{r}" for c in oral_total_cols]
                sum_or_expr = "=SUM(" + ",".join(or_cells) + ")"
                ws.cell(row=r, column=total_oral_col, value=sum_or_expr)
            else:
                ws.cell(row=r, column=total_oral_col, value=0)

            # Obtained_Theory = SUM of theory obtained columns
            if theory_obt_cols:
                obt_th_cells = [f"{get_column_letter(c)}{r}" for c in theory_obt_cols]
                sum_obt_th = "=SUM(" + ",".join(obt_th_cells) + ")"
                ws.cell(row=r, column=obtained_theory_col, value=sum_obt_th)
            else:
                ws.cell(row=r, column=obtained_theory_col, value=0)

            # Obtained_Oral
            if oral_obt_cols:
                obt_or_cells = [f"{get_column_letter(c)}{r}" for c in oral_obt_cols]
                sum_obt_or = "=SUM(" + ",".join(obt_or_cells) + ")"
                ws.cell(row=r, column=obtained_oral_col, value=sum_obt_or)
            else:
                ws.cell(row=r, column=obtained_oral_col, value=0)

            # Total_Obtained = Obtained_Theory + Obtained_Oral
            cell_obt_th = f"{get_column_letter(obtained_theory_col)}{r}"
            cell_obt_or = f"{get_column_letter(obtained_oral_col)}{r}"
            ws.cell(row=r, column=total_obt_col, value=f"=SUM({cell_obt_th},{cell_obt_or})")

            # Max_Total = Total_Theory + Total_Oral
            cell_tot_th = f"{get_column_letter(total_theory_col)}{r}"
            cell_tot_or = f"{get_column_letter(total_oral_col)}{r}"
            ws.cell(row=r, column=max_total_col, value=f"=SUM({cell_tot_th},{cell_tot_or})")

            # Percentage = IF(Max_Total=0,0,ROUND(Total_Obtained/Max_Total*100,2))
            cell_total_obt = f"{get_column_letter(total_obt_col)}{r}"
            cell_max_tot = f"{get_column_letter(max_total_col)}{r}"
            pct_formula = f"=IF({cell_max_tot}=0,0,ROUND(({cell_total_obt}/{cell_max_tot})*100,2))"
            pct_cell = ws.cell(row=r, column=percentage_col, value=pct_formula)
            pct_cell.number_format = "0.00"  # two decimals (number, not percent)

            # Leave Rank blank for now (main.py will compute and write)
            # ws.cell(row=r, column=rank_col, value="")

        # Optional: set a modest column width for better viewing
        for col_idx in range(1, len(headers) + 1):
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = 14

        # Ensure input folder
        input_dir = Path("input")
        input_dir.mkdir(exist_ok=True)
        filename = f"students_TEMPLATE_{class_name}_{section_name}.xlsx"
        filepath = input_dir / filename

        try:
            wb.save(filepath)
            QMessageBox.information(self, "Excel Generated", f"Template Excel saved as:\n{filepath}")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to write Excel file:\n{e}")


# ----------------------------
# App Entry
# ----------------------------
if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = ResultTemplateBuilder()
    window.show()
    sys.exit(app.exec())
