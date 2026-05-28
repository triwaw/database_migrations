# =========================================================
# Urdu Poetry Diagnostic GUI Tool v3
# Intelligent Structural Heuristic Engine
# =========================================================

import sys
import os
import re
from datetime import datetime

import pandas as pd

from docx import Document

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

from PyQt6.QtWidgets import (
    QApplication,
    QWidget,
    QFileDialog,
    QPushButton,
    QLabel,
    QTextEdit,
    QVBoxLayout,
    QHBoxLayout,
    QProgressBar,
    QTableWidget,
    QTableWidgetItem,
    QMessageBox,
    QRadioButton,
    QGroupBox,
    QHeaderView,
)

from PyQt6.QtCore import Qt


# =========================================================
# MAIN GUI
# =========================================================

class PoetryDiagnosticGUI(QWidget):

    def __init__(self):

        super().__init__()

        self.docx_file = ""

        self.rows = []

        self.init_ui()

    # =====================================================
    # UI
    # =====================================================

    def init_ui(self):

        self.setWindowTitle(
            "Urdu Poetry Diagnostic Tool v3"
        )

        self.resize(1600, 900)

        # -------------------------------------------------
        # FILE
        # -------------------------------------------------

        self.file_label = QLabel(
            "No DOCX file selected"
        )

        self.select_button = QPushButton(
            "Browse DOCX"
        )

        self.select_button.clicked.connect(
            self.select_docx
        )

        file_layout = QHBoxLayout()

        file_layout.addWidget(self.select_button)

        file_layout.addWidget(self.file_label)

        # -------------------------------------------------
        # MODE
        # -------------------------------------------------

        mode_group = QGroupBox(
            "Parsing Mode"
        )

        self.auto_radio = QRadioButton(
            "Auto Detect"
        )

        self.ghazal_radio = QRadioButton(
            "Ghazal Mode"
        )

        self.nazam_radio = QRadioButton(
            "Nazam Mode"
        )

        self.mixed_radio = QRadioButton(
            "Mixed Mode"
        )

        self.auto_radio.setChecked(True)

        mode_layout = QHBoxLayout()

        mode_layout.addWidget(self.auto_radio)

        mode_layout.addWidget(self.ghazal_radio)

        mode_layout.addWidget(self.nazam_radio)

        mode_layout.addWidget(self.mixed_radio)

        mode_group.setLayout(mode_layout)

        # -------------------------------------------------
        # BUTTON
        # -------------------------------------------------

        self.start_button = QPushButton(
            "Start Analysis"
        )

        self.start_button.clicked.connect(
            self.process_document
        )

        # -------------------------------------------------
        # PROGRESS
        # -------------------------------------------------

        self.progress = QProgressBar()

        # -------------------------------------------------
        # LOG
        # -------------------------------------------------

        self.log_box = QTextEdit()

        self.log_box.setReadOnly(True)

        # -------------------------------------------------
        # STATS
        # -------------------------------------------------

        self.stats_label = QLabel()

        self.stats_label.setAlignment(
            Qt.AlignmentFlag.AlignTop
        )

        self.stats_label.setMinimumWidth(250)

        # -------------------------------------------------
        # TABLE
        # -------------------------------------------------

        self.table = QTableWidget()

        self.table.setColumnCount(13)

        self.table.setHorizontalHeaderLabels([
            "Para",
            "Page",
            "Alignment",
            "Style",
            "TitleScore",
            "PrevBlank",
            "NextBlank",
            "PossibleTitle",
            "PossibleVerse",
            "Separator",
            "Boundary",
            "Classification",
            "Text"
        ])

        self.table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.ResizeToContents
        )

        # -------------------------------------------------
        # LAYOUTS
        # -------------------------------------------------

        top_layout = QVBoxLayout()

        top_layout.addLayout(file_layout)

        top_layout.addWidget(mode_group)

        top_layout.addWidget(self.start_button)

        top_layout.addWidget(self.progress)

        middle_layout = QHBoxLayout()

        middle_layout.addWidget(self.log_box, 3)

        middle_layout.addWidget(self.stats_label, 1)

        main_layout = QVBoxLayout()

        main_layout.addLayout(top_layout)

        main_layout.addLayout(middle_layout)

        main_layout.addWidget(self.table)

        self.setLayout(main_layout)

    # =====================================================
    # LOG
    # =====================================================

    def log(self, message):

        timestamp = datetime.now().strftime(
            "%H:%M:%S"
        )

        self.log_box.append(
            f"[{timestamp}] {message}"
        )

        QApplication.processEvents()

    # =====================================================
    # FILE SELECT
    # =====================================================

    def select_docx(self):

        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Select DOCX File",
            "",
            "Word Files (*.docx)"
        )

        if file_path:

            self.docx_file = file_path

            self.file_label.setText(file_path)

            self.log("DOCX selected.")

    # =====================================================
    # TITLE SCORE
    # =====================================================

    def calculate_title_score(
        self,
        text,
        alignment,
        style_name,
        prev_blank,
        next_blank
    ):

        score = 0

        # ---------------------------------------------
        # CENTER
        # ---------------------------------------------

        if alignment == "CENTER":

            score += 2

        # ---------------------------------------------
        # HEADING
        # ---------------------------------------------

        if "Heading" in style_name:

            score += 4

        # ---------------------------------------------
        # SHORT LINE
        # ---------------------------------------------

        if len(text) < 30:

            score += 2

        # ---------------------------------------------
        # BLANK CONTEXT
        # ---------------------------------------------

        if prev_blank:

            score += 2

        if next_blank:

            score += 2

        # ---------------------------------------------
        # VERY LONG LINE PENALTY
        # ---------------------------------------------

        if len(text) > 80:

            score -= 3

        return score

    # =====================================================
    # SEPARATOR
    # =====================================================

    def is_separator(self, text):

        patterns = [
            r"^\*+$",
            r"^[۔\.]+$",
            r"^[-=]+$"
        ]

        for p in patterns:

            if re.match(p, text):

                return True

        return False

    # =====================================================
    # CLASSIFICATION
    # =====================================================

    def classify_row(
        self,
        title_score,
        separator
    ):

        if separator:

            return "Separator"

        if title_score >= 6:

            return "PossibleTitle"

        return "Verse"

    # =====================================================
    # PROCESS DOCUMENT
    # =====================================================

    def process_document(self):

        if not self.docx_file:

            QMessageBox.warning(
                self,
                "Error",
                "Select DOCX file first."
            )

            return

        self.rows = []

        self.table.setRowCount(0)

        self.log_box.clear()

        self.progress.setValue(0)

        self.log("Loading document...")

        try:

            doc = Document(self.docx_file)

        except Exception as e:

            QMessageBox.critical(
                self,
                "DOCX Error",
                str(e)
            )

            return

        paragraphs = doc.paragraphs

        total = len(paragraphs)

        page_no = 1

        separator_count = 0

        title_count = 0

        # -------------------------------------------------
        # LOOP
        # -------------------------------------------------

        for idx, para in enumerate(paragraphs):

            text = para.text.strip()

            if not text:
                continue

            # ---------------------------------------------
            # BLANK CONTEXT
            # ---------------------------------------------

            prev_blank = False

            next_blank = False

            if idx > 0:

                prev_blank = (
                    paragraphs[idx - 1]
                    .text.strip() == ""
                )

            if idx < total - 1:

                next_blank = (
                    paragraphs[idx + 1]
                    .text.strip() == ""
                )

            # ---------------------------------------------
            # ALIGNMENT
            # ---------------------------------------------

            alignment = "LEFT"

            if para.alignment is not None:

                if int(para.alignment) == 1:

                    alignment = "CENTER"

                elif int(para.alignment) == 2:

                    alignment = "RIGHT"

            # ---------------------------------------------
            # STYLE
            # ---------------------------------------------

            style_name = para.style.name

            # ---------------------------------------------
            # PAGE BREAK
            # ---------------------------------------------

            has_page_break = False

            for run in para.runs:

                xml = run._element.xml

                if "lastRenderedPageBreak" in xml:

                    has_page_break = True

                    page_no += 1

            # ---------------------------------------------
            # TITLE SCORE
            # ---------------------------------------------

            title_score = self.calculate_title_score(
                text,
                alignment,
                style_name,
                prev_blank,
                next_blank
            )

            # ---------------------------------------------
            # SEPARATOR
            # ---------------------------------------------

            separator = self.is_separator(text)

            # ---------------------------------------------
            # CLASSIFICATION
            # ---------------------------------------------

            classification = self.classify_row(
                title_score,
                separator
            )

            if classification == "PossibleTitle":

                title_count += 1

            if separator:

                separator_count += 1

            # ---------------------------------------------
            # BOUNDARY
            # ---------------------------------------------

            boundary = ""

            if separator:

                boundary = "BandSeparator"

            if has_page_break:

                boundary = "PageBreak"

            # ---------------------------------------------
            # SAVE
            # ---------------------------------------------

            row = {
                "Para": idx + 1,
                "Page": page_no,
                "Alignment": alignment,
                "Style": style_name,
                "TitleScore": title_score,
                "PrevBlank": prev_blank,
                "NextBlank": next_blank,
                "PossibleTitle":
                    classification == "PossibleTitle",
                "PossibleVerse":
                    classification == "Verse",
                "Separator": separator,
                "Boundary": boundary,
                "Classification": classification,
                "Text": text
            }

            self.rows.append(row)

            # ---------------------------------------------
            # TABLE
            # ---------------------------------------------

            row_pos = self.table.rowCount()

            self.table.insertRow(row_pos)

            values = [
                row["Para"],
                row["Page"],
                row["Alignment"],
                row["Style"],
                row["TitleScore"],
                row["PrevBlank"],
                row["NextBlank"],
                row["PossibleTitle"],
                row["PossibleVerse"],
                row["Separator"],
                row["Boundary"],
                row["Classification"],
                row["Text"]
            ]

            for col, val in enumerate(values):

                self.table.setItem(
                    row_pos,
                    col,
                    QTableWidgetItem(str(val))
                )

            # ---------------------------------------------
            # LOG
            # ---------------------------------------------

            self.log(
                f"Para {idx+1} | "
                f"{classification}"
            )

            # ---------------------------------------------
            # PROGRESS
            # ---------------------------------------------

            progress = int(
                ((idx + 1) / total) * 100
            )

            self.progress.setValue(progress)

            QApplication.processEvents()

        # -------------------------------------------------
        # EXPORT
        # -------------------------------------------------

        output_file = self.export_excel()

        # -------------------------------------------------
        # STATS
        # -------------------------------------------------

        stats = f"""
        <b>Statistics</b><br><br>

        Total Paragraphs: {total}<br>
        Processed Rows: {len(self.rows)}<br>
        Pages: {page_no}<br>
        Possible Titles: {title_count}<br>
        Separators: {separator_count}<br>
        """

        self.stats_label.setText(stats)

        self.log("Analysis completed.")

        QMessageBox.information(
            self,
            "Completed",
            f"Excel exported:\n\n{output_file}"
        )

    # =====================================================
    # EXPORT EXCEL
    # =====================================================

    def export_excel(self):

        os.makedirs("output", exist_ok=True)

        base_name = os.path.splitext(
            os.path.basename(self.docx_file)
        )[0]

        timestamp = datetime.now().strftime(
            "%Y%m%d_%H%M%S"
        )

        output_file = (
            f"output/"
            f"{base_name}_{timestamp}.xlsx"
        )

        df = pd.DataFrame(self.rows)

        df.to_excel(output_file, index=False)

        # -------------------------------------------------
        # COLORIZE
        # -------------------------------------------------

        wb = load_workbook(output_file)

        ws = wb.active

        blue_fill = PatternFill(
            start_color="ADD8E6",
            end_color="ADD8E6",
            fill_type="solid"
        )

        yellow_fill = PatternFill(
            start_color="FFFF99",
            end_color="FFFF99",
            fill_type="solid"
        )

        green_fill = PatternFill(
            start_color="90EE90",
            end_color="90EE90",
            fill_type="solid"
        )

        # ---------------------------------------------
        # ROW COLORS
        # ---------------------------------------------

        for row in range(2, ws.max_row + 1):

            classification = ws.cell(
                row,
                12
            ).value

            boundary = ws.cell(
                row,
                11
            ).value

            fill = None

            if classification == "PossibleTitle":

                fill = blue_fill

            elif classification == "Separator":

                fill = yellow_fill

            elif boundary == "PageBreak":

                fill = green_fill

            if fill:

                for col in range(
                    1,
                    ws.max_column + 1
                ):

                    ws.cell(
                        row,
                        col
                    ).fill = fill

        wb.save(output_file)

        self.log(
            f"Excel exported: {output_file}"
        )

        return output_file


# =========================================================
# MAIN
# =========================================================

if __name__ == "__main__":

    app = QApplication(sys.argv)

    window = PoetryDiagnosticGUI()

    window.show()

    sys.exit(app.exec())