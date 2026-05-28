# =========================================================
# Urdu Poetry Diagnostic GUI Tool v2
# File: diagnostic_gui_v2.py
# =========================================================

import sys
import os
import re
from datetime import datetime

import pandas as pd

from docx import Document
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
# MAIN WINDOW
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

        self.setWindowTitle("Urdu Poetry Diagnostic Tool v2")

        self.resize(1400, 850)

        # -------------------------------------------------
        # FILE SECTION
        # -------------------------------------------------

        self.file_label = QLabel("No DOCX file selected")

        self.select_button = QPushButton("Browse DOCX")

        self.select_button.clicked.connect(self.select_docx)

        file_layout = QHBoxLayout()

        file_layout.addWidget(self.select_button)

        file_layout.addWidget(self.file_label)

        # -------------------------------------------------
        # PARSING MODE
        # -------------------------------------------------

        mode_group = QGroupBox("Parsing Mode")

        self.auto_radio = QRadioButton("Auto Detect")

        self.ghazal_radio = QRadioButton("Ghazal Mode")

        self.nazam_radio = QRadioButton("Nazam Mode")

        self.mixed_radio = QRadioButton("Mixed Mode")

        self.auto_radio.setChecked(True)

        mode_layout = QHBoxLayout()

        mode_layout.addWidget(self.auto_radio)

        mode_layout.addWidget(self.ghazal_radio)

        mode_layout.addWidget(self.nazam_radio)

        mode_layout.addWidget(self.mixed_radio)

        mode_group.setLayout(mode_layout)

        # -------------------------------------------------
        # START BUTTON
        # -------------------------------------------------

        self.start_button = QPushButton("Start Diagnostic Analysis")

        self.start_button.clicked.connect(self.process_document)

        # -------------------------------------------------
        # PROGRESS BAR
        # -------------------------------------------------

        self.progress = QProgressBar()

        self.progress.setValue(0)

        # -------------------------------------------------
        # LIVE LOG
        # -------------------------------------------------

        self.log_box = QTextEdit()

        self.log_box.setReadOnly(True)

        # -------------------------------------------------
        # STATS
        # -------------------------------------------------

        self.stats_label = QLabel()

        self.stats_label.setAlignment(Qt.AlignmentFlag.AlignTop)

        self.stats_label.setMinimumWidth(250)

        # -------------------------------------------------
        # TABLE
        # -------------------------------------------------

        self.table = QTableWidget()

        self.table.setColumnCount(10)

        self.table.setHorizontalHeaderLabels([
            "Para",
            "Page",
            "Alignment",
            "Style",
            "Bold",
            "Italic",
            "TitleScore",
            "Separator",
            "BandBoundary",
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
    # SELECT DOCX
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
    # LOG FUNCTION
    # =====================================================

    def log(self, message):

        timestamp = datetime.now().strftime("%H:%M:%S")

        self.log_box.append(f"[{timestamp}] {message}")

        QApplication.processEvents()

    # =====================================================
    # TITLE HEURISTIC
    # =====================================================

    def calculate_title_score(
        self,
        text,
        alignment,
        style_name,
        is_bold
    ):

        score = 0

        if alignment == "CENTER":
            score += 3

        if "Heading" in style_name:
            score += 3

        if len(text) < 40:
            score += 2

        if is_bold:
            score += 1

        return score

    # =====================================================
    # SEPARATOR DETECTION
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
    # PROCESS DOCUMENT
    # =====================================================

    def process_document(self):

        if not self.docx_file:

            QMessageBox.warning(
                self,
                "Error",
                "Please select a DOCX file first."
            )

            return

        self.rows = []

        self.table.setRowCount(0)

        self.progress.setValue(0)

        self.log_box.clear()

        self.log("Loading document...")

        # -------------------------------------------------
        # LOAD DOCX
        # -------------------------------------------------

        try:

            doc = Document(self.docx_file)

        except Exception as e:

            QMessageBox.critical(
                self,
                "DOCX Error",
                str(e)
            )

            return

        total_paras = len(doc.paragraphs)

        self.log(f"Paragraphs found: {total_paras}")

        page_no = 1

        band_no = 1

        separator_count = 0

        title_candidates = 0

        # -------------------------------------------------
        # LOOP
        # -------------------------------------------------

        for idx, para in enumerate(doc.paragraphs, start=1):

            text = para.text.strip()

            if not text:
                continue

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
            # FORMAT
            # ---------------------------------------------

            is_bold = any(run.bold for run in para.runs)

            is_italic = any(run.italic for run in para.runs)

            # ---------------------------------------------
            # PAGE BREAK DETECTION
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
                is_bold
            )

            if title_score >= 5:
                title_candidates += 1

            # ---------------------------------------------
            # SEPARATOR
            # ---------------------------------------------

            separator = self.is_separator(text)

            if separator:

                separator_count += 1

                band_no += 1

            # ---------------------------------------------
            # BAND BOUNDARY
            # ---------------------------------------------

            band_boundary = ""

            if separator:
                band_boundary = "Separator"

            elif has_page_break:
                band_boundary = "PageBreak"

            # ---------------------------------------------
            # SAVE ROW
            # ---------------------------------------------

            row_data = {
                "Para": idx,
                "Page": page_no,
                "Alignment": alignment,
                "Style": style_name,
                "Bold": is_bold,
                "Italic": is_italic,
                "TitleScore": title_score,
                "Separator": separator,
                "BandBoundary": band_boundary,
                "Text": text
            }

            self.rows.append(row_data)

            # ---------------------------------------------
            # LOG
            # ---------------------------------------------

            self.log(
                f"Para {idx} | "
                f"Page {page_no} | "
                f"Score {title_score}"
            )

            # ---------------------------------------------
            # TABLE PREVIEW
            # ---------------------------------------------

            row_pos = self.table.rowCount()

            self.table.insertRow(row_pos)

            values = [
                idx,
                page_no,
                alignment,
                style_name,
                str(is_bold),
                str(is_italic),
                str(title_score),
                str(separator),
                band_boundary,
                text
            ]

            for col, val in enumerate(values):

                self.table.setItem(
                    row_pos,
                    col,
                    QTableWidgetItem(str(val))
                )

            # ---------------------------------------------
            # PROGRESS
            # ---------------------------------------------

            progress_value = int((idx / total_paras) * 100)

            self.progress.setValue(progress_value)

            QApplication.processEvents()

        # -------------------------------------------------
        # EXPORT
        # -------------------------------------------------

        self.export_excel()

        # -------------------------------------------------
        # STATS
        # -------------------------------------------------

        stats = f"""
        <b>Statistics</b><br><br>

        Total Paragraphs: {total_paras}<br>
        Processed Rows: {len(self.rows)}<br>
        Pages Detected: {page_no}<br>
        Band Count: {band_no}<br>
        Separators: {separator_count}<br>
        Title Candidates: {title_candidates}<br>
        """

        self.stats_label.setText(stats)

        self.log("Analysis completed.")

        QMessageBox.information(
            self,
            "Completed",
            "Diagnostic analysis completed successfully."
        )

    # =====================================================
    # EXPORT EXCEL
    # =====================================================

    def export_excel(self):

        if not self.rows:
            return

        os.makedirs("output", exist_ok=True)

        base_name = os.path.splitext(
            os.path.basename(self.docx_file)
        )[0]

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

        output_file = (
            f"output/{base_name}_{timestamp}.xlsx"
        )

        df = pd.DataFrame(self.rows)

        df.to_excel(output_file, index=False)

        self.log(f"Excel exported: {output_file}")

# =========================================================
# MAIN
# =========================================================

if __name__ == "__main__":

    app = QApplication(sys.argv)

    window = PoetryDiagnosticGUI()

    window.show()

    sys.exit(app.exec())