import sys
import pymysql

from PyQt5.QtWidgets import (
    QApplication,
    QWidget,
    QLabel,
    QPushButton,
    QFileDialog,
    QVBoxLayout,
    QHBoxLayout,
    QMessageBox,
    QListWidget,
    QListWidgetItem,
    QLineEdit,
    QGridLayout
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


# =========================================================
# MAIN WINDOW
# =========================================================

class MySQLToExcelTemplate(QWidget):

    def __init__(self):

        super().__init__()

        self.setWindowTitle(
            "MySQL Database → Excel Template Generator"
        )

        self.setGeometry(
            200,
            100,
            750,
            650
        )

        self.conn = None

        self.init_ui()

    # =====================================================
    # UI
    # =====================================================

    def init_ui(self):

        layout = QVBoxLayout()

        # =================================================
        # DATABASE CONFIG
        # =================================================

        grid = QGridLayout()

        # HOST

        self.host_input = QLineEdit(
            "127.0.0.1"
        )

        grid.addWidget(
            QLabel("Host"),
            0,
            0
        )

        grid.addWidget(
            self.host_input,
            0,
            1
        )

        # PORT

        self.port_input = QLineEdit(
            "3307"
        )

        grid.addWidget(
            QLabel("Port"),
            1,
            0
        )

        grid.addWidget(
            self.port_input,
            1,
            1
        )

        # USER

        self.user_input = QLineEdit(
            "root"
        )

        grid.addWidget(
            QLabel("User"),
            2,
            0
        )

        grid.addWidget(
            self.user_input,
            2,
            1
        )

        # PASSWORD

        self.password_input = QLineEdit()

        self.password_input.setEchoMode(
            QLineEdit.Password
        )

        grid.addWidget(
            QLabel("Password"),
            3,
            0
        )

        grid.addWidget(
            self.password_input,
            3,
            1
        )

        # DATABASE

        self.database_input = QLineEdit()

        grid.addWidget(
            QLabel("Database"),
            4,
            0
        )

        grid.addWidget(
            self.database_input,
            4,
            1
        )

        layout.addLayout(grid)

        # =================================================
        # BUTTONS
        # =================================================

        button_layout = QHBoxLayout()

        self.connect_btn = QPushButton(
            "Connect Database"
        )

        self.connect_btn.clicked.connect(
            self.connect_database
        )

        self.export_btn = QPushButton(
            "Generate Excel Template"
        )

        self.export_btn.clicked.connect(
            self.generate_excel
        )

        self.export_btn.setEnabled(False)

        button_layout.addWidget(
            self.connect_btn
        )

        button_layout.addWidget(
            self.export_btn
        )

        layout.addLayout(button_layout)

        # =================================================
        # TABLE LIST
        # =================================================

        layout.addWidget(
            QLabel("Database Tables")
        )

        self.table_list = QListWidget()

        self.table_list.setSelectionMode(
            QListWidget.MultiSelection
        )

        layout.addWidget(
            self.table_list
        )

        self.setLayout(layout)

    # =====================================================
    # CONNECT DATABASE
    # =====================================================

    def connect_database(self):

        try:

            self.conn = pymysql.connect(

                host=self.host_input.text().strip(),

                port=int(
                    self.port_input.text().strip()
                ),

                user=self.user_input.text().strip(),

                password=self.password_input.text(),

                database=self.database_input.text().strip(),

                charset='utf8mb4'
            )

            cursor = self.conn.cursor()

            cursor.execute(
                "SHOW TABLES"
            )

            tables = cursor.fetchall()

            self.table_list.clear()

            for table in tables:

                item = QListWidgetItem(
                    table[0]
                )

                item.setSelected(True)

                self.table_list.addItem(
                    item
                )

            QMessageBox.information(

                self,

                "Connection Success",

                f"Connected Successfully.\n\n"

                f"Database: "
                f"{self.database_input.text()}\n"

                f"Tables Found: "
                f"{len(tables)}"
            )

            self.export_btn.setEnabled(True)

        except Exception as e:

            QMessageBox.critical(

                self,

                "Connection Error",

                str(e)
            )

    # =====================================================
    # GENERATE EXCEL TEMPLATE
    # =====================================================

    def generate_excel(self):

        selected_tables = []

        for item in self.table_list.selectedItems():

            selected_tables.append(
                item.text()
            )

        if not selected_tables:

            QMessageBox.warning(

                self,

                "No Tables Selected",

                "Please select at least one table."
            )

            return

        # =================================================
        # SAVE FILE
        # =================================================

        save_path, _ = QFileDialog.getSaveFileName(

            self,

            "Save Excel Template",

            "database_template.xlsx",

            "Excel Files (*.xlsx)"
        )

        if not save_path:

            return

        try:

            wb = Workbook()

            # Remove default sheet

            default_sheet = wb.active

            wb.remove(default_sheet)

            cursor = self.conn.cursor()

            # =============================================
            # PROCESS TABLES
            # =============================================

            for table_name in selected_tables:

                # Create sheet

                ws = wb.create_sheet(
                    title=table_name[:31]
                )

                # =========================================
                # GET COLUMN DETAILS
                # =========================================

                cursor.execute(

                    f"DESCRIBE `{table_name}`"
                )

                columns = cursor.fetchall()

                # =========================================
                # STYLES
                # =========================================

                header_fill = PatternFill(

                    start_color="D9EAF7",

                    end_color="D9EAF7",

                    fill_type="solid"
                )

                meta_fill = PatternFill(

                    start_color="F2F2F2",

                    end_color="F2F2F2",

                    fill_type="solid"
                )

                # =========================================
                # WRITE COLUMN HEADERS
                # =========================================

                for col_num, column in enumerate(
                    columns,
                    start=1
                ):

                    column_name = column[0]

                    data_type = column[1]

                    extra = column[5]

                    # =====================================
                    # ROW 1 → COLUMN NAMES
                    # =====================================

                    cell = ws.cell(
                        row=1,
                        column=col_num
                    )

                    cell.value = column_name

                    cell.font = Font(
                        bold=True
                    )

                    cell.fill = header_fill

                    # =====================================
                    # ROW 2 → DATA TYPES
                    # =====================================

                    type_cell = ws.cell(
                        row=2,
                        column=col_num
                    )

                    type_cell.value = data_type

                    type_cell.fill = meta_fill

                    # =====================================
                    # ROW 3 → SAMPLE VALUES
                    # =====================================

                    sample_cell = ws.cell(
                        row=3,
                        column=col_num
                    )

                    dtype = data_type.lower()

                    # Sample data generation

                    if "int" in dtype:

                        sample_cell.value = 123

                    elif "date" in dtype:

                        sample_cell.value = "2026-01-01"

                    elif "time" in dtype:

                        sample_cell.value = "12:00:00"

                    elif "text" in dtype:

                        sample_cell.value = "sample text"

                    else:

                        sample_cell.value = "sample"

                    # =====================================
                    # AUTO_INCREMENT HIGHLIGHT
                    # =====================================

                    if "auto_increment" in extra.lower():

                        for row in range(1, 4):

                            ws.cell(
                                row=row,
                                column=col_num
                            ).fill = PatternFill(

                                start_color="FFD9D9",

                                end_color="FFD9D9",

                                fill_type="solid"
                            )

                    # =====================================
                    # AUTO WIDTH
                    # =====================================

                    width = max(
                        len(column_name) + 5,
                        20
                    )

                    column_letter = chr(
                        64 + col_num
                    )

                    ws.column_dimensions[
                        column_letter
                    ].width = width

                # =========================================
                # FREEZE TOP ROWS
                # =========================================

                ws.freeze_panes = "A4"

            # =============================================
            # SAVE FILE
            # =============================================

            wb.save(save_path)

            QMessageBox.information(

                self,

                "Success",

                f"Excel template created successfully.\n\n"

                f"{save_path}"
            )

        except Exception as e:

            QMessageBox.critical(

                self,

                "Export Error",

                str(e)
            )


# =========================================================
# MAIN
# =========================================================

if __name__ == "__main__":

    app = QApplication(sys.argv)

    window = MySQLToExcelTemplate()

    window.show()

    sys.exit(app.exec_())