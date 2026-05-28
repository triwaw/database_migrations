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

from PyQt5.QtCore import Qt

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
            850,
            700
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

        self.host_input = QLineEdit(
            "127.0.0.1"
        )

        grid.addWidget(QLabel("Host"), 0, 0)
        grid.addWidget(self.host_input, 0, 1)

        self.port_input = QLineEdit(
            "3307"
        )

        grid.addWidget(QLabel("Port"), 1, 0)
        grid.addWidget(self.port_input, 1, 1)

        self.user_input = QLineEdit(
            "root"
        )

        grid.addWidget(QLabel("User"), 2, 0)
        grid.addWidget(self.user_input, 2, 1)

        self.password_input = QLineEdit()

        self.password_input.setEchoMode(
            QLineEdit.Password
        )

        grid.addWidget(QLabel("Password"), 3, 0)
        grid.addWidget(self.password_input, 3, 1)

        self.database_input = QLineEdit()

        grid.addWidget(QLabel("Database"), 4, 0)
        grid.addWidget(self.database_input, 4, 1)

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
        # TABLE CONTROL BUTTONS
        # =================================================

        table_control_layout = QHBoxLayout()

        self.select_all_btn = QPushButton(
            "Select All Tables"
        )

        self.select_all_btn.clicked.connect(
            self.select_all_tables
        )

        self.unselect_all_btn = QPushButton(
            "Unselect All Tables"
        )

        self.unselect_all_btn.clicked.connect(
            self.unselect_all_tables
        )

        table_control_layout.addWidget(
            self.select_all_btn
        )

        table_control_layout.addWidget(
            self.unselect_all_btn
        )

        layout.addLayout(table_control_layout)

        # =================================================
        # TABLE LIST
        # =================================================

        layout.addWidget(
            QLabel("Database Tables")
        )

        self.table_list = QListWidget()

        layout.addWidget(
            self.table_list
        )

        self.setLayout(layout)

    # =====================================================
    # SELECT ALL TABLES
    # =====================================================

    def select_all_tables(self):

        for index in range(self.table_list.count()):

            item = self.table_list.item(index)

            item.setCheckState(Qt.Checked)

    # =====================================================
    # UNSELECT ALL TABLES
    # =====================================================

    def unselect_all_tables(self):

        for index in range(self.table_list.count()):

            item = self.table_list.item(index)

            item.setCheckState(Qt.Unchecked)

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

                item.setFlags(
                    item.flags() | Qt.ItemIsUserCheckable
                )

                item.setCheckState(
                    Qt.Checked
                )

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

        for index in range(self.table_list.count()):

            item = self.table_list.item(index)

            if item.checkState() == Qt.Checked:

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

            default_sheet = wb.active

            wb.remove(default_sheet)

            cursor = self.conn.cursor()

            for table_name in selected_tables:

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
                # GET FOREIGN KEYS
                # =========================================

                cursor.execute(f'''

                    SELECT COLUMN_NAME
                    FROM INFORMATION_SCHEMA.KEY_COLUMN_USAGE
                    WHERE TABLE_SCHEMA = DATABASE()
                    AND TABLE_NAME = '{table_name}'
                    AND REFERENCED_TABLE_NAME IS NOT NULL

                ''')

                foreign_keys = [
                    row[0]
                    for row in cursor.fetchall()
                ]

                # =========================================
                # COLORS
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

                primary_fill = PatternFill(
                    start_color="FFD9D9",
                    end_color="FFD9D9",
                    fill_type="solid"
                )

                foreign_fill = PatternFill(
                    start_color="E2F0D9",
                    end_color="E2F0D9",
                    fill_type="solid"
                )

                # =========================================
                # WRITE HEADERS
                # =========================================

                for col_num, column in enumerate(
                    columns,
                    start=1
                ):

                    column_name = column[0]
                    data_type = column[1]
                    key_type = column[3]
                    extra = column[5]

                    # =====================================
                    # ROW 1 - COLUMN NAME
                    # =====================================

                    cell = ws.cell(
                        row=1,
                        column=col_num
                    )

                    cell.value = column_name
                    cell.font = Font(bold=True)
                    cell.fill = header_fill

                    # =====================================
                    # ROW 2 - DATA TYPE
                    # =====================================

                    type_cell = ws.cell(
                        row=2,
                        column=col_num
                    )

                    type_cell.value = data_type
                    type_cell.fill = meta_fill

                    # =====================================
                    # ROW 3 - SAMPLE VALUE
                    # =====================================

                    sample_cell = ws.cell(
                        row=3,
                        column=col_num
                    )

                    dtype = data_type.lower()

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
                    # PRIMARY KEY COLOR
                    # =====================================

                    if (
                        key_type == 'PRI'
                        or
                        "auto_increment" in extra.lower()
                    ):

                        for row in range(1, 4):

                            ws.cell(
                                row=row,
                                column=col_num
                            ).fill = primary_fill

                    # =====================================
                    # FOREIGN KEY COLOR
                    # =====================================

                    elif column_name in foreign_keys:

                        for row in range(1, 4):

                            ws.cell(
                                row=row,
                                column=col_num
                            ).fill = foreign_fill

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

                ws.freeze_panes = "A4"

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
