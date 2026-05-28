import sys
import pandas as pd
import pymysql

from sqlalchemy import create_engine

from PyQt5.QtWidgets import (
    QApplication,
    QWidget,
    QLabel,
    QPushButton,
    QFileDialog,
    QVBoxLayout,
    QLineEdit,
    QTextEdit,
    QMessageBox,
    QComboBox,
    QRadioButton,
    QButtonGroup,
)

# =========================================================
# MAIN WINDOW
# =========================================================

class ExcelImporter(QWidget):

    def __init__(self):
        super().__init__()

        self.setWindowTitle(
            "Excel to MySQL Importer"
        )

        self.resize(700, 700)

        self.excel_file = ""

        self.connection = None

        self.init_ui()

    # =====================================================
    # UI
    # =====================================================

    def init_ui(self):

        layout = QVBoxLayout()

        # =================================================
        # EXCEL FILE
        # =================================================

        self.file_label = QLabel(
            "No Excel file selected"
        )

        browse_btn = QPushButton(
            "Browse Excel File"
        )

        browse_btn.clicked.connect(
            self.browse_file
        )

        layout.addWidget(self.file_label)

        layout.addWidget(browse_btn)

        # =================================================
        # SHEET SELECTION
        # =================================================

        layout.addWidget(
            QLabel("Select Sheet")
        )

        self.sheet_combo = QComboBox()

        layout.addWidget(
            self.sheet_combo
        )

        # =================================================
        # MYSQL CONFIG
        # =================================================

        layout.addWidget(
            QLabel("Host")
        )

        self.host_input = QLineEdit(
            "127.0.0.1"
        )

        layout.addWidget(
            self.host_input
        )

        layout.addWidget(
            QLabel("Port")
        )

        self.port_input = QLineEdit(
            "3307"
        )

        layout.addWidget(
            self.port_input
        )

        layout.addWidget(
            QLabel("Database")
        )

        self.db_input = QLineEdit()

        layout.addWidget(
            self.db_input
        )

        layout.addWidget(
            QLabel("Username")
        )

        self.user_input = QLineEdit(
            "root"
        )

        layout.addWidget(
            self.user_input
        )

        layout.addWidget(
            QLabel("Password")
        )

        self.pass_input = QLineEdit()

        self.pass_input.setEchoMode(
            QLineEdit.Password
        )

        layout.addWidget(
            self.pass_input
        )

        # =================================================
        # CONNECT BUTTON
        # =================================================

        connect_btn = QPushButton(
            "Connect Database"
        )

        connect_btn.clicked.connect(
            self.connect_database
        )

        layout.addWidget(connect_btn)

        # =================================================
        # EXISTING TABLES
        # =================================================

        layout.addWidget(
            QLabel("Existing Tables")
        )

        self.table_combo = QComboBox()

        layout.addWidget(
            self.table_combo
        )

        # =================================================
        # NEW TABLE
        # =================================================

        layout.addWidget(
            QLabel("New Table Name")
        )

        self.new_table_input = QLineEdit()

        layout.addWidget(
            self.new_table_input
        )

        # =================================================
        # IMPORT MODE
        # =================================================

        layout.addWidget(
            QLabel("Import Mode")
        )

        self.new_table_radio = QRadioButton(
            "Create NEW temporary table"
        )

        self.new_table_radio.setChecked(True)

        self.existing_table_radio = QRadioButton(
            "Import into EXISTING table"
        )

        self.mode_group = QButtonGroup()

        self.mode_group.addButton(
            self.new_table_radio
        )

        self.mode_group.addButton(
            self.existing_table_radio
        )

        layout.addWidget(
            self.new_table_radio
        )

        layout.addWidget(
            self.existing_table_radio
        )

        # =================================================
        # TOGGLE EVENTS
        # =================================================

        self.new_table_radio.toggled.connect(
            self.toggle_import_mode
        )

        # =================================================
        # IMPORT BUTTON
        # =================================================

        import_btn = QPushButton(
            "Import Data"
        )

        import_btn.clicked.connect(
            self.import_data
        )

        layout.addWidget(import_btn)

        # =================================================
        # LOG WINDOW
        # =================================================

        layout.addWidget(
            QLabel("Logs")
        )

        self.log = QTextEdit()

        self.log.setReadOnly(True)

        layout.addWidget(self.log)

        self.setLayout(layout)

        # =================================================
        # SAFE DEFAULT
        # =================================================

        self.toggle_import_mode()

    # =====================================================
    # TOGGLE IMPORT MODE
    # =====================================================

    def toggle_import_mode(self):

        if self.new_table_radio.isChecked():

            self.new_table_input.setEnabled(True)

            self.table_combo.setEnabled(False)

        else:

            self.new_table_input.setEnabled(False)

            self.table_combo.setEnabled(True)

    # =====================================================
    # LOGGING
    # =====================================================

    def write_log(self, text):

        self.log.append(text)

    # =====================================================
    # BROWSE FILE
    # =====================================================

    def browse_file(self):

        file_name, _ = QFileDialog.getOpenFileName(

            self,

            "Select Excel File",

            "",

            "Excel Files (*.xlsx *.xls)"
        )

        if file_name:

            self.excel_file = file_name

            self.file_label.setText(
                file_name
            )

            try:

                excel = pd.ExcelFile(
                    file_name
                )

                self.sheet_combo.clear()

                self.sheet_combo.addItems(
                    excel.sheet_names
                )

                self.write_log(
                    "Excel file loaded successfully."
                )

            except Exception as e:

                QMessageBox.critical(

                    self,

                    "Excel Error",

                    str(e)
                )

    # =====================================================
    # CONNECT DATABASE
    # =====================================================

    def connect_database(self):

        try:

            self.connection = pymysql.connect(

                host=self.host_input.text(),

                port=int(
                    self.port_input.text()
                ),

                user=self.user_input.text(),

                password=self.pass_input.text(),

                database=self.db_input.text(),

                charset='utf8mb4'
            )

            self.write_log(
                "Database connected successfully."
            )

            cursor = self.connection.cursor()

            cursor.execute(
                "SHOW TABLES"
            )

            tables = cursor.fetchall()

            self.table_combo.clear()

            for table in tables:

                self.table_combo.addItem(
                    table[0]
                )

        except Exception as e:

            QMessageBox.critical(

                self,

                "Connection Error",

                str(e)
            )

    # =====================================================
    # IMPORT DATA
    # =====================================================

    def import_data(self):

        try:

            # =============================================
            # CHECK EXCEL
            # =============================================

            if not self.excel_file:

                QMessageBox.warning(

                    self,

                    "No Excel File",

                    "Please select an Excel file."
                )

                return

            # =============================================
            # CHECK DATABASE
            # =============================================

            if not self.connection:

                QMessageBox.warning(

                    self,

                    "No Database Connection",

                    "Please connect to database first."
                )

                return

            # =============================================
            # SHEET
            # =============================================

            sheet_name = (
                self.sheet_combo.currentText()
            )

            # =============================================
            # LOAD EXCEL
            # =============================================

            self.write_log(
                "Reading Excel sheet..."
            )

            df = pd.read_excel(

                self.excel_file,

                sheet_name=sheet_name
            )

            # =============================================
            # CLEAN COLUMN NAMES
            # =============================================

            df.columns = [

                str(col)
                .strip()
                .lower()
                .replace(" ", "_")

                for col in df.columns
            ]

            # =============================================
            # IMPORT MODE
            # =============================================

            if self.new_table_radio.isChecked():

                target_table = (

                    self.new_table_input
                    .text()
                    .strip()
                )

                if not target_table:

                    QMessageBox.warning(

                        self,

                        "Missing Table Name",

                        "Please enter a new table name."
                    )

                    return

                temp_table = (
                    "temp_" + target_table
                )

            else:

                target_table = (
                    self.table_combo.currentText()
                )

                if not target_table:

                    QMessageBox.warning(

                        self,

                        "No Table Selected",

                        "Please select an existing table."
                    )

                    return

                temp_table = target_table

            # =============================================
            # CONFIRMATION
            # =============================================

            reply = QMessageBox.question(

                self,

                "Confirm Import",

                f"You are about to import:\n\n"

                f"Excel File:\n"
                f"{self.excel_file}\n\n"

                f"Sheet:\n"
                f"{sheet_name}\n\n"

                f"Target Table:\n"
                f"{temp_table}\n\n"

                f"Rows:\n"
                f"{len(df)}\n\n"

                f"Continue?",

                QMessageBox.Yes |
                QMessageBox.No
            )

            if reply != QMessageBox.Yes:

                return

            # =============================================
            # SQLALCHEMY ENGINE
            # =============================================

            engine = create_engine(

                f"mysql+pymysql://"

                f"{self.user_input.text()}:"

                f"{self.pass_input.text()}@"

                f"{self.host_input.text()}:"

                f"{self.port_input.text()}/"

                f"{self.db_input.text()}"
            )

            # =============================================
            # CHECK IF TABLE EXISTS
            # =============================================

            cursor = self.connection.cursor()

            cursor.execute(

                f"SHOW TABLES LIKE '{temp_table}'"
            )

            exists = cursor.fetchone()

            if exists:

                reply = QMessageBox.question(

                    self,

                    "Table Exists",

                    f"Table '{temp_table}' already exists.\n\n"

                    f"Append data to existing table?",

                    QMessageBox.Yes |
                    QMessageBox.No
                )

                if reply != QMessageBox.Yes:

                    return

            # =============================================
            # IMPORT
            # =============================================

            self.write_log(
                f"Importing into: {temp_table}"
            )

            chunk_size = 100

            total_rows = len(df)

            inserted = 0

            for start in range(

                0,

                total_rows,

                chunk_size
            ):

                chunk = df.iloc[
                    start:start + chunk_size
                ]

                chunk.to_sql(

                    temp_table,

                    con=engine,

                    if_exists='append',

                    index=False
                )

                inserted += len(chunk)

                self.write_log(
                    f"{inserted} rows inserted..."
                )

            # =============================================
            # COMPLETE
            # =============================================

            self.write_log(
                "\nIMPORT COMPLETED."
            )

            self.write_log(
                f"Target table: {temp_table}"
            )

            QMessageBox.information(

                self,

                "Success",

                f"Import completed successfully.\n\n"

                f"Rows Imported: {inserted}\n"

                f"Table: {temp_table}"
            )

        except Exception as e:

            QMessageBox.critical(

                self,

                "Import Error",

                str(e)
            )

# =========================================================
# MAIN
# =========================================================

app = QApplication(sys.argv)

window = ExcelImporter()

window.show()

sys.exit(app.exec_())