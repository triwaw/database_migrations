import sys
import pandas as pd
import pymysql


from PyQt5.QtWidgets import QSpinBox


from sqlalchemy import create_engine



from PyQt5.QtWidgets import (
    QApplication,
    QButtonGroup,
    QComboBox,
    QDialog,
    QFileDialog,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QPushButton, 
    QRadioButton,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
    QVBoxLayout,
    QWidget,


)

# =========================================================
# COPYABLE ERROR WINDOW
# =========================================================

class ErrorDialog(QDialog):

    def __init__(self, error_text):
        super().__init__()

        self.setWindowTitle("Import Error Details")

        self.resize(900, 600)

        layout = QVBoxLayout()

        self.error_box = QPlainTextEdit()

        self.error_box.setPlainText(error_text)

        self.error_box.setReadOnly(False)

        layout.addWidget(self.error_box)

        close_btn = QPushButton("Close")

        close_btn.clicked.connect(self.close)

        layout.addWidget(close_btn)

        self.setLayout(layout)
        
        
# =========================================================
# MAIN WINDOW
# =========================================================

class ExcelImporter(QWidget):

    def __init__(self):

        super().__init__()

        self.setWindowTitle(
            "Urdu Poetry ETL System"
        )

        self.resize(1000, 850)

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
        # MYSQL CONFIGURATION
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
        # START ROW
        # =================================================

        layout.addWidget(
            QLabel("Start Import From Excel Row")
        )

        self.start_row_input = QSpinBox()

        self.start_row_input.setMinimum(1)

        self.start_row_input.setValue(4)

        layout.addWidget(
            self.start_row_input
        )


        # =================================================
        # PREVIEW BUTTON
        # =================================================

        preview_btn = QPushButton(
            "Preview Data"
        )

        preview_btn.clicked.connect(
            self.preview_data
        )

        layout.addWidget(preview_btn)

        # =================================================
        # DATA PREVIEW TABLE
        # =================================================

        layout.addWidget(
            QLabel("Data Preview")
        )

        self.preview_table = QTableWidget()

        layout.addWidget(
            self.preview_table
        )

        # =================================================
        # VALIDATION SUMMARY
        # =================================================

        layout.addWidget(
            QLabel("Validation Summary")
        )

        self.validation_log = QTextEdit()

        self.validation_log.setReadOnly(True)

        layout.addWidget(
            self.validation_log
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
    # VALIDATION LOGGING
    # =====================================================

    def write_validation(self, text):

        self.validation_log.append(text)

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

                QMessageBox.QPlainTextEdit(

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
    # PREVIEW DATA
    # =====================================================

    def preview_data(self):

        try:

            # ---------------------------------------------
            # CHECK EXCEL
            # ---------------------------------------------

            if not self.excel_file:

                QMessageBox.warning(

                    self,

                    "No Excel File",

                    "Please select an Excel file first."
                )

                return

            # ---------------------------------------------
            # LOAD SHEET
            # ---------------------------------------------

            sheet_name = (
                self.sheet_combo.currentText()
            )

            start_row = self.start_row_input.value() - 1

            df = pd.read_excel(
                self.excel_file,
                sheet_name=sheet_name,
                skiprows=start_row - 1
            )

            # ---------------------------------------------
            # CLEAN COLUMN NAMES
            # ---------------------------------------------

            df.columns = [

                str(col)
                .strip()
                .lower()
                .replace(" ", "_")

                for col in df.columns
            ]

            # ---------------------------------------------
            # PREVIEW LIMIT
            # ---------------------------------------------

            preview_df = df.head(20)

            # ---------------------------------------------
            # TABLE SIZE
            # ---------------------------------------------

            self.preview_table.setRowCount(
                len(preview_df)
            )

            self.preview_table.setColumnCount(
                len(preview_df.columns)
            )

            # ---------------------------------------------
            # HEADERS
            # ---------------------------------------------

            self.preview_table.setHorizontalHeaderLabels(

                preview_df.columns
            )

            # ---------------------------------------------
            # LOAD DATA
            # ---------------------------------------------

            for row in range(len(preview_df)):

                for col in range(
                    len(preview_df.columns)
                ):

                    value = str(

                        preview_df.iloc[
                            row,
                            col
                        ]
                    )

                    item = QTableWidgetItem(value)

                    self.preview_table.setItem(

                        row,

                        col,

                        item
                    )

            # ---------------------------------------------
            # AUTO RESIZE COLUMNS
            # ---------------------------------------------

            self.preview_table.resizeColumnsToContents()

            # ---------------------------------------------
            # VALIDATION
            # ---------------------------------------------

            self.validation_log.clear()

            self.write_validation(
                f"Total Rows: {len(df)}"
            )

            self.write_validation(
                f"Total Columns: {len(df.columns)}"
            )

            # ---------------------------------------------
            # COLUMN LIST
            # ---------------------------------------------

            self.write_validation(
                "\nDetected Columns:"
            )

            for col in df.columns:

                self.write_validation(
                    f"• {col}"
                )

            # ---------------------------------------------
            # NULL CHECK
            # ---------------------------------------------

            null_counts = df.isnull().sum()

            self.write_validation(
                "\nNULL ANALYSIS:"
            )

            for col, count in null_counts.items():

                if count > 0:

                    self.write_validation(

                        f"{col} → {count} NULL values"
                    )

            # ---------------------------------------------
            # DUPLICATE ROWS
            # ---------------------------------------------

            duplicates = df.duplicated().sum()

            self.write_validation(

                f"\nDuplicate Rows: {duplicates}"
            )

            # ---------------------------------------------
            # EMPTY ROWS
            # ---------------------------------------------

            empty_rows = (

                df.isnull()
                .all(axis=1)
                .sum()
            )

            self.write_validation(

                f"Completely Empty Rows: "
                f"{empty_rows}"
            )

            # ---------------------------------------------
            # DUPLICATE COLUMNS
            # ---------------------------------------------

            duplicate_columns = (

                df.columns[
                    df.columns.duplicated()
                ]
                .tolist()
            )

            if duplicate_columns:

                self.write_validation(
                    "\nDuplicate Columns Found:"
                )

                for col in duplicate_columns:

                    self.write_validation(
                        f"• {col}"
                    )

            # ---------------------------------------------
            # SUCCESS
            # ---------------------------------------------

            self.write_validation(
                "\nPreview completed successfully."
            )

            self.write_log(
                "Preview generated successfully."
            )

        except Exception as e:

            QMessageBox.critical(

                self,

                "Preview Error",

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

            start_row = self.start_row_input.value() - 1

            df = pd.read_excel(
                self.excel_file,
                sheet_name=sheet_name,
                skiprows=start_row - 1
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
            # IMPORT START
            # =============================================

            self.write_log(
                f"Importing into: {temp_table}"
            )

            chunk_size = 100

            total_rows = len(df)

            inserted = 0

            # =============================================
            # CHUNKED IMPORT
            # =============================================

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
            # IMPORT COMPLETE
            # =============================================

            self.write_log(
                "\nIMPORT COMPLETED."
            )

            self.write_log(
                f"Target table: {temp_table}"
            )

            self.write_log(
                f"Total rows imported: {inserted}"
            )

            QMessageBox.information(

                self,

                "Success",

                f"Import completed successfully.\n\n"

                f"Rows Imported: {inserted}\n"

                f"Table: {temp_table}"
            )

        except Exception as e:

            dialog = ErrorDialog(str(e))

            dialog.exec_()

# =========================================================
# APPLICATION START
# =========================================================

if __name__ == "__main__":

    app = QApplication(sys.argv)

    window = ExcelImporter()

    window.show()

    sys.exit(app.exec_())