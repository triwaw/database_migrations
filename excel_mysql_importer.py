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
    QHBoxLayout,
    QLineEdit,
    QTextEdit,
    QMessageBox,
    QComboBox,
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

        self.resize(700, 600)

        self.excel_file = ""

        self.init_ui()

    # =====================================================
    # UI
    # =====================================================

    def init_ui(self):

        layout = QVBoxLayout()

        # ---------------------------------------------
        # EXCEL FILE
        # ---------------------------------------------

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

        # ---------------------------------------------
        # SHEET SELECTION
        # ---------------------------------------------

        self.sheet_combo = QComboBox()

        layout.addWidget(
            QLabel("Select Sheet")
        )

        layout.addWidget(
            self.sheet_combo
        )

        # ---------------------------------------------
        # MYSQL CONFIG
        # ---------------------------------------------

        self.host_input = QLineEdit("127.0.0.1")

        self.port_input = QLineEdit("3307")

        self.db_input = QLineEdit()

        self.user_input = QLineEdit("root")

        self.pass_input = QLineEdit()

        self.pass_input.setEchoMode(
            QLineEdit.Password
        )

        layout.addWidget(QLabel("Host"))
        layout.addWidget(self.host_input)

        layout.addWidget(QLabel("Port"))
        layout.addWidget(self.port_input)

        layout.addWidget(QLabel("Database"))
        layout.addWidget(self.db_input)

        layout.addWidget(QLabel("Username"))
        layout.addWidget(self.user_input)

        layout.addWidget(QLabel("Password"))
        layout.addWidget(self.pass_input)

        # ---------------------------------------------
        # CONNECT BUTTON
        # ---------------------------------------------

        connect_btn = QPushButton(
            "Connect Database"
        )

        connect_btn.clicked.connect(
            self.connect_database
        )

        layout.addWidget(connect_btn)

        # ---------------------------------------------
        # TABLE SELECTION
        # ---------------------------------------------

        self.table_combo = QComboBox()

        self.new_table_input = QLineEdit()

        layout.addWidget(
            QLabel("Select Existing Table")
        )

        layout.addWidget(self.table_combo)

        layout.addWidget(
            QLabel(
                "OR Enter New Table Name"
            )
        )

        layout.addWidget(
            self.new_table_input
        )

        # ---------------------------------------------
        # IMPORT BUTTON
        # ---------------------------------------------

        import_btn = QPushButton(
            "Import Data"
        )

        import_btn.clicked.connect(
            self.import_data
        )

        layout.addWidget(import_btn)

        # ---------------------------------------------
        # LOG WINDOW
        # ---------------------------------------------

        self.log = QTextEdit()

        self.log.setReadOnly(True)

        layout.addWidget(self.log)

        self.setLayout(layout)

    # =====================================================
    # LOGGING
    # =====================================================

    def write_log(self, text):

        self.log.append(text)

    # =====================================================
    # BROWSE EXCEL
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

            self.file_label.setText(file_name)

            excel = pd.ExcelFile(file_name)

            self.sheet_combo.clear()

            self.sheet_combo.addItems(
                excel.sheet_names
            )

            self.write_log(
                "Excel file loaded."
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

            sheet_name = (
                self.sheet_combo.currentText()
            )

            df = pd.read_excel(

                self.excel_file,

                sheet_name=sheet_name
            )

            # -----------------------------------------
            # CLEAN COLUMN NAMES
            # -----------------------------------------

            df.columns = [

                str(col)
                .strip()
                .lower()
                .replace(" ", "_")

                for col in df.columns
            ]

            # -----------------------------------------
            # TABLE NAME
            # -----------------------------------------

            target_table = (
                self.new_table_input.text()
                .strip()
            )

            if not target_table:

                target_table = (
                    self.table_combo
                    .currentText()
                )

            temp_table = (
                "temp_" + target_table
            )

            # -----------------------------------------
            # SQLALCHEMY ENGINE
            # -----------------------------------------

            engine = create_engine(

                f"mysql+pymysql://"

                f"{self.user_input.text()}:"

                f"{self.pass_input.text()}@"

                f"{self.host_input.text()}:"

                f"{self.port_input.text()}/"

                f"{self.db_input.text()}"

            )

            # -----------------------------------------
            # CREATE TEMP TABLE
            # -----------------------------------------

            self.write_log(
                f"Creating temporary table: "
                f"{temp_table}"
            )

            # -----------------------------------------
            # IMPORT CHUNKS
            # -----------------------------------------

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

            self.write_log(
                "\nIMPORT COMPLETED."
            )

            self.write_log(
                f"\nTemporary table created: "
                f"{temp_table}"
            )

            self.write_log(
                "\nReview data before moving "
                "to production tables."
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