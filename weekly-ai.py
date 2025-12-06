import sys
import pandas as pd
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
                             QPushButton, QFileDialog, QTabWidget, QTextEdit, QLabel,
                             QTableWidget, QTableWidgetItem, QComboBox, QCheckBox,
                             QGroupBox, QSpinBox, QDateEdit, QMessageBox)
from PyQt5.QtCore import Qt, QDate
from openai import OpenAI
from datetime import datetime
import os


class ExcelReportViewer(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Weekly Excel Report Analyzer with AI")
        self.setGeometry(100, 100, 1200, 900)

        # Initialize OpenAI client
        self.client = OpenAI(api_key="your-api-key-here")  # Replace with your actual API key

        self.init_ui()
        self.current_files = []
        self.sheet_data = {}
        self.combined_data = None

    def init_ui(self):
        # Main widget and layout
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        main_layout = QVBoxLayout(main_widget)

        # File selection area
        file_group = QGroupBox("File Operations")
        file_layout = QVBoxLayout(file_group)

        # File 1 controls
        file1_layout = QHBoxLayout()
        self.btn_open1 = QPushButton("Open First Excel File")
        self.btn_open1.clicked.connect(lambda: self.open_file(0))
        self.lbl_file1 = QLabel("No file selected")
        file1_layout.addWidget(self.btn_open1)
        file1_layout.addWidget(self.lbl_file1)
        file_layout.addLayout(file1_layout)

        # File 2 controls
        file2_layout = QHBoxLayout()
        self.btn_open2 = QPushButton("Open Second Excel File")
        self.btn_open2.clicked.connect(lambda: self.open_file(1))
        self.lbl_file2 = QLabel("No file selected")
        file2_layout.addWidget(self.btn_open2)
        file2_layout.addWidget(self.lbl_file2)
        file_layout.addLayout(file2_layout)

        # Week selection
        week_layout = QHBoxLayout()
        week_layout.addWidget(QLabel("Report Week:"))

        self.week_edit = QDateEdit()
        self.week_edit.setDisplayFormat("yyyy-MM-dd")
        self.week_edit.setDate(QDate.currentDate())
        week_layout.addWidget(self.week_edit)

        self.btn_set_week = QPushButton("Set Week")
        self.btn_set_week.clicked.connect(self.set_report_week)
        week_layout.addWidget(self.btn_set_week)
        file_layout.addLayout(week_layout)

        # Save button
        self.btn_save = QPushButton("Save AI-Enhanced Report")
        self.btn_save.clicked.connect(self.save_enhanced_report)
        self.btn_save.setEnabled(False)
        file_layout.addWidget(self.btn_save)

        # AI mode controls
        ai_group = QGroupBox("AI Analysis Options")
        ai_layout = QVBoxLayout(ai_group)

        ai_mode_layout = QHBoxLayout()
        self.ai_checkbox = QCheckBox("Enable AI Significance Enhancement")
        self.ai_checkbox.setChecked(True)
        ai_mode_layout.addWidget(self.ai_checkbox)

        self.model_combo = QComboBox()
        self.model_combo.addItems(["gpt-3.5-turbo", "gpt-4"])
        self.model_combo.setCurrentIndex(0)
        ai_mode_layout.addWidget(QLabel("Model:"))
        ai_mode_layout.addWidget(self.model_combo)
        ai_mode_layout.addStretch()
        ai_layout.addLayout(ai_mode_layout)

        # Analysis depth control
        depth_layout = QHBoxLayout()
        depth_layout.addWidget(QLabel("Analysis Depth:"))

        self.depth_spin = QSpinBox()
        self.depth_spin.setRange(1, 5)
        self.depth_spin.setValue(3)
        depth_layout.addWidget(self.depth_spin)
        ai_layout.addLayout(depth_layout)

        # Main tab widget for sheets
        self.tabs = QTabWidget()

        # Add groups to main layout
        main_layout.addWidget(file_group)
        main_layout.addWidget(ai_group)
        main_layout.addWidget(self.tabs)

        # Status bar
        self.statusBar().showMessage("Ready to analyze reports")

    def open_file(self, file_index):
        options = QFileDialog.Options()
        file_name, _ = QFileDialog.getOpenFileName(
            self, f"Open Excel File {file_index + 1}", "",
            "Excel Files (*.xlsx *.xls);;All Files (*)",
            options=options
        )

        if file_name:
            while len(self.current_files) <= file_index:
                self.current_files.append(None)
            self.current_files[file_index] = file_name

            if file_index == 0:
                self.lbl_file1.setText(os.path.basename(file_name))
            else:
                self.lbl_file2.setText(os.path.basename(file_name))

            self.load_excel_file(file_index, file_name)

            # Enable save button if we have at least one file
            self.btn_save.setEnabled(any(self.current_files))

    def load_excel_file(self, file_index, file_path):
        try:
            # Read all sheets
            excel_file = pd.ExcelFile(file_path)

            # Clear existing tabs for this file
            for i in range(self.tabs.count()):
                tab_text = self.tabs.tabText(i)
                if tab_text.startswith(f"File {file_index + 1}"):
                    self.tabs.removeTab(i)
                    break

            for sheet_name in excel_file.sheet_names:
                df = pd.read_excel(excel_file, sheet_name=sheet_name)
                key = f"file{file_index}_{sheet_name}"
                self.sheet_data[key] = df

                # Create a tab for each sheet
                tab = QWidget()
                layout = QVBoxLayout(tab)

                # Add sheet title
                title = QLabel(f"File {file_index + 1} - Sheet: {sheet_name}")
                title.setStyleSheet("font-size: 16px; font-weight: bold;")
                layout.addWidget(title)

                # Create table widget
                table = QTableWidget()
                table.setRowCount(df.shape[0])
                table.setColumnCount(df.shape[1])
                table.setHorizontalHeaderLabels(df.columns)

                # Fill table with data
                for i in range(df.shape[0]):
                    for j in range(df.shape[1]):
                        item = QTableWidgetItem(str(df.iloc[i, j]))
                        item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                        table.setItem(i, j, item)

                layout.addWidget(table)

                # Add AI analysis button if we have Task column
                if "Task" in df.columns:
                    btn_analyze = QPushButton("Generate AI Significance")
                    btn_analyze.clicked.connect(lambda _, k=key: self.generate_ai_significance(k))
                    layout.addWidget(btn_analyze)

                self.tabs.addTab(tab, f"File {file_index + 1}: {sheet_name}")

            self.statusBar().showMessage(f"Loaded {len(excel_file.sheet_names)} sheets from File {file_index + 1}",
                                         3000)

        except Exception as e:
            self.statusBar().showMessage(f"Error: {str(e)}", 5000)

    def set_report_week(self):
        self.statusBar().showMessage(f"Report week set to: {self.week_edit.date().toString('yyyy-MM-dd')}", 3000)

    def generate_ai_significance(self, sheet_key):
        if not self.ai_checkbox.isChecked():
            return

        df = self.sheet_data[sheet_key]
        if "Task" not in df.columns:
            QMessageBox.warning(self, "Warning", "This sheet doesn't contain Task column")
            return

        try:
            # Create a new tab for AI analysis
            analysis_tab = QWidget()
            layout = QVBoxLayout(analysis_tab)

            # Parse sheet key to get file and sheet info
            file_part, sheet_name = sheet_key.split('_', 1)
            file_num = file_part.replace("file", "")

            # Add title
            title = QLabel(f"AI-Generated Significance for File {file_num} - {sheet_name}")
            title.setStyleSheet("font-size: 16px; font-weight: bold;")
            layout.addWidget(title)

            # Create text edit for analysis
            analysis_text = QTextEdit()
            analysis_text.setReadOnly(True)
            layout.addWidget(analysis_text)

            # Add to tabs with a special name
            self.tabs.addTab(analysis_tab, f"AI Analysis: File {file_num} - {sheet_name}")
            self.tabs.setCurrentIndex(self.tabs.count() - 1)

            # Process each row with task
            for idx, row in df.iterrows():
                task = row.get("Task", "")
                date = row.get("Date", "")

                if task and str(task).strip():
                    # Generate significance with AI
                    prompt = (
                        f"Generate a professional significance statement for this IT task:\n"
                        f"Date: {date}\nTask: {task}\n\n"
                        "The significance should highlight:\n"
                        "1. Business value and impact\n"
                        "2. Technical importance\n"
                        "3. Any strategic implications\n"
                        "Format as a concise paragraph (3-5 sentences)."
                    )

                    try:
                        response = self.client.chat.completions.create(
                            model=self.model_combo.currentText(),
                            messages=[
                                {"role": "system", "content": "You are an IT business analyst."},
                                {"role": "user", "content": prompt}
                            ],
                            max_tokens=200
                        )

                        ai_significance = response.choices[0].message.content

                        # Add to analysis
                        if date:
                            analysis_text.append(f"Date: {date}\n")
                        analysis_text.append(f"Task: {task}\n")
                        analysis_text.append(f"AI-Generated Significance:\n{ai_significance}\n")
                        analysis_text.append("-" * 50 + "\n")

                        # Store the AI-generated significance back in the dataframe
                        if "Significance" not in df.columns:
                            df["Significance"] = ""
                        df.at[idx, "Significance"] = ai_significance

                    except Exception as e:
                        analysis_text.append(f"Error generating significance for task: {task}\nError: {str(e)}\n\n")

            self.statusBar().showMessage(f"AI significance generation completed for {sheet_name}", 3000)

        except Exception as e:
            self.statusBar().showMessage(f"AI Analysis Error: {str(e)}", 5000)

    def save_enhanced_report(self):
        if not self.sheet_data:
            QMessageBox.warning(self, "Warning", "No data to save")
            return

        options = QFileDialog.Options()
        week_str = self.week_edit.date().toString("yyyy-MM-dd")
        default_name = f"AI_Enhanced_Report_{week_str}.xlsx"

        file_name, _ = QFileDialog.getSaveFileName(
            self, "Save AI-Enhanced Report", default_name,
            "Excel Files (*.xlsx);;All Files (*)",
            options=options
        )

        if file_name:
            try:
                # Ensure .xlsx extension
                if not file_name.lower().endswith('.xlsx'):
                    file_name += '.xlsx'

                # Save all sheets with AI-enhanced significance
                with pd.ExcelWriter(file_name) as writer:
                    for sheet_key, df in self.sheet_data.items():
                        file_part, sheet_name = sheet_key.split('_', 1)
                        df.to_excel(writer, sheet_name=f"{file_part}_{sheet_name[:25]}", index=False)

                self.statusBar().showMessage(f"Saved AI-enhanced report to {file_name}", 3000)
                QMessageBox.information(self, "Success", "Report saved successfully with AI-generated significance!")

            except Exception as e:
                self.statusBar().showMessage(f"Save Error: {str(e)}", 5000)
                QMessageBox.critical(self, "Error", f"Failed to save report:\n{str(e)}")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = ExcelReportViewer()
    window.show()
    sys.exit(app.exec_())