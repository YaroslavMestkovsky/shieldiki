# main.py
import sys
import os
import pandas as pd
from datetime import datetime
from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QPushButton, QFileDialog, QTextEdit, QDateEdit,
    QFormLayout, QMessageBox
)
from PyQt5.QtCore import QDate, QSettings
from PyQt5.QtGui import QFont


class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("XLSX Processor")
        self.resize(600, 400)

        # Используем QSettings для сохранения настроек (реестр Windows)
        self.settings = QSettings("MyCompany", "XLSXProcessor")

        self.input_file = ""

        self.init_ui()
        self.load_settings()

    def init_ui(self):
        layout = QVBoxLayout()

        # Форма с полями
        form_layout = QFormLayout()

        # Дата начала
        self.start_date_edit = QDateEdit()
        self.start_date_edit.setCalendarPopup(True)
        self.start_date_edit.setDate(QDate.currentDate())
        form_layout.addRow("Дата начала:", self.start_date_edit)

        # Дата окончания
        self.end_date_edit = QDateEdit()
        self.end_date_edit.setCalendarPopup(True)
        self.end_date_edit.setDate(QDate.currentDate().addDays(7))
        form_layout.addRow("Дата окончание:", self.end_date_edit)

        # Поле выбора файла
        self.file_label = QLabel("Не выбрано")
        file_btn = QPushButton("Выбрать файл...")
        file_btn.clicked.connect(self.select_file)
        file_layout = QHBoxLayout()
        file_layout.addWidget(self.file_label)
        file_layout.addWidget(file_btn)
        form_layout.addRow("Исходник:", file_layout)

        layout.addLayout(form_layout)

        # Кнопка обработать
        self.process_btn = QPushButton("Обработать")
        self.process_btn.clicked.connect(self.process)
        layout.addWidget(self.process_btn)

        # Лог
        self.log_area = QTextEdit()
        self.log_area.setFont(QFont("Courier", 10))
        self.log_area.setReadOnly(True)
        layout.addWidget(QLabel("Лог:"))
        layout.addWidget(self.log_area)

        self.setLayout(layout)

    def log(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_area.append(f"[{timestamp}] {message}")

    def select_file(self):
        initial_dir = os.path.dirname(self.input_file) if self.input_file else ""
        file, _ = QFileDialog.getOpenFileName(
            self, "Выберите XLSX файл", initial_dir, "Excel Files (*.xlsx)"
        )
        if file:
            self.input_file = file
            self.file_label.setText(os.path.basename(file))

    def load_settings(self):
        """Загрузка сохранённых настроек"""
        start_date = self.settings.value("start_date", None)
        end_date = self.settings.value("end_date", None)
        if start_date:
            self.start_date_edit.setDate(start_date)
        if end_date:
            self.end_date_edit.setDate(end_date)

        last_file = self.settings.value("input_file", "")
        if last_file and os.path.exists(last_file):
            self.input_file = last_file
            self.file_label.setText(os.path.basename(last_file))
        self.log("Настройки загружены.")

    def save_settings(self):
        """Сохранение текущих настроек"""
        self.settings.setValue("start_date", self.start_date_edit.date())
        self.settings.setValue("end_date", self.end_date_edit.date())
        self.settings.setValue("input_file", self.input_file)
        self.log("Настройки сохранены.")

    def process(self):
        self.save_settings()

        if not self.input_file or not os.path.exists(self.input_file):
            QMessageBox.critical(self, "Ошибка", "Файл исходник не выбран или не существует.")
            return

        try:
            self.log("Чтение файла...")
            df = pd.read_excel(self.input_file, header=None)  # без заголовков
            ids = df[0].dropna().astype(int).tolist()  # столбец ID
            self.log(f"Найдено {len(ids)} ID.")

            # Генерация результирующих строк
            rows = []
            formats = [333333, 222222, 111111]
            start_date_str = self.start_date_edit.date().toString("yyyy-MM-dd")
            end_date_str = self.end_date_edit.date().toString("yyyy-MM-dd")

            for fmt in formats:
                for good_id in ids:
                    row = {
                        'good_id': good_id,
                        'store_code': '',
                        'format_code': fmt,
                        'catalog_type': '2, 3',
                        'start_date': start_date_str,
                        'end_date': end_date_str,
                        'show_end_date': '',
                        'badge_code': 'FinPrice',
                        'action': 'I'
                    }
                    rows.append(row)

            result_df = pd.DataFrame(rows)

            # Путь к новому файлу: рядом с исходным, с суффиксом "_result"
            input_dir = os.path.dirname(self.input_file)
            input_name = os.path.splitext(os.path.basename(self.input_file))[0]
            output_path = os.path.join(input_dir, f"{input_name}_result.xlsx")

            self.log(f"Сохранение результата в: {os.path.basename(output_path)}")

            # Запись в новый XLSX
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                result_df.to_excel(writer, sheet_name='result', index=False)

            self.log("Результат успешно сохранён.")
            QMessageBox.information(self, "Готово", f"Файл сохранён:\n{output_path}")

        except Exception as e:
            error_msg = str(e)
            self.log(f"Ошибка: {error_msg}")
            QMessageBox.critical(self, "Ошибка", f"Произошла ошибка:\n{error_msg}")


def main():
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()