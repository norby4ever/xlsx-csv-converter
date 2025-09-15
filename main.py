import os
import sys

import pandas as pd
from PyQt6.QtCore import Qt
from PyQt6.QtGui import QFont
from PyQt6.QtWidgets import (QApplication, QMainWindow, QPushButton,
                             QVBoxLayout, QWidget, QFileDialog, QMessageBox,
                             QLabel)

months = {
    1: 'January',
    2: 'February',
    3: 'March',
    4: 'April',
    5: 'May',
    6: 'June',
    7: 'July',
    8: 'August',
    9: 'September',
    10: 'October',
    11: 'November',
    12: 'December'
}


class ExcelCSVConverter(QMainWindow):
    def __init__(self):
        super().__init__()
        self.initUI()

    def initUI(self):
        self.setWindowTitle('Конвертер Excel ↔ CSV')
        self.setGeometry(300, 300, 400, 200)

        # Центральный виджет
        central_widget = QWidget()
        self.setCentralWidget(central_widget)

        # Основной layout
        layout = QVBoxLayout()
        central_widget.setLayout(layout)

        # Заголовок
        title_label = QLabel('Конвертер файлов Excel ↔ CSV')
        title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title_label.setFont(QFont('Arial', 14, QFont.Weight.Bold))
        layout.addWidget(title_label)

        # Layout для кнопок
        buttons_layout = QVBoxLayout()
        buttons_layout.setSpacing(20)

        # Кнопка Excel → CSV
        self.excel_to_csv_btn = QPushButton('Excel → CSV')
        self.excel_to_csv_btn.setFont(QFont('Arial', 12))
        self.excel_to_csv_btn.clicked.connect(self.convert_excel_to_csv)
        buttons_layout.addWidget(self.excel_to_csv_btn)

        # Кнопка CSV → Excel
        self.csv_to_excel_btn = QPushButton('CSV → Excel')
        self.csv_to_excel_btn.setFont(QFont('Arial', 12))
        self.csv_to_excel_btn.clicked.connect(self.convert_csv_to_excel)
        buttons_layout.addWidget(self.csv_to_excel_btn)

        layout.addLayout(buttons_layout)

        # Статус бар
        self.statusBar().showMessage('Готов к работе')

    def convert_excel_to_csv(self):
        """Конвертирует Excel файл в CSV с небольшими изменениями"""
        try:
            # Открываем диалог выбора файла
            file_path, _ = QFileDialog.getOpenFileName(
                self, 'Выберите Excel файл', '',
                'Excel Files (*.xlsx *.xls);;All Files (*)'
            )

            if not file_path:
                return

            self.statusBar().showMessage(f'Обработка файла: {os.path.basename(file_path)}')

            # Читаем Excel файл
            df = pd.read_excel(file_path, header=None)

            # Производим небольшие изменения
            df = self.modify_excel_to_csv(df)

            # Сохраняем в CSV
            save_path, _ = QFileDialog.getSaveFileName(
                self, 'Сохранить как CSV',
                os.path.splitext(file_path)[0] + '.csv',
                'CSV Files (*.csv);;All Files (*)'
            )

            if save_path:
                df.to_csv(save_path, index=False, encoding='utf-8', header=None)
                self.statusBar().showMessage(f'Файл сохранен: {os.path.basename(save_path)}')
                QMessageBox.information(self, 'Успех',
                                        f'Файл успешно конвертирован и сохранен!\n{save_path}')

        except Exception as e:
            QMessageBox.critical(self, 'Ошибка', f'Произошла ошибка: {str(e)}')
            self.statusBar().showMessage('Ошибка при обработке файла')

    def convert_csv_to_excel(self):
        """Конвертирует CSV файл в Excel с небольшими изменениями"""
        try:
            # Открываем диалог выбора файла
            file_path, _ = QFileDialog.getOpenFileName(
                self, 'Выберите CSV файл', '',
                'CSV Files (*.csv);;All Files (*)'
            )

            if not file_path:
                return

            self.statusBar().showMessage(f'Обработка файла: {os.path.basename(file_path)}')

            # Читаем CSV файл
            df = pd.read_csv(file_path, header=None)

            # Производим небольшие изменения
            df = self.modify_csv_to_excel(df)

            # Сохраняем в Excel
            save_path, _ = QFileDialog.getSaveFileName(
                self, 'Сохранить как Excel',
                os.path.splitext(file_path)[0] + '.xlsx',
                'Excel Files (*.xlsx);;All Files (*)'
            )

            if save_path:
                df.to_excel(save_path, index=False, engine='openpyxl', header=None)
                self.statusBar().showMessage(f'Файл сохранен: {os.path.basename(save_path)}')
                QMessageBox.information(self, 'Успех',
                                        f'Файл успешно конвертирован и сохранен!\n{save_path}')

        except Exception as e:
            QMessageBox.critical(self, 'Ошибка', f'Произошла ошибка: {str(e)}')
            self.statusBar().showMessage('Ошибка при обработке файла')

    def modify_excel_to_csv(self, df):
        modified_df = df.copy()

        # Преобразование названия месяца в число и смещение влево
        for i in range(len(df)):
            try:
                if df.iloc[i][1] > 2000:
                    modified_df.at[i, 0] = int(df.iloc[i][1])
                    for month_number in months.keys():
                        if months[month_number] == df.iloc[i][2]:
                            modified_df.at[i, 1] = month_number
                            break
                    modified_df.at[i, 2] = ''
            except Exception:
                continue

        return modified_df

    def modify_csv_to_excel(self, df):
        modified_df = df.copy()

        # Преобразование числа месяца в название и смещение вправо
        for i in range(len(df)):
            try:
                if df.iloc[i][0] > 2000:
                    modified_df.at[i, 1] = int(df.iloc[i][0])
                    modified_df.loc[i, 2] = months[int(df.iloc[i][1])]
                    modified_df.loc[i, 0] = ''
            except Exception:
                continue

        return modified_df


def main():
    app = QApplication(sys.argv)
    converter = ExcelCSVConverter()
    converter.show()
    sys.exit(app.exec())


if __name__ == '__main__':
    main()
