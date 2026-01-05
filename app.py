import sys
import pandas as pd
import json
import os
from PyQt5.QtWidgets import (QApplication, QMainWindow, QVBoxLayout, QHBoxLayout, 
                             QLabel, QLineEdit, QPushButton, QTextEdit, QWidget,
                             QTableWidget, QTableWidgetItem, QHeaderView, QMessageBox,
                             QComboBox, QCheckBox, QProgressBar, QGroupBox, 
                             QFileDialog, QSpinBox, QTabWidget, QInputDialog)
from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtGui import QFont, QColor
from datetime import datetime

class BarcodeScannerApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.scanned_data = []
        self.excel_data = None
        self.required_products = {}
        self.scanned_counts = {}
        self.current_search_type = "штрихкод"
        self.current_box_number = 1
        self.boxes_data = {}
        self.box_limits = {}
        self.box_counter = 1
        self.current_box_items = 0
        self.box_item_limit = 50
        
        # Папка для сохранения данных
        self.data_folder = "scanner_data"
        if not os.path.exists(self.data_folder):
            os.makedirs(self.data_folder)
        
        self.initUI()
        self.load_saved_data()
    
    def initUI(self):
        self.setWindowTitle('Система сборки и упаковки заказов')
        self.setGeometry(100, 100, 1800, 1200)
        
        # Центральный виджет с вкладками
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        
        # Создаем вкладки
        self.tabs = QTabWidget()
        main_layout.addWidget(self.tabs)
        
        # Вкладка сканирования
        self.scan_tab = QWidget()
        self.scan_layout = QVBoxLayout(self.scan_tab)
        self.setup_scan_tab()
        self.tabs.addTab(self.scan_tab, "🔍 Сканирование")
        
        # Вкладка управления коробками
        self.boxes_tab = QWidget()
        self.boxes_layout = QVBoxLayout(self.boxes_tab)
        self.setup_boxes_tab()
        self.tabs.addTab(self.boxes_tab, "📦 Управление коробками")
        
        # Вкладка списка товаров
        self.products_tab = QWidget()
        self.products_layout = QVBoxLayout(self.products_tab)
        self.setup_products_tab()
        self.tabs.addTab(self.products_tab, "📋 Список товаров")
        
        # Вкладка статистики
        self.stats_tab = QWidget()
        self.stats_layout = QVBoxLayout(self.stats_tab)
        self.setup_stats_tab()
        self.tabs.addTab(self.stats_tab, "📊 Статистика")
        
        self.log_message('Программа запущена. Загрузите файл Excel со списком товаров для сборки.')
        self.update_stats()
    
    def setup_scan_tab(self):
        """Настройка вкладки сканирования"""
        # Заголовок
        title = QLabel('🎯 СИСТЕМА СБОРКИ И УПАКОВКИ ЗАКАЗОВ')
        title.setAlignment(Qt.AlignCenter)
        title.setFont(QFont('Arial', 18, QFont.Bold))
        title.setStyleSheet('color: #2E8B57; margin: 20px;')
        self.scan_layout.addWidget(title)
        
        # Панель загрузки файлов
        file_group = QGroupBox("Загрузка данных")
        file_layout = QHBoxLayout(file_group)
        
        self.load_list_button = QPushButton('📋 Загрузить список товаров')
        self.load_list_button.setFont(QFont('Arial', 12))
        self.load_list_button.clicked.connect(self.load_required_products_from_excel)
        self.load_list_button.setStyleSheet('background-color: #FF9800; color: white; padding: 10px;')
        
        self.current_file_label = QLabel('Файл не загружен')
        self.current_file_label.setFont(QFont('Arial', 10))
        self.current_file_label.setStyleSheet('padding: 5px; background-color: #f0f0f0; border-radius: 3px;')
        
        file_layout.addWidget(self.load_list_button)
        file_layout.addWidget(self.current_file_label)
        file_layout.addStretch()
        self.scan_layout.addWidget(file_group)
        
        # Панель информации о коробке
        box_info_group = QGroupBox("Текущая коробка")
        box_info_layout = QHBoxLayout(box_info_group)
        
        self.current_box_label = QLabel(f'Коробка №{self.current_box_number}')
        self.current_box_label.setFont(QFont('Arial', 14, QFont.Bold))
        self.current_box_label.setStyleSheet('color: #2196F3;')
        
        self.box_items_label = QLabel('Товаров в коробке: 0')
        self.box_items_label.setFont(QFont('Arial', 12))
        
        self.box_limit_label = QLabel(f'Лимит: {self.box_item_limit}')
        self.box_limit_label.setFont(QFont('Arial', 12))
        
        self.new_box_button = QPushButton('📦 Новая коробка')
        self.new_box_button.setFont(QFont('Arial', 12))
        self.new_box_button.clicked.connect(self.create_new_box)
        self.new_box_button.setStyleSheet('background-color: #9C27B0; color: white; padding: 8px;')
        
        box_info_layout.addWidget(self.current_box_label)
        box_info_layout.addWidget(self.box_items_label)
        box_info_layout.addWidget(self.box_limit_label)
        box_info_layout.addStretch()
        box_info_layout.addWidget(self.new_box_button)
        self.scan_layout.addWidget(box_info_group)
        
        # Панель управления сканированием
        control_layout = QHBoxLayout()
        
        # Группа настроек поиска
        search_group = QGroupBox("Настройки сканирования")
        search_layout = QVBoxLayout(search_group)
        
        search_type_layout = QHBoxLayout()
        search_label = QLabel('Тип поиска:')
        search_label.setFont(QFont('Arial', 10))
        self.search_type_combo = QComboBox()
        self.search_type_combo.addItems(["штрихкод", "артикул", "ozon id"])
        self.search_type_combo.setFont(QFont('Arial', 10))
        self.search_type_combo.currentTextChanged.connect(self.change_search_type)
        search_type_layout.addWidget(search_label)
        search_type_layout.addWidget(self.search_type_combo)
        
        # Настройка лимита коробки
        limit_layout = QHBoxLayout()
        limit_label = QLabel('Лимит коробки:')
        limit_label.setFont(QFont('Arial', 10))
        self.box_limit_spin = QSpinBox()
        self.box_limit_spin.setRange(1, 1000)
        self.box_limit_spin.setValue(50)
        self.box_limit_spin.valueChanged.connect(self.update_box_limit)
        self.box_limit_spin.setFont(QFont('Arial', 10))
        limit_layout.addWidget(limit_label)
        limit_layout.addWidget(self.box_limit_spin)
        
        search_layout.addLayout(search_type_layout)
        search_layout.addLayout(limit_layout)
        
        # Поле для ввода
        input_layout = QVBoxLayout()
        input_label = QLabel('Сканируйте штрих-код:')
        input_label.setFont(QFont('Arial', 14, QFont.Bold))
        
        input_container = QWidget()
        input_container_layout = QHBoxLayout(input_container)
        input_container_layout.setContentsMargins(0, 0, 0, 0)
        
        self.barcode_input = QLineEdit()
        self.barcode_input.setFont(QFont('Arial', 20))
        self.barcode_input.setMinimumHeight(60)
        self.barcode_input.setPlaceholderText('Поднесите сканер или введите штрих-код вручную...')
        self.barcode_input.returnPressed.connect(self.process_barcode)
        self.barcode_input.setStyleSheet("""
            QLineEdit {
                padding: 15px;
                border: 3px solid #4CAF50;
                border-radius: 10px;
                font-size: 20px;
                background-color: #f8fff8;
            }
            QLineEdit:focus {
                border-color: #2196F3;
                background-color: #f0f8ff;
            }
        """)
        
        input_container_layout.addWidget(self.barcode_input)
        input_layout.addWidget(input_label)
        input_layout.addWidget(input_container)
        search_layout.addLayout(input_layout)
        control_layout.addWidget(search_group)
        
        # Группа управления
        control_group = QGroupBox("Управление")
        control_group_layout = QVBoxLayout(control_group)
        
        self.auto_scan_checkbox = QCheckBox('Автоочистка поля')
        self.auto_scan_checkbox.setChecked(True)
        self.auto_scan_checkbox.setFont(QFont('Arial', 10))
        
        self.sound_enabled_checkbox = QCheckBox('Включить звуковые сигналы')
        self.sound_enabled_checkbox.setChecked(True)
        self.sound_enabled_checkbox.setFont(QFont('Arial', 10))
        
        self.auto_new_box_checkbox = QCheckBox('Автосоздание новой коробки при заполнении')
        self.auto_new_box_checkbox.setChecked(True)
        self.auto_new_box_checkbox.setFont(QFont('Arial', 10))
        
        self.auto_save_checkbox = QCheckBox('Автосохранение данных')
        self.auto_save_checkbox.setChecked(True)
        self.auto_save_checkbox.setFont(QFont('Arial', 10))
        
        self.test_sound_button = QPushButton('🔊 Тест звука')
        self.test_sound_button.setFont(QFont('Arial', 10))
        self.test_sound_button.clicked.connect(self.test_sound)
        self.test_sound_button.setStyleSheet('background-color: #607D8B; color: white; padding: 5px;')
        
        control_group_layout.addWidget(self.auto_scan_checkbox)
        control_group_layout.addWidget(self.sound_enabled_checkbox)
        control_group_layout.addWidget(self.auto_new_box_checkbox)
        control_group_layout.addWidget(self.auto_save_checkbox)
        control_group_layout.addWidget(self.test_sound_button)
        control_group_layout.addStretch()
        
        control_layout.addWidget(control_group)
        self.scan_layout.addLayout(control_layout)
        
        # Статистика
        stats_layout = QHBoxLayout()
        
        stats_group = QGroupBox("Статистика сборки")
        stats_group_layout = QHBoxLayout(stats_group)
        
        self.total_required_label = QLabel('Всего позиций: 0')
        self.total_required_label.setFont(QFont('Arial', 11, QFont.Bold))
        self.completed_positions_label = QLabel('Собрано позиций: 0')
        self.completed_positions_label.setFont(QFont('Arial', 11, QFont.Bold))
        self.total_items_label = QLabel('Всего товаров: 0')
        self.total_items_label.setFont(QFont('Arial', 11, QFont.Bold))
        self.scanned_items_label = QLabel('Отсканировано: 0')
        self.scanned_items_label.setFont(QFont('Arial', 11, QFont.Bold))
        self.completion_label = QLabel('Выполнено: 0%')
        self.completion_label.setFont(QFont('Arial', 11, QFont.Bold))
        
        stats_group_layout.addWidget(self.total_required_label)
        stats_group_layout.addWidget(self.completed_positions_label)
        stats_group_layout.addWidget(self.total_items_label)
        stats_group_layout.addWidget(self.scanned_items_label)
        stats_group_layout.addWidget(self.completion_label)
        
        stats_layout.addWidget(stats_group)
        self.scan_layout.addLayout(stats_layout)
        
        # Прогресс-бар
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(True)
        self.progress_bar.setMinimum(0)
        self.progress_bar.setMaximum(100)
        self.scan_layout.addWidget(self.progress_bar)
        
        # Кнопки
        button_layout = QHBoxLayout()
        self.scan_button = QPushButton('🔍 Сканировать (Enter)')
        self.scan_button.setFont(QFont('Arial', 12))
        self.scan_button.clicked.connect(self.process_barcode)
        self.scan_button.setStyleSheet('background-color: #4CAF50; color: white; padding: 12px; font-size: 14px;')
        
        self.clear_button = QPushButton('🗑️ Очистить сканы')
        self.clear_button.setFont(QFont('Arial', 12))
        self.clear_button.clicked.connect(self.clear_scanned_data)
        self.clear_button.setStyleSheet('background-color: #f44336; color: white; padding: 12px; font-size: 14px;')
        
        self.export_box_button = QPushButton('📦 Экспорт текущей коробки')
        self.export_box_button.setFont(QFont('Arial', 12))
        self.export_box_button.clicked.connect(self.export_current_box)
        self.export_box_button.setStyleSheet('background-color: #2196F3; color: white; padding: 12px; font-size: 14px;')
        
        self.export_all_boxes_button = QPushButton('📊 Экспорт всех коробок')
        self.export_all_boxes_button.setFont(QFont('Arial', 12))
        self.export_all_boxes_button.clicked.connect(self.export_all_boxes)
        self.export_all_boxes_button.setStyleSheet('background-color: #FF9800; color: white; padding: 12px; font-size: 14px;')
        
        self.save_button = QPushButton('💾 Сохранить данные')
        self.save_button.setFont(QFont('Arial', 12))
        self.save_button.clicked.connect(self.save_data)
        self.save_button.setStyleSheet('background-color: #607D8B; color: white; padding: 12px; font-size: 14px;')
        
        button_layout.addWidget(self.scan_button)
        button_layout.addWidget(self.clear_button)
        button_layout.addWidget(self.export_box_button)
        button_layout.addWidget(self.export_all_boxes_button)
        button_layout.addWidget(self.save_button)
        self.scan_layout.addLayout(button_layout)
        
        # Статус
        self.status_label = QLabel('Загрузите файл со списком товаров для начала работы')
        self.status_label.setFont(QFont('Arial', 12, QFont.Bold))
        self.status_label.setAlignment(Qt.AlignCenter)
        self.status_label.setStyleSheet('padding: 15px; background-color: #e0e0e0; border-radius: 8px; font-size: 13px;')
        self.scan_layout.addWidget(self.status_label)
        
        # Таблица отсканированных товаров
        table_label = QLabel('📦 История сканирования (текущая коробка):')
        table_label.setFont(QFont('Arial', 12))
        self.scan_layout.addWidget(table_label)
        
        self.scanned_table = QTableWidget()
        self.scanned_table.setColumnCount(13)
        self.scanned_table.setHorizontalHeaderLabels([
            'Время', 'Коробка', 'Тип', 'Код', 'Артикул', 'Наименование', 
            'Нужно', 'Отсканировано', 'Осталось', 'Штрихкод', 'Ozon ID', 'Статус', 'Прогресс'
        ])
        header = self.scanned_table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeToContents)
        header.setSectionResizeMode(5, QHeaderView.Stretch)
        self.scan_layout.addWidget(self.scanned_table)
        
        # Лог действий
        log_label = QLabel('📝 Лог действий:')
        log_label.setFont(QFont('Arial', 12))
        self.scan_layout.addWidget(log_label)
        
        self.log_text = QTextEdit()
        self.log_text.setFont(QFont('Arial', 10))
        self.log_text.setMaximumHeight(120)
        self.scan_layout.addWidget(self.log_text)
        
        self.barcode_input.setFocus()
    
    def setup_boxes_tab(self):
        """Настройка вкладки управления коробками"""
        title = QLabel('📦 УПРАВЛЕНИЕ КОРОБКАМИ')
        title.setAlignment(Qt.AlignCenter)
        title.setFont(QFont('Arial', 16, QFont.Bold))
        title.setStyleSheet('color: #2196F3; margin: 20px;')
        self.boxes_layout.addWidget(title)
        
        # Панель управления коробками
        box_control_layout = QHBoxLayout()
        
        self.create_box_button = QPushButton('➕ Создать новую коробку')
        self.create_box_button.setFont(QFont('Arial', 12))
        self.create_box_button.clicked.connect(self.create_new_box)
        self.create_box_button.setStyleSheet('background-color: #4CAF50; color: white; padding: 10px;')
        
        self.rename_box_button = QPushButton('✏️ Переименовать коробку')
        self.rename_box_button.setFont(QFont('Arial', 12))
        self.rename_box_button.clicked.connect(self.rename_current_box)
        self.rename_box_button.setStyleSheet('background-color: #FF9800; color: white; padding: 10px;')
        
        self.delete_box_button = QPushButton('🗑️ Удалить коробку')
        self.delete_box_button.setFont(QFont('Arial', 12))
        self.delete_box_button.clicked.connect(self.delete_current_box)
        self.delete_box_button.setStyleSheet('background-color: #f44336; color: white; padding: 10px;')
        
        box_control_layout.addWidget(self.create_box_button)
        box_control_layout.addWidget(self.rename_box_button)
        box_control_layout.addWidget(self.delete_box_button)
        self.boxes_layout.addLayout(box_control_layout)
        
        # Таблица коробок
        table_label = QLabel('📊 Список коробок:')
        table_label.setFont(QFont('Arial', 12))
        self.boxes_layout.addWidget(table_label)
        
        self.boxes_table = QTableWidget()
        self.boxes_table.setColumnCount(6)
        self.boxes_table.setHorizontalHeaderLabels([
            '№ Коробки', 'Кол-во товаров', 'Лимит', 'Статус', 'Экспорт', 'Удалить товар'
        ])
        header = self.boxes_table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeToContents)
        header.setSectionResizeMode(0, QHeaderView.Stretch)
        self.boxes_layout.addWidget(self.boxes_table)
        
        # Кнопки экспорта
        export_layout = QHBoxLayout()
        
        self.export_selected_box_button = QPushButton('📦 Экспорт выбранной коробки')
        self.export_selected_box_button.setFont(QFont('Arial', 12))
        self.export_selected_box_button.clicked.connect(self.export_selected_box)
        self.export_selected_box_button.setStyleSheet('background-color: #2196F3; color: white; padding: 10px;')
        
        self.export_all_boxes_tab_button = QPushButton('📊 Экспорт всех коробок')
        self.export_all_boxes_tab_button.setFont(QFont('Arial', 12))
        self.export_all_boxes_tab_button.clicked.connect(self.export_all_boxes)
        self.export_all_boxes_tab_button.setStyleSheet('background-color: #9C27B0; color: white; padding: 10px;')
        
        export_layout.addWidget(self.export_selected_box_button)
        export_layout.addWidget(self.export_all_boxes_tab_button)
        self.boxes_layout.addLayout(export_layout)
    
    def setup_products_tab(self):
        """Настройка вкладки списка товаров"""
        title = QLabel('📋 СПИСОК ТОВАРОВ ДЛЯ СБОРКИ')
        title.setAlignment(Qt.AlignCenter)
        title.setFont(QFont('Arial', 16, QFont.Bold))
        title.setStyleSheet('color: #4CAF50; margin: 20px;')
        self.products_layout.addWidget(title)
        
        # Информация о загруженном файле
        file_info_layout = QHBoxLayout()
        self.products_file_label = QLabel('Файл не загружен')
        self.products_file_label.setFont(QFont('Arial', 11))
        self.products_file_label.setStyleSheet('padding: 5px; background-color: #f0f0f0; border-radius: 3px;')
        file_info_layout.addWidget(self.products_file_label)
        file_info_layout.addStretch()
        self.products_layout.addLayout(file_info_layout)
        
        # Таблица товаров
        table_label = QLabel('Список товаров для сборки:')
        table_label.setFont(QFont('Arial', 12))
        self.products_layout.addWidget(table_label)
        
        self.products_table = QTableWidget()
        self.products_table.setColumnCount(6)
        self.products_table.setHorizontalHeaderLabels([
            'Штрихкод', 'Артикул', 'Наименование', 'Требуется', 'Отсканировано', 'Статус'
        ])
        header = self.products_table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.Stretch)
        self.products_layout.addWidget(self.products_table)
        
        # Кнопка обновления
        self.refresh_products_button = QPushButton('🔄 Обновить список')
        self.refresh_products_button.setFont(QFont('Arial', 12))
        self.refresh_products_button.clicked.connect(self.update_products_table)
        self.refresh_products_button.setStyleSheet('background-color: #607D8B; color: white; padding: 10px;')
        self.products_layout.addWidget(self.refresh_products_button)
    
    def setup_stats_tab(self):
        """Настройка вкладки статистики"""
        title = QLabel('📊 СТАТИСТИКА СБОРКИ')
        title.setAlignment(Qt.AlignCenter)
        title.setFont(QFont('Arial', 16, QFont.Bold))
        title.setStyleSheet('color: #4CAF50; margin: 20px;')
        self.stats_layout.addWidget(title)
        
        # Общая статистика
        overall_stats_group = QGroupBox("Общая статистика")
        overall_layout = QVBoxLayout(overall_stats_group)
        
        self.overall_stats_text = QTextEdit()
        self.overall_stats_text.setFont(QFont('Arial', 11))
        self.overall_stats_text.setReadOnly(True)
        overall_layout.addWidget(self.overall_stats_text)
        
        self.stats_layout.addWidget(overall_stats_group)
        
        # Статистика по коробкам
        boxes_stats_group = QGroupBox("Статистика по коробкам")
        boxes_stats_layout = QVBoxLayout(boxes_stats_group)
        
        self.boxes_stats_text = QTextEdit()
        self.boxes_stats_text.setFont(QFont('Arial', 11))
        self.boxes_stats_text.setReadOnly(True)
        boxes_stats_layout.addWidget(self.boxes_stats_text)
        
        self.stats_layout.addWidget(boxes_stats_group)
        
        # Кнопка обновления статистики
        self.refresh_stats_button = QPushButton('🔄 Обновить статистику')
        self.refresh_stats_button.setFont(QFont('Arial', 12))
        self.refresh_stats_button.clicked.connect(self.update_stats_display)
        self.refresh_stats_button.setStyleSheet('background-color: #607D8B; color: white; padding: 10px;')
        self.stats_layout.addWidget(self.refresh_stats_button)
    
    def test_sound(self):
        """Тестирование звуковых сигналов"""
        self.play_sound('success')
        QTimer.singleShot(500, lambda: self.play_sound('completed'))
        QTimer.singleShot(1000, lambda: self.play_sound('error'))
        self.log_message('🔊 Протестированы звуковые сигналы')
    
    def play_sound(self, sound_type):
        """Воспроизведение звуковых сигналов"""
        if not self.sound_enabled_checkbox.isChecked():
            return
            
        try:
            if os.name == 'nt':  # Windows
                import winsound
                if sound_type == 'success':
                    winsound.Beep(800, 200)
                elif sound_type == 'completed':
                    winsound.Beep(800, 150)
                    winsound.Beep(1000, 150)
                elif sound_type == 'all_completed':
                    winsound.Beep(800, 100)
                    winsound.Beep(1000, 100)
                    winsound.Beep(1200, 100)
                elif sound_type == 'error':
                    winsound.Beep(400, 300)
                elif sound_type == 'not_required':
                    winsound.Beep(600, 200)
            else:  # Linux/Mac
                if sound_type == 'success':
                    os.system('printf "\a"')
                elif sound_type == 'completed':
                    os.system('printf "\a\a"')
                elif sound_type == 'all_completed':
                    os.system('printf "\a\a\a"')
                elif sound_type == 'error':
                    for _ in range(3): 
                        os.system('printf "\a"')
                elif sound_type == 'not_required':
                    os.system('printf "\a\a"')
        except Exception as e:
            print(f"Sound error: {e}")
    
    def load_saved_data(self):
        """Загрузка сохраненных данных при запуске"""
        try:
            data_file = os.path.join(self.data_folder, "scanner_data.json")
            if os.path.exists(data_file):
                with open(data_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                
                # Загружаем основные данные
                self.required_products = data.get('required_products', {})
                self.scanned_counts = data.get('scanned_counts', {})
                self.boxes_data = data.get('boxes_data', {})
                self.box_limits = data.get('box_limits', {})
                self.current_box_number = data.get('current_box_number', 1)
                self.box_counter = data.get('box_counter', 1)
                self.current_box_items = data.get('current_box_items', 0)
                self.box_item_limit = data.get('box_item_limit', 50)
                
                # Восстанавливаем таблицу сканирования
                scan_history = data.get('scan_history', [])
                for scan in scan_history:
                    self.add_scan_to_table(scan)
                
                self.log_message('✅ Данные предыдущей сессии загружены')
                self.update_box_display()
                self.update_boxes_table()
                self.update_products_table()
                self.update_stats()
                
                if self.required_products:
                    self.show_status('Данные загружены! Продолжайте сканирование.', 'success')
            
        except Exception as e:
            self.log_message(f'❌ Ошибка загрузки данных: {str(e)}')
    
    def save_data(self):
        """Сохранение всех данных"""
        try:
            # Собираем историю сканирования из таблицы
            scan_history = []
            for row in range(self.scanned_table.rowCount()):
                scan_data = {}
                for col in range(self.scanned_table.columnCount()):
                    item = self.scanned_table.item(row, col)
                    if item:
                        header = self.scanned_table.horizontalHeaderItem(col).text()
                        scan_data[header] = item.text()
                scan_history.append(scan_data)
            
            data = {
                'required_products': self.required_products,
                'scanned_counts': self.scanned_counts,
                'boxes_data': self.boxes_data,
                'box_limits': self.box_limits,
                'current_box_number': self.current_box_number,
                'box_counter': self.box_counter,
                'current_box_items': self.current_box_items,
                'box_item_limit': self.box_item_limit,
                'scan_history': scan_history,
                'save_time': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            }
            
            data_file = os.path.join(self.data_folder, "scanner_data.json")
            with open(data_file, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            
            self.log_message('💾 Все данные сохранены')
            self.show_status('Данные успешно сохранены!', 'success')
            
        except Exception as e:
            self.log_message(f'❌ Ошибка сохранения данных: {str(e)}')
            self.show_status('Ошибка сохранения данных!', 'error')
    
    def auto_save(self):
        """Автосохранение если включено"""
        if self.auto_save_checkbox.isChecked():
            self.save_data()
    
    def add_scan_to_table(self, scan_data):
        """Добавление сканирования в таблицу из сохраненных данных"""
        row_position = self.scanned_table.rowCount()
        self.scanned_table.insertRow(row_position)
        
        headers = ['Время', 'Коробка', 'Тип', 'Код', 'Артикул', 'Наименование', 
                  'Нужно', 'Отсканировано', 'Осталось', 'Штрихкод', 'Ozon ID', 'Статус', 'Прогресс']
        
        for col, header in enumerate(headers):
            value = scan_data.get(header, '')
            item = QTableWidgetItem(value)
            self.scanned_table.setItem(row_position, col, item)
            
            # Восстанавливаем цветовую индикацию
            status = scan_data.get('Статус', '')
            if 'ПЕРЕБОР' in status:
                bg_color = QColor(255, 200, 200)
            elif 'ЗАВЕРШЕНО' in status:
                bg_color = QColor(200, 255, 200)
            elif 'НЕ НУЖЕН' in status:
                bg_color = QColor(255, 200, 200)
            else:
                bg_color = QColor(200, 230, 255)
            
            item.setBackground(bg_color)
            item.setFlags(item.flags() & ~Qt.ItemIsEditable)
    
    def create_new_box(self):
        """Создание новой коробки"""
        if self.current_box_items > 0 and self.current_box_number in self.boxes_data:
            self.log_message(f'📦 Коробка №{self.current_box_number} сохранена ({self.current_box_items} товаров)')
        
        self.box_counter += 1
        self.current_box_number = self.box_counter
        self.current_box_items = 0
        self.boxes_data[self.current_box_number] = {}
        self.box_limits[self.current_box_number] = self.box_item_limit
        
        self.update_box_display()
        self.log_message(f'📦 Создана новая коробка №{self.current_box_number}')
        self.show_status(f'Создана коробка №{self.current_box_number}', 'success')
        self.auto_save()
    
    def update_box_limit(self, limit):
        """Обновление лимита коробки"""
        self.box_item_limit = limit
        self.box_limits[self.current_box_number] = limit
        self.box_limit_label.setText(f'Лимит: {limit}')
        self.log_message(f'Лимит текущей коробки изменен на {limit} товаров')
        self.auto_save()
    
    def update_box_display(self):
        """Обновление отображения информации о коробке"""
        self.current_box_label.setText(f'Коробка №{self.current_box_number}')
        self.box_items_label.setText(f'Товаров в коробке: {self.current_box_items}')
        self.box_limit_label.setText(f'Лимит: {self.box_item_limit}')
        self.update_boxes_table()
    
    def add_to_current_box(self, barcode, product_info):
        """Добавление товара в текущую коробку"""
        if self.current_box_number not in self.boxes_data:
            self.boxes_data[self.current_box_number] = {}
        
        if barcode not in self.boxes_data[self.current_box_number]:
            self.boxes_data[self.current_box_number][barcode] = {
                'count': 0,
                'product_info': product_info
            }
        
        self.boxes_data[self.current_box_number][barcode]['count'] += 1
        self.current_box_items += 1
        
        # Проверяем лимит коробки
        if self.current_box_items >= self.box_item_limit and self.auto_new_box_checkbox.isChecked():
            self.log_message(f'📦 Коробка №{self.current_box_number} заполнена!')
            self.create_new_box()
    
    def load_required_products_from_excel(self):
        """Загрузка списка товаров для сборки из Excel файла - ИСПРАВЛЕННАЯ ВЕРСИЯ"""
        try:
            file_path, _ = QFileDialog.getOpenFileName(
                self, 
                'Выберите файл Excel со списком товаров для сборки',
                '', 
                'Excel Files (*.xlsx *.xls)'
            )
            
            if file_path:
                self.excel_data = pd.read_excel(file_path)
                self.required_products = {}
                self.scanned_counts = {}
                
                # Определяем структуру файла - ИСПРАВЛЕННЫЙ ПОИСК КОЛОНОК
                barcode_col = None
                quantity_col = None
                article_col = None
                name_col = None
                
                # Ищем нужные колонки по точным названиям
                for col in self.excel_data.columns:
                    col_lower = str(col).lower().strip()
                    
                    # Ищем штрихкод
                    if any(x in col_lower for x in ['штрихкод', 'штрих-код', 'barcode', 'шк']):
                        barcode_col = col
                    # Ищем количество
                    elif any(x in col_lower for x in ['количество', 'кол-во', 'quantity', 'колич']):
                        quantity_col = col
                    # Ищем артикул - ВАЖНО: ищем именно артикул
                    elif any(x in col_lower for x in ['артикул', 'article', 'арт', 'art']):
                        article_col = col
                    # Ищем наименование
                    elif any(x in col_lower for x in ['наименование', 'название', 'name', 'имя', 'товар']):
                        name_col = col
                
                # Логируем найденные колонки для отладки
                self.log_message(f'Найдены колонки: штрихкод={barcode_col}, количество={quantity_col}, артикул={article_col}, наименование={name_col}')
                
                if barcode_col and quantity_col:
                    loaded_count = 0
                    for _, row in self.excel_data.iterrows():
                        barcode = str(row[barcode_col]).strip()
                        
                        # Получаем артикул - ВАЖНО: используем найденную колонку артикула
                        article = ""
                        if article_col and pd.notna(row.get(article_col)):
                            article = str(row[article_col]).strip()
                        else:
                            # Если артикула нет, оставляем пустым или используем другое поле
                            article = ""
                        
                        # Получаем наименование
                        name = ""
                        if name_col and pd.notna(row.get(name_col)):
                            name = str(row[name_col]).strip()
                        else:
                            name = "Товар"
                        
                        # Обрабатываем количество
                        quantity_value = row[quantity_col]
                        if pd.isna(quantity_value):
                            quantity = 1
                        else:
                            try:
                                quantity = int(float(quantity_value))
                            except (ValueError, TypeError):
                                quantity = 1
                        
                        if barcode and barcode != 'nan':
                            self.required_products[barcode] = {
                                'quantity': quantity,
                                'article': article,  # ПРАВИЛЬНЫЙ АРТИКУЛ
                                'name': name
                            }
                            self.scanned_counts[barcode] = 0
                            loaded_count += 1
                    
                    self.current_file_label.setText(f'Загружено: {os.path.basename(file_path)}')
                    self.products_file_label.setText(f'Загружен файл: {os.path.basename(file_path)}')
                    self.log_message(f'✅ Загружен файл: {os.path.basename(file_path)}')
                    self.log_message(f'📊 Загружено {loaded_count} позиций для сборки')
                    
                    # Показываем пример загруженных данных для проверки
                    if loaded_count > 0:
                        sample_barcode = list(self.required_products.keys())[0]
                        sample_data = self.required_products[sample_barcode]
                        self.log_message(f'Пример: ШК={sample_barcode}, Артикул="{sample_data["article"]}", Наименование="{sample_data["name"]}"')
                    
                    self.show_status('Файл загружен! Начинайте сканирование.', 'success')
                    
                    self.update_products_table()
                    self.barcode_input.setFocus()
                else:
                    self.log_message('❌ Не найдены обязательные колонки: штрихкод и количество')
                    self.show_status('Ошибка формата файла!', 'error')
                
                self.update_stats()
                self.auto_save()
                
        except Exception as e:
            self.log_message(f'❌ Ошибка загрузки файла: {str(e)}')
            self.show_status('Ошибка загрузки файла!', 'error')
    
    def is_product_required(self, barcode):
        """Проверяет, нужен ли товар и возвращает оставшееся количество"""
        return barcode in self.required_products
    
    def get_remaining_quantity(self, barcode):
        """Возвращает оставшееся количество для сканирования"""
        if barcode in self.required_products and barcode in self.scanned_counts:
            required = self.required_products[barcode]['quantity']
            scanned = self.scanned_counts[barcode]
            return max(0, required - scanned)
        return 0
    
    def change_search_type(self, search_type):
        """Изменение типа поиска"""
        self.current_search_type = search_type
        self.log_message(f'Изменен режим поиска на: {search_type}')
        
    def process_barcode(self):
        """Обработка отсканированного штрих-кода"""
        if not self.required_products:
            self.show_status('Сначала загрузите файл со списком товаров!', 'warning')
            return
            
        barcode = self.barcode_input.text().strip()
        
        if not barcode:
            self.show_status('Введите штрих-код!', 'warning')
            return
        
        is_required = self.is_product_required(barcode)
        
        if is_required:
            self.scanned_counts[barcode] = self.scanned_counts.get(barcode, 0) + 1
            required_qty = self.required_products[barcode]['quantity']
            scanned_qty = self.scanned_counts[barcode]
            remaining = self.get_remaining_quantity(barcode)
            
            product_info = self.get_product_info(barcode)
            
            # Добавляем в текущую коробку
            self.add_to_current_box(barcode, product_info)
            
            if scanned_qty <= required_qty:
                self.add_scanned_product(product_info, barcode, scanned_qty, required_qty, remaining)
                
                if remaining == 0:
                    self.play_sound('completed')
                    self.show_status(f'✅ ПОЗИЦИЯ ЗАВЕРШЕНА! {product_info.get("name", "Товар")}', 'success')
                    self.log_message(f'🎉 Завершена позиция: {barcode} ({scanned_qty}/{required_qty})')
                else:
                    self.play_sound('success')
                    self.show_status(f'✅ Сканировано: {scanned_qty}/{required_qty}. Осталось: {remaining}', 'success')
                    self.log_message(f'✅ Отсканирован: {barcode} ({scanned_qty}/{required_qty})')
            else:
                self.play_sound('error')
                self.show_status(f'⚠️ ПЕРЕБОР! Нужно: {required_qty}, отсканировано: {scanned_qty}', 'warning')
                self.log_message(f'⚠️ ПЕРЕБОР по позиции: {barcode} ({scanned_qty}/{required_qty})')
                self.add_scanned_product(product_info, barcode, scanned_qty, required_qty, remaining, is_over=True)
                
        else:
            self.play_sound('not_required')
            self.show_status('❌ Товар не входит в список сборки!', 'error')
            self.log_message(f'❌ Не нужен: {barcode}')
            self.add_unknown_product(barcode)
        
        if self.is_order_completed():
            self.play_sound('all_completed')
            self.show_status('🎉 ВЕСЬ ЗАКАЗ СОБРАН! УРА!', 'success')
            self.log_message('🎉 ВЕСЬ ЗАКАЗ УСПЕШНО СОБРАН!')
        
        if self.auto_scan_checkbox.isChecked():
            self.barcode_input.clear()
        self.barcode_input.setFocus()
        self.update_stats()
        self.update_box_display()
        self.update_products_table()
        self.auto_save()
    
    def get_product_info(self, barcode):
        """Получает информацию о товаре из загруженных данных"""
        if barcode in self.required_products:
            product_data = self.required_products[barcode]
            return {
                'article': product_data['article'],  # ПРАВИЛЬНЫЙ АРТИКУЛ
                'name': product_data['name'],
                'ozon_id': ''  # Можно добавить если есть в данных
            }
        return {'article': barcode, 'name': 'Товар', 'ozon_id': ''}
    
    def add_scanned_product(self, product_info, barcode, scanned_qty, required_qty, remaining, is_over=False):
        """Добавляет отсканированный товар в таблицу с ПРАВИЛЬНЫМ артикулом"""
        row_position = self.scanned_table.rowCount()
        self.scanned_table.insertRow(row_position)
        
        current_time = datetime.now().strftime("%H:%M:%S")
        
        if is_over:
            status = '⚠️ ПЕРЕБОР'
            progress = '❌'
        elif remaining == 0:
            status = '✅ ЗАВЕРШЕНО'
            progress = '🎉'
        else:
            status = '✅ В ПРОЦЕССЕ'
            progress = f'{scanned_qty}/{required_qty}'
        
        # ВАЖНО: используем правильный артикул из product_info
        table_data = [
            current_time, f'№{self.current_box_number}', self.current_search_type, barcode,
            product_info.get('article', ''),  # ПРАВИЛЬНЫЙ АРТИКУЛ
            product_info.get('name', 'Товар'),
            str(required_qty), str(scanned_qty), str(remaining),
            barcode, product_info.get('ozon_id', ''), status, progress
        ]
        
        for col, data in enumerate(table_data):
            item = QTableWidgetItem(data)
            self.scanned_table.setItem(row_position, col, item)
        
        # Цветовая индикация
        if is_over:
            bg_color = QColor(255, 200, 200)
        elif remaining == 0:
            bg_color = QColor(200, 255, 200)
        else:
            bg_color = QColor(200, 230, 255)
        
        for col in range(13):
            item = self.scanned_table.item(row_position, col)
            if item:
                item.setBackground(bg_color)
                item.setFlags(item.flags() & ~Qt.ItemIsEditable)
        
        self.scanned_table.scrollToBottom()
    
    def add_unknown_product(self, barcode):
        """Добавляет неизвестный товар в таблицу"""
        row_position = self.scanned_table.rowCount()
        self.scanned_table.insertRow(row_position)
        
        current_time = datetime.now().strftime("%H:%M:%S")
        
        table_data = [
            current_time, f'№{self.current_box_number}', self.current_search_type, barcode,
            'Неизвестно', 'Товар не в списке сборки', 
            '0', '1', '0', barcode, '', '❌ НЕ НУЖЕН', '❌'
        ]
        
        for col, data in enumerate(table_data):
            item = QTableWidgetItem(data)
            self.scanned_table.setItem(row_position, col, item)
        
        for col in range(13):
            item = self.scanned_table.item(row_position, col)
            if item:
                item.setBackground(QColor(255, 200, 200))
                item.setFlags(item.flags() & ~Qt.ItemIsEditable)
        
        self.scanned_table.scrollToBottom()
    
    def is_order_completed(self):
        """Проверяет, полностью ли собран заказ"""
        if not self.required_products:
            return False
            
        for barcode, product_data in self.required_products.items():
            scanned = self.scanned_counts.get(barcode, 0)
            required = product_data['quantity']
            if scanned < required:
                return False
        return True
    
    def update_stats(self):
        """Обновление статистики"""
        if not self.required_products:
            self.total_required_label.setText('Всего позиций: 0')
            self.completed_positions_label.setText('Собрано позиций: 0')
            self.total_items_label.setText('Всего товаров: 0')
            self.scanned_items_label.setText('Отсканировано: 0')
            self.completion_label.setText('Выполнено: 0%')
            self.progress_bar.setValue(0)
            return
        
        total_positions = len(self.required_products)
        completed_positions = 0
        total_items_required = 0
        total_items_scanned = 0
        
        for barcode, product_data in self.required_products.items():
            scanned = self.scanned_counts.get(barcode, 0)
            required = product_data['quantity']
            total_items_required += required
            total_items_scanned += scanned
            if scanned >= required:
                completed_positions += 1
        
        # Исправление ошибки с делением на ноль и преобразованием типов
        if total_positions > 0:
            completion_percent = int((completed_positions / total_positions * 100))
        else:
            completion_percent = 0
        
        self.total_required_label.setText(f'Всего позиций: {total_positions}')
        self.completed_positions_label.setText(f'Собрано позиций: {completed_positions}')
        self.total_items_label.setText(f'Всего товаров: {total_items_required}')
        self.scanned_items_label.setText(f'Отсканировано: {total_items_scanned}')
        self.completion_label.setText(f'Выполнено: {completion_percent}%')
        
        # Обновляем прогресс-бар
        self.progress_bar.setValue(completion_percent)
        if completion_percent == 100:
            self.progress_bar.setStyleSheet("QProgressBar::chunk { background-color: #4CAF50; }")
        elif completion_percent >= 75:
            self.progress_bar.setStyleSheet("QProgressBar::chunk { background-color: #FF9800; }")
        else:
            self.progress_bar.setStyleSheet("QProgressBar::chunk { background-color: #2196F3; }")
    
    def update_products_table(self):
        """Обновление таблицы товаров"""
        if not self.required_products:
            self.products_table.setRowCount(0)
            return
        
        self.products_table.setRowCount(len(self.required_products))
        
        for row, (barcode, product_data) in enumerate(self.required_products.items()):
            required_qty = product_data['quantity']
            scanned_qty = self.scanned_counts.get(barcode, 0)
            article = product_data['article']
            name = product_data['name']
            
            # Определяем статус
            if scanned_qty >= required_qty:
                status = "✅ ЗАВЕРШЕНО"
                status_color = QColor(200, 255, 200)
            elif scanned_qty > 0:
                status = "⏳ В ПРОЦЕССЕ"
                status_color = QColor(200, 230, 255)
            else:
                status = "❌ НЕ НАЧАТО"
                status_color = QColor(255, 230, 200)
            
            # Заполняем строку - ВАЖНО: в столбце "Артикул" теперь правильные данные
            self.products_table.setItem(row, 0, QTableWidgetItem(barcode))
            self.products_table.setItem(row, 1, QTableWidgetItem(article))  # Правильный артикул
            self.products_table.setItem(row, 2, QTableWidgetItem(name))
            self.products_table.setItem(row, 3, QTableWidgetItem(str(required_qty)))
            self.products_table.setItem(row, 4, QTableWidgetItem(str(scanned_qty)))
            self.products_table.setItem(row, 5, QTableWidgetItem(status))
            
            # Применяем цвет статуса
            for col in range(6):
                item = self.products_table.item(row, col)
                if item:
                    item.setBackground(status_color)
    
    def update_boxes_table(self):
        """Обновление таблицы коробок"""
        self.boxes_table.setRowCount(len(self.boxes_data))
        
        for row, (box_number, box_data) in enumerate(self.boxes_data.items()):
            items_count = sum(data['count'] for data in box_data.values())
            limit = self.box_limits.get(box_number, self.box_item_limit)
            status = "✅ Заполнена" if items_count >= limit else "⏳ В процессе"
            
            self.boxes_table.setItem(row, 0, QTableWidgetItem(f'№{box_number}'))
            self.boxes_table.setItem(row, 1, QTableWidgetItem(str(items_count)))
            self.boxes_table.setItem(row, 2, QTableWidgetItem(str(limit)))
            self.boxes_table.setItem(row, 3, QTableWidgetItem(status))
            
            # Кнопка экспорта
            export_button = QPushButton('Экспорт')
            export_button.clicked.connect(lambda checked, bn=box_number: self.export_box(bn))
            self.boxes_table.setCellWidget(row, 4, export_button)
            
            # Кнопка удаления товара
            if box_data:  # Только если в коробке есть товары
                remove_button = QPushButton('Удалить товар')
                remove_button.clicked.connect(lambda checked, bn=box_number: self.show_remove_dialog(bn))
                self.boxes_table.setCellWidget(row, 5, remove_button)
            else:
                self.boxes_table.setItem(row, 5, QTableWidgetItem('Нет товаров'))
    
    def show_remove_dialog(self, box_number):
        """Показывает диалог для удаления товара из коробки"""
        if box_number not in self.boxes_data or not self.boxes_data[box_number]:
            QMessageBox.information(self, 'Информация', 'Коробка пуста!')
            return
        
        # Создаем список товаров для выбора
        items = []
        for barcode, data in self.boxes_data[box_number].items():
            product_info = data['product_info']
            count = data['count']
            items.append(f"{barcode} - {product_info.get('name', 'Товар')} (x{count})")
        
        item, ok = QInputDialog.getItem(
            self, 
            'Удаление товара', 
            f'Выберите товар для удаления из коробки №{box_number}:', 
            items, 
            0, 
            False
        )
        
        if ok and item:
            # Извлекаем штрих-код из выбранного элемента
            barcode = item.split(' - ')[0]
            self.remove_from_box(box_number, barcode)
    
    def remove_from_box(self, box_number, barcode):
        """Удаление товара из коробки"""
        if box_number in self.boxes_data and barcode in self.boxes_data[box_number]:
            # Уменьшаем счетчики
            count = self.boxes_data[box_number][barcode]['count']
            self.boxes_data[box_number][barcode]['count'] -= 1
            self.current_box_items -= 1
            
            # Уменьшаем общий счетчик сканирований
            if barcode in self.scanned_counts:
                self.scanned_counts[barcode] = max(0, self.scanned_counts[barcode] - 1)
            
            # Если количество стало 0, удаляем запись
            if self.boxes_data[box_number][barcode]['count'] <= 0:
                del self.boxes_data[box_number][barcode]
            
            self.log_message(f'🗑️ Удален товар {barcode} из коробки №{box_number}')
            self.update_box_display()
            self.update_boxes_table()
            self.update_stats()
            self.update_products_table()
            self.auto_save()
            
            # Обновляем таблицу сканирования
            self.update_scan_table_after_removal(barcode)
    
    def update_scan_table_after_removal(self, barcode):
        """Обновление таблицы сканирования после удаления товара"""
        # Находим последнюю запись с этим штрих-кодом и удаляем ее
        for row in range(self.scanned_table.rowCount() - 1, -1, -1):
            barcode_item = self.scanned_table.item(row, 3)  # Столбец "Код"
            if barcode_item and barcode_item.text() == barcode:
                self.scanned_table.removeRow(row)
                break
    
    def update_stats_display(self):
        """Обновление отображения статистики"""
        # Общая статистика
        overall_stats = "📊 ОБЩАЯ СТАТИСТИКА СБОРКИ\n\n"
        
        if self.required_products:
            total_positions = len(self.required_products)
            completed_positions = 0
            total_items_required = 0
            total_items_scanned = 0
            
            for barcode, product_data in self.required_products.items():
                scanned = self.scanned_counts.get(barcode, 0)
                required = product_data['quantity']
                total_items_required += required
                total_items_scanned += scanned
                if scanned >= required:
                    completed_positions += 1
            
            # Исправление ошибки с делением
            if total_positions > 0:
                completion_percent = int((completed_positions / total_positions * 100))
            else:
                completion_percent = 0
            
            overall_stats += f"• Всего позиций: {total_positions}\n"
            overall_stats += f"• Собрано позиций: {completed_positions}\n"
            overall_stats += f"• Всего товаров: {total_items_required}\n"
            overall_stats += f"• Отсканировано: {total_items_scanned}\n"
            overall_stats += f"• Выполнено: {completion_percent}%\n"
            overall_stats += f"• Статус: {'🎉 ЗАВЕРШЕНО' if self.is_order_completed() else '⏳ В ПРОЦЕССЕ'}\n"
        else:
            overall_stats += "Файл с товарами не загружен\n"
        
        self.overall_stats_text.setPlainText(overall_stats)
        
        # Статистика по коробкам
        boxes_stats = "📦 СТАТИСТИКА ПО КОРОБКАМ\n\n"
        
        if self.boxes_data:
            total_boxes = len(self.boxes_data)
            filled_boxes = sum(1 for box_data in self.boxes_data.values() if any(box_data.values()))
            total_items_in_boxes = sum(sum(data['count'] for data in box_data.values()) for box_data in self.boxes_data.values())
            
            boxes_stats += f"• Всего коробок: {total_boxes}\n"
            boxes_stats += f"• Заполненных коробок: {filled_boxes}\n"
            boxes_stats += f"• Всего товаров в коробках: {total_items_in_boxes}\n\n"
            
            for box_number, box_data in sorted(self.boxes_data.items()):
                items_count = sum(data['count'] for data in box_data.values())
                limit = self.box_limits.get(box_number, self.box_item_limit)
                status = "✅ Заполнена" if items_count >= limit else "⏳ В процессе"
                boxes_stats += f"Коробка №{box_number}: {items_count}/{limit} товаров ({status})\n"
        else:
            boxes_stats += "Коробки не созданы\n"
        
        self.boxes_stats_text.setPlainText(boxes_stats)
    
    def export_current_box(self):
        """Экспорт текущей коробки в Excel"""
        if self.current_box_number not in self.boxes_data or not self.boxes_data[self.current_box_number]:
            QMessageBox.warning(self, 'Предупреждение', 'Текущая коробка пуста!')
            return
        
        self.export_box(self.current_box_number)
    
    def export_selected_box(self):
        """Экспорт выбранной коробки из таблицы"""
        current_row = self.boxes_table.currentRow()
        if current_row == -1:
            QMessageBox.warning(self, 'Предупреждение', 'Выберите коробку из таблицы!')
            return
        
        box_number_item = self.boxes_table.item(current_row, 0)
        if box_number_item:
            box_number = int(box_number_item.text().replace('№', ''))
            self.export_box(box_number)
    
    def export_box(self, box_number):
        """Экспорт конкретной коробки"""
        try:
            if box_number not in self.boxes_data:
                QMessageBox.warning(self, 'Предупреждение', f'Коробка №{box_number} не найдена!')
                return
            
            file_path, _ = QFileDialog.getSaveFileName(
                self,
                f'Сохранить коробку №{box_number}',
                f'коробка_{box_number}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
                'Excel Files (*.xlsx)'
            )
            
            if file_path:
                export_data = []
                for barcode, data in self.boxes_data[box_number].items():
                    product_info = data['product_info']
                    count = data['count']
                    
                    export_data.append({
                        'Коробка': f'№{box_number}',
                        'Штрихкод': barcode,
                        'Артикул': product_info.get('article', ''),
                        'Наименование': product_info.get('name', ''),
                        'Количество в коробке': count,
                        'Ozon ID': product_info.get('ozon_id', ''),
                        'Дата упаковки': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    })
                
                df = pd.DataFrame(export_data)
                df.to_excel(file_path, index=False)
                self.log_message(f'📦 Коробка №{box_number} экспортирована в: {file_path}')
                QMessageBox.information(self, 'Успех', f'Коробка №{box_number} экспортирована!')
                
        except Exception as e:
            QMessageBox.critical(self, 'Ошибка', f'Ошибка экспорта: {str(e)}')
            self.log_message(f'❌ Ошибка экспорта коробки: {str(e)}')
    
    def export_all_boxes(self):
        """Экспорт всех коробок"""
        if not self.boxes_data:
            QMessageBox.warning(self, 'Предупреждение', 'Нет данных коробок для экспорта!')
            return
        
        try:
            file_path, _ = QFileDialog.getSaveFileName(
                self,
                'Сохранить все коробки',
                f'все_коробки_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
                'Excel Files (*.xlsx)'
            )
            
            if file_path:
                with pd.ExcelWriter(file_path) as writer:
                    for box_number, box_data in self.boxes_data.items():
                        if box_data:  # Только непустые коробки
                            export_data = []
                            for barcode, data in box_data.items():
                                product_info = data['product_info']
                                count = data['count']
                                
                                export_data.append({
                                    'Коробка': f'№{box_number}',
                                    'Штрихкод': barcode,
                                    'Артикул': product_info.get('article', ''),
                                    'Наименование': product_info.get('name', ''),
                                    'Количество в коробке': count,
                                    'Ozon ID': product_info.get('ozon_id', ''),
                                    'Дата упаковки': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                                })
                            
                            df = pd.DataFrame(export_data)
                            df.to_excel(writer, sheet_name=f'Коробка_{box_number}', index=False)
                
                self.log_message(f'📊 Все коробки экспортированы в: {file_path}')
                QMessageBox.information(self, 'Успех', f'Все коробки экспортированы!')
                
        except Exception as e:
            QMessageBox.critical(self, 'Ошибка', f'Ошибка экспорта: {str(e)}')
            self.log_message(f'❌ Ошибка экспорта всех коробок: {str(e)}')
    
    def rename_current_box(self):
        """Переименование текущей коробки"""
        new_number, ok = QInputDialog.getInt(self, 'Переименовать коробку', 
                                           'Введите новый номер коробки:', 
                                           self.current_box_number, 1, 1000, 1)
        if ok:
            old_number = self.current_box_number
            if new_number != old_number:
                if new_number in self.boxes_data:
                    QMessageBox.warning(self, 'Ошибка', 'Коробка с таким номером уже существует!')
                    return
                
                # Обновляем данные
                self.boxes_data[new_number] = self.boxes_data.pop(old_number)
                self.box_limits[new_number] = self.box_limits.pop(old_number)
                self.current_box_number = new_number
                
                self.update_box_display()
                self.log_message(f'📦 Коробка переименована: №{old_number} -> №{new_number}')
                self.auto_save()
    
    def delete_current_box(self):
        """Удаление текущей коробки"""
        if self.current_box_number not in self.boxes_data:
            return
            
        reply = QMessageBox.question(self, 'Подтверждение', 
                                   f'Удалить коробку №{self.current_box_number}?',
                                   QMessageBox.Yes | QMessageBox.No)
        
        if reply == QMessageBox.Yes:
            # Удаляем коробку
            del self.boxes_data[self.current_box_number]
            if self.current_box_number in self.box_limits:
                del self.box_limits[self.current_box_number]
            
            # Создаем новую текущую коробку
            self.create_new_box()
            self.log_message(f'🗑️ Коробка №{self.current_box_number} удалена')
            self.auto_save()
    
    def show_status(self, message, status_type):
        """Показать статус"""
        colors = {'success': '#4CAF50', 'error': '#f44336', 'warning': '#ff9800'}
        color = colors.get(status_type, '#e0e0e0')
        self.status_label.setStyleSheet(f'padding: 10px; background-color: {color}; color: white; border-radius: 5px;')
        self.status_label.setText(message)
        QTimer.singleShot(3000, self.reset_status)
    
    def reset_status(self):
        """Сброс статуса"""
        if self.required_products:
            self.status_label.setStyleSheet('padding: 10px; background-color: #e0e0e0; border-radius: 5px;')
            self.status_label.setText('Готов к сканированию. Режим: Поиск по штрихкоду')
        else:
            self.status_label.setText('Загрузите файл со списком товаров для начала работы')
    
    def log_message(self, message):
        """Добавление в лог"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.append(f'[{timestamp}] {message}')
        self.log_text.verticalScrollBar().setValue(self.log_text.verticalScrollBar().maximum())
    
    def clear_scanned_data(self):
        """Очистка данных сканирования"""
        if not self.scanned_counts:
            return
            
        reply = QMessageBox.question(self, 'Подтверждение', 
                                   'Очистить все данные сканирования?',
                                   QMessageBox.Yes | QMessageBox.No)
        
        if reply == QMessageBox.Yes:
            self.scanned_table.setRowCount(0)
            self.scanned_counts.clear()
            # Сбрасываем счетчики
            for barcode in self.required_products.keys():
                self.scanned_counts[barcode] = 0
            
            # Очищаем коробки
            self.boxes_data.clear()
            self.box_limits.clear()
            self.current_box_number = 1
            self.box_counter = 1
            self.current_box_items = 0
            
            self.log_text.clear()
            self.reset_status()
            self.update_stats()
            self.update_box_display()
            self.update_products_table()
            self.log_message('🗑️ Все данные сканирования очищены')
            self.auto_save()
    
    def closeEvent(self, event):
        """Сохранение данных при закрытии программы"""
        if self.auto_save_checkbox.isChecked():
            self.save_data()
        event.accept()

def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    window = BarcodeScannerApp()
    window.showMaximized()
    sys.exit(app.exec_())

if __name__ == '__main__':
    main()
