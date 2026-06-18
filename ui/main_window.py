import os
import sys
from PySide6.QtWidgets import (QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
                               QPushButton, QFileDialog, QTableWidget, QTableWidgetItem,
                               QTextEdit, QLabel, QProgressBar, QMessageBox, QHeaderView,
                               QRadioButton, QButtonGroup, QGroupBox, QFrame, QAbstractItemView,
                               QLineEdit, QGridLayout, QStackedWidget, QApplication, QComboBox)
from PySide6.QtCore import Qt, QSettings
from PySide6.QtGui import QPixmap
from services.excel_processor import ExcelProcessor
from services.word_generator import WordGenerator
from services.ai_rewrite import AIRewriter

def obtener_ruta_recursos(ruta_relativa):
    try:
        ruta_base = sys._MEIPASS
    except Exception:
        ruta_base = os.path.abspath(".")
    return os.path.join(ruta_base, ruta_relativa)

EXACT_MATCH_STYLE = """
QMainWindow, QWidget#MainContainer { background-color: #f3f4f6; color: #1f2937; font-family: 'Segoe UI', Arial, sans-serif; }
QFrame#Sidebar { background-color: #1e1e2d; border-right: 1px solid #111827; }
QPushButton.NavButton { background-color: transparent; color: #9ca3af; text-align: left; padding: 12px 20px; font-size: 14px; font-weight: 500; border: none; border-radius: 8px; margin: 2px 12px; }
QPushButton.NavButton:hover { background-color: #2a2a3f; color: #ffffff; }
QPushButton.NavButton:checked { background-color: #3b82f6; color: #ffffff; font-weight: bold; }
QFrame#Card { background-color: #ffffff; border-radius: 10px; border: 1px solid #e5e7eb; }
QTableWidget { border: 1px solid #e5e7eb; border-radius: 6px; background-color: #ffffff; alternate-background-color: #f9fafb; color: #1f2937; selection-background-color: #bfdbfe; selection-color: #1e3a8a; font-size: 13px; gridline-color: #e5e7eb; }
QHeaderView::section { background-color: #f3f4f6; border: none; border-bottom: 2px solid #cbd5e1; padding: 8px; font-weight: bold; color: #4b5563; }
QTextEdit, QLineEdit, QComboBox { border: 1px solid #d1d5db; border-radius: 6px; padding: 8px; background-color: #f9fafb; font-size: 13px; color: #1f2937; }
QTextEdit:focus, QLineEdit:focus, QComboBox:focus { border: 1px solid #3b82f6; background-color: #ffffff; }
QTextEdit#Consola { background-color: #111827; color: #10b981; font-family: Consolas, monospace; border: 1px solid #374151; }
QPushButton.ActionBtn { background-color: #3b82f6; color: white; border-radius: 6px; padding: 8px 15px; font-size: 13px; font-weight: bold; border: none; }
QPushButton.ActionBtn:hover { background-color: #2563eb; }
QPushButton#GenerateBtn { background-color: #10b981; color: white; font-size: 14px; font-weight: bold; padding: 12px; border-radius: 6px; border: none; }
QPushButton#GenerateBtn:hover { background-color: #059669; }
QPushButton#GenerateBtn:disabled { background-color: #d1d5db; color: #9ca3af; }
QLabel#Title { font-size: 24px; font-weight: 800; color: #111827; }
QLabel#Subtitle { font-size: 15px; font-weight: bold; color: #3b82f6; }
QLabel#FormLabel { font-size: 12px; font-weight: bold; color: #4b5563; }
QProgressBar { border: 1px solid #e5e7eb; border-radius: 6px; text-align: center; background-color: #f3f4f6; color: #1f2937; font-weight: bold; height: 20px; }
QProgressBar::chunk { background-color: #3b82f6; border-radius: 5px; }
"""

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Sistema de Gestión Judicial - Extern IA")
        self.resize(1400, 850)
        self.setStyleSheet(EXACT_MATCH_STYLE)

        self.excel_processor = ExcelProcessor()
        self.word_generator = WordGenerator()
        self.settings = QSettings("LexSystem", "WorkspacePro")

        self.current_records_constancias = []
        self.modified_texts_constancias = {}
        self.output_dir_constancias = ""
        self._is_updating_preview_constancias = False

        self.current_records_archivos = []
        self.mod_hechos_a = {}
        self.mod_actividades_a = {}
        self.output_dir_archivos = ""
        self._is_updating_preview_archivos = False

        self.setup_ui()

    def setup_ui(self):
        self.main_widget = QWidget()
        self.main_widget.setObjectName("MainContainer")
        self.setCentralWidget(self.main_widget)
        main_layout = QHBoxLayout(self.main_widget)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        self.sidebar = QFrame()
        self.sidebar.setObjectName("Sidebar")
        self.sidebar.setFixedWidth(260)
        sidebar_layout = QVBoxLayout(self.sidebar)
        sidebar_layout.setContentsMargins(0, 30, 0, 30)
        sidebar_layout.setSpacing(5)

        self.lbl_logo = QLabel()
        self.lbl_logo.setAlignment(Qt.AlignCenter)
        logo_path = obtener_ruta_recursos(os.path.join("assets", "logo.png"))
        if os.path.exists(logo_path):
            pixmap = QPixmap(logo_path)
            self.lbl_logo.setPixmap(pixmap.scaled(200, 80, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
        else:
            self.lbl_logo.setText("⚖️ EXTERN IA")
            self.lbl_logo.setStyleSheet("color: white; font-size: 18px; font-weight: bold;")
        sidebar_layout.addWidget(self.lbl_logo)
        sidebar_layout.addSpacing(30)

        self.btn_constancias = QPushButton("Constancias")
        self.btn_archivos = QPushButton("Órdenes de Archivo")
        self.btn_acusacion = QPushButton("Escritos de acusación")

        sidebar_layout.addWidget(self.btn_constancias)
        sidebar_layout.addWidget(self.btn_archivos)
        sidebar_layout.addWidget(self.btn_acusacion)
        sidebar_layout.addSpacing(20)

        self.btn_ayuda = QPushButton("Ayuda")
        self.btn_soporte = QPushButton("Soporte")
        self.btn_ajustes = QPushButton("Ajustes")
        self.btn_cuenta = QPushButton("Mi cuenta")

        self.nav_buttons = [
            self.btn_constancias, self.btn_archivos, self.btn_acusacion,
            self.btn_ayuda, self.btn_soporte, self.btn_ajustes, self.btn_cuenta
        ]

        for btn in self.nav_buttons:
            if btn in [self.btn_ayuda, self.btn_soporte, self.btn_ajustes, self.btn_cuenta]:
                sidebar_layout.addWidget(btn)
            btn.setProperty("class", "NavButton")
            btn.setCheckable(True)
            btn.clicked.connect(self.on_nav_clicked)

        sidebar_layout.addStretch()

        self.stacked_widget = QStackedWidget()
        self.page_constancias = self.create_constancias_page()
        self.page_archivos = self.create_archivos_page()
        self.page_acusaciones = self.create_placeholder_page("Módulo: Escritos de Acusación", "En desarrollo para escritos.")
        self.page_ayuda = self.create_placeholder_page("Ayuda", "Sección de ayuda.")
        self.page_soporte = self.create_placeholder_page("Soporte", "Sección de soporte técnico.")
        self.page_ajustes = self.create_ajustes_page()
        self.page_cuenta = self.create_placeholder_page("Mi cuenta", "Perfil de usuario.")

        self.stacked_widget.addWidget(self.page_constancias)
        self.stacked_widget.addWidget(self.page_archivos)
        self.stacked_widget.addWidget(self.page_acusaciones)
        self.stacked_widget.addWidget(self.page_ayuda)
        self.stacked_widget.addWidget(self.page_soporte)
        self.stacked_widget.addWidget(self.page_ajustes)
        self.stacked_widget.addWidget(self.page_cuenta)

        main_layout.addWidget(self.sidebar)
        main_layout.addWidget(self.stacked_widget)
        self.btn_constancias.setChecked(True)
        self.stacked_widget.setCurrentIndex(0)

    def on_nav_clicked(self):
        sender = self.sender()
        for btn in self.nav_buttons:
            btn.setChecked(False)
        sender.setChecked(True)
        if sender == self.btn_constancias: self.stacked_widget.setCurrentIndex(0)
        elif sender == self.btn_archivos: self.stacked_widget.setCurrentIndex(1)
        elif sender == self.btn_acusacion: self.stacked_widget.setCurrentIndex(2)
        elif sender == self.btn_ayuda: self.stacked_widget.setCurrentIndex(3)
        elif sender == self.btn_soporte: self.stacked_widget.setCurrentIndex(4)
        elif sender == self.btn_ajustes: self.stacked_widget.setCurrentIndex(5)
        elif sender == self.btn_cuenta: self.stacked_widget.setCurrentIndex(6)

    def create_placeholder_page(self, title_text, desc_text):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(30, 30, 30, 30)
        frame = QFrame()
        frame.setObjectName("Card")
        frame_layout = QVBoxLayout(frame)
        title = QLabel(title_text)
        title.setObjectName("Title")
        title.setAlignment(Qt.AlignCenter)
        desc = QLabel(desc_text + "\n\n[Próximamente]")
        desc.setStyleSheet("color: #6b7280; font-size: 14px;")
        desc.setAlignment(Qt.AlignCenter)
        frame_layout.addStretch()
        frame_layout.addWidget(title)
        frame_layout.addWidget(desc)
        frame_layout.addStretch()
        layout.addWidget(frame)
        return page

    # --- AJUSTES Y DATOS GLOBALES DEL SERVIDOR ---
    def create_ajustes_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(30, 30, 30, 30)
        layout.setSpacing(20)

        title = QLabel("Ajustes Globales y Datos del Servidor")
        title.setObjectName("Title")
        layout.addWidget(title)

        card = QFrame()
        card.setObjectName("Card")
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(25, 25, 25, 25)

        lbl_ia = QLabel("Configuración de Inteligencia Artificial (Groq)")
        lbl_ia.setObjectName("Subtitle")
        card_layout.addWidget(lbl_ia)

        self.txt_global_api_key = QLineEdit()
        self.txt_global_api_key.setPlaceholderText("Pega aquí tu API Key de Groq...")
        self.txt_global_api_key.setEchoMode(QLineEdit.Password)
        self.txt_global_api_key.setText(str(self.settings.value("api_key", "")))
        card_layout.addWidget(self.txt_global_api_key)

        card_layout.addSpacing(15)
        lbl_srv = QLabel("Datos Oficiales del Servidor (Se guardarán para todos los módulos)")
        lbl_srv.setObjectName("Subtitle")
        card_layout.addWidget(lbl_srv)

        grid_srv = QGridLayout()
        grid_srv.setSpacing(10)
        fields = [
            ("Nombres y Apellidos:", "txt_srv_nombre", self.settings.value("srv_nombre", ""), 0, 0, 1, 3),
            ("Dirección Oficina:", "txt_srv_direccion", self.settings.value("srv_direccion", ""), 1, 0, 1, 1),
            ("Oficina No.:", "txt_srv_oficina", self.settings.value("srv_oficina", ""), 1, 2, 3, 1),
            ("Departamento:", "txt_srv_depto", self.settings.value("srv_depto", ""), 2, 0, 1, 1),
            ("Municipio:", "txt_srv_muni", self.settings.value("srv_muni", ""), 2, 2, 3, 1),
            ("Teléfono:", "txt_srv_telefono", self.settings.value("srv_telefono", ""), 3, 0, 1, 1),
            ("Correo Electrónico:", "txt_srv_correo", self.settings.value("srv_correo", ""), 3, 2, 3, 1),
            ("Unidad Receptora:", "txt_srv_unidad", self.settings.value("srv_unidad", ""), 4, 0, 1, 1),
            ("No. Fiscalía/Cargo:", "txt_srv_fiscalia", self.settings.value("srv_fiscalia", ""), 4, 2, 3, 1),
        ]
        for lbl_txt, var_name, def_val, r, c_lbl, c_txt, span in fields:
            lbl = QLabel(lbl_txt)
            lbl.setObjectName("FormLabel")
            txt = QLineEdit(str(def_val))
            setattr(self, var_name, txt)
            grid_srv.addWidget(lbl, r, c_lbl)
            grid_srv.addWidget(txt, r, c_txt, 1, span)
        card_layout.addLayout(grid_srv)

        card_layout.addSpacing(15)
        lbl_sig = QLabel("Firma Gráfica (Aplicará a todos los documentos)")
        lbl_sig.setObjectName("Subtitle")
        card_layout.addWidget(lbl_sig)

        sig_layout = QHBoxLayout()
        self.txt_signature_global = QLineEdit(str(self.settings.value("signature_path", "")))
        self.txt_signature_global.setReadOnly(True)
        sig_layout.addWidget(self.txt_signature_global)

        btn_sig = QPushButton("Examinar Firma")
        btn_sig.setStyleSheet("background-color: #4b5563; color: white; border-radius: 6px; padding: 6px 15px;")
        btn_sig.clicked.connect(self.select_signature_global)
        sig_layout.addWidget(btn_sig)
        card_layout.addLayout(sig_layout)

        card_layout.addSpacing(20)
        btn_save = QPushButton("💾 Guardar y Aplicar Ajustes")
        btn_save.setProperty("class", "ActionBtn")
        btn_save.clicked.connect(self.save_global_settings)
        card_layout.addWidget(btn_save)

        card_layout.addStretch()
        layout.addWidget(card)
        return page

    def select_signature_global(self):
        path, _ = QFileDialog.getOpenFileName(self, "Seleccionar Firma", "", "Imágenes (*.png *.jpg *.jpeg)")
        if path:
            self.txt_signature_global.setText(path)

    def save_global_settings(self):
        self.settings.setValue("api_key", self.txt_global_api_key.text().strip())
        self.settings.setValue("signature_path", self.txt_signature_global.text().strip())
        self.settings.setValue("srv_nombre", self.txt_srv_nombre.text())
        self.settings.setValue("srv_direccion", self.txt_srv_direccion.text())
        self.settings.setValue("srv_oficina", self.txt_srv_oficina.text())
        self.settings.setValue("srv_depto", self.txt_srv_depto.text())
        self.settings.setValue("srv_muni", self.txt_srv_muni.text())
        self.settings.setValue("srv_telefono", self.txt_srv_telefono.text())
        self.settings.setValue("srv_correo", self.txt_srv_correo.text())
        self.settings.setValue("srv_unidad", self.txt_srv_unidad.text())
        self.settings.setValue("srv_fiscalia", self.txt_srv_fiscalia.text())
        QMessageBox.information(self, "Ajustes Guardados", "Los datos del servidor y la configuración han sido guardados para futuros usos.")

    def get_server_data(self):
        return {
            'srv_nombre': self.txt_srv_nombre.text(),
            'srv_direccion': self.txt_srv_direccion.text(),
            'srv_oficina': self.txt_srv_oficina.text(),
            'srv_depto': self.txt_srv_depto.text(),
            'srv_muni': self.txt_srv_muni.text(),
            'srv_telefono': self.txt_srv_telefono.text(),
            'srv_correo': self.txt_srv_correo.text(),
            'srv_unidad': self.txt_srv_unidad.text(),
            'srv_fiscalia': self.txt_srv_fiscalia.text(),
        }

    # --- CONSTANCIAS ---
    def create_constancias_page(self):
        page = QWidget()
        layout = QHBoxLayout(page)

        left_card = QFrame()
        left_card.setObjectName("Card")
        left_layout = QVBoxLayout(left_card)

        lbl_t1 = QLabel("1. Cargar Excel")
        lbl_t1.setObjectName("Subtitle")
        left_layout.addWidget(lbl_t1)

        btn_load = QPushButton("Cargar Archivo Excel")
        btn_load.setProperty("class", "ActionBtn")
        btn_load.clicked.connect(self.load_excel_constancias)
        left_layout.addWidget(btn_load)

        btn_del = QPushButton("🗑️ Quitar Seleccionados")
        btn_del.setStyleSheet("background-color: #ef4444; color: white; padding: 6px; border-radius: 6px; font-weight: bold;")
        btn_del.clicked.connect(self.remove_selected_constancias)
        left_layout.addWidget(btn_del)

        self.table_c = QTableWidget()
        self.table_c.setColumnCount(5)
        self.table_c.setHorizontalHeaderLabels(["Sel.", "Noticia Criminal", "Nombre", "Resultado", "Estado"])
        self.table_c.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table_c.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table_c.setAlternatingRowColors(True)
        self.table_c.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_c.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table_c.itemSelectionChanged.connect(self.on_record_selected_constancias)
        left_layout.addWidget(self.table_c)
        layout.addWidget(left_card, 5)

        right_card = QFrame()
        right_card.setObjectName("Card")
        right_layout = QVBoxLayout(right_card)

        lbl_t2 = QLabel("2. Descripción del Asunto")
        lbl_t2.setObjectName("Subtitle")
        right_layout.addWidget(lbl_t2)

        self.text_preview_c = QTextEdit()
        self.text_preview_c.textChanged.connect(self.on_text_preview_changed_constancias)
        right_layout.addWidget(self.text_preview_c)

        ai_btns = QHBoxLayout()
        btn_ai_1 = QPushButton("✨ Mejorar Actual")
        btn_ai_1.setStyleSheet("background-color: #8b5cf6; color: white; padding: 8px; border-radius: 6px;")
        btn_ai_1.clicked.connect(self.improve_single_with_ai_constancias)
        ai_btns.addWidget(btn_ai_1)

        btn_ai_2 = QPushButton("🚀 Mejorar Seleccionados")
        btn_ai_2.setStyleSheet("background-color: #d946ef; color: white; padding: 8px; border-radius: 6px;")
        btn_ai_2.clicked.connect(self.improve_all_with_ai_constancias)
        ai_btns.addWidget(btn_ai_2)
        right_layout.addLayout(ai_btns)

        lbl_t3 = QLabel("3. Exportación")
        lbl_t3.setObjectName("Subtitle")
        right_layout.addWidget(lbl_t3)

        fmt_lay = QHBoxLayout()
        self.rb_word_c = QRadioButton("Word")
        self.rb_pdf_c = QRadioButton("PDF")
        self.rb_word_c.setChecked(True)
        fmt_lay.addWidget(self.rb_word_c)
        fmt_lay.addWidget(self.rb_pdf_c)
        right_layout.addLayout(fmt_lay)

        folder_lay = QHBoxLayout()
        self.txt_folder_c = QLineEdit()
        self.txt_folder_c.setReadOnly(True)
        btn_fold = QPushButton("Carpeta Destino")
        btn_fold.clicked.connect(lambda: self.select_folder("constancias"))
        folder_lay.addWidget(self.txt_folder_c)
        folder_lay.addWidget(btn_fold)
        right_layout.addLayout(folder_lay)

        self.btn_gen_c = QPushButton("Generar Documentos")
        self.btn_gen_c.setObjectName("GenerateBtn")
        self.btn_gen_c.clicked.connect(self.generate_documents_constancias)
        self.btn_gen_c.setEnabled(False)
        right_layout.addWidget(self.btn_gen_c)

        self.prog_c = QProgressBar()
        self.prog_c.setValue(0)
        right_layout.addWidget(self.prog_c)

        self.log_c_box = QTextEdit()
        self.log_c_box.setObjectName("Consola")
        self.log_c_box.setMaximumHeight(60)
        right_layout.addWidget(self.log_c_box)

        layout.addWidget(right_card, 5)
        return page

    # --- ARCHIVOS ---
    def create_archivos_page(self):
        page = QWidget()
        layout = QHBoxLayout(page)

        left_card = QFrame()
        left_card.setObjectName("Card")
        left_layout = QVBoxLayout(left_card)

        lbl_t1 = QLabel("1. Cargar Excel")
        lbl_t1.setObjectName("Subtitle")
        left_layout.addWidget(lbl_t1)

        btn_load = QPushButton("Cargar Archivo Excel")
        btn_load.setProperty("class", "ActionBtn")
        btn_load.clicked.connect(self.load_excel_archivos)
        left_layout.addWidget(btn_load)

        btn_del = QPushButton("🗑️ Quitar Seleccionados")
        btn_del.setStyleSheet("background-color: #ef4444; color: white; padding: 6px; border-radius: 6px; font-weight: bold;")
        btn_del.clicked.connect(self.remove_selected_archivos)
        left_layout.addWidget(btn_del)

        self.table_a = QTableWidget()
        self.table_a.setColumnCount(5)
        self.table_a.setHorizontalHeaderLabels(["Sel.", "Noticia Criminal", "Delito", "Investigado", "Estado"])
        self.table_a.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table_a.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table_a.setAlternatingRowColors(True)
        self.table_a.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_a.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table_a.itemSelectionChanged.connect(self.on_record_selected_archivos)
        left_layout.addWidget(self.table_a)
        layout.addWidget(left_card, 5)

        right_card = QFrame()
        right_card.setObjectName("Card")
        right_layout = QVBoxLayout(right_card)

        lbl_h = QLabel("2.1 Resumen de los Hechos")
        lbl_h.setObjectName("Subtitle")
        right_layout.addWidget(lbl_h)

        self.text_hechos_a = QTextEdit()
        self.text_hechos_a.setMaximumHeight(100)
        self.text_hechos_a.textChanged.connect(self.on_hechos_changed_archivos)
        right_layout.addWidget(self.text_hechos_a)

        h_btns = QHBoxLayout()
        btn_ai_h = QPushButton("✨ Mejorar Hechos (IA)")
        btn_ai_h.setStyleSheet("background-color: #8b5cf6; color: white; padding: 6px; border-radius: 6px;")
        btn_ai_h.clicked.connect(self.improve_hechos_ai)
        h_btns.addWidget(btn_ai_h)

        btn_ai_all_h = QPushButton("🚀 Mejorar Seleccionados")
        btn_ai_all_h.setStyleSheet("background-color: #d946ef; color: white; padding: 6px; border-radius: 6px;")
        btn_ai_all_h.clicked.connect(self.improve_all_hechos_ai)
        h_btns.addWidget(btn_ai_all_h)
        right_layout.addLayout(h_btns)

        lbl_a = QLabel("2.2 Actividades Realizadas")
        lbl_a.setObjectName("Subtitle")
        right_layout.addWidget(lbl_a)

        self.text_actividades_a = QTextEdit()
        self.text_actividades_a.setMaximumHeight(100)
        self.text_actividades_a.textChanged.connect(self.on_actividades_changed_archivos)
        right_layout.addWidget(self.text_actividades_a)

        a_btns = QHBoxLayout()
        btn_ai_a = QPushButton("✨ Mejorar Actividades (IA)")
        btn_ai_a.setStyleSheet("background-color: #8b5cf6; color: white; padding: 6px; border-radius: 6px;")
        btn_ai_a.clicked.connect(self.improve_actividades_ai)
        a_btns.addWidget(btn_ai_a)

        btn_ai_all_a = QPushButton("🚀 Mejorar Seleccionadas")
        btn_ai_all_a.setStyleSheet("background-color: #d946ef; color: white; padding: 6px; border-radius: 6px;")
        btn_ai_all_a.clicked.connect(self.improve_all_actividades_ai)
        a_btns.addWidget(btn_ai_all_a)
        right_layout.addLayout(a_btns)

        lbl_t3 = QLabel("3. Plantilla y Exportación")
        lbl_t3.setObjectName("Subtitle")
        right_layout.addWidget(lbl_t3)

        self.cmb_plantillas = QComboBox()
        self.cmb_plantillas.addItems(["Archivo por Falta de interés con Actividades"])
        right_layout.addWidget(self.cmb_plantillas)

        fmt_lay = QHBoxLayout()
        self.rb_word_a = QRadioButton("Word")
        self.rb_pdf_a = QRadioButton("PDF")
        self.rb_word_a.setChecked(True)
        fmt_lay.addWidget(self.rb_word_a)
        fmt_lay.addWidget(self.rb_pdf_a)
        right_layout.addLayout(fmt_lay)

        folder_lay = QHBoxLayout()
        self.txt_folder_a = QLineEdit()
        self.txt_folder_a.setReadOnly(True)
        btn_fold = QPushButton("Carpeta Destino")
        btn_fold.clicked.connect(lambda: self.select_folder("archivos"))
        folder_lay.addWidget(self.txt_folder_a)
        folder_lay.addWidget(btn_fold)
        right_layout.addLayout(folder_lay)

        self.btn_gen_a = QPushButton("Generar Documentos")
        self.btn_gen_a.setObjectName("GenerateBtn")
        self.btn_gen_a.clicked.connect(self.generate_documents_archivos)
        self.btn_gen_a.setEnabled(False)
        right_layout.addWidget(self.btn_gen_a)

        self.prog_a = QProgressBar()
        self.prog_a.setValue(0)
        right_layout.addWidget(self.prog_a)

        self.log_a_box = QTextEdit()
        self.log_a_box.setObjectName("Consola")
        self.log_a_box.setMaximumHeight(60)
        right_layout.addWidget(self.log_a_box)

        layout.addWidget(right_card, 5)
        return page

    # --- UTILIDADES ---
    def select_folder(self, origin):
        folder = QFileDialog.getExistingDirectory(self, "Seleccionar Destino")
        if folder:
            if origin == "constancias":
                self.txt_folder_c.setText(folder)
                self.output_dir_constancias = folder
            else:
                self.txt_folder_a.setText(folder)
                self.output_dir_archivos = folder

    def print_log(self, target, msg):
        box = self.log_c_box if target == "c" else self.log_a_box
        box.append(f"> {msg}")
        box.verticalScrollBar().setValue(box.verticalScrollBar().maximum())

    # --- LÓGICA CONSTANCIAS ---
    def load_excel_constancias(self):
        p, _ = QFileDialog.getOpenFileName(self, "", "", "Excel (*.xlsx)")
        if p:
            s, m, recs = self.excel_processor.load_and_validate(p)
            if s:
                self.current_records_constancias = recs
                self.modified_texts_constancias = {}
                self.refresh_table_constancias()
                self.btn_gen_c.setEnabled(True)
            else:
                QMessageBox.critical(self, "Error", m)

    def refresh_table_constancias(self):
        self.table_c.setRowCount(len(self.current_records_constancias))
        for i, r in enumerate(self.current_records_constancias):
            chk = QTableWidgetItem("")
            chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            chk.setCheckState(Qt.Checked)
            self.table_c.setItem(i, 0, chk)
            self.table_c.setItem(i, 1, QTableWidgetItem(str(r.get('Número de noticia criminal', ''))))
            self.table_c.setItem(i, 2, QTableWidgetItem(str(r.get('Nombre', ''))))
            self.table_c.setItem(i, 3, QTableWidgetItem("Pendiente"))
            self.table_c.setItem(i, 4, QTableWidgetItem(""))

    def remove_selected_constancias(self):
        new_recs = []
        new_mod = {}
        new_idx = 0
        for i in range(len(self.current_records_constancias)):
            if self.table_c.item(i, 0).checkState() == Qt.Unchecked:
                new_recs.append(self.current_records_constancias[i])
                if i in self.modified_texts_constancias:
                    new_mod[new_idx] = self.modified_texts_constancias[i]
                new_idx += 1
        self.current_records_constancias = new_recs
        self.modified_texts_constancias = new_mod
        self.refresh_table_constancias()

    def on_record_selected_constancias(self):
        sel = self.table_c.selectedItems()
        if sel:
            row = sel[0].row()
            self._is_updating_preview_constancias = True
            self.text_preview_c.setText(
                self.modified_texts_constancias.get(row, self.word_generator.generate_preview_text(self.current_records_constancias[row]))
            )
            self._is_updating_preview_constancias = False

    def on_text_preview_changed_constancias(self):
        if self._is_updating_preview_constancias:
            return
        if self.table_c.currentRow() != -1:
            self.modified_texts_constancias[self.table_c.currentRow()] = self.text_preview_c.toPlainText()

    def improve_single_with_ai_constancias(self):
        ak = self.txt_global_api_key.text().strip()
        if not ak:
            return QMessageBox.warning(self, "", "Pega tu API Key en la pestaña Ajustes.")
        r = self.table_c.currentRow()
        if r == -1:
            return
        self.text_preview_c.setText("Redactando...")
        QApplication.processEvents()
        res = AIRewriter(ak).improve_text(
            self.modified_texts_constancias.get(r, self.word_generator.generate_preview_text(self.current_records_constancias[r])),
            self.current_records_constancias[r]
        )
        self._is_updating_preview_constancias = True
        self.text_preview_c.setText(res)
        self._is_updating_preview_constancias = False
        self.modified_texts_constancias[r] = res

    def improve_all_with_ai_constancias(self):
        ak = self.txt_global_api_key.text().strip()
        if not ak or not self.current_records_constancias:
            return QMessageBox.warning(self, "", "Falta API Key o cargar Excel.")

        selected_indices = [i for i in range(len(self.current_records_constancias)) if self.table_c.item(i, 0).checkState() == Qt.Checked]
        if not selected_indices:
            return QMessageBox.warning(self, "Atención", "No hay registros seleccionados.")

        self.prog_c.setMaximum(len(selected_indices))
        self.prog_c.setValue(0)
        ai = AIRewriter(ak)
        for count, i in enumerate(selected_indices):
            rec = self.current_records_constancias[i]
            txt = self.modified_texts_constancias.get(i, self.word_generator.generate_preview_text(rec))
            res = ai.improve_text(txt, rec)
            if "Error" not in res:
                self.modified_texts_constancias[i] = res
            self.prog_c.setValue(count + 1)
            QApplication.processEvents()
        self.on_record_selected_constancias()

    def generate_documents_constancias(self):
        if not self.output_dir_constancias:
            return QMessageBox.warning(self, "", "Seleccione carpeta de destino.")

        selected_indices = [i for i in range(len(self.current_records_constancias)) if self.table_c.item(i, 0).checkState() == Qt.Checked]
        if not selected_indices:
            return QMessageBox.warning(self, "Atención", "No hay registros seleccionados.")

        self.prog_c.setMaximum(len(selected_indices))
        self.prog_c.setValue(0)
        sd = self.get_server_data()
        sig = self.txt_signature_global.text()
        fmt = "word" if self.rb_word_c.isChecked() else "pdf"

        for count, i in enumerate(selected_indices):
            rec = self.current_records_constancias[i]
            try:
                txt = self.modified_texts_constancias.get(i, self.word_generator.generate_preview_text(rec))
                self.word_generator.create_document(rec, txt, sd, sig, self.output_dir_constancias, fmt)
                self.table_c.setItem(i, 3, QTableWidgetItem("✓ OK"))
            except Exception as e:
                self.print_log("c", str(e))
            self.prog_c.setValue(count + 1)
        QMessageBox.information(self, "Completado", "Constancias generadas.")

    # --- LÓGICA ARCHIVOS ---
    def load_excel_archivos(self):
        p, _ = QFileDialog.getOpenFileName(self, "", "", "Excel (*.xlsx)")
        if p:
            s, m, recs = self.excel_processor.load_and_validate(p)
            if s:
                self.current_records_archivos = recs
                self.mod_hechos_a = {}
                self.mod_actividades_a = {}
                self.refresh_table_archivos()
                self.btn_gen_a.setEnabled(True)
            else:
                QMessageBox.critical(self, "Error", m)

    def refresh_table_archivos(self):
        self.table_a.setRowCount(len(self.current_records_archivos))
        for i, r in enumerate(self.current_records_archivos):
            chk = QTableWidgetItem("")
            chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            chk.setCheckState(Qt.Checked)
            self.table_a.setItem(i, 0, chk)
            self.table_a.setItem(i, 1, QTableWidgetItem(str(r.get('NUMERO NOTICIA CRIMINAL', ''))))
            self.table_a.setItem(i, 2, QTableWidgetItem(str(r.get('DELITO', ''))))
            self.table_a.setItem(i, 3, QTableWidgetItem(str(r.get('INDICIADO', ''))))
            self.table_a.setItem(i, 4, QTableWidgetItem("Pendiente"))

    def remove_selected_archivos(self):
        new_recs = []
        new_h = {}
        new_a = {}
        new_idx = 0
        for i in range(len(self.current_records_archivos)):
            if self.table_a.item(i, 0).checkState() == Qt.Unchecked:
                new_recs.append(self.current_records_archivos[i])
                if i in self.mod_hechos_a:
                    new_h[new_idx] = self.mod_hechos_a[i]
                if i in self.mod_actividades_a:
                    new_a[new_idx] = self.mod_actividades_a[i]
                new_idx += 1
        self.current_records_archivos = new_recs
        self.mod_hechos_a = new_h
        self.mod_actividades_a = new_a
        self.refresh_table_archivos()

    def on_record_selected_archivos(self):
        sel = self.table_a.selectedItems()
        if sel:
            row = sel[0].row()
            self._is_updating_preview_archivos = True
            h, a = self.word_generator.get_hechos_actividades(self.current_records_archivos[row])
            self.text_hechos_a.setText(self.mod_hechos_a.get(row, h))
            self.text_actividades_a.setText(self.mod_actividades_a.get(row, a))
            self._is_updating_preview_archivos = False

    def on_hechos_changed_archivos(self):
        if self._is_updating_preview_archivos:
            return
        if self.table_a.currentRow() != -1:
            self.mod_hechos_a[self.table_a.currentRow()] = self.text_hechos_a.toPlainText()

    def on_actividades_changed_archivos(self):
        if self._is_updating_preview_archivos:
            return
        if self.table_a.currentRow() != -1:
            self.mod_actividades_a[self.table_a.currentRow()] = self.text_actividades_a.toPlainText()

    def improve_hechos_ai(self):
        ak = self.txt_global_api_key.text().strip()
        if not ak:
            return QMessageBox.warning(self, "", "Pega tu API Key en la pestaña Ajustes.")
        r = self.table_a.currentRow()
        if r == -1:
            return
        texto_actual = self.text_hechos_a.toPlainText()
        self.text_hechos_a.setText("Redactando hechos...")
        QApplication.processEvents()
        res = AIRewriter(ak).generate_fundamento_archivo(texto_actual, self.current_records_archivos[r], tipo="hechos")
        self._is_updating_preview_archivos = True
        self.text_hechos_a.setText(res)
        self._is_updating_preview_archivos = False
        self.mod_hechos_a[r] = res

    def improve_all_hechos_ai(self):
        ak = self.txt_global_api_key.text().strip()
        if not ak or not self.current_records_archivos:
            return QMessageBox.warning(self, "", "Falta API Key o cargar Excel.")

        selected_indices = [i for i in range(len(self.current_records_archivos)) if self.table_a.item(i, 0).checkState() == Qt.Checked]
        if not selected_indices:
            return QMessageBox.warning(self, "Atención", "No hay registros seleccionados.")

        reply = QMessageBox.question(self, "Confirmar", f"¿Mejorar los hechos de {len(selected_indices)} registros seleccionados?", QMessageBox.Yes | QMessageBox.No)
        if reply == QMessageBox.No:
            return

        self.prog_a.setMaximum(len(selected_indices))
        self.prog_a.setValue(0)
        ai = AIRewriter(ak)
        for count, i in enumerate(selected_indices):
            rec = self.current_records_archivos[i]
            h_orig, _ = self.word_generator.get_hechos_actividades(rec)
            txt = self.mod_hechos_a.get(i, h_orig)
            res = ai.generate_fundamento_archivo(txt, rec, tipo="hechos")
            if "Error" not in res:
                self.mod_hechos_a[i] = res
            self.prog_a.setValue(count + 1)
            QApplication.processEvents()
        self.on_record_selected_archivos()
        QMessageBox.information(self, "Completado", "Procesamiento masivo de hechos finalizado.")

    def improve_actividades_ai(self):
        ak = self.txt_global_api_key.text().strip()
        if not ak:
            return QMessageBox.warning(self, "", "Pega tu API Key en la pestaña Ajustes.")
        r = self.table_a.currentRow()
        if r == -1:
            return
        texto_actual = self.text_actividades_a.toPlainText()
        self.text_actividades_a.setText("Redactando actividades...")
        QApplication.processEvents()
        res = AIRewriter(ak).generate_fundamento_archivo(texto_actual, self.current_records_archivos[r], tipo="actividades")
        self._is_updating_preview_archivos = True
        self.text_actividades_a.setText(res)
        self._is_updating_preview_archivos = False
        self.mod_actividades_a[r] = res

    def improve_all_actividades_ai(self):
        ak = self.txt_global_api_key.text().strip()
        if not ak or not self.current_records_archivos:
            return QMessageBox.warning(self, "", "Falta API Key o cargar Excel.")

        selected_indices = [i for i in range(len(self.current_records_archivos)) if self.table_a.item(i, 0).checkState() == Qt.Checked]
        if not selected_indices:
            return QMessageBox.warning(self, "Atención", "No hay registros seleccionados.")

        reply = QMessageBox.question(self, "Confirmar", f"¿Mejorar las actividades de {len(selected_indices)} registros seleccionados?", QMessageBox.Yes | QMessageBox.No)
        if reply == QMessageBox.No:
            return

        self.prog_a.setMaximum(len(selected_indices))
        self.prog_a.setValue(0)
        ai = AIRewriter(ak)
        for count, i in enumerate(selected_indices):
            rec = self.current_records_archivos[i]
            _, a_orig = self.word_generator.get_hechos_actividades(rec)
            txt = self.mod_actividades_a.get(i, a_orig)
            res = ai.generate_fundamento_archivo(txt, rec, tipo="actividades")
            if "Error" not in res:
                self.mod_actividades_a[i] = res
            self.prog_a.setValue(count + 1)
            QApplication.processEvents()
        self.on_record_selected_archivos()
        QMessageBox.information(self, "Completado", "Procesamiento masivo de actividades finalizado.")

    def generate_documents_archivos(self):
        if not self.output_dir_archivos:
            return QMessageBox.warning(self, "", "Seleccione carpeta de destino.")

        selected_indices = [i for i in range(len(self.current_records_archivos)) if self.table_a.item(i, 0).checkState() == Qt.Checked]
        if not selected_indices:
            return QMessageBox.warning(self, "Atención", "No hay registros seleccionados.")

        template_name = "archivo_falta_interes.docx"
        self.prog_a.setMaximum(len(selected_indices))
        self.prog_a.setValue(0)
        sd = self.get_server_data()
        sig = self.txt_signature_global.text()
        fmt = "word" if self.rb_word_a.isChecked() else "pdf"

        for count, i in enumerate(selected_indices):
            rec = self.current_records_archivos[i]
            try:
                h_orig, a_orig = self.word_generator.get_hechos_actividades(rec)
                texto_hechos = self.mod_hechos_a.get(i, h_orig)
                texto_actividades = self.mod_actividades_a.get(i, a_orig)
                self.word_generator.create_orden_archivo(rec, texto_hechos, texto_actividades, sd, sig, self.output_dir_archivos, template_name, fmt)
                self.table_a.setItem(i, 4, QTableWidgetItem("✓ OK"))
            except Exception as e:
                self.print_log("a", str(e))
            self.prog_a.setValue(count + 1)
        QMessageBox.information(self, "Éxito", "Archivos generados correctamente.")
