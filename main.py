"""
NotificadorPro v1.0 — Hito 1
Sistema de envíos masivos multicanal
Canales: Correo electrónico + WhatsApp
"""

import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import pandas as pd
import smtplib
from email.message import EmailMessage
import datetime
import time
import os
import threading
import sqlite3
import json
import random
import sys

VERSION = "1.0"
NOMBRE_APP = "NotificadorPro"
ARCHIVO_BD = "notificadorpro.db"
ARCHIVO_CONFIG = "config.json"


# ═══════════════════════════════════════════════════════════════
# BASE DE DATOS LOCAL (SQLite)
# ═══════════════════════════════════════════════════════════════

def inicializar_bd():
    conn = sqlite3.connect(ARCHIVO_BD)
    c = conn.cursor()
    c.executescript("""
        CREATE TABLE IF NOT EXISTS plantillas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL UNIQUE,
            asunto TEXT,
            contenido TEXT,
            fecha_creacion TEXT
        );
        CREATE TABLE IF NOT EXISTS campanas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT,
            canal TEXT,
            fecha_inicio TEXT,
            fecha_fin TEXT,
            total INTEGER DEFAULT 0,
            exitosos INTEGER DEFAULT 0,
            fallidos INTEGER DEFAULT 0,
            ruta_pdf TEXT
        );
        CREATE TABLE IF NOT EXISTS envios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            campana_id INTEGER,
            nombre TEXT,
            contacto TEXT,
            canal TEXT,
            estado TEXT DEFAULT 'pendiente',
            fecha TEXT,
            mensaje_enviado TEXT,
            error TEXT,
            FOREIGN KEY (campana_id) REFERENCES campanas(id)
        );
    """)

    # Plantillas de ejemplo si la tabla está vacía
    c.execute("SELECT COUNT(*) FROM plantillas")
    if c.fetchone()[0] == 0:
        ejemplos = [
            ("Citación de Audiencia",
             "Citación a Audiencia — {Fecha}",
             "Estimado/a {Nombre},\n\nPor medio de la presente le informamos que ha sido citado/a a una audiencia programada para el {Fecha}.\n\nPor favor confirme su asistencia respondiendo a este mensaje.\n\nAtentamente,\n{Empresa}"),
            ("Cobro de Cartera",
             "Aviso de Cobro — {Empresa}",
             "Estimado/a {Nombre},\n\nLe recordamos que tiene una obligación pendiente con {Empresa}.\n\nPara regularizar su situación comuníquese con nosotros a la brevedad.\n\nAtentamente,\n{Empresa}"),
            ("Convocatoria General",
             "Convocatoria — {Fecha}",
             "Estimado/a {Nombre},\n\nTenemos el agrado de convocarle a participar en el evento programado para el {Fecha}.\n\n{Mensaje}\n\nEsperamos contar con su valiosa presencia.\n\nAtentamente,\n{Empresa}"),
            ("Mensaje Personalizado",
             "Comunicado importante — {Empresa}",
             "Hola {Nombre},\n\n{Mensaje}\n\nAtentamente,\n{Empresa}"),
        ]
        for nombre, asunto, contenido in ejemplos:
            c.execute(
                "INSERT INTO plantillas (nombre, asunto, contenido, fecha_creacion) VALUES (?,?,?,?)",
                (nombre, asunto, contenido, datetime.datetime.now().isoformat())
            )
    conn.commit()
    conn.close()


# ═══════════════════════════════════════════════════════════════
# GENERACIÓN DEL PDF DE CONSTANCIA
# ═══════════════════════════════════════════════════════════════

def generar_pdf_constancia(campana_id, nombre_campana, canal, lista_envios, ruta_guardado):
    try:
        from fpdf import FPDF
    except ImportError:
        return None, "fpdf2 no está instalado. Ejecuta INSTALAR.bat para instalarlo."

    class PDF(FPDF):
        def header(self):
            self.set_fill_color(0, 51, 102)
            self.rect(0, 0, 210, 28, 'F')
            self.set_font('Helvetica', 'B', 15)
            self.set_text_color(255, 255, 255)
            self.set_y(6)
            self.cell(0, 8, 'NOTIFICADOR PRO', align='C', new_x='LMARGIN', new_y='NEXT')
            self.set_font('Helvetica', '', 9)
            self.cell(0, 6, 'CONSTANCIA OFICIAL DE ENVÍOS', align='C', new_x='LMARGIN', new_y='NEXT')
            self.set_text_color(0, 0, 0)
            self.ln(5)

        def footer(self):
            self.set_y(-13)
            self.set_font('Helvetica', 'I', 7)
            self.set_text_color(150, 150, 150)
            self.cell(0, 6,
                f'Pág. {self.page_no()} | Generado automáticamente por NotificadorPro — {datetime.datetime.now().strftime("%d/%m/%Y %H:%M")}',
                align='C')

    pdf = PDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=18)

    exitosos = sum(1 for e in lista_envios if e.get('estado') == 'exitoso')
    fallidos = len(lista_envios) - exitosos
    tasa = f"{(exitosos / len(lista_envios) * 100):.1f}%" if lista_envios else "0%"

    # Bloque resumen
    pdf.set_fill_color(240, 245, 252)
    pdf.set_draw_color(200, 215, 235)
    pdf.set_font('Helvetica', 'B', 11)
    pdf.cell(0, 8, 'RESUMEN DE LA CAMPAÑA', ln=True, fill=True, border=1)
    pdf.ln(1)

    datos_resumen = [
        ("Campaña:", nombre_campana),
        ("Canal de envío:", canal.upper()),
        ("Fecha de generación:", datetime.datetime.now().strftime("%d/%m/%Y — %H:%M:%S")),
        ("Total de contactos:", str(len(lista_envios))),
        ("Enviados exitosamente:", str(exitosos)),
        ("Con errores:", str(fallidos)),
        ("Tasa de éxito:", tasa),
    ]
    for etiqueta, valor in datos_resumen:
        pdf.set_font('Helvetica', 'B', 9)
        pdf.cell(65, 6, etiqueta)
        pdf.set_font('Helvetica', '', 9)
        pdf.cell(0, 6, valor, ln=True)

    pdf.ln(5)

    # Tabla de detalle
    pdf.set_font('Helvetica', 'B', 11)
    pdf.set_fill_color(240, 245, 252)
    pdf.cell(0, 8, 'DETALLE DE ENVÍOS', ln=True, fill=True, border=1)
    pdf.ln(1)

    # Encabezados
    pdf.set_fill_color(0, 51, 102)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font('Helvetica', 'B', 8)
    pdf.cell(52, 7, 'Nombre', border=1, fill=True)
    pdf.cell(68, 7, 'Contacto', border=1, fill=True)
    pdf.cell(28, 7, 'Estado', border=1, fill=True)
    pdf.cell(42, 7, 'Fecha y hora', border=1, fill=True, ln=True)
    pdf.set_text_color(0, 0, 0)

    for i, envio in enumerate(lista_envios):
        pdf.set_fill_color(248, 251, 255) if i % 2 == 0 else pdf.set_fill_color(255, 255, 255)
        pdf.set_font('Helvetica', '', 8)

        nombre_t = str(envio.get('nombre', ''))[:28]
        contacto_t = str(envio.get('contacto', ''))[:38]
        fecha_t = str(envio.get('fecha', ''))[:16].replace('T', ' ')

        pdf.cell(52, 6, nombre_t, border=1, fill=True)
        pdf.cell(68, 6, contacto_t, border=1, fill=True)

        if envio.get('estado') == 'exitoso':
            pdf.set_text_color(0, 140, 0)
            pdf.cell(28, 6, 'Exitoso', border=1, fill=True)
        else:
            pdf.set_text_color(200, 0, 0)
            pdf.cell(28, 6, 'Error', border=1, fill=True)
        pdf.set_text_color(0, 0, 0)

        pdf.cell(42, 6, fecha_t, border=1, fill=True, ln=True)

        # Si hay error, mostrarlo en fila siguiente
        if envio.get('estado') != 'exitoso' and envio.get('error'):
            pdf.set_font('Helvetica', 'I', 7)
            pdf.set_text_color(180, 0, 0)
            pdf.cell(10, 5, '')
            pdf.cell(180, 5, f"  Error: {str(envio.get('error', ''))[:90]}", ln=True)
            pdf.set_text_color(0, 0, 0)

    nombre_archivo = (
        f"Constancia_{nombre_campana.replace(' ', '_')}_"
        f"{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
    )
    ruta_pdf = os.path.join(ruta_guardado, nombre_archivo)
    try:
        pdf.output(ruta_pdf)
        return ruta_pdf, None
    except Exception as e:
        return None, str(e)


# ═══════════════════════════════════════════════════════════════
# APLICACIÓN PRINCIPAL
# ═══════════════════════════════════════════════════════════════

class NotificadorPro:

    # ── Paleta de colores ──────────────────────────────────────
    C_FONDO   = "#F8FAFC"
    C_AZUL    = "#003366"
    C_DORADO  = "#B8860B"
    C_VERDE   = "#15803D"
    C_ROJO    = "#B91C1C"
    C_GRIS    = "#E2E8F0"
    C_TEXTO   = "#1E293B"
    C_SUB     = "#64748B"
    C_BLANCO  = "#FFFFFF"

    def __init__(self, root):
        self.root = root
        self.root.title(f"{NOMBRE_APP} {VERSION}")
        self.root.geometry("740x820")
        self.root.minsize(680, 700)
        self.root.configure(bg=self.C_FONDO)

        # Estado de la sesión
        self.datos_df = None
        self.campana_activa_id = None
        self.evento_pausa = threading.Event()
        self.evento_pausa.set()
        self.evento_cancelar = threading.Event()

        inicializar_bd()
        self.config = self._cargar_config()
        self.ruta_guardado = self.config.get("ruta_guardado", os.path.expanduser("~"))

        self._construir_ui()

    # ─── Configuración ────────────────────────────────────────

    def _cargar_config(self):
        if os.path.exists(ARCHIVO_CONFIG):
            try:
                with open(ARCHIVO_CONFIG, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception:
                pass
        return {
            "correo": "",
            "password": "",
            "nombre_empresa": "",
            "wa_delay_min": 10,
            "wa_delay_max": 22,
            "wa_cuota_diaria": 150,
            "wa_hora_inicio": 8,
            "wa_hora_fin": 20,
            "prefijo_pais": "+57",
            "ruta_guardado": os.path.join(os.path.expanduser("~"), "Desktop"),
        }

    def _guardar_config(self):
        with open(ARCHIVO_CONFIG, 'w', encoding='utf-8') as f:
            json.dump(self.config, f, indent=2, ensure_ascii=False)

    # ─── UI principal ─────────────────────────────────────────

    def _construir_ui(self):
        # Barra superior
        barra = tk.Frame(self.root, bg=self.C_AZUL, height=52)
        barra.pack(fill='x')
        barra.pack_propagate(False)
        tk.Label(barra, text=f"  {NOMBRE_APP}", font=("Segoe UI", 17, "bold"),
                 bg=self.C_AZUL, fg="white").pack(side='left', padx=10, pady=10)
        tk.Label(barra, text="Sistema de envíos masivos multicanal",
                 font=("Segoe UI", 9), bg=self.C_AZUL, fg="#94A3B8").pack(side='left', pady=18)
        tk.Label(barra, text=f"v{VERSION}  ",
                 font=("Segoe UI", 8), bg=self.C_AZUL, fg="#475569").pack(side='right')

        # Estilos ttk
        s = ttk.Style()
        s.theme_use('clam')
        s.configure("TNotebook", background=self.C_FONDO, borderwidth=0)
        s.configure("TNotebook.Tab", background=self.C_GRIS, foreground=self.C_AZUL,
                    font=("Segoe UI", 10, "bold"), padding=[16, 8])
        s.map("TNotebook.Tab",
              background=[("selected", self.C_AZUL)],
              foreground=[("selected", "white")])
        s.configure("TProgressbar", thickness=20, background="#D4AF37",
                    troughcolor=self.C_GRIS, bordercolor=self.C_GRIS)
        s.configure("Treeview.Heading", background=self.C_AZUL, foreground="white",
                    font=("Segoe UI", 9, "bold"))
        s.configure("Treeview", rowheight=22, font=("Segoe UI", 9))

        self.nb = ttk.Notebook(self.root)
        self.nb.pack(expand=True, fill='both')

        tabs_def = [
            ("tab_envios",     "  Envíos  "),
            ("tab_plantillas", "  Plantillas  "),
            ("tab_historial",  "  Historial  "),
            ("tab_config",     "  Configuración  "),
        ]
        for attr, titulo in tabs_def:
            frame = tk.Frame(self.nb, bg=self.C_FONDO)
            setattr(self, attr, frame)
            self.nb.add(frame, text=titulo)

        self._ui_envios()
        self._ui_plantillas()
        self._ui_historial()
        self._ui_config()

    # ─── Helpers de UI ────────────────────────────────────────

    def _seccion(self, parent, texto, pady=(8, 3)):
        f = tk.Frame(parent, bg=self.C_FONDO)
        f.pack(fill='x', pady=pady)
        tk.Label(f, text=texto, font=("Segoe UI", 10, "bold"),
                 bg=self.C_FONDO, fg=self.C_AZUL).pack(side='left')
        tk.Frame(f, bg=self.C_AZUL, height=2).pack(
            side='left', fill='x', expand=True, padx=(8, 0), pady=6)

    def _separador(self, parent):
        tk.Frame(parent, bg=self.C_GRIS, height=1).pack(fill='x', pady=8)

    def _boton(self, parent, texto, cmd, color=None, pequeno=False):
        c = color or self.C_AZUL
        fs = 9 if pequeno else 10
        px = 8 if pequeno else 14
        py = 3 if pequeno else 6
        return tk.Button(parent, text=texto, command=cmd,
                         bg=c, fg="white", font=("Segoe UI", fs, "bold"),
                         relief="flat", cursor="hand2", padx=px, pady=py,
                         activebackground=c, activeforeground="white")

    def _entry(self, parent, width=50, show=None):
        kw = dict(width=width, font=("Segoe UI", 10),
                  bg=self.C_BLANCO, relief="solid", bd=1)
        if show:
            kw["show"] = show
        return tk.Entry(parent, **kw)

    def _label(self, parent, texto, negrita=False, sub=False):
        font = ("Segoe UI", 10, "bold") if negrita else ("Segoe UI", 10)
        fg = self.C_SUB if sub else self.C_TEXTO
        return tk.Label(parent, text=texto, bg=self.C_FONDO, fg=fg, font=font)

    # ─── TAB ENVÍOS ───────────────────────────────────────────

    def _ui_envios(self):
        f = tk.Frame(self.tab_envios, bg=self.C_FONDO)
        f.pack(expand=True, fill='both', padx=22, pady=12)

        # ── 1. Archivo ──
        self._seccion(f, "1. ARCHIVO DE CONTACTOS")
        r1 = tk.Frame(f, bg=self.C_FONDO)
        r1.pack(fill='x', pady=(0, 2))
        self._boton(r1, "Cargar Excel (.xlsx)", self.cargar_excel).pack(side='left')
        self.lbl_archivo = tk.Label(r1, text="  Ningún archivo cargado",
                                    bg=self.C_FONDO, fg=self.C_SUB, font=("Segoe UI", 9))
        self.lbl_archivo.pack(side='left')

        self.frm_errores = tk.Frame(f, bg="#FFF1F2", bd=1, relief="solid")
        self.lbl_errores_txt = tk.Label(self.frm_errores, text="", bg="#FFF1F2",
                                        fg=self.C_ROJO, font=("Segoe UI", 8),
                                        justify='left', wraplength=640)
        self.lbl_errores_txt.pack(padx=8, pady=5, anchor='w')

        # Formato esperado
        tk.Label(f, text="Columnas requeridas en tu Excel: Nombre | Correo | Número | Mensaje",
                 bg=self.C_FONDO, fg=self.C_SUB, font=("Segoe UI", 8, "italic")).pack(anchor='w')

        self._separador(f)

        # ── 2. Mensaje ──
        self._seccion(f, "2. MENSAJE")

        r_plt = tk.Frame(f, bg=self.C_FONDO)
        r_plt.pack(fill='x', pady=(0, 4))
        self._label(r_plt, "Plantilla:").pack(side='left')
        self.combo_plantilla = ttk.Combobox(r_plt, width=28, state='readonly',
                                             font=("Segoe UI", 10))
        self.combo_plantilla.pack(side='left', padx=5)
        self.combo_plantilla.bind("<<ComboboxSelected>>", self._aplicar_plantilla)
        self._boton(r_plt, "Refrescar", self._poblar_combo_plantillas,
                    color=self.C_SUB, pequeno=True).pack(side='left', padx=4)

        r_asunto = tk.Frame(f, bg=self.C_FONDO)
        r_asunto.pack(fill='x', pady=2)
        self._label(r_asunto, "Asunto del correo:").pack(side='left')
        self.entry_asunto = self._entry(r_asunto, width=44)
        self.entry_asunto.pack(side='left', padx=5, ipady=3)
        self.entry_asunto.insert(0, "Información importante")

        tk.Label(f, text="Variables disponibles:  {Nombre}   {Fecha}   {Mensaje}   {Empresa}",
                 bg=self.C_FONDO, fg=self.C_SUB, font=("Segoe UI", 8, "italic")).pack(anchor='w')

        self.editor_msg = scrolledtext.ScrolledText(
            f, height=5, font=("Segoe UI", 10), bg=self.C_BLANCO,
            relief="solid", bd=1, wrap="word", padx=6, pady=4)
        self.editor_msg.pack(fill='x', pady=3)
        self.editor_msg.insert("1.0", "Hola {Nombre},\n\n{Mensaje}\n\nAtentamente,\n{Empresa}")

        self._separador(f)

        # ── 3. Nombre de campaña ──
        self._seccion(f, "3. NOMBRE DE CAMPAÑA")
        r_nom = tk.Frame(f, bg=self.C_FONDO)
        r_nom.pack(fill='x', pady=(0, 4))
        self._label(r_nom, "Nombre:").pack(side='left')
        self.entry_campana = self._entry(r_nom, width=38)
        self.entry_campana.pack(side='left', padx=5, ipady=3)
        self.entry_campana.insert(0, f"Campaña {datetime.datetime.now().strftime('%d-%m-%Y')}")

        self._separador(f)

        # ── 4. Botones de envío ──
        self._seccion(f, "4. ENVIAR")
        r_btn = tk.Frame(f, bg=self.C_FONDO)
        r_btn.pack(fill='x', pady=4)

        self.btn_correos = self._boton(r_btn, "Enviar Correos",
                                       lambda: self._iniciar_envio("correo"), color=self.C_AZUL)
        self.btn_correos.pack(side='left', padx=(0, 8))

        self.btn_wa = self._boton(r_btn, "Enviar WhatsApp",
                                  lambda: self._iniciar_envio("whatsapp"), color="#15803D")
        self.btn_wa.pack(side='left', padx=(0, 8))

        self.btn_ambos = self._boton(r_btn, "Enviar Ambos",
                                     lambda: self._iniciar_envio("ambos"), color="#B8860B")
        self.btn_ambos.pack(side='left')

        r_ctrl = tk.Frame(f, bg=self.C_FONDO)
        r_ctrl.pack(fill='x', pady=3)
        self.btn_pausa = self._boton(r_ctrl, "Pausar", self._alternar_pausa,
                                     color=self.C_SUB, pequeno=True)
        self.btn_pausa.pack(side='left', padx=(0, 5))
        self.btn_pausa.config(state="disabled")

        self.btn_cancelar = self._boton(r_ctrl, "Cancelar", self._cancelar,
                                        color=self.C_ROJO, pequeno=True)
        self.btn_cancelar.pack(side='left')
        self.btn_cancelar.config(state="disabled")

        # ── Progreso ──
        self._separador(f)
        self.lbl_progreso = tk.Label(f, text="Listo para enviar.",
                                     bg=self.C_FONDO, fg=self.C_TEXTO,
                                     font=("Segoe UI", 10, "bold"))
        self.lbl_progreso.pack(anchor='w')
        self.barra = ttk.Progressbar(f, orient="horizontal",
                                     mode="determinate", style="TProgressbar")
        self.barra.pack(fill='x', pady=3)
        self.lbl_detalle = tk.Label(f, text="",
                                    bg=self.C_FONDO, fg=self.C_SUB, font=("Segoe UI", 9))
        self.lbl_detalle.pack(anchor='w')

        self._poblar_combo_plantillas()

    # ─── TAB PLANTILLAS ───────────────────────────────────────

    def _ui_plantillas(self):
        f = tk.Frame(self.tab_plantillas, bg=self.C_FONDO)
        f.pack(expand=True, fill='both', padx=22, pady=12)

        self._seccion(f, "PLANTILLAS DE MENSAJES")
        tk.Label(f, text="Guarda mensajes frecuentes. Usa {Nombre}, {Fecha}, {Mensaje}, {Empresa} como variables.",
                 bg=self.C_FONDO, fg=self.C_SUB, font=("Segoe UI", 8, "italic")).pack(anchor='w', pady=(0, 8))

        panel = tk.Frame(f, bg=self.C_FONDO)
        panel.pack(expand=True, fill='both')

        # Lista izquierda
        izq = tk.Frame(panel, bg=self.C_FONDO)
        izq.pack(side='left', fill='y', padx=(0, 12))

        self._label(izq, "Mis plantillas:", negrita=True).pack(anchor='w')
        self.lb_plantillas = tk.Listbox(izq, width=28, height=14,
                                        font=("Segoe UI", 10), selectmode='single',
                                        bg=self.C_BLANCO, relief="solid", bd=1,
                                        selectbackground=self.C_AZUL,
                                        selectforeground="white")
        self.lb_plantillas.pack(fill='y', expand=True)
        self.lb_plantillas.bind("<<ListboxSelect>>", self._mostrar_plantilla)

        r_acciones = tk.Frame(izq, bg=self.C_FONDO)
        r_acciones.pack(fill='x', pady=5)
        for txt, cmd, col in [
            ("+ Nueva", self._nueva_plantilla, self.C_AZUL),
            ("Guardar", self._guardar_plantilla, "#15803D"),
            ("Borrar", self._borrar_plantilla, self.C_ROJO),
        ]:
            self._boton(r_acciones, txt, cmd, color=col, pequeno=True).pack(side='left', padx=2)

        # Editor derecho
        der = tk.Frame(panel, bg=self.C_FONDO)
        der.pack(side='left', expand=True, fill='both')

        for attr, etiqueta in [
            ("entry_plt_nombre", "Nombre de la plantilla:"),
            ("entry_plt_asunto", "Asunto (para correo):"),
        ]:
            self._label(der, etiqueta).pack(anchor='w')
            e = self._entry(der)
            e.pack(fill='x', ipady=3, pady=(0, 5))
            setattr(self, attr, e)

        self._label(der, "Contenido del mensaje:").pack(anchor='w')
        self.editor_plt = scrolledtext.ScrolledText(
            der, height=11, font=("Segoe UI", 10), bg=self.C_BLANCO,
            relief="solid", bd=1, wrap="word", padx=6, pady=4)
        self.editor_plt.pack(expand=True, fill='both')

        self._refrescar_lb_plantillas()

    # ─── TAB HISTORIAL ────────────────────────────────────────

    def _ui_historial(self):
        f = tk.Frame(self.tab_historial, bg=self.C_FONDO)
        f.pack(expand=True, fill='both', padx=22, pady=12)

        self._seccion(f, "HISTORIAL DE CAMPAÑAS")

        r_top = tk.Frame(f, bg=self.C_FONDO)
        r_top.pack(fill='x', pady=(0, 8))
        self._boton(r_top, "Actualizar", self._cargar_historial,
                    color=self.C_AZUL, pequeno=True).pack(side='left')
        self._boton(r_top, "Ver detalle", self._ver_detalle,
                    color=self.C_SUB, pequeno=True).pack(side='left', padx=5)
        self._boton(r_top, "Abrir PDF", self._abrir_pdf,
                    color=self.C_DORADO, pequeno=True).pack(side='left')

        cols = ("ID", "Nombre de campaña", "Canal", "Fecha", "Total", "OK", "Error")
        self.tbl_historial = ttk.Treeview(f, columns=cols, show='headings', height=12)
        anchos = [40, 220, 80, 135, 55, 55, 55]
        for col, ancho in zip(cols, anchos):
            self.tbl_historial.heading(col, text=col)
            self.tbl_historial.column(col, width=ancho, anchor='center')

        vsb = ttk.Scrollbar(f, orient="vertical", command=self.tbl_historial.yview)
        self.tbl_historial.configure(yscrollcommand=vsb.set)
        self.tbl_historial.pack(side='left', expand=True, fill='both')
        vsb.pack(side='left', fill='y')

        self._cargar_historial()

    # ─── TAB CONFIGURACIÓN ────────────────────────────────────

    def _ui_config(self):
        canvas = tk.Canvas(self.tab_config, bg=self.C_FONDO, highlightthickness=0)
        vsb = ttk.Scrollbar(self.tab_config, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg=self.C_FONDO)
        inner.bind("<Configure>",
                   lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        f = tk.Frame(inner, bg=self.C_FONDO)
        f.pack(expand=True, fill='both', padx=22, pady=12)

        # ── Correo ──
        self._seccion(f, "CORREO ELECTRÓNICO")
        for attr, etiqueta, show in [
            ("cfg_correo", "Dirección de correo (Gmail u Outlook):", None),
            ("cfg_pass",   "Contraseña de aplicación:", "*"),
        ]:
            self._label(f, etiqueta).pack(anchor='w')
            e = self._entry(f, show=show)
            e.pack(fill='x', ipady=3, pady=(0, 4))
            e.insert(0, self.config.get(
                "correo" if "correo" in attr else "password", ""))
            setattr(self, attr, e)

        tk.Label(f,
                 text="Gmail: myaccount.google.com > Seguridad > Verificación en 2 pasos > Contraseñas de aplicación",
                 bg=self.C_FONDO, fg=self.C_SUB, font=("Segoe UI", 8, "italic")).pack(anchor='w')

        self._separador(f)

        # ── Empresa ──
        self._seccion(f, "DATOS DE LA EMPRESA")
        self._label(f, "Nombre de tu empresa (variable {Empresa}):").pack(anchor='w')
        self.cfg_empresa = self._entry(f)
        self.cfg_empresa.pack(fill='x', ipady=3, pady=(0, 4))
        self.cfg_empresa.insert(0, self.config.get("nombre_empresa", ""))

        self._separador(f)

        # ── WhatsApp anti-bloqueo ──
        self._seccion(f, "WHATSAPP — PROTECCIÓN ANTI-BLOQUEO")
        tk.Label(f, text="Estos valores protegen tu cuenta de ser bloqueada por Meta.",
                 bg=self.C_FONDO, fg="#92400E", font=("Segoe UI", 8, "italic")).pack(anchor='w', pady=(0, 6))

        campos_wa = [
            ("Espera mínima entre mensajes (segundos):", "wa_delay_min", 10),
            ("Espera máxima entre mensajes (segundos):", "wa_delay_max", 22),
            ("Máximo de mensajes por día:",              "wa_cuota_diaria", 150),
            ("Hora de inicio (0-23):",                   "wa_hora_inicio", 8),
            ("Hora de fin (0-23):",                      "wa_hora_fin", 20),
            ("Prefijo de país (ej. +57 para Colombia):", "prefijo_pais", "+57"),
        ]
        self.cfg_wa = {}
        for etiqueta, clave, default in campos_wa:
            r = tk.Frame(f, bg=self.C_FONDO)
            r.pack(fill='x', pady=2)
            tk.Label(r, text=etiqueta, bg=self.C_FONDO, fg=self.C_TEXTO,
                     font=("Segoe UI", 10), width=44, anchor='w').pack(side='left')
            e = tk.Entry(r, width=10, font=("Segoe UI", 10),
                         bg=self.C_BLANCO, relief="solid", bd=1)
            e.insert(0, str(self.config.get(clave, default)))
            e.pack(side='left', ipady=3)
            self.cfg_wa[clave] = e

        self._separador(f)

        # ── Carpeta reportes ──
        self._seccion(f, "CARPETA PARA REPORTES PDF")
        r_ruta = tk.Frame(f, bg=self.C_FONDO)
        r_ruta.pack(fill='x', pady=(0, 4))
        self.lbl_ruta = tk.Label(r_ruta, text=self.ruta_guardado,
                                 bg=self.C_FONDO, fg=self.C_TEXTO, font=("Segoe UI", 9),
                                 wraplength=500, justify='left')
        self.lbl_ruta.pack(side='left', expand=True, fill='x')
        self._boton(r_ruta, "Cambiar", self._cambiar_ruta,
                    color=self.C_AZUL, pequeno=True).pack(side='left', padx=5)

        self._separador(f)
        self._boton(f, "Guardar configuración", self._guardar_config_ui,
                    color="#15803D").pack(pady=8)

    # ─── Lógica: cargar Excel ─────────────────────────────────

    def cargar_excel(self):
        ruta = filedialog.askopenfilename(
            title="Selecciona tu archivo de contactos",
            filetypes=[("Archivos Excel", "*.xlsx *.xls")])
        if not ruta:
            return
        try:
            df = pd.read_excel(ruta)
            df.columns = [str(c).strip() for c in df.columns]

            if "Nombre" not in df.columns:
                messagebox.showerror("Error en el archivo",
                    "El archivo no tiene la columna 'Nombre'.\n\n"
                    f"Columnas encontradas: {', '.join(df.columns)}\n\n"
                    "Tu Excel debe tener: Nombre | Correo | Número | Mensaje")
                return

            errores = []
            for i, fila in df.iterrows():
                n = i + 2
                nombre = str(fila.get('Nombre', '')).strip()
                if not nombre or nombre == 'nan':
                    errores.append(f"Fila {n}: columna 'Nombre' vacía")
                correo = str(fila.get('Correo', '')).strip()
                if correo and correo != 'nan' and '@' not in correo:
                    errores.append(f"Fila {n}: correo inválido → '{correo}'")
                numero = str(fila.get('Número', '')).strip().replace(' ', '').replace('-', '')
                if numero and numero != 'nan':
                    limpio = numero.lstrip('+')
                    if not limpio.isdigit():
                        errores.append(f"Fila {n}: número inválido → '{numero}'")

            if errores:
                self.frm_errores.pack(fill='x', pady=4)
                txt = f"Se encontraron {len(errores)} advertencia(s):\n" + "\n".join(errores[:8])
                if len(errores) > 8:
                    txt += f"\n... y {len(errores) - 8} más"
                self.lbl_errores_txt.config(text=txt)
            else:
                self.frm_errores.pack_forget()

            self.datos_df = df
            self.lbl_archivo.config(
                text=f"  ✓ {os.path.basename(ruta)}  ({len(df)} contactos)",
                fg="#15803D")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer el archivo:\n{e}")

    # ─── Lógica: plantillas ───────────────────────────────────

    def _poblar_combo_plantillas(self):
        conn = sqlite3.connect(ARCHIVO_BD)
        nombres = [r[0] for r in conn.execute(
            "SELECT nombre FROM plantillas ORDER BY nombre").fetchall()]
        conn.close()
        self.combo_plantilla['values'] = nombres
        if nombres:
            self.combo_plantilla.set(nombres[0])
            self._aplicar_plantilla(None)

    def _aplicar_plantilla(self, _event):
        nombre = self.combo_plantilla.get()
        if not nombre:
            return
        conn = sqlite3.connect(ARCHIVO_BD)
        row = conn.execute(
            "SELECT asunto, contenido FROM plantillas WHERE nombre=?", (nombre,)).fetchone()
        conn.close()
        if row:
            self.entry_asunto.delete(0, tk.END)
            self.entry_asunto.insert(0, row[0] or "")
            self.editor_msg.delete("1.0", tk.END)
            self.editor_msg.insert("1.0", row[1] or "")

    def _refrescar_lb_plantillas(self):
        conn = sqlite3.connect(ARCHIVO_BD)
        nombres = [r[0] for r in conn.execute(
            "SELECT nombre FROM plantillas ORDER BY nombre").fetchall()]
        conn.close()
        self.lb_plantillas.delete(0, tk.END)
        for n in nombres:
            self.lb_plantillas.insert(tk.END, n)

    def _mostrar_plantilla(self, _event):
        sel = self.lb_plantillas.curselection()
        if not sel:
            return
        nombre = self.lb_plantillas.get(sel[0])
        conn = sqlite3.connect(ARCHIVO_BD)
        row = conn.execute(
            "SELECT nombre, asunto, contenido FROM plantillas WHERE nombre=?",
            (nombre,)).fetchone()
        conn.close()
        if row:
            self.entry_plt_nombre.delete(0, tk.END)
            self.entry_plt_nombre.insert(0, row[0])
            self.entry_plt_asunto.delete(0, tk.END)
            self.entry_plt_asunto.insert(0, row[1] or "")
            self.editor_plt.delete("1.0", tk.END)
            self.editor_plt.insert("1.0", row[2] or "")

    def _nueva_plantilla(self):
        self.lb_plantillas.selection_clear(0, tk.END)
        self.entry_plt_nombre.delete(0, tk.END)
        self.entry_plt_nombre.insert(0, "Nueva plantilla")
        self.entry_plt_asunto.delete(0, tk.END)
        self.editor_plt.delete("1.0", tk.END)
        self.editor_plt.insert("1.0", "Hola {Nombre},\n\n{Mensaje}\n\nAtentamente,\n{Empresa}")
        self.entry_plt_nombre.focus()
        self.entry_plt_nombre.select_range(0, tk.END)

    def _guardar_plantilla(self):
        nombre  = self.entry_plt_nombre.get().strip()
        asunto  = self.entry_plt_asunto.get().strip()
        contenido = self.editor_plt.get("1.0", tk.END).strip()
        if not nombre:
            messagebox.showwarning("Aviso", "Escribe un nombre para la plantilla.")
            return
        conn = sqlite3.connect(ARCHIVO_BD)
        c = conn.cursor()
        c.execute("SELECT id FROM plantillas WHERE nombre=?", (nombre,))
        if c.fetchone():
            c.execute("UPDATE plantillas SET asunto=?, contenido=? WHERE nombre=?",
                      (asunto, contenido, nombre))
        else:
            c.execute("INSERT INTO plantillas (nombre, asunto, contenido, fecha_creacion) VALUES (?,?,?,?)",
                      (nombre, asunto, contenido, datetime.datetime.now().isoformat()))
        conn.commit()
        conn.close()
        self._refrescar_lb_plantillas()
        self._poblar_combo_plantillas()
        messagebox.showinfo("Guardado", f"Plantilla '{nombre}' guardada.")

    def _borrar_plantilla(self):
        sel = self.lb_plantillas.curselection()
        if not sel:
            messagebox.showwarning("Aviso", "Selecciona una plantilla para borrar.")
            return
        nombre = self.lb_plantillas.get(sel[0])
        if messagebox.askyesno("Confirmar", f"¿Eliminar la plantilla '{nombre}'?"):
            conn = sqlite3.connect(ARCHIVO_BD)
            conn.execute("DELETE FROM plantillas WHERE nombre=?", (nombre,))
            conn.commit()
            conn.close()
            self._refrescar_lb_plantillas()
            self._poblar_combo_plantillas()

    # ─── Lógica: historial ────────────────────────────────────

    def _cargar_historial(self):
        for item in self.tbl_historial.get_children():
            self.tbl_historial.delete(item)
        conn = sqlite3.connect(ARCHIVO_BD)
        rows = conn.execute("""
            SELECT id, nombre, canal, fecha_inicio, total, exitosos, fallidos
            FROM campanas ORDER BY id DESC LIMIT 100
        """).fetchall()
        conn.close()
        for row in rows:
            # Formatear fecha
            vals = list(row)
            if vals[3]:
                vals[3] = vals[3][:16].replace('T', ' ')
            self.tbl_historial.insert('', 'end', values=vals)

    def _ver_detalle(self):
        sel = self.tbl_historial.selection()
        if not sel:
            messagebox.showwarning("Aviso", "Selecciona una campaña del historial.")
            return
        cid = self.tbl_historial.item(sel[0])['values'][0]
        conn = sqlite3.connect(ARCHIVO_BD)
        rows = conn.execute("""
            SELECT nombre, contacto, canal, estado, fecha, error
            FROM envios WHERE campana_id=? ORDER BY id
        """, (cid,)).fetchall()
        conn.close()

        win = tk.Toplevel(self.root)
        win.title(f"Detalle — Campaña #{cid}")
        win.geometry("720x420")
        win.configure(bg=self.C_FONDO)

        cols = ("Nombre", "Contacto", "Canal", "Estado", "Fecha", "Error")
        tbl = ttk.Treeview(win, columns=cols, show='headings')
        for col, w in zip(cols, [130, 185, 75, 75, 130, 160]):
            tbl.heading(col, text=col)
            tbl.column(col, width=w, anchor='center')
        for row in rows:
            tbl.insert('', 'end', values=[str(v)[:50] if v else '' for v in row])
        vsb = ttk.Scrollbar(win, orient="vertical", command=tbl.yview)
        tbl.configure(yscrollcommand=vsb.set)
        tbl.pack(side='left', expand=True, fill='both', padx=8, pady=8)
        vsb.pack(side='left', fill='y', pady=8)

    def _abrir_pdf(self):
        sel = self.tbl_historial.selection()
        if not sel:
            messagebox.showwarning("Aviso", "Selecciona una campaña del historial.")
            return
        cid = self.tbl_historial.item(sel[0])['values'][0]
        conn = sqlite3.connect(ARCHIVO_BD)
        row = conn.execute("SELECT ruta_pdf FROM campanas WHERE id=?", (cid,)).fetchone()
        conn.close()
        if row and row[0] and os.path.exists(row[0]):
            os.startfile(row[0])
        else:
            messagebox.showinfo("Sin PDF",
                "No se encontró el PDF de esta campaña.\n"
                "Puede que el archivo haya sido movido o eliminado.")

    # ─── Lógica: configuración ────────────────────────────────

    def _cambiar_ruta(self):
        carpeta = filedialog.askdirectory(title="Carpeta donde guardar los reportes PDF")
        if carpeta:
            self.ruta_guardado = carpeta
            self.config["ruta_guardado"] = carpeta
            self.lbl_ruta.config(text=carpeta)

    def _guardar_config_ui(self):
        self.config["correo"]         = self.cfg_correo.get().strip()
        self.config["password"]       = self.cfg_pass.get().strip()
        self.config["nombre_empresa"] = self.cfg_empresa.get().strip()
        for clave, entry in self.cfg_wa.items():
            val = entry.get().strip()
            try:
                self.config[clave] = int(val) if clave != "prefijo_pais" else val
            except ValueError:
                messagebox.showerror("Error", f"El campo '{clave}' debe ser un número entero.")
                return
        self._guardar_config()
        messagebox.showinfo("Configuración guardada",
            "Los cambios han sido guardados correctamente.")

    # ─── Lógica: envío ────────────────────────────────────────

    def _sustituir(self, texto, nombre, mensaje_extra):
        fecha = datetime.datetime.now().strftime("%d/%m/%Y")
        empresa = self.config.get("nombre_empresa", "")
        return (texto
                .replace("{Nombre}", str(nombre))
                .replace("{Fecha}", fecha)
                .replace("{Mensaje}", str(mensaje_extra))
                .replace("{Empresa}", empresa))

    def _iniciar_envio(self, canal):
        if self.datos_df is None:
            messagebox.showwarning("Sin contactos",
                "Primero carga un archivo Excel con los contactos (paso 1).")
            return
        nombre_campana = self.entry_campana.get().strip()
        if not nombre_campana:
            messagebox.showwarning("Sin nombre",
                "Escribe un nombre para identificar esta campaña (paso 3).")
            return
        if canal in ("correo", "ambos"):
            if not self.config.get("correo") or not self.config.get("password"):
                messagebox.showwarning("Sin credenciales",
                    "Ve a la pestaña Configuración y completa el correo y la contraseña.")
                return

        total = len(self.datos_df)
        canales_desc = {"correo": "correo electrónico", "whatsapp": "WhatsApp",
                        "ambos": "correo electrónico y WhatsApp"}
        if not messagebox.askyesno("Confirmar",
            f"¿Enviar mensajes por {canales_desc[canal]} a {total} contactos?\n\n"
            f"Campaña: «{nombre_campana}»"):
            return

        conn = sqlite3.connect(ARCHIVO_BD)
        c = conn.cursor()
        c.execute("""
            INSERT INTO campanas (nombre, canal, fecha_inicio, total)
            VALUES (?,?,?,?)
        """, (nombre_campana, canal, datetime.datetime.now().isoformat(), total))
        self.campana_activa_id = c.lastrowid
        conn.commit()
        conn.close()

        self.evento_pausa.set()
        self.evento_cancelar.clear()
        self._bloquear_botones()

        threading.Thread(
            target=self._hilo_envio,
            args=(canal, nombre_campana),
            daemon=True
        ).start()

    def _hilo_envio(self, canal, nombre_campana):
        lista_envios = []
        exitosos = 0
        fallidos = 0
        total = len(self.datos_df)
        smtp = None

        try:
            # Conectar SMTP si hace falta
            if canal in ("correo", "ambos"):
                try:
                    smtp = self._conectar_smtp()
                except Exception as e:
                    messagebox.showerror("Error de correo",
                        f"No se pudo conectar al servidor de correo:\n{e}\n\n"
                        "Verifica tus credenciales en Configuración.")
                    self._desbloquear_botones()
                    return

            plantilla = self.editor_msg.get("1.0", tk.END).strip()
            asunto_tpl = self.entry_asunto.get().strip()
            wa_enviados = 0
            cuota_wa = int(self.config.get("wa_cuota_diaria", 150))

            for idx, fila in self.datos_df.iterrows():
                self.evento_pausa.wait()
                if self.evento_cancelar.is_set():
                    break

                nombre = str(fila.get('Nombre', 'Cliente')).strip()
                if nombre == 'nan':
                    nombre = 'Cliente'

                correo_d = str(fila.get('Correo', '')).strip()
                correo_d = '' if correo_d == 'nan' else correo_d

                numero_d = str(fila.get('Número', '')).strip()
                numero_d = '' if numero_d == 'nan' else numero_d

                msg_extra = str(fila.get('Mensaje', '')).strip()
                msg_extra = '' if msg_extra == 'nan' else msg_extra

                msg_final   = self._sustituir(plantilla,   nombre, msg_extra)
                asunto_final = self._sustituir(asunto_tpl, nombre, msg_extra)

                # ── Correo ──
                if canal in ("correo", "ambos") and correo_d and '@' in correo_d:
                    self._set_progreso(idx, total, f"Correo → {nombre}", correo_d)
                    try:
                        em = EmailMessage()
                        em['Subject'] = asunto_final
                        em['From']    = self.config["correo"]
                        em['To']      = correo_d
                        em.set_content(msg_final)
                        smtp.send_message(em)
                        lista_envios.append(self._reg("correo", nombre, correo_d, True, msg_final))
                        exitosos += 1
                    except Exception as e:
                        lista_envios.append(self._reg("correo", nombre, correo_d, False, error=str(e)))
                        fallidos += 1

                # ── WhatsApp ──
                if canal in ("whatsapp", "ambos") and numero_d:
                    if wa_enviados >= cuota_wa:
                        self._set_progreso(idx, total,
                            f"Cuota diaria de WA alcanzada ({cuota_wa}). Omitiendo {nombre}.", "")
                        lista_envios.append(self._reg("whatsapp", nombre, numero_d, False,
                                                      error="Cuota diaria alcanzada"))
                        fallidos += 1
                        continue

                    # Ventana horaria
                    h_ini = int(self.config.get("wa_hora_inicio", 8))
                    h_fin = int(self.config.get("wa_hora_fin", 20))
                    while not (h_ini <= datetime.datetime.now().hour < h_fin):
                        if self.evento_cancelar.is_set():
                            break
                        self._set_progreso(idx, total,
                            f"Fuera de horario permitido ({h_ini}:00–{h_fin}:00). Esperando...", "")
                        time.sleep(60)

                    if self.evento_cancelar.is_set():
                        break

                    self._set_progreso(idx, total, f"WhatsApp → {nombre}", numero_d)
                    try:
                        import pywhatkit
                        num = numero_d.replace(" ", "").replace("-", "")
                        if not num.startswith("+"):
                            prefijo = self.config.get("prefijo_pais", "+57")
                            num = prefijo + num
                        pywhatkit.sendwhatmsg_instantly(
                            num, msg_final, wait_time=15, tab_close=True, close_time=3)
                        wa_enviados += 1
                        lista_envios.append(self._reg("whatsapp", nombre, numero_d, True, msg_final))
                        exitosos += 1

                        # Anti-bloqueo: delay aleatorio
                        dmin = int(self.config.get("wa_delay_min", 10))
                        dmax = int(self.config.get("wa_delay_max", 22))
                        delay = random.uniform(dmin, dmax)

                        # Pausa larga cada 50 mensajes
                        if wa_enviados % 50 == 0:
                            pausa = random.uniform(200, 420)
                            self._set_progreso(idx, total,
                                f"Pausa de seguridad anti-bloqueo ({int(pausa/60)} min)...", "")
                            time.sleep(pausa)
                        else:
                            time.sleep(delay)

                    except ImportError:
                        lista_envios.append(self._reg("whatsapp", nombre, numero_d, False,
                                                      error="pywhatkit no instalado"))
                        fallidos += 1
                    except Exception as e:
                        lista_envios.append(self._reg("whatsapp", nombre, numero_d, False,
                                                      error=str(e)[:200]))
                        fallidos += 1

                pct = int(((idx + 1) / total) * 100)
                self.root.after(0, lambda p=pct: self.barra.configure(value=p))

            # Cerrar SMTP
            if smtp:
                try:
                    smtp.quit()
                except Exception:
                    pass

            # Guardar en BD
            self._persistir_envios(lista_envios, exitosos, fallidos)

            # Generar PDF
            ruta_pdf = None
            if lista_envios:
                ruta_pdf, err_pdf = generar_pdf_constancia(
                    self.campana_activa_id, nombre_campana, canal,
                    lista_envios, self.ruta_guardado)
                if err_pdf:
                    messagebox.showwarning("PDF", f"No se pudo generar el PDF:\n{err_pdf}")
                elif ruta_pdf:
                    conn = sqlite3.connect(ARCHIVO_BD)
                    conn.execute("UPDATE campanas SET ruta_pdf=? WHERE id=?",
                                 (ruta_pdf, self.campana_activa_id))
                    conn.commit()
                    conn.close()

            cancelado = self.evento_cancelar.is_set()
            estado = "cancelada" if cancelado else "completada"
            self._set_progreso(total - 1, total,
                f"Campaña {estado}: {exitosos} exitosos, {fallidos} con error.", "")

            self.root.after(0, self._cargar_historial)

            resumen = (f"Campaña {estado}.\n\n"
                       f"Mensajes enviados: {exitosos}\n"
                       f"Con errores:       {fallidos}\n"
                       f"Total procesados:  {len(lista_envios)}")
            if ruta_pdf:
                resumen += f"\n\nPDF guardado en:\n{ruta_pdf}"

            messagebox.showinfo("Resultado", resumen)

            if ruta_pdf and os.path.exists(ruta_pdf):
                if messagebox.askyesno("Abrir PDF",
                        "¿Deseas abrir la constancia PDF ahora?"):
                    os.startfile(ruta_pdf)

        except Exception as e:
            messagebox.showerror("Error inesperado", str(e))
        finally:
            self.root.after(0, self._desbloquear_botones)

    def _reg(self, canal, nombre, contacto, ok, msg="", error=""):
        return {
            'canal': canal, 'nombre': nombre, 'contacto': contacto,
            'estado': 'exitoso' if ok else 'fallido',
            'fecha': datetime.datetime.now().isoformat(),
            'mensaje_enviado': msg[:300] if msg else '',
            'error': error[:200] if error else '',
        }

    def _conectar_smtp(self):
        correo   = self.config["correo"]
        password = self.config["password"]
        if "@gmail.com" in correo:
            srv = smtplib.SMTP_SSL("smtp.gmail.com", 465)
            srv.login(correo, password)
        elif "@outlook.com" in correo or "@hotmail.com" in correo:
            srv = smtplib.SMTP("smtp.office365.com", 587)
            srv.starttls()
            srv.login(correo, password)
        else:
            raise ValueError(
                "Correo no soportado. Usa Gmail (@gmail.com) o Outlook (@outlook.com / @hotmail.com).")
        return srv

    def _persistir_envios(self, lista, exitosos, fallidos):
        conn = sqlite3.connect(ARCHIVO_BD)
        c = conn.cursor()
        for e in lista:
            c.execute("""
                INSERT INTO envios
                    (campana_id, nombre, contacto, canal, estado, fecha, mensaje_enviado, error)
                VALUES (?,?,?,?,?,?,?,?)
            """, (self.campana_activa_id, e['nombre'], e['contacto'], e['canal'],
                  e['estado'], e['fecha'], e['mensaje_enviado'], e['error']))
        c.execute("""
            UPDATE campanas SET fecha_fin=?, exitosos=?, fallidos=? WHERE id=?
        """, (datetime.datetime.now().isoformat(), exitosos, fallidos, self.campana_activa_id))
        conn.commit()
        conn.close()

    def _set_progreso(self, idx, total, texto, detalle):
        pct = int(((idx + 1) / total) * 100) if total > 0 else 0
        self.root.after(0, lambda t=texto: self.lbl_progreso.config(
            text=f"Progreso: {pct}%  —  {t}"))
        self.root.after(0, lambda d=detalle: self.lbl_detalle.config(text=d))

    def _bloquear_botones(self):
        self.root.after(0, lambda: [
            self.btn_correos.config(state="disabled"),
            self.btn_wa.config(state="disabled"),
            self.btn_ambos.config(state="disabled"),
            self.btn_pausa.config(state="normal"),
            self.btn_cancelar.config(state="normal"),
        ])

    def _desbloquear_botones(self):
        self.btn_correos.config(state="normal")
        self.btn_wa.config(state="normal")
        self.btn_ambos.config(state="normal")
        self.btn_pausa.config(state="disabled", text="Pausar", bg=self.C_SUB)
        self.btn_cancelar.config(state="disabled")
        self.evento_pausa.set()

    def _alternar_pausa(self):
        if self.evento_pausa.is_set():
            self.evento_pausa.clear()
            self.btn_pausa.config(text="Continuar", bg="#B45309")
            self.lbl_progreso.config(text="EN PAUSA — Haz clic en 'Continuar' para reanudar.")
        else:
            self.evento_pausa.set()
            self.btn_pausa.config(text="Pausar", bg=self.C_SUB)

    def _cancelar(self):
        if messagebox.askyesno("Cancelar envío",
                "¿Seguro que quieres cancelar la campaña en curso?\n\n"
                "Los mensajes ya enviados no se repetirán."):
            self.evento_cancelar.set()
            self.evento_pausa.set()
            self.lbl_progreso.config(text="Cancelando...")


# ═══════════════════════════════════════════════════════════════
# PUNTO DE ENTRADA
# ═══════════════════════════════════════════════════════════════

if __name__ == "__main__":
    root = tk.Tk()
    app = NotificadorPro(root)
    root.mainloop()
