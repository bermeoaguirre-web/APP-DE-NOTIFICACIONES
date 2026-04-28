import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import smtplib
from email.message import EmailMessage
from docx import Document
import pywhatkit
import datetime
import time
import os
import threading

class AppAutomatizacion:
    def __init__(self, root):
        self.root = root
        self.root.title("Automatizador Pro - Correo y WhatsApp")
        self.root.geometry("600x750") # Ajustado para los 3 botones
        
        # --- PALETA DE COLORES ---
        self.color_blanco = "#FFFFFF"
        self.color_azul = "#003366"
        self.color_dorado = "#D4AF37"
        self.color_whatsapp = "#25D366" # Verde característico
        self.color_alerta = "#FF9800"
        self.color_fondo_word = "#E5E5E5"
        
        self.root.configure(bg=self.color_blanco)
        self.datos_df = None
        self.evento_pausa = threading.Event()
        self.evento_pausa.set()
        
        self.ruta_guardado = os.getcwd() 
        
        # --- CREACIÓN DE PESTAÑAS (TABS) ---
        estilo = ttk.Style()
        estilo.theme_use('clam')
        estilo.configure("TNotebook", background=self.color_blanco)
        estilo.configure("TNotebook.Tab", background=self.color_dorado, foreground=self.color_azul, font=("Segoe UI", 10, "bold"))
        estilo.map("TNotebook.Tab", background=[("selected", self.color_azul)], foreground=[("selected", self.color_blanco)])
        estilo.configure("TProgressbar", thickness=20, background=self.color_dorado, troughcolor=self.color_blanco)

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(expand=True, fill='both', padx=10, pady=10)

        self.tab_envios = tk.Frame(self.notebook, bg=self.color_blanco)
        self.tab_reporte = tk.Frame(self.notebook, bg=self.color_fondo_word)

        self.notebook.add(self.tab_envios, text="📤 Envíos y Automatización")
        self.notebook.add(self.tab_reporte, text="📝 Editor de Reporte (Word)")

        self.construir_pestaña_envios()
        self.construir_pestaña_reporte()

    def construir_pestaña_envios(self):
        tk.Label(self.tab_envios, text="AUTOMATIZADOR DE MENSAJERÍA", font=("Segoe UI", 16, "bold"), bg=self.color_blanco, fg=self.color_azul).pack(pady=10)
        
        # 1. Base de Datos
        self.btn_cargar = tk.Button(self.tab_envios, text="1. Cargar Base de Datos (.xlsx)", command=self.cargar_excel, bg=self.color_dorado, fg=self.color_azul, font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2")
        self.btn_cargar.pack(pady=2, fill='x', padx=50, ipady=3)
        self.lbl_estado_db = tk.Label(self.tab_envios, text="Ningún archivo cargado", bg=self.color_blanco, fg="gray", font=("Segoe UI", 9))
        self.lbl_estado_db.pack()
        
        self.btn_carpeta = tk.Button(self.tab_envios, text="Seleccionar Carpeta para Reporte", command=self.seleccionar_carpeta, bg="#E0E0E0", fg=self.color_azul, font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2")
        self.btn_carpeta.pack(pady=(5, 2), fill='x', padx=100, ipady=2)
        
        ruta_corta = self.ruta_guardado if len(self.ruta_guardado) < 50 else "..." + self.ruta_guardado[-47:]
        self.lbl_ruta = tk.Label(self.tab_envios, text=f"Se guardará en: {ruta_corta}", bg=self.color_blanco, fg="gray", font=("Segoe UI", 8))
        self.lbl_ruta.pack()
        
        tk.Frame(self.tab_envios, height=2, bg=self.color_azul).pack(fill='x', padx=50, pady=10)
        
        # 2. Credenciales
        tk.Label(self.tab_envios, text="Configuración de Correo Remitente", font=("Segoe UI", 12, "bold"), bg=self.color_blanco, fg=self.color_azul).pack()
        tk.Label(self.tab_envios, text="Tu Correo Electrónico:", bg=self.color_blanco, fg=self.color_azul, font=("Segoe UI", 10)).pack()
        self.entry_correo = tk.Entry(self.tab_envios, width=45, font=("Segoe UI", 10), bg="#F0F4F8", relief="flat")
        self.entry_correo.pack(pady=2, ipady=3)
        tk.Label(self.tab_envios, text="Contraseña de Aplicación:", bg=self.color_blanco, fg=self.color_azul, font=("Segoe UI", 10)).pack()
        self.entry_password = tk.Entry(self.tab_envios, width=45, show="*", font=("Segoe UI", 10), bg="#F0F4F8", relief="flat")
        self.entry_password.pack(pady=2, ipady=3)
        
        # --- NUEVO: 3 BOTONES DE ACCIÓN ---
        tk.Label(self.tab_envios, text="Opciones de Envío", font=("Segoe UI", 12, "bold"), bg=self.color_blanco, fg=self.color_azul).pack(pady=(10, 5))

        self.btn_solo_correos = tk.Button(self.tab_envios, text="📧 Enviar SOLO Correos", command=self.iniciar_hilo_correos, bg=self.color_azul, fg=self.color_blanco, font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2")
        self.btn_solo_correos.pack(pady=2, fill='x', padx=50, ipady=3)
        
        self.btn_solo_whatsapp = tk.Button(self.tab_envios, text="💬 Enviar SOLO WhatsApp", command=self.iniciar_hilo_whatsapp, bg=self.color_whatsapp, fg=self.color_blanco, font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2")
        self.btn_solo_whatsapp.pack(pady=2, fill='x', padx=50, ipady=3)

        self.btn_ambos = tk.Button(self.tab_envios, text="🚀 Enviar AMBOS (Correos y WhatsApp)", command=self.iniciar_hilo_ambos, bg=self.color_dorado, fg=self.color_azul, font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2")
        self.btn_ambos.pack(pady=2, fill='x', padx=50, ipady=3)

        # Botón de Pausa
        self.btn_pausa = tk.Button(self.tab_envios, text="Pausar Envíos", command=self.alternar_pausa, bg="gray", fg="white", font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2", state="disabled")
        self.btn_pausa.pack(pady=8, fill='x', padx=100, ipady=2)

        # 4. Barra de Progreso
        self.lbl_progreso = tk.Label(self.tab_envios, text="Progreso: 0%", bg=self.color_blanco, fg=self.color_azul, font=("Segoe UI", 10, "bold"))
        self.lbl_progreso.pack(pady=(5, 0))
        self.barra_progreso = ttk.Progressbar(self.tab_envios, orient="horizontal", length=400, mode="determinate", style="TProgressbar")
        self.barra_progreso.pack(pady=5)

    def construir_pestaña_reporte(self):
        tk.Label(self.tab_reporte, text="Edita el mensaje que aparecerá en tu archivo Word", bg=self.color_fondo_word, fg=self.color_azul, font=("Segoe UI", 11, "bold")).pack(pady=10)
        tk.Label(self.tab_reporte, text="Nota: Usa {fecha} donde quieras que aparezca la hora de generación.\nLa lista de contactos se añadirá automáticamente al final.", bg=self.color_fondo_word, fg="#555555", font=("Segoe UI", 9)).pack(pady=5)
        
        marco_papel = tk.Frame(self.tab_reporte, bg="gray", padx=1, pady=1)
        marco_papel.pack(expand=True, fill='both', padx=40, pady=10)

        self.editor_word = tk.Text(marco_papel, wrap="word", font=("Arial", 11), bg=self.color_blanco, fg="black", padx=30, pady=30, relief="flat")
        self.editor_word.pack(expand=True, fill='both')

        texto_plantilla = "CONSTANCIA OFICIAL DE ENVÍOS\n\nPor medio del presente documento, se deja constancia de que los mensajes han sido enviados de manera exitosa a través de nuestro sistema automatizado.\n\nFecha de emisión del reporte: {fecha}\n\nA continuación, se detalla la lista de contactos procesados correctamente:\n"
        self.editor_word.insert("1.0", texto_plantilla)

    # --- LÓGICA GENERAL ---
    def cargar_excel(self):
        ruta_archivo = filedialog.askopenfilename(filetypes=[("Archivos Excel", "*.xlsx")])
        if ruta_archivo:
            try:
                self.datos_df = pd.read_excel(ruta_archivo)
                if not all(col in self.datos_df.columns for col in ["Nombre", "Correo", "Número", "Mensaje"]):
                    messagebox.showerror("Error", "Faltan columnas obligatorias.")
                    self.datos_df = None
                    return
                self.lbl_estado_db.config(text=f"Archivo listo: {os.path.basename(ruta_archivo)}", fg="green")
            except Exception as e:
                messagebox.showerror("Error", str(e))

    def seleccionar_carpeta(self):
        carpeta = filedialog.askdirectory(title="Selecciona dónde guardar la constancia")
        if carpeta:
            self.ruta_guardado = carpeta
            ruta_corta = self.ruta_guardado if len(self.ruta_guardado) < 50 else "..." + self.ruta_guardado[-47:]
            self.lbl_ruta.config(text=f"Se guardará en: {ruta_corta}", fg="green")

    def configurar_servidor_smtp(self, remitente, password):
        if "@gmail.com" in remitente:
            server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
            server.login(remitente, password)
            return server
        elif "@outlook.com" in remitente or "@hotmail.com" in remitente:
            server = smtplib.SMTP("smtp.office365.com", 587)
            server.starttls()
            server.login(remitente, password)
            return server
        else:
            raise ValueError("Usa Gmail o Outlook/Hotmail.")

    def alternar_pausa(self):
        if self.evento_pausa.is_set():
            self.evento_pausa.clear()
            self.btn_pausa.config(text="Continuar Envíos", bg=self.color_alerta)
            self.lbl_progreso.config(text="Progreso: EN PAUSA...")
        else:
            self.evento_pausa.set()
            self.btn_pausa.config(text="Pausar Envíos", bg="gray")
            self.lbl_progreso.config(text="Progreso: Reanudando...")

    # --- GESTIÓN DE BOTONES ---
    def desactivar_botones(self):
        self.btn_solo_correos.config(state="disabled")
        self.btn_solo_whatsapp.config(state="disabled")
        self.btn_ambos.config(state="disabled")
        self.btn_pausa.config(state="normal")

    def reactivar_botones(self):
        self.btn_solo_correos.config(state="normal")
        self.btn_solo_whatsapp.config(state="normal")
        self.btn_ambos.config(state="normal")
        self.btn_pausa.config(state="disabled", text="Pausar Envíos", bg="gray")
        self.evento_pausa.set()

    # --- INICIADORES DE HILOS ---
    def iniciar_hilo_correos(self):
        self.desactivar_botones()
        threading.Thread(target=self.ejecutar_solo_correos).start()

    def iniciar_hilo_whatsapp(self):
        self.desactivar_botones()
        threading.Thread(target=self.ejecutar_solo_whatsapp).start()

    def iniciar_hilo_ambos(self):
        self.desactivar_botones()
        threading.Thread(target=self.ejecutar_ambos).start()

    # --- EJECUTORES (Se ejecutan en segundo plano) ---
    def ejecutar_solo_correos(self):
        exito = self._logica_correos()
        if exito: messagebox.showinfo("Éxito", "Proceso de correos terminado exitosamente.")
        self.reactivar_botones()

    def ejecutar_solo_whatsapp(self):
        exito = self._logica_whatsapp()
        if exito: messagebox.showinfo("Éxito", "Proceso de WhatsApp terminado exitosamente.")
        self.reactivar_botones()

    def ejecutar_ambos(self):
        # Primero enviamos correos
        exito_correos = self._logica_correos()
        # Solo si los correos salieron bien (o si el usuario lo permitió), pasamos a WhatsApp
        if exito_correos:
            time.sleep(2) # Pequeña pausa de seguridad
            self._logica_whatsapp()
            messagebox.showinfo("Éxito Total", "Ambos procesos (Correos y WhatsApp) terminaron exitosamente.")
        self.reactivar_botones()

    # --- LÓGICA MODULARIZADA (Las verdaderas instrucciones de envío) ---
    def _logica_correos(self):
        """Retorna True si completó correctamente, False si hubo error o se abortó."""
        if self.datos_df is None:
            messagebox.showwarning("Atención", "Carga la base de datos primero.")
            return False
            
        remitente, password = self.entry_correo.get(), self.entry_password.get()
        if not remitente or not password:
            messagebox.showwarning("Atención", "Ingresa credenciales de correo.")
            return False

        exitosos = []
        total_filas = len(self.datos_df)
        
        try:
            servidor = self.configurar_servidor_smtp(remitente, password)
            
            for index, fila in self.datos_df.iterrows():
                self.evento_pausa.wait()
                if pd.isna(fila['Correo']): continue

                msg = EmailMessage()
                msg['Subject'] = "Información Importante"
                msg['From'] = remitente
                msg['To'] = fila['Correo']
                msg.set_content(f"Hola {fila['Nombre']},\n\n{fila['Mensaje']}")
                
                servidor.send_message(msg)
                exitosos.append((fila['Nombre'], fila['Correo'], datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
                
                porcentaje = int(((index + 1) / total_filas) * 100)
                self.barra_progreso['value'] = porcentaje
                self.lbl_progreso.config(text=f"Enviando Correos: {porcentaje}%")
                self.root.update_idletasks()
                
            servidor.quit()
            if exitosos: self.generar_reporte_word(exitosos)
            return True
            
        except Exception as e:
            messagebox.showerror("Error de Envío", f"Fallo al enviar correos: {str(e)}")
            return False

    def _logica_whatsapp(self):
        """Retorna True si completó correctamente, False si hubo error."""
        if self.datos_df is None:
            messagebox.showwarning("Atención", "Carga la base de datos primero.")
            return False
            
        messagebox.showinfo("Aviso WhatsApp", "Iniciando proceso de WhatsApp.\nPor favor, NO uses el ratón ni el teclado mientras se envían.")
        total_filas = len(self.datos_df)
        
        try:
            for index, fila in self.datos_df.iterrows():
                self.evento_pausa.wait()
                if pd.isna(fila['Número']): continue
                
                numero = str(fila['Número'])
                if not numero.startswith("+"): numero = "+" + numero
                
                pywhatkit.sendwhatmsg_instantly(numero, f"Hola {fila['Nombre']}, {fila['Mensaje']}", wait_time=15, tab_close=True, close_time=3)
                time.sleep(2)
                
                porcentaje = int(((index + 1) / total_filas) * 100)
                self.barra_progreso['value'] = porcentaje
                self.lbl_progreso.config(text=f"Enviando WhatsApps: {porcentaje}%")
                self.root.update_idletasks()
                
            return True
            
        except Exception as e:
            messagebox.showerror("Error en WhatsApp", f"Ocurrió un error: {str(e)}")
            return False

    def generar_reporte_word(self, lista_exitosos):
        doc = Document()
        texto_personalizado = self.editor_word.get("1.0", tk.END).strip()
        fecha_actual = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        texto_personalizado = texto_personalizado.replace("{fecha}", fecha_actual)
        
        doc.add_paragraph(texto_personalizado)
        
        for nombre, correo, hora in lista_exitosos: 
            doc.add_paragraph(f"• {nombre} ({correo}) - Enviado: {hora}", style='List Bullet')
            
        ruta_final_archivo = os.path.join(self.ruta_guardado, 'Constancia_Envios.docx')
        doc.save(ruta_final_archivo)

if __name__ == "__main__":
    ventana_principal = tk.Tk()
    app = AppAutomatizacion(ventana_principal)
    ventana_principal.mainloop()