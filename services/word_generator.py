import os
import sys
import re
import pandas as pd
from docxtpl import DocxTemplate, InlineImage, RichText
from docx.shared import Mm

def obtener_ruta_recursos(ruta_relativa):
    try:
        ruta_base = sys._MEIPASS
    except Exception:
        ruta_base = os.path.abspath(".")
    return os.path.join(ruta_base, ruta_relativa)

class WordGenerator:
    def __init__(self, templates_dir="templates"):
        self.templates_dir = obtener_ruta_recursos(templates_dir)

    def _get_val(self, record, posibles_nombres):
        for key, value in record.items():
            k_clean = str(key).strip().lower().replace('á','a').replace('é','e').replace('í','i').replace('ó','o').replace('ú','u')
            for nombre in posibles_nombres:
                n_clean = nombre.strip().lower().replace('á','a').replace('é','e').replace('í','i').replace('ó','o').replace('ú','u')
                if k_clean == n_clean:
                    return str(value).strip() if pd.notna(value) else ""
        return ""

    def _split_names(self, full_name):
        parts = str(full_name).strip().split()
        if len(parts) == 0: return "", ""
        if len(parts) == 1: return parts[0], ""
        if len(parts) == 2: return parts[0], parts[1]
        if len(parts) == 3: return parts[0], " ".join(parts[1:])
        return " ".join(parts[:2]), " ".join(parts[2:])

    def _parse_doc(self, doc_string):
        doc_str = str(doc_string).upper()
        num = re.sub(r'\D', '', doc_str)
        marks = {'CC': '', 'TI': '', 'CE': '', 'PAS': '', 'OTRO': '', 'NUM': num}

        if 'C.C' in doc_str or 'CC' in doc_str or 'CEDULA' in doc_str:
            marks['CC'] = 'X'
        elif 'T.I' in doc_str or 'TI' in doc_str or 'TARJETA' in doc_str:
            marks['TI'] = 'X'
        elif 'C.E' in doc_str or 'CE' in doc_str or 'EXTRANJERIA' in doc_str:
            marks['CE'] = 'X'
        elif 'PAS' in doc_str or 'PASAPORTE' in doc_str:
            marks['PAS'] = 'X'
        elif doc_str.strip() != "":
            marks['OTRO'] = 'X'
        return marks

    def generate_preview_text(self, record):
        return self._get_val(record, ['Contenido de la llamada', 'Contenido', 'Observaciones'])

    def _preparar_datos(self, record, custom_text, server_data, signature_path, doc):
        datos = {str(k): str(v) for k, v in record.items()}
        fecha_bruta = self._get_val(record, ['Fecha de llamada', 'Fecha'])
        datos['Fecha'] = fecha_bruta.split(" ")[0] if fecha_bruta else ""
        datos['Descripcion_Asunto'] = custom_text
        datos.update(server_data)

        if signature_path and os.path.exists(signature_path):
            try:
                datos['Firma_Imagen'] = InlineImage(doc, signature_path, width=Mm(45))
            except Exception:
                datos['Firma_Imagen'] = ""
        else:
            datos['Firma_Imagen'] = ""

        nc = self._get_val(record, ['Número de noticia criminal', 'Noticia Criminal'])
        if len(nc) == 21:
            datos['nc_dpto'] = nc[0:2]
            datos['nc_mun'] = nc[2:5]
            datos['nc_ent'] = nc[5:7]
            datos['nc_uni'] = nc[7:12]
            datos['nc_anio'] = nc[12:16]
            datos['nc_cons'] = nc[16:21]
        else:
            datos['nc_dpto'] = datos['nc_mun'] = datos['nc_ent'] = datos['nc_uni'] = datos['nc_anio'] = ''
            datos['nc_cons'] = nc
        return datos

    def create_document(self, record, custom_text, server_data, signature_path, output_dir, export_format="word"):
        resultado = self._get_val(record, ['Resultado de la llamada', 'Resultado']).lower()
        template_name = "constancia_positiva.docx" if 'positivo' in resultado else "constancia_negativa.docx"
        template_path = os.path.join(self.templates_dir, template_name)
        if not os.path.exists(template_path):
            raise FileNotFoundError(f"Falta plantilla: {template_path}")

        doc = DocxTemplate(template_path)
        context = self._preparar_datos(record, custom_text, server_data, signature_path, doc)
        doc.render(context)
        nc_filename = self._get_val(record, ['Número de noticia criminal', 'Noticia Criminal']) or "SIN_NUMERO"
        return self._guardar_y_exportar(doc, output_dir, f"{nc_filename} constancia de llamada", export_format)

    def get_hechos_actividades(self, record):
        hechos = self._get_val(record, ['HECHOS', 'Resumen de los Hechos'])
        actividades = self._get_val(record, ['ACTIVIDADES REALIZADAS', 'Actividades'])
        return hechos, actividades

    def create_orden_archivo(self, record, hechos_texto, actividades_texto, server_data, signature_path, output_dir, template_name, export_format="word"):
        template_path = os.path.join(self.templates_dir, template_name)
        if not os.path.exists(template_path):
            raise FileNotFoundError(f"Plantilla no encontrada: {template_name}")

        doc = DocxTemplate(template_path)
        datos = {}
        datos.update(server_data)

        datos['Hechos_IA'] = RichText(str(hechos_texto).strip()) if hechos_texto else ""
        datos['Actividades_IA'] = RichText(str(actividades_texto).strip()) if actividades_texto else ""

        datos['Delito'] = self._get_val(record, ['DELITO'])
        datos['Fecha_Denuncia'] = self._get_val(record, ['FECHA DE DENUNCIA'])
        datos['Denunciante'] = self._get_val(record, ['DENUNCIANTE'])
        datos['Fecha_Hechos'] = self._get_val(record, ['FECHA DE LOS HECHOS'])

        v_nombres, v_apellidos = self._split_names(self._get_val(record, ['NOMBRE DE LA VICTIMA']))
        v_doc = self._parse_doc(self._get_val(record, ['IDENTIFICACION']))
        datos.update({
            'V_Nombres': v_nombres, 'V_Apellidos': v_apellidos,
            'V_Tel': self._get_val(record, ['TELEFONO']),
            'V_Correo': self._get_val(record, ['CORREO ELECTRONICO']),
            'V_Dir': self._get_val(record, ['DIRECCION'])
        })
        datos.update({'V_CC': v_doc['CC'], 'V_TI': v_doc['TI'], 'V_CE': v_doc['CE'], 'V_PAS': v_doc['PAS'], 'V_OTRO': v_doc['OTRO'], 'V_NUM': v_doc['NUM']})

        i_nombres, i_apellidos = self._split_names(self._get_val(record, ['INDICIADO']))
        i_doc = self._parse_doc(self._get_val(record, ['CEDULA INDICIADO']))
        datos.update({
            'I_Nombres': i_nombres, 'I_Apellidos': i_apellidos,
            'I_Tel': self._get_val(record, ['TELEFONO INDICIADO']),
            'I_Correo': self._get_val(record, ['CORREO INDICIADO']),
            'I_Dir': self._get_val(record, ['DIRECCION INDICIADO'])
        })
        datos.update({'I_CC': i_doc['CC'], 'I_TI': i_doc['TI'], 'I_CE': i_doc['CE'], 'I_PAS': i_doc['PAS'], 'I_OTRO': i_doc['OTRO'], 'I_NUM': i_doc['NUM']})

        nc = self._get_val(record, ['NUMERO NOTICIA CRIMINAL'])
        if len(nc) == 21:
            datos['nc_dpto'] = nc[0:2]; datos['nc_mun'] = nc[2:5]; datos['nc_ent'] = nc[5:7]
            datos['nc_uni'] = nc[7:12]; datos['nc_anio'] = nc[12:16]; datos['nc_cons'] = nc[16:21]
        else:
            datos['nc_dpto'] = datos['nc_mun'] = datos['nc_ent'] = datos['nc_uni'] = datos['nc_anio'] = ''
            datos['nc_cons'] = nc

        if signature_path and os.path.exists(signature_path):
            try:
                datos['Firma_Imagen'] = InlineImage(doc, signature_path, width=Mm(45))
            except Exception:
                datos['Firma_Imagen'] = ""
        else:
            datos['Firma_Imagen'] = ""

        doc.render(datos)
        nc_filename = nc if nc else "SIN_NUMERO"
        return self._guardar_y_exportar(doc, output_dir, f"{nc_filename} Orden de archivo", export_format)

    def _guardar_y_exportar(self, doc, output_dir, base_filename, export_format):
        output_dir_abs = os.path.abspath(output_dir)
        docx_path = os.path.join(output_dir_abs, f"{base_filename}.docx")
        doc.save(docx_path)

        if export_format == "pdf":
            try:
                import pythoncom
                import win32com.client.dynamic
            except ImportError:
                raise Exception("La exportación a PDF requiere pywin32 (solo disponible en Windows).")

            pdf_path = os.path.join(output_dir_abs, f"{base_filename}.pdf")
            pythoncom.CoInitialize()
            word_app = None
            word_doc = None
            try:
                word_app = win32com.client.dynamic.Dispatch("Word.Application")
                word_app.Visible = False
                word_app.DisplayAlerts = False
                word_doc = word_app.Documents.Open(docx_path)
                word_doc.SaveAs(pdf_path, FileFormat=17)
            except Exception as e:
                raise Exception(f"Fallo al guardar PDF: {str(e)}")
            finally:
                if word_doc: word_doc.Close(SaveChanges=0)
                if word_app: word_app.Quit()
                pythoncom.CoUninitialize()

            if os.path.exists(docx_path) and os.path.exists(pdf_path):
                try:
                    os.remove(docx_path)
                except Exception:
                    pass
            return pdf_path
        return docx_path
