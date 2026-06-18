import pandas as pd

class ExcelProcessor:
    def load_and_validate(self, file_path):
        try:
            df = pd.read_excel(file_path, dtype=str)

            columnas_mayusculas = [str(c).strip().upper() for c in df.columns.tolist()]

            es_constancia = 'RESULTADO DE LA LLAMADA' in columnas_mayusculas or 'CONTENIDO DE LA LLAMADA' in columnas_mayusculas

            es_archivo = (
                'DELITO' in columnas_mayusculas or
                'CAUSAL DE ARCHIVO' in columnas_mayusculas or
                'HECHOS' in columnas_mayusculas or
                'UBICACIÓN' in columnas_mayusculas or
                'UBICACION' in columnas_mayusculas
            )

            if not es_constancia and not es_archivo:
                mensaje = (
                    "El Excel no tiene el formato correcto.\n\n"
                    "- Para Constancias necesita columnas como: 'Resultado de la llamada'\n"
                    "- Para Órdenes de Archivo necesita columnas como: 'DELITO', 'HECHOS' o 'UBICACIÓN'"
                )
                return False, mensaje, []

            df = df.fillna('')
            records = df.to_dict('records')

            return True, "Validación exitosa", records

        except Exception as e:
            return False, f"Error crítico al leer el archivo Excel: {str(e)}", []
