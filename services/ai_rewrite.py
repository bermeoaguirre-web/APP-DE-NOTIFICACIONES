from groq import Groq

class AIRewriter:
    def __init__(self, api_key=""):
        self.api_key = api_key.strip()

    def improve_text(self, original_text, record_data=None):
        if not self.api_key:
            return "Error: La API Key está vacía."

        nombre = "[Nombre]"
        telefono = "[Teléfono]"
        resultado = "negativo"
        fecha = "hoy"

        if record_data:
            nombre = str(record_data.get('Nombre', nombre)).strip()
            telefono = str(record_data.get('Teléfono', record_data.get('Telefono', telefono))).strip()
            resultado = str(record_data.get('Resultado de la llamada', 'negativo')).strip().lower()
            fecha_bruta = str(record_data.get('Fecha de llamada', ''))
            fecha = fecha_bruta.split(" ")[0] if fecha_bruta else "hoy"

        try:
            client = Groq(api_key=self.api_key)
            system_prompt = f"""Eres un asistente jurídico de la Fiscalía General de la Nación. Redacta la constancia de llamada telefónica usando un lenguaje formal y técnico.
            No incluyas saludos ni texto adicional. Solo el cuerpo del documento.

            SI EL RESULTADO ES NEGATIVO:
            En desarrollo de las facultades investigativas y con el objeto de determinar la voluntad de la víctima frente a la continuación del proceso penal, se procedió el {fecha} a realizar gestiones de contacto telefónico al número {telefono} aportado en la denuncia y consignado en la noticia criminal para ubicar al señor(a) {nombre}.
            La finalidad consistía en verificar el interés de la víctima e informar sobre diligencias.
            Detalle: El equipo emitió señal de tono normal. Pese a los intentos, no se obtuvo respuesta. [Integrar aquí: {original_text}]. Se deja constancia.

            SI EL RESULTADO ES POSITIVO:
            En el marco de las actividades investigativas se efectuó contacto telefónico el {fecha} al número {telefono} aportado en la denuncia y consignado en la noticia criminal, logrando comunicación con {nombre}.
            Resultado: La víctima manifestó expresa y libremente su voluntad. [Integrar aquí: {original_text}]. La parte interesada confirmó su disposición para comparecer.
            """

            user_content = f"Redacta la constancia para el ciudadano {nombre}, Tel: {telefono}. Resultado: {resultado}."
            chat = client.chat.completions.create(
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_content}
                ],
                model="llama-3.3-70b-versatile",
                temperature=0.2
            )
            return chat.choices[0].message.content.strip()
        except Exception as e:
            return f"Error: {str(e)}"

    def generate_fundamento_archivo(self, original_text, record_data, tipo="actividades"):
        if not self.api_key:
            return "Error: La API Key está vacía."

        texto_limpio = str(original_text).strip()
        if not texto_limpio or texto_limpio.lower() == "nan":
            return ""

        try:
            client = Groq(api_key=self.api_key)

            if tipo == "hechos":
                system_prompt = "Corrige la redacción, la gramática, la ortografía y redacta en tercera persona llamando al narrador de los hechos como denunciante."
                user_content = f"Texto a corregir: {texto_limpio}"
            else:
                system_prompt = """Eres un redactor jurídico experto de la Fiscalía de Colombia.
                Tu ÚNICA tarea es mejorar la redacción del texto procesal que el usuario te entregue.
                REGLAS ESTRICTAS:
                1. Redacta de forma lineal, en tercera persona, usando lenguaje objetivo, técnico y formal.
                2. NO inventes nombres, hechos, fechas ni circunstancias que no estén en el texto original.
                3. NO agregues consideraciones jurídicas, citas de la corte, análisis del delito ni conclusiones. Tu trabajo es ÚNICAMENTE arreglar la gramática y formalizar la redacción.
                4. Devuelve ÚNICAMENTE los párrafos con la redacción mejorada, sin títulos, saludos ni explicaciones.
                """
                user_content = f"Mejora la redacción formal de este texto jurídico: {texto_limpio}"

            chat = client.chat.completions.create(
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_content}
                ],
                model="llama-3.3-70b-versatile",
                temperature=0.1
            )
            return chat.choices[0].message.content.strip()
        except Exception as e:
            return f"Error: {str(e)}"
