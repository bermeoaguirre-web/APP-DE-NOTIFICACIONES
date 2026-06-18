# Formato del archivo Excel de contactos

Tu archivo Excel debe tener exactamente estas 4 columnas en la primera fila:

| Nombre        | Correo                   | Número        | Mensaje                          |
|---------------|--------------------------|---------------|----------------------------------|
| Juan Pérez    | juan@ejemplo.com         | 3001234567    | Su cita es el lunes a las 9am   |
| María López   | maria@ejemplo.com        | 57 3009876543 | Tiene un saldo pendiente         |
| Carlos Ruiz   |                          | +573005551234 | Por favor comunicarse con nuestras oficinas |

## Reglas importantes

- **Nombre**: obligatorio siempre.
- **Correo**: déjalo vacío si solo vas a enviar WhatsApp.
- **Número**: déjalo vacío si solo vas a enviar correo. Puedes escribirlo con o sin el +57.
- **Mensaje**: el texto que irá en la variable {Mensaje} de tu plantilla.

## Columnas opcionales

Puedes agregar más columnas (Empresa, Ciudad, etc.) pero el programa solo lee las 4 anteriores.

## Consejos

- Guarda el archivo en formato **.xlsx** (Excel moderno), no .xls ni .csv.
- No borres la primera fila (encabezados).
- No uses celdas combinadas.
