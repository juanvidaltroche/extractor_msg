import os
import pandas as pd
import extract_msg

# Carpeta actual (donde está el script y los .msg)
carpeta = "."

# Lista para almacenar los datos
datos = []

# Función para limpiar texto
def limpiar(texto):
    if texto is None:
        return ""
    return str(texto).replace("\x00", "").strip()

# Recorremos los archivos .msg
for archivo in os.listdir(carpeta):
    if archivo.endswith(".msg"):
        try:
            msg = extract_msg.Message(os.path.join(carpeta, archivo))
            
            # Extraemos y limpiamos datos
            asunto = limpiar(msg.subject)
            remitente = limpiar(msg.sender)
            destinatarios = limpiar(msg.to)
            fecha = limpiar(msg.date)
            cuerpo = limpiar(msg.body[:200])  # primeros 200 caracteres

            # Guardamos en la lista
            datos.append({
                "Archivo": archivo,
                "Asunto": asunto,
                "Remitente": remitente,
                "Destinatarios": destinatarios,
                "Fecha": fecha,
                "Cuerpo (resumen)": cuerpo
            })
        except Exception as e:
            print(f"⚠️ Error leyendo {archivo}: {e}")

# Convertimos a DataFrame
df = pd.DataFrame(datos)

# Guardamos en Excel
df.to_excel("correos.xlsx", index=False, engine="openpyxl")

print("✅ Datos exportados a correos.xlsx")
