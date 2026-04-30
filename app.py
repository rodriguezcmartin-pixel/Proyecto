import streamlit as st
import pandas as pd
from datetime import datetime
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders

# -------------------------------
# CONFIGURACIÓN
# -------------------------------
st.set_page_config(page_title="Seguimiento de Obra", layout="centered")

# -------------------------------
# LOGO EMPRESA
# -------------------------------
st.image("logo.png", width=200)  # Añade tu logo al repositorio

st.title("📋 Seguimiento de Obra")

# -------------------------------
# LISTAS
# -------------------------------
tareas = [
    "Trazado y marcado de cajas, tubos y cuadros",
    "Ejecución rozas en paredes y techos",
    "Montaje de soportes",
    "Colocación tubos y conductos",
    "Tendido de cables",
    "Identificación y etiquetado",
    "Conexionado de cables en bornes o regletas",
    "Instalación y conexionado de mecanismos",
    "Fijación de carril DIN y mecanismos en cuadro eléctrico",
    "Cableado interno del cuadro eléctrico",
    "Configuración de equipos domóticos y/o automáticos",
    "Conexionado de sensores/actuadores",
    "Pruebas de continuidad",
    "Pruebas de aislamiento",
    "Verificación de tierras",
    "Programación del automatismo",
    "Pruebas de funcionamiento"
]

estados = [
    "Avance de la tarea en torno al 25%",
    "Avance de la tarea en torno al 50%",
    "Avance de la tarea en torno al 75%",
    "OK, finalizado sin errores",
    "Finalizado, pero con errores pendientes",
    "Finalizado y corregidos los errores"
]

# -------------------------------
# FORMULARIO
# -------------------------------
with st.form("formulario"):
    tarea = st.selectbox("Selecciona la tarea", tareas)
    estado = st.selectbox("Estado de la tarea", estados)
    trabajador = st.text_input("Nombre del trabajador")
    fecha = st.date_input("Fecha", datetime.today())

    enviar = st.form_submit_button("Guardar registro")

# -------------------------------
# GUARDAR DATOS
# -------------------------------
if "datos" not in st.session_state:
    st.session_state.datos = pd.DataFrame(columns=[
        "Tarea", "Estado", "Trabajador", "Fecha"
    ])

if enviar:
    nuevo = pd.DataFrame({
        "Tarea": [tarea],
        "Estado": [estado],
        "Trabajador": [trabajador],
        "Fecha": [fecha]
    })

    st.session_state.datos = pd.concat([st.session_state.datos, nuevo], ignore_index=True)
    st.success("Registro guardado correctamente")

# -------------------------------
# MOSTRAR TABLA
# -------------------------------
st.subheader("📊 Registros")
st.dataframe(st.session_state.datos)

# -------------------------------
# DESCARGAR EXCEL
# -------------------------------
def convertir_excel(df):
    return df.to_excel("registro.xlsx", index=False)

if not st.session_state.datos.empty:
    excel = "registro.xlsx"
    st.session_state.datos.to_excel(excel, index=False)

    with open(excel, "rb") as f:
        st.download_button(
            label="⬇️ Descargar Excel",
            data=f,
            file_name="seguimiento_obra.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

# -------------------------------
# ENVÍO POR EMAIL
# -------------------------------
st.subheader("📧 Enviar Excel por correo")

email_remitente = st.text_input("Tu correo")
password = st.text_input("Contraseña de aplicación", type="password")
email_destino = st.text_input("Correo destinatario")

if st.button("Enviar Excel por Email"):

    try:
        msg = MIMEMultipart()
        msg['From'] = email_remitente
        msg['To'] = email_destino
        msg['Subject'] = "Seguimiento de obra"

        archivo = "registro.xlsx"
        adjunto = open(archivo, "rb")

        parte = MIMEBase('application', 'octet-stream')
        parte.set_payload(adjunto.read())
        encoders.encode_base64(parte)
        parte.add_header('Content-Disposition', f"attachment; filename={archivo}")

        msg.attach(parte)

        servidor = smtplib.SMTP('smtp.gmail.com', 587)
        servidor.starttls()
        servidor.login(email_remitente, password)
        servidor.send_message(msg)
        servidor.quit()

        st.success("Correo enviado correctamente")

    except Exception as e:
        st.error(f"Error al enviar el correo: {e}")