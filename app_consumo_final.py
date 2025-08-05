
import streamlit as st
import pandas as pd
import os
import json
from datetime import date, datetime
from io import BytesIO
import xlsxwriter
import pytz

USERS_FILE = "usuarios.json"
DATA_FILE = "registro_consumo.xlsx"

# ==== ESTILO PERSONALIZADO ====
st.markdown("""
    <style>
    /* Estilo general (modo claro por defecto) */
    .stApp {
        background-color: #ffffff;
        color: #000000;
    }
    h1, h2, h3, .markdown-text-container h1 {
        color: #DAA520 !important;
    }
    label, .stRadio label, .stCheckbox label, .stTextInput label, .stNumberInput label, .stDateInput label {
        color: #000000 !important;
        font-weight: 600;
    }
    input, textarea, .stNumberInput input, .stTextInput input, .stDateInput input {
        border-radius: 8px !important;
        border: 1px solid #DAA520 !important;
        background-color: #f5f5f5 !important;
        color: black !important;
    }
    .stRadio, .stCheckbox {
        background-color: #f0f0f0 !important;
        border: 1px solid #DAA520 !important;
        border-radius: 8px;
        padding: 0.5em;
    }
    button[kind="primary"] {
        background-color: #DAA520 !important;
        color: black !important;
        border: none;
        border-radius: 6px;
        font-weight: bold;
    }
    button[kind="secondary"] {
        background-color: #ccc !important;
        color: black !important;
        border-radius: 6px;
    }
    .stDataFrame {
        border: 1px solid #DAA520;
        border-radius: 10px;
        padding: 5px;
        background-color: #fafafa;
        color: black;
    }

    /* Estilo para modo oscuro */
    @media (prefers-color-scheme: dark) {
        .stApp {
            background-color: #1e1e1e;
            color: #ffffff;
        }
        h1, h2, h3, .markdown-text-container h1 {
            color: #FFD700 !important;
        }
        label, .stRadio label, .stCheckbox label, .stTextInput label, .stNumberInput label, .stDateInput label {
            color: #ffffff !important;
        }
        input, textarea, .stNumberInput input, .stTextInput input, .stDateInput input {
            border-radius: 8px !important;
            border: 1px solid #FFD700 !important;
            background-color: #2a2a2a !important;
            color: white !important;
        }
        .stRadio, .stCheckbox {
            background-color: #2a2a2a !important;
            border: 1px solid #FFD700 !important;
        }
        button[kind="primary"] {
            background-color: #FFD700 !important;
            color: black !important;
        }
        button[kind="secondary"] {
            background-color: #444 !important;
            color: white !important;
        }
        .stDataFrame {
            border: 1px solid #FFD700;
            background-color: #2e2e2e;
            color: white;
        }
    }
    </style>
""", unsafe_allow_html=True)

# (El resto del script es idéntico al anterior)
def cargar_usuarios():
    if os.path.exists(USERS_FILE):
        with open(USERS_FILE, "r") as f:
            return json.load(f)
    else:
        return {
            "admin": {"password": "1234", "role": "admin"},
        }

def guardar_usuarios(users):
    with open(USERS_FILE, "w") as f:
        json.dump(users, f)

def registrar_usuario(usuarios):
    st.subheader("🧾 Registro de nuevo usuario")
    nuevo_user = st.text_input("Nuevo nombre de usuario")
    nueva_pass = st.text_input("Nueva contraseña", type="password")
    if st.button("Registrar usuario"):
        if nuevo_user in usuarios:
            st.warning("⚠️ Ese nombre de usuario ya existe.")
        elif nuevo_user == "" or nueva_pass == "":
            st.warning("❗ Debes completar ambos campos.")
        else:
            usuarios[nuevo_user] = {"password": nueva_pass, "role": "usuario"}
            guardar_usuarios(usuarios)
            st.success(f"✅ Usuario '{nuevo_user}' registrado con éxito.")

def cambiar_contrasenas_admin(usuarios):
    st.subheader("🔑 Cambiar contraseñas de usuarios")
    for user in usuarios:
        nueva = st.text_input(f"Nueva contraseña para '{user}'", type="password")
        if st.button(f"Actualizar '{user}'"):
            usuarios[user]["password"] = nueva
            guardar_usuarios(usuarios)
            st.success(f"✅ Contraseña de '{user}' actualizada.")

def login(usuarios):
    st.title("🔐 Ingreso de Usuario")
    username = st.text_input("Usuario")
    password = st.text_input("Contraseña", type="password")
    if st.button("Ingresar"):
        if username in usuarios and usuarios[username]["password"] == password:
            st.session_state["logged_in"] = True
            st.session_state["user"] = username
            st.session_state["role"] = usuarios[username]["role"]
        else:
            st.error("❌ Usuario o contraseña incorrectos")

def guardar_datos(data):
    df = pd.DataFrame([data])

    # Si el archivo existe, leerlo
    if os.path.exists(DATA_FILE):
        existing_df = pd.read_excel(DATA_FILE)
        df = pd.concat([existing_df, df], ignore_index=True)

    # Definir columnas deseadas en orden
    columnas_finales = [
        "Fecha", "Bocamina", "Maestro", "Guardia", "Nombre_labor", "Numero_disparos",
        "Fulminantes_Unid", "Dinamita_Unid", "Emulnor_Unid", "Mecha_m", "Nitrato_kg",
        "Petroleo_GL", "Usos_petroleo", "Observaciones", "Usuario", "Fecha_registro", "Hora_registro"
    ]

    # Añadir columnas faltantes como vacías
    for col in columnas_finales:
        if col not in df.columns:
            df[col] = ""

    # Ordenar columnas
    df = df[columnas_finales]

    # Guardar
    df.to_excel(DATA_FILE, index=False)

    if os.path.exists(DATA_FILE):
        existing_df = pd.read_excel(DATA_FILE)
        df["Fecha"] = pd.to_datetime(df["Fecha"]).dt.date
        
        df = pd.concat([existing_df, df], ignore_index=True)
    df = df[[
        "Fecha", "Bocamina", "Maestro", "Guardia", "Nombre_labor", "Numero_disparos",
        "Fulminantes_Unid", "Dinamita_Unid", "Emulnor_Unid", "Mecha_m", "Nitrato_kg",
        "Petroleo_GL", "Usos_petroleo", "Observaciones", "Usuario", "Fecha_registro", "Hora_registro"
    ]]
    df.to_excel(DATA_FILE, index=False)



def mostrar_stock_actual():
    st.subheader("📦 Stock Actual Calculado")

    if os.path.exists(DATA_FILE):
        df = pd.read_excel(DATA_FILE)
        df["Fecha"] = pd.to_datetime(df["Fecha"]).dt.date
        

        columnas_numericas = [
            "Fulminantes_Unid", "Dinamita_Unid", "Emulnor_Unid",
            "Mecha_m", "Nitrato_kg", "Petroleo_GL"
        ]

        df["Observaciones"] = df["Observaciones"].fillna("").astype(str).str.upper()
        entrega = df[df["Observaciones"].str.contains("ENTREGA")]
        stock_ini = df[df["Observaciones"].str.contains("STOCK INICIAL")]
        consumos = df[~df["Observaciones"].str.contains("ENTREGA|STOCK INICIAL")]

        suma_entrega = entrega[columnas_numericas].sum(numeric_only=True)
        suma_stock = stock_ini[columnas_numericas].sum(numeric_only=True)
        suma_consumo = consumos[columnas_numericas].sum(numeric_only=True)

        stock_actual = (suma_entrega + suma_stock - suma_consumo).fillna(0)

        st.dataframe(stock_actual.to_frame(name="Stock Actual").style.format("{:,.2f}"))





def mostrar_datos_admin():
    st.subheader("📊 Datos registrados")
    if os.path.exists(DATA_FILE):
        df = pd.read_excel(DATA_FILE)
        df["Fecha"] = pd.to_datetime(df["Fecha"]).dt.date
        

        df["Seleccionar"] = False  # Agrega columna para checkboxes

        edited_df = st.data_editor(
            df,
            column_config={
                "Seleccionar": st.column_config.CheckboxColumn("Seleccionar", help="Marcar para eliminar")
            },
            hide_index=True,
            use_container_width=True,
            num_rows="dynamic"
        )

        seleccionados = edited_df[edited_df["Seleccionar"] == True]

        if not seleccionados.empty:
            if st.button("🗑️ Borrar seleccionados"):
                with st.expander("⚠️ Confirmar eliminación"):
                    st.write(seleccionados.drop(columns=["Seleccionar"]))
                    if st.button("✅ Sí, eliminar"):
                        df_filtrado = df.drop(seleccionados.index)
                        df_filtrado = df_filtrado.drop(columns=["Seleccionar"])
                        df_filtrado.to_excel(DATA_FILE, index=False)
                        st.success("Filas eliminadas exitosamente. Recarga la página.")
                        st.experimental_rerun()

        if st.button("📥 Preparar archivo Excel para descargar"):
            output = BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                df.to_excel(writer, index=False, sheet_name='Consumo')

                workbook = writer.book
                worksheet = writer.sheets['Consumo']

                columnas_numericas = [
                    "Fulminantes_Unid", "Dinamita_Unid", "Emulnor_Unid",
                    "Mecha_m", "Nitrato_kg", "Petroleo_GL"
                ]

                df["Observaciones"] = df["Observaciones"].fillna("").astype(str).str.upper()
                entrega = df[df["Observaciones"].str.contains("ENTREGA")]
                stock_ini = df[df["Observaciones"].str.contains("STOCK INICIAL")]
                consumos = df[~df["Observaciones"].str.contains("ENTREGA|STOCK INICIAL")]

                suma_entrega = entrega[columnas_numericas].sum(numeric_only=True)
                suma_stock = stock_ini[columnas_numericas].sum(numeric_only=True)
                suma_consumo = consumos[columnas_numericas].sum(numeric_only=True)
                stock_actual = (suma_entrega + suma_stock - suma_consumo).fillna(0)

                start_row = len(df) + 2
                format_bold = workbook.add_format({'bold': True})
                format_yellow = workbook.add_format({'bold': True, 'bg_color': '#FFFF00'})

                worksheet.write(start_row, 0, "CONSUMO TOTAL", format_bold)
                for i, col in enumerate(columnas_numericas, start=6):
                    worksheet.write(start_row, i, suma_consumo[col])

                worksheet.write(start_row + 1, 0, "STOCK INICIAL", format_bold)
                for i, col in enumerate(columnas_numericas, start=6):
                    worksheet.write(start_row + 1, i, suma_stock[col])

                worksheet.write(start_row + 2, 0, "ENTREGA TOTAL", format_bold)
                for i, col in enumerate(columnas_numericas, start=6):
                    worksheet.write(start_row + 2, i, suma_entrega[col])

                worksheet.write(start_row + 3, 0, "STOCK ACTUAL", format_yellow)
                for i, col in enumerate(columnas_numericas, start=6):
                    worksheet.write(start_row + 3, i, stock_actual[col])

            output.seek(0)
            st.download_button(
                label="⬇️ Descargar Excel",
                data=output,
                file_name="registro_consumo.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )


def app_formulario():
    st.markdown('<h1 style="color:gold;">📋 Registro de Consumo</h1>', unsafe_allow_html=True)
    if "guardar_pendiente" not in st.session_state:
        st.session_state["guardar_pendiente"] = False

    fecha = st.date_input("Fecha", value=date.today(), key="fecha")
    bocamina = st.radio("Bocamina", ["NIVEL 03", "NIVEL 04", "PACOLLON"], key="bocamina")
    maestro = st.text_input("Nombre del maestro", key="maestro")
    guardia = st.radio("Guardia", ["Día", "Noche"], key="guardia")
    nombre_labor = st.text_input("Nombre de labor", key="nombre_labor")
    numero_disparos = st.number_input("Número de disparos", min_value=0, step=1, key="numero_disparos")

    fulminantes = st.number_input("Fulminantes (Unid.)", min_value=0, key="fulminantes")
    dinamita = st.number_input("Dinamita (Unid.)", min_value=0, key="dinamita")
    emulnor = st.number_input("Emulnor (Unid.)", min_value=0, key="emulnor")
    mecha = st.number_input("Mecha de seguridad (m)", min_value=0.0, key="mecha")
    nitrato = st.number_input("Nitrato (kg)", min_value=0.0, key="nitrato")
    petroleo = st.number_input("Petróleo (GL)", min_value=0.0, key="petroleo")

    st.markdown("**¿En qué se gastó el petróleo? (Máx. 2 opciones)**")
    opciones = ["COMPRESORA", "SCOOP", "VOLADURA", "CAMION", "CAMIONETA"]
    seleccion = []
    for op in opciones:
        if st.checkbox(op, key=f"check_{op}"):
            seleccion.append(op)

    if len(seleccion) > 2:
        st.error("❗ Solo puedes seleccionar hasta 2 opciones de uso del petróleo.")

    observaciones = st.text_area("Observaciones", key="observaciones")

    if not st.session_state["guardar_pendiente"]:
        if st.button("Guardar"):
            if not maestro.strip() or not nombre_labor.strip():
                st.error("❗ Por favor, completa todos los campos obligatorios.")
            elif len(seleccion) > 2:
                st.error("❗ Corrige la selección de usos del petróleo antes de guardar.")
            else:
                st.session_state["guardar_pendiente"] = True

    if st.session_state["guardar_pendiente"]:
        st.warning("⚠️ ¿Estás seguro de guardar definitivamente?")
        confirmar = st.checkbox("Sí, deseo guardar los datos")
        if confirmar:
            zona_peru = pytz.timezone("America/Lima")
            ahora = datetime.now(zona_peru)
            datos = {
                "Fecha": fecha.strftime("%Y-%m-%d"),
                "Bocamina": bocamina,
                "Maestro": maestro,
                "Guardia": guardia,
                "Nombre_labor": nombre_labor,                "Fulminantes_Unid": fulminantes,
                "Dinamita_Unid": dinamita,
                "Emulnor_Unid": emulnor,
                "Mecha_m": mecha,
                "Nitrato_kg": nitrato,
                "Petroleo_GL": petroleo,
                "Usos_petroleo": ", ".join(seleccion),
                "Observaciones": observaciones,
                "Usuario": st.session_state.get("user", ""),
                "Fecha_registro": ahora.strftime("%Y-%m-%d"),
                "Hora_registro": ahora.strftime("%H:%M:%S")
            }
            guardar_datos(datos)
            st.success("✅ Datos guardados correctamente.")

            # Limpiar únicamente los campos del formulario (no cerrar sesión)
            campos_a_limpiar = [
                "fecha", "bocamina", "maestro", "guardia", "nombre_labor", "numero_disparos",
                "fulminantes", "dinamita", "emulnor", "mecha", "nitrato", "petroleo", "observaciones"
            ]
            campos_a_limpiar += [k for k in st.session_state.keys() if k.startswith("check_")]
            for k in campos_a_limpiar:
                if k in st.session_state:
                    del st.session_state[k]

            st.session_state["guardar_pendiente"] = False
            st.rerun()


# === NUEVO: Sección de ENTREGAS (Entrega y Stock Inicial) ===
def formulario_entrega(tipo):
    st.markdown(f"<h1 style='color:gold;'>📦 Registro de {'Stock Inicial' if tipo == 'STOCK_INICIAL' else 'Entrega a Mina'}</h1>", unsafe_allow_html=True)
    
    fecha = st.date_input("Fecha", value=date.today(), key=f"fecha_{tipo}")
    bocamina = st.radio("Bocamina", ["PACOLLON", "HUAMANCAYAN"], key=f"bocamina_{tipo}")
    maestro = st.text_input("Responsable", key=f"maestro_{tipo}")
    
    # Ocultar Guardia y Nombre de labor en ambos modos
    guardia = ""
    nombre_labor = ""
    fulminantes = st.number_input("Fulminantes (Unid.)", min_value=0, key=f"fulminantes_{tipo}")
    dinamita = st.number_input("Dinamita (Unid.)", min_value=0, key=f"dinamita_{tipo}")
    emulnor = st.number_input("Emulnor (Unid.)", min_value=0, key=f"emulnor_{tipo}")
    mecha = st.number_input("Mecha de seguridad (m)", min_value=0.0, key=f"mecha_{tipo}")
    nitrato = st.number_input("Nitrato (kg)", min_value=0.0, key=f"nitrato_{tipo}")
    petroleo = st.number_input("Petróleo (GL)", min_value=0.0, key=f"petroleo_{tipo}")

    # Ocultar usos del petróleo en ambos modos
    seleccion = []

    observaciones = st.text_area("Observaciones", key=f"observaciones_{tipo}")

    if st.button("Guardar", key=f"guardar_{tipo}"):
        zona_peru = pytz.timezone("America/Lima")
        ahora = datetime.now(zona_peru)
        datos = {
            "Fecha": fecha.strftime("%Y-%m-%d"),
            "Bocamina": bocamina,
            "Maestro": maestro,
            "Guardia": guardia,
            "Nombre_labor": nombre_labor,            "Fulminantes_Unid": fulminantes,
            "Dinamita_Unid": dinamita,
            "Emulnor_Unid": emulnor,
            "Mecha_m": mecha,
            "Nitrato_kg": nitrato,
            "Petroleo_GL": petroleo,
            "Usos_petroleo": "",
            "Observaciones": f"{tipo.replace('_', ' ')} - {observaciones}",
            "Usuario": st.session_state.get("user", ""),
            "Fecha_registro": ahora.strftime("%Y-%m-%d"),
            "Hora_registro": ahora.strftime("%H:%M:%S")
        }
        guardar_datos(datos)
        st.success("✅ Datos guardados correctamente.")
        st.stop()  # Detiene ejecución al guardar

def app_entregas():
    st.title("📦 ENTREGAS")
    opcion = st.radio("Selecciona una opción:", ["ENTREGA", "STOCK INICIAL"])
    if opcion == "ENTREGA":
        formulario_entrega("ENTREGA")
        return
    elif opcion == "STOCK INICIAL":
        formulario_entrega("STOCK_INICIAL")
        return


def menu_admin(usuarios):
    st.sidebar.subheader("⚙️ Panel de Administración")
    opcion = st.sidebar.radio("Opciones:", ["Registrar consumo", "Ver datos", "Registrar usuario", "Cambiar contraseñas", "ENTREGAS"])
    if opcion == "Registrar consumo":
        app_formulario()
        return
    elif opcion == "Ver datos":
        mostrar_datos_admin()
        return
    elif opcion == "Registrar usuario":
        registrar_usuario(usuarios)
        return
        app_formulario()
    elif opcion == "Ver datos":
        mostrar_datos_admin()
        return
    elif opcion == "Registrar usuario":
        registrar_usuario(usuarios)
        return
        mostrar_datos_admin()
    elif opcion == "Registrar usuario":
        registrar_usuario(usuarios)
        return
        registrar_usuario(usuarios)
    elif opcion == "Cambiar contraseñas":
        cambiar_contrasenas_admin(usuarios)
        return
    elif opcion == "ENTREGAS":
        app_entregas()
        return
        cambiar_contrasenas_admin(usuarios)

def main():
    usuarios = cargar_usuarios()
    if "logged_in" not in st.session_state:
        login(usuarios)
    elif st.session_state["logged_in"]:
        boton_salir()
        st.sidebar.markdown(f"👤 Usuario: **{st.session_state['user']}**")
        st.sidebar.markdown(f"🔑 Rol: **{st.session_state['role']}**")
        if st.session_state["role"] == "admin":
            menu_admin(usuarios)
        else:
            app_formulario()


# === BOTÓN SALIR ===
def boton_salir():
    st.markdown("""
        <style>
        .boton-salir {
            position: fixed;
            bottom: 20px;
            right: 30px;
            background-color: #DAA520;
            color: black;
            padding: 10px 20px;
            border-radius: 10px;
            font-weight: bold;
            border: none;
            cursor: pointer;
            z-index: 9999;
        }
        </style>
        <form action="?logout=true">
            <button class="boton-salir" type="submit">Salir</button>
        </form>
    """, unsafe_allow_html=True)

    # Detectar parámetro de logout
    if st.query_params.get("logout") == "true":
        for key in ["logged_in", "user", "role"]:
            st.session_state.pop(key, None)
        st.experimental_rerun()


if __name__ == "__main__":
    main()
