import os                           #Para revisar si un archivo existe
import re                           #Util para las validaciones
import matplotlib.pyplot as plt     #Para las gráficas de las estadisticas
import openpyxl                     #Permite leer y guardar en un libro de excel (usuarios.xlsx)
import pandas as pd                 #Manejar la tabla de pacientes 
import streamlit as st              #Importamos la interfaz que utilizaremos 

#Configuración de la pestaña del navegador (titulo y ancho)
st.set_page_config(page_title="Radarmed", layout="wide") 


if "pagina" not in st.session_state:
  st.session_state.pagina = "inicio"

if "seccion" not in st.session_state:
  st.session_state.seccion = "Inicio"

if "usuario_actual" not in st.session_state:
  st.session_state.usuario_actual = ""

#Códigos validos únicos para hospitales y variable donde se encuentra la base de datos de usuarios 
codigo = ["234", "456", "675"]
ARCHIVO_USUARIOS = "usuarios.xlsx"

# --- FUNCIONES DE USUARIOS (OPENPYXL) ---
#Crea usuarios.xlsx si no existe y le agrega las columnas si no existen
def inicializar_usuarios():
  if not os.path.exists(ARCHIVO_USUARIOS):
    libro = openpyxl.Workbook()
    hoja = libro.active
    hoja.append(["Nombre", "Cargo", "Usuario", "Contraseña"])
    libro.save(ARCHIVO_USUARIOS)

#Agrega una fila con los dstos del usuario
def guardar_usuario(nombre, cargo, usuario, contraseña):
  inicializar_usuarios()
  libro = openpyxl.load_workbook(ARCHIVO_USUARIOS)
  hoja = libro.active
  hoja.append([nombre, cargo, usuario, contraseña])
  libro.save(ARCHIVO_USUARIOS)

#Recorre las filas (a partir del 2, sin tomar el encabezado) y compara
def verificar_usuario(usuario, contraseña):
  inicializar_usuarios()
  libro = openpyxl.load_workbook(ARCHIVO_USUARIOS)
  hoja = libro.active
  for fila in hoja.iter_rows(min_row=2, values_only=True):
    if str(fila[2]) == usuario and str(fila[3]) == contraseña:
      return True
  return False

#Revisa si un nombre de usuario ya esta tomado (cuando se registra)
def existe_usuario(usuario):
  inicializar_usuarios()
  libro = openpyxl.load_workbook(ARCHIVO_USUARIOS)
  hoja = libro.active
  for fila in hoja.iter_rows(min_row=2, values_only=True):
    if str(fila[2]) == usuario:
      return True
  return False

#El programa devuelve el nombre, cargo y usuario (No contraseña) para la pantalla de perfil
def obtener_datos_usuario(usuario):
  inicializar_usuarios()
  libro = openpyxl.load_workbook(ARCHIVO_USUARIOS)
  hoja = libro.active
  for fila in hoja.iter_rows(min_row=2, values_only=True):

      if str(fila[2]) == usuario:
          return {
                "Nombre": fila[0],
                "Cargo": fila[1],
                "Usuario": fila[2]
            }
  return None

# ==========================================
# VISTA 1: INICIO DE SESIÓN
# ==========================================
if st.session_state.pagina == "inicio":
  #Fondo de pantalla azul oscuro con CSS
  st.markdown("""
        <style>
        .stApp {
            background-color: #172D46;
        }
        </style>
    """, unsafe_allow_html=True)
  #Truco de columnas para centrar el texto
  col1, col2, col3 = st.columns([1, 2, 1])

  with col2:
      #Otra división de columnas para que el logo quede pequeño y centrado 
      _, centro, _ = st.columns([2, 1, 2])
      centro.image("logo_dengue.png", use_container_width=True)
      st.markdown("<h1 style='text-align: center;'>Radarmed</h1>", unsafe_allow_html=True)
      st.markdown("<p style='text-align: center;'>Sistema de vigilancia epidemiológica en Colombia</p>", unsafe_allow_html=True )
      st.write("")
      st.subheader("Iniciar sesión")
      usuario = st.text_input("Usuario")
      #Streamlit ya tiene la función de como mostrar una contraseña 
      contraseña = st.text_input("Contraseña", type="password")

      #Aqui utilizamos la función de verificar el usuario y contraseña
      if st.button("Iniciar sesión"):
          if verificar_usuario(usuario, contraseña):
              st.session_state.pagina = "principal"
              st.session_state.usuario_actual = usuario
              st.rerun()
          else:
                st.error("Usuario o contraseña incorrectos")
      #Si le das click al botón te lleva a la pagina de registro 
      if st.button("Registrarse"):
            st.session_state.pagina = "registro"
            st.rerun()

# ==========================================
# VISTA 2: REGISTRO DE USUARIOS
# ==========================================
elif st.session_state.pagina == "registro":
  #Fondo de pantalla azul oscuro con CSS
  st.markdown("""
          <style>
          .stApp {
              background-color: #172D46;
          }
          </style>
      """, unsafe_allow_html=True)
  col1, col2, col3 = st.columns([1, 2, 1]) #Crea columnas para centrar 

  with col2:
      st.markdown( "<h1 style='text-align: center;'>Crear una cuenta</h1>", unsafe_allow_html=True)
      nombre = st.text_input("Nombre completo")
      puesto = st.text_input("Cargo")
      codigo_del_hospital = st.text_input("Código del hospital")
      nuevo_usuario = st.text_input("Nombre de usuario")
      contraseña = st.text_input("Crear contraseña", type="password")

      if st.button("Crear cuenta", use_container_width=True):
          if codigo_del_hospital in codigo: #Si el codigo aparece en los codigos de hospitales comienza el proceso
              if ( nombre != "" and puesto != "" and nuevo_usuario != "" and contraseña != "" ):
                  if existe_usuario(nuevo_usuario):
                        st.error("Este usuario ya existe")
                  else:
                        guardar_usuario(nombre, puesto, nuevo_usuario, contraseña )
                        st.success("Cuenta creada correctamente")
              else:
                    st.error("Completa todos los campos")
          else:
                st.error("Código del hospital incorrecto")
      #Vuelve a la pagina de incio de sesion para poner su cuenta nueva           
      if st.button("Volver"):
            st.session_state.pagina = "inicio"
            st.rerun()

# ==========================================
# VISTA 3: SISTEMA PRINCIPAL DEL HOSPITAL
# ==========================================
elif st.session_state.pagina == "principal":
  #Fondo pantalla, fondo de sidebar, color botones, color de textos por medio de un CSS 
  st.markdown(
      """
        <style>
        .stApp {
            background-color: #F4F7FA;
            color: #1E293B;
        }
        h1, h2, h3 {
            color: #4361EE !important;
        }
        .stButton>button, div[data-testid="stFormSubmitButton"]>button {
            background-color: #4361EE;
            color: #FFFFFF;
            font-weight: bold;
            border-radius: 8px;
            border: none;
            padding: 0.5rem 1.2rem;
            transition: 0.3s;
        }
        .stButton>button:hover, div[data-testid="stFormSubmitButton"]>button:hover {
            background-color: #3149C9;
            color: #FFFFFF;
        }
        [data-testid="stSidebar"] {background-color: #172D46;}
        [data-testid="stSidebar"] * { color: #F8FAFC !important;}
        [data-testid="stSidebar"] label p {font-size: 1.3rem !important;}

        [data-testid="stMain"] [data-testid="stWidgetLabel"] p,
        [data-testid="stMain"] [data-testid="stMarkdownContainer"] p {
            color: #1E293B !important;
        }
        [data-testid="stMain"] [data-testid="stAlert"] [data-testid="stMarkdownContainer"] p {
            color: inherit !important;
        }
        [data-testid="stMain"] .stButton button [data-testid="stMarkdownContainer"] p,
        [data-testid="stMain"] div[data-testid="stFormSubmitButton"] button [data-testid="stMarkdownContainer"] p {
            color: #FFFFFF !important;
            font-weight: bold !important; }
        </style>
        """,
      unsafe_allow_html=True,
  )

  # --- CONFIGURACIÓN DEL ARCHIVO Y LISTAS ---
  #Base de datos de los pacientes (70 pacientes)
  ARCHIVO_EXCEL = "base_datos_pacientes.xlsx"

  #Columnas de la tabla de pacientes
  COLUMNAS_EXACTAS = [
      "Registro",
      "Nombre",
      "Tipo de Documento",
      "Documento",
      "Edad",
      "Género",
      "Síntomas",
      "EPS",
  ]

  #Para el menu desplegable, cuenta con estos datos para elegir (selectbox)
  LISTA_TIPOS_DOC = ["CC", "TI", "RC", "PA", "CE", "PPT"]
  LISTA_GENEROS = ["Masculino", "Femenino", "Otro"]

  LISTA_EPS_COLOMBIA = [
      "No tengo",
      "Sura",
      "Nueva EPS",
      "Sanitas",
      "Salud Total",
      "Compensar",
      "Famisanar",
      "Coosalud",
      "Mutual Ser",
      "Aliansalud",
      "Cajacopi",
      "Capital Salud",
      "Comfenalco Valle",
      "Savia Salud",
      "Asmet Salud",
      "Emssanar",
      "Otra",
  ]
  #-----------------------------
  # ------- VALIDACIONES -------
  #-----------------------------
  PATRON_NOMBRE = re.compile( r"[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]+(?:[ '\-][A-Za-zÁÉÍÓÚÜÑáéíóúüñ]+)*" )

  # Revisa nombre, documento y síntomas. Devuelve una lista de errores
  # (vacía si todo está bien) y los datos ya limpios (sin espacios de más).
  def validar_registro(nombre, tipo_doc, documento, sintomas):
    errores = []
    nombre = " ".join(nombre.split()) #Quita espacios dobles
    documento = documento.strip()
    sintomas = " ".join(sintomas.split())

    # Nombre: mínimo 3 caracteres y solo letras
    if len(nombre) < 3 or not PATRON_NOMBRE.fullmatch(nombre):
      errores.append(
          "El nombre debe tener al menos 3 caracteres y solo letras (sin "" números ni símbolos).")
      

    if tipo_doc == "Pasaporte":
      if not re.fullmatch(r"[A-Za-z0-9]{5,20}", documento):
        errores.append(
            "El pasaporte debe tener entre 5 y 20 caracteres (letras y números,"
            " sin espacios)."
        )
    else:
      if not re.fullmatch(r"[0-9]{5,15}", documento):
        errores.append(
            "El documento debe contener solo números (entre 5 y 15 dígitos),"
            " sin letras, espacios ni puntos.")

    # Síntomas: mínimo 3 caracteres y al menos una letra
    if len(sintomas) < 3 or not re.search(r"[^\W\d_]", sintomas):
      errores.append(
          "Describe los síntomas con texto (mínimo 3 caracteres, no solo"
          " espacios o números)." )

    return errores, nombre, documento, sintomas

  # True si ya existe otro paciente con el mismo tipo + número de documento
  # "excluir_registro" se usa al modificar, para no compararse consigo mismo

  def documento_duplicado(df, tipo_doc, documento, excluir_registro=None):
    coincide = (df["Documento"] == documento) & (
        df["Tipo de Documento"] == tipo_doc)
    
    if excluir_registro is not None:
      coincide = coincide & (df["Registro"] != excluir_registro)
    return bool(coincide.any())
  
  # Lee base_datos_pacientes.xlsx y lo deja "limpio": mismos nombres de columnas,
  # tipos correctos (texto/entero) y sin vacíos. Si el archivo no existe o está
  # vacío, crea una tabla vacía con las columnas de COLUMNAS_EXACTAS.
  def cargar_y_ajustar_datos():
    df = None
    if os.path.exists(ARCHIVO_EXCEL):
      try:
        df = pd.read_excel(ARCHIVO_EXCEL,
           dtype={
          "Nombre": str,
          "Tipo de documento": str,
          "Documento de identidad": str,
          "Género": str,
          "Síntomas": str,
          "EPS": str,
        },
    )
        df = df.rename(columns={
            "Número de registro": "Registro",
            "Tipo de documento": "Tipo de Documento",
            "Documento de identidad": "Documento"
    })
        df["Registro"] = (
            df["Registro"]
            .astype(str)
            .str.extract(r"(\d+)")[0]
            .astype(int)
    )
      except Exception:
        df = None

    if df is None or df.empty:
      df = pd.DataFrame(columns=COLUMNAS_EXACTAS)
  
    # Si falta la columna Registro, la numera 1, 2, 3...
    if "Registro" not in df.columns:
      df.insert(0, "Registro", range(1, len(df) + 1))

    # Si falta alguna columna, la crea con un valor por defecto
    for col in COLUMNAS_EXACTAS:
      if col not in df.columns:
        if col == "Edad":
          df[col] = 0
        elif col == "Tipo de Documento":
          df[col] = LISTA_TIPOS_DOC[0]
        elif col == "Género":
          df[col] = LISTA_GENEROS[0]
        elif col == "EPS":
          df[col] = LISTA_EPS_COLOMBIA[0]
        else:
          df[col] = ""

    # Deja solo las columnas esperadas y en el orden correcto
    df = df[COLUMNAS_EXACTAS].copy()

    # Las columnas de texto: vacíos -> "" y todo como str
    for col in [
        "Nombre",
        "Tipo de Documento",
        "Documento",
        "Género",
        "Síntomas",
        "EPS",
    ]:
      df[col] = df[col].fillna("").astype(str)

    # Registro y Edad: siempre enteros
    df["Registro"] = ( pd.to_numeric(df["Registro"], errors="coerce").fillna(0).astype(int))
    df["Edad"] = ( pd.to_numeric(df["Edad"], errors="coerce").fillna(0).astype(int))

    # Guarda la versión limpia (si falla, por ejemplo con el Excel abierto, lo ignora)
    try:
      df.to_excel(ARCHIVO_EXCEL, index=False)
    except Exception:
      pass
    return df
  
  # Escribe la tabla completa en el Excel (se llama al crear o modificar pacientes)
  def guardar_datos(df):
    df = df[COLUMNAS_EXACTAS]
    df.to_excel(ARCHIVO_EXCEL, index=False)

  # Se carga la tabla en cada ejecución; "df" es la tabla que usan todas las secciones
  df = cargar_y_ajustar_datos()

  # Encabezado y botón para cerrar sesión
  col_titulo, col_salir = st.columns([6, 1])
  with col_titulo:
    st.title("Bienvenido a Radarmed !")
    st.write(f"Usuario activo: {st.session_state.usuario_actual}")
  with col_salir:
    if st.button("Cerrar sesión"):
      st.session_state.pagina = "inicio" #Vuelve al login 
      st.session_state.usuario_actual = ""
      st.rerun()

  #Menu para el proximo sidebar que tendra estos botones integrados 
  opciones_menu = ["Inicio", "Estadísticas", "Casos", "Nuevo reporte"]

  if "menu_actual" not in st.session_state:
    st.session_state.menu_actual = "Inicio"

  # Callback de los botones "Ir a Nuevo Registro": cambia el selectbox de acciones
  def ir_a_nuevo_registro():
    st.session_state.accion_reporte = "Nuevo Registro"

  # Barra lateral: logo + menú de navegación (radio)
  _, centro, _ = st.sidebar.columns([0.5, 2, 0.5])
  centro.image("logo_dengue.png", use_container_width=True)
  opcion = st.sidebar.radio("Menú", opciones_menu, key="menu_actual")

  # Dentro de "Nuevo reporte" se elige qué hacer (los 3 bloques de antes)
  accion = None
  if opcion == "Nuevo reporte":
    accion = st.selectbox( "Selecciona la acción que deseas realizar:",
        ["Consultar Registro", "Modificar Registro", "Nuevo Registro"],
        key="accion_reporte", )

  st.markdown("---") #Linea de separación 

  #Segun da opcion aparece en el lado derecho la función (Datos del perfil del usuario)
  if opcion == "Inicio":
    st.subheader("Perfil del usuario")
    datos = obtener_datos_usuario(st.session_state.usuario_actual)
    if datos:
      st.info(f"Nombre: {datos['Nombre']}")
      st.info(f"Cargo: {datos['Cargo']}")
      st.info(f"Usuario: {datos['Usuario']}")

  #Lo que sucede en la opcion casos, visualizando la base de datos (filtros por nombre y rango de edad)
  elif opcion == "Casos":
    st.subheader("Base de datos de pacientes con dengue")
    col1, col2 = st.columns(2)
    with col1:
      filtro_nombre = st.text_input("Buscar por nombre") 
    with col2:
      edad_min, edad_max = st.slider("Rango de edad", 0, 100, (0, 100)) #Funcion de streamlit para poner rangos

    filtrado = df[(df["Edad"] >= edad_min) & (df["Edad"] <= edad_max)]

    if filtro_nombre:
      filtrado = filtrado[ filtrado["Nombre"].str.contains(filtro_nombre, case=False, regex=False)]

    st.write(f"{len(filtrado)} pacientes encontrados")
    st.dataframe(filtrado, hide_index=True)

  # ==========================================
  # 1. CONSULTAR REGISTRO
  # ==========================================

  # Busca un paciente por su número de registro y lo muestra (solo lectura)
  if accion == "Consultar Registro":
    st.subheader("Consulta por Número de Registro")
    max_reg = int(df["Registro"].max()) if not df.empty else 1

    num_consulta = st.number_input(
        f"Ingresa el número de registro a consultar (1 al {max_reg}):",
        min_value=1,
        value=1,
        step=1,
    )

    resultado = df[df["Registro"] == num_consulta]

    if not resultado.empty:
      st.success(f"Información del Registro #{num_consulta}:")
      fila = resultado.iloc[0]

      col1, col2 = st.columns(2)
      with col1:
        st.info(f"Nombre: {fila['Nombre']}")
        st.info(f"Tipo de Documento: {fila['Tipo de Documento']}")
        st.info(f"Documento de Identidad: {fila['Documento']}")
        st.info(f"Edad: {fila['Edad']} años")
      with col2:
        st.info(f"Género: {fila['Género']}")
        st.info(f"EPS: {fila['EPS']}")
        st.info(f"Síntomas: {fila['Síntomas']}")
    else:
      st.warning(
          f"El registro #{num_consulta} aún no existe en la base de datos."
      )
      st.button("Ir a Nuevo Registro", on_click=ir_a_nuevo_registro)

  # ==========================================
  # 2. MODIFICAR REGISTRO
  # ==========================================

  # Carga los datos actuales en un formulario, valida y sobrescribe la fila
  elif accion == "Modificar Registro":
    st.subheader("Modificar Datos de un Registro")

    num_editar = st.number_input(
        "Ingresa el número del usuario/fila que deseas modificar (ej. 2):",
        min_value=1,
        value=1,
        step=1,
    )

    registro_encontrado = df[df["Registro"] == num_editar]

    if not registro_encontrado.empty:
      datos_actuales = registro_encontrado.iloc[0]
      indice_fila = registro_encontrado.index[0]

      st.success(f"Editando datos del Registro #{num_editar}:")

      # Índices para que los selectbox aparezcan con el valor actual preseleccionado
      idx_doc = (
          LISTA_TIPOS_DOC.index(datos_actuales["Tipo de Documento"])
          if datos_actuales["Tipo de Documento"] in LISTA_TIPOS_DOC
          else 0
      )
      idx_gen = (
          LISTA_GENEROS.index(datos_actuales["Género"])
          if datos_actuales["Género"] in LISTA_GENEROS
          else 0
      )
      idx_eps = (
          LISTA_EPS_COLOMBIA.index(datos_actuales["EPS"])
          if datos_actuales["EPS"] in LISTA_EPS_COLOMBIA
          else 0
      )

      # Valores actuales (protegidos por si hay celdas vacías)
      edad_actual = (
          int(datos_actuales["Edad"]) if pd.notna(datos_actuales["Edad"]) else 0 )
      
      doc_actual = (
          str(datos_actuales["Documento"])
          if pd.notna(datos_actuales["Documento"])
          else ""
      )
      nombre_actual = (
          str(datos_actuales["Nombre"])
          if pd.notna(datos_actuales["Nombre"])
          else ""
      )
      sintomas_actual = (
          str(datos_actuales["Síntomas"])
          if pd.notna(datos_actuales["Síntomas"])
          else ""
      )

      # st.form agrupa los campos: no se recarga la app hasta pulsar el botón de guardar
      with st.form("form_modificar_registro"):
        nuevo_nombre = st.text_input(
            "Nombre:", value=nombre_actual, max_chars=100
        )
        nuevo_tipo_doc = st.selectbox(
            "Tipo de Documento:", LISTA_TIPOS_DOC, index=idx_doc
        )
        nuevo_documento = st.text_input(
            "Documento de Identidad:", value=doc_actual, max_chars=20
        )
        nueva_edad = st.number_input(
            "Edad:", min_value=0, max_value=120, value=edad_actual
        )
        nuevo_genero = st.selectbox("Género:", LISTA_GENEROS, index=idx_gen)
        nuevos_sintomas = st.text_area(
            "Síntomas:", value=sintomas_actual, max_chars=500
        )
        nueva_eps = st.selectbox("EPS:", LISTA_EPS_COLOMBIA, index=idx_eps)

        guardar_edicion = st.form_submit_button(
            f"Guardar cambios del Registro #{num_editar}"
        )

        # 1) validar formato  2) revisar que el documento no esté en OTRO registro
        if guardar_edicion:
          errores, nombre_l, doc_l, sint_l = validar_registro(
              nuevo_nombre, nuevo_tipo_doc, nuevo_documento, nuevos_sintomas
          )
          if not errores and documento_duplicado(
              df, nuevo_tipo_doc, doc_l, excluir_registro=num_editar
          ):
            errores.append("Ya existe otro registro con ese documento.")

          if errores:
            for e in errores:
              st.error(e)
          else: # Sin errores: actualiza celda por celda y guarda en el Excel
            df.at[indice_fila, "Nombre"] = nombre_l
            df.at[indice_fila, "Tipo de Documento"] = nuevo_tipo_doc
            df.at[indice_fila, "Documento"] = doc_l
            df.at[indice_fila, "Edad"] = nueva_edad
            df.at[indice_fila, "Género"] = nuevo_genero
            df.at[indice_fila, "Síntomas"] = sint_l
            df.at[indice_fila, "EPS"] = nueva_eps

            guardar_datos(df)
            st.success( f"Los datos del Registro #{num_editar} fueron actualizados"" correctamente." )
    else:
      st.warning(
          f"El número {num_editar} aún no tiene ningún dato registrado en la " " base de datos." )
      st.write("¿Deseas crear un nuevo reporte en la base de datos?")
      st.button("Ir a Nuevo Registro", on_click=ir_a_nuevo_registro)

  # ==========================================
  # 3. NUEVO REGISTRO
  # ==========================================

  # Formulario para agregar un paciente; el número de registro es automático
  elif accion == "Nuevo Registro":
    # El siguiente número = el mayor actual + 1 (o 1 si la tabla está vacía)
    siguiente_numero = int(df["Registro"].max()) + 1 if not df.empty else 1
    st.subheader(f"Agregar Nuevo Registro (Se asignará el #{siguiente_numero})")

    # "form_n" cambia el nombre del formulario tras guardar -> así se limpian los campos
    if "form_n" not in st.session_state:
      st.session_state.form_n = 0

    # Muestra el mensaje de éxito guardado antes del rerun
    if "mensaje_ok" in st.session_state:
      st.success(st.session_state.pop("mensaje_ok"))

    with st.form(f"form_nuevo_registro_{st.session_state.form_n}"):
      nombre = st.text_input("Nombre:", max_chars=100)
      tipo_doc = st.selectbox("Tipo de Documento:", LISTA_TIPOS_DOC)
      documento = st.text_input("Documento de Identidad:", max_chars=20)
      edad = st.number_input("Edad:", min_value=0, max_value=120, value=18)
      genero = st.selectbox("Género:", LISTA_GENEROS)
      sintomas = st.text_area("Síntomas:", max_chars=500)
      eps = st.selectbox("EPS:", LISTA_EPS_COLOMBIA)

      enviado = st.form_submit_button(f"Registrar como #{siguiente_numero}")

    # Misma lógica de validación que al modificar (formato + duplicados)
    if enviado:
      errores, nombre_l, doc_l, sint_l = validar_registro(
          nombre, tipo_doc, documento, sintomas
      )
      if not errores and documento_duplicado(df, tipo_doc, doc_l):
        errores.append("Ya existe un registro con ese documento.")

      if errores:
        for e in errores:
          st.error(e)
      # Arma la nueva fila, la une a la tabla (concat) y la guarda en el Excel
      else:
        nuevo_dato = {
            "Registro": siguiente_numero,
            "Nombre": nombre_l,
            "Tipo de Documento": tipo_doc,
            "Documento": doc_l,
            "Edad": edad,
            "Género": genero,
            "Síntomas": sint_l,
            "EPS": eps,
        }
        nuevo_df = pd.DataFrame([nuevo_dato])
        df_actualizado = pd.concat([df, nuevo_df], ignore_index=True)
        guardar_datos(df_actualizado)
        st.session_state.mensaje_ok = (
            f"Dato guardado exitosamente con el número de registro"
            f" #{siguiente_numero}."
        )
        st.session_state.form_n += 1 # cambia la clave del form -> campos vacíos
        st.rerun()

  # ==========================================
  # 4. ESTADÍSTICAS
  # ==========================================
  #Para cambiar el color desarrollamos un diccionario con paletas de colores que cambie según lo que quiera el usuario 

  elif opcion == "Estadísticas":
    st.subheader("Estadísticas de Pacientes")
    paletas = {
    "Tropical": ["#00BFA6", "#FF6B6B", "#FFC857"],
    "Lavanda": ["#9B5DE5", "#F15BB5", "#00BBF9"],
    "Naturaleza": ["#2D6A4F", "#52B788", "#F4A261"],
    "Moderna": ["#4361EE", "#7209B7", "#F72585"]
    }
    nombre_paleta = st.selectbox( "Elige el estilo que gustas para las gráficas:", list(paletas.keys()))
    colores = paletas[nombre_paleta]
    
    # Cada gráfica usa un color de la paleta elegida
    color1 = colores[0] 
    color2 = colores[1]
    color3 = colores[2]

    if df.empty:
      st.warning("No hay datos registrados para generar gráficas.")
    else:
      st.write(f"Total de pacientes registrados: {len(df)}")
      st.write(f"Promedio de edad: {df['Edad'].mean():.1f} años")

      # Estilo oscuro sencillo para matplotlib
      plt.style.use("dark_background")

      #Posición de las gráficas
      col1, col2 = st.columns(2)

      # Gráfica 1: Género
      with col1:
        st.write("Distribución por Género")
        conteo_genero = df["Género"].value_counts().reindex(LISTA_GENEROS, fill_value=0)
        fig1, ax1 = plt.subplots()
        ax1.bar(
            conteo_genero.index,
            conteo_genero.values,
            color=color1,
        )
        ax1.set_ylabel("Cantidad de pacientes")
        ax1.set_xlabel("Género")
        st.pyplot(fig1)
        
      # Gráfica 2: Edad
      with col2:
        st.write("Distribución por Edad")
        fig2, ax2 = plt.subplots()
        ax2.hist(df["Edad"], bins=10, color=color2, edgecolor="black")
        ax2.set_ylabel("Cantidad de pacientes")
        ax2.set_xlabel("Edad")
        st.pyplot(fig2)

      # Gráfica 3: EPS
      st.write("Distribución por EPS")
      conteo_eps = df["EPS"].value_counts()
      fig3, ax3 = plt.subplots(figsize=(10, 4))
      ax3.barh(conteo_eps.index, conteo_eps.values, color=color3)
      ax3.set_xlabel("Cantidad de pacientes")
      ax3.set_ylabel("EPS")
      ax3.invert_yaxis()
      st.pyplot(fig3)