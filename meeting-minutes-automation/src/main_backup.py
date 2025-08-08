import streamlit as st
from datetime import date
from excel.excel_reader import ExcelReader
from excel.google_sheet_reader import GoogleSheetReader

st.set_page_config(page_title="Minutas Automáticas", page_icon="📝", layout="wide")

st.markdown("""
<style>
body, .main, .stApp {
    background: linear-gradient(135deg, #e0e7ff 0%, #f7f7fa 100%) !important;
    color: #222 !important;
}
.stTabs [data-baseweb="tab"] {font-size: 1.1rem; font-weight: 600;}
.stTextInput>div>div>input, .stTextArea textarea {
    background: #f0f4ff !important;
    color: #222 !important;
    border-radius: 8px;
    border: 1.5px solid #b6c6e3;
    padding: 0.5rem 0.7rem;
    font-size: 1.08rem;
    transition: box-shadow 0.2s;
}
.stTextInput>div>div>input:focus, .stTextArea textarea:focus {
    box-shadow: 0 0 0 2px #2b7cff33;
    border: 1.5px solid #2b7cff;
}
.stButton>button {
    background: linear-gradient(90deg, #2b7cff 60%, #6ec1e4 100%);
    color: white;
    font-weight: bold;
    border-radius: 8px;
    transition: background 0.2s, box-shadow 0.2s;
    box-shadow: 0 2px 8px #2b7cff22;
}
.stButton>button:hover {
    background: linear-gradient(90deg, #6ec1e4 0%, #2b7cff 100%);
    box-shadow: 0 4px 16px #2b7cff33;
}
.pendiente-card {
    background: #fff;
    border-radius: 10px;
    box-shadow: 0 2px 8px #0001;
    margin-bottom: 0.7rem;
    padding: 0.7rem 1.2rem 0.7rem 1.2rem;
    display: flex;
    align-items: center;
    animation: fadeIn 0.7s;
}
@keyframes fadeIn {
    from { opacity: 0; transform: translateY(20px); }
    to { opacity: 1; transform: translateY(0); }
}
</style>
""", unsafe_allow_html=True)

st.title("📝 Generador Automático de Minutas de Reunión")

tab1, tab2 = st.tabs(["🗂️ Datos de la reunión", "📄 Vista previa de la minuta"])

with tab1:
    st.header("Datos generales")
    col1, col2, col3 = st.columns(3)
    with col1:
        fecha = st.date_input("Fecha de la reunión", value=date.today())
    with col2:
        hora_inicio = st.text_input("Hora de inicio", "09:00")
    with col3:
        hora_fin = st.text_input("Hora de fin", "10:00")
    lugar = st.text_input("Lugar o plataforma", "Oficina / Zoom")

    st.divider()
    st.header("Participantes y ausentes")
    colp, cola = st.columns(2)
    with colp:
        participantes = st.text_area("Participantes (uno por línea)", height=80).splitlines()
    with cola:
        ausentes = st.text_area("Ausentes (uno por línea, opcional)", height=80).splitlines()

    st.divider()

    st.header("Agenda y pendientes")
    puntos_tratar = st.text_area("Puntos a tratar (uno por línea)", height=70).splitlines()

    st.subheader("Carga de pendientes")
    opcion_fuente = st.radio("¿De dónde quieres cargar los pendientes?", ["Excel", "Google Sheets"])

    pendientes = []
    pendientes_prioridad_1 = []
    pendientes_prioridad_2 = []
    pendientes_seguimiento = []
    if opcion_fuente == "Excel":
        excel_file = st.file_uploader("Sube el archivo Excel de pendientes", type=["xlsx"])
        if excel_file:
            reader = ExcelReader(excel_file)
            pendientes = reader.read_pending_items()
            st.success(f"{len(pendientes)} pendientes cargados del Excel.")
        else:
            pendientes = []
            st.info("Sube un archivo Excel para mostrar pendientes.")
    else:
        st.info("Se leerán los pendientes automáticamente desde Google Sheets.")
        creds_path = "c:/Users/david/Downloads/minutero-468417-b2377b9ff977.json"
        sheet_url = "https://docs.google.com/spreadsheets/d/1vcFLkwELmJ2yGjNFzsR-h95Y04FZkY5CHDXxy4q1WrI/edit?gid=2006265807"
        try:
            gs_reader = GoogleSheetReader(creds_path, sheet_url)
            pendientes_dict = gs_reader.read_pending_items_by_priority()
            pendientes_prioridad_1 = pendientes_dict["prioridad_1"]
            pendientes_prioridad_2 = pendientes_dict["prioridad_2"]
            pendientes_seguimiento = pendientes_dict["seguimiento"]
            pendientes = pendientes_prioridad_1 + pendientes_prioridad_2 + pendientes_seguimiento
            st.success(f"{len(pendientes)} pendientes cargados desde Google Sheets.")
        except Exception as e:
            st.error(f"Error al leer Google Sheets: {e}")

    # UX Mejorada: Menú para mover pendientes entre secciones
    if opcion_fuente == "Google Sheets" and (pendientes_prioridad_1 or pendientes_prioridad_2 or pendientes_seguimiento):
        st.markdown("<h5 style='margin-top:1.5em;'>Organiza los pendientes en la sección que prefieras:</h5>", unsafe_allow_html=True)
        secciones = ["Prioridad 1 (Sin revisar)", "Prioridad 2 (En espera)", "Seguimiento (En proceso)", "No incluir"]
        pendientes_ordenados = {s: [] for s in secciones}
        for p in pendientes:
            default = secciones[0] if p in pendientes_prioridad_1 else secciones[1] if p in pendientes_prioridad_2 else secciones[2]
            col1, col2 = st.columns([0.15, 0.85])
            with col1:
                seccion = st.selectbox("Sección", secciones, index=secciones.index(default), key=f"seccion_{p}")
            with col2:
                st.markdown(f"<div class='pendiente-card'>{p}</div>", unsafe_allow_html=True)
            if seccion != "No incluir":
                pendientes_ordenados[seccion].append(p)
        # Construir puntos_tratar según la organización del usuario
        puntos_tratar = []
        for s in secciones[:-1]:
            if pendientes_ordenados[s]:
                puntos_tratar.append(s+":")
                puntos_tratar.extend([f"- {p}" for p in pendientes_ordenados[s]])
    else:
        puntos_tratar = st.text_area("Puntos a tratar (uno por línea)", height=90).splitlines()

    st.divider()
    st.header("Puntos nuevos y acuerdos")
    puntos_nuevos = st.text_area("Puntos nuevos (uno por línea)", height=70).splitlines()
    acuerdos = st.text_area("Acuerdos y tareas nuevas (uno por línea)", height=70).splitlines()

    st.divider()
    st.header("Cierre")
    tareas_clave = st.text_area("Tareas clave para seguimiento (uno por línea)", height=60).splitlines()
    st.rerun()
    proxima_reunion = st.text_input("Próxima reunión (fecha y hora)")

    st.session_state['minuta'] = {
        'fecha': fecha,
        'hora_inicio': hora_inicio,
        'hora_fin': hora_fin,
        'lugar': lugar,
        'participantes': participantes,
        'ausentes': ausentes,
        'puntos_tratar': puntos_tratar,
        'pendientes': pendientes,
        'puntos_nuevos': puntos_nuevos,
        'acuerdos': acuerdos,
        'tareas_clave': tareas_clave,
        'proxima_reunion': proxima_reunion
    }

    # Bloques de prioridad con descripción y temporizador
    st.header("Organización de pendientes por prioridad")
    prioridades = ["Prioridad 1", "Prioridad 2", "Prioridad 3"]
    pendientes_por_prioridad = {p: [] for p in prioridades}

    tiempo_estimado = {}
    for prioridad in prioridades:
        st.subheader(f"{prioridad}")
        tiempo_estimado[prioridad] = st.number_input(f"Tiempo estimado para {prioridad} (minutos)", min_value=0, step=1, key=f"tiempo_{prioridad}")
        for pendiente in pendientes:
            if pendiente in pendientes_prioridad_1 and prioridad == "Prioridad 1":
                descripcion = st.text_area(f"Descripción para: {pendiente}", key=f"desc_{pendiente}")
                pendientes_por_prioridad[prioridad].append((pendiente, descripcion))
            elif pendiente in pendientes_prioridad_2 and prioridad == "Prioridad 2":
                descripcion = st.text_area(f"Descripción para: {pendiente}", key=f"desc_{pendiente}")
                pendientes_por_prioridad[prioridad].append((pendiente, descripcion))
            elif pendiente in pendientes_seguimiento and prioridad == "Prioridad 3":
                descripcion = st.text_area(f"Descripción para: {pendiente}", key=f"desc_{pendiente}")
                pendientes_por_prioridad[prioridad].append((pendiente, descripcion))

    # Temporizador para cada sección
    st.header("Temporizador de secciones")
    import time
    for prioridad in prioridades:
        if st.button(f"Iniciar temporizador para {prioridad}"):
            tiempo_restante = tiempo_estimado[prioridad] * 60
            while tiempo_restante > 0:
                mins, secs = divmod(tiempo_restante, 60)
                st.write(f"Tiempo restante para {prioridad}: {mins:02d}:{secs:02d}")
                time.sleep(1)
                tiempo_restante -= 1
            st.success(f"Tiempo para {prioridad} finalizado.")

with tab2:
    st.header("Vista previa de la minuta generada")
    m = st.session_state.get('minuta', {})
    if m:
        st.markdown(f"""
        <div style='background:#fff;border-radius:10px;padding:2rem 2.5rem 2rem 2.5rem;box-shadow:0 2px 8px #0001;'>
        <h2 style='color:#2b7cff;'>Minuta de Reunión</h2>
        <b>Fecha:</b> {m['fecha']}<br>
        <b>Hora:</b> {m['hora_inicio']} - {m['hora_fin']}<br>
        <b>Lugar:</b> {m['lugar']}<br><br>
        <b>Participantes:</b><br>
        {'<br>'.join(['- ' + p for p in m['participantes'] if p]) or '<i>Sin participantes</i>'}<br><br>
        <b>Ausentes:</b><br>
        {'<br>'.join(['- ' + a for a in m['ausentes'] if a]) or '<i>Ninguno</i>'}<br><br>
        <h4>1. Puntos a Tratar</h4>
        {'<br>'.join(['- ' + t for t in m['puntos_tratar'] if t]) or '<i>Sin temas</i>'}<br><br>
        <h4>2. Revisión de Pendientes</h4>
        {'<br>'.join(['- ' + p for p in m['pendientes']]) or '<i>Sin pendientes</i>'}<br><br>
        <h4>3. Puntos Nuevos</h4>
        {'<br>'.join(['- ' + pn for pn in m['puntos_nuevos'] if pn]) or '<i>Sin puntos nuevos</i>'}<br><br>
        <h4>4. Acuerdos y Tareas Nuevas</h4>
        {'<br>'.join(['- ' + ac for ac in m['acuerdos'] if ac]) or '<i>Sin acuerdos</i>'}<br><br>
        <h4>5. Próximos Pasos y Cierre</h4>
        <b>Tareas clave para seguimiento:</b><br>
        {'<br>'.join(['- ' + t for t in m['tareas_clave'] if t]) or '<i>Sin tareas clave</i>'}<br><br>
        <b>Próxima reunión:</b> {m['proxima_reunion'] or '<i>No definida</i>'}
        </div>
        """, unsafe_allow_html=True)
        st.success("Puedes copiar y pegar la minuta o exportarla desde aquí.")
    else:
        st.info("Primero llena los datos en la pestaña anterior.")
## Código antiguo eliminado: todo se maneja ahora con Streamlit