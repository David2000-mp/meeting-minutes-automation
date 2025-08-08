import streamlit as st
from datetime import datetime, time, timedelta, date
import pandas as pd
from excel.google_sheet_reader import GoogleSheetReader
from excel.excel_reader import ExcelReader
import time as time_module
import os
import io
from streamlit.components.v1 import html
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# Configuración de la página
st.set_page_config(
    page_title="Minutero Automático",
    page_icon="📝",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilos personalizados
def load_css():
    st.markdown("""
    <style>
        /* Fuentes y colores */
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');
        
        * {
            font-family: 'Inter', sans-serif;
        }
        
        /* Estilo general */
        .main {
            background: #f8f9fa;
        }
        
        /* Encabezados */
        h1, h2, h3, h4, h5, h6 {
            color: #1a237e !important;
            font-weight: 700 !important;
        }
        
        /* Tarjetas */
        .card {
            background: white;
            border-radius: 12px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.05);
            padding: 1.5rem;
            margin-bottom: 1.5rem;
            border-left: 4px solid #3f51b5;
            transition: transform 0.2s, box-shadow 0.2s;
        }
        
        .card:hover {
            transform: translateY(-2px);
            box-shadow: 0 6px 16px rgba(0,0,0,0.1);
        }
        
        /* Botones */
        .stButton>button {
            background: linear-gradient(90deg, #3f51b5 0%, #5c6bc0 100%);
            color: white;
            font-weight: 500;
            border: none;
            border-radius: 8px;
            padding: 0.5rem 1.5rem;
            transition: all 0.3s;
        }
        
        .stButton>button:hover {
            background: linear-gradient(90deg, #303f9f 0%, #5c6bc0 100%);
            box-shadow: 0 4px 12px rgba(63, 81, 181, 0.3);
        }
        
        /* Temporizador */
        .timer-container {
            background: #e8eaf6;
            border-radius: 12px;
            padding: 1rem;
            text-align: center;
            margin: 1rem 0;
        }
        
        .timer-display {
            font-size: 2.5rem;
            font-weight: 700;
            color: #3f51b5;
            margin: 0.5rem 0;
        }
        
        /* Pestañas */
        .stTabs [data-baseweb="tab-list"] {
            gap: 8px;
        }
        
        .stTabs [data-baseweb="tab"] {
            background: #e8eaf6;
            border-radius: 8px 8px 0 0;
            padding: 0.75rem 1.5rem;
            font-weight: 500;
            color: #5c6bc0;
            transition: all 0.2s;
        }
        
        .stTabs [aria-selected="true"] {
            background: #3f51b5;
            color: white;
        }
        
        /* Campos de formulario */
        .stTextInput>div>div>input, 
        .stTextArea>div>div>textarea {
            border: 1px solid #c5cae9;
            border-radius: 8px;
            padding: 0.75rem;
        }
        
        .stTextInput>div>div>input:focus, 
        .stTextArea>div>div>textarea:focus {
            box-shadow: 0 0 0 2px #9fa8da;
            border-color: #3f51b5;
        }
        
        /* Checkboxes */
        .stCheckbox>label {
            font-weight: 400;
        }
        
        /* Sección de acuerdos */
        .acuerdo-item {
            background: #f5f5f5;
            border-radius: 8px;
            padding: 1rem;
            margin: 0.5rem 0;
            border-left: 4px solid #4caf50;
        }
    </style>
    """, unsafe_allow_html=True)

# Clase para manejar el temporizador
class Timer:
    def __init__(self, total_seconds=600):
        self.total_seconds = total_seconds  # Tiempo total en segundos
        self.start_time = 0
        self.paused_time = 0
        self.is_running = False
    
    def start(self):
        if not self.is_running:
            self.start_time = time_module.time() - (self.paused_time if hasattr(self, 'paused_time') else 0)
            self.is_running = True
    
    def pause(self):
        if self.is_running:
            self.paused_time = time_module.time() - self.start_time
            self.is_running = False
    
    def reset(self):
        self.paused_time = 0
        self.start_time = 0
        self.is_running = False
    
    def get_elapsed_time(self):
        if not self.is_running:
            return self.paused_time if hasattr(self, 'paused_time') else 0
        return time_module.time() - self.start_time
    
    def get_remaining_time(self):
        if not hasattr(self, 'start_time') or not self.is_running:
            remaining = self.total_seconds - (self.paused_time if hasattr(self, 'paused_time') else 0)
        else:
            elapsed = time_module.time() - self.start_time
            remaining = max(0, self.total_seconds - elapsed)
        
        minutes = int(remaining // 60)
        seconds = int(remaining % 60)
        return minutes, seconds, remaining
    
    def get_formatted_time(self):
        minutes, seconds, _ = self.get_remaining_time()
        return f"{minutes:02d}:{seconds:02d}"
    
    def get_progress(self):
        if not hasattr(self, 'start_time'):
            return 0.0
        elapsed = self.get_elapsed_time()
        return min(1.0, max(0.0, elapsed / self.total_seconds)) if self.total_seconds > 0 else 0.0

def initialize_session_state():
    """Inicializa el estado de la sesión con valores por defecto."""
    # Estado de navegación
    if 'current_page' not in st.session_state:
        st.session_state.current_page = 'inicio'
    
    # Estado del temporizador
    if 'timer' not in st.session_state:
        st.session_state.timer = Timer(600)  # 10 minutos por defecto
    
    # Datos de la reunión actual
    if 'meeting_data' not in st.session_state:
        st.session_state.meeting_data = {
            'titulo': '',
            'fecha': datetime.now().strftime('%Y-%m-%d'),
            'hora_inicio': '09:00',
            'hora_fin': '10:00',
            'lugar': 'Oficina / Zoom',
            'descripcion': '',
            'participantes': [],
            'orden_dia': [],
            'acuerdos': [],
            'notas': '',
            'estado': 'borrador',
            'proxima_reunion': ''
        }

def show_sidebar():
    """Muestra la barra lateral de navegación."""
    with st.sidebar:
        # Encabezado
        st.markdown("""
        <div style="text-align: center; padding: 1rem 0;">
            <h2 style="color: white !important; margin: 0;">Minutero Automático</h2>
            <p style="color: #E5E7EB; font-size: 0.9rem; margin: 0.5rem 0 0;">Gestión de reuniones eficiente</p>
        </div>
        """, unsafe_allow_html=True)
        
        st.markdown("---")
        
        # Navegación principal
        nav_options = [
            ('inicio', '🏠 Inicio'),
            ('nueva_reunion', '➕ Nueva Reunión'),
            ('historial', '📋 Historial'),
            ('configuracion', '⚙️ Configuración')
        ]
        
        # Mostrar botones de navegación
        for page_id, page_title in nav_options:
            if st.button(page_title, key=f"nav_{page_id}"):
                st.session_state.current_page = page_id
                st.rerun()
        
        # Mostrar temporizador si está en uso
        if hasattr(st.session_state, 'timer') and st.session_state.timer.is_running:
            st.markdown("---")
            st.markdown("### ⏱️ Temporizador")
            minutes, seconds, _ = st.session_state.timer.get_remaining_time()
            st.metric("Tiempo restante", f"{minutes:02d}:{seconds:02d}")
            
            total_seconds = st.session_state.timer.total_seconds
            elapsed = st.session_state.timer.get_elapsed_time()
            progress = min(1.0, max(0.0, elapsed / total_seconds)) if total_seconds > 0 else 0.0
            st.progress(progress)
        
        st.markdown("---")
        st.markdown("<div style='text-align: center; color: #9CA3AF; font-size: 0.8rem;'>© 2025 Minutero Automático</div>", unsafe_allow_html=True)

def load_custom_css():
    """Carga los estilos CSS personalizados."""
    st.markdown("""
    <style>
        /* Estilos generales */
        .main .block-container {
            padding: 1rem 1rem 4rem;
            max-width: 1200px;
        }
        
        /* Títulos */
        h1, h2, h3, h4, h5, h6 {
            color: #1E3A8A !important;
            margin-top: 0.5rem !important;
            margin-bottom: 1rem !important;
        }
        
        /* Barra lateral */
        section[data-testid="stSidebar"] {
            background-color: #1E3A8A;
            color: white !important;
        }
        
        section[data-testid="stSidebar"] .stButton > button {
            background-color: #3B82F6;
            color: white;
            border: none;
            margin: 0.5rem 0;
            padding: 0.75rem;
            border-radius: 8px;
            font-weight: 500;
            width: 100%;
            transition: all 0.2s ease;
        }
        
        section[data-testid="stSidebar"] .stButton > button:hover {
            background-color: #2563EB;
            transform: translateY(-1px);
            box-shadow: 0 2px 8px rgba(0,0,0,0.2);
        }
        
        /* Tarjetas */
        .card {
            background: white;
            border-radius: 10px;
            padding: 1.5rem;
            margin: 1rem 0;
            box-shadow: 0 2px 8px rgba(0,0,0,0.1);
        }
        
        /* Controles de formulario */
        .stTextInput > div > div > input,
        .stTextArea > div > div > textarea,
        .stSelectbox > div > div > div {
            border-radius: 8px !important;
            border: 1px solid #E5E7EB !important;
            padding: 0.5rem 1rem !important;
        }
        
        /* Botones */
        .stButton > button {
            border-radius: 8px !important;
            padding: 0.5rem 1.5rem !important;
            font-weight: 500 !important;
            background-color: #3B82F6 !important;
            color: white !important;
            border: none !important;
            transition: all 0.3s ease !important;
            width: 100%;
            margin: 0.25rem 0;
        }
        
        .stButton > button:hover {
            background-color: #2563EB !important;
            transform: translateY(-2px) !important;
            box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1), 0 2px 4px -1px rgba(0, 0, 0, 0.06) !important;
        }
        
        /* Campos de entrada */
        .stTextInput > div > div > input,
        .stTextArea > div > div > textarea,
        .stSelectbox > div > div > div {
            border-radius: 8px !important;
            border: 1px solid #E5E7EB !important;
            padding: 0.5rem 1rem !important;
        }
        
        .stTextInput > div > div > input:focus, 
        .stTextArea > div > div > textarea:focus {
            box-shadow: 0 0 0 2px #9fa8da;
            border-color: #3f51b5;
        }
        
        /* Tarjetas */
        .card {
            background: white;
            border-radius: 10px;
            padding: 1.5rem;
            box-shadow: 0 2px 8px rgba(0,0,0,0.1);
            margin-bottom: 1.5rem;
        }
        
        /* Secciones */
        .section {
            margin-bottom: 2rem;
            padding: 1.5rem;
            background: white;
            border-radius: 10px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.05);
        }
        
        /* Temporizador */
        .timer-display {
            font-size: 2.5rem;
            font-weight: bold;
            text-align: center;
            margin: 1rem 0;
            color: #1E3A8A;
        }
        
        /* Barra de progreso personalizada */
        .stProgress > div > div > div {
            background-color: #3B82F6 !important;
        }
    </style>
    """, unsafe_allow_html=True)

def show_home():
    """Muestra la página de inicio."""
    st.title("Bienvenido al Minutero Automático")
    st.markdown("---")
    
    # Tarjeta de bienvenida
    with st.container():
        st.markdown("### 🚀 Comienza una nueva reunión")
        st.write("Crea y gestiona tus reuniones de manera eficiente.")
        
        col1, col2 = st.columns([1, 1])
        with col1:
            if st.button("➕ Crear Nueva Reunión", use_container_width=True):
                st.session_state.current_page = 'nueva_reunion'
                st.rerun()
        
        st.markdown("---")
        
        # Estadísticas rápidas
        st.markdown("### 📊 Estadísticas Rápidas")
        stats_cols = st.columns(3)
        with stats_cols[0]:
            st.metric("Reuniones del Mes", "12", "+3 vs mes pasado")
        with stats_cols[1]:
            st.metric("Tareas Pendientes", "8", "-2 desde ayer")
        with stats_cols[2]:
            st.metric("Próxima Reunión", "Hoy, 15:00", "en 3 horas")
    
    st.markdown("### 📊 Estadísticas Rápidas")
    stats_cols = st.columns(3)
    with stats_cols[0]:
        st.metric("Reuniones del Mes", "12", "+3 vs mes pasado")
    with stats_cols[1]:
        st.metric("Tareas Pendientes", "8", "-2 desde ayer")
    with stats_cols[2]:
        st.metric("Próxima Reunión", "Hoy, 15:00", "en 3 horas")

def sync_with_google_sheets(sheet_url=None, creds_path=None):
    """Sincroniza los datos de Google Sheets"""
    try:
        if sheet_url is None:
            sheet_url = st.session_state.google_sheets['sheet_url']
        if creds_path is None:
            creds_path = st.session_state.google_sheets['creds_path']
            
        if not os.path.exists(creds_path):
            st.session_state.google_sheets.update({
                'sync_status': 'error',
                'sync_error': 'Archivo de credenciales no encontrado',
                'last_sync': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            })
            return None, "Archivo de credenciales no encontrado"
            
        reader = GoogleSheetReader(creds_path, sheet_url)
        data = reader.read_pending_items_by_priority()
        
        # Procesar los datos para el orden del día
        orden_dia = []
        if data['prioridad_1']:
            orden_dia.append({
                'titulo': 'Revisión de Pendientes',
                'duracion': 15,
                'descripcion': 'Revisión de tareas pendientes y en proceso',
                'items': data['prioridad_1']
            })
        
        if data['prioridad_2']:
            orden_dia.append({
                'titulo': 'Tareas en Espera',
                'duracion': 10,
                'descripcion': 'Revisión de tareas en espera',
                'items': data['prioridad_2']
            })
            
        if data['seguimiento']:
            orden_dia.append({
                'titulo': 'Seguimiento de Tareas',
                'duracion': 10,
                'descripcion': 'Seguimiento de tareas en proceso',
                'items': data['seguimiento']
            })
        
        # Actualizar el estado de sincronización
        st.session_state.google_sheets.update({
            'sync_status': 'success',
            'last_sync': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'sync_error': None
        })
        
        return orden_dia, "Datos sincronizados exitosamente"
    except Exception as e:
        error_msg = f"Error al sincronizar con Google Sheets: {str(e)}"
        st.session_state.google_sheets.update({
            'sync_status': 'error',
            'sync_error': error_msg,
            'last_sync': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        })
        return None, error_msg

def show_new_meeting():
    st.title("Nueva Reunión")
    
    # Inicializar el estado de la sesión para la reunión si no existe
    if 'meeting_data' not in st.session_state:
        st.session_state.meeting_data = {
            'titulo': '',
            'fecha': datetime.now().strftime('%Y-%m-%d'),
            'hora_inicio': '09:00',
            'hora_fin': '10:00',
            'lugar': 'Oficina / Zoom',
            'descripcion': '',
            'participantes': [],
            'orden_dia': [],
            'acuerdos': [],
            'notas': '',
            'estado': 'borrador',
            'proxima_reunion': ''
        }
    
    # Inicializar temporizadores para cada sección
    if 'timers' not in st.session_state:
        st.session_state.timers = {}
        
    # Inicializar el estado de la pestaña actual
    if 'current_meeting_tab' not in st.session_state:
        st.session_state.current_meeting_tab = 'info'
    
    # Pestañas para la nueva reunión
    tab1, tab2, tab3, tab4 = st.tabs([
        "📋 Información", 
        "📝 Orden del Día", 
        "🎤 Reunión", 
        "📄 Vista Previa"
    ])
    
    # Usar el estado de la pestaña actual
    if 'current_meeting_tab' not in st.session_state:
        st.session_state.current_meeting_tab = 'info'
    
    # Manejo de mensajes de sincronización
    if 'sync_message' in st.session_state:
        if st.session_state.get('sync_success', False):
            st.success(st.session_state.sync_message)
        else:
            st.error(st.session_state.sync_message)
        # Limpiar el mensaje después de mostrarlo
        del st.session_state.sync_message
        del st.session_state.sync_success
    
    with tab1:
        st.markdown("### Información Básica")
        col1, col2 = st.columns(2)
        with col1:
            # Fecha de la reunión
            fecha = st.date_input(
                "Fecha de la reunión",
                value=datetime.strptime(st.session_state.meeting_data['fecha'], '%Y-%m-%d').date()
            )
            st.session_state.meeting_data['fecha'] = fecha.strftime('%Y-%m-%d')
            
            # Lugar o enlace
            lugar = st.text_input(
                "Lugar o enlace",
                value=st.session_state.meeting_data.get('lugar', 'Oficina / Zoom')
            )
            st.session_state.meeting_data['lugar'] = lugar
            
            # Descripción
            descripcion = st.text_area(
                "Descripción de la reunión",
                value=st.session_state.meeting_data.get('descripcion', '')
            )
            st.session_state.meeting_data['descripcion'] = descripcion
            
        with col2:
            # Hora de inicio
            hora_inicio = st.time_input(
                "Hora de inicio",
                value=datetime.strptime(st.session_state.meeting_data.get('hora_inicio', '09:00'), '%H:%M').time()
            )
            st.session_state.meeting_data['hora_inicio'] = hora_inicio.strftime('%H:%M')
            
            # Hora de fin
            hora_fin = st.time_input(
                "Hora de finalización",
                value=datetime.strptime(st.session_state.meeting_data.get('hora_fin', '10:00'), '%H:%M').time()
            )
            st.session_state.meeting_data['hora_fin'] = hora_fin.strftime('%H:%M')
            
            # Título de la reunión
            titulo = st.text_input(
                "Título de la reunión",
                value=st.session_state.meeting_data.get('titulo', '')
            )
            st.session_state.meeting_data['titulo'] = titulo
        
        # Sección de participantes
        st.markdown("### 🧑‍💻 Participantes")
        participantes = st.multiselect(
            "Agregar participantes (escribe para buscar)",
            ["Juan Pérez", "María García", "Carlos López", "Ana Martínez", "David Rodríguez", "Laura Sánchez"],
            default=st.session_state.meeting_data.get('participantes', [])
        )
        st.session_state.meeting_data['participantes'] = participantes
        
        # Sección de importación de Google Sheets
        st.markdown("### 📊 Importar de Google Sheets")
        col1, col2 = st.columns([3, 1])
        with col1:
            sheet_url = st.text_input(
                "URL de la hoja de cálculo de Google",
                placeholder="https://docs.google.com/spreadsheets/d/...",
                key="sheet_url_input"
            )
        with col2:
            st.write("")
            if st.button("🔄 Sincronizar", use_container_width=True, key="sync_button"):
                if sheet_url:
                    with st.spinner("Sincronizando con Google Sheets..."):
                        orden_dia, mensaje = sync_with_google_sheets(sheet_url)
                        if orden_dia is not None:
                            st.session_state.meeting_data['orden_dia'] = orden_dia
                            st.success("¡Datos sincronizados correctamente!")
                            st.session_state.current_meeting_tab = 'orden_dia'  # Cambiar a la pestaña de orden del día
                            st.rerun()
                        else:
                            st.error(f"Error al sincronizar: {mensaje}")
                else:
                    st.warning("Por favor, ingresa una URL válida")
    
    with tab2:
        st.markdown("### 📋 Orden del Día")
        
        # Mostrar orden del día sincronizado o mensaje de ayuda
        if not st.session_state.meeting_data.get('orden_dia'):
            st.info("ℹ️ Sincroniza con Google Sheets para cargar el orden del día automáticamente o agrega los puntos manualmente.")
        
        # Mostrar secciones del orden del día
        if 'orden_dia' in st.session_state.meeting_data:
            for i, seccion in enumerate(st.session_state.meeting_data['orden_dia']):
                with st.expander(f"**{i+1}. {seccion.get('titulo', 'Nueva Sección')}** ({seccion.get('duracion', 0)} min)", expanded=True):
                    col1, col2 = st.columns([3, 1])
                    with col1:
                        # Título de la sección
                        titulo = st.text_input(
                            "Título de la sección",
                            value=seccion.get('titulo', ''),
                            key=f"titulo_{i}",
                            placeholder="Ej: Revisión de pendientes"
                        )
                        st.session_state.meeting_data['orden_dia'][i]['titulo'] = titulo
                    
                    with col2:
                        # Duración de la sección
                        duracion = st.number_input(
                            "Duración (min)",
                            min_value=1,
                            max_value=120,
                            value=seccion.get('duracion', 15),
                            key=f"duracion_{i}",
                            step=5
                        )
                        st.session_state.meeting_data['orden_dia'][i]['duracion'] = duracion
                    
                    # Descripción de la sección
                    descripcion = st.text_area(
                        "Descripción detallada",
                        value=seccion.get('descripcion', ''),
                        key=f"desc_{i}",
                        placeholder="Detalles sobre lo que se tratará en esta sección..."
                    )
                    st.session_state.meeting_data['orden_dia'][i]['descripcion'] = descripcion
                    
                    # Mostrar items si existen (provenientes de Google Sheets)
                    if 'items' in seccion and seccion['items']:
                        st.markdown("**📌 Temas a tratar:**")
                        for item in seccion['items']:
                            st.markdown(f"- {item}")
                    
                    # Botón para eliminar sección
                    if st.button("🗑️ Eliminar sección", key=f"del_sec_{i}"):
                        del st.session_state.meeting_data['orden_dia'][i]
                        st.rerun()
        
        # Controles para gestionar el orden del día
        col1, col2 = st.columns([1, 2])
        with col1:
            # Botón para agregar nueva sección manualmente
            if st.button("➕ Agregar Sección", use_container_width=True):
                if 'orden_dia' not in st.session_state.meeting_data:
                    st.session_state.meeting_data['orden_dia'] = []
                
                nueva_seccion = {
                    'titulo': f"Nueva Sección {len(st.session_state.meeting_data['orden_dia']) + 1}",
                    'duracion': 15,
                    'descripcion': ''
                }
                st.session_state.meeting_data['orden_dia'].append(nueva_seccion)
                st.rerun()
        
        with col2:
            # Botón para calcular tiempo total
            if 'orden_dia' in st.session_state.meeting_data and st.session_state.meeting_data['orden_dia']:
                total_minutos = sum(seccion.get('duracion', 0) for seccion in st.session_state.meeting_data['orden_dia'])
                horas = total_minutos // 60
                minutos = total_minutos % 60
                tiempo_total = f"{horas}h {minutos}min" if horas > 0 else f"{minutos} min"
                st.info(f"⏱️ Duración total estimada: **{tiempo_total}**")
    
    with tab3:
        st.markdown("## 🎤 Modo Reunión")
        
        # Verificar si hay un orden del día definido
        if not st.session_state.meeting_data.get('orden_dia'):
            st.warning("⚠️ No hay un orden del día definido. Por favor, agrega secciones en la pestaña 'Orden del Día'.")
            return
        
        # Inicializar temporizadores si no existen
        if 'meeting_timers' not in st.session_state:
            st.session_state.meeting_timers = {}
            
            # Crear un temporizador para cada sección del orden del día
            for i, seccion in enumerate(st.session_state.meeting_data['orden_dia']):
                st.session_state.meeting_timers[i] = Timer(seccion.get('duracion', 15) * 60)  # Convertir a segundos
        
        # Mostrar información general de la reunión
        st.markdown(f"### 📌 {st.session_state.meeting_data.get('titulo', 'Reunión sin título')}")
        
        col1, col2 = st.columns(2)
        with col1:
            st.markdown(f"**📅 Fecha:** {st.session_state.meeting_data.get('fecha', 'No especificada')}")
            st.markdown(f"**🏢 Lugar:** {st.session_state.meeting_data.get('lugar', 'No especificado')}")
        with col2:
            st.markdown(f"**⏰ Horario:** {st.session_state.meeting_data.get('hora_inicio', '--:--')} - {st.session_state.meeting_data.get('hora_fin', '--:--')}")
            st.markdown(f"**👥 Participantes:** {', '.join(st.session_state.meeting_data.get('participantes', ['Sin participantes']))}")
        
        # Mostrar progreso general de la reunión
        st.markdown("---")
        st.markdown("### 📊 Progreso General")
        
        # Calcular tiempo total y transcurrido
        total_secciones = len(st.session_state.meeting_data.get('orden_dia', []))
        secciones_completadas = 0
        tiempo_total = 0
        tiempo_transcurrido = 0
        
        for i, seccion in enumerate(st.session_state.meeting_data.get('orden_dia', [])):
            if i in st.session_state.meeting_timers:
                timer = st.session_state.meeting_timers[i]
                duracion_segundos = seccion.get('duracion', 0) * 60
                tiempo_total += duracion_segundos
                tiempo_transcurrido += (duracion_segundos - timer.get_remaining_time()[2])
                
                # Considerar una sección como completada si ha transcurrido el 90% del tiempo
                if timer.get_progress() > 0.9:
                    secciones_completadas += 1
        
        # Mostrar indicadores de progreso
        col1, col2 = st.columns(2)
        with col1:
            st.metric("Secciones completadas", f"{secciones_completadas} de {total_secciones}")
        with col2:
            if tiempo_total > 0:
                progreso_porcentaje = (tiempo_transcurrido / tiempo_total) * 100
                st.metric("Tiempo transcurrido", f"{progreso_porcentaje:.1f}%")
        
        # Mostrar barra de progreso general
        if tiempo_total > 0:
            progreso = tiempo_transcurrido / tiempo_total
            st.progress(min(progreso, 1.0))
        
        # Sección actual
        st.markdown("---")
        st.markdown("### 🎯 Sección Actual")
        
        # Determinar la sección actual (la primera no completada)
        seccion_actual = None
        for i, seccion in enumerate(st.session_state.meeting_data.get('orden_dia', [])):
            if i in st.session_state.meeting_timers:
                timer = st.session_state.meeting_timers[i]
                if timer.get_progress() < 0.9:  # Si no está completada
                    seccion_actual = i
                    break
        
        if seccion_actual is not None:
            seccion = st.session_state.meeting_data['orden_dia'][seccion_actual]
            timer = st.session_state.meeting_timers[seccion_actual]
            
            # Mostrar información de la sección actual
            st.markdown(f"#### {seccion_actual + 1}. {seccion.get('titulo', 'Sin título')}")
            
            # Mostrar temporizador
            minutes, seconds, _ = timer.get_remaining_time()
            tiempo_restante = f"{minutes:02d}:{seconds:02d}"
            
            # Estilo especial para el temporizador
            st.markdown(
                f"""
                <div style='text-align: center; margin: 20px 0;'>
                    <div style='font-size: 3.5rem; font-weight: bold; color: #1E3A8A;'>{tiempo_restante}</div>
                    <div style='color: #666; margin-top: -10px;'>Tiempo restante</div>
                </div>
                """,
                unsafe_allow_html=True
            )
            
            # Controles del temporizador
            col1, col2, col3, col4 = st.columns(4)
            with col1:
                if st.button("▶️ Iniciar", use_container_width=True, key="start_timer"):
                    timer.start()
            with col2:
                if st.button("⏸️ Pausar", use_container_width=True, key="pause_timer"):
                    timer.pause()
            with col3:
                if st.button("🔄 Reiniciar", use_container_width=True, key="reset_timer"):
                    timer.reset(seccion.get('duracion', 15) * 60)
            with col4:
                if st.button("✅ Completar", use_container_width=True, key="complete_section", type="primary"):
                    # Marcar como completada avanzando al 100%
                    timer.pause()
                    timer.paused_time = seccion.get('duracion', 15) * 60
                    st.rerun()
            
            # Mostrar descripción de la sección
            if seccion.get('descripcion'):
                with st.expander("📝 Ver descripción de la sección"):
                    st.write(seccion['descripcion'])
            
            # Notas de la sección
            notas_key = f"notas_seccion_{seccion_actual}"
            if notas_key not in st.session_state.meeting_data:
                st.session_state.meeting_data[notas_key] = ""
            
            st.text_area("✏️ Notas de la sección",
                       value=st.session_state.meeting_data[notas_key],
                       key=f"notas_{seccion_actual}",
                       on_change=lambda v, k=notas_key: st.session_state.meeting_data.update({k: v}),
                       args=(st.session_state.meeting_data[notas_key],))
            
            # Acuerdos de la sección
            acuerdos_key = f"acuerdos_seccion_{seccion_actual}"
            if acuerdos_key not in st.session_state.meeting_data:
                st.session_state.meeting_data[acuerdos_key] = []
            
            st.markdown("#### 🤝 Acuerdos")
            
            # Mostrar acuerdos existentes
            for j, acuerdo in enumerate(st.session_state.meeting_data[acuerdos_key]):
                cols = st.columns([1, 10, 1])
                with cols[0]:
                    st.markdown(f"**{j+1}.**")
                with cols[1]:
                    st.markdown(f"{acuerdo}")
                with cols[2]:
                    if st.button("🗑️", key=f"del_acuerdo_{j}"):
                        del st.session_state.meeting_data[acuerdos_key][j]
                        st.rerun()
            
            # Formulario para nuevo acuerdo
            with st.form(key="nuevo_acuerdo_form"):
                nuevo_acuerdo = st.text_area("Agregar nuevo acuerdo", key=f"nuevo_acuerdo_{seccion_actual}")
                if st.form_submit_button("➕ Agregar acuerdo"):
                    if nuevo_acuerdo.strip():
                        st.session_state.meeting_data[acuerdos_key].append(nuevo_acuerdo.strip())
                        st.rerun()
        else:
            st.success("🎉 ¡Todas las secciones han sido completadas!")
            if st.button("📝 Generar minuta final"):
                st.session_state.current_meeting_tab = 'vista_previa'
                st.rerun()
        
        # Sección de acuerdos
        st.markdown("---")
        st.markdown("### 🤝 Acuerdos")
        
        if 'acuerdos' not in st.session_state.minute_data:
            st.session_state.minute_data['acuerdos'] = []
        
        # Mostrar acuerdos existentes
        for i, acuerdo in enumerate(st.session_state.minute_data['acuerdos']):
            with st.expander(f"Acuerdo {i+1}", expanded=True):
                cols = st.columns([3, 1, 1])
                with cols[0]:
                    desc = st.text_input(f"Descripción {i+1}", 
                                       value=acuerdo.get('descripcion', ''),
                                       key=f"acuerdo_desc_{i}")
                with cols[1]:
                    responsable = st.selectbox("Responsable", 
                                            ["", "Juan Pérez", "María García", "Carlos López", "Ana Martínez"],
                                            index=1 if acuerdo.get('responsable') in ["Juan Pérez", "María García", "Carlos López", "Ana Martínez"] else 0,
                                            key=f"acuerdo_resp_{i}")
                with cols[2]:
                    fecha_limite = st.date_input("Fecha límite",
                                               value=datetime.strptime(acuerdo.get('fecha_limite', (datetime.now() + timedelta(days=7)).strftime('%Y-%m-%d')), '%Y-%m-%d').date()
                                               if 'fecha_limite' in acuerdo else datetime.now().date() + timedelta(days=7),
                                               key=f"acuerdo_fecha_{i}")
                
                # Actualizar acuerdo
                st.session_state.minute_data['acuerdos'][i] = {
                    'descripcion': desc,
                    'responsable': responsable,
                    'fecha_limite': fecha_limite.strftime('%Y-%m-%d')
                }
                
                # Botón para eliminar acuerdo
                if st.button(f"🗑️ Eliminar acuerdo {i+1}", key=f"del_acuerdo_{i}"):
                    st.session_state.minute_data['acuerdos'].pop(i)
                    st.rerun()
        
        # Botón para agregar nuevo acuerdo
        if st.button("➕ Agregar Acuerdo"):
            st.session_state.minute_data['acuerdos'].append({
                'descripcion': '',
                'responsable': '',
                'fecha_limite': (datetime.now() + timedelta(days=7)).strftime('%Y-%m-%d')
            })
            st.rerun()
        
        # Notas generales
        st.markdown("---")
        st.markdown("### 📝 Notas Generales")
        st.text_area("Toma notas durante la reunión", 
                    value=st.session_state.minute_data.get('notas', ''),
                    key="notas_generales",
                    height=200,
                    on_change=lambda: st.session_state.minute_data.update({
                        'notas': st.session_state.notas_generales
                    }))
    
    def export_to_word():
        try:
            if 'meeting_data' not in st.session_state or not st.session_state.meeting_data:
                st.error("No hay datos de la reunión para exportar.")
                return False
                
            # Crear un documento de Word
            doc = Document()
            
            # Configuración de la página
            section = doc.sections[0]
            section.left_margin = Inches(0.7)
            section.right_margin = Inches(0.7)
            section.top_margin = Inches(0.8)
            section.bottom_margin = Inches(0.8)
            
            # Establecer la fuente por defecto
            style = doc.styles['Normal']
            font = style.font
            font.name = 'Arial'
            font.size = Pt(11)
            
            # Título del documento
            title = doc.add_heading('MINUTA DE REUNIÓN', 0)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            title_style = title.style
            title_font = title_style.font
            title_font.size = Pt(16)
            title_font.bold = True
            title_font.color.rgb = RGBColor(26, 35, 126)  # Azul oscuro
            
            # Fecha y hora
            fecha = st.session_state.meeting_data.get('fecha', datetime.now().strftime('%d/%m/%Y'))
            hora_inicio = st.session_state.meeting_data.get('hora_inicio', '')
            hora_fin = st.session_state.meeting_data.get('hora_fin', '')
            
            fecha_paragraph = doc.add_paragraph()
            fecha_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fecha_run = fecha_paragraph.add_run(f"Fecha: {fecha} | Hora: {hora_inicio} - {hora_fin}")
            fecha_run.font.color.rgb = RGBColor(102, 102, 102)
            
            # Título de la reunión
            doc.add_heading(st.session_state.meeting_data.get('titulo', 'Reunión sin título'), level=1)
            
            # Espacio
            doc.add_paragraph()
            
            # Información general
            doc.add_heading('Información General', level=2)
            
            # Tabla de información general
            table_info = doc.add_table(rows=1, cols=2)
            table_info.style = 'Table Grid'
            
            # Encabezados de la tabla
            hdr_cells = table_info.rows[0].cells
            hdr_cells[0].text = 'Campo'
            hdr_cells[1].text = 'Valor'
            
            # Estilo para celdas de encabezado
            for cell in hdr_cells:
                cell.paragraphs[0].runs[0].font.bold = True
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Filas de información
            info_data = [
                ('Fecha', st.session_state.meeting_data.get('fecha', 'No especificada')),
                ('Horario', f"{st.session_state.meeting_data.get('hora_inicio', '--:--')} - {st.session_state.meeting_data.get('hora_fin', '--:--')}")
            ]
            
            for item in info_data:
                row_cells = table_info.add_row().cells
                row_cells[0].text = item[0]
                row_cells[1].text = str(item[1])
            
            # Duración total si hay orden del día
            if st.session_state.meeting_data.get('orden_dia'):
                total_minutos = sum(seccion.get('duracion', 0) for seccion in st.session_state.meeting_data['orden_dia'])
                horas = total_minutos // 60
                minutos = total_minutos % 60
                duracion = f"{horas}h {minutos}min" if horas > 0 else f"{minutos} min"
                
                row_cells = table_info.add_row().cells
                row_cells[0].text = 'Duración estimada'
                row_cells[1].text = duracion
            
            # Espacio
            doc.add_paragraph()
            
            # Participantes
            if st.session_state.meeting_data.get('participantes'):
                doc.add_heading('Participantes', level=2)
                for participante in st.session_state.meeting_data.get('participantes', []):
                    if participante.strip():  # Solo agregar si no está vacío
                        p = doc.add_paragraph(style='List Bullet')
                        p.add_run(participante)
            
            # Orden del día
            if st.session_state.meeting_data.get('orden_dia'):
                doc.add_heading('Orden del Día', level=2)
                
                for i, punto in enumerate(st.session_state.meeting_data['orden_dia'], 1):
                    # Título de la sección
                    doc.add_heading(f'{i}. {punto.get("titulo", "Sin título")}', level=3)
                    
                    # Información de la sección
                    p_info = doc.add_paragraph()
                    p_info.add_run('Duración: ').bold = True
                    p_info.add_run(f"{punto.get('duracion', 0)} minutos\n")
                    
                    if punto.get('descripcion'):
                        p_info.add_run('Descripción: ').bold = True
                        p_info.add_run(f"{punto.get('descripcion', '')}\n")
                    
                    # Items de la sección
                    if 'items' in punto and punto['items']:
                        doc.add_paragraph('Temas a tratar:', style='Heading 4')
                        for item in punto['items']:
                            if item.strip():  # Solo agregar si no está vacío
                                p = doc.add_paragraph(style='List Bullet')
                                p.add_run(item)
                    
                    # Notas específicas de la sección
                    notas_key = f"notas_seccion_{i-1}"
                    if notas_key in st.session_state.meeting_data and st.session_state.meeting_data[notas_key]:
                        doc.add_paragraph('Notas:', style='Heading 4')
                        doc.add_paragraph(st.session_state.meeting_data[notas_key])
                    
                    # Acuerdos de la sección
                    acuerdos_key = f"acuerdos_seccion_{i-1}"
                    if acuerdos_key in st.session_state.meeting_data and st.session_state.meeting_data[acuerdos_key]:
                        doc.add_paragraph('Acuerdos:', style='Heading 4')
                        for j, acuerdo in enumerate(st.session_state.meeting_data[acuerdos_key], 1):
                            p = doc.add_paragraph(style='List Bullet')
                            p.add_run(acuerdo)
                    
                    # Espacio entre secciones
                    doc.add_paragraph()
            
            # Notas adicionales
            if st.session_state.meeting_data.get('notas'):
                doc.add_heading('Notas Adicionales', level=2)
                doc.add_paragraph(st.session_state.meeting_data['notas'])
            
            # Guardar el documento en un buffer
            buffer = io.BytesIO()
            doc.save(buffer)
            buffer.seek(0)
            
            # Crear un nombre de archivo con la fecha y el título de la reunión
            fecha = datetime.now().strftime('%Y%m%d_%H%M%S')
            titulo = st.session_state.meeting_data.get('titulo', 'minuta').replace(' ', '_')
            filename = f"{fecha}_{titulo[:50]}.docx"
            
            # Crear un botón de descarga
            st.download_button(
                label="📥 Descargar Minuta en Word",
                data=buffer,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
            
            return True
            
        except Exception as e:
            st.error(f"Error al generar el documento Word: {str(e)}")
            return False

        # Contenido de la pestaña de Vista Previa
        with tab4:
            st.markdown("## 📄 Vista Previa de la Minuta")
            
            if not hasattr(st.session_state, 'meeting_data') or not st.session_state.meeting_data:
                st.warning("⚠️ No hay datos de la reunión para mostrar. Por favor, completa la información en las pestañas anteriores.")
            
            # Mostrar información general
            st.markdown(f"# {st.session_state.meeting_data.get('titulo', 'Minuta de Reunión')}")
            
            # Información de la reunión
            st.markdown("## 📋 Información General")
            col1, col2 = st.columns(2)
            with col1:
                st.markdown(f"**📅 Fecha:** {st.session_state.meeting_data.get('fecha', 'No especificada')}")
                st.markdown(f"**⏰ Horario:** {st.session_state.meeting_data.get('hora_inicio', '--:--')} - {st.session_state.meeting_data.get('hora_fin', '--:--')}")
            with col2:
                st.markdown(f"**🏢 Lugar:** {st.session_state.meeting_data.get('lugar', 'No especificado')}")
                
                # Calcular duración total
                if st.session_state.meeting_data.get('orden_dia'):
                    total_minutos = sum(seccion.get('duracion', 0) for seccion in st.session_state.meeting_data['orden_dia'])
                    horas = total_minutos // 60
                    minutos = total_minutos % 60
                    duracion = f"{horas}h {minutos}min" if horas > 0 else f"{minutos} min"
                    st.markdown(f"**⏱️ Duración estimada:** {duracion}")
            
            # Participantes
            if st.session_state.meeting_data.get('participantes'):
                st.markdown("## 👥 Participantes")
                cols = st.columns(3)
                for i, participante in enumerate(st.session_state.meeting_data['participantes']):
                    if participante.strip():  # Solo mostrar si no está vacío
                        with cols[i % 3]:
                            st.markdown(f"- {participante}")
            
            # Orden del día
            if st.session_state.meeting_data.get('orden_dia'):
                st.markdown("## 📝 Orden del Día")
                
                for i, punto in enumerate(st.session_state.meeting_data['orden_dia'], 1):
                    with st.expander(f"**{i}. {punto.get('titulo', 'Sin título')}** ({punto.get('duracion', 0)} min)", expanded=True):
                        # Mostrar descripción si existe
                        if punto.get('descripcion'):
                            st.markdown("**Descripción:**")
                            st.markdown(punto['descripcion'])
                        
                        # Mostrar items si existen
                        if 'items' in punto and punto['items']:
                            st.markdown("**📌 Temas a tratar:**")
                            for item in punto['items']:
                                if item.strip():  # Solo mostrar si no está vacío
                                    st.markdown(f"- {item}")
                        
                        # Mostrar notas específicas de la sección si existen
                        notas_key = f"notas_seccion_{i-1}"
                        if notas_key in st.session_state.meeting_data and st.session_state.meeting_data[notas_key]:
                            st.markdown("**📓 Notas:**")
                            st.markdown(st.session_state.meeting_data[notas_key])
                        
                        # Mostrar acuerdos de la sección si existen
                        acuerdos_key = f"acuerdos_seccion_{i-1}"
                        if acuerdos_key in st.session_state.meeting_data and st.session_state.meeting_data[acuerdos_key]:
                            st.markdown("**🤝 Acuerdos:**")
                            for j, acuerdo in enumerate(st.session_state.meeting_data[acuerdos_key], 1):
                                st.markdown(f"{j}. {acuerdo}")
    
    # Notas generales
    if st.session_state.meeting_data.get('notas'):
        st.markdown("## 📝 Notas Generales")
        st.markdown(st.session_state.meeting_data['notas'])
    
    # Botones de acción
    st.markdown("---")
    col1, col2 = st.columns(2)
    with col1:
        if st.button("📝 Editar reunión", use_container_width=True):
            st.session_state.current_meeting_tab = 'informacion'
            st.rerun()
    with col2:
        if st.button("💾 Exportar a Word", use_container_width=True, type="primary"):
            export_to_word()
            
    # Mostrar resumen
    st.markdown("---")
    st.markdown("### 📊 Resumen de la reunión")
    
    if st.session_state.meeting_data.get('orden_dia'):
        # Calcular estadísticas
        total_secciones = len(st.session_state.meeting_data['orden_dia'])
        total_acuerdos = 0
        
        # Contar acuerdos por sección
        for i in range(total_secciones):
            acuerdos_key = f"acuerdos_seccion_{i}"
            if acuerdos_key in st.session_state.meeting_data:
                total_acuerdos += len(st.session_state.meeting_data[acuerdos_key])
        
        # Mostrar métricas
        col1, col2 = st.columns(2)
        with col1:
            st.metric("Total de secciones", total_secciones)
        with col2:
            st.metric("Total de acuerdos", total_acuerdos)

def show_history():
    st.title("Historial de Reuniones")
    
    # Filtros
    col1, col2 = st.columns(2)
    with col1:
        st.selectbox("Filtrar por mes", ["Agosto 2023", "Julio 2023", "Junio 2023"])
    with col2:
        st.text_input("Buscar por título o participante")
    
    # Lista de reuniones
    st.markdown("### Últimas Reuniones")
    for i in range(3):
        with st.expander(f"Reunión de seguimiento - {datetime.now().strftime('%d/%m/%Y')}"):
            st.markdown("""
            **Fecha:** 08/08/2023  
            **Duración:** 45 min  
            **Participantes:** 4  
            **Estado:** Completada
            """)
            if st.button(f"Ver detalles {i+1}"):
                st.session_state.current_tab = 'nueva_reunion'

def show_settings():
    st.title("Configuración")
    
    st.markdown("### Preferencias de la Cuenta")
    st.text_input("Nombre de usuario", "admin@ejemplo.com")
    st.text_input("Nueva contraseña", type="password")
    st.text_input("Confirmar contraseña", type="password")
    
    st.markdown("### Integraciones")
    st.checkbox("Sincronizar con Google Calendar")
    st.checkbox("Notificaciones por correo electrónico")
    
    st.markdown("### Apariencia")
    st.selectbox("Tema", ["Claro", "Oscuro", "Sistema"])
    
    if st.button("💾 Guardar Cambios"):
        st.success("¡Configuración guardada exitosamente!")

def initialize_session_state():
    """Inicializa el estado de la sesión con valores por defecto."""
    # Configuración de Google Sheets
    if 'google_sheets' not in st.session_state:
        st.session_state.google_sheets = {
            'sheet_url': 'https://docs.google.com/spreadsheets/d/1vcFLkwELmJ2yGjNFzsR-h95Y04FZkY5CHDXxy4q1WrI/edit?gid=2006265807#gid=2006265807',
            'creds_path': 'credentials.json',
            'last_sync': None,
            'sync_status': 'pending',
            'sync_error': None
        }
    
    if 'meeting_data' not in st.session_state:
        st.session_state.meeting_data = {
            'titulo': '',
            'fecha': datetime.now().strftime('%Y-%m-%d'),
            'hora_inicio': '09:00',
            'hora_fin': '10:00',
            'lugar': 'Oficina / Zoom',
            'descripcion': '',
            'participantes': [],
            'orden_dia': [],
            'acuerdos': [],
            'notas': '',
            'estado': 'borrador',
            'proxima_reunion': ''
        }

def show_sidebar():
    """Muestra la barra lateral de navegación."""
    st.sidebar.title("Menú Principal")
    
    # Opciones de navegación
    menu = ["🏠 Inicio", "📅 Nueva Reunión", "📚 Historial", "⚙️ Configuración"]
    choice = st.sidebar.radio("Navegación", menu)
    
    # Mapeo de opciones a funciones
    nav_map = {
        "🏠 Inicio": "home",
        "📅 Nueva Reunión": "new_meeting",
        "📚 Historial": "history",
        "⚙️ Configuración": "settings"
    }
    
    # Actualizar la página actual
    st.session_state.current_page = nav_map.get(choice, "home")
    
    # Mostrar información de sincronización con Google Sheets
    st.sidebar.markdown("---")
    st.sidebar.markdown("### Sincronización con Google Sheets")
    
    # Estado de la sincronización
    sync_status = st.session_state.google_sheets.get('sync_status', 'pending')
    last_sync = st.session_state.google_sheets.get('last_sync')
    
    if sync_status == 'success':
        st.sidebar.success("✅ Sincronizado")
    elif sync_status == 'error':
        st.sidebar.error("❌ Error de sincronización")
    else:
        st.sidebar.info("🔄 Pendiente de sincronizar")
    
    if last_sync:
        st.sidebar.caption(f"Última sincronización: {last_sync}")
    
    # Botón para sincronizar manualmente
    if st.sidebar.button("🔄 Sincronizar ahora"):
        with st.sidebar.status("Sincronizando con Google Sheets..."):
            orden_dia, message = sync_with_google_sheets()
            if orden_dia is not None:
                st.session_state.meeting_data['orden_dia'] = orden_dia
                st.sidebar.success(message)
            else:
                st.sidebar.error(message)
    
    # Mostrar información de la cuenta
    st.sidebar.markdown("---")
    st.sidebar.markdown("### Cuenta")
    st.sidebar.markdown("Usuario: admin@ejemplo.com")
    
    # Botón de cierre de sesión
    if st.sidebar.button("Cerrar sesión"):
        st.session_state.logged_in = False
        st.rerun()
    
    # Créditos
    st.sidebar.markdown("---")
    st.sidebar.markdown("### Acerca de")
    st.sidebar.markdown("Minutero Automático v1.0")
    st.sidebar.markdown("© 2023 Todos los derechos reservados")

def main():
    """Función principal que maneja el enrutamiento de la aplicación."""
    # Configuración de la página
    st.set_page_config(
        page_title="Minutero Automático",
        page_icon="📝",
        layout="wide",
        initial_sidebar_state="expanded"
    )
    
    # Cargar estilos CSS personalizados
    load_custom_css()
    
    # Inicializar el estado de la sesión
    initialize_session_state()
    
    # Mostrar la barra lateral con navegación
    show_sidebar()
    
    # Contenedor principal
    with st.container():
        # Enrutamiento de páginas
        if st.session_state.current_page == "home":
            show_home()
        elif st.session_state.current_page == "new_meeting":
            show_new_meeting()
        elif st.session_state.current_page == "history":
            show_history()
        elif st.session_state.current_page == "settings":
            show_settings()
        else:
            # Página no encontrada
            st.error("Página no encontrada")
            if st.button("Volver al Inicio"):
                st.session_state.current_page = "home"
                st.rerun()

# Inicializar la aplicación
if __name__ == "__main__":
    main()