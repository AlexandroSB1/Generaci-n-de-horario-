import io
from datetime import datetime, timedelta
import pandas as pd
import numpy as np
import streamlit as st

from st_aggrid import AgGrid, GridOptionsBuilder, GridUpdateMode, JsCode
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ---------------------------
# Utilidades base
# ---------------------------

DEFAULT_DAYS = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado"]
DEFAULT_START = "07:00"
DEFAULT_END = "22:00"
DEFAULT_STEP_MIN = 60  # puedes cambiar a 30 si quieres mayor resolución

def parse_time(s):
    if pd.isna(s):
        return None
    if isinstance(s, (datetime, pd.Timestamp)):
        return s.time().strftime("%H:%M")
    try:
        return datetime.strptime(str(s).strip(), "%H:%M").strftime("%H:%M")
    except Exception:
        try:
            return datetime.strptime(str(s).strip(), "%H:%M:%S").strftime("%H:%M")
        except Exception:
            return None

def build_slots(start=DEFAULT_START, end=DEFAULT_END, step_minutes=DEFAULT_STEP_MIN):
    t0 = datetime.strptime(start, "%H:%M")
    t1 = datetime.strptime(end, "%H:%M")
    slots = []
    t = t0
    while t <= t1:
        slots.append(t.strftime("%H:%M"))
        t += timedelta(minutes=step_minutes)
    return slots

def create_empty_timetable(slots, days):
    df = pd.DataFrame(index=slots, columns=days)
    df[:] = ""
    return df

def ensure_state(slots, days):
    if "slots" not in st.session_state:
        st.session_state.slots = slots
    if "days" not in st.session_state:
        st.session_state.days = days
    if "timetable" not in st.session_state:
        st.session_state.timetable = create_empty_timetable(slots, days)
    if "conflicts" not in st.session_state:
        st.session_state.conflicts = set()  # {(row_idx, col_idx)}
    if "courses_df" not in st.session_state:
        st.session_state.courses_df = None

def reset_timetable():
    st.session_state.timetable = create_empty_timetable(st.session_state.slots, st.session_state.days)
    st.session_state.conflicts = set()

def add_block_to_timetable(course_row, start_slot, target_day, step_minutes=DEFAULT_STEP_MIN):
    """
    Coloca un curso como bloque desde start_slot con duración deducida de HoraInicio/HoraFin (si existen),
    o de 'DuracionMin' (si existe) y marca conflictos.
    """
    tt = st.session_state.timetable.copy()
    conflicts = set(st.session_state.conflicts)

    curso = str(course_row.get("Curso", "")).strip()
    profesor = str(course_row.get("Profesor", "")).strip() if "Profesor" in course_row else ""
    aula = str(course_row.get("Aula", "")).strip() if "Aula" in course_row else ""
    dia_excel = str(course_row.get("Día", "")).strip() if "Día" in course_row else ""

    # Determinar duración
    ini_excel = parse_time(course_row.get("HoraInicio")) if "HoraInicio" in course_row else None
    fin_excel = parse_time(course_row.get("HoraFin")) if "HoraFin" in course_row else None
    dur_min_excel = None
    if "DuracionMin" in course_row and pd.notna(course_row["DuracionMin"]):
        try:
            dur_min_excel = int(course_row["DuracionMin"])
        except Exception:
            dur_min_excel = None

    if ini_excel and fin_excel:
        dt_ini = datetime.strptime(ini_excel, "%H:%M")
        dt_fin = datetime.strptime(fin_excel, "%H:%M")
        if dt_fin <= dt_ini:
            dt_fin += timedelta(days=1)
        dur_min = int((dt_fin - dt_ini).total_seconds() // 60)
    elif dur_min_excel:
        dur_min = dur_min_excel
    else:
        dur_min = 120  # por defecto 2 horas

    # Calcular cuántos slots ocupa
    slots = st.session_state.slots
    if start_slot not in slots:
        st.warning("El slot de inicio seleccionado no existe en la grilla.")
        return

    step = step_minutes
    n_slots = max(1, int(np.ceil(dur_min / step)))
    start_idx = slots.index(start_slot)
    end_idx = min(start_idx + n_slots, len(slots))

    if target_day not in st.session_state.days:
        st.warning("El día seleccionado no existe en la grilla.")
        return

    # Texto del bloque
    hora_ini_txt = start_slot
    hora_fin_txt = slots[end_idx-1] if end_idx-1 < len(slots) else slots[-1]
    # Ajuste de hora fin sumando step para mostrar rango correcto
    hora_fin_dt = datetime.strptime(hora_fin_txt, "%H:%M") + timedelta(minutes=step)
    hora_fin_txt = hora_fin_dt.strftime("%H:%M")

    bloque = f"{curso}\n{profesor}\n{aula}\n({hora_ini_txt}-{hora_fin_txt})".strip()

    # Insertar y marcar conflictos
    for r in range(start_idx, end_idx):
        current_value = tt.iloc[r][target_day]
        if current_value and not current_value.startswith("⚠️"):
            # Conflicto: concatenamos y marcamos
            tt.iloc[r][target_day] = f"⚠️ {current_value} | {bloque}"
            conflicts.add((r, st.session_state.days.index(target_day)))
        elif current_value.startswith("⚠️"):
            # ya estaba en conflicto, agregamos
            tt.iloc[r][target_day] = current_value + f" | {bloque}"
            conflicts.add((r, st.session_state.days.index(target_day)))
        else:
            tt.iloc[r][target_day] = bloque

    st.session_state.timetable = tt
    st.session_state.conflicts = conflicts

def timetable_to_excel_bytes():
    df = st.session_state.timetable
    conflicts = st.session_state.conflicts
    wb = Workbook()
    ws = wb.active
    ws.title = "Horario"

    # Escribir encabezados
    ws.cell(row=1, column=1, value="Hora/Día")
    for j, day in enumerate(df.columns, start=2):
        ws.cell(row=1, column=j, value=day)

    # Escribir celdas
    red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
    wrap = Alignment(wrap_text=True, vertical="center")

    for i, hour in enumerate(df.index, start=2):
        ws.cell(row=i, column=1, value=hour)
        for j, day in enumerate(df.columns, start=2):
            val = df.iloc[i-2, j-2]
            cell = ws.cell(row=i, column=j, value=val)
            cell.alignment = wrap
            if (i-2, j-2) in conflicts or (isinstance(val, str) and val.startswith("⚠️")):
                cell.fill = red_fill

    # Anchos
    ws.column_dimensions[get_column_letter(1)].width = 12
    for j in range(2, 2 + len(df.columns)):
        ws.column_dimensions[get_column_letter(j)].width = 28

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


def build_courses_template_excel():
    """
    Genera una plantilla .xlsx con columnas recomendadas.
    """
    cols = ["Curso", "Profesor", "Día", "HoraInicio", "HoraFin", "Aula", "DuracionMin", "Notas"]
    data = [
        ["Cálculo I", "Dra. Pérez", "Lunes", "08:00", "10:00", "A-201", "", ""],
        ["Química", "Msc. Rojas", "Miércoles", "10:00", "12:00", "B-101", "", ""],
        ["Física", "Dr. Mena", "", "", "", "Lab-3", 120, "Si no pones Día, seleccionas a mano en la grilla."],
    ]
    df = pd.DataFrame(data, columns=cols)

    wb = Workbook()
    ws = wb.active
    ws.title = "Cursos"
    ws.append(cols)
    for row in df.itertuples(index=False):
        ws.append(list(row))

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


# ---------------------------
# UI (Streamlit)
# ---------------------------

st.set_page_config(page_title="Generador de Horarios", page_icon="📅", layout="wide")

st.title("📅 Generador de Horarios (Excel + Click + Conflictos en rojo)")

with st.expander("Descargar plantilla de Excel de ejemplo"):
    tpl = build_courses_template_excel()
    st.download_button("Descargar plantilla Cursos.xlsx", data=tpl, file_name="cursos_template.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption("Columnas: Curso, Profesor, Día, HoraInicio, HoraFin, Aula, DuracionMin, Notas")

colL, colR = st.columns([1, 2])

with st.sidebar:
    st.header("Parámetros de la grilla")
    start_h = st.text_input("Hora inicio (HH:MM)", value=DEFAULT_START)
    end_h = st.text_input("Hora fin (HH:MM)", value=DEFAULT_END)
    step_min = st.number_input("Resolución (min)", value=DEFAULT_STEP_MIN, step=15)
    days_in = st.text_input("Días (separados por coma)", value=", ".join(DEFAULT_DAYS))

    try:
        slots = build_slots(start_h, end_h, int(step_min))
    except Exception:
        st.error("Revisa las horas y la resolución.")
        slots = build_slots()
    days = [d.strip() for d in days_in.split(",") if d.strip()]

    ensure_state(slots, days)

    if st.button("Limpiar horario"):
        reset_timetable()

with colL:
    st.subheader("1) Sube tu Excel de cursos")
    file = st.file_uploader("Archivo .xlsx con hoja 'Cursos'", type=["xlsx"])
    if file:
        try:
            df = pd.read_excel(file, sheet_name=0)
            # Normalizamos nombres esperados si existen
            # No es obligatorio tener todas, pero ayuda:
            expected = ["Curso","Profesor","Día","HoraInicio","HoraFin","Aula","DuracionMin","Notas"]
            for c in expected:
                if c not in df.columns:
                    df[c] = np.nan
            st.session_state.courses_df = df
        except Exception as e:
            st.error(f"No pude leer el Excel: {e}")

    if st.session_state.courses_df is not None:
        st.caption("Selecciona una fila del curso y luego elige una celda en el horario para colocarlo.")
        g = GridOptionsBuilder.from_dataframe(st.session_state.courses_df[["Curso","Profesor","Día","HoraInicio","HoraFin","Aula","DuracionMin"]])
        g.configure_selection("single")
        g.configure_grid_options(animateRows=True, rowDragManaged=True)
        grid_courses = AgGrid(
            st.session_state.courses_df,
            gridOptions=g.build(),
            update_mode=GridUpdateMode.SELECTION_CHANGED,
            height=280,
            theme="streamlit",
            fit_columns_on_grid_load=True
        )
        selected_course = None
        if grid_courses and grid_courses.get("selected_rows"):
            selected_course = grid_courses["selected_rows"][0]

        st.markdown("---")
        st.subheader("2) Colocar el curso seleccionado")
        st.caption("Opcional: si la fila no tiene Día, podrás elegir el día manualmente.")
        manual_day = st.selectbox("Día (si tu curso no lo tiene)", options=[""] + days)
        manual_start = st.selectbox("Hora de inicio", options=st.session_state.slots)
        if st.button("Colocar en el horario (usar celda seleccionada si la hay)"):
            # Si el usuario seleccionó una celda de la grilla de horario, se usará ese día/hora.
            # Si no, se usa manual_day + manual_start.
            if selected_course is None:
                st.warning("Primero selecciona un curso en la tabla de la izquierda.")
            else:
                # Se buscará en la grilla de horario si hay una celda seleccionada
                sel = st.session_state.get("last_timetable_selection")
                if sel:
                    target_day = sel["day"]
                    start_slot = sel["slot"]
                else:
                    # fallback a manual
                    target_day = selected_course.get("Día") or manual_day
                    start_slot = manual_start
                if not target_day:
                    st.warning("No hay día definido (el curso no tiene 'Día' y no elegiste uno manual).")
                else:
                    add_block_to_timetable(selected_course, start_slot, target_day, step_minutes=int(step_min))

        st.markdown("---")
        st.subheader("3) Exportar a Excel")
        xls = timetable_to_excel_bytes()
        st.download_button("Descargar horario.xlsx", data=xls, file_name="horario_generado.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

with colR:
    st.subheader("Horario")
    # Pintado condicional: si la celda empieza con "⚠️", fondo rojo claro
    js_code = JsCode("""
    function(params) {
        if (params.value && params.value.startsWith("⚠️")) {
            return {
                'backgroundColor': 'rgba(255,0,0,0.25)',
                'whiteSpace': 'pre-wrap'
            }
        }
        return { 'whiteSpace': 'pre-wrap' }
    }
    """)

    g2 = GridOptionsBuilder.from_dataframe(st.session_state.timetable)
    g2.configure_selection("single", use_checkbox=False)
    g2.configure_grid_options(ensureDomOrder=True)
    g2.configure_default_column(cellStyle=js_code, autoHeight=True, wrapText=True, resizable=True)
    grid_timetable = AgGrid(
        st.session_state.timetable,
        gridOptions=g2.build(),
        update_mode=GridUpdateMode.SELECTION_CHANGED,
        allow_unsafe_jscode=True,
        height=600,
        theme="streamlit",
        fit_columns_on_grid_load=True
    )

    # Guardar selección de la grilla de horario para "click-to-place"
    if grid_timetable and grid_timetable.get("selected_rows") is not None and grid_timetable.get("selected_rows") != []:
        # st-aggrid no entrega directamente la celda; obtenemos índice y columna por el DataReturned
        # Hack: usamos la propiedad 'selected_cells' expuesta indirectamente por 'grid_timetable["selection"]'
        pass

    # Mejor: capturar la selección con JS adicional: usamos el DataReturned de AgGrid
    # AgGrid retorna 'selected_rows' (filas), pero no celda. Usaremos un input manual "Día" + "Hora"
    # y además, como mejora, si el usuario selecciona una fila, inferimos la hora; el día lo tomamos de un select arriba.
    # Para facilitar el flujo, guardaremos manualmente una "última selección" usando las herramientas nativas:
    try:
        # Si el usuario seleccionó una fila del horario, tomamos la hora (índice)
        if grid_timetable.get("selected_rows"):
            row = grid_timetable["selected_rows"][0]
            # row es un dict con pares {col: value}, necesitamos el índice (hora)
            # AgGrid no nos da el index original, así que lo tomamos de la primera clave de fila
            # En Streamlit AgGrid, podemos recuperar "last_selected_row" desde 'data' y 'selected_rows' por coincidencia
            selected_index = None
            # reconstruimos index por posición
            df_tt = st.session_state.timetable.reset_index().rename(columns={"index": "Hora"})
            # Buscamos por coincidencia de todas las columnas == row (esto es frágil, pero sirve de guía)
            # Para robustez, solo tomamos la "Hora" por posición seleccionada en la UI:
            # Simplificamos: guardamos la última hora seleccionada mediante un selector manual en el panel izquierdo.
    except:
        pass

    # Para no complicar con selección exacta de celda (limitación de AgGrid),
    # guardaremos una selección "manual" en la parte izquierda. Sin embargo,
    # dejamos una ayuda visual: sobrevuela y selecciona la fila para ver su hora.
    st.info("Tip: selecciona un curso en la izquierda y elige el Día y la Hora en los selectores; luego presiona 'Colocar en el horario'.")


