# Generador de Horarios (Streamlit)

App web para crear horarios desde Excel:
- Subes tu archivo `.xlsx`
- Seleccionas un curso y una celda (día/hora)
- Colocas el curso en el horario
- Si hay cruces, la celda se marca en rojo y con ⚠️
- Descargas el horario final en Excel

## Plantilla de Excel

La app incluye un botón para descargar `cursos_template.xlsx`. Columnas esperadas (no todas obligatorias):
- Curso
- Profesor
- Día (Lunes, Martes, ...). Si lo dejas vacío, eliges el día manualmente.
- HoraInicio (HH:MM)
- HoraFin (HH:MM)
- Aula
- DuracionMin (si no pones HoraInicio/HoraFin)
- Notas

## Ejecutar local

```bash
python -m venv .venv
source .venv/bin/activate  # en Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
