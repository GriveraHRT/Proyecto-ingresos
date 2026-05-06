import streamlit as st
import pandas as pd
from datetime import timedelta
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Purificador de Base de Datos",
    page_icon="🧹",
    layout="centered"
)

st.title("🧹 Purificador de Base de Datos")
st.markdown("Sube el archivo Excel con los datos de cajeros para obtener la base consolidada por usuario.")

uploaded_file = st.file_uploader("Sube tu archivo Excel (.xls o .xlsx)", type=["xls", "xlsx"])

def process_file(file):
    try:
        df = pd.read_excel(file)
    except Exception as e:
        st.error(f"Error al leer el archivo: {e}")
        return None, None

    required_cols = {'NombreUsuario', 'Ordenes ingresadas', 'Cantidad prestaciones', 'Fecha Ingreso'}
    if not required_cols.issubset(set(df.columns)):
        st.error(f"El archivo no tiene las columnas esperadas. Se encontraron: {list(df.columns)}")
        return None, None

    max_fecha = pd.to_datetime(df['Fecha Ingreso'], dayfirst=True, errors='coerce').max()
    semana_fecha = (max_fecha + timedelta(days=1)).strftime('%d/%m/%Y')

    result = df.groupby('NombreUsuario', as_index=False).agg(
        **{'Ordenes ingresadas': ('Ordenes ingresadas', 'sum'),
           'Cantidad prestaciones': ('Cantidad prestaciones', 'sum')}
    )
    result['Semana'] = semana_fecha
    return result, semana_fecha

def to_styled_excel(df):
    output = BytesIO()
    df.to_excel(output, index=False)
    output.seek(0)

    wb = load_workbook(output)
    ws = wb.active

    header_fill = PatternFill('solid', start_color='1F4E79')
    header_font = Font(bold=True, color='FFFFFF', name='Arial', size=11)
    alt_fill = PatternFill('solid', start_color='D6E4F0')
    border = Border(
        left=Side(style='thin', color='AAAAAA'),
        right=Side(style='thin', color='AAAAAA'),
        top=Side(style='thin', color='AAAAAA'),
        bottom=Side(style='thin', color='AAAAAA')
    )

    col_widths = [20, 20, 25, 14]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    for col in range(1, len(df.columns) + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border

    for row_idx in range(2, ws.max_row + 1):
        fill = alt_fill if row_idx % 2 == 0 else PatternFill()
        for col in range(1, len(df.columns) + 1):
            cell = ws.cell(row=row_idx, column=col)
            cell.fill = fill
            cell.font = Font(name='Arial', size=10)
            cell.border = border
            cell.alignment = Alignment(horizontal='center' if col > 1 else 'left')

    ws.row_dimensions[1].height = 20

    final = BytesIO()
    wb.save(final)
    final.seek(0)
    return final

if uploaded_file:
    with st.spinner("Procesando archivo..."):
        result, semana_fecha = process_file(uploaded_file)

    if result is not None:
        st.success(f"✅ Procesado correctamente. **{len(result)} usuarios únicos** encontrados.")
        st.info(f"📅 Columna **Semana** asignada como: `{semana_fecha}` (última fecha del archivo + 1 día)")

        st.subheader("Vista previa")
        st.dataframe(result, use_container_width=True)

        col1, col2 = st.columns(2)
        with col1:
            st.metric("Total usuarios", len(result))
        with col2:
            st.metric("Total prestaciones", int(result['Cantidad prestaciones'].sum()))

        excel_data = to_styled_excel(result)
        st.download_button(
            label="⬇️ Descargar Excel purificado",
            data=excel_data,
            file_name=f"base_purificada_semana_{semana_fecha.replace('/', '-')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

st.markdown("---")
st.caption("Desarrollado para purificación de base de datos de cajeros · Columnas eliminadas: Cajero, Procedencia, Fecha Ingreso")
