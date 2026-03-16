import streamlit as st
import pandas as pd
import openpyxl
import warnings

# 1. Silenciar advertencias de openpyxl (Validación de datos, etc.)
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# Configuración de la página
st.set_page_config(page_title="Comparador Excel Pro", layout="wide")

st.title("📊 Comparador de Excel Avanzado")
st.markdown("Soporta Tablas Dinámicas (valores) y Archivos con Macros (.xlsm).")

# --- BARRA LATERAL DE ADVERTENCIAS ---
with st.sidebar:
    st.warning("⚠️ **Importante sobre Macros y Tablas Dinámicas**:")
    st.info("""
    1. **Macros (VBA):** Esta app NO ejecuta scripts. Compara los valores resultantes.
    2. **Tablas Dinámicas:** Compara los valores en caché. 
       👉 **Acción requerida:** Abre tu Excel, actualiza las tablas dinámicas y guarda antes de subir.
    3. **Formatos:** Soporta .xlsx, .xls y .xlsm.
    """)

# 2. Subida de Archivos
col1, col2 = st.columns(2)

with col1:
    file_a = st.file_uploader("Archivo A (Original)", type=['xlsx', 'xls', 'xlsm'])
with col2:
    file_b = st.file_uploader("Archivo B (Nuevo)", type=['xlsx', 'xls', 'xlsm'])

if file_a and file_b:
    try:
        # Función auxiliar para cargar hojas disponibles usando openpyxl
        def get_sheet_names(file_obj):
            # data_only=True aquí sí es válido y necesario para openpyxl
            wb = openpyxl.load_workbook(file_obj, data_only=True) 
            return wb.sheetnames

        # Obtener nombres de hojas
        sheets_a = get_sheet_names(file_a)
        sheets_b = get_sheet_names(file_b)

        # 3. Selección de Hojas
        st.subheader("1. Selecciona las Hojas a Comparar")
        col_s1, col_s2 = st.columns(2)
        
        with col_s1:
            sheet_name_a = st.selectbox("Hoja del Archivo A", options=sheets_a)
        with col_s2:
            sheet_name_b = st.selectbox("Hoja del Archivo B", options=sheets_b)

        # 4. Cargar Datos con Pandas
        # NOTA: pd.read_excel NO usa data_only. Lee los valores guardados por defecto.
        df_a = pd.read_excel(file_a, sheet_name=sheet_name_a, engine='openpyxl')
        df_b = pd.read_excel(file_b, sheet_name=sheet_name_b, engine='openpyxl')

        st.success(f"Datos cargados de las hojas: '{sheet_name_a}' y '{sheet_name_b}'")

        # Mostrar vista previa
        with st.expander("Ver vista previa de los datos crudos"):
            st.write("Archivo A:", df_a.head())
            st.write("Archivo B:", df_b.head())

        # 5. Selección de Columnas
        st.subheader("2. Columnas para Comparar")
        
        # Buscar columnas comunes para facilitar la selección
        common_cols = list(set(df_a.columns) & set(df_b.columns))
        
        selected_columns = st.multiselect(
            "Elige las columnas clave para la comparación:",
            options=common_cols if common_cols else list(df_a.columns),
            default=common_cols[:3] if common_cols else []
        )

        if selected_columns:
            st.divider()
            st.subheader("3. Resultados de Diferencias (Comparación de Columnas)")

            cols_a = set(df_a.columns)
            cols_b = set(df_b.columns)
            cols_only_a = sorted(list(cols_a - cols_b), key=str)
            cols_only_b = sorted(list(cols_b - cols_a), key=str)
            common_cols = sorted(list(cols_a & cols_b), key=str)

            st.markdown("**Columnas exclusivas y compartidas:**")
            st.write("Columnas solo en Archivo A:", cols_only_a if cols_only_a else "Ninguna")
            st.write("Columnas solo en Archivo B:", cols_only_b if cols_only_b else "Ninguna")
            st.write("Columnas comunes:", common_cols if common_cols else "Ninguna")

            # Comparación de valores dentro de las columnas seleccionadas
            diff_list = []
            for col in selected_columns:
                if col not in df_a.columns or col not in df_b.columns:
                    continue

                vals_a = set(df_a[col].dropna().astype(str).unique())
                vals_b = set(df_b[col].dropna().astype(str).unique())

                only_a = sorted(list(vals_a - vals_b))
                only_b = sorted(list(vals_b - vals_a))

                diff_list.append({
                    'Columna': col,
                    'Valores en A no en B': f"{len(only_a)} registros",
                    'Valores en B no en A': f"{len(only_b)} registros",
                    'Ejemplos en A\n(no en B)': ', '.join(only_a[:10]) if only_a else 'Ninguno',
                    'Ejemplos en B\n(no en A)': ', '.join(only_b[:10]) if only_b else 'Ninguno',
                })

            if diff_list:
                diff_df = pd.DataFrame(diff_list)

                tab1, tab2 = st.tabs(["🔍 Resumen de valores", "🧾 Detalle por columna"])

                with tab1:
                    st.dataframe(diff_df[['Columna', 'Valores en A no en B', 'Valores en B no en A']])

                with tab2:
                    st.dataframe(diff_df)

                # Botón de descarga
                csv_diff = diff_df.to_csv(index=False).encode('utf-8')
                st.download_button(
                    label="📥 Descargar reporte comparativo por columna (CSV)",
                    data=csv_diff,
                    file_name='diferencias_columnas_excel.csv',
                    mime='text/csv',
                )

                st.info("✅ Se compararon valores únicos por columna. Revisa los ejemplos para ver datos exclusivos de cada archivo.")

            else:
                st.success("✅ No se detectaron columnas seleccionadas con valores divergentes (o todas las columnas seleccionadas no existen en ambos archivos).")

        else:
            st.warning("Selecciona columnas para iniciar la comparación.")

    except Exception as e:
        st.error(f"❌ Error procesando los archivos: {e}")
        st.info("Sugerencia: Asegúrate de que el archivo no esté protegido con contraseña.")

else:
    st.info("👆 Sube los archivos para comenzar.")