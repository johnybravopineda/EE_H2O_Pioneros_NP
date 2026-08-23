import streamlit as st
import pandas as pd
import os
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import urllib.parse
import re
from fpdf import FPDF

st.set_page_config(page_title="Portal Pagos", layout="centered", initial_sidebar_state="collapsed")

# ==========================================
# MÓDULO DE SEGURIDAD (LOGIN)
# ==========================================
def verificar_contrasena():
    def validar_ingreso():
        if st.session_state["input_pwd"] == st.secrets["contrasena"]:
            st.session_state["acceso_concedido"] = True
            del st.session_state["input_pwd"]
        else:
            st.session_state["acceso_concedido"] = False

    if st.session_state.get("acceso_concedido", False):
        return True

    st.title("🔒 Acceso Móvil")
    st.text_input("Contraseña", type="password", on_change=validar_ingreso, key="input_pwd")
    if "acceso_concedido" in st.session_state and not st.session_state["acceso_concedido"]:
        st.error("Contraseña incorrecta.")
    return False

if not verificar_contrasena():
    st.stop()

# ==========================================
# FUNCIONES BASE
# ==========================================
ARCHIVO_EXCEL = "datos_servicios.xlsx"

def limpiar_datos_temporales():
    for key in list(st.session_state.keys()):
        if key not in ['proyecto_actual', 'lote_actual', 'acceso_concedido']:
            del st.session_state[key]
    st.session_state['input_energia'] = 0
    st.session_state['input_agua'] = 0

def formatear_miles(numero):
    return f"{numero:,.0f}".replace(',', '.')

def formatear_fecha_es(fecha):
    """Convierte la fecha al formato mes-año en español minúscula (ej. mar-26)"""
    if fecha == 'TOTAL': return 'TOTAL'
    meses_es = {'01': 'ene', '02': 'feb', '03': 'mar', '04': 'abr', '05': 'may', '06': 'jun', 
                '07': 'jul', '08': 'ago', '09': 'sep', '10': 'oct', '11': 'nov', '12': 'dic'}
    dt = pd.to_datetime(fecha)
    mes = dt.strftime('%m')
    ano = dt.strftime('%y')
    return f"{meses_es[mes]}-{ano}"

def generar_pdf(nombre, proyecto, lote, df_tabla, deuda_ee, deuda_agua, deuda_total):
    pdf = FPDF()
    pdf.add_page()
    
    # 1. Encabezado (Fondo Verde Claro)
    pdf.set_fill_color(218, 234, 211) 
    pdf.set_text_color(0, 0, 0)
    pdf.set_font("helvetica", 'B', 16)
    pdf.cell(0, 9, f"Estado de Cuenta: {nombre if pd.notna(nombre) else 'S/R'}", ln=True, fill=True, border=0)
    pdf.set_font("helvetica", 'B', 14)
    pdf.cell(0, 9, f"Proyecto: {proyecto} | Lote: {lote}", ln=True, fill=True, border=0)
    pdf.ln(4)
    
    # 2. Resumen de Deudas (Fondo Verde Claro)
    pdf.set_fill_color(218, 234, 211)
    pdf.set_font("helvetica", '', 12)
    pdf.cell(90, 8, "Deuda Eléctrica (EE):", fill=True, border=0)
    pdf.cell(0, 8, f"$ {formatear_miles(deuda_ee)}", ln=True, align='L', fill=True, border=0)
    
    pdf.cell(90, 8, "Deuda Agua (H2O):", fill=True, border=0)
    pdf.cell(0, 8, f"$ {formatear_miles(deuda_agua)}", ln=True, align='L', fill=True, border=0)
    
    # Total en Rojo
    pdf.set_text_color(255, 0, 0)
    pdf.set_font("helvetica", 'B', 12)
    pdf.cell(90, 8, "Deuda Total Acumulada:", fill=True, border=0)
    pdf.cell(0, 8, f"$ {formatear_miles(deuda_total)}", ln=True, align='L', fill=True, border=0)
    pdf.set_text_color(0, 0, 0) # Restaurar color negro
    pdf.ln(6)
    
    # 3. Tabla (Encabezados)
    pdf.set_font("helvetica", 'B', 11)
    pdf.set_fill_color(255, 255, 255) # Blanco
    cols = ["Fecha", "Tipo", "Lectura", "Consumo", "Cobro ($)", "Pago ($)"]
    widths = [25, 20, 30, 30, 40, 45]
    
    for i, col_name in enumerate(cols):
        pdf.cell(widths[i], 8, col_name, border=1, align='C', fill=True)
    pdf.ln()
    
    # 4. Filas de la Tabla con Agrupación por Color
    pdf.set_font("helvetica", '', 11)
    
    color_fondo = False # False = Blanco, True = Verde
    mes_anterior = None
    
    for _, row in df_tabla.iterrows():
        mes_actual = row['fecha']
        
        # Alternar color cada vez que cambie el mes (agrupa H2O y EE)
        if mes_actual != mes_anterior and mes_actual != 'TOTAL':
            color_fondo = not color_fondo
            mes_anterior = mes_actual
            
        if color_fondo:
            pdf.set_fill_color(218, 234, 211)
        else:
            pdf.set_fill_color(255, 255, 255)
            
        if row['fecha'] == 'TOTAL':
            pdf.set_font("helvetica", 'B', 11)
            
        pdf.cell(widths[0], 7, str(row['fecha']), border=1, align='C', fill=True)
        pdf.cell(widths[1], 7, str(row['tipo']), border=1, align='C', fill=True)
        pdf.cell(widths[2], 7, str(row['lectura']), border=1, align='C', fill=True)
        pdf.cell(widths[3], 7, str(row['consumo']), border=1, align='C', fill=True)
        
        # Inyección del signo $ directo en el PDF
        val_cobro = f"$ {row['cobro']}" if row['fecha'] != 'TOTAL' or row['cobro'] != '0' else "$ 0"
        val_pago = f"$ {row['pago']}" if row['fecha'] != 'TOTAL' or row['pago'] != '0' else "$ 0"
        
        pdf.cell(widths[4], 7, val_cobro, border=1, align='R', fill=True)
        pdf.cell(widths[5], 7, val_pago, border=1, align='R', fill=True)
        pdf.ln()
        
    return bytes(pdf.output())

@st.cache_data
def cargar_y_procesar_datos(ruta):
    try:
        df_datos = pd.read_excel(ruta, sheet_name="datos")
        df_nombres = pd.read_excel(ruta, sheet_name="nombres")
        df_completo = pd.merge(df_datos, df_nombres, on=["lote", "proyecto"], how="left")
        # Convertimos ignorando las zonas horarias conflictivas
        df_completo['fecha'] = pd.to_datetime(df_completo['fecha'], utc=True, errors='coerce').dt.date
        df_completo['cobro'] = df_completo['cobro'].fillna(0)
        df_completo['pago'] = df_completo['pago'].fillna(0)
        df_completo['lectura'] = df_completo['lectura'].fillna(0)
        df_completo['consumo'] = df_completo['consumo'].fillna(0)
        return df_completo
    except Exception as e:
        st.error(f"Error al cargar: {e}")
        return pd.DataFrame()

# ==========================================
# INTERFAZ DE USUARIO (UI MÓVIL)
# ==========================================
col_header, col_btn = st.columns([3, 1])
with col_header:
    st.title("📊 Portal")
with col_btn:
    if st.button("Salir"):
        st.session_state["acceso_concedido"] = False
        st.rerun()

df = cargar_y_procesar_datos(ARCHIVO_EXCEL)

if not df.empty:
    with st.expander("🔍 Buscar Cliente", expanded=True):
        proyectos_disponibles = df["proyecto"].dropna().unique().tolist()
        proyecto_seleccionado = st.selectbox("Proyecto", proyectos_disponibles, key="proyecto_actual", on_change=limpiar_datos_temporales)
        
        df_filtrado_proyecto = df[df["proyecto"] == proyecto_seleccionado]
        lotes_disponibles = df_filtrado_proyecto["lote"].dropna().unique().tolist()
        lote_seleccionado = st.selectbox("Lote", lotes_disponibles, key="lote_actual", on_change=limpiar_datos_temporales)

    datos_cliente = df_filtrado_proyecto[df_filtrado_proyecto["lote"] == lote_seleccionado].copy()
    
    if not datos_cliente.empty:
        nombre_cliente = datos_cliente['nombre'].iloc[0]
        telefono = datos_cliente['telefono'].iloc[0]
        
        deuda_ee, deuda_agua = 0, 0
        resumen_tipo = datos_cliente.groupby('tipo')[['cobro', 'pago']].sum()
        for tipo, row in resumen_tipo.iterrows():
            deuda_tipo = row['cobro'] - row['pago']
            if tipo.upper() == 'EE': deuda_ee += deuda_tipo
            else: deuda_agua += deuda_tipo
        deuda_acumulada = deuda_ee + deuda_agua
        
        st.markdown(f"**👤 {nombre_cliente if pd.notna(nombre_cliente) else 'Sin Registrar'}**")
        
        m_col1, m_col2 = st.columns(2)
        m_col1.metric("Deuda EE", f"${formatear_miles(deuda_ee)}")
        m_col2.metric("Deuda Agua", f"${formatear_miles(deuda_agua)}")
        st.metric("Deuda Total Acumulada", f"${formatear_miles(deuda_acumulada)}")
        
        st.markdown("---")
        
        # Preparación de datos para la tabla y PDF
        datos_mostrar = datos_cliente[['fecha', 'tipo', 'lectura', 'consumo', 'cobro', 'pago']].sort_values('fecha', ascending=False)
        total_lectura, total_consumo = datos_mostrar['lectura'].sum(), datos_mostrar['consumo'].sum()
        total_cobro, total_pago = datos_mostrar['cobro'].sum(), datos_mostrar['pago'].sum()
        
        # Aplicamos el formato mes-año en minúsculas
        datos_mostrar['fecha'] = datos_mostrar['fecha'].apply(formatear_fecha_es)
        
        fila_total = pd.DataFrame([{'fecha': 'TOTAL', 'tipo': '-', 'lectura': total_lectura, 'consumo': total_consumo, 'cobro': total_cobro, 'pago': total_pago}])
        datos_mostrar = pd.concat([datos_mostrar, fila_total], ignore_index=True)
        
        # Formato de miles numérico (el signo $ se inyecta directamente en la función generar_pdf)
        for col in ['lectura', 'consumo', 'cobro', 'pago']:
            datos_mostrar[col] = datos_mostrar[col].apply(formatear_miles)

        pdf_bytes = generar_pdf(nombre_cliente, proyecto_seleccionado, lote_seleccionado, datos_mostrar, deuda_ee, deuda_agua, deuda_acumulada)
        
        st.download_button("📄 PDF", data=pdf_bytes, file_name=f"Estado_{lote_seleccionado}.pdf", mime="application/pdf", use_container_width=True)
        
        if pd.notna(telefono) and str(telefono).strip().lower() != 's/i':
            numero_limpio = re.sub(r'\D', '', str(telefono))
            if len(numero_limpio) >= 11: 
                mensaje = urllib.parse.quote(f"Hola {nombre_cliente}, de Primos Spa. Su saldo del Lote {lote_seleccionado} es ${formatear_miles(deuda_acumulada)}. Detalle adjunto.")
                st.link_button("💬 WhatsApp", f"https://wa.me/{numero_limpio}?text={mensaje}", type="primary", use_container_width=True)

        st.markdown("---")
        
        st.write("### Cobros vs Pagos")
        datos_agrupados_fecha = datos_cliente.groupby('fecha', as_index=False).agg({'cobro': 'sum', 'pago': 'sum'}).sort_values('fecha')
        datos_melted = pd.melt(datos_agrupados_fecha, id_vars=['fecha'], value_vars=['cobro', 'pago'], var_name='Concepto', value_name='Monto')
        datos_melted['Concepto'] = datos_melted['Concepto'].replace({'cobro': 'Facturado', 'pago': 'Pagado'})

        fig_barras = px.bar(datos_melted, x='fecha', y='Monto', color='Concepto', barmode='group', color_discrete_map={'Facturado': '#EF553B', 'Pagado': '#00CC96'})
        fig_barras.update_layout(xaxis_title="", yaxis_title="$", legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1), hovermode="x unified")
        st.plotly_chart(fig_barras, use_container_width=True)

        st.write("### Evolución Consumo")
        consumo_fecha = datos_cliente.groupby(['fecha', 'tipo'], as_index=False)['consumo'].sum().sort_values('fecha')
        fig_lineas = make_subplots(specs=[[{"secondary_y": True}]])
        for tipo in consumo_fecha['tipo'].unique():
            df_tipo = consumo_fecha[consumo_fecha['tipo'] == tipo]
            es_ee = (tipo.upper() == 'EE')
            fig_lineas.add_trace(go.Scatter(x=df_tipo['fecha'], y=df_tipo['consumo'], name=f"{tipo}", mode='lines+markers'), secondary_y=not es_ee)
        
        fig_lineas.update_layout(xaxis_title="", legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1), hovermode="x unified")
        fig_lineas.update_yaxes(title_text="kW", secondary_y=False)
        fig_lineas.update_yaxes(title_text="m³", secondary_y=True, showgrid=False)
        st.plotly_chart(fig_lineas, use_container_width=True)

        st.write("### Historial")
        st.dataframe(datos_mostrar, use_container_width=True)