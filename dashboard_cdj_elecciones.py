# app.py
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import numpy as np

# --- CONFIGURACIÓN BÁSICA ---

st.set_page_config(
    page_title="Análisis Elecciones Consejo de Juventud - Medellín", 
    layout="wide",
    initial_sidebar_state="expanded"
)

# Logo en la esquina superior
top_col1, top_col2 = st.columns([0.7,0.3])
with top_col2:
    st.image("https://static.wixstatic.com/media/41e914_336afe052f74494aa1010d21d86798ad~mv2.png/v1/fill/w_432,h_128,al_c,q_85,usm_0.66_1.00_0.01,enc_avif,quality_auto/logos.png", 
             width=400)

st.title("🗳️ Análisis Electoral - Consejo de Juventud Medellín")
st.markdown("""
Esta aplicación analiza la **influencia electoral** de cada partido en las elecciones del Consejo de Juventud.
Explora la distribución geográfica de votos, identifica fortalezas por comuna y descubre patrones de votación.
""")

# --- CARGA DE DATOS ---
uploaded_files = st.file_uploader(
    "📂 Carga uno o varios archivos Excel con los datos de votos de Antioquia", 
    type=["xlsx", "xls", "csv"],
    accept_multiple_files=True,
    help="Puedes cargar múltiples archivos, uno por municipio"
)

if uploaded_files:
    try:
        # Lista para almacenar todos los dataframes
        dfs = []
        
        for uploaded_file in uploaded_files:
            # Detectar tipo de archivo
            if uploaded_file.name.endswith(".csv"):
                # Intentar leer CSV con diferentes delimitadores y encodings
                try:
                    # Primero intentar con el delimitador automático
                    temp_df = pd.read_csv(uploaded_file, sep=None, engine='python', encoding='utf-8')
                except:
                    try:
                        # Intentar con latin-1
                        uploaded_file.seek(0)  # Reiniciar el puntero del archivo
                        temp_df = pd.read_csv(uploaded_file, sep=None, engine='python', encoding='latin-1')
                    except:
                        try:
                            # Intentar con ISO-8859-1
                            uploaded_file.seek(0)
                            temp_df = pd.read_csv(uploaded_file, sep=None, engine='python', encoding='ISO-8859-1')
                        except:
                            try:
                                # Último intento con delimitador explícito de coma
                                uploaded_file.seek(0)
                                temp_df = pd.read_csv(uploaded_file, delimiter=',', encoding='utf-8')
                            except:
                                # Si todo falla, intentar con punto y coma
                                uploaded_file.seek(0)
                                temp_df = pd.read_csv(uploaded_file, delimiter=';', encoding='utf-8')
            else:
                temp_df = pd.read_excel(uploaded_file)
            
            dfs.append(temp_df)
        
        # Concatenar todos los dataframes
        df = pd.concat(dfs, ignore_index=True)
        
        # Normalización de nombres y limpieza
        df.columns = df.columns.str.strip().str.upper()
        required_cols = {"PUESNOMBRE", "COMUNOMBRE", "PARNOMBRE", "VOTOS", "MUNNOMBRE"} 
        
        if not required_cols.issubset(df.columns):
            st.error(f"❌ El archivo debe contener las columnas: {', '.join(required_cols)}")
        else:
            # Limpieza de datos
            df['VOTOS'] = pd.to_numeric(df['VOTOS'], errors='coerce').fillna(0)
            df = df[df['VOTOS'] > 0]  # Eliminar votos = 0
            df['COMUNOMBRE'] = df['COMUNOMBRE'].str.strip()
            df['PARNOMBRE'] = df['PARNOMBRE'].str.strip()
            df['PUESNOMBRE'] = df['PUESNOMBRE'].str.strip()
            df['MUNNOMBRE'] = df['MUNNOMBRE'].str.strip()

            # Normalizar nombres de partidos (convertir a mayúsculas y limpiar espacios extra)
            df['PARNOMBRE'] = df['PARNOMBRE'].str.upper().str.strip()
            # Eliminar espacios múltiples entre palabras
            df['PARNOMBRE'] = df['PARNOMBRE'].str.replace(r'\s+', ' ', regex=True)
            # Normalizar caracteres especiales comunes
            df['PARNOMBRE'] = df['PARNOMBRE'].str.normalize('NFKD').str.encode('ascii', errors='ignore').str.decode('utf-8')
            
            # Normalización específica de partidos (unificar variaciones)
            def normalizar_partido(nombre):
                nombre = str(nombre).upper().strip()
                
                # Reglas de normalización
                if 'PRIMERO LOS JOVENES' in nombre or 'PRIMERO LOS JÓVENES' in nombre:
                    return 'PRIMERO LOS JOVENES'
                
                # Puedes añadir más reglas aquí para otros partidos
                # Ejemplo:
                # if 'PARTIDO VERDE' in nombre:
                #     return 'PARTIDO VERDE'
                
                return nombre

            df['PARNOMBRE'] = df['PARNOMBRE'].apply(normalizar_partido)
            
            # --- MÉTRICAS GENERALES ---
            col1, col2, col3, col4, col5 = st.columns(5)
            with col1:
                st.metric("Total Votos", f"{df['VOTOS'].sum():,.0f}")
            with col2:
                st.metric("Municipios", df['MUNNOMBRE'].nunique())
            with col3:
                st.metric("Partidos", df['PARNOMBRE'].nunique())
            with col4:
                st.metric("Comunas", df['COMUNOMBRE'].nunique())
            with col5:
                st.metric("Puestos de Votación", df['PUESNOMBRE'].nunique())
            
            st.divider()
            
            # --- FILTROS EN SIDEBAR ---
            st.sidebar.header("🎚️ Filtros de Análisis")

            # Filtro por municipio
            municipios_disponibles = sorted(df["MUNNOMBRE"].unique())
            municipios = st.sidebar.multiselect(
                "Selecciona municipio(s):", 
                municipios_disponibles,
                help="Filtra los datos por uno o más municipios de Antioquia"
            )
            
            # Filtro por comuna
            comunas_disponibles = sorted(df["COMUNOMBRE"].unique())
            comunas = st.sidebar.multiselect(
                "Selecciona comuna(s):", 
                comunas_disponibles,
                help="Filtra los datos por una o más comunas"
            )
            
            # Filtro por partido
            partidos_disponibles = sorted(df["PARNOMBRE"].unique())
            partidos = st.sidebar.multiselect(
                "Selecciona partido(s):", 
                partidos_disponibles,
                help="Filtra los datos por uno o más partidos"
            )
            
            # Aplicar filtros
            filtered_df = df.copy()
            if municipios:
                filtered_df = filtered_df[filtered_df["MUNNOMBRE"].isin(municipios)]
            if comunas:
                filtered_df = filtered_df[filtered_df["COMUNOMBRE"].isin(comunas)]
            if partidos:
                filtered_df = filtered_df[filtered_df["PARNOMBRE"].isin(partidos)]
            
            # Verificar si hay datos después de filtrar
            if filtered_df.empty:
                st.warning("⚠️ No hay datos con los filtros seleccionados. Ajusta los filtros.")
            else:
                # --- TABS PARA ORGANIZAR ANÁLISIS ---
                tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
                    "📊 Resumen General",
                    "🏘️ Análisis por Municipio",
                    "🗺️ Análisis por Comuna", 
                    "🏆 Influencia de Partidos",
                    "🏫 Puestos de Votación",
                    "📈 Análisis Avanzado"
                ])
                
                # ============ TAB 1: RESUMEN GENERAL ============
                with tab1:
                    st.header("📊 Visión General de Resultados")
                    
                    col1, col2 = st.columns(2)
                    
                    with col1:
                        st.subheader("Votos Totales por Partido")
                        votos_partido = filtered_df.groupby("PARNOMBRE", as_index=False)["VOTOS"].sum().sort_values("VOTOS", ascending=False)
                        votos_partido['PORCENTAJE'] = (votos_partido['VOTOS'] / votos_partido['VOTOS'].sum() * 100).round(2)
                        
                        fig1 = px.bar(
                            votos_partido, 
                            x="PARNOMBRE", 
                            y="VOTOS", 
                            color="PARNOMBRE",
                            text="VOTOS",
                            title="Votos por Partido"
                        )
                        fig1.update_traces(texttemplate='%{text:,.0f}', textposition='outside')
                        fig1.update_layout(showlegend=False, xaxis_title="Partido", yaxis_title="Votos")
                        st.plotly_chart(fig1, use_container_width=True)
                        
                        # Tabla de porcentajes
                        st.dataframe(
                            votos_partido.rename(columns={
                                'PARNOMBRE': 'Partido',
                                'VOTOS': 'Votos',
                                'PORCENTAJE': '% Total'
                            }),
                            hide_index=True,
                            use_container_width=True
                        )
                    
                    with col2:
                        st.subheader("Distribución Porcentual")
                        fig2 = px.pie(
                            votos_partido, 
                            values='VOTOS', 
                            names='PARNOMBRE',
                            title='Participación por Partido'
                        )
                        fig2.update_traces(textposition='inside', textinfo='percent+label')
                        st.plotly_chart(fig2, use_container_width=True)
                        
                    # Después de col2 en tab1
                    st.divider()

                    # Análisis por municipio
                    st.subheader("🏘️ Participación por Municipio")

                    col1, col2 = st.columns(2)

                    with col1:
                        votos_municipio = filtered_df.groupby("MUNNOMBRE", as_index=False)["VOTOS"].sum().sort_values("VOTOS", ascending=False)
                        
                        fig_mun = px.bar(
                            votos_municipio,
                            x="MUNNOMBRE",
                            y="VOTOS",
                            title="Total de Votos por Municipio",
                            color="VOTOS",
                            color_continuous_scale="Viridis"
                        )
                        fig_mun.update_traces(texttemplate='%{y:,.0f}', textposition='outside')
                        fig_mun.update_layout(xaxis_tickangle=-45, xaxis_title="Municipio", yaxis_title="Votos")
                        st.plotly_chart(fig_mun, use_container_width=True)

                    with col2:
                        st.subheader("Top Municipios")
                        top_municipios = votos_municipio.head(10)
                        st.dataframe(
                            top_municipios.rename(columns={
                                'MUNNOMBRE': 'Municipio',
                                'VOTOS': 'Votos'
                            }),
                            hide_index=True,
                            use_container_width=True
                        )
                
                
                # ============ TAB 2: ANÁLISIS POR MUNICIPIO ============
                with tab2:
                    st.header("🏘️ Análisis Comparativo por Municipio")
                    
                    # Votos por municipio y partido
                    votos_mun_partido = filtered_df.groupby(["MUNNOMBRE", "PARNOMBRE"], as_index=False)["VOTOS"].sum()
                    
                    col1, col2 = st.columns([2, 1])
                    
                    with col1:
                        st.subheader("Distribución de Votos por Partido en cada Municipio")
                        fig_mun_partido = px.bar(
                            votos_mun_partido,
                            x="MUNNOMBRE",
                            y="VOTOS",
                            color="PARNOMBRE",
                            title="Votos por Partido y Municipio",
                            barmode="group"
                        )
                        fig_mun_partido.update_layout(xaxis_tickangle=-45, xaxis_title="Municipio", yaxis_title="Votos")
                        st.plotly_chart(fig_mun_partido, use_container_width=True)
                    
                    with col2:
                        st.subheader("Estadísticas por Municipio")
                        stats_municipio = filtered_df.groupby("MUNNOMBRE").agg({
                            'VOTOS': 'sum',
                            'PARNOMBRE': 'nunique',
                            'COMUNOMBRE': 'nunique',
                            'PUESNOMBRE': 'nunique'
                        }).reset_index()
                        
                        stats_municipio.columns = ['Municipio', 'Total Votos', 'Partidos', 'Comunas', 'Puestos']
                        stats_municipio = stats_municipio.sort_values('Total Votos', ascending=False)
                        
                        st.dataframe(stats_municipio, hide_index=True, use_container_width=True)
                    
                    # Heatmap municipio vs partido
                    st.subheader("🔥 Mapa de Calor: Influencia por Municipio")
                    pivot_mun = votos_mun_partido.pivot(index='PARNOMBRE', columns='MUNNOMBRE', values='VOTOS').fillna(0)
                    
                    fig_heat_mun = px.imshow(
                        pivot_mun,
                        labels=dict(x="Municipio", y="Partido", color="Votos"),
                        title="Concentración de Votos por Partido y Municipio",
                        color_continuous_scale="RdYlBu_r",
                        aspect="auto"
                    )
                    st.plotly_chart(fig_heat_mun, use_container_width=True)
                    
                # ============ TAB 3: ANÁLISIS POR COMUNA ============
                with tab3:
                    st.header("🗺️ Análisis Geográfico por Comuna")
                    
                    # Votos por comuna
                    votos_comuna_total = filtered_df.groupby("COMUNOMBRE", as_index=False)["VOTOS"].sum().sort_values("VOTOS", ascending=False)
                    
                    col1, col2 = st.columns([2, 1])
                    
                    with col1:
                        st.subheader("Participación por Comuna")
                        fig3 = px.bar(
                            votos_comuna_total,
                            x="COMUNOMBRE",
                            y="VOTOS",
                            title="Total de Votos por Comuna",
                            color="VOTOS",
                            color_continuous_scale="Blues"
                        )
                        fig3.update_traces(texttemplate='%{y:,.0f}', textposition='outside')
                        fig3.update_layout(xaxis_title="Comuna", yaxis_title="Votos")
                        st.plotly_chart(fig3, use_container_width=True)
                    
                    with col2:
                        st.subheader("Top 5 Comunas")
                        top_comunas = votos_comuna_total.head(5)
                        for idx, row in top_comunas.iterrows():
                            st.metric(
                                label=row['COMUNOMBRE'],
                                value=f"{row['VOTOS']:,.0f}",
                                delta=f"{(row['VOTOS']/votos_comuna_total['VOTOS'].sum()*100):.1f}%"
                            )
                    
                    st.divider()
                    
                    # Distribución por partido en cada comuna
                    st.subheader("Distribución de Votos por Partido y Comuna")
                    votos_comuna_partido = filtered_df.groupby(["COMUNOMBRE", "PARNOMBRE"], as_index=False)["VOTOS"].sum()
                    
                    fig4 = px.bar(
                        votos_comuna_partido,
                        x="COMUNOMBRE",
                        y="VOTOS",
                        color="PARNOMBRE",
                        title="Votos por Partido en cada Comuna",
                        barmode="group"
                    )
                    fig4.update_layout(xaxis_title="Comuna", yaxis_title="Votos", legend_title="Partido")
                    st.plotly_chart(fig4, use_container_width=True)
                    
                    # Heatmap de influencia
                    st.subheader("Mapa de Calor: Influencia por Comuna")
                    pivot_data = votos_comuna_partido.pivot(index='PARNOMBRE', columns='COMUNOMBRE', values='VOTOS').fillna(0)
                    
                    fig5 = px.imshow(
                        pivot_data,
                        labels=dict(x="Comuna", y="Partido", color="Votos"),
                        title="Concentración de Votos por Partido y Comuna",
                        color_continuous_scale="YlOrRd",
                        aspect="auto"
                    )
                    st.plotly_chart(fig5, use_container_width=True)
                
                # ============ TAB 4: INFLUENCIA DE PARTIDOS ============
                with tab4:
                    st.header("🏆 Análisis de Influencia por Partido")
                    
                    # Calcular métricas de influencia
                    partido_stats = []
                    for partido in filtered_df['PARNOMBRE'].unique():
                        df_partido = filtered_df[filtered_df['PARNOMBRE'] == partido]
                        
                        total_votos = df_partido['VOTOS'].sum()
                        comunas_presencia = df_partido['COMUNOMBRE'].nunique()
                        puestos_presencia = df_partido['PUESNOMBRE'].nunique()
                        promedio_por_puesto = df_partido['VOTOS'].mean()
                        
                        # Comuna con más votos
                        comuna_fuerte = df_partido.groupby('COMUNOMBRE')['VOTOS'].sum().idxmax()
                        votos_comuna_fuerte = df_partido.groupby('COMUNOMBRE')['VOTOS'].sum().max()
                        
                        partido_stats.append({
                            'Partido': partido,
                            'Total Votos': total_votos,
                            'Comunas Activas': comunas_presencia,
                            'Puestos Activos': puestos_presencia,
                            'Promedio por Puesto': promedio_por_puesto,
                            'Comuna Más Fuerte': comuna_fuerte,
                            'Votos en Comuna Fuerte': votos_comuna_fuerte,
                            '% en Comuna Fuerte': (votos_comuna_fuerte / total_votos * 100) if total_votos > 0 else 0
                        })
                    
                    stats_df = pd.DataFrame(partido_stats).sort_values('Total Votos', ascending=False)
                    
                    # Mostrar ranking
                    st.subheader("Ranking de Partidos por Influencia")
                    st.dataframe(
                        stats_df.style.format({
                            'Total Votos': '{:,.0f}',
                            'Promedio por Puesto': '{:.1f}',
                            'Votos en Comuna Fuerte': '{:,.0f}',
                            '% en Comuna Fuerte': '{:.1f}%'
                        }),
                        hide_index=True,
                        use_container_width=True
                    )
                    
                    st.divider()
                    
                    # Comparación visual
                    col1, col2 = st.columns(2)
                    
                    with col1:
                        st.subheader("Presencia Territorial")
                        fig6 = px.scatter(
                            stats_df,
                            x='Comunas Activas',
                            y='Total Votos',
                            size='Puestos Activos',
                            color='Partido',
                            hover_data=['Promedio por Puesto'],
                            title='Votos vs Presencia en Comunas'
                        )
                        st.plotly_chart(fig6, use_container_width=True)
                    
                    with col2:
                        st.subheader("Concentración de Votos")
                        fig7 = px.bar(
                            stats_df,
                            x='Partido',
                            y='% en Comuna Fuerte',
                            color='Partido',
                            title='% de Votos en su Comuna Más Fuerte',
                            text='% en Comuna Fuerte'
                        )
                        fig7.update_traces(texttemplate='%{text:.1f}%', textposition='outside')
                        fig7.update_layout(showlegend=False)
                        st.plotly_chart(fig7, use_container_width=True)
                
                # ============ TAB 5: PUESTOS DE VOTACIÓN ============
                with tab5:
                    st.header("🏫 Análisis por Puesto de Votación")
                    
                    # Top puestos con más participación
                    votos_puesto_total = filtered_df.groupby("PUESNOMBRE", as_index=False).agg({
                        'VOTOS': 'sum',
                        'COMUNOMBRE': 'first'
                    }).sort_values("VOTOS", ascending=False)
                    
                    col1, col2 = st.columns([2, 1])
                    
                    with col1:
                        st.subheader("Top 15 Puestos con Mayor Participación")
                        top_puestos = votos_puesto_total.head(15)
                        fig8 = px.bar(
                            top_puestos,
                            y="PUESNOMBRE",
                            x="VOTOS",
                            color="COMUNOMBRE",
                            title="Puestos con Más Votos",
                            orientation='h'
                        )
                        fig8.update_layout(yaxis_title="Puesto", xaxis_title="Votos")
                        st.plotly_chart(fig8, use_container_width=True)
                    
                    with col2:
                        st.subheader("Estadísticas de Puestos")
                        st.metric("Total Puestos", len(votos_puesto_total))
                        st.metric("Promedio Votos/Puesto", f"{votos_puesto_total['VOTOS'].mean():.0f}")
                        st.metric("Máximo en un Puesto", f"{votos_puesto_total['VOTOS'].max():,.0f}")
                        st.metric("Mínimo en un Puesto", f"{votos_puesto_total['VOTOS'].min():,.0f}")
                    
                    st.divider()
                    
                    # Detalle por puesto y partido
                    st.subheader("Distribución de Votos por Partido en Puestos")
                    votos_puesto_partido = filtered_df.groupby(["PUESNOMBRE", "PARNOMBRE", "COMUNOMBRE"], as_index=False)["VOTOS"].sum()
                    
                    # Selector de comuna para detalle
                    comuna_seleccionada = st.selectbox(
                        "Selecciona una comuna para ver detalle:",
                        sorted(filtered_df['COMUNOMBRE'].unique())
                    )
                    
                    df_comuna = votos_puesto_partido[votos_puesto_partido['COMUNOMBRE'] == comuna_seleccionada]
                    
                    if not df_comuna.empty:
                        fig9 = px.bar(
                            df_comuna,
                            x="PUESNOMBRE",
                            y="VOTOS",
                            color="PARNOMBRE",
                            title=f"Votos por Partido en Puestos de {comuna_seleccionada}",
                            barmode="stack"
                        )
                        fig9.update_layout(xaxis_tickangle=-45)
                        st.plotly_chart(fig9, use_container_width=True)
                
                # ============ TAB 6: ANÁLISIS AVANZADO ============
                with tab6:
                    st.header("📈 Análisis Avanzado y Tendencias")
                    
                    col1, col2 = st.columns(2)
                    
                    with col1:
                        st.subheader("Índice de Concentración")
                        st.markdown("""
                        El **Índice de Concentración** mide qué tan distribuidos están los votos de cada partido.
                        - **Bajo (<30%)**: Votos distribuidos uniformemente
                        - **Medio (30-50%)**: Distribución moderada
                        - **Alto (>50%)**: Alta concentración en pocas comunas
                        """)
                        
                        concentracion = []
                        for partido in filtered_df['PARNOMBRE'].unique():
                            df_p = filtered_df[filtered_df['PARNOMBRE'] == partido]
                            votos_comuna = df_p.groupby('COMUNOMBRE')['VOTOS'].sum().sort_values(ascending=False)
                            
                            if len(votos_comuna) > 0:
                                # Porcentaje de votos en top 3 comunas
                                top3_pct = votos_comuna.head(3).sum() / votos_comuna.sum() * 100
                                concentracion.append({
                                    'Partido': partido,
                                    'Índice de Concentración': top3_pct
                                })
                        
                        concentracion_df = pd.DataFrame(concentracion).sort_values('Índice de Concentración', ascending=False)
                        
                        fig10 = px.bar(
                            concentracion_df,
                            x='Partido',
                            y='Índice de Concentración',
                            color='Índice de Concentración',
                            color_continuous_scale='RdYlGn_r',
                            title='Índice de Concentración por Partido (%)'
                        )
                        fig10.add_hline(y=50, line_dash="dash", line_color="red", annotation_text="Alta concentración")
                        fig10.add_hline(y=30, line_dash="dash", line_color="orange", annotation_text="Media concentración")
                        st.plotly_chart(fig10, use_container_width=True)
                    
                    with col2:
                        st.subheader("Eficiencia Electoral")
                        st.markdown("""
                        **Votos por Puesto Activo**: Mide la eficiencia de cada partido
                        para movilizar votantes en los puestos donde tiene presencia.
                        """)
                        
                        eficiencia = stats_df[['Partido', 'Promedio por Puesto']].sort_values('Promedio por Puesto', ascending=False)
                        
                        fig11 = px.bar(
                            eficiencia,
                            x='Partido',
                            y='Promedio por Puesto',
                            color='Promedio por Puesto',
                            color_continuous_scale='Greens',
                            title='Promedio de Votos por Puesto'
                        )
                        st.plotly_chart(fig11, use_container_width=True)
                    
                    st.divider()
                    
                    # Comparativa entre partidos
                    st.subheader("Comparativa Detallada entre Partidos")
                    
                    partidos_comparar = st.multiselect(
                        "Selecciona hasta 3 partidos para comparar:",
                        filtered_df['PARNOMBRE'].unique(),
                        max_selections=3
                    )
                    
                    if len(partidos_comparar) >= 2:
                        df_comparar = filtered_df[filtered_df['PARNOMBRE'].isin(partidos_comparar)]
                        votos_comparar = df_comparar.groupby(['COMUNOMBRE', 'PARNOMBRE'])['VOTOS'].sum().reset_index()
                        
                        fig12 = px.line(
                            votos_comparar,
                            x='COMUNOMBRE',
                            y='VOTOS',
                            color='PARNOMBRE',
                            markers=True,
                            title='Comparación de Rendimiento por Comuna'
                        )
                        fig12.update_layout(xaxis_title="Comuna", yaxis_title="Votos")
                        st.plotly_chart(fig12, use_container_width=True)
                
                # --- TABLA DETALLADA Y DESCARGA ---
                st.divider()
                st.subheader("📋 Tabla Detallada de Resultados")
                
                # Opciones de visualización
                col1, col2 = st.columns(2)
                with col1:
                    agrupar_por = st.selectbox(
                        "Agrupar datos por:",
                        ["Sin agrupar", "Por Comuna", "Por Partido", "Por Puesto"]
                    )
                
                if agrupar_por == "Sin agrupar":
                    tabla_mostrar = filtered_df.sort_values(by="VOTOS", ascending=False)
                elif agrupar_por == "Por Comuna":
                    tabla_mostrar = filtered_df.groupby(['COMUNOMBRE', 'PARNOMBRE'], as_index=False)['VOTOS'].sum().sort_values('VOTOS', ascending=False)
                elif agrupar_por == "Por Partido":
                    tabla_mostrar = filtered_df.groupby(['PARNOMBRE', 'COMUNOMBRE'], as_index=False)['VOTOS'].sum().sort_values('VOTOS', ascending=False)
                else:  # Por Puesto
                    tabla_mostrar = filtered_df.groupby(['PUESNOMBRE', 'COMUNOMBRE', 'PARNOMBRE'], as_index=False)['VOTOS'].sum().sort_values('VOTOS', ascending=False)
                
                st.dataframe(tabla_mostrar, use_container_width=True, height=400)
                
                # Descarga de resultados
                col1, col2, col3 = st.columns(3)
                
                with col1:
                    csv = filtered_df.to_csv(index=False).encode('utf-8')
                    st.download_button(
                        label="💾 Descargar datos filtrados (CSV)",
                        data=csv,
                        file_name="resultados_filtrados.csv",
                        mime="text/csv"
                    )
                
                with col2:
                    # Descargar resumen por partido
                    csv_resumen = stats_df.to_csv(index=False).encode('utf-8')
                    st.download_button(
                        label="📊 Descargar resumen por partido (CSV)",
                        data=csv_resumen,
                        file_name="resumen_partidos.csv",
                        mime="text/csv"
                    )
    
    except Exception as e:
        st.error(f"❌ Error al procesar el archivo: {str(e)}")
        st.info("Por favor verifica que el archivo tenga el formato correcto.")

else:
    st.info("👆 Carga un archivo Excel o CSV para comenzar el análisis.")
    st.markdown("""
    ### Formato esperado del archivo:
    - **PUESNOMBRE**: Nombre del puesto de votación
    - **COMUNOMBRE**: Nombre de la comuna
    - **PARNOMBRE**: Nombre del partido
    - **VOTOS**: Cantidad de votos (numérico)
    
    *Los nombres de las columnas pueden estar en mayúsculas o minúsculas.*
    """)