import streamlit as st
import pandas as pd
from datetime import datetime
from zoneinfo import ZoneInfo
from weasyprint import HTML
import os
import html
import itertools

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
st.caption("DEPLOY CHECK: 2026-03-03  (commit test)")
# =================== FUNCIONES COMUNES ===================

ZONA_HORARIA = ZoneInfo("America/Bogota")

def hoy_colombia():
    """Fecha de hoy en hora de Colombia (el servidor de Streamlit está en UTC)."""
    return datetime.now(ZONA_HORARIA).date()

def cargar_html(path):
    with open(path, "r", encoding="utf-8") as f:
        return f.read()

def llenar_html(template, datos):
    for clave, valor in datos.items():
        template = template.replace(f"{{{{{clave}}}}}", str(valor))
    return template

# ✅ Función para limpiar valores vacíos
def limpiar_valor(valor):
    """Convierte valores None, NaN, o vacíos a 'N/A'"""
    if pd.isna(valor) or valor == "" or valor is None:
        return "N/A"
    return str(valor).strip()

# ✅ Función para truncar texto largo
def truncar_texto(texto, max_chars=20):
    """Trunca texto largo agregando '...' si excede el límite"""
    texto_limpio = limpiar_valor(texto)
    if len(texto_limpio) > max_chars:
        return texto_limpio[:max_chars] + "..."
    return texto_limpio
    
def esc(valor):
    """Escapa texto escrito a mano para que no rompa el HTML del acta."""
    return html.escape(limpiar_valor(valor))

# =================== SIDEBAR ===================

st.sidebar.title("📋 Formularios")
seccion = st.sidebar.selectbox("Selecciona una sección:", [
    "📥 Recepción de equipos",
    "📤 Entrega de equipos"
])

# =================== RECEPCIÓN DE EQUIPOS ===================

if seccion == "📥 Recepción de equipos":
    st.title("📄 Acta de Recepción de Equipos y Accesorios")

    tipo_acta = st.radio(
        "Tipo de acta de recepción:",
        ["Solo Equipo", "Solo Accesorios", "Equipo + Accesorios"]
    )

    # Sección EQUIPO
    df_equipos = None
    equipo_data = None
    serial_equipo = None
    
    if tipo_acta in ["Solo Equipo", "Equipo + Accesorios"]:
        st.subheader("🖥️ Datos del Equipo")
        uploaded_equipos = st.file_uploader(
            "📁 Sube el archivo Excel de equipos", 
            type=["xlsx"], 
            key="equipos_recep_excel"
        )
        
        if uploaded_equipos:
            df_equipos = pd.read_excel(uploaded_equipos)
            st.success(f"✅ Archivo de equipos cargado: {len(df_equipos)} registros")
            serial_equipo = st.text_input("🔍 Número de serie del equipo (Título)")

    # Sección ACCESORIOS
    df_accesorios = None
    accesorios_data = []
    
    if tipo_acta in ["Solo Accesorios", "Equipo + Accesorios"]:
        st.subheader("🔌 Datos de Accesorios")
        uploaded_accesorios = st.file_uploader(
            "📁 Sube el archivo Excel de accesorios", 
            type=["xlsx"], 
            key="accesorios_recep_excel"
        )
        
        if st.session_state.get("tipo_acta_recep") != tipo_acta:
            st.session_state.tipo_acta_recep = tipo_acta
            st.session_state.accesorios_recep_list = [{"titulo": ""}]
        
        if uploaded_accesorios:
            df_accesorios = pd.read_excel(uploaded_accesorios)
            st.success(f"✅ Archivo de accesorios cargado: {len(df_accesorios)} registros")
            
            if 'accesorios_recep_list' not in st.session_state:
                st.session_state.accesorios_recep_list = [{"titulo": ""}]
            
        # Asegurar que la lista de accesorios en sesión sea válida
        if not isinstance(st.session_state.get("accesorios_recep_list", []), list):
            st.session_state.accesorios_recep_list = [{"titulo": ""}]
        else:
            st.session_state.accesorios_recep_list = [
                acc if isinstance(acc, dict) and "titulo" in acc else {"titulo": ""}
                for acc in st.session_state.accesorios_recep_list
            ]

        # Mostrar lista dinámica de accesorios
        for i, acc in enumerate(st.session_state.accesorios_recep_list):
            col1, col2 = st.columns([4, 1])
            with col1:
                st.session_state.accesorios_recep_list[i]["titulo"] = st.text_input(
                    f"🔍 Título del accesorio #{i+1}",
                    value=acc.get("titulo", ""),
                    key=f"acc_recep_{i}"
                )
            with col2:
                if st.button("❌", key=f"remove_recep_{i}"):
                    st.session_state.accesorios_recep_list.pop(i)
                    st.rerun()

        # Botón para agregar más accesorios
        if st.button("➕ Agregar otro accesorio", key="add_recep"):
            st.session_state.accesorios_recep_list.append({"titulo": ""})
            st.rerun()

    # ✅ NUEVO: Motivo de entrega
    st.subheader("📋 Motivo de entrega")
    col1, col2 = st.columns(2)
    with col1:
        motivo_desvinculacion = st.checkbox("Desvinculación", key="recep_desvinculacion")
        motivo_falla_recep = st.checkbox("Cambio por falla o daño", key="recep_falla")
    with col2:
        motivo_renovacion_recep = st.checkbox("Renovación de equipo", key="recep_renovacion")
        motivo_otro_recep = st.checkbox("Otro", key="recep_otro")

    motivo_otro_texto_recep = ""
    if motivo_otro_recep:
        motivo_otro_texto_recep = st.text_input("Especificar otro motivo:", key="otro_motivo_recep")

    # 🔧 Estado del equipo (se diligencia de forma presencial)
    estado_funcional = False
    estado_fallas = False
    estado_danado = False
    estado_fallas_descripcion = ""

    # Datos de las firmas
    st.subheader("✍️ Nombres para las firmas")
    col1, col2 = st.columns(2)
    
    with col1:
        nombre_quien_entrega = st.text_input("Nombre de quien ENTREGA")
    
    with col2:
        nombre_quien_recibe = st.text_input("Nombre de quien RECIBE", value="Jonathan David Santos Arrieta")
        cargo_quien_recibe = st.text_input("Cargo de quien RECIBE", key="cargo_recibe_recepcion")

    # 📅 Fecha de diligenciamiento (por defecto hoy, editable)
    fecha_diligenciamiento = st.date_input(
        "📅 Fecha de diligenciamiento",
        value=hoy_colombia(),
        format="DD/MM/YYYY",
        key="fecha_recepcion",
    )

    # GENERAR PDF
    if st.button("📥 Generar PDF de Recepción"):
        try:
            # Validaciones
            if tipo_acta in ["Solo Equipo", "Equipo + Accesorios"] and df_equipos is None:
                st.error("⚠️ Por favor sube el archivo Excel de equipos.")
                st.stop()
            
            if tipo_acta in ["Solo Accesorios", "Equipo + Accesorios"] and df_accesorios is None:
                st.error("⚠️ Por favor sube el archivo Excel de accesorios.")
                st.stop()

            # Procesar EQUIPO
            if tipo_acta in ["Solo Equipo", "Equipo + Accesorios"] and df_equipos is not None:
                if not serial_equipo or not serial_equipo.strip():
                    st.error("⚠️ Por favor ingresa el número de serie del equipo.")
                    st.stop()
                
                # ✅ Limpiar nombres de columnas
                df_equipos.columns = df_equipos.columns.str.strip()
                
                serial_input = serial_equipo.strip().upper()
                df_equipos["Título"] = df_equipos["Título"].astype(str).str.strip().str.upper()
                equipo = df_equipos[df_equipos["Título"] == serial_input]
                
                if equipo.empty:
                    st.error("⚠️ No se encontró el equipo con ese número de serie.")
                    st.stop()
                
                row = equipo.iloc[0]
                equipo_data = {
                    "n_inventario": limpiar_valor(row["Título"]),
                    "dispositivo": limpiar_valor(row.get("Tipo de activo")),
                    "marca": limpiar_valor(row.get("Fabricante")),
                    "modelo": truncar_texto(row.get("Modelo"), 15),
                    "serial": truncar_texto(row.get("Número de serie"), 18),
                    "memoria": limpiar_valor(row.get("RAM")),
                    "procesador": truncar_texto(row.get("Modelo de procesador"), 20),
                    "almacenamiento": limpiar_valor(row.get("Capacidad"))
                }

            # Procesar ACCESORIOS
            if tipo_acta in ["Solo Accesorios", "Equipo + Accesorios"] and df_accesorios is not None:
                # ✅ Limpiar nombres de columnas
                df_accesorios.columns = df_accesorios.columns.str.strip()
                df_accesorios["Título"] = df_accesorios["Título"].astype(str).str.strip().str.upper()
                
                for acc in st.session_state.accesorios_recep_list:
                    if acc.get("titulo", "").strip():
                        titulo_acc = acc["titulo"].strip().upper()
                        acc_row = df_accesorios[df_accesorios["Título"] == titulo_acc]
                        
                        if not acc_row.empty:
                            row = acc_row.iloc[0]
                            accesorios_data.append({
                                "tipo": limpiar_valor(row.get("Tipo de activo")),
                                "marca": limpiar_valor(row.get("Fabricante")),
                                "modelo": truncar_texto(row.get("Modelo"), 15),
                                "serial": truncar_texto(row.get("Número de serie"), 18),
                                "n_inventario": limpiar_valor(row.get("Título"))
                            })

            # ✅ Construir fila del equipo (solo si existe equipo_data)
            equipo_row = ""
            if equipo_data:
                equipo_row = f"""
                <tr>
                    <td style="width: 13%;">{equipo_data['n_inventario']}</td>
                    <td style="width: 12%;">{equipo_data['dispositivo']}</td>
                    <td style="width: 8%;">{equipo_data['marca']}</td>
                    <td style="width: 15%;">{equipo_data['modelo']}</td>
                    <td style="width: 14%;">{equipo_data['serial']}</td>
                    <td style="width: 11%;">{equipo_data['memoria']}</td>
                    <td style="width: 19%;">{equipo_data['procesador']}</td>
                    <td style="width: 8%;">{equipo_data['almacenamiento']}</td>
                </tr>
                """

            # ✅ Construir filas de accesorios (sin filas vacías extras)
            accesorios_html = ""
            if accesorios_data:
                for acc in accesorios_data:
                    accesorios_html += f"""
                    <tr>
                        <td style="width: 13%;">{acc['n_inventario']}</td>
                        <td style="width: 12%;">{acc['tipo']}</td>
                        <td style="width: 8%;">{acc['marca']}</td>
                        <td style="width: 15%;">{acc['modelo']}</td>
                        <td style="width: 14%;">{acc['serial']}</td>
                        <td style="width: 11%;">N/A</td>
                        <td style="width: 19%;">N/A</td>
                        <td style="width: 8%;">N/A</td>
                    </tr>
                    """
            
            # ✅ Construir checkboxes de motivo
            check_desvinculacion = "checked" if motivo_desvinculacion else ""
            check_renovacion_recep = "checked" if motivo_renovacion_recep else ""
            check_falla_recep = "checked" if motivo_falla_recep else ""
            check_otro_recep = "checked" if motivo_otro_recep else ""

            # ✅ Construir checkboxes de estado
            check_funcional = "checked" if estado_funcional else ""
            check_con_fallas = "checked" if estado_fallas else ""
            check_danado = "checked" if estado_danado else ""

            # Construir datos para el HTML
            datos_pdf = {
                "fecha_actual": fecha_diligenciamiento.strftime("%d/%m/%Y"),
                "equipo_row": equipo_row,
                "accesorios_rows": accesorios_html,
                "nombre_quien_entrega": nombre_quien_entrega,
                "nombre_quien_recibe": nombre_quien_recibe,
                "cargo_quien_recibe": cargo_quien_recibe,
                "check_desvinculacion": check_desvinculacion,
                "check_renovacion": check_renovacion_recep,
                "check_falla": check_falla_recep,
                "check_otro": check_otro_recep,
                "motivo_otro_texto": motivo_otro_texto_recep,
                "check_funcional": check_funcional,
                "check_con_fallas": check_con_fallas,
                "check_danado": check_danado,
                "fallas_descripcion": estado_fallas_descripcion
            }

            html_template = cargar_html(os.path.join(BASE_DIR, "recepcion_v3.html"))
            html_lleno = llenar_html(html_template, datos_pdf)
            pdf_bytes = HTML(string=html_lleno, base_url=BASE_DIR).write_pdf()

            st.success("✅ PDF generado exitosamente.")
            st.download_button(
                label="⬇️ Descargar PDF",
                data=pdf_bytes,
                file_name=f"Acta_Recepcion_{fecha_diligenciamiento.strftime('%Y%m%d')}.pdf",
                mime="application/pdf"
            )

        except Exception as e:
            st.error(f"❌ Error al generar PDF: {str(e)}")

# =================== ENTREGA DE EQUIPOS ===================

elif seccion == "📤 Entrega de equipos":
    st.title("📦 Acta de Entrega de Equipos y Accesorios")

    tipo_acta = st.radio(
        "Tipo de acta de entrega:",
        ["Solo Equipo", "Solo Accesorios", "Equipo + Accesorios"]
    )

    # Origen de la información: Excel (como siempre) o formulario manual
    ORIGEN_EXCEL = "📁 Cargar desde Excel"
    ORIGEN_MANUAL = "✍️ Ingresar manualmente"
    origen_datos = st.radio(
        "Origen de la información:",
        [ORIGEN_EXCEL, ORIGEN_MANUAL],
        horizontal=True,
        key="origen_datos_entrega",
    )
    modo_manual = origen_datos == ORIGEN_MANUAL

    # Valores por defecto del formulario manual (se llenan solo si aplica)
    accesorios_manual = []

    # Sección EQUIPO
    df_equipos = None
    equipo_data = None
    serial_equipo = None
    
    if tipo_acta in ["Solo Equipo", "Equipo + Accesorios"]:
        st.subheader("🖥️ Datos del Equipo")
        if modo_manual:
            st.caption("Los campos con * son obligatorios. Los demás, si se dejan vacíos, salen como N/A.")
            c1, c2 = st.columns(2)
            with c1:
                man_eq_tipo = st.text_input("Tipo de equipo *", placeholder="Ej: Portátil", max_chars=40, key="man_eq_tipo")
                man_eq_marca = st.text_input("Marca", placeholder="Ej: HP", max_chars=20, key="man_eq_marca")
                man_eq_serial = st.text_input("Serial *", max_chars=30, key="man_eq_serial")
                man_eq_memoria = st.text_input("Memoria (RAM)", placeholder="Ej: 16 GB", max_chars=15, key="man_eq_memoria")
                man_eq_inventario = st.text_input("N° de inventario", placeholder="Ej: HT-0397", max_chars=30, key="man_eq_inventario")
            with c2:
                man_eq_modelo = st.text_input("Modelo", placeholder="Ej: 250 G8", max_chars=25, key="man_eq_modelo")
                man_eq_procesador = st.text_input("Procesador", placeholder="Ej: i7-1165G7", max_chars=40, key="man_eq_procesador")
                man_eq_almacenamiento = st.text_input("Almacenamiento", placeholder="Ej: 512 GB", max_chars=15, key="man_eq_almacenamiento")
        else:
            uploaded_equipos = st.file_uploader(
                "📁 Sube el archivo Excel de equipos", 
                type=["xlsx"], 
                key="equipos_entrega_excel"
            )
            
            if uploaded_equipos:
                df_equipos = pd.read_excel(uploaded_equipos)
                st.success(f"✅ Archivo de equipos cargado: {len(df_equipos)} registros")
                serial_equipo = st.text_input("🔍 Número de serie del equipo (Título)")

    # Sección ACCESORIOS
    df_accesorios = None
    accesorios_data = []
    
    if tipo_acta in ["Solo Accesorios", "Equipo + Accesorios"]:
        st.subheader("🔌 Datos de Accesorios")
        if modo_manual:
            st.caption("Agrega uno o varios accesorios. Cada uno necesita al menos el tipo (*); lo demás, si se deja vacío, sale como N/A.")

            # Lista dinámica: cada accesorio tiene un id único para que los
            # campos no se mezclen al agregar o quitar elementos.
            if "acc_manual_ids" not in st.session_state:
                st.session_state.acc_manual_counter = itertools.count(1)
                st.session_state.acc_manual_ids = [next(st.session_state.acc_manual_counter)]

            accesorios_manual.clear()
            for n, acc_id in enumerate(list(st.session_state.acc_manual_ids), start=1):
                with st.container(border=True):
                    top1, top2 = st.columns([6, 1])
                    top1.markdown(f"**Accesorio #{n}**")
                    if top2.button("🗑️", key=f"acc_man_del_{acc_id}", help="Quitar este accesorio"):
                        st.session_state.acc_manual_ids.remove(acc_id)
                        st.rerun()
                    a1, a2, a3 = st.columns(3)
                    tipo_a = a1.text_input("Tipo de accesorio *", placeholder="Ej: Diadema", max_chars=30, key=f"acc_man_tipo_{acc_id}")
                    marca_a = a2.text_input("Marca", placeholder="Ej: Logitech", max_chars=20, key=f"acc_man_marca_{acc_id}")
                    modelo_a = a3.text_input("Modelo", placeholder="Ej: H111", max_chars=25, key=f"acc_man_modelo_{acc_id}")
                    b1, b2 = st.columns(2)
                    serial_a = b1.text_input("Serial", max_chars=25, key=f"acc_man_serial_{acc_id}")
                    inv_a = b2.text_input("N° de inventario", placeholder="Ej: HT-0725", max_chars=20, key=f"acc_man_inv_{acc_id}")
                    accesorios_manual.append({
                        "n": n, "tipo": tipo_a, "marca": marca_a, "modelo": modelo_a,
                        "serial": serial_a, "n_inventario": inv_a,
                    })

            if st.button("➕ Agregar otro accesorio", key="add_acc_manual"):
                st.session_state.acc_manual_ids.append(next(st.session_state.acc_manual_counter))
                st.rerun()
        else:
            uploaded_accesorios = st.file_uploader(
                "📁 Sube el archivo Excel de accesorios", 
                type=["xlsx"], 
                key="accesorios_entrega_excel"
            )
        
            # Validar cambio de tipo de acta
            if st.session_state.get("tipo_acta_entrega") != tipo_acta:
                st.session_state.tipo_acta_entrega = tipo_acta
                st.session_state.accesorios_entrega = [{"titulo": ""}]
        
            if uploaded_accesorios:
                df_accesorios = pd.read_excel(uploaded_accesorios)
                st.success(f"✅ Archivo de accesorios cargado: {len(df_accesorios)} registros")
        
            # Inicializar lista si no existe
            if 'accesorios_entrega' not in st.session_state:
                st.session_state.accesorios_entrega = [{"titulo": ""}]
        
            # Asegurar que la lista sea válida
            if not isinstance(st.session_state.get("accesorios_entrega", []), list):
                st.session_state.accesorios_entrega = [{"titulo": ""}]
            else:
                st.session_state.accesorios_entrega = [
                    acc if isinstance(acc, dict) and "titulo" in acc else {"titulo": ""}
                    for acc in st.session_state.accesorios_entrega
                ]
        
            # Mostrar lista dinámica de accesorios
            for i, acc in enumerate(st.session_state.accesorios_entrega):
                col1, col2 = st.columns([4, 1])
                with col1:
                    st.session_state.accesorios_entrega[i]["titulo"] = st.text_input(
                        f"🔍 Título del accesorio #{i+1}",
                        value=acc.get("titulo", ""),
                        key=f"acc_entrega_{i}"
                    )
                with col2:
                    if st.button("❌", key=f"remove_entrega_{i}"):
                        st.session_state.accesorios_entrega.pop(i)
                        st.rerun()
        
            # Botón para agregar más accesorios
            if st.button("➕ Agregar otro accesorio", key="add_entrega"):
                st.session_state.accesorios_entrega.append({"titulo": ""})
                st.rerun()

    # Motivo de entrega
    st.subheader("📋 Motivo de entrega")
    col1, col2 = st.columns(2)
    with col1:
        motivo_vinculacion = st.checkbox("Nueva vinculación")
        motivo_falla = st.checkbox("Cambio por falla o daño")
    with col2:
        motivo_renovacion = st.checkbox("Renovación de equipo")
        motivo_otro = st.checkbox("Otro")

    motivo_otro_texto = ""
    if motivo_otro:
        motivo_otro_texto = st.text_input("Especificar otro motivo:", key="otro_motivo_entrega")

    # Datos de las firmas
    st.subheader("✍️ Nombres para las firmas")
    col1, col2 = st.columns(2)
    
    with col1:
        nombre_quien_recibe = st.text_input("Nombre de quien RECIBE")
    
    with col2:
        nombre_quien_entrega = st.text_input("Nombre de quien ENTREGA", value="Jonathan David Santos Arrieta")
        cargo_quien_entrega = st.text_input("Cargo de quien ENTREGA", value="Coordinador de Infraestructura TI", key="cargo_entrega_entrega")

    # 🏢 Empresa a la que pertenecen el equipo y los accesorios
    empresa_propietaria = st.radio(
        "🏢 El equipo y los accesorios pertenecen a:",
        ["HORBATH TECHNOLOGIES SAS", "GASES DEL CARIBE"],
        index=0,
        horizontal=True,
        key="empresa_propietaria_entrega",
    )

    # 📅 Fecha de diligenciamiento (por defecto hoy, editable)
    fecha_diligenciamiento = st.date_input(
        "📅 Fecha de diligenciamiento",
        value=hoy_colombia(),
        format="DD/MM/YYYY",
        key="fecha_entrega",
    )

    # GENERAR PDF
    if st.button("📤 Generar PDF de Entrega"):
        try:
            # Validaciones
            if not modo_manual and tipo_acta in ["Solo Equipo", "Equipo + Accesorios"] and df_equipos is None:
                st.error("⚠️ Por favor sube el archivo Excel de equipos.")
                st.stop()
            
            if not modo_manual and tipo_acta in ["Solo Accesorios", "Equipo + Accesorios"] and df_accesorios is None:
                st.error("⚠️ Por favor sube el archivo Excel de accesorios.")
                st.stop()

            # Procesar EQUIPO ingresado manualmente
            if modo_manual and tipo_acta in ["Solo Equipo", "Equipo + Accesorios"]:
                if not man_eq_tipo.strip() or not man_eq_serial.strip():
                    st.error("⚠️ Completa los campos obligatorios del equipo: Tipo de equipo y Serial.")
                    st.stop()

                marca_modelo_manual = " ".join(
                    v.strip() for v in (man_eq_marca, man_eq_modelo) if v.strip()
                )
                equipo_data = {
                    "tipo_equipo": esc(man_eq_tipo),
                    "marca_modelo": esc(marca_modelo_manual),
                    "serial": esc(man_eq_serial),
                    "procesador": esc(man_eq_procesador),
                    "memoria": esc(man_eq_memoria),
                    "almacenamiento": esc(man_eq_almacenamiento),
                    "inventario": esc(man_eq_inventario),
                }

            # Procesar ACCESORIOS ingresados manualmente
            if modo_manual and tipo_acta in ["Solo Accesorios", "Equipo + Accesorios"]:
                for acc in accesorios_manual:
                    campos = [acc["tipo"], acc["marca"], acc["modelo"], acc["serial"], acc["n_inventario"]]
                    if not any(c.strip() for c in campos):
                        continue  # accesorio vacío: se ignora
                    if not acc["tipo"].strip():
                        st.error(f"⚠️ El accesorio #{acc['n']} tiene datos pero le falta el tipo de accesorio.")
                        st.stop()
                    accesorios_data.append({
                        "tipo": esc(acc["tipo"]),
                        "marca": esc(acc["marca"]),
                        "modelo": esc(acc["modelo"]),
                        "serial": esc(acc["serial"]),
                        "n_inventario": esc(acc["n_inventario"]),
                    })
                if not accesorios_data:
                    st.error("⚠️ Agrega al menos un accesorio (con su tipo).")
                    st.stop()

            # Procesar EQUIPO
            if tipo_acta in ["Solo Equipo", "Equipo + Accesorios"] and df_equipos is not None:
                if not serial_equipo or not serial_equipo.strip():
                    st.error("⚠️ Por favor ingresa el número de serie del equipo.")
                    st.stop()
                
                # ✅ Limpiar nombres de columnas (elimina espacios extra)
                df_equipos.columns = df_equipos.columns.str.strip()
                
                serial_input = serial_equipo.strip().upper()
                df_equipos["Título"] = df_equipos["Título"].astype(str).str.strip().str.upper()
                equipo = df_equipos[df_equipos["Título"] == serial_input]
                
                if equipo.empty:
                    st.error("⚠️ No se encontró el equipo con ese número de serie.")
                    st.stop()
                
                row = equipo.iloc[0]
                fabricante = limpiar_valor(row.get("Fabricante"))
                modelo = limpiar_valor(row.get("Modelo"))
                
                # Concatenar marca y modelo, manejando N/A
                if fabricante == "N/A" and modelo == "N/A":
                    marca_modelo = "N/A"
                elif fabricante == "N/A":
                    marca_modelo = modelo
                elif modelo == "N/A":
                    marca_modelo = fabricante
                else:
                    marca_modelo = f"{fabricante} {modelo}"
                
                equipo_data = {
                    "tipo_equipo": limpiar_valor(row.get("Tipo de activo")),
                    "marca_modelo": truncar_texto(marca_modelo, 25),
                    "serial": truncar_texto(row.get("Número de serie"), 18),
                    "procesador": truncar_texto(row.get("Modelo de procesador"), 20),
                    "memoria": limpiar_valor(row.get("RAM")),
                    "almacenamiento": limpiar_valor(row.get("Capacidad")),
                    "inventario": limpiar_valor(row["Título"])
                }

            # Procesar ACCESORIOS
            if tipo_acta in ["Solo Accesorios", "Equipo + Accesorios"] and df_accesorios is not None:
                # ✅ Limpiar nombres de columnas
                df_accesorios.columns = df_accesorios.columns.str.strip()
                df_accesorios["Título"] = df_accesorios["Título"].astype(str).str.strip().str.upper()
                
                for acc in st.session_state.get("accesorios_entrega", []):
                    if acc.get("titulo", "").strip():
                        titulo_acc = acc["titulo"].strip().upper()
                        acc_row = df_accesorios[df_accesorios["Título"] == titulo_acc]
                        
                        if not acc_row.empty:
                            row = acc_row.iloc[0]
                            accesorios_data.append({
                                "tipo": limpiar_valor(row.get("Tipo de activo")),
                                "marca": limpiar_valor(row.get("Fabricante")),
                                "modelo": truncar_texto(row.get("Modelo"), 15),
                                "serial": truncar_texto(row.get("Número de serie"), 18),
                                "n_inventario": limpiar_valor(row.get("Título"))
                            })

            # ✅ Construir filas de accesorios dinámicas
            accesorios_html = ""
            if accesorios_data:
                for acc in accesorios_data:
                    accesorios_html += f"""
                    <tr>
                        <td>{acc['tipo']}</td>
                        <td>{acc['marca']}</td>
                        <td>{acc['modelo']}</td>
                        <td>{acc['serial']}</td>
                        <td>{acc['n_inventario']}</td>
                    </tr>
                    """
            else:
                accesorios_html = '<tr><td colspan="5" style="text-align: center; font-style: italic; color: #666;">N/A</td></tr>'

            # Construir checkboxes
            check_vinculacion = "checked" if motivo_vinculacion else ""
            check_renovacion = "checked" if motivo_renovacion else ""
            check_falla = "checked" if motivo_falla else ""
            check_otro = "checked" if motivo_otro else ""

            # Construir datos PDF
            datos_pdf = {
                "fecha_actual": fecha_diligenciamiento.strftime("%d/%m/%Y"),
                "empresa_propietaria": empresa_propietaria,
                "accesorios_rows": accesorios_html,
                "nombre_quien_recibe": nombre_quien_recibe,
                "nombre_quien_entrega": nombre_quien_entrega,
                "cargo_quien_entrega": cargo_quien_entrega,
                "check_vinculacion": check_vinculacion,
                "check_renovacion": check_renovacion,
                "check_falla": check_falla,
                "check_otro": check_otro,
                "motivo_otro_texto": motivo_otro_texto
            }

            if equipo_data:
                datos_pdf.update(equipo_data)
            else:
                datos_pdf.update({
                    "tipo_equipo": "N/A",
                    "marca_modelo": "N/A",
                    "serial": "N/A",
                    "procesador": "N/A",
                    "memoria": "N/A",
                    "almacenamiento": "N/A",
                    "inventario": "N/A"
                })

            html_template = cargar_html(os.path.join(BASE_DIR, "entrega_v3.html"))
            html_lleno = llenar_html(html_template, datos_pdf)
            pdf_bytes = HTML(string=html_lleno, base_url=BASE_DIR).write_pdf()

            st.success("✅ PDF generado exitosamente.")
            st.download_button(
                label="⬇️ Descargar PDF",
                data=pdf_bytes,
                file_name=f"Acta_Entrega_{fecha_diligenciamiento.strftime('%Y%m%d')}.pdf",
                mime="application/pdf"
            )

        except Exception as e:
            st.error(f"❌ Error al generar PDF: {str(e)}")
