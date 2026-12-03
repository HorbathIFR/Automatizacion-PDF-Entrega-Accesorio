import streamlit as st
import pandas as pd
from datetime import datetime
from zoneinfo import ZoneInfo
from weasyprint import HTML
import os
import html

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

def esc_libre(valor):
    """Texto libre escrito a mano: se escapa y, si está vacío, se queda vacío (no 'N/A')."""
    return html.escape((valor or "").strip())

EQUIPO_NA = {
    "tipo_equipo": "N/A", "marca_modelo": "N/A", "serial": "N/A", "procesador": "N/A",
    "memoria": "N/A", "almacenamiento": "N/A", "inventario": "N/A",
}

def bloque_equipo(d):
    """HTML de una ficha de equipo (2.1). Con los mismos datos produce el mismo bloque de siempre."""
    descripcion = ""
    if d.get("descripcion"):
        descripcion = f"""    <div style="margin: 10px 0;">
      <strong style="display: inline-block; width: 130px; vertical-align: top;">Descripción:</strong> 
      <span style="border-bottom: 1px solid black; display: inline-block; width: 445px; font-weight: 700;">{d['descripcion']}</span>
    </div>
"""
    return f"""  <div style="margin-left: 15px; font-size: 10.5pt;">
    <div style="margin: 10px 0;">
      <strong style="display: inline-block; width: 130px;">Tipo de equipo:</strong> 
      <span style="border-bottom: 1px solid black; display: inline-block; width: 445px; font-weight: 700;">{d['tipo_equipo']}</span>
    </div>
    <div style="margin: 10px 0;">
      <strong style="display: inline-block; width: 130px;">Marca y modelo:</strong> 
      <span style="border-bottom: 1px solid black; display: inline-block; width: 445px; font-weight: 700;">{d['marca_modelo']}</span>
    </div>
    <div style="margin: 10px 0;">
      <strong style="display: inline-block; width: 130px;">Serial:</strong> 
      <span style="border-bottom: 1px solid black; display: inline-block; width: 445px; font-weight: 700;">{d['serial']}</span>
    </div>
    <div style="margin: 10px 0;">
      <strong style="display: inline-block; width: 130px;">Procesador:</strong> 
      <span style="border-bottom: 1px solid black; display: inline-block; width: 445px; font-weight: 700;">{d['procesador']}</span>
    </div>
    <div style="margin: 10px 0;">
      <strong style="display: inline-block; width: 130px;">Memoria:</strong> 
      <span style="border-bottom: 1px solid black; display: inline-block; width: 145px; font-weight: 700;">{d['memoria']}</span>
      <strong style="display: inline-block; width: 150px; margin-left: 10px;">Almacenamiento:</strong> 
      <span style="border-bottom: 1px solid black; display: inline-block; width: 145px; font-weight: 700;">{d['almacenamiento']}</span>
    </div>
    <div style="margin: 10px 0;">
      <strong style="display: inline-block; width: 130px;">N° de inventario:</strong> 
      <span style="border-bottom: 1px solid black; display: inline-block; width: 445px; font-weight: 700;">{d['inventario']}</span>
    </div>
{descripcion}  </div>
"""

def equipos_a_html(equipos):
    """Devuelve (título de la sección 2.1, HTML). Con un solo equipo queda como siempre."""
    if len(equipos) == 1:
        return "2.1 Equipo entregado", bloque_equipo(equipos[0])
    partes = []
    for n, d in enumerate(equipos, start=1):
        partes.append(
            '<div style="break-inside: avoid;">'
            f'<div style="margin-left: 15px; margin-top: 10px; font-weight: 700; font-size: 10.5pt;">Equipo {n}</div>'
            f'{bloque_equipo(d)}</div>'
        )
    return "2.1 Equipos entregados", "\n".join(partes)

# Columnas del Excel donde viene el responsable del equipo (se comparan sin mayúsculas ni espacios)
COLUMNAS_RESPONSABLE = ["propietario actual", "propietario", "asignado a", "responsable", "usuario", "empleado"]
# Si "Propietario actual" dice la empresa, el equipo está en bodega: no hay un empleado asignado
PROPIETARIOS_EMPRESA = {"horbath technologies", "horbath technologies sas", "gases del caribe"}

def buscar_responsable(df, titulo):
    """Busca en el Excel quién tiene asignado el equipo o accesorio con ese Título.

    Devuelve:
      None  -> no se pudo buscar (sin archivo, sin título, título no encontrado o sin columna)
      ""    -> se encontró, pero no hay empleado asignado (empresa o vacío)
      texto -> nombre del empleado, con los espacios normalizados
    """
    if df is None or not titulo or not str(titulo).strip():
        return None
    columnas = {str(c).strip().lower(): c for c in df.columns}
    col_titulo = columnas.get("título") or columnas.get("titulo")
    col_resp = next((columnas[n] for n in COLUMNAS_RESPONSABLE if n in columnas), None)
    if col_titulo is None or col_resp is None:
        return None
    coincide = df[col_titulo].astype(str).str.strip().str.upper() == str(titulo).strip().upper()
    if not coincide.any():
        return None
    valor = df.loc[coincide, col_resp].iloc[0]
    if pd.isna(valor):
        return ""
    nombre = " ".join(str(valor).split())
    return "" if nombre.lower() in PROPIETARIOS_EMPRESA else nombre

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
    
    # Autocompletar quién entrega con el responsable registrado en el Excel
    sugerido = None
    aviso_responsable = ""
    if tipo_acta in ["Solo Equipo", "Equipo + Accesorios"]:
        clave_busqueda = (tipo_acta, (serial_equipo or "").strip().upper())
        sugerido = buscar_responsable(df_equipos, serial_equipo)
    else:
        titulos_acc = [a.get("titulo", "").strip().upper()
                       for a in st.session_state.get("accesorios_recep_list", [])
                       if a.get("titulo", "").strip()]
        clave_busqueda = (tipo_acta, tuple(titulos_acc))
        encontrados = [buscar_responsable(df_accesorios, x) for x in titulos_acc]
        nombres = {n for n in encontrados if n}
        if len(nombres) == 1:
            sugerido = nombres.pop()
        elif len(nombres) > 1:
            aviso_responsable = "ℹ️ Los accesorios figuran con distintos responsables en el Excel. Escribe el nombre manualmente."
        elif encontrados and all(n is not None for n in encontrados):
            sugerido = ""

    KEY_ENTREGA = "nombre_quien_entrega_recep"
    estado_nuevo = (clave_busqueda, sugerido)
    if st.session_state.get("_resp_estado_recep") != estado_nuevo or (sugerido and KEY_ENTREGA not in st.session_state):
        st.session_state["_resp_estado_recep"] = estado_nuevo
        previo = st.session_state.get("_resp_autocompletado_recep", "")
        if sugerido:
            st.session_state[KEY_ENTREGA] = sugerido
            st.session_state["_resp_autocompletado_recep"] = sugerido
        elif previo and st.session_state.get(KEY_ENTREGA, "") == previo:
            # el nombre venía de un autocompletado anterior (no lo escribió la persona): se limpia
            st.session_state[KEY_ENTREGA] = ""
            st.session_state["_resp_autocompletado_recep"] = ""

    with col1:
        nombre_quien_entrega = st.text_input("Nombre de quien ENTREGA", key=KEY_ENTREGA)
        if sugerido:
            st.caption("✅ Nombre tomado del Excel (columna «Propietario actual»). Puedes editarlo.")
        elif sugerido == "":
            st.caption("ℹ️ En el Excel no figura un empleado asignado (aparece a nombre de la empresa o sin propietario). Escribe el nombre manualmente.")
        elif aviso_responsable:
            st.caption(aviso_responsable)
    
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
    equipos_manual = []
    accesorios_manual = []
    emp = {"nombre": "", "cc": "", "cargo": "", "proceso": "", "correo": "", "direccion": ""}
    observaciones_manual = ""

    if modo_manual:
        # Opcional: normalmente estos datos los llena a mano la persona que recibe el acta
        llenar_empleado = st.checkbox(
            "👤 Diligenciar también los datos del empleado que recibe (opcional)",
            key="llenar_empleado_manual",
            help="Si no lo marcas, esas líneas salen en blanco en el acta para llenarlas a mano.",
        )
        if llenar_empleado:
            e1, e2 = st.columns(2)
            emp["nombre"] = e1.text_input("Nombre completo", max_chars=55, key="emp_nombre_manual")
            emp["cc"] = e2.text_input("Cédula (CC)", max_chars=18, key="emp_cc_manual")
            emp["cargo"] = e1.text_input("Cargo", max_chars=55, key="emp_cargo_manual")
            emp["proceso"] = e2.text_input("Proceso", max_chars=55, key="emp_proceso_manual")
            emp["correo"] = e1.text_input("Correo corporativo", max_chars=55, key="emp_correo_manual")
            emp["direccion"] = e2.text_input("Dirección de residencia", max_chars=55, key="emp_direccion_manual")

    # Sección EQUIPO
    df_equipos = None
    equipo_data = None
    serial_equipo = None
    
    if tipo_acta in ["Solo Equipo", "Equipo + Accesorios"]:
        st.subheader("🖥️ Datos del Equipo")
        if modo_manual:
            st.caption("Cada equipo necesita al menos el tipo (\\*) y el serial (\\*). Lo demás, si se deja vacío, sale como N/A.")

            # Lista dinámica: cada equipo tiene un id único para que los campos
            # no se mezclen al agregar o quitar elementos.
            if "eq_manual_ids" not in st.session_state:
                st.session_state.eq_manual_ids = [1]
                st.session_state.eq_manual_next = 2

            if not st.session_state.eq_manual_ids:
                st.info("No hay equipos en el acta. Usa «➕ Agregar otro equipo» o cambia el tipo de acta.")

            for n, eq_id in enumerate(list(st.session_state.eq_manual_ids), start=1):
                with st.container(border=True):
                    top1, top2 = st.columns([6, 1])
                    top1.markdown(f"**Equipo #{n}**")
                    if top2.button("🗑️", key=f"eq_man_del_{eq_id}", help="Quitar este equipo"):
                        st.session_state.eq_manual_ids.remove(eq_id)
                        st.rerun()
                    c1, c2, c3 = st.columns(3)
                    tipo_e = c1.text_input("Tipo de equipo / nombre *", placeholder="Ej: Portátil", max_chars=40, key=f"eq_man_tipo_{eq_id}")
                    marca_e = c2.text_input("Marca", placeholder="Ej: HP", max_chars=20, key=f"eq_man_marca_{eq_id}")
                    modelo_e = c3.text_input("Modelo", placeholder="Ej: 250 G8", max_chars=25, key=f"eq_man_modelo_{eq_id}")
                    d1, d2 = st.columns(2)
                    serial_e = d1.text_input("Serial *", max_chars=30, key=f"eq_man_serial_{eq_id}")
                    inv_e = d2.text_input("N° de inventario", placeholder="Ej: HT-0397", max_chars=30, key=f"eq_man_inv_{eq_id}")
                    f1, f2, f3 = st.columns(3)
                    proc_e = f1.text_input("Procesador", placeholder="Ej: i7-1165G7", max_chars=40, key=f"eq_man_proc_{eq_id}")
                    mem_e = f2.text_input("Memoria (RAM)", placeholder="Ej: 16 GB", max_chars=15, key=f"eq_man_mem_{eq_id}")
                    alm_e = f3.text_input("Almacenamiento", placeholder="Ej: 512 GB", max_chars=15, key=f"eq_man_alm_{eq_id}")
                    desc_e = st.text_input("Descripción (opcional)", placeholder="Ej: Incluye cargador y maletín", max_chars=80, key=f"eq_man_desc_{eq_id}")
                    equipos_manual.append({
                        "n": n, "tipo": tipo_e, "marca": marca_e, "modelo": modelo_e, "serial": serial_e,
                        "inventario": inv_e, "procesador": proc_e, "memoria": mem_e,
                        "almacenamiento": alm_e, "descripcion": desc_e,
                    })

            if st.button("➕ Agregar otro equipo", key="add_eq_manual"):
                st.session_state.eq_manual_ids.append(st.session_state.eq_manual_next)
                st.session_state.eq_manual_next += 1
                st.rerun()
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
            st.caption("Cada accesorio necesita al menos el tipo (\\*). Lo demás, si se deja vacío, sale como N/A.")

            if "acc_manual_ids" not in st.session_state:
                st.session_state.acc_manual_ids = [1]
                st.session_state.acc_manual_next = 2

            if not st.session_state.acc_manual_ids:
                st.info("No hay accesorios en el acta. Usa «➕ Agregar otro accesorio» o cambia el tipo de acta.")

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
                    b1, b2, b3 = st.columns(3)
                    serial_a = b1.text_input("Serial", max_chars=25, key=f"acc_man_serial_{acc_id}")
                    inv_a = b2.text_input("N° de inventario", placeholder="Ej: HT-0725", max_chars=20, key=f"acc_man_inv_{acc_id}")
                    cant_a = b3.number_input("Cantidad", min_value=1, max_value=99, value=1, step=1, key=f"acc_man_cant_{acc_id}")
                    accesorios_manual.append({
                        "n": n, "tipo": tipo_a, "marca": marca_a, "modelo": modelo_a,
                        "serial": serial_a, "n_inventario": inv_a, "cantidad": int(cant_a),
                    })

            if st.button("➕ Agregar otro accesorio", key="add_acc_manual"):
                st.session_state.acc_manual_ids.append(st.session_state.acc_manual_next)
                st.session_state.acc_manual_next += 1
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

    if modo_manual:
        st.subheader("📝 Observaciones")
        observaciones_manual = st.text_area(
            "Observaciones del acta (opcional)",
            max_chars=500,
            key="observaciones_manual",
            help="Si lo dejas vacío, el acta no muestra la sección de observaciones.",
        )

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

            # Procesar EQUIPOS ingresados manualmente
            equipos_lista = []
            if modo_manual and tipo_acta in ["Solo Equipo", "Equipo + Accesorios"]:
                for eq in equipos_manual:
                    campos = [eq["tipo"], eq["marca"], eq["modelo"], eq["serial"], eq["inventario"],
                              eq["procesador"], eq["memoria"], eq["almacenamiento"], eq["descripcion"]]
                    if not any(c.strip() for c in campos):
                        continue  # equipo vacío: se ignora
                    if not eq["tipo"].strip() or not eq["serial"].strip():
                        st.error(f"⚠️ El equipo #{eq['n']} necesita al menos el Tipo de equipo y el Serial.")
                        st.stop()
                    marca_modelo_manual = " ".join(v.strip() for v in (eq["marca"], eq["modelo"]) if v.strip())
                    equipos_lista.append({
                        "tipo_equipo": esc(eq["tipo"]),
                        "marca_modelo": esc(marca_modelo_manual),
                        "serial": esc(eq["serial"]),
                        "procesador": esc(eq["procesador"]),
                        "memoria": esc(eq["memoria"]),
                        "almacenamiento": esc(eq["almacenamiento"]),
                        "inventario": esc(eq["inventario"]),
                        "descripcion": esc_libre(eq["descripcion"]),
                    })
                if not equipos_lista:
                    st.error("⚠️ Agrega al menos un equipo (con tipo y serial).")
                    st.stop()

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
                        "cantidad": acc["cantidad"],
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
                        <td>{acc['n_inventario']}</td>{f"<td>{acc['cantidad']}</td>" if 'cantidad' in acc else ""}
                    </tr>
                    """
            else:
                accesorios_html = f'<tr><td colspan="{6 if modo_manual else 5}" style="text-align: center; font-style: italic; color: #666;">N/A</td></tr>'

            # Construir checkboxes
            check_vinculacion = "checked" if motivo_vinculacion else ""
            check_renovacion = "checked" if motivo_renovacion else ""
            check_falla = "checked" if motivo_falla else ""
            check_otro = "checked" if motivo_otro else ""

            # Equipos: Excel -> el equipo encontrado; manual -> la lista; sin equipo -> N/A
            if not equipos_lista:
                equipos_lista = [equipo_data] if equipo_data else [dict(EQUIPO_NA)]
            titulo_equipos, equipos_html = equipos_a_html(equipos_lista)

            # Observaciones (solo aparecen si se diligencian, en modo manual)
            observaciones_html = ""
            if modo_manual and observaciones_manual.strip():
                texto_obs = esc_libre(observaciones_manual).replace("\n", "<br>")
                observaciones_html = (
                    '<div style="font-size: 10.5pt; margin: 12px 0 4px 0;">'
                    f'<strong>Observaciones:</strong> {texto_obs}</div>'
                )

            # La firma de quien recibe toma el nombre del empleado si no se escribió otro
            nombre_recibe_pdf = nombre_quien_recibe if nombre_quien_recibe.strip() else esc_libre(emp["nombre"])

            # Construir datos PDF
            datos_pdf = {
                "fecha_actual": fecha_diligenciamiento.strftime("%d/%m/%Y"),
                "empresa_propietaria": empresa_propietaria,
                "titulo_equipos": titulo_equipos,
                "equipos_html": equipos_html,
                "accesorios_rows": accesorios_html,
                "accesorios_th_extra": '<th style="width: 9%;">Cant.</th>' if modo_manual else "",
                "observaciones_html": observaciones_html,
                "emp_nombre": esc_libre(emp["nombre"]),
                "emp_cc": esc_libre(emp["cc"]),
                "emp_cargo": esc_libre(emp["cargo"]),
                "emp_proceso": esc_libre(emp["proceso"]),
                "emp_correo": esc_libre(emp["correo"]),
                "emp_direccion": esc_libre(emp["direccion"]),
                # con la dirección escrita, el párrafo va alineado a la izquierda para que no se estire
                "direccion_p_attr": ' style="text-align: left;"' if emp["direccion"].strip() else "",
                "nombre_quien_recibe": nombre_recibe_pdf,
                "nombre_quien_entrega": nombre_quien_entrega,
                "cargo_quien_entrega": cargo_quien_entrega,
                "check_vinculacion": check_vinculacion,
                "check_renovacion": check_renovacion,
                "check_falla": check_falla,
                "check_otro": check_otro,
                "motivo_otro_texto": motivo_otro_texto
            }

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
