from __future__ import annotations

import io
import re
import unicodedata
from datetime import date, timedelta

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Reporte Semanal de Asistencias",
    page_icon="📊",
    layout="centered",
)

DIAS_SEMANA = [
    "Domingo",
    "Lunes",
    "Martes",
    "Miércoles",
    "Jueves",
    "Viernes",
    "Sábado",
]

MESES_ES = {
    1: "enero",
    2: "febrero",
    3: "marzo",
    4: "abril",
    5: "mayo",
    6: "junio",
    7: "julio",
    8: "agosto",
    9: "septiembre",
    10: "octubre",
    11: "noviembre",
    12: "diciembre",
}

# Días laborales por defecto para departamentos no listados abajo
DIAS_LABORALES_DEFAULT = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes"]

# Diccionario de departamentos: asigna cualquier combinación de días laborales.
# Los días que no estén en la lista se consideran DESCANSO (no importa mayúsculas ni acentos).
DIAS_LABORALES_POR_DEPARTAMENTO = {
    "CDMX INGENIERIA": ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes"],
    "GDL INGENIERIA": ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes"],
    # Ejemplos con combinaciones personalizadas (días alternos / fines de semana):
    "SOPORTE TECNICO": ["Lunes", "Miércoles", "Viernes", "Sábado"],
    "GUARDIAS FIN DE SEMANA": ["Viernes", "Sábado", "Domingo"],
    "OPERACIONES 24X7": [
        "Domingo",
        "Lunes",
        "Martes",
        "Miércoles",
        "Jueves",
        "Viernes",
        "Sábado",
    ],
}


def normalizar_clave(texto: str) -> str:
    """Elimina acentos, espacios extra y pasa a minúsculas para comparaciones seguras."""
    texto = re.sub(r"\s+", " ", str(texto)).strip().lower()
    return "".join(
        c
        for c in unicodedata.normalize("NFD", texto)
        if unicodedata.category(c) != "Mn"
    )


def limpiar_texto(valor) -> str:
    if pd.isna(valor):
        return ""
    return re.sub(r"\s+", " ", str(valor)).strip()


def decodificar_csv(contenido_bytes: bytes) -> str:
    """Decodifica UTF-8 con BOM y usa latin-1 como respaldo."""
    try:
        return contenido_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        return contenido_bytes.decode("latin-1")


def encontrar_fila_encabezado(texto_csv: str) -> int:
    """Detecta automáticamente la línea de encabezados del CSV de Hik-Connect."""
    for idx, linea in enumerate(texto_csv.splitlines()):
        if "Nombre" in linea and "Apellido" in linea and "Fecha" in linea:
            return idx
    raise ValueError("No se encontró la fila de encabezados en el CSV.")


def obtener_dias_laborales(departamento: str) -> set[str]:
    """Devuelve el conjunto normalizado de días laborales del departamento."""
    mapa_norm = {
        normalizar_clave(depto): {normalizar_clave(d) for d in dias}
        for depto, dias in DIAS_LABORALES_POR_DEPARTAMENTO.items()
    }
    clave = normalizar_clave(departamento)
    if clave in mapa_norm:
        return mapa_norm[clave]
    return {normalizar_clave(d) for d in DIAS_LABORALES_DEFAULT}


def calcular_meta_minutos(inicio_str: str, fin_str: str) -> int | None:
    """
    Determina la meta diaria en minutos según el horario del empleado:
    - Horario > 9 horas  -> meta de 9 horas (540 min).
    - Horario <= 9 horas -> meta igual a la diferencia del horario (ej. 5h, 6h, 9h).
    """
    m_ini = re.match(r"^(\d{2}):(\d{2})$", inicio_str)
    m_fin = re.match(r"^(\d{2}):(\d{2})$", fin_str)
    if not m_ini or not m_fin:
        return None

    ini_min = int(m_ini.group(1)) * 60 + int(m_ini.group(2))
    fin_min = int(m_fin.group(1)) * 60 + int(m_fin.group(2))

    # Maneja horarios que cruzan medianoche (ej. 04:00 - 03:59 = 23h 59m)
    if fin_min <= ini_min:
        duracion = (24 * 60 - ini_min) + fin_min
    else:
        duracion = fin_min - ini_min

    return 540 if duracion > 540 else duracion


def extraer_hora(valor: str) -> str:
    texto = limpiar_texto(valor)
    if not texto or texto in {"--", "-"}:
        return "--"
    match = re.search(r"(\d{2}:\d{2})", texto)
    return match.group(1) if match else texto


def analizar_registro_dia(row: pd.Series, meta_minutos: int | None) -> tuple[str, str]:
    """
    Evalúa un registro diario y retorna (texto_celda, estado):
    - 'cumplido'   : (salida - entrada) >= meta_minutos  -> Verde
    - 'menor'      : (salida - entrada) <  meta_minutos  -> Amarillo
    - 'incompleto' : solo entrada o solo salida          -> Naranja suave
    - 'vacio'      : sin checadas (-- y --)
    """
    entrada_raw = limpiar_texto(row["Primer registro de entrada"])
    salida_raw = limpiar_texto(row["Último registro de salida"])
    entrada = extraer_hora(entrada_raw)
    salida = extraer_hora(salida_raw)

    if entrada == "--" and salida == "--":
        return "", "vacio"

    fecha_turno = limpiar_texto(row["Fecha"])
    salida_mostrar = salida
    if salida != "--" and len(salida_raw) >= 10 and salida_raw[:10] != fecha_turno:
        salida_mostrar = f"{salida} (+1d)"

    texto = f"{entrada} - {salida_mostrar}"

    if entrada == "--" or salida == "--":
        return texto, "incompleto"

    dt_in = pd.to_datetime(entrada_raw, format="%Y-%m-%d %H:%M", errors="coerce")
    dt_out = pd.to_datetime(salida_raw, format="%Y-%m-%d %H:%M", errors="coerce")
    if pd.isna(dt_in) or pd.isna(dt_out) or meta_minutos is None:
        return texto, "incompleto"

    minutos_trabajados = (dt_out - dt_in).total_seconds() / 60.0
    estado = "cumplido" if minutos_trabajados >= meta_minutos else "menor"
    return texto, estado


def formatear_fecha_larga(d: date) -> str:
    nombre_dia = DIAS_SEMANA[(d.weekday() + 1) % 7].lower()
    return f"{nombre_dia} {d.day} de {MESES_ES[d.month]} de {d.year}"


def exportar_excel_bytes(
    df: pd.DataFrame,
    estados_celdas: dict[tuple[int, int], str],
    titulo_semana: str,
    subtitulo_rango: str,
    aplicar_colores: bool = True,
) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Asistencia Semanal"

    total_cols = len(df.columns)
    ultima_col_letra = get_column_letter(total_cols)

    # Fila 1: Año y número de semana
    ws.merge_cells(f"A1:{ultima_col_letra}1")
    ws["A1"] = titulo_semana
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    # Fila 2: Rango de domingo a sábado
    ws.merge_cells(f"A2:{ultima_col_letra}2")
    ws["A2"] = subtitulo_rango
    ws["A2"].font = Font(italic=True, size=11, color="404040")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # Paleta de colores
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    estilos_estado = {
        "cumplido": (PatternFill("solid", fgColor="C6EFCE"), Font(color="006100")),
        "menor": (PatternFill("solid", fgColor="FFEB9C"), Font(color="9C6500")),
        "incompleto": (PatternFill("solid", fgColor="FCE4D6"), Font(color="9C4A00")),
        "sin_registro": (
            PatternFill("solid", fgColor="FFC7CE"),
            Font(color="9C0006", bold=True),
        ),
        "descanso": (
            PatternFill("solid", fgColor="F2F2F2"),
            Font(color="7F7F7F", italic=True),
        ),
    }

    borde_suave = Side(border_style="thin", color="D9D9D9")
    border = Border(
        left=borde_suave, right=borde_suave, top=borde_suave, bottom=borde_suave
    )

    # Fila 3: Encabezados de la tabla
    headers = list(df.columns)
    for col_idx, col_name in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[3].height = 24

    # Fila 4 en adelante: Registros de empleados
    for row_pos, row in enumerate(df.itertuples(index=False)):
        excel_row = row_pos + 4
        for col_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=excel_row, column=col_idx, value=val)
            cell.border = border
            if col_idx == 1:
                cell.number_format = "@"  # Conserva ceros a la izquierda en ID
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in (2, 3):
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif col_idx == 4:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if aplicar_colores:
                    estado = estados_celdas.get((row_pos, col_idx - 5))
                    if estado in estilos_estado:
                        fill, font = estilos_estado[estado]
                        cell.fill = fill
                        cell.font = font

    # Ajuste automático del ancho de columnas
    for col_idx, col_name in enumerate(headers, start=1):
        longitudes = [len(str(col_name))] + [
            len(str(v)) for v in df[col_name].tolist() if pd.notna(v)
        ]
        ws.column_dimensions[get_column_letter(col_idx)].width = max(
            max(longitudes) + 4, 16
        )

    ws.auto_filter.ref = f"A3:{ultima_col_letra}{len(df) + 3}"

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


@st.cache_data(show_spinner=False)
def procesar_csv(
    contenido_bytes: bytes,
) -> tuple[pd.DataFrame, bytes, bytes, str, str, str | None]:
    texto_csv = decodificar_csv(contenido_bytes)
    skiprows = encontrar_fila_encabezado(texto_csv)

    df = pd.read_csv(io.StringIO(texto_csv), skiprows=skiprows, dtype=str)
    df.columns = [c.strip() for c in df.columns]

    columnas_requeridas = {
        "ID",
        "Nombre",
        "Apellido",
        "Departamento",
        "Fecha",
        "Hora de inicio del trabajo",
        "Hora final del trabajo",
        "Primer registro de entrada",
        "Último registro de salida",
    }
    faltantes = columnas_requeridas - set(df.columns)
    if faltantes:
        raise ValueError(
            f"Faltan columnas obligatorias en el CSV: {', '.join(sorted(faltantes))}"
        )

    if df.empty:
        raise ValueError(
            "El archivo CSV no contiene registros debajo de los encabezados."
        )

    fechas_ts = pd.to_datetime(
        df["Fecha"].str.strip(), format="%Y-%m-%d", errors="coerce"
    )
    if fechas_ts.isna().any():
        raise ValueError("Existen valores inválidos en la columna 'Fecha'.")

    fecha_min = fechas_ts.min().date()
    fecha_max = fechas_ts.max().date()

    # Calcular el domingo de inicio y sábado de cierre de la semana
    domingo = fecha_min - timedelta(days=(fecha_min.weekday() + 1) % 7)
    sabado = domingo + timedelta(days=6)

    aviso = None
    if fecha_max > sabado:
        aviso = (
            f"El CSV contiene fechas posteriores al sábado {sabado} (hasta {fecha_max}). "
            "Solo se incluyeron los registros dentro de esa semana."
        )

    # Año y número de semana ISO (usando el lunes para evitar desfasajes en cambio de año)
    anio_semana, numero_semana, _ = (domingo + timedelta(days=1)).isocalendar()
    titulo_semana = f"{anio_semana} - Semana {numero_semana:02d}"
    subtitulo_rango = (
        f"Del {formatear_fecha_larga(domingo)}, al {formatear_fecha_larga(sabado)}"
    )

    fechas_semana = [domingo + timedelta(days=i) for i in range(7)]
    cols_dias = [
        f"{DIAS_SEMANA[i]} {fechas_semana[i].strftime('%d/%m')}" for i in range(7)
    ]
    fecha_a_indice = {fechas_semana[i].strftime("%Y-%m-%d"): i for i in range(7)}

    df["NombreCompleto"] = (
        df["Nombre"].map(limpiar_texto) + " " + df["Apellido"].map(limpiar_texto)
    ).str.strip()
    df["ID"] = df["ID"].map(limpiar_texto)
    df["Departamento"] = df["Departamento"].map(limpiar_texto)
    df["FechaLimpia"] = df["Fecha"].map(limpiar_texto)

    filas_reporte = []
    meta_empleados: dict[str, dict[int, str]] = {}

    for emp_id, grupo in df.groupby("ID", sort=False):
        nombre = grupo["NombreCompleto"].iloc[0]
        depto = grupo["Departamento"].iloc[0]

        horario_str = "--"
        meta_min = None
        for _, r in grupo.iterrows():
            ini = limpiar_texto(r["Hora de inicio del trabajo"])
            fin = limpiar_texto(r["Hora final del trabajo"])
            m = calcular_meta_minutos(ini, fin)
            if m is not None:
                horario_str = f"{ini} - {fin}"
                meta_min = m
                break

        dias_laborales = obtener_dias_laborales(depto)

        registros_por_dia: dict[int, tuple[str, str]] = {}
        for _, r in grupo.iterrows():
            f_str = r["FechaLimpia"]
            if f_str in fecha_a_indice:
                registros_por_dia[fecha_a_indice[f_str]] = analizar_registro_dia(
                    r, meta_min
                )

        fila = {
            "ID": emp_id,
            "Nombre": nombre,
            "Departamento": depto,
            "Horario": horario_str,
        }
        estados_emp: dict[int, str] = {}

        for i in range(7):
            col_dia = cols_dias[i]
            es_laboral = normalizar_clave(DIAS_SEMANA[i]) in dias_laborales
            texto, estado = registros_por_dia.get(i, ("", "vacio"))

            if estado != "vacio":
                fila[col_dia] = texto
                estados_emp[i] = estado
            else:
                if es_laboral:
                    fila[col_dia] = "SIN REGISTRO"
                    estados_emp[i] = "sin_registro"
                else:
                    fila[col_dia] = "DESCANSO"
                    estados_emp[i] = "descanso"

        filas_reporte.append(fila)
        meta_empleados[emp_id] = estados_emp

    reporte = pd.DataFrame(filas_reporte)
    reporte = reporte.sort_values(by=["Departamento", "Nombre"]).reset_index(drop=True)

    estados_celdas = {
        (row_pos, i): meta_empleados[emp_id][i]
        for row_pos, emp_id in enumerate(reporte["ID"])
        for i in range(7)
    }

    excel_con_color = exportar_excel_bytes(
        reporte, estados_celdas, titulo_semana, subtitulo_rango, aplicar_colores=True
    )
    excel_sin_color = exportar_excel_bytes(
        reporte, estados_celdas, titulo_semana, subtitulo_rango, aplicar_colores=False
    )

    return (
        reporte,
        excel_con_color,
        excel_sin_color,
        titulo_semana,
        subtitulo_rango,
        aviso,
    )


# --- Interfaz de usuario ---
st.title("Reporte Semanal de Asistencias")
st.caption(
    "Arrastra el archivo CSV exportado de Hik-Connect. "
    "Todo se procesa localmente en tu navegador; los datos no se envían a ningún servidor."
)

archivo = st.file_uploader(
    "Arrastra tu archivo CSV aquí o haz clic para seleccionarlo",
    type=["csv"],
)

if archivo is not None:
    try:
        with st.spinner("Generando reporte..."):
            (
                reporte,
                excel_con_color,
                excel_sin_color,
                titulo_semana,
                subtitulo_rango,
                aviso,
            ) = procesar_csv(archivo.getvalue())

        nombre_base = f"Reporte Asistencia - {titulo_semana}"

        st.success(
            f"**{titulo_semana}** — {subtitulo_rango} ({len(reporte)} empleados)"
        )
        if aviso:
            st.warning(aviso)

        col1, col2 = st.columns([2, 1])
        with col1:
            st.download_button(
                label="Descargar reporte en Excel (.xlsx)",
                data=excel_sin_color,
                file_name=f"{nombre_base}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        with col2:
            csv_bytes = reporte.to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                label="Descargar copia en CSV",
                data=csv_bytes,
                file_name=f"{nombre_base}.csv",
                mime="text/csv",
                use_container_width=True,
            )

        csv_bytes = reporte.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="Descargar copia en CSV",
            data=csv_bytes,
            file_name=f"{nombre_base}.csv",
            mime="text/csv",
            use_container_width=True,
        )

    except Exception as e:
        st.error(f"Error al procesar el archivo: {e}")