"""
EcoConstruye — Plataforma Web Corporativa, Visor BIM 3D y Control de Obra/Recursos.

Aplicación Streamlit que procesa:
- Presupuestos y APU en Excel (.xlsx) mediante openpyxl y pandas.
- Modelos BIM (.ifc) renderizados en 3D interactivo (Three.js + web-ifc).
- Documentos e imágenes corporativas y de avance de obra cargados vía st.file_uploader.

Renderiza la plataforma web completa en HTML/CSS/JS mediante streamlit.components.v1.html.
"""

from __future__ import annotations

import base64
import datetime as dt
import gzip
import io
import json
import math
import os
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

# ---------------------------------------------------------------------------
# Configuración general de página Streamlit
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="EcoConstruye | Plataforma Corporativa, BIM 3D & Control de Obra",
    page_icon="🌿",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Estilos mínimos del contenedor Streamlit para maximizar el viewport de la web embebida
st.markdown(
    """
    <style>
      .block-container {
        padding-top: 1.1rem;
        padding-bottom: 0.5rem;
        padding-left: 1.5rem;
        padding-right: 1.5rem;
        max-width: 100%;
      }
      section[data-testid="stSidebar"] {
        background-color: #f3f7f4;
      }
      .stDownloadButton button {
        width: 100%;
        border-radius: 8px;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Utilidades de conversión y limpieza de datos
# ---------------------------------------------------------------------------
def safe_float(value: Any, default: float = 0.0) -> float:
    """Convierte valores de celdas Excel a float de forma segura."""
    if value is None or isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        return default if math.isnan(float(value)) else float(value)
    text = str(value).strip()
    if not text or text in {"—", "-", "N/A", "None", "nan"}:
        return default
    text = text.replace("$", "").replace("%", "").replace(" ", "")
    # Manejo de formato numérico latino vs anglosajón
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        parts = text.split(",")
        if len(parts[-1]) == 3 and len(parts[0]) >= 1:
            text = text.replace(",", "")
        else:
            text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return default


def clean_str(value: Any) -> str:
    """Normaliza cadenas provenientes de Excel o XML."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def normalize_unit_to_time(unit: str, qty_occ: float, hours_per_day: float) -> tuple[float, float]:
    """Convierte ocupación (Cantidad * Rendimiento) a (días, horas) según unidad."""
    u = clean_str(unit).lower()
    if not u:
        return 0.0, 0.0
    if u.startswith(("dia", "día", "d.", "jorn")) or u == "d":
        days = qty_occ
        return days, days * hours_per_day
    if u.startswith(("hr", "h.", "hora")) or u == "h":
        hours = qty_occ
        return hours / hours_per_day, hours
    if u.startswith("mes"):
        days = qty_occ * 20.0
        return days, days * hours_per_day
    if u.startswith("sem"):
        days = qty_occ * 5.0
        return days, days * hours_per_day
    return 0.0, 0.0


def parse_excel_date(value: Any) -> dt.date | None:
    """Convierte fechas Excel (serial, datetime, string) a datetime.date."""
    if value is None:
        return None
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    if isinstance(value, (int, float)) and 30000 < float(value) < 70000:
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(float(value)))
    txt = clean_str(value)
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(txt[:10], fmt).date()
        except ValueError:
            continue
    return None


def extract_docx_text(raw_bytes: bytes, max_chars: int = 12000) -> str:
    """Extrae texto legible de un archivo .docx sin dependencias externas."""
    try:
        with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
            if "word/document.xml" not in zf.namelist():
                return ""
            xml_bytes = zf.read("word/document.xml")
        root = ET.fromstring(xml_bytes)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        paragraphs: list[str] = []
        for p in root.findall(".//w:p", ns):
            texts = [t.text for t in p.findall(".//w:t", ns) if t.text]
            line = "".join(texts).strip()
            if line:
                paragraphs.append(line)
        joined = "\n".join(paragraphs)
        return joined[:max_chars] + ("\n... [contenido truncado]" if len(joined) > max_chars else "")
    except Exception:
        return ""


def encode_uploaded_files(files: list[Any], category_label: str) -> list[dict[str, Any]]:
    """Convierte archivos subidos (o locales) en objetos JSON listos para galería HTML."""
    encoded: list[dict[str, Any]] = []
    for item in files:
        if isinstance(item, dict):
            name = item["name"]
            raw = item["bytes"]
        else:
            name = item.name
            raw = item.getvalue()
        ext = Path(name).suffix.lower().lstrip(".")
        size_kb = round(len(raw) / 1024.0, 1)

        if ext in {"png", "jpg", "jpeg", "webp", "gif", "svg"}:
            mime = "image/svg+xml" if ext == "svg" else f"image/{'jpeg' if ext == 'jpg' else ext}"
            b64 = base64.b64encode(raw).decode("ascii")
            encoded.append(
                {
                    "name": name,
                    "ext": ext.upper(),
                    "kind": "image",
                    "category": category_label,
                    "size_kb": size_kb,
                    "data_url": f"data:{mime};base64,{b64}",
                    "preview_text": "",
                }
            )
        elif ext == "pdf":
            # Limitamos embed inline si fuera gigante, pero soportamos hasta 15 MB
            b64 = base64.b64encode(raw).decode("ascii") if len(raw) <= 15 * 1024 * 1024 else ""
            encoded.append(
                {
                    "name": name,
                    "ext": "PDF",
                    "kind": "pdf",
                    "category": category_label,
                    "size_kb": size_kb,
                    "data_url": f"data:application/pdf;base64,{b64}" if b64 else "",
                    "preview_text": f"Documento PDF ({size_kb} KB).",
                }
            )
        elif ext == "docx":
            text = extract_docx_text(raw)
            b64 = base64.b64encode(raw).decode("ascii") if len(raw) <= 5 * 1024 * 1024 else ""
            encoded.append(
                {
                    "name": name,
                    "ext": "DOCX",
                    "kind": "doc",
                    "category": category_label,
                    "size_kb": size_kb,
                    "data_url": (
                        f"data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,{b64}"
                        if b64
                        else ""
                    ),
                    "preview_text": text or "Documento Word corporativo/técnico.",
                }
            )
        else:
            try:
                text = raw[:12000].decode("utf-8", errors="replace")
            except Exception:
                text = f"Archivo {ext.upper()} ({size_kb} KB)"
            encoded.append(
                {
                    "name": name,
                    "ext": ext.upper() or "FILE",
                    "kind": "text",
                    "category": category_label,
                    "size_kb": size_kb,
                    "data_url": "",
                    "preview_text": text,
                }
            )
    return encoded


# ---------------------------------------------------------------------------
# Procesamiento de archivos IFC
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def parse_ifc_metadata_and_payload(ifc_bytes: bytes | None, filename: str = "") -> dict[str, Any]:
    """Extrae metadatos IFC en Python y comprime el binario con gzip para Three.js + web-ifc."""
    if not ifc_bytes:
        return {
            "loaded": False,
            "filename": "",
            "size_mb": 0.0,
            "schema": "Sin archivo cargado (Modo Demo 3D)",
            "project_name": "Centro Comunitario Pedro del Río Zañartu",
            "site_name": "Concepción, Región del Biobío",
            "storeys": ["Nivel 1 — N.P.T +0.00"],
            "entity_counts": {},
            "total_entities": 0,
            "gzip_b64": "",
        }

    # Lectura rápida del encabezado STEP ASCII
    head_text = ifc_bytes[:65536].decode("latin-1", errors="ignore")
    schema_match = re.search(r"FILE_SCHEMA\(\('([^']+)'\)\)", head_text)
    schema = schema_match.group(1) if schema_match else "IFC2X3 / IFC4"

    full_text = ifc_bytes.decode("latin-1", errors="ignore")
    proj_match = re.search(r"IFCPROJECT\([^)]*'([^']*)'[^)]*\)", full_text)
    project_name = proj_match.group(1).replace("\\X\\ED", "í").replace("\\X\\F1", "ñ") if proj_match else filename

    storey_matches = re.findall(r"IFCBUILDINGSTOREY\([^,]+,[^,]+,'([^']*)'", full_text)
    storeys = list(dict.fromkeys([s for s in storey_matches if s])) or ["Nivel 1 — N.P.T"]

    tracked_types = [
        "IFCWALL",
        "IFCWALLSTANDARDCASE",
        "IFCSLAB",
        "IFCBEAM",
        "IFCCOLUMN",
        "IFCROOF",
        "IFCWINDOW",
        "IFCDOOR",
        "IFCSTAIR",
        "IFCRAILING",
        "IFCFURNISHINGELEMENT",
        "IFCFLOWSEGMENT",
    ]
    entity_counts: dict[str, int] = {}
    for etype in tracked_types:
        cnt = len(re.findall(rf"=\s*{etype}\b", full_text))
        if cnt > 0:
            entity_counts[etype] = cnt

    total_entities = len(re.findall(r"^#\d+=", full_text, flags=re.MULTILINE))
    compressed = gzip.compress(ifc_bytes, compresslevel=6)
    gzip_b64 = base64.b64encode(compressed).decode("ascii")

    return {
        "loaded": True,
        "filename": filename,
        "size_mb": round(len(ifc_bytes) / (1024 * 1024), 2),
        "schema": schema,
        "project_name": project_name or filename,
        "site_name": "Pedro del Río Zañartu, Concepción",
        "storeys": storeys[:12],
        "entity_counts": entity_counts,
        "total_entities": total_entities,
        "gzip_b64": gzip_b64,
    }


# ---------------------------------------------------------------------------
# Lectura y análisis de Excel con openpyxl + pandas
# ---------------------------------------------------------------------------
def _classify_category(section_text: str, code_text: str = "") -> str:
    s = f"{section_text} {code_text}".lower()
    if any(k in s for k in ["mano de obra", "mo-", "mo ", "rrhh", "jornal", "maestro"]):
        return "Mano de Obra"
    if any(k in s for k in ["maquin", "equipo", "maq-", "herram"]):
        return "Equipos"
    if any(k in s for k in ["subcontrato", "sub-", "otros"]):
        return "Subcontratos"
    if any(k in s for k in ["material", "mat-", "insumo"]):
        return "Materiales"
    return "Materiales"


def _parse_apu_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    item_code: str,
    ppto_info: dict[str, Any] | None,
    hours_per_day: float,
) -> tuple[dict[str, Any] | None, list[dict[str, Any]]]:
    """Extrae partida y sus recursos (Materiales, Equipos, Mano de Obra) desde una hoja APU."""
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return None, []

    actividad = ""
    unidad = ""
    cantidad_apu = 0.0
    pu_directo = 0.0
    total_apu = 0.0

    # Buscar fila de cabecera ITEM / ACTIVIDAD
    for idx, row in enumerate(rows[:15]):
        row_str = " ".join(clean_str(c).upper() for c in row if c is not None)
        if "ITEM" in row_str and "ACTIVIDAD" in row_str and idx + 1 < len(rows):
            next_row = rows[idx + 1]
            # Usualmente B=item, C=actividad, E=unidad, F=cantidad, G=PU, H=Total
            actividad = clean_str(next_row[2] if len(next_row) > 2 else "")
            unidad = clean_str(next_row[4] if len(next_row) > 4 else "")
            cantidad_apu = safe_float(next_row[5] if len(next_row) > 5 else 0.0)
            pu_directo = safe_float(next_row[6] if len(next_row) > 6 else 0.0)
            total_apu = safe_float(next_row[7] if len(next_row) > 7 else 0.0)
            break

    if ppto_info:
        actividad = ppto_info.get("partida") or actividad
        unidad = ppto_info.get("unidad") or unidad
        cantidad = ppto_info.get("cantidad") or cantidad_apu
        pu_directo = ppto_info.get("precio_unitario") or pu_directo
        total_partida = ppto_info.get("total") or (cantidad * pu_directo)
        capitulo = ppto_info.get("capitulo") or "General"
    else:
        cantidad = cantidad_apu
        total_partida = total_apu or (cantidad * pu_directo)
        capitulo = f"Capítulo {item_code.split('.')[0]}"

    if not actividad and cantidad <= 0:
        return None, []

    current_cat = "Materiales"
    resources: list[dict[str, Any]] = []

    for row in rows:
        cells = [row[i] if i < len(row) else None for i in range(10)]
        b_val = clean_str(cells[1])
        c_val = clean_str(cells[2])
        f_val = clean_str(cells[5])
        joined_upper = f"{b_val} {c_val}".upper()

        if b_val.startswith(("A-", "A -")) or "A- MATERIALES" in joined_upper:
            current_cat = "Materiales"
            continue
        if b_val.startswith(("B-", "B -")) or "MAQUINAS Y EQUIPOS" in joined_upper:
            current_cat = "Equipos"
            continue
        if b_val.startswith(("C-", "C -")) or "MANO DE OBRA" in joined_upper:
            current_cat = "Mano de Obra"
            continue
        if b_val.startswith(("D-", "D -")) or "SUBCONTRATOS" in joined_upper:
            current_cat = "Subcontratos"
            continue

        if (
            not c_val
            or "DESCRIPCIÓN RECURSO" in joined_upper
            or "CÓDIGO" in joined_upper
            or "SUBTOTAL" in joined_upper
            or "LEYES SOCIALES" in f_val.upper()
            or "TOTAL COSTO UNITARIO" in joined_upper
            or "FIRMA" in joined_upper
        ):
            continue

        rendimiento = safe_float(cells[3], 0.0)
        unidad_rec = clean_str(cells[4])
        perdida = safe_float(cells[5], 1.0)
        if perdida <= 0:
            perdida = 1.0
        costo_unit_rec = safe_float(cells[6], 0.0)
        total_unit_rec = safe_float(cells[7], 0.0)

        if rendimiento <= 0 and total_unit_rec <= 0:
            continue

        # Cálculo explícito solicitado: Cantidad × Rendimiento
        ocupacion_bruta = cantidad * rendimiento
        dias_occ, horas_occ = normalize_unit_to_time(unidad_rec, ocupacion_bruta, hours_per_day)

        # Para materiales con % pérdida (ej. 1.05), exponemos neto y con pérdida
        cantidad_total_rec = ocupacion_bruta * (perdida if current_cat == "Materiales" and perdida >= 1.0 else 1.0)
        costo_total_rec = cantidad * total_unit_rec if total_unit_rec > 0 else cantidad_total_rec * costo_unit_rec

        cat_final = _classify_category(current_cat, b_val)
        resources.append(
            {
                "item": item_code,
                "partida": actividad,
                "capitulo": capitulo,
                "codigo": b_val or f"{cat_final[:3].upper()}",
                "recurso": c_val,
                "categoria": cat_final,
                "cantidad_partida": round(cantidad, 4),
                "rendimiento": round(rendimiento, 6),
                "ocupacion_bruta": round(ocupacion_bruta, 4),
                "unidad_recurso": unidad_rec or "u",
                "perdida_factor": round(perdida, 4),
                "cantidad_total_recurso": round(cantidad_total_rec, 4),
                "dias_ocupacion": round(dias_occ, 3),
                "horas_ocupacion": round(horas_occ, 2),
                "costo_unitario": round(costo_unit_rec, 2),
                "costo_total": round(costo_total_rec, 0),
            }
        )

    # Duración de la partida basada en el máximo tiempo de ocupación de MO/Equipos (o 1 día mínimo)
    time_days = [r["dias_ocupacion"] for r in resources if r["categoria"] in {"Mano de Obra", "Equipos"} and r["dias_ocupacion"] > 0]
    duracion_calculada = max(time_days) if time_days else (1.0 if total_partida > 0 else 0.5)
    duracion_dias = max(0.5, round(duracion_calculada, 2))
    total_hh = sum(r["horas_ocupacion"] for r in resources if r["categoria"] == "Mano de Obra")
    total_hm = sum(r["horas_ocupacion"] for r in resources if r["categoria"] == "Equipos")

    partida_obj = {
        "item": item_code,
        "capitulo": capitulo,
        "partida": actividad,
        "unidad": unidad or "GL",
        "cantidad": round(cantidad, 3),
        "precio_unitario": round(pu_directo, 0),
        "costo_total": round(total_partida, 0),
        "duracion_dias": duracion_dias,
        "horas_mo": round(total_hh, 2),
        "horas_eq": round(total_hm, 2),
        "horas_totales": round(total_hh + total_hm, 2),
        "num_recursos": len(resources),
        "avance_pct": 0.0,
    }
    return partida_obj, resources


def _parse_gantt_and_resource_plan_wb(
    wb: openpyxl.Workbook, hours_per_day: float, start_date: dt.date
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[str, Any]]:
    """Soporte nativo para planillas tipo Planilla_Gestion_Recursos_Obra (Programa Gantt + MO/MQ/MAT)."""
    partidas: list[dict[str, Any]] = []
    recursos: list[dict[str, Any]] = []
    meta: dict[str, Any] = {"modo": "Planilla de Gestión de Recursos y Gantt", "proyecto": "Centro Comunitario Pedro del Río Zañartu"}

    if "Programa (Gantt)" in wb.sheetnames:
        ws = wb["Programa (Gantt)"]
        cap_actual = "Obra General"
        for row in ws.iter_rows(min_row=5, values_only=True):
            item = clean_str(row[0] if len(row) > 0 else "")
            nombre = clean_str(row[1] if len(row) > 1 else "")
            if not item or not nombre:
                continue
            d_ini = parse_excel_date(row[2] if len(row) > 2 else None)
            d_fin = parse_excel_date(row[3] if len(row) > 3 else None)
            dur = safe_float(row[4] if len(row) > 4 else 0.0, 1.0)
            costo = safe_float(row[5] if len(row) > 5 else 0.0, 0.0)
            if costo <= 0 and "." not in item:
                cap_actual = f"{item} {nombre}"
                continue
            if costo <= 0 and item.count(".") == 1:
                cap_actual = f"{item} {nombre}"
                continue
            ini_rel = max(1, ((d_ini - start_date).days + 1) if d_ini else 1)
            fin_rel = max(ini_rel, ((d_fin - start_date).days + 1) if d_fin else ini_rel + max(1, int(math.ceil(dur))) - 1)
            partidas.append(
                {
                    "item": item,
                    "capitulo": cap_actual,
                    "partida": nombre,
                    "unidad": "GL",
                    "cantidad": 1.0,
                    "precio_unitario": round(costo, 0),
                    "costo_total": round(costo, 0),
                    "duracion_dias": max(1.0, round(dur, 2)),
                    "inicio_rel": ini_rel,
                    "fin_rel": fin_rel,
                    "fecha_inicio": (d_ini or start_date).isoformat(),
                    "fecha_fin": (d_fin or (start_date + dt.timedelta(days=fin_rel - 1))).isoformat(),
                    "horas_mo": round(dur * hours_per_day, 2),
                    "horas_eq": 0.0,
                    "horas_totales": round(dur * hours_per_day, 2),
                    "num_recursos": 1,
                    "avance_pct": 0.0,
                }
            )

    sheet_map = [("Mano de Obra", "Mano de Obra"), ("Maquinarias", "Equipos"), ("Materiales", "Materiales")]
    for sheet_name, cat in sheet_map:
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        for row in ws.iter_rows(min_row=5, values_only=True):
            rec = clean_str(row[0] if len(row) > 0 else "")
            if not rec or rec.lower().startswith(("total", "gasto", "control", "subtotal")):
                continue
            unit = clean_str(row[1] if len(row) > 1 else "u")
            qty = safe_float(row[2] if len(row) > 2 else 0.0)
            cu = safe_float(row[3] if len(row) > 3 else 0.0)
            tot = safe_float(row[4] if len(row) > 4 else 0.0)
            if qty <= 0 and tot <= 0:
                continue
            dias, horas = normalize_unit_to_time(unit, qty, hours_per_day)
            recursos.append(
                {
                    "item": "GENERAL",
                    "partida": "Programa General de Obra",
                    "capitulo": "General",
                    "codigo": rec.split(" ")[0] if "-" in rec.split(" ")[0] else cat[:3].upper(),
                    "recurso": rec,
                    "categoria": cat,
                    "cantidad_partida": 1.0,
                    "rendimiento": round(qty, 4),
                    "ocupacion_bruta": round(qty, 4),
                    "unidad_recurso": unit,
                    "perdida_factor": 1.0,
                    "cantidad_total_recurso": round(qty, 4),
                    "dias_ocupacion": round(dias, 3),
                    "horas_ocupacion": round(horas, 2),
                    "costo_unitario": round(cu, 2),
                    "costo_total": round(tot, 0),
                }
            )
    return partidas, recursos, meta


def _parse_generic_excel_with_pandas(
    file_bytes: bytes, hours_per_day: float
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[str, Any]]:
    """Fallback genérico con pandas para planillas Excel tabulares estándar."""
    xl = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
    best_df = pd.DataFrame()
    best_sheet = xl.sheet_names[0]
    for s in xl.sheet_names:
        df_try = xl.parse(s).dropna(how="all")
        if len(df_try) > len(best_df):
            best_df = df_try
            best_sheet = s

    if best_df.empty:
        return [], [], {"modo": "Excel vacío", "proyecto": "EcoConstruye"}

    cols = {str(c).strip().lower(): c for c in best_df.columns}

    def pick(*keys: str) -> Any:
        for k in keys:
            for lc, orig in cols.items():
                if k in lc:
                    return orig
        return None

    col_item = pick("item", "ítem", "codigo", "código", "wbs")
    col_part = pick("partida", "actividad", "designaci", "descrip", "nombre", "tarea")
    col_cant = pick("cant", "metrado", "volumen")
    col_rend = pick("rend", "factor", "ratio")
    col_rec = pick("recurso", "insumo", "trabajador", "equipo", "material")
    col_cat = pick("categ", "tipo", "clase")
    col_uni = pick("unid", "u.")
    col_cost = pick("total", "costo", "monto", "valor")
    col_av = pick("avance", "progreso", "%")

    partidas_map: dict[str, dict[str, Any]] = {}
    recursos: list[dict[str, Any]] = []

    for idx, row in best_df.iterrows():
        item = clean_str(row[col_item]) if col_item else str(idx + 1)
        part = clean_str(row[col_part]) if col_part else f"Partida {item}"
        if not part:
            continue
        cant = safe_float(row[col_cant], 1.0) if col_cant else 1.0
        rend = safe_float(row[col_rend], 1.0) if col_rend else 1.0
        rec = clean_str(row[col_rec]) if col_rec else f"Recurso {part[:24]}"
        cat = _classify_category(clean_str(row[col_cat]) if col_cat else "Mano de Obra")
        uni = clean_str(row[col_uni]) if col_uni else "Dia"
        costo = safe_float(row[col_cost], 0.0) if col_cost else 0.0
        av = safe_float(row[col_av], 0.0) if col_av else 0.0
        if 0 < av <= 1.0:
            av *= 100.0

        occ = cant * rend
        dias, horas = normalize_unit_to_time(uni, occ, hours_per_day)
        if dias == 0 and cat in {"Mano de Obra", "Equipos"}:
            dias = occ
            horas = occ * hours_per_day

        recursos.append(
            {
                "item": item,
                "partida": part,
                "capitulo": "General",
                "codigo": f"{cat[:3].upper()}-{idx+1}",
                "recurso": rec,
                "categoria": cat,
                "cantidad_partida": round(cant, 3),
                "rendimiento": round(rend, 5),
                "ocupacion_bruta": round(occ, 3),
                "unidad_recurso": uni,
                "perdida_factor": 1.0,
                "cantidad_total_recurso": round(occ, 3),
                "dias_ocupacion": round(dias, 3),
                "horas_ocupacion": round(horas, 2),
                "costo_unitario": round(costo / max(occ, 1e-6), 2) if costo > 0 else 0.0,
                "costo_total": round(costo, 0),
            }
        )

        if item not in partidas_map:
            partidas_map[item] = {
                "item": item,
                "capitulo": "General",
                "partida": part,
                "unidad": uni,
                "cantidad": round(cant, 3),
                "precio_unitario": round(costo / max(cant, 1.0), 0),
                "costo_total": round(costo, 0),
                "duracion_dias": max(1.0, round(dias or 1.0, 2)),
                "horas_mo": round(horas if cat == "Mano de Obra" else 0.0, 2),
                "horas_eq": round(horas if cat == "Equipos" else 0.0, 2),
                "horas_totales": round(horas, 2),
                "num_recursos": 1,
                "avance_pct": round(av, 1),
            }
        else:
            p = partidas_map[item]
            p["costo_total"] += round(costo, 0)
            p["duracion_dias"] = max(p["duracion_dias"], round(dias or 1.0, 2))
            p["horas_mo"] += round(horas if cat == "Mano de Obra" else 0.0, 2)
            p["horas_eq"] += round(horas if cat == "Equipos" else 0.0, 2)
            p["horas_totales"] = round(p["horas_mo"] + p["horas_eq"], 2)
            p["num_recursos"] += 1

    return list(partidas_map.values()), recursos, {"modo": f"Tabla Pandas ({best_sheet})", "proyecto": "EcoConstruye"}


@st.cache_data(show_spinner=False)
def parse_excel_workbook(
    file_bytes: bytes | None,
    filename: str,
    hours_per_day: float,
    start_date: dt.date,
    overlap_factor: float = 0.25,
) -> dict[str, Any]:
    """Orquesta la extracción de partidas, recursos, flujo de trabajo y matriz temporal."""
    if not file_bytes:
        return build_demo_control_data(hours_per_day, start_date)

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    sheet_names = wb.sheetnames
    partidas: list[dict[str, Any]] = []
    recursos: list[dict[str, Any]] = []
    meta: dict[str, Any] = {
        "filename": filename,
        "proyecto": "Centro Comunitario Pedro del Río Zañartu",
        "ubicacion": "Concepción, Región del Biobío",
        "modo": "Presupuesto + Hojas APU (openpyxl)",
        "is_demo": False,
    }

    # Caso 1: Presupuesto con PPTO MODIFICADO y hojas APU por ítem (ej. 7.21.5_Anexo_N°_4_Presupuesto.xlsx)
    ppto_sheet_name = next((s for s in sheet_names if "PPTO" in s.upper() or "PRESUPUESTO" in s.upper()), None)
    apu_sheets = [s for s in sheet_names if re.match(r"^\d+(\.\d+)+$", s.strip())]

    ppto_items: dict[str, dict[str, Any]] = {}
    if ppto_sheet_name:
        ws_ppto = wb[ppto_sheet_name]
        cap_actual = "1.0 Obras Generales"
        header_found = False
        for row in ws_ppto.iter_rows(values_only=True):
            vals = [row[i] if i < len(row) else None for i in range(8)]
            c_b = clean_str(vals[1])
            c_c = clean_str(vals[2])
            if c_b.upper() == "PROYECTO:" and c_c:
                meta["proyecto"] = c_c.strip("“”\" ")
            elif c_b.upper() == "UBICACIÓN:" and c_c:
                meta["ubicacion"] = c_c
            if c_b.upper() == "ITEM" and "DESIGNACI" in c_c.upper():
                header_found = True
                continue
            if not header_found or not c_b or not c_c:
                continue
            if any(k in c_b.upper() for k in ["SUBTOTAL", "TOTAL", "IVA", "GASTOS GENERALES", "UTILIDAD"]):
                continue

            u_val = clean_str(vals[3])
            cant_val = safe_float(vals[4], 0.0)
            pu_val = safe_float(vals[5], 0.0)
            tot_val = safe_float(vals[6], 0.0)

            if not u_val and cant_val == 0:
                cap_actual = f"{c_b} — {c_c}"
            elif u_val and (cant_val > 0 or tot_val > 0):
                ppto_items[c_b] = {
                    "item": c_b,
                    "capitulo": cap_actual,
                    "partida": c_c,
                    "unidad": u_val,
                    "cantidad": cant_val,
                    "precio_unitario": pu_val,
                    "total": tot_val or (cant_val * pu_val),
                }

    if apu_sheets:
        seen_items: set[str] = set()
        for s_name in apu_sheets:
            item_key = s_name.strip()
            p_info = ppto_items.get(item_key)
            p_obj, recs = _parse_apu_sheet(wb[s_name], item_key, p_info, hours_per_day)
            if p_obj:
                partidas.append(p_obj)
                recursos.extend(recs)
                seen_items.add(item_key)

        # Incluir ítems presentes en PPTO MODIFICADO sin hoja APU dedicada
        for item_key, p_info in ppto_items.items():
            if item_key not in seen_items:
                partidas.append(
                    {
                        "item": item_key,
                        "capitulo": p_info["capitulo"],
                        "partida": p_info["partida"],
                        "unidad": p_info["unidad"],
                        "cantidad": round(p_info["cantidad"], 3),
                        "precio_unitario": round(p_info["precio_unitario"], 0),
                        "costo_total": round(p_info["total"], 0),
                        "duracion_dias": 1.0,
                        "horas_mo": 0.0,
                        "horas_eq": 0.0,
                        "horas_totales": 0.0,
                        "num_recursos": 0,
                        "avance_pct": 0.0,
                    }
                )
    elif "Programa (Gantt)" in sheet_names or (
        "Mano de Obra" in sheet_names and "Maquinarias" in sheet_names
    ):
        partidas, recursos, sub_meta = _parse_gantt_and_resource_plan_wb(wb, hours_per_day, start_date)
        meta.update(sub_meta)
    else:
        wb.close()
        partidas, recursos, sub_meta = _parse_generic_excel_with_pandas(file_bytes, hours_per_day)
        meta.update(sub_meta)
        return finalize_schedule_and_matrices(partidas, recursos, meta, hours_per_day, start_date, overlap_factor)

    wb.close()
    if not partidas and ppto_items:
        for item_key, p_info in ppto_items.items():
            partidas.append(
                {
                    "item": item_key,
                    "capitulo": p_info["capitulo"],
                    "partida": p_info["partida"],
                    "unidad": p_info["unidad"],
                    "cantidad": round(p_info["cantidad"], 3),
                    "precio_unitario": round(p_info["precio_unitario"], 0),
                    "costo_total": round(p_info["total"], 0),
                    "duracion_dias": 1.0,
                    "horas_mo": 0.0,
                    "horas_eq": 0.0,
                    "horas_totales": 0.0,
                    "num_recursos": 0,
                    "avance_pct": 0.0,
                }
            )

    return finalize_schedule_and_matrices(partidas, recursos, meta, hours_per_day, start_date, overlap_factor)


def finalize_schedule_and_matrices(
    partidas: list[dict[str, Any]],
    recursos: list[dict[str, Any]],
    meta: dict[str, Any],
    hours_per_day: float,
    start_date: dt.date,
    overlap_factor: float = 0.25,
) -> dict[str, Any]:
    """Calcula la secuencia de partidas, fechas relativas, avances simulados y matrices de recursos."""
    # Orden jerárquico por código WBS numérico (1.1.1, 1.2.1, 2.1, ...)
    def item_sort_key(p: dict[str, Any]) -> tuple:
        parts = []
        for seg in str(p.get("item", "0")).split("."):
            try:
                parts.append((0, int(seg)))
            except ValueError:
                parts.append((1, seg))
        return tuple(parts)

    partidas_sorted = sorted(partidas, key=item_sort_key)

    # Secuenciación relativa si no traen inicio_rel/fin_rel explícitos
    cursor_day = 1.0
    prev_cap = None
    for idx, p in enumerate(partidas_sorted):
        dur_hab = max(1, int(math.ceil(p.get("duracion_dias", 1.0))))
        if "inicio_rel" not in p or "fin_rel" not in p:
            if prev_cap is not None and p["capitulo"] == prev_cap:
                step_advance = max(1.0, dur_hab * (1.0 - overlap_factor))
                start_rel = max(1, int(round(cursor_day)))
            else:
                start_rel = max(1, int(round(cursor_day)))
                step_advance = float(dur_hab)
            end_rel = start_rel + dur_hab - 1
            p["inicio_rel"] = start_rel
            p["fin_rel"] = end_rel
            p["fecha_inicio"] = (start_date + dt.timedelta(days=start_rel - 1)).isoformat()
            p["fecha_fin"] = (start_date + dt.timedelta(days=end_rel - 1)).isoformat()
            cursor_day = start_rel + step_advance
            prev_cap = p["capitulo"]

        # Avance referencial coherente (si viene en 0, asignamos progreso escalonado al primer ~35% de la obra)
        if p.get("avance_pct", 0.0) == 0.0 and len(partidas_sorted) > 0:
            ratio = idx / max(1, len(partidas_sorted) - 1)
            if ratio <= 0.20:
                p["avance_pct"] = 100.0
            elif ratio <= 0.35:
                p["avance_pct"] = round(max(10.0, (0.38 - ratio) / 0.18 * 100.0), 0)
            else:
                p["avance_pct"] = 0.0

    # Mapa rápido de fechas de partida para prorratear recursos
    part_window = {p["item"]: (p["inicio_rel"], p["fin_rel"]) for p in partidas_sorted}
    for r in recursos:
        ini, fin = part_window.get(r["item"], (1, 5))
        r["inicio_rel"] = ini
        r["fin_rel"] = fin

    total_dias = max([p["fin_rel"] for p in partidas_sorted], default=1)
    total_semanas = max(1, int(math.ceil(total_dias / 7.0)))
    total_meses = max(1, int(math.ceil(total_dias / 30.0)))

    total_presupuesto = sum(p["costo_total"] for p in partidas_sorted)
    total_hh = sum(r["horas_ocupacion"] for r in recursos if r["categoria"] == "Mano de Obra")
    total_hm = sum(r["horas_ocupacion"] for r in recursos if r["categoria"] == "Equipos")
    avance_ponderado = (
        sum(p["costo_total"] * (p["avance_pct"] / 100.0) for p in partidas_sorted) / total_presupuesto * 100.0
        if total_presupuesto > 0
        else 0.0
    )

    kpis = {
        "total_partidas": len(partidas_sorted),
        "total_recursos_registros": len(recursos),
        "recursos_unicos": len({r["recurso"] for r in recursos}),
        "presupuesto_directo": round(total_presupuesto, 0),
        "horas_mo": round(total_hh, 1),
        "horas_eq": round(total_hm, 1),
        "horas_totales": round(total_hh + total_hm, 1),
        "duracion_obra_dias": total_dias,
        "duracion_semanas": total_semanas,
        "duracion_meses": total_meses,
        "avance_global_pct": round(avance_ponderado, 1),
        "jornada_horas": hours_per_day,
        "fecha_inicio_obra": start_date.isoformat(),
    }

    return {
        "meta": meta,
        "kpis": kpis,
        "partidas": partidas_sorted,
        "recursos": recursos,
    }


def build_demo_control_data(hours_per_day: float, start_date: dt.date) -> dict[str, Any]:
    """Datos demostrativos realistas de EcoConstruye cuando aún no se sube un Excel."""
    partidas = [
        {"item": "1.1.1", "capitulo": "1.0 Trabajos Previos", "partida": "Instalación de faenas sustentables y cierre perimetral", "unidad": "GL", "cantidad": 1.0, "precio_unitario": 4580000, "costo_total": 4580000, "duracion_dias": 4.0, "horas_mo": 67.2, "horas_eq": 16.8, "horas_totales": 84.0, "num_recursos": 3, "avance_pct": 100.0},
        {"item": "1.3.2", "capitulo": "1.0 Trabajos Previos", "partida": "Replanteo, trazado y niveles topográficos", "unidad": "M2", "cantidad": 293.2, "precio_unitario": 6127, "costo_total": 1796436, "duracion_dias": 11.0, "horas_mo": 184.8, "horas_eq": 0.0, "horas_totales": 184.8, "num_recursos": 3, "avance_pct": 100.0},
        {"item": "2.2", "capitulo": "2.0 Obra Gruesa", "partida": "Excavaciones y movimiento de tierra", "unidad": "M3", "cantidad": 98.87, "precio_unitario": 5128, "costo_total": 507005, "duracion_dias": 3.0, "horas_mo": 25.2, "horas_eq": 38.6, "horas_totales": 63.8, "num_recursos": 4, "avance_pct": 100.0},
        {"item": "2.3.2", "capitulo": "2.0 Obra Gruesa", "partida": "Moldajes de cimientos y sobrecimientos", "unidad": "M2", "cantidad": 204.3, "precio_unitario": 14839, "costo_total": 3031608, "duracion_dias": 10.9, "horas_mo": 205.9, "horas_eq": 0.0, "horas_totales": 205.9, "num_recursos": 5, "avance_pct": 75.0},
        {"item": "2.3.3", "capitulo": "2.0 Obra Gruesa", "partida": "Hormigón G-20 de fundaciones", "unidad": "M3", "cantidad": 52.31, "precio_unitario": 131106, "costo_total": 6858155, "duracion_dias": 4.7, "horas_mo": 78.1, "horas_eq": 25.2, "horas_totales": 103.3, "num_recursos": 4, "avance_pct": 40.0},
        {"item": "2.8.1", "capitulo": "2.0 Obra Gruesa", "partida": "Estructura metálica y vigas laminadas", "unidad": "KG", "cantidad": 6420.0, "precio_unitario": 3950, "costo_total": 25359000, "duracion_dias": 18.0, "horas_mo": 302.4, "horas_eq": 84.0, "horas_totales": 386.4, "num_recursos": 4, "avance_pct": 0.0},
        {"item": "3.1.1", "capitulo": "3.0 Terminaciones Sustentables", "partida": "Aislación térmica lana mineral y envolvente", "unidad": "M2", "cantidad": 380.0, "precio_unitario": 18400, "costo_total": 6992000, "duracion_dias": 12.0, "horas_mo": 201.6, "horas_eq": 0.0, "horas_totales": 201.6, "num_recursos": 3, "avance_pct": 0.0},
        {"item": "4.1.1", "capitulo": "4.0 Instalaciones & Eficiencia", "partida": "Instalación eléctrica LED y paneles fotovoltaicos", "unidad": "GL", "cantidad": 1.0, "precio_unitario": 14200000, "costo_total": 14200000, "duracion_dias": 14.0, "horas_mo": 235.2, "horas_eq": 16.8, "horas_totales": 252.0, "num_recursos": 3, "avance_pct": 0.0},
    ]
    recursos = [
        {"item": "1.1.1", "partida": "Instalación de faenas sustentables y cierre perimetral", "capitulo": "1.0 Trabajos Previos", "codigo": "MO-2", "recurso": "Maestro carpintero", "categoria": "Mano de Obra", "cantidad_partida": 1.0, "rendimiento": 4.0, "ocupacion_bruta": 4.0, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 4.0, "dias_ocupacion": 4.0, "horas_ocupacion": round(4.0 * hours_per_day, 2), "costo_unitario": 28333, "costo_total": 113332},
        {"item": "1.1.1", "partida": "Instalación de faenas sustentables y cierre perimetral", "capitulo": "1.0 Trabajos Previos", "codigo": "MO-1", "recurso": "Jornal", "categoria": "Mano de Obra", "cantidad_partida": 1.0, "rendimiento": 4.0, "ocupacion_bruta": 4.0, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 4.0, "dias_ocupacion": 4.0, "horas_ocupacion": round(4.0 * hours_per_day, 2), "costo_unitario": 21667, "costo_total": 86668},
        {"item": "1.1.1", "partida": "Instalación de faenas sustentables y cierre perimetral", "capitulo": "1.0 Trabajos Previos", "codigo": "MAQ-7", "recurso": "Camión pluma", "categoria": "Equipos", "cantidad_partida": 1.0, "rendimiento": 2.0, "ocupacion_bruta": 2.0, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 2.0, "dias_ocupacion": 2.0, "horas_ocupacion": round(2.0 * hours_per_day, 2), "costo_unitario": 280000, "costo_total": 560000},
        {"item": "1.3.2", "partida": "Replanteo, trazado y niveles topográficos", "capitulo": "1.0 Trabajos Previos", "codigo": "MO-14", "recurso": "Trazador", "categoria": "Mano de Obra", "cantidad_partida": 293.2, "rendimiento": 0.0375, "ocupacion_bruta": 10.995, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 10.995, "dias_ocupacion": 10.995, "horas_ocupacion": round(10.995 * hours_per_day, 2), "costo_unitario": 27000, "costo_total": 296865},
        {"item": "1.3.2", "partida": "Replanteo, trazado y niveles topográficos", "capitulo": "1.0 Trabajos Previos", "codigo": "MO-15", "recurso": "Ayudante trazador", "categoria": "Mano de Obra", "cantidad_partida": 293.2, "rendimiento": 0.0375, "ocupacion_bruta": 10.995, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 10.995, "dias_ocupacion": 10.995, "horas_ocupacion": round(10.995 * hours_per_day, 2), "costo_unitario": 23333, "costo_total": 256546},
        {"item": "1.3.2", "partida": "Replanteo, trazado y niveles topográficos", "capitulo": "1.0 Trabajos Previos", "codigo": "MAT-100", "recurso": "Barra de acero 8mm", "categoria": "Materiales", "cantidad_partida": 293.2, "rendimiento": 0.2, "ocupacion_bruta": 58.64, "unidad_recurso": "Kg", "perdida_factor": 1.05, "cantidad_total_recurso": 61.57, "dias_ocupacion": 0.0, "horas_ocupacion": 0.0, "costo_unitario": 498, "costo_total": 30663},
        {"item": "2.2", "partida": "Excavaciones y movimiento de tierra", "capitulo": "2.0 Obra Gruesa", "codigo": "MAQ-3", "recurso": "Retroexcavadora", "categoria": "Equipos", "cantidad_partida": 98.87, "rendimiento": 0.015, "ocupacion_bruta": 1.483, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 1.483, "dias_ocupacion": 1.483, "horas_ocupacion": round(1.483 * hours_per_day, 2), "costo_unitario": 220000, "costo_total": 326271},
        {"item": "2.2", "partida": "Excavaciones y movimiento de tierra", "capitulo": "2.0 Obra Gruesa", "codigo": "MAQ-2", "recurso": "Camión tolva 15 m3", "categoria": "Equipos", "cantidad_partida": 98.87, "rendimiento": 0.015, "ocupacion_bruta": 1.483, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 1.483, "dias_ocupacion": 1.483, "horas_ocupacion": round(1.483 * hours_per_day, 2), "costo_unitario": 250000, "costo_total": 370763},
        {"item": "2.2", "partida": "Excavaciones y movimiento de tierra", "capitulo": "2.0 Obra Gruesa", "codigo": "MO-1", "recurso": "Jornal", "categoria": "Mano de Obra", "cantidad_partida": 98.87, "rendimiento": 0.03, "ocupacion_bruta": 2.966, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 2.966, "dias_ocupacion": 2.966, "horas_ocupacion": round(2.966 * hours_per_day, 2), "costo_unitario": 21667, "costo_total": 64266},
        {"item": "2.3.2", "partida": "Moldajes de cimientos y sobrecimientos", "capitulo": "2.0 Obra Gruesa", "codigo": "MO-2", "recurso": "Maestro carpintero", "categoria": "Mano de Obra", "cantidad_partida": 204.3, "rendimiento": 0.033333, "ocupacion_bruta": 6.81, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 6.81, "dias_ocupacion": 6.81, "horas_ocupacion": round(6.81 * hours_per_day, 2), "costo_unitario": 28333, "costo_total": 192948},
        {"item": "2.3.2", "partida": "Moldajes de cimientos y sobrecimientos", "capitulo": "2.0 Obra Gruesa", "codigo": "MO-13", "recurso": "Ayudante carpintero", "categoria": "Mano de Obra", "cantidad_partida": 204.3, "rendimiento": 0.033333, "ocupacion_bruta": 6.81, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 6.81, "dias_ocupacion": 6.81, "horas_ocupacion": round(6.81 * hours_per_day, 2), "costo_unitario": 23000, "costo_total": 156630},
        {"item": "2.3.2", "partida": "Moldajes de cimientos y sobrecimientos", "capitulo": "2.0 Obra Gruesa", "codigo": "MO-1", "recurso": "Jornal", "categoria": "Mano de Obra", "cantidad_partida": 204.3, "rendimiento": 0.053333, "ocupacion_bruta": 10.896, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 10.896, "dias_ocupacion": 10.896, "horas_ocupacion": round(10.896 * hours_per_day, 2), "costo_unitario": 21667, "costo_total": 236084},
        {"item": "2.3.2", "partida": "Moldajes de cimientos y sobrecimientos", "capitulo": "2.0 Obra Gruesa", "codigo": "MAT-12", "recurso": "Terciado fenólico 18mm", "categoria": "Materiales", "cantidad_partida": 204.3, "rendimiento": 0.335931, "ocupacion_bruta": 68.631, "unidad_recurso": "Plancha", "perdida_factor": 1.05, "cantidad_total_recurso": 72.06, "dias_ocupacion": 0.0, "horas_ocupacion": 0.0, "costo_unitario": 20160, "costo_total": 1452778},
        {"item": "2.3.3", "partida": "Hormigón G-20 de fundaciones", "capitulo": "2.0 Obra Gruesa", "codigo": "MO-5", "recurso": "Concretero", "categoria": "Mano de Obra", "cantidad_partida": 52.31, "rendimiento": 0.088889, "ocupacion_bruta": 4.65, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 4.65, "dias_ocupacion": 4.65, "horas_ocupacion": round(4.65 * hours_per_day, 2), "costo_unitario": 28333, "costo_total": 131748},
        {"item": "2.3.3", "partida": "Hormigón G-20 de fundaciones", "capitulo": "2.0 Obra Gruesa", "codigo": "MO-1", "recurso": "Jornal", "categoria": "Mano de Obra", "cantidad_partida": 52.31, "rendimiento": 0.088889, "ocupacion_bruta": 4.65, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 4.65, "dias_ocupacion": 4.65, "horas_ocupacion": round(4.65 * hours_per_day, 2), "costo_unitario": 21667, "costo_total": 100752},
        {"item": "2.3.3", "partida": "Hormigón G-20 de fundaciones", "capitulo": "2.0 Obra Gruesa", "codigo": "MAQ-12", "recurso": "Trompo concretero", "categoria": "Equipos", "cantidad_partida": 52.31, "rendimiento": 0.057, "ocupacion_bruta": 2.982, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 2.982, "dias_ocupacion": 2.982, "horas_ocupacion": round(2.982 * hours_per_day, 2), "costo_unitario": 8990, "costo_total": 26808},
        {"item": "2.3.3", "partida": "Hormigón G-20 de fundaciones", "capitulo": "2.0 Obra Gruesa", "codigo": "MAT-96", "recurso": "Hormigón G-20 premezclado", "categoria": "Materiales", "cantidad_partida": 52.31, "rendimiento": 0.8, "ocupacion_bruta": 41.848, "unidad_recurso": "M3", "perdida_factor": 1.05, "cantidad_total_recurso": 43.94, "dias_ocupacion": 0.0, "horas_ocupacion": 0.0, "costo_unitario": 123755, "costo_total": 5437795},
        {"item": "2.8.1", "partida": "Estructura metálica y vigas laminadas", "capitulo": "2.0 Obra Gruesa", "codigo": "MO-16", "recurso": "Soldador calificado", "categoria": "Mano de Obra", "cantidad_partida": 6420.0, "rendimiento": 0.0028, "ocupacion_bruta": 17.976, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 17.976, "dias_ocupacion": 17.976, "horas_ocupacion": round(17.976 * hours_per_day, 2), "costo_unitario": 38000, "costo_total": 683088},
        {"item": "2.8.1", "partida": "Estructura metálica y vigas laminadas", "capitulo": "2.0 Obra Gruesa", "codigo": "MO-1", "recurso": "Jornal", "categoria": "Mano de Obra", "cantidad_partida": 6420.0, "rendimiento": 0.0028, "ocupacion_bruta": 17.976, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 17.976, "dias_ocupacion": 17.976, "horas_ocupacion": round(17.976 * hours_per_day, 2), "costo_unitario": 21667, "costo_total": 389486},
        {"item": "2.8.1", "partida": "Estructura metálica y vigas laminadas", "capitulo": "2.0 Obra Gruesa", "codigo": "MAQ-7", "recurso": "Camión pluma", "categoria": "Equipos", "cantidad_partida": 6420.0, "rendimiento": 0.00155, "ocupacion_bruta": 9.951, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 9.951, "dias_ocupacion": 9.951, "horas_ocupacion": round(9.951 * hours_per_day, 2), "costo_unitario": 280000, "costo_total": 2786280},
        {"item": "3.1.1", "partida": "Aislación térmica lana mineral y envolvente", "capitulo": "3.0 Terminaciones Sustentables", "codigo": "MO-2", "recurso": "Maestro carpintero", "categoria": "Mano de Obra", "cantidad_partida": 380.0, "rendimiento": 0.0315, "ocupacion_bruta": 11.97, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 11.97, "dias_ocupacion": 11.97, "horas_ocupacion": round(11.97 * hours_per_day, 2), "costo_unitario": 28333, "costo_total": 339146},
        {"item": "3.1.1", "partida": "Aislación térmica lana mineral y envolvente", "capitulo": "3.0 Terminaciones Sustentables", "codigo": "MO-13", "recurso": "Ayudante carpintero", "categoria": "Mano de Obra", "cantidad_partida": 380.0, "rendimiento": 0.0315, "ocupacion_bruta": 11.97, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 11.97, "dias_ocupacion": 11.97, "horas_ocupacion": round(11.97 * hours_per_day, 2), "costo_unitario": 23000, "costo_total": 275310},
        {"item": "4.1.1", "partida": "Instalación eléctrica LED y paneles fotovoltaicos", "capitulo": "4.0 Instalaciones & Eficiencia", "codigo": "MO-6", "recurso": "Maestro eléctrico", "categoria": "Mano de Obra", "cantidad_partida": 1.0, "rendimiento": 14.0, "ocupacion_bruta": 14.0, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 14.0, "dias_ocupacion": 14.0, "horas_ocupacion": round(14.0 * hours_per_day, 2), "costo_unitario": 35000, "costo_total": 490000},
        {"item": "4.1.1", "partida": "Instalación eléctrica LED y paneles fotovoltaicos", "capitulo": "4.0 Instalaciones & Eficiencia", "codigo": "MO-7", "recurso": "Ayudante eléctrico", "categoria": "Mano de Obra", "cantidad_partida": 1.0, "rendimiento": 14.0, "ocupacion_bruta": 14.0, "unidad_recurso": "Dia", "perdida_factor": 1.0, "cantidad_total_recurso": 14.0, "dias_ocupacion": 14.0, "horas_ocupacion": round(14.0 * hours_per_day, 2), "costo_unitario": 24000, "costo_total": 336000},
    ]
    meta = {
        "filename": "Datos Demo EcoConstruye (Sube tu .xlsx para reemplazar)",
        "proyecto": "Centro Comunitario Pedro del Río Zañartu",
        "ubicacion": "Pedro del Río Zañartu, Concepción",
        "modo": "Demo Integrado APU",
        "is_demo": True,
    }
    return finalize_schedule_and_matrices(partidas, recursos, meta, hours_per_day, start_date, overlap_factor=0.25)


def export_control_excel_bytes(control_data: dict[str, Any]) -> bytes:
    """Genera un archivo Excel descargable con Flujo de Trabajo, Recursos Detallados y Matriz Semanal."""
    df_partidas = pd.DataFrame(control_data["partidas"])
    df_recursos = pd.DataFrame(control_data["recursos"])

    # Construir matriz semanal en Python para hoja dedicada
    semanas = control_data["kpis"]["duracion_semanas"]
    matrix_rows: list[dict[str, Any]] = []
    grouped: dict[tuple[str, str], dict[str, Any]] = {}
    for r in control_data["recursos"]:
        key = (r["recurso"], r["categoria"])
        if key not in grouped:
            grouped[key] = {
                "Recurso": r["recurso"],
                "Categoría": r["categoria"],
                "Unidad": r["unidad_recurso"],
                "Total Horas (h)": 0.0,
                "Total Cantidad/Días": 0.0,
                "Costo Total ($)": 0.0,
            }
            for w in range(1, semanas + 1):
                grouped[key][f"Sem {w}"] = 0.0

        entry = grouped[key]
        entry["Total Horas (h)"] += r["horas_ocupacion"]
        entry["Total Cantidad/Días"] += r["cantidad_total_recurso"]
        entry["Costo Total ($)"] += r["costo_total"]

        ini = max(1, int(r.get("inicio_rel", 1)))
        fin = max(ini, int(r.get("fin_rel", ini)))
        span = fin - ini + 1
        val_total = r["horas_ocupacion"] if r["horas_ocupacion"] > 0 else r["cantidad_total_recurso"]
        per_day = val_total / span
        for d in range(ini, fin + 1):
            w_idx = min(semanas, ((d - 1) // 7) + 1)
            entry[f"Sem {w_idx}"] += per_day

    for val in grouped.values():
        for k in list(val.keys()):
            if k.startswith("Sem "):
                val[k] = round(val[k], 2)
        val["Total Horas (h)"] = round(val["Total Horas (h)"], 2)
        val["Total Cantidad/Días"] = round(val["Total Cantidad/Días"], 2)
        matrix_rows.append(val)

    df_matrix = pd.DataFrame(matrix_rows)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_partidas.to_excel(writer, sheet_name="Flujo_de_Trabajo", index=False)
        df_recursos.to_excel(writer, sheet_name="Ocupacion_Recursos_APU", index=False)
        df_matrix.to_excel(writer, sheet_name="Matriz_Flujo_Semanal", index=False)
    return output.getvalue()


# ---------------------------------------------------------------------------
# Descubrimiento opcional de archivos locales del proyecto
# ---------------------------------------------------------------------------
def discover_workspace_files() -> dict[str, list[Path]]:
    """Detecta archivos del proyecto en el directorio de trabajo actual."""
    root = Path(__file__).resolve().parent
    return {
        "xlsx": sorted(root.glob("*.xlsx")),
        "ifc": sorted(root.rglob("*.ifc")),
        "corp_docs": sorted([p for p in root.glob("*") if p.suffix.lower() in {".docx", ".pdf", ".png", ".jpg", ".jpeg"} and any(k in p.name.lower() for k in ["anexo_1", "anexo_2", "certificado", "sig_", "corporativo", "cheque"])]),
        "obra_docs": sorted([p for p in root.glob("*") if p.suffix.lower() in {".docx", ".pdf", ".png", ".jpg", ".jpeg"} and any(k in p.name.lower() for k in ["gantt", "objetivos", "procedimiento", "fechas", "seccion", "informe"])]),
    }


# ---------------------------------------------------------------------------
# Plantilla HTML/CSS/JS completa de la plataforma EcoConstruye
# ---------------------------------------------------------------------------
HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>EcoConstruye — Plataforma Corporativa, BIM 3D &amp; Control de Obra</title>
<link rel="preconnect" href="https://fonts.googleapis.com" />
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
<link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet" />
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<script type="importmap">
{
  "imports": {
    "three": "https://cdn.jsdelivr.net/npm/three@0.160.0/build/three.module.js",
    "three/addons/": "https://cdn.jsdelivr.net/npm/three@0.160.0/examples/jsm/",
    "web-ifc": "https://cdn.jsdelivr.net/npm/web-ifc@0.0.57/web-ifc-api.js"
  }
}
</script>
<style>
  :root {
    --forest: #0d3b2e;
    --emerald: #1b6b4a;
    --sage: #2e9e6b;
    --mint: #e8f5ee;
    --mint-soft: #f2f9f5;
    --sand: #f6f8f6;
    --card: #ffffff;
    --text: #182620;
    --muted: #576a61;
    --border: #d7e5dd;
    --amber: #d97706;
    --blue: #0284c7;
    --shadow: 0 10px 28px rgba(13, 59, 46, 0.08);
    --radius: 14px;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
    background: var(--sand);
    color: var(--text);
    line-height: 1.5;
    overflow-x: hidden;
  }
  /* Header & Navigation */
  .topbar {
    position: sticky; top: 0; z-index: 50;
    background: linear-gradient(120deg, var(--forest) 0%, #14533c 60%, var(--emerald) 100%);
    color: #fff;
    padding: 14px 26px;
    display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 14px;
    box-shadow: 0 4px 18px rgba(13, 59, 46, 0.22);
  }
  .brand {
    display: flex; align-items: center; gap: 12px;
  }
  .brand-logo {
    width: 42px; height: 42px; border-radius: 11px;
    background: rgba(255,255,255,0.16);
    border: 1px solid rgba(255,255,255,0.28);
    display: grid; place-items: center; font-size: 20px; font-weight: 800;
  }
  .brand h1 { font-size: 1.15rem; font-weight: 800; letter-spacing: -0.02em; }
  .brand span { font-size: 0.76rem; opacity: 0.85; display: block; }
  .nav-tabs {
    display: flex; gap: 8px; flex-wrap: wrap;
  }
  .nav-btn {
    border: 1px solid rgba(255,255,255,0.24);
    background: rgba(255,255,255,0.1);
    color: #fff; padding: 9px 16px; border-radius: 10px;
    font-weight: 600; font-size: 0.86rem; cursor: pointer;
    transition: all 0.2s ease;
  }
  .nav-btn:hover { background: rgba(255,255,255,0.22); }
  .nav-btn.active {
    background: #fff; color: var(--forest); border-color: #fff;
    box-shadow: 0 4px 12px rgba(0,0,0,0.15);
  }
  .status-strip {
    background: #fff; border-bottom: 1px solid var(--border);
    padding: 8px 26px; display: flex; flex-wrap: wrap; gap: 14px; align-items: center;
    font-size: 0.78rem; color: var(--muted);
  }
  .pill {
    display: inline-flex; align-items: center; gap: 6px;
    background: var(--mint-soft); color: var(--forest);
    border: 1px solid var(--border); border-radius: 999px;
    padding: 3px 10px; font-weight: 600;
  }
  .pill.warn { background: #fef3c7; color: #92400e; border-color: #fde68a; }
  .container { max-width: 1460px; margin: 0 auto; padding: 22px 24px 42px; }
  .section { display: none; animation: fadeIn 0.25s ease; }
  .section.active { display: block; }
  @keyframes fadeIn { from { opacity: 0; transform: translateY(6px); } to { opacity: 1; transform: translateY(0); } }

  /* Cards & Grids */
  .grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(340px, 1fr)); gap: 18px; }
  .grid-3 { display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 16px; }
  .grid-4 { display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 14px; }
  .card {
    background: var(--card); border: 1px solid var(--border);
    border-radius: var(--radius); padding: 20px; box-shadow: var(--shadow);
  }
  .card-title {
    font-size: 1.02rem; font-weight: 700; color: var(--forest);
    margin-bottom: 10px; display: flex; align-items: center; justify-content: space-between; gap: 8px;
  }
  .hero {
    background: linear-gradient(135deg, #0d3b2e 0%, #1b6b4a 58%, #2e9e6b 100%);
    color: #fff; border-radius: 18px; padding: 32px; margin-bottom: 22px;
    display: grid; grid-template-columns: 1.5fr 1fr; gap: 24px; align-items: center;
    box-shadow: 0 16px 36px rgba(13, 59, 46, 0.2);
  }
  @media (max-width: 900px) { .hero { grid-template-columns: 1fr; } }
  .hero-badge {
    display: inline-block; background: rgba(255,255,255,0.16);
    border: 1px solid rgba(255,255,255,0.3); border-radius: 999px;
    padding: 4px 12px; font-size: 0.76rem; font-weight: 700; margin-bottom: 10px;
  }
  .hero h2 { font-size: 1.85rem; line-height: 1.2; font-weight: 800; margin-bottom: 10px; }
  .hero p { font-size: 0.94rem; opacity: 0.92; margin-bottom: 16px; }
  .hero-metrics {
    display: grid; grid-template-columns: 1fr 1fr; gap: 12px;
  }
  .hero-stat {
    background: rgba(255,255,255,0.12); border: 1px solid rgba(255,255,255,0.2);
    border-radius: 12px; padding: 14px;
  }
  .hero-stat strong { font-size: 1.25rem; display: block; }
  .hero-stat span { font-size: 0.76rem; opacity: 0.85; }

  .service-icon {
    width: 42px; height: 42px; border-radius: 10px; background: var(--mint);
    color: var(--emerald); display: grid; place-items: center; font-size: 1.25rem;
    margin-bottom: 10px;
  }
  .kpi-card {
    background: #fff; border: 1px solid var(--border); border-left: 4px solid var(--sage);
    border-radius: 12px; padding: 15px 16px; box-shadow: 0 4px 14px rgba(13,59,46,0.05);
  }
  .kpi-label { font-size: 0.75rem; font-weight: 700; color: var(--muted); text-transform: uppercase; letter-spacing: 0.04em; }
  .kpi-value { font-size: 1.45rem; font-weight: 800; color: var(--forest); margin: 4px 0; font-variant-numeric: tabular-nums; }
  .kpi-sub { font-size: 0.76rem; color: var(--muted); }

  /* Galleries */
  .gallery-grid {
    display: grid; grid-template-columns: repeat(auto-fill, minmax(230px, 1fr)); gap: 14px;
  }
  .doc-card {
    border: 1px solid var(--border); border-radius: 12px; overflow: hidden;
    background: #fff; display: flex; flex-direction: column;
    transition: transform 0.15s ease, box-shadow 0.15s ease;
  }
  .doc-card:hover { transform: translateY(-2px); box-shadow: 0 8px 20px rgba(13,59,46,0.12); }
  .doc-thumb {
    height: 150px; background: var(--mint-soft); display: grid; place-items: center;
    overflow: hidden; border-bottom: 1px solid var(--border); cursor: pointer;
  }
  .doc-thumb img { width: 100%; height: 100%; object-fit: cover; }
  .doc-body { padding: 12px; flex: 1; display: flex; flex-direction: column; justify-content: space-between; gap: 8px; }
  .doc-name { font-size: 0.84rem; font-weight: 700; word-break: break-word; color: var(--text); }
  .doc-meta { font-size: 0.73rem; color: var(--muted); display: flex; justify-content: space-between; }
  .btn-sm {
    padding: 6px 11px; border-radius: 8px; border: 1px solid var(--border);
    background: var(--mint-soft); color: var(--forest); font-weight: 600;
    font-size: 0.76rem; cursor: pointer; text-decoration: none; display: inline-flex; align-items: center; gap: 5px;
  }
  .btn-sm:hover { background: var(--emerald); color: #fff; border-color: var(--emerald); }
  .btn-primary {
    padding: 8px 14px; border-radius: 9px; border: none;
    background: var(--emerald); color: #fff; font-weight: 700; font-size: 0.82rem; cursor: pointer;
  }
  .btn-primary:hover { background: var(--forest); }

  /* BIM Viewer */
  .bim-layout { display: grid; grid-template-columns: 1fr 310px; gap: 16px; }
  @media (max-width: 1050px) { .bim-layout { grid-template-columns: 1fr; } }
  .bim-stage {
    position: relative; height: 540px; border-radius: 14px; overflow: hidden;
    background: radial-gradient(circle at top, #1f3d33 0%, #0d1f19 100%);
    border: 1px solid var(--border);
  }
  #bim-canvas-container { width: 100%; height: 100%; }
  .bim-toolbar {
    position: absolute; top: 12px; left: 12px; right: 12px; z-index: 10;
    display: flex; flex-wrap: wrap; gap: 6px; pointer-events: none;
  }
  .bim-toolbar > * { pointer-events: auto; }
  .bim-btn {
    background: rgba(13, 59, 46, 0.84); backdrop-filter: blur(6px);
    color: #fff; border: 1px solid rgba(255,255,255,0.22); border-radius: 8px;
    padding: 6px 10px; font-size: 0.75rem; font-weight: 600; cursor: pointer;
  }
  .bim-btn:hover, .bim-btn.active { background: var(--sage); border-color: #fff; }
  .bim-hud {
    position: absolute; bottom: 12px; left: 12px; z-index: 10;
    background: rgba(15, 31, 25, 0.82); color: #d1fae5; padding: 7px 12px;
    border-radius: 8px; font-size: 0.75rem; border: 1px solid rgba(255,255,255,0.16);
  }
  .bim-side {
    background: #fff; border: 1px solid var(--border); border-radius: 14px;
    padding: 15px; display: flex; flex-direction: column; gap: 12px; max-height: 540px; overflow-y: auto;
  }

  /* Sub-tabs & Tables */
  .subtabs { display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 16px; }
  .subtab-btn {
    padding: 9px 15px; border-radius: 10px; border: 1px solid var(--border);
    background: #fff; color: var(--muted); font-weight: 700; font-size: 0.84rem; cursor: pointer;
  }
  .subtab-btn.active { background: var(--forest); color: #fff; border-color: var(--forest); }
  .subpanel { display: none; }
  .subpanel.active { display: block; }
  .filter-bar {
    display: flex; flex-wrap: wrap; gap: 10px; align-items: center;
    background: #fff; border: 1px solid var(--border); border-radius: 12px;
    padding: 12px 14px; margin-bottom: 14px;
  }
  .filter-bar input, .filter-bar select {
    padding: 7px 10px; border: 1px solid var(--border); border-radius: 8px;
    font-family: inherit; font-size: 0.82rem; color: var(--text); background: #fff;
  }
  .table-wrap {
    overflow: auto; max-height: 540px; border: 1px solid var(--border);
    border-radius: 12px; background: #fff;
  }
  table { width: 100%; border-collapse: collapse; font-size: 0.8rem; font-variant-numeric: tabular-nums; }
  th {
    position: sticky; top: 0; z-index: 5; background: #eef6f1; color: var(--forest);
    font-weight: 700; text-align: left; padding: 9px 10px; border-bottom: 2px solid var(--border);
    white-space: nowrap;
  }
  td {
    padding: 8px 10px; border-bottom: 1px solid #edf3ef; vertical-align: middle;
  }
  tr:hover td { background: #f8fcfa; }
  .sticky-col { position: sticky; left: 0; background: #fff; z-index: 3; font-weight: 700; border-right: 1px solid var(--border); }
  th.sticky-col { z-index: 7; background: #eef6f1; }
  .num { text-align: right; white-space: nowrap; }
  .badge {
    display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 0.72rem; font-weight: 700;
  }
  .b-mo { background: #dcfce7; color: #166534; }
  .b-eq { background: #fef3c7; color: #92400e; }
  .b-mat { background: #e0f2fe; color: #075985; }
  .b-sub { background: #f3e8ff; color: #6b21a8; }

  .gantt-cell { min-width: 140px; }
  .gantt-track {
    position: relative; height: 12px; background: #e8f1ec; border-radius: 999px; overflow: hidden;
  }
  .gantt-bar {
    position: absolute; top: 0; bottom: 0; background: linear-gradient(90deg, var(--emerald), var(--sage));
    border-radius: 999px;
  }
  .chart-box { position: relative; height: 310px; }

  /* Modal */
  .modal {
    display: none; position: fixed; inset: 0; z-index: 100;
    background: rgba(10, 26, 20, 0.75); backdrop-filter: blur(4px);
    align-items: center; justify-content: center; padding: 20px;
  }
  .modal.open { display: flex; }
  .modal-card {
    background: #fff; border-radius: 16px; width: min(920px, 95vw); max-height: 90vh;
    display: flex; flex-direction: column; overflow: hidden; box-shadow: 0 24px 60px rgba(0,0,0,0.35);
  }
  .modal-head {
    padding: 14px 18px; background: var(--forest); color: #fff;
    display: flex; justify-content: space-between; align-items: center;
  }
  .modal-body { padding: 18px; overflow: auto; flex: 1; }
  .empty-state {
    text-align: center; padding: 30px 18px; border: 2px dashed var(--border);
    border-radius: 12px; color: var(--muted); background: var(--mint-soft);
  }
</style>
</head>
<body>

<header class="topbar">
  <div class="brand">
    <div class="brand-logo">🌿</div>
    <div>
      <h1>EcoConstruye</h1>
      <span>Construcción Sustentable · Gestión BIM 3D · Control de Obra</span>
    </div>
  </div>
  <nav class="nav-tabs" id="main-nav">
    <button class="nav-btn active" data-section="sec-inicio">1. Inicio / Empresa</button>
    <button class="nav-btn" data-section="sec-bim">2. Proyecto &amp; Visor BIM 3D</button>
    <button class="nav-btn" data-section="sec-control">3. Control de Obra y Recursos</button>
  </nav>
</header>

<div class="status-strip" id="status-strip"></div>

<main class="container">
  <!-- ==================== SECCIÓN 1: INICIO / EMPRESA ==================== -->
  <section id="sec-inicio" class="section active">
    <div class="hero">
      <div>
        <span class="hero-badge">RUT 76.543.210-3 · Concepción, Región del Biobío, Chile</span>
        <h2>Construcción Sustentable, Ingeniería BIM y Eficiencia de Obra</h2>
        <p>
          <strong>EcoConstruye</strong> diseña, ejecuta y supervisa infraestructura comunitaria y edificación sostenible
          bajo estándares de Sistema Integrado de Gestión (Calidad ISO 9001, Medio Ambiente ISO 14001 y Seguridad SST),
          integrando planificación de recursos, control presupuestario y coordinación BIM 3D.
        </p>
        <div style="display:flex; flex-wrap:wrap; gap:10px;">
          <button class="btn-primary" style="background:#fff; color:var(--forest);" onclick="switchSection('sec-bim')">Explorar Visor BIM 3D →</button>
          <button class="btn-primary" style="background:rgba(255,255,255,0.16); border:1px solid rgba(255,255,255,0.35);" onclick="switchSection('sec-control')">Ver Control de Recursos →</button>
        </div>
      </div>
      <div class="hero-metrics">
        <div class="hero-stat"><strong>$75.000.000</strong><span>Capital Representado</span></div>
        <div class="hero-stat"><strong>240–270 días</strong><span>Plazo Licitación Obra</span></div>
        <div class="hero-stat"><strong>SIG 360°</strong><span>Calidad · Ambiente · SST</span></div>
        <div class="hero-stat"><strong>BIM + APU</strong><span>Trazabilidad en Tiempo Real</span></div>
      </div>
    </div>

    <h3 style="color:var(--forest); margin-bottom:12px; font-size:1.08rem;">Servicios Corporativos</h3>
    <div class="grid-4" style="margin-bottom:20px;">
      <div class="card">
        <div class="service-icon">🏗️</div>
        <div class="card-title">Edificación Sustentable</div>
        <p style="font-size:0.84rem; color:var(--muted);">Ejecución de obras públicas y comunitarias con eficiencia energética, envolvente térmica y gestión de residuos.</p>
      </div>
      <div class="card">
        <div class="service-icon">🧊</div>
        <div class="card-title">Coordinación BIM 3D</div>
        <p style="font-size:0.84rem; color:var(--muted);">Integración de especialidades (ARQ, EST, ELEC, SAN, AP, TOP) en modelos federados IFC para detección temprana.</p>
      </div>
      <div class="card">
        <div class="service-icon">📋</div>
        <div class="card-title">Inspección Técnica (ITO)</div>
        <p style="font-size:0.84rem; color:var(--muted);">Supervisión técnica de obras, control documental, aseguramiento de calidad y verificación de cumplimiento contractual.</p>
      </div>
      <div class="card">
        <div class="service-icon">🌳</div>
        <div class="card-title">Paisajismo &amp; Urbanización</div>
        <p style="font-size:0.84rem; color:var(--muted);">Diseño de espacios públicos accesibles, trasplante responsable de especies arbóreas y drenaje sustentable.</p>
      </div>
    </div>

    <div class="grid-2" style="margin-bottom:20px;">
      <div class="card">
        <div class="card-title">Misión &amp; Visión <span>🌱</span></div>
        <p style="font-size:0.86rem; margin-bottom:10px;">
          <strong>Misión:</strong> Ejecutar proyectos constructivos de alto impacto social y ambiental en la Región del Biobío,
          combinando rigor técnico en costos y programación con prácticas sostenibles y seguridad laboral cero accidentes.
        </p>
        <p style="font-size:0.86rem; color:var(--muted);">
          <strong>Visión:</strong> Consolidarnos como referente regional en construcción sustentable digitalizada mediante BIM y analítica
          transparente de recursos en obra.
        </p>
      </div>
      <div class="card">
        <div class="card-title">Identificación &amp; Equipo Directivo <span>👥</span></div>
        <div style="font-size:0.83rem; display:grid; gap:6px;">
          <div><strong>Domicilio:</strong> Collao 1202, Concepción · <strong>Tel:</strong> +56 9 89545625 · <strong>Email:</strong> licitaciones@ecoconstruye.cl</div>
          <div><strong>Gerente General:</strong> Daniela Belén Silva Escalona (Representante Legal)</div>
          <div><strong>Administración de Proyecto:</strong> Valeska Eugenia Recabal Hermosilla</div>
          <div><strong>Jefe de Obras / Terreno:</strong> Fernando José Medina Alegría</div>
          <div><strong>Inspección Técnica (ITO):</strong> Yamilla Estela Riquelme Gajardo</div>
          <div><strong>Encargada de Sustentabilidad:</strong> Catalina Novoa</div>
        </div>
      </div>
    </div>

    <div class="card">
      <div class="card-title">
        <span>Galería de Documentación Corporativa Subida</span>
        <span class="pill" id="corp-count-badge">0 archivos</span>
      </div>
      <div id="corp-gallery"></div>
    </div>
  </section>

  <!-- ==================== SECCIÓN 2: PROYECTO & VISOR BIM 3D ==================== -->
  <section id="sec-bim" class="section">
    <div class="card" style="margin-bottom:18px;">
      <div class="card-title">
        <span>Ficha Técnica de la Obra Actual</span>
        <span class="pill" id="project-code-badge">Licitación SIM-CCPDRZ-2026-01</span>
      </div>
      <div class="grid-4" id="project-tech-grid"></div>
    </div>

    <div class="card" style="margin-bottom:18px;">
      <div class="card-title">
        <span>Visor BIM 3D Interactivo (.IFC · Three.js + web-ifc)</span>
        <div style="display:flex; gap:8px; align-items:center;">
          <label class="btn-sm" style="cursor:pointer;">
            📂 Cargar .ifc local rápido
            <input type="file" id="quick-ifc-input" accept=".ifc" style="display:none;" />
          </label>
          <span class="pill" id="ifc-schema-pill">Esperando IFC</span>
        </div>
      </div>
      <div class="bim-layout">
        <div class="bim-stage">
          <div class="bim-toolbar">
            <button class="bim-btn" id="btn-fit">🎯 Ajustar Vista</button>
            <button class="bim-btn" id="btn-iso">Isométrica</button>
            <button class="bim-btn" id="btn-top">Planta</button>
            <button class="bim-btn" id="btn-front">Alzado</button>
            <button class="bim-btn" id="btn-wire">Wireframe</button>
            <button class="bim-btn" id="btn-xray">Rayos X</button>
            <button class="bim-btn" id="btn-spin">Auto-Rotar</button>
            <div style="background:rgba(13,59,46,0.84); color:#fff; padding:4px 9px; border-radius:8px; font-size:0.74rem; display:flex; align-items:center; gap:6px; border:1px solid rgba(255,255,255,0.2);">
              <span>Corte Y:</span>
              <input type="range" id="clip-slider" min="0" max="100" value="100" style="width:90px;" />
            </div>
          </div>
          <div id="bim-canvas-container"></div>
          <div class="bim-hud" id="bim-hud">Inicializando motor 3D...</div>
        </div>
        <aside class="bim-side">
          <div>
            <strong style="color:var(--forest); font-size:0.88rem;">Inspector de Elemento BIM</strong>
            <div id="bim-inspector" style="font-size:0.79rem; color:var(--muted); margin-top:6px; padding:10px; background:var(--mint-soft); border-radius:8px; border:1px solid var(--border);">
              Haz clic sobre cualquier elemento 3D en el visor para inspeccionar su clase IFC, ExpressID y propiedades.
            </div>
          </div>
          <div>
            <strong style="color:var(--forest); font-size:0.88rem;">Resumen del Modelo IFC</strong>
            <div id="bim-summary" style="font-size:0.78rem; color:var(--muted); margin-top:6px;"></div>
          </div>
          <div>
            <strong style="color:var(--forest); font-size:0.88rem;">Filtros por Categoría IFC</strong>
            <div id="bim-categories" style="display:flex; flex-direction:column; gap:4px; margin-top:6px; font-size:0.78rem;"></div>
          </div>
        </aside>
      </div>
    </div>

    <div class="card">
      <div class="card-title">
        <span>Galería de Avances de Obra &amp; Documentos Técnicos Subidos</span>
        <span class="pill" id="obra-count-badge">0 archivos</span>
      </div>
      <div id="obra-gallery"></div>
    </div>
  </section>

  <!-- ==================== SECCIÓN 3: CONTROL DE OBRA Y RECURSOS ==================== -->
  <section id="sec-control" class="section">
    <div class="subtabs">
      <button class="subtab-btn active" data-sub="sub-workflow">📋 Tabla de Flujo de Trabajo</button>
      <button class="subtab-btn" data-sub="sub-resources">📊 Tabla de Flujo de Recursos (Matriz Temporal)</button>
      <button class="subtab-btn" data-sub="sub-dashboard">📈 Dashboard Gráfico &amp; Exportación</button>
    </div>

    <!-- Subpanel 3A: Tabla de Flujo de Trabajo -->
    <div id="sub-workflow" class="subpanel active">
      <div class="filter-bar">
        <input type="text" id="wf-search" placeholder="Buscar ítem o partida..." style="min-width:240px;" />
        <select id="wf-cap-filter"><option value="ALL">Todos los Capítulos</option></select>
        <span class="pill" id="wf-summary-pill">0 partidas</span>
        <span style="margin-left:auto; font-size:0.77rem; color:var(--muted);">
          Cálculo base: <strong>Ocupación = Cantidad × Rendimiento</strong> · Puedes ajustar % Avance en la tabla
        </span>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Ítem</th>
              <th>Capítulo</th>
              <th>Partida</th>
              <th>Unid.</th>
              <th class="num">Cantidad</th>
              <th class="num">Duración (días)</th>
              <th class="num">Ocup. Total (h)</th>
              <th class="num">Inicio / Fin Rel.</th>
              <th>Fechas Est.</th>
              <th>Línea de Tiempo (Gantt)</th>
              <th class="num">% Avance</th>
              <th class="num">Costo Directo ($)</th>
            </tr>
          </thead>
          <tbody id="wf-tbody"></tbody>
        </table>
      </div>
    </div>

    <!-- Subpanel 3B: Tabla de Flujo de Recursos -->
    <div id="sub-resources" class="subpanel">
      <div class="filter-bar">
        <label style="font-size:0.8rem; font-weight:700;">Escala:
          <select id="rm-scale">
            <option value="semanas">Semanas</option>
            <option value="meses">Meses</option>
            <option value="dias">Días</option>
          </select>
        </label>
        <label style="font-size:0.8rem; font-weight:700;">Métrica:
          <select id="rm-metric">
            <option value="horas">Horas (h)</option>
            <option value="unidades">Unidades / Días-Rec</option>
            <option value="costo">Costo ($)</option>
          </select>
        </label>
        <label style="font-size:0.8rem; font-weight:700;">Categoría:
          <select id="rm-cat">
            <option value="ALL">Todas las Categorías</option>
            <option value="Mano de Obra">Mano de Obra</option>
            <option value="Equipos">Equipos</option>
            <option value="Materiales">Materiales</option>
            <option value="Subcontratos">Subcontratos</option>
          </select>
        </label>
        <input type="text" id="rm-search" placeholder="Filtrar recurso..." />
        <button class="btn-sm" onclick="exportResourceMatrixCSV()">⬇ Exportar Matriz CSV</button>
      </div>
      <div class="table-wrap">
        <table id="rm-table">
          <thead id="rm-thead"></thead>
          <tbody id="rm-tbody"></tbody>
        </table>
      </div>
    </div>

    <!-- Subpanel 3C: Dashboard Gráfico -->
    <div id="sub-dashboard" class="subpanel">
      <div class="filter-bar">
        <label style="font-size:0.8rem; font-weight:700;">Capítulo / Partida:
          <select id="dash-cap"><option value="ALL">Todos los Capítulos</option></select>
        </label>
        <label style="font-size:0.8rem; font-weight:700;">Categoría Recurso:
          <select id="dash-cat">
            <option value="ALL">Todas</option>
            <option value="Mano de Obra">Mano de Obra</option>
            <option value="Equipos">Equipos</option>
            <option value="Materiales">Materiales</option>
          </select>
        </label>
        <label style="font-size:0.8rem; font-weight:700;">Recurso específico:
          <select id="dash-res"><option value="ALL">Todos los Recursos</option></select>
        </label>
        <div style="margin-left:auto; display:flex; gap:8px; flex-wrap:wrap;">
          <button class="btn-primary" onclick="exportFullExcel()">⬇ Exportar Excel (.xlsx)</button>
          <button class="btn-sm" onclick="exportWorkflowCSV()">⬇ Flujo Trabajo (.csv)</button>
          <button class="btn-sm" onclick="exportResourceMatrixCSV()">⬇ Flujo Recursos (.csv)</button>
        </div>
      </div>

      <div class="grid-4" id="dash-kpis" style="margin-bottom:16px;"></div>

      <div class="grid-2" style="margin-bottom:16px;">
        <div class="card">
          <div class="card-title">Curva Temporal de Ocupación (Horas MO vs Equipos)</div>
          <div class="chart-box"><canvas id="chart-temporal"></canvas></div>
        </div>
        <div class="card">
          <div class="card-title">Top 10 Recursos por Ocupación / Cantidad</div>
          <div class="chart-box"><canvas id="chart-top-res"></canvas></div>
        </div>
      </div>
      <div class="grid-2">
        <div class="card">
          <div class="card-title">Distribución de Presupuesto Directo por Capítulo</div>
          <div class="chart-box"><canvas id="chart-chapters"></canvas></div>
        </div>
        <div class="card">
          <div class="card-title">Curva S Acumulada (% Costo vs % Avance Programado)</div>
          <div class="chart-box"><canvas id="chart-scurve"></canvas></div>
        </div>
      </div>
    </div>
  </section>
</main>

<!-- Modal para previsualizar imágenes, PDFs y documentos -->
<div class="modal" id="preview-modal">
  <div class="modal-card">
    <div class="modal-head">
      <strong id="modal-title">Vista previa</strong>
      <button class="bim-btn" onclick="closeModal()">✕ Cerrar</button>
    </div>
    <div class="modal-body" id="modal-body"></div>
  </div>
</div>

<script>
const APP_DATA = __ECO_DATA_JSON__;

const fmtCLP = (n) => "$" + Math.round(n || 0).toLocaleString("es-CL");
const fmtNum = (n, d = 1) => Number(n || 0).toLocaleString("es-CL", { minimumFractionDigits: d, maximumFractionDigits: d });

// ------------------- Navegación principal y subtabs -------------------
function switchSection(secId) {
  document.querySelectorAll(".section").forEach(s => s.classList.remove("active"));
  document.querySelectorAll(".nav-btn").forEach(b => b.classList.remove("active"));
  document.getElementById(secId).classList.add("active");
  const btn = document.querySelector(`.nav-btn[data-section="${secId}"]`);
  if (btn) btn.classList.add("active");
  if (secId === "sec-bim" && window.__bimResize) {
    setTimeout(window.__bimResize, 60);
  }
  if (secId === "sec-control") {
    renderDashboard();
  }
}

document.querySelectorAll(".nav-btn").forEach(btn => {
  btn.addEventListener("click", () => switchSection(btn.dataset.section));
});

document.querySelectorAll(".subtab-btn").forEach(btn => {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".subtab-btn").forEach(b => b.classList.remove("active"));
    document.querySelectorAll(".subpanel").forEach(p => p.classList.remove("active"));
    btn.classList.add("active");
    document.getElementById(btn.dataset.sub).classList.add("active");
    if (btn.dataset.sub === "sub-dashboard") renderDashboard();
  });
});

// ------------------- Barra de estado -------------------
function renderStatusStrip() {
  const c = APP_DATA.control;
  const ifc = APP_DATA.ifc;
  const el = document.getElementById("status-strip");
  el.innerHTML = `
    <span class="pill ${c.meta.is_demo ? 'warn' : ''}">📊 Excel: ${c.meta.filename} (${c.kpis.total_partidas} partidas)</span>
    <span class="pill ${ifc.loaded ? '' : 'warn'}">🧊 BIM IFC: ${ifc.loaded ? ifc.filename + ' (' + ifc.size_mb + ' MB)' : 'Modo Demo 3D'}</span>
    <span class="pill">📁 Docs Corporativos: ${APP_DATA.corp_docs.length}</span>
    <span class="pill">🏗️ Docs Obra: ${APP_DATA.obra_docs.length}</span>
    <span style="margin-left:auto;">Jornada configurada: <strong>${c.kpis.jornada_horas} h/día</strong> · Inicio: <strong>${c.kpis.fecha_inicio_obra}</strong></span>
  `;
}

// ------------------- Galerías y Modal -------------------
function openModalDoc(doc) {
  document.getElementById("modal-title").textContent = `${doc.name} (${doc.ext} · ${doc.size_kb} KB)`;
  const body = document.getElementById("modal-body");
  if (doc.kind === "image") {
    body.innerHTML = `<img src="${doc.data_url}" style="max-width:100%; border-radius:10px; display:block; margin:0 auto;" />`;
  } else if (doc.kind === "pdf" && doc.data_url) {
    body.innerHTML = `<iframe src="${doc.data_url}" style="width:100%; height:70vh; border:none; border-radius:8px;"></iframe>`;
  } else {
    body.innerHTML = `<pre style="white-space:pre-wrap; font-family:inherit; font-size:0.85rem; line-height:1.55; background:#f8faf9; padding:16px; border-radius:10px; border:1px solid var(--border);">${(doc.preview_text || "Sin vista previa disponible.").replace(/</g, "&lt;")}</pre>`;
  }
  document.getElementById("preview-modal").classList.add("open");
}

function closeModal() {
  document.getElementById("preview-modal").classList.remove("open");
}
document.getElementById("preview-modal").addEventListener("click", (e) => {
  if (e.target.id === "preview-modal") closeModal();
});

function renderGallery(containerId, badgeId, docs, emptyHint) {
  const container = document.getElementById(containerId);
  document.getElementById(badgeId).textContent = `${docs.length} archivo(s)`;
  if (!docs.length) {
    container.innerHTML = `<div class="empty-state"><strong>Aún no hay archivos cargados aquí.</strong><br/><span style="font-size:0.82rem;">${emptyHint}</span></div>`;
    return;
  }
  container.innerHTML = `<div class="gallery-grid">${docs.map((d, i) => {
    const icon = d.kind === "pdf" ? "📕" : d.kind === "doc" ? "📘" : "📄";
    const thumb = d.kind === "image"
      ? `<img src="${d.data_url}" alt="${d.name}" />`
      : `<div style="text-align:center; padding:12px;"><div style="font-size:2.2rem;">${icon}</div><div style="font-size:0.75rem; font-weight:700; color:var(--forest); margin-top:4px;">${d.ext}</div></div>`;
    const dl = d.data_url ? `<a class="btn-sm" href="${d.data_url}" download="${d.name}">⬇ Descargar</a>` : "";
    return `
      <div class="doc-card">
        <div class="doc-thumb" data-gal="${containerId}" data-idx="${i}">${thumb}</div>
        <div class="doc-body">
          <div class="doc-name">${d.name}</div>
          <div class="doc-meta"><span>${d.ext}</span><span>${d.size_kb} KB</span></div>
          <div style="display:flex; gap:6px; flex-wrap:wrap;">
            <button class="btn-sm" onclick="openDocByRef('${containerId}', ${i})">👁 Ver</button>
            ${dl}
          </div>
        </div>
      </div>`;
  }).join("")}</div>`;
  container.querySelectorAll(".doc-thumb").forEach(el => {
    el.addEventListener("click", () => openDocByRef(el.dataset.gal, Number(el.dataset.idx)));
  });
}

window.openDocByRef = (containerId, idx) => {
  const list = containerId === "corp-gallery" ? APP_DATA.corp_docs : APP_DATA.obra_docs;
  if (list[idx]) openModalDoc(list[idx]);
};

// ------------------- Ficha Técnica del Proyecto -------------------
function renderProjectSheet() {
  const c = APP_DATA.control;
  const ifc = APP_DATA.ifc;
  document.getElementById("ifc-schema-pill").textContent = ifc.schema;
  document.getElementById("project-tech-grid").innerHTML = `
    <div class="kpi-card"><div class="kpi-label">Proyecto</div><div class="kpi-value" style="font-size:1.02rem;">${c.meta.proyecto}</div><div class="kpi-sub">${c.meta.ubicacion}</div></div>
    <div class="kpi-card"><div class="kpi-label">Presupuesto Directo</div><div class="kpi-value">${fmtCLP(c.kpis.presupuesto_directo)}</div><div class="kpi-sub">${c.kpis.total_partidas} partidas activas</div></div>
    <div class="kpi-card"><div class="kpi-label">Plazo &amp; Ocupación</div><div class="kpi-value">${c.kpis.duracion_obra_dias} días</div><div class="kpi-sub">${fmtNum(c.kpis.horas_totales, 0)} h totales (MO + Equipos)</div></div>
    <div class="kpi-card"><div class="kpi-label">Modelo BIM IFC</div><div class="kpi-value" style="font-size:1.02rem;">${ifc.loaded ? ifc.schema : "Demo 3D"}</div><div class="kpi-sub">${ifc.loaded ? ifc.total_entities.toLocaleString("es-CL") + " entidades STEP" : "Sube un .ifc en el panel"}</div></div>
  `;
}

// ------------------- Flujo de Trabajo -------------------
function populateFilters() {
  const caps = Array.from(new Set(APP_DATA.control.partidas.map(p => p.capitulo)));
  ["wf-cap-filter", "dash-cap"].forEach(id => {
    const sel = document.getElementById(id);
    sel.innerHTML = `<option value="ALL">Todos los Capítulos (${caps.length})</option>` +
      caps.map(c => `<option value="${c}">${c}</option>`).join("");
  });
  const resNames = Array.from(new Set(APP_DATA.control.recursos.map(r => r.recurso))).sort();
  document.getElementById("dash-res").innerHTML = `<option value="ALL">Todos los Recursos (${resNames.length})</option>` +
    resNames.map(r => `<option value="${r}">${r}</option>`).join("");
}

function renderWorkflowTable() {
  const q = document.getElementById("wf-search").value.trim().toLowerCase();
  const cap = document.getElementById("wf-cap-filter").value;
  const totalDias = Math.max(1, APP_DATA.control.kpis.duracion_obra_dias);
  const filtered = APP_DATA.control.partidas.filter(p => {
    if (cap !== "ALL" && p.capitulo !== cap) return false;
    if (q && !(p.item.toLowerCase().includes(q) || p.partida.toLowerCase().includes(q) || p.capitulo.toLowerCase().includes(q))) return false;
    return true;
  });

  document.getElementById("wf-summary-pill").textContent = `${filtered.length} partidas mostradas`;
  const tbody = document.getElementById("wf-tbody");
  tbody.innerHTML = filtered.map((p) => {
    const leftPct = ((p.inicio_rel - 1) / totalDias) * 100;
    const widthPct = Math.max(2, ((p.fin_rel - p.inicio_rel + 1) / totalDias) * 100);
    return `
      <tr>
        <td><strong>${p.item}</strong></td>
        <td style="font-size:0.74rem; color:var(--muted); max-width:170px;">${p.capitulo}</td>
        <td style="min-width:220px;">${p.partida}</td>
        <td>${p.unidad}</td>
        <td class="num">${fmtNum(p.cantidad, 2)}</td>
        <td class="num"><strong>${fmtNum(p.duracion_dias, 1)} d</strong></td>
        <td class="num">${fmtNum(p.horas_totales, 1)} h</td>
        <td class="num">D${p.inicio_rel} – D${p.fin_rel}</td>
        <td style="white-space:nowrap; font-size:0.74rem;">${p.fecha_inicio} → ${p.fecha_fin}</td>
        <td class="gantt-cell">
          <div class="gantt-track" title="D${p.inicio_rel} a D${p.fin_rel}">
            <div class="gantt-bar" style="left:${leftPct.toFixed(1)}%; width:${Math.min(100 - leftPct, widthPct).toFixed(1)}%;"></div>
          </div>
        </td>
        <td class="num">
          <input type="number" min="0" max="100" step="5" value="${p.avance_pct}"
            style="width:58px; padding:3px 5px; border:1px solid var(--border); border-radius:6px; text-align:right;"
            onchange="updatePartidaAvance('${p.item}', this.value)" />
        </td>
        <td class="num">${fmtCLP(p.costo_total)}</td>
      </tr>`;
  }).join("");
}

window.updatePartidaAvance = (item, val) => {
  const p = APP_DATA.control.partidas.find(x => x.item === item);
  if (p) {
    p.avance_pct = Math.max(0, Math.min(100, Number(val) || 0));
    renderDashboard();
  }
};

// ------------------- Matriz Temporal de Flujo de Recursos -------------------
function buildResourceMatrixData(scale, metric, catFilter, searchQ) {
  const totalDias = Math.max(1, APP_DATA.control.kpis.duracion_obra_dias);
  let numCols = 1;
  let colPrefix = "Sem ";
  let stepDays = 7;
  if (scale === "dias") {
    numCols = Math.min(totalDias, 120); // límite visual razonable para tabla diaria
    colPrefix = "D";
    stepDays = 1;
  } else if (scale === "meses") {
    numCols = Math.max(1, Math.ceil(totalDias / 30));
    colPrefix = "Mes ";
    stepDays = 30;
  } else {
    numCols = Math.max(1, Math.ceil(totalDias / 7));
    colPrefix = "Sem ";
    stepDays = 7;
  }

  const map = new Map();
  APP_DATA.control.recursos.forEach(r => {
    if (catFilter !== "ALL" && r.categoria !== catFilter) return;
    if (searchQ && !(r.recurso.toLowerCase().includes(searchQ) || r.codigo.toLowerCase().includes(searchQ))) return;

    const key = `${r.recurso}__${r.categoria}`;
    if (!map.has(key)) {
      map.set(key, {
        recurso: r.recurso,
        categoria: r.categoria,
        unidad: metric === "horas" ? "h" : metric === "costo" ? "$" : r.unidad_recurso,
        cols: new Array(numCols).fill(0),
        total: 0,
      });
    }
    const row = map.get(key);
    let val = 0;
    if (metric === "horas") val = r.horas_ocupacion > 0 ? r.horas_ocupacion : 0;
    else if (metric === "costo") val = r.costo_total;
    else val = r.cantidad_total_recurso;

    if (val <= 0) return;

    const ini = Math.max(1, r.inicio_rel || 1);
    const fin = Math.max(ini, r.fin_rel || ini);
    const span = fin - ini + 1;
    const perDay = val / span;

    for (let d = ini; d <= fin; d++) {
      const idx = Math.min(numCols - 1, Math.floor((d - 1) / stepDays));
      row.cols[idx] += perDay;
    }
    row.total += val;
  });

  const rows = Array.from(map.values()).sort((a, b) => b.total - a.total);
  const headers = Array.from({ length: numCols }, (_, i) => `${colPrefix}${i + 1}`);
  return { headers, rows };
}

function renderResourceMatrix() {
  const scale = document.getElementById("rm-scale").value;
  const metric = document.getElementById("rm-metric").value;
  const cat = document.getElementById("rm-cat").value;
  const q = document.getElementById("rm-search").value.trim().toLowerCase();
  const { headers, rows } = buildResourceMatrixData(scale, metric, cat, q);

  document.getElementById("rm-thead").innerHTML = `
    <tr>
      <th class="sticky-col">Recurso</th>
      <th>Categoría</th>
      <th>Unid.</th>
      <th class="num">Total</th>
      ${headers.map(h => `<th class="num">${h}</th>`).join("")}
    </tr>`;

  if (!rows.length) {
    document.getElementById("rm-tbody").innerHTML = `<tr><td colspan="${headers.length + 4}" style="text-align:center; padding:24px; color:var(--muted);">No hay recursos para el filtro y métrica seleccionados (prueba cambiar a Unidades o Costo para Materiales).</td></tr>`;
    return;
  }

  const maxCell = Math.max(1, ...rows.flatMap(r => r.cols));
  const colTotals = new Array(headers.length).fill(0);
  let grandTotal = 0;

  const badgeCls = (c) => c === "Mano de Obra" ? "b-mo" : c === "Equipos" ? "b-eq" : c === "Subcontratos" ? "b-sub" : "b-mat";
  const fmtCell = (v) => v <= 0.005 ? "·" : metric === "costo" ? fmtCLP(v) : fmtNum(v, 1);

  const bodyHtml = rows.map(r => {
    grandTotal += r.total;
    const tds = r.cols.map((v, i) => {
      colTotals[i] += v;
      const alpha = v > 0 ? Math.min(0.42, 0.08 + (v / maxCell) * 0.34) : 0;
      const bg = alpha > 0 ? `background: rgba(46, 158, 107, ${alpha.toFixed(2)}); font-weight:600;` : "color:#9caea5;";
      return `<td class="num" style="${bg}">${fmtCell(v)}</td>`;
    }).join("");
    return `
      <tr>
        <td class="sticky-col">${r.recurso}</td>
        <td><span class="badge ${badgeCls(r.categoria)}">${r.categoria}</span></td>
        <td>${r.unidad}</td>
        <td class="num"><strong>${metric === "costo" ? fmtCLP(r.total) : fmtNum(r.total, 1)}</strong></td>
        ${tds}
      </tr>`;
  }).join("");

  const totalRow = `
    <tr style="background:#eef6f1; font-weight:800;">
      <td class="sticky-col" style="background:#eef6f1;">TOTAL GENERAL</td>
      <td>—</td>
      <td>${metric === "costo" ? "$" : metric === "horas" ? "h" : "u"}</td>
      <td class="num">${metric === "costo" ? fmtCLP(grandTotal) : fmtNum(grandTotal, 1)}</td>
      ${colTotals.map(t => `<td class="num">${fmtCell(t)}</td>`).join("")}
    </tr>`;

  document.getElementById("rm-tbody").innerHTML = bodyHtml + totalRow;
}

// ------------------- Dashboard Gráfico (Chart.js) -------------------
const charts = {};
function destroyChart(key) {
  if (charts[key]) { charts[key].destroy(); delete charts[key]; }
}

function renderDashboard() {
  const cap = document.getElementById("dash-cap").value;
  const cat = document.getElementById("dash-cat").value;
  const res = document.getElementById("dash-res").value;

  const filtPartidas = APP_DATA.control.partidas.filter(p => cap === "ALL" || p.capitulo === cap);
  const filtRecursos = APP_DATA.control.recursos.filter(r => {
    if (cap !== "ALL" && r.capitulo !== cap) return false;
    if (cat !== "ALL" && r.categoria !== cat) return false;
    if (res !== "ALL" && r.recurso !== res) return false;
    return true;
  });

  const sumBudget = filtPartidas.reduce((a, p) => a + p.costo_total, 0);
  const sumMO = filtRecursos.filter(r => r.categoria === "Mano de Obra").reduce((a, r) => a + r.horas_ocupacion, 0);
  const sumEQ = filtRecursos.filter(r => r.categoria === "Equipos").reduce((a, r) => a + r.horas_ocupacion, 0);
  const avPond = sumBudget > 0 ? filtPartidas.reduce((a, p) => a + p.costo_total * (p.avance_pct / 100), 0) / sumBudget * 100 : 0;

  // Recurso crítico
  const resAgg = new Map();
  filtRecursos.forEach(r => {
    const score = r.horas_ocupacion > 0 ? r.horas_ocupacion : r.costo_total / 10000;
    resAgg.set(r.recurso, (resAgg.get(r.recurso) || 0) + score);
  });
  let topResName = "—";
  let topResVal = -1;
  resAgg.forEach((v, k) => { if (v > topResVal) { topResVal = v; topResName = k; } });

  document.getElementById("dash-kpis").innerHTML = `
    <div class="kpi-card"><div class="kpi-label">Presupuesto Filtrado</div><div class="kpi-value">${fmtCLP(sumBudget)}</div><div class="kpi-sub">${filtPartidas.length} partidas · Avance ${fmtNum(avPond, 1)}%</div></div>
    <div class="kpi-card"><div class="kpi-label">Horas Mano de Obra</div><div class="kpi-value">${fmtNum(sumMO, 1)} h</div><div class="kpi-sub">${fmtNum(sumMO / Math.max(1, APP_DATA.control.kpis.jornada_horas), 1)} días-hombre</div></div>
    <div class="kpi-card"><div class="kpi-label">Horas Equipos / Maq.</div><div class="kpi-value">${fmtNum(sumEQ, 1)} h</div><div class="kpi-sub">${fmtNum(sumEQ / Math.max(1, APP_DATA.control.kpis.jornada_horas), 1)} días-máquina</div></div>
    <div class="kpi-card"><div class="kpi-label">Recurso Crítico</div><div class="kpi-value" style="font-size:1.05rem;">${topResName}</div><div class="kpi-sub">Mayor intensidad de uso</div></div>
  `;

  // 1. Curva Temporal Semanal (MO vs Equipos)
  const weeks = Math.max(1, APP_DATA.control.kpis.duracion_semanas);
  const moW = new Array(weeks).fill(0);
  const eqW = new Array(weeks).fill(0);
  filtRecursos.forEach(r => {
    if (r.horas_ocupacion <= 0) return;
    const ini = Math.max(1, r.inicio_rel || 1);
    const fin = Math.max(ini, r.fin_rel || ini);
    const perDay = r.horas_ocupacion / (fin - ini + 1);
    for (let d = ini; d <= fin; d++) {
      const wIdx = Math.min(weeks - 1, Math.floor((d - 1) / 7));
      if (r.categoria === "Mano de Obra") moW[wIdx] += perDay;
      else if (r.categoria === "Equipos") eqW[wIdx] += perDay;
    }
  });
  const wLabels = Array.from({ length: weeks }, (_, i) => `S${i + 1}`);
  destroyChart("temporal");
  charts.temporal = new Chart(document.getElementById("chart-temporal"), {
    type: "bar",
    data: {
      labels: wLabels,
      datasets: [
        { label: "Mano de Obra (h)", data: moW.map(v => +v.toFixed(1)), backgroundColor: "#1b6b4a", borderRadius: 4 },
        { label: "Equipos (h)", data: eqW.map(v => +v.toFixed(1)), backgroundColor: "#d97706", borderRadius: 4 },
      ],
    },
    options: { responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true }, y: { stacked: true, beginAtZero: true } } },
  });

  // 2. Top 10 Recursos por horas o costo
  const topMap = new Map();
  filtRecursos.forEach(r => {
    const val = r.horas_ocupacion > 0 ? r.horas_ocupacion : 0;
    if (val > 0) topMap.set(r.recurso, (topMap.get(r.recurso) || 0) + val);
  });
  let topEntries = Array.from(topMap.entries()).sort((a, b) => b[1] - a[1]).slice(0, 10);
  let topLabel = "Horas de Ocupación (h)";
  if (!topEntries.length) {
    filtRecursos.forEach(r => topMap.set(r.recurso, (topMap.get(r.recurso) || 0) + r.costo_total));
    topEntries = Array.from(topMap.entries()).sort((a, b) => b[1] - a[1]).slice(0, 10);
    topLabel = "Costo Total ($)";
  }
  destroyChart("topRes");
  charts.topRes = new Chart(document.getElementById("chart-top-res"), {
    type: "bar",
    data: {
      labels: topEntries.map(e => e[0].slice(0, 26)),
      datasets: [{ label: topLabel, data: topEntries.map(e => +e[1].toFixed(1)), backgroundColor: "#2e9e6b", borderRadius: 5 }],
    },
    options: { indexAxis: "y", responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } } },
  });

  // 3. Distribución por Capítulo
  const capMap = new Map();
  filtPartidas.forEach(p => capMap.set(p.capitulo, (capMap.get(p.capitulo) || 0) + p.costo_total));
  const capEntries = Array.from(capMap.entries());
  destroyChart("chapters");
  charts.chapters = new Chart(document.getElementById("chart-chapters"), {
    type: "doughnut",
    data: {
      labels: capEntries.map(e => e[0].slice(0, 28)),
      datasets: [{
        data: capEntries.map(e => e[1]),
        backgroundColor: ["#0d3b2e", "#1b6b4a", "#2e9e6b", "#52b788", "#95d5b2", "#0284c7", "#d97706", "#64748b"],
      }],
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: "right", labels: { boxWidth: 12, font: { size: 11 } } } } },
  });

  // 4. Curva S Acumulada
  const progW = new Array(weeks).fill(0);
  const realW = new Array(weeks).fill(0);
  filtPartidas.forEach(p => {
    const ini = Math.max(1, p.inicio_rel || 1);
    const fin = Math.max(ini, p.fin_rel || ini);
    const span = fin - ini + 1;
    const cDay = p.costo_total / span;
    const rDay = (p.costo_total * (p.avance_pct / 100)) / span;
    for (let d = ini; d <= fin; d++) {
      const wIdx = Math.min(weeks - 1, Math.floor((d - 1) / 7));
      progW[wIdx] += cDay;
      realW[wIdx] += rDay;
    }
  });
  let accP = 0, accR = 0;
  const sProg = progW.map(v => { accP += v; return sumBudget > 0 ? +(accP / sumBudget * 100).toFixed(1) : 0; });
  const sReal = realW.map(v => { accR += v; return sumBudget > 0 ? +(accR / sumBudget * 100).toFixed(1) : 0; });

  destroyChart("scurve");
  charts.scurve = new Chart(document.getElementById("chart-scurve"), {
    type: "line",
    data: {
      labels: wLabels,
      datasets: [
        { label: "% Programado Acumulado", data: sProg, borderColor: "#0d3b2e", backgroundColor: "rgba(13,59,46,0.1)", fill: true, tension: 0.3 },
        { label: "% Avance Real Reportado", data: sReal, borderColor: "#2e9e6b", borderDash: [5, 4], tension: 0.3 },
      ],
    },
    options: { responsive: true, maintainAspectRatio: false, scales: { y: { min: 0, max: 100 } } },
  });
}

// ------------------- Exportación CSV y Excel (SheetJS) -------------------
function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

window.exportWorkflowCSV = () => {
  const cols = ["item", "capitulo", "partida", "unidad", "cantidad", "duracion_dias", "horas_totales", "inicio_rel", "fin_rel", "fecha_inicio", "fecha_fin", "avance_pct", "costo_total"];
  const lines = [cols.join(";")].concat(
    APP_DATA.control.partidas.map(p => cols.map(c => `"${String(p[c] ?? "").replace(/"/g, '""')}"`).join(";"))
  );
  downloadBlob(new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" }), "EcoConstruye_Flujo_Trabajo.csv");
};

window.exportResourceMatrixCSV = () => {
  const scale = document.getElementById("rm-scale").value;
  const metric = document.getElementById("rm-metric").value;
  const cat = document.getElementById("rm-cat").value;
  const q = document.getElementById("rm-search").value.trim().toLowerCase();
  const { headers, rows } = buildResourceMatrixData(scale, metric, cat, q);
  const head = ["Recurso", "Categoria", "Unidad", "Total"].concat(headers);
  const lines = [head.join(";")].concat(
    rows.map(r => [`"${r.recurso}"`, `"${r.categoria}"`, `"${r.unidad}"`, r.total.toFixed(2)].concat(r.cols.map(v => v.toFixed(2))).join(";"))
  );
  downloadBlob(new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" }), `EcoConstruye_Flujo_Recursos_${scale}.csv`);
};

window.exportFullExcel = () => {
  if (typeof XLSX === "undefined") {
    exportWorkflowCSV();
    return;
  }
  const wb = XLSX.utils.book_new();
  const ws1 = XLSX.utils.json_to_sheet(APP_DATA.control.partidas);
  const ws2 = XLSX.utils.json_to_sheet(APP_DATA.control.recursos);
  const scale = document.getElementById("rm-scale").value;
  const metric = document.getElementById("rm-metric").value;
  const { headers, rows } = buildResourceMatrixData(scale, metric, "ALL", "");
  const matrixJson = rows.map(r => {
    const obj = { Recurso: r.recurso, Categoria: r.categoria, Unidad: r.unidad, Total: +r.total.toFixed(2) };
    headers.forEach((h, i) => obj[h] = +r.cols[i].toFixed(2));
    return obj;
  });
  const ws3 = XLSX.utils.json_to_sheet(matrixJson);
  XLSX.utils.book_append_sheet(wb, ws1, "Flujo_Trabajo");
  XLSX.utils.book_append_sheet(wb, ws2, "Recursos_APU");
  XLSX.utils.book_append_sheet(wb, ws3, "Matriz_Temporal");
  XLSX.writeFile(wb, "EcoConstruye_Control_Obra.xlsx");
};

// Event listeners de filtros
["wf-search", "wf-cap-filter"].forEach(id => document.getElementById(id).addEventListener("input", renderWorkflowTable));
["rm-scale", "rm-metric", "rm-cat", "rm-search"].forEach(id => document.getElementById(id).addEventListener("input", renderResourceMatrix));
["dash-cap", "dash-cat", "dash-res"].forEach(id => document.getElementById(id).addEventListener("change", renderDashboard));

// Inicializar vistas DOM
renderStatusStrip();
renderGallery("corp-gallery", "corp-count-badge", APP_DATA.corp_docs, "Sube manuales, certificados, logos o PDFs corporativos en la barra lateral de Streamlit.");
renderGallery("obra-gallery", "obra-count-badge", APP_DATA.obra_docs, "Sube fotografías de avance de terreno, cartas Gantt o planos PDF en la barra lateral.");
renderProjectSheet();
populateFilters();
renderWorkflowTable();
renderResourceMatrix();
renderDashboard();
</script>

<!-- ==================== MOTOR VISOR BIM 3D (Three.js + web-ifc) ==================== -->
<script type="module">
import * as THREE from "three";
import { OrbitControls } from "three/addons/controls/OrbitControls.js";

const container = document.getElementById("bim-canvas-container");
const hud = document.getElementById("bim-hud");
const inspector = document.getElementById("bim-inspector");
const summaryEl = document.getElementById("bim-summary");
const catsEl = document.getElementById("bim-categories");

const scene = new THREE.Scene();
scene.background = new THREE.Color(0x0f221b);

const camera = new THREE.PerspectiveCamera(48, Math.max(1, container.clientWidth) / Math.max(1, container.clientHeight), 0.1, 2000);
camera.position.set(22, 16, 22);

const renderer = new THREE.WebGLRenderer({ antialias: true, powerPreference: "high-performance" });
renderer.setSize(container.clientWidth, container.clientHeight);
renderer.setPixelRatio(Math.min(window.devicePixelRatio, 2));
renderer.localClippingEnabled = true;
container.appendChild(renderer.domElement);

const controls = new OrbitControls(camera, renderer.domElement);
controls.enableDamping = true;
controls.dampingFactor = 0.07;

// Iluminación arquitectónica
scene.add(new THREE.AmbientLight(0xdff5ea, 0.9));
const sun = new THREE.DirectionalLight(0xffffff, 1.35);
sun.position.set(35, 55, 25);
scene.add(sun);
const fillLight = new THREE.DirectionalLight(0xa7f3d0, 0.55);
fillLight.position.set(-25, 20, -25);
scene.add(fillLight);

const grid = new THREE.GridHelper(80, 40, 0x2e9e6b, 0x1e4436);
scene.add(grid);

const clipPlane = new THREE.Plane(new THREE.Vector3(0, -1, 0), 200);
let modelGroup = new THREE.Group();
scene.add(modelGroup);

let modelBounds = { min: new THREE.Vector3(-10, 0, -10), max: new THREE.Vector3(10, 8, 10), center: new THREE.Vector3(0, 3, 0), size: new THREE.Vector3(20, 8, 20) };
let wireframeMode = false;
let xrayMode = false;
let autoSpin = false;
let selectedMesh = null;
let selectedOrigColor = null;
let categoryMeshes = new Map();

function resizeViewer() {
  if (!container.clientWidth || !container.clientHeight) return;
  camera.aspect = container.clientWidth / container.clientHeight;
  camera.updateProjectionMatrix();
  renderer.setSize(container.clientWidth, container.clientHeight);
}
window.__bimResize = resizeViewer;
window.addEventListener("resize", resizeViewer);

function fitCamera(viewType = "iso") {
  const c = modelBounds.center;
  const maxDim = Math.max(modelBounds.size.x, modelBounds.size.y, modelBounds.size.z, 8);
  const dist = maxDim * 1.45;
  if (viewType === "top") camera.position.set(c.x, c.y + dist * 1.3, c.z + 0.01);
  else if (viewType === "front") camera.position.set(c.x, c.y + maxDim * 0.15, c.z + dist * 1.2);
  else camera.position.set(c.x + dist * 0.85, c.y + dist * 0.65, c.z + dist * 0.85);
  controls.target.copy(c);
  controls.update();
}

function updateClipSliderLimits() {
  const slider = document.getElementById("clip-slider");
  const val = Number(slider.value) / 100;
  const minY = modelBounds.min.y - 0.5;
  const maxY = modelBounds.max.y + 1.5;
  clipPlane.constant = minY + (maxY - minY) * val;
}
document.getElementById("clip-slider").addEventListener("input", updateClipSliderLimits);

function clearModel() {
  scene.remove(modelGroup);
  modelGroup.traverse(obj => {
    if (obj.geometry) obj.geometry.dispose();
    if (obj.material) {
      if (Array.isArray(obj.material)) obj.material.forEach(m => m.dispose());
      else obj.material.dispose();
    }
  });
  modelGroup = new THREE.Group();
  scene.add(modelGroup);
  categoryMeshes.clear();
  selectedMesh = null;
}

function finalizeModelBounds(labelText) {
  const box = new THREE.Box3().setFromObject(modelGroup);
  if (!box.isEmpty()) {
    const center = box.getCenter(new THREE.Vector3());
    // Centrar en X/Z y apoyar en Y=0
    modelGroup.position.set(-center.x, -box.min.y, -center.z);
    modelGroup.updateMatrixWorld(true);
    const box2 = new THREE.Box3().setFromObject(modelGroup);
    modelBounds = {
      min: box2.min,
      max: box2.max,
      center: box2.getCenter(new THREE.Vector3()),
      size: box2.getSize(new THREE.Vector3()),
    };
  }
  updateClipSliderLimits();
  fitCamera("iso");
  hud.textContent = labelText;
  renderCategoriesPanel();
}

function renderCategoriesPanel() {
  if (!categoryMeshes.size) {
    catsEl.innerHTML = `<span style="color:var(--muted);">Sin categorías IFC detectadas</span>`;
    return;
  }
  catsEl.innerHTML = "";
  Array.from(categoryMeshes.entries()).sort((a, b) => b[1].length - a[1].length).forEach(([cat, meshes]) => {
    const row = document.createElement("label");
    row.style.cssText = "display:flex; align-items:center; justify-content:space-between; gap:6px; padding:3px 6px; border-radius:6px; background:#f8fbf9; cursor:pointer;";
    const cb = document.createElement("input");
    cb.type = "checkbox"; cb.checked = true;
    cb.addEventListener("change", () => meshes.forEach(m => m.visible = cb.checked));
    const left = document.createElement("span");
    left.style.cssText = "display:flex; align-items:center; gap:6px;";
    left.appendChild(cb);
    left.appendChild(document.createTextNode(cat));
    const cnt = document.createElement("span");
    cnt.textContent = meshes.length;
    cnt.style.cssText = "color:var(--muted); font-weight:700;";
    row.appendChild(left);
    row.appendChild(cnt);
    catsEl.appendChild(row);
  });
}

// Modelo Demo Arquitectónico EcoConstruye si no se ha subido .ifc
function buildDemoBuilding() {
  clearModel();
  const addBox = (name, cat, w, h, d, x, y, z, colorHex, opacity = 1) => {
    const geo = new THREE.BoxGeometry(w, h, d);
    const mat = new THREE.MeshStandardMaterial({
      color: colorHex, roughness: 0.65, metalness: 0.1,
      transparent: opacity < 1, opacity, clippingPlanes: [clipPlane], side: THREE.DoubleSide
    });
    const mesh = new THREE.Mesh(geo, mat);
    mesh.position.set(x, y, z);
    mesh.userData = { expressID: Math.floor(Math.random() * 9000 + 1000), ifcType: cat, name, origOpacity: opacity };
    modelGroup.add(mesh);
    if (!categoryMeshes.has(cat)) categoryMeshes.set(cat, []);
    categoryMeshes.get(cat).push(mesh);
  };

  addBox("Radier Hormigón G-20", "IFCSLAB", 18, 0.35, 12, 0, 0.18, 0, 0x94a3b8);
  addBox("Muro Norte", "IFCWALL", 17.6, 3.6, 0.25, 0, 2.15, -5.8, 0xe2e8f0);
  addBox("Muro Sur Acceso", "IFCWALL", 11, 3.6, 0.25, -3.2, 2.15, 5.8, 0xe2e8f0);
  addBox("Muro Poniente", "IFCWALL", 0.25, 3.6, 11.6, -8.8, 2.15, 0, 0xcbd5e1);
  addBox("Muro Oriente", "IFCWALL", 0.25, 3.6, 11.6, 8.8, 2.15, 0, 0xcbd5e1);
  addBox("Ventanal Eficiencia Térmica", "IFCWINDOW", 5.8, 2.3, 0.14, 5.6, 2.2, 5.8, 0x38bdf8, 0.48);
  for (let x = -7.5; x <= 7.5; x += 5) {
    addBox(`Pilar Estructural X=${x}`, "IFCCOLUMN", 0.35, 3.9, 0.35, x, 2.3, 0, 0x1b6b4a);
    addBox(`Viga Madera Laminada X=${x}`, "IFCBEAM", 0.3, 0.45, 12.2, x, 4.15, 0, 0xb45309);
  }
  addBox("Cubierta Termopanel + PV", "IFCROOF", 19.2, 0.28, 13.0, 0, 4.52, 0, 0x1e3a2f);
  addBox("Paneles Solares FV", "IFCFURNISHINGELEMENT", 12.0, 0.12, 4.2, 0, 4.74, -1.5, 0x0f172a);

  summaryEl.innerHTML = `
    <div><strong>Modo:</strong> Modelo Demo Centro Comunitario</div>
    <div><strong>Niveles:</strong> N.P.T +0.00 / Cubierta +4.50</div>
    <div><strong>Tipología:</strong> Edificio sustentable con madera laminada y FV</div>`;
  finalizeModelBounds("Modelo Demo 3D EcoConstruye · Arrastra para orbitar · Clic en un elemento");
}

// Descompresión base64 + gzip con DecompressionStream
async function decodeGzipBase64(b64) {
  const binStr = atob(b64);
  const bytes = new Uint8Array(binStr.length);
  for (let i = 0; i < binStr.length; i++) bytes[i] = binStr.charCodeAt(i);
  if (typeof DecompressionStream !== "undefined") {
    const ds = new DecompressionStream("gzip");
    const stream = new Response(bytes).body.pipeThrough(ds);
    const ab = await new Response(stream).arrayBuffer();
    return new Uint8Array(ab);
  }
  throw new Error("El navegador no soporta DecompressionStream gzip");
}

async function loadIfcUint8Array(uint8, label) {
  hud.textContent = `Cargando motor Web-IFC para ${label}...`;
  try {
    const WebIFC = await import("web-ifc");
    const ifcApi = new WebIFC.IfcAPI();
    ifcApi.SetWasmPath("https://cdn.jsdelivr.net/npm/web-ifc@0.0.57/", true);
    await ifcApi.Init();
    const modelID = ifcApi.OpenModel(uint8, { COORDINATE_TO_ORIGIN: true });

    clearModel();
    let meshCount = 0;

    ifcApi.StreamAllMeshes(modelID, (mesh) => {
      let ifcType = "IFC_ELEMENT";
      let elemName = "";
      try {
        const line = ifcApi.GetLine(modelID, mesh.expressID, false);
        ifcType = ifcApi.GetNameFromTypeCode(line?.type) || "IFC_ELEMENT";
        elemName = line?.Name?.value || line?.ObjectType?.value || "";
      } catch {}

      const geoms = mesh.geometries;
      for (let i = 0; i < geoms.size(); i++) {
        const placed = geoms.get(i);
        const geom = ifcApi.GetGeometry(modelID, placed.geometryExpressID);
        const verts = ifcApi.GetVertexArray(geom.GetVertexData(), geom.GetVertexDataSize());
        const indices = ifcApi.GetIndexArray(geom.GetIndexData(), geom.GetIndexDataSize());

        if (verts.length > 0 && indices.length > 0) {
          const pos = new Float32Array((verts.length / 6) * 3);
          const norm = new Float32Array((verts.length / 6) * 3);
          for (let v = 0, p = 0; v < verts.length; v += 6, p += 3) {
            pos[p] = verts[v]; pos[p + 1] = verts[v + 1]; pos[p + 2] = verts[v + 2];
            norm[p] = verts[v + 3]; norm[p + 1] = verts[v + 4]; norm[p + 2] = verts[v + 5];
          }
          const bufferGeo = new THREE.BufferGeometry();
          bufferGeo.setAttribute("position", new THREE.BufferAttribute(pos, 3));
          bufferGeo.setAttribute("normal", new THREE.BufferAttribute(norm, 3));
          bufferGeo.setIndex(new THREE.BufferAttribute(indices, 1));

          const col = placed.color;
          const mat = new THREE.MeshStandardMaterial({
            color: new THREE.Color(col.x, col.y, col.z),
            opacity: col.w < 0.99 ? Math.max(0.25, col.w) : 1,
            transparent: col.w < 0.99,
            roughness: 0.65,
            metalness: 0.1,
            side: THREE.DoubleSide,
            clippingPlanes: [clipPlane],
          });

          const threeMesh = new THREE.Mesh(bufferGeo, mat);
          const matrix = new THREE.Matrix4().fromArray(placed.flatTransformation);
          threeMesh.applyMatrix4(matrix);
          threeMesh.userData = { expressID: mesh.expressID, ifcType, name: elemName, origOpacity: mat.opacity };
          modelGroup.add(threeMesh);

          if (!categoryMeshes.has(ifcType)) categoryMeshes.set(ifcType, []);
          categoryMeshes.get(ifcType).push(threeMesh);
          meshCount++;
        }
        geom.delete();
      }
    });

    ifcApi.CloseModel(modelID);
    if (meshCount === 0) {
      throw new Error("El modelo IFC no contiene geometrías 3D visibles.");
    }
    finalizeModelBounds(`BIM IFC cargado: ${label} (${meshCount} geometrías)`);
  } catch (err) {
    console.error("Error cargando IFC con web-ifc:", err);
    hud.textContent = `⚠ Visor fallback activo (${err.message})`;
    buildDemoBuilding();
    hud.textContent = `⚠ No se pudo iniciar WASM (${err.message}). Mostrando referencia 3D + Metadatos IFC.`;
  }
}

// Poblar resumen Python del IFC
const ifcInfo = APP_DATA.ifc;
if (ifcInfo.loaded) {
  const countsHtml = Object.entries(ifcInfo.entity_counts || {}).map(([k, v]) => `<div>${k}: <strong>${v}</strong></div>`).join("");
  summaryEl.innerHTML = `
    <div><strong>Archivo:</strong> ${ifcInfo.filename}</div>
    <div><strong>Esquema:</strong> ${ifcInfo.schema}</div>
    <div><strong>Niveles:</strong> ${(ifcInfo.storeys || []).join(", ")}</div>
    <div style="margin-top:6px;">${countsHtml}</div>`;
  decodeGzipBase64(ifcInfo.gzip_b64)
    .then(bytes => loadIfcUint8Array(bytes, ifcInfo.filename))
    .catch(err => {
      hud.textContent = `Error al descomprimir IFC: ${err.message}`;
      buildDemoBuilding();
    });
} else {
  buildDemoBuilding();
}

// Carga rápida directa en navegador
document.getElementById("quick-ifc-input").addEventListener("change", async (e) => {
  const f = e.target.files[0];
  if (!f) return;
  const buf = await f.arrayBuffer();
  summaryEl.innerHTML = `<div><strong>Archivo local:</strong> ${f.name}</div><div><strong>Tamaño:</strong> ${(f.size / 1048576).toFixed(2)} MB</div>`;
  document.getElementById("ifc-schema-pill").textContent = "IFC Local";
  await loadIfcUint8Array(new Uint8Array(buf), f.name);
});

// Controles toolbar BIM
document.getElementById("btn-fit").addEventListener("click", () => fitCamera("iso"));
document.getElementById("btn-iso").addEventListener("click", () => fitCamera("iso"));
document.getElementById("btn-top").addEventListener("click", () => fitCamera("top"));
document.getElementById("btn-front").addEventListener("click", () => fitCamera("front"));
document.getElementById("btn-wire").addEventListener("click", (e) => {
  wireframeMode = !wireframeMode;
  e.target.classList.toggle("active", wireframeMode);
  modelGroup.traverse(o => { if (o.isMesh && o.material) o.material.wireframe = wireframeMode; });
});
document.getElementById("btn-xray").addEventListener("click", (e) => {
  xrayMode = !xrayMode;
  e.target.classList.toggle("active", xrayMode);
  modelGroup.traverse(o => {
    if (o.isMesh && o.material) {
      const origOp = o.userData?.origOpacity ?? 1.0;
      o.material.transparent = xrayMode || origOp < 0.99;
      o.material.opacity = xrayMode ? 0.28 : origOp;
      o.material.needsUpdate = true;
    }
  });
});
document.getElementById("btn-spin").addEventListener("click", (e) => {
  autoSpin = !autoSpin;
  e.target.classList.toggle("active", autoSpin);
});

// Raycasting para inspeccionar elementos 3D
const raycaster = new THREE.Raycaster();
const pointer = new THREE.Vector2();
renderer.domElement.addEventListener("click", (event) => {
  const rect = renderer.domElement.getBoundingClientRect();
  pointer.x = ((event.clientX - rect.left) / rect.width) * 2 - 1;
  pointer.y = -((event.clientY - rect.top) / rect.height) * 2 + 1;
  raycaster.setFromCamera(pointer, camera);
  const hits = raycaster.intersectObjects(modelGroup.children, true).filter(h => h.object.visible);
  if (selectedMesh && selectedOrigColor) {
    selectedMesh.material.color.copy(selectedOrigColor);
  }
  if (hits.length > 0) {
    const m = hits[0].object;
    selectedMesh = m;
    selectedOrigColor = m.material.color.clone();
    m.material.color.setHex(0x22c55e);
    const u = m.userData || {};
    inspector.innerHTML = `
      <div><strong>Clase IFC:</strong> ${u.ifcType || "Elemento BIM"}</div>
      <div><strong>ExpressID:</strong> #${u.expressID ?? "N/A"}</div>
      <div><strong>Nombre:</strong> ${u.name || "Sin nombre asignado"}</div>
      <div><strong>Coord. impacto:</strong> (${hits[0].point.x.toFixed(2)}, ${hits[0].point.y.toFixed(2)}, ${hits[0].point.z.toFixed(2)})</div>`;
  }
});

function animate() {
  requestAnimationFrame(animate);
  if (autoSpin) modelGroup.rotation.y += 0.004;
  controls.update();
  renderer.render(scene, camera);
}
animate();
</script>
</body>
</html>
"""


# ---------------------------------------------------------------------------
# Interfaz de carga Streamlit (st.file_uploader) y renderizado principal
# ---------------------------------------------------------------------------
def main() -> None:
    workspace = discover_workspace_files()

    with st.sidebar:
        st.markdown("## 🌿 EcoConstruye")
        st.caption("Carga de antecedentes de proyecto, presupuesto Excel, modelo BIM IFC y documentación.")

        use_local = st.checkbox(
            "Autocargar archivos locales del proyecto (si no se suben)",
            value=bool(workspace["xlsx"] or workspace["ifc"]),
            help="Detecta los archivos locales de EcoConstruye en esta carpeta cuando los uploaders están vacíos.",
        )

        st.markdown("### 1. Presupuesto y Control (.xlsx)")
        up_excel = st.file_uploader(
            "Subir Presupuesto / APU Excel",
            type=["xlsx", "xlsm"],
            key="uploader_excel",
        )

        st.markdown("### 2. Modelo BIM 3D (.ifc)")
        up_ifc = st.file_uploader(
            "Subir Modelo IFC",
            type=["ifc"],
            key="uploader_ifc",
        )

        st.markdown("### 3. Galerías de Documentos e Imágenes")
        up_corp = st.file_uploader(
            "Documentación / Imágenes Corporativas",
            type=["png", "jpg", "jpeg", "webp", "svg", "pdf", "docx", "txt"],
            accept_multiple_files=True,
            key="uploader_corp",
        )
        up_obra = st.file_uploader(
            "Avances de Obra / Documentos Técnicos",
            type=["png", "jpg", "jpeg", "webp", "svg", "pdf", "docx", "txt"],
            accept_multiple_files=True,
            key="uploader_obra",
        )

        st.markdown("### 4. Parámetros de Cálculo")
        hours_per_day = st.number_input(
            "Jornada laboral (h/día)",
            min_value=4.0,
            max_value=12.0,
            value=8.4,
            step=0.2,
            help="42 h semanales / 5 días = 8.4 h/día",
        )
        start_date = st.date_input("Fecha inicio de obra", value=dt.date(2027, 1, 4))
        overlap_pct = st.slider(
            "Traslape entre partidas del mismo capítulo (%)",
            min_value=0,
            max_value=70,
            value=25,
            step=5,
        )

        # Selectores opcionales cuando usa archivos locales del workspace
        selected_local_xlsx = None
        selected_local_ifc = None
        if use_local and not up_excel and workspace["xlsx"]:
            pref_xlsx = [p for p in workspace["xlsx"] if "Presupuesto" in p.name] + [
                p for p in workspace["xlsx"] if "Presupuesto" not in p.name
            ]
            selected_local_xlsx = st.selectbox(
                "Excel local detectado",
                options=pref_xlsx,
                format_func=lambda p: p.name,
            )
        if use_local and not up_ifc and workspace["ifc"]:
            pref_ifc = sorted(workspace["ifc"], key=lambda p: (0 if "SAN" in p.name or "AP" in p.name or "FEDERADO" in p.name else 1, p.stat().st_size))
            selected_local_ifc = st.selectbox(
                "Modelo IFC local detectado",
                options=pref_ifc,
                format_func=lambda p: f"{p.name} ({p.stat().st_size / (1024*1024):.1f} MB)",
            )

    # Resolver fuentes finales (prioridad absoluta a st.file_uploader)
    excel_bytes: bytes | None = None
    excel_name = ""
    if up_excel is not None:
        excel_bytes = up_excel.getvalue()
        excel_name = up_excel.name
    elif selected_local_xlsx is not None and selected_local_xlsx.exists():
        excel_bytes = selected_local_xlsx.read_bytes()
        excel_name = selected_local_xlsx.name

    ifc_bytes: bytes | None = None
    ifc_name = ""
    if up_ifc is not None:
        ifc_bytes = up_ifc.getvalue()
        ifc_name = up_ifc.name
    elif selected_local_ifc is not None and selected_local_ifc.exists():
        ifc_bytes = selected_local_ifc.read_bytes()
        ifc_name = selected_local_ifc.name

    corp_sources: list[Any] = list(up_corp) if up_corp else (
        [{"name": p.name, "bytes": p.read_bytes()} for p in workspace["corp_docs"][:10]] if use_local else []
    )
    obra_sources: list[Any] = list(up_obra) if up_obra else (
        [{"name": p.name, "bytes": p.read_bytes()} for p in workspace["obra_docs"][:10]] if use_local else []
    )

    # Procesar datos con openpyxl/pandas y codificar adjuntos
    control_data = parse_excel_workbook(
        excel_bytes,
        excel_name,
        hours_per_day=float(hours_per_day),
        start_date=start_date,
        overlap_factor=overlap_pct / 100.0,
    )
    ifc_payload = parse_ifc_metadata_and_payload(ifc_bytes, ifc_name)
    corp_docs = encode_uploaded_files(corp_sources, "Corporativo")
    obra_docs = encode_uploaded_files(obra_sources, "Avance de Obra")

    # Botones de exportación nativos en barra lateral (respaldo Streamlit)
    with st.sidebar:
        st.markdown("---")
        st.markdown("### 5. Descarga Directa (Python)")
        xlsx_export = export_control_excel_bytes(control_data)
        st.download_button(
            label="📥 Descargar Control de Obra (.xlsx)",
            data=xlsx_export,
            file_name="EcoConstruye_Control_Obra_Recursos.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        csv_export = pd.DataFrame(control_data["partidas"]).to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="📥 Descargar Flujo de Trabajo (.csv)",
            data=csv_export,
            file_name="EcoConstruye_Flujo_Trabajo.csv",
            mime="text/csv",
        )

    payload = {
        "control": control_data,
        "ifc": ifc_payload,
        "corp_docs": corp_docs,
        "obra_docs": obra_docs,
    }
    json_safe = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    html_rendered = HTML_TEMPLATE.replace("__ECO_DATA_JSON__", json_safe)

    components.html(html_rendered, height=1060, scrolling=True)


if __name__ == "__main__":
    main()
