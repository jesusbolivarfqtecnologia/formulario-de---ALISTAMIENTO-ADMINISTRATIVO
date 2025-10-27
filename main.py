import argparse
import json
import os
import re
import unicodedata
from dataclasses import dataclass
from typing import Dict, List, Tuple, Any

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.workbook.workbook import Workbook as WorkbookType


# ------------------------- Utilidades de normalización -------------------------

def _collapse_spaces(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def normalize_header(name: str) -> str:
    """Normaliza cabeceras para hacer matching robusto entre CSV y config.
    - trim
    - colapsa espacios
    - minúsculas
    Nota: mantenemos signos y acentos.
    """
    return _collapse_spaces(name).lower()


def normalize_value(val: Any, trim: bool) -> Any:
    if isinstance(val, str) and trim:
        return val.strip()
    return val


# ------------------------- A1 helpers -------------------------

_a1_re = re.compile(r"^([A-Za-z]+)([0-9]+)$")


def a1_topleft(cell_or_range: str) -> str:
    """Devuelve la celda topleft de un A1 o rango A1 (e.g. "J8:K8" -> "J8")."""
    if ":" in cell_or_range:
        part = cell_or_range.split(":", 1)[0]
        return part
    return cell_or_range


def a1_parse(cell: str) -> Tuple[str, int]:
    m = _a1_re.match(cell)
    if not m:
        raise ValueError(f"Referencia A1 inválida: {cell}")
    col, row = m.group(1), int(m.group(2))
    return col.upper(), row


def a1_with_row(cell: str, new_row: int) -> str:
    col, _ = a1_parse(cell)
    return f"{col}{new_row}"


# ------------------------- Cálculo de bloque -------------------------

@dataclass
class BlockLayout:
    start_row: int
    end_row: int
    height: int  # alto del bloque en filas (entrevistado + familiares)
    gap: int = 0  # filas en blanco entre bloques (opcional)


def extract_all_rows_from_config(mappings: Dict[str, str], familiares_dict: Dict[str, str]) -> List[int]:
    rows: List[int] = []
    for addr in list(mappings.values()) + list(familiares_dict.values()):
        top = a1_topleft(addr)
        try:
            _, r = a1_parse(top)
            rows.append(r)
        except Exception:
            # Ignorar celdas no A1 válidas
            pass
    return rows


def _max_familia_index(cfg: Dict[str, Any]) -> int:
    fam_list: List[Dict[str, str]] = cfg.get("familiares", [])
    familiares_dict: Dict[str, str] = fam_list[0] if fam_list else {}
    max_idx = 0
    for key in familiares_dict.keys():
        m = re.search(r"(\d+)$", key)
        if m:
            max_idx = max(max_idx, int(m.group(1)))
    return max_idx


def compute_block_layout(cfg: Dict[str, Any]) -> BlockLayout:
    mappings: Dict[str, str] = cfg.get("mappings", {})
    fam_list: List[Dict[str, str]] = cfg.get("familiares", [])
    familiares_dict: Dict[str, str] = fam_list[0] if fam_list else {}
    rows = extract_all_rows_from_config(mappings, familiares_dict)
    if not rows:
        raise ValueError("No se pudieron derivar las filas de inicio/fin del bloque desde config.json")
    start_row = min(rows)
    end_row = max(rows)
    # Determinar altura fija basada en cantidad de familiares (1 entrevistado + N familiares)
    fixed_n = _max_familia_index(cfg)
    if fixed_n > 0:
        height = 1 + fixed_n
    else:
        # Fallback geométrico si no hay sufijos numéricos
        height = end_row - start_row + 1
    # Permitir override explícito por config
    height_override = cfg.get("block_height")
    if isinstance(height_override, int) and height_override > 0:
        height = height_override
    gap = int(cfg.get("block_gap_rows", 0) or 0)
    return BlockLayout(start_row=start_row, end_row=end_row, height=height, gap=gap)


# ------------------------- Escritura en Excel -------------------------

@dataclass
class Context:
    cfg: Dict[str, Any]
    df: pd.DataFrame
    header_map: Dict[str, str]  # normalizado -> original col
    norm_keys: Dict[str, str]  # normalizado -> valor original del key de config
    block: BlockLayout


def build_header_map(df: pd.DataFrame, normalize_headers: bool) -> Dict[str, str]:
    mapping: Dict[str, str] = {}
    for col in df.columns.tolist():
        key = normalize_header(col) if normalize_headers else col
        mapping[key] = col
    return mapping


def build_config_key_map(cfg: Dict[str, Any], normalize_headers: bool) -> Dict[str, str]:
    """Crea un map de keys normalizados -> keys originales para buscar columnas del CSV
    según los nombres de las claves en config (mappings/familiares).
    """
    keys: List[str] = list(cfg.get("mappings", {}).keys())
    fam_list: List[Dict[str, str]] = cfg.get("familiares", [])
    if fam_list:
        keys.extend(list(fam_list[0].keys()))
    norm: Dict[str, str] = {}
    for k in keys:
        nk = normalize_header(k) if normalize_headers else k
        norm[nk] = k
    return norm


def get_csv_value(row: pd.Series, csv_header_map: Dict[str, str], cfg_key_norm: str, trim_values: bool) -> Any:
    # cfg_key_norm: clave normalizada de config; buscamos columna homónima en CSV
    col_original = csv_header_map.get(cfg_key_norm)
    if col_original is None:
        return None
    val = row.get(col_original, None)
    return normalize_value(val, trim_values)


def write_cell(ws, addr: str, value: Any):
    """Escribe manejando rangos y celdas combinadas.
    - Si addr es un rango, se usa la celda topleft del rango.
    - Si la celda destino cae dentro de un rango combinado, se escribe en la topleft del rango combinado.
    """
    coord = a1_topleft(addr)
    # Ajuste por celdas combinadas: si cae dentro de un merge, usar la topleft del merge.
    col_letter, row = a1_parse(coord)
    col_idx = column_index_from_string(col_letter)
    # Buscar si (row, col_idx) está en un rango combinado
    for mrange in ws.merged_cells.ranges:
        if mrange.min_row <= row <= mrange.max_row and mrange.min_col <= col_idx <= mrange.max_col:
            # Reasignar a la topleft del rango combinado
            coord = f"{get_column_letter(mrange.min_col)}{mrange.min_row}"
            break
    ws[coord].value = value


# ------------------------- Utilidades nombres familiares -------------------------

_particles = {
    "de", "del", "la", "las", "los", "y", "van", "von", "da", "do", "dos", "das",
    "san", "santa", "mac", "mc", "bin", "ibn"
}


def _join_with_particles(tokens: List[str], idx: int) -> Tuple[str, int]:
    """Desde tokens[idx] hacia la izquierda, toma el token como núcleo del apellido y
    añade partículas previas contiguas (e.g., 'de', 'la', 'del') formando un apellido compuesto.
    Devuelve (apellido, nuevo_idx) donde nuevo_idx es el índice del siguiente token a la izquierda.
    """
    if idx < 0:
        return "", -1
    parts = [tokens[idx]]
    i = idx - 1
    while i >= 0 and tokens[i].strip().lower() in _particles:
        parts.insert(0, tokens[i])
        i -= 1
    return " ".join(parts), i


def split_full_name_spanish(full: str) -> Tuple[str, str, str, str]:
    """Divide 'NOMBRES Y APELLIDOS' en: (primer_nombre, segundo_nombre, primer_apellido, segundo_apellido).
    Heurística española/latam: los apellidos son los dos últimos grupos, incluyendo partículas previas.
    Los nombres son el resto (el segundo nombre agrupa todo lo que exceda).
    """
    if not full or str(full).strip() == "":
        return "", "", "", ""
    tokens = re.split(r"\s+", str(full).strip())
    if len(tokens) == 1:
        return tokens[0], "", "", ""
    if len(tokens) == 2:
        # nombre y apellido
        return tokens[0], "", tokens[1], ""

    # Tomar apellidos desde el final incluyendo partículas
    i = len(tokens) - 1
    apellido2, i = _join_with_particles(tokens, i)
    if i >= 0:
        apellido1, i = _join_with_particles(tokens, i)
    else:
        apellido1 = ""

    nombres = tokens[: i + 1] if i >= 0 else []
    if not nombres:
        return "", "", apellido1, apellido2
    primer_nombre = nombres[0]
    segundo_nombre = " ".join(nombres[1:]) if len(nombres) > 1 else ""
    return primer_nombre, segundo_nombre, apellido1, apellido2


# ------------------------- Normalización de tipo de documento -------------------------

def normalize_tipo_doc(val: Any) -> Any:
    if val is None:
        return None
    s = str(val).strip()
    if s == "":
        return s
    up = s.upper()
    # Dejar pasar los códigos válidos tal cual
    if up in {"CC", "CE", "TI", "RC"}:
        return up
    low = s.lower()
    # Tratar "Registro civil de nacimiento" (o variantes) como RC
    if "registro" in low and "civil" in low:
        return "RC"
    return "OTRA"


# ------------------------- Normalización de seguridad social (familiares) -------------------------

def _strip_accents(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != 'Mn')


def normalize_seguridad_social_familiar(val: Any) -> str:
    """Devuelve 'SI' solo si el valor es exactamente '1 Régimen Subsidiado (Sisbén)'; en otro caso 'NO'."""
    if val is None:
        return "NO"
    s = str(val).strip()
    return "SI" if s == "1 Régimen Subsidiado (Sisbén)" else "NO"


# ------------------------- Normalización de SISBÉN (postulante) -------------------------

def normalize_sisben_postulante(val: Any) -> Any:
    """Convierte 'NO SABE' a 'NO'. Deja 'SI' como 'SI'. Otros valores se devuelven tal cual salvo trim."""
    if val is None:
        return None
    s = str(val).strip()
    if s.upper() == "NO SABE":
        return "NO"
    if s.upper() == "SI":
        return "SI"
    return s


# ------------------------- Normalización de parentesco (familiares) -------------------------

def normalize_parentesco_familiar(val: Any) -> str:
    """Devuelve 'CONYUGUE' si el valor contiene alguna variante de 'cónyuge' (sin acentos y case-insensitive),
    en otro caso 'FAMILIAR'."""
    if val is None:
        return "FAMILIAR"
    s = str(val).strip()
    if s == "":
        return "FAMILIAR"
    base = _strip_accents(s).lower()
    return "CONYUGUE" if "conyug" in base else "FAMILIAR"


def write_mappings_row(ws, ctx: Context, row: pd.Series, base_offset_rows: int):
    mappings: Dict[str, str] = ctx.cfg.get("mappings", {})
    for key_original, addr in mappings.items():
        nk = normalize_header(key_original) if ctx.cfg.get("normalize_headers", True) else key_original
        value = get_csv_value(row, ctx.header_map, nk, ctx.cfg.get("trim_values", True))
        # Normalizar tipo de documento del postulante
        if normalize_header("TIPO DOCUMENTO") == normalize_header(key_original):
            value = normalize_tipo_doc(value)
        # Valor por defecto para parentesco del entrevistado si viene vacío
        if value is None and nk == normalize_header("PARENTESCO"):
            value = "POSTULANTE"
        # Normalizar campo de SISBÉN del postulante: NO SABE -> NO
        if normalize_header(key_original) == normalize_header("¿SU HOGAR ESTA INSCRITO EN EL SISBÉN?"):
            value = normalize_sisben_postulante(value)
        # Desplazar fila
        top = a1_topleft(addr)
        col, r = a1_parse(top)
        # Calcular fila relativa al inicio del bloque definido por config
        rel = r - ctx.block.start_row
        new_row = ctx.block.start_row + base_offset_rows + rel
        new_addr = a1_with_row(top, new_row)
        write_cell(ws, new_addr, value)


def group_familiares_keys(familiares_dict: Dict[str, str]) -> Dict[int, Dict[str, str]]:
    """Agrupa las claves de familiares por sufijo numérico 1..N -> { key_base: addr }"""
    grouped: Dict[int, Dict[str, str]] = {}
    for key, addr in familiares_dict.items():
        m = re.search(r"(\d+)$", key)
        if not m:
            # Ignorar claves sin sufijo numérico
            continue
        idx = int(m.group(1))
        base = key[: -len(m.group(1))].rstrip()
        grouped.setdefault(idx, {})[base] = addr
    return grouped


def write_familiares(ws, ctx: Context, row: pd.Series, base_offset_rows: int):
    fam_list: List[Dict[str, str]] = ctx.cfg.get("familiares", [])
    if not fam_list:
        return
    familiares_dict: Dict[str, str] = fam_list[0]
    grouped = group_familiares_keys(familiares_dict)

    normalize = ctx.cfg.get("normalize_headers", True)
    trim_vals = ctx.cfg.get("trim_values", True)

    # Limpiar siempre los 4 slots (o N) para reservar el espacio del siguiente bloque
    if ctx.cfg.get("reserve_family_slots", True):
        for i in sorted(grouped.keys()):
            mapping_i = grouped[i]
            for base_key, addr in mapping_i.items():
                top = a1_topleft(addr)
                col, r = a1_parse(top)
                rel = r - ctx.block.start_row
                new_row = ctx.block.start_row + base_offset_rows + rel
                # Si es el campo NOMBRES Y APELLIDOS con rango, limpiar las 4 columnas
                if ":" in addr and normalize_header(base_key) == normalize_header("NOMBRES Y APELLIDOS"):
                    start, end = addr.split(":", 1)
                    start_col = column_index_from_string(a1_parse(start)[0])
                    end_col = column_index_from_string(a1_parse(end)[0])
                    for c in range(start_col, min(start_col + 4, end_col + 1)):
                        coord = f"{get_column_letter(c)}{new_row}"
                        write_cell(ws, coord, None)
                else:
                    new_addr = a1_with_row(top, new_row)
                    write_cell(ws, new_addr, None)

    # Para cada i (1..N) buscado en CSV y config, escribir si hay datos significativos
    for i in sorted(grouped.keys()):
        mapping_i = grouped[i]
        # Heurística: si no hay al menos nombre o parentesco, saltar
        needed_cols_norm = [
            normalize_header(f"NOMBRES Y APELLIDOS{i}") if normalize else f"NOMBRES Y APELLIDOS{i}",
            normalize_header(f"PARENTESCO{i}") if normalize else f"PARENTESCO{i}",
        ]
        has_any = False
        for nk in needed_cols_norm:
            v = get_csv_value(row, ctx.header_map, nk, trim_vals)
            if pd.notna(v) and str(v).strip() != "":
                has_any = True
                break
        if not has_any:
            # Si no hay datos, ya quedó limpio; continuar para mantener el hueco
            continue

        # Escribir todas las columnas que estén definidas en config y existan en CSV
        for base_key, addr in mapping_i.items():
            key_with_idx = f"{base_key}{i}".strip()
            nk = normalize_header(key_with_idx) if normalize else key_with_idx
            value = get_csv_value(row, ctx.header_map, nk, trim_vals)

            top = a1_topleft(addr)
            col, r = a1_parse(top)
            rel = r - ctx.block.start_row
            new_row = ctx.block.start_row + base_offset_rows + rel

            # Tratamiento especial: NOMBRES Y APELLIDOS en rango J..M
            if normalize_header(base_key) == normalize_header("NOMBRES Y APELLIDOS") and ":" in addr:
                start, end = addr.split(":", 1)
                start_col = column_index_from_string(a1_parse(start)[0])
                end_col = column_index_from_string(a1_parse(end)[0])
                first, second, sur1, sur2 = split_full_name_spanish(value or "")
                pieces = [first, second, sur1, sur2]
                # Escribir hasta 4 columnas dentro del rango
                for offs, c in enumerate(range(start_col, min(start_col + 4, end_col + 1))):
                    coord = f"{get_column_letter(c)}{new_row}"
                    write_cell(ws, coord, pieces[offs] if offs < len(pieces) else None)
            elif normalize_header(base_key) == normalize_header("PARENTESCO"):
                # Normalizar parentesco de familiares
                new_addr = a1_with_row(top, new_row)
                write_cell(ws, new_addr, normalize_parentesco_familiar(value))
            elif normalize_header(base_key) == normalize_header("TIPO DOC"):
                # Normalizar tipo de documento de familiares
                new_addr = a1_with_row(top, new_row)
                write_cell(ws, new_addr, normalize_tipo_doc(value))
            elif normalize_header(base_key) == normalize_header("SEGURIDAD SOCIAL"):
                # Normalizar seguridad social de familiares a SI/NO
                new_addr = a1_with_row(top, new_row)
                write_cell(ws, new_addr, normalize_seguridad_social_familiar(value))
            else:
                new_addr = a1_with_row(top, new_row)
                write_cell(ws, new_addr, value)


# ------------------------- Flujo principal -------------------------

def load_config(path: str) -> Dict[str, Any]:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def ensure_output_dir(path: str):
    os.makedirs(path, exist_ok=True)


def open_template(path: str) -> WorkbookType:
    return load_workbook(filename=path)


def _save_wb_safely(wb: WorkbookType, out_path: str) -> str:
    """Intenta guardar el workbook. Si hay PermissionError (archivo abierto),
    guarda con un sufijo incremental.
    Devuelve la ruta final donde se guardó.
    """
    base, ext = os.path.splitext(out_path)
    attempt = 0
    while True:
        try:
            target = out_path if attempt == 0 else f"{base}_{attempt}{ext}"
            wb.save(target)
            return target
        except PermissionError:
            attempt += 1
            if attempt > 20:
                raise


def prepare_context(cfg_path: str, csv_path: str) -> Context:
    cfg = load_config(cfg_path)

    df = pd.read_csv(csv_path, dtype=str, keep_default_na=False, na_values=["", "NA", "NaN", "N/A"])  # todo a str

    normalize = cfg.get("normalize_headers", True)
    header_map = build_header_map(df, normalize)
    norm_keys = build_config_key_map(cfg, normalize)

    block = compute_block_layout(cfg)

    # Sanitizar DataFrame si se requiere trim
    if cfg.get("trim_values", True):
        df = df.applymap(lambda v: v.strip() if isinstance(v, str) else v)

    return Context(cfg=cfg, df=df, header_map=header_map, norm_keys=norm_keys, block=block)


def fill_single_sheet(ctx: Context, template_wb: WorkbookType, sheet_name: str) -> WorkbookType:
    ws = template_wb[sheet_name]

    # Para cada fila del CSV, calcular offset = pos * (block.height + gap)
    step = ctx.block.height + ctx.block.gap
    for pos, (_, row) in enumerate(ctx.df.iterrows()):
        offset = pos * step
        write_mappings_row(ws, ctx, row, offset)
        write_familiares(ws, ctx, row, offset)

    return template_wb


def fill_per_file(ctx: Context, template_path: str, sheet_name: str, output_dir: str):
    for idx, row in ctx.df.iterrows():
        wb = open_template(template_path)
        ws = wb[sheet_name]
        offset = 0  # en per-file, no desplazamos
        write_mappings_row(ws, ctx, row, offset)
        write_familiares(ws, ctx, row, offset)

        # Generar nombre
        filename_tpl = ctx.cfg.get("filename_template", "salida_{row_index}.xlsx")
        # Intentar tomar nombres del CSV si existen
        normalize = ctx.cfg.get("normalize_headers", True)
        nombres_key = normalize_header("NOMBRES DEL POSTULANTE ") if normalize else "NOMBRES DEL POSTULANTE "
        apellidos_key = normalize_header("APELLIDOS DEL POSTULANTE") if normalize else "APELLIDOS DEL POSTULANTE"
        nombres = get_csv_value(row, ctx.header_map, nombres_key, ctx.cfg.get("trim_values", True)) or "sin_nombres"
        apellidos = get_csv_value(row, ctx.header_map, apellidos_key, ctx.cfg.get("trim_values", True)) or "sin_apellidos"
        safe = lambda s: re.sub(r"[^A-Za-z0-9_\-]+", "_", str(s).strip())
        file_name = filename_tpl.format(
            row_index=idx + 1,
            nombres_del_postulante=safe(nombres),
            apellidos_del_postulante=safe(apellidos),
        )
        out_path = os.path.join(output_dir, file_name)
        wb.save(out_path)


# ------------------------- Backend Excel COM (preserva validaciones) -------------------------

def _get_excel_app():
    try:
        import win32com.client as win32  # type: ignore
    except Exception as e:
        raise RuntimeError("El backend 'excel' requiere pywin32. Instala con: pip install pywin32") from e
    app = win32.Dispatch("Excel.Application")
    try:
        app.Visible = False
    except Exception:
        pass
    try:
        app.DisplayAlerts = False
    except Exception:
        pass
    return app


def write_cell_excel(ws, addr: str, value: Any):
    coord = a1_topleft(addr)
    ws.Range(coord).Value = ("" if value is None else value)


def write_mappings_row_excel(ws, ctx: Context, row: pd.Series, base_offset_rows: int):
    mappings: Dict[str, str] = ctx.cfg.get("mappings", {})
    for key_original, addr in mappings.items():
        nk = normalize_header(key_original) if ctx.cfg.get("normalize_headers", True) else key_original
        value = get_csv_value(row, ctx.header_map, nk, ctx.cfg.get("trim_values", True))
        # Normalizar tipo de documento del postulante
        if normalize_header("TIPO DOCUMENTO") == normalize_header(key_original):
            value = normalize_tipo_doc(value)
        # Normalizar SISBÉN del postulante
        if normalize_header(key_original) == normalize_header("¿SU HOGAR ESTA INSCRITO EN EL SISBÉN?"):
            value = normalize_sisben_postulante(value)
        if value is None and nk == normalize_header("PARENTESCO"):
            value = "POSTULANTE"

        top = a1_topleft(addr)
        col, r = a1_parse(top)
        rel = r - ctx.block.start_row
        new_row = ctx.block.start_row + base_offset_rows + rel
        new_addr = a1_with_row(top, new_row)
        write_cell_excel(ws, new_addr, value)


def write_familiares_excel(ws, ctx: Context, row: pd.Series, base_offset_rows: int):
    fam_list: List[Dict[str, str]] = ctx.cfg.get("familiares", [])
    if not fam_list:
        return
    familiares_dict: Dict[str, str] = fam_list[0]
    grouped = group_familiares_keys(familiares_dict)

    normalize = ctx.cfg.get("normalize_headers", True)
    trim_vals = ctx.cfg.get("trim_values", True)

    # Reservar y limpiar slots
    if ctx.cfg.get("reserve_family_slots", True):
        for i in sorted(grouped.keys()):
            mapping_i = grouped[i]
            for base_key, addr in mapping_i.items():
                top = a1_topleft(addr)
                col, r = a1_parse(top)
                rel = r - ctx.block.start_row
                new_row = ctx.block.start_row + base_offset_rows + rel
                if ":" in addr and normalize_header(base_key) == normalize_header("NOMBRES Y APELLIDOS"):
                    start, end = addr.split(":", 1)
                    start_col = column_index_from_string(a1_parse(start)[0])
                    end_col = column_index_from_string(a1_parse(end)[0])
                    for c in range(start_col, min(start_col + 4, end_col + 1)):
                        coord = f"{get_column_letter(c)}{new_row}"
                        write_cell_excel(ws, coord, None)
                else:
                    new_addr = a1_with_row(top, new_row)
                    write_cell_excel(ws, new_addr, None)

    for i in sorted(grouped.keys()):
        mapping_i = grouped[i]
        needed_cols_norm = [
            normalize_header(f"NOMBRES Y APELLIDOS{i}") if normalize else f"NOMBRES Y APELLIDOS{i}",
            normalize_header(f"PARENTESCO{i}") if normalize else f"PARENTESCO{i}",
        ]
        has_any = False
        for nk in needed_cols_norm:
            v = get_csv_value(row, ctx.header_map, nk, trim_vals)
            if pd.notna(v) and str(v).strip() != "":
                has_any = True
                break
        if not has_any:
            continue

        for base_key, addr in mapping_i.items():
            key_with_idx = f"{base_key}{i}".strip()
            nk = normalize_header(key_with_idx) if normalize else key_with_idx
            value = get_csv_value(row, ctx.header_map, nk, trim_vals)

            top = a1_topleft(addr)
            col, r = a1_parse(top)
            rel = r - ctx.block.start_row
            new_row = ctx.block.start_row + base_offset_rows + rel

            if normalize_header(base_key) == normalize_header("NOMBRES Y APELLIDOS") and ":" in addr:
                start, end = addr.split(":", 1)
                start_col = column_index_from_string(a1_parse(start)[0])
                end_col = column_index_from_string(a1_parse(end)[0])
                first, second, sur1, sur2 = split_full_name_spanish(value or "")
                pieces = [first, second, sur1, sur2]
                for offs, c in enumerate(range(start_col, min(start_col + 4, end_col + 1))):
                    coord = f"{get_column_letter(c)}{new_row}"
                    write_cell_excel(ws, coord, pieces[offs] if offs < len(pieces) else None)
            elif normalize_header(base_key) == normalize_header("PARENTESCO"):
                new_addr = a1_with_row(top, new_row)
                write_cell_excel(ws, new_addr, normalize_parentesco_familiar(value))
            elif normalize_header(base_key) == normalize_header("TIPO DOC"):
                new_addr = a1_with_row(top, new_row)
                write_cell_excel(ws, new_addr, normalize_tipo_doc(value))
            elif normalize_header(base_key) == normalize_header("SEGURIDAD SOCIAL"):
                new_addr = a1_with_row(top, new_row)
                write_cell_excel(ws, new_addr, normalize_seguridad_social_familiar(value))
            else:
                new_addr = a1_with_row(top, new_row)
                write_cell_excel(ws, new_addr, value)


def fill_single_sheet_excel_com(ctx: Context, template_path: str, sheet_name: str, out_path: str):
    app = _get_excel_app()
    try:
        tpl = os.path.abspath(template_path)
        out_abs = os.path.abspath(out_path)
        wb = app.Workbooks.Open(tpl)
        # Guardar como nueva copia para no tocar el template
        wb.SaveAs(out_abs)
        ws = wb.Worksheets(sheet_name)

        step = ctx.block.height + ctx.block.gap
        for pos, (_, row) in enumerate(ctx.df.iterrows()):
            offset = pos * step
            write_mappings_row_excel(ws, ctx, row, offset)
            write_familiares_excel(ws, ctx, row, offset)

        wb.Save()
        wb.Close(SaveChanges=True)
    finally:
        app.Quit()


def fill_per_file_excel_com(ctx: Context, template_path: str, sheet_name: str, output_dir: str):
    for idx, row in ctx.df.iterrows():
        app = _get_excel_app()
        try:
            tpl = os.path.abspath(template_path)
            filename_tpl = ctx.cfg.get("filename_template", "salida_{row_index}.xlsx")
            normalize = ctx.cfg.get("normalize_headers", True)
            nombres_key = normalize_header("NOMBRES DEL POSTULANTE ") if normalize else "NOMBRES DEL POSTULANTE "
            apellidos_key = normalize_header("APELLIDOS DEL POSTULANTE") if normalize else "APELLIDOS DEL POSTULANTE"
            nombres = get_csv_value(row, ctx.header_map, nombres_key, ctx.cfg.get("trim_values", True)) or "sin_nombres"
            apellidos = get_csv_value(row, ctx.header_map, apellidos_key, ctx.cfg.get("trim_values", True)) or "sin_apellidos"
            safe = lambda s: re.sub(r"[^A-Za-z0-9_\-]+", "_", str(s).strip())
            file_name = filename_tpl.format(
                row_index=idx + 1,
                nombres_del_postulante=safe(nombres),
                apellidos_del_postulante=safe(apellidos),
            )
            out_abs = os.path.abspath(os.path.join(output_dir, file_name))
            wb = app.Workbooks.Open(tpl)
            wb.SaveAs(out_abs)
            ws = wb.Worksheets(sheet_name)
            offset = 0
            write_mappings_row_excel(ws, ctx, row, offset)
            write_familiares_excel(ws, ctx, row, offset)
            wb.Save()
            wb.Close(SaveChanges=True)
        finally:
            app.Quit()


def main():
    parser = argparse.ArgumentParser(description="Llena formato.xlsx desde respuestas.csv usando config.json")
    parser.add_argument("--config", default="config.json", help="Ruta a config.json")
    parser.add_argument("--csv", default="respuestas.csv", help="Ruta a respuestas.csv")
    parser.add_argument("--mode", choices=["single", "files"], default="single", help="Modo de salida: single=un archivo con todos; files=un archivo por fila")
    parser.add_argument("--output", default=None, help="Nombre del archivo de salida en modo single (opcional)")
    parser.add_argument("--limit", type=int, default=None, help="Número máximo de filas del CSV a procesar (para pruebas)")
    parser.add_argument("--engine", choices=["openpyxl", "excel"], default=None, help="Motor de escritura: openpyxl (rápido) o excel (preserva validaciones)")
    args = parser.parse_args()

    ctx = prepare_context(args.config, args.csv)

    # Aplicar límite de filas si se especifica
    if args.limit is not None and args.limit >= 0:
        ctx.df = ctx.df.head(args.limit)

    template_path = ctx.cfg.get("template_path", "formato.xlsx")
    sheet_name = ctx.cfg.get("sheet_name")
    if not sheet_name:
        raise ValueError("'sheet_name' es requerido en config.json")

    output_dir = ctx.cfg.get("output_dir", "salidas")
    ensure_output_dir(output_dir)

    engine = args.engine or ctx.cfg.get("engine", "openpyxl")

    if engine == "excel":
        if args.mode == "single":
            base_out = args.output or "salida_formato.xlsx"
            out_path = os.path.join(output_dir, base_out)
            fill_single_sheet_excel_com(ctx, template_path, sheet_name, out_path)
            print(f"Archivo generado: {out_path}")
        else:
            fill_per_file_excel_com(ctx, template_path, sheet_name, output_dir)
            print(f"Archivos generados en: {output_dir}")
    else:
        if args.mode == "single":
            wb = open_template(template_path)
            wb = fill_single_sheet(ctx, wb, sheet_name)
            base_out = args.output or "salida_formato.xlsx"
            out_path = os.path.join(output_dir, base_out)
            final_path = _save_wb_safely(wb, out_path)
            print(f"Archivo generado: {final_path}")
        else:
            fill_per_file(ctx, template_path, sheet_name, output_dir)
            print(f"Archivos generados en: {output_dir}")


if __name__ == "__main__":
    main()
