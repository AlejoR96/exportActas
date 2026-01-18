#!/usr/bin/env python3
"""
Generador de actas (DOCX) a partir de un Excel.

- Lee un XLSX (por defecto la primera hoja).
- Por fila toma: Nombre, IP, SistemaOperativo, RolApp, UnidaddeNegocio.
- Usa un DOCX base (plantilla) ubicado en la MISMA carpeta que este script (por defecto: template.docx).
- Genera un paquete de actas en una carpeta con la fecha de hoy (America/Bogota) en esa misma ruta.

Uso:
  python generar_actas.py InfoInfraPromigas.xlsx

Opcional:
  python generar_actas.py "C:\\ruta con espacios\\InfoInfraPromigas.xlsx" --sheet AdminACN_100% --template template.docx

Notas:
- Los campos "estáticos" (fecha/lugar/firmas/link repositorio) NO se tocan; quedan como están en la plantilla.
- El nombre de archivo de salida se sanitiza (Windows) y, si el campo IP trae múltiples IPs/comas/saltos de línea,
  se usa la PRIMERA IPv4 encontrada para el nombre del archivo.
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from docx import Document
from openpyxl import load_workbook

try:
    from zoneinfo import ZoneInfo  # py3.9+
except Exception:  # pragma: no cover
    ZoneInfo = None


@dataclass
class RowData:
    nombre: str
    ip: str
    so: str
    rol: str
    unidad: str


def _today_ymd() -> str:
    if ZoneInfo is not None:
        try:
            return dt.datetime.now(ZoneInfo("America/Bogota")).date().isoformat()
        except Exception:
            pass
    return dt.date.today().isoformat()


def _find_template(script_dir: Path, template_arg: Optional[str]) -> Path:
    if template_arg:
        p = (script_dir / template_arg).resolve() if not Path(template_arg).is_absolute() else Path(template_arg)
        if not p.exists():
            raise FileNotFoundError(f"No encuentro la plantilla DOCX: {p}")
        return p

    # Prefer common names
    for name in ("template.docx", "plantilla.docx", "PLANTILLA.docx"):
        p = script_dir / name
        if p.exists():
            return p

    # Otherwise, choose if there is exactly one DOCX in the folder.
    docxs = [p for p in script_dir.glob("*.docx") if not p.name.startswith("~$")]
    if len(docxs) == 1:
        return docxs[0]

    raise FileNotFoundError(
        "No pude determinar la plantilla DOCX. "
        "Coloca un archivo llamado 'template.docx' (recomendado), "
        "o usa --template <archivo.docx>."
    )


def _iter_all_paragraphs_and_tables(doc: Document):
    """Yield paragraphs from body, tables, headers and footers."""

    def walk_table(table):
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
                for t in cell.tables:
                    yield from walk_table(t)

    # Main body
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        yield from walk_table(t)

    # Headers/footers
    for section in doc.sections:
        for hf in (section.header, section.footer):
            for p in hf.paragraphs:
                yield p
            for t in hf.tables:
                yield from walk_table(t)


def _replace_in_paragraph(paragraph, replacements: Dict[str, str]) -> None:
    """Replace text while trying to preserve formatting."""
    if not paragraph.runs:
        return

    # Fast path: per-run replacement
    any_run_hit = False
    for run in paragraph.runs:
        original = run.text
        updated = original
        for old, new in replacements.items():
            if old and old in updated:
                updated = updated.replace(old, new)
        if updated != original:
            run.text = updated
            any_run_hit = True

    if any_run_hit:
        return

    # Slow path: across-run replacement
    full = "".join(r.text for r in paragraph.runs)
    if not full:
        return

    new_full = full
    for old, new in replacements.items():
        if old and old in new_full:
            new_full = new_full.replace(old, new)

    if new_full != full:
        paragraph.runs[0].text = new_full
        for r in paragraph.runs[1:]:
            r.text = ""


def _build_replacements(data: RowData) -> Dict[str, str]:
    """Build replacements mapping using placeholders only (recommended)."""
    reps: Dict[str, str] = {}

    reps["{{NOMBRE_SERVIDOR}}"] = data.nombre
    reps["{{IP}}"] = data.ip
    reps["{{SISTEMA_OPERATIVO}}"] = data.so
    reps["{{ROL}}"] = data.rol
    reps["{{UNIDAD_NEGOCIO}}"] = data.unidad

    # Also support alternative placeholder styles
    reps["<<NOMBRE_SERVIDOR>>"] = data.nombre
    reps["<<IP>>"] = data.ip
    reps["<<SISTEMA_OPERATIVO>>"] = data.so
    reps["<<ROL>>"] = data.rol
    reps["<<UNIDAD_NEGOCIO>>"] = data.unidad

    return reps


def _read_rows_from_xlsx(xlsx_path: Path, sheet_name: Optional[str]) -> List[RowData]:
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb[wb.sheetnames[0]]

    header_cells = next(ws.iter_rows(min_row=1, max_row=1))
    headers = [c.value for c in header_cells]
    idx = {str(h).strip(): i for i, h in enumerate(headers) if h is not None}

    required = ["Nombre", "IP", "SistemaOperativo", "RolApp", "UnidaddeNegocio"]
    missing = [c for c in required if c not in idx]
    if missing:
        raise ValueError(
            "El Excel no tiene las columnas requeridas: " + ", ".join(missing) +
            ". Ajusta el archivo o modifica el script para mapear otras columnas."
        )

    rows: List[RowData] = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        def _s(v) -> str:
            if v is None:
                return ""
            return v.strip() if isinstance(v, str) else str(v).strip()

        nombre = _s(r[idx["Nombre"]])
        ip = _s(r[idx["IP"]])
        so = _s(r[idx["SistemaOperativo"]])
        rol = _s(r[idx["RolApp"]])
        unidad = _s(r[idx["UnidaddeNegocio"]])

        if not nombre or not ip:
            continue

        rows.append(RowData(nombre=nombre, ip=ip, so=so, rol=rol, unidad=unidad))

    return rows


def _first_ipv4(text: str) -> Optional[str]:
    # Busca la primera IPv4 en el texto (si vienen varias IPs separadas por coma o saltos de línea)
    m = re.search(r"\b\d{1,3}(?:\.\d{1,3}){3}\b", text or "")
    return m.group(0) if m else None


def _safe_stem(stem: str, max_len: int = 80) -> str:
    """
    Limpia el nombre para que sea válido en Windows:
    - Remueve caracteres inválidos y de control (incluye saltos de línea)
    - Reemplaza espacios/separadores por '_'
    - Recorta longitud para evitar rutas largas
    """
    if not stem:
        stem = "ACTA"

    # Quita caracteres de control (incluye \n, \r, \t)
    stem = re.sub(r"[\x00-\x1f\x7f]+", " ", stem)

    # Reemplaza separadores comunes por underscore
    stem = re.sub(r"[,\s]+", "_", stem.strip())

    # Quita caracteres inválidos en Windows: <>:"/\|?*
    stem = re.sub(r'[<>:"/\\\\|?*]+', "-", stem)

    # Quita puntos/espacios al final (Windows no lo permite)
    stem = stem.strip(" .")

    # Colapsa múltiples '_' o '-'
    stem = re.sub(r"[_-]{2,}", "_", stem)

    # Recorta
    if len(stem) > max_len:
        stem = stem[:max_len].rstrip("_- .")

    return stem or "ACTA"


def _output_filename(data: RowData) -> str:
    ip_for_name = _first_ipv4(data.ip) or data.ip
    base = ip_for_name if ip_for_name else (data.nombre or "ACTA")
    safe = _safe_stem(base)
    return f"ACTA_DE_ENTREGA_{safe}.docx"


def generate_actas(xlsx_path: Path, template_path: Path, out_dir: Path, sheet_name: Optional[str] = None) -> Tuple[int, List[Path]]:
    out_dir.mkdir(parents=True, exist_ok=True)
    data_rows = _read_rows_from_xlsx(xlsx_path, sheet_name)

    generated: List[Path] = []
    for data in data_rows:
        doc = Document(template_path)
        replacements = _build_replacements(data)
        for p in _iter_all_paragraphs_and_tables(doc):
            _replace_in_paragraph(p, replacements)

        out_path = out_dir / _output_filename(data)
        doc.save(out_path)
        generated.append(out_path)

    return len(generated), generated


def main() -> int:
    ap = argparse.ArgumentParser(description="Genera actas DOCX desde un XLSX usando una plantilla DOCX.")
    ap.add_argument("xlsx", help="Nombre o ruta del archivo .xlsx")
    ap.add_argument("--sheet", default=None, help="Nombre de la hoja (opcional). Si no se indica, usa la primera.")
    ap.add_argument("--template", default=None, help="Nombre/ruta del DOCX plantilla (opcional).")
    ap.add_argument(
        "--out",
        default=None,
        help="Carpeta de salida (opcional). Por defecto: carpeta con fecha YYYY-MM-DD en el directorio del script.",
    )

    args = ap.parse_args()

    script_dir = Path(__file__).resolve().parent

    # XLSX: si el usuario pasa ruta relativa, se interpreta relativa AL DIRECTORIO DONDE ESTÁ EL SCRIPT.
    xlsx_path = Path(args.xlsx)
    if not xlsx_path.is_absolute():
        xlsx_path = (script_dir / xlsx_path).resolve()
    if not xlsx_path.exists():
        raise FileNotFoundError(
            f"No encuentro el XLSX: {xlsx_path}\n"
            f"- Verifica que el archivo esté en esa carpeta, o ejecuta con la ruta completa.\n"
            f"- Si la ruta tiene espacios, ponla entre comillas."
        )

    template_path = _find_template(script_dir, args.template)

    if args.out:
        out_dir = Path(args.out)
        if not out_dir.is_absolute():
            out_dir = (script_dir / out_dir).resolve()
    else:
        out_dir = (script_dir / _today_ymd()).resolve()

    n, files = generate_actas(xlsx_path, template_path, out_dir, args.sheet)
    print(f"OK: generadas {n} actas en: {out_dir}")
    if n:
        print("Ejemplo:", files[0])
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
