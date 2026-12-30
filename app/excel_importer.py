import re
import unicodedata
from datetime import datetime, date
from typing import Optional
import openpyxl
from sqlalchemy.orm import Session

from app.models import MilestonePO, Document, DocumentRevision

PLACEHOLDER_CODES = {"TBD", "POR DEFINIR", "S/C", "SIN CODIGO", "PENDIENTE", "N/A", "-"}


def _norm(text: str) -> str:
    if not text:
        return ""
    s = str(text).strip().upper()
    s = "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s)


def _parse_date(val) -> Optional[date]:
    if val is None or val == "":
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    if not s or s in ("-", "N/A", "S/F", "SIN FECHA", "---"):
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d", "%d/%m/%y"):
        try:
            return datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def _normalize_rev_code(raw_rev) -> str:
    if raw_rev is None:
        return "PENDIENTE"
    s = str(raw_rev).strip().upper()
    if s in ("", "-", "---", "N/A", "SIN EMITIR", "NAN", "NONE"):
        return "PENDIENTE"
    return s


def classify_revision_and_progress(
    rev_raw: str,
    notes: Optional[str] = None,
    has_emission_data: bool = False,
    is_cancelled_flag: bool = False,
) -> tuple[str, str, float, bool]:
    """
    Clasifica cada fila del Listado Maestro en (rev_clean, group_code, progress_pct, is_cancelled_db):
    - REV A -> RI (60%)
    - REV B -> RD (70%)
    - REV C..Z -> RC (100%)
    - REV 0..N -> APC (100%)
    - Emitido para eliminar -> EL (100%)
    - Cancelado sin emitir -> CANCEL (100%)
    - Sin emitir -> SIN EMITIR (0%)
    """
    rev_u = _norm(rev_raw)
    notes_u = _norm(notes or "")

    is_for_delete = (
        "PARA ELIMINAR" in notes_u
        or "EMITIDO PARA ELIMINAR" in notes_u
        or "ELIMINACION" in notes_u
        or rev_u in ("EL", "ELIMINAR", "PARA ELIMINAR")
    )
    is_cancel_word = (
        is_cancelled_flag
        or rev_u in ("CANCEL", "CANCELADO", "ANULADO", "NO APLICA")
        or "CANCELADO" in notes_u
        or "NO APLICA" in notes_u
    )

    if rev_u == "ELIMINADO":
        if has_emission_data or is_for_delete:
            return "ELIMINADO", "EL", 100.0, True
        return "CANCELADO", "CANCEL", 100.0, True

    if is_for_delete:
        label = rev_raw.strip().upper() if rev_u not in ("EL", "ELIMINAR", "PARA ELIMINAR", "") else "ELIMINADO"
        return label, "EL", 100.0, True

    if is_cancel_word and not has_emission_data:
        return "CANCELADO", "CANCEL", 100.0, True

    if rev_u in ("", "PENDIENTE", "SIN EMITIR", "-", "---", "N/A"):
        return "PENDIENTE", "SIN EMITIR", 0.0, False

    if rev_u == "A":
        return "A", "RI", 60.0, False
    if rev_u == "B":
        return "B", "RD", 70.0, False
    if re.match(r"^[C-Z]$", rev_u):
        return rev_u, "RC", 100.0, False
    if re.match(r"^[0-9]+$", rev_u):
        return rev_u, "APC", 100.0, False

    return rev_raw.strip().upper(), "RC", 100.0, False


def _get_or_create_milestone(db: Session, project_id: int, milestone_raw: Optional[str], po_raw: Optional[str]) -> Optional[int]:
    m_clean = str(milestone_raw).strip() if milestone_raw not in (None, "") else ""
    po_clean = str(po_raw).strip() if po_raw not in (None, "") else ""
    if not m_clean and not po_clean:
        return None

    m_name = m_clean or "Sin Hito"
    po_num = po_clean or "Sin PO"

    existing = (
        db.query(MilestonePO)
        .filter_by(project_id=project_id, milestone_name=m_name, po_number=po_num)
        .first()
    )
    if existing:
        return existing.id

    new_ms = MilestonePO(project_id=project_id, milestone_name=m_name, po_number=po_num)
    db.add(new_ms)
    db.flush()
    return new_ms.id


def _detect_columns(headers: list[str]) -> dict[str, int]:
    col_map = {}
    for idx, h in enumerate(headers):
        # Ignorar columna F (índice 5, revisión contractual proyectada)
        if idx == 5:
            continue

        hn = _norm(h)
        if not hn:
            continue

        if hn in ("ITEM", "NO", "N", "N°", "#") or "ITEM" in hn:
            col_map.setdefault("item", idx)
        elif "AREA" in hn or "DISCIPLINA" in hn:
            col_map.setdefault("area", idx)
        elif "CODIGO" in hn or "CODE" in hn or "DOCUMENTO" in hn:
            col_map.setdefault("doc_code", idx)
        elif "DESCRIPCION" in hn or "TITULO" in hn or "NOMBRE" in hn:
            col_map.setdefault("description", idx)
        elif "HITO" in hn or "MILESTONE" in hn:
            col_map.setdefault("milestone", idx)
        elif hn == "PO" or "ORDEN DE PAGO" in hn or "PO NUMBER" in hn or hn == "OC":
            col_map.setdefault("po", idx)
        elif "FASE" in hn or "PHASE" in hn:
            col_map.setdefault("phase", idx)
        elif (("PLANIFICADA" in hn or "ESTIMADA" in hn or "PROGRAMADA" in hn or "PLANNED" in hn) and "FECHA" in hn) or hn in ("PLANIFICADA", "FECHA ESTIMADA"):
            col_map.setdefault("planned_date", idx)
        elif idx == 11 or hn in ("REV", "REVISION", "REV.") or ("REVISION" in hn and "FECHA" not in hn):
            col_map["rev"] = idx
        elif idx == 12 or (("EMISION" in hn or "ISSUE" in hn) and "FECHA" in hn) or hn in ("EMISION", "FECHA DE EMISION", "FECHA"):
            col_map["issue_date"] = idx
        elif "TRANSMITTAL" in hn or hn in ("TR", "TRANSMITAL"):
            col_map.setdefault("transmittal", idx)
        elif idx == 18 or "SCCP" in hn:
            col_map["sccp"] = idx
        elif "NOTA" in hn or "COMENTARIO" in hn or "OBSERVACION" in hn or "ESTADO" in hn or "STATUS" in hn:
            col_map.setdefault("notes", idx)

    # Forzar Columna L (índice 11) = Revisión, M (índice 12) = Fecha de Emisión y S (índice 18) = COMENTARIOS SCCP
    if len(headers) > 11:
        col_map["rev"] = 11
    if len(headers) > 12:
        col_map["issue_date"] = 12
    if len(headers) > 18:
        col_map["sccp"] = 18

    return col_map


def import_master_excel(file_path: str, project_id: int, db: Session) -> dict:
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active

    header_row_idx = None
    col_map = {}

    for r_idx in range(1, min(16, ws.max_row + 1)):
        row_vals = [ws.cell(row=r_idx, column=c).value for c in range(1, ws.max_column + 1)]
        detected = _detect_columns([str(v or "") for v in row_vals])
        if "doc_code" in detected and "description" in detected:
            header_row_idx = r_idx
            col_map = detected
            break

    if header_row_idx is None:
        raise ValueError("No se encontraron las columnas obligatorias 'Código' y 'Descripción' en las primeras 15 filas del Excel.")

    # Respaldo directo: si la hoja tiene al menos 19 columnas, asegurar lectura de la columna S (índice 18)
    if ws.max_column >= 19:
        col_map["sccp"] = 18

    parsed_rows = []
    excel_codes_set = set()
    tbd_counter = 0

    for r_idx in range(header_row_idx + 1, ws.max_row + 1):
        raw_code = ws.cell(row=r_idx, column=col_map["doc_code"] + 1).value
        raw_desc = ws.cell(row=r_idx, column=col_map["description"] + 1).value
        description = str(raw_desc).strip() if raw_desc is not None else ""
        if not description:
            continue

        area_val = ws.cell(row=r_idx, column=col_map["area"] + 1).value if "area" in col_map else None
        area = str(area_val).strip().upper() if area_val not in (None, "") else "GENERAL"

        item_val = ws.cell(row=r_idx, column=col_map["item"] + 1).value if "item" in col_map else None
        try:
            item_number = int(float(item_val)) if item_val not in (None, "") else len(parsed_rows) + 1
        except (ValueError, TypeError):
            item_number = len(parsed_rows) + 1

        raw_code_str = str(raw_code).strip().upper() if raw_code is not None else ""
        if _norm(raw_code_str) in ("CODIGO", "CODIGO DOCUMENTO", "TOTAL"):
            continue

        if not raw_code_str or _norm(raw_code_str) in PLACEHOLDER_CODES:
            tbd_counter += 1
            area_prefix = re.sub(r"[^A-Z0-9]", "", _norm(area))[:4] or "GEN"
            doc_code = f"TBD-{area_prefix}-{item_number:03d}"
            while doc_code in excel_codes_set:
                tbd_counter += 1
                doc_code = f"TBD-{area_prefix}-{item_number:03d}-{tbd_counter}"
        else:
            doc_code = raw_code_str
            if doc_code in excel_codes_set:
                doc_code = f"{doc_code}-DUP-{item_number}"

        ms_val = ws.cell(row=r_idx, column=col_map["milestone"] + 1).value if "milestone" in col_map else None
        po_val = ws.cell(row=r_idx, column=col_map["po"] + 1).value if "po" in col_map else None
        phase_val = ws.cell(row=r_idx, column=col_map["phase"] + 1).value if "phase" in col_map else None
        planned_val = ws.cell(row=r_idx, column=col_map["planned_date"] + 1).value if "planned_date" in col_map else None
        rev_val = ws.cell(row=r_idx, column=col_map["rev"] + 1).value if "rev" in col_map else None
        issue_val = ws.cell(row=r_idx, column=col_map["issue_date"] + 1).value if "issue_date" in col_map else None
        tr_val = ws.cell(row=r_idx, column=col_map["transmittal"] + 1).value if "transmittal" in col_map else None
        notes_val = ws.cell(row=r_idx, column=col_map["notes"] + 1).value if "notes" in col_map else None
        sccp_val = ws.cell(row=r_idx, column=col_map["sccp"] + 1).value if "sccp" in col_map else None

        rev_raw = _normalize_rev_code(rev_val)
        issue_date = _parse_date(issue_val)
        tr_clean = (
            str(tr_val).strip()
            if tr_val not in (None, "") and str(tr_val).strip() not in ("-", "---", "N/A", "Sin emitir")
            else None
        )

        # Lectura textual completa de la columna S (COMENTARIOS SCCP), preservando saltos de línea
        sccp_clean = None
        if sccp_val not in (None, ""):
            sccp_text = str(sccp_val).replace("\r\n", "\n").strip()
            if sccp_text and _norm(sccp_text) not in ("NO", "-", "---", "N/A", "NAN", "NONE"):
                sccp_clean = sccp_text

        notes_clean = (
            str(notes_val).strip()
            if notes_val not in (None, "") and str(notes_val).strip() not in ("-", "—", "---")
            else None
        )

        excel_codes_set.add(doc_code)
        parsed_rows.append({
            "item_number": item_number,
            "area": area,
            "doc_code": doc_code,
            "description": description,
            "milestone_raw": ms_val,
            "po_raw": po_val,
            "phase": str(phase_val).strip() if phase_val not in (None, "") else None,
            "planned_date": _parse_date(planned_val),
            "rev_raw": rev_raw,
            "issue_date": issue_date,
            "tr_clean": tr_clean,
            "notes_clean": notes_clean,
            "sccp_clean": sccp_clean,
        })

    if not parsed_rows:
        raise ValueError("No se encontraron filas válidas de documentos en la hoja activa del Excel.")

    existing_docs = db.query(Document).filter_by(project_id=project_id).all()
    by_code = {d.doc_code.strip().upper(): d for d in existing_docs if d.doc_code}

    orphan_by_area_desc = {}
    for d in existing_docs:
        code_u = d.doc_code.strip().upper() if d.doc_code else ""
        if code_u not in excel_codes_set:
            key = (_norm(d.area), _norm(d.description))
            orphan_by_area_desc.setdefault(key, []).append(d)

    nuevos = 0
    actualizados = 0
    renombrados = 0
    con_comentarios_sccp = 0
    matched_doc_ids = set()

    for row in parsed_rows:
        code = row["doc_code"]
        ms_id = _get_or_create_milestone(db, project_id, row["milestone_raw"], row["po_raw"])

        doc = by_code.get(code)
        if not doc:
            key = (_norm(row["area"]), _norm(row["description"]))
            candidates = orphan_by_area_desc.get(key, [])
            if candidates:
                doc = candidates.pop(0)
                doc.doc_code = code
                by_code[code] = doc
                renombrados += 1

        if doc:
            actualizados += 1
        else:
            doc = Document(project_id=project_id, doc_code=code)
            db.add(doc)
            by_code[code] = doc
            nuevos += 1

        has_emission_data = row["issue_date"] is not None or bool(row["tr_clean"])
        rev_clean, group_code, pct, is_canc = classify_revision_and_progress(
            row["rev_raw"],
            notes=row["notes_clean"],
            has_emission_data=has_emission_data,
        )

        doc.item_number = row["item_number"]
        doc.area = row["area"]
        doc.description = row["description"]
        if ms_id is not None:
            doc.milestone_po_id = ms_id
        doc.planned_date = row["planned_date"]
        doc.phase = row["phase"]
        doc.is_cancelled = is_canc
        doc.current_rev = rev_clean
        doc.current_rev_date = row["issue_date"] if group_code not in ("SIN EMITIR", "CANCEL") else None
        doc.current_transmittal = row["tr_clean"] if group_code not in ("SIN EMITIR", "CANCEL") else None
        doc.current_status = row["notes_clean"]
        doc.sccp_comments = row["sccp_clean"]
        doc.current_epc_pct = pct
        doc.current_pm_pct = pct

        if row["sccp_clean"]:
            con_comentarios_sccp += 1

        db.flush()
        matched_doc_ids.add(doc.id)

        db.query(DocumentRevision).filter_by(document_id=doc.id).delete()
        if group_code not in ("SIN EMITIR", "CANCEL") and row["issue_date"]:
            db.add(
                DocumentRevision(
                    document_id=doc.id,
                    rev_code=rev_clean,
                    issue_date=row["issue_date"],
                    transmittal_code=row["tr_clean"],
                    status_comments=row["notes_clean"],
                    epc_pct_snapshot=pct,
                    pm_pct_snapshot=pct,
                )
            )

    eliminados = 0
    for d in existing_docs:
        if d.id not in matched_doc_ids:
            db.query(DocumentRevision).filter_by(document_id=d.id).delete()
            db.delete(d)
            eliminados += 1

    db.commit()
    return {
        "filas_procesadas": len(parsed_rows),
        "documentos_nuevos": nuevos,
        "documentos_actualizados": actualizados,
        "codigos_renombrados": renombrados,
        "codigos_antiguos_eliminados": eliminados,
        "con_comentarios_sccp": con_comentarios_sccp,
    }