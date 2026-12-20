import re
from io import BytesIO
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from sqlalchemy.orm import Session
from app.models import Project, Document, MilestonePO, RFI

MILESTONE_LEGENDS = {
    "HITO 1": "Hito 1 (Octubre)",
    "HITO 2": "Hito 2 (Noviembre)",
    "HITO 3": "Hito 3 (Diciembre)",
    "HITO 4": "Hito 4 (Enero)",
    "HITO 5": "Hito 5 (Febrero)",
}


def format_milestone_legend(name: str | None) -> str:
    if not name:
        return ""
    clean = name.strip()
    key = re.sub(r"\s+", " ", clean.upper())
    return MILESTONE_LEGENDS.get(key, clean)


def generate_project_excel_report(project_id: int, db: Session) -> BytesIO:
    project = db.query(Project).filter_by(id=project_id).first()
    docs = (
        db.query(Document)
        .filter_by(project_id=project_id)
        .order_by(Document.item_number.asc(), Document.doc_code.asc())
        .all()
    )
    milestones = db.query(MilestonePO).filter_by(project_id=project_id).all()
    rfis = (
        db.query(RFI)
        .filter_by(project_id=project_id)
        .order_by(RFI.issued_date.desc())
        .all()
    )

    wb = openpyxl.Workbook()

    # Estilos corporativos monocromáticos
    header_fill = PatternFill(start_color="18181B", end_color="18181B", fill_type="solid")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=14, bold=True, color="09090B")
    bold_font = Font(name="Calibri", size=10, bold=True)
    regular_font = Font(name="Calibri", size=10)
    thin_border = Border(
        left=Side(style="thin", color="D4D4D8"),
        right=Side(style="thin", color="D4D4D8"),
        top=Side(style="thin", color="D4D4D8"),
        bottom=Side(style="thin", color="D4D4D8"),
    )

    def style_header_row(ws, row_num):
        for cell in ws[row_num]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border

    def auto_width(ws, max_w=45):
        for col in ws.columns:
            length = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(length + 4, 12), max_w)

    # ==========================================
    # PESTAÑA 1: RESUMEN EJECUTIVO & HITOS
    # ==========================================
    ws_exec = wb.active
    ws_exec.title = "Resumen Ejecutivo"

    ws_exec["A1"] = f"INFORME DE CONTROL DOCUMENTAL Y AVANCE — {project.name.upper()}"
    ws_exec["A1"].font = title_font
    ws_exec["A2"] = f"Código Proyecto: {project.code} | Fecha de Corte: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws_exec["A2"].font = Font(name="Calibri", size=10, italic=True, color="52525B")

    total_docs = len(docs)
    cancelled_docs = sum(1 for d in docs if d.is_cancelled)
    pending_docs = sum(1 for d in docs if d.current_rev == "PENDIENTE" and not d.is_cancelled)
    issued_docs = total_docs - cancelled_docs - pending_docs
    avg_epc = round(sum(float(d.current_epc_pct or 0) for d in docs) / total_docs, 2) if total_docs else 0.0
    avg_pm = round(sum(float(d.current_pm_pct or 0) for d in docs) / total_docs, 2) if total_docs else 0.0

    ws_exec.append([])
    ws_exec.append(["INDICADOR CLAVE (KPI)", "VALOR"])
    style_header_row(ws_exec, 4)

    kpis_rows = [
        ("Total Entregables Registrados", total_docs),
        ("Entregables Emitidos", issued_docs),
        ("Entregables Pendientes", pending_docs),
        ("Entregables Eliminados", cancelled_docs),
        ("Avance Global Meta PM (Rev C–Z = 100%)", f"{avg_pm}%"),
        ("Avance Global Estándar EPC (Rev 0 = 100%)", f"{avg_epc}%"),
        ("RFIs Totales / Abiertos", f"{len(rfis)} / {sum(1 for r in rfis if r.status in ('ABIERTO', 'EN_REVISION'))}"),
    ]
    for label, val in kpis_rows:
        ws_exec.append([label, val])
        r_idx = ws_exec.max_row
        ws_exec.cell(r_idx, 1).font = bold_font
        ws_exec.cell(r_idx, 2).font = regular_font
        ws_exec.cell(r_idx, 1).border = thin_border
        ws_exec.cell(r_idx, 2).border = thin_border

    # Tabla Avance por Disciplina
    ws_exec.append([])
    ws_exec.append(["DISCIPLINA / ÁREA", "TOTAL DOCS", "EMITIDOS", "% AVANCE PM", "% AVANCE EPC"])
    style_header_row(ws_exec, ws_exec.max_row)

    area_map = {}
    for d in docs:
        a = d.area or "GENERAL"
        area_map.setdefault(a, {"total": 0, "emitidos": 0, "epc": 0.0, "pm": 0.0})
        area_map[a]["total"] += 1
        if d.current_rev != "PENDIENTE" and not d.is_cancelled:
            area_map[a]["emitidos"] += 1
        area_map[a]["epc"] += float(d.current_epc_pct or 0)
        area_map[a]["pm"] += float(d.current_pm_pct or 0)

    for area, v in sorted(area_map.items(), key=lambda x: x[1]["total"], reverse=True):
        ws_exec.append([
            area,
            v["total"],
            v["emitidos"],
            round(v["pm"] / v["total"], 2),
            round(v["epc"] / v["total"], 2),
        ])
        for c in ws_exec[ws_exec.max_row]:
            c.border = thin_border
            c.font = regular_font

    # Tabla Avance por Hitos / PO
    ws_exec.append([])
    ws_exec.append(["HITO", "ORDEN DE PAGO (PO)", "TOTAL DOCS", "COMPLETADOS PM", "% AVANCE PM", "% AVANCE EPC"])
    style_header_row(ws_exec, ws_exec.max_row)

    for m in milestones:
        m_docs = [d for d in docs if d.milestone_po_id == m.id]
        if not m_docs:
            continue
        m_tot = len(m_docs)
        ws_exec.append([
            format_milestone_legend(m.milestone_name),
            m.po_number,
            m_tot,
            sum(1 for d in m_docs if float(d.current_pm_pct or 0) >= 100.0),
            round(sum(float(d.current_pm_pct or 0) for d in m_docs) / m_tot, 2),
            round(sum(float(d.current_epc_pct or 0) for d in m_docs) / m_tot, 2),
        ])
        for c in ws_exec[ws_exec.max_row]:
            c.border = thin_border
            c.font = regular_font

    auto_width(ws_exec)

    # ==========================================
    # PESTAÑA 2: MATRIZ MAESTRA DE DOCUMENTOS
    # ==========================================
    ws_docs = wb.create_sheet(title="Matriz Documentos")
    ws_docs.append([
        "ITEM", "ÁREA", "CÓDIGO DOCUMENTO", "DESCRIPCIÓN", "HITO", "PO",
        "FASE", "FECHA PLANIFICADA", "REV ACTUAL", "FECHA EMISIÓN",
        "TRANSMITTAL", "% AVANCE PM", "% AVANCE EPC",
        "COMENTARIOS SCCP", "BITÁCORA / COMENTARIOS"
    ])
    style_header_row(ws_docs, 1)
    ws_docs.freeze_panes = "A2"
    ws_docs.auto_filter.ref = f"A1:O{len(docs) + 1}"

    for d in docs:
        ws_docs.append([
            d.item_number,
            d.area,
            d.doc_code,
            d.description,
            format_milestone_legend(d.milestone_po.milestone_name) if d.milestone_po else "",
            d.milestone_po.po_number if d.milestone_po else "",
            d.phase or "",
            d.planned_date.strftime("%Y-%m-%d") if d.planned_date else "",
            d.current_rev,
            d.current_rev_date.strftime("%Y-%m-%d") if d.current_rev_date else "",
            d.current_transmittal or "",
            float(d.current_pm_pct or 0),
            float(d.current_epc_pct or 0),
            d.sccp_comments or "",
            d.current_status or "",
        ])
        for c in ws_docs[ws_docs.max_row]:
            c.border = thin_border
            c.font = regular_font

    auto_width(ws_docs, max_w=50)

    # ==========================================
    # PESTAÑA 3: CONTROL DE RFIs
    # ==========================================
    ws_rfis = wb.create_sheet(title="Control RFIs")
    ws_rfis.append([
        "N° RFI", "ASUNTO", "DISCIPLINA", "DOCUMENTO ASOCIADO", "FECHA EMISIÓN",
        "FECHA LÍMITE", "FECHA RESPUESTA", "ESTADO", "IMPACTO CRONOGRAMA",
        "IMPACTO COSTO", "CONSULTA", "RESPUESTA"
    ])
    style_header_row(ws_rfis, 1)
    ws_rfis.freeze_panes = "A2"
    ws_rfis.auto_filter.ref = f"A1:L{max(len(rfis) + 1, 2)}"

    doc_lookup = {d.id: d.doc_code for d in docs}
    for r in rfis:
        ws_rfis.append([
            r.rfi_number,
            r.subject,
            r.discipline or "",
            doc_lookup.get(r.document_id, ""),
            r.issued_date.strftime("%Y-%m-%d") if r.issued_date else "",
            r.due_date.strftime("%Y-%m-%d") if r.due_date else "",
            r.answered_date.strftime("%Y-%m-%d") if r.answered_date else "",
            r.status,
            "SÍ" if r.impacts_schedule else "NO",
            "SÍ" if r.impacts_cost else "NO",
            r.question_summary or "",
            r.answer_summary or "",
        ])
        for c in ws_rfis[ws_rfis.max_row]:
            c.border = thin_border
            c.font = regular_font

    auto_width(ws_rfis, max_w=45)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output