import os
import tempfile
from datetime import date
from typing import Optional
from fastapi import FastAPI, Depends, HTTPException, Header, UploadFile, File, Query
from fastapi.responses import FileResponse, StreamingResponse
from pydantic import BaseModel
from sqlalchemy.orm import Session
from sqlalchemy import or_

from app.database import get_db
from app.models import Project, MilestonePO, Document, DocumentRevision, RFI
from app.excel_importer import (
    import_master_excel,
    classify_revision_and_progress,
    _norm,
)
from app.excel_exporter import generate_project_excel_report

app = FastAPI(title="DVS Control Documental & Avance API", version="2.3.0")

ADMIN_API_KEY = os.getenv("ADMIN_API_KEY", "Cien44438777258170926068297")

NO_CACHE_HEADERS = {
    "Cache-Control": "no-store, no-cache, must-revalidate, max-age=0",
    "Pragma": "no-cache",
    "Expires": "0",
}

MILESTONE_CATALOG = [
    {"key": "HITO 1", "label": "Hito 1 (Octubre)", "month_num": 10},
    {"key": "HITO 2", "label": "Hito 2 (Noviembre)", "month_num": 11},
    {"key": "HITO 3", "label": "Hito 3 (Diciembre)", "month_num": 12},
    {"key": "HITO 4", "label": "Hito 4 (Enero)", "month_num": 1},
    {"key": "HITO 5", "label": "Hito 5 (Febrero)", "month_num": 2},
]


@app.get("/", include_in_schema=False)
def serve_frontend():
    return FileResponse("frontend/index.html", headers=NO_CACHE_HEADERS)


@app.get("/admin", include_in_schema=False)
def serve_admin_frontend():
    return FileResponse("frontend/admin.html", headers=NO_CACHE_HEADERS)


def verify_admin(x_admin_key: str = Header(None)):
    if x_admin_key != ADMIN_API_KEY:
        raise HTTPException(status_code=403, detail="Clave de administrador inválida o ausente")


def canonical_milestone_key(name: Optional[str]) -> Optional[str]:
    if not name:
        return None
    n = _norm(name)
    for item in MILESTONE_CATALOG:
        if item["key"] in n:
            return item["key"]
    return name.strip().upper()


def format_milestone_legend(name: Optional[str]) -> Optional[str]:
    key = canonical_milestone_key(name)
    if not key:
        return None
    for item in MILESTONE_CATALOG:
        if item["key"] == key:
            return item["label"]
    return name.strip()


def get_current_month_milestone_key() -> str:
    m = date.today().month
    for item in MILESTONE_CATALOG:
        if item["month_num"] == m:
            return item["key"]
    return "HITO 3"


def resolve_effective_document_state(d: Document) -> dict:
    has_emission = (
        d.current_rev_date is not None
        or bool(d.current_transmittal and d.current_transmittal.strip())
    )
    rev_clean, group_code, pct, is_canc = classify_revision_and_progress(
        d.current_rev or "PENDIENTE",
        notes=d.current_status,
        has_emission_data=has_emission,
        is_cancelled_flag=bool(d.is_cancelled),
    )
    if d.current_pm_pct is not None and float(d.current_pm_pct) > 0 and group_code != "SIN EMITIR":
        pct = float(d.current_pm_pct)

    is_issued = group_code not in ("SIN EMITIR", "CANCEL")
    display_rev = "SIN EMITIR" if group_code == "SIN EMITIR" else ("CANCELADO" if group_code == "CANCEL" else rev_clean)

    return {
        "is_issued": is_issued,
        "effective_rev": display_rev,
        "rev_group": group_code,
        "progress_pct": round(pct, 2),
        "revisions_count": len(d.revisions) if d.revisions else 0,
        "is_eliminated": group_code == "EL",
        "is_cancelled": group_code == "CANCEL",
    }


def compute_s_curve_for_docs(enriched_docs: list[tuple[Document, dict]]) -> list[dict]:
    total_docs = len(enriched_docs)
    if total_docs == 0:
        return []

    periods = set()
    for d, st in enriched_docs:
        if d.planned_date:
            periods.add(d.planned_date.strftime("%Y-%m"))
        if d.current_rev_date and st["is_issued"]:
            periods.add(d.current_rev_date.strftime("%Y-%m"))

    s_curve = []
    for p in sorted(periods):
        planned_count = sum(1 for d, _ in enriched_docs if d.planned_date and d.planned_date.strftime("%Y-%m") <= p)

        actual_sum = 0.0
        for d, st in enriched_docs:
            if st["rev_group"] == "CANCEL":
                if not d.planned_date or d.planned_date.strftime("%Y-%m") <= p:
                    actual_sum += 100.0
            elif st["is_issued"] and d.current_rev_date and d.current_rev_date.strftime("%Y-%m") <= p:
                actual_sum += st["progress_pct"]

        s_curve.append({
            "period": p,
            "planned_pct": round((planned_count / total_docs) * 100, 2),
            "actual_pct": round(actual_sum / total_docs, 2),
        })

    return s_curve


def resolve_valid_document_id(db: Session, project_id: int, doc_id: Optional[int]) -> Optional[int]:
    if doc_id and doc_id > 0:
        exists = db.query(Document.id).filter_by(id=doc_id, project_id=project_id).first()
        if exists:
            return doc_id
    return None


# ==========================================
# SCHEMAS PYDANTIC
# ==========================================
class DocumentCreate(BaseModel):
    area: str
    doc_code: str
    description: str
    item_number: Optional[int] = None
    milestone_po_id: Optional[int] = None
    planned_date: Optional[date] = None
    phase: Optional[str] = None
    initial_rev: str = "PENDIENTE"
    initial_rev_date: Optional[date] = None
    initial_transmittal: Optional[str] = None
    sccp_comments: Optional[str] = None
    status_comments: Optional[str] = None


class DocumentFullUpdate(BaseModel):
    item_number: Optional[int] = None
    area: str
    doc_code: str
    description: str
    milestone_po_id: Optional[int] = None
    planned_date: Optional[date] = None
    phase: Optional[str] = None
    current_rev: str
    current_rev_date: Optional[date] = None
    current_transmittal: Optional[str] = None
    current_status: Optional[str] = None
    sccp_comments: Optional[str] = None
    custom_pct: Optional[float] = None
    mark_for_delete: bool = False
    mark_cancelled: bool = False


class RevisionCreate(BaseModel):
    rev_code: str
    issue_date: date
    transmittal_code: Optional[str] = None
    issue_purpose: Optional[str] = None
    status_comments: Optional[str] = None
    is_for_delete: bool = False


class RevisionUpdate(BaseModel):
    rev_code: str
    issue_date: date
    transmittal_code: Optional[str] = None
    status_comments: Optional[str] = None
    is_for_delete: bool = False


class RFICreate(BaseModel):
    rfi_number: str
    subject: str
    discipline: Optional[str] = None
    document_id: Optional[int] = None
    issued_date: date
    due_date: Optional[date] = None
    status: str = "ABIERTO"
    question_summary: Optional[str] = None
    answer_summary: Optional[str] = None
    answered_date: Optional[date] = None
    impacts_schedule: bool = False
    impacts_cost: bool = False


class RFIUpdate(BaseModel):
    rfi_number: Optional[str] = None
    subject: Optional[str] = None
    discipline: Optional[str] = None
    document_id: Optional[int] = None
    issued_date: Optional[date] = None
    due_date: Optional[date] = None
    status: str
    answered_date: Optional[date] = None
    answer_summary: Optional[str] = None
    question_summary: Optional[str] = None
    impacts_schedule: Optional[bool] = None
    impacts_cost: Optional[bool] = None


# ==========================================
# ENDPOINTS PÚBLICOS (LECTURA / GERENCIA)
# ==========================================
@app.get("/api/projects/{project_id}/milestones")
def list_project_milestones(project_id: int, db: Session = Depends(get_db)):
    milestones = db.query(MilestonePO).filter_by(project_id=project_id).order_by(MilestonePO.id.asc()).all()
    return [
        {
            "id": m.id,
            "milestone_key": canonical_milestone_key(m.milestone_name),
            "milestone_name": format_milestone_legend(m.milestone_name),
            "po_number": m.po_number,
            "label": f"{format_milestone_legend(m.milestone_name)} · {m.po_number}",
        }
        for m in milestones
    ]


@app.get("/api/projects/{project_id}/dashboard")
def get_project_dashboard(project_id: int, db: Session = Depends(get_db)):
    project = db.query(Project).filter_by(id=project_id).first()
    if not project:
        raise HTTPException(status_code=404, detail="Proyecto no encontrado")

    docs = db.query(Document).filter_by(project_id=project_id).all()
    rfis = db.query(RFI).filter_by(project_id=project_id).all()

    enriched = [(d, resolve_effective_document_state(d)) for d in docs]

    total_docs = len(enriched)
    eliminated_docs = sum(1 for _, st in enriched if st["rev_group"] == "EL")
    cancelled_docs = sum(1 for _, st in enriched if st["rev_group"] == "CANCEL")
    pending_docs = sum(1 for _, st in enriched if st["rev_group"] == "SIN EMITIR")
    issued_docs = total_docs - pending_docs - cancelled_docs

    overall_pct = round(sum(st["progress_pct"] for _, st in enriched) / total_docs, 2) if total_docs else 0.0

    grouped_milestones = []
    for item in MILESTONE_CATALOG:
        h_key = item["key"]
        h_items = [
            (d, st)
            for d, st in enriched
            if d.milestone_po and canonical_milestone_key(d.milestone_po.milestone_name) == h_key
        ]
        t = len(h_items)
        pos_in_hito = sorted({d.milestone_po.po_number for d, _ in h_items if d.milestone_po and d.milestone_po.po_number})
        grouped_milestones.append({
            "milestone_key": h_key,
            "milestone_name": item["label"],
            "po_list": pos_in_hito,
            "total_docs": t,
            "completados": sum(1 for _, st in h_items if st["progress_pct"] >= 100.0),
            "progress_pct": round(sum(st["progress_pct"] for _, st in h_items) / t, 2) if t else 0.0,
            "s_curve": compute_s_curve_for_docs(h_items),
        })

    area_map = {}
    for d, st in enriched:
        a = d.area or "GENERAL"
        area_map.setdefault(a, {"area": a, "total_docs": 0, "emitidos": 0, "pct_sum": 0.0})
        area_map[a]["total_docs"] += 1
        if st["is_issued"]:
            area_map[a]["emitidos"] += 1
        area_map[a]["pct_sum"] += st["progress_pct"]

    areas_list = [
        {
            "area": a,
            "total_docs": v["total_docs"],
            "emitidos": v["emitidos"],
            "progress_pct": round(v["pct_sum"] / v["total_docs"], 2) if v["total_docs"] else 0.0,
        }
        for a, v in sorted(area_map.items(), key=lambda x: x[1]["total_docs"], reverse=True)
    ]

    return {
        "project": {
            "id": project.id,
            "code": project.code,
            "name": project.name,
            "client": project.client_name,
        },
        "default_milestone_key": get_current_month_milestone_key(),
        "kpis": {
            "total_documents": total_docs,
            "issued_documents": issued_docs,
            "pending_documents": pending_docs,
            "eliminated_documents": eliminated_docs,
            "cancelled_documents": cancelled_docs,
            "overall_pct": overall_pct,
            "rfis_total": len(rfis),
            "rfis_open": sum(1 for r in rfis if r.status in ("ABIERTO", "EN_REVISION")),
        },
        "areas": areas_list,
        "milestones_grouped": grouped_milestones,
        "s_curve_all": compute_s_curve_for_docs(enriched),
    }


@app.get("/api/projects/{project_id}/documents")
def list_documents(
    project_id: int,
    area: Optional[str] = Query(None),
    search: Optional[str] = Query(None),
    db: Session = Depends(get_db),
):
    q = db.query(Document).filter(Document.project_id == project_id)
    if area:
        q = q.filter(Document.area == area.upper())
    if search:
        like = f"%{search.strip()}%"
        q = q.filter(
            or_(
                Document.doc_code.ilike(like),
                Document.description.ilike(like),
                Document.current_transmittal.ilike(like),
                Document.current_status.ilike(like),
                Document.sccp_comments.ilike(like),
            )
        )

    docs = q.order_by(Document.item_number.asc(), Document.doc_code.asc()).all()
    results = []
    for d in docs:
        st = resolve_effective_document_state(d)
        ms_key = canonical_milestone_key(d.milestone_po.milestone_name) if d.milestone_po else None
        results.append({
            "id": d.id,
            "item_number": d.item_number,
            "area": d.area,
            "doc_code": d.doc_code,
            "description": d.description,
            "milestone_po_id": d.milestone_po_id,
            "milestone_key": ms_key,
            "milestone": format_milestone_legend(d.milestone_po.milestone_name) if d.milestone_po else None,
            "po_number": d.milestone_po.po_number if d.milestone_po else None,
            "planned_date": d.planned_date.isoformat() if d.planned_date else None,
            "phase": d.phase,
            "is_issued": st["is_issued"],
            "revisions_count": st["revisions_count"],
            "current_rev": st["effective_rev"],
            "rev_group": st["rev_group"],
            "current_rev_date": d.current_rev_date.isoformat() if d.current_rev_date else None,
            "current_transmittal": d.current_transmittal,
            "current_status": d.current_status,
            "sccp_comments": d.sccp_comments,
            "progress_pct": st["progress_pct"],
            "is_eliminated": st["is_eliminated"],
            "is_cancelled": st["is_cancelled"],
            "revisions": [],
        })
    return results


@app.get("/api/documents/{doc_id}")
def get_document_detail(doc_id: int, db: Session = Depends(get_db)):
    doc = db.query(Document).filter_by(id=doc_id).first()
    if not doc:
        raise HTTPException(status_code=404, detail="Documento no encontrado")

    st = resolve_effective_document_state(doc)
    return {
        "id": doc.id,
        "item_number": doc.item_number,
        "area": doc.area,
        "doc_code": doc.doc_code,
        "description": doc.description,
        "milestone_po_id": doc.milestone_po_id,
        "milestone_key": canonical_milestone_key(doc.milestone_po.milestone_name) if doc.milestone_po else None,
        "milestone": format_milestone_legend(doc.milestone_po.milestone_name) if doc.milestone_po else None,
        "po_number": doc.milestone_po.po_number if doc.milestone_po else None,
        "planned_date": doc.planned_date.isoformat() if doc.planned_date else None,
        "phase": doc.phase,
        "is_issued": st["is_issued"],
        "current_rev": st["effective_rev"],
        "rev_group": st["rev_group"],
        "current_rev_date": doc.current_rev_date.isoformat() if doc.current_rev_date else None,
        "current_transmittal": doc.current_transmittal,
        "current_status": doc.current_status,
        "sccp_comments": doc.sccp_comments,
        "progress_pct": st["progress_pct"],
        "is_eliminated": st["is_eliminated"],
        "is_cancelled": st["is_cancelled"],
        "revisions": [
            {
                "id": r.id,
                "rev_code": r.rev_code,
                "issue_date": r.issue_date.isoformat(),
                "transmittal_code": r.transmittal_code,
                "status_comments": r.status_comments,
                "pct_snapshot": float(r.pm_pct_snapshot or 0),
            }
            for r in doc.revisions
        ],
    }


@app.get("/api/projects/{project_id}/rfis")
def list_rfis(project_id: int, status: Optional[str] = Query(None), db: Session = Depends(get_db)):
    q = db.query(RFI).filter(RFI.project_id == project_id)
    if status:
        q = q.filter(RFI.status == status.upper())
    rfis = q.order_by(RFI.issued_date.desc(), RFI.id.desc()).all()

    return [
        {
            "id": r.id,
            "rfi_number": r.rfi_number,
            "subject": r.subject,
            "discipline": r.discipline,
            "document_id": r.document_id,
            "doc_code": r.document.doc_code if r.document else None,
            "issued_date": r.issued_date.isoformat(),
            "due_date": r.due_date.isoformat() if r.due_date else None,
            "answered_date": r.answered_date.isoformat() if r.answered_date else None,
            "status": r.status,
            "question_summary": r.question_summary,
            "answer_summary": r.answer_summary,
            "impacts_schedule": r.impacts_schedule,
            "impacts_cost": r.impacts_cost,
        }
        for r in rfis
    ]


@app.get("/api/projects/{project_id}/export-excel")
def export_excel_report(project_id: int, db: Session = Depends(get_db)):
    project = db.query(Project).filter_by(id=project_id).first()
    if not project:
        raise HTTPException(status_code=404, detail="Proyecto no encontrado")

    excel_stream = generate_project_excel_report(project_id, db)
    filename = f"Informe_Control_Documental_{project.code}_{date.today().strftime('%Y%m%d')}.xlsx"

    return StreamingResponse(
        excel_stream,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


# ==========================================
# ENDPOINTS ADMINISTRADOR (PROTEGIDOS)
# ==========================================
@app.get("/api/admin/verify", dependencies=[Depends(verify_admin)])
def verify_admin_endpoint():
    return {"status": "ok"}


@app.post("/api/admin/projects/{project_id}/documents", dependencies=[Depends(verify_admin)])
def create_document(project_id: int, payload: DocumentCreate, db: Session = Depends(get_db)):
    code_clean = payload.doc_code.strip().upper()
    existing = db.query(Document).filter_by(doc_code=code_clean).first()
    if existing:
        raise HTTPException(status_code=400, detail=f"Ya existe un documento con el código '{code_clean}'")

    has_emission = payload.initial_rev_date is not None or bool(payload.initial_transmittal)
    rev_clean, group_code, pct, is_canc = classify_revision_and_progress(
        payload.initial_rev or "PENDIENTE",
        notes=payload.status_comments,
        has_emission_data=has_emission,
    )

    next_item = payload.item_number
    if next_item is None:
        last_doc = (
            db.query(Document)
            .filter_by(project_id=project_id)
            .order_by(Document.item_number.desc())
            .first()
        )
        next_item = (last_doc.item_number or 0) + 1 if last_doc else 1

    status_initial = payload.status_comments.strip() if payload.status_comments and payload.status_comments.strip() else None

    doc = Document(
        project_id=project_id,
        item_number=next_item,
        area=payload.area.strip().upper(),
        doc_code=code_clean,
        description=payload.description.strip(),
        milestone_po_id=payload.milestone_po_id,
        planned_date=payload.planned_date,
        phase=payload.phase.strip() if payload.phase else None,
        is_cancelled=is_canc,
        current_rev=rev_clean,
        current_rev_date=payload.initial_rev_date if group_code not in ("SIN EMITIR", "CANCEL") else None,
        current_transmittal=payload.initial_transmittal.strip() if payload.initial_transmittal else None,
        sccp_comments=payload.sccp_comments.strip() if payload.sccp_comments else None,
        current_status=status_initial,
        current_epc_pct=pct,
        current_pm_pct=pct,
    )
    db.add(doc)
    db.flush()

    if group_code not in ("SIN EMITIR", "CANCEL") and payload.initial_rev_date:
        db.add(
            DocumentRevision(
                document_id=doc.id,
                rev_code=rev_clean,
                issue_date=payload.initial_rev_date,
                transmittal_code=payload.initial_transmittal.strip() if payload.initial_transmittal else None,
                status_comments=status_initial,
                epc_pct_snapshot=pct,
                pm_pct_snapshot=pct,
            )
        )

    db.commit()
    db.refresh(doc)
    return {"message": f"Documento {doc.doc_code} creado exitosamente", "id": doc.id}


@app.put("/api/admin/documents/{doc_id}", dependencies=[Depends(verify_admin)])
def update_document_full(doc_id: int, payload: DocumentFullUpdate, db: Session = Depends(get_db)):
    doc = db.query(Document).filter_by(id=doc_id).first()
    if not doc:
        raise HTTPException(status_code=404, detail="Documento no encontrado")

    code_clean = payload.doc_code.strip().upper()
    if code_clean != doc.doc_code:
        duplicate = db.query(Document).filter(Document.doc_code == code_clean, Document.id != doc_id).first()
        if duplicate:
            raise HTTPException(status_code=400, detail=f"Ya existe otro documento con el código '{code_clean}'")

    notes_clean = payload.current_status.strip() if payload.current_status and payload.current_status.strip() else None

    if payload.mark_cancelled:
        rev_clean = "CANCELADO"
        pct = 100.0
        is_canc = True
        doc.current_rev_date = None
        doc.current_transmittal = None
    elif payload.mark_for_delete:
        rev_clean = payload.current_rev.strip().upper() if payload.current_rev and payload.current_rev.strip().upper() != "PENDIENTE" else "ELIMINADO"
        pct = 100.0
        is_canc = True
        if not notes_clean or "ELIMINAR" not in _norm(notes_clean):
            notes_clean = f"EMITIDO PARA ELIMINAR ({rev_clean})" + (f" · {notes_clean}" if notes_clean else "")
        doc.current_rev_date = payload.current_rev_date
        doc.current_transmittal = payload.current_transmittal.strip() if payload.current_transmittal else None
    else:
        has_emission = (
            payload.current_rev_date is not None
            or bool(payload.current_transmittal and payload.current_transmittal.strip())
        )
        rev_clean, group_code, auto_pct, is_canc = classify_revision_and_progress(
            payload.current_rev or "PENDIENTE",
            notes=notes_clean,
            has_emission_data=has_emission,
        )
        pct = payload.custom_pct if payload.custom_pct is not None else auto_pct
        doc.current_rev_date = None if group_code in ("SIN EMITIR", "CANCEL") else payload.current_rev_date
        doc.current_transmittal = (
            payload.current_transmittal.strip()
            if payload.current_transmittal and payload.current_transmittal.strip()
            else None
        )

    if payload.item_number is not None:
        doc.item_number = payload.item_number
    doc.area = payload.area.strip().upper()
    doc.doc_code = code_clean
    doc.description = payload.description.strip()
    doc.milestone_po_id = payload.milestone_po_id
    doc.planned_date = payload.planned_date
    doc.phase = payload.phase.strip() if payload.phase and payload.phase.strip() else None

    doc.current_rev = rev_clean
    doc.current_status = notes_clean
    doc.sccp_comments = payload.sccp_comments.strip() if payload.sccp_comments and payload.sccp_comments.strip() else None
    doc.is_cancelled = is_canc
    doc.current_epc_pct = pct
    doc.current_pm_pct = pct

    db.commit()
    return {"message": f"Ficha actualizada completamente para {doc.doc_code}"}


@app.delete("/api/admin/documents/{doc_id}", dependencies=[Depends(verify_admin)])
def delete_document(doc_id: int, db: Session = Depends(get_db)):
    doc = db.query(Document).filter_by(id=doc_id).first()
    if not doc:
        raise HTTPException(status_code=404, detail="Documento no encontrado")

    code = doc.doc_code
    db.query(DocumentRevision).filter_by(document_id=doc.id).delete()
    db.delete(doc)
    db.commit()
    return {"message": f"Documento {code} eliminado de la matriz"}


@app.post("/api/admin/documents/{doc_id}/revisions", dependencies=[Depends(verify_admin)])
def add_document_revision(doc_id: int, payload: RevisionCreate, db: Session = Depends(get_db)):
    doc = db.query(Document).filter_by(id=doc_id).first()
    if not doc:
        raise HTTPException(status_code=404, detail="Documento no encontrado")

    note_text = payload.status_comments.strip() if payload.status_comments and payload.status_comments.strip() else ""
    if payload.is_for_delete and "ELIMINAR" not in _norm(note_text):
        note_text = f"EMITIDO PARA ELIMINAR · {note_text}".strip(" ·")

    rev_clean, group_code, pct, is_canc = classify_revision_and_progress(
        payload.rev_code,
        notes=note_text,
        has_emission_data=True,
        is_cancelled_flag=payload.is_for_delete,
    )

    new_rev = DocumentRevision(
        document_id=doc.id,
        rev_code=rev_clean,
        issue_date=payload.issue_date,
        transmittal_code=payload.transmittal_code.strip() if payload.transmittal_code else None,
        issue_purpose="PARA ELIMINAR" if payload.is_for_delete else payload.issue_purpose,
        status_comments=note_text or None,
        epc_pct_snapshot=pct,
        pm_pct_snapshot=pct,
    )
    db.add(new_rev)

    doc.current_rev = rev_clean
    doc.current_rev_date = payload.issue_date
    if payload.transmittal_code:
        doc.current_transmittal = payload.transmittal_code.strip()
    if note_text:
        prev = f"{doc.current_status}\n" if doc.current_status else ""
        doc.current_status = f"{prev}[{payload.issue_date.strftime('%d/%m/%Y')} - Rev {rev_clean}]: {note_text}"
    doc.is_cancelled = is_canc
    doc.current_epc_pct = pct
    doc.current_pm_pct = pct

    db.commit()
    return {"message": f"Emisión {rev_clean} ({group_code}) registrada en {doc.doc_code}", "pct": pct}


@app.put("/api/admin/revisions/{rev_id}", dependencies=[Depends(verify_admin)])
def update_document_revision(rev_id: int, payload: RevisionUpdate, db: Session = Depends(get_db)):
    rev = db.query(DocumentRevision).filter_by(id=rev_id).first()
    if not rev:
        raise HTTPException(status_code=404, detail="Revisión no encontrada")

    doc = db.query(Document).filter_by(id=rev.document_id).first()
    note_text = payload.status_comments.strip() if payload.status_comments and payload.status_comments.strip() else ""
    if payload.is_for_delete and "ELIMINAR" not in _norm(note_text):
        note_text = f"EMITIDO PARA ELIMINAR · {note_text}".strip(" ·")

    rev_clean, group_code, pct, is_canc = classify_revision_and_progress(
        payload.rev_code,
        notes=note_text,
        has_emission_data=True,
        is_cancelled_flag=payload.is_for_delete,
    )

    rev.rev_code = rev_clean
    rev.issue_date = payload.issue_date
    rev.transmittal_code = payload.transmittal_code.strip() if payload.transmittal_code and payload.transmittal_code.strip() else None
    rev.status_comments = note_text or None
    rev.epc_pct_snapshot = pct
    rev.pm_pct_snapshot = pct

    latest_rev = (
        db.query(DocumentRevision)
        .filter_by(document_id=doc.id)
        .order_by(DocumentRevision.issue_date.desc(), DocumentRevision.id.desc())
        .first()
    )
    if latest_rev and latest_rev.id == rev.id:
        doc.current_rev = rev_clean
        doc.current_rev_date = payload.issue_date
        doc.current_transmittal = rev.transmittal_code
        doc.is_cancelled = is_canc
        doc.current_epc_pct = pct
        doc.current_pm_pct = pct

    db.commit()
    return {"message": f"Revisión {rev_clean} actualizada"}


@app.delete("/api/admin/revisions/{rev_id}", dependencies=[Depends(verify_admin)])
def delete_document_revision(rev_id: int, db: Session = Depends(get_db)):
    rev = db.query(DocumentRevision).filter_by(id=rev_id).first()
    if not rev:
        raise HTTPException(status_code=404, detail="Revisión no encontrada")

    doc = db.query(Document).filter_by(id=rev.document_id).first()
    db.delete(rev)
    db.flush()

    remaining = (
        db.query(DocumentRevision)
        .filter_by(document_id=doc.id)
        .order_by(DocumentRevision.issue_date.desc(), DocumentRevision.id.desc())
        .first()
    )
    if remaining:
        doc.current_rev = remaining.rev_code
        doc.current_rev_date = remaining.issue_date
        doc.current_transmittal = remaining.transmittal_code
        doc.current_epc_pct = remaining.epc_pct_snapshot
        doc.current_pm_pct = remaining.pm_pct_snapshot
    else:
        doc.current_rev = "PENDIENTE"
        doc.current_rev_date = None
        doc.current_transmittal = None
        doc.is_cancelled = False
        doc.current_epc_pct = 0.0
        doc.current_pm_pct = 0.0

    db.commit()
    return {"message": "Emisión eliminada y estado recalculado"}


@app.post("/api/admin/projects/{project_id}/rfis", dependencies=[Depends(verify_admin)])
def create_rfi(project_id: int, payload: RFICreate, db: Session = Depends(get_db)):
    rfi_num = payload.rfi_number.strip().upper()
    valid_doc_id = resolve_valid_document_id(db, project_id, payload.document_id)

    # Si ya existe el mismo código de RFI en el proyecto, lo actualiza en lugar de lanzar IntegrityError
    existing = db.query(RFI).filter_by(project_id=project_id, rfi_number=rfi_num).first()
    if existing:
        existing.subject = payload.subject.strip()
        existing.discipline = payload.discipline.strip().upper() if payload.discipline and payload.discipline.strip() else None
        existing.document_id = valid_doc_id
        existing.issued_date = payload.issued_date
        existing.due_date = payload.due_date
        existing.status = payload.status.strip().upper() if payload.status else existing.status
        existing.question_summary = payload.question_summary.strip() if payload.question_summary and payload.question_summary.strip() else None
        if payload.answer_summary is not None:
            existing.answer_summary = payload.answer_summary.strip() or None
        if payload.answered_date is not None:
            existing.answered_date = payload.answered_date
        existing.impacts_schedule = payload.impacts_schedule
        existing.impacts_cost = payload.impacts_cost
        db.commit()
        return {"message": f"RFI {existing.rfi_number} actualizado exitosamente", "id": existing.id}

    rfi = RFI(
        project_id=project_id,
        document_id=valid_doc_id,
        rfi_number=rfi_num,
        subject=payload.subject.strip(),
        discipline=payload.discipline.strip().upper() if payload.discipline and payload.discipline.strip() else None,
        issued_date=payload.issued_date,
        due_date=payload.due_date,
        answered_date=payload.answered_date,
        status=payload.status.strip().upper() if payload.status else "ABIERTO",
        question_summary=payload.question_summary.strip() if payload.question_summary and payload.question_summary.strip() else None,
        answer_summary=payload.answer_summary.strip() if payload.answer_summary and payload.answer_summary.strip() else None,
        impacts_schedule=payload.impacts_schedule,
        impacts_cost=payload.impacts_cost,
    )
    db.add(rfi)
    db.commit()
    db.refresh(rfi)
    return {"message": f"RFI {rfi.rfi_number} creado exitosamente", "id": rfi.id}


@app.put("/api/admin/rfis/{rfi_id}", dependencies=[Depends(verify_admin)])
def update_rfi(rfi_id: int, payload: RFIUpdate, db: Session = Depends(get_db)):
    rfi = db.query(RFI).filter_by(id=rfi_id).first()
    if not rfi:
        raise HTTPException(status_code=404, detail="RFI no encontrado")

    if payload.rfi_number and payload.rfi_number.strip():
        new_num = payload.rfi_number.strip().upper()
        if new_num != rfi.rfi_number:
            dup = db.query(RFI).filter(RFI.project_id == rfi.project_id, RFI.rfi_number == new_num, RFI.id != rfi_id).first()
            if dup:
                raise HTTPException(status_code=400, detail=f"Ya existe otro RFI con el código '{new_num}'")
            rfi.rfi_number = new_num

    if payload.subject is not None and payload.subject.strip():
        rfi.subject = payload.subject.strip()
    if payload.discipline is not None:
        rfi.discipline = payload.discipline.strip().upper() if payload.discipline.strip() else None
    if "document_id" in payload.model_fields_set:
        rfi.document_id = resolve_valid_document_id(db, rfi.project_id, payload.document_id)
    if payload.issued_date is not None:
        rfi.issued_date = payload.issued_date
    if "due_date" in payload.model_fields_set:
        rfi.due_date = payload.due_date

    rfi.status = payload.status.strip().upper()
    if "answered_date" in payload.model_fields_set:
        rfi.answered_date = payload.answered_date
    if payload.answer_summary is not None:
        rfi.answer_summary = payload.answer_summary.strip() or None
    if payload.question_summary is not None:
        rfi.question_summary = payload.question_summary.strip() or None
    if payload.impacts_schedule is not None:
        rfi.impacts_schedule = payload.impacts_schedule
    if payload.impacts_cost is not None:
        rfi.impacts_cost = payload.impacts_cost

    db.commit()
    return {"message": f"RFI {rfi.rfi_number} actualizado correctamente"}


@app.delete("/api/admin/rfis/{rfi_id}", dependencies=[Depends(verify_admin)])
def delete_rfi(rfi_id: int, db: Session = Depends(get_db)):
    rfi = db.query(RFI).filter_by(id=rfi_id).first()
    if not rfi:
        raise HTTPException(status_code=404, detail="RFI no encontrado")
    num = rfi.rfi_number
    db.delete(rfi)
    db.commit()
    return {"message": f"RFI {num} eliminado"}


@app.post("/api/admin/projects/{project_id}/import-excel", dependencies=[Depends(verify_admin)])
async def upload_excel(project_id: int, file: UploadFile = File(...), db: Session = Depends(get_db)):
    if not file.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Solo se permiten archivos Excel (.xlsx / .xlsm)")

    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        tmp.write(await file.read())
        tmp_path = tmp.name

    try:
        summary = import_master_excel(tmp_path, project_id, db)
        return {"message": "Importación completada", **summary}
    except Exception as exc:
        db.rollback()
        raise HTTPException(status_code=400, detail=f"Error al procesar Excel: {str(exc)}")
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

@app.get("/api/projects/{project_id}/rfis")
def list_rfis(project_id: int, status: Optional[str] = Query(None), db: Session = Depends(get_db)):
    q = db.query(RFI).filter(RFI.project_id == project_id)
    if status:
        q = q.filter(RFI.status == status.upper())
    rfis = q.order_by(RFI.issued_date.desc(), RFI.id.desc()).all()

    today = date.today()
    results = []
    for r in rfis:
        end_ref = r.answered_date if (r.status == "CERRADO" and r.answered_date) else today
        days_elapsed = max((end_ref - r.issued_date).days, 0) if r.issued_date else 0

        results.append({
            "id": r.id,
            "rfi_number": r.rfi_number,
            "subject": r.subject,
            "discipline": r.discipline,
            "document_id": r.document_id,
            "doc_code": r.document.doc_code if r.document else None,
            "issued_date": r.issued_date.isoformat(),
            "due_date": r.due_date.isoformat() if r.due_date else None,
            "answered_date": r.answered_date.isoformat() if r.answered_date else None,
            "status": r.status,
            "days_without_response": days_elapsed,
            "question_summary": r.question_summary,
            "answer_summary": r.answer_summary,
            "impacts_schedule": r.impacts_schedule,
            "impacts_cost": r.impacts_cost,
        })
    return results