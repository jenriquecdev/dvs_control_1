from datetime import datetime
from sqlalchemy import (
    Column,
    Integer,
    String,
    Text,
    Date,
    DateTime,
    Boolean,
    Numeric,
    ForeignKey,
)
from sqlalchemy.orm import relationship
from app.database import Base


class Project(Base):
    __tablename__ = "projects"

    id = Column(Integer, primary_key=True, index=True)
    code = Column(String(50), unique=True, nullable=False, index=True)
    name = Column(String(200), nullable=False)
    client_name = Column(String(150), nullable=True)
    start_date = Column(Date, nullable=True)
    end_date = Column(Date, nullable=True)
    created_at = Column(DateTime, default=datetime.utcnow)

    progress_rules = relationship("ProjectProgressRule", back_populates="project", cascade="all, delete-orphan")
    milestones_pos = relationship("MilestonePO", back_populates="project", cascade="all, delete-orphan")
    documents = relationship("Document", back_populates="project", cascade="all, delete-orphan")
    rfis = relationship("RFI", back_populates="project", cascade="all, delete-orphan")


class ProjectProgressRule(Base):
    __tablename__ = "project_progress_rules"

    id = Column(Integer, primary_key=True, index=True)
    project_id = Column(Integer, ForeignKey("projects.id", ondelete="CASCADE"), nullable=False)
    revision_code = Column(String(30), nullable=False)
    description = Column(String(150), nullable=True)
    epc_progress_pct = Column(Numeric(5, 2), nullable=False, default=0.00)
    pm_target_pct = Column(Numeric(5, 2), nullable=False, default=0.00)
    sort_order = Column(Integer, nullable=False, default=0)

    project = relationship("Project", back_populates="progress_rules")


class MilestonePO(Base):
    __tablename__ = "milestones_pos"

    id = Column(Integer, primary_key=True, index=True)
    project_id = Column(Integer, ForeignKey("projects.id", ondelete="CASCADE"), nullable=False)
    milestone_name = Column(String(100), nullable=False)
    po_number = Column(String(100), nullable=False)
    description = Column(String(255), nullable=True)
    due_date = Column(Date, nullable=True)
    payment_amount = Column(Numeric(12, 2), nullable=True)

    project = relationship("Project", back_populates="milestones_pos")
    documents = relationship("Document", back_populates="milestone_po")


class Document(Base):
    __tablename__ = "documents"

    id = Column(Integer, primary_key=True, index=True)
    project_id = Column(Integer, ForeignKey("projects.id", ondelete="CASCADE"), nullable=False, index=True)
    milestone_po_id = Column(Integer, ForeignKey("milestones_pos.id", ondelete="SET NULL"), nullable=True, index=True)
    area = Column(String(80), nullable=False, index=True)
    item_number = Column(Integer, nullable=True)
    doc_code = Column(String(120), unique=True, nullable=False, index=True)
    description = Column(String(500), nullable=False)
    planned_date = Column(Date, nullable=True)
    reprogrammed_date = Column(Date, nullable=True)
    phase = Column(String(50), nullable=True)
    is_cancelled = Column(Boolean, default=False)

    current_rev = Column(String(30), nullable=False, default="PENDIENTE", index=True)
    current_rev_date = Column(Date, nullable=True)
    current_transmittal = Column(String(100), nullable=True)
    current_status = Column(Text, nullable=True)
    sccp_comments = Column(Text, nullable=True)

    current_epc_pct = Column(Numeric(5, 2), nullable=False, default=0.00)
    current_pm_pct = Column(Numeric(5, 2), nullable=False, default=0.00)
    updated_at = Column(DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    project = relationship("Project", back_populates="documents")
    milestone_po = relationship("MilestonePO", back_populates="documents")
    revisions = relationship(
        "DocumentRevision",
        back_populates="document",
        order_by="DocumentRevision.issue_date.asc(), DocumentRevision.id.asc()",
        cascade="all, delete-orphan",
    )
    rfis = relationship("RFI", back_populates="document")


class DocumentRevision(Base):
    __tablename__ = "document_revisions"

    id = Column(Integer, primary_key=True, index=True)
    document_id = Column(Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True)
    rev_code = Column(String(30), nullable=False)
    issue_date = Column(Date, nullable=False)
    transmittal_code = Column(String(100), nullable=True)
    issue_purpose = Column(String(50), nullable=True)
    status_comments = Column(Text, nullable=True)
    epc_pct_snapshot = Column(Numeric(5, 2), nullable=False, default=0.00)
    pm_pct_snapshot = Column(Numeric(5, 2), nullable=False, default=0.00)
    created_at = Column(DateTime, default=datetime.utcnow)

    document = relationship("Document", back_populates="revisions")


class RFI(Base):
    __tablename__ = "rfis"

    id = Column(Integer, primary_key=True, index=True)
    project_id = Column(Integer, ForeignKey("projects.id", ondelete="CASCADE"), nullable=False, index=True)
    document_id = Column(Integer, ForeignKey("documents.id", ondelete="SET NULL"), nullable=True, index=True)
    rfi_number = Column(String(80), unique=True, nullable=False, index=True)
    subject = Column(String(300), nullable=False)
    discipline = Column(String(80), nullable=True)
    issued_date = Column(Date, nullable=False)
    due_date = Column(Date, nullable=True)
    answered_date = Column(Date, nullable=True)
    status = Column(String(30), nullable=False, default="ABIERTO", index=True)
    question_summary = Column(Text, nullable=True)
    answer_summary = Column(Text, nullable=True)
    impacts_schedule = Column(Boolean, default=False)
    impacts_cost = Column(Boolean, default=False)
    file_url = Column(String(500), nullable=True)
    created_at = Column(DateTime, default=datetime.utcnow)

    project = relationship("Project", back_populates="rfis")
    document = relationship("Document", back_populates="rfis")