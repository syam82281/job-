from datetime import datetime, timezone
from sqlalchemy import String, Integer, DateTime, ForeignKey, Boolean, Text, JSON, Index
from sqlalchemy.orm import Mapped, mapped_column, relationship
from .database import Base

SECTIONS = ("G", "V&T", "F")

def utcnow():
    return datetime.now(timezone.utc)

class User(Base):
    __tablename__ = "users"
    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    username: Mapped[str] = mapped_column(String(80), unique=True, index=True)
    password_hash: Mapped[str] = mapped_column(String(255))
    role: Mapped[str] = mapped_column(String(20), default="section_user")
    section: Mapped[str | None] = mapped_column(String(20), nullable=True, index=True)
    is_active: Mapped[bool] = mapped_column(Boolean, default=True)
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)

class VerificationRecord(Base):
    __tablename__ = "verification_records"
    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    source_application: Mapped[str] = mapped_column(String(40), index=True) # intelligence_index_search
    section: Mapped[str] = mapped_column(String(20), index=True)
    state: Mapped[str | None] = mapped_column(String(100), nullable=True, index=True)
    district: Mapped[str | None] = mapped_column(String(100), nullable=True, index=True)
    application_number: Mapped[str | None] = mapped_column(String(120), nullable=True, index=True)
    person_name: Mapped[str | None] = mapped_column(String(250), nullable=True, index=True)
    id_number: Mapped[str | None] = mapped_column(String(120), nullable=True, index=True)
    dob: Mapped[str | None] = mapped_column(String(40), nullable=True)
    pod: Mapped[str | None] = mapped_column(String(120), nullable=True)
    address_1: Mapped[str | None] = mapped_column(Text, nullable=True)
    address_2: Mapped[str | None] = mapped_column(Text, nullable=True)
    advocate: Mapped[str | None] = mapped_column(String(250), nullable=True)
    is_deleted: Mapped[bool] = mapped_column(Boolean, default=False, index=True)
    deletion_reason: Mapped[str | None] = mapped_column(Text, nullable=True)
    deletion_request_status: Mapped[str | None] = mapped_column(String(20), nullable=True, index=True)
    deletion_requested_by: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    payload: Mapped[dict] = mapped_column(JSON, default=dict)
    uploaded_by: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    upload_batch_id: Mapped[int | None] = mapped_column(ForeignKey("upload_batches.id"), nullable=True)
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)

    __table_args__ = (
        Index("ix_records_source_section", "source_application", "section"),
    )

class VtSectionRecord(Base):
    __tablename__ = "vt_section_records"
    record_id: Mapped[int] = mapped_column(ForeignKey("verification_records.id", ondelete="CASCADE"), primary_key=True)
    id_no: Mapped[str | None] = mapped_column(String(120), nullable=True)
    surname: Mapped[str | None] = mapped_column(String(250), nullable=True)
    name: Mapped[str | None] = mapped_column(String(250), nullable=True)
    parentage: Mapped[str | None] = mapped_column(Text, nullable=True)
    phone_number: Mapped[str | None] = mapped_column(String(80), nullable=True)
    gender: Mapped[str | None] = mapped_column(String(40), nullable=True)
    dob: Mapped[str | None] = mapped_column(String(40), nullable=True)
    pob: Mapped[str | None] = mapped_column(String(250), nullable=True)
    aadhaar_no: Mapped[str | None] = mapped_column(String(120), nullable=True)
    address_1: Mapped[str | None] = mapped_column(Text, nullable=True)
    address_2: Mapped[str | None] = mapped_column(Text, nullable=True)
    crime_no_year: Mapped[str | None] = mapped_column(String(160), nullable=True)
    police_station: Mapped[str | None] = mapped_column(String(250), nullable=True)
    case_section: Mapped[str | None] = mapped_column(String(160), nullable=True)
    adverse_info: Mapped[str | None] = mapped_column(Text, nullable=True)
    remarks: Mapped[str | None] = mapped_column(Text, nullable=True)
    extra_fields: Mapped[dict] = mapped_column(JSON, default=dict)

class GSectionRecord(Base):
    __tablename__ = "g_section_records"
    record_id: Mapped[int] = mapped_column(ForeignKey("verification_records.id", ondelete="CASCADE"), primary_key=True)
    name: Mapped[str | None] = mapped_column(String(250), nullable=True)
    id_number: Mapped[str | None] = mapped_column(String(120), nullable=True)
    application_number: Mapped[str | None] = mapped_column(String(120), nullable=True)
    dob: Mapped[str | None] = mapped_column(String(40), nullable=True)
    pod: Mapped[str | None] = mapped_column(String(120), nullable=True)
    address_1: Mapped[str | None] = mapped_column(Text, nullable=True)
    address_2: Mapped[str | None] = mapped_column(Text, nullable=True)
    advocate: Mapped[str | None] = mapped_column(String(250), nullable=True)
    state: Mapped[str | None] = mapped_column(String(100), nullable=True)
    district: Mapped[str | None] = mapped_column(String(100), nullable=True)
    extra_fields: Mapped[dict] = mapped_column(JSON, default=dict)

class FSectionRecord(Base):
    __tablename__ = "f_section_records"
    record_id: Mapped[int] = mapped_column(ForeignKey("verification_records.id", ondelete="CASCADE"), primary_key=True)
    name: Mapped[str | None] = mapped_column(String(250), nullable=True)
    id_number: Mapped[str | None] = mapped_column(String(120), nullable=True)
    application_number: Mapped[str | None] = mapped_column(String(120), nullable=True)
    dob: Mapped[str | None] = mapped_column(String(40), nullable=True)
    pod: Mapped[str | None] = mapped_column(String(120), nullable=True)
    address_1: Mapped[str | None] = mapped_column(Text, nullable=True)
    address_2: Mapped[str | None] = mapped_column(Text, nullable=True)
    advocate: Mapped[str | None] = mapped_column(String(250), nullable=True)
    state: Mapped[str | None] = mapped_column(String(100), nullable=True)
    district: Mapped[str | None] = mapped_column(String(100), nullable=True)
    f_section: Mapped[str | None] = mapped_column(String(160), nullable=True)
    reference_no: Mapped[str | None] = mapped_column(String(120), nullable=True)
    surname: Mapped[str | None] = mapped_column(String(250), nullable=True)
    alias: Mapped[str | None] = mapped_column(Text, nullable=True)
    parent_name: Mapped[str | None] = mapped_column(Text, nullable=True)
    father_name: Mapped[str | None] = mapped_column(Text, nullable=True)
    mother_name: Mapped[str | None] = mapped_column(Text, nullable=True)
    cr_no: Mapped[str | None] = mapped_column(String(160), nullable=True)
    place: Mapped[str | None] = mapped_column(String(250), nullable=True)
    height: Mapped[str | None] = mapped_column(String(80), nullable=True)
    complexion: Mapped[str | None] = mapped_column(String(120), nullable=True)
    education: Mapped[str | None] = mapped_column(String(250), nullable=True)
    nationality: Mapped[str | None] = mapped_column(String(120), nullable=True)
    caste: Mapped[str | None] = mapped_column(String(120), nullable=True)
    occupation: Mapped[str | None] = mapped_column(String(250), nullable=True)
    present_address: Mapped[str | None] = mapped_column(Text, nullable=True)
    permanent_address: Mapped[str | None] = mapped_column(Text, nullable=True)
    ps1: Mapped[str | None] = mapped_column(String(250), nullable=True)
    ps2: Mapped[str | None] = mapped_column(String(250), nullable=True)
    passport_no: Mapped[str | None] = mapped_column(String(120), nullable=True)
    expiry_date: Mapped[str | None] = mapped_column(String(40), nullable=True)
    affiliation_1: Mapped[str | None] = mapped_column(Text, nullable=True)
    affiliation_2: Mapped[str | None] = mapped_column(Text, nullable=True)
    affiliation_3: Mapped[str | None] = mapped_column(Text, nullable=True)
    associates: Mapped[str | None] = mapped_column(Text, nullable=True)
    known_agent: Mapped[str | None] = mapped_column(String(40), nullable=True)
    nasa: Mapped[str | None] = mapped_column(String(40), nullable=True)
    adverse_information: Mapped[str | None] = mapped_column(Text, nullable=True)
    cid: Mapped[str | None] = mapped_column(String(160), nullable=True)
    ps_district: Mapped[str | None] = mapped_column(String(120), nullable=True)
    remarks: Mapped[str | None] = mapped_column(Text, nullable=True)
    phone_number: Mapped[str | None] = mapped_column(String(80), nullable=True)
    extra_fields: Mapped[dict] = mapped_column(JSON, default=dict)

class UploadBatch(Base):
    __tablename__ = "upload_batches"
    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    filename: Mapped[str] = mapped_column(String(255))
    section: Mapped[str] = mapped_column(String(20), index=True)
    source_application: Mapped[str] = mapped_column(String(40))
    total_rows: Mapped[int] = mapped_column(Integer, default=0)
    successful_rows: Mapped[int] = mapped_column(Integer, default=0)
    failed_rows: Mapped[int] = mapped_column(Integer, default=0)
    status: Mapped[str] = mapped_column(String(30), default="completed")
    uploaded_by: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)

class ActivityLog(Base):
    __tablename__ = "activity_logs"
    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    user_id: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    action: Mapped[str] = mapped_column(String(100))
    detail: Mapped[str] = mapped_column(Text, default="")
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)
