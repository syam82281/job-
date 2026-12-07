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
    aadhaar_number: Mapped[str | None] = mapped_column(String(120), nullable=True)
    nationality: Mapped[str | None] = mapped_column(String(120), nullable=True)
    address_1: Mapped[str | None] = mapped_column(Text, nullable=True)
    address_2: Mapped[str | None] = mapped_column(Text, nullable=True)
    adverse_info: Mapped[str | None] = mapped_column(Text, nullable=True)
    remarks: Mapped[str | None] = mapped_column(Text, nullable=True)
    extra_fields: Mapped[dict] = mapped_column(JSON, default=dict)

class GSectionRecord(Base):
    __tablename__ = "g_section_records"
    record_id: Mapped[int] = mapped_column(ForeignKey("verification_records.id", ondelete="CASCADE"), primary_key=True)
    section: Mapped[str] = mapped_column(String(40), default="G")
    seat: Mapped[str | None] = mapped_column(String(120), nullable=True)
    reference_id_no: Mapped[str | None] = mapped_column(String(120), nullable=True)
    surname: Mapped[str | None] = mapped_column(String(250), nullable=True)
    name: Mapped[str | None] = mapped_column(String(250), nullable=True)
    alias: Mapped[str | None] = mapped_column(Text, nullable=True)
    parentage: Mapped[str | None] = mapped_column(Text, nullable=True)
    gender: Mapped[str | None] = mapped_column(String(40), nullable=True)
    dob: Mapped[str | None] = mapped_column(String(40), nullable=True)
    place_of_birth: Mapped[str | None] = mapped_column(String(250), nullable=True)
    height: Mapped[str | None] = mapped_column(String(80), nullable=True)
    complexion: Mapped[str | None] = mapped_column(String(120), nullable=True)
    education_qualification: Mapped[str | None] = mapped_column(String(250), nullable=True)
    nationality: Mapped[str | None] = mapped_column(String(120), nullable=True)
    caste: Mapped[str | None] = mapped_column(String(120), nullable=True)
    occupation: Mapped[str | None] = mapped_column(String(250), nullable=True)
    spouse_details: Mapped[str | None] = mapped_column(Text, nullable=True)
    aadhaar_number: Mapped[str | None] = mapped_column(String(120), nullable=True)
    other_identity_details: Mapped[str | None] = mapped_column(Text, nullable=True)
    present_address_with_ps: Mapped[str | None] = mapped_column(Text, nullable=True)
    permanent_address_with_ps: Mapped[str | None] = mapped_column(Text, nullable=True)
    passport_no: Mapped[str | None] = mapped_column(String(120), nullable=True)
    expiry_date: Mapped[str | None] = mapped_column(String(40), nullable=True)
    adverse_info_cr_no: Mapped[str | None] = mapped_column(Text, nullable=True)
    affiliations: Mapped[str | None] = mapped_column(Text, nullable=True)
    associates: Mapped[str | None] = mapped_column(Text, nullable=True)
    known_agents_sympathisers: Mapped[str | None] = mapped_column(Text, nullable=True)
    nsa: Mapped[str | None] = mapped_column(Text, nullable=True)
    references: Mapped[str | None] = mapped_column(Text, nullable=True)
    previous_detention: Mapped[str | None] = mapped_column(Text, nullable=True)
    rowdy_sheet_opened: Mapped[str | None] = mapped_column(Text, nullable=True)
    remarks: Mapped[str | None] = mapped_column(Text, nullable=True)

class FSectionRecord(Base):
    __tablename__ = "f_section_records"
    record_id: Mapped[int] = mapped_column(ForeignKey("verification_records.id", ondelete="CASCADE"), primary_key=True)
    name: Mapped[str | None] = mapped_column(String(250), nullable=True)
    aadhaar_number: Mapped[str | None] = mapped_column(String(120), nullable=True)
    reference_no: Mapped[str | None] = mapped_column(String(120), nullable=True)
    surname: Mapped[str | None] = mapped_column(String(250), nullable=True)
    alias: Mapped[str | None] = mapped_column(Text, nullable=True)
    gender: Mapped[str | None] = mapped_column(String(40), nullable=True)
    dob: Mapped[str | None] = mapped_column(String(40), nullable=True)
    parentage: Mapped[str | None] = mapped_column(Text, nullable=True)
    education: Mapped[str | None] = mapped_column(String(250), nullable=True)
    nationality: Mapped[str | None] = mapped_column(String(120), nullable=True)
    present_address: Mapped[str | None] = mapped_column(Text, nullable=True)
    permanent_address: Mapped[str | None] = mapped_column(Text, nullable=True)
    phone_number: Mapped[str | None] = mapped_column(String(80), nullable=True)
    passport_type: Mapped[str | None] = mapped_column(String(40), nullable=True)
    passport_no: Mapped[str | None] = mapped_column(String(120), nullable=True)
    expiry_date: Mapped[str | None] = mapped_column(String(40), nullable=True)
    loc_rcn_bcn_details: Mapped[str | None] = mapped_column(Text, nullable=True)
    adverse_information: Mapped[str | None] = mapped_column(Text, nullable=True)
    remarks: Mapped[str | None] = mapped_column(Text, nullable=True)

class FDistrictInputRecord(Base):
    __tablename__ = "f_district_input_records"
    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    source_filename: Mapped[str] = mapped_column(String(255), default="")
    report_title: Mapped[str | None] = mapped_column(String(250), nullable=True)
    generated_on: Mapped[str | None] = mapped_column(String(120), nullable=True)
    office_name: Mapped[str | None] = mapped_column(String(250), nullable=True)
    reporting_period: Mapped[str | None] = mapped_column(String(250), nullable=True)
    generated_by: Mapped[str | None] = mapped_column(String(120), nullable=True)
    serial_number: Mapped[str | None] = mapped_column(String(80), nullable=True)
    dphq_id_name: Mapped[str | None] = mapped_column(String(250), nullable=True)
    police_station: Mapped[str | None] = mapped_column(String(250), nullable=True, index=True)
    file_number: Mapped[str | None] = mapped_column(String(160), nullable=True, index=True)
    pv_request_id: Mapped[str | None] = mapped_column(String(160), nullable=True, index=True)
    applicant_name: Mapped[str] = mapped_column(String(250), index=True)
    gender: Mapped[str | None] = mapped_column(String(40), nullable=True)
    date_of_birth: Mapped[str | None] = mapped_column(String(40), nullable=True)
    place_of_birth: Mapped[str | None] = mapped_column(String(250), nullable=True)
    spouse_name: Mapped[str | None] = mapped_column(String(250), nullable=True)
    father_name: Mapped[str | None] = mapped_column(String(250), nullable=True)
    pv_initiation_date: Mapped[str | None] = mapped_column(String(40), nullable=True)
    pv_request_status: Mapped[str | None] = mapped_column(String(120), nullable=True)
    verification_address: Mapped[str | None] = mapped_column(Text, nullable=True)
    permanent_address: Mapped[str | None] = mapped_column(Text, nullable=True)
    pv_sequence_no: Mapped[str | None] = mapped_column(String(160), nullable=True)
    email_id: Mapped[str | None] = mapped_column(String(320), nullable=True)
    phone_no: Mapped[str | None] = mapped_column(String(80), nullable=True)
    payload: Mapped[dict] = mapped_column(JSON, default=dict)
    uploaded_by: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)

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
