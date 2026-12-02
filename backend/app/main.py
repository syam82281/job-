import csv, io, json, re
from contextlib import asynccontextmanager
from datetime import datetime, timezone
from fastapi import FastAPI, Depends, HTTPException, UploadFile, File, Form, Query
from fastapi.middleware.cors import CORSMiddleware
from sqlalchemy.orm import Session
from sqlalchemy import inspect, or_, text
from openpyxl import load_workbook
from .config import settings
from .database import Base, engine, get_db, SessionLocal
from .models import User, VerificationRecord, UploadBatch, ActivityLog, VtSectionRecord, GSectionRecord, FSectionRecord, SECTIONS
from .schemas import LoginRequest, RecordCreate, RecordUpdate, UserCreate, UserOut, TokenOut
from .security import hash_password, verify_password, create_access_token, get_current_user, get_current_portal, require_admin, check_section_access

def iso_utc(value: datetime) -> str:
    if value.tzinfo is None:
        value = value.replace(tzinfo=timezone.utc)
    return value.astimezone(timezone.utc).isoformat().replace("+00:00", "Z")

def sync_section_record(db: Session, record: VerificationRecord):
    payload = record.payload or {}
    normalized = {re.sub(r"[^a-z0-9]", "", str(key).lower()): value for key, value in payload.items()}

    def value(*keys, fallback=""):
        for key in keys:
            candidate = normalized.get(re.sub(r"[^a-z0-9]", "", key.lower()))
            if candidate is not None and str(candidate).strip():
                return str(candidate).strip()
        return fallback or ""

    if record.section == "V&T":
        db.merge(VtSectionRecord(
            record_id=record.id,
            id_no=record.application_number or value("idno", "applicationnumber"),
            surname=value("surname"),
            name=value("name", fallback=record.person_name),
            parentage=value("parentage"),
            phone_number=value("phno", "phonenumber", "phoneno", "phone"),
            gender=value("gender"),
            dob=value("dobdateofbirth", "dateofbirth", "dob", fallback=record.dob),
            pob=value("pobplaceofbirth", "placeofbirth", "pob", fallback=record.pod),
            aadhaar_no=record.id_number or value("aadharno", "aadhaarno", "idnumber"),
            address_1=record.address_1 or value("address1present", "address1"),
            address_2=record.address_2 or value("address2permanent", "address2"),
            crime_no_year=value("crimenoyear", "crimeno"),
            police_station=value("policestation", "ps"),
            case_section=value("section", "casesection"),
            adverse_info=value("adverseinfo"),
            remarks=value("remarks"),
            extra_fields=payload,
        ))
    elif record.section == "G":
        db.merge(GSectionRecord(
            record_id=record.id, name=record.person_name, id_number=record.id_number,
            application_number=record.application_number, dob=record.dob, pod=record.pod,
            address_1=record.address_1, address_2=record.address_2, advocate=record.advocate,
            state=record.state, district=record.district, extra_fields=payload,
        ))
    elif record.section == "F":
        db.merge(FSectionRecord(
            record_id=record.id, name=value("name", fallback=record.person_name),
            id_number=record.id_number, application_number=record.application_number,
            dob=value("dateofbirth", "dob", fallback=record.dob),
            pod=value("place", "pod", fallback=record.pod),
            address_1=value("presentaddress", "address1", fallback=record.address_1),
            address_2=value("permanentaddress", "address2", fallback=record.address_2),
            advocate=record.advocate, state=value("state", fallback=record.state),
            district=value("psdistrict", "district", fallback=record.district),
            f_section=value("section", "fsection"),
            reference_no=record.application_number or value("referenceno", "referencenumber"),
            surname=value("surname"), alias=value("alias"), parent_name=value("parentname"),
            father_name=value("fathername", fallback=value("parentname")),
            mother_name=value("mothername"), cr_no=value("crno", "crimenumber"),
            place=value("place"), height=value("height"), complexion=value("complexion"),
            education=value("education"), nationality=value("nationality"), caste=value("caste"),
            occupation=value("occupation"), present_address=value("presentaddress", "address1", fallback=record.address_1),
            permanent_address=value("permanentaddress", "address2", fallback=record.address_2),
            ps1=value("ps1"), ps2=value("ps2"), passport_no=value("passportno"),
            expiry_date=value("expirydate"), affiliation_1=value("affiliation1"),
            affiliation_2=value("affiliation2"), affiliation_3=value("affiliation3"),
            associates=value("associates"), known_agent=value("knownagent"),
            nasa=value("nasa"), adverse_information=value("adverseinformation", "adverseinfo"),
            cid=value("cid"), ps_district=value("psdistrict"), remarks=value("remarks"),
            phone_number=value("phonenumber", "phoneno", "phno", "phone"),
            extra_fields=payload,
        ))


@asynccontextmanager
async def lifespan(app: FastAPI):
    Base.metadata.create_all(bind=engine)
    record_columns = {
        "id_number": "VARCHAR(120)",
        "dob": "VARCHAR(40)",
        "pod": "VARCHAR(120)",
        "address_1": "TEXT",
        "address_2": "TEXT",
        "advocate": "VARCHAR(250)",
        "is_deleted": "BOOLEAN NOT NULL DEFAULT FALSE",
    }
    existing_record_columns = {column["name"] for column in inspect(engine).get_columns("verification_records")}
    for column, column_type in record_columns.items():
        if column not in existing_record_columns:
            with engine.begin() as connection:
                connection.execute(text(f"ALTER TABLE verification_records ADD COLUMN {column} {column_type}"))
            existing_record_columns.add(column)
    f_record_columns = {
        "f_section": "VARCHAR(160)", "reference_no": "VARCHAR(120)", "surname": "VARCHAR(250)",
        "alias": "TEXT", "parent_name": "TEXT", "father_name": "TEXT", "mother_name": "TEXT",
        "cr_no": "VARCHAR(160)", "place": "VARCHAR(250)", "height": "VARCHAR(80)",
        "complexion": "VARCHAR(120)", "education": "VARCHAR(250)", "nationality": "VARCHAR(120)",
        "caste": "VARCHAR(120)", "occupation": "VARCHAR(250)", "present_address": "TEXT",
        "permanent_address": "TEXT", "ps1": "VARCHAR(250)", "ps2": "VARCHAR(250)",
        "passport_no": "VARCHAR(120)", "expiry_date": "VARCHAR(40)", "affiliation_1": "TEXT",
        "affiliation_2": "TEXT", "affiliation_3": "TEXT", "associates": "TEXT",
        "known_agent": "VARCHAR(40)", "nasa": "VARCHAR(40)", "adverse_information": "TEXT",
        "cid": "VARCHAR(160)", "ps_district": "VARCHAR(120)", "remarks": "TEXT",
        "phone_number": "VARCHAR(80)",
    }
    existing_f_columns = {column["name"] for column in inspect(engine).get_columns("f_section_records")}
    for column, column_type in f_record_columns.items():
        if column not in existing_f_columns:
            with engine.begin() as connection:
                connection.execute(text(f"ALTER TABLE f_section_records ADD COLUMN {column} {column_type}"))
    with engine.begin() as connection:
        connection.execute(text("UPDATE verification_records SET source_application = 'intelligence_index_search' WHERE source_application IN ('job_verification', 'passport_verification')"))
        connection.execute(text("UPDATE upload_batches SET source_application = 'intelligence_index_search' WHERE source_application IN ('job_verification', 'passport_verification')"))
    db = SessionLocal()
    try:
        for existing_record in db.query(VerificationRecord).yield_per(500):
            sync_section_record(db, existing_record)
        db.commit()
        admin = db.query(User).filter(User.username == settings.admin_username).first()
        if not admin:
            if len(settings.secret_key) < 32 or settings.secret_key.startswith("development-only"):
                print("WARNING: Set a strong SECRET_KEY before production deployment.")
            db.add(User(username=settings.admin_username, password_hash=hash_password(settings.admin_password), role="admin", section=None))
            db.commit()
    finally:
        db.close()
    yield

app = FastAPI(title="Verification Management API", version="1.0.0", lifespan=lifespan)
app.add_middleware(CORSMiddleware, allow_origins=settings.origins, allow_credentials=True, allow_methods=["*"], allow_headers=["*"])

def log_activity(db: Session, user: User, action: str, detail: str = ""):
    db.add(ActivityLog(user_id=user.id, action=action, detail=detail))
    db.commit()

@app.get("/")
def root():
    return {"service": "Verification Management API", "status": "ok", "docs": "/docs", "health": "/api/health"}


@app.get("/api/health")
def health():
    return {"status": "ok", "service": "verification-api"}

@app.post("/api/auth/login", response_model=TokenOut)
def login(body: LoginRequest, db: Session = Depends(get_db)):
    user = db.query(User).filter(User.username == body.username).first()
    if not user or not user.is_active or not verify_password(body.password, user.password_hash):
        raise HTTPException(status_code=401, detail="Incorrect username or password")
    log_activity(db, user, "login", "Successful login")
    return {"access_token": create_access_token(user, body.source_application), "user": user}

@app.get("/api/auth/me", response_model=UserOut)
def me(user: User = Depends(get_current_user), portal: str = Depends(get_current_portal)):
    return user

@app.post("/api/auth/change-password")
def change_password(old_password: str = Form(...), new_password: str = Form(...), db: Session = Depends(get_db), user: User = Depends(get_current_user)):
    if not verify_password(old_password, user.password_hash):
        raise HTTPException(status_code=400, detail="Current password is incorrect")
    if len(new_password) < 12:
        raise HTTPException(status_code=400, detail="New password must be at least 12 characters")
    user.password_hash = hash_password(new_password)
    db.commit()
    log_activity(db, user, "password_changed")
    return {"message": "Password updated"}

@app.get("/api/sections")
def sections(user: User = Depends(get_current_user)):
    return [{"code": s, "name": f"{s} Section", "user_count_target": 10} for s in SECTIONS if user.role == "admin" or user.section == s]

@app.get("/api/admin/users", response_model=list[UserOut])
def list_users(db: Session = Depends(get_db), admin: User = Depends(require_admin)):
    return db.query(User).order_by(User.role.desc(), User.username).all()

@app.post("/api/admin/users", response_model=UserOut)
def create_user(body: UserCreate, db: Session = Depends(get_db), admin: User = Depends(require_admin)):
    if db.query(User).filter(User.username == body.username).first():
        raise HTTPException(status_code=409, detail="Username already exists")
    if body.role == "section_user" and not body.section:
        raise HTTPException(status_code=400, detail="A section must be assigned to section users")
    if body.role == "admin" and body.section:
        raise HTTPException(status_code=400, detail="Admin accounts are not assigned to a single section")
    user = User(username=body.username, password_hash=hash_password(body.password), role=body.role, section=body.section)
    db.add(user); db.commit(); db.refresh(user)
    log_activity(db, admin, "user_created", f"Created {body.role} account: {body.username}")
    return user

@app.patch("/api/admin/users/{user_id}/status")
def set_user_status(user_id: int, is_active: bool = Query(...), db: Session = Depends(get_db), admin: User = Depends(require_admin)):
    target = db.get(User, user_id)
    if not target: raise HTTPException(status_code=404, detail="User not found")
    if target.id == admin.id and not is_active: raise HTTPException(status_code=400, detail="You cannot deactivate your own account")
    target.is_active = is_active; db.commit()
    log_activity(db, admin, "user_status_changed", f"{target.username}: active={is_active}")
    return {"message": "User status updated"}

@app.get("/api/admin/summary")
def admin_summary(db: Session = Depends(get_db), admin: User = Depends(require_admin), portal: str = Depends(get_current_portal)):
    users = db.query(User).count()
    records = db.query(VerificationRecord).filter(VerificationRecord.source_application == portal, VerificationRecord.is_deleted.is_(False)).count()
    uploads = db.query(UploadBatch).filter(UploadBatch.source_application == portal).count()
    by_section = {s: db.query(VerificationRecord).filter(VerificationRecord.source_application == portal, VerificationRecord.section == s, VerificationRecord.is_deleted.is_(False)).count() for s in SECTIONS}
    return {"users": users, "records": records, "uploads": uploads, "by_section": by_section}

@app.get("/api/admin/activity")
def admin_activity(db: Session = Depends(get_db), admin: User = Depends(require_admin)):
    rows = db.query(ActivityLog).order_by(ActivityLog.created_at.desc()).limit(100).all()
    return [{"id": r.id, "user_id": r.user_id, "action": r.action, "detail": r.detail, "created_at": iso_utc(r.created_at)} for r in rows]

@app.post("/api/uploads")
async def upload_data(
    section: str = Form(...),
    source_application: str = Form(...),
    preview_only: bool = Form(False),
    overrides: str = Form("{}"),
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
    user: User = Depends(get_current_user),
    portal: str = Depends(get_current_portal)
):
    check_section_access(user, section)
    if source_application != "intelligence_index_search":
        raise HTTPException(status_code=400, detail="Invalid source application")
    if source_application != portal:
        raise HTTPException(status_code=403, detail="This login is limited to the selected verification workspace")
    content = await file.read()
    if len(content) > settings.max_upload_mb * 1024 * 1024:
        raise HTTPException(status_code=413, detail=f"File exceeds {settings.max_upload_mb} MB limit")
    filename = file.filename or "upload"
    try:
        if filename.lower().endswith(".csv"):
            text = content.decode("utf-8-sig")
            rows = list(csv.DictReader(io.StringIO(text)))
        elif filename.lower().endswith(".xlsx"):
            wb = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
            ws = wb.active
            raw = list(ws.iter_rows(values_only=True))
            if not raw: rows = []
            else:
                headers = [str(x).strip() if x is not None else "" for x in raw[0]]
                rows = [dict(zip(headers, row)) for row in raw[1:] if any(v is not None for v in row)]
        else:
            raise HTTPException(status_code=400, detail="Only CSV and XLSX files are supported")
    except UnicodeDecodeError:
        raise HTTPException(status_code=400, detail="CSV must be UTF-8 encoded")
    if not rows:
        raise HTTPException(status_code=400, detail="No data rows found in the uploaded file")
    if not any(str(k).strip() for k in rows[0].keys()):
        raise HTTPException(status_code=400, detail="The uploaded file must contain column headers")

    if not preview_only:
        try:
            edited_rows = json.loads(overrides)
        except json.JSONDecodeError:
            raise HTTPException(status_code=400, detail="Invalid edited row data")
        if not isinstance(edited_rows, dict):
            raise HTTPException(status_code=400, detail="Invalid edited row data")
        column_names = {"name": "Name", "id_number": "ID Number", "application_number": "Application Number", "dob": "DOB", "pod": "POD", "address_1": "Address 1", "address_2": "Address 2", "advocate": "Advocate", "state": "State", "district": "District"}
        if section == "V&T":
            column_names.update({
                "id_number": "Aadhaar No", "application_number": "ID NO", "dob": "DOB (Date of Birth)",
                "pod": "POB (Place of Birth)", "address_1": "Address-1 (Present)",
                "address_2": "Address-2 (Permanent)", "surname": "Surname", "parentage": "Parentage",
                "phone_number": "Phone Number", "gender": "Gender", "crime_no_year": "Crime No & Year",
                "case_section": "Section", "police_station": "Police Station", "remarks": "Remarks",
                "adverse_info": "Adverse Info",
            })
        if section == "F":
            column_names.update({
                "reference_no": "Reference No.", "f_section": "Section", "surname": "Surname",
                "gender": "Gender", "dob": "Date of Birth", "pod": "Place",
                "address_1": "Present Address", "address_2": "Permanent Address",
                "state": "State", "district": "PS District",
                "alias": "Alias", "parent_name": "Parent Name", "father_name": "Father Name",
                "mother_name": "Mother Name", "cr_no": "Cr. No.", "place": "Place", "height": "Height",
                "complexion": "Complexion", "education": "Education", "nationality": "Nationality",
                "caste": "Caste", "occupation": "Occupation", "present_address": "Present Address",
                "permanent_address": "Permanent Address", "ps1": "PS1", "ps2": "PS2",
                "passport_no": "Passport No", "expiry_date": "Expiry Date", "affiliation_1": "Affiliation 1",
                "associates": "Associates", "adverse_information": "Adverse Information",
                "ps_district": "PS District", "phone_number": "Phone Number",
            })
        for row_number, row in enumerate(rows, start=2):
            edits = edited_rows.get(str(row_number))
            if isinstance(edits, dict):
                row.update({column_names[key]: value for key, value in edits.items() if key in column_names})

    if preview_only:
        preview_rows = []
        for row_number, row in enumerate(rows, start=2):
            clean = {str(k).strip(): (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in row.items() if k is not None and str(k).strip()}
            lower = {re.sub(r"[^a-z0-9]", "", k.lower()): v for k, v in clean.items()}
            name = lower.get("name") or lower.get("personname") or lower.get("applicantname")
            surname = lower.get("surname")
            preview_rows.append({
                "row_number": row_number,
                "name": str(name).strip() if name is not None else "",
                "surname": str(surname or ""),
                "id_number": lower.get("aadharno") or lower.get("aadhaarno") or lower.get("idnumber") or (lower.get("idno") if section != "V&T" else None) or lower.get("idnum") or lower.get("identitynumber") or "",
                "application_number": lower.get("applicationnumber") or lower.get("applicationno") or lower.get("referenceno") or lower.get("referencenumber") or lower.get("idno") or "",
                "dob": lower.get("dob") or lower.get("dateofbirth") or lower.get("birthdate") or lower.get("dobdateofbirth") or "",
                "pod": lower.get("pod") or lower.get("pob") or lower.get("placeofbirth") or lower.get("pobplaceofbirth") or (lower.get("place") if section == "F" else "") or "",
                "address_1": lower.get("address1") or lower.get("addressline1") or lower.get("address1present") or (lower.get("presentaddress") if section == "F" else "") or "",
                "address_2": lower.get("address2") or lower.get("addressline2") or lower.get("address2permanent") or (lower.get("permanentaddress") if section == "F" else "") or "",
                "advocate": lower.get("advocate") or lower.get("advocatename") or "",
                "state": lower.get("state") or lower.get("statename") or "",
                "district": lower.get("district") or lower.get("districtname") or (lower.get("psdistrict") if section == "F" else "") or "",
                "parentage": lower.get("parentage") or "",
                "phone_number": lower.get("phno") or lower.get("phonenumber") or lower.get("phoneno") or lower.get("phone") or "",
                "gender": lower.get("gender") or "",
                "crime_no_year": lower.get("crimenoyear") or lower.get("crimeno") or "",
                "case_section": lower.get("section") or "",
                "police_station": lower.get("policestation") or lower.get("ps") or "",
                "remarks": lower.get("remarks") or "",
                "adverse_info": lower.get("adverseinfo") or "",
                "section_fields": clean,
                "status": "valid" if name is not None and str(name).strip() else "invalid",
                "message": "Ready to upload" if name is not None and str(name).strip() else "Name is required",
            })
        return {"preview": True, "total_rows": len(rows), "valid_rows": sum(r["status"] == "valid" for r in preview_rows), "failed_rows": sum(r["status"] == "invalid" for r in preview_rows), "row_results": preview_rows}

    batch = UploadBatch(filename=filename, section=section, source_application=source_application, total_rows=len(rows), uploaded_by=user.id, status="processing")
    db.add(batch); db.commit(); db.refresh(batch)
    successful = 0
    row_results = []
    for row_number, row in enumerate(rows, start=2):
        clean = {str(k).strip(): (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in row.items() if k is not None and str(k).strip()}
        lower = {re.sub(r"[^a-z0-9]", "", k.lower()): v for k, v in clean.items()}
        state = lower.get("state") or lower.get("statename")
        district = lower.get("district") or lower.get("districtname") or (lower.get("psdistrict") if section == "F" else None)
        app_no = lower.get("applicationnumber") or lower.get("applicationno") or lower.get("referenceno") or lower.get("referencenumber") or lower.get("idno")
        name = lower.get("name") or lower.get("personname") or lower.get("applicantname")
        surname = lower.get("surname")
        if surname and name:
            name = f"{surname} {name}"
        id_number = lower.get("aadharno") or lower.get("aadhaarno") or lower.get("idnumber") or (lower.get("idno") if section != "V&T" else None) or lower.get("idnum") or lower.get("identitynumber")
        dob = lower.get("dob") or lower.get("dateofbirth") or lower.get("birthdate") or lower.get("dobdateofbirth")
        pod = lower.get("pod") or lower.get("pob") or lower.get("placeofbirth") or lower.get("pobplaceofbirth") or (lower.get("place") if section == "F" else None)
        address_1 = lower.get("address1") or lower.get("addressline1") or (lower.get("presentaddress") if section == "F" else None)
        address_2 = lower.get("address2") or lower.get("addressline2") or (lower.get("permanentaddress") if section == "F" else None)
        advocate = lower.get("advocate") or lower.get("advocatename")
        row_display = {
            "name": str(name).strip() if name is not None else "",
            "id_number": str(id_number or ""),
            "application_number": str(app_no or ""),
            "dob": str(dob or ""),
            "pod": str(pod or ""),
            "address_1": str(address_1 or ""),
            "address_2": str(address_2 or ""),
            "advocate": str(advocate or ""),
            "state": str(state or ""),
            "district": str(district or ""),
            "section_fields": clean,
        }
        if name is None or not str(name).strip():
            row_results.append({"row_number": row_number, **row_display, "status": "invalid", "message": "Name is required; this row was not imported."})
            continue
        record = VerificationRecord(
            source_application=source_application, section=section,
            state=str(state) if state is not None else None,
            district=str(district) if district is not None else None,
            application_number=str(app_no) if app_no is not None else None,
            person_name=str(name) if name is not None else None,
            id_number=str(id_number) if id_number is not None else None,
            dob=str(dob) if dob is not None else None,
            pod=str(pod) if pod is not None else None,
            address_1=str(address_1) if address_1 is not None else None,
            address_2=str(address_2) if address_2 is not None else None,
            advocate=str(advocate) if advocate is not None else None,
            payload=clean, uploaded_by=user.id, upload_batch_id=batch.id
        )
        db.add(record)
        db.flush()
        generated_identifier = f"VMR-{record.id:08d}"
        if section == "V&T" and not (record.application_number and record.application_number.strip()):
            record.application_number = generated_identifier
            record.payload["ID NO"] = generated_identifier
            record.payload["Application Number"] = generated_identifier
            row_display["application_number"] = generated_identifier
        elif section == "F" and not (record.application_number and record.application_number.strip()):
            record.application_number = generated_identifier
            record.payload["Reference No."] = generated_identifier
            row_display["application_number"] = generated_identifier
        elif section == "G" and not (record.id_number and record.id_number.strip()):
            record.id_number = generated_identifier
            record.payload["ID Number"] = generated_identifier
            row_display["id_number"] = generated_identifier
        sync_section_record(db, record)
        row_display["section_fields"] = record.payload
        successful += 1
        row_results.append({"id": record.id, "section": record.section, "uploaded_by": user.id, "row_number": row_number, **row_display, "status": "valid", "message": "Required fields are present; row imported."})
    batch.successful_rows = successful
    batch.failed_rows = batch.total_rows - successful
    batch.status = "completed"
    db.commit()
    log_activity(db, user, "data_uploaded", f"{filename}; section={section}; rows={successful}")
    return {"batch_id": batch.id, "filename": filename, "total_rows": batch.total_rows, "successful_rows": successful, "failed_rows": batch.failed_rows, "status": batch.status, "row_results": row_results}

@app.post("/api/records")
def create_record(body: RecordCreate, db: Session = Depends(get_db), user: User = Depends(get_current_user), portal: str = Depends(get_current_portal)):
    check_section_access(user, body.section)
    payload = {
        "ID Number": body.id_number,
        "Application Number": body.application_number,
        "Name": body.name,
        ("DOB (Date of Birth)" if body.section == "V&T" else "DOB"): body.dob,
        ("POB (Place of Birth)" if body.section == "V&T" else "POD"): body.pod,
        "Address 1": body.address_1,
        "Address 2": body.address_2,
        "Advocate": body.advocate,
        "State": body.state,
        "District": body.district,
    }
    if body.section == "V&T":
        payload.update({
            "Surname": body.surname,
            "Name": body.name,
            "ID NO": body.application_number,
            "Parentage": body.parentage,
            "Ph.No": body.phone_number,
            "Gender": body.gender,
            "Crime No & Year": body.crime_no_year,
            "Section": body.case_section,
            "Police Station": body.police_station,
            "Remarks": body.remarks,
            "Adverse Info": body.adverse_info,
        })
    if body.section == "F":
        payload.update({
            "Section": body.f_section, "Reference No.": body.reference_no or body.application_number,
            "Surname": body.surname, "Name": body.name, "Alias": body.alias,
            "Father Name": body.father_name,
            "Mother Name": body.mother_name, "Gender": body.gender,
            "Date of Birth": body.dob, "Place": body.place, "Height": body.height,
            "Complexion": body.complexion, "Education": body.education,
            "Nationality": body.nationality, "Caste": body.caste, "Occupation": body.occupation,
            "Present Address": body.present_address, "Permanent Address": body.permanent_address,
            "PS1": body.ps1, "PS2": body.ps2, "Passport No": body.passport_no,
            "Expiry Date": body.expiry_date, "Cr. No.": body.cr_no,
            "Affiliation 1": body.affiliation_1, "Associates": body.associates,
            "Adverse Information": body.adverse_information,
            "PS District": body.ps_district, "State": body.state, "Remarks": body.remarks,
            "Phone Number": body.phone_number,
        })
    record = VerificationRecord(
        source_application=portal,
        section=body.section,
        application_number=(body.reference_no or body.application_number) if body.section == "F" else body.application_number,
        person_name=f"{body.surname.strip()} {body.name.strip()}" if body.section in ("V&T", "F") and body.surname and body.surname.strip() else body.name.strip(),
        id_number=body.id_number,
        dob=body.dob,
        pod=(body.place or body.pod) if body.section == "F" else body.pod,
        address_1=(body.present_address or body.address_1) if body.section == "F" else body.address_1,
        address_2=(body.permanent_address or body.address_2) if body.section == "F" else body.address_2,
        advocate=body.advocate,
        state=body.state,
        district=(body.ps_district or body.district) if body.section == "F" else body.district,
        payload=payload,
        uploaded_by=user.id,
    )
    db.add(record)
    db.flush()
    generated_id_number = False
    if body.section == "V&T" and not (body.application_number and body.application_number.strip()):
        record.application_number = f"VMR-{record.id:08d}"
        record.payload["ID NO"] = record.application_number
        generated_id_number = True
    elif body.section == "F" and not (record.application_number and record.application_number.strip()):
        record.application_number = f"VMR-{record.id:08d}"
        record.payload["Reference No."] = record.application_number
        generated_id_number = True
    elif body.section == "G" and not (body.id_number and body.id_number.strip()):
        record.id_number = f"VMR-{record.id:08d}"
        record.payload["ID Number"] = record.id_number
        generated_id_number = True
    sync_section_record(db, record)
    db.commit()
    db.refresh(record)
    log_activity(db, user, "record_created", f"record={record.id}; source={portal}; section={body.section}")
    return {"id": record.id, "id_number": record.id_number, "application_number": record.application_number, "generated_id_number": generated_id_number, "source_application": record.source_application, "section": record.section, "message": "Record saved"}

@app.patch("/api/records/{record_id}")
def update_record(record_id: int, body: RecordUpdate, db: Session = Depends(get_db), user: User = Depends(get_current_user)):
    record = db.get(VerificationRecord, record_id)
    if not record:
        raise HTTPException(status_code=404, detail="Record not found")
    if record.is_deleted:
        raise HTTPException(status_code=404, detail="Record not found")
    if record.section == "V&T":
        if user.section != "V&T":
            raise HTTPException(status_code=403, detail="Only V&T section users can change V&T records")
    elif user.role != "admin" and record.uploaded_by != user.id:
        raise HTTPException(status_code=403, detail="You can edit only records you added")
    updates = body.model_dump(exclude_unset=True)
    if "name" in updates and (updates["name"] is None or not updates["name"].strip()):
        raise HTTPException(status_code=400, detail="Name cannot be blank")
    field_map = {"name": "person_name", "reference_no": "application_number"}
    payload_keys = {
        "name": "Name", "surname": "Surname", "id_number": "ID Number", "application_number": "Application Number",
        "dob": "DOB", "pod": "POD", "address_1": "Address 1", "address_2": "Address 2",
        "advocate": "Advocate", "state": "State", "district": "District",
        "parentage": "Parentage", "phone_number": "Ph.No", "gender": "Gender",
        "crime_no_year": "Crime No & Year", "case_section": "Section",
        "police_station": "Police Station", "remarks": "Remarks", "adverse_info": "Adverse Info",
        "f_section": "Section", "reference_no": "Reference No.", "alias": "Alias",
        "parent_name": "Parent Name", "father_name": "Father Name", "mother_name": "Mother Name",
        "cr_no": "Cr. No.", "place": "Place", "height": "Height",
        "complexion": "Complexion", "education": "Education", "nationality": "Nationality",
        "caste": "Caste", "occupation": "Occupation", "present_address": "Present Address",
        "permanent_address": "Permanent Address", "ps1": "PS1", "ps2": "PS2",
        "passport_no": "Passport No", "expiry_date": "Expiry Date", "affiliation_1": "Affiliation 1",
        "associates": "Associates", "adverse_information": "Adverse Information",
        "ps_district": "PS District",
    }
    payload = dict(record.payload or {})
    if record.section == "V&T":
        payload_keys.update({
            "id_number": "Aadhaar No", "application_number": "ID NO", "address_1": "Address-1 (Present)",
            "address_2": "Address-2 (Permanent)", "phone_number": "Phone Number",
        })
        payload_keys["dob"] = "DOB (Date of Birth)"
        payload_keys["pod"] = "POB (Place of Birth)"
    elif record.section == "F":
        payload_keys.update({
            "dob": "Date of Birth", "pod": "Place", "address_1": "Present Address",
            "address_2": "Permanent Address", "district": "PS District", "phone_number": "Phone Number",
        })
    for key, value in updates.items():
        if key == "surname" and record.section in ("V&T", "F"):
            payload["Surname"] = value
            given_name = updates.get("name", payload.get("Name", record.person_name or ""))
            record.person_name = f"{value.strip()} {given_name.strip()}".strip() if value and value.strip() else given_name.strip()
            continue
        if key == "name" and record.section in ("V&T", "F"):
            payload["Name"] = value
            surname = updates.get("surname", payload.get("Surname", ""))
            record.person_name = f"{surname.strip()} {value.strip()}".strip() if surname and surname.strip() else value.strip()
            continue
        setattr(record, field_map.get(key, key), value)
        payload[payload_keys[key]] = value
    record.payload = payload
    sync_section_record(db, record)
    db.commit()
    log_activity(db, user, "record_updated", f"record={record.id}; fields={','.join(updates.keys())}")
    return {"id": record.id, "message": "Record updated"}

@app.delete("/api/records/{record_id}")
def delete_record(record_id: int, db: Session = Depends(get_db), user: User = Depends(get_current_user)):
    record = db.get(VerificationRecord, record_id)
    if not record or record.is_deleted:
        raise HTTPException(status_code=404, detail="Record not found")
    if record.section == "V&T":
        if user.section != "V&T":
            raise HTTPException(status_code=403, detail="Only V&T section users can change V&T records")
    elif user.role != "admin" and record.uploaded_by != user.id:
        raise HTTPException(status_code=403, detail="You can delete only records you added")
    record.is_deleted = True
    db.commit()
    log_activity(db, user, "record_deleted", f"record={record.id}; source={record.source_application}; section={record.section}")
    return {"id": record.id, "message": "Record deleted"}

@app.get("/api/uploads")
def upload_history(section: str | None = None, source_application: str | None = None, db: Session = Depends(get_db), user: User = Depends(get_current_user), portal: str = Depends(get_current_portal)):
    if source_application and source_application != portal:
        raise HTTPException(status_code=403, detail="This login is limited to the selected verification workspace")
    q = db.query(UploadBatch).filter(UploadBatch.source_application == portal)
    if user.role != "admin": q = q.filter(UploadBatch.section == user.section)
    elif section: q = q.filter(UploadBatch.section == section)
    rows = q.order_by(UploadBatch.created_at.desc()).limit(100).all()
    return [{"id": r.id, "filename": r.filename, "section": r.section, "source_application": r.source_application, "total_rows": r.total_rows, "successful_rows": r.successful_rows, "failed_rows": r.failed_rows, "status": r.status, "created_at": iso_utc(r.created_at)} for r in rows]

@app.get("/api/search")
def search_records(
    q: str = "",
    source_application: str | None = None,
    section: str | None = None,
    state: str | None = None,
    district: str | None = None,
    name_only: bool = False,
    limit: int = Query(50, ge=1, le=200),
    offset: int = Query(0, ge=0),
    db: Session = Depends(get_db),
    user: User = Depends(get_current_user),
    portal: str = Depends(get_current_portal)
):
    if source_application and source_application != "intelligence_index_search":
        raise HTTPException(status_code=400, detail="Invalid source application")
    query = db.query(VerificationRecord).filter(VerificationRecord.is_deleted.is_(False))
    if source_application:
        query = query.filter(VerificationRecord.source_application == source_application)
    if section:
        if section not in SECTIONS:
            raise HTTPException(status_code=400, detail="Unknown section")
        query = query.filter(VerificationRecord.section == section)
    if state: query = query.filter(VerificationRecord.state.ilike(f"%{state}%"))
    if district: query = query.filter(VerificationRecord.district.ilike(f"%{district}%"))
    if q:
        like = f"%{q}%"
        if name_only:
            query = query.filter(VerificationRecord.person_name.ilike(like))
        else:
            searchable_vt_fields = (
                "Surname", "Name", "Parentage", "Ph.No", "Phone Number", "Phone No", "Phone",
                "Aadhaar No", "Aadhar No", "ID NO", "ID No", "Crime No", "Crime No & Year",
                "Police Station", "P.S.", "Reference No.", "Alias", "Parent Name", "Father Name", "Mother Name", "Cr. No.", "Place",
                "Height", "Complexion", "Education", "Nationality", "Caste", "Occupation",
                "Present Address", "Permanent Address", "PS1", "PS2", "Passport No", "Expiry Date",
                "Affiliation 1", "Associates", "Adverse Information", "PS District", "Phone Number",
            )
            query = query.filter(or_(
                VerificationRecord.person_name.ilike(like),
                VerificationRecord.application_number.ilike(like),
                VerificationRecord.id_number.ilike(like),
                *(VerificationRecord.payload[field].as_string().ilike(like) for field in searchable_vt_fields)
            ))
    total = query.count()
    records = query.order_by(VerificationRecord.created_at.desc()).offset(offset).limit(limit).all()
    uploader_ids = {record.uploaded_by for record in records if record.uploaded_by is not None}
    uploader_names = {}
    if uploader_ids:
        uploader_names = {user_id: username for user_id, username in db.query(User.id, User.username).filter(User.id.in_(uploader_ids)).all()}
    return {"total": total, "items": [{
        "id": r.id, "source_application": r.source_application, "section": r.section,
        "uploaded_by": r.uploaded_by,
        "created_by": uploader_names.get(r.uploaded_by),
        "name": r.person_name, "application_number": r.application_number,
        "id_number": r.id_number, "dob": r.dob, "pod": r.pod,
        "address_1": r.address_1, "address_2": r.address_2, "advocate": r.advocate,
        "state": r.state, "district": r.district, "payload": r.payload,
        "created_at": iso_utc(r.created_at)
    } for r in records]}

@app.get("/api/records/{record_id}")
def get_record(record_id: int, db: Session = Depends(get_db), user: User = Depends(get_current_user), portal: str = Depends(get_current_portal)):
    record = db.get(VerificationRecord, record_id)
    if not record or record.is_deleted: raise HTTPException(status_code=404, detail="Record not found")
    if record.source_application != portal:
        raise HTTPException(status_code=404, detail="Record not found")
    uploader = db.get(User, record.uploaded_by) if record.uploaded_by else None
    return {"id": record.id, "source_application": record.source_application, "section": record.section, "name": record.person_name, "application_number": record.application_number, "id_number": record.id_number, "dob": record.dob, "pod": record.pod, "address_1": record.address_1, "address_2": record.address_2, "advocate": record.advocate, "state": record.state, "district": record.district, "payload": record.payload, "uploaded_by": record.uploaded_by, "created_by": uploader.username if uploader else None, "created_at": iso_utc(record.created_at)}
