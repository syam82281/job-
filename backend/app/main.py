import csv, io, json, re
from zipfile import BadZipFile, ZipFile
from contextlib import asynccontextmanager
from datetime import datetime, timezone
from zoneinfo import ZoneInfo
from fastapi import FastAPI, Depends, HTTPException, UploadFile, File, Form, Query, Body
from fastapi.middleware.cors import CORSMiddleware
from starlette.middleware.trustedhost import TrustedHostMiddleware
from sqlalchemy.orm import Session
from sqlalchemy import inspect, or_, text
from openpyxl import load_workbook
from .config import settings
from .database import Base, engine, get_db, SessionLocal
from .models import User, VerificationRecord, UploadBatch, ActivityLog, VtSectionRecord, GSectionRecord, FSectionRecord, FDistrictInputRecord, SECTIONS
from .schemas import LoginRequest, RecordCreate, RecordUpdate, UserCreate, UserOut, TokenOut
from .security import hash_password, verify_password, create_access_token, get_current_user, get_current_portal, require_admin, check_section_access

def iso_utc(value: datetime) -> str:
    if value.tzinfo is None:
        value = value.replace(tzinfo=timezone.utc)
    return value.astimezone(timezone.utc).isoformat().replace("+00:00", "Z")

def normalize_vt_dob(value: str | None) -> tuple[str | None, int | None]:
    if value is None or not value.strip():
        return value, None
    text_value = value.strip()
    if re.fullmatch(r"\d{1,3}", text_value):
        age = int(text_value)
        if age < 1 or age > 120:
            raise HTTPException(status_code=400, detail="Enter an age between 1 and 120, or enter a date of birth")
        today = datetime.now(ZoneInfo("Asia/Kolkata")).date()
        try:
            birth_date = today.replace(year=today.year - age)
        except ValueError:
            birth_date = today.replace(year=today.year - age, day=28)
        return birth_date.isoformat(), age
    if re.fullmatch(r"\d{1,2}/\d{1,2}/\d{2}", text_value):
        day, month, year = map(int, text_value.split("/"))
        year += 2000 if year <= datetime.now(ZoneInfo("Asia/Kolkata")).year % 100 else 1900
        try:
            return datetime(year, month, day).date().isoformat(), None
        except ValueError:
            raise HTTPException(status_code=400, detail="Enter a valid date of birth")
    for date_format in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text_value, date_format).date().isoformat(), None
        except ValueError:
            pass
    raise HTTPException(status_code=400, detail="Enter date of birth as DD/MM/YYYY or enter age in years")

def section_for_sheet(sheet_name: str) -> str | None:
    normalized = re.sub(r"[^a-z0-9]", "", sheet_name.lower())
    return {"g": "G", "vt": "V&T", "f": "F"}.get(normalized)

def rows_from_worksheet(worksheet) -> list[dict]:
    if (worksheet.max_row or 0) > 50001 or (worksheet.max_column or 0) > 200:
        raise HTTPException(status_code=413, detail="Spreadsheet exceeds the 50,000-row or 200-column limit")
    raw = list(worksheet.iter_rows(values_only=True))
    if not raw:
        return []
    headers = [str(value).strip() if value is not None else "" for value in raw[0]]
    return [dict(zip(headers, row)) for row in raw[1:] if any(value is not None for value in row)]

DISTRICT_INPUT_FIELDS = {
    "district": ("district", "districtname", "dist", "distname"),
    "serial_number": ("srno", "serialnumber"),
    "dphq_id_name": ("dphqidname",),
    "police_station": ("policestation",),
    "file_number": ("filenumber",),
    "pv_request_id": ("pvrequestid",),
    "applicant_name": ("applicantname",),
    "gender": ("gender",),
    "date_of_birth": ("dateofbirth", "dob"),
    "place_of_birth": ("placeofbirth", "pob"),
    "spouse_name": ("spousename",),
    "father_name": ("fathersname", "fathername"),
    "pv_initiation_date": ("pvinitiationdate",),
    "pv_request_status": ("pvrequeststatus",),
    "verification_address": ("verificationaddress",),
    "permanent_address": ("permanentaddress",),
    "pv_sequence_no": ("pvsequenceno",),
    "email_id": ("emailid", "email"),
    "phone_no": ("phoneno", "phonenumber", "phone"),
}

def normalized_header(value) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").strip().lower())

def spreadsheet_value(value) -> str:
    if value is None:
        return ""
    if hasattr(value, "isoformat"):
        return value.date().isoformat() if isinstance(value, datetime) else value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()

def district_from_label(label: str) -> str | None:
    value = re.sub(r"\.[^.]+$", "", str(label or "")).strip(" _-.")
    explicit = re.search(r"(?i)\b(?:district|dist)\s*(?:name)?\s*[:\-]\s*(.+)$", value)
    if explicit:
        candidate = explicit.group(1).strip(" _-.,")
        return candidate or None
    prefixed = re.match(r"(?i)^(?:district|dist)\s+(?:input|data|report)(?:\s*[-_:]\s*|\s+)(.+)$", value)
    if prefixed:
        candidate = prefixed.group(1).strip(" _-.,")
        if candidate and not re.search(r"(?i)\b(f[- ]?section|data|input|report|form)\b", candidate):
            return candidate
    suffix = re.match(r"(?i)^(.+?)\s+(?:district|dist)(?:\s+(?:input|data|report))?$", value)
    if suffix:
        return suffix.group(1).strip(" _-.,") or None
    if normalized_header(value) in {"", "sheet1", "sheet", "districtinput", "districtinputdata", "fsection", "inputdata"}:
        return None
    if re.search(r"(?i)\b(sheet|input|data|report|form|section)\b", value):
        return None
    return value if re.fullmatch(r"[A-Za-z][A-Za-z .'-]{1,70}", value) else None

def read_district_input_file(content: bytes, filename: str) -> tuple[dict, list[dict]]:
    raw_rows: list[list] = []
    sheet_name = ""
    if filename.lower().endswith(".xls"):
        try:
            import xlrd
        except ImportError:
            raise HTTPException(status_code=500, detail="Legacy .xls support is unavailable; install the xlrd package")
        try:
            workbook = xlrd.open_workbook(file_contents=content, on_demand=True)
            sheet = workbook.sheet_by_index(0)
            sheet_name = sheet.name
            if sheet.nrows > 50001 or sheet.ncols > 200:
                raise HTTPException(status_code=413, detail="Spreadsheet exceeds the 50,000-row or 200-column limit")
            for row_index in range(sheet.nrows):
                row = []
                for col_index in range(sheet.ncols):
                    cell = sheet.cell(row_index, col_index)
                    value = cell.value
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            value = xlrd.xldate.xldate_as_datetime(value, workbook.datemode)
                        except (ValueError, OverflowError):
                            pass
                    row.append(value)
                raw_rows.append(row)
            workbook.release_resources()
        except HTTPException:
            raise
        except Exception:
            raise HTTPException(status_code=400, detail="Could not read the .xls workbook")
    else:
        try:
            with ZipFile(io.BytesIO(content)) as archive:
                members = archive.infolist()
                if len(members) > 1000 or sum(member.file_size for member in members) > 100 * 1024 * 1024:
                    raise HTTPException(status_code=413, detail="Spreadsheet expands beyond the allowed size")
            workbook = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
            sheet = workbook.active
            sheet_name = sheet.title
            if (sheet.max_row or 0) > 50001 or (sheet.max_column or 0) > 200:
                workbook.close()
                raise HTTPException(status_code=413, detail="Spreadsheet exceeds the 50,000-row or 200-column limit")
            raw_rows = [list(row) for row in sheet.iter_rows(values_only=True)]
            workbook.close()
        except HTTPException:
            raise
        except Exception:
            raise HTTPException(status_code=400, detail="Could not read the .xlsx workbook")

    canonical_names = {alias for aliases in DISTRICT_INPUT_FIELDS.values() for alias in aliases}
    header_index = None
    for index, row in enumerate(raw_rows[:100]):
        normalized = {normalized_header(value) for value in row if value not in (None, "")}
        if "applicantname" in normalized and "pvrequestid" in normalized and len(normalized & canonical_names) >= 8:
            header_index = index
            break
    if header_index is None:
        raise HTTPException(status_code=400, detail="Could not find the District Input header row. Include Applicant Name, PV Request ID, and the report columns.")

    metadata = {"report_title": None, "generated_on": None, "office_name": None, "reporting_period": None, "generated_by": None, "district": None}
    for row in raw_rows[:header_index]:
        line = " ".join(spreadsheet_value(value) for value in row if value not in (None, "")).strip(" ,")
        lower = line.lower()
        for column_index, cell in enumerate(row):
            if normalized_header(cell) in {"district", "districtname", "dist", "distname"}:
                next_value = next((spreadsheet_value(value) for value in row[column_index + 1:] if value not in (None, "")), "")
                if next_value:
                    metadata["district"] = next_value
                    break
        if "police verification" in lower and "report" in lower:
            metadata["report_title"] = line
        elif "generated on" in lower:
            metadata["generated_on"] = re.sub(r"(?i)^.*?generated\s*on\s*:?\s*", "", line).strip()
        elif "reporting period" in lower:
            metadata["reporting_period"] = re.sub(r"(?i)^.*?reporting\s*period\s*:?\s*", "", line).strip()
        elif "generated by" in lower:
            metadata["generated_by"] = re.sub(r"(?i)^.*?generated\s*by\s*:?\s*", "", line).strip()
        elif "dphq" in lower or "sp office" in lower:
            metadata["office_name"] = line
            office_district = re.search(r"(?i)\bSP\s+Office\s*,?\s*([^,()]+)", line)
            if office_district and not metadata["district"]:
                metadata["district"] = office_district.group(1).strip()
    metadata["district"] = metadata["district"] or district_from_label(sheet_name) or district_from_label(filename)

    headers = [spreadsheet_value(value) for value in raw_rows[header_index]]
    rows = []
    for row in raw_rows[header_index + 1:]:
        if not any(value not in (None, "") for value in row):
            continue
        clean = {headers[index]: spreadsheet_value(row[index]) for index in range(min(len(headers), len(row))) if headers[index]}
        lower = {normalized_header(key): value for key, value in clean.items()}
        values = {}
        for field_name, aliases in DISTRICT_INPUT_FIELDS.items():
            values[field_name] = next((lower[alias] for alias in aliases if lower.get(alias)), "")
        if not values["district"]:
            dphq_district = re.search(r"/\s*([^/]+?)\s*$", values.get("dphq_id_name", ""))
            if dphq_district:
                values["district"] = dphq_district.group(1).strip()
        if not values["district"] and metadata["district"]:
            values["district"] = metadata["district"]
        rows.append({**values, "payload": clean, "status": "valid" if values["applicant_name"] else "invalid"})
        if len(rows) > 50000:
            raise HTTPException(status_code=413, detail="Spreadsheet exceeds the 50,000-row limit")
    return metadata, rows

def uploaded_dob(section: str, lower: dict) -> str | None:
    dob = lower.get("dob") or lower.get("dateofbirth") or lower.get("birthdate") or lower.get("dobdateofbirth") or next((value for key, value in lower.items() if "dateofbirth" in key or key.startswith("dob") or "birthdate" in key), None)
    if section != "V&T":
        return str(dob) if dob is not None else None
    age = lower.get("age") or lower.get("ageyears") or lower.get("ageasondate") or next((value for key, value in lower.items() if key.startswith("age")), None)
    source = dob if dob not in (None, "") else age
    if source in (None, ""):
        return None
    try:
        normalized, _ = normalize_vt_dob(str(source))
        return normalized
    except HTTPException:
        return str(source)

def build_upload_preview(rows: list[dict], section: str, sheet_name: str = "") -> list[dict]:
    preview_rows = []
    for row_number, row in enumerate(rows, start=2):
        clean = {str(key).strip(): (value.isoformat() if hasattr(value, "isoformat") else value) for key, value in row.items() if key is not None and str(key).strip()}
        lower = {re.sub(r"[^a-z0-9]", "", key.lower()): value for key, value in clean.items()}
        name = lower.get("name") or lower.get("fullname") or lower.get("personname") or lower.get("applicantname")
        surname = lower.get("surname")
        date_value = uploaded_dob(section, lower) or ""
        age_value = lower.get("age") or lower.get("ageyears") or lower.get("ageasondate") or next((value for key, value in lower.items() if key.startswith("age")), None)
        if section == "V&T" and age_value not in (None, "") and date_value:
            clean["Calculated DOB from Age"] = date_value
        app_number = lower.get("applicationnumber") or lower.get("applicationno") or lower.get("referenceno") or lower.get("referencenumber") or lower.get("idno") or lower.get("referenceidno") or next((value for key, value in lower.items() if key.startswith("referenceidno")), "")
        preview_rows.append({
            "row_number": row_number, "section": section, "sheet_name": sheet_name,
            "name": str(name).strip() if name is not None else "", "surname": str(surname or ""),
            "id_number": lower.get("aadharno") or lower.get("aadhaarno") or lower.get("idnumber") or (lower.get("idno") if section != "V&T" else None) or lower.get("idnum") or lower.get("identitynumber") or "",
            "application_number": app_number or "", "dob": date_value or "",
            "pod": lower.get("pod") or lower.get("pob") or lower.get("placeofbirth") or lower.get("pobplaceofbirth") or (lower.get("place") if section == "F" else "") or "",
            "address_1": lower.get("address1") or lower.get("addressline1") or lower.get("address1present") or (lower.get("presentaddress") if section == "F" else "") or "",
            "address_2": lower.get("address2") or lower.get("addressline2") or lower.get("address2permanent") or (lower.get("permanentaddress") if section == "F" else "") or "",
            "advocate": lower.get("advocate") or lower.get("advocatename") or "",
            "state": lower.get("state") or lower.get("statename") or "",
            "district": lower.get("district") or lower.get("districtname") or (lower.get("psdistrict") if section == "F" else "") or "",
            "parentage": lower.get("parentage") or "",
            "phone_number": lower.get("mobilenumber") or lower.get("phno") or lower.get("phonenumber") or lower.get("phoneno") or lower.get("phone") or "",
            "gender": lower.get("gender") or "", "crime_no_year": lower.get("crimenoyear") or lower.get("crimeno") or "",
            "case_section": lower.get("section") or "", "police_station": lower.get("policestation") or lower.get("ps") or "",
            "remarks": lower.get("remarks") or "", "adverse_info": lower.get("adverseinfo") or "", "section_fields": clean,
            "status": "valid" if name is not None and str(name).strip() else "invalid",
            "message": "Ready to upload" if name is not None and str(name).strip() else "Name is required",
        })
    return preview_rows

def find_upload_update_target(db: Session, portal: str, section: str, row: dict):
    lower = {re.sub(r"[^a-z0-9]", "", str(key).lower()): value for key, value in row.items() if key is not None}
    if section == "V&T":
        record_key = lower.get("idno") or lower.get("applicationnumber") or lower.get("applicationno") or lower.get("referenceno")
    elif section == "F":
        record_key = lower.get("referenceno") or lower.get("referencenumber") or lower.get("applicationnumber") or lower.get("applicationno") or lower.get("idno")
    else:
        record_key = lower.get("idnumber") or lower.get("identitynumber") or lower.get("idno")
    given_name = lower.get("name") or lower.get("fullname") or lower.get("personname") or lower.get("applicantname")
    surname = lower.get("surname")
    incoming_names = {" ".join(str(value).split()).casefold() for value in (given_name, f"{surname or ''} {given_name or ''}") if value and str(value).strip()}
    if not record_key or not incoming_names:
        return None, "ID and name are required to match an existing record"
    query = db.query(VerificationRecord).filter(
        VerificationRecord.source_application == portal,
        VerificationRecord.section == section,
        VerificationRecord.is_deleted.is_(False),
    )
    if section == "G":
        candidates = query.filter(VerificationRecord.id_number == str(record_key).strip()).all()
    else:
        candidates = query.filter(VerificationRecord.application_number == str(record_key).strip()).all()
    matching = []
    for record in candidates:
        payload = record.payload or {}
        stored_given = str(payload.get("Name") or payload.get("name") or "").strip()
        stored_surname = str(payload.get("Surname") or payload.get("surname") or "").strip()
        stored_names = {" ".join(value.split()).casefold() for value in (record.person_name or "", stored_given, f"{stored_surname} {stored_given}") if value and value.strip()}
        if incoming_names & stored_names:
            matching.append(record)
    if len(matching) == 1:
        return matching[0], None
    if not matching:
        return None, "No existing record matches both this ID and name"
    return None, "More than one record matches this ID and name"

def upload_update_values(section: str, lower: dict) -> dict:
    def value(*keys):
        for key in keys:
            candidate = lower.get(re.sub(r"[^a-z0-9]", "", key.lower()))
            if candidate is not None and str(candidate).strip():
                return str(candidate).strip()
        return None
    updates = {}
    aliases = {
        "name": ("name", "fullname", "personname", "applicantname"), "surname": ("surname",),
        "parentage": ("parentage",), "gender": ("gender",), "phone_number": ("phno", "phonenumber", "phoneno", "phone", "mobilenumber"),
        "state": ("state", "statename"), "district": ("district", "districtname", "psdistrict"),
        "remarks": ("remarks",), "adverse_info": ("adverseinfo",),
        "address_1": ("address1", "addressline1", "address1present", "presentaddress"),
        "address_2": ("address2", "addressline2", "address2permanent", "permanentaddress"),
        "advocate": ("advocate", "advocatename"),
    }
    for field, keys in aliases.items():
        if (found := value(*keys)) is not None:
            updates[field] = found
    if (found := value("dob", "dateofbirth", "birthdate", "dobdateofbirth")) is not None or section == "V&T":
        normalized = uploaded_dob(section, lower)
        if normalized:
            updates["dob"] = normalized
    if section == "G":
        for field, keys in {"id_number": ("idnumber", "identitynumber", "idno"), "application_number": ("applicationnumber", "applicationno"), "pod": ("pod", "pob", "placeofbirth")}.items():
            if (found := value(*keys)) is not None: updates[field] = found
    elif section == "V&T":
        for field, keys in {"application_number": ("idno", "applicationnumber", "applicationno"), "id_number": ("aadhaarno", "aadharno", "idnumber"), "pod": ("pob", "placeofbirth", "pod"), "nationality": ("nationality",)}.items():
            if (found := value(*keys)) is not None: updates[field] = found
    else:
        for field, keys in {
            "reference_no": ("referenceno", "referencenumber", "applicationnumber"), "f_section": ("section", "sectiondefault"),
            "alias": ("alias",), "father_name": ("fathername",), "mother_name": ("mothername",),
            "cr_no": ("crno",), "place": ("place",), "height": ("height",), "complexion": ("complexion",),
            "education": ("education", "educationqualification"), "nationality": ("nationality",), "caste": ("caste",),
            "occupation": ("occupation",), "present_address": ("presentaddress",), "permanent_address": ("permanentaddress",),
            "ps1": ("ps1",), "ps2": ("ps2",), "passport_no": ("passportno",), "expiry_date": ("expirydate",),
            "affiliation_1": ("affiliation1", "affiliations"), "associates": ("associates",),
            "adverse_information": ("adverseinformation",), "ps_district": ("psdistrict",),
        }.items():
            if (found := value(*keys)) is not None: updates[field] = found
        if (found := value("passportstatus")) is not None:
            updates["section_fields"] = {"passport_type": found}
        if (found := value("dateofbirth", "dob")) is not None: updates["dob"] = found
        if (found := value("place", "pod")) is not None: updates["pod"] = found
        if (found := value("presentaddress", "address1")) is not None: updates["address_1"] = found
        if (found := value("permanentaddress", "address2")) is not None: updates["address_2"] = found
    return updates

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
            aadhaar_number=record.id_number or value("aadharno", "aadhaarno", "idnumber"),
            nationality=value("nationality"),
            address_1=record.address_1 or value("address1present", "address1"),
            address_2=record.address_2 or value("address2permanent", "address2"),
            adverse_info=value("adverseinfo"),
            remarks=value("remarks"),
            extra_fields=payload,
        ))
    elif record.section == "G":
        db.merge(GSectionRecord(
            record_id=record.id, section=value("section", fallback="G"),
            seat=value("seat"),
            reference_id_no=record.application_number or value("referenceidno", "referenceno", "idno", fallback=record.id_number),
            surname=value("surname"), name=value("name", fallback=record.person_name),
            alias=value("alias"), parentage=value("parentage"), gender=value("gender"),
            dob=value("dob", "dateofbirth", fallback=record.dob),
            place_of_birth=value("placeofbirth", "pob", fallback=record.pod),
            height=value("height"), complexion=value("complexion"),
            education_qualification=value("educationqualification", "education"),
            nationality=value("nationality"), caste=value("caste"), occupation=value("occupation"),
            spouse_details=value("spousedetails", "spouse"),
            aadhaar_number=record.id_number or value("aadhaarnumber", "aadhaarno", "aadharno"),
            other_identity_details=value("otheridentitydetails", "anyotheridentitiesdetails", "otheridentities"),
            present_address_with_ps=value("presentaddresswithps", "presentaddress", "address1", fallback=record.address_1),
            permanent_address_with_ps=value("permanentaddresswithps", "permanentaddress", "address2", fallback=record.address_2),
            passport_no=value("passportno"), expiry_date=value("expirydate"),
            adverse_info_cr_no=value("adverseinfocrno", "adverseinfo", "crno"),
            affiliations=value("affiliations", "affiliation"), associates=value("associates"),
            known_agents_sympathisers=value("knownagentssympathisers", "knownagents", "sympathisers"),
            nsa=value("nsa"), references=value("references", "reference"),
            previous_detention=value("previousdetention", "detailsofpreviousdetention"),
            rowdy_sheet_opened=value("rowdysheetopened", "rowdysheetopenedifany"),
            remarks=value("remarks"),
        ))
    elif record.section == "F":
        db.merge(FSectionRecord(
            record_id=record.id, name=value("name", fallback=record.person_name),
            aadhaar_number=record.id_number or value("aadhaarno", "aadharno", "idnumber"),
            reference_no=record.application_number or value("referenceno", "referencenumber"),
            surname=value("surname"), alias=value("alias"), gender=value("gender"),
            dob=value("dateofbirth", "dob", fallback=record.dob),
            parentage=value("parentage"),
            education=value("education"), nationality=value("nationality"),
            present_address=value("presentaddress", "address1", fallback=record.address_1),
            permanent_address=value("permanentaddress", "address2", fallback=record.address_2),
            phone_number=value("phonenumber", "phoneno", "phno", "phone"),
            passport_type=value("passportstatus", "passporttype"),
            passport_no=value("passportno"),
            expiry_date=value("expirydate"),
            loc_rcn_bcn_details=value("locrcnbcndetails", "locrcnbcnissuedwithdetails"),
            adverse_information=value("adverseinformation", "adverseinfo"),
            remarks=value("remarks"),
        ))


@asynccontextmanager
async def lifespan(app: FastAPI):
    settings.validate_security()
    Base.metadata.create_all(bind=engine)
    district_input_columns = {column["name"] for column in inspect(engine).get_columns("f_district_input_records")}
    if "district" not in district_input_columns:
        with engine.begin() as connection:
            connection.execute(text("ALTER TABLE f_district_input_records ADD COLUMN district VARCHAR(120) NULL"))
        district_input_columns.add("district")
    for column, column_type in {
        "deletion_request_status": "VARCHAR(20) NULL",
        "deletion_reason": "TEXT NULL",
        "deletion_requested_by": "INTEGER NULL",
        "adverse_status": "VARCHAR(30) NULL",
        "adverse_crime_number": "VARCHAR(160) NULL",
        "adverse_police_station": "VARCHAR(250) NULL",
        "adverse_sections": "TEXT NULL",
        "adverse_details": "TEXT NULL",
    }.items():
        if column not in district_input_columns:
            with engine.begin() as connection:
                connection.execute(text(f"ALTER TABLE f_district_input_records ADD COLUMN `{column}` {column_type}"))
            district_input_columns.add(column)
    record_columns = {
        "id_number": "VARCHAR(120)",
        "dob": "VARCHAR(40)",
        "pod": "VARCHAR(120)",
        "address_1": "TEXT",
        "address_2": "TEXT",
        "advocate": "VARCHAR(250)",
        "is_deleted": "BOOLEAN NOT NULL DEFAULT FALSE",
        "deletion_reason": "TEXT",
        "deletion_request_status": "VARCHAR(20)",
        "deletion_requested_by": "INTEGER",
    }
    existing_record_columns = {column["name"] for column in inspect(engine).get_columns("verification_records")}
    for column, column_type in record_columns.items():
        if column not in existing_record_columns:
            with engine.begin() as connection:
                connection.execute(text(f"ALTER TABLE verification_records ADD COLUMN {column} {column_type}"))
            existing_record_columns.add(column)
    g_record_columns = {
        "section": "VARCHAR(40) NOT NULL DEFAULT 'G'", "seat": "VARCHAR(120) NULL",
        "reference_id_no": "VARCHAR(120) NULL", "surname": "VARCHAR(250) NULL",
        "alias": "TEXT NULL", "parentage": "TEXT NULL", "gender": "VARCHAR(40) NULL",
        "place_of_birth": "VARCHAR(250) NULL", "height": "VARCHAR(80) NULL",
        "complexion": "VARCHAR(120) NULL", "education_qualification": "VARCHAR(250) NULL",
        "nationality": "VARCHAR(120) NULL", "caste": "VARCHAR(120) NULL",
        "occupation": "VARCHAR(250) NULL", "spouse_details": "TEXT NULL",
        "aadhaar_number": "VARCHAR(120) NULL", "other_identity_details": "TEXT NULL",
        "present_address_with_ps": "TEXT NULL", "permanent_address_with_ps": "TEXT NULL",
        "passport_no": "VARCHAR(120) NULL", "expiry_date": "VARCHAR(40) NULL",
        "adverse_info_cr_no": "TEXT NULL", "affiliations": "TEXT NULL",
        "associates": "TEXT NULL", "known_agents_sympathisers": "TEXT NULL",
        "nsa": "TEXT NULL", "references": "TEXT NULL", "previous_detention": "TEXT NULL",
        "rowdy_sheet_opened": "TEXT NULL", "remarks": "TEXT NULL",
    }
    existing_g_columns = {column["name"] for column in inspect(engine).get_columns("g_section_records")}
    for column, column_type in g_record_columns.items():
        if column not in existing_g_columns:
            with engine.begin() as connection:
                connection.execute(text(f"ALTER TABLE g_section_records ADD COLUMN `{column}` {column_type}"))
    for column in {"id_number", "application_number", "pod", "address_1", "address_2", "advocate", "state", "district", "extra_fields"} & existing_g_columns:
        with engine.begin() as connection:
            connection.execute(text(f"ALTER TABLE g_section_records DROP COLUMN `{column}`"))
    vt_record_columns = {column["name"] for column in inspect(engine).get_columns("vt_section_records")}
    for old_name, new_name, column_type in (
        ("aadhaar_no", "aadhaar_number", "VARCHAR(120) NULL"),
        ("case_section", "section_number", "VARCHAR(160) NULL"),
    ):
        if old_name in vt_record_columns and new_name not in vt_record_columns:
            with engine.begin() as connection:
                connection.execute(text(f"ALTER TABLE vt_section_records CHANGE COLUMN `{old_name}` `{new_name}` {column_type}"))
            vt_record_columns.remove(old_name)
            vt_record_columns.add(new_name)
        elif old_name in vt_record_columns and new_name in vt_record_columns:
            with engine.begin() as connection:
                connection.execute(text(f"UPDATE vt_section_records SET `{new_name}` = COALESCE(`{new_name}`, `{old_name}`)"))
                connection.execute(text(f"ALTER TABLE vt_section_records DROP COLUMN `{old_name}`"))
            vt_record_columns.remove(old_name)
    if "nationality" not in vt_record_columns:
        with engine.begin() as connection:
            connection.execute(text("ALTER TABLE vt_section_records ADD COLUMN nationality VARCHAR(120) NULL"))
    for column in ("crime_no_year", "police_station", "section_number", "case_section"):
        if column in vt_record_columns:
            with engine.begin() as connection:
                connection.execute(text(f"ALTER TABLE vt_section_records DROP COLUMN `{column}`"))
    f_record_columns = {
        "name": "VARCHAR(250)", "aadhaar_number": "VARCHAR(120)", "reference_no": "VARCHAR(120)",
        "surname": "VARCHAR(250)", "alias": "TEXT", "gender": "VARCHAR(40)",
        "dob": "VARCHAR(40)", "parentage": "TEXT", "education": "VARCHAR(250)",
        "nationality": "VARCHAR(120)", "present_address": "TEXT", "permanent_address": "TEXT",
        "phone_number": "VARCHAR(80)", "passport_type": "VARCHAR(40)",
        "passport_no": "VARCHAR(120)", "expiry_date": "VARCHAR(40)",
        "loc_rcn_bcn_details": "TEXT", "adverse_information": "TEXT", "remarks": "TEXT",
    }
    existing_f_columns = {column["name"] for column in inspect(engine).get_columns("f_section_records")}
    if "id_number" in existing_f_columns and "aadhaar_number" not in existing_f_columns:
        with engine.begin() as connection:
            connection.execute(text("ALTER TABLE f_section_records CHANGE COLUMN id_number aadhaar_number VARCHAR(120) NULL"))
        existing_f_columns.remove("id_number")
        existing_f_columns.add("aadhaar_number")
    for column, column_type in f_record_columns.items():
        if column not in existing_f_columns:
            with engine.begin() as connection:
                connection.execute(text(f"ALTER TABLE f_section_records ADD COLUMN {column} {column_type}"))
    if "id_number" in existing_f_columns and "aadhaar_number" in existing_f_columns:
        with engine.begin() as connection:
            connection.execute(text("UPDATE f_section_records SET aadhaar_number = COALESCE(aadhaar_number, id_number)"))
    allowed_f_columns = set(f_record_columns) | {"record_id"}
    for column in existing_f_columns - allowed_f_columns:
        with engine.begin() as connection:
            connection.execute(text(f"ALTER TABLE f_section_records DROP COLUMN `{column}`"))
    with engine.begin() as connection:
        connection.execute(text("UPDATE verification_records SET source_application = 'intelligence_index_search' WHERE source_application IN ('job_verification', 'passport_verification')"))
        connection.execute(text("UPDATE upload_batches SET source_application = 'intelligence_index_search' WHERE source_application IN ('job_verification', 'passport_verification')"))
    db = SessionLocal()
    try:
        for district_row in db.query(FDistrictInputRecord).filter(FDistrictInputRecord.district.is_(None)).yield_per(500):
            row_payload = district_row.payload or {}
            district_row.district = next((spreadsheet_value(value) for key, value in row_payload.items()
                if normalized_header(key) in {"district", "districtname"} and value not in (None, "")), None)
        for existing_record in db.query(VerificationRecord).yield_per(500):
            sync_section_record(db, existing_record)
        db.commit()
        admin = db.query(User).filter(User.username == settings.admin_username).first()
        if not admin:
            if len(settings.admin_password) < 16:
                raise RuntimeError("Set a unique ADMIN_PASSWORD of at least 16 characters before first startup")
            db.add(User(username=settings.admin_username, password_hash=hash_password(settings.admin_password), role="admin", section=None))
            db.commit()
        elif not settings.is_production and any(value.lower() in {"admin@123", "change_me", "change_root_me", "change_this_database_password", "change_this_root_password"} for value in (settings.admin_password, settings.mysql_password, settings.mysql_root_password)):
            print("WARNING: Replace the known administrator/database sample passwords before production use.")
    finally:
        db.close()
    yield

app = FastAPI(title="Verification Management API", version="1.0.0", lifespan=lifespan,
              docs_url=None if settings.is_production else "/docs",
              redoc_url=None if settings.is_production else "/redoc",
              openapi_url=None if settings.is_production else "/openapi.json")
app.add_middleware(TrustedHostMiddleware, allowed_hosts=settings.trusted_host_list)
app.add_middleware(CORSMiddleware, allow_origins=settings.origins, allow_credentials=False,
                   allow_methods=["GET", "POST", "PATCH", "DELETE", "OPTIONS"],
                   allow_headers=["Authorization", "Content-Type"])

@app.middleware("http")
async def prevent_sensitive_api_caching(request, call_next):
    response = await call_next(request)
    if request.url.path.startswith("/api/"):
        response.headers["Cache-Control"] = "no-store"
        response.headers["Pragma"] = "no-cache"
    return response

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
    if len(new_password) != 5:
        raise HTTPException(status_code=400, detail="New password must be exactly 5 characters")
    if len(new_password.encode("utf-8")) > 72:
        raise HTTPException(status_code=400, detail="New password must not exceed 72 UTF-8 bytes")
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

@app.get("/api/admin/deleted-records")
def list_deleted_records(db: Session = Depends(get_db), admin: User = Depends(require_admin), portal: str = Depends(get_current_portal)):
    records = db.query(VerificationRecord).filter(VerificationRecord.source_application == portal, VerificationRecord.is_deleted.is_(True)).order_by(VerificationRecord.id.desc()).all()
    def external_number(record):
        payload = record.payload or {}
        normalized = {re.sub(r"[^a-z0-9]", "", str(k).lower()): v for k, v in payload.items()}
        return record.application_number or record.id_number or next((str(normalized[k]) for k in ("htno", "idno", "referenceno", "referencenumber") if normalized.get(k)), "")
    return [{"id": r.id, "section": r.section, "name": r.person_name or (r.payload or {}).get("name") or "", "user_number": external_number(r), "deletion_reason": r.deletion_reason or ""} for r in records]

@app.post("/api/admin/deleted-records/{record_id}/restore")
def restore_deleted_record(record_id: int, db: Session = Depends(get_db), admin: User = Depends(require_admin), portal: str = Depends(get_current_portal)):
    record = db.get(VerificationRecord, record_id)
    if not record or record.source_application != portal or not record.is_deleted:
        raise HTTPException(status_code=404, detail="Deleted record not found")
    record.is_deleted = False
    record.deletion_reason = None
    record.deletion_request_status = None
    record.deletion_requested_by = None
    db.commit()
    log_activity(db, admin, "record_restored", f"record={record.id}; source={record.source_application}; section={record.section}")
    return {"id": record.id, "message": "Record restored"}

@app.get("/api/admin/deletion-requests")
def list_deletion_requests(db: Session = Depends(get_db), admin: User = Depends(require_admin), portal: str = Depends(get_current_portal)):
    records = db.query(VerificationRecord).filter(VerificationRecord.source_application == portal, VerificationRecord.is_deleted.is_(False), VerificationRecord.deletion_request_status == "pending").order_by(VerificationRecord.id.desc()).all()
    return [{"id": r.id, "section": r.section, "name": r.person_name or (r.payload or {}).get("name") or "", "user_number": r.application_number or r.id_number or "", "reason": r.deletion_reason or "", "requested_by": r.deletion_requested_by} for r in records]

@app.post("/api/records/{record_id}/deletion-request")
def request_record_deletion(record_id: int, reason: str = Query(..., min_length=3, max_length=1000), db: Session = Depends(get_db), user: User = Depends(get_current_user), portal: str = Depends(get_current_portal)):
    record = db.get(VerificationRecord, record_id)
    if not record or record.is_deleted or record.source_application != portal:
        raise HTTPException(status_code=404, detail="Record not found")
    if user.role == "admin":
        raise HTTPException(status_code=400, detail="Admins can delete records directly")
    if user.section != record.section:
        raise HTTPException(status_code=404, detail="Record not found")
    if record.deletion_request_status == "pending":
        raise HTTPException(status_code=409, detail="A deletion request is already pending")
    record.deletion_reason = reason.strip()
    record.deletion_request_status = "pending"
    record.deletion_requested_by = user.id
    db.commit()
    log_activity(db, user, "record_deletion_requested", f"record={record.id}; reason={record.deletion_reason}")
    return {"id": record.id, "message": "Deletion request sent to an administrator"}

@app.post("/api/admin/deletion-requests/{record_id}/{decision}")
def decide_deletion_request(record_id: int, decision: str, db: Session = Depends(get_db), admin: User = Depends(require_admin), portal: str = Depends(get_current_portal)):
    if decision not in ("approve", "reject"):
        raise HTTPException(status_code=400, detail="Decision must be approve or reject")
    record = db.get(VerificationRecord, record_id)
    if not record or record.source_application != portal or record.is_deleted or record.deletion_request_status != "pending":
        raise HTTPException(status_code=404, detail="Pending deletion request not found")
    if decision == "approve":
        record.is_deleted = True
        record.deletion_request_status = "approved"
        log_activity(db, admin, "record_deletion_approved", f"record={record.id}; reason={record.deletion_reason}")
    else:
        record.deletion_request_status = "rejected"
        log_activity(db, admin, "record_deletion_rejected", f"record={record.id}; reason={record.deletion_reason}")
    db.commit()
    return {"id": record.id, "message": "Deletion request approved" if decision == "approve" else "Deletion request rejected"}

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

@app.get("/api/admin/deletion-activity")
def admin_deletion_activity(
    limit: int = Query(200, ge=1, le=500), db: Session = Depends(get_db),
    admin: User = Depends(require_admin),
):
    rows = db.query(ActivityLog, User.username).outerjoin(User, ActivityLog.user_id == User.id).filter(or_(
        ActivityLog.action.ilike("%delet%"), ActivityLog.action.ilike("%restor%"),
    )).order_by(ActivityLog.created_at.desc(), ActivityLog.id.desc()).limit(limit).all()
    return [{"id": row.id, "user_id": row.user_id, "username": username, "action": row.action,
             "detail": row.detail, "created_at": iso_utc(row.created_at)} for row, username in rows]

def check_f_district_access(user: User, portal: str):
    if portal != "intelligence_index_search":
        raise HTTPException(status_code=403, detail="This login is limited to the selected verification workspace")
    if user.role != "section_user" or user.section != "F":
        raise HTTPException(status_code=403, detail="District Input is available only to F section users")

@app.get("/api/admin/f-district-input/deletion-requests")
def list_f_district_input_deletion_requests(
    db: Session = Depends(get_db), admin: User = Depends(require_admin),
    portal: str = Depends(get_current_portal),
):
    if portal != "intelligence_index_search":
        raise HTTPException(status_code=403, detail="This login is limited to the selected verification workspace")
    records = db.query(FDistrictInputRecord).filter(
        FDistrictInputRecord.deletion_request_status == "pending"
    ).order_by(FDistrictInputRecord.id.desc()).all()
    return [{
        "id": row.id, "district": row.district, "applicant_name": row.applicant_name,
        "pv_request_id": row.pv_request_id, "file_number": row.file_number,
        "requested_by": row.deletion_requested_by, "reason": row.deletion_reason,
    } for row in records]

@app.post("/api/admin/f-district-input/deletion-requests/{record_id}/{decision}")
def decide_f_district_input_deletion(
    record_id: int, decision: str, db: Session = Depends(get_db),
    admin: User = Depends(require_admin), portal: str = Depends(get_current_portal),
):
    if portal != "intelligence_index_search":
        raise HTTPException(status_code=403, detail="This login is limited to the selected verification workspace")
    if decision not in {"approve", "reject"}:
        raise HTTPException(status_code=400, detail="Decision must be approve or reject")
    record = db.query(FDistrictInputRecord).filter(
        FDistrictInputRecord.id == record_id,
        FDistrictInputRecord.deletion_request_status == "pending",
    ).first()
    if not record:
        raise HTTPException(status_code=404, detail="Pending District Input deletion request not found")
    if decision == "approve":
        db.delete(record)
        log_activity(db, admin, "f_district_input_deletion_approved", f"record_id={record_id}; reason={record.deletion_reason or ''}")
        return {"id": record_id, "message": "District Input deletion approved"}
    record.deletion_request_status = "rejected"
    db.commit()
    log_activity(db, admin, "f_district_input_deletion_rejected", f"record_id={record_id}")
    return {"id": record_id, "message": "District Input deletion rejected"}

@app.get("/api/f-district-input/records")
def f_district_input_records(
    limit: int = Query(50, ge=1, le=200), offset: int = Query(0, ge=0),
    search: str | None = Query(None, max_length=200),
    district: str | None = Query(None, max_length=120),
    db: Session = Depends(get_db), user: User = Depends(get_current_user),
    portal: str = Depends(get_current_portal),
):
    check_f_district_access(user, portal)
    query = db.query(FDistrictInputRecord)
    if search and search.strip():
        pattern = f"%{search.strip()}%"
        query = query.filter(or_(
            FDistrictInputRecord.district.ilike(pattern), FDistrictInputRecord.applicant_name.ilike(pattern),
            FDistrictInputRecord.police_station.ilike(pattern), FDistrictInputRecord.file_number.ilike(pattern),
            FDistrictInputRecord.pv_request_id.ilike(pattern), FDistrictInputRecord.adverse_status.ilike(pattern),
            FDistrictInputRecord.adverse_crime_number.ilike(pattern), FDistrictInputRecord.adverse_police_station.ilike(pattern),
            FDistrictInputRecord.adverse_sections.ilike(pattern), FDistrictInputRecord.adverse_details.ilike(pattern),
        ))
    if district:
        if district == "__unassigned__":
            query = query.filter(or_(FDistrictInputRecord.district.is_(None), FDistrictInputRecord.district == ""))
        else:
            query = query.filter(FDistrictInputRecord.district == district)
    total = query.count()
    rows = query.order_by(FDistrictInputRecord.created_at.desc(), FDistrictInputRecord.id.desc()).offset(offset).limit(limit).all()
    districts = [row[0] for row in db.query(FDistrictInputRecord.district).filter(
        FDistrictInputRecord.district.is_not(None), FDistrictInputRecord.district != ""
    ).distinct().order_by(FDistrictInputRecord.district).all()]
    return {"total": total, "districts": districts, "items": [{
        "id": row.id, "source_filename": row.source_filename, "report_title": row.report_title,
        "generated_on": row.generated_on, "office_name": row.office_name,
        "reporting_period": row.reporting_period, "generated_by": row.generated_by,
        "district": row.district, "serial_number": row.serial_number, "dphq_id_name": row.dphq_id_name,
        "police_station": row.police_station, "file_number": row.file_number,
        "pv_request_id": row.pv_request_id, "applicant_name": row.applicant_name,
        "gender": row.gender, "date_of_birth": row.date_of_birth,
        "place_of_birth": row.place_of_birth, "spouse_name": row.spouse_name,
        "father_name": row.father_name, "pv_initiation_date": row.pv_initiation_date,
        "pv_request_status": row.pv_request_status, "verification_address": row.verification_address,
        "permanent_address": row.permanent_address, "pv_sequence_no": row.pv_sequence_no,
        "email_id": row.email_id, "phone_no": row.phone_no, "adverse_status": row.adverse_status,
        "adverse_crime_number": row.adverse_crime_number, "adverse_police_station": row.adverse_police_station,
        "adverse_sections": row.adverse_sections, "adverse_details": row.adverse_details, "payload": row.payload,
        "deletion_request_status": row.deletion_request_status,
        "created_at": iso_utc(row.created_at),
    } for row in rows]}

@app.put("/api/f-district-input/records/{record_id}")
def update_f_district_input_record(
    record_id: int, updates: dict = Body(...),
    db: Session = Depends(get_db), user: User = Depends(get_current_user),
    portal: str = Depends(get_current_portal),
):
    check_f_district_access(user, portal)
    record = db.query(FDistrictInputRecord).filter(FDistrictInputRecord.id == record_id).first()
    if not record:
        raise HTTPException(status_code=404, detail="District Input record not found")
    allowed = set(DISTRICT_INPUT_FIELDS) | {
        "adverse_status", "adverse_crime_number", "adverse_police_station", "adverse_sections", "adverse_details",
    }
    if updates.get("adverse_status") not in (None, "", "Not reviewed", "Adverse", "Nothing Adverse"):
        raise HTTPException(status_code=400, detail="Adverse status must be Adverse or Nothing Adverse")
    max_lengths = {
        "district": 120, "serial_number": 80, "dphq_id_name": 250, "police_station": 250,
        "file_number": 160, "pv_request_id": 160, "applicant_name": 250, "gender": 40,
        "date_of_birth": 40, "place_of_birth": 250, "spouse_name": 250, "father_name": 250,
        "pv_initiation_date": 40, "pv_request_status": 120, "pv_sequence_no": 160,
        "email_id": 320, "phone_no": 80,
        "adverse_status": 30, "adverse_crime_number": 160, "adverse_police_station": 250,
    }
    for field, value in updates.items():
        if field not in allowed:
            continue
        cleaned = str(value).strip() if value is not None else ""
        if cleaned and len(cleaned) > max_lengths.get(field, 20000):
            raise HTTPException(status_code=400, detail=f"{field.replace('_', ' ').title()} is too long")
        setattr(record, field, cleaned or None)
    if not record.applicant_name:
        raise HTTPException(status_code=400, detail="Applicant Name is required")
    if record.district and len(record.district) > 120:
        raise HTTPException(status_code=400, detail="District name must be 120 characters or fewer")
    record.payload = {**(record.payload or {}), **{key: getattr(record, key) for key in allowed if key in updates}}
    db.commit()
    log_activity(db, user, "f_district_input_record_updated", f"record_id={record.id}")
    return {"id": record.id, "message": "District Input record updated"}

@app.delete("/api/f-district-input/records/{record_id}")
def delete_f_district_input_record(
    record_id: int, reason: str | None = Query(None, max_length=1000), db: Session = Depends(get_db),
    user: User = Depends(get_current_user), portal: str = Depends(get_current_portal),
):
    check_f_district_access(user, portal)
    record = db.query(FDistrictInputRecord).filter(FDistrictInputRecord.id == record_id).first()
    if not record:
        raise HTTPException(status_code=404, detail="District Input record not found")
    if user.role == "admin":
        db.delete(record)
        log_activity(db, user, "f_district_input_record_deleted", f"record_id={record_id}; reason={reason or ''}")
        return {"id": record_id, "status": "deleted", "message": "District Input record deleted"}
    if record.deletion_request_status == "pending":
        raise HTTPException(status_code=409, detail="A deletion request is already pending for this record")
    record.deletion_request_status = "pending"
    record.deletion_requested_by = user.id
    record.deletion_reason = reason.strip() if reason and reason.strip() else f"Deletion requested by {user.username}"
    db.commit()
    log_activity(db, user, "f_district_input_deletion_requested", f"record_id={record_id}; reason={record.deletion_reason}")
    return {"id": record_id, "status": "pending", "message": "Deletion request sent to an administrator"}

@app.post("/api/f-district-input/upload")
async def upload_f_district_input(
    file: UploadFile = File(...), preview_only: bool = Form(True),
    district: str | None = Form(None),
    db: Session = Depends(get_db), user: User = Depends(get_current_user),
    portal: str = Depends(get_current_portal),
):
    check_f_district_access(user, portal)
    filename = (file.filename or "district-input").replace("\\", "/").rsplit("/", 1)[-1][:255]
    if not filename.lower().endswith((".xls", ".xlsx")):
        raise HTTPException(status_code=400, detail="Choose the District Input .xls or .xlsx workbook")
    max_upload_bytes = settings.max_upload_mb * 1024 * 1024
    content_buffer = bytearray()
    while chunk := await file.read(1024 * 1024):
        if len(content_buffer) + len(chunk) > max_upload_bytes:
            raise HTTPException(status_code=413, detail=f"File exceeds {settings.max_upload_mb} MB limit")
        content_buffer.extend(chunk)
    await file.close()
    metadata, parsed_rows = read_district_input_file(bytes(content_buffer), filename)
    valid_rows = [row for row in parsed_rows if row["status"] == "valid"]
    if preview_only:
        districts = sorted({row["district"].strip() for row in parsed_rows if row.get("district", "").strip()})
        if any(not row.get("district", "").strip() for row in parsed_rows):
            districts.append("__unassigned__")
        return {
            "preview": True, "filename": filename, "total_rows": len(parsed_rows),
            "valid_rows": len(valid_rows), "failed_rows": len(parsed_rows) - len(valid_rows),
            "table": "f_district_input_records", "metadata": metadata,
            "districts": districts,
            "columns": list(DISTRICT_INPUT_FIELDS.keys()),
            "rows": [{key: row[key] for key in DISTRICT_INPUT_FIELDS} | {"status": row["status"]} for row in parsed_rows[:100]],
        }
    district_rows = valid_rows
    if district:
        district_rows = [row for row in valid_rows if (
            (not row.get("district", "").strip() and district == "__unassigned__")
            or row.get("district", "").strip() == district
        )]
    records = []
    for row in district_rows:
        values = {field: row[field] or None for field in DISTRICT_INPUT_FIELDS}
        values["applicant_name"] = row["applicant_name"].strip()
        records.append(FDistrictInputRecord(
            source_filename=filename, report_title=metadata["report_title"],
            generated_on=metadata["generated_on"], office_name=metadata["office_name"],
            reporting_period=metadata["reporting_period"], generated_by=metadata["generated_by"],
            payload=row["payload"], uploaded_by=user.id, **values,
        ))
    if records:
        db.add_all(records)
        db.commit()
    log_activity(db, user, "f_district_input_uploaded", f"file={filename}; rows={len(records)}")
    return {
        "preview": False, "filename": filename, "table": "f_district_input_records",
        "total_rows": len(parsed_rows), "successful_rows": len(records),
        "failed_rows": len(parsed_rows) - len(records), "district": district,
    }

@app.post("/api/uploads")
async def upload_data(
    section: str = Form(...),
    source_application: str = Form(...),
    preview_only: bool = Form(False),
    preview_all_sheets: bool = Form(False),
    upload_mode: str = Form("add"),
    sheet_name: str | None = Form(None),
    overrides: str = Form("{}"),
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
    user: User = Depends(get_current_user),
    portal: str = Depends(get_current_portal)
):
    check_section_access(user, section)
    if upload_mode not in ("add", "update"):
        raise HTTPException(status_code=400, detail="Upload mode must be add or update")
    if source_application != "intelligence_index_search":
        raise HTTPException(status_code=400, detail="Invalid source application")
    if source_application != portal:
        raise HTTPException(status_code=403, detail="This login is limited to the selected verification workspace")
    max_upload_bytes = settings.max_upload_mb * 1024 * 1024
    content_buffer = bytearray()
    while chunk := await file.read(1024 * 1024):
        if len(content_buffer) + len(chunk) > max_upload_bytes:
            raise HTTPException(status_code=413, detail=f"File exceeds {settings.max_upload_mb} MB limit")
        content_buffer.extend(chunk)
    await file.close()
    content = bytes(content_buffer)
    filename = (file.filename or "upload").replace("\\", "/").rsplit("/", 1)[-1][:255]
    rows_by_section: dict[str, tuple[str, list[dict]]] = {}
    try:
        if filename.lower().endswith(".csv"):
            text = content.decode("utf-8-sig")
            reader = csv.DictReader(io.StringIO(text))
            if len(reader.fieldnames or []) > 200:
                raise HTTPException(status_code=413, detail="CSV exceeds the 200-column limit")
            rows = []
            for row in reader:
                if len(rows) >= 50000:
                    raise HTTPException(status_code=413, detail="CSV exceeds the 50,000-row limit")
                rows.append(row)
        elif filename.lower().endswith(".xlsx"):
            with ZipFile(io.BytesIO(content)) as archive:
                members = archive.infolist()
                if len(members) > 1000 or sum(member.file_size for member in members) > 100 * 1024 * 1024:
                    raise HTTPException(status_code=413, detail="Spreadsheet expands beyond the allowed size")
            wb = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
            if preview_all_sheets and preview_only:
                for ws in wb.worksheets:
                    sheet_section = section_for_sheet(ws.title)
                    if sheet_section:
                        rows_by_section[sheet_section] = (ws.title, rows_from_worksheet(ws))
                rows = [] if rows_by_section else rows_from_worksheet(wb.active)
            else:
                if sheet_name:
                    if sheet_name not in wb.sheetnames or section_for_sheet(sheet_name) != section:
                        raise HTTPException(status_code=400, detail="Selected worksheet does not match the chosen section")
                    ws = wb[sheet_name]
                else:
                    ws = next((candidate for candidate in wb.worksheets if section_for_sheet(candidate.title) == section), wb.active)
                rows = rows_from_worksheet(ws)
            wb.close()
        else:
            raise HTTPException(status_code=400, detail="Only CSV and XLSX files are supported")
    except UnicodeDecodeError:
        raise HTTPException(status_code=400, detail="CSV must be UTF-8 encoded")
    except BadZipFile:
        raise HTTPException(status_code=400, detail="The XLSX file is invalid or damaged")
    except HTTPException:
        raise
    except Exception:
        raise HTTPException(status_code=400, detail="Could not read the uploaded file")
    if preview_all_sheets and preview_only and rows_by_section:
        all_preview_rows = []
        sheets = []
        for sheet_section, (sheet_title, sheet_rows) in rows_by_section.items():
            if not sheet_rows:
                continue
            section_preview = build_upload_preview(sheet_rows, sheet_section, sheet_title)
            if upload_mode == "update":
                for preview_row in section_preview:
                    match, reason = find_upload_update_target(db, portal, sheet_section, preview_row["section_fields"])
                    preview_row["update_match_status"] = "Matched" if match else reason
                    preview_row["matched_record_id"] = match.id if match else None
            all_preview_rows.extend(section_preview)
            sheets.append({"section": sheet_section, "sheet_name": sheet_title, "total_rows": len(sheet_rows), "valid_rows": sum(row["status"] == "valid" for row in section_preview), "failed_rows": sum(row["status"] == "invalid" for row in section_preview)})
        if not all_preview_rows:
            raise HTTPException(status_code=400, detail="The workbook sheets have no data rows")
        if upload_mode == "update":
            return {"preview": True, "all_sheets": True, "sheets": sheets, "total_rows": len(all_preview_rows), "valid_rows": sum(bool(row.get("matched_record_id")) for row in all_preview_rows), "failed_rows": sum(not row.get("matched_record_id") for row in all_preview_rows), "row_results": all_preview_rows}
        return {"preview": True, "all_sheets": True, "sheets": sheets, "total_rows": len(all_preview_rows), "valid_rows": sum(row["status"] == "valid" for row in all_preview_rows), "failed_rows": sum(row["status"] == "invalid" for row in all_preview_rows), "row_results": all_preview_rows}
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
                "phone_number": "Phone Number", "gender": "Gender", "nationality": "Nationality", "crime_no_year": "Crime No & Year",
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
                "passport_type": "Passport status", "passport_no": "Passport No", "expiry_date": "Expiry Date", "affiliation_1": "Affiliation 1",
                "associates": "Associates", "adverse_information": "Adverse Information",
                "ps_district": "PS District", "phone_number": "Phone Number",
            })
        for row_number, row in enumerate(rows, start=2):
            edits = edited_rows.get(str(row_number))
            if isinstance(edits, dict):
                row.update({column_names[key]: value for key, value in edits.items() if key in column_names})

    if preview_only:
        preview_rows = build_upload_preview(rows, section)
        if upload_mode == "update":
            for preview_row in preview_rows:
                match, reason = find_upload_update_target(db, portal, section, preview_row["section_fields"])
                preview_row["update_match_status"] = "Matched" if match else reason
                preview_row["matched_record_id"] = match.id if match else None
            return {"preview": True, "total_rows": len(rows), "valid_rows": sum(bool(row.get("matched_record_id")) for row in preview_rows), "failed_rows": sum(not row.get("matched_record_id") for row in preview_rows), "row_results": preview_rows}
        return {"preview": True, "total_rows": len(rows), "valid_rows": sum(row["status"] == "valid" for row in preview_rows), "failed_rows": sum(row["status"] == "invalid" for row in preview_rows), "row_results": preview_rows}

    if upload_mode == "update":
        batch = UploadBatch(filename=filename, section=section, source_application=source_application, total_rows=len(rows), uploaded_by=user.id, status="processing")
        db.add(batch); db.commit(); db.refresh(batch)
        successful = 0
        row_results = []
        for row_number, row in enumerate(rows, start=2):
            clean = {str(k).strip(): (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in row.items() if k is not None and str(k).strip()}
            lower = {re.sub(r"[^a-z0-9]", "", str(k).lower()): v for k, v in clean.items()}
            match, reason = find_upload_update_target(db, portal, section, clean)
            if not match:
                row_results.append({"row_number": row_number, "section": section, "status": "invalid", "message": reason, "update_match_status": reason})
                continue
            updates = upload_update_values(section, lower)
            try:
                update_record(match.id, RecordUpdate(**updates), db, user)
                record = db.get(VerificationRecord, match.id)
                payload = dict(record.payload or {})
                ignored = {"name", "surname", "idno", "idnumber", "identitynumber", "applicationnumber", "applicationno", "referenceno", "referencenumber", "dob", "dateofbirth", "birthdate", "dobdateofbirth", "age", "ageyears", "ageasondate"}
                for key, value in clean.items():
                    normalized_key = re.sub(r"[^a-z0-9]", "", key.lower())
                    if str(value).strip() and normalized_key not in ignored:
                        payload[key] = value
                if section == "V&T" and updates.get("dob"):
                    payload["DOB (Date of Birth)"] = updates["dob"]
                record.payload = payload
                sync_section_record(db, record)
                db.commit()
                successful += 1
                row_results.append({"id": record.id, "section": section, "row_number": row_number, "name": record.person_name, "application_number": record.application_number, "id_number": record.id_number, "dob": record.dob, "status": "valid", "message": "Existing record updated", "update_match_status": "Updated"})
            except HTTPException as exc:
                db.rollback()
                row_results.append({"row_number": row_number, "section": section, "status": "invalid", "message": str(exc.detail), "update_match_status": str(exc.detail)})
        batch.successful_rows = successful
        batch.failed_rows = batch.total_rows - successful
        batch.status = "completed"
        db.commit()
        log_activity(db, user, "records_bulk_updated", f"{filename}; section={section}; rows={successful}")
        return {"batch_id": batch.id, "filename": filename, "total_rows": batch.total_rows, "successful_rows": successful, "failed_rows": batch.failed_rows, "status": batch.status, "row_results": row_results}

    batch = UploadBatch(filename=filename, section=section, source_application=source_application, total_rows=len(rows), uploaded_by=user.id, status="processing")
    db.add(batch); db.commit(); db.refresh(batch)
    successful = 0
    row_results = []
    for row_number, row in enumerate(rows, start=2):
        clean = {str(k).strip(): (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in row.items() if k is not None and str(k).strip()}
        lower = {re.sub(r"[^a-z0-9]", "", k.lower()): v for k, v in clean.items()}
        state = lower.get("state") or lower.get("statename")
        district = lower.get("district") or lower.get("districtname") or (lower.get("psdistrict") if section == "F" else None)
        app_no = lower.get("applicationnumber") or lower.get("applicationno") or lower.get("referenceno") or lower.get("referencenumber") or lower.get("idno") or lower.get("referenceidno") or next((value for key, value in lower.items() if key.startswith("referenceidno")), None)
        name = lower.get("name") or lower.get("fullname") or lower.get("personname") or lower.get("applicantname")
        surname = lower.get("surname")
        if surname and name:
            name = f"{surname} {name}"
        id_number = lower.get("aadharno") or lower.get("aadhaarno") or lower.get("idnumber") or (lower.get("idno") if section != "V&T" else None) or lower.get("idnum") or lower.get("identitynumber")
        dob = uploaded_dob(section, lower)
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
    dob_value = body.dob
    vt_age = None
    if body.section == "V&T":
        if not body.nationality or not body.nationality.strip():
            raise HTTPException(status_code=400, detail="Nationality is required for V&T records")
        dob_value, vt_age = normalize_vt_dob(body.dob)
    payload = {
        "ID Number": body.id_number,
        "Application Number": body.application_number,
        "Name": body.name,
        ("DOB (Date of Birth)" if body.section == "V&T" else "DOB"): dob_value,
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
            "Nationality": body.nationality,
        })
        if vt_age is not None:
            payload["Age at entry"] = str(vt_age)
    if body.section == "F":
        payload.update({
            "Section": body.f_section, "Reference No.": body.reference_no or body.application_number,
            "Surname": body.surname, "Name": body.name, "Alias": body.alias,
            "Parentage": body.parentage, "Aadhaar No": body.id_number,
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
    payload.update({str(key): value for key, value in body.section_fields.items() if value is not None and str(value).strip()})
    record = VerificationRecord(
        source_application=portal,
        section=body.section,
        application_number=(body.reference_no or body.application_number) if body.section == "F" else body.application_number,
        person_name=f"{body.surname.strip()} {body.name.strip()}" if body.section in ("V&T", "F") and body.surname and body.surname.strip() else body.name.strip(),
        id_number=body.id_number or body.section_fields.get("id_number"),
        dob=dob_value,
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
def update_record(record_id: int, body: RecordUpdate, db: Session = Depends(get_db), user: User = Depends(get_current_user), portal: str = Depends(get_current_portal)):
    record = db.get(VerificationRecord, record_id)
    if not record:
        raise HTTPException(status_code=404, detail="Record not found")
    if record.is_deleted or record.source_application != portal:
        raise HTTPException(status_code=404, detail="Record not found")
    if user.role != "admin":
        if user.section != record.section:
            raise HTTPException(status_code=404, detail="Record not found")
    updates = body.model_dump(exclude_unset=True)
    section_fields = updates.pop("section_fields", {})
    if record.section == "V&T" and "dob" in updates:
        updates["dob"], vt_age = normalize_vt_dob(updates["dob"])
        if vt_age is None:
            (record.payload or {}).pop("Age at entry", None)
        else:
            record.payload = {**(record.payload or {}), "Age at entry": str(vt_age)}
    if record.section == "V&T" and "nationality" in updates and (updates["nationality"] is None or not updates["nationality"].strip()):
        raise HTTPException(status_code=400, detail="Nationality is required for V&T records")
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
    payload.update({str(key): value for key, value in section_fields.items() if value is not None})
    record.payload = payload
    sync_section_record(db, record)
    db.commit()
    log_activity(db, user, "record_updated", f"record={record.id}; fields={','.join(updates.keys())}")
    return {"id": record.id, "message": "Record updated"}

@app.delete("/api/records/{record_id}")
def delete_record(record_id: int, reason: str = Query(..., min_length=3, max_length=1000), db: Session = Depends(get_db), user: User = Depends(get_current_user), portal: str = Depends(get_current_portal)):
    record = db.get(VerificationRecord, record_id)
    if not record or record.is_deleted or record.source_application != portal:
        raise HTTPException(status_code=404, detail="Record not found")
    if user.role != "admin":
        raise HTTPException(status_code=403, detail="Only an administrator can complete deletion. Submit a deletion request for approval.")
    record.is_deleted = True
    record.deletion_reason = reason.strip()
    db.commit()
    log_activity(db, user, "record_deleted", f"record={record.id}; source={record.source_application}; section={record.section}; reason={record.deletion_reason}")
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
    query = db.query(VerificationRecord).filter(
        VerificationRecord.is_deleted.is_(False),
        VerificationRecord.source_application == portal,
    )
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
                "seat", "spouse_details", "other_identity_details", "age", "passport_type",
                "new_passport_details", "loc_rcn_bcn_details", "affiliations", "known_agents", "nsa",
                "references", "previous_detention", "rowdy_sheet",
                "ID Number", "Aadhaar No", "DOB", "Date of Birth", "POD", "POB",
                "Education qualification", "Caste", "Occupation", "Address-1 (Present)",
                "Address-2 (Permanent)", "Passport No.", "Adverse info. (Cr. No.)",
                "Known agents / sympathisers", "Details of previous detention", "Rowdy sheet opened, if any",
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
    if user.role != "admin" and user.section != record.section:
        raise HTTPException(status_code=404, detail="Record not found")
    uploader = db.get(User, record.uploaded_by) if record.uploaded_by else None
    return {"id": record.id, "source_application": record.source_application, "section": record.section, "name": record.person_name, "application_number": record.application_number, "id_number": record.id_number, "dob": record.dob, "pod": record.pod, "address_1": record.address_1, "address_2": record.address_2, "advocate": record.advocate, "state": record.state, "district": record.district, "payload": record.payload, "uploaded_by": record.uploaded_by, "created_by": uploader.username if uploader else None, "created_at": iso_utc(record.created_at)}
