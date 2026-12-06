from pydantic import BaseModel, Field, field_validator
from typing import Literal

Section = Literal["G", "V&T", "F"]

class LoginRequest(BaseModel):
    username: str
    password: str
    source_application: Literal["intelligence_index_search"] = "intelligence_index_search"

class RecordCreate(BaseModel):
    section: Section
    name: str = Field(min_length=1, max_length=250)
    section_fields: dict[str, str] = Field(default_factory=dict)
    surname: str | None = Field(default=None, max_length=250)
    id_number: str | None = Field(default=None, max_length=120)
    application_number: str | None = Field(default=None, max_length=120)
    dob: str | None = Field(default=None, max_length=40)
    pod: str | None = Field(default=None, max_length=120)
    address_1: str | None = None
    address_2: str | None = None
    advocate: str | None = Field(default=None, max_length=250)
    state: str | None = Field(default=None, max_length=100)
    district: str | None = Field(default=None, max_length=100)
    parentage: str | None = None
    phone_number: str | None = Field(default=None, max_length=40)
    gender: str | None = Field(default=None, max_length=30)
    crime_no_year: str | None = Field(default=None, max_length=160)
    case_section: str | None = Field(default=None, max_length=100)
    police_station: str | None = Field(default=None, max_length=160)
    remarks: str | None = None
    adverse_info: str | None = None
    f_section: str | None = Field(default=None, max_length=160)
    reference_no: str | None = Field(default=None, max_length=120)
    alias: str | None = None
    parent_name: str | None = None
    father_name: str | None = None
    mother_name: str | None = None
    cr_no: str | None = Field(default=None, max_length=160)
    place: str | None = Field(default=None, max_length=250)
    height: str | None = Field(default=None, max_length=80)
    complexion: str | None = Field(default=None, max_length=120)
    education: str | None = Field(default=None, max_length=250)
    nationality: str | None = Field(default=None, max_length=120)
    caste: str | None = Field(default=None, max_length=120)
    occupation: str | None = Field(default=None, max_length=250)
    present_address: str | None = None
    permanent_address: str | None = None
    ps1: str | None = Field(default=None, max_length=250)
    ps2: str | None = Field(default=None, max_length=250)
    passport_no: str | None = Field(default=None, max_length=120)
    expiry_date: str | None = Field(default=None, max_length=40)
    affiliation_1: str | None = None
    affiliation_2: str | None = None
    affiliation_3: str | None = None
    associates: str | None = None
    known_agent: str | None = Field(default=None, max_length=40)
    nasa: str | None = Field(default=None, max_length=40)
    adverse_information: str | None = None
    cid: str | None = Field(default=None, max_length=160)
    ps_district: str | None = Field(default=None, max_length=120)

class RecordUpdate(BaseModel):
    section_fields: dict[str, str] = Field(default_factory=dict)
    name: str | None = Field(default=None, min_length=1, max_length=250)
    surname: str | None = Field(default=None, max_length=250)
    id_number: str | None = Field(default=None, max_length=120)
    application_number: str | None = Field(default=None, max_length=120)
    dob: str | None = Field(default=None, max_length=40)
    pod: str | None = Field(default=None, max_length=120)
    address_1: str | None = None
    address_2: str | None = None
    advocate: str | None = Field(default=None, max_length=250)
    state: str | None = Field(default=None, max_length=100)
    district: str | None = Field(default=None, max_length=100)
    parentage: str | None = None
    phone_number: str | None = Field(default=None, max_length=40)
    gender: str | None = Field(default=None, max_length=30)
    crime_no_year: str | None = Field(default=None, max_length=160)
    case_section: str | None = Field(default=None, max_length=100)
    police_station: str | None = Field(default=None, max_length=160)
    remarks: str | None = None
    adverse_info: str | None = None
    f_section: str | None = Field(default=None, max_length=160)
    reference_no: str | None = Field(default=None, max_length=120)
    alias: str | None = None
    parent_name: str | None = None
    father_name: str | None = None
    mother_name: str | None = None
    cr_no: str | None = Field(default=None, max_length=160)
    place: str | None = Field(default=None, max_length=250)
    height: str | None = Field(default=None, max_length=80)
    complexion: str | None = Field(default=None, max_length=120)
    education: str | None = Field(default=None, max_length=250)
    nationality: str | None = Field(default=None, max_length=120)
    caste: str | None = Field(default=None, max_length=120)
    occupation: str | None = Field(default=None, max_length=250)
    present_address: str | None = None
    permanent_address: str | None = None
    ps1: str | None = Field(default=None, max_length=250)
    ps2: str | None = Field(default=None, max_length=250)
    passport_no: str | None = Field(default=None, max_length=120)
    expiry_date: str | None = Field(default=None, max_length=40)
    affiliation_1: str | None = None
    affiliation_2: str | None = None
    affiliation_3: str | None = None
    associates: str | None = None
    known_agent: str | None = Field(default=None, max_length=40)
    nasa: str | None = Field(default=None, max_length=40)
    adverse_information: str | None = None
    cid: str | None = Field(default=None, max_length=160)
    ps_district: str | None = Field(default=None, max_length=120)

class UserCreate(BaseModel):
    username: str = Field(min_length=3, max_length=80)
    password: str = Field(min_length=16, max_length=72)
    role: Literal["admin", "section_user"] = "section_user"
    section: Section | None = None

    @field_validator("password")
    @classmethod
    def password_must_fit_bcrypt(cls, value: str) -> str:
        if len(value.encode("utf-8")) > 72:
            raise ValueError("Password must not exceed 72 UTF-8 bytes")
        return value

class UserOut(BaseModel):
    id: int
    username: str
    role: str
    section: str | None
    is_active: bool
    class Config:
        from_attributes = True

class TokenOut(BaseModel):
    access_token: str
    token_type: str = "bearer"
    user: UserOut

class SearchOut(BaseModel):
    total: int
    items: list[dict]
