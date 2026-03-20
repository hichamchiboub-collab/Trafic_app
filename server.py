
from __future__ import annotations

import re
import sqlite3
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import List, Optional

from fastapi import FastAPI, HTTPException, Query
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import RedirectResponse, HTMLResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from sqlmodel import SQLModel, Field, Session, create_engine, select


BASE_DIR = Path(__file__).resolve().parent
DATABASE_URL = f"sqlite:///{BASE_DIR / 'data.db'}"
DB_FILE = BASE_DIR / "data.db"
REPORTS_DIR = BASE_DIR / "reports"
REPORTS_DIR.mkdir(exist_ok=True)

engine = create_engine(DATABASE_URL, echo=False)

app = FastAPI(title="نظام التقارير المرورية")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def safe_text(value: object) -> str:
    return (
        str(value or "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def full_rank_name(rank_code: str) -> str:
    mapping = {
        "م.ش": "مقدم الشرطة",
        "مفتش شرطة": "مقدم الشرطة",
        "مفتش الشرطة": "مقدم الشرطة",
        "مقدم الشرطة": "مقدم الشرطة",
        "ض.أ": "ضابط أمن",
        "ح.أ": "حارس أمن",
        "م.ق.إ": "مقدم شرطة إقليمي",
        "م.أ": "مقدم أمن",
        "ض.ش": "ضابط شرطة",
        "ع.م": "عميد ممتاز",
        "ع.ش": "عميد شرطة",
    }
    code = (rank_code or "").strip()
    return mapping.get(code, code)


def format_crew_full(rank_code: str, name: str, professional_number: str = "") -> str:
    label = f"{full_rank_name(rank_code)} {(name or '').strip()}".strip()
    if professional_number:
        label += f" - الرقم المهني: {professional_number}"
    return label


def normalize_work_shift_text(value: str) -> str:
    raw = (value or "").strip()
    if not raw:
        return ""
    if raw.startswith("حصة العمل"):
        return raw
    return f"حصة العمل ({raw})" if not raw.startswith("(") else f"حصة العمل {raw}"




def sanitize_city_label(value: str) -> str:
    raw = (value or "مكناس في:").strip()
    if not raw:
        return "مكناس في:"
    # remove accidentally appended dates so the selected document date appears only once
    raw = re.sub(r"(?:\s+|\u200f|\u200e)*(?:\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{4})\s*$", "", raw).strip()
    return raw or "مكناس في:"
def build_report_filename(report_number: int, report_date: str) -> str:
    clean_date = (report_date or datetime.now().strftime("%Y-%m-%d")).replace("-", "")
    return f"report_{report_number}_{clean_date}.html"


def save_report_html_file(report_number: int, report_date: str, html_content: str, preferred_path: str = "") -> str:
    preferred = (preferred_path or "").strip()
    path = Path(preferred) if preferred else REPORTS_DIR / build_report_filename(report_number, report_date)
    if not path.is_absolute():
        path = (BASE_DIR / path).resolve()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(html_content, encoding="utf-8")
    try:
        return str(path.relative_to(BASE_DIR))
    except ValueError:
        return str(path)



def build_report_pdf_bytes(payload: dict, forced_date: str = "") -> bytes:
    raise RuntimeError("PDF binary generation is disabled in this easy build. Use the printable route.")


def build_report_html(payload: dict, forced_date: str = "") -> str:
    settings = payload["settings"]
    records = payload["records"]
    today = forced_date or payload.get("document_date") or (records[0]["entry_date"] if records else datetime.now().strftime("%Y-%m-%d"))
    city_label = sanitize_city_label(settings.get("city_label", "مكناس في:") or "مكناس في:")
    work_shift = normalize_work_shift_text(payload.get("work_shift") or settings.get("work_shift", ""))

    crew_entries = [x.strip() for x in (settings.get("crew_team", "") or "").split("||") if x.strip()]
    crew_signature_display = []
    crew_center_display = []
    for entry in crew_entries:
        parts = entry.split("|")
        if len(parts) >= 3:
            rank, name, prof = parts[0].strip(), parts[1].strip(), parts[2].strip()
            crew_signature_display.append(safe_text(name))
            crew_center_display.append(safe_text(format_crew_full(rank, name, prof)))
        elif len(parts) >= 2:
            rank, name = parts[0].strip(), parts[1].strip()
            crew_signature_display.append(safe_text(name))
            crew_center_display.append(safe_text(f"{full_rank_name(rank)} {name}".strip()))

    crew_text = "<br>".join(crew_signature_display)
    crew_prefix = safe_text(settings.get("crew_label_prefix", ""))
    crew_center_lines = "<br>".join(crew_center_display)
    crew_center = crew_prefix + ("<br>" if crew_prefix and crew_center_lines else "") + crew_center_lines

    rows_html = ""
    for r in records:
        receipt_display = f'{safe_text(r["receipt_type"])}<br>{safe_text(r["receipt_number"])}' if r["receipt_number"] else safe_text(r["receipt_type"])
        vehicle_type_display = f'{safe_text(r["vehicle_category"])}<br>{safe_text(r["vehicle_name"])}' if r["vehicle_name"] else safe_text(r["vehicle_category"])
        inspector_display = "<br>".join([safe_text(x.strip()) for x in str(r["inspector"]).split(" / ") if x.strip()])
        rows_html += f"""
        <tr>
            <td class="plate">{safe_text(r["vehicle_number"])}</td>
            <td>{safe_text(r["violation"])}</td>
            <td>{safe_text(r["place"])}</td>
            <td>{inspector_display}</td>
            <td>{safe_text(r["entry_time"])}</td>
            <td>{vehicle_type_display}</td>
            <td>{receipt_display}</td>
        </tr>
        """

    return f"""
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>التقرير رقم {payload["report_number"]}</title>
<style>
@page {{
    size: A4 landscape;
    margin: 10mm 12mm;
}}
html, body {{
    margin: 0;
    padding: 0;
    background: #eef4fb;
    direction: rtl;
    font-family: "Tahoma", "Arial", sans-serif;
    color: #111827;
}}
body {{
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
}}
.toolbar {{
    position: sticky;
    top: 0;
    z-index: 20;
    display: flex;
    gap: 10px;
    justify-content: center;
    flex-wrap: wrap;
    padding: 12px;
    background: rgba(255,255,255,.96);
    border-bottom: 1px solid #d6dee8;
}}
.toolbar a, .toolbar button {{
    border: 0;
    border-radius: 10px;
    padding: 10px 16px;
    background: #0f766e;
    color: #fff;
    font-size: 15px;
    font-weight: 700;
    text-decoration: none;
    cursor: pointer;
}}
.preview {{
    display: flex;
    justify-content: center;
    padding: 16px 12px 24px;
}}
.sheet {{
    width: 297mm;
    min-height: 190mm;
    background: #fff;
    box-shadow: 0 14px 36px rgba(15,23,42,.12), 0 2px 8px rgba(37,99,235,.08);
    padding: 10mm 12mm 10mm;
    box-sizing: border-box;
    display: flex;
    flex-direction: column;
}}
.header-row {{
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 18mm;
    direction: ltr;
    margin-bottom: 5mm;
}}
.doc-block, .org-block {{
    width: 48%;
    font-weight: 700;
    font-size: 17px;
    line-height: 1.9;
}}
.doc-block {{
    text-align: left;
    direction: rtl;
}}
.org-block {{
    text-align: right;
    direction: rtl;
}}
.shift-line {{
    display: block;
    margin-top: 2mm;
}}
.center-top {{
    text-align: center;
    line-height: 1.8;
    font-weight: 700;
    font-size: 17px;
    margin: 2mm 0 5mm 0;
}}
.subject {{
    text-align: right;
    margin: 4mm 0 4mm 0;
    font-weight: 700;
    font-size: 17px;
}}
table.report-table {{
    width: 100%;
    border-collapse: collapse;
    table-layout: fixed;
    direction: rtl;
    margin-top: 3mm;
}}
.report-table th, .report-table td {{
    border: 1px solid #4b5563;
    padding: 8px 6px;
    font-size: 14px;
    text-align: center;
    vertical-align: middle;
    line-height: 1.45;
    word-break: break-word;
}}
.report-table th {{
    background: #f1f5f9;
    font-weight: 700;
}}
.report-table td.plate {{
    direction: rtl;
    unicode-bidi: plaintext;
    font-weight: 700;
}}
.footer-note {{
    text-align: center;
    font-weight: 700;
    font-size: 18px;
    margin-top: 8mm;
}}
.signature {{
    margin-top: auto;
    width: 100%;
    display: flex;
    justify-content: flex-start;
    padding-top: 10mm;
}}
.signature-inner {{
    text-align: left;
    direction: rtl;
    font-size: 18px;
    font-weight: 700;
    line-height: 2;
    min-width: 220px;
}}
@media print {{
    html, body {{
        background: #fff !important;
        width: 297mm;
        height: 210mm;
    }}
    .toolbar {{
        display: none !important;
    }}
    .preview {{
        padding: 0;
    }}
    .sheet {{
        width: 100%;
        min-height: 100%;
        box-shadow: none;
        margin: 0;
        padding: 0;
    }}
}}
@media (max-width: 900px) {{
    .sheet {{
        width: 297mm;
        min-height: 190mm;
        transform-origin: top center;
    }}
    .preview {{
        overflow-x: auto;
        justify-content: flex-start;
    }}
}}
</style>
</head>
<body>
<div class="toolbar">
    <a href="?auto=1">فتح مباشرة</a>
    <button onclick="window.print()">طباعة أو حفظ PDF</button>
    <button onclick="window.history.back()">رجوع</button>
</div>
<div class="preview">
    <div class="sheet">
        <div class="header-row">
            <div class="doc-block">
                <div>{safe_text(city_label)} {safe_text(today)}</div>
                <div class="shift-line">{safe_text(work_shift)}</div>
            </div>
            <div class="org-block">
                {safe_text(settings.get("security_header_1", ""))}<br>
                {safe_text(settings.get("security_header_2", ""))}<br>
                {safe_text(settings.get("security_header_3", ""))}
            </div>
        </div>

        <div class="center-top">
            {crew_center}<br>
            إلى السيد: {safe_text(settings.get("directed_to", ""))}
        </div>

        <div class="subject">{safe_text(settings.get("subject_line", ""))}</div>

        <table class="report-table">
            <thead>
                <tr>
                    <th style="width:15%">رقم المركبة</th>
                    <th style="width:17%">نوع المخالفة</th>
                    <th style="width:18%">المكان</th>
                    <th style="width:16%">المعاين</th>
                    <th style="width:9%">الساعة</th>
                    <th style="width:13%">نوع المركبة</th>
                    <th style="width:12%">نوع الوصل</th>
                </tr>
            </thead>
            <tbody>
                {rows_html}
            </tbody>
        </table>

        <div class="footer-note">حرر هذا التقرير لكل غاية مفيدة</div>

        <div class="signature">
            <div class="signature-inner">
                <strong>توقيع</strong><br><br>
                <strong>{crew_text}</strong>
            </div>
        </div>
    </div>
</div>
<script>
window.addEventListener("load", function() {{
  const auto = new URLSearchParams(window.location.search).get("auto");
  if (auto === "1") {{
    setTimeout(() => window.print(), 250);
  }}
}});
</script>
</body>
</html>
"""


class ReceiptType(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    name: str = Field(index=True, unique=True)


class VehicleCategory(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    name: str = Field(index=True, unique=True)


class VehicleName(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    name: str = Field(index=True, unique=True)


class Violation(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    name: str = Field(index=True, unique=True)


class Place(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    name: str = Field(index=True, unique=True)


class Inspector(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    name: str = Field(index=True, unique=True)


class DirectedToOption(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    name: str = Field(index=True, unique=True)


class AppSettings(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    city_label: str = "مكناس في:"
    security_header_1: str = "ولاية أمن مكناس"
    security_header_2: str = "المنطقة الأمنية الأولى"
    security_header_3: str = "الهيئة الحضرية"
    crew_label_prefix: str = "من طرف طاقم شاحنة الجر جيم 134"
    crew_team: str = ""
    directed_to: str = "قائد الأمن ممتاز رئيس الهيئة الحضرية للمنطقة الأولى"
    subject_line: str = "الموضوع: تقرير إخباري حول المردودية اليومية"
    work_shift: str = ""


class Report(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    report_number: int = Field(index=True, unique=True)
    report_date: str = Field(default="")
    document_date: str = Field(default="")
    crew_team: str = Field(default="")
    status: str = Field(default="closed", index=True)
    closed_at: datetime = Field(default_factory=datetime.utcnow)
    html_file: str = Field(default="")
    work_shift: str = Field(default="")


class Record(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    receipt_type: str
    receipt_number: str = ""
    vehicle_category: str
    vehicle_name: str = ""
    vehicle_number: str = ""
    violation: str
    place: str
    inspector: str
    entry_time: str
    entry_date: str
    is_closed: bool = False
    report_number: int = 0
    report_id: Optional[int] = Field(default=None, index=True)
    created_at: datetime = Field(default_factory=datetime.utcnow)


class RecordCreate(BaseModel):
    receipt_type: str
    receipt_number: str = ""
    vehicle_category: str
    vehicle_name: str = ""
    vehicle_number: str = ""
    violation: str
    place: str
    inspector: str
    entry_time: Optional[str] = None
    entry_date: Optional[str] = None


class RecordUpdate(BaseModel):
    receipt_type: str
    receipt_number: str = ""
    vehicle_category: str
    vehicle_name: str = ""
    vehicle_number: str = ""
    violation: str
    place: str
    inspector: str
    entry_time: str
    entry_date: str


class ListsResponse(BaseModel):
    receipt_types: List[str]
    vehicle_categories: List[str]
    vehicle_names: List[str]
    violations: List[str]
    places: List[str]
    inspectors: List[str]
    directed_to_options: List[str]


class SettingsPayload(BaseModel):
    city_label: str = ""
    security_header_1: str = ""
    security_header_2: str = ""
    security_header_3: str = ""
    crew_label_prefix: str = ""
    crew_team: str = ""
    directed_to: str = ""
    subject_line: str = ""
    work_shift: str = ""


class CloseReportPayload(BaseModel):
    document_date: str = ""
    html_file: str = ""
    report_id: Optional[int] = None


DEFAULT_RECEIPT_TYPES = [
    "وصل إيداع",
    "وصل التوقيف",
    "محضر احتفاظ بسند الملكية",
    "محضر احتفاظ برخصة السياقة",
    "محضر احتفاظ بشهادة التسجيل",
    "استخلاص د 1",
    "استخلاص د 2",
    "استخلاص د 3",
    "استخلاص د 4",
]

DEFAULT_VEHICLE_CATEGORIES = [
    "سيارة",
    "دراجة نارية",
    "دراجة ثلاثية",
]

DEFAULT_DIRECTED_TO_OPTIONS = [
    "قائد الأمن ممتاز رئيس الهيئة الحضرية للمنطقة الأولى",
]


def migrate_database() -> None:
    DB_FILE.touch(exist_ok=True)
    with sqlite3.connect(DB_FILE) as conn:
        cur = conn.cursor()

        cur.execute("PRAGMA table_info(record)")
        record_cols = {row[1] for row in cur.fetchall()}
        if "report_id" not in record_cols and record_cols:
            cur.execute("ALTER TABLE record ADD COLUMN report_id INTEGER")

        cur.execute("PRAGMA table_info(appsettings)")
        settings_cols = {row[1] for row in cur.fetchall()}
        if "work_shift" not in settings_cols and settings_cols:
            cur.execute("ALTER TABLE appsettings ADD COLUMN work_shift TEXT DEFAULT ''")

        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='report'")
        report_exists = cur.fetchone()
        if not report_exists:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS report (
                    id INTEGER PRIMARY KEY,
                    report_number INTEGER UNIQUE,
                    report_date TEXT DEFAULT '',
                    document_date TEXT DEFAULT '',
                    crew_team TEXT DEFAULT '',
                    status TEXT DEFAULT 'closed',
                    closed_at DATETIME,
                    html_file TEXT DEFAULT '',
                    work_shift TEXT DEFAULT ''
                )
                """
            )
        else:
            cur.execute("PRAGMA table_info(report)")
            report_cols = {row[1] for row in cur.fetchall()}
            if "work_shift" not in report_cols:
                cur.execute("ALTER TABLE report ADD COLUMN work_shift TEXT DEFAULT ''")
        conn.commit()


def create_db_and_seed() -> None:
    SQLModel.metadata.create_all(engine)

    with Session(engine) as session:
        for item in DEFAULT_RECEIPT_TYPES:
            exists = session.exec(select(ReceiptType).where(ReceiptType.name == item)).first()
            if not exists:
                session.add(ReceiptType(name=item))

        for item in DEFAULT_VEHICLE_CATEGORIES:
            exists = session.exec(select(VehicleCategory).where(VehicleCategory.name == item)).first()
            if not exists:
                session.add(VehicleCategory(name=item))

        for item in ["رونو", "بوجو", "سيتروين"]:
            exists = session.exec(select(VehicleName).where(VehicleName.name == item)).first()
            if not exists:
                session.add(VehicleName(name=item))

        for item in DEFAULT_DIRECTED_TO_OPTIONS:
            exists = session.exec(select(DirectedToOption).where(DirectedToOption.name == item)).first()
            if not exists:
                session.add(DirectedToOption(name=item))

        settings = session.exec(select(AppSettings)).first()
        if not settings:
            session.add(
                AppSettings(
                    city_label="مكناس في:",
                    security_header_1="ولاية أمن مكناس",
                    security_header_2="المنطقة الأمنية الأولى",
                    security_header_3="الهيئة الحضرية",
                    crew_label_prefix="من طرف طاقم شاحنة الجر جيم 134",
                    crew_team="",
                    directed_to="قائد الأمن ممتاز رئيس الهيئة الحضرية للمنطقة الأولى",
                    subject_line="الموضوع: تقرير إخباري حول المردودية اليومية",
                    work_shift="",
                )
            )

        session.commit()


def add_unique_value(model_class, value: str) -> None:
    value = (value or "").strip()
    if not value:
        return
    with Session(engine) as session:
        exists = session.exec(select(model_class).where(model_class.name == value)).first()
        if not exists:
            session.add(model_class(name=value))
            session.commit()


def parse_date_str(value: str) -> datetime:
    try:
        return datetime.strptime(value, "%Y-%m-%d")
    except Exception:
        return datetime.min


@app.on_event("startup")
def on_startup():
    migrate_database()
    create_db_and_seed()


@app.get("/lists", response_model=ListsResponse)
def get_lists():
    with Session(engine) as session:
        return ListsResponse(
            receipt_types=[x.name for x in session.exec(select(ReceiptType).order_by(ReceiptType.name)).all()],
            vehicle_categories=[x.name for x in session.exec(select(VehicleCategory).order_by(VehicleCategory.name)).all()],
            vehicle_names=[x.name for x in session.exec(select(VehicleName).order_by(VehicleName.name)).all()],
            violations=[x.name for x in session.exec(select(Violation).order_by(Violation.name)).all()],
            places=[x.name for x in session.exec(select(Place).order_by(Place.name)).all()],
            inspectors=[x.name for x in session.exec(select(Inspector).order_by(Inspector.name)).all()],
            directed_to_options=[x.name for x in session.exec(select(DirectedToOption).order_by(DirectedToOption.name)).all()],
        )


@app.get("/settings")
def get_settings():
    with Session(engine) as session:
        settings = session.exec(select(AppSettings)).first()
        if not settings:
            settings = AppSettings()
            session.add(settings)
            session.commit()
            session.refresh(settings)

    return {
        "city_label": settings.city_label,
        "security_header_1": settings.security_header_1,
        "security_header_2": settings.security_header_2,
        "security_header_3": settings.security_header_3,
        "crew_label_prefix": settings.crew_label_prefix,
        "crew_team": settings.crew_team,
        "directed_to": settings.directed_to,
        "subject_line": settings.subject_line,
        "work_shift": settings.work_shift,
    }


@app.post("/settings")
def save_settings(payload: SettingsPayload):
    with Session(engine) as session:
        settings = session.exec(select(AppSettings)).first()
        if not settings:
            settings = AppSettings()

        settings.city_label = payload.city_label.strip()
        settings.security_header_1 = payload.security_header_1.strip()
        settings.security_header_2 = payload.security_header_2.strip()
        settings.security_header_3 = payload.security_header_3.strip()
        settings.crew_label_prefix = payload.crew_label_prefix.strip()
        settings.crew_team = payload.crew_team.strip()
        settings.directed_to = payload.directed_to.strip()
        settings.subject_line = payload.subject_line.strip()
        settings.work_shift = payload.work_shift.strip()

        session.add(settings)
        session.commit()
        session.refresh(settings)

    add_unique_value(DirectedToOption, payload.directed_to)
    for line in payload.crew_team.split("||"):
        entry = line.strip()
        if entry:
            parts = entry.split("|")
            if len(parts) >= 2:
                rank = parts[0].strip()
                name = parts[1].strip()
                display = f"{rank} {name}".strip()
                add_unique_value(Inspector, display)

    return {"status": "saved"}


@app.post("/records")
def create_record(payload: RecordCreate):
    now = datetime.now()
    entry_time = payload.entry_time or now.strftime("%H:%M")
    entry_date = payload.entry_date or now.strftime("%Y-%m-%d")

    if not payload.receipt_type.strip():
        raise HTTPException(status_code=400, detail="receipt_type is required")
    if not payload.vehicle_category.strip():
        raise HTTPException(status_code=400, detail="vehicle_category is required")
    if not payload.violation.strip():
        raise HTTPException(status_code=400, detail="violation is required")
    if not payload.place.strip():
        raise HTTPException(status_code=400, detail="place is required")
    if not payload.inspector.strip():
        raise HTTPException(status_code=400, detail="inspector is required")

    record = Record(
        receipt_type=payload.receipt_type.strip(),
        receipt_number=payload.receipt_number.strip(),
        vehicle_category=payload.vehicle_category.strip(),
        vehicle_name=payload.vehicle_name.strip(),
        vehicle_number=payload.vehicle_number.strip(),
        violation=payload.violation.strip(),
        place=payload.place.strip(),
        inspector=payload.inspector.strip(),
        entry_time=entry_time,
        entry_date=entry_date,
        is_closed=False,
        report_number=0,
        report_id=None,
    )

    with Session(engine) as session:
        session.add(record)
        session.commit()
        session.refresh(record)

    add_unique_value(ReceiptType, payload.receipt_type)
    add_unique_value(VehicleCategory, payload.vehicle_category)
    add_unique_value(VehicleName, payload.vehicle_name)
    add_unique_value(Violation, payload.violation)
    add_unique_value(Place, payload.place)
    add_unique_value(Inspector, payload.inspector)

    return {"status": "saved", "record_id": record.id}


@app.put("/records/{record_id}")
def update_record(record_id: int, payload: RecordUpdate):
    with Session(engine) as session:
        rec = session.get(Record, record_id)
        if not rec:
            raise HTTPException(status_code=404, detail="السطر غير موجود")
        if rec.is_closed:
            raise HTTPException(status_code=400, detail="لا يمكن تعديل سطر مغلق")

        rec.receipt_type = payload.receipt_type.strip()
        rec.receipt_number = payload.receipt_number.strip()
        rec.vehicle_category = payload.vehicle_category.strip()
        rec.vehicle_name = payload.vehicle_name.strip()
        rec.vehicle_number = payload.vehicle_number.strip()
        rec.violation = payload.violation.strip()
        rec.place = payload.place.strip()
        rec.inspector = payload.inspector.strip()
        rec.entry_time = payload.entry_time.strip()
        rec.entry_date = payload.entry_date.strip()

        session.add(rec)
        session.commit()

    add_unique_value(ReceiptType, payload.receipt_type)
    add_unique_value(VehicleCategory, payload.vehicle_category)
    add_unique_value(VehicleName, payload.vehicle_name)
    add_unique_value(Violation, payload.violation)
    add_unique_value(Place, payload.place)
    add_unique_value(Inspector, payload.inspector)

    return {"status": "updated"}


@app.delete("/records/{record_id}")
def delete_record(record_id: int):
    with Session(engine) as session:
        rec = session.get(Record, record_id)
        if not rec:
            raise HTTPException(status_code=404, detail="السطر غير موجود")
        if rec.is_closed:
            raise HTTPException(status_code=400, detail="لا يمكن حذف سطر مغلق")
        session.delete(rec)
        session.commit()
    return {"status": "deleted"}


@app.get("/records")
def list_records(limit: int = 500, include_closed: bool = False):
    with Session(engine) as session:
        query = select(Record)
        if not include_closed:
            query = query.where(Record.is_closed == False)  # noqa
        records = session.exec(query.order_by(Record.id.asc()).limit(limit)).all()

    return [
        {
            "id": r.id,
            "receipt_type": r.receipt_type,
            "receipt_number": r.receipt_number,
            "vehicle_category": r.vehicle_category,
            "vehicle_name": r.vehicle_name,
            "vehicle_number": r.vehicle_number,
            "violation": r.violation,
            "place": r.place,
            "inspector": r.inspector,
            "entry_time": r.entry_time,
            "entry_date": r.entry_date,
            "is_closed": r.is_closed,
            "report_number": r.report_number,
            "report_id": r.report_id,
        }
        for r in records
    ]


@app.post("/close-report")
def close_report(payload: CloseReportPayload):
    with Session(engine) as session:
        open_records = session.exec(
            select(Record).where(Record.is_closed == False).order_by(Record.id.asc())  # noqa
        ).all()

        if not open_records:
            raise HTTPException(status_code=400, detail="لا يوجد سجل مفتوح لإغلاقه")

        settings = session.exec(select(AppSettings)).first()
        if not settings:
            settings = AppSettings()
            session.add(settings)
            session.commit()
            session.refresh(settings)

        editing_report = None
        if payload.report_id:
            editing_report = session.get(Report, payload.report_id)
            if not editing_report:
                raise HTTPException(status_code=404, detail="التقرير المراد تعديله غير موجود")

        if editing_report:
            report = editing_report
            report_date = report.report_date or (open_records[0].entry_date if open_records else datetime.now().strftime("%Y-%m-%d"))
            report.document_date = (payload.document_date or report.document_date or report_date).strip()
            report.crew_team = settings.crew_team
            report.work_shift = settings.work_shift
            report.status = "closed"
            report.closed_at = datetime.utcnow()
            if payload.html_file:
                report.html_file = payload.html_file.strip()
            session.add(report)
        else:
            report_numbers = session.exec(select(Report.report_number)).all()
            last_report_number = max(report_numbers) if report_numbers else 0
            new_report_number = (last_report_number or 0) + 1

            report_date = open_records[0].entry_date if open_records else datetime.now().strftime("%Y-%m-%d")
            report = Report(
                report_number=new_report_number,
                report_date=report_date,
                document_date=(payload.document_date or report_date).strip(),
                crew_team=settings.crew_team,
                status="closed",
                html_file=(payload.html_file or "").strip(),
                work_shift=settings.work_shift,
            )
            session.add(report)
            session.commit()
            session.refresh(report)

        for rec in open_records:
            rec.is_closed = True
            rec.report_number = report.report_number
            rec.report_id = report.id
            session.add(rec)

        payload_data = {
            "report_number": report.report_number,
            "report_date": report.report_date,
            "document_date": report.document_date,
            "work_shift": report.work_shift,
            "settings": {
                "city_label": settings.city_label,
                "security_header_1": settings.security_header_1,
                "security_header_2": settings.security_header_2,
                "security_header_3": settings.security_header_3,
                "crew_label_prefix": settings.crew_label_prefix,
                "crew_team": settings.crew_team,
                "directed_to": settings.directed_to,
                "subject_line": settings.subject_line,
                "work_shift": settings.work_shift,
            },
            "records": [
                {
                    "id": r.id,
                    "receipt_type": r.receipt_type,
                    "receipt_number": r.receipt_number,
                    "vehicle_category": r.vehicle_category,
                    "vehicle_name": r.vehicle_name,
                    "vehicle_number": r.vehicle_number,
                    "violation": r.violation,
                    "place": r.place,
                    "inspector": r.inspector,
                    "entry_time": r.entry_time,
                    "entry_date": r.entry_date,
                }
                for r in open_records
            ]
        }
        html_content = build_report_html(payload_data, forced_date=report.document_date or report.report_date)
        report.html_file = save_report_html_file(
            report.report_number,
            report.document_date or report.report_date,
            html_content,
            preferred_path=report.html_file or payload.html_file,
        )
        session.add(report)

        session.commit()
        session.refresh(report)

        return {
            "status": "closed",
            "report_id": report.id,
            "report_number": report.report_number,
            "report_date": report.report_date,
            "document_date": report.document_date,
            "work_shift": report.work_shift,
            "settings": {
                "city_label": settings.city_label,
                "security_header_1": settings.security_header_1,
                "security_header_2": settings.security_header_2,
                "security_header_3": settings.security_header_3,
                "crew_label_prefix": settings.crew_label_prefix,
                "crew_team": settings.crew_team,
                "directed_to": settings.directed_to,
                "subject_line": settings.subject_line,
                "work_shift": settings.work_shift,
            },
            "records": [
                {
                    "id": r.id,
                    "receipt_type": r.receipt_type,
                    "receipt_number": r.receipt_number,
                    "vehicle_category": r.vehicle_category,
                    "vehicle_name": r.vehicle_name,
                    "vehicle_number": r.vehicle_number,
                    "violation": r.violation,
                    "place": r.place,
                    "inspector": r.inspector,
                    "entry_time": r.entry_time,
                    "entry_date": r.entry_date,
                }
                for r in open_records
            ]
        }

@app.post("/reports/{report_id}/set-html")
def set_report_html(report_id: int, payload: CloseReportPayload):
    with Session(engine) as session:
        report = session.get(Report, report_id)
        if not report:
            raise HTTPException(status_code=404, detail="التقرير غير موجود")
        report.html_file = (payload.html_file or "").strip()
        session.add(report)
        session.commit()
    return {"status": "updated"}


@app.get("/reports")
def list_reports():
    with Session(engine) as session:
        reports = session.exec(select(Report).order_by(Report.report_number.desc())).all()

    result = []
    for report in reports:
        with Session(engine) as session:
            records = session.exec(select(Record).where(Record.report_id == report.id).order_by(Record.id.asc())).all()
        result.append(
            {
                "id": report.id,
                "report_number": report.report_number,
                "report_date": report.report_date,
                "document_date": report.document_date,
                "work_shift": report.work_shift,
                "status": report.status,
                "closed_at": report.closed_at.isoformat() if report.closed_at else "",
                "html_file": report.html_file,
                "records_count": len(records),
                "cars_count": sum(1 for r in records if r.vehicle_category.strip() == "سيارة"),
                "motorcycles_count": sum(1 for r in records if r.vehicle_category.strip() == "دراجة نارية"),
            }
        )
    return result


@app.get("/reports/{report_id}")
def get_report_details(report_id: int):
    with Session(engine) as session:
        report = session.get(Report, report_id)
        if not report:
            raise HTTPException(status_code=404, detail="التقرير غير موجود")
        records = session.exec(select(Record).where(Record.report_id == report.id).order_by(Record.id.asc())).all()

    with Session(engine) as session:
        settings = session.exec(select(AppSettings)).first()

    return {
        "id": report.id,
        "report_number": report.report_number,
        "report_date": report.report_date,
        "document_date": report.document_date,
        "work_shift": report.work_shift,
        "status": report.status,
        "html_file": report.html_file,
        "crew_team": report.crew_team,
        "settings": {
            "city_label": settings.city_label if settings else "",
            "security_header_1": settings.security_header_1 if settings else "",
            "security_header_2": settings.security_header_2 if settings else "",
            "security_header_3": settings.security_header_3 if settings else "",
            "crew_label_prefix": settings.crew_label_prefix if settings else "",
            "directed_to": settings.directed_to if settings else "",
            "subject_line": settings.subject_line if settings else "",
        },
        "records": [
            {
                "id": r.id,
                "receipt_type": r.receipt_type,
                "receipt_number": r.receipt_number,
                "vehicle_category": r.vehicle_category,
                "vehicle_name": r.vehicle_name,
                "vehicle_number": r.vehicle_number,
                "violation": r.violation,
                "place": r.place,
                "inspector": r.inspector,
                "entry_time": r.entry_time,
                "entry_date": r.entry_date,
            }
            for r in records
        ]
    }




@app.get("/reports/{report_id}/pdf")
def get_report_pdf(report_id: int):
    with Session(engine) as session:
        report = session.get(Report, report_id)
        if not report:
            raise HTTPException(status_code=404, detail="التقرير غير موجود")
        records = session.exec(select(Record).where(Record.report_id == report.id).order_by(Record.id.asc())).all()
        settings = session.exec(select(AppSettings)).first()

    payload = {
        "report_number": report.report_number,
        "report_id": report.id,
        "report_date": report.report_date,
        "document_date": report.document_date,
        "work_shift": report.work_shift,
        "settings": {
            "city_label": settings.city_label if settings else "",
            "security_header_1": settings.security_header_1 if settings else "",
            "security_header_2": settings.security_header_2 if settings else "",
            "security_header_3": settings.security_header_3 if settings else "",
            "crew_label_prefix": settings.crew_label_prefix if settings else "",
            "crew_team": report.crew_team or (settings.crew_team if settings else ""),
            "directed_to": settings.directed_to if settings else "",
            "subject_line": settings.subject_line if settings else "",
            "work_shift": report.work_shift or (settings.work_shift if settings else ""),
        },
        "records": [
            {
                "id": r.id,
                "receipt_type": r.receipt_type,
                "receipt_number": r.receipt_number,
                "vehicle_category": r.vehicle_category,
                "vehicle_name": r.vehicle_name,
                "vehicle_number": r.vehicle_number,
                "violation": r.violation,
                "place": r.place,
                "inspector": r.inspector,
                "entry_time": r.entry_time,
                "entry_date": r.entry_date,
            }
            for r in records
        ],
    }
    pdf_bytes = build_report_pdf_bytes(payload)
    filename = f"report_{report.report_number}_{(report.document_date or report.report_date or '').replace('-', '')}.pdf"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'inline; filename="{filename}"'},
    )

@app.get("/reports/{report_id}/print", response_class=HTMLResponse)
def get_report_printable(report_id: int):
    with Session(engine) as session:
        report = session.get(Report, report_id)
        if not report:
            raise HTTPException(status_code=404, detail="التقرير غير موجود")
        records = session.exec(select(Record).where(Record.report_id == report.id).order_by(Record.id.asc())).all()
        settings = session.exec(select(AppSettings)).first()

    payload = {
        "report_number": report.report_number,
        "report_date": report.report_date,
        "document_date": report.document_date,
        "work_shift": report.work_shift,
        "settings": {
            "city_label": settings.city_label if settings else "",
            "security_header_1": settings.security_header_1 if settings else "",
            "security_header_2": settings.security_header_2 if settings else "",
            "security_header_3": settings.security_header_3 if settings else "",
            "crew_label_prefix": settings.crew_label_prefix if settings else "",
            "crew_team": report.crew_team or (settings.crew_team if settings else ""),
            "directed_to": settings.directed_to if settings else "",
            "subject_line": settings.subject_line if settings else "",
            "work_shift": report.work_shift or (settings.work_shift if settings else ""),
        },
        "records": [
            {
                "id": r.id,
                "receipt_type": r.receipt_type,
                "receipt_number": r.receipt_number,
                "vehicle_category": r.vehicle_category,
                "vehicle_name": r.vehicle_name,
                "vehicle_number": r.vehicle_number,
                "violation": r.violation,
                "place": r.place,
                "inspector": r.inspector,
                "entry_time": r.entry_time,
                "entry_date": r.entry_date,
            }
            for r in records
        ],
    }
    html_content = build_report_html(payload, forced_date=report.document_date or report.report_date)
    if not (report.html_file or "").strip():
        with Session(engine) as session:
            db_report = session.get(Report, report_id)
            if db_report:
                db_report.html_file = save_report_html_file(
                    db_report.report_number,
                    db_report.document_date or db_report.report_date,
                    html_content,
                )
                session.add(db_report)
                session.commit()
    return HTMLResponse(html_content)


@app.post("/reports/{report_id}/reopen")
def reopen_report(report_id: int):
    with Session(engine) as session:
        report = session.get(Report, report_id)
        if not report:
            raise HTTPException(status_code=404, detail="التقرير غير موجود")
        if report.status == "reopened":
            raise HTTPException(status_code=400, detail="هذا التقرير مفتوح مسبقًا للتعديل")

        open_records = session.exec(select(Record).where(Record.is_closed == False)).all()  # noqa
        if open_records:
            raise HTTPException(status_code=400, detail="يوجد سجل مفتوح حاليًا. يرجى إغلاقه أولًا قبل إعادة فتح تقرير قديم.")

        records = session.exec(select(Record).where(Record.report_id == report.id)).all()
        if not records:
            raise HTTPException(status_code=400, detail="هذا التقرير لا يحتوي على أي سطر")

        for rec in records:
            rec.is_closed = False
            rec.report_number = report.report_number
            rec.report_id = report.id
            session.add(rec)

        report.status = "reopened"
        session.add(report)
        session.commit()

        return {
            "status": "reopened",
            "report_id": report.id,
            "report_number": report.report_number,
            "report_date": report.report_date,
            "document_date": report.document_date,
            "work_shift": report.work_shift,
            "crew_team": report.crew_team,
            "records_count": len(records),
        }




@app.get("/open-report-context")
def get_open_report_context():
    with Session(engine) as session:
        open_records = session.exec(
            select(Record).where(Record.is_closed == False).order_by(Record.id.asc())  # noqa
        ).all()
        reopened_report = session.exec(
            select(Report).where(Report.status == "reopened").order_by(Report.id.desc())
        ).first()
        settings = session.exec(select(AppSettings)).first()

    report_payload = None
    if reopened_report:
        report_records = [
            r for r in open_records
            if (r.report_id == reopened_report.id) or (r.report_number == reopened_report.report_number)
        ]
        report_payload = {
            "id": reopened_report.id,
            "report_number": reopened_report.report_number,
            "report_date": reopened_report.report_date,
            "document_date": reopened_report.document_date,
            "work_shift": reopened_report.work_shift,
            "status": reopened_report.status,
            "crew_team": reopened_report.crew_team,
            "settings": {
                "city_label": settings.city_label if settings else "",
                "security_header_1": settings.security_header_1 if settings else "",
                "security_header_2": settings.security_header_2 if settings else "",
                "security_header_3": settings.security_header_3 if settings else "",
                "crew_label_prefix": settings.crew_label_prefix if settings else "",
                "directed_to": settings.directed_to if settings else "",
                "subject_line": settings.subject_line if settings else "",
            },
            "records_count": len(report_records),
        }

    return {
        "has_open_records": bool(open_records),
        "open_records_count": len(open_records),
        "reopened_report": report_payload,
    }


@app.get("/vehicle-history")
def vehicle_history(vehicle_number: str = Query(..., min_length=1)):
    wanted = vehicle_number.strip()
    with Session(engine) as session:
        records = session.exec(
            select(Record).where(Record.vehicle_number == wanted).order_by(Record.entry_date.desc(), Record.entry_time.desc(), Record.id.desc())
        ).all()

    return {
        "vehicle_number": wanted,
        "count": len(records),
        "history": [
            {
                "id": r.id,
                "report_number": r.report_number,
                "report_id": r.report_id,
                "entry_date": r.entry_date,
                "entry_time": r.entry_time,
                "violation": r.violation,
                "place": r.place,
                "vehicle_category": r.vehicle_category,
                "vehicle_name": r.vehicle_name,
                "receipt_type": r.receipt_type,
                "receipt_number": r.receipt_number,
                "inspector": r.inspector,
                "is_closed": r.is_closed,
            }
            for r in records
        ],
    }


@app.get("/statistics")
def statistics(
    date_from: str = Query(default=""),
    date_to: str = Query(default=""),
    month: str = Query(default=""),
):
    with Session(engine) as session:
        records = session.exec(select(Record).order_by(Record.id.asc())).all()

    filtered = []
    for rec in records:
        date_val = rec.entry_date or ""
        if month and not date_val.startswith(month):
            continue
        if date_from and date_val < date_from:
            continue
        if date_to and date_val > date_to:
            continue
        filtered.append(rec)

    by_violation = Counter()
    by_vehicle_category = Counter()
    repeat_vehicle_numbers = Counter()
    report_numbers = set()

    for rec in filtered:
        by_violation[rec.violation.strip() or "غير محدد"] += 1
        by_vehicle_category[rec.vehicle_category.strip() or "غير محدد"] += 1
        if rec.vehicle_number.strip():
            repeat_vehicle_numbers[rec.vehicle_number.strip()] += 1
        if rec.report_number:
            report_numbers.add(rec.report_number)

    repeated = [
        {"vehicle_number": num, "count": cnt}
        for num, cnt in repeat_vehicle_numbers.items()
        if cnt > 1
    ]
    repeated.sort(key=lambda x: (-x["count"], x["vehicle_number"]))

    return {
        "filters": {"date_from": date_from, "date_to": date_to, "month": month},
        "summary": {
            "records_count": len(filtered),
            "reports_count": len(report_numbers),
            "cars_count": by_vehicle_category.get("سيارة", 0),
            "motorcycles_count": by_vehicle_category.get("دراجة نارية", 0),
            "tricycles_count": by_vehicle_category.get("دراجة ثلاثية", 0),
            "distinct_vehicle_numbers": len({r.vehicle_number.strip() for r in filtered if r.vehicle_number.strip()}),
            "repeat_vehicles_count": len(repeated),
        },
        "violations": [
            {"name": name, "count": count}
            for name, count in sorted(by_violation.items(), key=lambda item: (-item[1], item[0]))
        ],
        "vehicle_categories": [
            {"name": name, "count": count}
            for name, count in sorted(by_vehicle_category.items(), key=lambda item: (-item[1], item[0]))
        ],
        "repeat_vehicles": repeated,
    }


MOBILE_DIR = BASE_DIR / "mobile"
if MOBILE_DIR.exists():
    app.mount("/mobile", StaticFiles(directory=str(MOBILE_DIR), html=True), name="mobile")


@app.get("/")
def root():
    if MOBILE_DIR.exists():
        return RedirectResponse(url="/mobile/")
    return {"message": "مرحباً بك في نظام التقارير المرورية"}


@app.get("/health")
def health():
    return {"status": "ok"}
