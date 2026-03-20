
from __future__ import annotations

import html
import webbrowser
from datetime import datetime
from pathlib import Path

import requests
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from openpyxl import Workbook
except Exception:
    Workbook = None

API_BASE_URL = "http://127.0.0.1:8000"
BASE_DIR = Path(__file__).resolve().parent
REPORTS_DIR = BASE_DIR / "reports"
REPORTS_DIR.mkdir(exist_ok=True)

RANK_OPTIONS = ["ح.أ", "م.ش", "م.ر", "ض.أ", "ض.أ.م"]
RANK_FULL_NAMES = {
    "ح.أ": "حارس أمن",
    "م.ش": "مفتش شرطة",
    "م.ر": "مقدم رئيس",
    "ض.أ": "ضابط أمن",
    "ض.أ.م": "ضابط أمن ممتاز",
}
HOUR_OPTIONS = [f"{h:02d}:{m:02d}" for h in range(24) for m in (0, 15, 30, 45)]
EXPORTS_DIR = BASE_DIR / "exports"
EXPORTS_DIR.mkdir(exist_ok=True)


def safe_text(value: str) -> str:
    return html.escape(str(value or ""))


def full_rank_name(rank_code: str) -> str:
    return RANK_FULL_NAMES.get((rank_code or "").strip(), (rank_code or "").strip())


def format_crew_full(rank_code: str, name: str, professional_number: str) -> str:
    label = f"{full_rank_name(rank_code)} {name}".strip()
    if professional_number:
        label += f" - الرقم المهني: {professional_number}"
    return label


def format_inspector_short(rank_code: str, name: str) -> str:
    return f"{(rank_code or '').strip()} {(name or '').strip()}".strip()


def normalize_work_shift_text(value: str) -> str:
    raw = (value or "").strip()
    if not raw:
        return ""
    if raw.startswith("حصة العمل"):
        return raw
    return f"حصة العمل ({raw})" if not raw.startswith("(") else f"حصة العمل {raw}"




def build_report_html(payload: dict, forced_date: str = "") -> str:
    settings = payload["settings"]
    records = payload["records"]
    today = forced_date or payload.get("document_date") or (records[0]["entry_date"] if records else datetime.now().strftime("%Y-%m-%d"))
    city_label = (settings.get("city_label", "مكناس في:") or "مكناس في:").strip()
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
    size: A4;
    margin: 14mm 12mm 16mm 12mm;
}}
html, body {{
    margin: 0;
    padding: 0;
    direction: rtl;
    font-family: "Tahoma", "Arial", sans-serif;
    color: #111827;
    background: #eef3f8;
    text-align: right;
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
    background: rgba(255,255,255,.97);
    border-bottom: 1px solid #d6dee8;
}}
.toolbar button {{
    border: 0;
    border-radius: 10px;
    padding: 10px 16px;
    background: #0f766e;
    color: #fff;
    font-size: 15px;
    font-weight: 700;
}}
.preview {{
    display: flex;
    justify-content: center;
    padding: 18px 10px 24px;
}}
.sheet {{
    width: 210mm;
    min-height: 297mm;
    background: #fff;
    box-shadow: 0 10px 28px rgba(15,23,42,.12);
    padding: 16mm 12mm 18mm;
    box-sizing: border-box;
}}
.header-grid {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    align-items: start;
    margin-bottom: 12mm;
}}
.org-block {{
    grid-column: 2;
    justify-self: end;
    text-align: center;
    font-weight: 700;
    line-height: 1.8;
    font-size: 17px;
}}
.doc-block {{
    grid-column: 1;
    justify-self: start;
    text-align: right;
    font-weight: 700;
    line-height: 1.9;
    font-size: 17px;
}}
.shift-line {{
    margin-top: 3mm;
}}
.center-top {{
    text-align: center;
    line-height: 1.9;
    font-weight: 700;
    font-size: 17px;
    margin-bottom: 8mm;
}}
.subject {{
    text-align: right;
    margin: 6mm 0 5mm 0;
    font-weight: 700;
    font-size: 17px;
}}
table {{
    width: 100%;
    border-collapse: collapse;
    table-layout: fixed;
    margin-top: 5mm;
}}
th, td {{
    border: 1px solid #4b5563;
    padding: 7px 6px;
    font-size: 14px;
    text-align: center;
    vertical-align: middle;
    line-height: 1.5;
    word-break: break-word;
}}
th {{
    background: #f1f5f9;
    font-weight: 700;
}}
td.plate {{
    direction: rtl;
    unicode-bidi: plaintext;
    font-weight: 700;
}}
.footer-note {{
    text-align: center;
    font-weight: 700;
    font-size: 18px;
    margin-top: 12mm;
}}
.signature {{
    margin-top: 22mm;
    text-align: center;
    line-height: 2.1;
    font-size: 18px;
}}
@media (max-width: 900px) {{
    .toolbar {{
        padding: 10px;
    }}
    .preview {{
        overflow-x: auto;
        justify-content: flex-start;
        padding: 12px 8px 24px;
    }}
    .sheet {{
        min-width: 210mm;
    }}
}}
@media print {{
    html, body {{
        background: #fff;
    }}
    .toolbar {{
        display: none !important;
    }}
    .preview {{
        padding: 0;
    }}
    .sheet {{
        width: auto;
        min-height: auto;
        box-shadow: none;
        padding: 0;
    }}
}}
</style>
</head>
<body>
<div class="toolbar">
    <button onclick="window.print()">طباعة أو حفظ PDF</button>
    <button onclick="window.history.back()">رجوع</button>
</div>
<div class="preview">
    <div class="sheet">
        <div class="header-grid">
            <div class="org-block">
                {safe_text(settings.get("security_header_1", ""))}<br>
                {safe_text(settings.get("security_header_2", ""))}<br>
                {safe_text(settings.get("security_header_3", ""))}
            </div>
            <div class="doc-block">
                <div>{safe_text(city_label)} {safe_text(today)}</div>
                <div class="shift-line">{safe_text(work_shift)}</div>
            </div>
        </div>

        <div class="center-top">
            {crew_center}<br>
            إلى السيد: {safe_text(settings.get("directed_to", ""))}
        </div>

        <div class="subject">{safe_text(settings.get("subject_line", ""))}</div>

        <table>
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
            توقيع<br><br>
            {crew_text}
        </div>
    </div>
</div>
</body>
</html>
"""

class App:

    def __init__(self, root):
        self.root = root
        self.root.title("نظام إدارة تقارير السير والجولان")
        self.root.geometry("1360x860")
        self.root.minsize(1120, 720)
        self.root.configure(bg="#edf2f7")
        self.root.option_add("*Font", "Arial 10")

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure("App.TNotebook", background="#eef3f8", borderwidth=0)
        style.configure("App.TNotebook.Tab", padding=(20, 12), font=("Arial", 11, "bold"))
        style.map("App.TNotebook.Tab", background=[("selected", "#ffffff"), ("!selected", "#d9e4f2")])
        style.configure("Card.TLabelframe", background="#ffffff", borderwidth=1, relief="solid")
        style.configure("Card.TLabelframe.Label", font=("Arial", 11, "bold"), foreground="#15395b")
        style.configure("App.Treeview", rowheight=30, font=("Arial", 10))
        style.configure("App.Treeview.Heading", font=("Arial", 10, "bold"))
        style.configure("App.TButton", font=("Arial", 10, "bold"), padding=(10, 7))

        self.lists_data = {
            "receipt_types": [],
            "vehicle_categories": [],
            "vehicle_names": [],
            "violations": [],
            "places": [],
            "inspectors": [],
            "directed_to_options": [],
        }
        self.last_report_path: Path | None = None
        self.editing_record_id = None
        self.editing_report_id = None
        self.editing_report_number = None
        self.editing_report_date = ""

        self.build_ui()
        self.load_settings()
        self.load_lists()
        self.load_records()
        self.load_reports_archive()
        self.run_statistics()

    def build_ui(self):
        header = tk.Frame(self.root, bg="#12324d", height=62)
        header.pack(fill="x")
        tk.Label(
            header,
            text="نظام إدارة تقارير السير والجولان والمخالفات",
            bg="#12324d",
            fg="white",
            font=("Arial", 18, "bold"),
            pady=14,
        ).pack()

        self.notebook = ttk.Notebook(self.root, style="App.TNotebook")
        self.notebook.pack(fill="both", expand=True, padx=8, pady=8)

        self.entry_tab, self.entry_content = self.create_scrollable_tab(self.notebook)
        self.archive_tab, self.archive_content = self.create_scrollable_tab(self.notebook)
        self.stats_tab, self.stats_content = self.create_scrollable_tab(self.notebook)

        self.notebook.add(self.entry_tab, text="التقرير الجاري")
        self.notebook.add(self.archive_tab, text="أرشيف التقارير")
        self.notebook.add(self.stats_tab, text="الإحصائيات والبحث")

        self.build_entry_tab()
        self.build_archive_tab()
        self.build_stats_tab()


    def create_scrollable_tab(self, parent):
        outer = ttk.Frame(parent)
        canvas = tk.Canvas(outer, bg="#edf2f7", highlightthickness=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)

        inner = ttk.Frame(canvas, style="TFrame")
        window_id = canvas.create_window((0, 0), window=inner, anchor="nw")

        def on_inner_configure(event):
            canvas.configure(scrollregion=canvas.bbox("all"))

        def on_canvas_configure(event):
            canvas.itemconfigure(window_id, width=event.width)

        def _bind_mousewheel(_event=None):
            def _on_mousewheel(e):
                delta = -1 * int((e.delta or 0) / 120) if getattr(e, "delta", 0) else (1 if getattr(e, "num", 0) == 5 else -1)
                canvas.yview_scroll(delta, "units")
            canvas.bind_all("<MouseWheel>", _on_mousewheel)
            canvas.bind_all("<Button-4>", _on_mousewheel)
            canvas.bind_all("<Button-5>", _on_mousewheel)

        def _unbind_mousewheel(_event=None):
            canvas.unbind_all("<MouseWheel>")
            canvas.unbind_all("<Button-4>")
            canvas.unbind_all("<Button-5>")

        inner.bind("<Configure>", on_inner_configure)
        canvas.bind("<Configure>", on_canvas_configure)
        canvas.bind("<Enter>", _bind_mousewheel)
        canvas.bind("<Leave>", _unbind_mousewheel)

        canvas.pack(side="right", fill="both", expand=True)
        scrollbar.pack(side="left", fill="y")
        return outer, inner

    def build_entry_tab(self):
        doc_frame = ttk.LabelFrame(self.entry_content, text="معلومات الوثيقة", style="Card.TLabelframe", padding=10)
        doc_frame.pack(fill="x", pady=6, padx=8)

        tk.Label(doc_frame, text="المدينة").grid(row=0, column=7, sticky="e", padx=5, pady=6)
        self.city_label = tk.Entry(doc_frame, width=18, justify="right", font=("Arial", 10, "bold"))
        self.city_label.grid(row=0, column=6, padx=5, pady=6)

        tk.Label(doc_frame, text="تاريخ الوثيقة").grid(row=0, column=5, sticky="e", padx=5, pady=6)
        self.document_date = tk.Entry(doc_frame, width=18, justify="center", font=("Arial", 10, "bold"))
        self.document_date.grid(row=0, column=4, padx=5, pady=6)
        self.document_date.insert(0, datetime.now().strftime("%Y-%m-%d"))

        tk.Label(doc_frame, text="حصة العمل").grid(row=0, column=3, sticky="e", padx=5, pady=6)
        self.work_shift_entry = tk.Entry(doc_frame, width=20, justify="center")
        self.work_shift_entry.grid(row=0, column=2, padx=5, pady=6)
        self.work_shift_entry.insert(0, "حصة العمل (09*14)")

        tk.Label(doc_frame, text="ولاية أمن/سطر 1").grid(row=1, column=7, sticky="e", padx=5, pady=6)
        self.security_header_1 = tk.Entry(doc_frame, width=20, justify="center", font=("Arial", 10, "bold"))
        self.security_header_1.grid(row=1, column=6, padx=5, pady=6)

        tk.Label(doc_frame, text="سطر 2").grid(row=1, column=5, sticky="e", padx=5, pady=6)
        self.security_header_2 = tk.Entry(doc_frame, width=20, justify="center", font=("Arial", 10, "bold"))
        self.security_header_2.grid(row=1, column=4, padx=5, pady=6)

        tk.Label(doc_frame, text="سطر 3").grid(row=1, column=3, sticky="e", padx=5, pady=6)
        self.security_header_3 = tk.Entry(doc_frame, width=20, justify="center", font=("Arial", 10, "bold"))
        self.security_header_3.grid(row=1, column=2, padx=5, pady=6)

        tk.Label(doc_frame, text="الموضوع").grid(row=2, column=7, sticky="e", padx=5, pady=6)
        self.subject_line = tk.Entry(doc_frame, width=46, justify="right")
        self.subject_line.grid(row=2, column=2, columnspan=5, padx=5, pady=6, sticky="ew")

        tk.Label(doc_frame, text="من طرف").grid(row=3, column=7, sticky="e", padx=5, pady=6)
        self.crew_label_prefix = tk.Entry(doc_frame, width=46, justify="right")
        self.crew_label_prefix.grid(row=3, column=2, columnspan=5, padx=5, pady=6, sticky="ew")

        tk.Label(doc_frame, text="إلى السيد").grid(row=4, column=7, sticky="e", padx=5, pady=6)
        self.directed_to = ttk.Combobox(doc_frame, width=44, justify="right")
        self.directed_to.grid(row=4, column=2, columnspan=5, padx=5, pady=6, sticky="ew")

        tk.Button(doc_frame, text="حفظ معلومات الوثيقة", width=18, command=self.save_settings, bg="#d8e9ff").grid(row=4, column=0, padx=5, pady=6)

        crew_frame = ttk.LabelFrame(self.entry_content, text="الطاقم العامل", style="Card.TLabelframe", padding=8)
        crew_frame.pack(fill="x", pady=4, padx=8)

        tk.Label(crew_frame, text="الرتبة").grid(row=0, column=7, sticky="e", padx=5, pady=6)
        self.rank_combo = ttk.Combobox(crew_frame, values=RANK_OPTIONS, width=10, justify="center", state="readonly")
        self.rank_combo.grid(row=0, column=6, padx=5, pady=6)
        self.rank_combo.set("ض.أ")

        tk.Label(crew_frame, text="اسم الشرطي").grid(row=0, column=5, sticky="e", padx=5, pady=6)
        self.officer_name_entry = ttk.Combobox(crew_frame, width=22, justify="right")
        self.officer_name_entry.grid(row=0, column=4, padx=5, pady=6)

        tk.Label(crew_frame, text="الرقم المهني").grid(row=0, column=3, sticky="e", padx=5, pady=6)
        self.officer_professional_number = tk.Entry(crew_frame, width=12, justify="right")
        self.officer_professional_number.grid(row=0, column=2, padx=5, pady=6)

        tk.Button(crew_frame, text="إضافة للطاقم", width=15, command=self.add_officer_to_crew).grid(row=0, column=1, padx=5, pady=6)
        tk.Button(crew_frame, text="حذف المحدد", width=14, command=self.remove_selected_crew).grid(row=0, column=0, padx=5, pady=6)

        self.crew_tree = ttk.Treeview(crew_frame, columns=("rank", "name", "num", "display"), show="headings", height=4, style="App.Treeview")
        self.crew_tree.heading("rank", text="الرتبة")
        self.crew_tree.heading("name", text="الاسم")
        self.crew_tree.heading("num", text="الرقم المهني")
        self.crew_tree.heading("display", text="بيان الطاقم")
        self.crew_tree.column("rank", width=70, anchor="center")
        self.crew_tree.column("name", width=180, anchor="center")
        self.crew_tree.column("num", width=110, anchor="center")
        self.crew_tree.column("display", width=300, anchor="center")
        self.crew_tree.grid(row=1, column=0, columnspan=8, padx=5, pady=6, sticky="ew")

        form = ttk.LabelFrame(self.entry_content, text="إدخال / تعديل سطر", style="Card.TLabelframe", padding=8)
        form.pack(fill="x", pady=4, padx=8)

        tk.Label(form, text="نوع الوصل").grid(row=0, column=7, sticky="e", padx=5, pady=7)
        self.receipt_type = ttk.Combobox(form, width=16, justify="right")
        self.receipt_type.grid(row=0, column=6, padx=5, pady=7)

        tk.Label(form, text="رقم الوصل").grid(row=0, column=5, sticky="e", padx=5, pady=7)
        self.receipt_number = tk.Entry(form, width=14, justify="right")
        self.receipt_number.grid(row=0, column=4, padx=5, pady=7)

        tk.Label(form, text="فئة المركبة").grid(row=0, column=3, sticky="e", padx=5, pady=7)
        self.vehicle_category = ttk.Combobox(form, width=14, justify="right")
        self.vehicle_category.grid(row=0, column=2, padx=5, pady=7)

        tk.Label(form, text="اسم المركبة").grid(row=0, column=1, sticky="e", padx=5, pady=7)
        self.vehicle_name = ttk.Combobox(form, width=14, justify="right")
        self.vehicle_name.grid(row=0, column=0, padx=5, pady=7)

        tk.Label(form, text="رقم المركبة").grid(row=1, column=7, sticky="e", padx=5, pady=7)
        self.vehicle_number = tk.Entry(form, width=18, justify="right")
        self.vehicle_number.grid(row=1, column=6, padx=5, pady=7)

        tk.Label(form, text="نوع المخالفة").grid(row=1, column=5, sticky="e", padx=5, pady=7)
        self.violation = ttk.Combobox(form, width=25, justify="right")
        self.violation.grid(row=1, column=4, padx=5, pady=7)

        tk.Label(form, text="المكان").grid(row=1, column=3, sticky="e", padx=5, pady=7)
        self.place = ttk.Combobox(form, width=20, justify="right")
        self.place.grid(row=1, column=2, padx=5, pady=7)

        tk.Label(form, text="المعاين").grid(row=1, column=1, sticky="e", padx=5, pady=7)
        inspector_frame = tk.Frame(form)
        inspector_frame.grid(row=1, column=0, rowspan=2, padx=5, pady=7)
        self.inspector_listbox = tk.Listbox(inspector_frame, selectmode=tk.MULTIPLE, width=24, height=4, exportselection=False, justify="right")
        self.inspector_listbox.pack()

        tk.Label(form, text="الساعة").grid(row=2, column=7, sticky="e", padx=5, pady=7)
        self.entry_time = ttk.Combobox(form, values=HOUR_OPTIONS, width=16, justify="center")
        self.entry_time.grid(row=2, column=6, padx=5, pady=7)

        tk.Label(form, text="التاريخ").grid(row=2, column=5, sticky="e", padx=5, pady=7)
        self.entry_date = tk.Entry(form, width=16, justify="center")
        self.entry_date.grid(row=2, column=4, padx=5, pady=7)
        self.entry_date.insert(0, datetime.now().strftime("%Y-%m-%d"))

        self.helper_label = tk.Label(form, text="يمكن اختيار أكثر من معاين عند الحاجة", fg="#666", bg="#ffffff")
        self.helper_label.grid(row=2, column=2, columnspan=2, padx=5, pady=7)

        btns = tk.Frame(self.entry_content)
        btns.pack(fill="x", pady=10, padx=8)

        tk.Button(btns, text="حفظ السطر", width=16, command=self.save_record, bg="#dcedff").pack(side="right", padx=4)
        tk.Button(btns, text="سجل جديد", width=16, command=self.clear_form, bg="#f4f4f4").pack(side="right", padx=4)
        tk.Button(btns, text="تحميل السطر للتعديل", width=14, command=self.load_selected_record_for_edit, bg="#fff4d4").pack(side="right", padx=4)
        tk.Button(btns, text="حفظ التعديل", width=16, command=self.update_record, bg="#ffe0b3").pack(side="right", padx=4)
        tk.Button(btns, text="حذف المحدد", width=14, command=self.delete_selected_record, bg="#ffdada").pack(side="right", padx=4)
        tk.Button(btns, text="إغلاق التقرير وطباعته", width=22, command=self.close_report, bg="#d7ffd9").pack(side="left", padx=4)
        tk.Button(btns, text="فتح آخر تقرير محفوظ", width=16, command=self.open_last_report, bg="#ececff").pack(side="left", padx=4)
        tk.Button(btns, text="حفظ التقرير PDF", width=16, command=self.export_last_report_to_pdf, bg="#f3e3ff").pack(side="left", padx=4)
        tk.Button(btns, text="تحديث البيانات", width=14, command=self.refresh_all, bg="#f0f0f0").pack(side="left", padx=4)

        table_frame = ttk.LabelFrame(self.entry_content, text="السجل المفتوح الحالي", style="Card.TLabelframe", padding=8)
        table_frame.pack(fill="both", expand=True, pady=4, padx=8)

        columns = ("id", "receipt_type", "receipt_number", "vehicle_category", "vehicle_name",
                   "vehicle_number", "violation", "place", "inspector", "entry_time", "entry_date")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=12, style="App.Treeview")

        headers = {
            "id": "رقم السطر",
            "receipt_type": "نوع الوصل",
            "receipt_number": "رقم الوصل",
            "vehicle_category": "فئة المركبة",
            "vehicle_name": "اسم المركبة",
            "vehicle_number": "رقم المركبة",
            "violation": "المخالفة",
            "place": "المكان",
            "inspector": "المعاين",
            "entry_time": "الساعة",
            "entry_date": "التاريخ",
        }
        widths = {
            "id": 55, "receipt_type": 120, "receipt_number": 90, "vehicle_category": 95,
            "vehicle_name": 95, "vehicle_number": 120, "violation": 190, "place": 140,
            "inspector": 190, "entry_time": 80, "entry_date": 90
        }
        for col in columns:
            self.tree.heading(col, text=headers[col])
            self.tree.column(col, width=widths[col], anchor="center")
        yscroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=yscroll.set)
        self.tree.pack(side="right", fill="both", expand=True)
        yscroll.pack(side="left", fill="y")

    def build_archive_tab(self):
        top = tk.Frame(self.archive_content)
        top.pack(fill="x", padx=8, pady=8)

        tk.Label(top, text="أرشيف التقارير والتعديل", font=("Arial", 13, "bold")).pack(side="right")
        tk.Button(top, text="تحديث الأرشيف", command=self.load_reports_archive).pack(side="left", padx=4)
        tk.Button(top, text="فتح ملف التقرير", command=self.open_selected_archived_report).pack(side="left", padx=4)
        tk.Button(top, text="فتح التقرير للاستكمال", command=self.reopen_selected_report).pack(side="left", padx=4)

        archive_frame = ttk.LabelFrame(self.archive_content, text="لائحة التقارير", style="Card.TLabelframe", padding=8)
        archive_frame.pack(fill="both", expand=True, padx=8, pady=4)

        archive_columns = ("report_number", "report_date", "work_shift", "document_date", "status", "records_count", "cars_count", "motorcycles_count", "id", "html_file")
        self.archive_tree = ttk.Treeview(archive_frame, columns=archive_columns, show="headings", height=10, style="App.Treeview")
        archive_headers = {
            "report_number": "رقم التقرير",
            "report_date": "تاريخ التقرير",
            "work_shift": "حصة العمل",
            "document_date": "تاريخ الوثيقة",
            "status": "الحالة",
            "records_count": "عدد السطور",
            "cars_count": "السيارات",
            "motorcycles_count": "الدراجات",
            "id": "المعرّف",
            "document_date": "تاريخ الوثيقة",
            "status": "الحالة",
            "records_count": "عدد السطور",
            "cars_count": "السيارات",
            "motorcycles_count": "الدراجات",
            "html_file": "الملف",
        }
        archive_widths = {
            "report_number": 95, "report_date": 110, "work_shift": 150, "document_date": 110, "status": 95,
            "records_count": 85, "cars_count": 85, "motorcycles_count": 85, "id": 1, "html_file": 240,
        }
        for col in archive_columns:
            self.archive_tree.heading(col, text=archive_headers[col])
            self.archive_tree.column(col, width=archive_widths[col], anchor="center", stretch=(col != "id"))
            if col == "id":
                self.archive_tree.column(col, width=0, minwidth=0, stretch=False)
        arch_scroll = ttk.Scrollbar(archive_frame, orient="vertical", command=self.archive_tree.yview)
        self.archive_tree.configure(yscrollcommand=arch_scroll.set)
        self.archive_tree.pack(side="right", fill="both", expand=True)
        arch_scroll.pack(side="left", fill="y")

        details_frame = ttk.LabelFrame(self.archive_content, text="تفاصيل التقرير المختار", style="Card.TLabelframe", padding=8)
        details_frame.pack(fill="both", expand=True, padx=8, pady=6)

        detail_cols = ("id", "receipt_type", "receipt_number", "vehicle_category", "vehicle_number", "violation", "place", "inspector", "entry_time", "entry_date")
        self.archive_details_tree = ttk.Treeview(details_frame, columns=detail_cols, show="headings", height=10, style="App.Treeview")
        detail_headers = {
            "id": "رقم السطر",
            "receipt_type": "نوع الوصل",
            "receipt_number": "رقم الوصل",
            "vehicle_category": "فئة المركبة",
            "vehicle_number": "رقم المركبة",
            "violation": "المخالفة",
            "place": "المكان",
            "inspector": "المعاين",
            "entry_time": "الساعة",
            "entry_date": "التاريخ",
        }
        detail_widths = {
            "id": 55, "receipt_type": 130, "receipt_number": 90, "vehicle_category": 100, "vehicle_number": 120,
            "violation": 220, "place": 140, "inspector": 200, "entry_time": 80, "entry_date": 90,
        }
        for col in detail_cols:
            self.archive_details_tree.heading(col, text=detail_headers[col])
            self.archive_details_tree.column(col, width=detail_widths[col], anchor="center")
        self.archive_tree.bind("<<TreeviewSelect>>", self.on_archive_select)
        detail_scroll = ttk.Scrollbar(details_frame, orient="vertical", command=self.archive_details_tree.yview)
        self.archive_details_tree.configure(yscrollcommand=detail_scroll.set)
        self.archive_details_tree.pack(side="right", fill="both", expand=True)
        detail_scroll.pack(side="left", fill="y")

    
    def build_stats_tab(self):
        filters = ttk.LabelFrame(self.stats_content, text="مرشحات الإحصائيات", style="Card.TLabelframe", padding=10)
        filters.pack(fill="x", padx=8, pady=8)

        tk.Label(filters, text="من تاريخ").grid(row=0, column=7, padx=4, pady=4)
        self.stats_date_from = tk.Entry(filters, width=16, justify="center")
        self.stats_date_from.grid(row=0, column=6, padx=4, pady=4)

        tk.Label(filters, text="إلى تاريخ").grid(row=0, column=5, padx=4, pady=4)
        self.stats_date_to = tk.Entry(filters, width=16, justify="center")
        self.stats_date_to.grid(row=0, column=4, padx=4, pady=4)

        tk.Label(filters, text="أو الشهر").grid(row=0, column=3, padx=4, pady=4)
        self.stats_month = tk.Entry(filters, width=12, justify="center")
        self.stats_month.grid(row=0, column=2, padx=4, pady=4)
        self.stats_month.insert(0, datetime.now().strftime("%Y-%m"))

        tk.Button(filters, text="اختيار الشهر", command=self.open_month_picker, width=14, bg="#e5efff").grid(row=0, column=2, padx=4, pady=4)
        tk.Button(filters, text="عرض الإحصائيات", command=self.run_statistics, width=16, bg="#d6eaff").grid(row=0, column=1, padx=4, pady=4)
        tk.Button(filters, text="تصدير الإحصائيات إلى Excel", command=self.export_statistics_to_excel, width=22, bg="#dff6dd").grid(row=0, column=0, padx=4, pady=4)

        summary = ttk.LabelFrame(self.stats_content, text="الملخص", style="Card.TLabelframe", padding=8)
        summary.pack(fill="x", padx=8, pady=4)
        self.stats_summary_label = tk.Label(summary, text="", justify="right", anchor="e", font=("Arial", 12, "bold"), bg="#ffffff", fg="#183b5b")
        self.stats_summary_label.pack(fill="x")

        search_frame = ttk.LabelFrame(self.stats_content, text="البحث في سجل المركبة", style="Card.TLabelframe", padding=8)
        search_frame.pack(fill="x", padx=8, pady=4)

        tk.Label(search_frame, text="رقم المركبة").pack(side="right", padx=6)
        self.vehicle_lookup_entry = tk.Entry(search_frame, width=24, justify="right")
        self.vehicle_lookup_entry.pack(side="right", padx=6)
        tk.Button(search_frame, text="بحث", width=12, command=self.search_vehicle_history, bg="#fff1cc").pack(side="right", padx=6)
        self.vehicle_lookup_summary = tk.Label(search_frame, text="أدخل رقم المركبة ثم اضغط على بحث.", anchor="e", justify="right", bg="#ffffff", fg="#555")
        self.vehicle_lookup_summary.pack(side="right", fill="x", expand=True, padx=10)

        body = tk.Frame(self.stats_content, bg="#edf2f7")
        body.pack(fill="both", expand=True, padx=8, pady=8)

        left = ttk.LabelFrame(body, text="أنواع المخالفات", style="Card.TLabelframe", padding=8)
        left.pack(side="right", fill="both", expand=True, padx=4)

        self.violations_tree = ttk.Treeview(left, columns=("name", "count"), show="headings", height=14, style="App.Treeview")
        self.violations_tree.heading("name", text="نوع المخالفة")
        self.violations_tree.heading("count", text="العدد")
        self.violations_tree.column("name", width=300, anchor="center")
        self.violations_tree.column("count", width=80, anchor="center")
        self.violations_tree.pack(fill="both", expand=True)

        middle = ttk.LabelFrame(body, text="المركبات المراقبة حسب النوع", style="Card.TLabelframe", padding=8)
        middle.pack(side="right", fill="both", expand=True, padx=4)

        self.vehicle_stats_tree = ttk.Treeview(middle, columns=("name", "count"), show="headings", height=14, style="App.Treeview")
        self.vehicle_stats_tree.heading("name", text="نوع المركبة")
        self.vehicle_stats_tree.heading("count", text="العدد")
        self.vehicle_stats_tree.column("name", width=220, anchor="center")
        self.vehicle_stats_tree.column("count", width=80, anchor="center")
        self.vehicle_stats_tree.pack(fill="both", expand=True)

        right = ttk.LabelFrame(body, text="مركبات وردت أكثر من مرة", style="Card.TLabelframe", padding=8)
        right.pack(side="left", fill="both", expand=True, padx=4)

        self.repeat_vehicle_tree = ttk.Treeview(right, columns=("vehicle_number", "count"), show="headings", height=14, style="App.Treeview")
        self.repeat_vehicle_tree.heading("vehicle_number", text="رقم المركبة")
        self.repeat_vehicle_tree.heading("count", text="عدد التكرار")
        self.repeat_vehicle_tree.column("vehicle_number", width=220, anchor="center")
        self.repeat_vehicle_tree.column("count", width=90, anchor="center")
        self.repeat_vehicle_tree.pack(fill="both", expand=True)

        history_frame = ttk.LabelFrame(self.stats_content, text="نتائج بحث رقم المركبة", style="Card.TLabelframe", padding=8)
        history_frame.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        history_cols = ("report_number", "entry_date", "entry_time", "violation", "place", "vehicle_category", "receipt_type")
        self.vehicle_history_tree = ttk.Treeview(history_frame, columns=history_cols, show="headings", height=8, style="App.Treeview")
        history_headers = {
            "report_number": "رقم التقرير",
            "entry_date": "التاريخ",
            "entry_time": "الساعة",
            "violation": "المخالفة",
            "place": "المكان",
            "vehicle_category": "فئة المركبة",
            "receipt_type": "نوع الوصل",
        }
        history_widths = {"report_number": 100, "entry_date": 110, "entry_time": 90, "violation": 260, "place": 220, "vehicle_category": 120, "receipt_type": 160}
        for col in history_cols:
            self.vehicle_history_tree.heading(col, text=history_headers[col])
            self.vehicle_history_tree.column(col, width=history_widths[col], anchor="center")
        hist_scroll = ttk.Scrollbar(history_frame, orient="vertical", command=self.vehicle_history_tree.yview)
        self.vehicle_history_tree.configure(yscrollcommand=hist_scroll.set)
        self.vehicle_history_tree.pack(side="right", fill="both", expand=True)
        hist_scroll.pack(side="left", fill="y")


    def open_month_picker(self):
        current = self.stats_month.get().strip() or datetime.now().strftime("%Y-%m")
        try:
            year_value = int(current.split("-")[0])
            current_month = int(current.split("-")[1])
        except Exception:
            year_value = datetime.now().year
            current_month = datetime.now().month

        win = tk.Toplevel(self.root)
        win.title("اختيار الشهر")
        win.geometry("360x300")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()
        win.configure(bg="#f5f8fc")

        header = tk.Frame(win, bg="#1f4f82")
        header.pack(fill="x")
        tk.Label(header, text="اختيار الشهر للإحصائيات", bg="#1f4f82", fg="white", font=("Arial", 12, "bold"), pady=10).pack()

        body = tk.Frame(win, bg="#f5f8fc", padx=12, pady=12)
        body.pack(fill="both", expand=True)

        selected_year = tk.IntVar(value=year_value)

        top = tk.Frame(body, bg="#f5f8fc")
        top.pack(fill="x", pady=(0, 10))

        def refresh_title():
            year_label.config(text=str(selected_year.get()))

        tk.Button(top, text="◀", width=4, command=lambda: (selected_year.set(selected_year.get() - 1), refresh_title())).pack(side="right", padx=4)
        year_label = tk.Label(top, text=str(selected_year.get()), bg="#ffffff", relief="solid", bd=1, width=10, font=("Arial", 12, "bold"))
        year_label.pack(side="right", padx=4)
        tk.Button(top, text="▶", width=4, command=lambda: (selected_year.set(selected_year.get() + 1), refresh_title())).pack(side="right", padx=4)

        months_frame = tk.Frame(body, bg="#f5f8fc")
        months_frame.pack(fill="both", expand=True)

        month_names = [
            "يناير", "فبراير", "مارس", "أبريل",
            "مايو", "يونيو", "يوليو", "أغسطس",
            "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"
        ]

        def choose_month(month_number):
            self.stats_month.delete(0, tk.END)
            self.stats_month.insert(0, f"{selected_year.get()}-{month_number:02d}")
            win.destroy()
            self.run_statistics()

        for i, name in enumerate(month_names, start=1):
            row = (i - 1) // 4
            col = 3 - ((i - 1) % 4)
            btn = tk.Button(
                months_frame,
                text=f"{name}\n{i:02d}",
                width=9,
                height=3,
                relief="solid",
                bd=1,
                bg="#ffffff" if i != current_month else "#dcecff",
                font=("Arial", 10, "bold"),
                command=lambda m=i: choose_month(m),
            )
            btn.grid(row=row, column=col, padx=6, pady=6, sticky="nsew")

        for idx in range(4):
            months_frame.grid_columnconfigure(idx, weight=1)

        footer = tk.Frame(body, bg="#f5f8fc")
        footer.pack(fill="x", pady=(10, 0))
        tk.Button(footer, text="إغلاق", width=10, command=win.destroy).pack(side="left")

    def get_crew_members_raw(self):
        items = []
        for iid in self.crew_tree.get_children():
            vals = self.crew_tree.item(iid)["values"]
            items.append({"rank": vals[0], "name": vals[1], "num": vals[2], "display": vals[3]})
        return items

    def serialize_crew(self):
        parts = []
        for item in self.get_crew_members_raw():
            parts.append(f'{item["rank"]}|{item["name"]}|{item["num"]}')
        return "||".join(parts)

    def set_crew_from_serialized(self, text):
        for iid in self.crew_tree.get_children():
            self.crew_tree.delete(iid)
        for entry in [x.strip() for x in (text or "").split("||") if x.strip()]:
            parts = entry.split("|")
            if len(parts) >= 3:
                rank, name, num = parts[0].strip(), parts[1].strip(), parts[2].strip()
                display = format_crew_full(rank, name, num)
                self.crew_tree.insert("", "end", values=(rank, name, num, display))
        self.refresh_inspector_choices()

    def refresh_inspector_choices(self):
        crew_displays = [format_inspector_short(item["rank"], item["name"]) for item in self.get_crew_members_raw()]
        self.inspector_listbox.delete(0, tk.END)
        for name in crew_displays:
            self.inspector_listbox.insert(tk.END, name)

    def get_selected_inspectors_text(self):
        idxs = self.inspector_listbox.curselection()
        names = [self.inspector_listbox.get(i) for i in idxs]
        return " / ".join(names)

    def set_selected_inspectors_from_text(self, text):
        wanted = [x.strip() for x in text.split(" / ") if x.strip()]
        self.inspector_listbox.selection_clear(0, tk.END)
        all_items = [self.inspector_listbox.get(i) for i in range(self.inspector_listbox.size())]
        for idx, item in enumerate(all_items):
            if item in wanted:
                self.inspector_listbox.selection_set(idx)

    def add_officer_to_crew(self):
        rank = self.rank_combo.get().strip()
        name = self.officer_name_entry.get().strip()
        num = self.officer_professional_number.get().strip()
        if not rank or not name or not num:
            messagebox.showwarning("تنبيه", "يرجى اختيار الرتبة وإدخال الاسم والرقم المهني.")
            return
        display = format_crew_full(rank, name, num)
        existing = [self.crew_tree.item(i)["values"][3] for i in self.crew_tree.get_children()]
        if display not in existing:
            self.crew_tree.insert("", "end", values=(rank, name, num, display))
        else:
            messagebox.showinfo("معلومة", "هذا الشرطي مسجل مسبقًا ضمن الطاقم.")
        self.officer_name_entry.set("")
        self.officer_professional_number.delete(0, tk.END)
        self.refresh_inspector_choices()

    def remove_selected_crew(self):
        selected = self.crew_tree.selection()
        for iid in selected:
            self.crew_tree.delete(iid)
        self.refresh_inspector_choices()

    def load_settings(self):
        try:
            data = requests.get(f"{API_BASE_URL}/settings", timeout=10).json()
            self.city_label.delete(0, tk.END); self.city_label.insert(0, data.get("city_label", ""))
            self.security_header_1.delete(0, tk.END); self.security_header_1.insert(0, data.get("security_header_1", ""))
            self.security_header_2.delete(0, tk.END); self.security_header_2.insert(0, data.get("security_header_2", ""))
            self.security_header_3.delete(0, tk.END); self.security_header_3.insert(0, data.get("security_header_3", ""))
            self.subject_line.delete(0, tk.END); self.subject_line.insert(0, data.get("subject_line", ""))
            self.crew_label_prefix.delete(0, tk.END); self.crew_label_prefix.insert(0, data.get("crew_label_prefix", ""))
            self.directed_to.set(data.get("directed_to", ""))
            self.work_shift_entry.delete(0, tk.END); self.work_shift_entry.insert(0, normalize_work_shift_text(data.get("work_shift", "")))
            self.set_crew_from_serialized(data.get("crew_team", ""))
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر تحميل الإعدادات:\n{e}")

    def save_settings(self):
        payload = {
            "city_label": self.city_label.get().strip(),
            "security_header_1": self.security_header_1.get().strip(),
            "security_header_2": self.security_header_2.get().strip(),
            "security_header_3": self.security_header_3.get().strip(),
            "crew_label_prefix": self.crew_label_prefix.get().strip(),
            "crew_team": self.serialize_crew(),
            "directed_to": self.directed_to.get().strip(),
            "subject_line": self.subject_line.get().strip(),
            "work_shift": normalize_work_shift_text(self.work_shift_entry.get().strip()),
        }
        requests.post(f"{API_BASE_URL}/settings", json=payload, timeout=10).raise_for_status()

    def load_lists(self):
        try:
            self.lists_data = requests.get(f"{API_BASE_URL}/lists", timeout=10).json()
            self.receipt_type["values"] = self.lists_data["receipt_types"]
            self.vehicle_category["values"] = self.lists_data["vehicle_categories"]
            self.vehicle_name["values"] = self.lists_data["vehicle_names"]
            self.violation["values"] = self.lists_data["violations"]
            self.place["values"] = self.lists_data["places"]
            self.directed_to["values"] = self.lists_data["directed_to_options"]

            officer_names = []
            for val in self.lists_data["inspectors"]:
                parts = val.split(" ", 1)
                officer_names.append(parts[1] if len(parts) > 1 else val)
            self.officer_name_entry["values"] = sorted(set(officer_names))

            if self.lists_data["receipt_types"] and not self.receipt_type.get().strip():
                self.receipt_type.set(self.lists_data["receipt_types"][0])
            if self.lists_data["vehicle_categories"] and not self.vehicle_category.get().strip():
                self.vehicle_category.set(self.lists_data["vehicle_categories"][0])

            self.refresh_inspector_choices()
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر تحميل القوائم:\n{e}")

    def load_records(self):
        try:
            records = requests.get(f"{API_BASE_URL}/records", timeout=10).json()
            for item in self.tree.get_children():
                self.tree.delete(item)
            for r in records:
                self.tree.insert("", "end", values=(
                    r["id"], r["receipt_type"], r["receipt_number"], r["vehicle_category"],
                    r["vehicle_name"], r["vehicle_number"], r["violation"], r["place"],
                    r["inspector"], r["entry_time"], r["entry_date"]
                ))
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر تحميل السجلات:\n{e}")

    def collect_form_payload(self):
        return {
            "receipt_type": self.receipt_type.get().strip(),
            "receipt_number": self.receipt_number.get().strip(),
            "vehicle_category": self.vehicle_category.get().strip(),
            "vehicle_name": self.vehicle_name.get().strip(),
            "vehicle_number": self.vehicle_number.get().strip(),
            "violation": self.violation.get().strip(),
            "place": self.place.get().strip(),
            "inspector": self.get_selected_inspectors_text(),
            "entry_time": self.entry_time.get().strip(),
            "entry_date": self.entry_date.get().strip(),
        }

    def validate_payload(self, payload):
        required = [
            ("نوع الوصل", payload["receipt_type"]),
            ("فئة المركبة", payload["vehicle_category"]),
            ("نوع المخالفة", payload["violation"]),
            ("المكان", payload["place"]),
            ("المعاين", payload["inspector"]),
            ("الساعة", payload["entry_time"]),
            ("التاريخ", payload["entry_date"]),
        ]
        missing = [l for l, v in required if not v]
        if missing:
            messagebox.showerror("خطأ", "الحقول الناقصة:\n- " + "\n- ".join(missing))
            return False
        return True

    def save_record(self):
        payload = self.collect_form_payload()
        if not self.validate_payload(payload):
            return
        try:
            requests.post(f"{API_BASE_URL}/records", json=payload, timeout=10).raise_for_status()
            self.save_settings()
            self.load_lists()
            self.load_records()
            self.run_statistics()
            messagebox.showinfo("نجاح", "تم حفظ السطر بنجاح، ولا يزال السجل مفتوحًا.")
            self.clear_form(keep_lists=True)
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر حفظ السطر:\n{e}")

    def load_selected_record_for_edit(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("تنبيه", "يرجى اختيار سطر من الجدول.")
            return
        vals = self.tree.item(selected[0])["values"]
        self.editing_record_id = vals[0]
        self.receipt_type.set(vals[1])
        self.receipt_number.delete(0, tk.END); self.receipt_number.insert(0, vals[2])
        self.vehicle_category.set(vals[3])
        self.vehicle_name.set(vals[4])
        self.vehicle_number.delete(0, tk.END); self.vehicle_number.insert(0, vals[5])
        self.violation.set(vals[6])
        self.place.set(vals[7])
        self.entry_time.set(vals[9])
        self.entry_date.delete(0, tk.END); self.entry_date.insert(0, vals[10])
        self.refresh_inspector_choices()
        self.set_selected_inspectors_from_text(vals[8])
        messagebox.showinfo("تعديل", f"تم تحميل السطر رقم {self.editing_record_id} للتعديل.")

    def update_record(self):
        if not self.editing_record_id:
            messagebox.showwarning("تنبيه", "يرجى اختيار سطر ثم الضغط على زر تحميل السطر للتعديل أولًا.")
            return
        payload = self.collect_form_payload()
        if not self.validate_payload(payload):
            return
        try:
            requests.put(f"{API_BASE_URL}/records/{self.editing_record_id}", json=payload, timeout=10).raise_for_status()
            self.load_lists()
            self.load_records()
            self.run_statistics()
            messagebox.showinfo("نجاح", "تم حفظ التعديل بنجاح.")
            self.editing_record_id = None
            self.clear_form(keep_lists=True)
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر تعديل السطر:\n{e}")

    def delete_selected_record(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("تنبيه", "يرجى اختيار سطر من الجدول.")
            return
        vals = self.tree.item(selected[0])["values"]
        record_id = vals[0]
        if not messagebox.askyesno("تأكيد", f"هل تريد حذف السطر رقم {record_id}؟"):
            return
        try:
            requests.delete(f"{API_BASE_URL}/records/{record_id}", timeout=10).raise_for_status()
            self.load_records()
            self.run_statistics()
            if self.editing_record_id == record_id:
                self.editing_record_id = None
            messagebox.showinfo("نجاح", "تم حذف السطر بنجاح.")
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر حذف السطر:\n{e}")

    def close_report(self):
        try:
            self.save_settings()
            document_date = self.document_date.get().strip()
            close_payload = {"document_date": document_date}
            if self.editing_report_id:
                close_payload["report_id"] = self.editing_report_id
            resp = requests.post(f"{API_BASE_URL}/close-report", json=close_payload, timeout=20)
            resp.raise_for_status()
            payload = resp.json()

            html_content = build_report_html(payload, forced_date=document_date)
            report_name = f'report_{payload["report_number"]}_{payload.get("report_date", document_date).replace("-", "")}.html'
            report_path = REPORTS_DIR / report_name
            report_path.write_text(html_content, encoding="utf-8")
            self.last_report_path = report_path

            requests.post(
                f"{API_BASE_URL}/reports/{payload['report_id']}/set-html",
                json={"html_file": str(report_path)},
                timeout=10,
            ).raise_for_status()

            self.editing_report_id = None
            self.editing_report_number = None
            self.editing_report_date = ""
            self.load_records()
            self.load_reports_archive()
            self.run_statistics()
            messagebox.showinfo("نجاح", f"تم إغلاق السجل وإنشاء التقرير:\n{report_path}")
            webbrowser.open(report_path.resolve().as_uri())
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر إغلاق السجل أو إنشاء التقرير:\n{e}")

    def open_last_report(self):
        if self.last_report_path and self.last_report_path.exists():
            webbrowser.open(self.last_report_path.resolve().as_uri())
            return
        reports = sorted(REPORTS_DIR.glob("report_*.html"), key=lambda p: p.stat().st_mtime, reverse=True)
        if reports:
            self.last_report_path = reports[0]
            webbrowser.open(self.last_report_path.resolve().as_uri())
        else:
            messagebox.showwarning("تنبيه", "لا يوجد أي تقرير محفوظ بعد.")

    def load_reports_archive(self):
        try:
            reports = requests.get(f"{API_BASE_URL}/reports", timeout=15).json()
            for iid in self.archive_tree.get_children():
                self.archive_tree.delete(iid)
            for iid in self.archive_details_tree.get_children():
                self.archive_details_tree.delete(iid)
            for r in reports:
                status_label = "مغلق" if r["status"] == "closed" else "مفتوح للتعديل"
                self.archive_tree.insert("", "end", values=(
                    r["report_number"], r["report_date"], normalize_work_shift_text(r.get("work_shift", "")), r["document_date"], status_label,
                    r["records_count"], r["cars_count"], r["motorcycles_count"], r["id"], r["html_file"]
                ))
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر تحميل الأرشيف:\n{e}")

    def on_archive_select(self, event=None):
        selected = self.archive_tree.selection()
        if not selected:
            return
        vals = self.archive_tree.item(selected[0])["values"]
        report_id = vals[8]
        try:
            data = requests.get(f"{API_BASE_URL}/reports/{report_id}", timeout=15).json()
            for iid in self.archive_details_tree.get_children():
                self.archive_details_tree.delete(iid)
            for r in data.get("records", []):
                self.archive_details_tree.insert("", "end", values=(
                    r["id"], r["receipt_type"], r["receipt_number"], r["vehicle_category"],
                    r["vehicle_number"], r["violation"], r["place"], r["inspector"], r["entry_time"], r["entry_date"]
                ))
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر تحميل تفاصيل التقرير:\n{e}")

    def open_selected_archived_report(self):
        selected = self.archive_tree.selection()
        if not selected:
            messagebox.showwarning("تنبيه", "يرجى اختيار تقرير من الأرشيف.")
            return
        vals = self.archive_tree.item(selected[0])["values"]
        report_id = vals[8]
        html_file = str(vals[9] or "").strip()
        path = None
        if html_file:
            path = Path(html_file)
            if not path.is_absolute():
                path = (BASE_DIR / path).resolve()
        if not path or not path.exists():
            try:
                response = requests.get(f"{API_BASE_URL}/reports/{report_id}/print", timeout=20)
                response.raise_for_status()
                report_number = vals[0]
                report_date = str(vals[1] or self.document_date.get().strip() or datetime.now().strftime("%Y-%m-%d")).replace("-", "")
                path = REPORTS_DIR / f"report_{report_number}_{report_date}.html"
                path.write_text(response.text, encoding="utf-8")
            except Exception as e:
                messagebox.showerror("خطأ", f"تعذر إنشاء ملف التقرير:\n{e}")
                return
        self.last_report_path = path
        webbrowser.open(path.resolve().as_uri())

    def reopen_selected_report(self):
        selected = self.archive_tree.selection()
        if not selected:
            messagebox.showwarning("تنبيه", "يرجى اختيار تقرير من الأرشيف.")
            return
        vals = self.archive_tree.item(selected[0])["values"]
        report_id = vals[8]
        report_number = vals[0]
        status = vals[4]
        if status == "مفتوح للتعديل":
            messagebox.showwarning("تنبيه", "هذا التقرير مفتوح للتعديل مسبقًا.")
            return
        if not messagebox.askyesno("تأكيد", f"هل تريد إعادة فتح التقرير رقم {report_number} للتعديل؟"):
            return
        try:
            requests.post(f"{API_BASE_URL}/reports/{report_id}/reopen", timeout=20).raise_for_status()
            data = requests.get(f"{API_BASE_URL}/reports/{report_id}", timeout=15).json()
            settings = data.get("settings", {})
            self.city_label.delete(0, tk.END); self.city_label.insert(0, settings.get("city_label", ""))
            self.security_header_1.delete(0, tk.END); self.security_header_1.insert(0, settings.get("security_header_1", ""))
            self.security_header_2.delete(0, tk.END); self.security_header_2.insert(0, settings.get("security_header_2", ""))
            self.security_header_3.delete(0, tk.END); self.security_header_3.insert(0, settings.get("security_header_3", ""))
            self.subject_line.delete(0, tk.END); self.subject_line.insert(0, settings.get("subject_line", ""))
            self.crew_label_prefix.delete(0, tk.END); self.crew_label_prefix.insert(0, settings.get("crew_label_prefix", ""))
            self.directed_to.set(settings.get("directed_to", ""))
            self.work_shift_entry.delete(0, tk.END); self.work_shift_entry.insert(0, normalize_work_shift_text(data.get("work_shift", "")))
            self.document_date.delete(0, tk.END); self.document_date.insert(0, data.get("document_date", ""))
            self.set_crew_from_serialized(data.get("crew_team", ""))
            self.editing_report_id = report_id
            self.editing_report_number = data.get("report_number")
            self.editing_report_date = data.get("report_date", "")
            self.load_records()
            self.load_reports_archive()
            self.notebook.select(self.entry_tab)
            messagebox.showinfo("نجاح", "تم فتح التقرير للاستكمال. بعد الانتهاء، أغلق التقرير ليتم تحديثه بنفس الرقم والتاريخ.")
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر إعادة فتح التقرير:\n{e}")


    def search_vehicle_history(self):
        number = self.vehicle_lookup_entry.get().strip()
        for iid in self.vehicle_history_tree.get_children():
            self.vehicle_history_tree.delete(iid)
        if not number:
            self.vehicle_lookup_summary.config(text="يرجى إدخال رقم المركبة للبحث.")
            return
        try:
            data = requests.get(f"{API_BASE_URL}/vehicle-history", params={"vehicle_number": number}, timeout=20).json()
            history = data.get("history", [])
            if not history:
                self.vehicle_lookup_summary.config(text=f"لم يتم العثور على مخالفات مسجلة للمركبة: {number}")
                return
            self.vehicle_lookup_summary.config(
                text=f"تم العثور على {data.get('count', len(history))} مخالفة أو معاينة سابقة للمركبة: {data.get('vehicle_number', number)}"
            )
            for row in history:
                self.vehicle_history_tree.insert("", "end", values=(
                    row.get("report_number", ""),
                    row.get("entry_date", ""),
                    row.get("entry_time", ""),
                    row.get("violation", ""),
                    row.get("place", ""),
                    row.get("vehicle_category", ""),
                    row.get("receipt_type", ""),
                ))
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر تنفيذ البحث في سجل المركبة:\n{e}")

    def run_statistics(self):
        params = {
            "date_from": self.stats_date_from.get().strip(),
            "date_to": self.stats_date_to.get().strip(),
            "month": self.stats_month.get().strip(),
        }
        if params["month"]:
            params["date_from"] = ""
            params["date_to"] = ""
        try:
            data = requests.get(f"{API_BASE_URL}/statistics", params=params, timeout=20).json()
            summary = data.get("summary", {})
            filters = data.get("filters", {})
            filter_text = ""
            if filters.get("month"):
                filter_text = f"الشهر: {filters['month']}"
            elif filters.get("date_from") or filters.get("date_to"):
                filter_text = f"من {filters.get('date_from') or '...'} إلى {filters.get('date_to') or '...'}"
            else:
                filter_text = "جميع التواريخ"

            self.stats_summary_label.config(
                text=(
                    f"{filter_text}   |   مجموع السطور: {summary.get('records_count', 0)}   |   "
                    f"عدد التقارير: {summary.get('reports_count', 0)}   |   السيارات: {summary.get('cars_count', 0)}   |   "
                    f"الدراجات: {summary.get('motorcycles_count', 0)}   |   الدراجة الثلاثية: {summary.get('tricycles_count', 0)}   |   "
                    f"أرقام المركبات المختلفة: {summary.get('distinct_vehicle_numbers', 0)}   |   المركبات المتكررة: {summary.get('repeat_vehicles_count', 0)}"
                )
            )

            for tree in [self.violations_tree, self.vehicle_stats_tree, self.repeat_vehicle_tree]:
                for iid in tree.get_children():
                    tree.delete(iid)

            for row in data.get("violations", []):
                self.violations_tree.insert("", "end", values=(row["name"], row["count"]))

            for row in data.get("vehicle_categories", []):
                self.vehicle_stats_tree.insert("", "end", values=(row["name"], row["count"]))

            for row in data.get("repeat_vehicles", []):
                self.repeat_vehicle_tree.insert("", "end", values=(row["vehicle_number"], row["count"]))
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر تحميل الإحصائيات:\n{e}")


    def export_statistics_to_excel(self):
        if Workbook is None:
            messagebox.showerror("خطأ", "تصدير Excel يحتاج إلى تثبيت مكتبة openpyxl. نفذ الأمر: python -m pip install openpyxl")
            return
        params = {
            "date_from": self.stats_date_from.get().strip(),
            "date_to": self.stats_date_to.get().strip(),
            "month": self.stats_month.get().strip(),
        }
        if params["month"]:
            params["date_from"] = ""
            params["date_to"] = ""
        try:
            data = requests.get(f"{API_BASE_URL}/statistics", params=params, timeout=20).json()
            wb = Workbook()
            ws = wb.active
            ws.title = "الملخص"
            ws.append(["البيان", "القيمة"])
            for key, label in [
                ("records_count", "مجموع السطور"),
                ("reports_count", "عدد التقارير"),
                ("cars_count", "السيارات"),
                ("motorcycles_count", "الدراجات النارية"),
                ("tricycles_count", "الدراجات الثلاثية"),
                ("distinct_vehicle_numbers", "أرقام المركبات المختلفة"),
                ("repeat_vehicles_count", "المركبات المتكررة"),
            ]:
                ws.append([label, data.get("summary", {}).get(key, 0)])

            ws2 = wb.create_sheet("المخالفات")
            ws2.append(["نوع المخالفة", "العدد"])
            for row in data.get("violations", []):
                ws2.append([row.get("name", ""), row.get("count", 0)])

            ws3 = wb.create_sheet("فئات المركبات")
            ws3.append(["فئة المركبة", "العدد"])
            for row in data.get("vehicle_categories", []):
                ws3.append([row.get("name", ""), row.get("count", 0)])

            ws4 = wb.create_sheet("المركبات المتكررة")
            ws4.append(["رقم المركبة", "عدد التكرار"])
            for row in data.get("repeat_vehicles", []):
                ws4.append([row.get("vehicle_number", ""), row.get("count", 0)])

            default_name = f"statistics_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            save_path = filedialog.asksaveasfilename(
                title="حفظ ملف Excel",
                defaultextension=".xlsx",
                initialdir=str(EXPORTS_DIR),
                initialfile=default_name,
                filetypes=[("Excel Workbook", "*.xlsx")],
            )
            if not save_path:
                return
            wb.save(save_path)
            messagebox.showinfo("نجاح", f"تم حفظ ملف الإحصائيات:\n{save_path}")
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذر تصدير الإحصائيات إلى Excel:\n{e}")

    def export_last_report_to_pdf(self):
        if not self.last_report_path or not self.last_report_path.exists():
            reports = sorted(REPORTS_DIR.glob("report_*.html"), key=lambda p: p.stat().st_mtime, reverse=True)
            if not reports:
                messagebox.showwarning("تنبيه", "لا يوجد تقرير محفوظ لتصديره.")
                return
            self.last_report_path = reports[0]
        messagebox.showinfo(
            "PDF",
            "لفتح التقرير ثم حفظه بصيغة PDF:\n1) سيفتح التقرير في المتصفح.\n2) اضغط Ctrl+P.\n3) اختر حفظ كملف PDF.",
        )
        webbrowser.open(self.last_report_path.resolve().as_uri())

    def refresh_all(self):
        self.load_lists()
        self.load_records()
        self.load_reports_archive()
        self.run_statistics()

    def clear_form(self, keep_lists=False):
        self.editing_record_id = None
        self.editing_report_id = None
        self.editing_report_number = None
        self.editing_report_date = ""
        self.receipt_number.delete(0, tk.END)
        self.vehicle_name.set("")
        self.vehicle_number.delete(0, tk.END)
        self.violation.set("")
        self.place.set("")
        self.inspector_listbox.selection_clear(0, tk.END)
        now = datetime.now()
        nearest_min = (now.minute // 15) * 15
        self.entry_time.set(f"{now.hour:02d}:{nearest_min:02d}")
        self.entry_date.delete(0, tk.END)
        self.entry_date.insert(0, datetime.now().strftime("%Y-%m-%d"))
        if not keep_lists:
            self.receipt_type.set("")
            self.vehicle_category.set("")


if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    app.clear_form(keep_lists=True)
    root.mainloop()
