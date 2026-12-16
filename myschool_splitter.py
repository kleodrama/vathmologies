import datetime
import re
import webbrowser
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
import customtkinter as ctk
import xlrd
import xlwt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection

# ==============================================================================
# ΣΤΟΙΧΕΙΑ ΕΦΑΡΜΟΓΗΣ & ΔΗΜΙΟΥΡΓΟΥ (Συμπληρώστε τα στοιχεία σας εδώ)
# ==============================================================================

APP_TITLE = "Διαχείριση Βαθμολογιών myschool"
APP_VERSION = "1.1"
APP_RELEASE_DATE = "Νοέμβριος 2026"

APP_INFO = {
    "creator_name": "Ξενιτίδης Κλεάνθης - ΠΕ03",
    "creator_role": "Μαθηματικός",
    "school_name": "Μουσικό Σχολείο Δράμας",
    "school_email": "mail@gym-mous-dramas.dra.sch.gr",
    "creator_email": "kxenitidis@sch.gr",
    "school_website": "https://lyk-mous-dramas.dra.sch.gr/",
    "license": "Ελεύθερο Λογισμικό για Σχολική Χρήση",
    # Βάλτε εδώ τα 2 URLs όταν ανεβάσετε τα εγχειρίδια
    "url_full_manual": "https://grafis.sch.gr/index.php/s/SHMZxQPnm5DCM8C",
    "url_quick_manual": "https://grafis.sch.gr/index.php/s/r5Gi7EHR3NHLJCz",
}

DEFAULT_EXCEL_INSTRUCTIONS = (
    "📌 ΟΔΗΓΙΕΣ ΣΥΜΠΛΗΡΩΣΗΣ ΒΑΘΜΟΛΟΓΙΑΣ:\n"
    "1. Επιτρεπτές τιμές: Αριθμοί από 0 έως 20, ακέραιοι ή με ένα (1) το πολύ δεκαδικό ψηφίο (π.χ. 15, 18,5, 20).\n"
    "2. Υποδιαστολή: Χρησιμοποιήστε κόμμα (,) για τα δεκαδικά (π.χ. 18,5). Αν πληκτρολογηθεί τελεία (π.χ. 18.5), μετατρέπεται αυτόματα σε κόμμα κατά τη συνένωση.\n"
    "3. Μαθητής που δεν κρίθηκε: Αν δεν έχετε προλάβει να κρίνετε κάποιον μαθητή, συμπληρώστε το κεφαλαίο γράμμα Δ.\n"
    "4. Προστασία φύλλου: Όλα τα κελιά είναι κλειδωμένα εκτός από τη στήλη «Βαθμός» (κίτρινα κελιά)."
)

INSTRUCTIONS_CONFIG_FILE = Path(__file__).resolve().parent / "custom_instructions.txt"

CHANGELOG = [
    (
        "Έκδοση 1.1",
        [
            "Προσθήκη πλαισίου ζωντανής επεξεργασίας των οδηγιών που εμφανίζονται κάτω από τον πίνακα στα αρχεία Excel (.xlsx) των καθηγητών.",
            "Δυνατότητα μόνιμης αποθήκευσης προσαρμοσμένων οδηγιών (custom_instructions.txt) και κουμπί άμεσης επαναφοράς στις προεπιλεγμένες οδηγίες."
        ]
    ),
    (
        "Έκδοση 1.0 (Αρχική Έκδοση)",
        [
            "Ανάγνωση πολλαπλών αρχείων αναφορών βαθμολογίας myschool (.xls) από όλες τις τάξεις (Γυμνάσιο & Λύκειο).",
            "Αυτόματος διαχωρισμός και δημιουργία φακέλων ανά διδάσκοντα εκπαιδευτικό με μορφοποιημένα και κλειδωμένα αρχεία (.xlsx).",
            "Προβολή λίστας τμημάτων/μαθημάτων και μαθητών (με Αριθμό Μητρώου) και δυνατότητα επεξεργασίας αναθέσεων καθηγητών.",
            "Δημιουργία κενών φακέλων παραλαβής και εκτυπώσιμων λιστών ελέγχου (Checklists) σε μορφή Excel (.xlsx) και Markdown (.md).",
            "Αυτόματη συνένωση συμπληρωμένων βαθμολογιών (.xlsx) στον συγκεντρωτικό πίνακα κάθε τάξης του myschool (.xls).",
            "Αλάνθαστη ταυτοποίηση μαθητών μέσω Αριθμού Μητρώου (Α.Μ.) και αυτόματο φιλτράρισμα ανά Τάξη/Βαθμίδα.",
            "Υποστήριξη βαθμών 0-20 (με έως 1 δεκαδικό ψηφίο), αυτόματη μετατροπή τελείας (.) σε κόμμα (,) και υποστήριξη του 'Δ' (Δεν κρίθηκε).",
            "Προσθήκη καρτέλας 'Σχετικά' με στοιχεία εφαρμογής, συνδέσμους εγχειριδίων και ιστορικό εκδόσεων."
        ]
    ),
]

# Ρυθμίσεις εμφάνισης CustomTkinter
ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


def sanitize_filename(name: str) -> str:
    """Καθαρίζει ονόματα αρχείων/φακέλων ώστε να είναι συμβατά με Windows & Linux."""
    cleaned = re.sub(r'[\\/*?:"<>|]', '-', str(name)).strip()
    cleaned = re.sub(r'\s+', ' ', cleaned)
    return cleaned.rstrip('.')


def clean_am(val) -> str:
    """Κανονικοποιεί τον Αριθμό Μητρώου (Α.Μ.) σε καθαρό string (π.χ. 2383.0 -> '2383')."""
    if val is None:
        return ""
    if isinstance(val, (int, float)):
        if int(val) == 0:
            return ""
        return str(int(val))
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def detect_vathmida(text_items: list[str]) -> str:
    """Εντοπίζει αν πρόκειται για Γυμνάσιο ή Λύκειο από τα ονόματα τμημάτων/μαθημάτων."""
    combined = " ".join(text_items).upper()
    if "ΓΥΜΝ" in combined:
        return "Γυμνασίου"
    if "ΛΥΚ" in combined or "ΓΕΛ" in combined:
        return "Λυκείου"
    return ""


def normalize_taxi_letter(taxi_str: str, tmima_str: str = "") -> str:
    """Κανονικοποιεί το γράμμα της τάξης σε κεφαλαίο ελληνικό Α, Β ή Γ."""
    t = taxi_str.strip().upper()
    if not t and tmima_str:
        t = tmima_str.strip()[:1].upper()
    mapping = {"A": "Α", "B": "Β", "Α": "Α", "Β": "Β", "Γ": "Γ"}
    return mapping.get(t[:1], t)


def validate_and_normalize_grade(val) -> tuple[str | None, bool, str | None, bool]:
    """
    Ελέγχει και κανονικοποιεί την τιμή του βαθμού κατά τη συνένωση:
    - Επιτρέπονται αριθμοί 0 έως 20 με έως 1 δεκαδικό ψηφίο (υποδιαστολή με κόμμα ',').
    - Αν υπάρχει τελεία '.', μετατρέπεται αυτόματα σε κόμμα ','.
    - Επιτρέπεται το γράμμα 'Δ' (μαθητής που δεν κρίθηκε).
    """
    if val is None:
        return None, True, None, False

    if isinstance(val, (datetime.datetime, datetime.date)):
        if 0 <= val.day <= 20 and 1 <= val.month <= 9:
            return f"{val.day},{val.month}", True, None, True
        return str(val), False, f"Μη έγκυρη τιμή ημερομηνίας ({val})", False

    s = str(val).strip()
    if not s:
        return None, True, None, False

    if s in ("Δ", "δ", "D", "d"):
        return "Δ", True, None, False

    had_dot = "." in s
    s_dot = s.replace(",", ".")

    try:
        num = float(s_dot)
    except ValueError:
        return s, False, f"Μη έγκυρη τιμή '{s}' (επιτρέπονται 0-20 με έως 1 δεκαδικό ή 'Δ')", False

    if num < 0 or num > 20:
        return s, False, f"Ο βαθμός '{s}' είναι εκτός ορίων (επιτρέπονται 0 έως 20)", False

    if "." in s_dot:
        int_part, dec_part = s_dot.split(".", 1)
        dec_stripped = dec_part.rstrip("0")
        if len(dec_stripped) > 1:
            return s, False, f"Ο βαθμός '{s}' έχει πάνω από ένα (1) δεκαδικό ψηφίο", False
        if len(dec_stripped) == 0:
            return str(int(round(num))), True, None, False
        return f"{int(float(int_part))},{dec_stripped}", True, None, had_dot

    return str(int(round(num))), True, None, False


# ==============================================================================
# ΛΟΓΙΚΗ ΦΑΣΗΣ 1: ΑΝΑΓΝΩΣΗ ΑΝΑΦΟΡΩΝ MYSCHOOL & ΔΗΜΙΟΥΡΓΙΑ .XLSX ΚΑΘΗΓΗΤΩΝ
# ==============================================================================

def _first_non_empty_after(sheet, r: int, start_col: int = 1) -> str:
    """Επιστρέφει την πρώτη μη κενή τιμή στη γραμμή r από τη στήλη start_col και δεξιά."""
    for c in range(start_col, sheet.ncols):
        val = str(sheet.cell_value(r, c)).strip()
        if val:
            return val
    return ""


def parse_myschool_xls(filepaths: list[str]) -> list[dict]:
    """
    Διαβάζει ένα ή περισσότερα αρχεία αναφορών .xls του myschool (με ή χωρίς Αρ. μητρώου)
    και επιστρέφει λίστα με όλα τα μπλοκ (Τμήμα, Τάξη/Βαθμίδα, Μάθημα, Καθηγητές, Περίοδος, Μαθητές).
    """
    blocks = []
    for fp in filepaths:
        wb = xlrd.open_workbook(fp)
        for sheet_name in wb.sheet_names():
            sheet = wb.sheet_by_name(sheet_name)
            file_blocks = []
            curr_block = None
            in_students = False
            col_map = {}

            for r in range(sheet.nrows):
                c0 = str(sheet.cell_value(r, 0)).strip()
                row_strs = [str(sheet.cell_value(r, c)).strip() for c in range(sheet.ncols)]

                if c0.startswith("Τμήμα:"):
                    if curr_block and curr_block.get("students"):
                        file_blocks.append(curr_block)
                    curr_block = {
                        "source_file": Path(fp).name,
                        "tmima": _first_non_empty_after(sheet, r, 1),
                        "taxi": "",
                        "taxi_full": "",
                        "mathima": "",
                        "kathigites_raw": "",
                        "kathigites": [],
                        "periodos": "",
                        "students": []
                    }
                    in_students = False

                elif c0.startswith("Τάξη Εγγραφής:"):
                    val_taxi = _first_non_empty_after(sheet, r, 1)
                    if curr_block is None or (curr_block.get("taxi") and curr_block.get("students")):
                        if curr_block and curr_block.get("students"):
                            file_blocks.append(curr_block)
                        curr_block = {
                            "source_file": Path(fp).name,
                            "tmima": "",
                            "taxi": val_taxi,
                            "taxi_full": "",
                            "mathima": "",
                            "kathigites_raw": "",
                            "kathigites": [],
                            "periodos": "",
                            "students": []
                        }
                        in_students = False
                    else:
                        curr_block["taxi"] = val_taxi

                elif c0.startswith("Μάθημα:") and curr_block is not None:
                    curr_block["mathima"] = _first_non_empty_after(sheet, r, 1)

                elif c0.startswith("Διδάσκοντες Εκπαιδευτικοί:") and curr_block is not None:
                    c_kath = _first_non_empty_after(sheet, r, 1)
                    curr_block["kathigites_raw"] = c_kath
                    k_list = [k.strip() for k in c_kath.split(",") if k.strip()]
                    curr_block["kathigites"] = k_list if k_list else ["ΧΩΡΙΣ_ΑΝΑΘΕΣΗ"]

                elif c0 == "Α/Α" and "Επώνυμο μαθητή" in row_strs and curr_block is not None:
                    if not curr_block["periodos"] and r > 0:
                        curr_block["periodos"] = _first_non_empty_after(sheet, r - 1, 1)

                    col_map = {"am": None, "eponymo": None, "onoma": None, "patronymo": None}
                    for c_idx, h_val in enumerate(row_strs):
                        if "μητρώου" in h_val.lower():
                            col_map["am"] = c_idx
                        elif h_val == "Επώνυμο μαθητή":
                            col_map["eponymo"] = c_idx
                        elif h_val == "Όνομα μαθητή":
                            col_map["onoma"] = c_idx
                        elif h_val == "Όνομα πατέρα":
                            col_map["patronymo"] = c_idx
                    in_students = True

                elif in_students and curr_block is not None:
                    val0 = sheet.cell_value(r, 0)
                    if isinstance(val0, (int, float)) and val0 > 0:
                        am_val = ""
                        if col_map.get("am") is not None:
                            am_val = clean_am(sheet.cell_value(r, col_map["am"]))
                        ep_val = row_strs[col_map["eponymo"]] if col_map.get("eponymo") is not None else ""
                        on_val = row_strs[col_map["onoma"]] if col_map.get("onoma") is not None else ""
                        pa_val = row_strs[col_map["patronymo"]] if col_map.get("patronymo") is not None else ""

                        curr_block["students"].append({
                            "aa": int(val0),
                            "am": am_val,
                            "eponymo": ep_val,
                            "onoma": on_val,
                            "patronymo": pa_val
                        })
                    elif all(x == "" for x in row_strs):
                        in_students = False

            if curr_block and curr_block.get("students"):
                file_blocks.append(curr_block)

            file_vathmida = detect_vathmida(
                [b["tmima"] for b in file_blocks] + [b["mathima"] for b in file_blocks]
            )

            for b in file_blocks:
                vath = detect_vathmida([b["tmima"], b["mathima"]]) or file_vathmida
                t_letter = normalize_taxi_letter(b["taxi"], b["tmima"])
                b["taxi_full"] = f"{t_letter} {vath}".strip()
                if not b["tmima"]:
                    b["tmima"] = f"Τάξη {b['taxi_full']}"
                blocks.append(b)

    return blocks


def create_teacher_xlsx(
    block: dict,
    teacher_name: str,
    output_root: Path,
    instructions_text: str = DEFAULT_EXCEL_INSTRUCTIONS
) -> Path:
    """
    Δημιουργεί τον φάκελο του καθηγητή και το μορφοποιημένο αρχείο .xlsx
    συμπεριλαμβάνοντας τη στήλη 'Αρ. μητρώου' και τις προσαρμοσμένες οδηγίες.
    """
    safe_teacher = sanitize_filename(teacher_name)
    teacher_dir = output_root / safe_teacher
    teacher_dir.mkdir(parents=True, exist_ok=True)

    safe_tmima = sanitize_filename(block["tmima"])
    safe_mathima = sanitize_filename(block["mathima"])
    filepath = teacher_dir / f"{safe_tmima}_{safe_mathima}.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Βαθμολογία"

    label_font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    val_font = Font(name="Calibri", size=11, bold=False)
    val_bold_font = Font(name="Calibri", size=11, bold=True)
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    instr_title_font = Font(name="Calibri", size=10, bold=True, color="7F6000")
    instr_font = Font(name="Calibri", size=10, bold=False, color="333333")

    info_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    grade_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    instr_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    thin_side = Side(border_style="thin", color="BFBFBF")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    tmima_display = block["tmima"]
    if block.get("taxi_full") and block["taxi_full"] not in tmima_display:
        tmima_display = f"{block['tmima']} [{block['taxi_full']}]"

    total_cols = 6  # Α/Α, Αρ. μητρώου, Επώνυμο μαθητή, Όνομα μαθητή, Όνομα πατέρα, Βαθμός

    # 1. Κεφαλίδα Πληροφοριών (Γραμμές 1 έως 4)
    info_rows = [
        ("Μάθημα:", block["mathima"]),
        ("Τμήμα / Τάξη:", tmima_display),
        ("Καθηγητής:", teacher_name),
        ("Βαθμολογική Περίοδος:", block["periodos"] or "Α Τετράμηνο")
    ]

    for idx, (label, val) in enumerate(info_rows, start=1):
        ws.row_dimensions[idx].height = 20
        ws.cell(row=idx, column=1, value=label)
        ws.cell(row=idx, column=2, value=val)
        ws.merge_cells(start_row=idx, start_column=1, end_row=idx, end_column=2)
        ws.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=total_cols)
        ws.cell(row=idx, column=3, value=val)

        ws.cell(row=idx, column=1).font = label_font
        ws.cell(row=idx, column=1).fill = info_fill
        ws.cell(row=idx, column=2).fill = info_fill
        ws.cell(row=idx, column=1).alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(row=idx, column=3).font = val_bold_font
        ws.cell(row=idx, column=3).alignment = Alignment(horizontal="left", vertical="center")

        for c in range(1, total_cols + 1):
            ws.cell(row=idx, column=c).border = border_all
            ws.cell(row=idx, column=c).protection = Protection(locked=True)

    # 2. Επικεφαλίδες Πίνακα Μαθητών (Γραμμή 6)
    headers = ["Α/Α", "Αρ. μητρώου", "Επώνυμο μαθητή", "Όνομα μαθητή", "Όνομα πατέρα", "Βαθμός"]
    header_row = 6
    ws.row_dimensions[header_row].height = 24
    for col_idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(
            horizontal="center" if col_idx in (1, 2, 6) else "left",
            vertical="center"
        )
        cell.border = border_all
        cell.protection = Protection(locked=True)

    # 3. Εγγραφή Μαθητών (Από Γραμμή 7 και κάτω)
    start_row = 7
    num_students = len(block["students"])
    last_student_row = start_row + num_students - 1

    for s_idx, st in enumerate(block["students"]):
        r = start_row + s_idx
        ws.row_dimensions[r].height = 20
        am_num = int(st["am"]) if str(st.get("am", "")).isdigit() else st.get("am", "")
        row_values = [st["aa"], am_num, st["eponymo"], st["onoma"], st["patronymo"], ""]

        for c_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row=r, column=c_idx, value=val)
            cell.font = val_font
            cell.border = border_all

            if c_idx in (1, 2):
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.protection = Protection(locked=True)
            elif c_idx == 6:
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.fill = grade_fill
                cell.protection = Protection(locked=False)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
                cell.protection = Protection(locked=True)

    # 4. Πλαίσιο Οδηγιών κάτω από τον πίνακα (Δυναμικό από το πλαίσιο της εφαρμογής)
    custom_lines = [line.strip() for line in instructions_text.strip().splitlines() if line.strip()]
    if custom_lines:
        instr_start_row = last_student_row + 2
        for offset, text_line in enumerate(custom_lines):
            r_curr = instr_start_row + offset
            font_style = instr_title_font if offset == 0 else instr_font
            # Δυναμικό ύψος γραμμής αν η οδηγία είναι μεγάλη ώστε να μη κόβεται στην αναδίπλωση
            ws.row_dimensions[r_curr].height = 22 if len(text_line) <= 115 else 34
            ws.merge_cells(start_row=r_curr, start_column=1, end_row=r_curr, end_column=total_cols)
            cell = ws.cell(row=r_curr, column=1, value=text_line)
            cell.font = font_style
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            for c in range(1, total_cols + 1):
                c_cell = ws.cell(row=r_curr, column=c)
                c_cell.fill = instr_fill
                c_cell.border = border_all
                c_cell.protection = Protection(locked=True)

    # 5. Ρύθμιση Πλάτους Στηλών & Κλείδωμα Φύλλου
    col_widths = {1: 8, 2: 14, 3: 28, 4: 24, 5: 20, 6: 14}
    for col_idx, width in col_widths.items():
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width

    ws.protection.sheet = True
    ws.protection.enable()

    wb.save(filepath)
    return filepath


def create_empty_folders_and_checklists(blocks: list[dict], target_dir: Path) -> tuple[int, Path, Path]:
    """
    Δημιουργεί:
    1. Κενούς φακέλους για όλους τους καθηγητές (για υποδοχή συμπληρωμένων αρχείων).
    2. Εκτυπώσιμο αρχείο Excel (Λίστα_Ελέγχου_Παραλαβής.xlsx) με 2 φύλλα.
    3. Αρχείο Markdown (Λίστα_Ελέγχου_Παραλαβής.md) με checkboxes (- [ ]).
    """
    target_dir.mkdir(parents=True, exist_ok=True)

    teacher_map: dict[str, list[dict]] = {}
    for b in blocks:
        tmima = b.get("tmima", "")
        taxi_full = b.get("taxi_full", "")
        mathima = b.get("mathima", "")
        count = len(b.get("students", []))
        for t in b.get("kathigites", []):
            teacher_map.setdefault(t, []).append({
                "tmima": tmima,
                "taxi_full": taxi_full,
                "mathima": mathima,
                "count": count
            })

    sorted_teachers = sorted(teacher_map.keys())

    for t in sorted_teachers:
        safe_t = sanitize_filename(t)
        (target_dir / safe_t).mkdir(parents=True, exist_ok=True)

    md_path = target_dir / "Λίστα_Ελέγχου_Παραλαβής.md"
    total_files = sum(len(v) for v in teacher_map.values())
    md_lines = [
        "# 📋 Λίστα Ελέγχου Παραλαβής Βαθμολογιών",
        "",
        f"**Σύνολο Καθηγητών:** {len(sorted_teachers)} | **Σύνολο Αρχείων/Τμημάτων:** {total_files}",
        "",
        "---",
        ""
    ]
    for idx, t in enumerate(sorted_teachers, start=1):
        courses = teacher_map[t]
        md_lines.append(f"### {idx}. {t} ({len(courses)} αρχεία)")
        for c in courses:
            tm_str = (
                f"{c['tmima']} ({c['taxi_full']})"
                if c["taxi_full"] and c["taxi_full"] not in c["tmima"]
                else c["tmima"]
            )
            md_lines.append(f"- [ ] **{tm_str}** — {c['mathima']} *({c['count']} μαθ.)*")
        md_lines.append("")

    md_path.write_text("\n".join(md_lines), encoding="utf-8")

    xlsx_path = target_dir / "Λίστα_Ελέγχου_Παραλαβής.xlsx"
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "Αναλυτική Λίστα Ελέγχου"
    ws2 = wb.create_sheet(title="Σύνοψη ανά Καθηγητή")

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    bold_font = Font(name="Calibri", size=10, bold=True)
    reg_font = Font(name="Calibri", size=10, bold=False)
    check_font = Font(name="Calibri", size=13, bold=False)
    alt_fill = PatternFill(start_color="F2F4F8", end_color="F2F4F8", fill_type="solid")
    thin_side = Side(border_style="thin", color="BFBFBF")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    headers1 = ["Α/Α", "Καθηγητής", "Τμήμα / Τάξη", "Μάθημα", "Μαθ.", "Παρέδωσε (✓)", "Ημ/νία / Παρατηρήσεις"]
    ws1.row_dimensions[1].height = 24
    for col_idx, h in enumerate(headers1, start=1):
        cell = ws1.cell(row=1, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center" if col_idx in (1, 5, 6) else "left", vertical="center")
        cell.border = border_all

    row_curr = 2
    aa_counter = 1
    for t_idx, t in enumerate(sorted_teachers):
        use_alt = (t_idx % 2 == 1)
        for c in teacher_map[t]:
            ws1.row_dimensions[row_curr].height = 20
            tm_str = (
                f"{c['tmima']} ({c['taxi_full']})"
                if c["taxi_full"] and c["taxi_full"] not in c["tmima"]
                else c["tmima"]
            )
            vals = [aa_counter, t, tm_str, c["mathima"], c["count"], "☐", ""]
            for col_idx, v in enumerate(vals, start=1):
                cell = ws1.cell(row=row_curr, column=col_idx, value=v)
                cell.font = check_font if col_idx == 6 else (bold_font if col_idx == 2 else reg_font)
                if use_alt:
                    cell.fill = alt_fill
                cell.border = border_all
                cell.alignment = Alignment(
                    horizontal="center" if col_idx in (1, 5, 6) else "left",
                    vertical="center"
                )
            row_curr += 1
            aa_counter += 1

    widths1 = {1: 6, 2: 28, 3: 20, 4: 38, 5: 7, 6: 15, 7: 22}
    for col_idx, w in widths1.items():
        ws1.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = w
    ws1.print_title_rows = "1:1"

    headers2 = ["Α/Α", "Καθηγητής", "Πλήθος Αρχείων", "Τμήματα / Μαθήματα", "Παρέδωσε Όλα (✓)", "Παρατηρήσεις"]
    ws2.row_dimensions[1].height = 24
    for col_idx, h in enumerate(headers2, start=1):
        cell = ws2.cell(row=1, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center" if col_idx in (1, 3, 5) else "left", vertical="center")
        cell.border = border_all

    for idx, t in enumerate(sorted_teachers, start=1):
        r = idx + 1
        ws2.row_dimensions[r].height = 22
        courses = teacher_map[t]
        summary_courses = ", ".join(f"{c['tmima']} ({c['mathima']})" for c in courses)
        vals = [idx, t, len(courses), summary_courses, "☐", ""]
        for col_idx, v in enumerate(vals, start=1):
            cell = ws2.cell(row=r, column=col_idx, value=v)
            cell.font = check_font if col_idx == 5 else (bold_font if col_idx == 2 else reg_font)
            if idx % 2 == 0:
                cell.fill = alt_fill
            cell.border = border_all
            cell.alignment = Alignment(
                horizontal="center" if col_idx in (1, 3, 5) else "left",
                vertical="center",
                wrap_text=(col_idx == 4)
            )

    widths2 = {1: 6, 2: 28, 3: 16, 4: 52, 5: 18, 6: 22}
    for col_idx, w in widths2.items():
        ws2.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = w
    ws2.print_title_rows = "1:1"

    wb.save(xlsx_path)
    return len(sorted_teachers), md_path, xlsx_path


def extract_xlsx_taxi_full(tmima_cell_str: str, mathima_str: str) -> str:
    """Εξάγει την Τάξη/Βαθμίδα (π.χ. 'Α Γυμνασίου') από το κελί Τμήματος/Τάξης του .xlsx."""
    m = re.search(r'\[(.+?)\]', tmima_cell_str)
    if m:
        return m.group(1).strip()

    vath = detect_vathmida([tmima_cell_str, mathima_str])
    clean_tm = tmima_cell_str.replace("Τάξη", "").strip()
    t_letter = normalize_taxi_letter("", clean_tm)
    if t_letter in ("Α", "Β", "Γ") and vath:
        return f"{t_letter} {vath}"
    return ""


# ==============================================================================
# ΛΟΓΙΚΗ ΦΑΣΗΣ 2: ΑΝΑΓΝΩΣΗ ΠΡΟΤΥΠΟΥ MYSCHOOL (π.χ. 187.xls) & ΣΥΝΕΝΩΣΗ ΜΕ Α.Μ.
# ==============================================================================

class MasterMyschoolModel:
    """Διαχειρίζεται το πρότυπο αρχείο .xls του myschool (π.χ. 187 testing.xls)."""

    def __init__(self, filepath: str):
        self.filepath = filepath
        self.wb_rd = xlrd.open_workbook(filepath, formatting_info=True)
        self.sheet_rd = self.wb_rd.sheet_by_index(0)

        self.subjects: list[tuple[int, str]] = []
        self.subject_to_col: dict[str, int] = {}

        for c in range(4, self.sheet_rd.ncols):
            subj = str(self.sheet_rd.cell_value(2, c)).strip()
            if subj:
                self.subjects.append((c, subj))
                self.subject_to_col[subj] = c

        raw_taxi = str(self.sheet_rd.cell_value(1, 0)).strip()
        taxi_letter = normalize_taxi_letter(raw_taxi)
        vathmida = detect_vathmida([s for _, s in self.subjects])
        self.taxi_full = f"{taxi_letter} {vathmida}".strip()

        self.students: list[dict] = []
        self.am_to_row: dict[str, int] = {}
        self.student_to_row: dict[tuple[str, str], int] = {}

        for r in range(3, self.sheet_rd.nrows):
            ep = str(self.sheet_rd.cell_value(r, 2)).strip()
            on = str(self.sheet_rd.cell_value(r, 3)).strip()
            if not ep and not on:
                continue
            aa_val = self.sheet_rd.cell_value(r, 0)
            am_str = clean_am(self.sheet_rd.cell_value(r, 1))
            aa = int(aa_val) if isinstance(aa_val, (int, float)) else aa_val
            am_disp = int(am_str) if am_str.isdigit() else am_str

            self.students.append({
                "row": r,
                "aa": aa,
                "am": am_disp,
                "am_str": am_str,
                "eponymo": ep,
                "onoma": on
            })
            if am_str:
                self.am_to_row[am_str] = r
            self.student_to_row[(ep, on)] = r

        self.grades: dict[tuple[int, int], dict] = {}

        for st in self.students:
            r = st["row"]
            for c, _ in self.subjects:
                norm_val, ok, _, _ = validate_and_normalize_grade(self.sheet_rd.cell_value(r, c))
                if ok and norm_val is not None:
                    self.grades[(r, c)] = {
                        "grade": norm_val,
                        "teacher": "(Υπήρχε στο αρχείο)",
                        "tmima": "-"
                    }

    def save_to_xls(self, target_path: str):
        wb_wt = xlwt.Workbook(encoding="utf-8")
        ws_wt = wb_wt.add_sheet(self.sheet_rd.name, cell_overwrite_ok=True)

        style_header_taxi = xlwt.easyxf("font: name Arial, height 160; align: horiz left")
        style_headers = xlwt.easyxf("font: name Arial, height 160; align: horiz left")
        style_int_right = xlwt.easyxf("font: name Arial, height 160; align: horiz right", num_format_str="0")
        style_text_left = xlwt.easyxf("font: name Arial, height 160; align: horiz left", num_format_str="@")
        style_grade = xlwt.easyxf("font: name Arial, height 160; align: horiz left")

        merged_ranges = self.sheet_rd.merged_cells
        non_top_left_merged = set()
        top_left_merged_map = {}
        for (rlo, rhi, clo, chi) in merged_ranges:
            top_left_merged_map[(rlo, clo)] = (rlo, rhi - 1, clo, chi - 1)
            for rr in range(rlo, rhi):
                for cc in range(clo, chi):
                    if (rr, cc) != (rlo, clo):
                        non_top_left_merged.add((rr, cc))

        for r in range(self.sheet_rd.nrows):
            for c in range(self.sheet_rd.ncols):
                if (r, c) in non_top_left_merged:
                    continue

                if (r, c) in self.grades:
                    val = self.grades[(r, c)]["grade"]
                else:
                    val = self.sheet_rd.cell_value(r, c)
                    ctype = self.sheet_rd.cell_type(r, c)
                    if ctype == xlrd.XL_CELL_NUMBER and isinstance(val, float) and val.is_integer():
                        val = int(val)

                if r == 1:
                    st_xf = style_header_taxi
                elif r == 2:
                    st_xf = style_headers
                elif r >= 3 and c in (0, 1):
                    st_xf = style_int_right
                elif r >= 3 and c in (2, 3):
                    st_xf = style_text_left
                else:
                    st_xf = style_grade

                if (r, c) in top_left_merged_map:
                    r1, r2, c1, c2 = top_left_merged_map[(r, c)]
                    if val != "":
                        ws_wt.write_merge(r1, r2, c1, c2, val, st_xf)
                    else:
                        ws_wt.merge(r1, r2, c1, c2)
                else:
                    if val != "":
                        ws_wt.write(r, c, val, st_xf)

        wb_wt.save(target_path)


# ==============================================================================
# ΚΕΝΤΡΙΚΗ ΕΦΑΡΜΟΓΗ CUSTOMTKINTER (3 ΚΑΡΤΕΛΕΣ)
# ==============================================================================

class MyschoolGraderApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE} (v{APP_VERSION})")
        self.geometry("1280x780")
        self.minsize(1060, 660)

        self.blocks: list[dict] = []
        self.selected_block_idx: int | None = None

        self.master_model: MasterMyschoolModel | None = None
        self.selected_merge_col: int | None = None
        self.selected_merge_student_row: int | None = None
        self.loaded_xlsx_count = 0

        self._setup_treeview_style()
        self._build_tabs()

    def _setup_treeview_style(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", rowheight=26, font=("Calibri", 11))
        style.configure("Treeview.Heading", font=("Calibri", 11, "bold"))

    def _build_tabs(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.tabview = ctk.CTkTabview(self, corner_radius=8)
        self.tabview.grid(row=0, column=0, padx=12, pady=10, sticky="nsew")

        self.tab_split = self.tabview.add("1. Διαχωρισμός σε Φακέλους Καθηγητών")
        self.tab_merge = self.tabview.add("2. Συνένωση Βαθμών σε Αρχείο myschool (.xls)")
        self.tab_about = self.tabview.add("ℹ Σχετικά")

        self._build_tab_split(self.tab_split)
        self._build_tab_merge(self.tab_merge)
        self._build_tab_about(self.tab_about)

    # --------------------------------------------------------------------------
    # ΚΑΡΤΕΛΑ 1: ΔΙΑΧΩΡΙΣΜΟΣ ΣΕ ΦΑΚΕΛΟΥΣ ΚΑΘΗΓΗΤΩΝ
    # --------------------------------------------------------------------------
    def _build_tab_split(self, parent):
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(1, weight=1)

        top_frame = ctk.CTkFrame(parent, corner_radius=8)
        top_frame.grid(row=0, column=0, padx=6, pady=(6, 6), sticky="ew")
        top_frame.grid_columnconfigure(2, weight=1)

        btn_load = ctk.CTkButton(
            top_frame,
            text="📂 1. Επιλογή Αρχείων Αναφορών myschool (.xls)",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=38,
            command=self.load_split_files
        )
        btn_load.grid(row=0, column=0, padx=8, pady=10)

        btn_clear = ctk.CTkButton(
            top_frame,
            text="🗑 Καθαρισμός",
            width=105,
            height=38,
            fg_color="#555555",
            hover_color="#333333",
            command=self.clear_split_files
        )
        btn_clear.grid(row=0, column=1, padx=(0, 8), pady=10)

        self.lbl_split_stats = ctk.CTkLabel(
            top_frame,
            text="Δεν έχουν φορτωθεί αρχεία αναφορών.",
            font=ctk.CTkFont(size=12)
        )
        self.lbl_split_stats.grid(row=0, column=2, padx=8, pady=10, sticky="w")

        btn_prep_empty = ctk.CTkButton(
            top_frame,
            text="📋 Κενοί Φάκελοι & Λίστα Ελέγχου (.xlsx/.md)",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#6A1B9A",
            hover_color="#4A148C",
            height=38,
            command=self.generate_empty_folders_and_checklist
        )
        btn_prep_empty.grid(row=0, column=3, padx=6, pady=10)

        btn_export = ctk.CTkButton(
            top_frame,
            text="🚀 2. Εξαγωγή Φακέλων Καθηγητών (.xlsx)",
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#2E7D32",
            hover_color="#1B5E20",
            height=38,
            command=self.export_all_folders
        )
        btn_export.grid(row=0, column=4, padx=8, pady=10)

        main_frame = ctk.CTkFrame(parent, fg_color="transparent")
        main_frame.grid(row=1, column=0, padx=6, pady=4, sticky="nsew")
        main_frame.grid_columnconfigure(0, weight=2)
        main_frame.grid_columnconfigure(1, weight=3)
        main_frame.grid_rowconfigure(0, weight=1)

        left_panel = ctk.CTkFrame(main_frame, corner_radius=8)
        left_panel.grid(row=0, column=0, padx=(0, 6), pady=0, sticky="nsew")
        left_panel.grid_columnconfigure(0, weight=1)
        left_panel.grid_rowconfigure(2, weight=1)

        ctk.CTkLabel(
            left_panel,
            text="Λίστα Τμημάτων & Μαθημάτων",
            font=ctk.CTkFont(size=15, weight="bold")
        ).grid(row=0, column=0, padx=10, pady=(10, 4), sticky="w")

        self.split_search_var = tk.StringVar()
        self.split_search_var.trace_add("write", lambda *_: self.refresh_course_list())
        ctk.CTkEntry(
            left_panel,
            placeholder_text="🔍 Αναζήτηση τμήματος, τάξης, μαθήματος ή καθηγητή...",
            textvariable=self.split_search_var
        ).grid(row=1, column=0, padx=10, pady=6, sticky="ew")

        list_container = ctk.CTkFrame(left_panel, fg_color="transparent")
        list_container.grid(row=2, column=0, padx=10, pady=(0, 10), sticky="nsew")
        list_container.grid_columnconfigure(0, weight=1)
        list_container.grid_rowconfigure(0, weight=1)

        self.course_tree = ttk.Treeview(
            list_container,
            columns=("tmima", "taxi", "mathima", "kathigites", "count"),
            show="headings",
            selectmode="browse"
        )
        self.course_tree.heading("tmima", text="Τμήμα")
        self.course_tree.heading("taxi", text="Τάξη")
        self.course_tree.heading("mathima", text="Μάθημα")
        self.course_tree.heading("kathigites", text="Καθηγητής/ές")
        self.course_tree.heading("count", text="Μαθ.")

        self.course_tree.column("tmima", width=85, anchor="center")
        self.course_tree.column("taxi", width=95, anchor="center")
        self.course_tree.column("mathima", width=165, anchor="w")
        self.course_tree.column("kathigites", width=145, anchor="w")
        self.course_tree.column("count", width=40, anchor="center")

        course_scroll = ttk.Scrollbar(list_container, orient="vertical", command=self.course_tree.yview)
        self.course_tree.configure(yscrollcommand=course_scroll.set)
        self.course_tree.grid(row=0, column=0, sticky="nsew")
        course_scroll.grid(row=0, column=1, sticky="ns")
        self.course_tree.bind("<<TreeviewSelect>>", self.on_course_select)

        # Δεξί Πάνελ: Στοιχεία Μαθήματος, Λίστα Μαθητών & Πλαίσιο Οδηγιών Excel
        right_panel = ctk.CTkFrame(main_frame, corner_radius=8)
        right_panel.grid(row=0, column=1, padx=(6, 0), pady=0, sticky="nsew")
        right_panel.grid_columnconfigure(0, weight=1)
        right_panel.grid_rowconfigure(2, weight=3)
        right_panel.grid_rowconfigure(3, weight=2)

        info_box = ctk.CTkFrame(right_panel, corner_radius=6)
        info_box.grid(row=0, column=0, padx=10, pady=(10, 6), sticky="ew")
        info_box.grid_columnconfigure(1, weight=1)

        self.lbl_detail_header = ctk.CTkLabel(
            info_box,
            text="Επιλέξτε ένα μάθημα από αριστερά για προεπισκόπηση",
            font=ctk.CTkFont(size=14, weight="bold"),
            anchor="w"
        )
        self.lbl_detail_header.grid(row=0, column=0, columnspan=3, padx=10, pady=(8, 4), sticky="ew")

        ctk.CTkLabel(info_box, text="Καθηγητής/ές (,):").grid(row=1, column=0, padx=10, pady=8, sticky="w")
        self.entry_teacher = ctk.CTkEntry(info_box)
        self.entry_teacher.grid(row=1, column=1, padx=6, pady=8, sticky="ew")

        ctk.CTkButton(
            info_box,
            text="Ενημέρωση",
            width=100,
            command=self.update_selected_teacher
        ).grid(row=1, column=2, padx=10, pady=8)

        ctk.CTkLabel(
            right_panel,
            text="Προβολή Λίστας Μαθητών (με Αριθμό Μητρώου)",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=1, column=0, padx=10, pady=(2, 4), sticky="w")

        student_container = ctk.CTkFrame(right_panel, fg_color="transparent")
        student_container.grid(row=2, column=0, padx=10, pady=(0, 6), sticky="nsew")
        student_container.grid_columnconfigure(0, weight=1)
        student_container.grid_rowconfigure(0, weight=1)

        self.student_tree = ttk.Treeview(
            student_container,
            columns=("aa", "am", "eponymo", "onoma", "patronymo"),
            show="headings"
        )
        self.student_tree.heading("aa", text="Α/Α")
        self.student_tree.heading("am", text="Αρ. μητρώου")
        self.student_tree.heading("eponymo", text="Επώνυμο μαθητή")
        self.student_tree.heading("onoma", text="Όνομα μαθητή")
        self.student_tree.heading("patronymo", text="Όνομα πατέρα")

        self.student_tree.column("aa", width=50, anchor="center")
        self.student_tree.column("am", width=90, anchor="center")
        self.student_tree.column("eponymo", width=180, anchor="w")
        self.student_tree.column("onoma", width=150, anchor="w")
        self.student_tree.column("patronymo", width=130, anchor="w")

        st_scroll = ttk.Scrollbar(student_container, orient="vertical", command=self.student_tree.yview)
        self.student_tree.configure(yscrollcommand=st_scroll.set)
        self.student_tree.grid(row=0, column=0, sticky="nsew")
        st_scroll.grid(row=0, column=1, sticky="ns")

        # Πλαίσιο Επεξεργασίας Οδηγιών Excel (.xlsx)
        instr_frame = ctk.CTkFrame(right_panel, corner_radius=6)
        instr_frame.grid(row=3, column=0, padx=10, pady=(4, 10), sticky="nsew")
        instr_frame.grid_columnconfigure(0, weight=1)
        instr_frame.grid_rowconfigure(1, weight=1)

        instr_header = ctk.CTkFrame(instr_frame, fg_color="transparent")
        instr_header.grid(row=0, column=0, padx=8, pady=(6, 2), sticky="ew")
        instr_header.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            instr_header,
            text="📝 Οδηγίες Συμπλήρωσης στα αρχεία Excel (.xlsx) των Καθηγητών (Επεξεργάσιμες):",
            font=ctk.CTkFont(size=13, weight="bold"),
            anchor="w"
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkButton(
            instr_header,
            text="💾 Αποθήκευση Κειμένου",
            width=145,
            height=28,
            font=ctk.CTkFont(size=12),
            fg_color="#0277BD",
            hover_color="#01579B",
            command=self.save_custom_instructions
        ).grid(row=0, column=1, padx=(6, 4))

        ctk.CTkButton(
            instr_header,
            text="↺ Επαναφορά Προεπιλογής",
            width=165,
            height=28,
            font=ctk.CTkFont(size=12),
            fg_color="#555555",
            hover_color="#333333",
            command=self.reset_default_instructions
        ).grid(row=0, column=2, padx=(4, 0))

        self.txt_excel_instructions = ctk.CTkTextbox(
            instr_frame,
            height=115,
            font=ctk.CTkFont(size=12),
            wrap="word"
        )
        self.txt_excel_instructions.grid(row=1, column=0, padx=8, pady=(2, 8), sticky="nsew")
        self._load_initial_instructions()

    # --------------------------------------------------------------------------
    # ΚΑΡΤΕΛΑ 2: ΣΥΝΕΝΩΣΗ ΒΑΘΜΩΝ ΣΕ ΑΡΧΕΙΟ MYSCHOOL (.XLS)
    # --------------------------------------------------------------------------
    def _build_tab_merge(self, parent):
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(1, weight=1)

        top_frame = ctk.CTkFrame(parent, corner_radius=8)
        top_frame.grid(row=0, column=0, padx=6, pady=(6, 6), sticky="ew")
        top_frame.grid_columnconfigure(4, weight=1)

        btn_prep_empty2 = ctk.CTkButton(
            top_frame,
            text="📋 0. Κενοί Φάκελοι & Λίστα Ελέγχου",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#6A1B9A",
            hover_color="#4A148C",
            height=38,
            command=self.generate_empty_folders_and_checklist
        )
        btn_prep_empty2.grid(row=0, column=0, padx=6, pady=10)

        btn_select_master = ctk.CTkButton(
            top_frame,
            text="🎯 1. Αρχείο myschool (.xls)",
            font=ctk.CTkFont(size=12, weight="bold"),
            height=38,
            command=self.load_master_xls
        )
        btn_select_master.grid(row=0, column=1, padx=6, pady=10)

        btn_load_folder = ctk.CTkButton(
            top_frame,
            text="📁 2α. Φάκελος Καθηγητών",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#0277BD",
            hover_color="#01579B",
            height=38,
            command=self.load_teacher_folder
        )
        btn_load_folder.grid(row=0, column=2, padx=6, pady=10)

        btn_load_xlsx = ctk.CTkButton(
            top_frame,
            text="➕ 2β. Αρχεία (.xlsx)",
            font=ctk.CTkFont(size=12),
            fg_color="#0277BD",
            hover_color="#01579B",
            height=38,
            command=self.load_teacher_files_individual
        )
        btn_load_xlsx.grid(row=0, column=3, padx=6, pady=10, sticky="w")

        self.lbl_merge_stats = ctk.CTkLabel(
            top_frame,
            text="Επιλέξτε το αρχείο .xls του myschool (π.χ. 187.xls).",
            font=ctk.CTkFont(size=12)
        )
        self.lbl_merge_stats.grid(row=0, column=4, padx=6, pady=10, sticky="ew")

        btn_save_master = ctk.CTkButton(
            top_frame,
            text="💾 3. Αποθήκευση (.xls)",
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#2E7D32",
            hover_color="#1B5E20",
            height=38,
            command=self.save_merged_xls
        )
        btn_save_master.grid(row=0, column=5, padx=8, pady=10)

        main_frame = ctk.CTkFrame(parent, fg_color="transparent")
        main_frame.grid(row=1, column=0, padx=6, pady=4, sticky="nsew")
        main_frame.grid_columnconfigure(0, weight=2)
        main_frame.grid_columnconfigure(1, weight=3)
        main_frame.grid_rowconfigure(0, weight=1)

        left_panel = ctk.CTkFrame(main_frame, corner_radius=8)
        left_panel.grid(row=0, column=0, padx=(0, 6), pady=0, sticky="nsew")
        left_panel.grid_columnconfigure(0, weight=1)
        left_panel.grid_rowconfigure(2, weight=1)

        ctk.CTkLabel(
            left_panel,
            text="Μαθήματα Αρχείου myschool & Πληρότητα",
            font=ctk.CTkFont(size=15, weight="bold")
        ).grid(row=0, column=0, padx=10, pady=(10, 4), sticky="w")

        self.merge_search_var = tk.StringVar()
        self.merge_search_var.trace_add("write", lambda *_: self.refresh_merge_subjects_tree())
        ctk.CTkEntry(
            left_panel,
            placeholder_text="🔍 Αναζήτηση μαθήματος...",
            textvariable=self.merge_search_var
        ).grid(row=1, column=0, padx=10, pady=6, sticky="ew")

        subj_container = ctk.CTkFrame(left_panel, fg_color="transparent")
        subj_container.grid(row=2, column=0, padx=10, pady=(0, 10), sticky="nsew")
        subj_container.grid_columnconfigure(0, weight=1)
        subj_container.grid_rowconfigure(0, weight=1)

        self.merge_subj_tree = ttk.Treeview(
            subj_container,
            columns=("mathima", "filled", "status"),
            show="headings",
            selectmode="browse"
        )
        self.merge_subj_tree.heading("mathima", text="Μάθημα (Στήλη myschool)")
        self.merge_subj_tree.heading("filled", text="Βαθμοί")
        self.merge_subj_tree.heading("status", text="Κατάσταση")

        self.merge_subj_tree.column("mathima", width=270, anchor="w")
        self.merge_subj_tree.column("filled", width=75, anchor="center")
        self.merge_subj_tree.column("status", width=95, anchor="center")

        subj_scroll = ttk.Scrollbar(subj_container, orient="vertical", command=self.merge_subj_tree.yview)
        self.merge_subj_tree.configure(yscrollcommand=subj_scroll.set)
        self.merge_subj_tree.grid(row=0, column=0, sticky="nsew")
        subj_scroll.grid(row=0, column=1, sticky="ns")
        self.merge_subj_tree.bind("<<TreeviewSelect>>", self.on_merge_subject_select)

        right_panel = ctk.CTkFrame(main_frame, corner_radius=8)
        right_panel.grid(row=0, column=1, padx=(6, 0), pady=0, sticky="nsew")
        right_panel.grid_columnconfigure(0, weight=1)
        right_panel.grid_rowconfigure(1, weight=3)
        right_panel.grid_rowconfigure(3, weight=1)

        filter_box = ctk.CTkFrame(right_panel, corner_radius=6)
        filter_box.grid(row=0, column=0, padx=10, pady=10, sticky="ew")
        filter_box.grid_columnconfigure(1, weight=1)

        self.lbl_merge_course_title = ctk.CTkLabel(
            filter_box,
            text="Επιλέξτε μάθημα από αριστερά για έλεγχο βαθμών",
            font=ctk.CTkFont(size=14, weight="bold"),
            anchor="w"
        )
        self.lbl_merge_course_title.grid(row=0, column=0, columnspan=5, padx=10, pady=(6, 4), sticky="ew")

        ctk.CTkLabel(filter_box, text="Φίλτρο Μαθητών:").grid(row=1, column=0, padx=(10, 4), pady=6, sticky="w")
        self.student_filter_var = ctk.StringVar(value="Όλοι")
        self.filter_menu = ctk.CTkOptionMenu(
            filter_box,
            values=["Όλοι", "Μόνο με Βαθμό", "Μόνο Κενοί", "Μόνο με Δ"],
            variable=self.student_filter_var,
            width=140,
            command=lambda _: self.refresh_merge_students_tree()
        )
        self.filter_menu.grid(row=1, column=1, padx=4, pady=6, sticky="w")

        ctk.CTkLabel(filter_box, text="Διόρθωση (0-20 ή Δ):").grid(row=1, column=2, padx=(10, 4), pady=6, sticky="e")
        self.entry_manual_grade = ctk.CTkEntry(filter_box, width=75, placeholder_text="π.χ. 18,5")
        self.entry_manual_grade.grid(row=1, column=3, padx=4, pady=6)

        ctk.CTkButton(
            filter_box,
            text="Καταχώρηση",
            width=100,
            command=self.update_manual_grade
        ).grid(row=1, column=4, padx=(4, 10), pady=6)

        st_merge_container = ctk.CTkFrame(right_panel, fg_color="transparent")
        st_merge_container.grid(row=1, column=0, padx=10, pady=(0, 6), sticky="nsew")
        st_merge_container.grid_columnconfigure(0, weight=1)
        st_merge_container.grid_rowconfigure(0, weight=1)

        self.merge_student_tree = ttk.Treeview(
            st_merge_container,
            columns=("aa", "am", "eponymo", "onoma", "grade", "tmima", "teacher"),
            show="headings",
            selectmode="browse"
        )
        self.merge_student_tree.heading("aa", text="Α/Α")
        self.merge_student_tree.heading("am", text="Α.Μ.")
        self.merge_student_tree.heading("eponymo", text="Επώνυμο μαθητή")
        self.merge_student_tree.heading("onoma", text="Όνομα μαθητή")
        self.merge_student_tree.heading("grade", text="Βαθμός")
        self.merge_student_tree.heading("tmima", text="Τμήμα")
        self.merge_student_tree.heading("teacher", text="Καθηγητής (.xlsx)")

        self.merge_student_tree.column("aa", width=45, anchor="center")
        self.merge_student_tree.column("am", width=65, anchor="center")
        self.merge_student_tree.column("eponymo", width=150, anchor="w")
        self.merge_student_tree.column("onoma", width=120, anchor="w")
        self.merge_student_tree.column("grade", width=65, anchor="center")
        self.merge_student_tree.column("tmima", width=110, anchor="center")
        self.merge_student_tree.column("teacher", width=150, anchor="w")

        mst_scroll = ttk.Scrollbar(st_merge_container, orient="vertical", command=self.merge_student_tree.yview)
        self.merge_student_tree.configure(yscrollcommand=mst_scroll.set)
        self.merge_student_tree.grid(row=0, column=0, sticky="nsew")
        mst_scroll.grid(row=0, column=1, sticky="ns")
        self.merge_student_tree.bind("<<TreeviewSelect>>", self.on_merge_student_select)

        ctk.CTkLabel(
            right_panel,
            text="Αναφορά Ελέγχου & Διασταύρωσης Βαθμών (Ταυτοποίηση μέσω Α.Μ.):",
            font=ctk.CTkFont(size=13, weight="bold")
        ).grid(row=2, column=0, padx=10, pady=(2, 2), sticky="w")

        self.txt_merge_log = ctk.CTkTextbox(right_panel, height=110, font=ctk.CTkFont(size=12))
        self.txt_merge_log.grid(row=3, column=0, padx=10, pady=(0, 10), sticky="nsew")
        self.log_merge("Έτοιμο. Επιλέξτε το αρχείο προτύπου myschool (.xls) στο Βήμα 1.")

    # --------------------------------------------------------------------------
    # ΚΑΡΤΕΛΑ 3: ΣΧΕΤΙΚΑ ΜΕ ΤΗΝ ΕΦΑΡΜΟΓΗ (ABOUT & CHANGELOG)
    # --------------------------------------------------------------------------
    def _build_tab_about(self, parent):
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_columnconfigure(1, weight=1)
        parent.grid_rowconfigure(1, weight=1)

        header_card = ctk.CTkFrame(parent, corner_radius=10)
        header_card.grid(row=0, column=0, columnspan=2, padx=10, pady=(10, 6), sticky="ew")
        header_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            header_card,
            text=f"🎓 {APP_TITLE}",
            font=ctk.CTkFont(size=22, weight="bold")
        ).grid(row=0, column=0, padx=16, pady=(14, 2), sticky="w")

        ctk.CTkLabel(
            header_card,
            text=f"Έκδοση: {APP_VERSION}  |  Ημερομηνία Έκδοσης: {APP_RELEASE_DATE}  |  Υποστήριξη: Windows & Linux",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color=("#1F4E78", "#64B5F6")
        ).grid(row=1, column=0, padx=16, pady=(0, 6), sticky="w")

        ctk.CTkLabel(
            header_card,
            text=(
                "Εργαλείο αυτοματοποίησης της διαδικασίας βαθμολόγησης για σχολικές μονάδες Δευτεροβάθμιας Εκπαίδευσης. "
                "Διαχωρίζει τις καταστάσεις του myschool σε προσωπικούς φακέλους καθηγητών (.xlsx), παράγει λίστες ελέγχου "
                "παραλαβής και συνενώνει αυτόματα τους βαθμούς στον τελικό πίνακα κάθε τάξης (.xls) με βάση τον Αριθμό Μητρώου."
            ),
            font=ctk.CTkFont(size=12),
            wraplength=1160,
            justify="left",
            anchor="w"
        ).grid(row=2, column=0, padx=16, pady=(0, 14), sticky="ew")

        info_card = ctk.CTkFrame(parent, corner_radius=10)
        info_card.grid(row=1, column=0, padx=(10, 6), pady=(6, 10), sticky="nsew")
        info_card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            info_card,
            text="👤 Στοιχεία Δημιουργού & Σχολικής Μονάδας",
            font=ctk.CTkFont(size=16, weight="bold")
        ).grid(row=0, column=0, columnspan=2, padx=16, pady=(14, 10), sticky="w")

        fields = [
            ("Δημιουργός / Ανάπτυξη:", APP_INFO["creator_name"]),
            ("Ιδιότητα / Ρόλος:", APP_INFO["creator_role"]),
            ("Σχολική Μονάδα:", APP_INFO["school_name"]),
            ("Email Δημιουργού:", APP_INFO["creator_email"]),
            ("Email Σχολείου:", APP_INFO["school_email"]),
            ("Ιστοσελίδα Σχολείου:", APP_INFO["school_website"]),
            ("Άδεια Χρήσης:", APP_INFO["license"]),
            ("Τεχνολογίες:", "Python 3, CustomTkinter, OpenPyXL, xlrd, xlwt"),
        ]

        for idx, (label_text, val_text) in enumerate(fields, start=1):
            ctk.CTkLabel(
                info_card,
                text=label_text,
                font=ctk.CTkFont(size=13, weight="bold"),
                anchor="w"
            ).grid(row=idx, column=0, padx=(16, 8), pady=5, sticky="w")

            entry_field = ctk.CTkEntry(info_card, font=ctk.CTkFont(size=13))
            entry_field.grid(row=idx, column=1, padx=(0, 16), pady=5, sticky="ew")
            entry_field.insert(0, val_text)
            entry_field.configure(state="readonly")

        manuals_frame = ctk.CTkFrame(info_card, corner_radius=8)
        manuals_frame.grid(row=len(fields) + 1, column=0, columnspan=2, padx=16, pady=(18, 14), sticky="ew")
        manuals_frame.grid_columnconfigure(0, weight=1)
        manuals_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            manuals_frame,
            text="📚 Οδηγοί & Εγχειρίδια Χρήσης (Manuals)",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=0, column=0, columnspan=2, padx=12, pady=(10, 4), sticky="w")

        ctk.CTkLabel(
            manuals_frame,
            text=f"• URL Πλήρους Manual: {APP_INFO['url_full_manual']}\n• URL Συνοπτικού Οδηγού: {APP_INFO['url_quick_manual']}",
            font=ctk.CTkFont(size=11),
            justify="left",
            anchor="w"
        ).grid(row=1, column=0, columnspan=2, padx=12, pady=(0, 8), sticky="w")

        ctk.CTkButton(
            manuals_frame,
            text="📖 Άνοιγμα Πλήρους Manual",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=36,
            command=lambda: self.open_url(APP_INFO["url_full_manual"])
        ).grid(row=2, column=0, padx=(12, 6), pady=(0, 12), sticky="ew")

        ctk.CTkButton(
            manuals_frame,
            text="📄 Άνοιγμα Συνοπτικού Οδηγού (1 Σελίδα)",
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#0277BD",
            hover_color="#01579B",
            height=36,
            command=lambda: self.open_url(APP_INFO["url_quick_manual"])
        ).grid(row=2, column=1, padx=(6, 12), pady=(0, 12), sticky="ew")

        changelog_card = ctk.CTkFrame(parent, corner_radius=10)
        changelog_card.grid(row=1, column=1, padx=(6, 10), pady=(6, 10), sticky="nsew")
        changelog_card.grid_columnconfigure(0, weight=1)
        changelog_card.grid_rowconfigure(1, weight=1)

        ctk.CTkLabel(
            changelog_card,
            text="🚀 Ιστορικό Εκδόσεων & Λειτουργίες (Changelog)",
            font=ctk.CTkFont(size=16, weight="bold")
        ).grid(row=0, column=0, padx=16, pady=(14, 8), sticky="w")

        txt_changelog = ctk.CTkTextbox(changelog_card, font=ctk.CTkFont(size=13), wrap="word")
        txt_changelog.grid(row=1, column=0, padx=16, pady=(0, 16), sticky="nsew")

        changelog_lines = []
        for ver_title, features in CHANGELOG:
            changelog_lines.append(f"■ {ver_title}")
            changelog_lines.append("-" * 60)
            for feat in features:
                changelog_lines.append(f"  ✓ {feat}")
            changelog_lines.append("")

        txt_changelog.insert("1.0", "\n".join(changelog_lines))
        txt_changelog.configure(state="disabled")

    def open_url(self, url: str):
        if not url or url.startswith("["):
            messagebox.showinfo(
                "Σύνδεσμος Manual",
                "Δεν έχετε ορίσει ακόμα το URL στον κώδικα (στη μεταβλητή APP_INFO στην αρχή του αρχείου)."
            )
            return
        webbrowser.open(url)

    # ==========================================================================
    # ΜΕΘΟΔΟΙ ΔΙΑΧΕΙΡΙΣΗΣ ΟΔΗΓΙΩΝ EXCEL & ΚΑΡΤΕΛΑΣ 1
    # ==========================================================================
    def _load_initial_instructions(self):
        """Φορτώνει τις αποθηκευμένες οδηγίες (αν υπάρχουν) ή τις προεπιλεγμένες."""
        text_to_load = DEFAULT_EXCEL_INSTRUCTIONS
        if INSTRUCTIONS_CONFIG_FILE.exists():
            try:
                saved = INSTRUCTIONS_CONFIG_FILE.read_text(encoding="utf-8").strip()
                if saved:
                    text_to_load = saved
            except Exception:
                pass
        self.txt_excel_instructions.delete("1.0", "end")
        self.txt_excel_instructions.insert("1.0", text_to_load)

    def save_custom_instructions(self):
        """Αποθηκεύει το τρέχον κείμενο οδηγιών στο αρχείο custom_instructions.txt."""
        current_text = self.txt_excel_instructions.get("1.0", "end").strip()
        try:
            INSTRUCTIONS_CONFIG_FILE.write_text(current_text, encoding="utf-8")
            messagebox.showinfo(
                "Αποθήκευση Οδηγιών",
                "Οι οδηγίες αποθηκεύτηκαν! Θα χρησιμοποιούνται ως προεπιλογή σε κάθε εξαγωγή αρχείων .xlsx."
            )
        except Exception as e:
            messagebox.showerror("Σφάλμα", f"Αδυναμία αποθήκευσης οδηγιών:\n{e}")

    def reset_default_instructions(self):
        """Επαναφέρει τις αρχικές προεπιλεγμένες οδηγίες."""
        self.txt_excel_instructions.delete("1.0", "end")
        self.txt_excel_instructions.insert("1.0", DEFAULT_EXCEL_INSTRUCTIONS)
        if INSTRUCTIONS_CONFIG_FILE.exists():
            try:
                INSTRUCTIONS_CONFIG_FILE.unlink()
            except Exception:
                pass

    def load_split_files(self):
        filepaths = filedialog.askopenfilenames(
            title="Επιλέξτε ένα ή περισσότερα αρχεία αναφορών myschool (.xls)",
            filetypes=[("Excel files", "*.xls *.xlsx"), ("All files", "*.*")]
        )
        if not filepaths:
            return
        try:
            new_blocks = parse_myschool_xls(list(filepaths))
            if not new_blocks:
                messagebox.showwarning("Προσοχή", "Δεν βρέθηκαν λίστες μαθημάτων στα επιλεγμένα αρχεία.")
                return
            self.blocks.extend(new_blocks)
            self.refresh_course_list()
            self.update_split_stats_label()
        except Exception as e:
            messagebox.showerror("Σφάλμα Ανάγνωσης", f"Παρουσιάστηκε σφάλμα:\n{e}")

    def clear_split_files(self):
        self.blocks.clear()
        self.selected_block_idx = None
        self.refresh_course_list()
        for item in self.student_tree.get_children():
            self.student_tree.delete(item)
        self.lbl_split_stats.configure(text="Δεν έχουν φορτωθεί αρχεία αναφορών.")
        self.lbl_detail_header.configure(text="Επιλέξτε ένα μάθημα από αριστερά για προεπισκόπηση")
        self.entry_teacher.delete(0, tk.END)

    def update_split_stats_label(self):
        all_teachers = {k for b in self.blocks for k in b["kathigites"]}
        all_grades = sorted({b["taxi_full"] for b in self.blocks if b.get("taxi_full")})
        grades_str = ", ".join(all_grades) if all_grades else "-"
        self.lbl_split_stats.configure(
            text=f"Λίστες: {len(self.blocks)} | Καθηγητές: {len(all_teachers)} | Τάξεις: {grades_str}"
        )

    def refresh_course_list(self):
        for item in self.course_tree.get_children():
            self.course_tree.delete(item)
        query = self.split_search_var.get().strip().lower()
        for idx, b in enumerate(self.blocks):
            kath_str = ", ".join(b["kathigites"])
            searchable = f"{b['tmima']} {b.get('taxi_full', '')} {b['mathima']} {kath_str}".lower()
            if query and query not in searchable:
                continue
            self.course_tree.insert(
                "", "end", iid=str(idx),
                values=(b["tmima"], b.get("taxi_full", ""), b["mathima"], kath_str, len(b["students"]))
            )

    def on_course_select(self, event):
        sel = self.course_tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        self.selected_block_idx = idx
        b = self.blocks[idx]
        self.lbl_detail_header.configure(
            text=f"Τμήμα: {b['tmima']} ({b.get('taxi_full', '')})  |  Μάθημα: {b['mathima']}"
        )
        self.entry_teacher.delete(0, tk.END)
        self.entry_teacher.insert(0, ", ".join(b["kathigites"]))
        for item in self.student_tree.get_children():
            self.student_tree.delete(item)
        for st in b["students"]:
            self.student_tree.insert(
                "", "end",
                values=(st["aa"], st.get("am", ""), st["eponymo"], st["onoma"], st["patronymo"])
            )

    def update_selected_teacher(self):
        if self.selected_block_idx is None:
            return
        raw_val = self.entry_teacher.get().strip()
        k_list = [k.strip() for k in raw_val.split(",") if k.strip()]
        self.blocks[self.selected_block_idx]["kathigites"] = k_list if k_list else ["ΧΩΡΙΣ_ΑΝΑΘΕΣΗ"]
        self.refresh_course_list()
        self.update_split_stats_label()

    def export_all_folders(self):
        if not self.blocks:
            messagebox.showwarning("Προσοχή", "Φορτώστε πρώτα τα αρχεία αναφορών του myschool!")
            return
        chosen_dir = filedialog.askdirectory(title="Επιλέξτε Φάκελο Εξόδου για τους Φακέλους Καθηγητών")
        if not chosen_dir:
            return
        output_root = Path(chosen_dir)
        custom_instructions = self.txt_excel_instructions.get("1.0", "end").strip()
        created_files = 0
        teachers_set = set()
        try:
            for b in self.blocks:
                for teacher_name in b["kathigites"]:
                    create_teacher_xlsx(b, teacher_name, output_root, custom_instructions)
                    created_files += 1
                    teachers_set.add(teacher_name)
            messagebox.showinfo(
                "Επιτυχής Εξαγωγή",
                f"Η διαδικασία ολοκληρώθηκε!\n\n"
                f"📁 Δημιουργήθηκαν: {len(teachers_set)} φάκελοι καθηγητών\n"
                f"📄 Δημιουργήθηκαν: {created_files} αρχεία .xlsx (με τις επιλεγμένες οδηγίες)\n"
                f"📍 Τοποθεσία: {output_root}"
            )
        except Exception as e:
            messagebox.showerror("Σφάλμα Εξαγωγής", f"Αποτυχία κατά τη δημιουργία αρχείων:\n{e}")

    def generate_empty_folders_and_checklist(self):
        if not self.blocks:
            ans = messagebox.askyesno(
                "Φόρτωση Αναφορών Καθηγητών",
                "Δεν έχετε φορτώσει ακόμα τα αρχεία αναφορών (.xls) με τα μαθήματα των καθηγητών.\n\n"
                "Θέλετε να τα επιλέξετε τώρα ώστε να δημιουργηθούν οι κενοί φάκελοι και η λίστα ελέγχου;"
            )
            if not ans:
                return
            self.load_split_files()
            if not self.blocks:
                return

        chosen_dir = filedialog.askdirectory(
            title="Επιλέξτε πού θα δημιουργηθούν οι Κενοί Φάκελοι Παραλαβής & η Λίστα Ελέγχου"
        )
        if not chosen_dir:
            return

        target_root = Path(chosen_dir)
        try:
            t_count, md_path, xlsx_path = create_empty_folders_and_checklists(self.blocks, target_root)
            self.log_merge(
                f"📋 Δημιουργήθηκαν {t_count} κενοί φάκελοι καθηγητών και οι λίστες ελέγχου "
                f"({xlsx_path.name}, {md_path.name}) στον φάκελο: {target_root}"
            )
            messagebox.showinfo(
                "Έτοιμοι οι Κενοί Φάκελοι & η Λίστα Ελέγχου",
                f"Δημιουργήθηκαν με επιτυχία:\n\n"
                f"📁 {t_count} Κενοί Φάκελοι Καθηγητών (για να ρίχνετε τα συμπληρωμένα αρχεία)\n"
                f"📊 Εκτυπώσιμο Excel: {xlsx_path.name}\n"
                f"📝 Αρχείο Markdown: {md_path.name}\n\n"
                f"📍 Τοποθεσία: {target_root}"
            )
        except Exception as e:
            messagebox.showerror("Σφάλμα", f"Αποτυχία δημιουργίας κενών φακέλων/λίστας ελέγχου:\n{e}")

    # ==========================================================================
    # ΜΕΘΟΔΟΙ ΚΑΡΤΕΛΑΣ 2 (ΣΥΝΕΝΩΣΗ ΣΕ ΑΡΧΕΙΟ MYSCHOOL .XLS ΜΕ ΒΑΣΗ ΤΟΝ Α.Μ.)
    # ==========================================================================
    def log_merge(self, msg: str):
        self.txt_merge_log.insert("end", msg + "\n")
        self.txt_merge_log.see("end")

    def load_master_xls(self):
        fp = filedialog.askopenfilename(
            title="Επιλέξτε το αρχείο .xls του myschool προς συμπλήρωση (π.χ. 187.xls)",
            filetypes=[("Excel 97-2003 (.xls)", "*.xls"), ("All files", "*.*")]
        )
        if not fp:
            return
        try:
            self.master_model = MasterMyschoolModel(fp)
            self.loaded_xlsx_count = 0
            self.selected_merge_col = None
            self.refresh_merge_subjects_tree()
            for item in self.merge_student_tree.get_children():
                self.merge_student_tree.delete(item)
            self.update_merge_stats_label()
            self.txt_merge_log.delete("1.0", "end")
            self.log_merge(
                f"✅ Φορτώθηκε το πρότυπο: {Path(fp).name} -> Τάξη: [{self.master_model.taxi_full}] "
                f"({len(self.master_model.students)} μαθητές με Α.Μ., {len(self.master_model.subjects)} μαθήματα)."
            )
        except Exception as e:
            messagebox.showerror("Σφάλμα", f"Δεν ήταν δυνατή η ανάγνωση του αρχείου myschool:\n{e}")

    def load_teacher_folder(self):
        if self.master_model is None:
            messagebox.showwarning("Προσοχή", "Επιλέξτε πρώτα το αρχείο .xls του myschool (Βήμα 1)!")
            return
        folder = filedialog.askdirectory(title="Επιλέξτε τον Κεντρικό Φάκελο με τους υποφακέλους των καθηγητών")
        if not folder:
            return
        xlsx_files = sorted([
            p for p in Path(folder).rglob("*.xlsx")
            if not p.name.startswith("~$") and "Λίστα_Ελέγχου" not in p.name
        ])
        if not xlsx_files:
            messagebox.showwarning("Προσοχή", "Δεν βρέθηκαν αρχεία βαθμολογίας .xlsx στον επιλεγμένο φάκελο.")
            return
        self._process_teacher_xlsx_files(xlsx_files)

    def load_teacher_files_individual(self):
        if self.master_model is None:
            messagebox.showwarning("Προσοχή", "Επιλέξτε πρώτα το αρχείο .xls του myschool (Βήμα 1)!")
            return
        files = filedialog.askopenfilenames(
            title="Επιλέξτε συμπληρωμένα αρχεία καθηγητών (.xlsx)",
            filetypes=[("Excel files (.xlsx)", "*.xlsx")]
        )
        if not files:
            return
        xlsx_files = [
            Path(f) for f in files
            if not Path(f).name.startswith("~$") and "Λίστα_Ελέγχου" not in Path(f).name
        ]
        self._process_teacher_xlsx_files(xlsx_files)

    def _process_teacher_xlsx_files(self, xlsx_files: list[Path]):
        added_grades = 0
        matched_by_am = 0
        matched_by_name = 0
        converted_dots = 0
        invalid_grades = 0
        conflicts = 0
        unmatched_students = 0
        skipped_other_grades = 0

        for xfp in xlsx_files:
            try:
                wb = openpyxl.load_workbook(xfp, data_only=True)
                ws = wb.active

                mathima = str(ws.cell(row=1, column=3).value or ws.cell(row=1, column=2).value or "").strip()
                tmima = str(ws.cell(row=2, column=3).value or ws.cell(row=2, column=2).value or "").strip()
                teacher = str(ws.cell(row=3, column=3).value or ws.cell(row=3, column=2).value or "").strip()

                file_taxi_full = extract_xlsx_taxi_full(tmima, mathima)
                if self.master_model.taxi_full and file_taxi_full:
                    if file_taxi_full != self.master_model.taxi_full:
                        skipped_other_grades += 1
                        continue

                if mathima not in self.master_model.subject_to_col:
                    skipped_other_grades += 1
                    continue

                col_idx = self.master_model.subject_to_col[mathima]
                self.loaded_xlsx_count += 1

                h_row_vals = [str(ws.cell(row=6, column=c).value or "").strip() for c in range(1, 8)]
                has_am_col = any("μητρώου" in h.lower() for h in h_row_vals)

                if has_am_col:
                    col_am, col_ep, col_on, col_grade = 2, 3, 4, 6
                else:
                    col_am, col_ep, col_on, col_grade = None, 2, 3, 5

                for r in range(7, ws.max_row + 1):
                    aa_cell = ws.cell(row=r, column=1).value
                    if not isinstance(aa_cell, (int, float)):
                        break

                    am_str = clean_am(ws.cell(row=r, column=col_am).value) if col_am else ""
                    ep = str(ws.cell(row=r, column=col_ep).value or "").strip()
                    on = str(ws.cell(row=r, column=col_on).value or "").strip()
                    if not am_str and not ep and not on:
                        continue

                    raw_grade = ws.cell(row=r, column=col_grade).value
                    norm_grade, is_valid, err_msg, dot_converted = validate_and_normalize_grade(raw_grade)

                    if not is_valid:
                        invalid_grades += 1
                        self.log_merge(
                            f"❌ Μη έγκυρος βαθμός στον μαθητή '{ep} {on}' (Α.Μ. {am_str}) "
                            f"[{mathima} - {teacher}]: {err_msg}"
                        )
                        continue

                    if norm_grade is None:
                        continue

                    if dot_converted:
                        converted_dots += 1

                    row_idx = None
                    if am_str:
                        row_idx = self.master_model.am_to_row.get(am_str)
                        if row_idx is not None:
                            matched_by_am += 1
                    else:
                        row_idx = self.master_model.student_to_row.get((ep, on))
                        if row_idx is not None:
                            matched_by_name += 1

                    if row_idx is None:
                        unmatched_students += 1
                        self.log_merge(
                            f"⚠️ Δεν βρέθηκε στον τελικό πίνακα ο μαθητής με Α.Μ. '{am_str}' ({ep} {on}) "
                            f"[{mathima} - {teacher}]"
                        )
                        continue

                    existing = self.master_model.grades.get((row_idx, col_idx))
                    if existing and existing["grade"] != norm_grade:
                        conflicts += 1
                        self.log_merge(
                            f"❗ Σύγκρουση βαθμού για Α.Μ. {am_str} ('{ep} {on}') στο '{mathima}': "
                            f"Υπήρχε '{existing['grade']}' ({existing['teacher']}) -> Νέος '{norm_grade}' ({teacher})"
                        )

                    self.master_model.grades[(row_idx, col_idx)] = {
                        "grade": norm_grade,
                        "teacher": teacher,
                        "tmima": tmima
                    }
                    added_grades += 1

            except Exception as e:
                self.log_merge(f"❌ Σφάλμα ανάγνωσης αρχείου {xfp.name}: {e}")

        self.refresh_merge_subjects_tree()
        if self.selected_merge_col is not None:
            self.refresh_merge_students_tree()
        self.update_merge_stats_label()

        self.log_merge(
            f"📥 Ελέγχθηκαν {len(xlsx_files)} αρχεία .xlsx (Αγνοήθηκαν άλλων τάξεων: {skipped_other_grades}) | "
            f"Καταχωρήθηκαν {added_grades} βαθμοί (Με Α.Μ.: {matched_by_am}, Με Όνομα: {matched_by_name}) | "
            f"Μετατροπές '.' σε ',': {converted_dots} | Μη έγκυροι: {invalid_grades} | Συγκρούσεις: {conflicts}."
        )

    def update_merge_stats_label(self):
        if self.master_model is None:
            return
        total_grades = len(self.master_model.grades)
        total_d = sum(1 for g in self.master_model.grades.values() if g["grade"] == "Δ")
        self.lbl_merge_stats.configure(
            text=f"Τάξη: [{self.master_model.taxi_full}] | "
                 f"Αρχεία .xlsx: {self.loaded_xlsx_count} | "
                 f"Βαθμοί: {total_grades} ('Δ': {total_d})"
        )

    def refresh_merge_subjects_tree(self):
        for item in self.merge_subj_tree.get_children():
            self.merge_subj_tree.delete(item)
        if self.master_model is None:
            return

        query = self.merge_search_var.get().strip().lower()
        total_st = len(self.master_model.students)

        for col_idx, subj_name in self.master_model.subjects:
            if query and query not in subj_name.lower():
                continue

            filled_count = sum(
                1 for st in self.master_model.students
                if (st["row"], col_idx) in self.master_model.grades
            )

            if filled_count == 0:
                status = "⚪ Κενό"
            elif filled_count == total_st:
                status = "🟢 Πλήρες"
            else:
                status = "🟠 Μερικό"

            self.merge_subj_tree.insert(
                "", "end", iid=str(col_idx),
                values=(subj_name, f"{filled_count} / {total_st}", status)
            )

    def on_merge_subject_select(self, event):
        sel = self.merge_subj_tree.selection()
        if not sel or self.master_model is None:
            return
        self.selected_merge_col = int(sel[0])
        subj_name = dict(self.master_model.subjects).get(self.selected_merge_col, "")
        self.lbl_merge_course_title.configure(text=f"Μάθημα: {subj_name}")
        self.refresh_merge_students_tree()

    def refresh_merge_students_tree(self):
        for item in self.merge_student_tree.get_children():
            self.merge_student_tree.delete(item)
        if self.master_model is None or self.selected_merge_col is None:
            return

        col_idx = self.selected_merge_col
        mode = self.student_filter_var.get()

        for st in self.master_model.students:
            r = st["row"]
            g_info = self.master_model.grades.get((r, col_idx))
            has_grade = g_info is not None
            grade_str = str(g_info["grade"]) if has_grade else ""

            if mode == "Μόνο με Βαθμό" and not has_grade:
                continue
            if mode == "Μόνο Κενοί" and has_grade:
                continue
            if mode == "Μόνο με Δ" and grade_str != "Δ":
                continue

            tmima_str = g_info["tmima"] if has_grade else "-"
            teacher_str = g_info["teacher"] if has_grade else "-"

            self.merge_student_tree.insert(
                "", "end", iid=str(r),
                values=(st["aa"], st["am"], st["eponymo"], st["onoma"], grade_str, tmima_str, teacher_str)
            )

    def on_merge_student_select(self, event):
        sel = self.merge_student_tree.selection()
        if not sel or self.master_model is None or self.selected_merge_col is None:
            return
        r = int(sel[0])
        self.selected_merge_student_row = r
        g_info = self.master_model.grades.get((r, self.selected_merge_col))
        self.entry_manual_grade.delete(0, tk.END)
        if g_info is not None:
            self.entry_manual_grade.insert(0, str(g_info["grade"]))

    def update_manual_grade(self):
        if (
            self.master_model is None
            or self.selected_merge_col is None
            or self.selected_merge_student_row is None
        ):
            return

        r = self.selected_merge_student_row
        c = self.selected_merge_col
        raw_input = self.entry_manual_grade.get()
        norm_val, is_valid, err_msg, _ = validate_and_normalize_grade(raw_input)

        if not is_valid:
            messagebox.showerror("Μη έγκυρος βαθμός", err_msg)
            return

        if norm_val is None:
            self.master_model.grades.pop((r, c), None)
        else:
            self.master_model.grades[(r, c)] = {
                "grade": norm_val,
                "teacher": "(Χειροκίνητη καταχώρηση)",
                "tmima": "-"
            }

        self.refresh_merge_subjects_tree()
        self.merge_subj_tree.selection_set(str(c))
        self.refresh_merge_students_tree()
        self.update_merge_stats_label()

    def save_merged_xls(self):
        if self.master_model is None:
            messagebox.showwarning("Προσοχή", "Φορτώστε πρώτα το αρχείο .xls του myschool!")
            return

        orig_path = Path(self.master_model.filepath)
        default_name = f"{orig_path.stem}_συμπληρωμένο.xls"

        target_fp = filedialog.asksaveasfilename(
            title="Αποθήκευση Συμπληρωμένου Αρχείου myschool (.xls)",
            initialdir=str(orig_path.parent),
            initialfile=default_name,
            defaultextension=".xls",
            filetypes=[("Excel 97-2003 (.xls)", "*.xls")]
        )
        if not target_fp:
            return

        try:
            self.master_model.save_to_xls(target_fp)
            self.log_merge(f"💾 Το συμπληρωμένο αρχείο αποθηκεύτηκε επιτυχώς: {target_fp}")
            messagebox.showinfo(
                "Επιτυχής Αποθήκευση",
                f"Το αρχείο αποθηκεύτηκε με επιτυχία και είναι έτοιμο για ανέβασμα στο myschool!\n\n"
                f"📍 Αρχείο: {target_fp}\n"
                f"📊 Σύνολο καταχωρημένων βαθμών: {len(self.master_model.grades)}"
            )
        except Exception as e:
            messagebox.showerror("Σφάλμα Αποθήκευσης", f"Αποτυχία αποθήκευσης αρχείου .xls:\n{e}")


if __name__ == "__main__":
    app = MyschoolGraderApp()
    app.mainloop()
