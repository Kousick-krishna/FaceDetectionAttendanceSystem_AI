from flask import Flask, request, jsonify, render_template, send_file
from deepface import DeepFace
import os, json, pandas as pd
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
import io

app = Flask(__name__)

KNOWN_FACES_DIR = "known_faces"
STUDENTS_FILE   = "students.json"
ATTENDANCE_FILE = "attendance.csv"


# ─────────────────────────── helpers ────────────────────────────

def load_students():
    with open(STUDENTS_FILE, "r") as f:
        return json.load(f)


def mark_attendance(student):
    now       = datetime.now()
    today     = now.strftime("%Y-%m-%d")
    time_str  = now.strftime("%H:%M:%S")
    month     = now.strftime("%Y-%m")

    if os.path.exists(ATTENDANCE_FILE):
        df = pd.read_csv(ATTENDANCE_FILE)
    else:
        df = pd.DataFrame(columns=["Name","Department","Section","Date","Time","Month","Status"])

    already_marked = bool(((df["Name"] == student["name"]) & (df["Date"] == today)).any())

    if not already_marked:
        new_row = {
            "Name":       student["name"],
            "Department": student["department"],
            "Section":    student["section"],
            "Date":       today,
            "Time":       time_str,
            "Month":      month,
            "Status":     "Present"
        }
        df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
        df.to_csv(ATTENDANCE_FILE, index=False)

    return time_str, already_marked


def recognize_face(frame_path):
    students = load_students()
    for student in students:
        photo_path = os.path.join(KNOWN_FACES_DIR, student["photo"])
        if not os.path.exists(photo_path):
            continue
        try:
            result = DeepFace.verify(
                img1_path        = frame_path,
                img2_path        = photo_path,
                model_name       = "Facenet",
                enforce_detection= False,
                distance_metric  = "cosine"
            )
            if result["verified"]:
                return student
        except Exception as e:
            print(f"Error comparing {student['name']}: {e}")
    return None


# ─────────────────────────── routes ─────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/recognize", methods=["POST"])
def recognize():
    if "image" not in request.files:
        return jsonify({"status": "error", "message": "No image provided"})

    temp_path = "temp_frame.jpg"
    request.files["image"].save(temp_path)

    student = recognize_face(temp_path)

    try:
        os.remove(temp_path)
    except:
        pass

    if student:
        time_str, already_marked = mark_attendance(student)
        return jsonify({
            "status":         "success",
            "student":        student,
            "time":           time_str,
            "already_marked": already_marked
        })
    return jsonify({"status": "unknown"})


# ─────────────── report helpers ─────────────────────────────────

def build_report_rows(month):
    students = load_students()

    if os.path.exists(ATTENDANCE_FILE):
        df = pd.read_csv(ATTENDANCE_FILE)
        monthly = df[df["Month"] == month]
    else:
        monthly = pd.DataFrame()

    rows = []
    for student in students:
        match = monthly[monthly["Name"] == student["name"]]
        if not match.empty:
            row = match.iloc[-1]
            rows.append({
                "name":       row["Name"],
                "department": row["Department"],
                "section":    row["Section"],
                "date":       row["Date"],
                "time":       row["Time"],
                "status":     "Present"
            })
        else:
            rows.append({
                "name":       student["name"],
                "department": student["department"],
                "section":    student["section"],
                "date":       "-",
                "time":       "-",
                "status":     "Absent"
            })
    return rows


@app.route("/report/excel")
def report_excel():
    month = request.args.get("month", datetime.now().strftime("%Y-%m"))
    rows  = build_report_rows(month)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Attendance"

    DARK  = "0f0f23"
    MID   = "1a1a3e"
    ACC   = "7c3aed"
    WHITE = "FFFFFF"
    LGRAY = "f1f5f9"

    # ── title row
    ws.merge_cells("A1:G1")
    t = ws["A1"]
    t.value     = f"Monthly Attendance Report  ·  {month}"
    t.font      = Font(bold=True, size=14, color=WHITE, name="Calibri")
    t.fill      = PatternFill("solid", fgColor=DARK)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    # ── sub-title
    ws.merge_cells("A2:G2")
    s = ws["A2"]
    s.value     = f"Generated on {datetime.now().strftime('%d %b %Y  %H:%M')}"
    s.font      = Font(size=9, color="aaaacc", name="Calibri", italic=True)
    s.fill      = PatternFill("solid", fgColor=DARK)
    s.alignment = Alignment(horizontal="center")
    ws.row_dimensions[2].height = 20

    ws.append([])   # spacer

    # ── header
    headers = ["#", "Name", "Department", "Section", "Date", "Time", "Status"]
    ws.append(headers)
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=4, column=col)
        c.font      = Font(bold=True, color=WHITE, name="Calibri", size=10)
        c.fill      = PatternFill("solid", fgColor=MID)
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 22

    thin = Side(border_style="thin", color="dddddd")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    present_fill = PatternFill("solid", fgColor="e8fdf2")
    absent_fill  = PatternFill("solid", fgColor="fde8e8")
    alt_fill     = PatternFill("solid", fgColor=LGRAY)

    for i, row in enumerate(rows, 1):
        data = [i, row["name"], row["department"], row["section"],
                row["date"], row["time"], row["status"]]
        ws.append(data)
        r = ws.max_row
        is_present = row["status"] == "Present"
        for col in range(1, 8):
            c = ws.cell(row=r, column=col)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border    = border
            c.font      = Font(name="Calibri", size=9)
            if col == 7:
                c.fill = present_fill if is_present else absent_fill
                c.font = Font(name="Calibri", size=9, bold=True,
                              color="166534" if is_present else "991b1b")
            elif i % 2 == 0:
                c.fill = alt_fill
        ws.row_dimensions[r].height = 18

    # ── column widths
    for col_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col_cells), default=0)
        ws.column_dimensions[col_cells[0].column_letter].width = max_len + 4

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name=f"attendance_{month}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/report/pdf")
def report_pdf():
    month = request.args.get("month", datetime.now().strftime("%Y-%m"))
    rows  = build_report_rows(month)

    output = io.BytesIO()
    doc    = SimpleDocTemplate(output, pagesize=A4,
                               topMargin=1.5*cm, bottomMargin=1.5*cm,
                               leftMargin=1.5*cm, rightMargin=1.5*cm)

    styles  = getSampleStyleSheet()
    title_s = ParagraphStyle("t", parent=styles["Title"],
                              fontSize=18, textColor=colors.HexColor("#0f0f23"),
                              spaceAfter=4)
    sub_s   = ParagraphStyle("s", parent=styles["Normal"],
                              fontSize=9, textColor=colors.grey, spaceAfter=16)

    elements = [
        Paragraph(f"Monthly Attendance Report", title_s),
        Paragraph(f"Period: {month}  ·  Generated: {datetime.now().strftime('%d %b %Y %H:%M')}", sub_s),
    ]

    table_data = [["#", "Name", "Department", "Section", "Date", "Time", "Status"]]
    for i, row in enumerate(rows, 1):
        table_data.append([
            str(i), row["name"], row["department"], row["section"],
            row["date"], row["time"], row["status"]
        ])

    col_widths = [1*cm, 4*cm, 4*cm, 2.5*cm, 3*cm, 2.5*cm, 2.5*cm]
    table = Table(table_data, colWidths=col_widths, repeatRows=1)

    style = TableStyle([
        # header
        ("BACKGROUND",  (0,0), (-1,0), colors.HexColor("#0f0f23")),
        ("TEXTCOLOR",   (0,0), (-1,0), colors.white),
        ("FONTNAME",    (0,0), (-1,0), "Helvetica-Bold"),
        ("FONTSIZE",    (0,0), (-1,0), 9),
        ("ALIGN",       (0,0), (-1,-1), "CENTER"),
        ("VALIGN",      (0,0), (-1,-1), "MIDDLE"),
        ("ROWHEIGHT",   (0,0), (-1,0), 22),
        # body
        ("FONTSIZE",    (0,1), (-1,-1), 8),
        ("ROWHEIGHT",   (0,1), (-1,-1), 18),
        ("GRID",        (0,0), (-1,-1), 0.4, colors.HexColor("#cccccc")),
        ("LINEBELOW",   (0,0), (-1,0), 1.5, colors.HexColor("#7c3aed")),
    ])

    for i, row in enumerate(rows, 1):
        bg = colors.HexColor("#f8fafb") if i % 2 == 0 else colors.white
        style.add("BACKGROUND", (0,i), (-1,i), bg)
        if row["status"] == "Present":
            style.add("TEXTCOLOR",   (6,i), (6,i), colors.HexColor("#166534"))
            style.add("BACKGROUND",  (6,i), (6,i), colors.HexColor("#dcfce7"))
            style.add("FONTNAME",    (6,i), (6,i), "Helvetica-Bold")
        else:
            style.add("TEXTCOLOR",   (6,i), (6,i), colors.HexColor("#991b1b"))
            style.add("BACKGROUND",  (6,i), (6,i), colors.HexColor("#fee2e2"))
            style.add("FONTNAME",    (6,i), (6,i), "Helvetica-Bold")

    table.setStyle(style)
    elements.append(table)

    # ── summary
    total   = len(rows)
    present = sum(1 for r in rows if r["status"] == "Present")
    absent  = total - present
    elements.append(Spacer(1, 14))
    elements.append(Paragraph(
        f"<b>Summary:</b> Total Students: {total}  |  Present: {present}  |  Absent: {absent}",
        ParagraphStyle("sum", parent=styles["Normal"], fontSize=9,
                       textColor=colors.HexColor("#334155"))
    ))

    doc.build(elements)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name=f"attendance_{month}.pdf",
        mimetype="application/pdf"
    )


if __name__ == "__main__":
    os.makedirs(KNOWN_FACES_DIR, exist_ok=True)
    app.run(debug=True)