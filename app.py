"""
=====================================================================
 AI Care Hospital - Flask Backend
 ---------------------------------------------------------------------
 Tech stack:
   - Python Flask           (web server / routing)
   - OpenPyXL               (Excel read/write for appointments.xlsx)
   - Jinja2 templates       (HTML pages located in /templates)
   - Bootstrap 5 + custom CSS/JS (front-end, in /static)

 Data storage:
   - All appointment submissions are appended as new rows into
     "appointments.xlsx". The file is created automatically on the
     first submission if it does not already exist.

 How to run locally:
   1. pip install -r requirements.txt
   2. python app.py
   3. Open http://localhost:5000
=====================================================================
"""

import os
from datetime import datetime

from flask import (
    Flask,
    render_template,
    request,
    jsonify,
)

# openpyxl is used for all Excel operations (no MySQL / MongoDB used)
from openpyxl import Workbook, load_workbook

# ---------------------------------------------------------------------
# App configuration
# ---------------------------------------------------------------------
app = Flask(__name__)

# Name of the Excel file used as our "database".
EXCEL_FILE = "appointments.xlsx"

# Column headers stored in the Excel sheet (order matters).
EXCEL_HEADERS = [
    "Patient Name",
    "Age",
    "Gender",
    "Mobile Number",
    "Email Address",
    "Department",
    "Preferred Doctor",
    "Appointment Date",
    "Appointment Time",
    "Symptoms",
    "Submission Date",
    "Submission Time",
]

# ---------------------------------------------------------------------
# Static demo data (easy to customize / extend for a college project)
# ---------------------------------------------------------------------

# Doctors list. To add a new doctor, simply append a dictionary here.
DOCTORS = [
    {
        "name": "Dr. Aarav Sharma",
        "specialization": "Cardiology",
        "experience": "15+ Years",
        "available": True,
        "photo": "doctor1.png",
    },
    {
        "name": "Dr. Priya Menon",
        "specialization": "Neurology",
        "experience": "12+ Years",
        "available": True,
        "photo": "doctor2.png",
    },
    {
        "name": "Dr. Rajesh Iyer",
        "specialization": "Orthopedics",
        "experience": "20+ Years",
        "available": False,
        "photo": "doctor3.png",
    },
    {
        "name": "Dr. Sneha Kapoor",
        "specialization": "Pediatrics",
        "experience": "10+ Years",
        "available": True,
        "photo": "doctor4.png",
    },
    {
        "name": "Dr. Imran Khan",
        "specialization": "General Medicine",
        "experience": "8+ Years",
        "available": True,
        "photo": "doctor5.png",
    },
    {
        "name": "Dr. Zara Okafor",
        "specialization": "Dermatology",
        "experience": "9+ Years",
        "available": True,
        "photo": "doctor6.png",
    },
]

# Departments used in the appointment form dropdown.
DEPARTMENTS = [
    "General Medicine",
    "Cardiology",
    "Neurology",
    "Orthopedics",
    "Pediatrics",
    "Dermatology",
    "Emergency Care",
    "Laboratory Services",
    "Diagnostic Imaging",
    "ICU Services",
]

# Services list. To add a new service, append a dictionary here.
SERVICES = [
    {"icon": "fa-stethoscope", "name": "General Medicine",
     "desc": "Comprehensive primary care and treatment for everyday health concerns."},
    {"icon": "fa-heart-pulse", "name": "Cardiology",
     "desc": "Advanced heart care, diagnostics, and cardiac treatment programs."},
    {"icon": "fa-brain", "name": "Neurology",
     "desc": "Expert care for brain, spine, and nervous system disorders."},
    {"icon": "fa-bone", "name": "Orthopedics",
     "desc": "Treatment for bones, joints, and musculoskeletal conditions."},
    {"icon": "fa-child", "name": "Pediatrics",
     "desc": "Compassionate healthcare for infants, children, and adolescents."},
    {"icon": "fa-hand-dots", "name": "Dermatology",
     "desc": "Skin, hair, and nail care with modern dermatological treatments."},
    {"icon": "fa-truck-medical", "name": "Emergency Care",
     "desc": "Round-the-clock emergency services with rapid response teams."},
    {"icon": "fa-flask-vial", "name": "Laboratory Services",
     "desc": "Accurate diagnostic tests with state-of-the-art lab equipment."},
    {"icon": "fa-x-ray", "name": "Diagnostic Imaging",
     "desc": "MRI, CT scans, X-rays, and ultrasound with precise imaging."},
    {"icon": "fa-bed-pulse", "name": "ICU Services",
     "desc": "Critical care units staffed by specialists 24 hours a day."},
]


# ---------------------------------------------------------------------
# Excel helper functions
# ---------------------------------------------------------------------
def ensure_excel_file():
    """
    Create the Excel file with header row if it does not already exist.
    Returns nothing; the file is created on disk.
    """
    if not os.path.exists(EXCEL_FILE):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Appointments"
        sheet.append(EXCEL_HEADERS)  # first row = column headers
        workbook.save(EXCEL_FILE)


def save_appointment(data: dict):
    """
    Append a single appointment as a new row in appointments.xlsx.
    `data` is a dictionary whose keys match EXCEL_HEADERS.
    """
    ensure_excel_file()

    # Load the existing workbook so previous rows are preserved.
    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook.active

    # Build the row in the exact column order defined in EXCEL_HEADERS.
    row = [data.get(header, "") for header in EXCEL_HEADERS]
    sheet.append(row)

    workbook.save(EXCEL_FILE)


# ---------------------------------------------------------------------
# Page routes
# ---------------------------------------------------------------------
@app.route("/")
def home():
    """Home page with hero, feature cards, and statistics."""
    return render_template("index.html", active="home")


@app.route("/about")
def about():
    """About hospital page: About Us, Mission, Vision, Why Choose Us."""
    return render_template("about.html", active="about")


@app.route("/doctors")
def doctors():
    """Doctors page rendering the DOCTORS list as profile cards."""
    return render_template("doctors.html", active="doctors", doctors=DOCTORS)


@app.route("/services")
def services():
    """Services page rendering the SERVICES list as cards."""
    return render_template("services.html", active="services", services=SERVICES)


@app.route("/appointment")
def appointment():
    """Appointment booking page with the booking form."""
    return render_template(
        "appointment.html",
        active="appointment",
        departments=DEPARTMENTS,
        doctors=DOCTORS,
    )


@app.route("/contact")
def contact():
    """Contact Us page with contact info and contact form."""
    return render_template("contact.html", active="contact")


# ---------------------------------------------------------------------
# Form submission endpoint (AJAX -> JSON response)
# ---------------------------------------------------------------------
@app.route("/submit-appointment", methods=["POST"])
def submit_appointment():
    """
    Receives the appointment form submission, validates required fields,
    and stores the data into appointments.xlsx as a new row.

    Returns JSON so the front-end can show a success popup without a
    full page reload.
    """
    # Read submitted fields (form-encoded from fetch()).
    form = request.form

    # Map of field-name -> Excel header.
    fields = {
        "patient_name": "Patient Name",
        "age": "Age",
        "gender": "Gender",
        "mobile": "Mobile Number",
        "email": "Email Address",
        "department": "Department",
        "doctor": "Preferred Doctor",
        "date": "Appointment Date",
        "time": "Appointment Time",
        "symptoms": "Symptoms",
    }

    # ---- Server-side validation of required fields ----
    # (All fields above are required.)
    missing = [
        header
        for key, header in fields.items()
        if not (form.get(key) or "").strip()
    ]
    if missing:
        return (
            jsonify(
                success=False,
                message="Please fill in all required fields: "
                + ", ".join(missing),
            ),
            400,
        )

    # ---- Build the appointment record ----
    now = datetime.now()
    record = {header: form.get(key, "").strip() for key, header in fields.items()}
    record["Submission Date"] = now.strftime("%Y-%m-%d")
    record["Submission Time"] = now.strftime("%H:%M:%S")

    # ---- Persist to Excel ----
    try:
        save_appointment(record)
    except Exception as exc:  # noqa: BLE001 - keep simple for a college project
        # If the file is open elsewhere (e.g. in Excel) saving can fail.
        return (
            jsonify(
                success=False,
                message="Could not save your appointment. Please try again. "
                f"({exc})",
            ),
            500,
        )

    # ---- Success response ----
    return jsonify(
        success=True,
        message="Appointment Request Submitted Successfully!",
    )


# ---------------------------------------------------------------------
# Contact form endpoint (kept simple: validates + returns success)
# ---------------------------------------------------------------------
@app.route("/submit-contact", methods=["POST"])
def submit_contact():
    """
    Handles the Contact Us form. For a college project we simply
    validate and acknowledge; no email server is configured.
    """
    form = request.form
    required = ["name", "email", "subject", "message"]
    missing = [f for f in required if not (form.get(f) or "").strip()]
    if missing:
        return (
            jsonify(success=False, message="Please complete all fields."),
            400,
        )

    return jsonify(
        success=True,
        message="Message Sent Successfully! We will get back to you soon.",
    )


# ---------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------
if __name__ == "__main__":
    # host=0.0.0.0 so the preview environment can detect the open port.
    # debug=True enables auto-reload during development.
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)
