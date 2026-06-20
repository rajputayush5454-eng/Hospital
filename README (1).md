# AI Care Hospital

**Smart Healthcare Powered by Excellence** — a modern, fully responsive hospital website built with Flask, Bootstrap 5, and Excel-based storage.

## Tech Stack
- **Frontend:** HTML5, CSS3, JavaScript, Bootstrap 5, Font Awesome
- **Backend:** Python Flask
- **Storage:** Excel file (`appointments.xlsx`) via OpenPyXL

## Project Structure
```
.
├── app.py                  # Flask backend (routes + Excel logic)
├── requirements.txt        # Python dependencies
├── templates/              # Jinja2 HTML templates
│   ├── base.html           # Shared layout (navbar + footer)
│   ├── index.html          # Home page
│   ├── about.html          # About Hospital
│   ├── doctors.html        # Doctors
│   ├── services.html       # Services
│   ├── appointment.html    # Book Appointment (+ success modal)
│   └── contact.html        # Contact Us
├── static/
│   ├── css/style.css       # Custom theme (white / blue / teal)
│   ├── js/script.js        # Animations, counters, form submission
│   └── images/             # Hero, about, and doctor photos
└── appointments.xlsx       # Auto-created on first booking
```

## How to Run
```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Start the server
python app.py

# 3. Open in your browser
http://localhost:5000
```

## Appointment Storage
When a patient submits the booking form, the data is appended as a new row to
`appointments.xlsx` with these columns:

`Patient Name · Age · Gender · Mobile Number · Email Address · Department ·
Preferred Doctor · Appointment Date · Appointment Time · Symptoms ·
Submission Date · Submission Time`

The file is created automatically on the first submission if it does not exist.

## Customizing (easy for a college project)
- **Add a doctor:** append a dictionary to the `DOCTORS` list in `app.py`.
- **Add a service:** append a dictionary to the `SERVICES` list in `app.py`.
- **Add a department:** append a string to the `DEPARTMENTS` list in `app.py`.
- **Change colors:** edit the CSS variables at the top of `static/css/style.css`.
