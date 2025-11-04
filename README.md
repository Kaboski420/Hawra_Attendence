# Technical Training Institute - Registration & Attendance App

Simple Gradio app for student registration and attendance with time-window gating and GPS capture.

## Features
- Register students (Name + ID) once; saved to `data/registrations.xlsx`.
- Attendance open only during configured time windows (default: 13:00–13:10).
- Attendance records saved to `data/attendance.xlsx` with timestamp and GPS (if allowed).
- Logo rendered from `TECHNICAL TRAINING INSTITUTE.pdf` (first page) if PyMuPDF is available.

## Requirements
- Python 3.9+
- Mobile users (Android/iPhone) can open the app URL in a browser. The browser will prompt for location permissions during attendance marking.

Install dependencies:

```bash
pip install -r requirements.txt
```

## Run
From the project directory:

```bash
python app.py
```

- The app starts on `http://0.0.0.0:7860` (accessible on your local network). On the machine running the app, open `http://localhost:7860`.
- To expose to the internet, you can run Gradio with `share=True` (edit `app.py`) or use your own reverse proxy/VPN.

## Configure Attendance Windows
Edit `ATTENDANCE_WINDOWS` in `app.py`:

```python
ATTENDANCE_WINDOWS = [
    (time(13, 0), time(13, 10)),
    # (time(18, 0), time(18, 10)),  # add more windows if needed
]
```

## Data Files
- Registrations: `data/registrations.xlsx`
- Attendance: `data/attendance.xlsx`

Both files are created automatically on first run.

## Logo
Place `TECHNICAL TRAINING INSTITUTE.pdf` at the project root (already included). The app attempts to render the first page to `data/tti_logo.png`. If rendering fails, a text header is shown instead.

## Notes
- GPS capture relies on the user's browser geolocation API. If permission is denied, attendance is still recorded without coordinates.
- Duplicate registration is prevented by `Student ID`.


