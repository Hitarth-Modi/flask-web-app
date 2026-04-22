# User Journey Excel Generator

This Flask app wraps the existing `main.py` processing pipeline and turns uploaded CSV event exports into one downloadable `final_combined_output.xlsx` workbook.

## Project Structure

```text
.
├── app.py
├── main.py
├── URL_to_Page.xlsx
├── templates/
│   └── index.html
├── static/
│   └── styles.css
├── uploads/
├── processed/
├── requirements.txt
└── Procfile
```

## Run Locally

1. Create and activate a virtual environment:

```bash
python3 -m venv .venv
source .venv/bin/activate
```

2. Install dependencies:

```bash
pip install -r requirements.txt
```

3. Start the Flask app:

```bash
python app.py
```

4. Open `http://127.0.0.1:5000`, upload one or more CSV files, then download `final_combined_output.xlsx`.

## Required CSV Columns

Each uploaded CSV must include:

```text
Distinct ID, Event Name, Time, cta_name, Current URL
```

The remaining profile columns are optional because the existing pipeline already handles missing summary fields.

## Deploy With GitHub and Render

1. Push this project to a GitHub repository.
2. In Render, create a new Web Service from that repository.
3. Use Python as the runtime.
4. Set the build command:

```bash
pip install -r requirements.txt
```

5. Set the start command:

```bash
gunicorn app:app
```

6. Add a `SECRET_KEY` environment variable in Render for production sessions.
7. Deploy, then open the Render URL and upload CSV files.

## Notes

- `URL_to_Page.xlsx` must stay in the project root because `main.py` loads it from there.
- Uploaded CSV files are deleted after processing.
- Generated Excel files are kept for download and automatically cleaned after 24 hours.
- `main.py` processing logic is not rewritten; the Flask app calls its existing functions.
