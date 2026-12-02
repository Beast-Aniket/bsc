# RLE / RPV Letter Generator

Streamlit web application for generating University of Mumbai Reserve Result (RLE / RPV) clearance letters in Microsoft Word (`.docx`) and exporting entered student records to Excel (`.xlsx`).

## Project Files

- `app.py` — Main Streamlit application
- `letter_generator.py` — Official `.docx` letter layout engine & exam list
- `excel_generator.py` — `.xlsx` batch data exporter
- `college_helper.py` — College code/name lookup helpers
- `college_master.py` — University of Mumbai college master dataset
- `logo.png` — University crest image (optional header toggle)
- `requirements.txt` — Python dependencies

## Run Locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud

1. Push this repository to GitHub.
2. In Streamlit Community Cloud, create a new app pointing to your repository.
3. Set **Main file path** to `app.py`.
4. Click **Deploy**.
