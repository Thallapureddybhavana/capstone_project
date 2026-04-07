## AI CV Job Analyzer

This project provides a Streamlit website that:

- accepts CV upload (`.pdf`, `.docx`, `.txt`)
- takes a job URL
- scrapes job page text
- compares CV and job requirements
- shows matched skills and skills to improve
- generates:
  - cold email
  - cover letter
  - interview tips

## Run Locally

### 1) Install dependencies

```powershell
pip install -e .
```

### 2) Start the website

```powershell
python -m streamlit run app.py
```

Then open the local URL shown in terminal (usually `http://localhost:8501`).

## Notes

- Some job pages block scraping or require JavaScript; in those cases, try another public job URL.
- Skill matching uses a predefined technical/professional skill list and keyword matching.
