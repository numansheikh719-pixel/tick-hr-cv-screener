# CV Screener Web App

## Free hosting option: Streamlit Community Cloud
1. Create a GitHub account and a **public repository** named `cv-screener`.
2. Upload `app.py`, `requirements.txt`, and `packages.txt` to the repository root.
3. Visit https://share.streamlit.io/ and sign in with GitHub.
4. Select the repository, branch `main`, and main file `app.py`.
5. Deploy. Streamlit assigns a free `*.streamlit.app` address.

## Notes
- This web build supports multiple uploads, ZIP archives, PDF, DOCX, DOC and TXT.
- ZIP extraction and PDF/DOCX text extraction are implemented.
- RAR support depends on the hosting image's available extraction backend; the app shows a clear warning if unavailable. For guaranteed RAR support, deploy to a host/container where `unrar` or `bsdtar` is installed.
- This first web version uses transparent keyword-based scoring, not an LLM. It should be treated as HR decision support; always verify candidate details manually.
- Do not upload sensitive candidate CVs to a public GitHub repository. Only app source files should be in GitHub. CVs are uploaded through the deployed app.
- Free hosting can have usage limits, sleep/availability constraints, and ephemeral storage. Download the Excel report after each run.
