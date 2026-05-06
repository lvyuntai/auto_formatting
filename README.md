# Paper Format Reviser

DOCX thesis format analysis service with a built-in `niu-undergrad-thesis` profile based on the supplied NUIST undergraduate thesis template, writing specification, and GB/T 7714-2015 reference examples.

## Backend

```powershell
pip install -r requirements.txt
python main.py
```

Useful endpoints:

- `GET /profiles`
- `GET /profiles/niu-undergrad-thesis`
- `POST /documents`
- `POST /jobs/analyze/{document_id}`
- `POST /jobs/{job_id}/apply`
- `GET /documents/{document_id}/download`

## Frontend

```powershell
cd frontend
npm install
npm run dev
```

The frontend expects the API at `http://127.0.0.1:8000` by default.

## Skill

The repo-local skill is in `skills/paper-format-reviser`. It includes:

- Default NUIST thesis rules.
- GB/T 7714-2015 reference examples.
- A bundled DOCX template asset.
- Scripts for style extraction and thesis format validation.
