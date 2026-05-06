from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = PROJECT_ROOT / "data"
PROFILE_DIR = DATA_DIR / "profiles"
STORAGE_DIR = PROJECT_ROOT / "storage"
DOCUMENTS_DIR = STORAGE_DIR / "documents"
JOBS_DIR = STORAGE_DIR / "jobs"
