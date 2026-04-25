from pathlib import Path

# Default to the repository folder so the project can be shared safely.
# If you want to save HYSYS cases somewhere else, replace this value with
# your own path, for example: Path(r"C:\path\to\your\hysys\workspace")
HYSYS_WORKDIR = Path(__file__).resolve().parent


def get_case_path(file_name: str) -> str:
    """Return an absolute path for a HYSYS case file inside the work folder."""
    return str(HYSYS_WORKDIR / file_name)
