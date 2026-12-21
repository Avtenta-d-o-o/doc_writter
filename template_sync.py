import os
import stat
import subprocess
import tempfile
from pathlib import Path


TEMPLATE_NAME = "avtenta CGP.docx"


def refresh_template(project_root=None):
    root = Path(project_root) if project_root else Path(__file__).resolve().parent
    template = root / TEMPLATE_NAME

    try:
        subprocess.run(
            ["git", "-C", str(root), "fetch", "--quiet", "origin", "main"],
            check=True,
            capture_output=True,
            text=True,
        )
        latest = subprocess.run(
            ["git", "-C", str(root), "show", f"FETCH_HEAD:{TEMPLATE_NAME}"],
            check=True,
            capture_output=True,
        ).stdout
    except FileNotFoundError as error:
        raise RuntimeError("Git is required to refresh the Avtenta CGP template.") from error
    except subprocess.CalledProcessError as error:
        detail = error.stderr.strip() if isinstance(error.stderr, str) else ""
        if not detail:
            detail = "Git could not fetch the latest template from origin/main."
        raise RuntimeError(f"Could not refresh the Avtenta CGP template: {detail}") from error

    if template.read_bytes() == latest:
        return

    permissions = stat.S_IMODE(template.stat().st_mode)
    temporary_path = None
    try:
        with tempfile.NamedTemporaryFile(dir=root, delete=False) as temporary_file:
            temporary_file.write(latest)
            temporary_path = Path(temporary_file.name)
        os.chmod(temporary_path, permissions)
        os.replace(temporary_path, template)
    finally:
        if temporary_path and temporary_path.exists():
            temporary_path.unlink()
