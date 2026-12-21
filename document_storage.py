import subprocess
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parent
SUPPORTED_DOCUMENT_SUFFIXES = {".docx", ".pdf"}


def prepare_output_directory(project_root=None):
    root = Path(project_root).resolve() if project_root else PROJECT_ROOT
    output_directory = root / "output"
    output_directory.mkdir(parents=True, exist_ok=True)
    return output_directory


def output_path(filename, project_root=None):
    return prepare_output_directory(project_root) / filename


def convert_to_pdf_and_publish(document_path, project_root=None):
    root = Path(project_root).resolve() if project_root else PROJECT_ROOT
    document = Path(document_path)
    if not document.is_absolute():
        document = root / document
    document = document.resolve()
    output_directory = prepare_output_directory(root).resolve()

    if document.parent != output_directory or document.suffix.lower() != ".docx":
        raise ValueError("Only .docx files in output/ can be converted to PDF.")
    if not document.is_file():
        raise FileNotFoundError(f"Word document does not exist: {document}")

    try:
        subprocess.run(
            [
                "libreoffice",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(output_directory),
                str(document),
            ],
            check=True,
            capture_output=True,
            text=True,
        )
    except FileNotFoundError as error:
        raise RuntimeError("LibreOffice is required to convert documents to PDF.") from error
    except subprocess.CalledProcessError as error:
        detail = error.stderr.strip() or error.stdout.strip()
        if not detail:
            detail = "LibreOffice could not convert the document."
        raise RuntimeError(f"Could not convert document to PDF: {detail}") from error

    pdf_document = document.with_suffix(".pdf")
    if not pdf_document.is_file():
        raise RuntimeError(f"LibreOffice did not create the expected PDF: {pdf_document}")
    publish_output_document(pdf_document, root)
    return pdf_document


def publish_output_document(document_path, project_root=None):
    root = Path(project_root).resolve() if project_root else PROJECT_ROOT
    output_directory = prepare_output_directory(root).resolve()
    document = Path(document_path)
    if not document.is_absolute():
        document = root / document
    document = document.resolve()

    if document.parent != output_directory:
        raise ValueError("Generated documents must be saved directly in output/.")
    if document.suffix.lower() not in SUPPORTED_DOCUMENT_SUFFIXES:
        raise ValueError("Only generated .docx and .pdf files can be published.")
    if not document.is_file():
        raise FileNotFoundError(f"Generated document does not exist: {document}")

    relative_path = document.relative_to(root)
    branch = _run_git(root, "branch", "--show-current")
    if not branch:
        raise RuntimeError("Cannot publish a generated document from a detached HEAD.")

    _run_git(root, "fetch", "--quiet", "origin", branch)
    remote_head = _run_git(root, "rev-parse", "FETCH_HEAD")
    local_head = _run_git(root, "rev-parse", "HEAD")
    published_pending_commit = False
    if local_head != remote_head:
        ahead = int(_run_git(root, "rev-list", "--count", f"{remote_head}..{local_head}"))
        behind = int(_run_git(root, "rev-list", "--count", f"{local_head}..{remote_head}"))
        pending_commit_is_document = (
            ahead == 1
            and behind == 0
            and _run_git(root, "log", "-1", "--format=%s")
            == f"Add generated document: {document.name}"
            and _run_git(
                root,
                "diff-tree",
                "--no-commit-id",
                "--name-only",
                "-r",
                "HEAD",
            )
            == str(relative_path)
        )
        if pending_commit_is_document:
            _run_git(root, "push", "origin", branch)
            published_pending_commit = True
        else:
            raise RuntimeError(
                "Cannot publish generated document while the current branch has "
                "unpublished or divergent changes."
            )

    _run_git(root, "add", "-f", "--", str(relative_path))
    diff = subprocess.run(
        ["git", "-C", str(root), "diff", "--cached", "--quiet", "--", str(relative_path)],
        capture_output=True,
        text=True,
        check=False,
    )
    if diff.returncode == 0:
        return published_pending_commit
    if diff.returncode != 1:
        detail = diff.stderr.strip() or "Git could not inspect the staged document."
        raise RuntimeError(f"Could not publish generated document: {detail}")

    _run_git(
        root,
        "commit",
        "-m",
        f"Add generated document: {document.name}",
        "-m",
        "Co-authored-by: copilot-swe-agent[bot] <198982749+Copilot@users.noreply.github.com>",
        "--only",
        "--",
        str(relative_path),
    )
    _run_git(root, "push", "origin", branch)
    return True


def _run_git(root, *arguments):
    try:
        result = subprocess.run(
            ["git", "-C", str(root), *arguments],
            check=True,
            capture_output=True,
            text=True,
        )
    except FileNotFoundError as error:
        raise RuntimeError("Git is required to publish generated documents.") from error
    except subprocess.CalledProcessError as error:
        detail = error.stderr.strip() or error.stdout.strip()
        if not detail:
            detail = f"git {' '.join(arguments)} failed."
        raise RuntimeError(f"Could not publish generated document: {detail}") from error
    return result.stdout.strip()
