import tempfile
import unittest
from pathlib import Path
import subprocess
from unittest.mock import patch

from document_storage import (
    convert_to_pdf_and_publish,
    output_path,
    prepare_output_directory,
    publish_output_document,
)


class DocumentStorageTests(unittest.TestCase):
    def test_prepare_output_directory_creates_directory(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            project_root = Path(temporary_directory)
            output_directory = prepare_output_directory(project_root)
            self.assertTrue(output_directory.is_dir())
            self.assertEqual(output_directory, project_root / "output")

    def test_output_path_stays_in_output_directory(self):
        output_directory = prepare_output_directory()
        generated_path = output_path("Ponudba.docx")

        self.assertEqual(generated_path.parent, output_directory)
        self.assertEqual(generated_path.name, "Ponudba.docx")

    def test_publishes_only_generated_document_to_remote(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            workspace = Path(temporary_directory)
            remote = workspace / "remote.git"
            project = workspace / "project"
            project.mkdir()
            self.run_git(workspace, "init", "--bare", "--initial-branch=main", str(remote))
            self.run_git(project, "init", "-b", "main")
            self.run_git(project, "config", "user.name", "Document Test")
            self.run_git(project, "config", "user.email", "document-test@example.invalid")
            (project / ".gitignore").write_text("output/*\n!output/.gitkeep\n")
            output_directory = project / "output"
            output_directory.mkdir()
            (output_directory / ".gitkeep").write_text("")
            self.run_git(project, "add", ".gitignore", "output/.gitkeep")
            self.run_git(project, "commit", "-m", "Initialize test repository")
            self.run_git(project, "remote", "add", "origin", str(remote))
            self.run_git(project, "push", "-u", "origin", "main")

            (project / "README.md").write_text("staged local change")
            self.run_git(project, "add", "README.md")
            document = output_directory / "Generated.docx"
            document.write_bytes(b"generated document")

            self.assertTrue(publish_output_document(document, project))

            remote_files = self.run_git(
                project, "--git-dir", str(remote), "ls-tree", "-r", "--name-only", "main"
            )
            # Confirm the generated artifact reached the remote without including
            # unrelated staged work in the generated-document commit.
            self.assertIn("output/Generated.docx", remote_files)
            self.assertNotIn("README.md", remote_files)
            self.assertEqual(
                self.run_git(project, "diff", "--cached", "--name-only"),
                "README.md",
            )
            self.assertFalse(publish_output_document(document, project))

    def test_rejects_documents_outside_output(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            project = Path(temporary_directory)
            outside_document = project / "document.docx"
            outside_document.write_bytes(b"document")

            with self.assertRaises(ValueError):
                publish_output_document(outside_document, project)

    def test_refuses_to_push_unrelated_local_commits(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            workspace = Path(temporary_directory)
            remote = workspace / "remote.git"
            project = workspace / "project"
            project.mkdir()
            self.run_git(workspace, "init", "--bare", "--initial-branch=main", str(remote))
            self.run_git(project, "init", "-b", "main")
            self.run_git(project, "config", "user.name", "Document Test")
            self.run_git(project, "config", "user.email", "document-test@example.invalid")
            readme = project / "README.md"
            readme.write_text("committed")
            self.run_git(project, "add", "README.md")
            self.run_git(project, "commit", "-m", "Initialize test repository")
            self.run_git(project, "remote", "add", "origin", str(remote))
            self.run_git(project, "push", "-u", "origin", "main")

            readme.write_text("unpublished local change")
            self.run_git(project, "commit", "-am", "Unrelated local commit")
            output_directory = project / "output"
            output_directory.mkdir()
            document = output_directory / "Generated.docx"
            document.write_bytes(b"generated document")

            with self.assertRaisesRegex(RuntimeError, "unpublished or divergent changes"):
                publish_output_document(document, project)

            remote_files = self.run_git(
                project, "--git-dir", str(remote), "ls-tree", "-r", "--name-only", "main"
            )
            self.assertNotIn("output/Generated.docx", remote_files)

    def test_pdf_conversion_publishes_the_created_pdf(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            project = Path(temporary_directory)
            output_directory = prepare_output_directory(project)
            document = output_directory / "Generated.docx"
            document.write_bytes(b"generated word document")
            pdf_document = document.with_suffix(".pdf")

            def convert_with_stub(command, **_kwargs):
                self.assertEqual(command[0], "libreoffice")
                pdf_document.write_bytes(b"generated pdf")

            with (
                patch("document_storage.subprocess.run", side_effect=convert_with_stub),
                patch("document_storage.publish_output_document") as publish,
            ):
                result = convert_to_pdf_and_publish(document, project)

            self.assertEqual(result, pdf_document)
            publish.assert_called_once_with(pdf_document, project)

    @staticmethod
    def run_git(directory, *arguments):
        return subprocess.run(
            ["git", "-C", str(directory), *arguments],
            check=True,
            capture_output=True,
            text=True,
        ).stdout.strip()


if __name__ == "__main__":
    unittest.main()
