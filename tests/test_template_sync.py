import subprocess
import tempfile
import unittest
from pathlib import Path

from template_sync import refresh_template


class RefreshTemplateTests(unittest.TestCase):
    def test_refreshes_template_from_origin_main(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            workspace = Path(temporary_directory)
            remote = workspace / "remote.git"
            project = workspace / "project"
            writer = workspace / "writer"
            project.mkdir()

            self.run_git(workspace, "init", "--bare", "--initial-branch=main", str(remote))
            self.run_git(project, "init", "-b", "main")
            self.run_git(project, "config", "user.name", "Template Test")
            self.run_git(project, "config", "user.email", "template-test@example.invalid")
            (project / "avtenta CGP.docx").write_bytes(b"old template")
            self.run_git(project, "add", "avtenta CGP.docx")
            self.run_git(project, "commit", "-m", "Initial template")
            self.run_git(project, "remote", "add", "origin", str(remote))
            self.run_git(project, "push", "-u", "origin", "main")

            self.run_git(workspace, "clone", str(remote), str(writer))
            self.run_git(writer, "config", "user.name", "Template Test")
            self.run_git(writer, "config", "user.email", "template-test@example.invalid")
            (writer / "avtenta CGP.docx").write_bytes(b"updated template")
            self.run_git(writer, "commit", "-am", "Update template")
            self.run_git(writer, "push", "origin", "main")

            refresh_template(project)

            self.assertEqual(
                (project / "avtenta CGP.docx").read_bytes(),
                b"updated template",
            )

    @staticmethod
    def run_git(directory, *arguments):
        subprocess.run(
            ["git", "-C", str(directory), *arguments],
            check=True,
            capture_output=True,
            text=True,
        )


if __name__ == "__main__":
    unittest.main()
