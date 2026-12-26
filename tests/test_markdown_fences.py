"""Regression tests for the read-only Typora Markdown audit."""

import io
import runpy
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from tempfile import TemporaryDirectory


SKILL = Path(__file__).resolve().parents[1] / "skills" / "typora-markdown-conventions"
audit = runpy.run_path(str(SKILL / "scripts" / "audit_markdown.py"))["audit"]


def audit_output(path):
    output = io.StringIO()
    with redirect_stdout(output):
        count = audit(path)
    return count, output.getvalue()


class MarkdownFenceTests(unittest.TestCase):
    def audit_text(self, text):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "report.md"
            path.write_text(text, encoding="utf-8")
            return audit_output(path)

    def test_skill_examples_keep_only_literal_review_warnings(self):
        path = SKILL / "SKILL.md"
        self.assertIn("````markdown\n```json", path.read_text(encoding="utf-8"))
        count, output = audit_output(path)
        self.assertGreater(count, 0)
        self.assertEqual(count, output.count("review backticked math-like token `H_t`"))

    def test_inner_fences_are_code_until_a_matching_close(self):
        for marker, other in [("`", "~"), ("~", "`")]:
            with self.subTest(marker=marker):
                count, output = self.audit_text(
                    f"  {marker * 4}markdown\n"
                    f"{marker * 3}\n"
                    f"{other * 4}\n"
                    f"{marker * 4}python\n"
                    "inside_token\n$$\n"
                    f"   {marker * 5} \t\n"
                    "outside_token\n"
                )
                self.assertEqual(count, 1, output)
                self.assertIn(":8: raw underscore token 'outside_token'", output)

    def test_missing_language_is_reported_only_on_open(self):
        count, output = self.audit_text("  ```  \ninside_token\n```\n")
        self.assertEqual(count, 1, output)
        self.assertIn(":1: fenced code block has no language", output)

    def test_invalid_closers_leave_the_block_open(self):
        for opener, line in [
            ("```", "```python"),
            ("````", "```"),
            ("````", "~~~~"),
            ("````", "````` # comment"),
        ]:
            with self.subTest(opener=opener, line=line):
                count, output = self.audit_text(f"{opener}markdown\n{line}\ninside_token\n")
                self.assertEqual(count, 1, output)
                self.assertIn("unclosed fenced code block", output)

    def test_math_after_fence_is_checked(self):
        text = "~~~text\n$$\n~~~\n$H_t$\n$$\nS_t = H_t\n"
        self.assertEqual(self.audit_text(text + "$$\n"), (0, ""))
        count, output = self.audit_text(text)
        self.assertEqual(count, 1, output)
        self.assertIn("unclosed display-math block", output)


if __name__ == "__main__":
    unittest.main()
