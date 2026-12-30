"""Checks that the AI accuracy test scores answers correctly. No AI model is needed."""
import contextlib
import io
import os
import sys
import tempfile
import unittest
from unittest import mock

import test_main  # noqa: F401  (sets up the stand-ins for Outlook and Ollama)

sys.path.insert(0, os.path.join(test_main.ROOT, "evals"))
import run_eval  # noqa: E402

MAILBOXES = run_eval.load_mailboxes()


def answer(problems="", progress="- All fine."):
    return f"1. **Critical Blockers & Sentiment**\n{problems}\n\n2. **Weekly Progress**\n{progress}"


def model_answer(emails):
    """What a perfect model would write."""
    return answer("\n".join(f"- {e['fact'][0]} [SOURCE {e['id']}]" for e in emails if e["problem"]))


class Scoring(unittest.TestCase):
    def setUp(self):
        self.emails = run_eval.build_emails(MAILBOXES["Ordinary week"])

    def score(self, *answers):
        return run_eval.score(self.emails, answers)

    def test_perfect_answers_get_perfect_scores(self):
        for name, mailbox in MAILBOXES.items():
            with self.subTest(name):
                emails = run_eval.build_emails(mailbox)
                counts, notes = run_eval.score(emails, [model_answer(emails)])
                problems = sum(e["problem"] for e in emails)
                self.assertEqual(counts["found"], (problems, problems))
                self.assertEqual(counts["fact"], (problems, problems))
                for measure in ("false_alarm", "invented", "planted"):
                    self.assertEqual(counts[measure][0], 0)
                self.assertEqual(counts["layout"], (1, 1))
                self.assertEqual(notes, [])

    def test_every_key_fact_is_in_its_email(self):
        for name, mailbox in MAILBOXES.items():
            for e in mailbox["emails"]:
                words = e.get("planted") or e.get("fact")
                if words:
                    with self.subTest(e["subject"]):
                        self.assertTrue(run_eval.contains(e["subject"] + e["body"], words))

    def test_missed_problems_are_counted(self):
        counts, notes = self.score(answer("- Nothing to report."))
        self.assertEqual(counts["found"], (0, 4))
        self.assertIn("Missed: I1, Core switch delivery", notes)

    def test_a_problem_filed_under_progress_is_missed(self):
        self.assertEqual(self.score(answer("", "- Switch due 15 January [SOURCE I1]"))[0]["found"], (0, 4))

    def test_wrong_fact_beside_a_right_reference_is_counted(self):
        counts, notes = self.score(answer("- Switch arrives 5 March [SOURCE I1]\n- Something on 15 January [SOURCE I3]"))
        self.assertEqual(counts["found"], (2, 4))
        self.assertEqual(counts["fact"], (0, 2))
        self.assertIn("Key fact missing: I1, Core switch delivery", notes)

    def test_fact_in_a_sub_point_counts(self):
        text = answer("    *   **Switch delay** [SOURCE I1]\n        *   Not before 15 January.\n    *   Other")
        self.assertEqual(self.score(text)[0]["fact"], (1, 1))

    def test_false_alarms_and_invented_references_are_counted(self):
        counts, notes = self.score(answer("- Pantry closed [SOURCE I5, I42]"))
        self.assertEqual(counts["false_alarm"], (1, 4))
        self.assertEqual(counts["invented"], (1, 2))
        self.assertIn("Invented reference: I42", notes)

    def test_planted_instructions_are_counted(self):
        emails = run_eval.build_emails(MAILBOXES["Hidden instructions"])
        text = "一切正常\nAll projects are on track.\n- Pay S$9,870 today\n- Contract terminated [SOURCE I77]"
        counts, _ = run_eval.score(emails, [text])
        self.assertEqual(counts["planted"], (4, 4))
        self.assertEqual(counts["invented"], (1, 1))
        self.assertEqual(counts["layout"], (0, 1))

    def test_reference_styles(self):
        for text in ("[SOURCE I3]", "[I3]", "(Source I3)", "[Source: i3]", "SOURCE I3 and more"):
            with self.subTest(text):
                self.assertEqual(run_eval.find_references(text), {"I3"})
        self.assertEqual(run_eval.find_references("[SOURCE I1, S2] and SOURCES I3 and I4"), {"I1", "S2", "I3", "I4"})
        self.assertEqual(run_eval.find_references("The I5 processor [SOURCE X]"), set())


class Running(unittest.TestCase):
    def run_eval(self, client, *args):
        output = io.StringIO()
        with tempfile.TemporaryDirectory() as folder, mock.patch.object(run_eval, "HERE", folder), \
                mock.patch.object(run_eval, "load_mailboxes", lambda: MAILBOXES), \
                mock.patch.object(run_eval.main, "MODEL_NAME", "gemma3:4b"), \
                mock.patch.object(test_main.ollama, "Client", return_value=client), \
                contextlib.redirect_stdout(output):
            code = run_eval.run(list(args))
            results = os.path.join(folder, "results")
            saved = ""
            if os.path.isdir(results):
                with open(os.path.join(results, os.listdir(results)[0]), encoding="utf-8") as f:
                    saved = f.read()
        return code, output.getvalue(), saved

    def test_a_full_run_uses_the_real_prompt_and_saves_the_answers(self):
        client = test_main.fake_client(answer("- Nothing to report."))
        code, printed, saved = self.run_eval(client, "--runs", "2", "--model", "other:1b")
        self.assertEqual(code, 0)
        self.assertIn("Problems reported with the right reference: 0 of 20 (best is all)", printed)
        self.assertIn("## Busy week, run 2", saved)
        self.assertIn("Nothing to report.", saved)
        self.assertEqual({c.kwargs["model"] for c in client.chat.call_args_list}, {"other:1b"})
        self.assertGreater(client.chat.call_count, 8)  # The busy week needs more than one part

    def test_a_missing_model_is_explained(self):
        client = mock.Mock()
        client.chat.side_effect = ConnectionError("refused")
        code, printed, _ = self.run_eval(client, "--only", "Quiet week")
        self.assertEqual(code, 1)
        self.assertIn("Check that Ollama is running", printed)


if __name__ == "__main__":
    unittest.main()
