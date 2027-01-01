"""Privacy, reply-tracking, setup and lost-text checks. The mailbox, model and Telegram are all fake."""
import ast
import contextlib
import datetime
import io
import os
import sys
import tempfile
import types
import unittest
from unittest import mock

import requests
from docx import Document

NOW = datetime.datetime(2026, 12, 29, 8, 0)
TOKEN = "123456:FAKE-TOKEN"

# Outlook and Ollama aren't needed to run these tests
win32com = types.ModuleType("win32com")
win32com.client = types.ModuleType("win32com.client")
win32com.client.Dispatch = None
ollama = types.ModuleType("ollama")
ollama.Client = None
sys.modules.update({"win32com": win32com, "win32com.client": win32com.client, "ollama": ollama})

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
sys.path.insert(0, ROOT)
import audit_tool  # noqa: E402
import main  # noqa: E402


class Items(list):
    """Like Outlook's Items: unsorted until Sort is called."""

    def Sort(self, field, descending):
        field = field.strip("[]")
        self.sort(key=lambda m: getattr(m, field), reverse=descending)


class Folder:
    def __init__(self, items=(), folders=()):
        self._items = list(items)
        self.Folders = list(folders)

    @property
    def Items(self):
        return Items(self._items)


def mail(days_ago, conversation, subject="Subject", body="Body", message_class="IPM.Note"):
    # pywin32 returns local time wrongly labelled as UTC
    when = (NOW - datetime.timedelta(days=days_ago)).replace(tzinfo=datetime.timezone.utc)
    return types.SimpleNamespace(
        ReceivedTime=when, SentOn=when, ConversationID=conversation, ConversationTopic=subject,
        EntryID=f"ENTRY-{subject}", To="Alex Example", SenderName="Alex Example",
        Subject=subject, Body=body, MessageClass=message_class,
    )


def fetch(inbox=(), sent=(), subfolders=()):
    folders = {6: Folder(inbox, subfolders), 5: Folder(sent)}
    namespace = types.SimpleNamespace(GetDefaultFolder=folders.__getitem__)
    app = types.SimpleNamespace(GetNamespace=lambda name: namespace)
    with mock.patch.object(win32com.client, "Dispatch", lambda name: app):
        return main.get_pmo_data(NOW)


def fake_client(content="ok", done_reason="stop", prompt_eval_count=100):
    client = mock.Mock()
    client.chat.return_value = {
        "message": {"content": content}, "done_reason": done_reason, "prompt_eval_count": prompt_eval_count}
    return client


def waiting_subjects(**mailbox):
    return [w["subject"] for w in fetch(**mailbox)[1]]


class ReplyTracking(unittest.TestCase):
    def test_no_reply_after_seven_days_is_waiting(self):
        self.assertEqual(waiting_subjects(sent=[mail(10, "a", "Quote")]), ["Quote"])

    def test_recent_email_is_not_waiting_yet(self):
        self.assertEqual(waiting_subjects(sent=[mail(0.001, "a"), mail(6.9, "b")]), [])

    def test_email_past_the_follow_up_limit_is_dropped(self):
        self.assertEqual(waiting_subjects(sent=[mail(31, "a")]), [])

    def test_later_reply_clears_it(self):
        self.assertEqual(waiting_subjects(sent=[mail(10, "a")], inbox=[mail(9, "a")]), [])

    def test_earlier_email_in_thread_is_not_a_reply(self):
        self.assertEqual(waiting_subjects(sent=[mail(10, "a", "SOW")], inbox=[mail(11, "a")]), ["SOW"])

    def test_reply_filed_in_a_nested_subfolder_counts(self):
        nested = Folder(folders=[Folder([mail(9, "a")])])
        self.assertEqual(waiting_subjects(sent=[mail(10, "a")], subfolders=[nested]), [])

    def test_out_of_office_is_not_a_reply(self):
        auto = mail(9, "a", message_class="IPM.Note.Rules.OofTemplate.Microsoft")
        self.assertEqual(waiting_subjects(sent=[mail(10, "a", "Quote")], inbox=[auto]), ["Quote"])

    def test_only_the_latest_sent_email_counts(self):
        two_old = [mail(20, "a", "First"), mail(10, "a", "Chaser")]
        self.assertEqual(waiting_subjects(sent=two_old), ["Chaser"])
        chased_yesterday = [mail(20, "a", "First"), mail(1, "a", "Chaser")]
        self.assertEqual(waiting_subjects(sent=chased_yesterday), [])

    def test_meeting_responses_are_ignored(self):
        accepted = mail(10, "a", message_class="IPM.Schedule.Meeting.Resp.Pos")
        self.assertEqual(waiting_subjects(sent=[accepted]), [])

    def test_summary_covers_the_last_seven_days_only(self):
        data, _, _ = fetch(inbox=[mail(8, "a", "Old"), mail(1, "b", "New")], sent=[mail(10, "c", "Older")])
        self.assertEqual([e["subject"] for e in data], ["New"])


class Privacy(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.addCleanup(self.folder.cleanup)
        settings = {"TELEGRAM_TOKEN": TOKEN, "TELEGRAM_CHAT_ID": "1", "OUTPUT_DIR": self.folder.name}
        for name, value in settings.items():
            patcher = mock.patch.object(main, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)

    def failed_response(self, url, **kwargs):
        response = requests.Response()
        response.status_code, response.reason, response.url = 400, "Bad Request", url
        return response

    def test_telegram_gets_counts_only(self):
        client = fake_client("SECRET-SUMMARY")
        data, waiting, skipped = fetch(
            inbox=[mail(1, "a", "SECRET-SUBJECT", "SECRET-BODY")], sent=[mail(10, "b", "SECRET-CHASER")])
        with mock.patch.object(main, "get_pmo_data", lambda: (data, waiting, skipped)), \
                mock.patch.object(ollama, "Client", return_value=client) as make_client, \
                mock.patch.object(main.datetime, "datetime", wraps=datetime.datetime) as clock, \
                mock.patch.object(requests, "post") as post, mock.patch("builtins.print"):
            clock.today.return_value = NOW
            main.main()
        payload = post.call_args.kwargs["data"]
        self.assertIn("1 emails summarised, 1 waiting", payload["text"])
        self.assertNotIn("SECRET", str(post.call_args))
        self.assertNotIn("parse_mode", payload)
        make_client.assert_called_once_with(host="http://127.0.0.1:11434", trust_env=False)

    def test_bot_token_is_never_logged(self):
        broken = requests.ConnectionError(f"Max retries: /bot{TOKEN}/sendMessage")
        for behaviour in (self.failed_response, broken):
            with self.subTest(behaviour), self.assertLogs(level="INFO") as logs, \
                    mock.patch.object(requests, "post", side_effect=behaviour):
                main.notify_telegram(1, 0)
            self.assertIn("Telegram failed", "".join(logs.output))
            self.assertNotIn(TOKEN, "".join(logs.output))

    def test_nothing_is_sent_when_telegram_is_not_set_up(self):
        with mock.patch.object(main, "TELEGRAM_TOKEN", None), mock.patch.object(requests, "post") as post:
            main.notify_telegram(1, 0)
        post.assert_not_called()

    def test_report_lists_waiting_emails_under_their_own_heading(self):
        data, waiting, _ = fetch(sent=[mail(10, "a", "Quote")])
        document = Document(main.save_report(["Summary"], data, waiting))
        headings = [p.text for p in document.paragraphs if p.style.name.startswith("Heading")]
        self.assertEqual(headings[0], "Waiting for a reply (7 days or more)")
        self.assertIn("[W1] Quote. To: Alex Example. Sent 19 Dec 2026, 10 days ago.",
                      [p.text for p in document.paragraphs])
        self.assertEqual(document.tables[0].rows[1].cells[2].text, "ENTRY-Quote")


class Setup(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        patcher = mock.patch.object(main, "OUTPUT_DIR", folder.name)
        patcher.start()
        self.addCleanup(patcher.stop)

    def run_quietly(self, function, *args):
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            code = function(*args)
        return code, output.getvalue()

    def test_every_imported_package_is_in_requirements(self):
        package_names = {"win32com": "pywin32", "docx": "python-docx", "dotenv": "python-dotenv"}
        with open(os.path.join(ROOT, "requirements.txt")) as f:
            required = {line.split(";")[0].split("==")[0].strip() for line in f if line.strip()}
        for script in ("main.py", "audit_tool.py"):
            with open(os.path.join(ROOT, script), encoding="utf-8") as f:
                nodes = list(ast.walk(ast.parse(f.read())))
            names = {a.name for n in nodes if isinstance(n, ast.Import) for a in n.names}
            names |= {n.module for n in nodes if isinstance(n, ast.ImportFrom)}
            for name in {n.split(".")[0] for n in names} - set(sys.stdlib_module_names) - {"main"}:
                self.assertIn(package_names.get(name, name), required, script)

    def test_template_is_what_the_model_gets(self):
        client = fake_client()
        data, _, _ = fetch(inbox=[mail(1, "a", "Quote")])
        with mock.patch.object(ollama, "Client", return_value=client):
            main.generate_summary(data)
        prompt = client.chat.call_args.kwargs["messages"][1]["content"]
        with open(main.TEMPLATE_PATH, encoding="utf-8") as f:
            self.assertTrue(prompt.startswith(f.read().strip()))
        self.assertIn("SOURCE [I1] INBOX", prompt)

    def test_missing_classic_outlook_is_explained(self):
        with mock.patch.object(win32com.client, "Dispatch", side_effect=OSError("Invalid class string")), \
                mock.patch.object(main.datetime, "datetime", wraps=datetime.datetime) as clock:
            clock.today.return_value = NOW
            code, output = self.run_quietly(main.main)
        self.assertEqual(code, 1)
        self.assertIn("The new Outlook will not work", output)

    def test_audit_tool_opens_the_email_behind_a_reference(self):
        data, waiting, _ = fetch(inbox=[mail(1, "a", "One"), mail(2, "b", "Two")])
        main.save_report(["Summary"], data, waiting)
        outlook = mock.Mock()
        with mock.patch.object(main, "open_outlook", return_value=outlook):
            code, _ = self.run_quietly(audit_tool.run, ["[i2]"])
        self.assertEqual(code, 0)
        outlook.GetItemFromID.assert_called_once_with("ENTRY-Two")
        outlook.GetItemFromID.return_value.Display.assert_called_once_with()

    def test_audit_tool_explains_an_unknown_reference_or_missing_report(self):
        self.assertIn("No reports found", self.run_quietly(audit_tool.run, ["I1"])[1])
        main.save_report(["Summary"], *fetch(inbox=[mail(1, "a")]))
        code, output = self.run_quietly(audit_tool.run, ["I99"])
        self.assertEqual(code, 1)
        self.assertIn("I99 is not in Summary_", output)


class LostText(unittest.TestCase):
    HEADER = "From: Alex Example\r\nSent: Monday, 28 December 2026 9:00 AM\r\nTo: Sam\r\nSubject: Quote\r\n\r\nOld text"

    def summarise(self, data, client):
        with mock.patch.object(ollama, "Client", return_value=client):
            return main.generate_summary(data)

    def test_ordinary_text_is_kept(self):
        for text in (
            "New dates from: 3 Jan to 9 Jan. Vendor is blocked.",
            "From: 3 Jan\nTo: 9 Jan\nPlease confirm.",
            "Regression found. The vendor wrote: it will slip.\nPlease escalate.",
            "On 3 Jan the vendor wrote:\nwe need two more weeks.",
            "Join the call\n" + "_" * 40 + "\nMeeting ID: 000",
        ):
            with self.subTest(text):
                self.assertEqual(main.clean_body(text), text)

    def test_quoted_history_is_dropped(self):
        for history in (
            self.HEADER,
            "_" * 32 + "\r\n" + self.HEADER,
            "-----Original Message-----\r\n" + self.HEADER,
            "On Mon, 28 Dec 2026 at 09:00, Alex Example <alex@example.com> wrote:\r\n> Old text",
            "On Mon, 28 Dec 2026 at 09:00, Alex Example\r\n<alex@example.com> wrote:\r\n> Old text",
        ):
            with self.subTest(history):
                self.assertEqual(main.clean_body("Approved.\r\n\r\n" + history, "RE: Quote"), "Approved.")

    def test_forwarded_text_is_kept(self):
        self.assertIn("Old text", main.clean_body("FYI\r\n\r\n" + self.HEADER, "FW: Quote"))
        self.assertIn("Old text", main.clean_body(self.HEADER))  # Nothing above it to keep

    def test_long_links_are_shortened(self):
        link = "https://example.com/" + "a1" * 200
        self.assertEqual(main.clean_body(f"See <{link}> today"), "See <[link: example.com]> today")

    def test_busy_week_reaches_the_model_in_full_and_within_its_limit(self):
        for body in ("word " * 900, "12:30 S$9 " * 400, "\u9879\u76ee" * 2000):
            with self.subTest(body[:10]):
                client = fake_client()
                data, _, _ = fetch(inbox=[mail(i / 20, str(i), f"Mail {i}", body) for i in range(1, 101)])
                summaries = self.summarise(data, client)
                prompts = [c.kwargs["messages"][1]["content"] for c in client.chat.call_args_list]
                self.assertEqual(len(summaries), len(prompts))
                self.assertGreater(len(prompts), 1)
                for e in data:
                    self.assertEqual(sum(f"SOURCE [{e['id']}] " in p for p in prompts), 1)
                for prompt, call in zip(prompts, client.chat.call_args_list):
                    self.assertEqual(call.kwargs["options"], {"num_ctx": 16384, "num_predict": 2048})
                    self.assertLessEqual(main.estimate_tokens(prompt), 16384 - 2048)

    def test_report_says_what_is_missing(self):
        unreadable = mail(1, "b")
        del unreadable.Body
        data, waiting, skipped = fetch(inbox=[mail(2, "a", body="x" * 5000), unreadable, mail(1, "c")])
        with tempfile.TemporaryDirectory() as folder, mock.patch.object(main, "OUTPUT_DIR", folder):
            document = Document(main.save_report(["One", "Two"], data, waiting, skipped))
        text = [p.text for p in document.paragraphs]
        self.assertIn(
            "Emails given to the AI model: 2. Shortened because they were very long: I3. "
            "Left out because Outlook could not read them: 1.", text)
        self.assertIn("Part 2 of 2", text)

    def test_a_cut_off_answer_or_prompt_is_marked(self):
        data, _, _ = fetch(inbox=[mail(1, "a")])
        self.assertIn("stopped before finishing", self.summarise(data, fake_client(done_reason="length"))[0])
        self.assertIn("may be missing", self.summarise(data, fake_client(prompt_eval_count=16384))[0])


if __name__ == "__main__":
    unittest.main()
