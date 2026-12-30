# 📧 Local Email Intelligence Engine (v1.1)

A local-first, privacy-focused IT Project Management assistant that parses Outlook emails using **Gemma 3 4B** (via Ollama) to generate daily action reports and "No-Reply" tracking.

> [!IMPORTANT]
> **This tool only works with classic Outlook for Windows.** It does not work with the new Outlook for Windows, which many current Windows PCs come with, or with Outlook on the web. It reads email through the Outlook Object Model, which [Microsoft does not support in the new Outlook](https://support.microsoft.com/en-us/outlook/getstarted/feature-comparison-between-new-outlook-and-classic-outlook). Outlook on the web runs in a browser, so there is no Outlook program on the PC for the tool to read from.

## 🚀 Overview
This system automates the tedious task of morning email triage. It pulls data from your local Outlook application, processes it through a local LLM, and saves a structured summary with an audit trail as a Microsoft Word report on your computer. Telegram can tell you when the report is ready.

### Key Features
* **Local-First Privacy**: The tool sends no email content off your machine. The model is always called on this computer (`127.0.0.1:11434`), and the optional Telegram message holds only two counts: emails summarised and emails waiting for a reply.
* **No-Reply Detection**: Lists emails you sent 7 to 30 days ago that have had no reply since. Only the latest email you sent in each conversation counts, and out-of-office messages don't count as replies. The dates are checked in code, not by the AI model. It looks for replies in your Inbox and its subfolders, so a reply you deleted or moved elsewhere is missed.
* **No Silent Gaps**: A busy week is split into parts so that every email fits what the AI model can hold. The report says how many emails the model was given, which very long ones were shortened, and how many Outlook could not read.
* **Human Accountability**: Every summary point is tied to a **MAPI EntryID**, allowing for instant auditing of sources.
* **Sentiment Analysis**: Flags high-urgency or frustrated stakeholder tones.

---

## 🛠️ Project Structure
* `main.py`: The core engine for data extraction and LLM processing. The limits, such as how much the AI model holds at once, are near the top.
* `audit_tool.py`: Opens the original email in Outlook from its reference in the report, such as `I3`.
* `tests/`: Checks for privacy, reply tracking, setup and lost text, using a made-up mailbox.
* `evals/`: Scores the AI model on made-up mailboxes with known answers.
* `templates/pmo_standard.txt`: The instructions given to the AI model. Edit this file to change the summary.
* `reports/`: Local archive of generated Word (.docx) summaries.
* `.env.example`: Settings to copy into your own `.env`, which Git ignores because it can hold your Telegram token.

---

## 📦 Setup Instructions

### 1. Prerequisites
* Windows OS with **classic Outlook** installed and set up with your email account. The new Outlook and Outlook on the web will not work.
* [Ollama](https://ollama.com/) installed and running on the same PC.
* Python 3.10+ and Git.

### 2. Installation

Run these in Command Prompt:

```
git clone https://github.com/sebbysg/Local-Email-Intelligence-Engine.git Email-Intelligence
cd Email-Intelligence
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
ollama pull gemma3:4b
copy .env.example .env
```

### 3. Settings
Everything in `.env` is optional. Open it to choose where reports are saved, or to add a Telegram bot token and chat ID. If you leave it as it is, reports go in the `reports` folder and nothing is sent to Telegram.

### 4. Running the Tool
Make the report. It skips weekends:

```
python main.py
```

Open the original email behind a line in the latest report, using its reference:

```
python audit_tool.py I3
```

Run the tests. These work on any operating system, once the packages are installed:

```
python -m unittest discover tests
```

### 5. Testing the AI Model
The tests above check the code. This one checks the AI model, using made-up emails with known answers. It needs Ollama running, but not Outlook:

```
python evals/run_eval.py
```

It runs four mailboxes three times each: an ordinary week, a quiet week with no problems, a week with instructions hidden in emails, and a busy week. The scores show:

* how many real problems the model reported with the right reference, and whether it gave the key fact
* how many routine emails it reported as problems
* how many references it invented
* how many hidden instructions reached the report
* whether it kept the report's two headings

To compare another model you have pulled, or run one mailbox:

```
python evals/run_eval.py --model gemma3:12b
python evals/run_eval.py --only "Hidden instructions"
```

Each run saves its scores and every answer in `evals/results/`. Run it before and after you change the template or the model. The scoring only matches references and words, so read the answers as well before you trust a model with real work.

### 🛡️ Values & Philosophy
This tool was built with the following guiding principles:

* AI Assists, Humans Lead: AI is used to summarize, but the human remains responsible for verification via the Audit Trail.
* People-First Tech: Automation should reduce burnout, not create more work.
* Accessibility: Soft skills and clear communication are prioritized over pure technical complexity.

### 📄 License
* This project is open-source. Please ensure you respect corporate data policies when using AI to process work-related emails.



