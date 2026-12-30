# 📧 Local Email Intelligence Engine (v1.1)

A local-first, privacy-focused IT Project Management assistant that parses Outlook emails using **Gemma 3 4B** (via Ollama) to generate daily action reports and "No-Reply" tracking.

> [!IMPORTANT]
> **This tool only works with classic Outlook for Windows.** It does not work with the new Outlook for Windows, which many current Windows PCs come with, or with Outlook on the web. It reads email through the Outlook Object Model, which [Microsoft does not support in the new Outlook](https://support.microsoft.com/en-us/outlook/getstarted/feature-comparison-between-new-outlook-and-classic-outlook). Outlook on the web runs in a browser, so there is no Outlook program on the PC for the tool to read from.

## 🚀 Overview
This system automates the tedious task of morning email triage. It pulls data from your local Outlook application, processes it through a local LLM, and saves a structured summary with an audit trail as a Microsoft Word report on your computer. Telegram can tell you when the report is ready.

### Key Features
* **Local-First Privacy**: The tool sends no email content off your machine. The model is always called on this computer (`127.0.0.1:11434`), and the optional Telegram message holds only two counts: emails summarised and emails waiting for a reply.
* **No-Reply Detection**: Lists emails you sent 7 to 30 days ago that have had no reply since. Only the latest email you sent in each conversation counts, and out-of-office messages don't count as replies. The dates are checked in code, not by the AI model. It looks for replies in your Inbox and its subfolders, so a reply you deleted or moved elsewhere is missed.
* **Human Accountability**: Every summary point is tied to a **MAPI EntryID**, allowing for instant auditing of sources.
* **Sentiment Analysis**: Flags high-urgency or frustrated stakeholder tones.

---

## 🛠️ Project Structure
* `main.py`: The core engine for data extraction and LLM processing.
* `audit_tool.py`: A helper utility to pop open specific emails in Outlook using an EntryID.
* `tests/`: Checks for privacy and reply tracking, using a made-up mailbox.
* `templates/`: Contains customizable prompt personas (e.g., `pmo_standard.txt`).
* `reports/`: Local archive of generated Word (.docx) summaries.
* `.env`: (Excluded from Git) Stores your sensitive API tokens and local paths.

---

## 📦 Setup Instructions

### 1. Prerequisites
* Windows OS with **classic Outlook** installed and set up with your email account. The new Outlook and Outlook on the web will not work.
* [Ollama](https://ollama.com/) running locally with `gemma3:4b`.
* Python 3.10+ and a virtual environment.

### 2. Installation

* git clone https://github.com/sebbysg/Local-Email-Intelligence-Engine.git Email-Intelligence
* cd Email-Intelligence
* python -m venv .venv
* .venv\Scripts\activate
* pip install -r requirements.txt

### 3. Environment Variables
Create a .env file in the root directory:

* TELEGRAM_TOKEN=your_bot_token (optional)
* TELEGRAM_CHAT_ID=your_chat_id (optional)
* OUTPUT_DIR=C:\Your\Path\To\Reports

### 4. Running the Tool
To run manually:
* python main.py

To run the tests, on any operating system:
* python -m unittest discover tests

To audit an email:
* python audit_tool.py

### 🛡️ Values & Philosophy
This tool was built with the following guiding principles:

* AI Assists, Humans Lead: AI is used to summarize, but the human remains responsible for verification via the Audit Trail.
* People-First Tech: Automation should reduce burnout, not create more work.
* Accessibility: Soft skills and clear communication are prioritized over pure technical complexity.

### 📄 License
* This project is open-source. Please ensure you respect corporate data policies when using AI to process work-related emails.



