# Split Stamp Send

Split Stamp Send is a Windows desktop application for preparing and sending personalized email and WhatsApp messages from an Excel recipient list. It can optionally attach a shared PDF, split a larger PDF into recipient-specific files, and add a graphical stamp before sending.

The user interface, generated messages, and some source-code comments are in Hebrew. Code identifiers and public technical documentation are primarily written in English.

> **Warning: work in progress.** In the split-and-stamp mode the program assumes that every recipient has a **unique last name**. If two recipients share a last name, one of their files is overwritten and both recipients are sent the same document, while the report still shows success. Check the split files before sending, and see [KNOWN_ISSUES.md](KNOWN_ISSUES.md) before using the tool with real recipients.

## Features

- Flexible Excel column mapping instead of fixed column positions.
- Required and optional recipient fields based on the selected delivery channel.
- Email, WhatsApp Web, or combined delivery modes.
- Reusable email and WhatsApp message templates.
- Personalized placeholders such as name, last name, details, and email.
- Optional shared PDF attachment.
- Optional PDF splitting and graphical stamping.
- Page-count validation before splitting.
- Per-recipient delivery report.

## Platform

The current version is Windows-only. It relies on Windows desktop automation, Chrome/WhatsApp Web, PowerShell, the system clipboard, keyboard input, and active-window control.

## Requirements

- Windows 10 or later
- Python 3.13 or another version verified with the project
- Google Chrome for WhatsApp Web automation
- A Gmail account configured for SMTP access

Install Python dependencies with:

```cmd
python -m pip install -r requirements.txt
```

Tkinter, SMTP, email handling, JSON, and other standard-library modules are included with Python and are not listed in `requirements.txt`.

## Project structure

```text
split-stamp-send/
├── main.py
├── tabs.py
├── email_editor.html
├── requirements.txt
├── config.example.json
├── README.md
├── KNOWN_ISSUES.md
└── .gitignore
```

Generated templates, credentials, reports, PDFs, and spreadsheets should not be committed to Git.

## Configuration

Create a local `config.json` next to the main script:

```json
{
  "gmail_user": "your-address@gmail.com",
  "gmail_password": "your-app-password"
}
```

Never commit the real `config.json`. Keep only a sanitized `config.example.json` in the repository.

For Gmail, use an application-specific password where supported. Do not store the main Google account password in this project.

## Running from source

```cmd
python main.py
```

The application will:

1. Ask for the delivery channel and PDF mode.
2. Open the Excel mapping interface.
3. Let the user map required and optional columns.
4. Prepare or stamp PDFs when selected.
5. Ask for message templates.
6. Send messages and create a report.

## Excel mapping

The mapper supports canonical fields such as:

- `Name`
- `Last Name`
- `Phone Number`
- `Email`
- `Address`
- `Details`
- `Skip`

Optional fields may be set to `Ignore`. Column aliases allow common English and Hebrew headings to be detected automatically.

## How PDF splitting works

In the "split by last name + stamp" mode:

- The Excel rows and the PDF pages must be in the same order. **Every Excel row corresponds to one block of consecutive pages**, even if that recipient has no phone number or email address.
- All recipients must have the same number of pages. The number is entered when the program asks for it.
- Before any file is created, the program checks that `number of recipients × pages per recipient` equals the number of pages in the PDF. If it does not, the program stops and shows both numbers.
- A row with an empty last name keeps its place in the PDF, but no file is created for it.
- Files are named by last name, so last names must be unique (see the warning above).

## Message placeholders

Message templates may use placeholders such as:

```text
{first_name}
{last_name}
{details}
{email}
```

Each placeholder is rendered separately for every recipient.

## Building a Windows executable

Start with a one-folder console build because it makes missing dependencies and runtime errors easier to diagnose:

```cmd
python -m PyInstaller --onedir --console main.py
```

After that build works, test a windowed build:

```cmd
python -m PyInstaller --onedir --windowed main.py
```

`email_editor.html` and any other static resources must be included with `--add-data` or through the generated `.spec` file. Mutable files such as credentials, templates, and reports should remain outside the executable bundle.

Do not start with `--onefile`; first confirm that the one-folder build works on a separate Windows computer.

## Delivery status

An SMTP success means that the mail server accepted the message. It does not prove that the recipient received or read it.

The current WhatsApp Web automation cannot verify delivery. Its report should describe the result as an unverified send attempt rather than confirmed success.

## Security and privacy

- Never commit Gmail credentials or app passwords.
- Recipient spreadsheets and generated reports may contain personal information.
- Review the `.gitignore` before every public push.
- Test with your own email addresses and phone numbers before processing real recipients.
- Always open a few of the split files and confirm that each one contains the intended recipient's document before sending.

## Known limitations

See [KNOWN_ISSUES.md](KNOWN_ISSUES.md) for release blockers, current limitations, and planned improvements.

## Status

This project is under active development. Email sending and PDF attachments have been tested with multiple recipients, and PDF splitting has been tested on a small sample file. Handling of duplicate last names, WhatsApp delivery verification, packaging, and broader error handling still require work.
