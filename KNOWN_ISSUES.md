# Known Issues and Roadmap

## Release blockers

### Duplicate last names overwrite each other

Confirmed in testing. In split mode, each file is named `<source>_<last name>.pdf`. When two recipients share a last name, the second file overwrites the first. The program also counts both paths as created, so the "N files created" message is higher than the real number of files.

When sending, the recipient's file is found by matching the last name against the file names, and the first match is used. Both recipients with the same last name therefore receive the same document, and the report marks both as successful.

Until this is fixed, make sure that last names are unique, and open a few of the split files before sending.

Planned fix: detect repeated last names before splitting and stop with a message that lists them. A longer-term fix is a unique recipient identifier (see "Planned features").

### WhatsApp delivery is not verified

The automation currently assumes success when no Python exception occurs. Closing the browser, slow page loading, loss of focus, or an unavailable recipient can prevent delivery without raising an exception.

Until verification is implemented, the report should use a status such as:

```text
Send attempted — not verified
```

### Secrets are stored in a local JSON file

Gmail credentials are currently read from `config.json`. This file must remain outside Git and outside a one-file executable. A future version should use environment variables, Windows Credential Manager, or another secure secret store.

## Reliability limitations

### Email and WhatsApp share one recipient loop

In combined mode, long WhatsApp waits may leave the SMTP connection idle long enough for it to close. If this occurs, process all emails first, close SMTP, and then run a separate WhatsApp loop. A reconnect-and-retry strategy may also be added.

### WhatsApp automation depends on timing and window focus

The implementation uses fixed sleeps, clipboard operations, keyboard events, Chrome window activation, and browser tabs. It may fail when:

- WhatsApp Web loads slowly.
- The user changes the active window.
- The computer is locked.
- Chrome displays a login or update screen.
- Window titles or UI behavior change.

### WhatsApp Desktop is not supported

Direct automation of the WhatsApp Desktop application is a possible future experiment. It is not part of the current release and may have the same focus and UI-stability limitations as browser automation.

### No progress or cancellation UI

Long send operations block the application and provide no reliable progress indicator or cancellation control. A worker thread or task queue should be introduced without allowing Tkinter widgets to be updated from a background thread directly.

## Data validation

### Phone normalization is incomplete

Phone numbers may lose leading zeroes when Excel stores them as numeric values. Country codes, punctuation, spaces, `.0` suffixes, and invalid numbers require a single normalization and validation function.

In the current code, the number is passed to the WhatsApp link after only removing `+`, spaces and a `.0` suffix. A local number that starts with `0` (for example `0501234567`) is not converted to an international format, so it may not open the intended chat. This has not been fully tested.

### Email validation is minimal

Checking for `@` does not fully validate an address. A syntactically valid but nonexistent address may also be accepted by SMTP and fail later through a bounce message.

### Missing values need consistent handling

Pandas values may be strings, numbers, dates, `NaN`, or `pd.NA`. All mapped values should pass through one cleaning function before delivery logic uses them. The last-name column is already converted to text before the split, but other fields are not handled consistently.

### Duplicate recipients are not detected

The application should warn about repeated phone numbers, email addresses, or recipient/file identifiers before sending.

## PDF limitations

### All recipients must have the same number of pages

Splitting assumes a fixed number of pages per recipient. Documents where the number of pages varies per recipient are not supported.

### Page counts are validated only when splitting

In split mode the program stops if `recipients × pages per recipient` does not equal the number of pages in the PDF. The `pre_split` mode (existing files in a `signed` folder) matches files only by name and does not validate anything.

### A recipient without a matching PDF still receives a message

If no file matches a recipient (for example, an empty last name), a warning is printed to the console only. The message is still sent, without an attachment, and the report may show success.

### Recipients with an empty last name

In split mode, such a row keeps its pages in the PDF but no file is created for it. In the send step, that recipient is handled as described above.

### Encrypted or malformed PDFs may fail

Password-protected, damaged, or unsupported PDFs require clearer user-facing errors and report entries.

## Reporting

### Status terminology needs refinement

Reports should distinguish among:

- Skipped
- Invalid recipient data
- Email accepted by SMTP
- Email rejected by SMTP
- WhatsApp attempt not verified
- Confirmed failure
- Missing recipient-specific PDF

### Some skipped rows do not appear in the report

Rows with neither a phone number nor an email address are skipped without any report entry. Rows marked with `Skip` do appear.

### Report location should be configurable

The current report location may be based on the program directory. The user should eventually be able to choose a report folder, or reports should be stored in a dedicated application-data directory.

### Excel row numbers may be reported incorrectly

When `enumerate(..., start=2)` is used, adding another offset in an exception message produces an incorrect row number. Row numbering should be tested against the original worksheet.

## Packaging and platform

### The application is Windows-only

PowerShell, window-focus automation, keyboard hooks, clipboard behavior, and Chrome integration prevent portable execution on macOS or Linux.

### Docker is not supported

The interactive desktop automation cannot reliably control host Windows applications from a container. A future headless email-only service could be containerized separately.

### PyInstaller resource paths need testing

Static files such as `email_editor.html` must be bundled explicitly. Mutable templates, reports, and configuration must be written outside the temporary extraction directory used by a one-file build.

### Packaging must be tested on a clean computer

The executable should be tested on Windows without Python, PyCharm, project environment variables, or previously installed dependencies.

## Development improvements

### Update the PyMuPDF import

Running the program prints a `FutureWarning` that the `fitz` import name is deprecated. It still works for now. Switch to `import pymupdf` (or `import pymupdf as fitz` as a minimal change) before the old name is removed.

### Add a dry-run mode

Dry run should build personalized messages, resolve PDF attachments, and generate a report without sending email or WhatsApp messages.

### Add automated tests

Initial tests should cover:

- Excel column normalization and aliases.
- Required versus optional fields.
- Ignored fields.
- Recipient construction.
- Placeholder rendering.
- Phone cleanup.
- PDF filename matching.
- Page-count validation and rows with an empty last name when splitting.
- Duplicate last names.

### Split the source into modules

Suggested modules:

```text
main.py
excel_mapper.py
email_sender.py
whatsapp_sender.py
pdf_tools.py
reporting.py
```

### Improve error handling and logging

Broad `except Exception` blocks make debugging difficult. Expected errors should be handled explicitly, while unexpected exceptions should include tracebacks in a developer log without exposing credentials.

## Planned features

### Read recipient names from the PDF

Let the user draw a rectangle around the recipient's last name on the first page, extract the name from the first page of every recipient's block, and generate the Excel template from the extracted names. The user would then fill in phone numbers and email addresses. This would replace the current behavior of the split mode, which takes the names from the Excel file.

### Unique recipient identifier

Give every recipient a unique ID and use it, or an explicit file-path column, to match recipients to files instead of matching by last name.

### Confirm extracted names before splitting

Show the list of detected names and let the user approve it before any file is created.

## Resolved in the current version

- The source no longer assumes that every Excel row has contact details when splitting. Previously, a recipient without a phone number and email was dropped from the list, which shifted every following block of pages and sent recipients the wrong document.
- Splitting checks the page count before creating any file.
- PDF-related imports (`fitz`, `Pillow`) are enabled in the current source. They still need to be installed from `requirements.txt`.
