# Google Classroom Downloader

Downloads attachments from Google Classroom materials, assignments and
announcements, and organizes them into folders by topic, in chronological
order. Built to back up a whole course's material without downloading
file by file by hand.

## What it does

- Lists your active courses and lets you pick one, several, or all.
- Downloads Drive attachments, direct links, YouTube videos (as
  shortcuts), forms, and native Google files (Docs, Slides and Sheets
  are exported to PDF / PPTX / XLSX).
- Organizes everything into `01 - Topic`, `02 - Topic`... folders based
  on each post's date; posts without a topic are grouped by their main
  file (for example, their PPTX).
- Incremental downloads: it keeps a registry (`.downloaded.json`) and on
  the next run only downloads what's new; it never re-downloads what
  already exists, and if two different files share a name, it appends an
  ID suffix so nothing gets overwritten.
- PDF conversion: next to each PPTX/DOCX it generates its PDF with
  PowerPoint/Word (Windows) or LibreOffice.
- Retries with backoff on temporary API errors (429, 500...).
- Detects files that ended up without an extension (videos) from their
  contents and gives them the right one (`.mp4`, `.mov`, `.webm`,
  `.mp3`...).
- Misplaced-file cleanup: if a file from one course ended up in another
  course's folder, it moves it to `_to_delete` (it never deletes anything).
- Final error report, with the full list in `errors.txt`.

## Requirements

- Python 3.10+
- `pip install google-api-python-client google-auth-httplib2 google-auth-oauthlib`
- Optional on Windows: `pip install pywin32` (PDF conversion with Office)
- Optional: LibreOffice (cross-platform PDF conversion)

## Setup (before the first run)

1. In [Google Cloud Console](https://console.cloud.google.com/) create a
   project, enable the **Google Classroom** and **Google Drive** APIs, and
   create OAuth credentials of type **Desktop app**. Download the JSON and
   save it as `credentials.json` next to the script.
2. Edit the `CONFIGURATION` section of the script: put your courses in
   `COURSE_FOLDERS` and your base folder in `DOWNLOAD_ROOT` (or use the
   `CLASSROOM_DOWNLOAD_ROOT` environment variable).
3. Run `python classroom_downloader.py`, pick the courses and authorize
   in the browser. On the first run `token.pickle` is created with your
   access; later runs reuse it.

## Usage

```bash
python classroom_downloader.py
```

The script asks which courses to download (Enter = all) and saves
everything under each course's folder.

## Security: what is NOT uploaded to the repo

- `credentials.json` — OAuth keys of your Google Cloud app.
- `token.pickle` — access token for your Google account. **Never share
  it: it gives access to your account.**
- `.downloaded.json` and `errors.txt` — generated on every run.

The included `.gitignore` already excludes all of them. This version of
the script is a portfolio demo: it contains no credentials, accounts,
real course names or personal paths.
