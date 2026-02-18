# Automate CV + Cover Letter

Windows Python automation that customizes your CV from the active job tab and can also generate a tailored cover letter from the same job data.

## What This Project Does

- Reads the active Chrome/Edge job tab URL when hotkey is pressed.
- Uses Selenium to extract:
  - Job title
  - Company name
  - Job location (cleaned)
  - `About the job` description content
- Updates the selected CV template in-place (no copy files).
- Exports CV PDF in the same folder as `CV-Shubodaya.pdf` (overwrite).
- Prompts in terminal after CV update:
  - `s` -> generate cover letter + PDF
  - `n` -> skip cover letter
- Updates selected cover letter template in-place (from date section onward only).
- Exports cover letter PDF in same folder as `CoverLetter-Shubodaya.pdf` (overwrite).

## Hotkeys

- `Ctrl+Alt+S` -> Security profile
- `Ctrl+Alt+N` -> Network profile
- `Ctrl+Alt+T` -> IT Support profile

## Fixed Template Paths

- Security CV: `E:\Resume\3 - Security Professional\S-Auto\S-CV-Shubodaya.docx`
- Security Cover Letter: `E:\Resume\3 - Security Professional\S-Auto\S-CoverLetter-Shubodaya.docx`

- Network CV: `E:\Resume\2 - Network Professional\N-Auto\N-CV-Shubodaya.docx`
- Network Cover Letter: `E:\Resume\2 - Network Professional\N-Auto\N-CoverLetter-Shubodaya.docx`

- IT Support CV: `E:\Resume\1 - IT Support Professional\T-Auto\T-CV-Shubodaya.docx`
- IT Support Cover Letter: `E:\Resume\1 - IT Support Professional\T-Auto\T-CoverLetter-Shubodaya.docx`

## CV Update Rules

- Updates job title line under `SHUBODAYA KUMAR`.
  - Font: Times New Roman, 14, Bold
- Replaces `AREA OF EXPERTISE` content.
  - Single paragraph (no manual line breaks)
  - Font: Times New Roman, 11
  - Justified
  - Spacing: Before `0 pt`, After `4 pt`, line spacing single
  - Line target by profile:
    - Security: 5 lines
    - Network: 4 lines
    - IT Support: 6 lines
- Keywords are generated from job description with dedupe and noise filtering.

## Cover Letter Update Rules

- Edits existing template from date/Hiring Manager block downward.
- Keeps all content above that section unchanged (your header/links stay as-is).
- Date is set to current date at generation time (example: `18th February 2026`).
- Address block behavior:
  - Uses clean company location if available.
  - Rejects noisy values like `Hybrid Working*`, `5 days on site`, etc.
  - If address not reliable, uses only company name + `United Kingdom`.
- Body content is generated dynamically from the extracted job description.
- Body paragraphs are justified.
- Subheading sections are expanded text in simple human English.
- Font for generated cover letter content: Times New Roman, 11.

## Output Files (Overwrite)

For each selected profile folder:

- CV DOCX: same input file path (overwritten)
- CV PDF: `CV-Shubodaya.pdf`
- Cover Letter DOCX: same input cover letter path (overwritten when `s`)
- Cover Letter PDF: `CoverLetter-Shubodaya.pdf` (when `s`)

## Requirements

- Windows
- Python 3.10+
- Microsoft Word installed

Install dependencies:

```powershell
pip install -r requirements.txt
```

If COM automation fails on your system, install/update pywin32:

```powershell
pip install pywin32
```

## Run

```powershell
python cv_auto_system.py
```

## Usage Flow

1. Open a job post tab in Chrome or Edge.
2. Click inside that tab to keep it active.
3. Press one hotkey (`S`, `N`, or `T` profile).
4. Wait for CV update logs.
5. When prompted:
   - press `s` to generate cover letter
   - press `n` to skip

## Reliability Notes

- Script enforces single running instance.
- Hotkeys are registered once and cleared safely on exit.
- URL capture uses fresh clipboard marker logic to avoid stale previous URL reuse.
- LinkedIn `jobs/collections` URLs are normalized to direct `jobs/view/<id>/` when possible.

## Troubleshooting

- `Active window is not Chrome/Edge`:
  - Click browser tab first, then press hotkey.

- `Unable to read a valid URL from active tab`:
  - Confirm the active tab is a job page and not another app/window.

- `Edge driver unavailable`:
  - Chrome path is used first. Edge is fallback only.

- `Permission denied` on DOCX:
  - Close only the target CV/cover letter file if open in Word.
  - Script already retries and attempts target-file unlock.
