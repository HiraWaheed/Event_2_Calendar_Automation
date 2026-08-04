# Form-to-Calendar Automation (Google Apps Script + Gemini AI)

Automate Google Calendar event creation from form-submitted screenshots/notes using Gemini AI extraction — mobile-friendly with checkbox approval workflow via Google Apps Script.

📄 Read the full writeup: [Hashnode article](https://hira.hashnode.dev/from-screenshots-to-calendar-invites-building-a-mobile-friendly-ai-extraction-pipeline)

## How It Works

1. User submits a Google Form with a screenshot and/or text notes describing an event.
2. `handleFormSubmit` triggers, sends the content to the **Gemini API**, and extracts structured event data (title, description, start/end time, attendees).
3. Extracted events are appended to the `Calendar Events Data` sheet as **Pending Review**.
4. User reviews the row and checks the **Approve** checkbox (works on mobile).
5. An installable `onEdit` trigger fires `createEventsFromSheet`, creating the Google Calendar event and writing back the **Status** and **Event ID**.
6. A desktop menu button (**Calendar Actions → Create Calendar Events**) is also available to bulk-process all unprocessed rows, bypassing Approve.

## File Structure

- `Menu.gs` — Custom sheet menu (`onOpen`)
- `CalendarSync.gs` — `createEventsFromSheet` (core event creation logic)
- `FormIntake.gs` — `handleFormSubmit`, `callGeminiApi`, `extractDriveId`
- `Mobile.gs` — `onApproveEdit`, `setupTriggers` (installable trigger for mobile checkbox approval)

## Sheet Setup

Create a sheet named **`Calendar Events Data`** with these headers in Row 1:

| Event Title | Event Description | Start Time | End Time | Attendees | Approve | Status | Event ID |
|---|---|---|---|---|---|---|---|

- **Approve** should be formatted as a checkbox column (Insert → Checkbox).
- A linked Google Form should write raw submissions to a sheet named **`Form Responses 1`**, with the screenshot URL in Column B and raw text notes in Column C.
![Google Sheets Sample Screenshot](./assets/2.jpg)

## Setup / Recreation Steps

1. **Create the Google Sheet** with `Calendar Events Data` and `Form Responses 1` tabs as described above.
2. **Create a Google Form** linked to write responses into `Form Responses 1` (a file-upload question for screenshots, a short-answer question for text notes).
![Google Form Sample Screenshot](./assets/1.PNG)
3. Open **Extensions → Apps Script** and copy in `Menu.gs`, `CalendarSync.gs`, `FormIntake.gs`, and `Mobile.gs` from this repo.
4. **Add your Gemini API key**: Project Settings → Script Properties → add `GEMINI_API_KEY`.
5. **Run `setupTriggers`** once manually from the Apps Script editor (function dropdown → select it → Run). This will prompt for Calendar authorization — accept it. This registers the installable `onEdit` trigger needed for mobile checkbox approval.
6. **Add a form submit trigger**: Apps Script editor → Triggers (clock icon) → Add Trigger → function: `handleFormSubmit`, event source: From spreadsheet, event type: On form submit.
7. Reload the sheet — you should see a **Calendar Actions** menu appear.
8. You're set. Submit the form, review extracted rows, approve, and events get created automatically.

## Notes

- Because this uses a personal (unverified) Google Cloud OAuth setup, you'll see a "Google hasn't verified this app" screen the first time you authorize — this is expected for personal scripts; click through via Advanced → Go to [project] (unsafe).
- Only rows without an existing Event ID are ever processed, so re-running is always safe.

## Link to the Script Copy
[Script+Sheet](https://docs.google.com/spreadsheets/d/12UDJN6W-v6OIQnu09BXBl2JFRbEGABR-dw-_jOj_utQ/copy?usp=sharing)  
Note: Add your own copy of `GEMINI_API_KEY` through Project settings.


## Credits

Originally based on a sheet → calendar sync script by [Peter Horner](https://www.youtube.com/@PeterHornerGoogleTech), licensed under Apache License 2.0. Extended with Gemini-based form intake, mobile approval workflow, and dynamic column mapping.

## License

Apache License 2.0 — see [LICENSE](http://www.apache.org/licenses/LICENSE-2.0).

# AI notice
AI was used in creation of this project.