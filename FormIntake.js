// ============================================================================
//  Google Form Submission & Gemini Extraction Integration
// ============================================================================

/**
 * Automatically handles Google Form submission events.
 * Extracts event details from screenshots/text using Gemini API and appends
 * structured rows to the 'Calendar Events Data' sheet for manual approval.
 */
function handleFormSubmit(e) {
  const ss = SpreadsheetApp.getActive();
  const rawSheet = ss.getSheetByName('Form Responses 1');
  const targetSheet = ss.getSheetByName('Calendar Events Data');

  if (!rawSheet || !targetSheet) {
    console.error("Required sheets ('Form Responses 1' or 'Calendar Events Data') missing.");
    return;
  }

  const lastRow = rawSheet.getLastRow();
  const fileUrls = rawSheet.getRange(lastRow, 2).getValue().toString(); // Column B
  const rawText = rawSheet.getRange(lastRow, 3).getValue().toString();  // Column C

  if (!fileUrls && !rawText) {
    console.log("No images or text provided in the submission.");
    return;
  }

  // Build header -> column index map for the target sheet
  const headers = targetSheet.getRange(1, 1, 1, targetSheet.getLastColumn()).getValues()[0];
  const colIndex = {};
  headers.forEach((h, i) => { if (h) colIndex[h] = i; }); // 0-based

  const requiredCols = ['Event Title', 'Event Description', 'Start Time', 'End Time', 'Attendees', 'Approve', 'Status', 'Event ID'];
  const missing = requiredCols.filter(c => !(c in colIndex));
  if (missing.length) {
    console.error(`Missing column(s) in 'Calendar Events Data': ${missing.join(', ')}`);
    return;
  }

  try {
    const extractedEvents = callGeminiApi(fileUrls, rawText);
    if (!extractedEvents.length) {
      console.log("No valid events extracted from submission.");
      return;
    }

    const numCols = targetSheet.getLastColumn();

    extractedEvents.forEach(evt => {
      // Build a row sized to the full sheet width, defaulting to ""
      const row = new Array(numCols).fill("");

      row[colIndex['Event Title']] = evt.title || "";
      row[colIndex['Event Description']] = evt.description || "";
      row[colIndex['Start Time']] = evt.startTime ? new Date(evt.startTime) : "";
      row[colIndex['End Time']] = evt.endTime ? new Date(evt.endTime) : "";
      row[colIndex['Attendees']] = evt.attendees || "";
      row[colIndex['Approve']] = false;           // checkbox default
      row[colIndex['Status']] = "Pending Review";
      row[colIndex['Event ID']] = "";

      targetSheet.appendRow(row);
    });

    console.log(`Successfully appended ${extractedEvents.length} extracted event(s).`);
  } catch (err) {
    console.error("Error processing form submit with Gemini API:", err);
  }
}

/**
 * Calls Gemini API with structured prompt, images, and text inputs.
 */
function callGeminiApi(fileUrls, rawText) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error("GEMINI_API_KEY is not set in Script Properties.");
  }

  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.6-flash:generateContent?key=${apiKey}`;

  const parts = [];
  const currentDate = new Date().toISOString().split('T')[0];

  const structuredPrompt = `
ROLE: You are an expert event information extraction agent.

CONTEXT: The user provides screenshot images or raw text notes containing event details (webinars, meetings, appointments, etc.).
TODAY'S DATE: ${currentDate}

TASK: Extract all event information accurately into structured JSON format matching the given schema.

CONSTRAINTS:
1. Output MUST strictly follow the provided JSON schema.
2. "startTime" and "endTime" MUST be formatted as valid ISO 8601 strings: "YYYY-MM-DDTHH:mm:ss".
3. Use TODAY'S DATE (${currentDate}) as context. If the year or date is omitted or partial, assume the current year or the next logical upcoming date.
4. If "endTime" is missing, set it to exactly 1 hour after "startTime".
5. ATTENDEES HANDLING: Strictly extract visible, valid email addresses only (e.g., "user@example.com") for "attendees". If only names, phone numbers, or non-email strings are visible, DO NOT include them—leave "attendees" blank.
6. If multiple events exist in the inputs, extract each event as a separate object in the list.
7. Do NOT fabricate information. If location, link, or context is present, summarize it into "description".

MODERATION & EXCEPTION HANDLING:
- If the uploaded image or text is random, off-topic, spam, inappropriate, or does not contain event-related details, DO NOT attempt to fabricate an event. Trigger the fallback.

FALLBACK: If no valid event details can be extracted or an exception occurs, return an empty array for "events": {"events": []}.
`.trim();

  parts.push({ text: structuredPrompt });

  if (rawText.trim()) {
    parts.push({ text: `RAW TEXT NOTES:\n${rawText}` });
  }

  if (fileUrls.trim()) {
    const urls = fileUrls.split(',').map(s => s.trim());
    urls.forEach(url => {
      const fileId = extractDriveId(url);
      if (fileId) {
        try {
          const file = DriveApp.getFileById(fileId);
          const blob = file.getBlob();
          parts.push({
            inlineData: {
              mimeType: blob.getContentType(),
              data: Utilities.base64Encode(blob.getBytes())
            }
          });
        } catch (e) {
          console.error(`Failed to load file ID ${fileId}:`, e);
        }
      }
    });
  }

  const payload = {
    contents: [{ parts: parts }],
    generationConfig: {
      responseMimeType: "application/json",
      responseSchema: {
        type: "OBJECT",
        properties: {
          events: {
            type: "ARRAY",
            items: {
              type: "OBJECT",
              properties: {
                title: { type: "STRING" },
                description: { type: "STRING" },
                startTime: { type: "STRING" },
                endTime: { type: "STRING" },
                attendees: { type: "STRING" }
              },
              required: ["title", "startTime", "endTime"]
            }
          }
        },
        required: ["events"]
      }
    }
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  // --- Retry with exponential backoff on transient errors ---
  const RETRYABLE_CODES = [429, 500, 503];
  const MAX_ATTEMPTS = 4;
  let lastError;

  for (let attempt = 1; attempt <= MAX_ATTEMPTS; attempt++) {
    const response = UrlFetchApp.fetch(endpoint, options);
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (responseCode === 200) {
      const jsonResult = JSON.parse(responseText);
      const textOutput = jsonResult.candidates?.[0]?.content?.parts?.[0]?.text;
      if (!textOutput) return [];
      const parsed = JSON.parse(textOutput);
      return parsed.events || [];
    }

    lastError = new Error(`Gemini API Error (${responseCode}): ${responseText}`);

    if (!RETRYABLE_CODES.includes(responseCode) || attempt === MAX_ATTEMPTS) {
      throw lastError;
    }

    const waitMs = Math.pow(2, attempt) * 1000 + Math.floor(Math.random() * 500); // 2s,4s,8s,16s + jitter
    console.warn(`Gemini API attempt ${attempt} failed (${responseCode}). Retrying in ${waitMs}ms...`);
    Utilities.sleep(waitMs);
  }

  throw lastError;
}
/**
 * Extracts Google Drive File ID from shared/uploaded URL.
 */
function extractDriveId(url) {
  const match = url.match(/[-\w]{25,}/);
  return match ? match[0] : null;
}