// this is POC 


const props = PropertiesService.getScriptProperties();
const API_KEY = props.getProperty('API_G');
const FOLDER_ID = props.getProperty('FOLDER_ID');

  const MODEL = "gemini-2.5-flash";
  const ENDPOINT = `https://generativelanguage.googleapis.com/v1beta/models/${MODEL}:generateContent?key=${API_KEY}`;

function processCertificates() {
  const startTime = Date.now();
  const MAX_RUNTIME = 4 * 60 * 1000; // 4 minutes safety buffer
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  // 1. Initialize Headers
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Status", "Person Name", "Certificate Name", "Issue Date", "isExpired", "File Link"]);
  }

  // 2. Map processed links into a Set for O(1) lookup speed
  // Column 6 (index 5) is the File Link
  const data = sheet.getDataRange().getValues();
  const processedLinks = new Set(data.map(row => row[5])); 

  // 3. Get the Continuation Token (if any) to resume folder iteration
  const continuationToken = props.getProperty('DRIVE_CONTINUATION_TOKEN');
  let files = continuationToken ? 
              DriveApp.continueFileIterator(continuationToken) : 
              DriveApp.getFolderById(FOLDER_ID).getFiles();

  try {
    while (files.hasNext()) {
      // TIME CHECK: Save progress and exit if nearing limit
      if (Date.now() - startTime > MAX_RUNTIME) {
        props.setProperty('DRIVE_CONTINUATION_TOKEN', files.getContinuationToken());
        createTrigger();
        console.log("Time limit reached. Continuation token saved.");
        return;
      }

      const file = files.next();
      const fileUrl = file.getUrl();

      // SKIP: If URL is already in our Set, don't call the API
      if (processedLinks.has(fileUrl)) continue;

      try {
        const blob = file.getBlob();
        const base64Data = Utilities.base64Encode(blob.getBytes());
        const mimeType = blob.getContentType();

        const result = callGemini(base64Data, mimeType);
        
        if (result && result.isCertificate) {
          sheet.appendRow(["Success", result.personName, result.certName, result.issueDate, result.isExpired, fileUrl]);
        } else {
          sheet.appendRow(["Skip", "N/A", "N/A", "N/A", "N/A", fileUrl]);
        }
        
        SpreadsheetApp.flush(); // Commit data immediately

      } catch (e) {
        console.error(`Error processing ${file.getName()}: ${e.message}`);
        // Log the error to the sheet so we don't try it again next time
        sheet.appendRow(["Error", "N/A", "N/A", "N/A", "N/A", fileUrl]);
        break;
      }
    }

    // 4. CLEANUP: If we finish all files, clear the token and triggers
    props.deleteProperty('DRIVE_CONTINUATION_TOKEN');
    deleteTriggers();
    console.log("Process complete. All files in folder handled.");

  } catch (err) {
    console.error("Critical Runtime Error: " + err.message);
  }
}

function callGemini(base64Data, mimeType) {
  const url = ENDPOINT;

  const prompt = 
  `Analyze this image/pdf. 
  1. Determine if this is a certificate.
  2. Extract: Person Name, Certificate Name (shortly), and Issue Date.
  3. check issue date year that still between 2025-2026 or 2568-2569 (in thai). If no date set to N/A.
  4. Return ONLY a JSON object. No markdown.
  {
    "isCertificate": boolean,
    "personName": "string",
    "certName": "string",
    "issueDate": "string",
    "isExpired": "boolean or N/A"
  }`;

  const payload = {
    "contents": [{
      "parts": [
        { "text": prompt },
        { "inline_data": { "mime_type": mimeType, "data": base64Data } }
      ]
    }],
    "generationConfig": {
      "response_mime_type": "application/json",
      "temperature": 0.1 
    }
  };

  const options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };

  const response = UrlFetchApp.fetch(url, options);
  const json = JSON.parse(response.getContentText());
  
  if (!json.candidates || !json.candidates[0]) {
    throw new Error("API Error: " + response.getContentText());
  }

  return JSON.parse(json.candidates[0].content.parts[0].text);
}

// Trigger Management
function createTrigger() {
  deleteTriggers();
  ScriptApp.newTrigger('processCertificates')
    .timeBased()
    .after(60 * 1000) 
    .create();
}

function deleteTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'processCertificates') ScriptApp.deleteTrigger(t);
  });
}
