/**
 * GROUP MAPPING STUDY — Google Apps Script backend
 *
 * SETUP
 * 1. Create a new Google Sheet (blank is fine — this script creates its own tab).
 * 2. In the Sheet, go to Extensions > Apps Script.
 * 3. Delete any starter code in Code.gs and paste this whole file in its place.
 * 4. Click Deploy > New deployment.
 *    - Select type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Click Deploy, then authorize the script when prompted (it's your own
 *    script asking to read/write your own Sheet and Drive — that's expected).
 * 6. Copy the "Web app URL" (it ends in /exec). Paste it into the study
 *    page's code as APPS_SCRIPT_URL.
 * 7. Copy the Sheet's normal browser URL and paste it into the study page's
 *    code as SHEET_URL, so the "researcher admin" link can open it directly.
 *
 * Every submitted group becomes one row per avatar (or a single row for an
 * empty group) in the "Responses" tab, with a link to that group's
 * screenshot stored in a Drive folder called "GroupMapping_Screenshots".
 */

const SHEET_NAME = 'Responses';
const SCREENSHOT_FOLDER_NAME = 'GroupMapping_Screenshots';

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'participant_id', 'question_number', 'section', 'question_prompt',
      'state_or_province', 'num_avatars_in_group', 'avatar_index',
      'avatar_details', 'screenshot_url', 'submitted_at'
    ]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getScreenshotFolder() {
  const folders = DriveApp.getFoldersByName(SCREENSHOT_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(SCREENSHOT_FOLDER_NAME);
}

function saveScreenshot(dataUrl, filename) {
  if (!dataUrl) return '';
  try {
    const commaIndex = dataUrl.indexOf(',');
    const meta = dataUrl.substring(0, commaIndex);
    const base64Data = dataUrl.substring(commaIndex + 1);
    const contentTypeMatch = meta.match(/data:(.*);base64/);
    const contentType = contentTypeMatch ? contentTypeMatch[1] : 'image/jpeg';
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), contentType, filename);
    const folder = getScreenshotFolder();
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (err) {
    return 'ERROR_SAVING_SCREENSHOT: ' + err;
  }
}

function doPost(e) {
  let payload;
  try {
    payload = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonOutput({ ok: false, error: 'Invalid JSON body' });
  }

  if (payload.action === 'saveResponse') {
    try {
      const sheet = getSheet();
      const filename = payload.participantId + '_q' + payload.questionNumber + '.jpg';
      const screenshotUrl = saveScreenshot(payload.screenshot, filename);
      const avatars = payload.avatars || [];

      if (avatars.length === 0) {
        sheet.appendRow([
          payload.participantId, payload.questionNumber, payload.section,
          payload.prompt, payload.stateProvince || '', payload.numAvatars,
          '', '', screenshotUrl, payload.submittedAt
        ]);
      } else {
        avatars.forEach(function (av) {
          sheet.appendRow([
            payload.participantId, payload.questionNumber, payload.section,
            payload.prompt, payload.stateProvince || '', payload.numAvatars,
            av.index, av.details, screenshotUrl, payload.submittedAt
          ]);
        });
      }
      return jsonOutput({ ok: true });
    } catch (err) {
      return jsonOutput({ ok: false, error: String(err) });
    }
  }

  return jsonOutput({ ok: false, error: 'Unknown action' });
}

function doGet(e) {
  const action = e.parameter.action;

  if (action === 'getProgress') {
    try {
      const participantId = e.parameter.participantId;
      const sheet = getSheet();
      const data = sheet.getDataRange().getValues();
      const answered = {};
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === participantId) {
          answered[Number(data[i][1])] = true;
        }
      }
      return jsonOutput({ ok: true, answeredQuestions: Object.keys(answered).map(Number) });
    } catch (err) {
      return jsonOutput({ ok: false, error: String(err) });
    }
  }

  return jsonOutput({ ok: false, error: 'Unknown action' });
}

function jsonOutput(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
