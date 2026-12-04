// Install as a standalone Apps Script project owned by the integration operator.
function installGoogleSheetsSync() {
  const p = PropertiesService.getScriptProperties().getProperties()
  const problems = []
  if (!/^[A-Za-z0-9_-]+$/.test(p.SPREADSHEET_ID || ""))
    problems.push(
      "SPREADSHEET_ID needs the ID between /d/ and /edit in the spreadsheet URL."
    )
  if (!/^\d+$/.test(p.SHEET_ID || ""))
    problems.push(
      "SHEET_ID needs the numeric gid from the tab URL (0 is valid)."
    )
  if (!/^https:\/\/[^/\s?#]+(?:[/?#]\S*)?$/.test(p.NOTIFY_URL || ""))
    problems.push("NOTIFY_URL needs the full public HTTPS webhook URL.")
  if ((p.WEBHOOK_SECRET || "").trim().length < 32)
    problems.push(
      "WEBHOOK_SECRET needs the store's webhook secret (at least 32 characters)."
    )
  if (problems.length)
    throw Error(
      [
        "Check Project Settings → Script properties, then save:",
        ...problems,
      ].join("\n")
    )
  const exists = ScriptApp.getProjectTriggers().some(
    (t) =>
      t.getHandlerFunction() === "notifyStoreOfEdit" &&
      t.getTriggerSourceId() === p.SPREADSHEET_ID
  )
  if (!exists)
    ScriptApp.newTrigger("notifyStoreOfEdit")
      .forSpreadsheet(p.SPREADSHEET_ID)
      .onEdit()
      .create()
}

function notifyStoreOfEdit(e) {
  const p = PropertiesService.getScriptProperties().getProperties()
  const sheetId = e.range.getSheet().getSheetId()
  if (
    e.source.getId() !== p.SPREADSHEET_ID ||
    sheetId !== Number(p.SHEET_ID) ||
    e.range.getColumn() > 3
  )
    return
  const body = {
    spreadsheetId: p.SPREADSHEET_ID,
    sheetId,
    time: Date.now(),
    id: Utilities.getUuid(),
  }
  const payload = [body.spreadsheetId, sheetId, body.time, body.id].join("\n")
  const signature = Utilities.computeHmacSha256Signature(
    payload,
    p.WEBHOOK_SECRET,
    Utilities.Charset.UTF_8
  )
    .map((b) => ("0" + ((b + 256) % 256).toString(16)).slice(-2))
    .join("")
  UrlFetchApp.fetch(p.NOTIFY_URL, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(body),
    headers: { "X-Sheet-Signature": signature },
    followRedirects: false,
  })
}
