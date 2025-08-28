/**
 * Simple ENEX → Google Sheets indexer.
 *
 * Setup:
 * - Upload your ENEX to Drive and copy its file ID.
 * - In Apps Script: set Script Property `ENEX_FILE_ID` to that ID.
 * - Open the spreadsheet and run `parseEnexToSheet` (or use the menu).
 */

/**
 * Adds a custom menu to run the parser from the spreadsheet UI.
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Evernote')
      .addItem('Parse ENEX to Sheet', 'parseEnexToSheet')
      .addToUi();
  } catch (e) {
    // No-op when not bound to a spreadsheet.
  }
}

/**
 * Main entry: parse ENEX specified by script property `ENEX_FILE_ID`
 * and write an index to a sheet named 'Evernote Index'.
 */
function parseEnexToSheet() {
  const fileId = PropertiesService.getScriptProperties().getProperty('ENEX_FILE_ID');
  if (!fileId) {
    throw new Error('Script property ENEX_FILE_ID is not set. Set it to the Drive file ID of your ENEX.');
  }

  const headers = ['Title', 'Created', 'Updated', 'Tags', 'Source URL', 'GUID'];
  const rows = [headers];

  try {
    const file = DriveApp.getFileById(fileId);
    const xmlText = file.getBlob().getDataAsString('UTF-8');

    var parseResult = tryParseEnex(xmlText);
    var notes = parseResult.notes || [];
    Logger.log('Notes parsed (in-memory): ' + notes.length);

    for (var i = 0; i < notes.length; i++) {
      rows.push(buildRowFromNote(notes[i]));
    }
  } catch (e) {
    // Fallback for large files: stream from Drive API using Range requests
    if (String(e).indexOf('exceeds the maximum file size') !== -1 || String(e).indexOf('Blob') !== -1) {
      Logger.log('Falling back to streaming ENEX via Drive API. Error: ' + e);
      var streamed = streamParseEnexToRows(fileId);
      Logger.log('Notes parsed (streaming): ' + streamed.length);
      for (var j = 0; j < streamed.length; j++) rows.push(streamed[j]);
    } else {
      throw e;
    }
  }

  // Write to spreadsheet
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create('Evernote Index');
  var sheet = ss.getSheetByName('Evernote Index');
  if (!sheet) {
    sheet = ss.insertSheet('Evernote Index');
  }

  sheet.clearContents();
  const range = sheet.getRange(1, 1, rows.length, headers.length);
  range.setValues(rows);

  // Cosmetics: header bold, freeze, date format for created/updated
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  if (rows.length > 1) {
    sheet.getRange(2, 2, rows.length - 1, 2).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }
  try { SpreadsheetApp.getActive().toast('Indexed notes: ' + Math.max(0, rows.length - 1)); } catch (e) {}
}

// --- Helpers ---------------------------------------------------------------

/**
 * Return first child with name (tries no-namespace and element namespace).
 */
function getChildAnyNs(el, name) {
  var c = el.getChild(name);
  if (c) return c;
  return el.getChild(name, el.getNamespace());
}

/**
 * Return children with name (tries no-namespace first, then element namespace).
 */
function getChildrenAnyNs(el, name) {
  var arr = el.getChildren(name);
  if (arr && arr.length) return arr;
  arr = el.getChildren(name, el.getNamespace());
  return arr || [];
}

/**
 * Get inner text of a named child, or '' if absent.
 */
function childTextAnyNs(el, name) {
  const c = getChildAnyNs(el, name);
  return c ? c.getText() : '';
}

/**
 * Parse Evernote timestamp (e.g., 20210131T123456Z) → JS Date (UTC).
 * Returns '' if input is falsy or invalid.
 */
function parseEvernoteDate(s) {
  if (!s) return '';
  const m = String(s).match(/^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})Z$/);
  if (!m) return '';
  return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +m[6]));
}

/**
 * Convert a <note> element into a row array.
 */
function buildRowFromNote(note) {
  const title = childTextAnyNs(note, 'title');
  const createdRaw = childTextAnyNs(note, 'created');
  const updatedRaw = childTextAnyNs(note, 'updated');
  const created = parseEvernoteDate(createdRaw);
  const updated = parseEvernoteDate(updatedRaw);
  const tags = getChildrenAnyNs(note, 'tag').map(function(t) { return t.getText(); }).join(', ');
  const guid = childTextAnyNs(note, 'guid');

  var sourceUrl = '';
  const attrs = getChildAnyNs(note, 'note-attributes');
  if (attrs) {
    sourceUrl = childTextAnyNs(attrs, 'source-url');
  }
  return [title, created || '', updated || '', tags, sourceUrl, guid];
}

/**
 * Try to parse ENEX. If whole-document parse fails, sanitize and retry.
 * As a last resort, extract <note> blocks by regex and parse individually.
 * Returns { notes: Element[] }
 */
function tryParseEnex(xmlText) {
  // 1) Direct parse
  try {
    var doc = XmlService.parse(xmlText);
    var root = doc.getRootElement();
    var directNotes = getChildrenAnyNs(root, 'note');
    if (directNotes && directNotes.length) return { notes: directNotes };
    // If parsed but zero notes (namespace/structure oddity), try regex extraction.
    var notesA = extractNotesByRegex(xmlText);
    if (notesA.length) return { notes: notesA };
  } catch (e1) {
    // 2) Sanitize and retry
    var cleaned = safeCleanXml(xmlText);
    try {
      var doc2 = XmlService.parse(cleaned);
      var root2 = doc2.getRootElement();
      var notes2 = getChildrenAnyNs(root2, 'note');
      if (notes2 && notes2.length) return { notes: notes2 };
      var notesB = extractNotesByRegex(cleaned);
      if (notesB.length) return { notes: notesB };
    } catch (e2) {
      // 3) Fallback: regex extraction after failure
      return { notes: extractNotesByRegex(cleaned) };
    }
  }
}

/**
 * Extract <note> blocks from raw XML string and parse individually.
 */
function extractNotesByRegex(text) {
  var notes = [];
  var regex = /<note\b[\s\S]*?<\/note>/g;
  var match;
  var total = 0, ok = 0, bad = 0;
  while ((match = regex.exec(text)) !== null) {
    total++;
    var noteXml = match[0];
    var wrapped = '<?xml version="1.0" encoding="UTF-8"?><en-export>' + noteXml + '</en-export>';
    try {
      var d = XmlService.parse(wrapped);
      var r = d.getRootElement();
      var n = getChildAnyNs(r, 'note');
      if (n) {
        notes.push(n);
        ok++;
      } else {
        bad++;
      }
    } catch (eNote) {
      // Try per-note sanitize once
      try {
        var wrapped2 = '<?xml version="1.0" encoding="UTF-8"?><en-export>' + safeCleanXml(noteXml) + '</en-export>';
        var d2 = XmlService.parse(wrapped2);
        var r2 = d2.getRootElement();
        var n2 = getChildAnyNs(r2, 'note');
        if (n2) {
          notes.push(n2);
          ok++;
        } else {
          bad++;
        }
      } catch (eNote2) {
        bad++;
      }
    }
  }
  if (bad > 0) Logger.log('Skipped malformed notes: ' + bad + ' / ' + total);
  return notes;
}

/**
 * Stream ENEX from Drive API (v3) using Range requests and parse per-note.
 * Returns array of row arrays (without header).
 */
function streamParseEnexToRows(fileId) {
  var rows = [];
  var token = ScriptApp.getOAuthToken();
  var url = 'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(fileId) + '?alt=media';
  var fileSize = 0;
  try { fileSize = DriveApp.getFileById(fileId).getSize(); } catch (e) { fileSize = 0; }
  var chunk = 1024 * 1024 * 2; // 2MB
  var start = 0;
  var carry = '';
  var total = 0, ok = 0, bad = 0;
  while (true) {
    var end = start + chunk - 1;
    // If size unknown, still try fetching chunks until we receive less than requested bytes
    var headers = { 'Authorization': 'Bearer ' + token, 'Range': 'bytes=' + start + '-' + end };
    var resp = UrlFetchApp.fetch(url, { headers: headers, muteHttpExceptions: true });
    var code = resp.getResponseCode();
    if (code !== 206 && code !== 200) {
      Logger.log('Drive fetch HTTP ' + code + ' at bytes ' + start + '-' + end);
      break;
    }
    var text = resp.getContentText('UTF-8');
    var body = carry + text;

    // Extract complete <note> blocks from body
    var regex = /<note\b[\s\S]*?<\/note>/g;
    var match; var lastIndex = 0;
    while ((match = regex.exec(body)) !== null) {
      total++;
      var noteXml = match[0];
      var wrapped = '<?xml version="1.0" encoding="UTF-8"?><en-export>' + noteXml + '</en-export>';
      try {
        var d = XmlService.parse(wrapped);
        var r = d.getRootElement();
        var n = getChildAnyNs(r, 'note');
        if (n) {
          rows.push(buildRowFromNote(n));
          ok++;
        } else {
          bad++;
        }
      } catch (e1) {
        try {
          var wrapped2 = '<?xml version="1.0" encoding="UTF-8"?><en-export>' + safeCleanXml(noteXml) + '</en-export>';
          var d2 = XmlService.parse(wrapped2);
          var r2 = d2.getRootElement();
          var n2 = getChildAnyNs(r2, 'note');
          if (n2) {
            rows.push(buildRowFromNote(n2));
            ok++;
          } else {
            bad++;
          }
        } catch (e2) {
          bad++;
        }
      }
      lastIndex = regex.lastIndex;
    }
    carry = body.substring(lastIndex);

    // Detect end: if response code is 200 and we didn't request range (unknown size fall-through) or
    // when known size and end >= size-1, or when chunk returned less than requested (no Content-Range here)
    if (code === 200) {
      // 200 means full content when range ignored (small file) or final chunk when requesting beyond end
      break;
    }
    // If we know file size and reached/passed end
    if (fileSize && end >= fileSize - 1) break;

    start += chunk;
  }

  // Process any trailing carry (in case last chunk ends exactly at </note>)
  var trailing = carry.match(/<note\b[\s\S]*?<\/note>/g);
  if (trailing) {
    for (var i = 0; i < trailing.length; i++) {
      try {
        var d3 = XmlService.parse('<?xml version="1.0" encoding="UTF-8"?><en-export>' + trailing[i] + '</en-export>');
        var r3 = d3.getRootElement();
        var n3 = getChildAnyNs(r3, 'note');
        if (n3) rows.push(buildRowFromNote(n3));
      } catch (e3) {}
    }
  }

  if (bad > 0) Logger.log('Streaming skipped malformed notes: ' + bad + ' / ' + (ok + bad));
  return rows;
}

/**
 * Remove illegal XML control characters and fix bare ampersands.
 */
function safeCleanXml(s) {
  if (!s) return s;
  var out = String(s)
    // Remove disallowed control chars (except TAB, LF, CR)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    // Replace lone '&' not part of an entity with &amp;
    .replace(/&(?!#\d+;|#x[0-9A-Fa-f]+;|[A-Za-z][A-Za-z0-9]+;)/g, '&amp;');
  return out;
}
