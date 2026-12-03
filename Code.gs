/**
 * Google Workspace Live CMS — Apps Script Backend
 * Uses DocumentApp + DriveApp only. No external API calls required.
 *
 * Deploy as Web App: Execute as Me, Who has access: Anyone
 */

function doGet(e) {
  var params   = e && e.parameter ? e.parameter : {};
  var docUrl   = params.docUrl || params.url || '';
  var callback = params.callback || '';
  var metaOnly = params.metaOnly === '1';

  var output;
  try {
    if (!docUrl) {
      output = { status: 'ok', message: 'Apps Script endpoint is reachable.' };
    } else if (metaOnly) {
      output = extractDocumentMeta(docUrl);
    } else {
      output = extractDocument(docUrl);
    }
  } catch (err) {
    output = { status: 'error', message: err.message };
  }

  var json = JSON.stringify(output);
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------------------
// Main extraction
// ---------------------------------------------------------------------------

function extractDocument(docUrl) {
  var docId = parseDocId(docUrl);
  if (!docId) throw new Error('Could not extract document ID from: ' + docUrl);

  var doc;
  try {
    doc = DocumentApp.openById(docId);
  } catch (err) {
    throw new Error('Cannot open document. Make sure it is shared with the script owner. ' + err.message);
  }

  var title = doc.getName() || 'Untitled Document';
  var tabs  = extractTabs(doc, docId);

  var elements = [];
  if (tabs.length === 0) {
    elements = extractBody(doc.getBody());
  }

  return {
    status:   'ok',
    metadata: { docId: docId, docUrl: 'https://docs.google.com/document/d/' + docId + '/edit', title: title },
    tabs:     tabs,
    elements: elements
  };
}

// ---------------------------------------------------------------------------
// Metadata (separate slow endpoint)
// ---------------------------------------------------------------------------

function extractDocumentMeta(docUrl) {
  var docId = parseDocId(docUrl);
  if (!docId) throw new Error('Could not extract document ID from: ' + docUrl);

  var doc;
  try { doc = DocumentApp.openById(docId); } catch (err) {
    throw new Error('Cannot open document: ' + err.message);
  }

  var driveFile;
  try { driveFile = DriveApp.getFileById(docId); } catch (_) {}

  var title            = doc.getName() || 'Untitled Document';
  var createdDate      = '';
  var lastModifiedDate = '';
  var lastModifiedBy   = '';
  var ownerName        = '';
  var ownerEmail       = '';
  var sharingAccess    = '';
  var fileSize         = '';

  if (driveFile) {
    try { createdDate      = driveFile.getDateCreated().toISOString(); }  catch (_) {}
    try { lastModifiedDate = driveFile.getLastUpdated().toISOString(); }  catch (_) {}
    try {
      var owner = driveFile.getOwner();
      if (owner) { ownerName = owner.getName() || ''; ownerEmail = owner.getEmail() || ''; }
    } catch (_) {}
    try { lastModifiedBy = ownerName || ownerEmail; } catch (_) {}
    try { sharingAccess  = String(driveFile.getSharingAccess()); } catch (_) {}
    try { fileSize       = String(driveFile.getSize()); }          catch (_) {}
  }

  var tabCount = 1;
  try {
    var rawTabs = doc.getTabs ? doc.getTabs() : null;
    if (rawTabs) tabCount = rawTabs.length;
  } catch (_) {}

  return {
    status: 'ok',
    metadata: {
      docId: docId,
      docUrl: 'https://docs.google.com/document/d/' + docId + '/edit',
      title: title,
      createdDate: createdDate,
      lastModifiedDate: lastModifiedDate,
      lastModifiedBy: lastModifiedBy,
      ownerName: ownerName,
      ownerEmail: ownerEmail,
      sharingAccess: sharingAccess,
      fileSize: fileSize,
      tabCount: String(tabCount),
      mimeType: 'application/vnd.google-apps.document'
    }
  };
}

// ---------------------------------------------------------------------------
// Tab extraction
// ---------------------------------------------------------------------------

function extractTabs(doc, docId) {
  var namedTabs = [];
  var rawTabs;
  try { rawTabs = doc.getTabs ? doc.getTabs() : null; } catch (_) { rawTabs = null; }
  if (!rawTabs || rawTabs.length === 0) return namedTabs;

  if (rawTabs.length === 1) {
    var t = rawTabs[0].getTitle ? rawTabs[0].getTitle() : '';
    if (!t || isGenericTabTitle(t)) return namedTabs;
  }

  rawTabs.forEach(function(tab) {
    var title = tab.getTitle ? tab.getTitle() : '';
    var tabId = tab.getId   ? tab.getId()    : '';
    if (!title || isGenericTabTitle(title)) return;

    var docTab   = tab.asDocumentTab ? tab.asDocumentTab() : null;
    var elements = docTab ? extractBody(docTab.getBody()) : [];

    namedTabs.push({
      id:       tabId,
      title:    title,
      tabParam: tabId,
      embedUrl: 'https://docs.google.com/document/d/' + docId + '/preview?tab=' + tabId,
      openUrl:  'https://docs.google.com/document/d/' + docId + '/edit?tab='    + tabId,
      elements: elements
    });
  });

  return namedTabs;
}

// ---------------------------------------------------------------------------
// Body extraction
// ---------------------------------------------------------------------------

function extractBody(body) {
  if (!body) return [];
  var elements   = [];
  var listBuffer = null;
  var n          = body.getNumChildren();

  for (var i = 0; i < n; i++) {
    var child = body.getChild(i);
    var type  = child.getType();

    if (type === DocumentApp.ElementType.PARAGRAPH) {
      var para    = child.asParagraph();
      var heading = para.getHeading();

      if (listBuffer) { elements.push(listBuffer); listBuffer = null; }

      var runs = extractRuns(para);

      if (heading !== DocumentApp.ParagraphHeading.NORMAL) {
        elements.push({ type: 'heading', level: headingLevel(heading), runs: runs });
      } else if (para.getText().trim() !== '' || runs.length > 0) {
        elements.push({ type: 'paragraph', runs: runs });
      }

    } else if (type === DocumentApp.ElementType.LIST_ITEM) {
      var li        = child.asListItem();
      var isOrdered = isOrderedGlyph(li.getGlyphType());
      var nestLevel = li.getNestingLevel ? li.getNestingLevel() : 0;

      if (!listBuffer || listBuffer.ordered !== isOrdered) {
        if (listBuffer) elements.push(listBuffer);
        listBuffer = { type: 'list', ordered: isOrdered, items: [] };
      }
      listBuffer.items.push({ runs: extractRuns(li), level: nestLevel });

    } else if (type === DocumentApp.ElementType.TABLE) {
      if (listBuffer) { elements.push(listBuffer); listBuffer = null; }
      elements.push(extractTable(child.asTable()));

    } else if (type === DocumentApp.ElementType.INLINE_IMAGE) {
      if (listBuffer) { elements.push(listBuffer); listBuffer = null; }
      var img = extractImage(child);
      if (img) elements.push(img);
    }
  }

  if (listBuffer) elements.push(listBuffer);
  return elements;
}

// ---------------------------------------------------------------------------
// Inline runs — uses getTextAttributeIndices() for O(style changes) not O(chars)
// ---------------------------------------------------------------------------

function extractRuns(container) {
  var runs = [];
  var n    = container.getNumChildren();

  for (var i = 0; i < n; i++) {
    var child     = container.getChild(i);
    var childType = child.getType();

    if (childType === DocumentApp.ElementType.TEXT) {
      var textEl   = child.asText();
      var fullText = textEl.getText();
      if (!fullText) continue;
      var segs = splitByAttributes(textEl, fullText);
      for (var s = 0; s < segs.length; s++) runs.push(segs[s]);

    } else if (childType === DocumentApp.ElementType.INLINE_IMAGE) {
      var img = extractImage(child);
      if (img) runs.push(img);

    } else if (childType === DocumentApp.ElementType.PARAGRAPH) {
      var nested = extractRuns(child.asParagraph());
      for (var r = 0; r < nested.length; r++) runs.push(nested[r]);
    }
  }
  return runs;
}

function splitByAttributes(textEl, fullText) {
  var indices;
  try { indices = textEl.getTextAttributeIndices(); } catch (_) { indices = [0]; }
  if (!indices || indices.length === 0) indices = [0];
  if (indices[0] !== 0) indices.unshift(0);

  var segments = [];
  for (var i = 0; i < indices.length; i++) {
    var start = indices[i];
    var end   = (i + 1 < indices.length) ? indices[i + 1] : fullText.length;
    var slice = fullText.substring(start, end);
    if (!slice) continue;

    var seg = { text: slice };
    try { if (textEl.isBold(start))      seg.bold      = true; } catch (_) {}
    try { if (textEl.isItalic(start))    seg.italic    = true; } catch (_) {}
    try { if (textEl.isUnderline(start)) seg.underline = true; } catch (_) {}
    try { if (textEl.isStrikethrough && textEl.isStrikethrough(start)) seg.strikethrough = true; } catch (_) {}
    try { var url = textEl.getLinkUrl(start);        if (url) seg.url        = url; } catch (_) {}
    try { var fs  = textEl.getFontSize(start);       if (fs)  seg.fontSize   = fs;  } catch (_) {}
    try { var fg  = textEl.getForegroundColor(start);if (fg)  seg.color      = fg;  } catch (_) {}
    try { var bg  = textEl.getBackgroundColor(start);if (bg)  seg.background = bg;  } catch (_) {}
    try { var ff  = textEl.getFontFamily(start);     if (ff)  seg.fontFamily = ff;  } catch (_) {}
    segments.push(seg);
  }
  return segments;
}

// ---------------------------------------------------------------------------
// Table extraction
// ---------------------------------------------------------------------------

function extractTable(table) {
  var rows    = [];
  var numRows = table.getNumRows();

  for (var r = 0; r < numRows; r++) {
    var row   = table.getRow(r);
    var cells = [];

    for (var c = 0; c < row.getNumCells(); c++) {
      var cell     = row.getCell(c);
      var cellRuns = [];
      var numParas = cell.getNumChildren();

      for (var p = 0; p < numParas; p++) {
        var paraChild = cell.getChild(p);
        if (paraChild.getType() === DocumentApp.ElementType.PARAGRAPH) {
          if (cellRuns.length > 0) cellRuns.push({ text: '\n' });
          var paraRuns = extractRuns(paraChild.asParagraph());
          for (var x = 0; x < paraRuns.length; x++) cellRuns.push(paraRuns[x]);
        }
      }
      cells.push({ runs: cellRuns, text: cell.getText() });
    }
    rows.push({ cells: cells });
  }

  return { type: 'table', hasHeader: numRows > 0, rows: rows };
}

// ---------------------------------------------------------------------------
// Image extraction — base64 under 1MB, placeholder above
// ---------------------------------------------------------------------------

function extractImage(imageEl) {
  try {
    var img = imageEl.asInlineImage ? imageEl.asInlineImage() : imageEl;
    var w = 0; var h = 0;
    try { w = img.getWidth();  } catch (_) {}
    try { h = img.getHeight(); } catch (_) {}

    var blob  = img.getBlob();
    var bytes = blob.getBytes();

    if (bytes.length > 1048576) {
      return { type: 'image_placeholder', width: w, height: h };
    }

    var b64  = Utilities.base64Encode(bytes);
    var mime = blob.getContentType() || 'image/png';
    return { type: 'image', url: 'data:' + mime + ';base64,' + b64, width: w, height: h };
  } catch (_) {
    return null;
  }
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function parseDocId(url) {
  if (!url) return null;
  var m = String(url).match(/\/document\/d\/([a-zA-Z0-9-_]+)/);
  return m ? m[1] : null;
}

function headingLevel(heading) {
  var map = {};
  map[DocumentApp.ParagraphHeading.HEADING1] = 1;
  map[DocumentApp.ParagraphHeading.HEADING2] = 2;
  map[DocumentApp.ParagraphHeading.HEADING3] = 3;
  map[DocumentApp.ParagraphHeading.HEADING4] = 4;
  map[DocumentApp.ParagraphHeading.HEADING5] = 5;
  map[DocumentApp.ParagraphHeading.HEADING6] = 6;
  return map[heading] || 2;
}

function isOrderedGlyph(glyphType) {
  return glyphType === DocumentApp.GlyphType.NUMBER      ||
         glyphType === DocumentApp.GlyphType.LATIN_UPPER ||
         glyphType === DocumentApp.GlyphType.LATIN_LOWER ||
         glyphType === DocumentApp.GlyphType.ROMAN_UPPER ||
         glyphType === DocumentApp.GlyphType.ROMAN_LOWER;
}

function isGenericTabTitle(title) {
  var t = String(title || '').trim().toLowerCase();
  if (!t || t === 'untitled' || t === 'untitled tab' || t === 'default tab') return true;
  if (/^tab\s+(t\.)?[a-z0-9_-]+$/i.test(t)) return true;
  if (/^t\.[a-z0-9_-]+$/i.test(t)) return true;
  return false;
}
