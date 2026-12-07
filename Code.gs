/**
 * Configuration for image columns.
 * Any column header listed here will be treated as a Google Drive image file ID
 * (or Drive file URL) rather than plain text.
 */
var IMAGE_FIELD_CONFIG = {
  // Column header name : { maxWidth: points (optional) }
  LogoFileId: { maxWidth: 140 },
  SignatureFileId: { maxWidth: 120 }
};

/**
 * Merges only checked rows (Merge = TRUE) from the active Google Sheet
 * into a Google Doc template whose ID is stored in TemplateDoc!A1,
 * replacing both text placeholders and configured image placeholders.
 */
function doMerge() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var selectedTemplateId = ss.getRange("TemplateDoc!A1").getDisplayValue().trim();

  if (!selectedTemplateId) {
    throw new Error("TemplateDoc!A1 is empty. Please enter a valid Google Doc ID in TemplateDoc!A1.");
  }

  var templateFile = DriveApp.getFileById(selectedTemplateId);
  var mergedFile = templateFile.makeCopy();
  mergedFile.setName("filled_" + templateFile.getName());

  var mergedDoc = DocumentApp.openById(mergedFile.getId());
  var bodyElement = mergedDoc.getBody();
  var bodyCopy = bodyElement.copy();

  // Clear the copied document body so we can rebuild it row by row
  bodyElement.clear();

  var sheet = ss.getActiveSheet();
  var dataRange = sheet.getDataRange();
  var numRows = dataRange.getNumRows();

  if (numRows < 2) {
    Logger.log("No data rows found to merge.");
    mergedDoc.saveAndClose();
    return;
  }

  // getValues() preserves actual boolean checkbox values; getDisplayValues() preserves text formatting
  var rawValues = dataRange.getValues();
  var displayValues = dataRange.getDisplayValues();
  var headers = rawValues[0].map(function(h) {
    return String(h).trim();
  });

  var mergeColIndex = headers.indexOf("Merge");
  if (mergeColIndex === -1) {
    throw new Error("Could not find a 'Merge' checkbox column in row 1.");
  }

  // Collect indices of rows where the Merge checkbox is checked
  var selectedRowIndices = [];
  for (var i = 1; i < numRows; i++) {
    if (rawValues[i][mergeColIndex] === true) {
      selectedRowIndices.push(i);
    }
  }

  if (selectedRowIndices.length === 0) {
    Logger.log("No rows were checked for merging.");
    mergedDoc.saveAndClose();
    return;
  }

  // Cache image blobs by Drive file ID so repeated images are fetched only once
  var imageBlobCache = {};

  for (var m = 0; m < selectedRowIndices.length; m++) {
    var rowIndex = selectedRowIndices[m];
    var displayRow = displayValues[rowIndex];
    var body = bodyCopy.copy();

    // 1. Replace standard text placeholders first
    for (var f = 0; f < headers.length; f++) {
      var header = headers[f];
      if (f === mergeColIndex || !header || IMAGE_FIELD_CONFIG[header]) {
        continue;
      }
      var escapedHeader = escapeRegExp_(header);
      var replacement = displayRow[f] !== undefined && displayRow[f] !== null ? String(displayRow[f]) : "";
      body.replaceText("\\[" + escapedHeader + "\\]", replacement);
    }

    // 2. Replace configured image placeholders with InlineImages
    for (var f = 0; f < headers.length; f++) {
      var imgHeader = headers[f];
      if (!IMAGE_FIELD_CONFIG[imgHeader]) {
        continue;
      }
      var rawFileRef = displayRow[f] !== undefined && displayRow[f] !== null ? String(displayRow[f]).trim() : "";
      var fileId = extractDriveFileId_(rawFileRef);
      var maxWidth = IMAGE_FIELD_CONFIG[imgHeader].maxWidth || null;

      replacePlaceholderWithImage_(body, imgHeader, fileId, maxWidth, imageBlobCache);
    }

    // 3. Append all body children into the merged document
    var numChildren = body.getNumChildren();
    for (var c = 0; c < numChildren; c++) {
      var child = body.getChild(c).copy();
      var elementType = child.getType();

      if (elementType === DocumentApp.ElementType.HORIZONTAL_RULE) {
        mergedDoc.appendHorizontalRule(child);
      } else if (elementType === DocumentApp.ElementType.INLINE_IMAGE) {
        mergedDoc.appendImage(child.getBlob());
      } else if (elementType === DocumentApp.ElementType.PARAGRAPH) {
        mergedDoc.appendParagraph(child);
      } else if (elementType === DocumentApp.ElementType.LIST_ITEM) {
        mergedDoc.appendListItem(child);
      } else if (elementType === DocumentApp.ElementType.TABLE) {
        mergedDoc.appendTable(child);
      } else {
        Logger.log("Skipped unsupported element type: " + elementType);
      }
    }

    // Add a page break only between selected records, never after the last merged record
    if (m < selectedRowIndices.length - 1) {
      mergedDoc.appendPageBreak();
    }
  }

  mergedDoc.saveAndClose();
}

/**
 * Finds all occurrences of [header] inside a container element (Paragraph, ListItem, or TableCell),
 * removes the placeholder text, and inserts the corresponding InlineImage in its place.
 */
function replacePlaceholderWithImage_(body, header, fileId, maxWidth, imageBlobCache) {
  var pattern = "\\[" + escapeRegExp_(header) + "\\]";
  var blob = null;

  if (fileId) {
    if (!imageBlobCache[fileId]) {
      imageBlobCache[fileId] = DriveApp.getFileById(fileId).getBlob();
    }
    blob = imageBlobCache[fileId];
  }

  var searchResult = body.findText(pattern);
  while (searchResult !== null) {
    var textElement = searchResult.getElement().asText();
    var startOffset = searchResult.getStartOffset();
    var endOffset = searchResult.getEndOffsetInclusive();
    var parent = textElement.getParent();
    var parentType = parent.getType();

    // Remove the [Header] text token
    textElement.deleteText(startOffset, endOffset);

    if (blob) {
      var insertedImage = null;

      if (parentType === DocumentApp.ElementType.PARAGRAPH ||
          parentType === DocumentApp.ElementType.LIST_ITEM) {
        // Split text if needed so the image inserts at the exact cursor position
        var textChildIndex = parent.getChildIndex(textElement);
        var remainingText = textElement.getText();

        if (startOffset === 0) {
          insertedImage = parent.insertInlineImage(textChildIndex, blob);
        } else if (startOffset >= remainingText.length) {
          insertedImage = parent.insertInlineImage(textChildIndex + 1, blob);
        } else {
          var afterText = remainingText.substring(startOffset);
          textElement.deleteText(startOffset, remainingText.length - 1);
          insertedImage = parent.insertInlineImage(textChildIndex + 1, blob);
          parent.insertText(textChildIndex + 2, afterText);
        }
      } else if (parentType === DocumentApp.ElementType.TABLE_CELL) {
        var cellChildIndex = parent.getChildIndex(textElement);
        insertedImage = parent.insertInlineImage(cellChildIndex + 1, blob);
      }

      if (insertedImage && maxWidth) {
        scaleImageToMaxWidth_(insertedImage, maxWidth);
      }
    }

    searchResult = body.findText(pattern);
  }
}

/**
 * Scales an InlineImage proportionally if its width exceeds maxWidth (in points).
 */
function scaleImageToMaxWidth_(inlineImage, maxWidth) {
  var origWidth = inlineImage.getWidth();
  var origHeight = inlineImage.getHeight();
  if (origWidth > maxWidth && origHeight > 0) {
    var ratio = maxWidth / origWidth;
    inlineImage.setWidth(maxWidth);
    inlineImage.setHeight(Math.round(origHeight * ratio));
  }
}

/**
 * Accepts either a raw Google Drive file ID or a standard Drive share URL
 * and returns the extracted file ID.
 */
function extractDriveFileId_(value) {
  if (!value) {
    return "";
  }
  var match = value.match(/[-\w]{25,}/);
  return match ? match[0] : value;
}

/**
 * Checks all checkboxes in the "Merge" column for rows that have data.
 */
function selectAllRows() {
  setMergeCheckboxes_(true);
}

/**
 * Unchecks all checkboxes in the "Merge" column for rows that have data.
 */
function unselectAllRows() {
  setMergeCheckboxes_(false);
}

/**
 * Sets all checkboxes in the "Merge" column to true or false across data rows.
 */
function setMergeCheckboxes_(checked) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();

  if (lastRow < 2 || lastCol < 1) {
    return;
  }

  var headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return String(h).trim();
  });

  var mergeColIndex = headers.indexOf("Merge");
  if (mergeColIndex === -1) {
    throw new Error("Could not find a 'Merge' checkbox column in row 1.");
  }

  var numDataRows = lastRow - 1;
  var mergeRange = sheet.getRange(2, mergeColIndex + 1, numDataRows, 1);

  mergeRange.insertCheckboxes();
  var states = [];
  for (var i = 0; i < numDataRows; i++) {
    states.push([checked]);
  }
  mergeRange.setValues(states);
}

/**
 * Escapes special regular expression characters in column header names.
 */
function escapeRegExp_(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/**
 * Adds a custom "Merge" menu with merge and selection helpers when opened.
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu("Merge")
    .addItem("Fill template", "doMerge")
    .addSeparator()
    .addItem("Select all", "selectAllRows")
    .addItem("Unselect all", "unselectAllRows")
    .addToUi();
}