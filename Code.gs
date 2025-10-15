// ⚠️ STEP 1: ADD YOUR FOLDER IDs HERE
const FOLDER_IDS = [
  '1HtVM1Ca7dBHbcmAobE0gUqtzi2LveliX',
  '18UdjqY1NK9eE416XVvLPT53q4u2fS-6g',
  // Add more IDs as needed
];

// --- Constants for Column Definitions ---
const NAME_COLUMN = 2; // Column B: Item name
const URL_COLUMN = 3;  // Column C: Item URL/link
const TYPE_COLUMN = 4; // Column D: Item type (Folder/File)

// -----------------------------------------------------------------------------
// --- 1. Custom Menu Creation ---
// -----------------------------------------------------------------------------

/**
 * Creates a custom menu in the Google Sheet toolbar when the spreadsheet is opened.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Drive Tools')
    .addItem('1. List & Refresh Folder Contents', 'listFolderContents')
    .addSeparator()
    .addItem('2. Update Drive from Sheet (Names & Colors)', 'updateDriveItemsFromSheet')
    .addItem('3. Sync Sheet from Drive (Check for Renames)', 'syncDriveToSheet')
    .addItem('4. Add New Items from Drive', 'syncNewItemsFromDriveToSheet') // ✨ NEW MENU ITEM
    .addToUi();
}

// -----------------------------------------------------------------------------
// --- 2. Core Functionality (Sheet -> Drive and Drive -> Sheet) ---
// -----------------------------------------------------------------------------

/**
 * ➡️ [SHEET to DRIVE]
 * Manually updates all Drive items based on the data in the sheet (name and folder color).
 */
function updateDriveItemsFromSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('No data rows found to process.');
    return;
  }

  const dataRange = sheet.getRange(2, NAME_COLUMN, lastRow - 1, 3); // B, C, D
  const values = dataRange.getValues();
  const backgrounds = dataRange.getBackgrounds();

  let updatesCount = 0;
  for (let i = 0; i < values.length; i++) {
    const currentRow = i + 2;
    const newName = values[i][0];
    const itemUrl = values[i][1];
    const itemType = values[i][2];
    const cellColor = backgrounds[i][0];

    if (!itemUrl || !newName || (itemType !== 'Folder' && itemType !== 'File')) {
      continue;
    }

    const itemId = extractDriveId(itemUrl, currentRow);
    if (!itemId) continue;

    try {
      if (itemType === 'Folder') {
        DriveApp.getFolderById(itemId).setName(newName);
        updateFolderColor(itemId, cellColor);
      } else {
        DriveApp.getFileById(itemId).setName(newName);
      }
      updatesCount++;
    } catch (error) {
      Logger.log(`Failed to process row ${currentRow} (ID: ${itemId}). Error: ${error.message}`);
    }
  }

  SpreadsheetApp.getUi().alert(`✅ Drive update complete! ${updatesCount} items were processed.`);
}


/**
 * ⬅️ [DRIVE to SHEET] - FULL REFRESH
 * Lists the contents of the specified Google Drive folders into the active sheet.
 * This is a full refresh and will overwrite existing data.
 */
function listFolderContents() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const newAllData = [];
  const customDataMap = {};

  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const customDataRange = sheet.getRange(2, URL_COLUMN, lastRow - 1, 24); // C:Z
    const existingValues = customDataRange.getValues();

    existingValues.forEach(function(row) {
      const url = row[0];
      if (url) {
        customDataMap[url] = row.slice(3); // Custom data from F onwards
      }
    });
  }

  const headerRow = ['Parent Folder Name', 'Item Name', 'Item URL', 'Type', '']; // A-E
  const customHeaders = sheet.getRange(1, 6, 1, 21).getValues()[0]; // F-Z
  newAllData.push(headerRow.concat(customHeaders));

  FOLDER_IDS.forEach(folderId => {
    try {
      const parentFolder = DriveApp.getFolderById(folderId);
      const parentFolderName = parentFolder.getName();
      const items = [];
      const subFolders = parentFolder.getFolders();
      while (subFolders.hasNext()) items.push({item: subFolders.next(), type: 'Folder'});
      const files = parentFolder.getFiles();
      while (files.hasNext()) items.push({item: files.next(), type: 'File'});

      items.forEach(entry => {
        const url = entry.item.getUrl();
        const customData = customDataMap[url] || new Array(21).fill('');
        newAllData.push([parentFolderName, entry.item.getName(), url, entry.type, ''].concat(customData));
      });

    } catch (e) {
      Logger.log(`Error accessing folder ID ${folderId}: ${e.message}`);
      newAllData.push([`ERROR: ID ${folderId}`, 'Error accessing this folder.', 'N/A', 'Error', ''].concat(new Array(21).fill('')));
    }
  });

  sheet.clearContents();
  if (newAllData.length > 0) {
    sheet.getRange(1, 1, newAllData.length, newAllData[0].length).setValues(newAllData);
  }

  const newLastRow = sheet.getLastRow();
  if (newLastRow > 1) {
    sheet.getRange(2, 1, newLastRow - 1, newAllData[0].length).sort({column: 6, ascending: true});
    sheet.getRange("G2").setFormula('=COUNTIF(I2:N2, "*yes*")').copyTo(sheet.getRange("G2:G" + newLastRow));
    sheet.getRange("H2").setFormula('=COUNTIF(O2:T2, "*yes*")').copyTo(sheet.getRange("H2:H" + newLastRow));
  }

  SpreadsheetApp.getUi().alert('✅ Folder contents have been refreshed!');
}


/**
 * ⬅️ [DRIVE to SHEET] - SYNC RENAMES
 * Checks Drive for renames and updates the spreadsheet.
 */
function syncDriveToSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const sheetDataMap = new Map();
  const range = sheet.getRange(2, NAME_COLUMN, lastRow - 1, 2);
  const values = range.getValues();

  for (let i = 0; i < values.length; i++) {
    const url = values[i][1];
    if (url) sheetDataMap.set(url, { name: values[i][0], row: i + 2 });
  }

  let updatesMade = 0;
  FOLDER_IDS.forEach(folderId => {
    try {
      const parentFolder = DriveApp.getFolderById(folderId);
      const subFolders = parentFolder.getFolders();
      while (subFolders.hasNext()) {
        const folder = subFolders.next();
        const driveName = folder.getName();
        const driveUrl = folder.getUrl();
        if (sheetDataMap.has(driveUrl) && sheetDataMap.get(driveUrl).name !== driveName) {
          sheet.getRange(sheetDataMap.get(driveUrl).row, NAME_COLUMN).setValue(driveName);
          updatesMade++;
        }
      }

      const files = parentFolder.getFiles();
      while (files.hasNext()) {
        const file = files.next();
        const driveName = file.getName();
        const driveUrl = file.getUrl();
        if (sheetDataMap.has(driveUrl) && sheetDataMap.get(driveUrl).name !== driveName) {
          sheet.getRange(sheetDataMap.get(driveUrl).row, NAME_COLUMN).setValue(driveName);
          updatesMade++;
        }
      }
    } catch (e) {
      Logger.log(`Could not process folder with ID: ${folderId}. Error: ${e.message}`);
    }
  });

  if (updatesMade > 0) Logger.log(`Sync complete. Found and updated ${updatesMade} item(s) from Drive.`);
  else Logger.log('Sync complete. No name changes found in Drive.');
}

// -----------------------------------------------------------------------------
// --- ✨ 3. NEW FUNCTION - Additive Sync ---
// -----------------------------------------------------------------------------

/**
 * ⬅️ [DRIVE to SHEET] - ADD NEW ITEMS
 * Finds new files/folders in Drive that are not on the sheet and appends them.
 */
function syncNewItemsFromDriveToSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();

  // Step 1: Get all existing URLs from the sheet into a Set for fast lookups
  const existingUrls = new Set();
  if (lastRow > 1) {
    const urlValues = sheet.getRange(2, URL_COLUMN, lastRow - 1, 1).getValues();
    urlValues.forEach(row => {
      if (row[0]) existingUrls.add(row[0]);
    });
  }

  // Step 2: Scan Drive folders and find items that are not in our Set
  const newItemsData = [];
  FOLDER_IDS.forEach(folderId => {
    try {
      const parentFolder = DriveApp.getFolderById(folderId);
      const parentFolderName = parentFolder.getName();
      const items = [];
      const subFolders = parentFolder.getFolders();
      while (subFolders.hasNext()) items.push({item: subFolders.next(), type: 'Folder'});
      const files = parentFolder.getFiles();
      while (files.hasNext()) items.push({item: files.next(), type: 'File'});

      items.forEach(entry => {
        const url = entry.item.getUrl();
        // If the URL is NOT in our set of existing URLs, it's a new item
        if (!existingUrls.has(url)) {
          // Prepare a new row with empty placeholders for custom data (columns F-Z)
          newItemsData.push([parentFolderName, entry.item.getName(), url, entry.type, ''].concat(new Array(21).fill('')));
        }
      });
    } catch (e) {
      Logger.log(`Error accessing folder ID ${folderId} during new item sync: ${e.message}`);
    }
  });

  // Step 3: Append the new items to the sheet, if any were found
  if (newItemsData.length > 0) {
    const startingRow = lastRow + 1;
    sheet.getRange(startingRow, 1, newItemsData.length, newItemsData[0].length).setValues(newItemsData);

    // Step 4: Apply formulas to the new rows
    const endRow = startingRow + newItemsData.length - 1;
    sheet.getRange("G" + startingRow).setFormula('=COUNTIF(I' + startingRow + ':N' + startingRow + ', "*yes*")').copyTo(sheet.getRange("G" + startingRow + ":G" + endRow));
    sheet.getRange("H" + startingRow).setFormula('=COUNTIF(O' + startingRow + ':T' + startingRow + ', "*yes*")').copyTo(sheet.getRange("H" + startingRow + ":H" + endRow));

    SpreadsheetApp.getUi().alert(`✅ Sync complete! ${newItemsData.length} new item(s) were added to the sheet.`);
  } else {
    SpreadsheetApp.getUi().alert('✅ Sync complete! No new items were found in Drive.');
  }
}


// -----------------------------------------------------------------------------
// --- 4. Helper Functions ---
// -----------------------------------------------------------------------------

function extractDriveId(url, rowNum) {
  let itemId = null;
  if (url.includes('/folders/')) itemId = url.split('/folders/')[1].split('?')[0];
  else if (url.includes('/d/')) itemId = url.split('/d/')[1].split('/')[0];
  else if (url.includes('?id=')) itemId = url.split('?id=')[1].split('&')[0];
  if (!itemId) Logger.log(`Could not extract a valid Drive ID from URL in row ${rowNum}`);
  return itemId;
}

function updateFolderColor(itemId, hexColor) {
  const driveColorRgb = getDriveColorFromHex(hexColor);
  if (driveColorRgb) {
    try {
      // This requires the advanced Drive API service to be enabled
      Drive.Files.update({ folderColorRgb: driveColorRgb }, itemId);
    } catch (error) {
      Logger.log(`Failed to set folder color for ID ${itemId}. Is the Drive API enabled? Error: ${error.message}`);
    }
  }
}

function getDriveColorFromHex(hexColor) {
  // Limited mapping of Sheets UI colors to available Drive folder colors
  const colorMap = {
    '#cc0000': 'rgb(204, 0, 0)', '#e69138': 'rgb(230, 145, 56)', '#f1c232': 'rgb(241, 194, 50)',
    '#6aa84f': 'rgb(106, 168, 79)', '#4a86e8': 'rgb(74, 134, 232)', '#3c78d8': 'rgb(60, 120, 216)',
    '#8e7cc3': 'rgb(142, 124, 195)', '#cccccc': 'rgb(204, 204, 204)', '#434343': 'rgb(67, 67, 67)'
  };
  return colorMap[hexColor.toLowerCase()] || null;
}

/**
 * ➡️ [SHEET to DRIVE]
 * Automatically updates a Drive item's name when its corresponding cell in the sheet is edited.
 */
function onEdit(e) {
  const range = e.range;
  const sheet = range.getSheet();
  const editedRow = range.getRow();
  const editedCol = range.getColumn();

  // Exit if the edit is not in the name column or if it's the header row
  if (editedCol !== NAME_COLUMN || editedRow < 2) {
    return;
  }

  const newName = range.getValue();
  const urlCell = sheet.getRange(editedRow, URL_COLUMN);
  const itemUrl = urlCell.getValue();
  const typeCell = sheet.getRange(editedRow, TYPE_COLUMN);
  const itemType = typeCell.getValue();

  if (!itemUrl || !newName || (itemType !== 'Folder' && itemType !== 'File')) {
    return;
  }

  const itemId = extractDriveId(itemUrl, editedRow);
  if (!itemId) {
    return;
  }

  try {
    if (itemType === 'Folder') {
      DriveApp.getFolderById(itemId).setName(newName);
      Logger.log(`Renamed folder (ID: ${itemId}) to "${newName}"`);
    } else { // 'File'
      DriveApp.getFileById(itemId).setName(newName);
      Logger.log(`Renamed file (ID: ${itemId}) to "${newName}"`);
    }
  } catch (error) {
    Logger.log(`Failed to rename item in row ${editedRow} (ID: ${itemId}). Error: ${error.message}`);
    // Optional: Alert the user
    // SpreadsheetApp.getUi().alert(`Error updating item in row ${editedRow}: ${error.message}`);
  }
}
