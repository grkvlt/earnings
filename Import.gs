/**
 * Created 06 October 2026
 * Updated 14 October 2026
 * 
 * Copyright 2026 by Andrew Donald Kennedy
 */

/*
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 * 
 *     https://www.apache.org/licenses/LICENSE-2.0
 * 
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

/**
 * Import data from newest CSV file.
 */
function importNewestAirbnbCSV() {
  const started = loadListingData();

  // Get source folder
  const folder = getAirbnbSourceFolder();

  // Latest CSV file
  var latestFile = null;

  // Go through folders to get file
  var files = folder.getFiles();
  var when = 0;
  while (files.hasNext()) {
    var f = files.next();
    if (f.getName().startsWith(CONFIG[CSV_PREFIX]) && f.getName().endsWith(".csv")) {
      if (f.getLastUpdated() > when) {
        latestFile = f;
        when = f.getLastUpdated();
      }
    }
  }
      
  importAirbnbCSV(latestFile);
}

/**
 * Import data from specified CSV file
 */
function importSpecificAirbnbCSV() {
  const started = loadListingData();

  // Get source folder
  const folder = getAirbnbSourceFolder();

  // Prompt for filename
  const response = SpreadsheetApp.getUi().prompt("Enter filename:");
  if (response.getSelectedButton !== Button.OK) {
    return;
  }
  const fileName = response.getResponseText();

  // Go through folders to get file
  var files = folder.getFiles();
  while (files.hasNext()) {
    var f = files.next();
    if (f.getName() == fileName) {
        importAirbnbCSV(latestFile);
    }
  }

  // Error
  SpreadsheetApp.getUi().alert(`Cannot load file ${fileName}`);
}

/**
 * Import CSV file into a Google Sheet.
 */
function importAirbnbCSV(file) {
  const fileName = file.getName();
  try {
    // Creates a new sheet for the CSV file
    const sheet = SpreadsheetApp.getActiveSpreadsheet().insertSheet();

    // Parses CSV file into data array.
    const data = Utilities.parseCsv(file.getBlob().getDataAsString("UTF-8"));

    // Determines the incoming data size.
    const numRows = data.length;
    const numColumns = data[0].length;

    // Appends data into the sheet.
    sheet.getRange(1, 1, numRows, numColumns)
        .setNumberFormat("@")
        .setValues(data);
    
    // Prevent name collissions
    const names = SpreadsheetApp.getActiveSpreadsheet().getSheets().map((s) => s.getName());
    var namePart = file.getName().split(".")[0];
    var sheetName = namePart;
    var version = 1;
    while (names.includes(sheetName)) {
      sheetName = `${namePart} ${++version}`;
    }
    sheet.setName(sheetName);
    
    SpreadsheetApp.getUi().alert(`Imported CSV data from ${fileName}`);
  } catch {
    SpreadsheetApp.getUi().alert(`Failed to import CSV ${fileName}`);
  }
}

/**
 * Get google drive folder for Airbnb files
 */
function getAirbnbSourceFolder() {
  // Gets root folder
  var rootFolder = getGoogleDriveFolder();

  // Iterate through subfolders to find source folder
  var subFolders = rootFolder.getFolders();
  while (subFolders.hasNext()) {
    const folder = subFolders.next();

    // Return the source folder
    if (folder.getName() == CONFIG[CSV_FOLDER]) {
      return folder;
    }
  }
      
  // Error
  SpreadsheetApp.getUi().alert(`Cannot find folder ${CONFIG[CSV_FOLDER]}`);
}

/**
 * Get google drive folder for saving reports
 */
function getAirbnbReportFolder() {
  // Gets root folder
  var rootFolder = getGoogleDriveFolder();

  // Iterate through subfolders to find source folder
  var subFolders = rootFolder.getFolders();
  while (subFolders.hasNext()) {
    const folder = subFolders.next();

    // Return the source folder
    if (folder.getName() == CONFIG[REPORT_FOLDER]) {
      return folder;
    }
  }
      
  // Error
  SpreadsheetApp.getUi().alert(`Cannot find folder ${CONFIG[REPORT_FOLDER]}`);
}

/**
 * Get google drive folder for Airbnb files
 */
function getGoogleDriveFolder() {
  // Gets root folder
  var rootFolder = DriveApp.getRootFolder();

  // Iterate through subfolders to find source folder
  var subFolders = rootFolder.getFolders();
  while (subFolders.hasNext()) {
    const folder = subFolders.next();

    // Return the source folder
    if (folder.getName() == CONFIG[GOOGLE_DRIVE_FOLDER]) {
      return folder;
    }
  }
      
  // Error
  SpreadsheetApp.getUi().alert(`Cannot find folder ${CONFIG[GOOGLE_DRIVE_FOLDER]}`);
}
