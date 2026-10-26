/**
 * Airbnb Earnings CSV Reporting
 * 
 * This script generates reports based on the Airbnb earnings CSV
 * file downloads that replicates most features presnt in the old
 * bookings CSV downloads that have been removed.
 * 
 * The script is part of a Google Sheets document that adds some
 * custom menu items to allow processing and reporting on these
 * downloaded earnings files. Currently it is not possible to
 * completely automate the process without compromising security,
 * due to the way 2FA works,
 * 
 * More detiled instructions and help available in README.md file.
 * 
 * Created 11 September 2026
 * Updated 13 October 2026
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
 * Load the data for each listing from sheet
 */
function loadListingData() {
  // Load listings sheet
  try {
    const started = new Date();
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Listings");
    const data = sheet.getRange(4, 1, sheet.getLastRow() - 4, 3).getValues();

    // Process headers
    const headers = data[0];
    const colListing = headers.indexOf("Listing");
    const colName= headers.indexOf("Name");
    const colFee = headers.indexOf("Fee");

    // Get all listing names
    for (var i = 1; i < data.length; i++) {
      var row = data[i];

      var name = fetchString(row[colName]);
      var listing = fetchString(row[colListing]);
      var fee = fetchFloat(row[colFee]);

      // Save fees
      FEES[name] = fee;

      // Save listing to name map
      NAMES[listing] = name;
      LISTINGS[name] = listing;
    }

    // Set some configuration
    CONFIG[GOOGLE_DRIVE_FOLDER] = fetchString(sheet.getRange(4, 6).getValue());
    CONFIG[CSV_FOLDER] = fetchString(sheet.getRange(5, 6).getValue());
    CONFIG[REPORT_FOLDER] = fetchString(sheet.getRange(6, 6).getValue());
    CONFIG[CSV_PREFIX] = fetchString(sheet.getRange(6, 6).getValue());
    CONFIG[REPORT_PREFIX] = fetchString(sheet.getRange(8, 6).getValue());
    CONFIG[COMMISSION] = fetchInt(sheet.getRange(10, 6).getValue());

    // Return start timestamp
    return started;
  } catch {
    SpreadsheetApp.getUi().alert(`Failed to find listings data`);
  }
}

/**
 * Load the latest download folder contents
 */
function loadLatestDownloads() {
  // Load listings data
  loadListingData();

  try {
    // Get source folder
    const folder = getAirbnbSourceFolder();

    // Go through folders to get newest six
    var files = folder.getFiles();
    var data = [ ];
    while (files.hasNext()) data += files.next();

    var names = data.sort((a, b) => (a.getDateCreated() < b.getDateCreated() ) ? 1 : (a.getDateCreated() > b.getDateCreated() ) ? -1 : 0 )
        .map((f) => f.getName())
       .filter((a) => a.startsWith(CONFIG[CSV_PREFIX]))
       .slice(0, 6);
       
    // Set values on sheet
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Listings");
    for (var i = 0; i < names.length; i++) {
      sheet.getRange(5 + i, 8)
          .setValue(names[i]);
    }
  } catch {
    SpreadsheetApp.getUi().alert(`Failed to find downloaded files`);
  }
}

/**
 * Attach new Airbnb menu items to sheet
 */
function onOpen() {
  // loadListingData();
  // loadLatestDownloads();

  SpreadsheetApp.getUi()
      .createMenu('Airbnb')
      .addItem('Import Newest CSV', 'importNewestAirbnbCSV')
      .addItem('Import Specific CSV', 'importSpecificAirbnbCSV')
      // .addItem('Update CSV List', 'loadLatestDownloads')
      .addItem('Generate Report', 'generateAirbnbReport')
      .addToUi();
}