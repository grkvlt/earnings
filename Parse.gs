/**
 * Created 06 October 2026
 * Updated 03 December 2026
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
 * Parse and process the Airbnb earnings CSV data
 */
function generateAirbnbReport() {
  // Load listing data
  const started = loadListingData();

  // Load CSV data from current sheet
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getActiveSheet();
  var data = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  if (data.length < 2) {
    SpreadsheetApp.getUi().alert('Empty, import CSV data first.');
    return;
  }
  
  // Get headers
  const headers = data[0];
  const columnIndex = (h) => headers.findIndex((s) => s.localeCompare(h, "en") === 0);

  // look up column numbers
  // const colDate = columnIndex("Date");
  const colType = columnIndex("Type");
  const colCode = columnIndex("Confirmation Code");
  const colBookingDate = columnIndex("Booking date");
  const colBookingStatus = columnIndex("Booking status");
  const colStartDate = columnIndex("Start date");
  const colEndDate = columnIndex("End date");
  const colNights = columnIndex("Nights");
  const colGuest = columnIndex("Guest");
  const colListing = columnIndex("Listing");
  const colAmount = columnIndex("Amount");
  const colServiceFee = columnIndex("Service fee");
  // const colFastPayFee = columnIndex("Fast Pay Fee");
  const colCleaningFee = columnIndex("Cleaning fee");
  const colLinenFee = columnIndex("Linen fee");
  const colPetFee = columnIndex("Pet fee");
  const colGrossEarnings = columnIndex("Gross earnings");
  const colAirbnbRemittedTax = columnIndex("Airbnb remitted tax");

  // Validate that critical columns exist
  if (colCode === -1 || colAmount === -1 || colType === -1) {
    SpreadsheetApp.getUi().alert("Could not find correct columns");
    return;
  }

  const BOOKINGS = { };

  // Process data rows
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var code = fetchString(row[colCode]);
    var type = fetchString(row[colType]);
    var amount = fetchFloat(row[colAmount]);
    
    // Only process lines attached to an actual reservation confirmation code
    if (!code || code === "" || type == "Payout" || type == "Misc Credit") continue;
    
    // Initialise amounts
    if (!BOOKINGS[code]) {
      BOOKINGS[code] = {
        serviceFee:     0.0,
        cleaningFee:    0.0,
        linenFee:       0.0,
        petFee:         0.0,
        passThroughTot: 0.0,
        coHostPayout:   0.0,
        totalPayout:    0.0,
        adjustment:     0.0,
        grossEarnings:  0.0,
      };
    }

    // Record transaction details if relevant
    if ([ "Reservation", "Co-Host payout", "Cancellation Fee" ].includes(type)) {
      BOOKINGS[code].code           = code;
      BOOKINGS[code].date           = fetchDate(row[colBookingDate]);
      BOOKINGS[code].start          = fetchDate(row[colStartDate]);
      BOOKINGS[code].end            = fetchDate(row[colEndDate]);
      BOOKINGS[code].nights         = fetchInt(row[colNights]);
      BOOKINGS[code].listing        = fetchString(row[colListing]);
      BOOKINGS[code].guest          = fetchString(row[colGuest]);
      BOOKINGS[code].status         = fetchString(row[colBookingStatus]);
    }

    // Handle different transaction types
    if (type == "Reservation") {
      BOOKINGS[code].type = "Reservation";
      BOOKINGS[code].totalPayout    = amount;
      BOOKINGS[code].grossEarnings += fetchFloat(row[colGrossEarnings]);
      BOOKINGS[code].serviceFee    += fetchFloat(row[colServiceFee]);
      BOOKINGS[code].cleaningFee   += fetchFloat(row[colCleaningFee]);
      BOOKINGS[code].linenFee      += fetchFloat(row[colLinenFee]);
      BOOKINGS[code].petFee        += fetchFloat(row[colPetFee]);
    } else if (type == "Pass Through Tot") {
      BOOKINGS[code].passThroughTot = amount;
    } else if (type == "Co-Host payout") {
      if (amount < 0) {
        BOOKINGS[code].coHostPayout   = -amount;
      } else {
        BOOKINGS[code].type = "Co-Host";
        BOOKINGS[code].coHostPayout   = amount;
        BOOKINGS[code].totalPayout    = amount;
        BOOKINGS[code].passThroughTot = fetchFloat(row[colAirbnbRemittedTax]);
      }
    } else if (type == "Resolution Adjustment") {
      BOOKINGS[code].adjustment    += amount;
      BOOKINGS[code].grossEarnings += fetchFloat(row[colGrossEarnings]);
    // } else if (type == "Adjustment") {
    //   BOOKINGS[code].adjustment    += amount;
    //   BOOKINGS[code].grossEarnings += amount;
    //   BOOKINGS[code].serviceFee    += fetchFloat(row[colServiceFee]);
    //   BOOKINGS[code].cleaningFee   += fetchFloat(row[colCleaningFee]);
    //   BOOKINGS[code].linenFee      += fetchFloat(row[colLinenFee]);
    //   BOOKINGS[code].petFee        += fetchFloat(row[colPetFee]);
    } else if (type == "Cancellation Fee" || type == "Cancellation Fee Refund") {
      BOOKINGS[code].type = "Cancellation";
      BOOKINGS[code].adjustment    += amount;
      BOOKINGS[code].grossEarnings += amount;
    }
  }
  
  // Output rows
  const OUTPUT = [];
  for (var code in BOOKINGS) {
    var b = BOOKINGS[code];
    if (!b.type || b.type == "") continue;
    OUTPUT.push(b);
  }
  
  // Save output data if available
  if (OUTPUT.length > 0) {
    // Create new spreadsheet
    const inputSheetName = sheet.getSheetName();
    const timestamp = Utilities.formatDate(started, spreadsheet.getSpreadsheetTimeZone(), "yyyy-MM-dd HH:mm:ss");
    const prefix = CONFIG[REPORT_PREFIX];
    const bookingsSheetName = `${prefix} ${inputSheetName} ${timestamp}`;
    const bookingsSheet = SpreadsheetApp.create(bookingsSheetName);
    
    // Put in reports folder
    DriveApp.getFileById(bookingsSheet.getId())
        .moveTo(getAirbnbReportFolder());
  
    // Make the summary sheet for the report
    const summarySheet = getSummarySheet(bookingsSheet);
  
    // Copy source data and format nicely
    const sourceSheet = sheet.copyTo(bookingsSheet);
    sourceSheet.setName(inputSheetName)
        .setTabColor(LIGHT_GRAY);
    sourceSheet.getDataRange()
        .setFontFamily("Calibri")
        .setFontSize(8);
    sourceSheet.autoResizeColumns(1, sourceSheet.getDataRange().getLastColumn());
    sourceSheet.autoResizeRows(1, sourceSheet.getDataRange().getLastRow());
    var rowHeight = sourceSheet.getRowHeight(1);
    sourceSheet.setRowHeightsForced(1, sourceSheet.getDataRange().getLastRow(), Math.round(rowHeight * 0.75));
    
    // Sort the data by start date
    OUTPUT.sort((a, b) => (a.start < b.start) ? -1 : (a.start > b.start) ? 1 : 0 );

    // Iterate through data rows
    var interval = Math.round(OUTPUT.length / 20.0);
    for (var i = 0; i < OUTPUT.length; i++) {
      const b = OUTPUT[i];

      // Log progress
      if (i % interval == 0) {
        var percent = 5 * Math.round(20.0 * (i / OUTPUT.length));
        var message = `Processing ${OUTPUT.length} earnings transactions (${percent}% complete)`;
        SpreadsheetApp.getActiveSpreadsheet()
            .toast(message, "Running", 10);
        Logger.log(message);
      }
    
      // Get correct sheet for listing
      var listing = b.listing;
      if (! (listing in NAMES)) {
        NAMES[listing] = listing;
        LISTINGS[listing] = listing;
        FEES[listing] = 0.0;
      }
      var name = NAMES[listing];
      if (! SHEETS.includes(name)) {
        SHEETS.push(name);
      }
      var listingSheet = getListingSheet(bookingsSheet, name);

      // Append data
      listingSheet.appendRow([
        b.code,
        b.type,
        b.date,
        b.guest,
        b.status,
        b.start,
        b.end,
        b.nights,
        b.grossEarnings,
        b.serviceFee,
        b.cleaningFee,
        b.linenFee,
        b.petFee,
        b.passThroughTot,
        b.coHostPayout,
        b.adjustment,
        b.totalPayout
      ]);
    }

    // Go through all listings reports
    for (var n = 0; n < SHEETS.length; n++) {
      var name = SHEETS[n];
      var listing = LISTINGS[name];
      var listingSheet = bookingsSheet.getSheetByName(name);

      // Log progress
      var message = `Creating report sheet for listing '${name}' (${n + 1} of ${SHEETS.length})`;
      SpreadsheetApp.getActiveSpreadsheet()
          .toast(message, "Running", 15);
      Logger.log(message);

      // Format column cells in listing sheet
      var height = listingSheet.getDataRange().getHeight();
      listingSheet.getRange(3, 3, height, 1).setNumberFormat("yyyy-mm-dd");
      listingSheet.getRange(3, 6, height, 1).setNumberFormat("yyyy-mm-dd");
      listingSheet.getRange(3, 7, height, 1).setNumberFormat("yyyy-mm-dd");
      listingSheet.getRange(3, 9, height, 14).setNumberFormat("#,##0.00");

      // Calculate total earnings for listing
      var earningsTotal = 0.0;
      for (var r = 3; r <= height; r++) {
        // Get reservation payout data for row
        var isReservation = (listingSheet.getRange(r, 2).getValue() == "Reservation");
        var rowPayout = listingSheet.getRange(r, 17).getValue();
        var rowTourist = listingSheet.getRange(r, 14).getValue();
        
        // Make calculations based on row type
        var rowAirbnb = rowPayout + (isReservation ? rowTourist : 0.0);
        var rowCommission = 0.0;
        if (isReservation) {
          var percentage = CONFIG[COMMISSION];
          rowCommission += Math.round(rowPayout * percentage) / 100.0;
        }
        var rowChangeFee = FEES[name];
        var rowIncome = rowAirbnb - (rowCommission + rowChangeFee);

        // Determine values to add to sheet
        var rowData = [ rowAirbnb, rowCommission, rowChangeFee, rowIncome ];
        earningsTotal += rowPayout;

        // Add formatted total
        listingSheet.getRange(r, 18, 1, 4)
            .setValues([ rowData ])
            .setFontWeight("bold")
            .setBackground(LIGHT_BLUE);

        // Format monetary values
        listingSheet.getRange(r, 9, 1, 9)
            .setBackground(LIGHT_YELLOW);
        listingSheet.getRange(r, 9)
            .setFontWeight("bold");
      }

      // Add running totals for months to listing
      var startRow = 3;
      var currentRow = startRow;
      var startMonth = listingSheet.getRange(startRow, 6).getValue().getMonth();

      while (listingSheet.getRange(++currentRow, 6).getValue() !== "") {
        // Check if month has changed
        var currentMonth = listingSheet.getRange(currentRow, 7).getValue().getMonth();

        // Add rows if month has ended
        if (currentMonth != startMonth) {
          // New row for subtotals
          listingSheet.insertRows(currentRow);

          // Calculate column totals
          for (var currentColumn = 9; currentColumn <= NHEADERS; currentColumn++) {
            calculateSubtotal(listingSheet, currentColumn, startRow, currentRow);
          }

          // Format new row
          listingSheet.getRange(currentRow, 1, 1, NHEADERS)
              .setFontWeight("bold")
              .setBackground(LIGHT_GREEN);
          listingSheet.getRange(currentRow, 8)
              .setValue("Subtotal")
              .setBackground(DARK_GREEN)
              .setFontColor("white");
          
          // Update row details
          currentRow++;
          startRow = currentRow;
          startMonth = currentMonth;
        }
      }

      // Add final running total
      for (var currentColumn = 9; currentColumn <= NHEADERS; currentColumn++) {
        calculateSubtotal(listingSheet, currentColumn, startRow, currentRow);
      }

      // Format new row
      listingSheet.getRange(currentRow, 1, 1, NHEADERS)
          .setFontWeight("bold")
          .setBackground(LIGHT_GREEN);
      listingSheet.getRange(currentRow, 8)
          .setValue("Subtotal")
          .setBackground(DARK_GREEN)
          .setFontColor("white");

      // Add actual total
      var lastRow = currentRow + 1;
      listingSheet.getRange(lastRow, 9).setValue("Total");
      for (var currentColumn = 9; currentColumn <= NHEADERS; currentColumn++) {
        var columnTotal = calculateSubtotal(listingSheet, currentColumn, 3, lastRow);
        listingSheet.getRange(lastRow, currentColumn).setValue(columnTotal / 2.0);
      }

      // Format new row
      listingSheet.getRange(lastRow, 1, 1, NHEADERS)
          .setFontWeight("bold")
          .setBackground(LIGHT_BLUE);
      listingSheet.getRange(lastRow, 8)
          .setValue("Total")
          .setBackground(DARK_BLUE)
          .setFontColor("white");

      // Update sheet formatting
      listingSheet.getDataRange()
          .setFontFamily("Calibri")
          .setFontSize(10);
      listingSheet.autoResizeColumns(1, HEADERS.length);
      listingSheet.getRange(1, 1)
          .setValue(listing)
          .setFontSize(16);
      listingSheet.getRange(2, 1, currentRow, 7)
          .setHorizontalAlignment("left");
      listingSheet.getRange(2, 8, currentRow, 15)
          .setHorizontalAlignment("right");

      // Add groups for collapsng columns
      listingSheet.getRange(1, 10, lastRow, 4).shiftColumnGroupDepth(1);
      listingSheet.getRange(1, 10, lastRow, 8).shiftColumnGroupDepth(1);

      // Add data for this listing to summary sheet
      summarySheet.appendRow([ name, listing, height - 2, earningsTotal ]);    
    }

    // Get first listing sheet to use as source for formatting
    var firstSheet = bookingsSheet.getSheetByName(SHEETS[0]);

    // Log progress
    var message = `Generating summary report for ${SHEETS.length} listings`;
    SpreadsheetApp.getActiveSpreadsheet()
        .toast(message, "Running", 15);
    Logger.log(message);

    // Go through all listings again to copy format
    for (var n = 0; n < SHEETS.length; n++) {
      var listingSheet = bookingsSheet.getSheetByName(SHEETS[n]);
        
      // Set all sheets to have identical column widths to first
      for (var c = 1; c <= 9; c++) {
        var columnWidth = firstSheet.getColumnWidth(c);

        // Except columns 2, 4 and 5 which uses maximum
        if (c == 2 || c == 4 || c == 5) {
          for (var m = 1; m < SHEETS.length; m++) {
            var otherSheet = bookingsSheet.getSheetByName(SHEETS[m]);
            var otherWidth = otherSheet.getColumnWidth(c);
            if (otherWidth > columnWidth) columnWidth = otherWidth;
          }
        }
        listingSheet.setColumnWidth(c, columnWidth);
      }

      // All other columns identical to maximum column nine
      var grossWidth = firstSheet.getColumnWidth(9);
      for (var m = 1; m < SHEETS.length; m++) {
        var otherSheet = bookingsSheet.getSheetByName(SHEETS[m]);
        var otherWidth = otherSheet.getColumnWidth(9);
        if (otherWidth > grossWidth) grossWidth = otherWidth;
      }
      listingSheet.setColumnWidths(9, 13, grossWidth);
    }

    // Format column cells in summary sheet
    var summaryHeight = summarySheet.getDataRange().getHeight();
    summarySheet.getRange(3, 4, summaryHeight, 1).setNumberFormat("#,##0.00");

    // Calculate totals for summary
    var bookingsTotal = summarySheet.getRange(3, 3, summaryHeight - 2, 1)
        .getValues()
        .flat()
        .reduce((a, b) => a + b, 0)
    var earningsSummaryTotal = summarySheet.getRange(3, 4, summaryHeight - 2, 1)
        .getValues()
        .flat()
        .reduce((a, b) => a + b, 0.0);

    // Append totals and apply formatting
    summarySheet.appendRow([ "", "Total", bookingsTotal, earningsSummaryTotal ]);
    summarySheet.getRange(summaryHeight + 1, 1, 1, 4)
        .setFontWeight("bold")
        .setBackground(LIGHT_PURPLE);
    summarySheet.getRange(summaryHeight + 1, 2)
        .setFontColor("white")
        .setBackground(DARK_PURPLE)
        .setHorizontalAlignment("right");

    // Formatting
    summarySheet.getDataRange()
        .setFontFamily("Calibri")
        .setFontSize(10);
    summarySheet.autoResizeColumns(1, SUMMARY_HEADERS.length);
    summarySheet.getRange(1, 1)
        .setFontSize(15);
    
    // Created message
    const finished = new Date();
    const duration = Math.round((finished - started) / 100.0) / 10.0;
    const created = `Created at ${timestamp} in ${duration}s from ${inputSheetName}`;
    Logger.log(created);
   
    // Formatted message on summary sheet
    summarySheet.getRange(summaryHeight + 3, 1)
        .setValue(created);
    summarySheet.getRange(summaryHeight + 3, 1, 1, 4)
        .setFontStyle("italic")
        .setFontColor(MED_GRAY);
    
    // Make sure summary is first
    bookingsSheet.setActiveSheet(summarySheet);
    bookingsSheet.moveActiveSheet(0);

    SpreadsheetApp.getUi().alert(`Created ${bookingsSheetName}`);
  } else {
    SpreadsheetApp.getUi().alert('No transactions found?');
  }
}

function calculateSubtotal(listingSheet, currentColumn, startRow, currentRow) {
  const columnTotal = listingSheet.getRange(startRow, currentColumn, currentRow - startRow, 1)
      .getValues()
      .flat()
      .reduce((a, b) => a + b, 0.0);
  listingSheet.getRange(currentRow, currentColumn).setValue(columnTotal);
  return columnTotal;
}

function fetchDate(data) {
  if (data) {
    return Utilities.parseDate(data.toString(), Session.getScriptTimeZone(), "MM/dd/yyyy");
  } else {
    return "";
  }
}

function fetchString(data) {
  if (data) {
    return data.toString().trim();
  } else {
    return "";
  }
}

function fetchFloat(data) {
  if (data) {
    try {
      var number = parseFloat(data.toString());
      return Math.round(number * 100.0) / 100.0;
    } catch {
      return 0.0;
    }
  } else {
    return 0.0;
  }
}

function fetchInt(data) {
  if (data) {
    return Math.round(parseInt(data.toString()));
  } else {
    return 0;
  }
}

/**
 * Create summary sheet
 */
function getSummarySheet(bookingsSheet) {
  var summarySheet = bookingsSheet.getActiveSheet();
  summarySheet.setName("Summary")
        .setTabColor(LIGHT_PURPLE);

  summarySheet.appendRow([ "Earnings Summary" ]);
  summarySheet.appendRow(SUMMARY_HEADERS);

  // Format headers
  summarySheet.getRange(2, 1, 1, SUMMARY_HEADERS.length)
      .setFontWeight("bold")
      .setBackground(DARK_PURPLE)
      .setFontColor("white");
  summarySheet.getRange(2, 3, 2, 2)
      .setHorizontalAlignment("right");

  return summarySheet;
}

/**
 * Get or create sheet for an individual listing
 */
function getListingSheet(bookingsSheet, name) {
  var listingSheet = bookingsSheet.getSheetByName(name);

  if (listingSheet === null) {
    listingSheet = bookingsSheet.insertSheet(1);
    listingSheet.setName(name)
        .setTabColor(LIGHT_BLUE);

    // Output headers
    listingSheet.appendRow([ name ]); // Temporary
    listingSheet.appendRow(HEADERS);

    // Format headers
    listingSheet.getRange(2, 1, 1, HEADERS.length)
        .setFontWeight("bold")
        .setBackground(DARK_BLUE)
        .setFontColor("white");
  }

  return listingSheet;
}
