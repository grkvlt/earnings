/**
 * Created 12 October 2026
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
 * Fixed global constants for configuration
 */

// Column names for the output spreadsheet listing pages
const HEADERS = [
  "Code",        //  1 "
  "Type",        //  2 "
  "Date",        //  3 y/m/d
  "Guest",       //  4 "
  "Status",      //  5 "
  "Start",       //  6 y/m/d
  "End",         //  7 y/m/d
  "Nights",      //  8 n
  "Gross",       //  9 $
  "Service",     // 10 $
  "Cleaning",    // 11 $
  "Linen",       // 12 $
  "Pet",         // 13 $
  "Tourist",     // 14 $
  "Co-Host",     // 15 $
  "Adjust",      // 16 $
  "Payout",      // 17 $
  "Airbnb",      // 18 $ = Payout[16] + Tourist[13]
  "Comm",        // 19 $ = 15% of Payout[16] rounded to .00
  "Change",      // 21 $ = Listings sheet Fee column
  "Income",      // 22 $ = Airbnb[18] - ( Commission[19] + Change[20] )
];
NHEADERS = HEADERS.length;

// Column names for the output spreadsheet summary page
const SUMMARY_HEADERS = [
  "Name",        //  1
  "Listing",     //  2
  "Bookings",    //  3
  "Earnings"     //  4
];
NSUMMARY_HEADERS = SUMMARY_HEADERS.length;

// Listng change fees dictionary
const FEES = { };

// Listng names dictionary and reverse
const NAMES = { };
const LISTINGS = { };

// Listing reports
const SHEETS = [ ];

// Colours
const DARK_PURPLE   = "#801080";
const DARK_BLUE     = "#101080";
const DARK_GREEN    = "#108010";
const LIGHT_PURPLE  = "#f0d0f0";
const LIGHT_BLUE    = "#d0d0f0";
const LIGHT_GREEN   = "#d0f0d0";
const LIGHT_YELLOW  = "#f0f0d0";
const LIGHT_GRAY    = "#f0f0f0";
const MED_GRAY      = "#808080";
const DARK_GRAY     = "#101010";

// Configuration
const CONFIG = { };

// Properties
const GOOGLE_DRIVE_FOLDER = "google.drive.folder";
const CSV_FOLDER = "csv.folder";
const REPORT_FOLDER = "report.folder";
const REPORT_PREFIX = "report.prefix";
const CSV_PREFIX = "csv.prefix";
const COMMISSION = "commission.percent";
const TOURIST_LEVY = "tourist.percent";

// Spreadsheet
var SPREADSHEET;
