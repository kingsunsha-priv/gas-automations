var structedTournaments = [];

// 1. Optimized Month Lookup Map
const MONTH_MAP = {
  "januari": "01", "januar": "01",
  "februari": "02", "februar": "02",
  "mars": "03", "marts": "03",
  "april": "04",
  "maj": "05",
  "juni": "06",
  "juli": "07",
  "augusti": "08", "august": "08",
  "september": "09",
  "oktober": "10",
  "november": "11",
  "december": "12"
};

function readTournaments() {
  structedTournaments = [];
  var data = App.tournamentsSheet.getDataRange().getValues();
  for (var r = 3; r < data.length; r++) {
    var tournament = {
      Year: data[r][0],
      Month: data[r][1],
      Week: data[r][2],
      FromDate: data[r][3],
      ToDate: data[r][4] || data[r][3], // Simplified fallback
      Deadline: data[r][5],
      Country: data[r][6],
      Name: data[r][7],
      Area: data[r][8],
      Hall: data[r][9],
      Organizer: data[r][10],
      ClassList: data[r][11]
    };
    structedTournaments.push(tournament);
  }
}

function findTournament(tournamentName, yearWeek) {
  if (structedTournaments.length === 0) {
    readTournaments();
  }

  for (var idx = 0; idx < structedTournaments.length; idx++) {
    var tournament = structedTournaments[idx];
    var formattedWeek = tournament.Year + "W" + tournament.Week.toString().padStart(2, "0");
    if (tournament.Name === tournamentName && yearWeek === formattedWeek) {
      return tournament;
    }
  }
  return null;
}

function parseYearMonth(input) {
  if (typeof input === "string") {
    input = input.trim();
    var len = input.length;
    var year = input.substring(len - 4);
    var monthStr = input.substring(0, len - 5).toLowerCase();
    
    // Fast O(1) dictionary lookup
    var month = MONTH_MAP[monthStr] || "01"; 
    return { Year: year, Month: month };
  } else if (typeof input === "object") {
    return { Year: input.getFullYear(), Month: input.getMonth() + 1 };
  }
}

function splitDates(yearMonth, input) {
  if (typeof input === "string") {
    // Normalize hyphen variants
    var dates = input.replace("‑", "-").split("-");
    
    if (dates.length > 1) {
      dates[0] = dates[0].replace(".", "");
      var fromDate = yearMonth.Year + "-" + yearMonth.Month + "-" + dates[0];
      dates[1] = dates[1].replace(".", "");
      
      if (Number(dates[0]) > Number(dates[1])) {
        // bump up month or year
        if (yearMonth.Month == 12) {
          yearMonth.Year++;
          yearMonth.Month = 1;
        } else {
          yearMonth.Month++;
        }
      }
      return {
        From: fromDate,
        To: yearMonth.Year + "-" + yearMonth.Month + "-" + dates[1]
      };
    } else {
      var singleDate = dates[0].replace(".", "");
      return {
        From: yearMonth.Year + "-" + yearMonth.Month + "-" + singleDate,
        To: yearMonth.Year + "-" + yearMonth.Month + "-" + singleDate
      };
    }
  } else if (typeof input === "object") {
    return { From: input.getMonth() + 1, To: input.getDate() };
  }
}

function getCellValue(cell) {
  var subTables = cell.getChildren("table", App.htmlns);
  if (subTables.length === 0) {
    return cell.getValue();
  } else {
    var val = "";
    var subRows = subTables[0].getChildren("tr", App.htmlns);
    for (var sr in subRows) {
      var subCells = subRows[sr].getChildren("td", App.htmlns);
      if (sr > 0) {
        // Note: Assumes subCells and sc are handled correctly in your broader logic
        val += getCellValue(subCells[0]) + "\n"; 
      }
      for (var sc in subCells) {
        val += getCellValue(subCells[sc]) + "\t";
      }
    }
    return val;
  }
}

function iterateDKTable($) {
  var tournaments = [];
  var yearMonth;
  var rows = $("table > tbody").find("tr");
  
  for (var r = 0; r < rows.length; r++) {
    var current_row = rows[r];
    var classValue = $(current_row).attr("class");
    var cells = $(current_row).find("td");
    
    if (classValue === "grouphdr") {
      yearMonth = parseYearMonth($(cells[0]).text());
    } else if (classValue && classValue.includes("row")) {
      var week = $(cells[0]).text();
      var dates = splitDates(yearMonth, $(cells[1]).text());
      var registrationDeadline = $(cells[2]).text() + "-" + yearMonth.Year;
      var title = "DK - " + $(cells[3]).text();
      
      var classList = [];
      for (var d = 4; d < cells.length - 1; d++) {
        if ($(cells[d]).attr("class") === "classnames") {
          classList.push($(cells[d]).text());
        }
      }

      var a = $(cells[cells.length - 1]).children("a");
      var link = "https://badmintonplayer.dk" + $(a[0]).attr("href");

      tournaments.push([
        yearMonth.Year, yearMonth.Month, week, dates.From, dates.To, 
        registrationDeadline, "DK", title, "", "", "", classList.join("\n"), link
      ]);
    }
  }
  return tournaments;
}

function GetDKCallbackContext() {
  var url = "https://badmintonplayer.dk/DBF/Turnering/SaesonPlan/";
  var response = UrlFetchApp.fetch(url, {}).getContentText();
  var searchKey = "var SR_CallbackContext = '";
  var pos = response.indexOf(searchKey);

  if (pos < 0) throw new Error("Cannot find CallbackContext");

  response = response.substring(pos + searchKey.length);
  return response.substring(0, response.indexOf("'"));
}

function getSeasonPlanFromDK2() {
  var tournaments = [];

  for (var season in App.seasons) {
    var formData = {
      "callbackcontextkey": GetDKCallbackContext(),
      "seasonid": App.seasons[season],
      "regionids": null,
      "agegroupids": ["6", "6"],
      "classids": ["1", "2"],
      "strfrom": "", "strto": "", "strweekno": "", "strweekno2": "",
      "georegionids": null, "clubid": "", "disciplines": null, "playerid": "",
      "birthdate": null, "age": null, "points": null, "gender": "",
      "publicseasonplan": true, "showleague": true, "selectclientfunction": null, "page": 0
    };

    var options = {
      "method": 'post',
      "contentType": "application/json",
      "headers": { "content-type": "application/json;charset=UTF-8" },
      "payload": JSON.stringify(formData),
      "muteHttpExceptions": true
    };

    var response = UrlFetchApp.fetch(App.event_url_dk, options);
    if (response.getResponseCode() !== 200) {
      Logger.log(response.getContentText());
      throw new Error("Failed to fetch from BadmintonPlayer.dk");
    }

    var htmlString = decodeURIComponent(JSON.parse(response.getContentText()).d.html);
    var $ = Cheerio.load(htmlString);
    tournaments = tournaments.concat(iterateDKTable($));
  }
  Logger.log("Get season plan from Denmark. Total: " + tournaments.length);
  return tournaments;
}

function iterateSETable($) {
  var data = [];
  var rows = $("table > tbody").find("tr");
  
  for (var i = 0; i < rows.length; i++) {
    var row = [];
    var cells = $(rows[i]).find("td");
    
    for (var j = 0; j < cells.length; j++) {
      var a = $(cells[j]).children("a");
      row.push(a.length === 0 ? $(cells[j]).text().replace("\n", "").trim() : a.attr("title").replace("\n", "").trim());
    }
    if (row.length > 0) data.push(row);
  }
  return data;
}

function getTournamentCalendarFromSE() {
  var tournaments = [];
  var contentText = UrlFetchApp.fetch(App.event_url_se, {}).getContentText("ISO-8859-1");
  var $ = Cheerio.load(contentText);
  var rows = iterateSETable($);
  var yearMonth;

  for (var r in rows) {
    if (rows[r].length === 1) {
      yearMonth = parseYearMonth(rows[r][0]);
    } else {
      var dates = splitDates(yearMonth, rows[r][1]);
      tournaments.push([
        yearMonth.Year, yearMonth.Month, rows[r][0], dates.From, dates.To, "", 
        "SE", 'SE - ' + rows[r][2], rows[r][3], rows[r][4], rows[r][5], 
        "Junior: " + rows[r][6] + "\tSenior: " + rows[r][7] + "\tClasses: " + rows[r][8], ""
      ]);
    }
  }
  Logger.log("Get calendar from Sweden. Total: " + tournaments.length);
  return tournaments;
}

function getOtherActivities() {
  var data = App.otherActivitiesSheet.getDataRange().getValues();
  // Simply slice the array directly rather than double-looping cell by cell
  var tournaments = data.slice(2);
  Logger.log("Get Other Activities. Total: " + tournaments.length);
  return tournaments;
}

// Placeholder for the BWF scraper mentioned in the prompt
function getTournamentsFromBWF() {
  var tournaments = [];
  // Insert BWF UrlFetchApp and HTML/JSON parsing logic here
  Logger.log("Get calendar from BWF. Total: " + tournaments.length);
  return tournaments;
}

function setValidation(outputRange) {
  var data = outputRange.getValues();
  var ranges = new Map();
  var startRow = -1;
  var currentYear = 0;
  var currentWeek = 0;

  // Build the Map for week ranges
  for (var r = 0; r < data.length; r++) {
    var dbRow = r + 4; // Assuming outputRange starts at row 4 based on refreshTournaments
    if (currentYear !== data[r][0] || currentWeek !== data[r][2]) {
      if (startRow > 0) {
        var wk = currentYear + "W" + currentWeek.toString().padStart(2, "0");
        ranges.set(wk, "Tournaments!H" + startRow + ":H" + (dbRow - 1));
      }
      startRow = dbRow;
      currentYear = data[r][0];
      currentWeek = data[r][2];
    }
  }
  // Catch the final segment
  if (startRow > 0) {
    var finalWk = currentYear + "W" + currentWeek.toString().padStart(2, "0");
    ranges.set(finalWk, "Tournaments!H" + startRow + ":H" + (data.length + 3));
  }

  // Batch Data Validation (Massive Performance Gain)
  var ts = App.scheduleSheet.getDataRange().getValues();
  var rulesD = [];
  var rulesE = [];

  for (var r = 3; r < ts.length; r++) {
    var week = ts[r][1];
    if (ranges.has(week)) {
      var range = App.tournamentsSheet.getRange(ranges.get(week));
      var rule = SpreadsheetApp.newDataValidation().requireValueInRange(range, true).build();
      rulesD.push([rule]);
      rulesE.push([rule]);
    } else {
      rulesD.push([null]);
      rulesE.push([null]);
    }
  }

  // Apply all rules to the entire columns at once instead of in a loop
  if (rulesD.length > 0) {
    App.scheduleSheet.getRange(4, 4, rulesD.length, 1).setDataValidations(rulesD); // Column D
    App.scheduleSheet.getRange(4, 5, rulesE.length, 1).setDataValidations(rulesE); // Column E
  }
}

function refreshTournaments() {
  // Aggregate tournaments
  var tournaments = getTournamentCalendarFromSE()
    .concat(getSeasonPlanFromDK2())
    .concat(getOtherActivities())
    .concat(getTournamentsFromBWF()); // Added the BWF pipeline

  if (tournaments.length === 0) return;

  var outputRange = App.tournamentsSheet.getRange(4, 1, tournaments.length, tournaments[0].length);
  
  // Clear the existing data to prevent lingering old rows if the new dataset is smaller
  App.tournamentsSheet.getRange(4, 1, App.tournamentsSheet.getLastRow(), tournaments[0].length).clearContent();
  
  // Write and sort
  outputRange.setValues(tournaments);
  outputRange.sort([1, 3]);

  // Pass the already written range directly into setValidation to save a read
  setValidation(outputRange);

  structedTournaments = [];
}