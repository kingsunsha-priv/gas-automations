var structedTournaments = [];

function readTournaments() {
  structedTournaments = [];
  var data = App.tournamentsSheet.getDataRange().getValues();
  for (var r = 3; r < data.length; r++) {
    var tournament = {
      Year: data[r][0],
      Month: data[r][1],
      Week: data[r][2],
      FromDate: data[r][3],
      ToDate: data[r][4],
      Deadline: data[r][5],
      Country: data[r][6],
      Name: data[r][7],
      Area: data[r][8],
      Hall: data[r][9],
      Organizer: data[r][10],
      ClassList: data[r][11]
    };

    if (tournament.ToDate == null) {
      tournament.ToDate = tournament.FromDate;
    }
    structedTournaments.push(tournament);
  }
}

function findTournament(tournamentName, yearWeek) {
  if (structedTournaments.length == 0) {
    readTournaments();
  }

  for (var idx = 0; idx < structedTournaments.length; idx++) {
    var tournament = structedTournaments[idx];
    if (tournament.Name == tournamentName && yearWeek == tournament.Year + "W" +  tournament.Week.toString().padStart(2,"0")) {
      return tournament;
    }
  }
}

function parseYearMonth(input) {
  var type = typeof (input);
  if (type == "string") {
    input = input.trim();
    var len = input.length;
    var year = input.substring(len - 4);
    var month = input.substring(0, len - 5).toLowerCase();
    switch (month) {
      case "januari":
      case "januar":
        month = "01";
        break;
      case "februari":
      case "februar":
        month = "02";
        break;
      case "mars":
      case "marts":
        month = "03";
        break;
      case "april":
        month = "04";
        break;
      case "maj":
        month = "05";
        break;
      case "juni":
        month = "06";
        break;
      case "juli":
        month = "07";
        break;
      case "augusti":
      case "august":
        month = "08";
        break;
      case "september":
        month = "09";
        break;
      case "oktober":
        month = "10";
        break;
      case "november":
        month = "11";
        break;
      case "december":
        month = "12";
        break;
    }
    return { Year: year, Month: month };
  } else if (type == "object") {
    return { Year: input.getFullYear(), Month: input.getMonth() + 1 };
  }
}

function splitDates(yearMonth, input) {
  var type = typeof (input);
  if (type == "string") {
    var dates;
    if (input.indexOf("‑") >= 0) {
      dates = input.split("‑");
    } else {
      dates = input.split("-");
    }
    if (dates.length > 1) {
      dates[0] = dates[0].replace(".", "");
      var fromDate = yearMonth.Year + "-" + yearMonth.Month + "-" + dates[0];

      dates[1] = dates[1].replace(".", "");
      if (Number(dates[0]) > Number(dates[1])) {
        // bump up month or even year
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
      return {
        From: yearMonth.Year + "-" + yearMonth.Month + "-" + dates[0].replace(".", ""),
        To: yearMonth.Year + "-" + yearMonth.Month + "-" + dates[0].replace(".", "")
      };
    }
  } else if (type == "object") {
    return { From: input.getMonth() + 1, To: input.getDate() };
  }
}

// retrieve html table cell value
function getCellValue(cell) {
  var subTables = cell.getChildren("table", App.htmlns);
  if (subTables.length == 0) {
    return cell.getValue();
  } else {
    var val = "";
    var subRows = subTables[0].getChildren("tr", App.htmlns);
    for (var sr in subRows) {
      if (sr > 0) {
        val += getCellValue(subCells[sc]) + "\n";
      }

      var subCells = subRows[sr].getChildren("td", App.htmlns);
      for (var sc in subCells) {
        val += getCellValue(subCells[sc]) + "\t";
      }
    }

    return val;
  }
}


function iterateDKTable($) {
  var tournaments = [];

  // https://github.com/cheeriojs/cheerio/issues/456

  /*
    <tr class='grouphdr'>
        <td colspan='5'>august 2023</td>
    </tr>
    <tr class='tablehdr'>
        <td class='week'>Uge</td>
        <td class='date'>Dato</td>
        <td class='date'>Tilmeldingsfrist</td>
        <td class='title'>Arrang&#248;r</td>
        <td class='classlist'>R&#230;kker</td>
        <td class='links'></td>
    </tr>
    <tr class='row'>
        <td class='week'>33</td>
        <td class='date'>19.&#8209;20.</td>
        <td class='date'>03-08</td>
        <td class='title'>Greve</td>
        <td class='classlist'>
            <table class='classtable'>
                <tr>
                    <td style='vertical-align:top;' class='classdate'>lø 19&#8209;sø 20</td>
                    <td>&nbsp;</td>
                    <td class='classnames'>U15&nbsp;M</td>
                </tr>
                <tr>
                    <td style='vertical-align:top;' class='classdate'>lø 19&#8209;sø 20</td>
                    <td>&nbsp;</td>
                    <td class='classnames'>U17&nbsp;M</td>
                </tr>
                <tr>
                    <td style='vertical-align:top;' class='classdate'>lø 19&#8209;sø 20</td>
                    <td>&nbsp;</td>
                    <td class='classnames'>U19&nbsp;M</td>
                </tr>
            </table>
        </td>
        <td class='links'><a target='_blank' href='/DBF/Turnering/VisInvitation/#102364,'>Invitation</a><a
                href='/DBF/Turnering/TilmeldTurnering/#102364'>Tilmeld</a></td>
    </tr>
  */

  var yearMonth;
  
  var rows = $("table > tbody").find("tr");
  for (var r = 0; r < rows.length; r++) {
    var current_row = rows[r];
    var classValue =$(current_row).attr("class");
    var cells = $(current_row).find("td");
    if (classValue == "grouphdr") {
        // contains month-year
        yearMonth = parseYearMonth($(cells[0]).text());
    } else if (classValue == "row" || classValue == "row alt" || classValue == "row highlight" || classValue == "row highlightalt") {
      /* cells
          0: Week
          1: Date
          2: Registration Freeze Date
          3: Title
          4: - second last: classes
          last: link
       */
        var week = $(cells[0]).text();
        var dates = splitDates(yearMonth, $(cells[1]).text());
        var registrationDeadline = $(cells[2]).text() + "-" + yearMonth.Year;
        var title = "DK - " + $(cells[3]).text();
        
        var classList = "";
        for (var d = 4; d < cells.length - 1; d++) {
          var tdClass = $(cells[d]).attr("class");
          if (tdClass == "classnames") {
            if (classList != "") {
              classList = classList + "\n";
            }
            classList = classList + $(cells[d]).text();
          }
        }

        var linkCell = cells[cells.length-1];
        var a = $(linkCell).children("a");
        var link = "https://badmintonplayer.dk" + $(a[0]).attr("href");

        var tournament = [yearMonth.Year, yearMonth.Month, week,
        dates.From, dates.To, registrationDeadline, "DK", title, "", "", "", classList, link];
        tournaments.push(tournament);
    }
  }

  return tournaments;
}

function GetDKCallbackContext() {
  // var SR_CallbackContext = 'C5F5407AA4A0541258E127B757CA5244C7B325C50F4A3967157C01D5D5C9286A1990C21EA2397479E41B2032ADF9E8D9';
  var url = "https://badmintonplayer.dk/DBF/Turnering/SaesonPlan/";
  var options = {};
  var response = UrlFetchApp.fetch(url, options).getContentText();

  var searchKey = "var SR_CallbackContext = '";
  var pos = response.search(searchKey);

  if (pos <0 ) {
    throw new Error("Cannot find CallbackContext");
  }

  response = response.substring(pos + searchKey.length);
  pos = response.search("'");
  var context = response.substring(0, pos);
  return context;
}

function getSeasonPlanFromDK2() {
  var tournaments = [];

  for (var season in App.seasons) {
    // https://developers.google.com/apps-script/reference/url-fetch/url-fetch-app
    
    var formData = {
      "callbackcontextkey": GetDKCallbackContext(),
      "seasonid": App.seasons[season],
      "regionids": null,
      "agegroupids": ["6", "6"],
      "classids": ["1", "2"],
      "strfrom": "",
      "strto": "",
      "strweekno": "",
      "strweekno2": "",
      "georegionids": null,
      "clubid": "",
      "disciplines": null,
      "playerid": "",
      "birthdate": null,
      "age": null,
      "points": null,
      "gender": "",
      "publicseasonplan": true,
      "showleague": true,
      "selectclientfunction": null,
      "page": 0
    }

    var payload = JSON.stringify (formData);
    var headers = {"content-type" : "application/json;charset=UTF-8"};
    var options = {
      "method" : 'post',
      "contentType": "application/json",
      "headers": headers,
      "payload": payload,
      "muteHttpExceptions" : true
    };

    var response = UrlFetchApp.fetch(App.event_url_dk, options);
    var responseText = response.getContentText();
    var responseCode= response.getResponseCode();
    if (responseCode != 200) {
      Logger.log(responseText);
      throw new Error("Failed to fetch from BadmintonPlayer.dk");
    }

    var responseData = JSON.parse(responseText);
    var htmlString = responseData.d.html;
    htmlString = decodeURIComponent(htmlString);

    // Cherio
    var $ = Cheerio.load(htmlString);
    tournaments = iterateDKTable($);
  }

  Logger.log("Get season plan from Denmark (method 2). Total tournaments: " + tournaments.length);
  return tournaments;
}

function iterateSETable($) {
  // https://github.com/cheeriojs/cheerio/issues/456

  /* 
    <tr class="contentRow  evenRow">
        <td>
            28
        </td>
        <td>
            11-15
        </td>
        <td>
            <a href="/web/hem/Default.asp?pId=801&amp;modVID=135&amp;modID=1588" id="Gotlandsspelen 2022" target="_self"
                title="Gotlandsspelen 2022">Gotlandsspelen 2022</a>
        </td>
        <td>
            Visby
        </td>
        <td>
            Visby Rackethall</td>
        <td>

        </td>
        <td>
            1, 3
        </td>
        <td>
            4
        </td>
        <td>
            U9-U22, E.A-D,V35-V75
        </td>
    </tr>
  */

  var data = [];

  var rows = $("table > tbody").find("tr");
  for (var i = 0; i < rows.length; i++) {
    var row = [];
    var current_row = rows[i];
    var cells = $(current_row).find("td");
    for (var j = 0; j < cells.length; j++) {
      var current_cell = cells[j];
      var a = $(current_cell).children("a");
      if (a.length == 0) {
        row.push($(current_cell).text().replace("\n", "").trim());
      } else {
        // fetch attribute "title" for full name
        row.push(a.attr("title").replace("\n", "").trim());
      }
    }

    if (row.length > 0) {
      data.push(row);
    }
  }

  return data;
}

function getTournamentCalendarFromSE() {
  var tournaments = [];

  var options = {};
  var contentText = UrlFetchApp.fetch(App.event_url_se, options).getContentText("ISO-8859-1");

  // Cherio
  var $ = Cheerio.load(contentText);
  var rows = iterateSETable($);

  // Vecka	Datum	Namn	Ort	Hall	Förening	Ungdom	Senior	Klasser
  var yearMonth;
  for (var r in rows) {
    if (rows[r].length == 1) {
      yearMonth = parseYearMonth(rows[r][0]);
    } else {
      var week = rows[r][0];
      var dates = splitDates(yearMonth, rows[r][1]);
      var registrationDeadline = "";
      var title = 'SE - ' + rows[r][2];
      var area = rows[r][3];
      var hall = rows[r][4];
      var organizer = rows[r][5];
      var classList = "Junior: " + rows[r][6] + "\tSenior: " + rows[r][7] + "\tClasses: " + rows[r][8];

      var tournament = [yearMonth.Year, yearMonth.Month, week,
      dates.From, dates.To, registrationDeadline, "SE", title, area, hall, organizer, classList
        //, GOOGLEMAPS_DISTANCE("Lund Sweden", area)/1000
        , "" // link for Swedish tournaments are empty
      ];
      tournaments.push(tournament);
    }
  }

  Logger.log("Get calendar from Sweden. Total tournaments: " + tournaments.length);
  return tournaments;
}

function getOtherActivities() {
  var tournaments = [];
  var data = App.otherActivitiesSheet.getDataRange().getValues();
  for (var r = 2; r < data.length; r++) {
      var tournament = [];
      for (c = 0; c < data[r].length; c++) {
        tournament.push(data[r][c]);
      }

      tournaments.push(tournament);
  }

  Logger.log("Get Other Activities. Total tournaments: " + tournaments.length);
  return tournaments;
}

function setValidation() {
  // collect ranges by week
  var data = App.tournamentsSheet.getDataRange().getValues();
  var ranges = new Map();
  var startRow = -1;
  var currentYear = 0;
  var currentWeek = 0;
  for (var r = 3; r < data.length; r++) {
    if (currentYear != data[r][0] || currentWeek != data[r][2]) {
      if (startRow > 0) {
        var wk = currentYear + "W" +  currentWeek.toString().padStart(2,"0");
        ranges.set(wk, "Tournaments!H" + startRow + ":H" + (r));
      }
      startRow = r + 1;
      currentYear = data[r][0];
      currentWeek = data[r][2];
    }
  }

  // set validation by week
  var ts = App.scheduleSheet.getDataRange().getValues();

  for (var r = 3; r < ts.length; r++) {
    var week = ts[r][1];
    if (ranges.has(week)) {
      var range = App.tournamentsSheet.getRange(ranges.get(week));
      var rule = SpreadsheetApp.newDataValidation().requireValueInRange(range, true).build();
      App.scheduleSheet.getRange("D" + (r + 1)).setDataValidation(rule);
      App.scheduleSheet.getRange("E" + (r + 1)).setDataValidation(rule);
    } else {
      App.scheduleSheet.getRange("D" + (r + 1)).setDataValidation(null);
      App.scheduleSheet.getRange("E" + (r + 1)).setDataValidation(null);
    }
  }
}

function refreshTournaments() {
  // define output
  var tournaments = [];

  // get tournaments in Sweden and Denmark
  tournaments = getTournamentCalendarFromSE().concat(getSeasonPlanFromDK2()).concat(getOtherActivities());

  // write output
  if (tournaments.length == 0) {
    return;
  }
  
  var outputRange = App.tournamentsSheet.getRange(4, 1, tournaments.length, tournaments[0].length);
  outputRange.setValues(tournaments);
  outputRange.sort([1, 3]);

  setValidation(outputRange);

  structedTournaments = [];
}
