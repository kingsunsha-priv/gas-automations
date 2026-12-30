const md5 = (key = '') => {
  const code = key.toLowerCase().replace(/\s/g, '');
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, key)
    .map((char) => (char + 256).toString(16).slice(-2))
    .join('');
};

var countryMap = new Map([
  ["SE", "Sweden"],
  ["DK", "Denmark"],
  ["LI", "Lithuanian"],
  ["SP", "Spain"],
  ["HUN", "Hungry"],
  ["NOR", "Norway"],
  ["POL", "Poland"],
  ["SLO", "Slovenia"]
]);

function addOneDayToDate(date){
  // when creating a calendar event, enddate must be increased by one
  date.setDate(date.getDate() + 1);
  return date;
}

function formatDate(date) {
  if (date === "" || date == null) return "";

  var dateValue = date instanceof Date ? date : new Date(date);
  if (isNaN(dateValue.getTime())) {
    throw new Error("Invalid date value: " + date);
  }

  return Utilities.formatDate(dateValue, 'CET', 'yyyy-MM-dd');
}

function GetCalendarEvents() {
  var eventMap = new Map();

  var now = new Date();
  var OneYearFromNow = new Date();
  OneYearFromNow.setFullYear(OneYearFromNow.getFullYear()+1);
  var events = App.badmintonCalendar.getEvents(now, OneYearFromNow);
  for (var idx in events) {
    var event = events[idx];
    if (event.getTag("created_by") == "sync_calendar") {
      var title = event.getTitle();
      eventMap.set(title + ":" + formatDate(event.getStartTime()) + ":" + formatDate(event.getEndTime()), 
                   {Id: event.getId(), Hash: event.getTag("hash")}
                  );
    }
  }

  return eventMap;
}

function CleanCalendarEvents(events) {
  events.forEach(function(event) {
    var ev = App.badmintonCalendar.getEventById(event.Id);
    ev.deleteEvent();
  }); 
}

function SyncCalendar() {
  var existingEvents = GetCalendarEvents();

  var now = new Date();

  // set validation by week
  var ts = App.getSheet("Schedule").getDataRange().getValues();

  for (var r = 3; r < ts.length; r++) {
    /* col 3: first choice, col 4: alternative */
    for (var col = 3; col <= 4; col++) {
      var title = ts[r][col];
      if (title != "") {
        var yearWeek = ts[r][1];
        var tournament = findTournament(title, yearWeek);

        if (tournament.FromDate > now) {  // only handle future events
          if (col != 3) {
            title += " (Alternative)";
          }

          var eventKey = title + ":" + formatDate(tournament.FromDate) + ":" + formatDate(addOneDayToDate(tournament.ToDate));
          var location = tournament.Area + ", " + countryMap.get(tournament.Country);
          var description = "Partners: DD (" +  ts[r][10] + ") MD (" + ts[r][11] + ")" + "\n" +
                            "Registration Deadline: " + formatDate(tournament.Deadline) + "\n" +
                            "Class List: " + tournament.ClassList;
          var hash = md5(eventKey + ":" + location + ":" + description);

          if (existingEvents.has(eventKey)) { // look for existing event
            var ev = existingEvents.get(eventKey);
            if (ev.Hash == hash) { // if nothing is changed
              existingEvents.delete(eventKey);
              continue;
            }

            var event = App.badmintonCalendar.getEventById(ev.Id);
            existingEvents.delete(eventKey);
          } else {
            var event = App.badmintonCalendar.createAllDayEvent(title, tournament.FromDate, tournament.ToDate);
          }

          if (event.getTag("created_by") != "sync_calendar") event.setTag("created_by", "sync_calendar");
          if (event.getTag("hash") != hash) event.setTag("hash", hash);
          if (event.getLocation() != location) event.setLocation(location);
          if (event.getDescription() != description) event.setDescription(description);
        }
      }      
    }
  }

  CleanCalendarEvents(existingEvents);
}
