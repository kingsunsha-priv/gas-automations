function TestParseBot() {
  var headers = {"X-API-Key" : "pmx_c4019621c486cdc8460670ad20a1d98e"};
  var options = {
    "method" : 'get',
    "contentType": "application/json",
    "headers": headers
  };

  var tournamentsResponse = UrlFetchApp.fetch(_parse_bot_bwf_url, options);
  var responseText = tournamentsResponse.getContentText();
  Logger.log(responseText);
}


function fetchBWFTournaments() {
  const apiKey = "pmx_c4019621c486cdc8460670ad20a1d98e";
  const url = _parse_bot_bwf_url;
  
  // Set up the request headers and options
  const options = {
    method: "get",
    headers: {
      "X-API-Key": apiKey,
      "Content-Type": "application/json"
    },
    // Setting to true prevents the script from crashing immediately on a 4xx/5xx error
    muteHttpExceptions: true 
  };
  
  try {
    // 1. Fetch the data
    const response = UrlFetchApp.fetch(url, options);
    
    // 2. Validate the response
    if (response.getResponseCode() !== 200) {
      Logger.log("Error fetching data. Status code: " + response.getResponseCode());
      Logger.log(response.getContentText());
      return;
    }
    
    // 3. Parse the JSON string into a JavaScript object
    const jsonResponse = JSON.parse(response.getContentText());
    const tournaments = jsonResponse.data.tournaments || [];
    
    // 4. Filter by start ane end date (dates formatted as YYYY-MM-DD)
    const filteredTournaments = tournaments.filter(tournament => {
      const startDate = tournament.date_start || "";
      const endDate = tournament.date_end || "";
      
      // Keep if the tournament starts or ends in September
      return startDate > _start_date && endDate <= _end_date;
    });
    
    // 5. Log the parsed results
    Logger.log(`Found ${filteredTournaments.length} tournaments.`);
    
    filteredTournaments.forEach(tournament => {
      Logger.log(`- ${tournament.tournament_name} (${tournament.date_start} to ${tournament.date_end})`);
      Logger.log(`  Location: ${tournament.location}, ${tournament.country}`);
      Logger.log(`  Tier Category ID: ${tournament.tournament_category}`);
    });
    
    // Return the array in case you want to pass this to another function (e.g., to write to a Sheet)
    return filteredTournaments;
    
  } catch (error) {
    Logger.log("An error occurred during execution: " + error.message);
  }
}

function fetchWithProxy() {
  const proxyApiKey = "pmx_c4019621c486cdc8460670ad20a1d98e"; // e.g., ScraperAPI key
  const targetUrl = "https://corporate.bwfbadminton.com/events/calendar/2026/all/9/junior-international/";
  
  // The render=true flag forces the proxy's servers to execute the JS before returning the HTML
  const fetchUrl = `http://api.scraperapi.com?api_key=pmx_c4019621c486cdc8460670ad20a1d98e&url=${encodeURIComponent(targetUrl)}&render=true`;
  
  const response = UrlFetchApp.fetch(fetchUrl, { muteHttpExceptions: true });
  const rawHtml = response.getContentText();
  
  // You now have the fully rendered HTML string containing the <table>
  Logger.log(rawHtml.substring(0, 500)); 
  
  // Next step: Use Regex or a custom parser to extract the <tr> and <td> tags
}

function fetchWithScrapingAnt() {
  const apiKey = "a2939170d06f443ba113cb105a813afc"; 
  const targetUrl = "https://corporate.bwfbadminton.com/events/calendar/2026/all/9/junior-international/";
  
  // ScrapingAnt requires the URL in the query string and the key as x-api-key or in headers
  // The 'browser=true' flag forces Headless Chrome to render the BWF tables
  const fetchUrl = `https://api.scrapingant.com/v2/general?url=${encodeURIComponent(targetUrl)}&x-api-key=${apiKey}&browser=true`;
  
  const response = UrlFetchApp.fetch(fetchUrl, { muteHttpExceptions: true });
  const rawHtml = response.getContentText();
  
  Logger.log(rawHtml.substring(0, 500));
}