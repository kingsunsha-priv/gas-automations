/**
 * Returns the continent for a given 3-letter country code.
 *
 * @param {string} countryCode The 3-letter ISO code (e.g., "SWE").
 * @return {string} The continent name, or "Unknown" if not found.
 * @customfunction
 */
function GET_CONTINENT(countryCode) {
  if (!countryCode) return "";
  
  // Clean the input: uppercase and trim whitespace
  const code = countryCode.toString().toUpperCase().trim();
  
  // A mapping of ISO-3 codes to continents
  const continentMap = {
    // Europe
    "SWE": "Europe", "DNK": "Europe", "POL": "Europe", "NOR": "Europe", 
    "FIN": "Europe", "GBR": "Europe", "DEU": "Europe", "FRA": "Europe", 
    "ESP": "Europe", "ITA": "Europe", "NLD": "Europe", "BEL": "Europe",
    "CHE": "Europe", "AUT": "Europe", "SVK": "Europe", "CZE": "Europe",
    "HUN": "Europe", "ROU": "Europe", "BGR": "Europe", "HRV": "Europe",
    "SCO": "Europe", "ENG": "Europe", "WAL": "Europe", // Often used in UK sports
    
    // Asia
    "CHN": "Asia", "JPN": "Asia", "KOR": "Asia", "IND": "Asia", 
    "INA": "Asia", "MAS": "Asia", "THA": "Asia", "TPE": "Asia", 
    "SGP": "Asia", "VNM": "Asia", "HKG": "Asia", "MAC": "Asia",
    
    // North America
    "USA": "North America", "CAN": "North America", "MEX": "North America",
    
    // Oceania
    "AUS": "Oceania", "NZL": "Oceania",
    
    // South America
    "BRA": "South America", "ARG": "South America", "COL": "South America",
    
    // Africa
    "ZAF": "Africa", "EGY": "Africa", "NGA": "Africa", "KEN": "Africa"
  };
  
  return continentMap[code] || "Unknown";
}
