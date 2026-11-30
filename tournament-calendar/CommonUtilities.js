/**
 * Common Utilities for Tournament and BWF Connectors
 * Shared functions used across multiple connector files
 */

/**
 * Generic debug logging function to write request/response data to spreadsheet
 * @param {string} method - HTTP method (GET, POST, etc.)
 * @param {string} url - Request URL
 * @param {number} statusCode - Response status code
 * @param {string} requestPayload - Request payload (if any)
 * @param {string} responseData - Response data
 * @param {Object} headers - Request headers
 * @param {string} error - Error message (if any)
 * @param {Object} config - Configuration object with DEBUG flag and DEBUG_SHEET_NAME
 * @param {Object} sessionData - Optional session data to log
 */
function commonDebugLog(method, url, statusCode, requestPayload = '', responseData = '', headers = {}, error = '', config = {}, sessionData = null) {
  if (!config.DEBUG) {
    return; // Debug logging is disabled
  }
  
  try {
    const timestamp = new Date();
    // Store full response, but handle Google Sheets 50,000 character cell limit
    const fullResponse = responseData || '';
    const responseForSheet = fullResponse.length > 50000 ? 
      fullResponse.substring(0, 47000) + '\n\n...[Response truncated at 47,000 chars due to sheet cell limit]' : 
      fullResponse;
    const headersStr = JSON.stringify(headers).substring(0, 500);
    
    const debugData = {
      timestamp: timestamp,
      method: method,
      url: url,
      statusCode: statusCode || '',
      requestPayload: requestPayload || '',
      responseLength: responseData ? responseData.length : 0,
      responsePreview: responseForSheet,
      headers: headersStr,
      error: error || ''
    };
    
    // Add session data if provided
    if (sessionData) {
      debugData.sessionCookies = sessionData.cookies ? sessionData.cookies.substring(0, 200) + '...' : '';
      debugData.consentGiven = sessionData.consentGiven || false;
    }
    
    // Get or create debug spreadsheet
    let spreadsheet;
    try {
      spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
      if (!spreadsheet) {
        spreadsheet = SpreadsheetApp.create(config.DEBUG_SHEET_NAME || 'Debug Log');
      }
    } catch (e) {
      spreadsheet = SpreadsheetApp.create(config.DEBUG_SHEET_NAME || 'Debug Log');
    }
    
    const sheetName = config.DEBUG_SHEET_NAME || 'Debug Log';
    let debugSheet = spreadsheet.getSheetByName(sheetName);
    if (!debugSheet) {
      debugSheet = spreadsheet.insertSheet(sheetName);
      
      // Add headers if this is a new sheet
      const headers = sessionData ? 
        ['Timestamp', 'Method', 'URL', 'Status Code', 'Request Payload', 'Response Length', 'Full Response', 'Headers', 'Error', 'Session Cookies', 'Consent Given'] :
        ['Timestamp', 'Method', 'URL', 'Status Code', 'Request Payload', 'Response Length', 'Full Response', 'Headers', 'Error'];
      debugSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      debugSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    }
    
    // Find next empty row
    const lastRow = debugSheet.getLastRow();
    const nextRow = lastRow + 1;
    
    // Write debug data
    const values = [
      debugData.timestamp,
      debugData.method,
      debugData.url,
      debugData.statusCode,
      debugData.requestPayload,
      debugData.responseLength,
      debugData.responsePreview,
      debugData.headers,
      debugData.error
    ];
    
    // Add session data if provided
    if (sessionData) {
      values.push(debugData.sessionCookies);
      values.push(debugData.consentGiven);
    }
    
    debugSheet.getRange(nextRow, 1, 1, values.length).setValues([values]);
    
    // Keep only last 100 rows to prevent sheet from getting too large
    if (nextRow > 101) { // 100 data rows + 1 header row
      debugSheet.deleteRows(2, nextRow - 101);
    }
    
    Logger.log(`Debug data logged to sheet: ${sheetName}`);
    
  } catch (debugError) {
    Logger.log(`Error writing debug log: ${debugError.toString()}`);
  }
}

/**
 * Generic function to write data to a Google Sheet
 * @param {Array} data - Data array to write to sheet
 * @param {string} sheetName - Name of the sheet to create/update
 * @param {string} spreadsheetName - Optional name for new spreadsheet
 * @return {string} Spreadsheet URL
 */
function writeToSheet(data, sheetName = 'Data', spreadsheetName = 'Connector Data') {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create(spreadsheetName);
    
    let sheet = spreadsheet.getSheetByName(sheetName);
    if (!sheet) {
      sheet = spreadsheet.insertSheet(sheetName);
    }
    
    // Clear existing data
    sheet.clear();
    
    if (data && data.length > 0) {
      // Write headers
      const headers = Object.keys(data[0]);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      // Write data
      const values = data.map(item => headers.map(header => item[header] || ''));
      if (values.length > 0) {
        sheet.getRange(2, 1, values.length, headers.length).setValues(values);
      }
    }
    
    Logger.log(`Data written to sheet: ${sheetName}`);
    return spreadsheet.getUrl();
    
  } catch (error) {
    Logger.log(`Error writing to sheet: ${error.toString()}`);
    throw error;
  }
}

/**
 * Clear debug log sheet
 * @param {Object} config - Configuration object with DEBUG_SHEET_NAME
 * @param {Object} sessionData - Optional session data for header setup
 */
function clearDebugLog(config = {}, sessionData = null) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) {
      Logger.log('No active spreadsheet found');
      return;
    }
    
    const sheetName = config.DEBUG_SHEET_NAME || 'Debug Log';
    const debugSheet = spreadsheet.getSheetByName(sheetName);
    if (debugSheet) {
      debugSheet.clear();
      
      // Re-add headers
      const headers = sessionData ? 
        ['Timestamp', 'Method', 'URL', 'Status Code', 'Request Payload', 'Response Length', 'Full Response', 'Headers', 'Error', 'Session Cookies', 'Consent Given'] :
        ['Timestamp', 'Method', 'URL', 'Status Code', 'Request Payload', 'Response Length', 'Full Response', 'Headers', 'Error'];
      debugSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      debugSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      
      Logger.log(`Debug log cleared: ${sheetName}`);
    } else {
      Logger.log(`Debug sheet not found: ${sheetName}`);
    }
    
  } catch (error) {
    Logger.log(`Error clearing debug log: ${error.toString()}`);
  }
}

/**
 * Generic function to enable/disable debug mode
 * @param {Object} config - Configuration object to modify
 * @param {boolean} enabled - Whether to enable debug mode
 * @param {string} connectorName - Name of the connector for logging
 */
function setDebugMode(config, enabled = true, connectorName = 'Connector') {
  config.DEBUG = enabled;
  Logger.log(`${connectorName} Debug mode ${enabled ? 'ENABLED' : 'DISABLED'}`);
  
  if (enabled) {
    Logger.log(`Debug data will be logged to sheet: ${config.DEBUG_SHEET_NAME}`);
    Logger.log('WARNING: Debug mode will create detailed logs of all requests and responses.');
    Logger.log('This may slow down execution and create large amounts of data.');
  }
}

/**
 * Utility function to extract text from HTML using patterns
 * @param {string} html - HTML string
 * @param {string} field - Field name to search for
 * @return {string} Extracted text or null
 */
function extractTextFromHtml(html, field) {
  try {
    const patterns = [
      new RegExp(`${field}[^>]*>([^<]+)<`, 'i'),
      new RegExp(`<td[^>]*${field}[^>]*>([^<]+)<`, 'i'),
      new RegExp(`class="${field}"[^>]*>([^<]+)<`, 'i')
    ];
    
    for (const pattern of patterns) {
      const match = html.match(pattern);
      if (match) {
        return match[1].trim();
      }
    }
    
    return null;
  } catch (error) {
    return null;
  }
}

/**
 * Generic HTTP request utility with retry logic
 * @param {string} url - URL to request
 * @param {Object} options - Request options
 * @param {Object} config - Configuration object with MAX_RETRIES
 * @param {Function} debugLogFunction - Debug logging function to use
 * @return {Object} Response object
 */
function makeHttpRequestWithRetry(url, options = {}, config = {}, debugLogFunction = null) {
  const defaultOptions = {
    method: 'GET',
    headers: {
      'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
      'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.7',
      'Accept-Language': 'en-US,en;q=0.9',
      'Accept-Encoding': 'gzip, deflate, br',
      'DNT': '1',
      'Connection': 'keep-alive'
    },
    muteHttpExceptions: true,
    followRedirects: true
  };
  
  const requestOptions = { ...defaultOptions, ...options };
  const maxRetries = config.MAX_RETRIES || 3;
  
  let lastError = null;
  
  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      Logger.log(`Making request to: ${url} (attempt ${attempt})`);
      
      const response = UrlFetchApp.fetch(url, requestOptions);
      const responseCode = response.getResponseCode();
      const responseText = response.getContentText();
      const responseHeaders = response.getHeaders();
      
      Logger.log(`Response code: ${responseCode}`);
      
      // Debug logging if function provided
      if (debugLogFunction && typeof debugLogFunction === 'function') {
        debugLogFunction(
          requestOptions.method || 'GET',
          url,
          responseCode,
          requestOptions.payload || '',
          responseText,
          requestOptions.headers,
          ''
        );
      }
      
      if (responseCode >= 200 && responseCode < 300) {
        return {
          success: true,
          data: responseText,
          statusCode: responseCode,
          headers: responseHeaders
        };
      } else {
        lastError = `HTTP ${responseCode}: ${responseText}`;
        Logger.log(`Request failed with status ${responseCode}: ${responseText}`);
        
        // Debug logging for failed requests
        if (debugLogFunction && typeof debugLogFunction === 'function') {
          debugLogFunction(
            requestOptions.method || 'GET',
            url,
            responseCode,
            requestOptions.payload || '',
            responseText,
            requestOptions.headers,
            lastError
          );
        }
      }
      
    } catch (error) {
      lastError = error.toString();
      Logger.log(`Request attempt ${attempt} failed: ${lastError}`);
      
      // Debug logging for exceptions
      if (debugLogFunction && typeof debugLogFunction === 'function') {
        debugLogFunction(
          requestOptions.method || 'GET',
          url,
          0,
          requestOptions.payload || '',
          '',
          requestOptions.headers,
          lastError
        );
      }
    }
    
    // Wait before retry (except on last attempt)
    if (attempt < maxRetries) {
      Utilities.sleep(1000 * attempt); // Progressive delay
    }
  }
  
  return {
    success: false,
    error: lastError || 'Unknown error occurred'
  };
}

/**
 * Utility to safely parse JSON responses
 * @param {string} responseText - Response text to parse
 * @return {Object} Parsed JSON or original text if parsing fails
 */
function safeJsonParse(responseText) {
  try {
    return JSON.parse(responseText);
  } catch (parseError) {
    Logger.log(`JSON parse failed: ${parseError.toString()}`);
    return responseText;
  }
}

/**
 * Utility to format date strings consistently
 * @param {string|Date} dateInput - Date string or Date object
 * @return {string} Formatted date string
 */
function formatDate(dateInput) {
  if (!dateInput) return '';
  
  try {
    const date = typeof dateInput === 'string' ? new Date(dateInput) : dateInput;
    if (isNaN(date.getTime())) return dateInput.toString();
    
    return date.toISOString().split('T')[0]; // YYYY-MM-DD format
  } catch (error) {
    return dateInput.toString();
  }
}

/**
 * Utility to clean and normalize text data
 * @param {string} text - Text to clean
 * @return {string} Cleaned text
 */
function cleanText(text) {
  if (!text || typeof text !== 'string') return '';
  
  return text
    .trim()
    .replace(/\s+/g, ' ') // Replace multiple spaces with single space
    .replace(/[\r\n\t]/g, ' ') // Replace line breaks and tabs with space
    .trim();
}
