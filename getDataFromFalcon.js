function getSessionCookies() {
  var scriptProperties = PropertiesService.getScriptProperties();
  var cookies = scriptProperties.getProperty('SESSION_COOKIES');
  var sheetLoad = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('myLoad');

  // Logger.log('Current cookies: ' + cookies);

  // If cookies exist, return them
  if (cookies) {
    return cookies;
  }

  // Get credentials from 'auth' sheet
  var authSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('auth');

  if (!authSheet) {
    sheetLoad.getRange(1, 2).setValue('Add auth sheet');
    sheetLoad.getRange("A1").clear();
    throw new Error('Spreadsheet "auth" not found. Create spreadsheet with name "auth" and add to cells next labels: A1 - email; A2 - password');
  }

  var email = authSheet.getRange('B1').getValue();
  var password = authSheet.getRange('B2').getValue();

  // Validate credentials
  if (!email || !password) {
    sheetLoad.getRange(1, 2).setValue('Check auth data');
    sheetLoad.getRange("A1").clear();
    throw new Error('email or password not found. check "auth" sheet. enter your email to cell B1, and password to cell B2.');
  }

  Logger.log('Attempting login with email: ' + email);

  // Otherwise, log in and retrieve cookies
  var loginUrl = 'https://falcon.dppp.eu/login/';
  var payload = {
    'inputEmail': email,
    'inputPassword': password
  };

  var loginOptions = {
    'method': 'post',
    'payload': payload,
    'followRedirects': false
  };

  try {
    var loginResponse = UrlFetchApp.fetch(loginUrl, loginOptions);
    var responseCode = loginResponse.getResponseCode();    
    var location = loginResponse.getHeaders()['Location'];
    Logger.log('Response Code: ' + responseCode);
    Logger.log('Redirect Location: ' + location);
    
    // Check if login was successful (should redirect on success)
    if (responseCode !== 302 && responseCode !== 200) {
      throw new Error('Auth error code: ' + responseCode);
    }

    // Check if redirected to auth page (invalid credentials)
    if (location.includes('emsg=') || location.includes('error') || location.includes('/login')) {
      sheetLoad.getRange(1, 2).setValue('Incorrect login or password');
      sheetLoad.getRange("A1").clear();
      throw new Error('Auth error: check email or password');
    }
    
    var cookies = loginResponse.getAllHeaders()['Set-Cookie'];

    // Store cookies for future use
    if (cookies) {
      scriptProperties.setProperty('SESSION_COOKIES', cookies.join(';'));
      Logger.log('Login successful, cookies saved');
      return cookies.join(';');
    } else {
      throw new Error('Unknown auth error');
    }    
  } catch (error) {
    Logger.log('Login error: ' + error.toString());

    // If it's our custom authentication error, don't wrap it
    if (error.toString().includes('Auth error')) {
      throw error;
    }

    throw new Error('network error: ' + error.toString());
  }
}

function clearSessionCookies() {
  PropertiesService.getScriptProperties().deleteProperty('SESSION_COOKIES');
  Logger.log('Cookies have been successfully deleted');
}

// function that will run a function fetchDataFromFalcon() when in a cell A1 on list 'get' will be value 'getData'
function onEdit(e) {
  // Get the active spreadsheet and sheet
  var sheetActive = e.source.getActiveSheet();

  // Debugging: Check the edited sheet and cell
  Logger.log('Edited Sheet: ' + sheetActive.getName() + ', Edited Cell: ' + e.range.getA1Notation());

  // Check if the sheet is 'myLoad' and if the edited cell is A1
  if (sheetActive.getName() === 'myLoad' && e.range.getA1Notation() === 'A1') {
    // Get the value of the edited cell
    var cellValue = e.range.getValue();
    Logger.log('Cell Value: ' + cellValue);

    // If the value is 'getData', run the fetchDataFromFalcon() function
    if (cellValue === 'getData') {
      fetchDataFromFalcon();
    }
  }
}

// main function for fetch data from falcon
function fetchDataFromFalcon() {
  var sheetLoad = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('myLoad');
  var sheetData = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('dataFromFalcon');
  var scriptProperties = PropertiesService.getScriptProperties();
  var currentCookies = scriptProperties.getProperty('SESSION_COOKIES');

  // clear cell B1 with
  sheetLoad.getRange("B1").clearContent();

  // legacy: Clear any existing content at the dataFromFalcon sheet
  // sheetData.getRange(1, 1, sheetData.getMaxRows(), sheetData.getMaxColumns()).clear();

  // set options: get delivery date from specific cells
  var deliveryDate = sheetLoad.getRange("A3").getValue();
  Logger.log('Current cookies: ' + currentCookies);
  Logger.log('Delivery Date: ' + deliveryDate);

  var startRow = sheetData.getLastRow() + 1;  // Start insert data from the last clear row + 1
  var lastRow = sheetLoad.getLastRow() // get last row at myLoad sheet

  // Step 2: Loop through the round_id values from B3 to B in myLoad sheet
  for (var i = 3; i <= lastRow; i++) {

    var roundId = sheetLoad.getRange("B" + i).getValue();  // Get the round_id from cells B3 to B
    // Skip empty round_id cells
    if (!roundId) {
      continue;
    }

    sheetLoad.getRange(1, 2).setValue('Processing...: ' + roundId);

    // Get all existing data from dataFromFalcon sheet
    var existingData = sheetData.getDataRange().getValues();

    // Check if the data for this deliveryDate and roundId already exists
    var dataExists = existingData.some(function (row) {
      return row[0] === deliveryDate && row[1] === roundId;
    });

    if (dataExists) {
      sheetLoad.getRange(1, 2).setValue('Already exists! ' + roundId);
      Utilities.sleep(2000)
      Logger.log('Data already exists for deliveryDate: ' + deliveryDate + ', roundId: ' + roundId);
      continue; // Skip fetching data if it already exists
    }

    // Step 3: Fetch the desired data for the current round_id

    // Get session cookies (login if needed)
    var cookies = getSessionCookies();
    Logger.log('New session cookies: ' + cookies);

    // Construct the dataUrl with the dynamic values
    var dataUrl = 'https://falcon.dppp.eu/summary.php?depot=8&round_id=' + roundId + '&delivery_date=' + deliveryDate;

    // Prepare options for subsequent requests using the same session cookies
    var dataOptions = {
      'method': 'get',
      'headers': {
        'Cookie': cookies
      },
      'muteHttpExceptions': true
    };

    var dataResponse = UrlFetchApp.fetch(dataUrl, dataOptions);
    var httpResponseCode = dataResponse.getResponseCode()


    if (httpResponseCode === 500) {
      Logger.log('httpResnonseCode' + httpResponseCode);
      sheetLoad.getRange(i, 2).setValue('Incorrect ' + roundId);
      continue;
    }

    var content = dataResponse.getContentText();
    Logger.log('Fetched Content (200 chars) for round_id ' + roundId + ': ' + content.substring(15500, 15700));

    // legacy: Log the content to the sheet to verify
    // sheetLoad.getRange('E' + i).setValue(cookies);  // Log first 10000 characters to verify response

    // Step 4: Insert the fetched data starting from a different row for each round_id
    // Regex to match the specific table by class
    var tableMatch = content.match(/<table class="table table-sm table-striped"[\s\S]*?<\/table>/);

    if (tableMatch && tableMatch.length > 0) {
      var tableHtml = tableMatch[0];

      // Extract the <tbody> section from the matched table HTML
      var tbodyMatch = tableHtml.match(/<tbody[\s\S]*?<\/tbody>/);

      if (tbodyMatch && tbodyMatch.length > 0) {
        // Get the <tbody> content
        var tbodyHtml = tbodyMatch[0];
        // Extract each row in the tbody
        var rowMatches = tbodyHtml.match(/<tr[\s\S]*?<\/tr>/g);

        if (rowMatches) {
          rowMatches.forEach(function (row) {
            // Extract <td> elements (cells) within the current row
            var cellMatches = row.match(/<td[\s\S]*?>([\s\S]*?)<\/td>/g);

            if (cellMatches) {
              // Extract the content from each <td> and clean it
              var rowData = cellMatches.map(function (cell) {
                // Clean up cell content by removing HTML tags
                return cell.replace(/<[^>]+>/g, '').trim();
              });
              // Insert delivery date and routeid
              sheetData.getRange(startRow, 1, 1, 2).setValues([[deliveryDate, roundId]])
              // Insert the fetched data
              sheetData.getRange(startRow, 3, 1, rowData.length).setValues([rowData])
              startRow++
            }
          });
        } else {
          sheetLoad.getRange(1, 2).setValue('No data found: no rows found inside <tbody>.');
        }
      } else {
        sheetLoad.getRange(1, 2).setValue('No data  found: no <tbody> section in the table.');
      }
    } else {
      Logger.log('Current cookies have expired');
      sheetLoad.getRange(1, 2).setValue('Session expired. Restart!');
      SpreadsheetApp.flush();
      Utilities.sleep(5000)
      // clearing Cookies
      clearSessionCookies();
      fetchDataFromFalcon();
      return;
    }

    // Add a 5-second delay before the next iteration
    // Utilities.sleep(5000);
  }
  // clear cell A1 with getData text and update status message
  sheetLoad.getRange(1, 2).setValue('Complete!');
  sheetLoad.getRange("A1").clear();
}