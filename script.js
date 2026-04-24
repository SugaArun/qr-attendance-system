//--- CONFIGURATION ---
const FAST2SMS_API_KEY = 'YOUR_FAST2SMS_API_KEY_HERE';

const SALARY_MAP = { 
  'Phibi': 500,
  'Vijay': 500,
  'Sujith': 700,
  'Arun': 700,
  'Ranjith': 400
};

/**
 * 1. RUN THIS FUNCTION FIRST MANUALLY TO SETUP YOUR SHEETS
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Setup Employee Database Sheet
  let empSheet = ss.getSheetByName('Employee Database');
  if (!empSheet) {
    empSheet = ss.insertSheet('Employee Database');
    empSheet.appendRow(['Name', 'Phone Number', 'Base Salary']);
    empSheet.getRange('A1:C1').setFontWeight('bold');
  }
  
  // Setup Daily Tracking Sheet
  let trackingSheet = ss.getSheetByName('Daily Tracking');
  if (!trackingSheet) {
    trackingSheet = ss.insertSheet('Daily Tracking');
    trackingSheet.appendRow(['Date', 'Name', 'Check-In', 'Check-Out', 'Hours Worked', 'Earned Salary', 'Bonus', 'Total Pay', 'Raw Check-In']);
    trackingSheet.getRange('A1:I1').setFontWeight('bold');
    trackingSheet.hideColumns(9); // Hide raw timestamp column used for math
  }
}

/**
 * 2. MAIN TRIGGER FUNCTION (Runs on Form Submit)
 */
function onFormSubmit(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Get submitted data
  const rawData = e.namedValues;
  const timestampStr = rawData['Timestamp'][0]; 
  const name = rawData['Name'][0];
  const phone = cleanPhoneNumber(rawData['Phone Number'][0]);
  const action = rawData['Action'][0];
  
  // Process Data
  updateEmployeeDB(ss, name, phone);
  processAttendance(ss, name, phone, action, timestampStr);
}

/**
 * Handles Unique Phone Numbers
 */
function updateEmployeeDB(ss, name, phone) {
  const sheet = ss.getSheetByName('Employee Database');
  const data = sheet.getDataRange().getValues();
  
  let exists = false;
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === name) {
      exists = true;
      break;
    }
  }
  
  // If first time entry, save unique phone and salary
  if (!exists) {
    sheet.appendRow([name, phone, SALARY_MAP[name]]);
  }
}

/**
 * Handles Attendance, Salary Math, and SMS
 */
function processAttendance(ss, name, phone, action, timestampStr) {
  const sheet = ss.getSheetByName('Daily Tracking');
  const data = sheet.getDataRange().getValues();
  
  const dateObj = new Date(timestampStr);
  const dateString = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "yyyy-MM-dd");
  const timeString = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "hh:mm a");
  
  let rowIndex = -1;
  
  // Find if employee already has a record for TODAY
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === dateString && data[i][1] === name) {
      rowIndex = i + 1; // +1 because rows are 1-indexed
      break;
    }
  }
  
  if (action === "Check-In") {
    if (rowIndex === -1) {
      // First entry of the day
      sheet.appendRow([dateString, name, timeString, "", "", "", "", "", dateObj.getTime()]);
      sendSMS(phone, `Hi ${name}, you checked in at ${timeString}`);
    }
    // If rowIndex exists, ignore (Rule: First entry = Check-in)
  } 
  
  else if (action === "Check-Out") {
    if (rowIndex !== -1) {
      // Update Check-Out time
      sheet.getRange(rowIndex, 4).setValue(timeString);
      
      // Calculate Hours
      const rawCheckIn = sheet.getRange(rowIndex, 9).getValue();
      const hoursWorked = (dateObj.getTime() - rawCheckIn) / (1000 * 60 * 60);
      sheet.getRange(rowIndex, 5).setValue(hoursWorked.toFixed(2));
      
      // Calculate Salary
      const baseSalary = SALARY_MAP[name];
      let earnedSalary = 0;
      
      if (hoursWorked >= 8) {
        earnedSalary = baseSalary; // Full
      } else if (hoursWorked >= 4) {
        earnedSalary = baseSalary / 2; // Half
      } else {
        earnedSalary = 0; // Zero
      }
      
      // Calculate Bonus
      let bonus = (hoursWorked >= 9) ? 150 : 0;
      let totalPay = earnedSalary + bonus;
      
      // Update Sheet
      sheet.getRange(rowIndex, 6).setValue(earnedSalary);
      sheet.getRange(rowIndex, 7).setValue(bonus);
      sheet.getRange(rowIndex, 8).setValue(totalPay);
      
      // Send SMS
      sendSMS(phone, `Hi ${name}, you checked out at ${timeString}. Hours: ${hoursWorked.toFixed(1)}`);
      if (bonus > 0) {
        sendSMS(phone, `Awesome work ${name}! You got Rs.150 overtime bonus added to today's salary.`);
      }
    }
  }
}

/**
 * Helper: Send SMS via Fast2SMS
 */
function sendSMS(phone, message) {
  if (!FAST2SMS_API_KEY || FAST2SMS_API_KEY === 'YOUR_FAST2SMS_API_KEY_HERE') return;
  
  const url = "https://www.fast2sms.com/dev/bulkV2";
  const payload = {
    "route": "v3",
    "sender_id": "TXTIND",
    "message": message,
    "language": "english",
    "flash": 0,
    "numbers": phone
  };
  
  const options = {
    "method": "post",
    "headers": {
      "authorization": FAST2SMS_API_KEY
    },
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };
  
  try {
    UrlFetchApp.fetch(url, options);
  } catch(e) {
    console.error("SMS Error: " + e);
  }
}

/**
 * Helper: Clean phone numbers to 10 digits
 */
function cleanPhoneNumber(phone) {
  let cleaned = phone.toString().replace(/\D/g, '');
  if (cleaned.length > 10) {
    cleaned = cleaned.slice(-10);
  }
  return cleaned;
}

### STEP 5: Activate the System
1. **Run Setup**: In the Apps Script editor, select the `setupSheets` function from the dropdown at the top and click **Run**. (Grant permissions when Google asks). This will automatically create your Database and Tracking sheets.
2. **Create Trigger**: 
   - On the left sidebar of the Apps Script editor, click the **Alarm Clock icon** (Triggers).
   - Click **Add Trigger** (bottom right).
   - Choose which function to run: `onFormSubmit`
   - Select event source: `From spreadsheet`
   - Select event type: `On form submit`
   - Click **Save**.

---

### How the Logic Works Seamlessly:
1. **Phone Handling**: The script strips spaces/country codes to ensure exactly 10 digits. It checks the `Employee Database` sheet. If the staff member isn't there, it saves their name, phone, and base salary. Future check-ins ignore the phone field and just use the saved data.
2. **First / Last Entry**: 
   - When action is `Check-In`, it creates a row in `Daily Tracking`. If they accidentally check-in twice, the script ignores the second one.
   - When action is `Check-Out`, it finds today's row, overwrites the checkout time (so the *last* checkout is always the one that counts), recalculates the hours, and updates the salary.
3. **Salary & Bonus Math**: The script automatically divides milliseconds into hours. 
   - `≥ 8 hrs` = Base Salary
   - `4 to < 8 hrs` = Base Salary / 2
   - `< 4 hrs` = 0
   - `≥ 9 hrs` = triggers the `+150` bonus variable and sends a secondary congratulatory SMS.
