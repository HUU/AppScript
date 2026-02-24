/**
 * Adds a custom menu to the active spreadsheet on opening.
 */
const onOpen = () => {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("Calendar Sync")
    .addItem("Import This Week", "importThisWeek")
    .addItem("Import Today", "importToday")
    .addSeparator()
    .addItem("Authorize/Refresh Permissions", "refreshPermissions")
    .addToUi();
};

const importThisWeek = () => importRecentMeetings(diffToMonday());
const importToday = () => importRecentMeetings(0);

const diffToMonday = () => {
  const dayOfWeek = new Date().getDay();

  // Calculate how many days to subtract to get to the previous Monday
  // If today is Sunday (0), we subtract 6 days. Otherwise, subtract dayOfWeek - 1.
  return dayOfWeek === 0 ? 6 : dayOfWeek - 1;
};

/**
 * Main function to retrieve meetings and append them to the sheet.
 */
const importRecentMeetings = (days) => {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const calendar = CalendarApp.getDefaultCalendar();

  // Time range: Last 7 days up to right now
  const now = new Date();
  const daysAgo = new Date();
  daysAgo.setDate(now.getDate() - days);
  daysAgo.setHours(0, 0, 0, 0);

  // Get events
  const events = calendar.getEvents(daysAgo, now);

  if (events.length === 0) {
    SpreadsheetApp.getUi().alert("No meetings found in the last 7 days.");
    return;
  }

  // Prepare data rows
  const rows = events.map((event) => {
    const title = event.getTitle();
    const date = event.getStartTime();
    const duration = formatDuration(event.getStartTime(), event.getEndTime());
    const type = event.isRecurringEvent() ? "Recurring" : "One Off";

    return [title, date, duration, type];
  });

  // Append to sheet
  // Optional: Add headers if the sheet is empty
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Meeting Title", "Date", "Duration", "Type"]);
    sheet.getRange(1, 1, 1, 4).setFontWeight("bold");
  }

  // Write all data at once for better performance
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 4).setValues(rows);

  // Sort by Date (Column B) descending to show newest first
  // Change 'false' to 'true' for ascending order
  const range = sheet.getDataRange();
  // Assuming header is row 1, we offset
  if (sheet.getLastRow() > 1) {
    sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 4)
      .sort({ column: 2, ascending: false });
  }

  SpreadsheetApp.getActiveSpreadsheet().toast(
    `Imported ${rows.length} meetings successfully.`,
  );
};

/**
 * Helper to calculate and format duration.
 * @param {Date} start
 * @param {Date} end
 * @returns {string} Human readable string
 */
const formatDuration = (start, end) => {
  const diffMs = end - start;
  const diffMins = Math.round(diffMs / 60000);

  if (diffMins < 55) {
    return `${diffMins} minutes`;
  } else {
    const hours = Math.round(diffMins / 60);
    const minutes = diffMins % 60;

    if (minutes === 0) {
      return hours === 1 ? "1 hour" : `${hours} hours`;
    } else {
      return `${hours} hr ${minutes} min`;
    }
  }
};

/**
 * A dummy function to force the OAuth consent screen if permissions are lost.
 */
const refreshPermissions = () => {
  try {
    const email = CalendarApp.getDefaultCalendar().getName();
    SpreadsheetApp.getUi().alert(
      `Permissions are active. Connected to calendar: ${email}`,
    );
  } catch (e) {
    SpreadsheetApp.getUi().alert(
      "Please run this function again to trigger the authorization flow.",
    );
  }
};
