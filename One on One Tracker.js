/**
 * Searches the last 90 days for the most recent 1:1 and Group meetings
 * for a list of participants.
 * * @param {string[]} emailList - An array of email addresses to find.
 * @return {Object} Dictionary with email keys and meeting objects.
 * Structure:
 * {
 * "email@example.com": {
 * "oneOnOne": {date, summary, id} | null,
 * "group": {date, summary, id} | null
 * }
 * }
 */
function findMostRecentMeetingsBatch(emailList) {
  if (!emailList || emailList.length === 0) return {};

  const calendar = CalendarApp.getDefaultCalendar();
  const now = new Date();
  const startWindow = new Date();
  startWindow.setDate(now.getDate() - 90);

  // Initialize results dictionary
  const results = {};
  emailList.forEach((email) => {
    results[email] = { oneOnOne: null, group: null };
  });

  // Fetch all events once (batch operation)
  // We fetch strictly 90 days back
  const events = calendar.getEvents(startWindow, now);

  // Iterate BACKWARDS through events (Newest -> Oldest)
  for (let i = events.length - 1; i >= 0; i--) {
    const event = events[i];
    const guests = event.getGuestList();

    // Skip events with no guests (calendar owner only)
    if (guests.length === 0) continue;

    // Determine meeting type
    // If guest length is 1, it's a 1:1. If > 1, it's a Group.
    const typeKey = guests.length === 1 ? "oneOnOne" : "group";

    // Check guests against our target list
    for (const guest of guests) {
      const guestEmail = guest.getEmail();

      // If this guest is in our target list...
      if (results.hasOwnProperty(guestEmail)) {
        // ...and we haven't found this specific meeting type for them yet...
        if (results[guestEmail][typeKey] === null) {
          // ...store the meeting details.
          results[guestEmail][typeKey] = {
            summary: event.getTitle(),
            date: event.getStartTime(),
            id: event.getId(),
          };
        }
      }
    }

    // OPTIONAL OPTIMIZATION:
    // If you have a massive list, check here if every email
    // has both 1:1 and Group filled. If so, break the loop early.
  }

  return results;
}

/**
 * Searches the last 90 days of calendar events for the most recent meeting
 * with a specific participant.
 * * @param {string} targetEmail - The email address of the participant to find.
 * * @param {string} searchType - "1:1" for solo meetings, "Group" for multi-person, "Any" for either.
 * @return {Object|null} An object containing meeting details or null if not found.
 */
function findMostRecentMeeting(targetEmail, searchType = "Any") {
  // Validate input
  if (!targetEmail || typeof targetEmail !== "string") {
    console.error("Please provide a valid email address string.");
    return null;
  }

  const calendar = CalendarApp.getDefaultCalendar();
  const now = new Date();

  // Calculate date 90 days ago
  const ninetyDaysAgo = new Date();
  ninetyDaysAgo.setDate(now.getDate() - 90);

  // Fetch all events in the last 90 days
  // Note: getEvents returns events in chronological order (oldest -> newest)
  const events = calendar.getEvents(ninetyDaysAgo, now);

  // Iterate BACKWARDS through the events to find the most recent one first
  for (let i = events.length - 1; i >= 0; i--) {
    const event = events[i];
    const guests = event.getGuestList();

    // Check if the target email is in the guest list
    // explicit check avoids potential issues with partial matches
    const targetGuest = guests.find(
      (guest) => guest.getEmail() === targetEmail,
    );

    if (targetGuest) {
      // Determine if it is a 1:1 or Group meeting.
      // logic: If the guest list length is 1, it's just you (owner) and them.
      // If length > 1, there are others invited.
      const type = guests.length === 1 ? "1:1" : "Group";

      if (searchType === "Any" || searchType === type) {
        const result = {
          summary: event.getTitle(),
          date: event.getStartTime(),
          type: type,
          guestsCount: guests.length, // Total guests (excluding you usually)
          eventId: event.getId(),
        };

        console.log(`Found match: ${JSON.stringify(result)}`);
        return result;
      }
    }
  }

  console.log(`No meetings found with ${targetEmail} in the last 90 days.`);
  return null;
}

/**
 * Helper: Calculates difference in full days between a date and Now.
 */
function getDaysDiff(dateObj) {
  if (!dateObj) return 91;
  const now = new Date();
  const diffInMs = now - dateObj;
  return Math.floor(diffInMs / (1000 * 60 * 60 * 24));
}

/**
 * Run this function manually from the editor to trigger
 * the Google OAuth consent screen.
 */
function authorizeScript() {
  // Accessing the calendar app here forces the permission check
  const cal = CalendarApp.getDefaultCalendar();

  // Log a success message to confirm it worked
  console.log(
    "Calendar access granted for: " + Session.getActiveUser().getEmail(),
  );
}

/**
 * A special function that runs automatically when the Spreadsheet opens.
 * It creates the custom menu.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("Meeting Tools")
    .addItem("Refresh Days Since Last Meeting", "updateMeetingMetrics")
    .addItem("Authorize Script (Run First)", "authorizeScript")
    .addToUi();
}

/**
 * Main function: Reads emails from Col A, finds meeting gaps,
 * writes to Cols F/G, and sorts by Col F (Descending).
 */
function updateMeetingMetrics() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const lastRow = sheet.getLastRow();

  // 1. Validation: Ensure there is data to process
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert("No data found in rows.");
    return;
  }

  // 2. Read Emails (Column B, starting at Row 2)
  // We get values as a 2D array: [[email1], [email2], ...]
  const emailRange = sheet.getRange(2, 2, lastRow - 1, 1);
  const emailValues = emailRange.getValues();

  // Flatten to a simple array of strings and filter out blanks
  const emailList = emailValues.map((row) => row[0]).filter((e) => e !== "");

  if (emailList.length === 0) {
    SpreadsheetApp.getUi().alert("No emails found in Column B.");
    return;
  }

  // 3. User Feedback (Toast)
  sheet
    .getParent()
    .toast(`Scanning calendar for ${emailList.length} people...`, "Processing");

  // 4. Batch Search the Calendar (One pass operation)
  const meetingData = findMostRecentMeetingsBatch(emailList);

  // 5. Calculate "Days Since" for every row
  const outputData = emailValues.map((row) => {
    const email = row[0];

    // If cell is empty, return empty results
    if (!email) return ["", ""];

    // Retrieve the meeting objects for this email
    const record = meetingData[email];

    // Calculate days diff (or return 91 if not found/outside 90d window)
    // We use 91 so that when sorting DESCENDING, these appear at the top
    const daysSince1on1 =
      record && record.oneOnOne ? getDaysDiff(record.oneOnOne.date) : 90;

    const daysSinceGroup =
      record && record.group ? getDaysDiff(record.group.date) : 90;

    return [daysSince1on1, Math.min(daysSince1on1, daysSinceGroup)].map(
      (val) => (val >= 90 ? "90+" : val),
    );
  });

  // 6. Write results to Columns F (6) and G (7)
  // We write strictly to the length of our data to avoid overwriting unrelated cells below
  sheet.getRange(2, 6, outputData.length, 2).setValues(outputData);

  // 7. Sort the Data Range by Column F (Descending)
  // Assuming data spans from Col A (1) to Col G (7)
  const dataRange = sheet.getRange(2, 1, lastRow - 1, 7);
  dataRange.sort({ column: 6, ascending: false });

  // 8. Final Feedback
  sheet.getParent().toast("Metrics updated and sorted.", "Complete");
}
