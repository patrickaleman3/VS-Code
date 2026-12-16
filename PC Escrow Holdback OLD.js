// Resolved on load — user data fetched immediately with error handling
var currentUser = (async () => {
  try {
    return await fullNameCalc();
  } catch (error) {
    console.error('Failed to fetch current user:', error);
    return 'Unknown User';
  }
})();

// ─── Utility: Get Current User's Full Name ─────────────────────────────────────
// Fetches the logged-in user's first and last name from the Encompass auth object.
async function fullNameCalc() {
  var user = await elli.script.getObject('auth');
  var userObj = await user.getUser();
  return userObj.firstName.concat(" ", userObj.lastName);
}

// ─── Utility: Format Date MM/DD/YYYY ──────────────────────────────────────────
// Converts a date value to MM/DD/YYYY string format.
function formatDateMMDDYYYY(inputDate) {
  const date = new Date(inputDate);
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  const year = date.getFullYear();
  return `${month}/${day}/${year}`;
}

// ─── Utility: Stamp User on Calendar Change ────────────────────────────────────
// Sets the target TextBox to the current user if the calendar value is present.
// Clears the TextBox if the calendar is empty, null, or blank.
async function setByUser(textBoxId, calendarId) {
  var [textBox, calendar] = await Promise.all([
    elli.script.getObject(textBoxId),
    elli.script.getObject(calendarId)
  ]);

  var dateVal = await calendar.value();
  var isEmpty = !dateVal || (typeof dateVal === 'string' && dateVal.trim() === "");
  await textBox.value(isEmpty ? "" : await currentUser);
}

// ─── Checkbox Change Handler ──────────────────────────────────────────────────
// Handles checkbox clicks: populates textbox with current date and user on check,
// clears on uncheck. Reusable with textbox parameter.
async function onCheckboxChange(checkboxId, textBoxId) {
  var [checkbox, textBox] = await Promise.all([
    elli.script.getObject(checkboxId),
    elli.script.getObject(textBoxId)
  ]);

  var isChecked = await checkbox.value();

  if (isChecked) {
    const userName = await currentUser;
    const currentDate = formatDateMMDDYYYY(new Date());
    await textBox.value(`${currentDate} ${userName}`);
  } else {
    await textBox.value("");
  }
}

// ─── Checkbox Change Handlers ─────────────────────────────────────────────────
// Each handler fires when a checkbox field changes. When checked, populates the
// paired TextBox with current date and user in MM/DD/YYYY format. When unchecked,
// clears the TextBox.
function dtDownOrdered_CheckBox_change()    { onCheckboxChange("dtDownOrdered_CheckBox",    "dtDownOrdered_TextBox");   }
function dtDownReceived_CheckBox_change()   { onCheckboxChange("dtDownReceived_CheckBox",   "dtDownReceived_TextBox");  }
function insOrdered_CheckBox_change()       { onCheckboxChange("insOrdered_CheckBox",       "insOrdered_TextBox");      }
function insReceived_CheckBox_change()      { onCheckboxChange("insReceived_CheckBox",      "insReceived_TextBox");     }

// ─── Calendar Change Handlers ─────────────────────────────────────────────────
// Each handler fires when a calendar field changes. They all call setByUser(),
// which stamps the current user's name into the paired TextBox, or clears it
// if the date is removed.
function dtDisbursed_Calendar_change() { setByUser("dtDisbursed_TextBox", "dtDisbursed_Calendar"); }
function escrowClosed_Calendar_change() { setByUser("escrowClosed_TextBox", "escrowClosed_Calendar"); }

/** Opens the Quick Entry - Disbursement Details custom form */
async function openQuickEntryDisbursementDetails() {
  const app = await elli.script.getObject("application");
  await app.openModal({
    type: 'form',
    size: 'lg',
    name: 'Quick Entry - Disbursement Details',
    showFooter: true,
    formType: 'CUSTOM_FORM'
  });
}

// ─── Utility: Format Date/Time in Pacific Timezone ───────────────────────────
// Converts a date to M/D/YYYY H:MM AM/PM format in Pacific timezone.
function formatDateTimePacific(inputDate) {
  return inputDate.toLocaleString('en-US', {
    timeZone: 'America/Los_Angeles',
    year: 'numeric',
    month: 'numeric',
    day: 'numeric',
    hour: 'numeric',
    minute: '2-digit',
    hour12: true
  });
}

// ─── Add Comment to Log ────────────────────────────────────────────────────────
// Reads text from a source textbox, prepends it to a log/history textbox,
// then clears the source. Latest comments appear at the top.
// Reusable with source and log textbox parameters.
async function addCommentToLog(sourceTextBoxId, logTextBoxId) {
  const [sourceControl, logControl] = await Promise.all([
    elli.script.getObject(sourceTextBoxId),
    elli.script.getObject(logTextBoxId)
  ]);

  var sourceValue = await sourceControl.value();
  const newComment = String(sourceValue === undefined || sourceValue === null ? "" : sourceValue).trim();
  
  if (!newComment) {
    alert("There are no comments to save.");
    return;
  }

  var logValue = await logControl.value();
  const currentLog = String(logValue === undefined || logValue === null ? "" : logValue).trim();
  const dateTime = formatDateTimePacific(new Date());
  const userName = await currentUser;
  const entry = `${dateTime} by: ${userName} - Comments: ${newComment}`;
  
  const updatedLog = currentLog ? `${entry}\n\n${currentLog}` : entry;
  
  await logControl.value(updatedLog);
  await sourceControl.value("");
}

// ─── Add Communication Entry to Log ───────────────────────────────────────────
// Validates required fields and prepends a communication entry to the log.
// Requires Communication Type, Communication Date, and either Status or Comments.
async function addCommunicationToLog(communicationTypeId, contactId, statusId, communicationDateId, commentsId, logId) {
  const [typeControl, contactControl, statusControl, dateControl, commentsControl, logControl] = await Promise.all([
    elli.script.getObject(communicationTypeId),
    elli.script.getObject(contactId),
    elli.script.getObject(statusId),
    elli.script.getObject(communicationDateId),
    elli.script.getObject(commentsId),
    elli.script.getObject(logId)
  ]);

  var typeValue = await typeControl.value();
  var contactValue = await contactControl.value();
  var statusValue = await statusControl.value();
  var dateValue = await dateControl.value();
  var commentsValue = await commentsControl.value();

  var typeText = String(typeValue === undefined || typeValue === null ? "" : typeValue).trim();
  var contactText = String(contactValue === undefined || contactValue === null ? "" : contactValue).trim();
  var statusText = String(statusValue === undefined || statusValue === null ? "" : statusValue).trim();
  var commentsText = String(commentsValue === undefined || commentsValue === null ? "" : commentsValue).trim();

  var missing = [];
  if (!typeText) {
    missing.push("Communication Type");
  }
  if (!dateValue) {
    missing.push("Communication Date");
  }
  if (!statusText && !commentsText) {
    missing.push("Status or Comments");
  }

  if (missing.length > 0) {
    alert("Please provide: " + missing.join(", ") + ".");
    return;
  }

  if (!contactText) {
    contactText = "NA";
  }

  if (!statusText) {
    statusText = "See comments";
  }

  var logValue = await logControl.value();
  var currentLog = String(logValue === undefined || logValue === null ? "" : logValue).trim();
  var dateTime = formatDateTimePacific(new Date());
  var userName = await currentUser;
  var communicationDate = formatDateMMDDYYYY(new Date(dateValue));
  var entry = `${dateTime} by: ${userName} - Type: ${typeText} | Contact: ${contactText} | Communication Date: ${communicationDate} | Status: ${statusText} | Comments: ${commentsText}`;

  var updatedLog = currentLog ? `${entry}\n\n${currentLog}` : entry;

  await logControl.value(updatedLog);
  await typeControl.value("");
  await contactControl.value("");
  await statusControl.value("");
  await dateControl.value("");
  await commentsControl.value("");
}

// ─── Multi-Line TextBox Button Click Handlers ─────────────────────────────────
// Each handler fires when a button is clicked. Adds the comment from a source
// textbox to a log/history textbox with timestamp, user, and "Comments:" label.
function closeOutComments_Button_clicked() { addCommentToLog("closeOutComments_Multiline", "closeOutLog_Multiline"); }

// Communication log button click handler.
function addCommunication_Button_clicked() {
  addCommunicationToLog(
    "communicationType_TextBox",
    "communicationContact_TextBox",
    "communicationStatus_TextBox",
    "communicationDate_Calendar",
    "communicationComments_Multiline",
    "communicationLog_Multiline"
  );
}
