var currentUser = fullNameCalc();

// Button click handlers.
function closeOutComments_Button_clicked() { addCommentToLog("closeOutComments_Multiline", "closeOutLog_Multiline"); }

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

// Checkbox change handlers.
function dtDownOrdered_CheckBox_change()  { onCheckboxChange("dtDownOrdered_CheckBox",  "dtDownOrdered_TextBox"); }
function dtDownReceived_CheckBox_change() { onCheckboxChange("dtDownReceived_CheckBox", "dtDownReceived_TextBox"); }
function insOrdered_CheckBox_change()     { onCheckboxChange("insOrdered_CheckBox",     "insOrdered_TextBox"); }
function insReceived_CheckBox_change()    { onCheckboxChange("insReceived_CheckBox",     "insReceived_TextBox"); }

// Calendar change handlers.
function dtDisbursed_Calendar_change()  { setByUser("dtDisbursed_TextBox",  "dtDisbursed_Calendar"); }
function escrowClosed_Calendar_change() { setByUser("escrowClosed_TextBox", "escrowClosed_Calendar"); }

// Get the current user's full name.
async function fullNameCalc() {
  const user = await elli.script.getObject('auth');
  var userObj = await user.getUser();
  return userObj.firstName.concat(" ", userObj.lastName);
}

// Format a date as MM/DD/YYYY.
function formatDateMMDDYYYY(inputDate) {
  var date = new Date(inputDate);
  var month = String(date.getMonth() + 1).padStart(2, '0');
  var day = String(date.getDate()).padStart(2, '0');
  var year = date.getFullYear();
  return month + "/" + day + "/" + year;
}

// Format a date and time in Pacific timezone.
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

// Stamp the current user when a calendar field changes.
async function setByUser(textBoxId, calendarId) {
  var [textBox, calendar] = await Promise.all([
    elli.script.getObject(textBoxId),
    elli.script.getObject(calendarId)
  ]);

  var dateVal = await calendar.value();
  var isEmpty = !dateVal || (typeof dateVal === 'string' && dateVal.trim() === "");
  var userValue = "";

  if (!isEmpty) {
    userValue = await currentUser;
  }

  await textBox.value(userValue);
}

// Stamp the current date and user into the text box when a checkbox is toggled.
async function onCheckboxChange(checkboxId, textBoxId) {
  var [checkbox, textBox] = await Promise.all([
    elli.script.getObject(checkboxId),
    elli.script.getObject(textBoxId)
  ]);

  if (await checkbox.value()) {
    var userName = await currentUser;
    var currentDate = formatDateMMDDYYYY(new Date());
    await textBox.value(currentDate + " " + userName);
  } else {
    await textBox.value("");
  }
}

// Open the Quick Entry - Disbursement Details modal.
async function openQuickEntryDisbursementDetails() {
  var app = await elli.script.getObject("application");

  var modalOptions = {
    type: 'form',
    size: 'lg',
    name: 'Quick Entry - Disbursement Details',
    showFooter: true,
    formType: 'CUSTOM_FORM'
  };

  await app.openModal(modalOptions);
}

// Prepend a timestamped comment entry to the log text box and clear the source.
async function addCommentToLog(sourceTextBoxId, logTextBoxId) {
  var [sourceControl, logControl] = await Promise.all([
    elli.script.getObject(sourceTextBoxId),
    elli.script.getObject(logTextBoxId)
  ]);

  var sourceValue = await sourceControl.value();
  var newComment = (sourceValue == null ? "" : String(sourceValue)).trim();

  if (!newComment) {
    alert("There are no comments to save.");
    return;
  }

  var logValue = await logControl.value();
  var currentLog = (logValue == null ? "" : String(logValue)).trim();
  var dateTime = formatDateTimePacific(new Date());
  var userName = await currentUser;
  var entry = dateTime + " by: " + userName + " - Comments: " + newComment;
  var updatedLog = currentLog ? entry + "\n\n" + currentLog : entry;

  await logControl.value(updatedLog);
  await sourceControl.value("");
}

// Validate required fields and prepend a communication entry to the log.
async function addCommunicationToLog(communicationTypeId, contactId, statusId, communicationDateId, commentsId, logId) {
  var [typeControl, contactControl, statusControl, dateControl, commentsControl, logControl] = await Promise.all([
    elli.script.getObject(communicationTypeId),
    elli.script.getObject(contactId),
    elli.script.getObject(statusId),
    elli.script.getObject(communicationDateId),
    elli.script.getObject(commentsId),
    elli.script.getObject(logId)
  ]);

  var typeValue    = await typeControl.value();
  var contactValue = await contactControl.value();
  var statusValue  = await statusControl.value();
  var dateValue    = await dateControl.value();
  var commentsValue = await commentsControl.value();

  var typeText     = (typeValue    == null ? "" : String(typeValue)).trim();
  var contactText  = (contactValue == null ? "" : String(contactValue)).trim();
  var statusText   = (statusValue  == null ? "" : String(statusValue)).trim();
  var commentsText = (commentsValue == null ? "" : String(commentsValue)).trim();

  var missing = [];
  if (!typeText)                   { missing.push("Communication Type"); }
  if (!dateValue)                  { missing.push("Communication Date"); }
  if (!statusText && !commentsText) { missing.push("Status or Comments"); }

  if (missing.length > 0) {
    alert("Please provide: " + missing.join(", ") + ".");
    return;
  }

  if (!contactText) { contactText = "NA"; }
  if (!statusText)  { statusText  = "See comments"; }

  var logValue = await logControl.value();
  var currentLog = (logValue == null ? "" : String(logValue)).trim();
  var dateTime = formatDateTimePacific(new Date());
  var userName = await currentUser;
  var communicationDate = formatDateMMDDYYYY(new Date(dateValue));
  var entry = dateTime + " by: " + userName +
    " - Type: " + typeText +
    " | Contact: " + contactText +
    " | Communication Date: " + communicationDate +
    " | Status: " + statusText +
    " | Comments: " + commentsText;

  var updatedLog = currentLog ? entry + "\n\n" + currentLog : entry;

  await logControl.value(updatedLog);

  await Promise.all([
    typeControl.value(""),
    contactControl.value(""),
    statusControl.value(""),
    dateControl.value(""),
    commentsControl.value("")
  ]);
}
