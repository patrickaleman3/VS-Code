var currentUser = fullNameCalc();

// Initialize form behavior when the form loads.
async function form_load() {
  const ln = await elli.script.getObject("loan");
  await ln.setFields({
    "CX.PCC.CONDS.TRIGGER": "NOW",
    "CX.PC.CONDS.EMAILREQTRIG": "SETPC"
  });

  await statusBoxDisable("fhaStart_Button", "fhaStatus_TextBox");
}

// Open the email request for post-close conditions.
async function openCondsEmail() {
  const ln = await elli.script.getObject("loan");
  var [funder, uw, proc, lnNum, bfName, blName] = await Promise.all([
    ln.getField("1857"),
    ln.getField("1411"),
    ln.getField("1409"),
    ln.getField("364"),
    ln.getField("4000"),
    ln.getField("4002")
  ]);

  var borr = blName.concat(", ", bfName);
  var addrs = funder.concat(", ", uw, ", ", proc);
  var subj = "Post-Close Conditions Request for: Loan #".concat(lnNum, "; ", borr);
  var body = await ln.getField("CX.PC.CONDS.EMAILREQBODY");
  var bodyText = body || "";

  window.open("mailto:" + addrs + "?subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(bodyText));
}

// Button click handlers.
function binderApproved_Button_clicked() { onButtonClick("binderApproved_TextBox", "binderApproved_Calendar"); }
function emailConds_Button_clicked()     { openCondsEmail(); }

// Calendar change handlers.
function nor3Response_Calendar_change()   { evalNorStatus(); }
function nor3Condition_Calendar_change()  { evalNorStatus(); }
function nor3Issued_Calendar_change()     { evalNorStatus(); }
function nor2Response_Calendar_change()   { evalNorStatus(); }
function nor2Condition_Calendar_change()  { evalNorStatus(); }
function nor2Issued_Calendar_change()     { evalNorStatus(); }
function nor1Response_Calendar_change()   { evalNorStatus(); }
function nor1Condition_Calendar_change()  { evalNorStatus(); }
function nor1Issued_Calendar_change()     { evalNorStatus(); }
function binderApproved_Calendar_change() { setByUser("binderApproved_TextBox", "binderApproved_Calendar"); }
function condsCleared_Calendar_change()   { setByUser("condsCleared_TextBox",   "condsCleared_Calendar"); }
function fhaCatalyst_Calendar_change()    { setByUser("fhaCatalyst_TextBox",    "fhaCatalyst_Calendar"); }
function micFiled_Calendar_change()       { setByUser("micFiled_TextBox",       "micFiled_Calendar"); }
function micConfirmed_Calendar_change()   { setByUser("micConfirmed_TextBox",   "micConfirmed_Calendar"); }
function rejIssued1_Calendar_change()     { setByUser("rejIssued1_TextBox",     "rejIssued1_Calendar"); }
function rejIssued2_Calendar_change()     { setByUser("rejIssued2_TextBox",     "rejIssued2_Calendar"); }
function rejIssued3_Calendar_change()     { setByUser("rejIssued3_TextBox",     "rejIssued3_Calendar"); }
function pcCleared1_Calendar_change()     { setByUser("pcCleared1_TextBox",     "pcCleared1_Calendar"); }
function pcCleared2_Calendar_change()     { setByUser("pcCleared2_TextBox",     "pcCleared2_Calendar"); }
function pcCleared3_Calendar_change()     { setByUser("pcCleared3_TextBox",     "pcCleared3_Calendar"); }

// Checkbox change handlers.
function secSignReq_CheckBox_change()  { onCheckboxChange("secSignReq_CheckBox",  "secSignReq_TextBox",  "secSignReq_Calendar"); }
function secSignComp_CheckBox_change() { onCheckboxChange("secSignComp_CheckBox", "secSignComp_TextBox", "secSignComp_Calendar"); }

// Get the current user's full name.
async function fullNameCalc() {
  const user = await elli.script.getObject('auth');
  var userObj = await user.getUser();
  return userObj.firstName.concat(" ", userObj.lastName);
}

// Format a date for calendar fields.
function formatDate(inputDate) {
  return new Date(inputDate).toISOString().slice(0, 10);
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

// Stamp the user and date when a checkbox is toggled.
async function onCheckboxChange(checkboxId, textBoxId, calendarId) {
  var [checkbox, textBox, calendar] = await Promise.all([
    elli.script.getObject(checkboxId),
    elli.script.getObject(textBoxId),
    elli.script.getObject(calendarId)
  ]);

  if (await checkbox.value()) {
    await Promise.all([
      textBox.value(await currentUser),
      calendar.value(formatDate(Date()))
    ]);
  } else {
    await Promise.all([
      textBox.value(""),
      calendar.value("")
    ]);
  }
}

// Stamp the current user and today's date when a button is clicked.
async function onButtonClick(textBoxId, calendarId) {
  var [textBox, calendar] = await Promise.all([
    elli.script.getObject(textBoxId),
    elli.script.getObject(calendarId)
  ]);

  await Promise.all([
    textBox.value(await currentUser),
    calendar.value(formatDate(Date()))
  ]);
}

// Evaluate the 9 NOR date calendars and set norStatus_Drodown to the label
// of the most recent date. Priority order breaks ties — first entry in the list wins.
async function evalNorStatus() {
  const calendars = [
    { id: "nor3Response_Calendar",  label: "Responded to HUD" },
    { id: "nor3Condition_Calendar", label: "Conds Requested"  },
    { id: "nor3Issued_Calendar",    label: "Received"         },
    { id: "nor2Response_Calendar",  label: "Responded to HUD" },
    { id: "nor2Condition_Calendar", label: "Conds Requested"  },
    { id: "nor2Issued_Calendar",    label: "Received"         },
    { id: "nor1Response_Calendar",  label: "Responded to HUD" },
    { id: "nor1Condition_Calendar", label: "Conds Requested"  },
    { id: "nor1Issued_Calendar",    label: "Received"         }
  ];

  var calObjects = await Promise.all(calendars.map(c => elli.script.getObject(c.id)));
  var dateValues = await Promise.all(calObjects.map(obj => obj.value()));

  var statusDD = await elli.script.getObject("norStatus_Drodown");

  var bestIndex = -1;
  var bestDate  = "";

  for (var i = 0; i < dateValues.length; i++) {
    var d = (dateValues[i] || "").toString().trim();
    if (!d) continue;
    // Strictly greater keeps the first occurrence when dates are equal (priority wins).
    if (bestIndex === -1 || d > bestDate) {
      bestDate  = d;
      bestIndex = i;
    }
  }

  if (bestIndex === -1) {
    await statusDD.value("");
  } else {
    await statusDD.value(calendars[bestIndex].label);
  }
}

// Disable the start button when the status is already set.
async function statusBoxDisable(buttonId, statusId) {
  var [button, statusTB] = await Promise.all([
    elli.script.getObject(buttonId),
    elli.script.getObject(statusId)
  ]);

  var tbValue = await statusTB.value();
  console.log("Status: ", tbValue);

  if (tbValue) {
    await button.disabled(true);
  }
}
