var currentUser = fullNameCalc();

// Initialize form behavior when the form loads.
async function form_load() {
  await statusBoxDisable("preInvStart_Button", "auditStatus_TextBox", "auditComplete_Calendar");

  const ln = await elli.script.getObject("loan");
  await ln.setFields({
    "CX.PCC.CONDS.TRIGGER": "NOW",
    "CX.PC.CONDS.EMAILREQTRIG": "SETLD"
  });
}

// Open the email request for post-close conditions.
async function emailConds_click() {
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

// Calendar change handlers.
function piaCondClrd_Calendar_change()    { setByUser("piaCondClrd_TextBox",    "piaCondClrd_Calendar"); }
function pprRcvd_Calendar_change()        { setByUser("pprRcvd_TextBox",        "pprRcvd_Calendar"); }
function pprCondClrd_Calendar_change()    { setByUser("pprCondClrd_TextBox",    "pprCondClrd_Calendar"); }
function pprRevComp_Calendar_change()     { setByUser("pprRevComp_TextBox",     "pprRevComp_Calendar"); }
function pprSub_Calendar_change()         { setByUser("pprSub_TextBox",         "pprSub_Calendar"); }
function pprSecRcvd_Calendar_change()     { setByUser("pprSecRcvd_TextBox",     "pprSecRcvd_Calendar"); }
function pprSecCondClrd_Calendar_change() { setByUser("pprSecCondClrd_TextBox", "pprSecCondClrd_Calendar"); }
function pprSecRevComp_Calendar_change()  { setByUser("pprSecRevComp_TextBox",  "pprSecRevComp_Calendar"); }
function pprSecSub_Calendar_change()      { setByUser("pprSecSub_TextBox",      "pprSecSub_Calendar"); }
function SecSignAppvd_change()            { setByUser("SecSignAppvd_TextBox",   "SecSignAppvd_Calendar"); }
function rej1Issued_Calendar_change()     { setByUser("rej1Issued_TextBox",     "rej1Issued_Calendar"); }
function rej2Issued_Calendar_change()     { setByUser("rej2Issued_TextBox",     "rej2Issued_Calendar"); }
function rej3Issued_Calendar_change()     { setByUser("rej3Issued_TextBox",     "rej3Issued_Calendar"); }
function rej1Cleared_Calendar_change()    { setByUser("rej1Cleared_TextBox",    "rej1Cleared_Calendar"); }
function rej2Cleared_Calendar_change()    { setByUser("rej2Cleared_TextBox",    "rej2Cleared_Calendar"); }
function rej3Cleared_Calendar_change()    { setByUser("rej3Cleared_TextBox",    "rej3Cleared_Calendar"); }

// Checkbox change handlers.
function accelAudit_CheckBox_change()  { addChkBoxDtls("accelAudit_CheckBox",  "accelAudit_TextBox",  "accelAudit_Calendar"); }
function commitReady_CheckBox_change() { addChkBoxDtls("commitReady_CheckBox", "commitReady_TextBox", "commitReady_Calendar"); }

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
  // Clear textBox if date is empty, null, or blank; otherwise set to current user
  var isEmpty = !dateVal || (typeof dateVal === 'string' && dateVal.trim() === "");
  var userValue = "";

  if (!isEmpty) {
    userValue = await currentUser;
  }

  await textBox.value(userValue);
}

// Stamp the user and date when a checkbox is toggled.
async function addChkBoxDtls(ctrl1, ctrl2, ctrl3) {
  var [cb, tb, cal] = await Promise.all([
    elli.script.getObject(ctrl1),
    elli.script.getObject(ctrl2),
    elli.script.getObject(ctrl3)
  ]);

  if (await cb.value()) {
    await Promise.all([
      tb.value(await currentUser),
      cal.value(formatDate(Date()))
    ]);
  } else {
    await Promise.all([
      tb.value(""),
      cal.value("")
    ]);
  }
}

// Stamp the current user when a checkbox is toggled.
async function cbSetByUser(cb1, tb1) {
  var [cBox, tBox] = await Promise.all([
    elli.script.getObject(cb1),
    elli.script.getObject(tb1)
  ]);

  var isChecked = await cBox.value();
  var userValue = "";

  if (isChecked) {
    userValue = await currentUser;
  }

  await tBox.value(userValue);
}

// Disable the audit controls when the audit is already complete.
async function statusBoxDisable(buttonId, statusId, calendarId) {
  var [button, statusTB, completeCal] = await Promise.all([
    elli.script.getObject(buttonId),
    elli.script.getObject(statusId),
    elli.script.getObject(calendarId)
  ]);

  var tbValue = await statusTB.value();
  console.log("Status: ", tbValue);

  if (tbValue) {
    await Promise.all([
      button.disabled(true),
      completeCal.disabled(false)
    ]);
  }
}
