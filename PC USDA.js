var currentUser = fullNameCalc();

// Get the current user's full name.
async function fullNameCalc() {
  const user = await elli.script.getObject('auth');
  var userObj = await user.getUser();
  return userObj.firstName.concat(" ", userObj.lastName);
}

// Initialize form behavior when the form loads.
async function form_load() {
  const ln = await elli.script.getObject("loan");
  await ln.setFields({
    "CX.PCC.CONDS.TRIGGER": "NOW",
    "CX.PC.CONDS.EMAILREQTRIG": "SETPC"
  });

  await statusBoxDisable("usdaStart_Button", "usdaStatus_TextBox");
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

// Calendar change handlers.
function condsCleared_Calendar_change()     { setByUser("condsCleared_TextBox",    "condsCleared_Calendar"); }
function micFiled_Calendar_change()         { setByUser("micFiled_TextBox",        "micFiled_Calendar"); }
function micConfirmed_Calendar_change()     { setByUser("micConfirmed_TextBox",    "micConfirmed_Calendar"); }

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
