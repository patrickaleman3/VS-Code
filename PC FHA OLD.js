// Resolved on load — user data fetched immediately with error handling
var currentUser = (async () => {
  try {
    return await fullNameCalc();
  } catch (error) {
    console.error('Failed to fetch current user:', error);
    return 'Unknown User';
  }
})();

// ─── Form Initialization ───────────────────────────────────────────────────────
// Runs on form open: triggers condition and email-request field updates on the loan
// to grab latest conditions and pertinent fields via Encompass business rules.
async function form_load() {
  var ln = await elli.script.getObject("loan");
  await ln.setFields({
    "CX.PCC.CONDS.TRIGGER": "NOW",
    "CX.PC.CONDS.EMAILREQTRIG": "SET"
  });
}

// ─── Utility: Stamp User on Calendar Change ────────────────────────────────────
// When a calendar field is populated, writes the current user into the paired
// TextBox to record who entered the date. Clears the TextBox if the date is removed.
async function setByUser(textBoxId, calendarId) {
  var [textBox, calendar] = await Promise.all([
    elli.script.getObject(textBoxId),
    elli.script.getObject(calendarId)
  ]);

  var dateVal = await calendar.value();
  // Clear textBox if date is empty, null, or blank; otherwise set to current user
  var isEmpty = !dateVal || (typeof dateVal === 'string' && dateVal.trim() === "");
  await textBox.value(isEmpty ? "" : await currentUser);
}

// ─── Utility: Get Current User's Full Name ─────────────────────────────────────
// Fetches the logged-in user's first and last name from the Encompass auth object.
async function fullNameCalc() {
  var user = await elli.script.getObject('auth');
  var userObj = await user.getUser();
  return userObj.firstName.concat(" ", userObj.lastName);
}

// ─── Utility: Format Date ──────────────────────────────────────────────────────
// Converts a date value to YYYY-MM-DD string format.
function formatDate(inputDate) {
  return new Date(inputDate).toISOString().slice(0, 10);
}

// ─── Checkbox Change Handler ──────────────────────────────────────────────────
// Handles checkbox clicks: populates user and date on check, clears on uncheck.
async function onCheckboxChange(checkboxId, textBoxId, calendarId) {
  var [checkbox, textBox, calendar] = await Promise.all([
    elli.script.getObject(checkboxId),
    elli.script.getObject(textBoxId),
    elli.script.getObject(calendarId)
  ]);

  var isChecked = await checkbox.value();

  if (isChecked) {
    await textBox.value(await currentUser);
    await calendar.value(formatDate(new Date()));
  } else {
    await textBox.value("");
    await calendar.value("");
  }
}

// ─── Button Click Handler ──────────────────────────────────────────────────────
// Populates a TextBox with current user and Calendar with today's date on button click.
// Subsequent clicks do not clear the values.
async function onButtonClick(textBoxId, calendarId) {
  var [textBox, calendar] = await Promise.all([
    elli.script.getObject(textBoxId),
    elli.script.getObject(calendarId)
  ]);

  await textBox.value(await currentUser);
  await calendar.value(formatDate(new Date()));
}

// ─── Calendar Change Handlers ──────────────────────────────────────────────────
// Each handler fires when a calendar field changes. They all call setByUser(),
// which stamps the current user's name into the paired TextBox, or clears it
// if the date is removed.
function binderApproved_Calendar_change() { setByUser("binderApproved_TextBox", "binderApproved_Calendar"); }
function condsCleared_Calendar_change()   { setByUser("condsCleared_TextBox",   "condsCleared_Calendar");   }
function fhaCatalyst_Calendar_change()    { setByUser("fhaCatalyst_TextBox",    "fhaCatalyst_Calendar");    }
function micFiled_Calendar_change()       { setByUser("micFiled_TextBox",       "micFiled_Calendar");       }
function micConfirmed_Calendar_change()   { setByUser("micConfirmed_TextBox",   "micConfirmed_Calendar");   }
function rejIssued1_Calendar_change()     { setByUser("rejIssued1_TextBox",     "rejIssued1_Calendar");     }
function rejIssued2_Calendar_change()     { setByUser("rejIssued2_TextBox",     "rejIssued2_Calendar");     }
function rejIssued3_Calendar_change()     { setByUser("rejIssued3_TextBox",     "rejIssued3_Calendar");     }
function pcCleared1_Calendar_change()     { setByUser("pcCleared1_TextBox",     "pcCleared1_Calendar");     }
function pcCleared2_Calendar_change()     { setByUser("pcCleared2_TextBox",     "pcCleared2_Calendar");     }
function pcCleared3_Calendar_change()     { setByUser("pcCleared3_TextBox",     "pcCleared3_Calendar");     }


// ─── Checkbox Change Handlers ─────────────────────────────────────────────────
// Each handler fires when a checkbox field changes. When checked, populates the
// paired TextBox with current user and Calendar with today's date. When unchecked,
// clears both fields.
function secSignReq_CheckBox_change()     { onCheckboxChange("secSignReq_CheckBox",   "secSignReq_TextBox", "secSignReq_Calendar");   }
function secSignComp_CheckBox_change()    { onCheckboxChange("secSignComp_CheckBox",  "secSignComp_TextBox", "secSignComp_Calendar"); }

// ─── Button Click Handlers ────────────────────────────────────────────────────
// Each handler fires when a button is clicked. Populates the paired TextBox with
// current user and Calendar with today's date. Subsequent clicks do not clear values.
function binderApproved_Button_clicked()  { onButtonClick("binderApproved_TextBox",   "binderApproved_Calendar"); }
function emailConds_Button_clicked() { openCondsEmail(); }

// ─── Email Conditions Button ───────────────────────────────────────────────────
// Builds and opens a mailto: link addressed to the funder, underwriter, and processor
// with a pre-filled subject and body pulled from loan fields.
async function openCondsEmail() {
  var ln = await elli.script.getObject("loan");
  var [funder, uw, proc, lnNum, bfName, blName] = await Promise.all([
    ln.getField("1857"),
    ln.getField("1411"),
    ln.getField("1409"),
    ln.getField("364"),
    ln.getField("4000"),
    ln.getField("4002")
  ]);

  var recipients = [funder, uw, proc].filter(email => email).join(", ");
  var borrowerName = `${blName}, ${bfName}`;
  var subject = `Post-Close Conditions Request for: Loan #${lnNum}; ${borrowerName}`;
  var body = await ln.getField("CX.PC.CONDS.EMAILREQBODY");

  window.open(`mailto:${recipients}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`);
}
