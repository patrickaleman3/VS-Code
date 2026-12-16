var currentUser = fullNameCalc();

// Initialize form behavior when the form loads.
async function form_load() {
  await statusBoxDisable("icStart_Button", "icStatus_TextBox");

  const ln = await elli.script.getObject("loan");
  await ln.setFields({
    "CX.PCC.CONDS.TRIGGER": "NOW",
    "CX.RM.CONDS.EMAILREQTRIG": "SET"
  });
}

// Button click handlers.
function closingDocsData_Button_click() { openModal('Closing Document Data'); }
function allongeToNote_Button_click()   { openModal('Allonge to Note'); }

// Calendar change handlers.
function pkgRecvd_change()      { setByUser("pkgRecvd_TextBox",      "pkgRecvd_Calendar"); }
function pkgScan_change()       { setByUser("pkgScan_TextBox",       "pkgScan_Calendar"); }
function appvdDelivery_change() { setByUser("appvdDelivery_TextBox", "appvdDelivery_Calendar"); }
function shipCust_change()      { setByUser("shipCust_TextBox",      "shipCust_Calendar"); }
function rmOrdered_change()     { setByUser("rmOrdered_TextBox",     "rmOrdered_Calendar"); }

// Get the current user's full name.
async function fullNameCalc() {
  const user = await elli.script.getObject('auth');
  var userObj = await user.getUser();
  return userObj.firstName.concat(" ", userObj.lastName);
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

// Open a modal form by name.
async function openModal(modalName) {
  var app = await elli.script.getObject("application");

  var modalOptions = {
    type: "form",
    size: "lg",
    name: modalName,
    showFooter: true,
    formType: "CUSTOM_FORM"
  };

  await app.openModal(modalOptions);
}

// Open the email request for RM conditions.
async function emailCondsReq() {
  const ln = await elli.script.getObject("loan");
  var [funder, lnNum, bfName, blName, sAgent, sAgentEmail] = await Promise.all([
    ln.getField("1857"),
    ln.getField("364"),
    ln.getField("4000"),
    ln.getField("4002"),
    ln.getField("610"),
    ln.getField("87")
  ]);

  var sCompanyEmail;

  if (sAgent.toLowerCase().includes("vylla")) {
    sCompanyEmail = "postclose@vylla.com";
  } else if (sAgent.toLowerCase().includes("cusa") || sAgent.toLowerCase().includes("closing u")) {
    sCompanyEmail = "qcdept@closingusa.com";
  } else {
    sCompanyEmail = sAgentEmail;
  }

  var borr = blName.concat(", ", bfName);
  var addrs = funder.concat(", ", sCompanyEmail);
  var emailCC = "SecondaryCollateral@carringtonms.com";
  var subj = "Post-Close Conditions Request for: Loan #".concat(lnNum, "; ", borr);
  var body = await ln.getField("CX.RM.CONDS.EMAILREQBODY");
  var bodyText = body || "";

  window.open("mailto:" + addrs + "?cc=" + encodeURIComponent(emailCC) + "&subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(bodyText));
}
