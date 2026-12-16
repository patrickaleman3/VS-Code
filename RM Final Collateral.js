var currentUser = fullNameCalc();

// Initialize form behavior when the form loads.
async function form_load() {
  const ln = await elli.script.getObject("loan");
  var pstate = await ln.getField("14");

  var [gb1, gb2] = await Promise.all([
    elli.script.getObject("aom_GroupBox"),
    elli.script.getObject("aom2_GroupBox")
  ]);

  if (pstate != "ME") {
    await Promise.all([
      Toggle_Visible(gb1),
      Toggle_Visible(gb2)
    ]);
  }

  await ln.setFields({
    "CX.TRAIL.DOTSTATUS.SET": "SET",
    "CX.TRAIL.AOMSTATUS.SET": "SET",
    "CX.TRAIL.FTPSTATUS.SET": "SET",
    "CX.TRAIL.DOT.EMAILTRIG": "SET",
    "CX.TRAIL.AOM.EMAILTRIG": "SET",
    "CX.TRAIL.FTP.EMAILTRIG": "SET"
  });

  await ln.setFields({
    "CX.TRAIL.DOTSTATUS.SET": "",
    "CX.TRAIL.AOMSTATUS.SET": "",
    "CX.TRAIL.FTPSTATUS.SET": "",
    "CX.TRAIL.DOT.EMAILTRIG": "",
    "CX.TRAIL.AOM.EMAILTRIG": "",
    "CX.TRAIL.FTP.EMAILTRIG": ""
  });

  var [noFeeCB, recFeeTB] = await Promise.all([
    elli.script.getObject("noFees_CheckBox"),
    elli.script.getObject("recFee_TextBox")
  ]);

  if (await noFeeCB.value()) {
    await recFeeTB.disabled(true);
  }

  await Promise.all([
    statusBoxDisable("fcStart_Button",  "fcStatus_TextBox"),
    statusBoxDisable("ftpStart_Button", "ftpStatus_TextBox"),
    statusBoxDisable("aomStart_Button", "aomStatus_TextBox")
  ]);
}

// Email button click handlers.
async function emailTitleDOT_button_click() {
  const ln = await elli.script.getObject("loan");
  var [addr, titleNo, bfName, blName] = await Promise.all([
    ln.getField("88"),
    ln.getField("187"),
    ln.getField("4000"),
    ln.getField("4002")
  ]);

  var borr = blName.concat(", ", bfName);
  var subj = "Important Request for Recorded Security Instrument on Policy #".concat(titleNo, " for ", borr);
  var body = await ln.getField("CX.TRAIL.DOT.EMAILBODY");
  var bodyText = body || "";

  if (!addr) {
    window.alert("There is no email address input for the Title Company. Add that before proceeding.");
  } else {
    window.open("mailto:" + addr + "?subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(bodyText));
  }
}

async function emailTitleAOM_button_click() {
  const ln = await elli.script.getObject("loan");
  var [addr, titleNo, bfName, blName] = await Promise.all([
    ln.getField("88"),
    ln.getField("187"),
    ln.getField("4000"),
    ln.getField("4002")
  ]);

  var borr = blName.concat(", ", bfName);
  var subj = "Important Request for Recorded Assignment of Mortgage on Policy #".concat(titleNo, " for ", borr);
  var body = await ln.getField("CX.TRAIL.AOM.EMAILBODY");
  var bodyText = body || "";

  if (!addr) {
    window.alert("There is no email address input for the Title Company. Add that before proceeding.");
  } else {
    window.open("mailto:" + addr + "?subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(bodyText));
  }
}

async function emailTitleFTP_button_click() {
  const ln = await elli.script.getObject("loan");
  var [addr, titleNo, bfName, blName] = await Promise.all([
    ln.getField("88"),
    ln.getField("187"),
    ln.getField("4000"),
    ln.getField("4002")
  ]);

  var borr = blName.concat(", ", bfName);
  var subj = "Important Request for Final Title Policy on Policy #".concat(titleNo, " for ", borr);
  var body = await ln.getField("CX.TRAIL.FTP.EMAILBODY");
  var bodyText = body || "";

  if (!addr) {
    window.alert("There is no email address input for the Title Company. Add that before proceeding.");
  } else {
    window.open("mailto:" + addr + "?subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(bodyText));
  }
}

// Second-level review button handlers.
async function SecLevel_Req_button_click()  { await SecondLevelReviewLog("SecLevel_Req_TextBox"); }
async function SecLevel_Esc_button_click()  { await SecondLevelReviewLog("SecLevel_Esc_TextBox"); }
async function SecLevel_Comp_button_click() { await SecondLevelReviewLog("SecLevel_Comp_TextBox"); }

// DOT calendar change handlers.
async function dotClear_change() {
  await setByUser("dotClear_TextBox", "dotClear_Calendar");
  await collateralStatus_Trigger(1);
}

async function dotCorrReqd_change() {
  await setByUser("dotCorrReqd_TextBox", "dotCorrReqd_Calendar");
  await collateralStatus_Trigger(1);
}

async function dotCorrReqst_change() {
  await setByUser("dotCorrReqst_TextBox", "dotCorrReqst_Calendar");
  await collateralStatus_Trigger(1);
}

async function dotCorrRecvd_change() {
  await setByUser("dotCorrRecvd_TextBox", "dotCorrRecvd_Calendar");
  await collateralStatus_Trigger(1);
}

async function dotCorrShpd_change() {
  await setByUser("dotCorrShpd_TextBox", "dotCorrShpd_Calendar");
  await collateralStatus_Trigger(1);
}

// AOM calendar change handlers.
async function aomClear_change() {
  await setByUser("aomClear_TextBox", "aomClear_Calendar");
  await collateralStatus_Trigger(2);
}

async function aomCorrReqd_Calendar_change() {
  await setByUser("aomCorrReqd_TextBox", "aomCorrReqd_Calendar");
  await collateralStatus_Trigger(2);
}

async function aomCorrReqst_Calendar_change() {
  await setByUser("aomCorrReqst_TextBox", "aomCorrReqst_Calendar");
  await collateralStatus_Trigger(2);
}

async function aomCorrRecvd_Calendar_change() {
  await setByUser("aomCorrRecvd_TextBox", "aomCorrRecvd_Calendar");
  await collateralStatus_Trigger(2);
}

async function aomCorrShpd_Calendar_change() {
  await setByUser("aomCorrShpd_TextBox", "aomCorrShpd_Calendar");
  await collateralStatus_Trigger(2);
}

// FTP calendar change handlers.
async function ftpClear_change() {
  await setByUser("ftpClear_TextBox", "ftpClear_Calendar");
  await collateralStatus_Trigger(3);
}

async function ftpCorrReqd_Calendar_change() {
  await setByUser("ftpCorrReqd_TextBox", "ftpCorrReqd_Calendar");
  await collateralStatus_Trigger(3);
}

async function ftpCorrReqst_Calendar_change() {
  await setByUser("ftpCorrReqst_TextBox", "ftpCorrReqst_Calendar");
  await collateralStatus_Trigger(3);
}

async function ftpCorrRecvd_Calendar_change() {
  await setByUser("ftpCorrRecvd_TextBox", "ftpCorrRecvd_Calendar");
  await collateralStatus_Trigger(3);
}

async function ftpCorrShpd_Calendar_change() {
  await setByUser("ftpCorrShpd_TextBox", "ftpCorrShpd_Calendar");
  await collateralStatus_Trigger(3);
}

// Fee field change handlers.
async function recFee_TextBox_change() {
  var [noFeeCB, recFeeTB] = await Promise.all([
    elli.script.getObject("noFees_CheckBox"),
    elli.script.getObject("recFee_TextBox")
  ]);

  var feeVal = await recFeeTB.value();
  var isChecked = await noFeeCB.value();

  if (feeVal > 0 && isChecked) {
    await noFeeCB.value("");
  }
}

async function noFees_change() {
  var [noFeeCB, recFeeTB] = await Promise.all([
    elli.script.getObject("noFees_CheckBox"),
    elli.script.getObject("recFee_TextBox")
  ]);

  var feeVal = await recFeeTB.value();
  var isChecked = await noFeeCB.value();

  if (feeVal > 0 && isChecked) {
    if (confirm("This will clear the Fee Verified on Instrument value input.  Click OK to proceed or cancel.")) {
      await recFeeTB.value(0);
    } else {
      await noFeeCB.value("");
    }
  }

  if (isChecked) {
    await recFeeTB.disabled(true);
  } else {
    await recFeeTB.disabled(false);
  }
}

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

// Toggle the visibility of a group box control.
async function Toggle_Visible(handle) {
  var visible = await handle.visible();
  handle.visible(!visible);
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

// Disable a start button when the status is already set.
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

// Trigger a collateral status field update.
async function collateralStatus_Trigger(option) {
  const ln = await elli.script.getObject("loan");

  switch (option) {
    case 1:
      await ln.setFields({ "CX.TRAIL.DOTSTATUS.SET": "SET" });
      await ln.setFields({ "CX.TRAIL.DOTSTATUS.SET": "" });
      break;

    case 2:
      await ln.setFields({ "CX.TRAIL.AOMSTATUS.SET": "SET" });
      await ln.setFields({ "CX.TRAIL.AOMSTATUS.SET": "" });
      break;

    case 3:
      await ln.setFields({ "CX.TRAIL.FTPSTATUS.SET": "SET" });
      await ln.setFields({ "CX.TRAIL.FTPSTATUS.SET": "" });
      break;
  }
}

// Stamp the current date and time for second-level review.
async function SecondLevelReviewLog(handle) {
  var reqTB = await elli.script.getObject(handle);
  var dtNow = new Date();
  var options = {
    day: 'numeric',
    month: 'numeric',
    year: 'numeric',
    hour: 'numeric',
    minute: 'numeric',
    second: 'numeric',
    timeZone: 'America/Los_Angeles'
  };

  var currDateTime = dtNow.toLocaleString('en-US', options);
  await reqTB.value(currDateTime);
}
