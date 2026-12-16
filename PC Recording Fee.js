var currentUser = fullNameCalc();

// Initialize form controls on load.
async function form_load() {
  var [noFeeCB, recFeeTB] = await Promise.all([
    elli.script.getObject("noFees_CheckBox"),
    elli.script.getObject("recFee_TextBox")
  ]);

  if (await noFeeCB.value()) {
    await recFeeTB.disabled(true);
  }

  var [startBy, endBy] = await Promise.all([
    elli.script.getObject("startAuditBy_TextBox"),
    elli.script.getObject("endAuditBy_TextBox")
  ]);

  var [startByVal, endByVal] = await Promise.all([
    startBy.value(),
    endBy.value()
  ]);

  if (startByVal === "<Automation> User") { await startBy.value(await currentUser); }
  if (endByVal   === "<Automation> User") { await endBy.value(await currentUser); }

  await statusBoxDisable("recFeeStart_Button", "recFeeStatus_TextBox");
}

// Button click handlers.
async function sendEmail_Button_click() {
  const ln = await elli.script.getObject("loan");
  var [lnNum, eAddr, street, city, state, zip, titleNo, refund] = await Promise.all([
    ln.getField("364"),
    ln.getField("88"),
    ln.getField("11"),
    ln.getField("12"),
    ln.getField("14"),
    ln.getField("15"),
    ln.getField("187"),
    ln.getField("CX.RECORDINGFEEREFUNDDUE")
  ]);

  var USDollar = new Intl.NumberFormat('en-US', {
    style: 'currency',
    currency: 'USD',
  });

  var refundFormatted = USDollar.format(refund);
  var subj = "Loan #: ".concat(lnNum, "; Settlement Agent File Number: ", titleNo, "; Property Address: ", street, ", ", city, ", ", state, " ", zip);
  var line1 = "The amount charged for the Recorded Security Instrument at Settlement exceeds the amount charged by the County Recorder, in the amount of ".concat(refundFormatted, ".");
  var line2 = "Please provide evidence of refund to RecordingFeeRefund@carringtonms.com.";
  var body = line1.concat("\n", line2);

  if (!eAddr) {
    window.alert("There is no email address input for the Title Company. Add that before proceeding.");
  } else {
    window.open("mailto:" + eAddr + "?subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(body));
  }
}

// Change handlers.
async function noFees_change() {
  var [noFeeCB, recFeeTB] = await Promise.all([
    elli.script.getObject("noFees_CheckBox"),
    elli.script.getObject("recFee_TextBox")
  ]);

  var [val1, val2] = await Promise.all([
    noFeeCB.value(),
    recFeeTB.value()
  ]);

  if (val2 > 0 && val1) {
    if (confirm("This will clear the Fee Verified on Instrument value input.  Click OK to proceed or cancel.")) {
      await recFeeTB.value(0);
    } else {
      await noFeeCB.value("");
    }
  }

  if (val1) {
    await recFeeTB.disabled(true);
  } else {
    await recFeeTB.disabled(false);
  }

  calcRefundDue();
}

async function recFeeVerified_change() {
  var [noFeeCB, recFeeTB] = await Promise.all([
    elli.script.getObject("noFees_CheckBox"),
    elli.script.getObject("recFee_TextBox")
  ]);

  var [val1, val2] = await Promise.all([
    noFeeCB.value(),
    recFeeTB.value()
  ]);

  if (val2 > 0 && val1) {
    await noFeeCB.value("");
  }

  calcRefundDue();
}

function otherRecFee_change() { calcRefundDue(); }
function titleEscrow_change() { calcRefundDue(); }

// Calendar change handlers.
function refundReq_change()         { setByUser("refundReqBy_TextBox",     "refundReq_Calendar"); }
function prOrCheckDt_change()       { setByUser("refundReqSentBy_TextBox", "prOrCheckDt_Calendar"); }
function endAudit_Calendar_change() { setByUser("endAuditBy_TextBox",      "endAudit_Calendar"); }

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

// Recalculate the refund due based on charged and verified fee amounts.
async function calcRefundDue() {
  var [recFeeCharged, recFee, otherRecFee, titleEscrowFee, refundDue] = await Promise.all([
    elli.script.getObject("recFeeCharged_TextBox"),
    elli.script.getObject("recFee_TextBox"),
    elli.script.getObject("otherRecFee_TextBox"),
    elli.script.getObject("titleEscrow_TextBox"),
    elli.script.getObject("refundDue_TextBox")
  ]);

  var [valFee, val1Fee, val2Fee, val3Fee] = await Promise.all([
    recFeeCharged.value(),
    recFee.value(),
    otherRecFee.value(),
    titleEscrowFee.value()
  ]);

  valFee  = valFee  || 0;
  val1Fee = val1Fee || 0;
  val2Fee = val2Fee || 0;
  val3Fee = val3Fee || 0;

  var refDue = valFee - (val1Fee + val2Fee + val3Fee);

  if (refDue > 0) {
    await refundDue.value(refDue);
  } else {
    await refundDue.value("0");
  }
}

// Disable the start button when the audit status is already set.
async function statusBoxDisable(buttonId, statusId) {
  var [auditStatusButton, auditStatusTB] = await Promise.all([
    elli.script.getObject(buttonId),
    elli.script.getObject(statusId)
  ]);

  var tbValue = await auditStatusTB.value();
  console.log("Status: ", tbValue);

  if (tbValue && tbValue !== "Instrument Validation Complete") {
    await auditStatusButton.disabled(true);
  }
}

// Toggle the enabled state of a control.
async function Toggle_Enable(handle) {
  var enable = await handle.enabled();
  await handle.enabled(!enable);
}
