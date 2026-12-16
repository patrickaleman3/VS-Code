var currentUser = fullNameCalc();

async function form_load(ctrl) {
  await statusBoxDisable("preInvStart_Button", "auditStatus_TextBox", "auditComplete_Calendar");
  
  var ln = await elli.script.getObject("loan");
  await ln.setFields({
    "CX.PCC.CONDS.TRIGGER": "NOW",
    "CX.PC.CONDS.EMAILREQTRIG": "SET"
  });
}

async function emailConds_click() {
  var ln = await elli.script.getObject("loan");
  var [funder, uw, proc, lnNum, bfName, blName] = await Promise.all([
    ln.getField("1857"),
    ln.getField("1411"),
    ln.getField("1409"),
    ln.getField("364"),
    ln.getField("4000"),
    ln.getField("4002")
  ]);

  var borr = await blName.concat(", ", bfName);
  var addrs = await funder.concat(", ", uw, ", ", proc);
  var subj = "Post-Close Conditions Request for: Loan #".concat(lnNum, "; ", borr);
  var body = await ln.getField("CX.PC.CONDS.EMAILREQBODY");

  await window.open("mailto:" + addrs + "?subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(body));
}

function piaCondClrd_Calendar_change() {
  setByUser("piaCondClrd_TextBox", "piaCondClrd_Calendar");
}

function accelAudit_CheckBox_change() {
  addChkBoxDtls("accelAudit_CheckBox", "accelAudit_TextBox", "accelAudit_Calendar");
}

async function commitReady_CheckBox_change() {
  addChkBoxDtls("commitReady_CheckBox", "commitReady_TextBox", "commitReady_Calendar");
}

function pprRcvd_Calendar_change() {
  setByUser("pprRcvd_TextBox", "pprRcvd_Calendar");
}

function pprCondClrd_Calendar_change() {
  setByUser("pprCondClrd_TextBox", "pprCondClrd_Calendar");
}

function pprRevComp_Calendar_change() {
  setByUser("pprRevComp_TextBox", "pprRevComp_Calendar");
}

function pprSub_Calendar_change() {
  setByUser("pprSub_TextBox", "pprSub_Calendar");
}

function pprSecRcvd_Calendar_change() {
  setByUser("pprSecRcvd_TextBox", "pprSecRcvd_Calendar");
}

function pprSecCondClrd_Calendar_change() {
  setByUser("pprSecCondClrd_TextBox", "pprSecCondClrd_Calendar");
}

function pprSecRevComp_Calendar_change() {
  setByUser("pprSecRevComp_TextBox", "pprSecRevComp_Calendar");
}

function pprSecSub_Calendar_change() {
  setByUser("pprSecSub_TextBox", "pprSecSub_Calendar");
}

function SecSignAppvd_change() {
  setByUser("SecSignAppvd_TextBox", "SecSignAppvd_Calendar");
}

function rej1Issued_Calendar_change() {
  setByUser("rej1Issued_TextBox", "rej1Issued_Calendar");
}

function rej2Issued_Calendar_change() {
  setByUser("rej2Issued_TextBox", "rej2Issued_Calendar");
}

function rej3Issued_Calendar_change() {
  setByUser("rej3Issued_TextBox", "rej3Issued_Calendar");
}

function rej1Cleared_Calendar_change() {
  setByUser("rej1Cleared_TextBox", "rej1Cleared_Calendar");
}

function rej2Cleared_Calendar_change() {
  setByUser("rej2Cleared_TextBox", "rej2Cleared_Calendar");
}

function rej3Cleared_Calendar_change() {
  setByUser("rej3Cleared_TextBox", "rej3Cleared_Calendar");
}

async function fullNameCalc() {
  var user = await elli.script.getObject('auth');
  var userObj = await user.getUser();
  var fullName = await userObj.firstName.concat(" ", userObj.lastName);

  var result = fullName;

  return result;
}

function formatDate(inputDate) {
  var dateObj = new Date(inputDate);
  return dateObj.toISOString().slice(0, 10);
}

async function setByUser(recBy, recOn) {
  var [pprRcvdBy, pprRcvdDt] = await Promise.all([
    elli.script.getObject(recBy),
    elli.script.getObject(recOn)
  ]);

  var valDt = await pprRcvdDt.value();
  if (valDt === "") {
    await pprRcvdBy.value("");
  } else {
    await pprRcvdBy.value(currentUser);
  }
}

async function addChkBoxDtls(ctrl1, ctrl2, ctrl3) {
  var [cb, tb, cal] = await Promise.all([
    elli.script.getObject(ctrl1),
    elli.script.getObject(ctrl2),
    elli.script.getObject(ctrl3)
  ]);

  var cbVal = await cb.value();

  if (cbVal) {
    var [dat] = await Promise.all([
      formatDate(Date()),
    ]);
    await Promise.all([
      tb.value(currentUser),
      cal.value(dat)
    ]);
  } else {
    await Promise.all([
      tb.value(""),
      cal.value("")
    ]);
  }
}

/* Commenting out - eFrom code not in use at this time
async function rfcDateToggle() {
  var [auditComp, rfcOVR, rfcDate] = await Promise.all([
    elli.script.getObject("auditStatus_TextBox"),
    elli.script.getObject("commitReady_CheckBox"),
    elli.script.getObject("commitReady_Calendar")
  ]);

  var auditVal = await auditComp.value();
  var rfcVal = await rfcOVR.value();
  var rfcDtVal = await rfcDate.value();

  if (rfcDtVal != "" && auditVal != "Audit Complete" && !rfcVal) {
    window.alert("Audit Status must be 'Audit Complete' or Ready for Commitment Override must be checked in order to add a date.");
    rfcDate.value("");
  }
}
*/

async function cbSetByUser(cb1, tb1) {
  var [cBox, tBox] = await Promise.all([
    elli.script.getObject(cb1),
    elli.script.getObject(tb1)
  ]);

  var cBoxVal = await cBox.value();

  if (cBoxVal) {
    tBox.value(currentUser);
  } else {
    tBox.value("");
  }
}

async function statusBoxDisable(buttonId, statusId, calendarId) {
  var auditStatusButton = await elli.script.getObject(buttonId);
  var auditStatusTB = await elli.script.getObject(statusId);
  var auditCompleteCal = await elli.script.getObject(calendarId);
  var tbValue = await auditStatusTB.value();

  console.log("Status: ", tbValue);

  if (tbValue !== "" && tbValue !== undefined && tbValue !== null) {
    await auditStatusButton.disabled(true);
    await auditCompleteCal.disabled(false);
  }
}