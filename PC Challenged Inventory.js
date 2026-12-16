var currentUser = fullNameCalc();

// Initialize form controls on load.
async function form_load() {
  var [ciCB, ciGB, pciCB, pciGB] = await Promise.all([
    elli.script.getObject("ci_Checkbox"),
    elli.script.getObject("ci_GroupBox"),
    elli.script.getObject("pci_Checkbox"),
    elli.script.getObject("pci_GroupBox")
  ]);

  var [ciVal, pciVal] = await Promise.all([
    ciCB.value(),
    pciCB.value()
  ]);

  if (ciVal) {
    await pciGB.disabled(true);
  } else if (pciVal) {
    await ciGB.disabled(true);
  }

  var [preDemandSentCal, preDemandTB] = await Promise.all([
    elli.script.getObject("preDemandSent_Calendar"),
    elli.script.getObject("preDemandDays_TextBox")
  ]);

  if (await preDemandSentCal.value()) {
    await preDemandTB.disabled(false);
  }

  await tbLoadColor();
}

// Button click handlers.
async function suspense_Button_click() {
  var commentsTB = await elli.script.getObject("suspenseComments_MultiTextBox");
  var commentsVal = await commentsTB.value();

  if (!commentsVal || commentsVal.toString().trim() === "") {
    alert("There are no comments to submit.");
    return;
  }

  const ln = await elli.script.getObject("loan");
  await ln.setFields({ "CX.PC.SUSPHIST.TRIGGER": "ADD" });
}

async function corrRep_Button_click() {
  var commentsTB = await elli.script.getObject("corrRepComments_MultiTextBox");
  var commentsVal = await commentsTB.value();

  if (!commentsVal || commentsVal.toString().trim() === "") {
    alert("There are no comments to submit.");
    return;
  }

  const ln = await elli.script.getObject("loan");
  await ln.setFields({ "CX.PC.CORRHIST.TRIGGER": "ADD" });
}

async function legalRef_Button_click() {
  var commentsTB = await elli.script.getObject("legalRefComments_MultiTextBox");
  var commentsVal = await commentsTB.value();

  if (!commentsVal || commentsVal.toString().trim() === "") {
    alert("There are no comments to submit.");
    return;
  }

  const ln = await elli.script.getObject("loan");
  await ln.setFields({ "CX.PC.LEGREFHIST.TRIGGER": "ADD" });
}

async function suspenseHistoryShow_Button_click() {
  var suspenseMulti = await elli.script.getObject("defectHistory_Multi");
  await Toggle_Visible(suspenseMulti);
}

async function repurchaseHistoryShow_Button_click() {
  var repurchaseMulti = await elli.script.getObject("repurchaseHistory_Multi");
  await Toggle_Visible(repurchaseMulti);
}

async function referredHistoryShow_Button_click() {
  var referredMulti = await elli.script.getObject("referredHistory_Multi");
  await Toggle_Visible(referredMulti);
}

// Change handlers.
async function ci_change() {
  var [ciCB, ciCal, ciTB, pciGB] = await Promise.all([
    elli.script.getObject("ci_Checkbox"),
    elli.script.getObject("ci_Calendar"),
    elli.script.getObject("ci_TextBox"),
    elli.script.getObject("pci_GroupBox")
  ]);

  if (await ciCB.value()) {
    await Promise.all([
      pciGB.disabled(true),
      ciCal.value(formatDate(Date())),
      ciTB.value(await currentUser)
    ]);
  } else {
    await pciGB.disabled(false);
  }
}

async function pci_change() {
  var [pciCB, pciCal, pciTB, ciGB] = await Promise.all([
    elli.script.getObject("pci_Checkbox"),
    elli.script.getObject("pci_Calendar"),
    elli.script.getObject("pci_TextBox"),
    elli.script.getObject("ci_GroupBox")
  ]);

  if (await pciCB.value()) {
    await Promise.all([
      ciGB.disabled(true),
      pciCal.value(formatDate(Date())),
      pciTB.value(await currentUser)
    ]);
  } else {
    await ciGB.disabled(false);
  }
}

async function sp_change() {
  var [spCB, spCal, spTB] = await Promise.all([
    elli.script.getObject("sp_Checkbox"),
    elli.script.getObject("sp_Calendar"),
    elli.script.getObject("sp_TextBox")
  ]);

  if (await spCB.value()) {
    await Promise.all([
      spCal.value(formatDate(Date())),
      spTB.value(await currentUser)
    ]);
  }
}

// Calculate bid-based SD loss and apply color coding.
async function bidPrice_change() {
  var [bidTB, sdLossTB, loanAmtTB] = await Promise.all([
    elli.script.getObject("bidPrice_TextBox"),
    elli.script.getObject("sdLoss_TextBox"),
    elli.script.getObject("loanAmt_TextBox")
  ]);

  var [bidValue, lnAmt] = await Promise.all([
    bidTB.value(),
    loanAmtTB.value()
  ]);

  var calc = (100 - bidValue) / 100 * lnAmt;

  await sdLossTB.value(calc);

  if (calc > 0) {
    await sdLossTB.color("#FFC9C9");
  } else if (calc < 0) {
    await sdLossTB.color("#B9F8CF");
  } else {
    await sdLossTB.color("#EBEDF0");
  }
}

// Enable or clear the pre-demand days field based on the sent calendar.
async function preDemandSent_change() {
  var [preDemandSentCal, preDemandDueCal, preDemandTB] = await Promise.all([
    elli.script.getObject("preDemandSent_Calendar"),
    elli.script.getObject("preDemandDue_Calendar"),
    elli.script.getObject("preDemandDays_TextBox")
  ]);

  if (await preDemandSentCal.value()) {
    await preDemandTB.disabled(false);
  } else {
    await preDemandDueCal.value("");
    await preDemandTB.value("");
    await preDemandTB.disabled(true);
  }
}

function srCost_change() { srLoss_calc(); }
function gain_change()   { srLoss_calc(); }

// Calendar change handlers.
function sdDDSubd_change()      { updatedBy("sdDDSubd_Calendar",      "sdDDSubdBy_TextBox"); }
function defectUpdated_change() { updatedBy("defectUpdated_Calendar",  "defectUpdated_TextBox"); }
function craComplete_change()   { updatedBy("craComplete_Calendar",    "craComplete_TextBox"); }
function craUWComplete_change() { updatedBy("craUWComplete_Calendar",  "craUWComplete_TextBox"); }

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

// Stamp the current user into the text box when the calendar changes to a non-empty value.
async function updatedBy(calendarId, textBoxId) {
  var [calObj, tbObj] = await Promise.all([
    elli.script.getObject(calendarId),
    elli.script.getObject(textBoxId)
  ]);

  if (await calObj.value()) {
    await tbObj.value(await currentUser);
  } else {
    await tbObj.value("");
  }
}

// Apply color coding to the SD and SR loss text boxes based on their current values.
async function tbLoadColor() {
  var [sdLossTB, srLossTB] = await Promise.all([
    elli.script.getObject("sdLoss_TextBox"),
    elli.script.getObject("srLoss_TextBox")
  ]);

  var [sdVal, srVal] = await Promise.all([
    sdLossTB.value(),
    srLossTB.value()
  ]);

  if (sdVal > 0) {
    await sdLossTB.color("#FFC9C9");
  } else if (sdVal < 0) {
    await sdLossTB.color("#B9F8CF");
  }

  if (srVal > 0) {
    await srLossTB.color("#FFC9C9");
  } else if (srVal < 0) {
    await srLossTB.color("#B9F8CF");
  }
}

// Calculate SR loss and apply color coding based on SR cost and gain on sale.
async function srLoss_calc() {
  var [srTB, gainTB, srLossTB, loanAmtTB] = await Promise.all([
    elli.script.getObject("srCost_TextBox"),
    elli.script.getObject("gain_TextBox"),
    elli.script.getObject("srLoss_TextBox"),
    elli.script.getObject("loanAmt_TextBox")
  ]);

  var [srValue, gainValue, lnAmt] = await Promise.all([
    srTB.value(),
    gainTB.value(),
    loanAmtTB.value()
  ]);

  var calc = ((100 - srValue) + (100 - gainValue)) / 100 * lnAmt;

  if (gainValue === 0.000) {
    alert("Gain on Sale must be greater than 0.");
    await gainTB.value("");
    await srLossTB.color("#EBEDF0");
  } else if (gainValue === "") {
    await srLossTB.value("");
    await srLossTB.color("#EBEDF0");
  } else if (calc > 0) {
    await srLossTB.value(calc);
    await srLossTB.color("#FFC9C9");
  } else if (calc < 0) {
    await srLossTB.value(calc);
    await srLossTB.color("#B9F8CF");
  } else {
    await srLossTB.value(calc);
    await srLossTB.disabled(true);
    await srLossTB.color("#EBEDF0");
  }
}

// Toggle the visibility of a control.
async function Toggle_Visible(handle) {
  var visible = await handle.visible();
  await handle.visible(!visible);
}
