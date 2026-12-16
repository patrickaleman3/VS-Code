var currentUser = fullNameCalc();

// Initialize form controls on load.
async function form_load() {
  await Promise.all([
    dataIntValidEnabling("dataConflict_CheckBox", "dataConflict_Category", "dataConflict_Justification"),
    dataIntValidEnabling("ddDataErrors_CheckBox",  "ddDataErrors_Category",  "ddDataErrors_Justification"),
    dataIntValidEnabling("dataValidated_CheckBox", "dataValidated_Category", "dataValidated_Justification")
  ]);

  var [ciCB, ciGB, pciCB, pciGB] = await Promise.all([
    elli.script.getObject("ciPopulation_CheckBox"),
    elli.script.getObject("ci_GroupBox"),
    elli.script.getObject("pci_CheckBox"),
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
}

// Change handlers.
function dscReport_change()     { addChkBoxDtls("dscReport_CheckBox", "dscReport_Calendar"); }
function dataConflict_change()  { dataIntValidEnabling("dataConflict_CheckBox",  "dataConflict_Category",  "dataConflict_Justification"); }
function ddDataErrors_change()  { dataIntValidEnabling("ddDataErrors_CheckBox",  "ddDataErrors_Category",  "ddDataErrors_Justification"); }
function dataValidated_change() { dataIntValidEnabling("dataValidated_CheckBox", "dataValidated_Category", "dataValidated_Justification"); }

// Disable the CI group box and stamp the user when the PCI checkbox is toggled.
async function pci_change() {
  const ln = await elli.script.getObject("loan");
  var [pciCB, pciCal, ciGB] = await Promise.all([
    elli.script.getObject("pci_CheckBox"),
    elli.script.getObject("pci_Calendar"),
    elli.script.getObject("ci_GroupBox")
  ]);

  if (await pciCB.value()) {
    await Promise.all([
      ciGB.disabled(true),
      pciCal.value(formatDate(Date())),
      ln.setFields({ "CX.PC.PCI.BY": await currentUser })
    ]);
  } else {
    await ciGB.disabled(false);
  }
}

// Disable the PCI group box and stamp the user when the CI Population checkbox is toggled.
async function ciPopulation_change() {
  const ln = await elli.script.getObject("loan");
  var [ciCB, ciCal, pciGB] = await Promise.all([
    elli.script.getObject("ciPopulation_CheckBox"),
    elli.script.getObject("ciPopulation_Calendar"),
    elli.script.getObject("pci_GroupBox")
  ]);

  if (await ciCB.value()) {
    await Promise.all([
      pciGB.disabled(true),
      ciCal.value(formatDate(Date())),
      ln.setFields({ "CX.PC.INC.IN.REP.BY": await currentUser })
    ]);
  } else {
    await pciGB.disabled(false);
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

// Stamp or clear the calendar when a checkbox is toggled.
async function addChkBoxDtls(checkboxId, calendarId) {
  var [cb, cal] = await Promise.all([
    elli.script.getObject(checkboxId),
    elli.script.getObject(calendarId)
  ]);

  if (await cb.value()) {
    await cal.value(formatDate(Date()));
  } else {
    await cal.value("");
  }
}

// Enable or disable category and justification controls based on checkbox state.
async function dataIntValidEnabling(checkboxId, multi1Id, multi2Id) {
  var [cb, ml1, ml2] = await Promise.all([
    elli.script.getObject(checkboxId),
    elli.script.getObject(multi1Id),
    elli.script.getObject(multi2Id)
  ]);

  if (await cb.value()) {
    await Promise.all([ml1.disabled(false), ml2.disabled(false)]);
  } else {
    await Promise.all([ml1.disabled(true),  ml2.disabled(true)]);
  }
}
