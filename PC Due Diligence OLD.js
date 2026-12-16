var currentUser = fullNameCalc();

async function form_load(ctrl) { 
  dataIntValidEnabling("dataConflict_CheckBox","dataConflict_Category","dataConflict_Justification");
  dataIntValidEnabling("ddDataErrors_CheckBox","ddDataErrors_Category","ddDataErrors_Justification");
  dataIntValidEnabling("dataValidated_CheckBox","dataValidated_Category","dataValidated_Justification");
  
  var ciCB = await elli.script.getObject("ciPopulation_CheckBox");
  var ciGB = await elli.script.getObject("ci_GroupBox");
  var pciCB = await elli.script.getObject("pci_CheckBox");
  var pciGB = await elli.script.getObject("pci_GroupBox");
  var ciVal = await ciCB.value();
  var pciVal = await pciCB.value();
  
  if (!ciVal && !pciVal) {
    //do nothing
  } else if (ciVal) {
    pciGB.disabled(true);
  } else if (pciVal) {
    ciGB.disabled(true);
  }
}

function dscReport_change(ctrl) { 
  addChkBoxDtls("dscReport_CheckBox","dscReport_Calendar");
}

async function pci_change(ctrl) { 
  var ln = await elli.script.getObject("loan");
  var pciCB = await elli.script.getObject("pci_CheckBox");
  var pciCal = await elli.script.getObject("pci_Calendar");
  var ciGB = await elli.script.getObject("ci_GroupBox");
  var pciVal = await pciCB.value();
  var currUser = await fullNameCalc();
  
  if (pciVal) {
    ciGB.disabled(true);
    pciCal.value(formatDate(Date()));
    ln.setFields({"CX.PC.PCI.BY":currUser});
  } else {
    ciGB.disabled(false);
  }
}

async function ciPopulation_change(ctrl) { 
  var ln = await elli.script.getObject("loan");
  var ciCB = await elli.script.getObject("ciPopulation_CheckBox");
  var ciCal = await elli.script.getObject("ciPopulation_Calendar");
  var pciGB = await elli.script.getObject("pci_GroupBox");
  var ciVal = await ciCB.value();
  var currUser = await fullNameCalc();
  
  if (ciVal) {
    pciGB.disabled(true);
    ciCal.value(formatDate(Date()));
    ln.setFields({"CX.PC.INC.IN.REP.BY":currUser});
  } else {
    pciGB.disabled(false);
  }
}

async function addChkBoxDtls(ctrl1, ctrl2) {
  var [cb, cal] = await Promise.all([
    elli.script.getObject(ctrl1),
    elli.script.getObject(ctrl2),
  ]);

  var cbVal = await cb.value();

  if (cbVal) {
    var dat = await formatDate(Date());
    await cal.value(dat);
  } else {
    await Promise.all([
      cal.value("")
    ]);
  }
}

async function fullNameCalc() {
  var user = await elli.script.getObject('auth');
  var userObj = await user.getUser();
  var fullName = await userObj.firstName.concat(" ",userObj.lastName);
  
  var result = fullName;
  
  return result;
}

function formatDate(inputDate) {
    var dateObj = new Date(inputDate);
    return dateObj.toISOString().slice(0, 10);
}

function dataConflict_change(ctrl) { 
  dataIntValidEnabling("dataConflict_CheckBox","dataConflict_Category","dataConflict_Justification");
}

function ddDataErrors_change(ctrl) { 
  dataIntValidEnabling("ddDataErrors_CheckBox","ddDataErrors_Category","ddDataErrors_Justification");
}

function dataValidated_change(ctrl) {
  dataIntValidEnabling("dataValidated_CheckBox","dataValidated_Category","dataValidated_Justification");
}

async function dataIntValidEnabling(checkbox,multi1,multi2) {
  var cb = await elli.script.getObject(checkbox);
  var ml1 = await elli.script.getObject(multi1);
  var ml2 = await elli.script.getObject(multi2);
  var cbVal = await cb.value();
  
  if (cbVal) {
    ml1.disabled(false);
    ml2.disabled(false);
  } else {
    ml1.disabled(true);
    ml2.disabled(true);
  }
}
