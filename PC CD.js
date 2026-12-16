// Initialize form behavior and set initial dropdown states.
async function form_load() {
  await Promise.all([
    reasonOptions("type1_Dropdown", "reason1_Dropdown", "amount1_TextBox", "Yes"),
    reasonOptions("type2_Dropdown", "reason2_Dropdown", "amount2_TextBox", "Yes"),
    reasonOptions("type3_Dropdown", "reason3_Dropdown", "amount3_TextBox", "Yes"),
    reasonOptions("type4_Dropdown", "reason4_Dropdown", "amount4_TextBox", "Yes")
  ]);

  await statusBoxDisable("tridStart_Button", "tridStatus_TextBox");
}

// Dropdown change handlers.
function type1_Dropdown_change() {
  reasonOptions("type1_Dropdown", "reason1_Dropdown", "amount1_TextBox", "No");
  sectCostCenter("type1_Dropdown", "cc1_TextBox");
}

function type2_Dropdown_change() {
  reasonOptions("type2_Dropdown", "reason2_Dropdown", "amount2_TextBox", "No");
  sectCostCenter("type2_Dropdown", "cc2_TextBox");
}

function type3_Dropdown_change() {
  reasonOptions("type3_Dropdown", "reason3_Dropdown", "amount3_TextBox", "No");
  sectCostCenter("type3_Dropdown", "cc3_TextBox");
}

function type4_Dropdown_change() {
  reasonOptions("type4_Dropdown", "reason4_Dropdown", "amount4_TextBox", "No");
  sectCostCenter("type4_Dropdown", "cc4_TextBox");
}

// Amount text box change handlers.
function amount1_TextBox_change() { totalAmountCalc(); }
function amount2_TextBox_change() { totalAmountCalc(); }
function amount3_TextBox_change() { totalAmountCalc(); }
function amount4_TextBox_change() { totalAmountCalc(); }

// Set the reason dropdown options and field states based on the selected type.
async function reasonOptions(ddId, reasonId, amtID, formLoad) {
  var ddType = await elli.script.getObject(ddId);
  var ddReason = await elli.script.getObject(reasonId);
  var amtTB = await elli.script.getObject(amtID);
  var ddValue = await ddType.value();

  if (formLoad === "No") {
    await ddReason.value("");
  }

  var prList = [
    { key: "", value: "" },
    { key: "Cashout Not Allowed", value: "Cashout Not Allowed" },
    { key: "Excess Lender Credit", value: "Excess Lender Credit" },
    { key: "Loan Amount Miscalculated", value: "Loan Amount Miscalculated" },
    { key: "Not Reflected in FiServ", value: "Not Reflected in FiServ" },
    { key: "Tolerance Cure", value: "Tolerance Cure" },
    { key: "LVA Funding Fee Refund", value: "VA Funding Fee Refund" },
    { key: "VA Unallowable Fee Refund", value: "VA Unallowable Fee Refund" },
    { key: "Recording Fee Refund", value: "Recording Fee Refund" },
    { key: "SC Attorney Fee", value: "SC Attorney Fee" },
    { key: "VA IRRRL Recoupment", value: "VA IRRRL Recoupment" }
  ];

  var cureList = [
    { key: "", value: "" },
    { key: "MI Error", value: "MI Error" },
    { key: "Repairs", value: "Repairs" },
    { key: "NTB", value: "NTB" },
    { key: "Regulatory", value: "Regulatory" }
  ];

  if (ddValue === "") {
    await ddReason.value("");
    await amtTB.value("");
    await ddReason.disabled(true);
    await amtTB.disabled(true);
  } else if (ddValue === "Principal Reduction") {
    await ddReason.options(prList);
    await ddReason.disabled(false);
    await amtTB.disabled(false);
  } else if (ddValue === "Cure") {
    await ddReason.options(cureList);
    await ddReason.disabled(false);
    await amtTB.disabled(false);
  }
}

// Sum all amount fields and write the result to the total.
async function totalAmountCalc() {
  var [amt1, amt2, amt3, amt4, totalAmt] = await Promise.all([
    elli.script.getObject("amount1_TextBox"),
    elli.script.getObject("amount2_TextBox"),
    elli.script.getObject("amount3_TextBox"),
    elli.script.getObject("amount4_TextBox"),
    elli.script.getObject("totalAmount_TextBox")
  ]);

  var [amt1Value, amt2Value, amt3Value, amt4Value] = await Promise.all([
    amt1.value(),
    amt2.value(),
    amt3.value(),
    amt4.value()
  ]);

  amt1Value = amt1Value || 0;
  amt2Value = amt2Value || 0;
  amt3Value = amt3Value || 0;
  amt4Value = amt4Value || 0;

  await totalAmt.value(amt1Value + amt2Value + amt3Value + amt4Value);
}

// Set the cost center based on the production center when a type is selected.
async function sectCostCenter(typeId, ccId) {
  var [typeDD, ccTB, pCenter] = await Promise.all([
    elli.script.getObject(typeId),
    elli.script.getObject(ccId),
    elli.script.getObject("prodCenter_TextBox")
  ]);

  var typeValue = await typeDD.value();
  var pCenterValue = await pCenter.value();

  if (typeValue !== "") {
    if (pCenterValue === "Correspondent - CA" || pCenterValue === "Correspondent - CT") {
      await ccTB.value("63010");
    } else if (pCenterValue === "Retail - CA") {
      await ccTB.value("62330");
    } else if (pCenterValue === "Retail - FL") {
      await ccTB.value("62340");
    } else if (pCenterValue === "Wholesale - East 1" || pCenterValue === "CWholesale - East 2") {
      await ccTB.value("62410");
    } else if (pCenterValue === "Wholesale - Non-Agency") {
      await ccTB.value("62460");
    } else if (pCenterValue === "Wholesale - West 1") {
      await ccTB.value("62400");
    }
  } else {
    await ccTB.value("");
  }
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
